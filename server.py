#!/usr/bin/env python3
"""MCP server that converts PDF, DOCX, XLSX/XLS files to AXI-style text.

Responses follow the AXI conventions (https://axi.md/): tabular data is
emitted as TOON instead of markdown tables, output carries pre-computed
aggregates and is truncated past MAX_CHARS with a `full=true` escape hatch,
and every response ends with a `next:` suggestion.
"""

import csv
import io
from pathlib import Path

import fitz  # pymupdf
import mcp.server.stdio
import xlrd
from docx import Document
from mcp.server import Server
from mcp.types import CallToolResult, TextContent, Tool
from openpyxl import load_workbook

app = Server("files-mcp")

SUPPORTED = {".pdf", ".docx", ".xlsx", ".xls"}
FORMAT_DESCRIPTIONS = {
    ".pdf": "PDF document -> extracted page text",
    ".docx": "Word document -> headings, paragraphs, tables",
    ".xlsx": "Excel workbook -> TOON rows per sheet",
    ".xls": "Legacy Excel workbook (or TSV export) -> TOON rows per sheet",
}

# Body length (chars) above which convert_file truncates unless full=true.
MAX_CHARS = 8000


def _toon_escape(value: object) -> str:
    text = "" if value is None else str(value)
    if "\n" in text:
        text = text.replace("\n", "\\n")
    if "," in text or '"' in text or text != text.strip():
        text = '"' + text.replace('"', '""') + '"'
    return text


def _rows_to_toon(name: str, header: list[str], rows: list[list[str]]) -> str:
    """Render tabular data as TOON: `name[N]{col1,col2}:` + comma rows."""
    header_line = f"{name}[{len(rows)}]{{{','.join(header)}}}:"
    if not rows:
        return header_line
    lines = [header_line]
    for row in rows:
        lines.append("  " + ",".join(_toon_escape(c) for c in row))
    return "\n".join(lines)


def _pdf_to_md(path: Path) -> tuple[str, dict[str, int]]:
    doc = fitz.open(path)
    pages = []
    pages_with_text = 0
    for i, page in enumerate(doc, 1):
        text = page.get_text("text").strip()
        if text:
            pages.append(f"<!-- page {i} -->\n{text}")
            pages_with_text += 1
    body = "\n\n".join(pages)
    return body, {"pages_total": len(doc), "pages_with_text": pages_with_text}


def _docx_to_md(path: Path) -> tuple[str, dict[str, int]]:
    doc = Document(path)
    lines = []
    for para in doc.paragraphs:
        style = para.style.name
        text = para.text.strip()
        if not text:
            lines.append("")
            continue
        if style.startswith("Heading 1"):
            lines.append(f"# {text}")
        elif style.startswith("Heading 2"):
            lines.append(f"## {text}")
        elif style.startswith("Heading 3"):
            lines.append(f"### {text}")
        else:
            lines.append(text)

    for table in doc.tables:
        header = [cell.text.strip() for cell in table.rows[0].cells]
        data_rows = [[cell.text.strip() for cell in row.cells] for row in table.rows[1:]]
        lines.append("")
        lines.append(_rows_to_toon("table", header, data_rows))

    return "\n".join(lines), {"paragraphs": len(doc.paragraphs), "tables": len(doc.tables)}


def _xlsx_to_toon(path: Path) -> tuple[str, dict[str, int]]:
    wb = load_workbook(path, read_only=True, data_only=True)
    sections = []
    sheet_count = 0
    row_count = 0
    for name in wb.sheetnames:
        ws = wb[name]
        rows = list(ws.iter_rows(values_only=True))
        if not rows:
            continue
        sheet_count += 1
        header = [str(c) if c is not None else "" for c in rows[0]]
        data_rows = [[str(c) if c is not None else "" for c in row] for row in rows[1:]]
        row_count += len(data_rows)
        sections.append(f"# Sheet: {name}")
        sections.append(_rows_to_toon("rows", header, data_rows))
        sections.append("")
    return "\n".join(sections).strip(), {"sheets": sheet_count, "rows": row_count}


def _xls_to_toon(path: Path) -> tuple[str, dict[str, int]]:
    try:
        wb = xlrd.open_workbook(str(path))
    except xlrd.XLRDError:
        # File has .xls extension but is actually TSV (common broker export format)
        return _tsv_to_toon(path)
    sections = []
    sheet_count = 0
    row_count = 0
    for sheet in wb.sheets():
        if sheet.nrows == 0:
            continue
        sheet_count += 1
        header = [str(sheet.cell_value(0, c)) for c in range(sheet.ncols)]
        data_rows = [
            [str(sheet.cell_value(r, c)) for c in range(sheet.ncols)] for r in range(1, sheet.nrows)
        ]
        row_count += len(data_rows)
        sections.append(f"# Sheet: {sheet.name}")
        sections.append(_rows_to_toon("rows", header, data_rows))
        sections.append("")
    return "\n".join(sections).strip(), {"sheets": sheet_count, "rows": row_count}


def _tsv_to_toon(path: Path) -> tuple[str, dict[str, int]]:
    text = path.read_text(encoding="utf-8", errors="replace")
    reader = csv.reader(io.StringIO(text), delimiter="\t")
    rows = [row for row in reader if any(cell.strip() for cell in row)]
    if not rows:
        return "", {"rows": 0}
    ncols = max(len(r) for r in rows)
    padded = [r + [""] * (ncols - len(r)) for r in rows]
    header, data_rows = padded[0], padded[1:]
    return _rows_to_toon("rows", header, data_rows), {"rows": len(data_rows)}


def _convert(path: Path) -> tuple[str, dict[str, int]]:
    suffix = path.suffix.lower()
    if suffix == ".pdf":
        return _pdf_to_md(path)
    if suffix == ".docx":
        return _docx_to_md(path)
    if suffix == ".xlsx":
        return _xlsx_to_toon(path)
    if suffix == ".xls":
        return _xls_to_toon(path)
    raise ValueError(f"Unsupported file type: {suffix}. Supported: {', '.join(sorted(SUPPORTED))}")


def _format_response(path: Path, body: str, meta: dict[str, int], full: bool) -> str:
    lines = ["status: success", f"file: {path.name}"]
    lines.extend(f"{key}: {value}" for key, value in meta.items())

    if not body:
        lines.append("content: (0 chars extracted)")
        lines.append("next: verify the source file has extractable content, or call supported_formats for details on this file type")
        return "\n".join(lines)

    total_chars = len(body)
    truncated = not full and total_chars > MAX_CHARS
    lines.append(f"chars: {total_chars}")
    lines.append("---")
    lines.append(body[:MAX_CHARS] if truncated else body)
    lines.append("---")
    if truncated:
        lines.append(f"note: truncated to {MAX_CHARS} of {total_chars} chars")
        lines.append("next: call convert_file again with full=true to see the rest")
    else:
        lines.append("next: call supported_formats to see other file types this server handles")
    return "\n".join(lines)


def _error(kind: str, message: str) -> CallToolResult:
    text = f"status: error\nkind: {kind}\nmessage: {message}"
    return CallToolResult(content=[TextContent(type="text", text=text)], isError=True)


@app.list_tools()
async def list_tools() -> list[Tool]:
    return [
        Tool(
            name="convert_file",
            description=(
                "Convert a PDF, DOCX, or XLSX/XLS file to text (tabular data as TOON, "
                "prose as Markdown). Use this whenever the user attaches or references a "
                "document file so you can read its contents without re-engineering a parser "
                "each time. Large output is truncated by default; pass full=true for the "
                "complete content."
            ),
            inputSchema={
                "type": "object",
                "properties": {
                    "file_path": {
                        "type": "string",
                        "description": "Absolute or relative path to the file to convert.",
                    },
                    "full": {
                        "type": "boolean",
                        "description": "Return the full content even if it exceeds the default truncation limit.",
                        "default": False,
                    },
                },
                "required": ["file_path"],
            },
        ),
        Tool(
            name="supported_formats",
            description="Return the list of file formats this server can convert.",
            inputSchema={"type": "object", "properties": {}},
        ),
    ]


@app.call_tool()
async def call_tool(name: str, arguments: dict) -> list[TextContent] | CallToolResult:
    if name == "supported_formats":
        rows = [[ext, desc] for ext, desc in FORMAT_DESCRIPTIONS.items()]
        return [TextContent(type="text", text=_rows_to_toon("formats", ["ext", "description"], rows))]

    if name == "convert_file":
        raw_path = arguments.get("file_path", "")
        full = bool(arguments.get("full", False))
        if not raw_path:
            return _error("bad_request", "file_path is required")

        path = Path(raw_path).expanduser().resolve()
        if not path.exists():
            return _error("not_found", f"file not found: {path}")
        if path.suffix.lower() not in SUPPORTED:
            return _error(
                "unsupported_type",
                f"unsupported file type '{path.suffix}'. Supported: {', '.join(sorted(SUPPORTED))}",
            )

        try:
            body, meta = _convert(path)
        except Exception as e:
            return _error("conversion_error", f"{path.name}: {e}")

        return [TextContent(type="text", text=_format_response(path, body, meta, full))]

    return _error("unknown_tool", f"unknown tool: {name}")


async def main():
    async with mcp.server.stdio.stdio_server() as (read_stream, write_stream):
        await app.run(read_stream, write_stream, app.create_initialization_options())


if __name__ == "__main__":
    import asyncio
    asyncio.run(main())
