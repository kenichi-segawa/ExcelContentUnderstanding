"""
extract_tables.py
─────────────────
Extract and print all tables from a local Excel (.xlsx / .xlsm) file
using Azure AI Content Understanding (prebuilt-documentSearch analyzer).

Unlike Azure AI Document Intelligence (prebuilt-layout), Content Understanding
natively supports table extraction from Excel files — no PDF conversion needed.

Usage:
    python extract_tables.py sample_small.xlsx
    python extract_tables.py sample_medium.xlsx
    python extract_tables.py sample_large.xlsx

Requirements:
    pip install azure-ai-contentunderstanding azure-identity python-dotenv
"""

from __future__ import annotations

import json
import os
import sys
from pathlib import Path

from dotenv import load_dotenv

from azure.ai.contentunderstanding import ContentUnderstandingClient
from azure.ai.contentunderstanding.models import (
    AnalysisResult,
    AnalysisContentKind,
    DocumentContent,
)
from azure.core.credentials import AzureKeyCredential
from azure.core.exceptions import HttpResponseError
from azure.identity import DefaultAzureCredential

# ── Load credentials from .env ───────────────────────────────────────────────

load_dotenv()

ENDPOINT     = os.getenv("CONTENTUNDERSTANDING_ENDPOINT", "").strip()
KEY          = os.getenv("CONTENTUNDERSTANDING_KEY", "").strip()
# prebuilt-layout returns structured tables[] and does NOT require a model
# deployment. prebuilt-documentSearch is RAG-optimized and returns tables only
# embedded in markdown — use it only if you want the markdown output.
ANALYZER_ID  = os.getenv("CONTENTUNDERSTANDING_ANALYZER_ID", "prebuilt-layout").strip()

# Excel-only by design.
EXCEL_SUFFIXES = {".xlsx", ".xlsm"}
EXCEL_CONTENT_TYPE = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


def get_client() -> tuple[ContentUnderstandingClient, str]:
    if not ENDPOINT or "<" in ENDPOINT:
        sys.exit(
            "ERROR: Set CONTENTUNDERSTANDING_ENDPOINT in the .env file "
            "(see .env.sample for the expected format)."
        )

    if KEY and "<" not in KEY:
        credential = AzureKeyCredential(KEY)
        auth_method = "API key"
    else:
        credential = DefaultAzureCredential()
        auth_method = "Entra ID (DefaultAzureCredential)"

    client = ContentUnderstandingClient(endpoint=ENDPOINT, credential=credential)
    return client, auth_method


def analyze_excel(client: ContentUnderstandingClient, path: Path) -> AnalysisResult:
    """Send the Excel file bytes to Content Understanding and wait for results."""
    file_bytes = path.read_bytes()
    poller = client.begin_analyze_binary(
        analyzer_id=ANALYZER_ID,
        binary_input=file_bytes,
        content_type=EXCEL_CONTENT_TYPE,
    )
    return poller.result()


def _to_jsonable(obj):
    """Best-effort conversion of SDK models to plain dicts for inspection."""
    if obj is None or isinstance(obj, (str, int, float, bool)):
        return obj
    for attr in ("as_dict", "to_dict", "serialize"):
        fn = getattr(obj, attr, None)
        if callable(fn):
            try:
                return fn()
            except Exception:
                pass
    if isinstance(obj, (list, tuple)):
        return [_to_jsonable(x) for x in obj]
    if isinstance(obj, dict):
        return {k: _to_jsonable(v) for k, v in obj.items()}
    if hasattr(obj, "__dict__"):
        return {k: _to_jsonable(v) for k, v in vars(obj).items() if not k.startswith("_")}
    return repr(obj)


def dump_debug(result: AnalysisResult, path: Path) -> Path:
    """Write the full analyzer response to <stem>.debug.json next to the input."""
    out = path.with_suffix(path.suffix + ".debug.json")
    payload = _to_jsonable(result)
    out.write_text(json.dumps(payload, indent=2, default=str), encoding="utf-8")
    return out


def summarize_response(result: AnalysisResult) -> None:
    """Print a structural summary of what the analyzer returned."""
    contents = result.contents or []
    print(f"\n--- response summary ---")
    print(f"analyzer_id : {getattr(result, 'analyzer_id', '?')}")
    print(f"api_version : {getattr(result, 'api_version', '?')}")
    warnings = getattr(result, "warnings", None) or []
    if warnings:
        print(f"warnings    : {len(warnings)}")
        for w in warnings:
            print(f"  - {w}")
    print(f"contents    : {len(contents)} item(s)")
    for i, c in enumerate(contents):
        kind = getattr(c, "kind", "?")
        md = getattr(c, "markdown", None) or ""
        tables = getattr(c, "tables", None) or []
        pages = getattr(c, "pages", None) or []
        print(
            f"  [{i}] kind={kind} pages={len(pages)} tables={len(tables)} "
            f"markdown_len={len(md)}"
        )
        # Some analyzers attach tables to pages rather than the document.
        page_tables = sum(len(getattr(p, "tables", None) or []) for p in pages)
        if page_tables:
            print(f"       (tables on pages: {page_tables})")
        if md:
            preview = md[:400].replace("\n", "\\n")
            print(f"       markdown[0:400]: {preview}")
    print("--- end summary ---\n")


# ── Pretty-printing helpers ──────────────────────────────────────────────────

class _MarkdownTable:
    """Minimal table shim with the same shape as the SDK DocumentTable."""

    class _Cell:
        def __init__(self, row: int, col: int, content: str) -> None:
            self.row_index = row
            self.column_index = col
            self.content = content

    def __init__(self, rows: list[list[str]], title: str | None = None) -> None:
        self.row_count = len(rows)
        self.column_count = max((len(r) for r in rows), default=0)
        self.title = title
        self.cells = [
            self._Cell(r, c, rows[r][c] if c < len(rows[r]) else "")
            for r in range(self.row_count)
            for c in range(self.column_count)
        ]


def _split_md_row(line: str) -> list[str]:
    s = line.strip()
    if s.startswith("|"):
        s = s[1:]
    if s.endswith("|"):
        s = s[:-1]
    return [cell.strip() for cell in s.split("|")]


def _is_md_separator(cells: list[str]) -> bool:
    if not cells:
        return False
    return all(c and set(c) <= set("-:") for c in cells)


def parse_markdown_tables(markdown: str) -> list[_MarkdownTable]:
    """Extract pipe-style markdown tables from a string.

    Each table is detected as: header row → separator row (---) → data rows.
    The most recent ``# Heading`` above the table becomes its title.
    """
    if not markdown:
        return []

    lines = markdown.splitlines()
    tables: list[_MarkdownTable] = []
    current_title: str | None = None
    i = 0
    while i < len(lines):
        line = lines[i]
        stripped = line.strip()

        if stripped.startswith("#"):
            current_title = stripped.lstrip("#").strip() or None
            i += 1
            continue

        if stripped.startswith("|") and i + 1 < len(lines):
            header = _split_md_row(line)
            sep = _split_md_row(lines[i + 1])
            if _is_md_separator(sep):
                rows = [header]
                j = i + 2
                while j < len(lines) and lines[j].strip().startswith("|"):
                    rows.append(_split_md_row(lines[j]))
                    j += 1
                tables.append(_MarkdownTable(rows, title=current_title))
                current_title = None
                i = j
                continue
        i += 1

    return tables


def build_table_grid(table) -> list[list[str]]:
    """Convert a DocumentTable into a 2-D list of strings."""
    rows = table.row_count
    cols = table.column_count
    grid = [["" for _ in range(cols)] for _ in range(rows)]
    for cell in table.cells:
        text = (cell.content or "").replace("\n", " ").replace("\r", " ")
        grid[cell.row_index][cell.column_index] = text
    return grid


def print_table(index: int, table) -> None:
    rows = build_table_grid(table)
    if not rows:
        return

    col_widths = [
        max(len(row[c]) for row in rows) for c in range(len(rows[0]))
    ]
    col_widths = [max(w, 3) for w in col_widths]

    sep = "+-" + "-+-".join("-" * w for w in col_widths) + "-+"

    def fmt_row(row: list[str]) -> str:
        cells = " | ".join(str(row[c]).ljust(col_widths[c]) for c in range(len(row)))
        return f"| {cells} |"

    title = getattr(table, "title", None)
    title_suffix = f"  —  {title}" if title else ""
    print(f"\n{'═' * (sum(col_widths) + 3 * len(col_widths) + 1)}")
    print(f"  TABLE {index + 1}  —  {table.row_count} rows × {table.column_count} cols{title_suffix}")
    print(sep)
    print(fmt_row(rows[0]))  # treat row 0 as header
    print(sep)
    for row in rows[1:]:
        print(fmt_row(row))
    print(sep)


# ── Main ─────────────────────────────────────────────────────────────────────

def extract_tables(file_path: str, debug: bool = False) -> None:
    path = Path(file_path)
    if not path.exists():
        sys.exit(f"ERROR: File not found – {file_path}")

    if path.suffix.lower() not in EXCEL_SUFFIXES:
        sys.exit(
            f"ERROR: Only Excel files are supported ({', '.join(sorted(EXCEL_SUFFIXES))}). "
            f"Got: {path.suffix or '(none)'}"
        )

    client, auth_method = get_client()

    print(f"\nAnalyzing: {path.name}  ({path.stat().st_size / 1024:.1f} KB)")
    print(f"Auth:      {auth_method}")
    print(f"Analyzer:  {ANALYZER_ID}")
    print("Sending to Azure AI Content Understanding …")

    try:
        result = analyze_excel(client, path)
    except HttpResponseError as exc:
        sys.exit(f"ERROR: Content Understanding request failed: {exc.message or exc}")

    if debug:
        summarize_response(result)
        out = dump_debug(result, path)
        print(f"Raw response written to: {out}")

    contents = result.contents or []
    if not contents:
        print("No content returned from the analyzer.")
        return

    # An Excel workbook typically returns a single DocumentContent whose pages
    # correspond to sheets. Iterate defensively in case the analyzer ever splits.
    total_tables = 0
    for content in contents:
        if content.kind != AnalysisContentKind.DOCUMENT:
            continue
        document: DocumentContent = content  # type: ignore[assignment]

        page_info = ""
        if document.start_page_number and document.end_page_number:
            page_info = (
                f"  (sheets {document.start_page_number}–{document.end_page_number})"
                if document.start_page_number != document.end_page_number
                else f"  (sheet {document.start_page_number})"
            )

        # Tables may live on the document OR on individual pages — collect both.
        doc_tables = list(document.tables or [])
        page_tables: list = []
        for page in document.pages or []:
            page_tables.extend(getattr(page, "tables", None) or [])
        tables = doc_tables or page_tables
        src = "document.tables" if doc_tables else "document.pages[].tables"

        # For .xlsx the service emits tables only inside markdown, so parse those.
        if not tables and document.markdown:
            tables = parse_markdown_tables(document.markdown)
            src = "document.markdown (parsed)"

        if not tables:
            print(f"\nNo tables detected{page_info}.")
            if document.markdown:
                print("  (analyzer returned markdown content — re-run with --debug to inspect)")
            continue

        print(f"\nFound {len(tables)} table(s){page_info} via {src}.")
        for i, table in enumerate(tables):
            print_table(total_tables + i, table)
        total_tables += len(tables)

    if total_tables == 0:
        return

    print(f"\n✓ Done – extracted {total_tables} table(s) from {path.name}")


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("Usage: python extract_tables.py <file.xlsx> [--debug]")
        print("Example: python extract_tables.py sample_small.xlsx --debug")
        sys.exit(1)

    debug_flag = "--debug" in sys.argv[2:]
    extract_tables(sys.argv[1], debug=debug_flag)
