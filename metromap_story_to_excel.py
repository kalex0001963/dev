#!/usr/bin/env python3
from __future__ import annotations

import argparse
import os
import re
from dataclasses import dataclass
from pathlib import Path
from typing import Iterable, Optional

from bs4 import BeautifulSoup
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font
from openpyxl.utils import get_column_letter


def _safe_sheet_name(name: str, existing: set[str]) -> str:
    # Excel sheet name constraints: <= 31 chars, cannot contain : \ / ? * [ ]
    cleaned = re.sub(r"[:\\\\/?*\\[\\]]", " ", name).strip()
    cleaned = re.sub(r"\\s+", " ", cleaned)
    if not cleaned:
        cleaned = "Sheet"
    base = cleaned[:31]
    candidate = base
    i = 2
    while candidate in existing:
        suffix = f" {i}"
        candidate = (base[: max(0, 31 - len(suffix))] + suffix).strip()
        i += 1
    existing.add(candidate)
    return candidate


def _text(el) -> str:
    return re.sub(r"\\s+", " ", el.get_text(" ", strip=True) if el else "").strip()


def _autofit_columns(ws, max_width: int = 60) -> None:
    widths: dict[int, int] = {}
    for row in ws.iter_rows(values_only=True):
        for idx, val in enumerate(row, start=1):
            if val is None:
                continue
            s = str(val)
            widths[idx] = max(widths.get(idx, 0), len(s))
    for idx, w in widths.items():
        ws.column_dimensions[get_column_letter(idx)].width = min(max(10, w + 2), max_width)


@dataclass(frozen=True)
class Section:
    level: int
    title: str
    content: str


def _iter_sections(soup: BeautifulSoup) -> list[Section]:
    body = soup.body or soup
    headings = body.find_all(re.compile(r"^h[1-6]$", re.IGNORECASE))
    sections: list[Section] = []
    for h in headings:
        level = int(h.name[1])
        title = _text(h)
        parts: list[str] = []
        # Collect text until next heading
        for sib in h.next_siblings:
            if getattr(sib, "name", None) and re.match(r"^h[1-6]$", sib.name, re.IGNORECASE):
                break
            if getattr(sib, "name", None) in {"script", "style"}:
                continue
            if getattr(sib, "get_text", None):
                t = _text(sib)
                if t:
                    parts.append(t)
        content = "\n".join(parts).strip()
        sections.append(Section(level=level, title=title, content=content))
    return sections


def _iter_tables(soup: BeautifulSoup) -> list[tuple[str, list[list[str]]]]:
    tables = soup.find_all("table")
    results: list[tuple[str, list[list[str]]]] = []

    for idx, table in enumerate(tables, start=1):
        caption = _text(table.find("caption"))
        # Use nearest preceding heading as a hint for the table name
        prev_heading = table.find_previous(re.compile(r"^h[1-6]$", re.IGNORECASE))
        hint = _text(prev_heading)

        name = caption or hint or f"Table {idx}"
        rows: list[list[str]] = []

        for tr in table.find_all("tr"):
            cells = tr.find_all(["th", "td"])
            if not cells:
                continue
            rows.append([_text(c) for c in cells])

        # Drop empty tables
        if any(any(cell for cell in r) for r in rows):
            results.append((name, rows))

    return results


def html_to_workbook(
    html_path: Path, *, template_xlsx: Optional[Path] = None
) -> Workbook:
    raw = html_path.read_text(encoding="utf-8", errors="replace")
    try:
        soup = BeautifulSoup(raw, "lxml")
    except Exception:
        soup = BeautifulSoup(raw, "html.parser")

    if template_xlsx:
        wb = load_workbook(template_xlsx)
    else:
        wb = Workbook()

    # Ensure we don't leave an empty default sheet if we have a template or we add our own
    if wb.worksheets and wb.worksheets[0].title == "Sheet" and not template_xlsx:
        ws0 = wb.worksheets[0]
        ws0.title = "Overview"
    else:
        wb.create_sheet("Overview", 0)

    existing_names = {ws.title for ws in wb.worksheets}

    title = _text(soup.title) or html_path.stem
    sections = _iter_sections(soup)
    tables = _iter_tables(soup)

    ws_overview = wb["Overview"]
    ws_overview["A1"] = "Source HTML"
    ws_overview["B1"] = str(html_path)
    ws_overview["A2"] = "Document title"
    ws_overview["B2"] = title
    ws_overview["A3"] = "Sections found"
    ws_overview["B3"] = len(sections)
    ws_overview["A4"] = "Tables found"
    ws_overview["B4"] = len(tables)
    for cell in ("A1", "A2", "A3", "A4"):
        ws_overview[cell].font = Font(bold=True)
    ws_overview.column_dimensions["A"].width = 18
    ws_overview.column_dimensions["B"].width = 90
    ws_overview.freeze_panes = "A2"

    # Sections sheet
    ws_sections = wb.create_sheet(_safe_sheet_name("Sections", existing_names))
    ws_sections.append(["Level", "Heading", "Content"])
    ws_sections.freeze_panes = "A2"
    ws_sections.auto_filter.ref = "A1:C1"
    for c in ws_sections[1]:
        c.font = Font(bold=True)
        c.alignment = Alignment(wrap_text=True, vertical="top")

    for s in sections:
        ws_sections.append([s.level, s.title, s.content])

    ws_sections.column_dimensions["A"].width = 8
    ws_sections.column_dimensions["B"].width = 40
    ws_sections.column_dimensions["C"].width = 90
    for row in ws_sections.iter_rows(min_row=2, max_col=3):
        for c in row:
            c.alignment = Alignment(wrap_text=True, vertical="top")

    # Each HTML table -> sheet
    for name, rows in tables:
        ws = wb.create_sheet(_safe_sheet_name(name, existing_names))
        for r in rows:
            ws.append(r)
        if ws.max_row >= 1:
            ws.freeze_panes = "A2"
            ws.auto_filter.ref = f"A1:{get_column_letter(ws.max_column)}1"
            for cell in ws[1]:
                cell.font = Font(bold=True)
                cell.alignment = Alignment(wrap_text=True, vertical="top")
        for row in ws.iter_rows(min_row=2):
            for cell in row:
                cell.alignment = Alignment(wrap_text=True, vertical="top")
        _autofit_columns(ws)

    return wb


def main(argv: Optional[Iterable[str]] = None) -> int:
    p = argparse.ArgumentParser(
        description="Generate an Excel workbook from a MetroMap story HTML file."
    )
    p.add_argument("html", type=Path, help="Path to MetroMap_Story_*.html")
    p.add_argument(
        "-o",
        "--output",
        type=Path,
        default=None,
        help="Output .xlsx path (defaults to <html-stem>.xlsx next to HTML)",
    )
    p.add_argument(
        "--template",
        type=Path,
        default=None,
        help="Optional template .xlsx to copy and then append generated sheets",
    )
    args = p.parse_args(list(argv) if argv is not None else None)

    html_path: Path = args.html
    if not html_path.exists():
        raise SystemExit(f"HTML not found: {html_path}")

    output: Path = args.output or html_path.with_suffix(".xlsx")
    if output.exists():
        raise SystemExit(f"Refusing to overwrite existing file: {output}")

    if args.template and not args.template.exists():
        raise SystemExit(f"Template not found: {args.template}")

    wb = html_to_workbook(html_path, template_xlsx=args.template)
    output.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output)
    print(f"Wrote: {output}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
