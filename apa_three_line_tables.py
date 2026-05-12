from __future__ import annotations

import argparse
import os
from dataclasses import dataclass
from pathlib import Path
from typing import Iterable, Optional, Tuple


def _iter_files(root: Path, exts: Tuple[str, ...]) -> Iterable[Path]:
    for p in root.rglob("*"):
        if p.is_file() and p.suffix.lower() in exts:
            yield p


# ---------------------------
# Excel (.xlsx) via openpyxl
# ---------------------------


def _style_xlsx(path: Path, *, header_rows: int = 1) -> bool:
    try:
        import openpyxl
        from openpyxl.styles import Border, Side
    except Exception as e:  # pragma: no cover
        raise RuntimeError(
            "Missing dependencies for .xlsx. Install with: pip install -r requirements.txt"
        ) from e

    wb = openpyxl.load_workbook(path)
    thin = Side(style="thin", color="000000")
    none = Side(style=None)

    def border(
        *,
        top: bool = False,
        bottom: bool = False,
    ) -> Border:
        return Border(
            left=none,
            right=none,
            top=thin if top else none,
            bottom=thin if bottom else none,
        )

    changed = False

    for ws in wb.worksheets:
        dim = ws.calculate_dimension()
        if dim == "A1:A1" and ws["A1"].value in (None, ""):
            continue

        min_col = ws.min_column
        max_col = ws.max_column
        min_row = ws.min_row
        max_row = ws.max_row

        # Wipe all borders in used range
        for row in ws.iter_rows(min_row=min_row, max_row=max_row, min_col=min_col, max_col=max_col):
            for cell in row:
                if cell.border != Border():
                    cell.border = Border(left=none, right=none, top=none, bottom=none)
                    changed = True
                else:
                    # Ensure no vertical borders even if default differs
                    if cell.border.left.style or cell.border.right.style or cell.border.top.style or cell.border.bottom.style:
                        cell.border = Border(left=none, right=none, top=none, bottom=none)
                        changed = True

        # Apply three-line table borders: top line, header separator, bottom line
        header_bottom_row = min(max_row, min_row + max(1, header_rows) - 1)

        # Top line across first row
        for c in range(min_col, max_col + 1):
            cell = ws.cell(row=min_row, column=c)
            cell.border = border(top=True, bottom=False)
            changed = True

        # Header separator line (bottom border on last header row)
        for c in range(min_col, max_col + 1):
            cell = ws.cell(row=header_bottom_row, column=c)
            cell.border = border(top=False, bottom=True)
            changed = True

        # Bottom line across last row
        for c in range(min_col, max_col + 1):
            cell = ws.cell(row=max_row, column=c)
            cell.border = border(top=False, bottom=True)
            changed = True

    if changed:
        wb.save(path)
    return changed


# --------------------------
# Word (.docx) via python-docx
# --------------------------


def _set_tc_borders(tc, *, top: bool, bottom: bool) -> None:
    # Based on OOXML <w:tcBorders>. We explicitly remove left/right/inside borders.
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn

    tcPr = tc._tc.get_or_add_tcPr()
    tcBorders = tcPr.find(qn("w:tcBorders"))
    if tcBorders is None:
        tcBorders = OxmlElement("w:tcBorders")
        tcPr.append(tcBorders)

    def _edge(name: str, enable: bool) -> None:
        el = tcBorders.find(qn(f"w:{name}"))
        if el is None:
            el = OxmlElement(f"w:{name}")
            tcBorders.append(el)
        if enable:
            el.set(qn("w:val"), "single")
            el.set(qn("w:sz"), "8")  # ~1pt
            el.set(qn("w:space"), "0")
            el.set(qn("w:color"), "000000")
        else:
            el.set(qn("w:val"), "nil")

    _edge("top", top)
    _edge("bottom", bottom)
    _edge("left", False)
    _edge("right", False)
    _edge("insideH", False)
    _edge("insideV", False)


def _style_docx(path: Path, *, header_rows: int = 1) -> bool:
    try:
        import docx
    except Exception as e:  # pragma: no cover
        raise RuntimeError(
            "Missing dependencies for .docx. Install with: pip install -r requirements.txt"
        ) from e

    document = docx.Document(path)
    changed = False

    for table in document.tables:
        rows = table.rows
        if not rows:
            continue
        n_rows = len(rows)
        n_cols = len(table.columns)
        header_bottom_idx = min(n_rows - 1, max(0, header_rows - 1))

        # Clear all borders first (top/bottom False), and remove verticals.
        for r in range(n_rows):
            for c in range(n_cols):
                _set_tc_borders(rows[r].cells[c], top=False, bottom=False)
        changed = True

        # Top border on first row
        for c in range(n_cols):
            _set_tc_borders(rows[0].cells[c], top=True, bottom=False)

        # Header separator: bottom border on last header row
        for c in range(n_cols):
            _set_tc_borders(rows[header_bottom_idx].cells[c], top=False, bottom=True)

        # Bottom border on last row
        for c in range(n_cols):
            _set_tc_borders(rows[n_rows - 1].cells[c], top=False, bottom=True)

    if changed:
        document.save(path)
    return changed


@dataclass
class Result:
    changed: int = 0
    skipped: int = 0
    failed: int = 0


def main() -> int:
    parser = argparse.ArgumentParser(
        description="Convert .xlsx/.docx tables to APA-style three-line tables (no vertical borders)."
    )
    parser.add_argument(
        "root",
        nargs="?",
        default=".",
        help="Root folder to process (default: current directory).",
    )
    parser.add_argument(
        "--header-rows",
        type=int,
        default=1,
        help="Number of header rows (default: 1).",
    )
    parser.add_argument(
        "--dry-run",
        action="store_true",
        help="Show what would change without writing files.",
    )
    args = parser.parse_args()

    root = Path(args.root).resolve()
    header_rows = max(1, int(args.header_rows))

    res = Result()

    targets = list(_iter_files(root, (".xlsx", ".docx")))
    if not targets:
        print(f"No .xlsx/.docx found under: {root}")
        return 0

    for p in targets:
        try:
            if p.suffix.lower() == ".xlsx":
                if args.dry_run:
                    # Can't know without loading; just report.
                    print(f"[DRY] would process: {p}")
                    res.skipped += 1
                else:
                    if _style_xlsx(p, header_rows=header_rows):
                        print(f"[OK] styled: {p}")
                        res.changed += 1
                    else:
                        print(f"[SKIP] unchanged: {p}")
                        res.skipped += 1
            elif p.suffix.lower() == ".docx":
                if args.dry_run:
                    print(f"[DRY] would process: {p}")
                    res.skipped += 1
                else:
                    if _style_docx(p, header_rows=header_rows):
                        print(f"[OK] styled: {p}")
                        res.changed += 1
                    else:
                        print(f"[SKIP] unchanged: {p}")
                        res.skipped += 1
        except Exception as e:
            print(f"[FAIL] {p} :: {e}")
            res.failed += 1

    print(
        f"Done. changed={res.changed}, skipped={res.skipped}, failed={res.failed} (root={root})"
    )
    return 1 if res.failed else 0


if __name__ == "__main__":
    raise SystemExit(main())

