"""Audit report workbook: what changed, what needs a human, what is new."""
from __future__ import annotations

from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from .excel_io import tidy

HEAD_FILL = PatternFill("solid", start_color="1F3864", end_color="1F3864")
HEAD_FONT = Font(bold=True, color="FFFFFF")


def _sheet(wb, title, headers, rows, widths):
    ws = wb.create_sheet(title)
    ws.append(headers)
    for c in range(1, len(headers) + 1):
        cell = ws.cell(1, c)
        cell.fill, cell.font = HEAD_FILL, HEAD_FONT
        cell.alignment = Alignment(vertical="center", wrap_text=True)
    for r in rows:
        ws.append([tidy(v) if isinstance(v, float) else v for v in r])
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=True)
    ws.freeze_panes = "A2"
    if rows:
        ws.auto_filter.ref = ws.dimensions
    return ws


def _cands(d) -> str:
    if not d.match or not d.match.candidates:
        return ""
    lines = []
    for c in d.match.candidates:
        sizes = "; ".join(f"row {r.row}: {r.size_text}, code {r.item_code}" for r in c.family.rows[:4])
        extra = f" - rejected: {c.rejected_reason}" if c.rejected_reason else ""
        lines.append(f"{c.family.name.strip()} (score {c.score:.2f}) [{sizes}]{extra}")
    return "\n".join(lines)


def _farmer_cols(fr):
    return [fr.row, fr.name, fr.category, fr.delivered, fr.unit, fr.pack_size, fr.sale, fr.mrp]


FARMER_HEAD = ["Farmer row", "Farmer product", "Category", "Delivered", "Unit",
               "Pack size", "Sale price", "MRP"]


def write_report(path: Path, decisions, issues, meta) -> None:
    wb = Workbook()
    summary = wb.active
    summary.title = "Summary"

    updated = [d for d in decisions if d.status == "UPDATED"]
    review = [d for d in decisions if d.status in ("REVIEW", "INVALID")]
    unmatched = [d for d in decisions if d.status == "UNMATCHED"]
    skipped = [d for d in decisions if d.status == "SKIPPED"]

    rows = [
        ("Run at", meta["run_at"]),
        ("Product file", meta["product_file"]),
        ("Farmer extract", meta["farmer_file"]),
        ("Stock mode", meta["stock_mode"] + (" (Delivered / Pack Size = packs added)"
                                             if meta["stock_mode"] == "packs" else "")),
        ("Dry run (no product file written)", "yes" if meta["dry_run"] else "no"),
        ("", ""),
        ("Catalogue rows read", meta["catalogue_rows"]),
        ("Distinct catalogue products", meta["catalogue_products"]),
        ("Farmer rows read", meta["farmer_rows"]),
        ("Updated automatically", len(updated)),
        ("Flagged for manual review", len(review)),
        ("Unmatched / additional products", len(unmatched)),
        ("Skipped by override", len(skipped)),
        ("Data-quality notes", len(issues)),
    ]
    for r in rows:
        summary.append(r)
    summary.column_dimensions["A"].width = 36
    summary.column_dimensions["B"].width = 80
    for r in (1, 2, 3, 4, 5):
        summary.cell(r, 1).font = Font(bold=True)
    for r in range(7, len(rows) + 1):
        summary.cell(r, 1).font = Font(bold=True)

    _sheet(wb, "Updated",
           FARMER_HEAD + ["Catalogue row", "Item code", "Catalogue product", "Variant size",
                          "Match score", "Old sale", "New sale", "Old MRP", "New MRP",
                          "Old stock", "Stock added", "New stock", "Notes"],
           [_farmer_cols(d.farmer) + [d.target.row, d.target.item_code, d.target.label,
                                      d.target.size_text,
                                      round(d.match.score, 2) if d.match else "override",
                                      d.change.get("old_sale"), d.change.get("new_sale"),
                                      d.change.get("old_mrp"), d.change.get("new_mrp"),
                                      d.change.get("old_stock"), d.stock_add,
                                      d.change.get("new_stock"), d.reason]
            for d in updated],
           [8, 20, 14, 9, 8, 8, 8, 8, 9, 18, 34, 16, 8, 8, 8, 8, 8, 9, 9, 9, 40])

    _sheet(wb, "Manual Review",
           FARMER_HEAD + ["Why it needs review", "Top candidates (name, score, variants)",
                          "Suggested action"],
           [_farmer_cols(d.farmer) + [d.reason, _cands(d),
                                      "Add the correct item_code (or SKIP) under `overrides` in "
                                      "config.yaml and re-run, or fix the extract value."]
            for d in review],
           [8, 20, 14, 9, 8, 8, 8, 8, 45, 80, 40])

    _sheet(wb, "Unmatched-Additional",
           FARMER_HEAD + ["Reason", "Nearest catalogue names (for reference)",
                          "Suggested action"],
           [_farmer_cols(d.farmer) + [d.reason, _cands(d),
                                      "Likely a new product: create it in the catalogue, or map it "
                                      "via `overrides` if it is an existing item under another name."]
            for d in unmatched],
           [8, 20, 14, 9, 8, 8, 8, 8, 45, 80, 40])

    _sheet(wb, "Data Issues", ["File", "Row", "Product", "Issue"],
           [list(i) for i in issues], [10, 8, 50, 80])

    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)
