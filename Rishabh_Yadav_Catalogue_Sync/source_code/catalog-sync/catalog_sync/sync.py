"""Orchestration: read -> validate -> match -> aggregate -> apply -> report."""
from __future__ import annotations

import hashlib
import json
import logging
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
from typing import Optional

from openpyxl.styles import PatternFill

from .excel_io import InputError, load_workbook, pick_sheet, tidy, to_number
from .matcher import CatalogueRow, Matcher, MatchResult
from .text import Vocabulary
from .units import estimated_weight, parse_unit, to_quantity

log = logging.getLogger("catalog_sync")
CHANGED_FILL = PatternFill("solid", start_color="FFF2CC", end_color="FFF2CC")


@dataclass
class FarmerRow:
    row: int
    name: str
    category: str
    ordered: Optional[float]
    delivered: Optional[float]
    unit: object
    pack_size: Optional[float]
    sale: Optional[float]
    mrp: Optional[float]
    issues: list[str] = field(default_factory=list)
    blocking: list[str] = field(default_factory=list)


@dataclass
class Decision:
    farmer: FarmerRow
    status: str                 # UPDATED | REVIEW | UNMATCHED | SKIPPED | INVALID
    reason: str
    match: Optional[MatchResult] = None
    target: Optional[CatalogueRow] = None
    stock_add: Optional[float] = None
    apply_prices: bool = True
    change: dict = field(default_factory=dict)


@dataclass
class RunResult:
    decisions: list[Decision]
    data_issues: list[tuple[str, int, str, str]]   # (file, row, item, issue)
    output_path: Path
    report_path: Path
    meta: dict


# --------------------------------------------------------------------- reading
def read_catalogue(ws, header_row, cols, issues) -> list[CatalogueRow]:
    rows = []
    g = lambda r, f: ws.cell(r, cols[f]).value if f in cols else None
    for r in range(header_row + 1, ws.max_row + 1):
        name = g(r, "name")
        if all(ws.cell(r, c).value in (None, "") for c in cols.values()):
            continue
        if not name or not str(name).strip():
            issues.append(("Product", r, "", "row has data but no product name - ignored for matching"))
            continue
        qty = to_number(g(r, "pack_qty"))
        unit = g(r, "pack_unit")
        pack = to_quantity(qty, unit)
        if pack is None:
            issues.append(("Product", r, str(name).strip(), f"pack size/unit not understood ({qty!r} {unit!r})"))
        variant = g(r, "variant") or ""
        rows.append(CatalogueRow(
            row=r, name=str(name), variant=str(variant), item_code=g(r, "item_code"),
            sale=to_number(g(r, "sale_price")), mrp=to_number(g(r, "mrp")),
            stock=to_number(g(r, "stock")), pack=pack,
            est_weight=estimated_weight(variant) if pack and pack.family == "count" else None,
        ))
    seen: dict[str, int] = {}
    for cr in rows:
        code = str(cr.item_code or "").strip()
        if code and code in seen:
            issues.append(("Product", cr.row, cr.label, f"duplicate item_code {code} (also row {seen[code]})"))
        elif code:
            seen[code] = cr.row
    return rows


def read_farmer(ws, header_row, cols) -> list[FarmerRow]:
    out = []
    g = lambda r, f: ws.cell(r, cols[f]).value if f in cols else None
    for r in range(header_row + 1, ws.max_row + 1):
        raw_name = g(r, "name")
        values = [g(r, f) for f in cols]
        if all(v in (None, "") for v in values):
            continue
        fr = FarmerRow(
            row=r, name=str(raw_name or "").strip(), category=str(g(r, "category") or "").strip(),
            ordered=to_number(g(r, "ordered")), delivered=to_number(g(r, "delivered")),
            unit=g(r, "unit"), pack_size=to_number(g(r, "pack_size")),
            sale=to_number(g(r, "sale_price")), mrp=to_number(g(r, "mrp")),
        )
        validate_farmer(fr)
        out.append(fr)
    return out


def validate_farmer(fr: FarmerRow) -> None:
    if not fr.name:
        fr.blocking.append("product name is missing")
    if fr.delivered is None:
        fr.issues.append("Delivered Qnty missing - stock left unchanged")
    elif fr.delivered < 0:
        fr.blocking.append(f"negative Delivered Qnty ({fr.delivered:g})")
    if fr.ordered is not None and fr.delivered is not None and fr.delivered > fr.ordered:
        fr.issues.append(f"delivered ({fr.delivered:g}) exceeds ordered ({fr.ordered:g})")
    if parse_unit(fr.unit) is None:
        fr.issues.append(f"unit '{fr.unit}' not recognised - pack size cannot be checked")
    if fr.pack_size is not None and fr.pack_size <= 0:
        fr.blocking.append(f"invalid Pack Size ({fr.pack_size:g})")
    for label, v in (("Sale Price", fr.sale), ("MRP", fr.mrp)):
        if v is None:
            fr.issues.append(f"{label} missing - existing {label} kept")
        elif v <= 0:
            fr.blocking.append(f"{label} must be positive (got {v:g})")
    if fr.sale is not None and fr.mrp is not None and fr.sale > fr.mrp:
        fr.blocking.append(f"Sale Price ({fr.sale:g}) is higher than MRP ({fr.mrp:g})")


# ------------------------------------------------------------------- stock math
def stock_increment(fr: FarmerRow, target: CatalogueRow, mode: str) -> tuple[Optional[float], str]:
    if fr.delivered is None:
        return None, ""
    if mode == "delivered":
        return fr.delivered, ""
    delivered_q = to_quantity(fr.delivered, fr.unit)
    pack = target.pack
    if delivered_q and pack and delivered_q.family == pack.family and pack.base > 0:
        packs = delivered_q.base / pack.base
    elif fr.pack_size:
        packs = fr.delivered / fr.pack_size
    else:
        packs = fr.delivered
    if abs(packs - round(packs)) > 1e-6:
        return None, f"delivered {fr.delivered:g} {fr.unit} is not a whole number of packs ({packs:.2f})"
    return float(round(packs)), ""


# ------------------------------------------------------------------- deciding
def decide(fr: FarmerRow, matcher: Matcher, cfg: dict) -> Decision:
    if fr.blocking:
        status = "INVALID" if not fr.name else "REVIEW"
        d = Decision(fr, status, "; ".join(fr.blocking))
        if fr.name:   # still show the user where it would have gone
            d.match = matcher.match(fr.name, to_quantity(fr.pack_size, fr.unit), fr.unit)
            d.target = d.match.row
        return d

    overrides = {str(k).strip().lower(): v for k, v in (cfg.get("overrides") or {}).items()}
    farmer_pack = to_quantity(fr.pack_size, fr.unit)
    if fr.name.lower() in overrides:
        ov = overrides[fr.name.lower()]
        if str(ov).strip().upper() == "SKIP":
            return Decision(fr, "SKIPPED", "skipped by override in config.yaml")
        hits = matcher.by_item_code.get(str(ov).strip(), [])
        if len(hits) != 1:
            return Decision(fr, "REVIEW", f"override item_code {ov} matches {len(hits)} catalogue rows")
        target = hits[0]
        size_ok = matcher.compat(farmer_pack, fr.unit, target) == "size_match"
        d = Decision(fr, "UPDATED", "manual override", target=target, apply_prices=size_ok)
        if not size_ok:
            d.reason += " (prices not applied: farmer pack size differs from this variant)"
        return finish_stock(d, cfg)

    m = matcher.match(fr.name, farmer_pack, fr.unit)
    if m.status == "MATCH":
        return finish_stock(Decision(fr, "UPDATED", m.reason, match=m, target=m.row), cfg)
    return Decision(fr, m.status, m.reason, match=m, target=m.row)


def finish_stock(d: Decision, cfg: dict) -> Decision:
    add, problem = stock_increment(d.farmer, d.target, cfg.get("stock_mode", "packs"))
    if problem:
        d.status, d.reason = "REVIEW", problem
    d.stock_add = add
    return d


def resolve_conflicts(decisions: list[Decision]) -> None:
    """Several farmer rows pointing at one catalogue row: sum stock, prices must agree."""
    by_target: dict[int, list[Decision]] = {}
    for d in decisions:
        if d.status == "UPDATED":
            by_target.setdefault(d.target.row, []).append(d)
    for group in by_target.values():
        if len(group) < 2:
            continue
        prices = {(d.farmer.sale, d.farmer.mrp) for d in group if d.apply_prices}
        names = ", ".join(f"'{d.farmer.name}' (row {d.farmer.row})" for d in group)
        if len(prices) > 1:
            for d in group:
                d.status, d.reason = "REVIEW", f"conflicting prices for the same catalogue item from {names}"
        else:
            for d in group:
                d.reason += f"; combined with {names}"


# -------------------------------------------------------------------- applying
def apply(decisions, ws, cols, highlight: bool) -> None:
    for d in decisions:
        if d.status != "UPDATED":
            continue
        t, fr, ch = d.target, d.farmer, d.change
        r = t.row

        def put(field, new):
            cell = ws.cell(r, cols[field])
            if to_number(cell.value) == new:
                return                      # same value: leave cell untouched
            cell.value = tidy(new)
            if highlight:
                cell.fill = CHANGED_FILL

        ch["old_sale"], ch["old_mrp"], ch["old_stock"] = t.sale, t.mrp, t.stock
        ch["new_sale"], ch["new_mrp"], ch["new_stock"] = t.sale, t.mrp, t.stock
        if d.apply_prices and fr.sale is not None:
            put("sale_price", fr.sale)
            ch["new_sale"] = t.sale = fr.sale
        if d.apply_prices and fr.mrp is not None:
            put("mrp", fr.mrp)
            ch["new_mrp"] = t.mrp = fr.mrp
        if d.stock_add is not None:
            base = t.stock or 0.0
            put("stock", base + d.stock_add)
            ch["new_stock"] = t.stock = base + d.stock_add


# ---------------------------------------------------------------------- ledger
def sha256(path: Path) -> str:
    return hashlib.sha256(Path(path).read_bytes()).hexdigest()


def check_ledger(ledger: Path, farmer_hash: str, force: bool) -> None:
    if force or not ledger.exists():
        return
    done = json.loads(ledger.read_text())
    for entry in done:
        if entry["farmer_sha256"] == farmer_hash:
            raise InputError(
                f"This farmer extract was already applied on {entry['run_at']} "
                f"(output: {entry['output']}). Re-applying would add the stock twice. "
                f"Use --force if this is intended.")


def write_ledger(ledger: Path, entry: dict) -> None:
    data = json.loads(ledger.read_text()) if ledger.exists() else []
    data.append(entry)
    ledger.write_text(json.dumps(data, indent=2))


# ------------------------------------------------------------------------ main
def run(product_path: Path, farmer_path: Path, out_dir: Path, cfg: dict,
        force: bool = False, dry_run: bool = False) -> RunResult:
    from .report import write_report

    out_dir.mkdir(parents=True, exist_ok=True)
    ledger = out_dir / ".sync_ledger.json"
    farmer_hash = sha256(farmer_path)
    if not dry_run:
        check_ledger(ledger, farmer_hash, force)

    vocab = Vocabulary.from_config(cfg)
    issues: list = []

    p_wb, p_fmt = load_workbook(product_path)
    p_ws, p_hdr, p_cols = pick_sheet(p_wb, cfg["product_columns"],
                                     ["name", "sale_price", "mrp", "stock"])
    f_wb, _ = load_workbook(farmer_path)
    f_ws, f_hdr, f_cols = pick_sheet(f_wb, cfg["farmer_columns"],
                                     ["name", "delivered", "sale_price", "mrp"])

    catalogue = read_catalogue(p_ws, p_hdr, p_cols, issues)
    farmer = read_farmer(f_ws, f_hdr, f_cols)
    log.info("Catalogue rows: %d | farmer rows: %d", len(catalogue), len(farmer))

    matcher = Matcher(catalogue, vocab, cfg["matching"])
    decisions = [decide(fr, matcher, cfg) for fr in farmer]
    resolve_conflicts(decisions)
    for d in decisions:
        for msg in d.farmer.issues:
            issues.append(("Farmer", d.farmer.row, d.farmer.name, msg))

    apply(decisions, p_ws, p_cols, cfg.get("highlight_changes", True))

    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    stem = Path(product_path).stem
    out_path = out_dir / f"{stem} - Updated.xlsx"
    report_path = out_dir / f"Sync Report {stamp}.xlsx"
    meta = {
        "run_at": datetime.now().isoformat(timespec="seconds"),
        "product_file": str(product_path), "product_format": p_fmt,
        "farmer_file": str(farmer_path), "farmer_sha256": farmer_hash,
        "stock_mode": cfg.get("stock_mode", "packs"),
        "catalogue_rows": len(catalogue), "catalogue_products": len(matcher.families),
        "farmer_rows": len(farmer), "dry_run": dry_run,
    }
    if not dry_run:
        p_wb.save(out_path)
        write_ledger(ledger, {"run_at": meta["run_at"], "farmer_sha256": farmer_hash,
                              "output": str(out_path)})
    write_report(report_path, decisions, issues, meta)
    return RunResult(decisions, issues, out_path, report_path, meta)
