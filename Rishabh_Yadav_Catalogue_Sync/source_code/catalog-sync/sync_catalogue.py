#!/usr/bin/env python3
"""Update a product catalogue Excel from a farmer delivery extract.

Usage:
    python sync_catalogue.py --products "Product Details XL.xls" \
                             --farmer "Farmer Extract XL.xls" --out output/

Run with --help for all options.
"""
from __future__ import annotations

import argparse
import logging
import sys
from pathlib import Path

import yaml

sys.path.insert(0, str(Path(__file__).resolve().parent))
from catalog_sync.excel_io import InputError
from catalog_sync.sync import run


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--products", required=True, type=Path, help="Product catalogue workbook")
    ap.add_argument("--farmer", required=True, type=Path, help="Farmer extract workbook")
    ap.add_argument("--out", default=Path("output"), type=Path, help="Output folder (default: output/)")
    ap.add_argument("--config", default=Path(__file__).with_name("config.yaml"), type=Path)
    ap.add_argument("--stock-mode", choices=["packs", "delivered"],
                    help="Override config: add packs (Delivered/Pack Size) or raw Delivered Qnty")
    ap.add_argument("--no-highlight", action="store_true", help="Do not colour updated cells")
    ap.add_argument("--dry-run", action="store_true", help="Only write the report, not the product file")
    ap.add_argument("--force", action="store_true", help="Allow re-applying an extract already processed")
    ap.add_argument("-v", "--verbose", action="store_true")
    a = ap.parse_args(argv)

    logging.basicConfig(level=logging.DEBUG if a.verbose else logging.INFO,
                        format="%(levelname)s %(message)s")
    try:
        cfg = yaml.safe_load(a.config.read_text(encoding="utf-8"))
        if a.stock_mode:
            cfg["stock_mode"] = a.stock_mode
        if a.no_highlight:
            cfg["highlight_changes"] = False
        for p in (a.products, a.farmer):
            if not p.exists():
                raise InputError(f"File not found: {p}")
        res = run(a.products, a.farmer, a.out, cfg, force=a.force, dry_run=a.dry_run)
    except InputError as e:
        logging.error(str(e))
        return 2

    counts = {}
    for d in res.decisions:
        counts[d.status] = counts.get(d.status, 0) + 1
    print("\nResult per farmer row:")
    for d in res.decisions:
        tgt = f" -> row {d.target.row} {d.target.label}" if d.target and d.status == "UPDATED" else ""
        print(f"  [{d.status:9}] {d.farmer.name}{tgt}  ({d.reason})")
    print("\nTotals:", ", ".join(f"{k}={v}" for k, v in sorted(counts.items())))
    if not a.dry_run:
        print(f"Updated catalogue : {res.output_path}")
    print(f"Sync report       : {res.report_path}")
    return 1 if counts.get("REVIEW") or counts.get("INVALID") else 0


if __name__ == "__main__":
    sys.exit(main())
