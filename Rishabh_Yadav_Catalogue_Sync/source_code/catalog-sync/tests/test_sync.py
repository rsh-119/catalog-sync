"""End-to-end and unit tests. Run:  pytest -q"""
from pathlib import Path

import openpyxl
import pytest
import yaml

import sys
ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from catalog_sync.excel_io import InputError, load_workbook, to_number  # noqa: E402
from catalog_sync.sync import run  # noqa: E402
from catalog_sync.text import Vocabulary  # noqa: E402

PRODUCTS = ROOT / "sample_data" / "Product Details XL.xls"
FARMER = ROOT / "sample_data" / "Farmer Extract XL.xls"


@pytest.fixture
def cfg():
    return yaml.safe_load((ROOT / "config.yaml").read_text(encoding="utf-8"))


def make_extract(path, rows, headers=None, title_rows=0):
    headers = headers or ["Product name", "Product Category", "Ordered Quantity", "Delivered Qnty",
                          "Unit", "Cost Price", "Pack Size", "Count of Pack", "Sale Price", "MRP"]
    wb = openpyxl.Workbook()
    ws = wb.active
    for _ in range(title_rows):
        ws.append(["Farmer delivery extract - week 49"])
    ws.append(headers)
    for r in rows:
        ws.append(r)
    wb.save(path)
    return path


def by_name(res):
    return {d.farmer.name: d for d in res.decisions}


# ------------------------------------------------------------------ real data
def test_assignment_files(tmp_path, cfg):
    res = run(PRODUCTS, FARMER, tmp_path, cfg)
    d = by_name(res)
    assert d["Palak"].status == "UPDATED" and d["Palak"].target.row == 89
    assert d["Yellow Capsicum"].target.row == 517          # 250 g variant, not 500 g
    assert d["Yellow Capsicum"].stock_add == 8              # 2 kg / 0.25 kg
    assert d["Raw Banana"].target.row == 527
    assert d["Papaya"].target.row == 522                    # 1 kg vs "950-1050 gm" piece
    assert d["Rose Apple"].status == "REVIEW"               # no 250 g variant exists
    for name in ["Cauliflower, 1 pc", "Lettuce Green", "Mint Leaves", "Beetroot Ooty"]:
        assert d[name].status == "UNMATCHED", name

    ws = openpyxl.load_workbook(res.output_path).active
    assert ws.cell(89, 7).value == 990 + 45
    assert (ws.cell(517, 5).value, ws.cell(517, 6).value, ws.cell(517, 7).value) == (55, 55, 8)
    assert (ws.cell(527, 5).value, ws.cell(527, 6).value, ws.cell(527, 7).value) == (21, 25, 5)


def test_other_cells_untouched(tmp_path, cfg):
    res = run(PRODUCTS, FARMER, tmp_path, cfg)
    a = load_workbook(PRODUCTS)[0].active
    b = openpyxl.load_workbook(res.output_path).active
    touched = {(d.target.row, c) for d in res.decisions if d.status == "UPDATED" for c in (5, 6, 7)}
    for r in range(1, a.max_row + 1):
        for c in range(1, a.max_column + 1):
            if (r, c) not in touched:
                assert a.cell(r, c).value == b.cell(r, c).value, (r, c)


def test_rerun_same_extract_is_blocked(tmp_path, cfg):
    run(PRODUCTS, FARMER, tmp_path, cfg)
    with pytest.raises(InputError, match="already applied"):
        run(PRODUCTS, FARMER, tmp_path, cfg)


# ---------------------------------------------------------- messy synthetic data
def test_messy_extract(tmp_path, cfg):
    rows = [
        ["capsicum yelow", "Veg", 1, 1, "KG", 0, 0.5, None, 120, 130],      # typo + word order + 500 g
        ["Spinach (Palak)", "Leafy", 10, 10, "Bundle", 0, 1, None, 28, 30],  # bilingual
        ["papita", "Fruit", 2, 2, "kg", 0, 1, None, "₹ 60", "65"],        # Hindi name, text prices
        ["Banana raw", "Veg", 3, 3, "Piece", 0, 1, None, 22, 25],           # reordered
        ["Capsicum", "Veg", 1, 1, "kg", 0, 0.25, None, 60, 65],             # red or yellow?
        ["Red Capsicum", "Veg", 1, 1, "kg", 0, 0.25, None, 70, 65],         # sale > MRP
        ["Drumstick", "Veg", 1, None, "kg", 0, 0.25, None, 40, 40],         # delivered missing
        ["Yellow Capsicum", "Veg", 1.1, 1.1, "kg", 0, 0.25, None, 55, 55],  # 4.4 packs
        ["Dragon Fruit", "Fruit", 2, 2, "kg", 0, 0.5, None, 90, 100],       # new product
        [None, None, None, None, None, None, None, None, None, None],     # blank row
    ]
    farmer = make_extract(tmp_path / "messy.xlsx", rows, title_rows=2)
    d = by_name(run(PRODUCTS, farmer, tmp_path / "out", cfg))

    assert d["capsicum yelow"].status == "UPDATED" and d["capsicum yelow"].target.row == 518
    assert d["Spinach (Palak)"].target.row == 89
    assert d["papita"].target.row == 522 and d["papita"].farmer.sale == 60
    assert d["Banana raw"].target.row == 527
    assert d["Capsicum"].status == "REVIEW" and "ambiguous" in d["Capsicum"].reason
    assert d["Red Capsicum"].status == "REVIEW" and "higher than MRP" in d["Red Capsicum"].reason
    assert d["Drumstick"].status == "UPDATED" and d["Drumstick"].stock_add is None
    assert d["Yellow Capsicum"].status == "REVIEW" and "whole number" in d["Yellow Capsicum"].reason
    assert d["Dragon Fruit"].status == "UNMATCHED"
    assert len(d) == 9


def test_renamed_headers_and_duplicates(tmp_path, cfg):
    headers = ["Item Name", "Category", "Ordered Qty", "Delivered Quantity", "UOM",
               "Cost", "Pack Size", "Packs", "Selling Price", "MRP Price"]
    rows = [["Palak", "Leafy", 5, 5, "Bundle", 0, 1, None, 29, 30],
            ["palak ", "Leafy", 4, 4, "Bundle", 0, 1, None, 29, 30]]
    farmer = make_extract(tmp_path / "dup.xlsx", rows, headers=headers)
    res = run(PRODUCTS, farmer, tmp_path / "out", cfg)
    assert all(d.status == "UPDATED" for d in res.decisions)
    ws = openpyxl.load_workbook(res.output_path).active
    assert ws.cell(89, 7).value == 990 + 9


def test_conflicting_duplicate_prices_go_to_review(tmp_path, cfg):
    rows = [["Palak", "Leafy", 5, 5, "Bundle", 0, 1, None, 29, 30],
            ["Palak", "Leafy", 4, 4, "Bundle", 0, 1, None, 25, 30]]
    res = run(PRODUCTS, make_extract(tmp_path / "c.xlsx", rows), tmp_path / "out", cfg)
    assert all(d.status == "REVIEW" for d in res.decisions)


def test_override_resolves_review(tmp_path, cfg):
    cfg["overrides"] = {"Rose Apple": 22000, "Mint Leaves": "SKIP"}
    d = by_name(run(PRODUCTS, FARMER, tmp_path, cfg))
    assert d["Rose Apple"].status == "UPDATED"
    assert d["Rose Apple"].stock_add == 4            # 2 kg into 500 g packs
    assert d["Rose Apple"].apply_prices is False     # 250 g price not applied to 500 g pack
    assert d["Mint Leaves"].status == "SKIPPED"


# ------------------------------------------------------------------ unit tests
def test_to_number():
    assert to_number("₹ 1,200") == 1200
    assert to_number(" 55.0 ") == 55
    assert to_number("NA") is None and to_number("=D2/G2") is None and to_number(None) is None


def test_tokens(cfg):
    v = Vocabulary.from_config(cfg)
    assert [c for c, _ in v.tokens("Palak / Spinach - Natural")] == ["spinach"]
    assert [c for c, _ in v.tokens("Shimla Mirch 250gm")] == ["capsicum"]
    assert [c for c, _ in v.tokens("Mint Leaves (पुदीना)")] == ["mint", "leaf"]
