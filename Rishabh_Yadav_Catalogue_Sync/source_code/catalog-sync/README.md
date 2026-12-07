# Catalogue Sync: Farmer Extract → Product Catalogue

An automated, rerunnable tool that updates the product catalogue (`Product Details XL`) from a farmer delivery extract (`Farmer Extract XL`):

| Field | Rule |
|---|---|
| Sale Price (`price`) | overwritten with the extract's **Sale Price** |
| MRP (`mrp_price`) | overwritten with the extract's **MRP** |
| Stock (`stock`) | existing stock **+ delivered quantity** (converted to sellable packs, see §3) |
| Every other cell | left exactly as it was |

It also produces a **Sync Report** that lists every change and every product that needs a person to look at it.

---

## 1. Results on the provided files

| Farmer product | Outcome | Catalogue row (item code) | Why |
|---|---|---|---|
| Palak | ✅ Updated | 89 `Palak / Spinach - Natural` (22004) | Hindi/English synonym, Bundle = Bundle. Stock 990 → 1035 |
| Yellow Capsicum | ✅ Updated | 517 `Yellow Capsicum` **250 g** variant (22014) | Pack size 0.25 kg picks the 250 g row, not the 500 g row. Price 69→55, MRP 70→55, stock 0 → 8 (2 kg = 8 × 250 g packs) |
| Raw Banana | ✅ Updated | 527 `Raw Banana (For Curry)` (22020) | Beats Karpooravalli/Nendran/Banana Flower. Price 25→21, stock 1 → 5 |
| Papaya | ✅ Updated | 522 `Papaya [950-1050 gm]` (22016) | Farmer sells by the kg, catalogue sells by the piece. The ~1 kg piece weight in the variant name confirms the match. Stock 3 → 8 |
| Rose Apple | ⚠️ Manual review | candidates rows 68/69 | Product found, but the farmer's 250 g pack doesn't exist (catalogue has only 500 g and 1 kg) |
| Cauliflower, 1 pc | ❌ Unmatched / new | n/a | Not in catalogue |
| Lettuce Green | ❌ Unmatched / new | n/a | Not in catalogue (only weak "Green …" hits) |
| Mint Leaves | ❌ Unmatched / new | n/a | Not in catalogue (only weak "… Leaves" hits) |
| Beetroot Ooty | ❌ Unmatched / new | n/a | Only "Kanji Drink (Beetroot)" mentions beetroot, which is a 250 ml drink. The weight vs volume check blocks that false match |

Only **7 cells** changed across 814 product rows. The test suite checks this cell by cell.
Data-quality note found: duplicate `item_code` SUDH1750253007448 (rows 616 & 617).

---

## 2. Approach

```
read & validate ──► match product family ──► pick variant by pack size ──► aggregate ──► apply ──► report
```

**Robust reading.** The two `.xls` files are actually `.xlsx` files with the wrong extension. The loader checks the file signature, so real `.xlsx`, mis-named `.xlsx` and legacy `.xls` all work. Header rows are found by alias matching anywhere in the first 15 rows, so renamed columns (`Delivered Quantity`, `Selling Price` …) or title rows above the header don't break it. Rows are keyed by Excel row number because `product_id` is **not unique** in the catalogue.

**Stage 1: product-name matching** (`matcher.py`)
1. *Normalise* (`text.py`): lower-case, remove Hindi script, sizes (`1 pc`, `250gm`) and marketing words (`Natural`, `Organic`, `Day After Delivery`), turn plurals into singular (`leaves → leaf`), and map regional synonyms to one canonical word (`palak → spinach`, `papita → papaya`, `shimla mirch → capsicum`).
2. *Score* every catalogue product with **IDF-weighted concept coverage**: what share of the farmer's words appear in the catalogue name (70 %) and the reverse (30 %). Rare words like *capsicum* or *papaya* count much more than common ones like *green* or *leaf*. Without this, "Mint Leaves" would match "Rosemary Leaves". Per-word fuzzy matching (rapidfuzz ≥ 85) absorbs spelling mistakes (`capsicum yelow`). Word order doesn't matter.
3. *Decide*: auto-accept only if score ≥ 0.80 **and** the best product beats the runner-up by ≥ 0.08. A close runner-up goes to review as ambiguous (e.g. plain "Capsicum": red or yellow?). A score below 0.55 means unmatched.

**Stage 2: variant (pack-size) resolution.** The catalogue often has several rows per product (250 g / 500 g / 1 kg). The farmer's pack size is converted to a base unit (g / ml / count) and compared against each variant (±10 %). For items sold by the piece, the approximate weight in the variant name (`950 - 1050 gm`) is used. Weight vs volume is treated as a hard mismatch, which blocks food ↔ drink false positives.

**Safety rules** (anything doubtful is reported, never guessed):
- Sale Price > MRP, negative or zero price or quantity, or a missing product name → manual review, nothing applied.
- Missing Sale Price / MRP → that field keeps its old value. Missing Delivered → stock unchanged. All of these are logged.
- Delivery that doesn't divide into whole packs (1.1 kg into 250 g packs) → review.
- Several extract rows for the same item → stock is summed. If their prices disagree → review.
- Numbers written as text (`"₹ 1,200"`, `" 55.0 "`) are parsed. Excel formulas (`=D2/G2`) are recomputed rather than trusted.
- **Re-run protection:** a ledger (`output/.sync_ledger.json`) stores a SHA-256 hash of each applied extract. Applying the same extract twice would double the stock, so the tool refuses unless `--force` is passed.
- The input files are never modified. Output goes to a new file, and changed cells are highlighted light yellow (`--no-highlight` turns this off).

## 3. Assumption about stock

Catalogue stock counts **sellable packs** (each row is one pack size). Delivered quantity is in the farmer's unit (kg/piece/bundle). So by default the tool adds `Delivered ÷ Pack Size`, which is the extract's own *Count of Pack* column. For example, 2 kg of yellow capsicum in 0.25 kg packs adds 8 to the 250 g row's stock. For items where pack size = 1, this equals the delivered quantity. To add the raw Delivered Qnty instead, use `--stock-mode delivered` or set `stock_mode: delivered` in `config.yaml`.

## 4. Tools used

Python 3.10+, **openpyxl** (reads and writes Excel in place so formatting is kept), **rapidfuzz** (fast string similarity), **PyYAML** (configuration), **xlrd** (only for true legacy `.xls`), **pytest** (tests).

## 5. How to run

```bash
pip install -r requirements.txt

python sync_catalogue.py \
    --products "sample_data/Product Details XL.xls" \
    --farmer   "sample_data/Farmer Extract XL.xls" \
    --out output/
```

Outputs in `output/`:
- `Product Details XL - Updated.xlsx`: the updated catalogue
- `Sync Report <timestamp>.xlsx`: sheets **Summary · Updated** (old → new for every change) **· Manual Review** (reason + top candidates with their rows and item codes) **· Unmatched-Additional** (new products) **· Data Issues**

Options: `--dry-run` (report only), `--stock-mode packs|delivered`, `--no-highlight`, `--force`, `--config other.yaml`, `-v`.
Exit code is `0` when everything was applied, `1` when some rows need review, and `2` for input errors. This makes the tool easy to schedule (cron, Task Scheduler or CI).

**Weekly use:** drop in the new extract and run the same command. To settle a review item, add one line under `overrides:` in `config.yaml` (for example `"Rose Apple": 22000` or `"Mint Leaves": SKIP`) and re-run with `--force` on a fresh copy of the catalogue. New regional names or column headers are also config edits, not code changes.

**Tests:** `pytest -q` runs 9 tests. They cover the real files, an untouched-cells check, the re-run guard, and a messy synthetic extract with typos, word reordering, Hindi names, ₹-text prices, renamed headers, title rows, duplicates, sale price above MRP, missing values, fractional packs and new products.

## 6. Project layout

```
sync_catalogue.py        CLI entry point
config.yaml              column aliases, thresholds, synonyms, stopwords, overrides
catalog_sync/
  excel_io.py            format detection, header discovery, number parsing
  text.py                normalisation, synonyms, tokenisation
  units.py               unit conversion & pack-size comparison
  matcher.py             two-stage product + variant matcher
  sync.py                validation, decisions, aggregation, apply, ledger
  report.py              audit report workbook
tests/test_sync.py
sample_data/             the two provided input files
output/                  generated results
```

## 7. Possible extensions

Embedding-based similarity as a third signal for names with no shared words (e.g. "Lettuce" ↔ "Salad Patta" without a synonym entry). Learning `overrides` automatically from reviewer decisions. A small web UI for the review queue. Writing straight to the store's database or API instead of Excel.
