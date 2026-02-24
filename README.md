# Data Engineering Price Matching Toolkit

This project standardizes product catalogs from multiple supermarkets and matches them against a base catalog (`zahran`) to compare prices.

## What This Project Does

- Standardizes product data:
  - Extracts and standardizes `Brand`
  - Extracts and standardizes `Standard_Size`
  - Creates `Name_Stripped` (name with brand/size removed)
- Matches products across sources using:
  - `brand_std` + `size_std` (exact)
  - fuzzy name matching on normalized names
  - barcode exact match (priority)
- Exports a price comparison workbook with review and unmatched sheets
- Optionally enriches output with `No_` from `all_item_details.parquet` by matching barcodes to parquet `No_ 2`

## Main Files

- `standardize_instashop.py`
  - Standardizes a raw source file and creates `_std.xlsx`
- `match_prices.py`
  - Matches all configured sources to the base source (`zahran`)
  - Writes `matched_prices.xlsx`
- `all_item_details.parquet`
  - Used to map `barcode -> No_` (barcode comes from parquet column `No_ 2`)
- `data_sources/`
  - Source and standardized files used by `match_prices.py`

## Expected Standardized Columns

Each standardized source file should contain (or be mappable to):

- `Name` (or `product_name`)
- `Price` / `price` / `current_price`
- `Brand`
- `Standard_Size`
- `Name_Stripped`
- optional `code` / `barcode`

`match_prices.py` maps these to canonical fields:
- `product_name`
- `price`
- `name_norm` (from `Name_Stripped`)
- `brand_std` (from `Brand`)
- `size_std` (from `Standard_Size`)

## Setup

Install dependencies:

```bash
pip install pandas openpyxl rapidfuzz pyarrow
```

Notes:
- `openpyxl` is used for Excel read/write.
- `rapidfuzz` is used for fuzzy matching.
- `pyarrow` (or `fastparquet`) is needed for `read_parquet`.

## Standardize a Source File

`standardize_instashop.py` currently reads from and writes to the `data_sources/` folder.

Example:

```bash
python standardize_instashop.py --input zahran.xlsx
```

Output:
- `data_sources/zahran_std.xlsx`

Important behavior:
- Barcode/code columns are preserved as strings (to avoid scientific notation or truncation).
- The script currently ignores `--output` and writes `data_sources/<input_name>_std.xlsx`.

## Match Prices Across Sources

Run:

```bash
python match_prices.py
```

`match_prices.py` uses `DEFAULT_CONFIG` inside the file:
- First source is the base (`zahran`)
- All other sources are matched only against the base
- Output is `matched_prices.xlsx`

### Current Matching Logic

1. Barcode exact match first (if barcode exists)
2. Brand + size exact grouping
3. Fuzzy match on `name_norm` using:
   - `rapidfuzz.fuzz.token_set_ratio`
   - `rapidfuzz.fuzz.partial_ratio`
   - final score = `max(...)`
4. One-to-one matching enforced (greedy by highest score)
5. Brandless fallback:
   - if brand is missing, match by `size + fuzzy name` only (against brandless targets)

### Match Status Thresholds

- `MATCH` = score >= 90
- `LIKELY_MATCH` = 85-89
- `REVIEW` = 80-84
- `NO_MATCH` = < 80 (or unmatched)

## Output Workbook (`matched_prices.xlsx`)

### 1) `Matched_Prices`

Contains matched base products with price columns per source:

- `canonical_name`
- `brand_std`
- `size_std`
- `barcode` (from base `zahran`)
- `No_` (looked up from `all_item_details.parquet` using `No_ 2`)
- `price_zahran`
- `price_<other_source>` (one column per configured source)
- `min_price`
- `max_price`
- `price_diff`
- `cheapest_source`
- `match_score`
- `match_status`

### 2) `Needs_Review`

Contains rows with `REVIEW` or `LIKELY_MATCH`:

- source name
- base vs target names side-by-side
- base/target barcode
- base/target `No_`
- score and status
- prices

### 3) `Unmatched`

Contains unmatched products from base and all target sources:

- `source`
- `product_name`
- `brand_std`
- `size_std`
- `price`
- `barcode`
- `No_`

## Configuration (`match_prices.py`)

Edit `DEFAULT_CONFIG` to change:

- `sources`
  - file paths and source names
  - first source is the base source
- `column_mapping`
  - aliases for columns per file format
- `thresholds`
  - match/likely/review cutoffs
- `output_path`
- `items_details_parquet`
- `items_details_mapping`
  - currently uses:
    - barcode = `No_ 2`
    - output ID = `No_`

## Troubleshooting

### `No_` column is blank

This usually means there is no overlap between:
- base file barcode column (e.g. `zahran_std.xlsx[code]`)
- parquet barcode column (`all_item_details.parquet[No_ 2]`)

The lookup logic is exact after normalization (digits only / trimmed formatting). If values are from different barcode systems, `No_` will remain blank.

### Barcode values look changed/scientific notation

Both scripts now preserve barcode/code columns as strings when reading files:
- `standardize_instashop.py`
- `match_prices.py`

## Example Workflow

1. Put raw source files in `data_sources/`
2. Standardize each source:

```bash
python standardize_instashop.py --input zahran.xlsx
python standardize_instashop.py --input sarai.xlsx
python standardize_instashop.py --input seoudi.xlsx
```

3. Update `DEFAULT_CONFIG["sources"]` in `match_prices.py` if needed
4. Run matching:

```bash
python match_prices.py
```

5. Review:
- `matched_prices.xlsx` -> `Matched_Prices`, `Needs_Review`, `Unmatched`

