"""
Match products across multiple price lists using brand + size + fuzzy name.

Run:
    python match_prices.py

Requires: pandas, openpyxl, rapidfuzz
"""

import argparse
import os
import re
from collections import defaultdict
from dataclasses import dataclass
from pathlib import Path
from typing import Dict, List, Optional, Tuple

import pandas as pd
from rapidfuzz import fuzz # type: ignore


# ---------------------- CONFIG ---------------------- #
DEFAULT_CONFIG = {
    "sources": [
        {"name": "zahran", "path": "data_sources/zahran_std.xlsx"},
        {"name": "sarai", "path": "data_sources/sarai_std.xlsx"},
        {"name": "seoudi", "path": "data_sources/seoudi_std.xlsx"},
        {"name": "Fathalla", "path": "data_sources/Fathalla_std.xlsx"},
        {"name": "beit_Elgomla", "path": "data_sources/beit_Elgomla_std.xlsx"},
        {"name": "spinneys", "path": "data_sources/spinneys_std.xlsx"},

    ],
    # map canonical column names to possible variants per source (override per source if needed)
    "column_mapping": {
        "product_name": ["product_name", "Name", "name"],
        "price": ["price", "Price", "current_price"],
        "name_norm": ["name_norm", "Name_Stripped"],
        "brand_std": ["brand_std", "Brand"],
        "size_std": ["size_std", "Standard_Size"],
        "barcode": ["barcode", "Barcode", "code", "Code"],
        "category": ["category", "Category"],
    },
    "thresholds": {
        "match": 90,
        "likely": 85,
        "review": 80,
    },
    "output_path": "matched_prices.xlsx",
    "items_details_parquet": "all_item_details.parquet",
    "items_details_mapping": {
        "barcode": ["No_ 2"],
        "no": ["No_"],
    },
}
# ---------------------------------------------------- #


@dataclass
class Product:
    source: str
    idx: int
    product_name: str
    price: Optional[float]
    name_norm: str
    brand_std: str
    size_std: str
    barcode: Optional[str]
    category: Optional[str]


def find_col(df: pd.DataFrame, aliases: List[str]) -> Optional[str]:
    for a in aliases:
        if a in df.columns:
            return a
    return None


def load_source(source_cfg: Dict, mapping: Dict[str, List[str]]) -> pd.DataFrame:
    path = Path(source_cfg["path"])
    name = source_cfg["name"]
    if not path.exists():
        raise FileNotFoundError(f"Source file not found: {path}")

    # Read with barcode/code columns preserved as strings to avoid scientific notation or truncation
    if path.suffix.lower() in {".xlsx", ".xls"}:
        header = pd.read_excel(path, nrows=0)
    else:
        header = pd.read_csv(path, nrows=0)
    dtype: Dict[str, str] = {}
    for col in header.columns:
        if str(col).lower() in {"code", "barcode", "bar_code", "ean", "gtin"}:
            dtype[col] = "string"
    if path.suffix.lower() in {".xlsx", ".xls"}:
        df = pd.read_excel(path, dtype=dtype if dtype else None)
    else:
        df = pd.read_csv(path, dtype=dtype if dtype else None) # type: ignore

    cols = {}
    for key, aliases in mapping.items():
        col = find_col(df, aliases)
        if col:
            cols[key] = col
    required = ["product_name", "price", "name_norm", "brand_std", "size_std"]
    missing = [r for r in required if r not in cols]
    if missing:
        raise ValueError(f"Missing required columns in {name}: {missing}")

    df = df.rename(columns={v: k for k, v in cols.items()})
    df["source"] = name
    if "barcode" not in df.columns:
        df["barcode"] = pd.NA
    if "category" not in df.columns:
        df["category"] = pd.NA
    df["barcode_norm"] = df["barcode"].apply(normalize_barcode)
    # Normalize core text fields to safe strings
    df["name_norm"] = df["name_norm"].fillna("").astype(str).str.strip().str.lower()
    df["brand_std"] = df["brand_std"].fillna("").astype(str).str.strip().str.lower()
    df["size_std"] = df["size_std"].fillna("").astype(str).str.strip().str.lower()
    selected = [
        "source",
        "product_name",
        "price",
        "name_norm",
        "brand_std",
        "size_std",
        "barcode",
        "barcode_norm",
        "category",
    ]
    return df[selected]


def coerce_price(x) -> Optional[float]:
    if pd.isna(x):
        return None
    try:
        return float(x)
    except Exception:
        try:
            return float(str(x).replace(",", "").strip())
        except Exception:
            return None


def normalize_str(x: Optional[str]) -> str:
    if pd.isna(x):
        return ""
    s = str(x).strip().lower()
    if s in {"", "nan", "<na>", "na", "none"}:
        return ""
    return s


def normalize_barcode(value: Optional[str]) -> str:
    if pd.isna(value):
        return ""
    s = str(value).strip()
    if not s:
        return ""
    # handle numeric-like strings (e.g., "12345.0")
    if re.fullmatch(r"\d+\.0+", s):
        s = s.split(".")[0]
    s = s.replace(" ", "")
    digits = re.sub(r"\D+", "", s)
    return digits if digits else s.lower()


def load_items_details(path: str, mapping: Dict[str, List[str]]) -> Dict[str, str]:
    parquet_path = Path(path)
    if not parquet_path.exists():
        print(f"Warning: items details parquet not found: {parquet_path}")
        return {}
    df = pd.read_parquet(parquet_path)
    barcode_col = find_col(df, mapping["barcode"])
    no_col = find_col(df, mapping["no"])
    if not barcode_col or not no_col:
        print("Warning: items details parquet missing barcode/No_ columns")
        return {}
    df = df[[barcode_col, no_col]].dropna(subset=[barcode_col])
    df["barcode_norm"] = df[barcode_col].apply(normalize_barcode)
    df = df[df["barcode_norm"] != ""]
    df = df.drop_duplicates(subset=["barcode_norm"])
    return dict(zip(df["barcode_norm"], df[no_col].astype(str)))




def status_from_score(score: Optional[float], thresholds: Dict[str, int]) -> str:
    if score is None:
        return "NO_MATCH"
    if score >= thresholds["match"]:
        return "MATCH"
    if score >= thresholds["likely"]:
        return "LIKELY_MATCH"
    if score >= thresholds["review"]:
        return "REVIEW"
    return "NO_MATCH"


def compute_score(a: str, b: str) -> float:
    return max(fuzz.token_set_ratio(a, b), fuzz.partial_ratio(a, b))


def greedy_match(
    base_df: pd.DataFrame,
    target_df: pd.DataFrame,
    thresholds: Dict[str, int],
) -> Tuple[List[Dict], set, set]:
    """Return list of match records, unmatched base idx, unmatched target idx."""
    # Pre-filter groups by brand+size and size-only (for brandless rows)
    target_groups = defaultdict(list)
    target_groups_nobrand = defaultdict(list)
    for _, row in target_df.iterrows():
        key = (normalize_str(row["brand_std"]), normalize_str(row["size_std"]))
        target_groups[key].append(row)
        if key[0] == "" and key[1]:
            target_groups_nobrand[key[1]].append(row)

    matched_base = set()
    matched_target = set()
    pairs: List[Tuple[int, int, float, str]] = []

    # Barcode-first exact match regardless of brand/size
    target_barcode = {}
    for _, row in target_df.iterrows():
        bc = normalize_str(row.get("barcode")) if "barcode" in row else ""
        if bc:
            target_barcode.setdefault(bc, []).append(row)

    for _, brow in base_df.iterrows():
        bidx = brow["__idx"]
        bbc = normalize_str(brow.get("barcode")) if "barcode" in brow else ""
        if not bbc:
            continue
        if bbc in target_barcode:
            for trow in target_barcode[bbc]:
                tidx = trow["__idx"]
                score = 100.0
                pairs.append((bidx, tidx, score, "barcode"))

    # Brand+size + fuzzy name, with brandless fallback (size + name)
    for _, brow in base_df.iterrows():
        bidx = brow["__idx"]
        bbrand = normalize_str(brow["brand_std"])
        bsize = normalize_str(brow["size_std"])
        if not bsize:
            continue  # size is mandatory

        if bbrand:
            key = (bbrand, bsize)
            candidates = target_groups.get(key, [])
            for trow in candidates:
                tidx = trow["__idx"]
                score = compute_score(brow["name_norm"], trow["name_norm"])
                if score >= thresholds["review"]:  # only keep reasonable candidates
                    pairs.append((bidx, tidx, score, "fuzzy"))
        else:
            # brandless: match only against brandless targets with same size
            candidates = target_groups_nobrand.get(bsize, [])
            for trow in candidates:
                tidx = trow["__idx"]
                score = compute_score(brow["name_norm"], trow["name_norm"])
                if score >= thresholds["review"]:
                    pairs.append((bidx, tidx, score, "fuzzy_nobrand"))

    # Greedy assignment by score desc
    pairs.sort(key=lambda x: x[2], reverse=True)
    matches = []
    for bidx, tidx, score, mtype in pairs:
        if bidx in matched_base or tidx in matched_target:
            continue
        matched_base.add(bidx)
        matched_target.add(tidx)
        matches.append(
            {
                "base_idx": bidx,
                "target_idx": tidx,
                "score": score,
                "match_type": mtype,
                "status": status_from_score(score, thresholds),
            }
        )

    unmatched_base = set(base_df["__idx"]) - matched_base
    unmatched_target = set(target_df["__idx"]) - matched_target
    return matches, unmatched_base, unmatched_target


def build_wide(
    base_df: pd.DataFrame,
    sources: List[str],
    match_map: Dict[str, Dict[int, Dict]],
    target_frames: Dict[str, pd.DataFrame],
    thresholds: Dict[str, int],
    barcode_to_no: Dict[str, str],
) -> pd.DataFrame:
    rows = []
    for _, brow in base_df.iterrows():
        base_idx = brow["__idx"]
        price_cols = {f"price_{sources[0]}": brow["price"]}
        score_list = []
        names = [brow["product_name"]]
        base_barcode = brow.get("barcode")
        base_no = barcode_to_no.get(brow.get("barcode_norm", ""), None)
        for src in sources[1:]:
            match = match_map[src].get(base_idx)
            if match:
                tdf = target_frames[src]
                trow = tdf.loc[tdf["__idx"] == match["target_idx"]].iloc[0]
                price_cols[f"price_{src}"] = trow["price"]
                score_list.append(match["score"])
                names.append(trow["product_name"])
            else:
                price_cols[f"price_{src}"] = None
        if not score_list:
            continue  # only include matched rows in wide sheet
        canonical_name = max(names, key=len)
        prices = [v for v in price_cols.values() if v is not None]
        min_price = min(prices) if prices else None
        max_price = max(prices) if prices else None
        price_diff = (max_price - min_price) if prices and len(prices) > 1 else None # type: ignore
        cheapest_source = None
        if prices:
            for k, v in price_cols.items():
                if v == min_price:
                    cheapest_source = k.replace("price_", "")
                    break
        row = {
            "canonical_name": canonical_name,
            "brand_std": brow["brand_std"],
            "size_std": brow["size_std"],
            "barcode": base_barcode,
            "No_": base_no,
            **price_cols,
            "min_price": min_price,
            "max_price": max_price,
            "price_diff": price_diff,
            "cheapest_source": cheapest_source,
            "match_score": max(score_list),
            "match_status": status_from_score(max(score_list), thresholds),
        }
        rows.append(row)
    return pd.DataFrame(rows)


def build_review(
    matches_per_src: Dict[str, List[Dict]],
    base_df: pd.DataFrame,
    target_frames: Dict[str, pd.DataFrame],
    barcode_to_no: Dict[str, str],
) -> pd.DataFrame:
    rows = []
    for src, matches in matches_per_src.items():
        for m in matches:
            if m["status"] in {"REVIEW", "LIKELY_MATCH"}:
                brow = base_df.loc[base_df["__idx"] == m["base_idx"]].iloc[0]
                trow = target_frames[src].loc[target_frames[src]["__idx"] == m["target_idx"]].iloc[0]
                rows.append(
                    {
                        "source": src,
                        "base_name": brow["product_name"],
                        "base_barcode": brow.get("barcode"),
                        "base_No_": barcode_to_no.get(brow.get("barcode_norm", ""), None),
                        "target_name": trow["product_name"],
                        "target_barcode": trow.get("barcode"),
                        "target_No_": barcode_to_no.get(trow.get("barcode_norm", ""), None),
                        "brand_std": brow["brand_std"],
                        "size_std": brow["size_std"],
                        "score": m["score"],
                        "status": m["status"],
                        "price_base": brow["price"],
                        "price_target": trow["price"],
                    }
                )
    return pd.DataFrame(rows)


def build_unmatched(
    base_df: pd.DataFrame,
    unmatched_base: set,
    unmatched_targets: Dict[str, set],
    target_frames: Dict[str, pd.DataFrame],
    sources: List[str],
    barcode_to_no: Dict[str, str],
) -> pd.DataFrame:
    rows = []
    for idx in unmatched_base:
        brow = base_df.loc[base_df["__idx"] == idx].iloc[0]
        rows.append(
            {
                "source": sources[0],
                "product_name": brow["product_name"],
                "brand_std": brow["brand_std"],
                "size_std": brow["size_std"],
                "price": brow["price"],
                "barcode": brow.get("barcode"),
                "No_": barcode_to_no.get(brow.get("barcode_norm", ""), None),
            }
        )
    for src, idx_set in unmatched_targets.items():
        for idx in idx_set:
            trow = target_frames[src].loc[target_frames[src]["__idx"] == idx].iloc[0]
            rows.append(
                {
                    "source": src,
                    "product_name": trow["product_name"],
                    "brand_std": trow["brand_std"],
                    "size_std": trow["size_std"],
                    "price": trow["price"],
                    "barcode": trow.get("barcode"),
                    "No_": barcode_to_no.get(trow.get("barcode_norm", ""), None),
                }
            )
    return pd.DataFrame(rows)


def main():
    parser = argparse.ArgumentParser(description="Match products across price lists using brand+size+fuzzy name.")
    parser.add_argument("--config", help="Path to JSON config (optional).")
    args = parser.parse_args()

    cfg = DEFAULT_CONFIG.copy()
    if args.config:
        import json

        with open(args.config) as f:
            user_cfg = json.load(f)
        cfg.update(user_cfg)

    sources = cfg["sources"]
    if len(sources) < 2:
        raise ValueError("Provide at least two sources")
    thresholds = cfg["thresholds"]
    mapping = cfg["column_mapping"]
    items_details_path = cfg.get("items_details_parquet", "")
    items_details_mapping = cfg.get("items_details_mapping", {})

    # Load sources
    data_frames: Dict[str, pd.DataFrame] = {}
    for src in sources:
        df = load_source(src, mapping)
        df["price"] = df["price"].apply(coerce_price)
        df["__idx"] = range(len(df))
        data_frames[src["name"]] = df
        print(f"Loaded {src['name']}: {len(df)} rows")

    base_name = sources[0]["name"]
    base_df = data_frames[base_name]

    barcode_to_no = {}
    if items_details_path and items_details_mapping.get("barcode") and items_details_mapping.get("no"):
        barcode_to_no = load_items_details(items_details_path, items_details_mapping)
        if barcode_to_no:
            print(f"Loaded items details: {len(barcode_to_no)} barcode mappings")
    elif items_details_path:
        print("Warning: items_details_mapping missing barcode/no definitions; skipping No_ lookup.")

    matches_per_src: Dict[str, List[Dict]] = {}
    match_map_per_src: Dict[str, Dict[int, Dict]] = {}
    unmatched_base_global: set = set(base_df["__idx"])
    unmatched_targets: Dict[str, set] = {}

    for src in sources[1:]:
        sname = src["name"]
        target_df = data_frames[sname]
        matches, unmatched_base, unmatched_target = greedy_match(base_df, target_df, thresholds)
        matches_per_src[sname] = matches
        unmatched_targets[sname] = unmatched_target
        unmatched_base_global = unmatched_base_global & unmatched_base  # keep those still unmatched across all
        match_map = {m["base_idx"]: m for m in matches}
        match_map_per_src[sname] = match_map
        status_counts = pd.Series([m["status"] for m in matches]).value_counts()
        print(f"Matches vs {sname}:")
        print(status_counts.to_string())

    # Build outputs
    wide_df = build_wide(
        base_df,
        [s["name"] for s in sources],
        match_map_per_src,
        data_frames,
        thresholds,
        barcode_to_no,
    )
    review_df = build_review(matches_per_src, base_df, data_frames, barcode_to_no)
    unmatched_df = build_unmatched(
        base_df,
        unmatched_base_global,
        unmatched_targets,
        data_frames,
        [s["name"] for s in sources],
        barcode_to_no,
    )

    with pd.ExcelWriter(cfg["output_path"], engine="openpyxl") as writer:
        wide_df.to_excel(writer, sheet_name="Matched_Prices", index=False)
        review_df.to_excel(writer, sheet_name="Needs_Review", index=False)
        unmatched_df.to_excel(writer, sheet_name="Unmatched", index=False)

    print("Done. Output written to", cfg["output_path"])


if __name__ == "__main__":
    main()
