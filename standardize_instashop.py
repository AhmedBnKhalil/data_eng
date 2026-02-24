import argparse
import re
import unicodedata
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Dict, Iterable, List, Optional, Sequence, Tuple

import pandas as pd
"""
run: python standardize_instashop.py --input ****.xlsx
"""
# Canonical brand names with their common variations.
BRAND_ALIASES: Dict[str, List[str]] = {
    "Abu Auf": ["abou auf", "abu auf"],
    "Afia": ["afia"],
    "Al Doha": ["al doha", "aldoha", "el doha", "al do7a"],
    "Almarai": ["al marai", "almara3i", "el marai", "almarai"],
    "Alreef": ["al reef", "alreef", "el reef"],
    "Amstel": ["amstel"],
    "Aquafina": ["aquafina"],
    "Ariel": ["ariel"],
    "Atyab": ["atyab"],
    "Aunty": ["aunty"],
    "Axe": ["axe"],
    "Avanti": ["avanti"],
    "Basma": ["basma"],
    "Biscato": ["biscato"],
    "Cadbury": ["cadbury"],
    "Carefree": ["carefree"],
    "Chipsy": ["chipsi", "chipsy"],
    "Coca Cola": ["coca cola", "coca-cola", "coke"],
    "Corona": ["corona"],
    "Crystal": ["crystal"],
    "Danette": ["danette"],
    "Dasani": ["dasani"],
    "Dina Farms": ["dina farm", "dina farms", "dinafarm"],
    "Domty": ["domti", "domty"],
    "Downy": ["downy"],
    "Dreem": ["dreem"],
    "El Arosa": ["al arosa", "arosa", "el arosa"],
    "El Bawadi": ["al bawadi", "bawadi", "el bawadi"],
    "El Maleka": ["al maleka", "el maleka", "maleka"],
    "Elano": ["elano"],
    "Fairy": ["fairy"],
    "Familia": ["familia"],
    "Farm Frites": ["farm frites", "farmfrites"],
    "Ferrero": ["ferrero"],
    "Feba": ["feba"],
    "Fayrouz": ["fayrouz"],
    "Fine": ["fine"],
    "Frico": ["frico"],
    "Galaxy": ["galaxy"],
    "Gillette": ["gillette"],
    "Good France": ["good france"],
    "Halwani Bros": [
        "halawany",
        "halwani",
        "halwani bros",
        "halwani brothers",
        "halwany",
    ],
    "Heinz": ["heinz", "hienz"],
    "Healthy": ["healthy"],
    "Imtenan": ["imtenan"],
    "Indomie": ["indomie"],
    "Italiano": ["italiano"],
    "Juhayna": ["johayna", "juhaina", "juhayna"],
    "Katilo": ["katilo"],
    "Kinder": ["kinder"],
    "Kiri": ["kiri"],
    "Knorr": ["knorr"],
    "Koki": ["koki"],
    "L'Oreal": ["l oreal", "l'oreal", "loreal"],
    "Labanita": ["labanita"],
    "Lamar": ["lamar"],
    "Lipton": ["lipton"],
    "M&M's": ["m&m's", "m&m s"],
    "Mainz": ["mainz"],
    "Maltesers": ["maltesers"],
    "Mars": ["mars"],
    "McVitie's": ["mcvitie's", "mcvities"],
    "Mega": ["mega"],
    "Molped": ["molped"],
    "Molto": ["molto"],
    "Moussy": ["moussy"],
    "Nestle": ["nestle"],
    "Nescafe": ["nes cafe", "nescafe"],
    "Nido": ["nido"],
    "Nutella": ["nutella"],
    "Pampers": ["pampers"],
    "Papia": ["papia"],
    "Pepsi": ["pepsi"],
    "Persil": ["persil"],
    "Pledge": ["pledge"],
    "Pril": ["pril"],
    "Pringles": ["pringles"],
    "Puvana": ["puvana"],
    "Qaleya": ["qaleya"],
    "Raid": ["raid"],
    "Red Bull": ["red bull", "redbull"],
    "Regina": ["regina"],
    "Rich": ["rich"],
    "Signal": ["signal"],
    "Schweppes": ["schweppes"],
    "Snickers": ["snickers"],
    "Sofy": ["sofy"],
    "Sun Top": ["sun top", "suntop"],
    "Sunshine": ["sunshine"],
    "Temmy's": ["temmy's", "temmys"],
    "Tide": ["tide"],
    "Tiger": ["tiger"],
    "Todo": ["todo"],
    "Twix": ["twix"],
    "Ulker": ["ulker"],
    "Vitrac": ["vitrac"],
    "Wadi": ["wadi"],
    "Zeina": ["zeina"],
    "7up": ["7 up", "7up"],
}

# Words that usually indicate unbranded or fresh items.
GENERIC_LEADING_WORDS = {
    "apple",
    "apples",
    "avocado",
    "banana",
    "bananas",
    "beef",
    "broccoli",
    "cabbage",
    "capsicum",
    "capsicums",
    "carrot",
    "carrots",
    "cauliflower",
    "chicken",
    "coriander",
    "cucumber",
    "cucumbers",
    "eggplant",
    "fresh",
    "garlic",
    "ginger",
    "grape",
    "grapes",
    "guava",
    "guavas",
    "kiwi",
    "kiwis",
    "lemon",
    "lemons",
    "lettuce",
    "mango",
    "medium",
    "melon",
    "mint",
    "mixed",
    "mix",
    "okra",
    "olive",
    "olives",
    "onion",
    "onions",
    "orange",
    "oranges",
    "parsley",
    "pepper",
    "peppers",
    "potato",
    "potatoes",
    "raw",
    "spinach",
    "strawberry",
    "tomato",
    "tomatoes",
    "watermelon",
}

# Words that are part of two-word brand names.
BRAND_JOINERS = {"bros", "brothers", "farms", "frites", "top", "auf"}

UNIT_NORMALIZATION = {
    "g": "g",
    "gr": "g",
    "gm": "g",
    "gram": "g",
    "grams": "g",
    "gms": "g",
    "kg": "kg",
    "kgs": "kg",
    "kilogram": "kg",
    "kilograms": "kg",
    "l": "L",
    "lt": "L",
    "ltr": "L",
    "ltrs": "L",
    "liter": "L",
    "liters": "L",
    "litre": "L",
    "litres": "L",
    "ml": "ml",
    "milliliter": "ml",
    "milliliters": "ml",
    "millilitre": "ml",
    "millilitres": "ml",
    "oz": "oz",
    "ounce": "oz",
    "ounces": "oz",
    "lb": "lb",
    "lbs": "lb",
    "pc": "pcs",
    "pcs": "pcs",
    "piece": "pcs",
    "pieces": "pcs",
    "pod": "pods",
    "pods": "pods",
    "pack": "pack",
    "tissue": "tissues",
    "tissues": "tissues",
}
UNIT_SYNONYMS = {
    "g": ["g", "gr", "gm", "gram", "grams"],
    "kg": ["kg", "kilo", "kilos", "kilogram", "kilograms"],
    "l": ["l", "liter", "liters", "litre", "litres", "ltr"],
    "ml": ["ml", "milliliter", "milliliters", "millilitre", "millilitres"],
    "oz": ["oz", "ounce", "ounces"],
    "lb": ["lb", "lbs", "pound", "pounds"],
    "pcs": ["pcs", "pc", "piece", "pieces"],
    "pack": ["pack", "packs"],
    "tissues": ["tissue", "tissues"],
    "pods": ["pod", "pods"],
}
GENERIC_UNITS_PATTERN = "|".join(
    sorted({syn for synonyms in UNIT_SYNONYMS.values() for syn in synonyms}, key=len, reverse=True)
)

MULTIPACK_RE = re.compile(
    r"(?P<count>\d+(?:\.\d+)?)\s*[x\u00d7]\s*(?P<size>\d+(?:\.\d+)?)\s*(?P<unit>[a-zA-Z]+)"
)
SINGLE_SIZE_RE = re.compile(r"(?P<size>\d+(?:\.\d+)?)\s*(?P<unit>[a-zA-Z]+)")


def normalize_text(text: str) -> str:
    normalized = unicodedata.normalize("NFKD", text)
    normalized = "".join(ch for ch in normalized if not unicodedata.combining(ch))
    normalized = normalized.lower()
    normalized = re.sub(r"[^0-9a-z\s]", " ", normalized)
    normalized = re.sub(r"\s+", " ", normalized)
    return normalized.strip()


def build_brand_lookup() -> Tuple[List[Tuple[re.Pattern[str], str]], Dict[str, str]]:
    patterns: List[Tuple[re.Pattern[str], str]] = []
    normalized_lookup: Dict[str, str] = {}
    for canonical, aliases in BRAND_ALIASES.items():
        options = set(aliases + [canonical])
        for alias in options:
            normalized_alias = normalize_text(alias)
            normalized_lookup[normalized_alias] = canonical
            patterns.append(
                (re.compile(rf"\b{re.escape(normalized_alias)}\b"), canonical)
            )
    patterns.sort(key=lambda item: len(item[0].pattern), reverse=True)
    return patterns, normalized_lookup


def parse_decimal(value: str) -> Optional[Decimal]:
    try:
        return Decimal(str(value))
    except (InvalidOperation, ValueError, TypeError):
        return None


def format_decimal(value: Decimal) -> str:
    if value == value.to_integral():
        return str(int(value))
    normalized = value.normalize()
    text = format(normalized, "f").rstrip("0").rstrip(".")
    return text or "0"


def canonical_unit(unit: str) -> Optional[str]:
    cleaned = unit.lower().strip().rstrip(".")
    return UNIT_NORMALIZATION.get(cleaned, cleaned if cleaned else None)


def normalize_value_unit(value: Decimal, unit: str) -> Tuple[Optional[Decimal], str]:
    if unit == "ml" and value >= 1000:
        return value / Decimal(1000), "L"
    if unit == "l":
        return value, "L"
    if unit == "g" and value >= 1000:
        return value / Decimal(1000), "kg"
    return value, unit


def normalize_size_text(raw_size: str) -> Optional[str]:
    if not isinstance(raw_size, str):
        return None
    cleaned = raw_size.strip()
    if not cleaned:
        return None
    cleaned = cleaned.replace("\u00d7", "x")
    cleaned = re.sub(r"(?<=\d)\s*(?=[a-zA-Z])", " ", cleaned)
    cleaned = re.sub(r"(?<=[a-zA-Z])\s*(?=\d)", " ", cleaned)
    cleaned = re.sub(r"\s+", " ", cleaned)
    normalized = cleaned.lower().replace("per pack", "pcs")

    multipack_match = MULTIPACK_RE.match(normalized)
    if multipack_match:
        count = parse_decimal(multipack_match.group("count"))
        inner_value = parse_decimal(multipack_match.group("size"))
        unit = canonical_unit(multipack_match.group("unit"))
        if count is None or inner_value is None or unit is None:
            return cleaned
        inner_value, unit = normalize_value_unit(inner_value, unit)
        inner_value_text = (
            format_decimal(inner_value) if inner_value is not None else multipack_match.group("size")
        )
        return f"{format_decimal(count)} x {inner_value_text} {unit}"

    single_match = SINGLE_SIZE_RE.match(normalized)
    if single_match:
        value = parse_decimal(single_match.group("size"))
        unit = canonical_unit(single_match.group("unit"))
        if value is None or unit is None:
            return cleaned
        value, unit = normalize_value_unit(value, unit)
        return f"{format_decimal(value)} {unit}"

    return cleaned


def extract_brand(
    product_name: str,
    brand_patterns: Sequence[Tuple[re.Pattern[str], str]],
    normalized_lookup: Dict[str, str],
) -> Optional[str]:
    if not isinstance(product_name, str):
        return None
    normalized_name = normalize_text(product_name)
    for pattern, canonical in brand_patterns:
        if pattern.search(normalized_name):
            return canonical

    tokens = product_name.split()
    if not tokens:
        return None
    first_token = tokens[0].strip(",.")
    if normalize_text(first_token) in GENERIC_LEADING_WORDS:
        return None
    candidate_tokens = [first_token]
    first_normalized = normalize_text(first_token)
    if first_normalized in {"al", "el"} and len(tokens) > 1:
        candidate_tokens.append(tokens[1].strip(",."))
    elif len(tokens) > 1 and tokens[1].lower().strip(".,") in BRAND_JOINERS:
        candidate_tokens.append(tokens[1].strip(",."))
    candidate = " ".join(candidate_tokens)
    candidate_key = normalize_text(candidate)
    if candidate_key in normalized_lookup:
        return normalized_lookup[candidate_key]
    if candidate_key.startswith("al ") or candidate_key.startswith("el "):
        parts = candidate.split(maxsplit=1)
        if len(parts) == 2:
            article = "El" if candidate_key.startswith("el ") else "Al"
            return f"{article} {parts[1].title()}"
    return candidate.strip()


def derive_size(unit_value: Optional[str], name_value: Optional[str]) -> Optional[str]:
    size_from_unit = normalize_size_text(unit_value) if unit_value else None
    size_from_name = find_size_in_text(name_value) if name_value else None

    if size_from_unit and size_from_name:
        # Prefer the more informative multipack notation if present in the name.
        if "x" in size_from_name and "x" not in size_from_unit:
            return size_from_name
        return size_from_unit
    return size_from_unit or size_from_name


def find_size_in_text(text: str) -> Optional[str]:
    if not isinstance(text, str):
        return None
    cleaned = text.replace("\u00d7", "x")
    multipack = re.search(
        r"(?P<count>\d+(?:\.\d+)?)\s*[xX\u00d7]\s*(?P<size>\d+(?:\.\d+)?)\s*(?P<unit>[a-zA-Z]+)",
        cleaned,
    )
    if multipack:
        candidate = f"{multipack.group('count')} x {multipack.group('size')} {multipack.group('unit')}"
        return normalize_size_text(candidate)

    UNIT_WORDS = (
        "kg|g|gram|grams|gr|gm|ml|l|liter|litre|ounce|oz|lb|pcs|piece|pieces|pack|tissues|pod|pods|capsule|capsules|tablet|tablets|bottle|bottles|can|cans|jar|jars"
    )
    single = re.search(
        rf"(?P<size>\d+(?:\.\d+)?)\s*(?P<unit>{UNIT_WORDS})\b", cleaned, flags=re.IGNORECASE
    )
    if single:
        candidate = f"{single.group('size')} {single.group('unit')}"
        return normalize_size_text(candidate)
    return None


def build_brand_alias_tokens() -> Dict[str, List[List[str]]]:
    alias_tokens: Dict[str, List[List[str]]] = {}
    for canonical, aliases in BRAND_ALIASES.items():
        options = set(aliases + [canonical])
        alias_tokens[canonical] = [
            [token for token in normalize_text(alias).split() if token] for alias in options
        ]
    return alias_tokens


def _build_fuzzy_pattern(tokens: List[str]) -> Optional[re.Pattern[str]]:
    filtered = [t for t in tokens if t]
    if not filtered:
        return None
    joiner = r"[\s\W]*"
    pattern = r"(?<!\w)" + joiner.join(re.escape(token) for token in filtered) + r"(?!\w)"
    return re.compile(pattern, flags=re.IGNORECASE)


def _remove_by_tokens(text: str, tokens: List[str]) -> str:
    pattern = _build_fuzzy_pattern(tokens)
    if pattern is None:
        return text
    return pattern.sub(" ", text)


def clean_name(name: str, brand: Optional[str], standard_size: Optional[str], alias_tokens: Dict[str, List[List[str]]]) -> str:
    if not isinstance(name, str):
        return ""
    cleaned = name
    if brand:
        token_sets = alias_tokens.get(brand)
        if not token_sets:
            token_sets = [
                re.findall(r"[0-9]+(?:\.[0-9]+)?|[a-zA-Z]+", brand.lower())
            ]
        for tokens in token_sets:
            cleaned = _remove_by_tokens(cleaned, tokens)
    if standard_size:
        cleaned = _remove_specific_size(cleaned, standard_size)
    cleaned = _remove_generic_sizes(cleaned)
    cleaned = re.sub(r"\s+", " ", cleaned).strip(" -_,;")
    return cleaned


def _unit_synonym_pattern(unit: str) -> str:
    canonical = canonical_unit(unit) or unit
    canonical = canonical.lower()
    synonyms = UNIT_SYNONYMS.get(canonical, [unit])
    return "(?:" + "|".join(re.escape(s) for s in synonyms) + ")"


def _remove_specific_size(text: str, standard_size: str) -> str:
    size_lower = standard_size.lower()
    multi = re.match(
        r"(?P<count>\d+(?:\.\d+)?)\s*x\s*(?P<size>\d+(?:\.\d+)?)\s*(?P<unit>\w+)",
        size_lower,
    )
    if multi:
        unit_pat = _unit_synonym_pattern(multi.group("unit"))
        pattern = (
            rf"\b{re.escape(multi.group('count'))}\s*[xX\u00d7]\s*"
            rf"{re.escape(multi.group('size'))}\s*{unit_pat}\b"
        )
        return re.sub(pattern, " ", text, flags=re.IGNORECASE)
    single = re.match(r"(?P<size>\d+(?:\.\d+)?)\s*(?P<unit>\w+)", size_lower)
    if single:
        unit_pat = _unit_synonym_pattern(single.group("unit"))
        pattern = rf"\b{re.escape(single.group('size'))}\s*{unit_pat}\b"
        return re.sub(pattern, " ", text, flags=re.IGNORECASE)
    return text


def _remove_generic_sizes(text: str) -> str:
    if not text:
        return text
    multipack = re.compile(
        rf"\b\d+(?:\.\d+)?\s*[xX\u00d7]\s*\d+(?:\.\d+)?\s*(?:{GENERIC_UNITS_PATTERN})\b",
        flags=re.IGNORECASE,
    )
    single = re.compile(
        rf"\b\d+(?:\.\d+)?\s*(?:{GENERIC_UNITS_PATTERN})\b", flags=re.IGNORECASE
    )
    text = multipack.sub(" ", text)
    text = single.sub(" ", text)
    return text


def process_file(input_path: Path, output_path: Path) -> None:
    # Preserve barcode/code columns as strings to avoid losing leading zeros or precision.
    header = pd.read_excel(f"data_sources/{input_path}", nrows=0)
    dtype: Dict[str, str] = {}
    for col in header.columns:
        if str(col).lower() in {"code", "barcode", "bar_code", "ean", "gtin"}:
            dtype[col] = "string"
    df = pd.read_excel(f"data_sources/{input_path}", dtype=dtype if dtype else None)
    # Restore numeric prices if present
    for price_col in ("Price", "price", "current_price", "old_price"):
        if price_col in df.columns:
            df[price_col] = pd.to_numeric(df[price_col], errors="coerce")
    brand_patterns, normalized_lookup = build_brand_lookup()
    alias_tokens = build_brand_alias_tokens()
    df["Brand"] = df["Name"].apply(
        lambda value: extract_brand(value, brand_patterns, normalized_lookup)
    )
    df["Standard_Size"] = df.apply(
        lambda row: derive_size(row.get("Unit"), row.get("Name")), axis=1
    )
    df["Name_Stripped"] = df.apply(
        lambda row: clean_name(
            row.get("Name"), row.get("Brand"), row.get("Standard_Size"), alias_tokens
        ),
        axis=1,
    )
    name=f"{input_path}".split(".")[0]+"_std.xlsx"

    df.to_excel(f"data_sources/{name}", index=False)


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Standardize brand names and sizes for Instashop data."
    )
    parser.add_argument(
        "--input",
        default="instashop matching.xlsx",
        help="Path to the source Excel file.",
    )
    parser.add_argument(
        "--output",
        default="instashop matching_std.xlsx",
        help="Path for the enriched Excel file.",
    )
    return parser.parse_args()


def main() -> None:
    args = parse_args()
    process_file(Path(args.input), Path(args.output))


if __name__ == "__main__":
    main()
