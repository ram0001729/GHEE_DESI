"""Update catalogue prices and stock from a farmer extract.

Usage:
    python update_products.py product.xlsx farmer.xlsx [output.xlsx]

Optional worksheet names:
    python update_products.py product.xlsx farmer.xlsx output.xlsx \
        --product-sheet Products --farmer-sheet Extract

The first row of each selected worksheet must contain column headers.
"""

import argparse
import difflib
from io import BytesIO
import math
import re
import sys
import unicodedata
from pathlib import Path

from openpyxl import load_workbook


PRODUCT_COLS = {
    "name": ["product name", "parent product name", "name", "product", "item name", "item"],
    "sale": ["sale price", "selling price", "sp", "price"],
    "mrp": ["mrp", "mrp price", "max retail price"],
    "stock": ["stock quantity", "stock qty", "stock", "quantity", "qty"],
}
FARMER_COLS = {
    "name": ["product name", "name", "product", "item name", "item", "crop"],
    "category": ["product category", "category", "product type"],
    "sale": ["sale price", "selling price", "price", "new sale price"],
    "mrp": ["mrp", "new mrp", "max retail price"],
    "delivered": ["delivered quantity", "delivered qty", "delivered qnty", "delivered", "quantity", "qty"],
    "unit": ["unit", "uom"],
    "pack_size": ["pack size", "package size"],
    "pack_count": ["count of pack", "pack count"],
}
AUTO_THRESHOLD = 90
REVIEW_THRESHOLD = 70
MARGIN = 5
CATEGORY_TIE_MARGIN = 10
STOCK_UPDATE_MODE = "sku_units"  # "sku_units" or "delivered_quantity"
ALLOW_PACK_MULTIPLE_MATCH = False
STOPWORDS = {"fresh", "organic", "natural", "the", "of", "and", "a"}
UNIT_MAP = {
    "kilogram": "kg", "kilograms": "kg", "kgs": "kg", "gram": "g",
    "grams": "g", "gm": "g", "gms": "g", "litre": "l", "liter": "l",
    "ltr": "l", "pcs": "pc", "piece": "pc", "pieces": "pc",
}
SPELLING = {
    "tomatoe": "tomato", "tomatoes": "tomato", "potatoes": "potato",
    "onions": "onion", "chilli": "chili", "chillies": "chili",
    "chilies": "chili", "bananas": "banana", "mangoes": "mango",
    "spinach": "palak", "brinjal": "eggplant", "aubergine": "eggplant",
    "fulavar": "cauliflower", "fulawar": "cauliflower", "phoolgobi": "cauliflower",
    "pudina": "mint", "fudino": "mint", "papita": "papaya", "papaiyu": "papaya",
    "chukandar": "beetroot",
}
LOCAL_PHRASES = {
    "पीली शिमला मिर्च": "yellow capsicum", "हरी शिमला मिर्च": "green capsicum",
    "कच्चा केला": "raw banana", "फूलगोभी": "cauliflower", "शिमला मिर्च": "capsicum",
    "पालक": "palak", "पुदीना": "mint", "पपीता": "papaya", "चुकंदर": "beetroot",
    "टमाटर": "tomato", "आलू": "potato", "प्याज": "onion", "भिंडी": "okra",
    "बैंगन": "eggplant", "गाजर": "carrot", "खीरा": "cucumber", "धनिया": "coriander",
    "मेथी": "fenugreek", "लौकी": "bottle gourd", "मटर": "peas", "केला": "banana",
    "सेब": "apple", "अमरूद": "guava", "आम": "mango", "अंगूर": "grapes",
    "ફૂલાવર": "cauliflower", "પાલક": "palak", "કાચું કેળું": "raw banana",
    "કેળું": "banana", "પપૈયું": "papaya", "બીટ": "beetroot", "ફુદીનો": "mint",
    "સિમલા મરચાં": "capsicum", "લીલા મરચાં": "green chili", "ટામેટા": "tomato",
    "બટેટા": "potato", "ડુંગળી": "onion", "ભીંડા": "okra", "રીંગણ": "eggplant",
    "ગાજર": "carrot", "કાકડી": "cucumber", "કોથમીર": "coriander", "મેથી": "fenugreek",
    "દૂધી": "bottle gourd", "વટાણા": "peas", "સફરજન": "apple", "કેરી": "mango",
}
CATEGORY_ALIASES = {
    "veggie": "vegetables", "veggies": "vegetables", "vegetable": "vegetables",
    "fruit": "fruits",
}
PRODUCT_CATEGORY_COLS = ["category", "sub-category", "subcategory"]
UNIT_FACTORS = {
    "g": ("mass", 1.0), "kg": ("mass", 1000.0),
    "ml": ("volume", 1.0), "l": ("volume", 1000.0),
}
REPORT_SHEETS = ("Update Log", "Manual Review", "Unmatched")


def header_key(value):
    return re.sub(r"\s+", " ", str(value or "").replace("_", " ")).strip().lower()


def find_column(headers, aliases, label, required=True):
    by_name = {header_key(value): index for index, value in enumerate(headers)}
    for alias in aliases:
        if header_key(alias) in by_name:
            return by_name[header_key(alias)]
    if required:
        raise ValueError(
            f"Could not find column for {label!r}. Tried {aliases}; "
            f"found headers: {list(headers)}"
        )
    return None


def normalize(value):
    if value is None:
        return ""
    try:
        if value != value:
            return ""
    except (TypeError, ValueError):
        pass
    text = str(value).lower()
    for phrase, canonical in sorted(LOCAL_PHRASES.items(), key=lambda item: len(item[0]), reverse=True):
        text = text.replace(phrase, f" {canonical} ")
    for phrase, canonical in (("phool gobhi", "cauliflower"), ("shimla mirch", "capsicum"),
                              ("simla marcha", "capsicum"), ("kacha kela", "raw banana")):
        text = re.sub(rf"(?<![a-z]){re.escape(phrase)}(?![a-z])", f" {canonical} ", text)
    text = unicodedata.normalize("NFKD", text)
    text = "".join(char for char in text if not unicodedata.combining(char))
    text = re.sub(r"\bfor\s+curry\b", " ", text)
    text = re.sub(r"(\d)\s*(kg|g|gm|l|ml|pc)\b", r"\1 \2", text)
    text = re.sub(r"[^a-z0-9 ]+", " ", text)
    tokens = []
    for token in text.split():
        token = UNIT_MAP.get(token, token)
        token = SPELLING.get(token, token)
        if token not in STOPWORDS:
            tokens.append(token)
    return " ".join(sorted(set(tokens)))


def similarity(left, right):
    if not left or not right:
        return 0.0
    if left == right:
        return 100.0
    left_tokens, right_tokens = set(left.split()), set(right.split())
    if left_tokens < right_tokens or right_tokens < left_tokens:
        return 80.0
    sequence = 100 * difflib.SequenceMatcher(None, left, right).ratio()
    jaccard = 100 * len(left_tokens & right_tokens) / max(len(left_tokens | right_tokens), 1)
    return max(sequence, (sequence + jaccard) / 2)


def is_blank(value):
    return value is None or (isinstance(value, str) and not value.strip())


def category_parts(value):
    if is_blank(value):
        return set()
    parts = re.split(r"[,;/|]|\band\b", str(value).lower().replace("&", " and "))
    normalized = set()
    for part in parts:
        key = normalize(part)
        if key:
            tokens = [CATEGORY_ALIASES.get(token, token) for token in key.split()]
            normalized.add(" ".join(sorted(set(tokens))))
    return normalized


def category_score(farmer_category, product_categories):
    farmer_parts = category_parts(farmer_category)
    product_parts = set().union(*(category_parts(value) for value in product_categories))
    if not farmer_parts or not product_parts:
        return 0
    best = 0
    for farmer_part in farmer_parts:
        farmer_tokens = set(farmer_part.split())
        for product_part in product_parts:
            if farmer_part == product_part:
                return 100
            product_tokens = set(product_part.split())
            if farmer_tokens <= product_tokens or product_tokens <= farmer_tokens:
                best = max(best, 80)
    return best


def select_candidate(scored, use_category):
    highest_name_score = max(item[0] for item in scored)
    finalists = [item for item in scored if highest_name_score - item[0] < MARGIN]
    exact_pack_matches = [item for item in finalists if item[1][0] is True]
    if exact_pack_matches:
        closest_pack_ratio = min(item[1][1] for item in exact_pack_matches)
        finalists = [
            item for item in exact_pack_matches
            if math.isclose(item[1][1], closest_pack_ratio, rel_tol=1e-6, abs_tol=1e-6)
        ]
    if use_category:
        highest_category_score = max(item[2] for item in finalists)
        if highest_category_score:
            finalists = [
                item for item in finalists
                if highest_category_score - item[2] <= CATEGORY_TIE_MARGIN
            ]
    finalists.sort(key=lambda item: (-item[0], -item[2], item[3]))
    return finalists[0], len(finalists) > 1, highest_name_score


def to_number(value):
    """Parse ordinary numeric cells and values such as 'Rs. 1,200.50'."""
    if is_blank(value):
        return None
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        return float(value)
    text = str(value).replace(",", "")
    match = re.search(r"[-+]?(?:\d+(?:\.\d*)?|\.\d+)", text)
    return float(match.group()) if match else None


def quantity_in_base(value, unit):
    amount = to_number(value)
    if amount is None or is_blank(unit):
        return None
    unit_key = UNIT_MAP.get(str(unit).strip().lower(), str(unit).strip().lower())
    dimension, factor = UNIT_FACTORS.get(unit_key, (unit_key, 1.0))
    return dimension, amount * factor


def described_pack_matches(farmer_size, farmer_unit, description):
    farmer_pack = quantity_in_base(farmer_size, farmer_unit)
    if farmer_pack is None or is_blank(description):
        return None
    match = re.search(
        r"(\d+(?:\.\d+)?)\s*(kg|gm|g|ml|l)?\s*(?:[-–—]|to)\s*"
        r"(\d+(?:\.\d+)?)\s*(kg|gm|g|ml|l)\b",
        str(description).lower(),
    )
    if not match:
        return None
    unit = match.group(4) or match.group(2)
    lower = quantity_in_base(float(match.group(1)), unit)
    upper = quantity_in_base(float(match.group(3)), unit)
    if lower is None or upper is None or farmer_pack[0] != lower[0]:
        return False
    return lower[1] <= farmer_pack[1] <= upper[1]


def pack_matches(
    farmer_values, farmer_columns, product_values, quantity_column,
    unit_column, child_column, allow_pack_multiple_match=False,
):
    farmer_size_column = farmer_columns["pack_size"]
    farmer_unit_column = farmer_columns["unit"]
    if (farmer_size_column is None or farmer_unit_column is None
            or quantity_column is None or unit_column is None):
        return None, None
    farmer_pack = quantity_in_base(
        farmer_values[farmer_size_column], farmer_values[farmer_unit_column]
    )
    product_pack = quantity_in_base(product_values[quantity_column], product_values[unit_column])
    if farmer_pack is None:
        return None, None
    if product_pack is not None and farmer_pack[0] == product_pack[0]:
        if math.isclose(farmer_pack[1], product_pack[1], rel_tol=1e-6, abs_tol=1e-6):
            return True, 1.0
        ratio = product_pack[1] / farmer_pack[1] if farmer_pack[1] > 0 else 0
        if (allow_pack_multiple_match and ratio >= 2
                and math.isclose(ratio, round(ratio), rel_tol=1e-6, abs_tol=1e-6)):
            pack_count_column = farmer_columns["pack_count"]
            pack_count = (
                to_number(farmer_values[pack_count_column])
                if pack_count_column is not None else None
            )
            delivered_base = quantity_in_base(
                farmer_values[farmer_columns["delivered"]], farmer_values[farmer_unit_column]
            )
            expected_total = farmer_pack[1] * pack_count if pack_count is not None else None
            if (delivered_base is not None and expected_total is not None
                    and delivered_base[0] == farmer_pack[0]
                    and math.isclose(delivered_base[1], expected_total, rel_tol=1e-6, abs_tol=1e-6)):
                return True, ratio
    description = product_values[child_column] if child_column is not None else None
    described_match = described_pack_matches(
        farmer_values[farmer_size_column], farmer_values[farmer_unit_column], description
    )
    if described_match is not None:
        return (True, 1.0) if described_match else (False, None)
    return (False, None) if product_pack is not None else (None, None)


def stock_quantity_to_add(
    delivered, farmer_unit, product_pack_size, product_pack_unit, pack_count,
    mode=None,
):
    mode = STOCK_UPDATE_MODE if mode is None else mode
    if mode not in ("sku_units", "delivered_quantity"):
        raise ValueError(
            "STOCK_UPDATE_MODE must be 'sku_units' or 'delivered_quantity'."
        )
    delivered_amount = to_number(delivered)
    if delivered_amount is None:
        return 0.0, "Delivered quantity was not numeric; treated as 0"
    if mode == "delivered_quantity":
        return delivered_amount, ""

    delivered_base = quantity_in_base(delivered_amount, farmer_unit)
    product_pack = quantity_in_base(product_pack_size, product_pack_unit)
    if (delivered_base is not None and product_pack is not None
            and delivered_base[0] == product_pack[0] and product_pack[1] > 0):
        stock_units = delivered_base[1] / product_pack[1]
        pack_count_value = to_number(pack_count)
        warning = ""
        if pack_count_value is not None and not math.isclose(
                stock_units, pack_count_value, rel_tol=1e-6, abs_tol=1e-6):
            warning = f"Converted delivered quantity to {stock_units:g} SKU units; Count of Pack differs"
        elif not math.isclose(stock_units, delivered_amount, rel_tol=1e-6, abs_tol=1e-6):
            warning = f"Converted delivered quantity to {stock_units:g} SKU units using pack size"
        return stock_units, warning

    pack_count_value = to_number(pack_count)
    if pack_count_value is not None:
        return pack_count_value, "Used Count of Pack because units could not be converted"
    return delivered_amount, "Could not convert delivered quantity to catalogue pack units"


def row_values(worksheet, row_number, width):
    return [worksheet.cell(row_number, column).value for column in range(1, width + 1)]


def record(headers, values):
    return {str(header): value for header, value in zip(headers, values)}


def product_label(values, name_column, child_column, quantity_column, unit_column):
    parts = [values[name_column]]
    if child_column is not None and not is_blank(values[child_column]):
        child = str(values[child_column]).strip()
        if child not in ("-", "—"):
            parts.append(child)
    if quantity_column is not None and not is_blank(values[quantity_column]):
        quantity = values[quantity_column]
        unit = values[unit_column] if unit_column is not None else None
        pack = f"{quantity} {unit}".strip() if not is_blank(unit) else str(quantity)
        if pack not in parts:
            parts.append(pack)
    return " | ".join(str(part).strip() for part in parts if not is_blank(part))


def pack_label(size, unit):
    amount = to_number(size)
    unit_key = UNIT_MAP.get(str(unit).strip().lower(), str(unit).strip().lower()) if not is_blank(unit) else ""
    unit_label = {"g": "g", "kg": "kg", "ml": "ml", "l": "l", "pc": "piece"}.get(unit_key, unit_key)
    if amount is None:
        return unit_label or "unknown size"
    return f"{amount:g} {unit_label}".strip()


def suggested_resolution(
    farmer_values, farmer_columns, scored, quantity_column, unit_column,
):
    farmer_unit_column = farmer_columns["unit"]
    delivered = quantity_in_base(
        farmer_values[farmer_columns["delivered"]],
        farmer_values[farmer_unit_column] if farmer_unit_column is not None else None,
    )
    if delivered is None or quantity_column is None or unit_column is None:
        return "Choose the correct candidate manually; no update has been applied."

    highest_name_score = max(item[0] for item in scored)
    close_candidates = [item for item in scored if highest_name_score - item[0] < MARGIN]
    options = []
    for item in close_candidates:
        product_values = item[4]
        product_pack = quantity_in_base(
            product_values[quantity_column], product_values[unit_column]
        )
        if (product_pack is None or product_pack[0] != delivered[0]
                or product_pack[1] <= 0):
            continue
        sku_quantity = delivered[1] / product_pack[1]
        display_quantity = int(round(sku_quantity)) if math.isclose(
            sku_quantity, round(sku_quantity), rel_tol=1e-6, abs_tol=1e-6
        ) else round(sku_quantity, 2)
        option = f"+{display_quantity:g} on the {pack_label(product_values[quantity_column], product_values[unit_column])} SKU"
        if option not in options:
            options.append(option)
    if options:
        return " or ".join(options) + ". No update has been applied."
    return "Choose the correct candidate manually; no update has been applied."


def write_report(workbook, title, headers, rows):
    if title in workbook.sheetnames:
        del workbook[title]
    worksheet = workbook.create_sheet(title)
    worksheet.append(headers)
    for row in rows:
        worksheet.append([row.get(header) for header in headers])
    worksheet.freeze_panes = "A2"
    worksheet.auto_filter.ref = worksheet.dimensions
    return worksheet


def main(product_path, farmer_path, output_path, product_sheet=None, farmer_sheet=None):
    if STOCK_UPDATE_MODE not in ("sku_units", "delivered_quantity"):
        raise ValueError(
            "STOCK_UPDATE_MODE must be 'sku_units' or 'delivered_quantity'."
        )
    product_path = Path(product_path)
    farmer_path = Path(farmer_path)
    output_path = Path(output_path)
    if not product_path.is_file():
        raise FileNotFoundError(f"Product workbook not found: {product_path}")
    if not farmer_path.is_file():
        raise FileNotFoundError(f"Farmer workbook not found: {farmer_path}")
    if output_path.resolve() in (product_path.resolve(), farmer_path.resolve()):
        raise ValueError("Output path must differ from both input files; originals are not overwritten.")

    try:
        product_book = load_workbook(BytesIO(product_path.read_bytes()))
        farmer_book = load_workbook(
            BytesIO(farmer_path.read_bytes()), data_only=True, read_only=True
        )
    except Exception as error:
        raise ValueError(
            "Could not read a workbook. XLSX files are supported (including XLSX files "
            "with a .xls extension); save legacy binary .xls files as .xlsx first."
        ) from error

    product_ws = product_book[product_sheet] if product_sheet else product_book.active
    farmer_ws = farmer_book[farmer_sheet] if farmer_sheet else farmer_book.active
    product_headers = row_values(product_ws, 1, product_ws.max_column)
    farmer_headers = row_values(farmer_ws, 1, farmer_ws.max_column)
    product_columns = {
        key: find_column(product_headers, aliases, key)
        for key, aliases in PRODUCT_COLS.items()
    }
    child_column = find_column(product_headers, ["child product name"], "variant", required=False)
    quantity_column = find_column(product_headers, ["quantity"], "pack quantity", required=False)
    unit_column = find_column(product_headers, ["unit"], "pack unit", required=False)
    product_category_columns = [
        column for alias in PRODUCT_CATEGORY_COLS
        if (column := find_column(product_headers, [alias], alias, required=False)) is not None
    ]
    farmer_columns = {
        key: find_column(
            farmer_headers,
            aliases,
            key,
            required=key in ("name", "delivered"),
        )
        for key, aliases in FARMER_COLS.items()
    }

    products = []
    for row_number in range(2, product_ws.max_row + 1):
        values = row_values(product_ws, row_number, product_ws.max_column)
        if all(is_blank(value) for value in values):
            continue
        key = normalize(values[product_columns["name"]])
        products.append((row_number, values, key))
    if not products:
        raise ValueError("The product worksheet has no product rows.")

    updates, reviews, unmatched = [], [], []
    product_keys = [(row_number, values, key) for row_number, values, key in products if key]
    for farmer_row in range(2, farmer_ws.max_row + 1):
        values = row_values(farmer_ws, farmer_row, farmer_ws.max_column)
        if all(is_blank(value) for value in values):
            continue
        source = record(farmer_headers, values)
        name = values[farmer_columns["name"]]
        key = normalize(name)
        if not key:
            unmatched.append({**source, "Best Guess": "", "Reason": "Missing product name"})
            continue

        farmer_category = (
            values[farmer_columns["category"]]
            if farmer_columns["category"] is not None else None
        )
        scored = sorted(
            ((similarity(key, product_key),
              pack_matches(
                  values, farmer_columns, product_values,
                  quantity_column, unit_column, child_column,
                  ALLOW_PACK_MULTIPLE_MATCH,
              ),
              category_score(
                  farmer_category,
                  [product_values[column] for column in product_category_columns],
              ),
              row_number, product_values)
             for row_number, product_values, product_key in product_keys),
            key=lambda item: (
                -item[0], item[1][0] is not True,
                item[1][1] if item[1][1] is not None else math.inf,
                -item[2], item[3],
            ),
        )
        if not scored:
            unmatched.append({**source, "Best Guess": "", "Reason": "Product catalogue has no named products"})
            continue
        best, tied, highest_name_score = select_candidate(
            scored,
            farmer_columns["category"] is not None and not is_blank(farmer_category),
        )
        best_score, pack_result, best_category_score, best_row, best_values = best
        best_pack_match, best_pack_ratio = pack_result
        top_candidates = "; ".join(
            f"{product_label(item[4], product_columns['name'], child_column, quantity_column, unit_column)} "
            f"({item[0]:.0f}{', pack matches' if item[1][0] is True and item[1][1] == 1 else ', pack x' + str(item[1][1]) if item[1][0] is True else ', pack differs' if item[1][0] is False else ''}"
            f"{', category ' + str(item[2]) if farmer_columns['category'] is not None else ''})"
            for item in scored[:3]
        )
        pack_conflict = best_pack_match is False
        configured_pack_fallback = (
            ALLOW_PACK_MULTIPLE_MATCH
            and best_pack_match is True
            and best_pack_ratio is not None
            and best_pack_ratio > 1
            and best_score >= REVIEW_THRESHOLD
            and best_category_score >= 80
            and not tied
        )

        if highest_name_score < REVIEW_THRESHOLD:
            unmatched.append({**source, "Best Guess": top_candidates, "Reason": "No similar product found"})
        elif (best_score < AUTO_THRESHOLD and not configured_pack_fallback) or tied or pack_conflict:
            reviews.append({**source, "Top Candidates": top_candidates,
                            "Suggested resolution": suggested_resolution(
                                values, farmer_columns, scored, quantity_column, unit_column,
                            ),
                            "Reason": "Ambiguous name or catalogue pack size does not match"})
        else:
            updates.append((farmer_row, best_row, best_score, source, values))

    log = []
    for farmer_row, product_row, match_score, source, farmer_values in updates:
        warnings = []
        old_sale = product_ws.cell(product_row, product_columns["sale"] + 1).value
        old_mrp = product_ws.cell(product_row, product_columns["mrp"] + 1).value
        stock_cell = product_ws.cell(product_row, product_columns["stock"] + 1)
        old_stock_value = stock_cell.value
        old_stock = to_number(old_stock_value)
        if old_stock is None:
            if not is_blank(old_stock_value):
                warnings.append("Existing stock was not numeric; treated as 0")
            old_stock = 0.0

        new_sale, new_mrp = old_sale, old_mrp
        for key, column_key, label in (("sale", "sale", "Sale Price"), ("mrp", "mrp", "MRP")):
            column = farmer_columns[key]
            if column is None:
                continue
            raw_value = farmer_values[column]
            if is_blank(raw_value):
                continue
            parsed = to_number(raw_value)
            if parsed is None:
                warnings.append(f"{label} was not numeric; existing value retained")
                continue
            product_ws.cell(product_row, product_columns[column_key] + 1).value = parsed
            if key == "sale":
                new_sale = parsed
            else:
                new_mrp = parsed

        delivered_raw = farmer_values[farmer_columns["delivered"]]
        farmer_unit_column = farmer_columns["unit"]
        farmer_unit = farmer_values[farmer_unit_column] if farmer_unit_column is not None else None
        product_pack_size = (
            product_ws.cell(product_row, quantity_column + 1).value
            if quantity_column is not None else None
        )
        product_pack_unit = (
            product_ws.cell(product_row, unit_column + 1).value
            if unit_column is not None else None
        )
        pack_count_column = farmer_columns["pack_count"]
        pack_count = farmer_values[pack_count_column] if pack_count_column is not None else None
        delivered, quantity_warning = stock_quantity_to_add(
            delivered_raw, farmer_unit, product_pack_size, product_pack_unit, pack_count
        )
        if quantity_warning:
            warnings.append(quantity_warning)
        new_stock = old_stock + delivered
        stock_cell.value = new_stock
        delivered_display = f"{delivered_raw} {farmer_unit}".strip() if not is_blank(farmer_unit) else delivered_raw
        log.append({
            "Farmer Product": source.get(str(farmer_headers[farmer_columns["name"]])),
            "Matched Product": product_label(
                row_values(product_ws, product_row, product_ws.max_column),
                product_columns["name"], child_column, quantity_column, unit_column,
            ),
            "Score": round(match_score, 1),
            "Delivered Qty": delivered_display,
            "Old Sale": old_sale, "New Sale": new_sale,
            "Old MRP": old_mrp, "New MRP": new_mrp,
            "Old Stock": old_stock, "Added Qty": delivered, "New Stock": new_stock,
            "Warnings": "; ".join(warnings),
        })

    farmer_book.close()
    write_report(
        product_book, "Update Log",
        ["Farmer Product", "Matched Product", "Score", "Delivered Qty", "Old Sale", "New Sale",
         "Old MRP", "New MRP", "Old Stock", "Added Qty", "New Stock", "Warnings"],
        log,
    )
    review_headers = farmer_headers + ["Top Candidates", "Suggested resolution", "Reason"]
    unmatched_headers = farmer_headers + ["Best Guess", "Reason"]
    write_report(product_book, "Manual Review", review_headers, reviews)
    write_report(product_book, "Unmatched", unmatched_headers, unmatched)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    product_book.save(output_path)
    product_book.close()
    print(f"Updated: {len(log)} | Manual review: {len(reviews)} | Unmatched: {len(unmatched)}")
    print(f"Saved: {output_path}")


def parse_args(argv):
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("product", help="Product catalogue workbook")
    parser.add_argument("farmer", help="Farmer extract workbook")
    parser.add_argument("output", nargs="?", default="Updated_Product.xlsx",
                        help="Output workbook (default: Updated_Product.xlsx)")
    parser.add_argument("--product-sheet", help="Product worksheet (default: active sheet)")
    parser.add_argument("--farmer-sheet", help="Farmer worksheet (default: active sheet)")
    return parser.parse_args(argv)


if __name__ == "__main__":
    arguments = parse_args(sys.argv[1:])
    try:
        main(arguments.product, arguments.farmer, arguments.output,
             arguments.product_sheet, arguments.farmer_sheet)
    except (FileNotFoundError, ValueError, KeyError) as error:
        sys.exit(f"Error: {error}")