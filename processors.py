"""
GED Listing Output Automation - processing engine.

This module contains the pure data-processing logic (no UI code), so it can
be tested and run independently of Streamlit. app.py imports from here.

Supported marketplaces: Lazada, Shopee, Zalora.
Tiktok is wired into the UI but has no output-format spec yet (see
`process_tiktok` below) - selecting it produces a clear "not implemented"
message rather than a guessed output.
"""

import re
import io
import datetime
from collections import defaultdict, OrderedDict

import openpyxl


# ============================================================================
# Generic helpers shared across marketplaces
# ============================================================================

REGION_CURRENCY = {"PH": "PHP", "SG": "SGD", "MY": "MYR"}

NAME_REPLACEMENTS = [
    (r"\bTrainers\b", "Shoes"),
    (r"\bSlide Sandals\b", "Sports Sandals"),
    (r"\bSlides\b", "Slides Slippers"),
    (r"\bLicence\b", "PUMA"),
    (r"\bReplica\b", ""),
]

ADULT_LIKE_AGES = ("Adults", "Youth + Adults", "All Ages")
YOUTH_LIKE_AGES = ("Youth", "Kids", "Infants", "Infant", "Pre-School")

SIZE_ORDER = ["XXS", "XS", "S", "M", "L", "XL", "XXL", "3XL", "4XL", "5XL", "One size", "One Size"]


def apply_name_replacements(name):
    for pattern, repl in NAME_REPLACEMENTS:
        name = re.sub(pattern, repl, name, flags=re.IGNORECASE)
    return re.sub(r"\s{2,}", " ", name).strip()


def clean_color_name(search_color_name):
    """'110 - Orange' -> 'Orange'."""
    if not search_color_name:
        return ""
    s = str(search_color_name)
    m = re.match(r"^\s*\d+\s*-\s*(.+)$", s)
    return m.group(1).strip() if m else s.strip()


def load_workbook_any(file_source, read_only=True):
    """Accepts a path (str), a file-like object (e.g. Streamlit UploadedFile),
    or None. Returns an openpyxl Workbook, or None if file_source is None."""
    if file_source is None:
        return None
    name = str(getattr(file_source, "name", file_source) or "").lower()
    if hasattr(file_source, "read"):
        data = file_source.read()
        if hasattr(file_source, "seek"):
            file_source.seek(0)
        if name.endswith(".csv"):
            return _csv_to_workbook(data)
        return openpyxl.load_workbook(io.BytesIO(data), read_only=read_only, data_only=True)
    if name.endswith(".csv"):
        with open(file_source, "rb") as f:
            return _csv_to_workbook(f.read())
    return openpyxl.load_workbook(file_source, read_only=read_only, data_only=True)


def _csv_to_workbook(data):
    """CSV upload -> single-sheet workbook (all cells stay text, so leading zeros survive)."""
    import csv
    text = data.decode("utf-8-sig", errors="replace")
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    for row in csv.reader(io.StringIO(text)):
        ws.append([c if c != "" else None for c in row])
    return wb


# ============================================================================
# Input sheet loading
# ============================================================================

def load_input_rows(input_file):
    """Returns (headers_list, rows_list, col_index_map). Rows with no
    ColorNumber (blank trailing rows) are dropped."""
    wb = load_workbook_any(input_file)
    ws = wb[wb.sheetnames[0]]
    all_rows = list(ws.iter_rows(values_only=True))
    headers = list(all_rows[0])
    col = {name: idx for idx, name in enumerate(headers) if name is not None}
    cn_idx = col.get("ColorNumber")
    data_rows = [r for r in all_rows[1:] if cn_idx is not None and r[cn_idx] is not None]
    wb.close()
    return headers, data_rows, col


def make_getter(col_map):
    def g(row, name):
        idx = col_map.get(name)
        return row[idx] if idx is not None else None
    return g


# ============================================================================
# Ecom Tracker (RRP) - optional. Column layout has drifted between files we've
# seen in production, so we locate columns dynamically instead of hardcoding
# indices: scan the top few rows, build a "flattened" header per column by
# carrying the last-seen label down through merged-cell-style group headers,
# then look for a column whose flattened path contains both "PIM Article"
# and, separately, one whose path contains "BAU" and "RRP".
# ============================================================================

def _flatten_ecom_headers(ws, header_rows=4):
    rows = list(ws.iter_rows(min_row=1, max_row=header_rows, values_only=True))
    if not rows:
        return []
    n_cols = max(len(r) for r in rows)
    flattened = []
    carry = [None] * n_cols
    for row in rows:
        for c in range(n_cols):
            val = row[c] if c < len(row) else None
            if val is not None and str(val).strip() != "":
                carry[c] = str(val).strip()
    # Build combined path per column using the last non-None value seen in
    # EACH row (top to bottom) so a group label from an earlier row is kept
    # alongside a more specific label from a later row.
    paths = [""] * n_cols
    seen_per_col = [[] for _ in range(n_cols)]
    for row in rows:
        for c in range(n_cols):
            val = row[c] if c < len(row) else None
            if val is not None and str(val).strip() != "":
                seen_per_col[c].append(str(val).strip())
    for c in range(n_cols):
        paths[c] = " / ".join(seen_per_col[c])
    return paths


def locate_ecom_columns(ws, region):
    """Returns (pim_article_col_idx, rrp_col_idx, header_row_count) or
    (None, None, 0) if not found."""
    for header_rows in (4, 3, 2, 1):
        paths = _flatten_ecom_headers(ws, header_rows=header_rows)
        pim_col = None
        style_col = None
        rrp_candidates = []
        for idx, path in enumerate(paths):
            low = path.lower()
            if pim_col is None and "pim article" in low:
                pim_col = idx
            if style_col is None and "style#" in low:
                style_col = idx
            if "bau" in low and "rrp" in low:
                rrp_candidates.append(idx)
        if pim_col is None:
            pim_col = style_col  # MY/SG trackers are keyed by Style# (ColorNumber format)
        if pim_col is not None:
            rrp_col = None
            if rrp_candidates:
                # Prefer a candidate whose path also mentions the region code
                region_matches = [i for i in rrp_candidates if region and region.lower() in paths[i].lower()]
                rrp_col = region_matches[0] if region_matches else rrp_candidates[0]
            return pim_col, rrp_col, header_rows
    return None, None, 0


def build_rrp_lookup(ecom_file, region):
    """Returns dict {ColorNumber/PIM Article# : RRP value}. Empty dict if no
    file was provided or nothing could be located - callers must treat a
    missing RRP as blank, not as an error."""
    lookup = {}
    if ecom_file is None:
        return lookup
    wb = load_workbook_any(ecom_file)
    if wb is None:
        return lookup
    # Prefer a sheet whose name mentions the region, else the first sheet.
    sheet_name = None
    for name in wb.sheetnames:
        if region and region.lower() in name.lower():
            sheet_name = name
            break
    if sheet_name is None:
        sheet_name = wb.sheetnames[0]
    ws = wb[sheet_name]

    pim_col, rrp_col, header_rows = locate_ecom_columns(ws, region)
    if pim_col is not None and rrp_col is not None:
        for row in ws.iter_rows(min_row=header_rows + 1, values_only=True):
            pim = row[pim_col] if pim_col < len(row) else None
            if pim is not None:
                lookup[str(pim)] = row[rrp_col] if rrp_col < len(row) else None
    wb.close()
    return lookup


# ============================================================================
# Category sheet - optional. Expected structure (as supplied historically):
# sheets named "Footwear", "Apparel", "Accessories", each with columns
# ProductDivision, AgeGroup, Gender, (ArticleGroup|ArticleType),
# (ArticleType|ActivityGroup), Category ID [, SubcatType ...].
# ============================================================================

def _norm(v):
    return str(v).strip() if v is not None else ""


def build_category_lookup(category_file):
    """Returns dict with keys 'Footwear'/'Apparel'/'Accessories', each
    mapping a 5-tuple key -> (category_id, category_path). Category ID /
    Category Path columns are located by header name, because the Accessories
    sheet can carry an extra 'Item Type' column before them."""
    result = {"Footwear": {}, "Apparel": {}, "Accessories": {}}
    if category_file is None:
        return result
    wb = load_workbook_any(category_file)
    if wb is None:
        return result
    for division in ("Footwear", "Apparel", "Accessories"):
        if division not in wb.sheetnames:
            continue
        ws = wb[division]
        all_rows = list(ws.iter_rows(values_only=True))
        if not all_rows:
            continue
        hdr = [str(h).strip().lower() if h is not None else "" for h in all_rows[0]]
        id_idx = hdr.index("category id") if "category id" in hdr else (hdr.index("category") if "category" in hdr else 5)
        path_idx = hdr.index("category path") if "category path" in hdr else id_idx + 1
        for r in all_rows[1:]:
            if r[0] is None:
                continue
            key = (_norm(r[0]), _norm(r[1]), _norm(r[2]), _norm(r[3]), _norm(r[4]))
            cat_id = r[id_idx] if len(r) > id_idx else None
            path = r[path_idx] if len(r) > path_idx else None
            result[division][key] = (cat_id, path)
    wb.close()
    return result


def _id_key(v):
    if v is None or v == "":
        return None
    try:
        return str(int(float(v)))
    except (ValueError, TypeError):
        return str(v).strip()


def build_browse_nodes_lookup(category_file):
    """'Browse Nodes' sub-sheet: Category (ID) -> (SubcatType, Browse Nodes)."""
    lookup = {}
    if category_file is None:
        return lookup
    wb = load_workbook_any(category_file)
    if wb is None:
        return lookup
    name = next((n for n in wb.sheetnames if n.strip().lower() == "browse nodes"), None)
    if name:
        for r in list(wb[name].iter_rows(min_row=2, values_only=True)):
            key = _id_key(r[0] if r else None)
            if key is not None:
                lookup[key] = (r[1] if len(r) > 1 else None, r[2] if len(r) > 2 else None)
    wb.close()
    return lookup


def build_item_spec_lookup(category_file, min_spec=1, max_spec=25):
    """'Item Spec' sub-sheet: Category ID -> {spec number: 'normal.attr=' template}
    for Product Specification 3..12 (empty cells skipped)."""
    lookup = {}
    if category_file is None:
        return lookup
    wb = load_workbook_any(category_file)
    if wb is None:
        return lookup
    name = next((n for n in wb.sheetnames if n.strip().lower() == "item spec"), None)
    if name:
        rows_ = list(wb[name].iter_rows(values_only=True))
        if rows_:
            nums = {}
            for i, h in enumerate(rows_[0]):
                m = re.match(r"^\s*Product Specification\s+(\d+)\s*$", str(h or ""), flags=re.IGNORECASE)
                if m:
                    nums[i] = int(m.group(1))
            for r in rows_[1:]:
                key = _id_key(r[0] if r else None)
                if key is None or key in lookup:
                    continue
                lookup[key] = {n: str(r[i]).strip() for i, n in nums.items()
                               if min_spec <= n <= max_spec and i < len(r) and r[i] not in (None, "")}
    wb.close()
    return lookup


def get_category_and_subcat(row, g, category_lookup):
    division = str(g(row, "ProductDivision") or "").strip()
    age_group = _norm(g(row, "AgeGroup"))
    gender = _norm(g(row, "Gender"))
    article_group = _norm(g(row, "ArticleGroup"))
    article_type = _norm(g(row, "ArticleType"))
    activity_group = _norm(g(row, "ActivityGroup"))

    table = category_lookup.get(division, {})
    if division == "Footwear":
        key = (division, age_group, gender, article_type, activity_group)
    else:
        key = (division, age_group, gender, article_group, article_type)
    entry = table.get(key)
    if entry is None:
        return None, None
    return entry


# ============================================================================
# Image sheet - optional. Expected structure: column A = ColorNumber/article
# number, column B = image URL(s).
# ============================================================================

def build_image_lookup(image_file):
    lookup = {}
    if image_file is None:
        return lookup
    wb = load_workbook_any(image_file)
    if wb is None:
        return lookup
    ws = wb[wb.sheetnames[0]]
    for r in ws.iter_rows(min_row=2, values_only=True):
        if r[0] is not None:
            lookup[str(r[0])] = r[1] if len(r) > 1 else ""
    wb.close()
    return lookup


# ============================================================================
# Product name builder (shared by Lazada & Shopee: "[NEW] PUMA ..." style)
# ============================================================================

def build_product_name(row, g, prefix_new_puma=True):
    regional_name = str(g(row, "RegionalDisplayName") or "").strip()
    age_group = str(g(row, "AgeGroup") or "").strip()
    gender = str(g(row, "Gender") or "").strip()
    search_color = g(row, "SearchColorName")

    name = apply_name_replacements(regional_name)
    name_lower = name.lower()
    has_unisex = "unisex" in name_lower
    has_gender_word = bool(re.search(r"\b(men|women|man|woman|boy'?s|girl'?s|male|female)\b", name_lower))

    gender_word_to_add = None
    gender_word_at_end = False

    if not (has_unisex or has_gender_word):
        if age_group in ADULT_LIKE_AGES:
            if gender == "Unisex":
                gender_word_to_add = "Unisex"
            elif gender == "Male":
                gender_word_to_add = "Men"
                gender_word_at_end = True
            elif gender == "Female":
                gender_word_to_add = "Women"
                gender_word_at_end = True
        elif age_group in YOUTH_LIKE_AGES:
            if gender == "Male":
                gender_word_to_add = "Boy's"
            elif gender == "Female":
                gender_word_to_add = "Girl's"
            elif gender == "Unisex":
                gender_word_to_add = "Unisex"

    if has_unisex:
        name_wo_unisex = re.sub(r"\bUnisex\b", "", name, flags=re.IGNORECASE)
        name_wo_unisex = re.sub(r"\s{2,}", " ", name_wo_unisex).strip()
    else:
        name_wo_unisex = name

    prefix = "PUMA"
    m = re.match(r"^(PUMA\s*[xX]\s+)(.*)$", name_wo_unisex)
    if m:
        prefix = m.group(1).strip()
        body = m.group(2).strip()
    else:
        m2 = re.match(r"^PUMA\s+(.*)$", name_wo_unisex, flags=re.IGNORECASE)
        body = m2.group(1).strip() if m2 else name_wo_unisex

    is_puma_x = prefix.lower().startswith("puma x")
    gender_word = "Unisex" if has_unisex else gender_word_to_add
    insert_before_second_last = gender_word_to_add in ("Boy's", "Girl's")

    pieces_body = body
    if gender_word and insert_before_second_last and body:
        words = body.split(" ")
        age_words = {"youth", "kids", "infants", "infant", "junior", "juniors", "toddler", "toddlers"}
        if len(words) >= 2 and words[-1].lower() in age_words:
            insert_idx = len(words) - 2
        else:
            insert_idx = max(0, len(words) - 1)
        words.insert(insert_idx, gender_word)
        pieces_body = " ".join(words)
        gender_word = None

    pieces = ["[NEW]"] if prefix_new_puma else []
    if prefix_new_puma or is_puma_x:
        pieces.append(prefix)
    if gender_word and not is_puma_x and not gender_word_at_end:
        pieces.append(gender_word)
    if pieces_body:
        pieces.append(pieces_body)
    if gender_word and (is_puma_x or gender_word_at_end):
        pieces.append(gender_word)

    color_name = clean_color_name(search_color)
    if color_name:
        pieces.append(f"({color_name})")

    result = " ".join(p for p in pieces if p)
    return re.sub(r"\s{2,}", " ", result).strip()


# ============================================================================
# Zalora-flavoured product title (no PUMA prefix; Unisex/PUMA-x handled
# differently; Boy's/Girl's inserted before the second-to-last word)
# ============================================================================

def build_item_title_zalora(row, g):
    regional_name = str(g(row, "RegionalDisplayName") or "").strip()
    age_group = str(g(row, "AgeGroup") or "").strip()
    gender = str(g(row, "Gender") or "").strip()
    search_color = g(row, "SearchColorName")

    name = apply_name_replacements(regional_name)
    name_lower = name.lower()
    has_unisex = "unisex" in name_lower
    has_gender_word = bool(re.search(r"\b(men|women|man|woman|boy'?s|girl'?s|male|female)\b", name_lower))

    gender_word_to_add = None
    gender_word_at_end = False

    if not (has_unisex or has_gender_word):
        if age_group in ADULT_LIKE_AGES:
            if gender == "Unisex":
                gender_word_to_add = "Unisex"
            elif gender == "Male":
                gender_word_to_add = "Men"
                gender_word_at_end = True
            elif gender == "Female":
                gender_word_to_add = "Women"
                gender_word_at_end = True
        elif age_group in YOUTH_LIKE_AGES:
            if gender == "Male":
                gender_word_to_add = "Boy's"
            elif gender == "Female":
                gender_word_to_add = "Girl's"
            elif gender == "Unisex":
                gender_word_to_add = "Unisex"

    if has_unisex:
        name_wo_unisex = re.sub(r"\bUnisex\b", "", name, flags=re.IGNORECASE)
        name_wo_unisex = re.sub(r"\s{2,}", " ", name_wo_unisex).strip()
    else:
        name_wo_unisex = name

    # PUMA x collabs: strip the "PUMA x " wording entirely; Unisex behaves
    # like the normal case (goes to the beginning).
    m = re.match(r"^PUMA\s*[xX]\s+(.*)$", name_wo_unisex)
    body = m.group(1).strip() if m else name_wo_unisex

    gender_word = "Unisex" if has_unisex else gender_word_to_add
    insert_before_second_last = gender_word_to_add in ("Boy's", "Girl's")

    pieces_body = body
    if gender_word and insert_before_second_last and body:
        words = body.split(" ")
        insert_idx = max(0, len(words) - 2)
        words.insert(insert_idx, gender_word)
        pieces_body = " ".join(words)
        gender_word = None

    pieces = []
    if gender_word and not gender_word_at_end:
        pieces.append(gender_word)
    if pieces_body:
        pieces.append(pieces_body)
    if gender_word and gender_word_at_end:
        pieces.append(gender_word)

    color_name = clean_color_name(search_color)
    if color_name:
        pieces.append(f"({color_name})")

    result = " ".join(p for p in pieces if p)
    return re.sub(r"\s{2,}", " ", result).strip()


# ============================================================================
# Size builders
# ============================================================================

LAZADA_SIZE_REPLACEMENTS = OrderedDict([
    ("OSFA", "One size"),
    ("Mini", "Int:XS"),
    ("Kids", "Int:S"),
    ("Youth", "Int:M"),
    ("Adult", "Int:L"),
    ("UA", "Int:S"),
    ("Y", "yrs"),
])


def _size_str(size_uk):
    if size_uk is None:
        return None
    if isinstance(size_uk, (datetime.datetime, datetime.date)):
        # Excel misread a size range such as "6-8" as a date (day-month): decode back to "d-m"
        return f"{size_uk.day}-{size_uk.month}"
    try:
        f = float(size_uk)
        return str(int(f)) if f.is_integer() else str(f)
    except (ValueError, TypeError):
        return str(size_uk).strip()


def build_lazada_size(row, g, region):
    division = str(g(row, "ProductDivision") or "").strip()
    size_uk = g(row, "SizeUK")
    regional_name = str(g(row, "RegionalDisplayName") or "")
    size_str = _size_str(size_uk)
    if size_str is None:
        return ""

    if division == "Footwear":
        prefix = "US:" if region == "PH" else "UK:"
        return f"{prefix}{size_str}"

    if "sock" in regional_name.lower():
        return f"Int:{size_str}"

    val = size_str
    for old, new in LAZADA_SIZE_REPLACEMENTS.items():
        if val.strip().lower() == old.lower():
            val = new
            break
    else:
        if val.endswith("Y"):
            val = val[:-1] + " yrs"

    if val == "One size":
        return "Int:One size"
    if val.startswith("Int:"):
        return val
    try:
        float(val)
        return f"UK:{val}"
    except ValueError:
        pass
    return f"Int:{val}"


def build_shopee_size(row, g):
    division = str(g(row, "ProductDivision") or "").strip()
    size_uk = g(row, "SizeUK")
    regional_name = str(g(row, "RegionalDisplayName") or "")
    size_str = _size_str(size_uk)
    if size_str is None:
        return ""

    if division == "Footwear":
        return f"UK:{size_str}"

    if "sock" in regional_name.lower():
        return f"Int:{size_str}"

    val = size_str
    for old, new in LAZADA_SIZE_REPLACEMENTS.items():
        if val.strip().lower() == old.lower():
            val = new
            break
    else:
        if val.endswith("Y"):
            val = val[:-1] + " yrs"

    if val == "One size":
        return "Int:One size"
    if val.startswith("Int:"):
        return val
    return f"Int:{val}"


ZALORA_SIZE_REPLACEMENTS = {
    "adult": "One Size",
    "youth": "M",
    "kids": "S",
    "ua": "S",
    "osfa": "One Size",
    "2xl": "XXL",
    "3xl": "XXXL",
    "4xl": "XXXXL",
    "5xl": "XXXXXL",
    "6xl": "XXXXXXL",
    "7xl": "XXXXXXXL",
}


def build_zalora_size(row, g):
    size_str = _size_str(g(row, "SizeUK"))
    if size_str is None:
        return ""
    replacement = ZALORA_SIZE_REPLACEMENTS.get(size_str.strip().lower())
    return replacement if replacement is not None else size_str


def size_sort_key(size_value, division):
    if division == "Footwear":
        m = re.match(r"^[A-Za-z]*:?(\d+(\.\d+)?)", size_value)
        if m:
            return (1, float(m.group(1)), size_value)
        return (2, 0, size_value)
    core_m = re.match(r"^[A-Za-z]*:?(.*)$", size_value)
    core = core_m.group(1) if core_m else size_value
    for i, s in enumerate(SIZE_ORDER):
        if core.strip().lower() == s.lower():
            return (0, i, size_value)
    m = re.match(r"^(\d+(\.\d+)?)", core)
    if m:
        return (1, float(m.group(1)), size_value)
    return (2, 0, size_value)


# ============================================================================
# LongDescription parsing
# ============================================================================

LAZADA_TEXT_CLEAN = [
    (r"learn more(?: at|:)?\s*(?:https?://)?(?:about\.)?puma\.com/forever[\s-]?better", ""),
    (r"learn more at bettercotton\.org/massbalance", ""),
    (r"www\.leatherworkinggroup\.com", ""),
]


def clean_lazada_text(text):
    t = str(text or "")
    for pattern, repl in LAZADA_TEXT_CLEAN:
        t = re.sub(pattern, repl, t, flags=re.IGNORECASE)
    return re.sub(r"[ \t]{2,}", " ", t).strip()


def extract_product_story_p(long_description):
    """Lazada-flavoured: 'description=<p>...</p>' with a plain-text fallback
    when the source has no <p> tag."""
    ld = str(long_description or "")
    if not ld:
        return ""
    story_match = re.search(r"<h3>\s*PRODUCT STORY\s*</h3>(.*?)(?=<h3>|$)", ld, flags=re.IGNORECASE | re.DOTALL)
    section = story_match.group(1) if story_match else ld
    p_match = re.search(r"(<p>.*?</p>)", section, flags=re.IGNORECASE | re.DOTALL)
    if p_match:
        return f"description={clean_lazada_text(p_match.group(1))}"
    text = clean_lazada_text(section)
    return f"description=<p>{text}</p>" if text else ""


def extract_details_section(long_description):
    """Lazada-flavoured: 'productstory=<h3>...' through end of that section."""
    ld = str(long_description or "")
    if not ld:
        return ""
    h3_matches = list(re.finditer(r"<h3>.*?</h3>", ld, flags=re.IGNORECASE | re.DOTALL))
    details_h3 = next((m for m in h3_matches if "product story" not in m.group(0).lower()), None)
    if details_h3 is None:
        return ""
    return f"productstory={clean_lazada_text(ld[details_h3.start():])}"


def _clean_desc_fragment(text, strip_promo=True):
    t = clean_lazada_text(text) if strip_promo else str(text or "")
    t = re.sub(r"<[^>]+>", "", t)
    return re.sub(r"\s{2,}", " ", t).strip()


def build_shopee_description_1(long_description, style_no, strip_promo=True):
    """Shopee: story paragraph + FEATURES & BENEFITS bullets + DETAILS bullets
    (+ 'Style : <no>' as the last DETAILS point). The story is taken from the
    <p> tag, or - when the source has no <p> - from the plain text that follows
    the PRODUCT STORY heading."""
    ld = str(long_description or "")
    if not ld:
        return ""
    ld = re.sub(r"&amp;", "&", ld, flags=re.IGNORECASE)

    story = ""
    sm = re.search(r"<h3>\s*PRODUCT STORY\s*</h3>(.*?)(?=<h3>|$)", ld, flags=re.IGNORECASE | re.DOTALL)
    section = sm.group(1) if sm else ld
    pm = re.search(r"<p[^>]*>(.*?)</p>", section, flags=re.IGNORECASE | re.DOTALL)
    if pm:
        story = _clean_desc_fragment(pm.group(1), strip_promo)
    if not story:
        story = _clean_desc_fragment(section, strip_promo)

    def items(heading):
        m = re.search(r"<h3>\s*" + heading + r"\s*</h3>\s*<ul>(.*?)</ul>", ld, flags=re.IGNORECASE | re.DOTALL)
        if not m:
            return []
        vals = [_clean_desc_fragment(i, strip_promo) for i in re.findall(r"<li>(.*?)</li>", m.group(1), flags=re.IGNORECASE | re.DOTALL)]
        return [v for v in vals if v]

    fb_items = items(r"FEATURES\s*&\s*BENEFITS")
    details_items = items(r"DETAILS")

    parts = [story, ""]
    if fb_items:
        parts.append("FEATURES & BENEFITS")
        parts += [f"- {i}" for i in fb_items]
        parts.append("")
    parts.append("DETAILS")
    parts += [f"- {i}" for i in details_items]
    if style_no:
        parts.append(f"- Style : {style_no}")
    return "\n".join(parts).strip()


ZALORA_FRAGMENT_CLEAN_PATTERNS = [
    (r"\[?\s*www\.leatherworkinggroup\.com\s*\]?\s*\(?\s*https?://www\.leatherworkinggroup\.com\s*\)?", ""),
    (r"www\.leatherworkinggroup\.com", ""),
    (r"learn more at puma\.com/foreverbetter", ""),
    (r"learn more at bettercotton\.org/massbalance", ""),
    (r"learn more:\s*https://about\.puma\.com/forever-better", ""),
    (r"learn more:\s*puma\.com/forever-better", ""),
    (r"<br\s*/>", ""),
    (r"</h3>", ""),
    (r"<h3>", ""),
    (r"</ul>", ""),
    (r"</br>", ""),
    (r"<br>", ""),
    (r'<meta charset="utf-8"\s*/>\s*<p dir="ltr">', ""),
    (r"<strong>", ""),
    (r"</strong>", ""),
    (r"</p(?!>)", ""),
    (r"\u00e2\u20ac\u00af", ""),
    (r"<em>", ""),
    (r"</em>", ""),
    (r"<span[^>]*>[\u2014\u2013]</span>", ""),
]


def _clean_zalora_fragment(text):
    if text is None:
        return ""
    t = str(text)
    for pattern, repl in ZALORA_FRAGMENT_CLEAN_PATTERNS:
        t = re.sub(pattern, repl, t, flags=re.IGNORECASE)
    return re.sub(r"\s{2,}", " ", t).strip()


def build_zalora_description_1(long_description):
    """Zalora: story paragraph + FEATURES & BENEFITS bullets + DETAILS bullets
    (no Style line). The story comes from the <p> tag, or - when the source has
    no <p> - from the plain text after the PRODUCT STORY heading."""
    ld = str(long_description or "")
    if not ld:
        return ""
    ld_norm = re.sub(r"&amp;", "&", ld, flags=re.IGNORECASE)

    def clean(t):
        return re.sub(r"<[^>]+>", "", _clean_zalora_fragment(t)).strip()

    sm = re.search(r"<h3>\s*PRODUCT STORY\s*</h3>(.*?)(?=<h3>|$)", ld_norm, flags=re.IGNORECASE | re.DOTALL)
    section = sm.group(1) if sm else ld_norm
    pm = re.search(r"<p[^>]*>(.*?)</p>", section, flags=re.IGNORECASE | re.DOTALL)
    p_text = clean(pm.group(1)) if pm else ""
    if not p_text:
        p_text = clean(section)

    def items(heading):
        m = re.search(r"<h3>\s*" + heading + r"\s*</h3>\s*<ul>(.*?)</ul>", ld_norm, flags=re.IGNORECASE | re.DOTALL)
        if not m:
            return []
        vals = [clean(i) for i in re.findall(r"<li>(.*?)</li>", m.group(1), flags=re.IGNORECASE | re.DOTALL)]
        return [v for v in vals if v]

    fb_items = items(r"FEATURES\s*&\s*BENEFITS")
    details_items = items(r"DETAILS")

    parts = [p_text, ""]
    if fb_items:
        parts.append("FEATURES & BENEFITS")
        parts += [f"- {i}" for i in fb_items]
        parts.append("")
    if details_items:
        parts.append("DETAILS")
        parts += [f"- {i}" for i in details_items]
    return "\n".join(parts).strip()


def build_short_description(row, g):
    """Lazada-flavoured <ul><li>...</li></ul> spec sheet."""
    fields = [
        ("Brand", g(row, "Brand")),
        ("Color Name", clean_color_name(g(row, "SearchColorName"))),
        ("Gender", g(row, "Gender")),
        ("Activity Group", g(row, "ActivityGroup")),
        ("Collection", g(row, "Collection")),
        ("Material", g(row, "Material")),
        ("Material Local", g(row, "MaterialLocal")),
        ("Upper Material", g(row, "Upper")),
        ("Mid Sole Material", g(row, "MidSole")),
        ("Outer Sole Material", g(row, "OuterSole")),
        ("Shell Material", g(row, "Shell")),
        ("Toe Type", g(row, "ToeType")),
        ("Heel Type", g(row, "HeelType")),
        ("Fastener", g(row, "Fastener")),
        ("Fit", g(row, "Fit")),
        ("PUMA Technology", g(row, "PumaTechnology")),
        ("Technology Purpose", g(row, "TechnologyPurpose")),
        ("Style Number", g(row, "StyleNo")),
    ]
    lis = [f"<li>{label} : {val}</li>" for label, val in fields if val not in (None, "")]
    return "<ul>" + "".join(lis) + "</ul>"


# ============================================================================
# Size-chart lookup (Lazada / Shopee share this table)
# ============================================================================

_SC = {
    "Cap": "https://imageserver.graas.ai/services/uploads/s3/ng1I/a870_3dac20_file.jpg",
    "Mens Footwear": "https://imageserver.graas.ai/services/uploads/s3/KoSh/b11b_3dac20_file.jpg",
    "Women Footwear": "https://imageserver.graas.ai/services/uploads/s3/oVen/afcd_3dac20_file.jpg",
    "Kids Footwear": "https://imageserver.graas.ai/services/uploads/s3/Y0li/b07e_3dac20_file.jpg",
    "Infaunt Footwear": "https://imageserver.graas.ai/services/uploads/s3/jZXu/bb5a_3dac20_file.jpg",
    "Men Tops": "https://imageserver.graas.ai/services/uploads/s3/WNB3/bb09_3dac20_file.jpg",
    "Mens Btm": "https://imageserver.graas.ai/services/uploads/s3/nb0K/5d20_3dac20_file.jpg",
    "Men socks": "https://imageserver.graas.ai/services/uploads/s3/HkCb/883d_3dac20_file.jpg",
    "Women Tops": "https://imageserver.graas.ai/services/uploads/s3/xUqp/5e6b_3dac20_file.jpg",
    "Women Skirt": "https://imageserver.graas.ai/services/uploads/s3/6jmZ/8147_3dac20_file.jpg",
    "Women Dresses": "https://imageserver.graas.ai/services/uploads/s3/6jmZ/8147_3dac20_file.jpg",
    "Women Bra": "https://imageserver.graas.ai/services/uploads/s3/To5A/6620_3dac20_file.jpg",
    "Womens Btm": "https://imageserver.graas.ai/services/uploads/s3/11pvC/26ae_3dac20_file.jpg",
    "Womens Socks": "https://imageserver.graas.ai/services/uploads/s3/HkCb/883d_3dac20_file.jpg",
    "Boys Tops": "https://imageserver.graas.ai/services/uploads/s3/79mF/079b_3dac20_file.jpg",
    "Kids Clothing": "https://imageserver.graas.ai/services/uploads/s3/qicI/b856_3dac20_file.jpg",
    "Girls Tops": "https://imageserver.graas.ai/services/uploads/s3/DcEq/84c8_3dac20_file.jpg",
    "Infant Clothing": "https://imageserver.graas.ai/services/uploads/s3/FUto/5c84_3dac20_file.jpg",
}

_TOPS_LIKE = ("Tops", "Jackets", "Performance Tees", "Layering", "Suits", "Polos")
_BOTTOMS_LIKE = ("Bottoms", "Shorts", "Pants")


def get_size_chart(row, g, with_template_attr=True):
    """Returns (template_attribute_1, size_chart_url) per the size-chart rules."""
    division = str(g(row, "ProductDivision") or "").strip()
    age_group = str(g(row, "AgeGroup") or "").strip()
    gender = str(g(row, "Gender") or "").strip()
    article_group = str(g(row, "ArticleGroup") or "").strip()
    article_type = str(g(row, "ArticleType") or "").strip()

    adult_like = age_group in ("Adults", "Youth + Adults", "All Ages")
    youth_like = age_group in ("Youth", "Pre-School")
    infant = age_group in ("Infant", "Infants")

    name = None
    if division == "Accessories":
        if (adult_like or youth_like) and gender in ("Unisex", "Male", "Youth", "Pre-School", "Infants", "Infant") \
                and article_group == "Headwear":
            name = "Cap"
    elif division == "Footwear":
        if adult_like and gender in ("Unisex", "Male"):
            name = "Mens Footwear"
        elif adult_like and gender == "Female":
            name = "Women Footwear"
        elif youth_like:
            name = "Kids Footwear"
        elif infant:
            name = "Infaunt Footwear"
    elif division == "Apparel":
        if adult_like and gender in ("Unisex", "Male"):
            if article_group in _TOPS_LIKE:
                name = "Men Tops"
            elif article_group in _BOTTOMS_LIKE:
                name = "Mens Btm"
            elif article_group == "Socks":
                name = "Men socks"
        elif adult_like and gender == "Female":
            if article_group in _TOPS_LIKE:
                name = "Women Tops"
            elif article_group == "Skirts & Dresses":
                name = "Women Dresses" if article_type == "Dresses" else "Women Skirt"
            elif article_group == "Skirts":
                name = "Women Skirt"
            elif article_group == "Dresses":
                name = "Women Dresses"
            elif article_group == "Underwear":
                name = "Women Bra"
            elif article_group in _BOTTOMS_LIKE:
                name = "Womens Btm"
            elif article_group == "Socks":
                name = "Womens Socks"
        elif youth_like and gender in ("Unisex", "Male"):
            if article_group in ("Tops", "Jackets"):
                name = "Boys Tops"
            elif article_group in ("Bottoms", "Shorts", "Pants", "Suits"):
                name = "Kids Clothing"
        elif youth_like and gender == "Female":
            if article_group in ("Tops", "Jackets"):
                name = "Girls Tops"
            elif article_group in ("Pants", "Shorts", "Suits", "Skirts & Dresses", "Bottoms"):
                name = "Kids Clothing"
        elif infant:
            name = "Infant Clothing"

    if name is None:
        return None, None
    return (f"sizechart={name}" if with_template_attr else None), _SC[name]


def get_shopee_size_chart_url(row, g):
    """Shopee size chart rules (Shopee_Prompt section 15). Accessories have no
    ArticleGroup condition in that prompt, so none is applied."""
    division = str(g(row, "ProductDivision") or "").strip()
    age = str(g(row, "AgeGroup") or "").strip()
    gender = str(g(row, "Gender") or "").strip()
    ag = str(g(row, "ArticleGroup") or "").strip()

    adult = age in ("Adults", "Youth + Adults", "All Ages")
    youth = age in ("Youth", "Pre-School")
    infant = age in ("Infant", "Infants")
    male_like = gender in ("Unisex", "Male")

    CAP = _SC["Cap"]; MEN_TOPS = _SC["Men Tops"]; MEN_BTM = _SC["Mens Btm"]
    if division == "Accessories":
        if (adult or youth) and gender in ("Unisex", "Male", "Youth", "Pre-School", "Infants", "Infant"):
            return CAP
        return None
    if division == "Footwear":
        if adult and male_like:
            return _SC["Mens Footwear"]
        if adult and gender == "Female":
            return _SC["Women Footwear"]
        if youth:
            return _SC["Kids Footwear"]
        if infant:
            return _SC["Infaunt Footwear"]
        return None
    if division == "Apparel":
        if infant:
            return _SC["Infant Clothing"]
        if adult and male_like:
            if ag in ("Tops", "Jackets", "Performance Tees", "Layering", "Suits", "Polos"):
                return MEN_TOPS
            if ag in ("Bottoms", "Pants", "Shorts", "Socks"):
                return MEN_BTM
        elif adult and gender == "Female":
            if ag in ("Tops", "Jackets", "Performance Tees", "Polos", "Suits"):
                return _SC["Women Tops"]
            if ag in ("Skirts & Dresses", "Skirts", "Dresses"):
                return _SC["Women Skirt"]
            if ag == "Underwear":
                return _SC["Women Bra"]
            if ag in ("Bottoms", "Shorts", "Pants", "Socks"):
                return _SC["Womens Btm"]
        elif youth and male_like:
            if ag in ("Tops", "Jackets", "Polos"):
                return _SC["Boys Tops"]
            if ag in ("Bottoms", "Shorts", "Pants", "Suits"):
                return _SC["Kids Clothing"]
        elif youth and gender == "Female":
            if ag in ("Tops", "Jackets", "Polos"):
                return _SC["Girls Tops"]
            if ag in ("Bottoms", "Shorts", "Pants", "Suits", "Skirts & Dresses", "Skirts", "Dresses"):
                return _SC["Kids Clothing"]
    return None


# ============================================================================
# LAZADA processor
# ============================================================================

LAZADA_HEADERS = [
    "Graas SKU", "Status", "Remarks", "Seller SKU", "Product Name", "Product Name (English)",
    "Product Description 1", "Product Description 2", "Product Description 3",
    "Product Description(English) 1", "Product Description(English) 2", "Product Description(English) 3",
    "Total variation", "Variation 1", "Variation 2", "Variation 3",
    "Short Description", "Product Highlights (English)", "SRP", "Sale Start Date", "Sale End Date",
    "RRP", "Currency Code", "Quantity", "Product Image URL(s)", "Category ID", "Tax Class",
    "Brand", "Model", "Warranty Type", "Package Weight (kg)", "Package Height(cm)",
    "Package Length(cm)", "Package Width(cm)", "What's in the Box", "What's in the Box(English)",
    "Size chart Image URL",
] + [f"Product Specification {i}" for i in range(1, 26)] + [
    "Template Attribute 1", "Template Attribute 2", "Template Attribute 3",
    "Template Attribute 4", "Template Attribute 5", "Post As Non Variant",
]


def process_lazada(input_file, ecom_file, category_file, image_file, region):
    headers, rows, col = load_input_rows(input_file)
    g = make_getter(col)

    rrp_lookup = build_rrp_lookup(ecom_file, region)
    category_lookup = build_category_lookup(category_file)
    item_spec_lookup = build_item_spec_lookup(category_file, 3, 10)
    image_lookup = build_image_lookup(image_file)
    currency = REGION_CURRENCY.get(region, "")

    groups = defaultdict(list)
    order = []
    for r in rows:
        cn = str(g(r, "ColorNumber"))
        if cn not in groups:
            order.append(cn)
        groups[cn].append(r)

    output_rows = []
    for cn in order:
        rows_for_cn = sorted(groups[cn], key=lambda r: size_sort_key(build_lazada_size(r, g, region), str(g(r, "ProductDivision") or "")))
        total_variation = len(rows_for_cn)
        parent_row = rows_for_cn[0]
        product_name = build_product_name(parent_row, g, prefix_new_puma=True)
        category_id, _ = get_category_and_subcat(parent_row, g, category_lookup)
        template_attr1, size_chart_url = get_size_chart(parent_row, g)
        rrp_val = rrp_lookup.get(cn)
        image_urls = image_lookup.get(cn, "")
        whats_in_box = f"1 X {product_name}"

        first_child = rows_for_cn[0]
        first_color_family = g(first_child, "ColorName") or ""
        first_size_variation = build_lazada_size(first_child, g, region)
        parent_short_desc = build_short_description(first_child, g)
        template_attr2 = extract_product_story_p(g(parent_row, "LongDescription"))
        template_attr3 = extract_details_section(g(parent_row, "LongDescription"))

        parent_out = {h: "" for h in LAZADA_HEADERS}
        parent_out.update({
            "Seller SKU": cn, "Product Name": product_name,
            "Product Description 1": "userTemplate-PumaAccessories",
            "Total variation": total_variation, "Variation 1": "color_family", "Variation 2": "size",
            "Short Description": parent_short_desc,
            "Product Specification 1": f'sku.color_family=["{first_color_family}",]' if first_color_family else "",
            "Product Specification 2": f'sku.size=["{first_size_variation}",]' if first_size_variation else "",
            "RRP": rrp_val, "Currency Code": currency, "Quantity": 0,
            "Product Image URL(s)": image_urls, "Category ID": category_id if category_id is not None else "",
            "Tax Class": "default", "Brand": "PUMA", "Model": cn, "Warranty Type": "No Warranty",
            "Package Weight (kg)": 0.5, "Package Height(cm)": 15, "Package Length(cm)": 12, "Package Width(cm)": 12,
            "What's in the Box": whats_in_box, "Size chart Image URL": size_chart_url or "",
            "Template Attribute 1": template_attr1 or "", "Template Attribute 2": template_attr2,
            "Template Attribute 3": template_attr3,
        })
        spec_values = item_spec_lookup.get(_id_key(category_id), {})
        for n, template in spec_values.items():
            parent_out[f"Product Specification {n}"] = template
        output_rows.append(parent_out)

        for row in rows_for_cn:
            ean = g(row, "EAN")
            color_family = g(row, "ColorName") or ""
            size_variation = build_lazada_size(row, g, region)
            out = {h: "" for h in LAZADA_HEADERS}
            out.update({
                "Seller SKU": str(ean) if ean is not None else "", "Product Name": product_name,
                "Product Description 1": "userTemplate-PumaAccessories",
                "Variation 1": color_family, "Variation 2": size_variation,
                "RRP": rrp_val, "Currency Code": currency, "Quantity": 0,
                "Product Image URL(s)": image_urls, "Category ID": category_id if category_id is not None else "",
                "Tax Class": "default", "Brand": "PUMA", "Model": cn, "Warranty Type": "No Warranty",
                "Package Weight (kg)": 0.5, "Package Height(cm)": 15, "Package Length(cm)": 12, "Package Width(cm)": 12,
                "What's in the Box": whats_in_box, "Size chart Image URL": size_chart_url or "",
                "Product Specification 1": f'sku.color_family=["{color_family}",]' if color_family else "",
                "Product Specification 2": f'sku.size=["{size_variation}",]' if size_variation else "",
            })
            output_rows.append(out)

    return LAZADA_HEADERS, output_rows


# ============================================================================
# SHOPEE processor
# ============================================================================

SHOPEE_SHIPPING_SERVICE = {
    "PH": "Standard Local:40.00",
    "SG": "Doorstep Delivery:1.75",
    "MY": "Doorstep Delivery:1.75",
}

SHOPEE_HEADERS = [
    "Graas SKU", "Status", "Remarks", "Seller SKU", "Product Name",
    "Product Description 1", "Product Description 2", "Product Description 3",
    "Total variation", "Variation 1", "Variation 2", "Variation 3", "tags",
    "RRP", "Currency Code", "SRP", "Sale Start Date", "Sale End Date", "Quantity",
    "Product Image URL(s)", "Category ID", "Shipping Service Details",
    "Weight (Kg)", "Package Length(cm)", "Package Width(cm)", "Package Height(cm)",
    "Size chart Image URL", "Shipping Duration",
] + [f"Product Specification {i}" for i in range(1, 26)]


def process_shopee(input_file, ecom_file, category_file, image_file, region):
    headers, rows, col = load_input_rows(input_file)
    g = make_getter(col)

    rrp_lookup = build_rrp_lookup(ecom_file, region)
    category_lookup = build_category_lookup(category_file)
    item_spec_lookup = build_item_spec_lookup(category_file, 1, 10)
    image_lookup = build_image_lookup(image_file)
    currency = REGION_CURRENCY.get(region, "")
    shipping_service = SHOPEE_SHIPPING_SERVICE.get(region, "")

    groups = defaultdict(list)
    order = []
    for r in rows:
        cn = str(g(r, "ColorNumber"))
        if cn not in groups:
            order.append(cn)
        groups[cn].append(r)

    output_rows = []
    for cn in order:
        rows_for_cn = sorted(groups[cn], key=lambda r: size_sort_key(build_shopee_size(r, g), str(g(r, "ProductDivision") or "")))
        total_variation = len(rows_for_cn)
        parent_row = rows_for_cn[0]
        product_name = build_product_name(parent_row, g, prefix_new_puma=True)
        category_id, _ = get_category_and_subcat(parent_row, g, category_lookup)
        size_chart_url = get_shopee_size_chart_url(parent_row, g)
        rrp_val = rrp_lookup.get(cn)
        image_urls = image_lookup.get(cn, "")
        style_no = g(parent_row, "StyleNo")
        product_desc_1 = build_shopee_description_1(g(parent_row, "LongDescription"), style_no)

        parent_out = {h: "" for h in SHOPEE_HEADERS}
        parent_out.update({
            "Seller SKU": cn, "Product Name": product_name, "Product Description 1": product_desc_1,
            "Total variation": total_variation, "Variation 1": "Color", "Variation 2": "Size",
            "RRP": rrp_val, "Currency Code": currency, "Quantity": 0,
            "Product Image URL(s)": image_urls, "Category ID": category_id if category_id is not None else "",
            "Shipping Service Details": shipping_service, "Weight (Kg)": 0.5,
            "Package Length(cm)": 12, "Package Width(cm)": 12, "Package Height(cm)": 15,
            "Size chart Image URL": size_chart_url or "",
        })
        spec_values = {n: v for n, v in item_spec_lookup.get(_id_key(category_id), {}).items()
                       if f"Product Specification {n}" in parent_out}
        for n, value in spec_values.items():
            parent_out[f"Product Specification {n}"] = value
        output_rows.append(parent_out)

        for row in rows_for_cn:
            ean = g(row, "EAN")
            color_family = g(row, "ColorName") or ""
            size_value = build_shopee_size(row, g)
            out = {h: "" for h in SHOPEE_HEADERS}
            out.update({
                "Seller SKU": str(ean) if ean is not None else "", "Product Name": product_name,
                "Variation 1": color_family, "Variation 2": size_value,
                "RRP": rrp_val, "Currency Code": currency, "Quantity": 0,
                "Product Image URL(s)": image_urls, "Category ID": category_id if category_id is not None else "",
                "Shipping Service Details": shipping_service, "Weight (Kg)": 0.5,
                "Package Length(cm)": 12, "Package Width(cm)": 12, "Package Height(cm)": 15,
                "Size chart Image URL": size_chart_url or "",
            })
            for n, value in spec_values.items():  # Item Spec applies to parent and child rows
                out[f"Product Specification {n}"] = value
            output_rows.append(out)

    return SHOPEE_HEADERS, output_rows


# ============================================================================
# ZALORA processor
# ============================================================================

ZALORA_HEADERS = [
    "customSKU", "itemTitle", "itemDescription1", "variation1", "variation2",
    "itemAmount", "noOfItem", "imageURI", "categoryID", "brand", "model",
    "browseNodes", "Sizesystembrand", "Gender", "SkuSupplierConfig",
    "ColorFamily", "SubcatType", "AgeGroup",
]

ZALORA_AGEGROUP_MAP = {  # PH
    "Infant": "(0-2 yrs) - Baby",
    "Pre-School": "(3-7 yrs) - Kids",
    "Youth": "(8-12 yrs) - Junior",
}
ZALORA_AGEGROUP_MAP_SG_MY = {  # SG / MY use zero-padded ranges
    "Infant": "(0-2 yrs) - Baby",
    "Pre-School": "(03-07 yrs) - Kids",
    "Youth": "(08-12 yrs) - Junior",
}

ZALORA_COLOR_FAMILY_REPLACEMENTS = {"gray": "grey", "metallic": "silver"}


def _zalora_sizesystembrand(row, g):
    division = str(g(row, "ProductDivision") or "").strip()
    age_group = str(g(row, "AgeGroup") or "").strip()
    if division == "Apparel" and age_group in ("Youth", "Infant", "Pre-School"):
        return "EU"
    size_uk = g(row, "SizeUK")
    if size_uk is None:
        return ""
    size_str = (_size_str(size_uk) or "").strip()
    if re.match(r"^-?\d+(\.\d+)?$", size_str) or re.match(r"^\d+(\.\d+)?\s*-\s*\d+(\.\d+)?$", size_str):
        return "UK"
    return "International"


def _zalora_output_gender(row, g):
    age_group = str(g(row, "AgeGroup") or "").strip()
    gender = str(g(row, "Gender") or "").strip()
    if age_group in ("All Ages", "Adults", "Youth + Adults"):
        return gender
    elif age_group in ("Youth", "Infant", "Pre-School"):
        return {"Male": "Boys", "Female": "Girls", "Unisex": "Unisex-kids"}.get(gender, gender)
    return gender


def process_zalora(input_file, ecom_file, category_file, image_file, region):
    headers, rows, col = load_input_rows(input_file)
    g = make_getter(col)

    rrp_lookup = build_rrp_lookup(ecom_file, region)
    category_lookup = build_category_lookup(category_file)
    browse_lookup = build_browse_nodes_lookup(category_file)
    image_lookup = build_image_lookup(image_file)
    age_map = ZALORA_AGEGROUP_MAP if region == "PH" else ZALORA_AGEGROUP_MAP_SG_MY

    groups = defaultdict(list)
    order = []
    for r in rows:
        cn = str(g(r, "ColorNumber"))
        if cn not in groups:
            order.append(cn)
        groups[cn].append(r)

    output_rows = []
    for cn in order:
        rows_for_cn = sorted(groups[cn], key=lambda r: size_sort_key(build_zalora_size(r, g), str(g(r, "ProductDivision") or "")))
        representative_row = rows_for_cn[0]
        item_title = build_item_title_zalora(representative_row, g)
        category_id, _path = get_category_and_subcat(representative_row, g, category_lookup)
        subcat_type, browse_node = browse_lookup.get(_id_key(category_id), (None, None))
        image_url = image_lookup.get(cn, "")
        rrp_val = rrp_lookup.get(cn)

        for row in rows_for_cn:
            ean = g(row, "EAN")
            color_family = clean_color_name(g(row, "SearchColorName")).lower()
            color_family = ZALORA_COLOR_FAMILY_REPLACEMENTS.get(color_family, color_family)
            size_value = build_zalora_size(row, g)
            style_no = g(row, "StyleNo")
            age_group = str(g(row, "AgeGroup") or "").strip()

            out = {h: "" for h in ZALORA_HEADERS}
            out.update({
                "customSKU": str(ean) if ean is not None else "",
                "itemTitle": item_title,
                "itemDescription1": build_zalora_description_1(g(row, "LongDescription")),
                "variation1": g(row, "ColorName") or "",
                "variation2": size_value,
                "itemAmount": rrp_val,
                "noOfItem": 0,
                "imageURI": image_url,
                "categoryID": category_id if category_id is not None else "",
                "brand": "PUMA",
                "model": style_no if style_no is not None else "",
                "browseNodes": browse_node if browse_node is not None else "",
                "Sizesystembrand": _zalora_sizesystembrand(row, g),
                "Gender": _zalora_output_gender(row, g),
                "SkuSupplierConfig": cn,
                "ColorFamily": color_family,
                "SubcatType": subcat_type if subcat_type is not None else "",
                "AgeGroup": age_map.get(age_group, ""),
            })
            output_rows.append(out)

    return ZALORA_HEADERS, output_rows


# ============================================================================
# TIKTOK
# ============================================================================

TIKTOK_HEADERS = [
    "Main Category", "Category", "Article No", "Brand", "Product name", "Product description",
    "Main image", "Image 2", "Image 3", "Image 4", "Image 5", "Image 6", "Image 7",
    "Product Image 8", "Product Image 9",
    "Primary variation name (theme)", "Primary variation value (option)", "Primary variation image 1",
    "Secondary variation name (theme)", "Secondary variation value (option)",
    "Parcel weight(g)", "Parcel length(cm)", "Parcel width(cm)", "Parcel height(cm)",
    "Retail Price (Local Currency)", "Quantity", "Seller SKU", "Size Chart",
]

TIKTOK_DEFAULT_DESC = ("PUMA memastikan anda sentiasa selangkah di hadapan dengan teknologi inovatif "
                       "yang diterapkan dalam reka bentuk kasut dan pakaian kami.")

_MY_GENDER = {"Unisex": "Uniseks", "Male": "Lelaki", "Female": "Wanita"}
_ACC_NOUN = {"Headwear": "Topi", "Bags": "Beg", "Balls": "Bola", "Gloves": "Sarung Tangan",
             "Sportbands": "Aksesori Kepala", "Waterbottles": "Botol", "Socks": "Stokin"}


def tiktok_malay_suffix(row, g):
    """Malay suffix appended to the product name (', Topi Uniseks' etc.).
    Returns '' when the prompt has no rule for the combination."""
    division = str(g(row, "ProductDivision") or "").strip()
    age = str(g(row, "AgeGroup") or "").strip()
    gender = str(g(row, "Gender") or "").strip()
    ag = str(g(row, "ArticleGroup") or "").strip()
    at = str(g(row, "ArticleType") or "").strip()

    adult = age in ("Adults", "Youth + Adults", "All Ages")
    youth = age == "Youth"
    kids = age in ("Pre-School", "Infant", "Infants")
    if adult:
        who = _MY_GENDER.get(gender)
    elif youth or kids:
        who = "Kanak-kanak" if division != "Apparel" or kids else "Remaja"
    else:
        who = None
    if not who:
        return ""

    if division == "Accessories":
        noun = _ACC_NOUN.get(ag)
        return f"{noun} {who}" if noun else ""

    if division == "Footwear":
        if at in ("Ballerina", "Low Boot", "Mid Boot", "High Boot"):
            return f"Kasut {who}"
        if at == "Sandal":
            return f"Selipar {who}"
        return ""

    if division == "Apparel":
        noun = None
        if at == "Dresses":
            noun = "Baju"
        elif ag in ("Tops", "Performance Tees", "Performances Tees", "Polos"):
            noun = "Baju"
        elif ag == "Suits" and (youth or kids or gender == "Unisex"):
            noun = "Baju"
        elif ag in ("Jackets", "Layering"):
            noun = "Jaket"
        elif ag in ("Bottoms", "Pants"):
            noun = "Seluar"
        elif ag == "Shorts":
            noun = "Seluar Pendek"
        elif ag == "Socks":
            noun = "Stokin"
        elif ag in ("Skirts & Dresses", "Skirts") and (youth or kids or gender == "Female"):
            noun = "Kain"
        elif ag == "Underwear" and (youth or kids or gender == "Female"):
            noun = "Baju Dalam"
        return f"{noun} {who}" if noun else ""
    return ""


def get_tiktok_size_chart_url(row, g):
    division = str(g(row, "ProductDivision") or "").strip()
    age = str(g(row, "AgeGroup") or "").strip()
    gender = str(g(row, "Gender") or "").strip()
    ag = str(g(row, "ArticleGroup") or "").strip()

    adult = age in ("Adults", "Youth + Adults", "All Ages")
    youth = age in ("Youth", "Pre-School")
    infant = age in ("Infant", "Infants")
    male_like = gender in ("Unisex", "Male")
    tops = ("Tops", "Jackets", "Performance Tees", "Polos", "Suits", "Layering")
    bottoms = ("Bottoms", "Pants", "Shorts")

    if division == "Accessories":
        if (adult or youth) and gender in ("Unisex", "Male", "Youth", "Pre-School", "Infants", "Infant") and ag == "Headwear":
            return _SC["Cap"]
        return None
    if division == "Footwear":
        if adult and male_like:
            return _SC["Mens Footwear"]
        if adult and gender == "Female":
            return _SC["Women Footwear"]
        if youth:
            return _SC["Kids Footwear"]
        if infant:
            return _SC["Infaunt Footwear"]
        return None
    if division == "Apparel":
        if infant:
            return _SC["Infant Clothing"]
        if adult and male_like:
            if ag in tops:
                return _SC["Men Tops"]
            if ag in bottoms:
                return _SC["Mens Btm"]
            if ag == "Socks":
                return _SC["Men socks"]
        elif adult and gender == "Female":
            if ag in tops:
                return _SC["Women Tops"]
            if ag in ("Skirts & Dresses", "Skirts", "Dresses"):
                return _SC["Women Skirt"]
            if ag == "Underwear":
                return _SC["Women Bra"]
            if ag in bottoms:
                return _SC["Womens Btm"]
            if ag == "Socks":
                return _SC["Womens Socks"]
        elif youth and male_like:
            if ag in tops:
                return _SC["Boys Tops"]
            if ag in bottoms:
                return _SC["Kids Clothing"]
        elif youth and gender == "Female":
            if ag in tops:
                return _SC["Girls Tops"]
            if ag in bottoms + ("Skirts & Dresses", "Skirts", "Dresses"):
                return _SC["Kids Clothing"]
    return None


def tiktok_main_category(row, g):
    """Main Category per the TikTok prompt (section 10)."""
    division = str(g(row, "ProductDivision") or "").strip()
    age = str(g(row, "AgeGroup") or "").strip()
    gender = str(g(row, "Gender") or "").strip()
    ag = str(g(row, "ArticleGroup") or "").strip()
    at = str(g(row, "ArticleType") or "").strip()

    if age in ("Youth", "Pre-School", "Infant", "Infants"):
        return "Kids' Fashion"
    if age not in ("Adults", "All Ages", "Youth + Adults"):
        return ""
    if division == "Footwear":
        return "Shoes"
    if division == "Apparel":
        # The prompt lists Male and Female only; Unisex follows Male (same as the Socks rule).
        if gender in ("Male", "Unisex"):
            return "Menswear & Underwear"
        if gender == "Female":
            return "Womenswear & Underwear"
        return ""
    if division == "Accessories":
        if ag in ("Headwear", "Belts", "Scarves"):
            return "Accessories"
        if ag == "Sportbands":
            if at == "Hairbands":
                return "Accessories"
            if at in ("Wristbands", "Headbands", "Armbands"):
                return "Sports & Outdoor"
            return ""
        # The prompt lists Gloves/Balls twice (Accessories, then Sports & Outdoor);
        # the later, Sports & Outdoor rule is applied.
        if ag in ("Gloves", "Balls", "Waterbottles"):
            return "Sports & Outdoor"
        if ag == "Socks":
            if gender in ("Male", "Unisex"):
                return "Menswear & Underwear"
            if gender == "Female":
                return "Womenswear & Underwear"
            return ""
        if ag == "Bags":
            return "Luggage & Bags"
    return ""


def _split_images(value):
    if value in (None, ""):
        return []
    return [u for u in re.split(r"[\s,;]+", str(value).strip()) if u]


def process_tiktok(input_file, ecom_file, category_file, image_file, region):
    if region != "MY":
        raise NotImplementedError("Tiktok output is available for region MY only.")
    headers, rows, col = load_input_rows(input_file)
    g = make_getter(col)

    rrp_lookup = build_rrp_lookup(ecom_file, region)
    category_lookup = build_category_lookup(category_file)
    image_lookup = build_image_lookup(image_file)

    groups = defaultdict(list)
    order = []
    for r in rows:
        cn = str(g(r, "ColorNumber"))
        if cn not in groups:
            order.append(cn)
        groups[cn].append(r)

    image_cols = ["Main image", "Image 2", "Image 3", "Image 4", "Image 5", "Image 6", "Image 7",
                  "Product Image 8", "Product Image 9"]
    output_rows = []
    for cn in order:
        rows_for_cn = sorted(groups[cn], key=lambda r: size_sort_key(build_lazada_size(r, g, region), str(g(r, "ProductDivision") or "")))
        rep = rows_for_cn[0]
        name = build_product_name(rep, g, prefix_new_puma=True)
        suffix = tiktok_malay_suffix(rep, g)
        product_name = f"{name}, {suffix}" if suffix else name
        category_id, _ = get_category_and_subcat(rep, g, category_lookup)
        main_category = tiktok_main_category(rep, g)
        size_chart = get_tiktok_size_chart_url(rep, g) or ""
        rrp_val = rrp_lookup.get(cn)
        images = _split_images(image_lookup.get(cn))[:9]

        for row in rows_for_cn:
            ean = g(row, "EAN")
            desc = build_shopee_description_1(g(row, "LongDescription"), g(row, "StyleNo"), strip_promo=False)
            description = TIKTOK_DEFAULT_DESC + "\n\n" + desc if desc else TIKTOK_DEFAULT_DESC
            out = {h: "" for h in TIKTOK_HEADERS}
            out.update({
                "Main Category": main_category,
                "Category": category_id if category_id is not None else "",
                "Article No": cn,
                "Brand": "PUMA",
                "Product name": product_name,
                "Product description": description,
                "Primary variation name (theme)": "Color",
                "Primary variation value (option)": g(row, "ColorName") or "",
                "Secondary variation name (theme)": "Size",
                "Secondary variation value (option)": build_lazada_size(row, g, region),
                "Parcel weight(g)": 500, "Parcel length(cm)": 12, "Parcel width(cm)": 12, "Parcel height(cm)": 15,
                "Retail Price (Local Currency)": rrp_val if rrp_val is not None else "",
                "Quantity": 0,
                "Seller SKU": str(ean) if ean is not None else "",
                "Size Chart": size_chart,
            })
            for h, url in zip(image_cols, images):
                out[h] = url
            output_rows.append(out)

    return TIKTOK_HEADERS, output_rows


PROCESSORS = {
    "Lazada": process_lazada,
    "Shopee": process_shopee,
    "Zalora": process_zalora,
    "Tiktok": process_tiktok,
}


def write_output_workbook(headers, rows, out_path):
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "Output"
    for c, h in enumerate(headers, 1):
        ws.cell(row=1, column=c, value=h)
    for r, row_dict in enumerate(rows, 2):
        for c, h in enumerate(headers, 1):
            ws.cell(row=r, column=c, value=row_dict.get(h, ""))
    wb.save(out_path)
    return out_path
