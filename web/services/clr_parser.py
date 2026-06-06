"""
CLR Parser — Reads Amazon Category Listing Report (.xlsm) files
and extracts product data, ITK values, and family groupings.
"""
import openpyxl
from collections import Counter


# ---------------------------------------------------------------------------
# International CLR support
#
# Amazon localizes CLRs: the "Template" sheet name and the Row 4 display
# headers are translated into the marketplace language, and Row 5 field IDs
# carry the marketplace's id (e.g. parentage_level[marketplace_id=...]#1.value).
# Row 5 field IDs are ALWAYS English, so we resolve columns from them first and
# only fall back to the translated Row 4 headers.
# ---------------------------------------------------------------------------

# Known translations of the "Template" sheet name across CLR languages
TEMPLATE_SHEET_NAMES = [
    'Template',           # English
    'Modello',            # Italian
    'Vorlage',            # German
    'Plantilla',          # Spanish
    'Modèle',             # French
    'Modelo',             # Portuguese
    'テンプレート',          # Japanese
    '模板',                # Chinese
    'قالب',               # Arabic
]

# Sheet names we should never treat as the Template sheet during fallback
DATA_DEFINITIONS_SHEET_NAMES = [
    'Data Definitions',
    'Definizioni dati',           # Italian
    'Datendefinitionen',          # German
    'Definiciones de datos',      # Spanish
    'Définitions de données',     # French
    'Definições de dados',        # Portuguese
    'データ定義',                   # Japanese
    '数据定义',                     # Chinese
    'تعريفات البيانات',             # Arabic
]

# Map a Row 5 field-ID base (always English) to our logical column key.
FIELD_ID_TO_COLUMN = {
    'contribution_sku':              'sku',
    'product_type':                  'product_type',
    'item_type_keyword':             'itk',
    'parentage_level':               'parentage',
    'child_parent_sku_relationship': 'parent_sku',
}


def field_id_base(field_id):
    """Extract the base field name from a Row 5 field ID.

    'parentage_level[marketplace_id=APJ6JRA9NG5V4]#1.value' -> 'parentage_level'
    'contribution_sku#1.value'                              -> 'contribution_sku'
    '::listing_status'                                      -> '::listing_status'
    """
    return field_id.split('[')[0].split('#')[0].split('.')[0]


def _sheet_looks_like_template(ws):
    """True if a sheet looks like the Template sheet, in any language.

    The Template sheet's Row 5 lays out many English field IDs ACROSS columns,
    so a single row contains several recognized field IDs. The Data Definitions
    sheet also contains English field names, but only one per row (down the
    "Field Name" column) — so we require >= 2 recognized field IDs in one row
    to distinguish the two without relying on translated sheet names."""
    for i, row in enumerate(ws.iter_rows(values_only=True)):
        hits = 0
        for val in row:
            if val and field_id_base(str(val).strip()) in FIELD_ID_TO_COLUMN:
                hits += 1
                if hits >= 2:
                    return True
        if i >= 7:
            break
    return False


def find_template_sheet(wb):
    """Find the Template sheet regardless of language.

    Tries known name translations first, then falls back to the first sheet
    whose Row 5 carries recognizable (always-English) field IDs."""
    for name in TEMPLATE_SHEET_NAMES:
        if name in wb.sheetnames:
            return wb[name]

    dd_names = set(n.lower() for n in DATA_DEFINITIONS_SHEET_NAMES)
    for name in wb.sheetnames:
        if name.lower() in dd_names:
            continue
        if _sheet_looks_like_template(wb[name]):
            return wb[name]

    raise ValueError(
        "No Template sheet found (tried known translations and field-ID "
        f"detection). Available sheets: {', '.join(wb.sheetnames)}"
    )


def parse_clr(filepath):
    """Parse a CLR file and return structured product data."""
    wb = openpyxl.load_workbook(filepath, read_only=True, data_only=True)

    # Find the Template sheet (language-agnostic: translated names + field-ID detection)
    try:
        ws = find_template_sheet(wb)
    except ValueError:
        wb.close()
        raise

    # Read all rows upfront (required for read_only mode reliability)
    all_rows = []
    for row in ws.iter_rows(values_only=True):
        all_rows.append(list(row))
    wb.close()

    if len(all_rows) < 5:
        raise ValueError("CLR file has fewer than 5 rows — expected headers in row 4 and data starting at row 6.")

    # Read headers from Row 4 (index 3)
    headers = []
    for val in all_rows[3]:
        headers.append(str(val).strip() if val else None)

    # Read attribute references from Row 5 (index 4)
    attr_refs = []
    for val in all_rows[4]:
        attr_refs.append(str(val).strip() if val else None)

    # Find key column indices.
    # Resolve from Row 5 field IDs first (always English), then fall back to
    # the Row 4 display headers (which are translated in international CLRs).
    col_map = _find_columns(headers, attr_refs)

    if 'sku' not in col_map:
        raise ValueError("Could not find 'SKU' column in CLR. Row 4 headers: " +
                         ', '.join(h for h in headers if h))

    # Read product data starting from Row 7+ (index 6+)
    # Row 6 is Amazon's example/sample row, skip it
    products = []
    for row_data in all_rows[6:]:

        # Skip empty rows
        sku_idx = col_map.get('sku')
        if sku_idx is None or sku_idx >= len(row_data) or not row_data[sku_idx]:
            continue

        sku_val = str(row_data[sku_idx]).strip()

        # Skip attribute reference echo rows
        if sku_val.startswith('contribution_sku') or '#' in sku_val and '.value' in sku_val:
            continue

        # Skip rows where product_type looks like an attribute reference
        pt_idx = col_map.get('product_type')
        if pt_idx is not None and pt_idx < len(row_data) and row_data[pt_idx]:
            pt_val = str(row_data[pt_idx]).strip()
            if 'product_type#' in pt_val and '.value' in pt_val:
                continue

        product = {
            'row_data': row_data,
            'sku': sku_val,
            'product_type': _get_val(row_data, col_map.get('product_type')),
            'itk': _get_val(row_data, col_map.get('itk')),
            'parentage': _get_val(row_data, col_map.get('parentage')),
            'parent_sku': _get_val(row_data, col_map.get('parent_sku')),
        }
        products.append(product)

    # Categorize products
    parents = []
    children = []
    standalone = []

    for p in products:
        parentage = (p['parentage'] or '').lower()
        if 'parent' in parentage and 'child' not in parentage:
            parents.append(p)
        elif 'child' in parentage and p['parent_sku']:
            children.append(p)
        else:
            standalone.append(p)

    return {
        'headers': headers,
        'attr_refs': attr_refs,
        'products': products,
        'parents': parents,
        'children': children,
        'standalone': standalone,
        'col_map': col_map,
        'total_products': len(products),
        'total_parents': len(parents),
        'total_children': len(children),
        'total_standalone': len(standalone),
    }


def extract_itk_summary(clr_data):
    """Extract unique ITK values with counts, sorted by count descending.

    For display, uses the parenthesized slug format:
    - If ITK already has a slug: "Blended Vitamin... (multiple-vitamin-mineral-combinations)"
      -> display as "(multiple-vitamin-mineral-combinations)"
    - If ITK is a browse path: "Health & Household > ... > Herbal Supplements > Mushrooms"
      -> derive slug from last segment -> display as "(mushrooms)"
    - Plain slug ITKs like "herbal-supplements" or "pet-herbal-supplements"
      -> display as "(herbal-supplements)" or "(pet-herbal-supplements)"
    """
    import re
    itk_counter = Counter()
    # Map raw ITK -> display name
    itk_display = {}

    for p in clr_data['products']:
        itk = p['itk']
        if itk:
            itk_counter[itk] += 1
            if itk not in itk_display:
                itk_display[itk] = _itk_to_slug_display(itk)
        else:
            itk_counter['(no ITK)'] += 1
            itk_display['(no ITK)'] = '(no ITK)'

    # Return tuples of (display_name, raw_itk, count)
    result = []
    for itk, count in sorted(itk_counter.items(), key=lambda x: x[1], reverse=True):
        result.append((itk_display.get(itk, itk), itk, count))

    return result


def _itk_to_slug_display(itk):
    """Convert any ITK format to a parenthesized slug display.

    Examples:
      "Blended Vitamin & Mineral Supplements (multiple-vitamin-mineral-combinations)"
        -> "(multiple-vitamin-mineral-combinations)"
      "Health & Household > Vitamins > Herbal Supplements > Mushrooms"
        -> "(mushrooms)"
      "Health & Household > Vitamins > Herbal Supplements"
        -> "(herbal-supplements)"
      "herbal-supplements"
        -> "(herbal-supplements)"
      "Herbal Supplements (herbal-supplements)"
        -> "(herbal-supplements)"
      "other-(herbal-supplements)"
        -> "(herbal-supplements)"
      "인삼-허브 보충제"  (non-ASCII)
        -> shown as-is
    """
    import re
    itk = itk.strip()

    # 1. Already has parenthesized slug at the end
    paren_match = re.search(r'\(([a-z0-9-]+)\)\s*$', itk)
    if paren_match:
        return f"({paren_match.group(1)})"

    # 2. Has parenthesized slug embedded (e.g. "other-(herbal-supplements)")
    embedded_match = re.search(r'\(([a-z0-9-]+)\)', itk)
    if embedded_match:
        return f"({embedded_match.group(1)})"

    # 3. Browse path format: "A > B > C > D" -> take last segment, slugify
    if ' > ' in itk:
        last_segment = itk.split('>')[-1].strip()
        slug = _slugify(last_segment)
        if slug:
            return f"({slug})"
        return itk

    # 4. Already looks like a slug (lowercase, hyphens, no spaces)
    if re.match(r'^[a-z0-9-]+$', itk):
        return f"({itk})"

    # 5. Plain text name -> slugify
    slug = _slugify(itk)
    if slug and slug != itk.lower():
        return f"({slug})"

    # 6. Fallback (non-ASCII, etc.)
    return itk


def _slugify(text):
    """Convert text to a URL-friendly slug.
    'Herbal Supplements' -> 'herbal-supplements'
    'Blended Vitamin & Mineral Supplements' -> 'blended-vitamin-mineral-supplements'
    """
    import re
    text = text.lower().strip()
    # Remove & and other special chars
    text = text.replace('&', '')
    # Replace spaces and special chars with hyphens
    text = re.sub(r'[^a-z0-9]+', '-', text)
    # Remove leading/trailing hyphens and collapse multiples
    text = re.sub(r'-+', '-', text).strip('-')
    return text


def _find_columns(headers, attr_refs=None):
    """Find indices of key columns.

    Resolves from Row 5 field IDs first (always English, e.g.
    'item_type_keyword[marketplace_id=...]#1.value'), then falls back to Row 4
    display header names (which are translated in international CLRs)."""
    col_map = {}

    # 1. Resolve from Row 5 field IDs (language-independent)
    if attr_refs:
        for i, ref in enumerate(attr_refs):
            if not ref:
                continue
            key = FIELD_ID_TO_COLUMN.get(field_id_base(ref))
            if key and key not in col_map:
                col_map[key] = i

    # 2. Fall back to Row 4 display headers for anything still missing
    header_lower = [(h.lower() if h else '') for h in headers]
    mappings = {
        'sku': ['sku'],
        'product_type': ['product type'],
        'itk': ['item type keyword'],
        'parentage': ['parentage level', 'parentage'],
        'parent_sku': ['parent sku'],
    }
    for key, names in mappings.items():
        if key in col_map:
            continue
        for i, h in enumerate(header_lower):
            if h in names:
                col_map[key] = i
                break

    return col_map


def _get_val(row_data, idx):
    """Safely get a string value from row data at the given index."""
    if idx is None or idx >= len(row_data) or row_data[idx] is None:
        return None
    val = str(row_data[idx]).strip()
    return val if val else None
