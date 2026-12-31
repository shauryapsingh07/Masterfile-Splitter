#!/usr/bin/env python3
"""Split a marketplace masterfile (.xlsx) into Complete and Incomplete SKUs.

Two kinds of template are supported (pick with --marketplace):

  mirakl  Mandatory cells are the ones the template highlights in red through a
          conditional-formatting rule that looks up each SKU's category in the
          "Columns" sheet (Tesco UK, Macy's and other Mirakl templates).
          This tool reads that same rule, so it marks exactly the cells Excel shows in red.

  target  Mandatory columns are the ones whose header cell is filled red, plus a
          fixed list of always-mandatory columns, plus conditional rules such as
          "if Prop 65 = Yes then Prop 65 Warning is mandatory" (see TARGET_RULES).

A SKU is Complete when every mandatory cell in its row has something in it.
Cell values are never changed, and any non-blank entry counts as filled.

The same file also holds the Walmart validator (--marketplace walmart). It writes an error
report and never changes the masterfile. Columns are found by header
name, only rows with a SKU are checked, and cells holding only spaces count as blank.

  Trade Item Configurations (checked only if the tab exists):
      SKU, Country of Origin (+), Width (in), Height (in), Depth (in), Weight (lbs) must be filled.
  Product Content And Site Exp:
      A. Always mandatory: the ALWAYS list, plus every column under
         "Required for the item to be visible on Walmart website" (a grey cell there means
         the attribute does not apply to the product type, so it is not flagged).
         California Prop 65 Warning Text is mandatory when "Is Prop 65 Warning Required" = Yes.
      B. Under "Conditionally Required for the item to be visible on Walmart website":
         white cell = must be filled, grey cell = may be blank. Grey is worked out by evaluating
         the template's own conditional-formatting rule for that row (plus any static grey fill).
         If the file has no such section, rule B is skipped with a note.
      C. State Restrictions Reason = Commercial / Illegal for Sale -> States or ZIP Codes filled;
         None -> States and ZIP Codes blank.
      D. Label Image Contains = No Label -> nothing; Ingredient List -> Label Image URL;
         any other value -> Label Image URL, Safety Data Sheet (+), Number of Unique Hazardous Components.
      E. Batteries Included = Yes -> Battery Size filled, and when the battery type is lithium at least
         one Lithium Ion / Lithium Metal battery field filled; No -> all of those blank.

It also holds the eBay validator (--marketplace ebay --region us|uk|de|au). Each region has its
own list in EBAY_RULES: a column is mandatory (any value), mandatory with one exact value
(capital letters and spaces at the start or end are ignored), or must be blank. It writes an
error report and never changes the masterfile.

And the TikTok Shop validator (--marketplace tiktok). It reads the rules from each uploaded
template: the Mandatory headings row, the hidden HiddenStyle tab (red border = required,
grey = must be blank, per category) and the dropdown lists, plus the agreed TT_* rules.
Format checks are reported as yellow warnings that don't count as errors.

And the Noon validator (--marketplace noon): the NOON_MANDATORY columns must be filled, and a
filled dropdown cell must be exactly a value of its list (Product Type per Family, Product
Subtype per Product Type, as the template's INDIRECT dropdowns do).

And the Mercado Libre validator (--marketplace mercadolibre): every tab except Help and Legal with a SKU
header is a category, checked with its own rules: Title, SKU, Description, Warranty type, Photos, one
Official Store column and one price always; plus the columns the tab's red rules paint when blank; the
tab's red format rules (Title length, numbers, import declaration) also make a SKU Incomplete; strict
dropdowns are reported only. Outputs keep every tab, with a per-category summary and a file list.

Every marketplace gives the same outputs (finish_result): an error report (Row, SKU, Column,
Current Value, Error, ...), a Summary CSV, and the Complete / Incomplete / Duplicate files.
Any error -> Incomplete (TikTok warnings don't count; for Noon only blank mandatory fields count);
"Missing Attributes" lists only blank mandatory fields, or "No missing fields - see error report";
a column missing from the whole file makes every SKU Incomplete; Walmart keeps both tabs, each with
only that file's SKUs. Duplicates: a SKU / UPC / EAN / GTIN value (ID_HEADERS, exact text) on 2+ rows
is reported in yellow on every copy, and those rows go to the Duplicate file only.

Used two ways:
    * command line:  python split_masterfile.py "Tesco UK All Catalog.xlsx" -o split
                     (--mode validate writes only the error report and summary)
    * Streamlit app: app.py calls split_workbook() / split_target() / validate_walmart() / validate_ebay()
                     / validate_tiktok() / validate_noon() / validate_mercado_libre(), and asks Validate
                     or Split after the upload

Examples:
    python split_masterfile.py "Tesco UK All Catalog.xlsx"
    python split_masterfile.py "Tesco UK All Catalog.xlsx" "Macy's All Catalog.xlsx" -o split
    python split_masterfile.py --marketplace target "Item Type Template Dietary Supplements.xlsx"
    python split_masterfile.py --marketplace walmart "Walmart-Full-Swanson-22 SKUs-Updated.xlsx" -o reports
    python split_masterfile.py --marketplace ebay --region uk "eBay UK masterfile.xlsx" -o reports
    python split_masterfile.py --marketplace tiktok "TTS-Full-Prompt Template.xlsx" -o reports
    python split_masterfile.py --marketplace noon --mode validate "Noon-Full-Animigo-Uploaded.xlsx" -o reports
    python split_masterfile.py --marketplace mercadolibre "ML-Full-Finis-90 SKUs.xlsx" -o split
    python split_masterfile.py -l files.txt
"""
import argparse
import contextlib
import csv
import datetime
import html
import io
import os
import posixpath
import re
import sys
import threading
import zipfile
import xml.etree.ElementTree as ET
from collections import Counter

NS = {
    "m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
}
HEADER_ROWS = 2            # row 1 = attribute labels, row 2 = attribute codes
MISSING_HEADER = "Missing Attributes"

# Mirakl templates
MIRAKL_SHEET = "Data"
CATEGORY_COL = 1           # column A holds the SKU's category
MIRAKL_SKU_HEADERS = ["SKU", "Shop SKU"]      # the SKU column shown in the error report (first found)
TARGET_SKU_HEADERS = ["Partner SKU"]

# Target templates. Labels are matched to the row-1 headers, ignoring case and extra spaces.
TARGET_RULES = {
    "sheet": "Bulk Product Data",
    # Mandatory even when the header is not red.
    "always": [
        "Additional Image 1", "Additional Image 2", "Additional Image 3",
        "Additional Image 4", "Additional Image 5",
        "Bullet Feature 1", "Bullet Feature 2", "Bullet Feature 3",
        "Bullet Feature 4", "Bullet Feature 5",
    ],
    # (column, value, then this column is mandatory for that row)
    "conditional": [
        ("Prop 65", "Yes", "Prop 65 Warning"),
    ],
}

ROW_RE = re.compile(r"<row\b[^>]*?(?:/>|>.*?</row>)", re.S)
CELL_RE = re.compile(r"<c\b([^>]*?)(?:/>|>(.*?)</c>)", re.S)
ATTR_RE = re.compile(r'([\w:]+)\s*=\s*"([^"]*)"')
T_RE = re.compile(r"<t\b[^>]*>(.*?)</t>", re.S)
V_RE = re.compile(r"<v>(.*?)</v>", re.S)
REF_RE = re.compile(r"^\$?([A-Z]+)\$?(\d+)$")
CF_RE = re.compile(r"<conditionalFormatting\b[^>]*>(.*?)</conditionalFormatting>", re.S)
CFRULE_RE = re.compile(r"<cfRule\b([^>]*)>(.*?)</cfRule>", re.S)
FORMULA_RE = re.compile(r"<formula>(.*?)</formula>", re.S)
RULE_VALUE_RE = re.compile(r'=\s*"([^"]*)"\s*$')
LOOKUP_SHEET_RE = re.compile(
    r"OFFSET\(\s*'?([^'!]+)'?!\$A\$1\s*,\s*0\s*,\s*(\d+)\s*,\s*1\s*,\s*(\d+)\s*\)")

# Excel's legacy colour palette entries that are red.
INDEXED_REDS = {"2": "FF0000", "10": "FF0000", "16": "800000"}


# ---------------------------------------------------------------- progress
# Rows are checked in batches of ROW_BATCH; after each batch the progress callback (if any) is told how
# far the file is. The whole file stays loaded, so checks that need every row (duplicates, variations)
# still see all rows, and row numbers are the file's own. The callback is per thread (per app session).

ROW_BATCH = 500
CHECK_START, CHECK_END = 0.10, 0.75          # share of the progress bar used by the row checks
_PROGRESS = threading.local()


@contextlib.contextmanager
def progress_reporting(callback):
    """Send progress (0.0 - 1.0) of the file being checked to callback while the block runs."""
    previous = getattr(_PROGRESS, "callback", None)
    _PROGRESS.callback = callback
    try:
        yield
    finally:
        _PROGRESS.callback = previous


def report_progress(fraction):
    callback = getattr(_PROGRESS, "callback", None)
    if callback is not None:
        try:
            callback(min(max(float(fraction), 0.0), 1.0))
        except Exception:                    # progress must never stop a check
            pass


def in_batches(items, share=(0, 1)):
    """Yield every item in order, reporting progress after each batch of ROW_BATCH items.
    share = (part, parts) when a file is checked in several loops (tabs), so the bar keeps moving forward."""
    items = list(items)
    part, parts = share
    span = (CHECK_END - CHECK_START) / max(parts, 1)
    base = CHECK_START + span * part
    for start in range(0, len(items), ROW_BATCH):
        yield from items[start:start + ROW_BATCH]
        report_progress(base + span * min(start + ROW_BATCH, len(items)) / len(items))
    report_progress(base + span)


# ---------------------------------------------------------------- helpers

def col_to_num(letters):
    n = 0
    for ch in letters:
        n = n * 26 + (ord(ch) - 64)
    return n


def num_to_col(n):
    s = ""
    while n > 0:
        n, rem = divmod(n - 1, 26)
        s = chr(65 + rem) + s
    return s


def attrs(text):
    return dict(ATTR_RE.findall(text))


def is_blank(value):
    return value is None or value.strip() == ""


def norm(label):
    return " ".join((label or "").split()).casefold()


def sheet_paths(z):
    """Map sheet name -> zip path of its XML part, in workbook order."""
    wb = ET.fromstring(z.read("xl/workbook.xml"))
    rels = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
    targets = {rel.get("Id"): rel.get("Target") for rel in rels}
    paths = {}
    for sheet in wb.find("m:sheets", NS):
        target = targets.get(sheet.get("{%s}id" % NS["r"]), "")
        path = target.lstrip("/") if target.startswith("/") else "xl/" + target
        paths[sheet.get("name")] = posixpath.normpath(path)
    return paths


def shared_strings(z):
    if "xl/sharedStrings.xml" not in z.namelist():
        return []
    root = ET.fromstring(z.read("xl/sharedStrings.xml"))
    t_tag = "{%s}t" % NS["m"]
    return ["".join(t.text or "" for t in si.iter(t_tag)) for si in root.findall("m:si", NS)]


def cell_text(cell_attrs, inner, sst):
    if not inner:
        return ""
    kind = cell_attrs.get("t", "n")
    if kind == "inlineStr":
        return html.unescape("".join(T_RE.findall(inner)))
    v = V_RE.search(inner)
    if not v:
        return ""
    value = html.unescape(v.group(1))
    if kind == "s":
        try:
            return sst[int(value)]
        except (ValueError, IndexError):
            return ""
    return value


def row_number(row_xml, previous):
    head = row_xml[:row_xml.index(">") + 1]
    r = attrs(head).get("r")
    return int(r) if r else previous + 1


def _cells(row_xml):
    """Yield (column number, attribute dict, inner xml) for each cell of a <row>."""
    col = 0
    for m in CELL_RE.finditer(row_xml):
        a = attrs(m.group(1))
        ref = REF_RE.match(a.get("r", ""))
        col = col_to_num(ref.group(1)) if ref else col + 1
        yield col, a, m.group(2)


def parse_cells(row_xml, sst):
    """Return {column number: text} for one <row>."""
    return {col: cell_text(a, inner, sst) for col, a, inner in _cells(row_xml)}


def parse_styles(row_xml):
    """Return {column number: style index} for one <row>."""
    return {col: int(a["s"]) for col, a, _ in _cells(row_xml) if a.get("s", "").isdigit()}


def split_sheet_xml(xml):
    """Split worksheet XML into (prefix, [row xml...], suffix)."""
    m = re.search(r"<sheetData\b[^>]*?(/?)>", xml)
    if not m:
        raise ValueError("worksheet has no <sheetData>")
    if m.group(1) == "/":           # <sheetData/> : no rows at all
        return xml[:m.start()] + "<sheetData>", [], "</sheetData>" + xml[m.end():]
    end = xml.index("</sheetData>", m.end())
    return xml[:m.end()], ROW_RE.findall(xml, m.end(), end), xml[end:]


def read_rows(xml, sst):
    """Return list of (row number, row xml, {col: text})."""
    _, rows, _ = split_sheet_xml(xml)
    out, prev = [], 0
    for row_xml in rows:
        prev = row_number(row_xml, prev)
        out.append((prev, row_xml, parse_cells(row_xml, sst)))
    return out


# ---------------------------------------------------------- colours

def _color_rgb(el):
    """RRGGBB of a <fgColor>/<bgColor> element, or None (theme colours are not resolved)."""
    if el is None:
        return None
    if el.get("rgb"):
        return el.get("rgb")[-6:]
    return INDEXED_REDS.get(el.get("indexed"))


def is_red(rgb):
    if not rgb:
        return False
    r, g, b = int(rgb[0:2], 16), int(rgb[2:4], 16), int(rgb[4:6], 16)
    return r >= 0x80 and r - max(g, b) >= 0x30


def dxf_colors(z):
    """Fill colour (RRGGBB or None) of each differential style used by conditional formatting."""
    root = ET.fromstring(z.read("xl/styles.xml"))
    dxfs = root.find("m:dxfs", NS)
    colors = []
    for dxf in (dxfs if dxfs is not None else []):
        rgb = None
        for tag in ("bgColor", "fgColor"):
            rgb = _color_rgb(dxf.find(".//m:fill/m:patternFill/m:%s" % tag, NS))
            if rgb:
                break
        colors.append(rgb)
    return colors


def cell_fill_colors(z):
    """Fill colour (RRGGBB or None) of each cell style (cellXfs index)."""
    root = ET.fromstring(z.read("xl/styles.xml"))
    fills = []
    for fill in root.findall("m:fills/m:fill", NS):
        pf = fill.find("m:patternFill", NS)
        rgb = None
        if pf is not None and pf.get("patternType", "none") != "none":
            rgb = _color_rgb(pf.find("m:fgColor", NS)) or _color_rgb(pf.find("m:bgColor", NS))
        fills.append(rgb)
    colors = []
    for xf in root.findall("m:cellXfs/m:xf", NS):
        fid = int(xf.get("fillId", "0"))
        colors.append(fills[fid] if fid < len(fills) else None)
    return colors


# ---------------------------------------------------------- Mirakl rule

def find_red_rule(sheet_xml, colors):
    """Read the red conditional-formatting rule: which lookup value paints a cell red,
    which sheet it looks up, and which columns of that sheet hold the categories."""
    red_values, lookup = set(), None
    for block in CF_RE.findall(sheet_xml):
        for rule_attrs, body in CFRULE_RE.findall(block):
            dxf = attrs(rule_attrs).get("dxfId")
            if dxf is None or int(dxf) >= len(colors) or not is_red(colors[int(dxf)]):
                continue
            formula = html.unescape("".join(FORMULA_RE.findall(body)))
            value = RULE_VALUE_RE.search(formula)
            where = LOOKUP_SHEET_RE.search(formula)
            if not value or not where:
                raise ValueError("found a red highlight rule, but not in the expected "
                                 "category-lookup form: " + formula[:120])
            red_values.add(value.group(1).casefold())
            first = 1 + int(where.group(2))
            lookup = (where.group(1), first, first + int(where.group(3)) - 1)
    if not red_values:
        raise ValueError("no red highlight rule found in the Data sheet; is this a Mirakl template?")
    return red_values, lookup


def red_columns_by_category(z, paths, sst, codes, red_values, lookup):
    """For every category: the Data columns that are red for a SKU in that category."""
    sheet, first_col, last_col = lookup
    if sheet not in paths:
        raise ValueError(f"lookup sheet '{sheet}' named in the red rule is missing")
    rows = read_rows(z.read(paths[sheet]).decode("utf-8"), sst)
    if not rows:
        raise ValueError(f"lookup sheet '{sheet}' is empty")
    header = rows[0][2]
    categories = {}
    for col in range(first_col, last_col + 1):
        name = header.get(col, "")
        if name and name.casefold() not in categories:
            categories[name.casefold()] = col
    attr_rows = {}
    for _, _, cells in rows[1:]:
        code = cells.get(1, "")
        if code and code.casefold() not in attr_rows:
            attr_rows[code.casefold()] = cells
    red = {}
    for cat, cat_col in categories.items():
        red[cat] = [col for col, code in sorted(codes.items())
                    if code and attr_rows.get(code.casefold(), {}).get(cat_col, "").casefold() in red_values]
    return red


def mirakl_checker(ctx):
    """Build the per-row check for a Mirakl template."""
    red_values, lookup = find_red_rule(ctx["data_xml"], dxf_colors(ctx["zip"]))
    red = red_columns_by_category(ctx["zip"], ctx["paths"], ctx["sst"], ctx["codes"], red_values, lookup)
    labels = ctx["labels"]
    cat_label = labels.get(CATEGORY_COL) or "Category Code"

    def check(cells):
        """Return [(column, name to show)] for the row's missing mandatory cells."""
        category = (cells.get(CATEGORY_COL) or "").casefold()
        if is_blank(category):
            return [(CATEGORY_COL, cat_label)]
        if category not in red:
            return [(CATEGORY_COL, cat_label + " (category not found in the Columns sheet)")]
        return [(c, labels.get(c) or num_to_col(c)) for c in red[category] if is_blank(cells.get(c))]

    return check, []


# ---------------------------------------------------------- Target rule

def target_checker(ctx, rules=TARGET_RULES):
    """Build the per-row check for a Target template: red headers + always list + conditionals."""
    labels = ctx["labels"]
    by_label = {}
    for col in sorted(labels):
        by_label.setdefault(norm(labels[col]), col)
    warnings = []

    fills = cell_fill_colors(ctx["zip"])
    styles = parse_styles(ctx["header_xml"][1]) if 1 in ctx["header_xml"] else {}
    required = {c for c, s in styles.items() if s < len(fills) and is_red(fills[s])}
    if not required:
        raise ValueError("no red header cells found in row 1; is this a Target template?")

    for label in rules["always"]:
        col = by_label.get(norm(label))
        if col is None:
            warnings.append(f"Always-mandatory column '{label}' is not in this file, so it was not checked.")
        else:
            required.add(col)

    conditional = []
    for trigger, value, needed in rules["conditional"]:
        t_col, n_col = by_label.get(norm(trigger)), by_label.get(norm(needed))
        if t_col is None or n_col is None:
            missing = trigger if t_col is None else needed
            warnings.append(f"Rule 'if {trigger} = {value} then {needed} is mandatory' was not applied: "
                            f"column '{missing}' is not in this file.")
        else:
            conditional.append((t_col, value.strip().casefold(), n_col))

    required = sorted(required)

    def check(cells):
        cols = [c for c in required if is_blank(cells.get(c))]
        for t_col, value, n_col in conditional:
            if (cells.get(t_col) or "").strip().casefold() == value and is_blank(cells.get(n_col)) \
                    and n_col not in cols:
                cols.append(n_col)
        cols.sort()
        return [(c, labels.get(c) or num_to_col(c)) for c in cols]

    return check, warnings


# ------------------------------------------------------------ writing

def renumber(row_xml, new_r, drop_spans=False):
    head_end = row_xml.index(">") + 1
    head, body = row_xml[:head_end], row_xml[head_end:]
    if re.search(r'\br="\d+"', head):
        head = re.sub(r'\br="\d+"', f'r="{new_r}"', head, count=1)
    else:
        head = head.replace("<row", f'<row r="{new_r}"', 1)
    if drop_spans:
        head = re.sub(r'\sspans="[^"]*"', "", head)
    body = re.sub(r'(<c\b[^>]*?\br="\$?[A-Z]+)\$?\d+(")', rf"\g<1>{new_r}\2", body)
    return head + body


def append_cell(row_xml, cell):
    if not row_xml.rstrip().endswith("</row>"):          # self-closing <row .../>
        return row_xml.rstrip()[:-2] + ">" + cell + "</row>"
    i = row_xml.rindex("</row>")
    return row_xml[:i] + cell + row_xml[i:]


def text_cell(ref, text, style=None):
    s = f' s="{style}"' if style is not None else ""
    esc = html.escape(text, quote=False)
    return f'<c r="{ref}" t="inlineStr"{s}><is><t xml:space="preserve">{esc}</t></is></c>'


def build_sheet(prefix, header_rows, data_rows, suffix, last_col, missing=None,
                first_data=HEADER_ROWS + 1, label_rows=None):
    """Reassemble the data sheet with the given SKU rows renumbered from row first_data (default 3).
    missing: list of 'Missing Attributes' texts (one per data row) for the Incomplete file.
    label_rows: header rows that get the 'Missing Attributes' heading (default: every header row)."""
    extra_col = last_col + 1 if missing is not None else None
    parts = []
    for r, row_xml in header_rows:
        if extra_col and (label_rows is None or r in label_rows):
            last = list(CELL_RE.finditer(row_xml))
            style = attrs(last[-1].group(1)).get("s") if last else None
            row_xml = append_cell(renumber(row_xml, r, drop_spans=True),
                                  text_cell(f"{num_to_col(extra_col)}{r}", MISSING_HEADER, style))
        parts.append(row_xml)
    for i, row_xml in enumerate(data_rows):
        new_r = first_data + i
        row_xml = renumber(row_xml, new_r, drop_spans=bool(extra_col))
        if extra_col:
            row_xml = append_cell(row_xml, text_cell(f"{num_to_col(extra_col)}{new_r}", missing[i]))
        parts.append(row_xml)

    last_row = max(first_data - 1 + len(data_rows), 1)
    end_col = num_to_col(extra_col or last_col)

    def new_dim(m):
        start = m.group(2).split(":")[0]
        ref = REF_RE.match(start)
        if not ref or int(ref.group(2)) > last_row:
            start = "A1"
        return f"{m.group(1)}{start}:{end_col}{last_row}{m.group(3)}"

    prefix = re.sub(r'(<dimension\s+ref=")([^"]*)(")', new_dim, prefix, count=1)
    if extra_col and "</cols>" in prefix:
        maxes = [int(x) for x in re.findall(r'<col\b[^>]*?\bmax="(\d+)"', prefix)]
        if not maxes or max(maxes) < extra_col:
            prefix = prefix.replace(
                "</cols>", f'<col min="{extra_col}" max="{extra_col}" width="60" customWidth="1"/></cols>', 1)
    return prefix + "\n".join(parts) + suffix


def xlsx_bytes(src, replace_name, replace_text):
    """Copy every part of the source workbook unchanged, except the one replaced sheet."""
    return xlsx_bytes_many(src, {replace_name: replace_text})


CALC_CHAIN = "xl/calcChain.xml"
CALC_CHAIN_OVERRIDE_RE = re.compile(r'<Override\b[^>]*PartName="/xl/calcChain\.xml"[^>]*/>')
CALC_CHAIN_REL_RE = re.compile(r'<Relationship\b[^>]*Target="(?:/xl/)?calcChain\.xml"[^>]*/>')


def xlsx_bytes_many(src, replacements, drop_calc_chain=False):
    """Copy every part of the source workbook unchanged, except the replaced sheets {zip path: xml text}.
    drop_calc_chain: leave out Excel's list of formula cells (calcChain.xml), which no longer matches once
    rows with formulas are removed; Excel rebuilds it when the file is opened."""
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zout:
        for info in src.infolist():
            if drop_calc_chain and info.filename == CALC_CHAIN:
                continue
            data = (replacements[info.filename].encode("utf-8") if info.filename in replacements
                    else src.read(info.filename))
            if drop_calc_chain and info.filename in ("[Content_Types].xml", "xl/_rels/workbook.xml.rels"):
                text = data.decode("utf-8")
                data = CALC_CHAIN_REL_RE.sub("", CALC_CHAIN_OVERRIDE_RE.sub("", text)).encode("utf-8")
            zi = zipfile.ZipInfo(info.filename, date_time=info.date_time)
            zi.compress_type = zipfile.ZIP_DEFLATED
            zi.external_attr = info.external_attr
            zout.writestr(zi, data)
    return buf.getvalue()


def summary_csv(result):
    total = result["total"]
    pct = lambda n: f"{(100.0 * n / total):.1f}%" if total else "0.0%"
    buf = io.StringIO()
    w = csv.writer(buf, lineterminator="\n")
    w.writerow(["Masterfile", result["name"]])
    w.writerow(["Marketplace rules", result["rules"]])
    w.writerow(["Total SKUs", total])
    w.writerow(["Complete SKUs", result["complete"], pct(result["complete"])])
    w.writerow(["Incomplete SKUs", result["incomplete"], pct(result["incomplete"])])
    if "duplicate" in result:
        w.writerow(["Duplicate SKUs", result["duplicate"], pct(result["duplicate"])])
    if "total_errors" in result:
        w.writerow(["SKUs with errors", result["skus_with_errors"]])
        w.writerow(["Total errors", result["total_errors"]])
        w.writerow(["Duplicated values", result.get("duplicate_errors", 0)])
    w.writerow(["Blank rows skipped", result.get("blank_rows", 0)])
    for note in result["warnings"]:
        w.writerow(["Note", note])
    if result.get("categories"):                   # Mercado Libre: one line per category tab
        w.writerow([])
        w.writerow(ML_CATEGORY_COLUMNS)
        for row in result["categories"]:
            w.writerow([row[k] for k in ML_CATEGORY_COLUMNS])
    w.writerow([])
    w.writerow(["Rank", "Missing attribute", "Column", "Attribute code", "SKUs missing it", "% of all SKUs"])
    for rank, m in enumerate(result["missing_counts"], 1):
        w.writerow([rank, m["attribute"], m["column"], m["code"], m["skus"], pct(m["skus"])])
    return "﻿" + buf.getvalue()     # BOM so Excel opens it as UTF-8


# ------------------------------------------------------------ main logic

def _split(source, name, sheet_name, make_checker, rules_name, sku_headers, fallback_first_sheet=False):
    """Shared Mirakl / Target flow. make_checker(ctx) returns (check(cells) -> [(col, name)], warnings).
    Every blank mandatory cell becomes an error; finish_result adds the duplicate check, the error
    report and the Complete / Incomplete / Duplicate files."""
    with zipfile.ZipFile(source) as z:
        paths = sheet_paths(z)
        sheet_note = None
        if sheet_name not in paths:
            if not (fallback_first_sheet and paths):
                raise ValueError(f"no '{sheet_name}' sheet (sheets: {', '.join(paths)}); "
                                 f"is this the right marketplace?")
            first = next(iter(paths))
            sheet_note = f"No '{sheet_name}' sheet found, so the first sheet '{first}' was split."
            sheet_name = first
        sst = shared_strings(z)
        data_name = paths[sheet_name]
        data_xml = z.read(data_name).decode("utf-8")

        prefix, row_xmls, suffix = split_sheet_xml(data_xml)
        rows, prev = [], 0
        for row_xml in row_xmls:
            prev = row_number(row_xml, prev)
            rows.append((prev, row_xml))
        header_rows = [(r, x) for r, x in rows if r <= HEADER_ROWS]
        header = {r: parse_cells(x, sst) for r, x in header_rows}
        labels_row, codes = header.get(1, {}), header.get(HEADER_ROWS, {})
        labels = {c: labels_row.get(c) or codes.get(c, "") for c in set(labels_row) | set(codes)}
        if not labels:
            raise ValueError(f"the '{sheet_name}' sheet has no header row")

        ctx = {"zip": z, "paths": paths, "sst": sst, "data_xml": data_xml, "labels": labels,
               "codes": codes, "header_xml": dict(header_rows)}
        check, warnings = make_checker(ctx)
        if sheet_note:
            warnings = [sheet_note] + list(warnings)

    # The SKU shown in the error report: the first of sku_headers found in row 1 (or row 2).
    by_label = {}
    for c in sorted(labels):
        by_label.setdefault(norm(labels[c]), c)
        by_label.setdefault(norm(codes.get(c, "")), c)
    sku_col = next((by_label[norm(h)] for h in sku_headers if norm(h) in by_label), None)
    if sku_col is None:
        warnings = list(warnings) + [f"No {' / '.join(sku_headers)} column found, so the SKU column of the "
                                     "error report is left blank."]

    errors, checked, sku_of, blank_rows = [], [], {}, 0
    for r, row_xml in in_batches(rows):
        if r <= HEADER_ROWS:
            continue
        cells = parse_cells(row_xml, sst)
        if all(is_blank(v) for v in cells.values()):
            blank_rows += 1
            continue
        checked.append(r)
        sku = (cells.get(sku_col) or "").strip() if sku_col else ""
        sku_of[r] = sku
        for c, shown in check(cells):
            value = cells.get(c) or ""
            label = (labels.get(c) or num_to_col(c)).strip()
            errors.append({"Row": r, "SKU": sku, "Column": f"{label} ({num_to_col(c)})", "Current Value": value,
                           "Error": "Must be filled in" if is_blank(value)
                           else "Category not found in the Columns sheet",
                           "_label": shown, "_col": c})       # _label: the text for Missing Attributes

    stem, _ = os.path.splitext(os.path.basename(name))
    result = {
        "kind": "split",
        "name": os.path.basename(name),
        "stem": stem,
        "blank_rows": blank_rows,
        "errors": errors,
        "notes": list(warnings),
    }
    split = {"tab": None, "path": data_name, "first_data": HEADER_ROWS + 1, "label_row": 1,
             "label_rows": None,              # the Missing Attributes heading goes in rows 1 and 2, as before
             "rows": checked, "sku": sku_of, "skipped": 0, "labels": labels, "codes": codes}
    return finish_result(source, result, [split], rules_name, COMMON_COLUMNS, COMMON_WIDTHS)


def split_workbook(source, name):
    """Split a Mirakl masterfile. source: path or binary file-like; name: original file name.
    Returns the same shape as every validator (see finish_result): counts, errors, notes, ranked
    missing attributes and the outputs as bytes: complete_xlsx, incomplete_xlsx, duplicate_xlsx
    (None if no duplicates), summary_csv, report_xlsx."""
    return _split(source, name, MIRAKL_SHEET, mirakl_checker, "Mirakl", MIRAKL_SKU_HEADERS)


def split_target(source, name):
    """Split a Target item-type template (same return value as split_workbook)."""
    return _split(source, name, TARGET_RULES["sheet"], target_checker, "Target", TARGET_SKU_HEADERS,
                  fallback_first_sheet=True)


SPLITTERS = {"mirakl": split_workbook, "target": split_target}


def output_names(result):
    stem, ext = result["stem"], result["ext"]
    if result.get("region"):                       # eBay: say which region's rules were used
        stem = f"{stem} - {result['region']}"
    names = {"complete_xlsx": f"{stem} - Complete{ext}",
             "incomplete_xlsx": f"{stem} - Incomplete{ext}"}
    if result.get("duplicate_xlsx"):               # only when some SKU / UPC / EAN / GTIN is duplicated
        names["duplicate_xlsx"] = f"{stem} - Duplicate{ext}"
    if result.get("file_list_csv"):                # Mercado Libre: file names and SKU counts per category
        names["file_list_csv"] = f"{stem} - File List.csv"
    names["summary_csv"] = f"{stem} - Summary.csv"
    return names


# ================================================================ Walmart validator
# Reports errors only; the masterfile is never changed. Rules are listed in the module docstring.

MAIN_NS = NS["m"]

PRODUCT_TAB = "Product Content And Site Exp"
TRADE_TAB = "Trade Item Configurations"

TRADE_REQUIRED = ["SKU", "Country of Origin (+)", "Width (in)", "Height (in)", "Depth (in)", "Weight (lbs)"]

ALWAYS = [
    "SKU", "Spec Product Type", "Condition", "Required Storage Condition (+)",
    "Additional Image URL (+)", "Additional Image URL 1 (+)", "Additional Image URL 2 (+)",
    "Additional Image URL 3 (+)", "Manufacturer Name", "Manufacturer Part Number", "Size",
    "Total Count", "Site Start Date", "Site End Date", "Third Party Product Fulfillment Type (+)",
]
CONDITION_FALLBACK = "Condition Details"     # the section name, used if no "Condition" column exists
VISIBLE_SECTION = "Required for the item to be visible on Walmart website"
CONDITIONAL_SECTION = "Conditionally Required for the item to be visible on Walmart website"

PROP65_FLAG = "Is Prop 65 Warning Required"
PROP65_TEXT = "California Prop 65 Warning Text"

STATE_REASON, STATES, ZIPS = "State Restrictions Reason", "States", "ZIP Codes"
STATE_NEEDS_LOCATION = {"commercial", "illegal for sale"}

LABEL_CONTAINS, LABEL_URL = "Label Image Contains", "Label Image URL"
SDS, HAZARD_COUNT = "Safety Data Sheet (+)", "Number of Unique Hazardous Components"

BATT_INCLUDED, BATT_SIZE = "Batteries Included", "Battery Size"
BATT_TYPE = "Product is or Contains this Battery Type"
ION_GROUP, METAL_GROUP = "lithiumIonBatteries", "lithiumMetalBatteries"

CF_BLOCK_RE = re.compile(r"<conditionalFormatting\b([^>]*)>(.*?)</conditionalFormatting>", re.S)
MERGE_RE = re.compile(r'<mergeCell\b[^>]*\bref="([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?"')
RANGE_RE = re.compile(r"^\$?([A-Z]+)\$?(\d+)(?::\$?([A-Z]+)\$?(\d+))?$")
# IF($E7<>"",ISNA(MATCH(CONCATENATE(SUBSTITUTE($E7," ","_"),"_",$AP$5),
#    INDIRECT(CONCATENATE(VLOOKUP($E7,INDIRECT("T_Meta_1"),2,FALSE),"[#Headers]")),0)))
LOOKUP_RE = re.compile(
    r'SUBSTITUTE\(\s*\$?([A-Z]+)\$?(\d+)\s*,\s*" "\s*,\s*"_"\s*\)\s*,\s*"_"\s*,\s*'
    r'(?:\$?([A-Z]+)\$?(\d+)|"([^"]*)")\s*\)\s*,\s*INDIRECT\(\s*CONCATENATE\(\s*VLOOKUP\(\s*'
    r'\$?[A-Z]+\$?\d+\s*,\s*INDIRECT\(\s*"([^"]+)"\s*\)\s*,\s*(\d+)')
BAD_XML_CHARS = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")


# ---------------------------------------------------------------- Walmart helpers

def label_keys(label):
    """Lookup keys for a header: as written, and without '(+)'."""
    full = norm(label)
    bare = norm((label or "").replace("(+)", ""))
    return [full] if full == bare else [full, bare]


def is_grey(rgb):
    if not rgb:
        return False
    r, g, b = int(rgb[0:2], 16), int(rgb[2:4], 16), int(rgb[4:6], 16)
    return max(r, g, b) - min(r, g, b) <= 0x10 and min(r, g, b) >= 0x80 and max(r, g, b) <= 0xF8


def find_header(cells):
    """The column-name row is the one with 'SKU' directly above the technical name 'sku'."""
    for r in sorted(cells)[:30]:
        for c, v in cells[r].items():
            if norm(v) == "sku" and cells.get(r + 1, {}).get(c, "").strip() == "sku":
                return r, c
    raise ValueError("could not find the header row (a 'SKU' column with 'sku' underneath)")


class WalmartTab:
    """One worksheet of the masterfile, with its headers, sections and SKU rows."""

    def __init__(self, z, paths, sst, name):
        self.name = name
        self.path = paths[name]
        self.xml = z.read(self.path).decode("utf-8")
        rows = read_rows(self.xml, sst)
        self.cells = {r: c for r, _, c in rows}
        self.styles = {r: parse_styles(x) for r, x, _ in rows}
        self.header_row, self.sku_col = find_header(self.cells)
        self.labels = self.cells[self.header_row]
        self.by_label = {}
        for c in sorted(self.labels):
            for key in label_keys(self.labels[c]):
                self.by_label.setdefault(key, c)
        merges = [(col_to_num(a), int(b), col_to_num(c or a), int(d or b)) for a, b, c, d in MERGE_RE.findall(self.xml)]
        self.section = self._spans(self.header_row - 2, merges)     # e.g. "Required for Walmart ..."
        self.group = self._spans(self.header_row - 1, merges)       # e.g. "Lithium Ion Batteries (...)"
        first_data = self.header_row + 3                            # skip technical names + descriptions
        self.sku_rows = [r for r in sorted(self.cells)
                         if r >= first_data and not is_blank(self.cells[r].get(self.sku_col))]

    def _spans(self, row, merges):
        out = {}
        for c1, r1, c2, r2 in merges:
            if r1 <= row <= r2:
                text = self.cells.get(r1, {}).get(c1, "")
                if text.strip():
                    for c in range(c1, c2 + 1):
                        out[c] = text
        for c, text in self.cells.get(row, {}).items():
            if text.strip() and c not in out:
                out[c] = text
        return out

    def col(self, label):
        for key in label_keys(label):
            if key in self.by_label:
                return self.by_label[key]
        return None

    def section_cols(self, name, startswith=False):
        want = norm(name)
        return sorted(c for c, t in self.section.items()
                      if (norm(t).startswith(want) if startswith else norm(t) == want))

    def group_cols(self, technical):
        want = "(" + technical.casefold() + ")"
        return sorted(c for c, t in self.group.items() if want in t.casefold().replace(" ", ""))

    def value(self, r, c):
        return self.cells.get(r, {}).get(c, "") or ""

    def sku(self, r):
        return self.value(r, self.sku_col).strip()

    def column_name(self, c):
        return f"{self.labels.get(c, '').strip()} ({num_to_col(c)})"


# ---------------------------------------------------------------- grey cells

class GreyCells:
    """Decides whether a cell shows grey: a static grey fill, or a grey conditional-formatting
    rule that evaluates TRUE for that row (the template's product-type lookup, evaluated here)."""

    def __init__(self, z, paths, sst, tab, notes):
        self.z, self.paths, self.sst, self.tab = z, paths, sst, tab
        self.fills = cell_fill_colors(z)
        self.tables = self._load_tables()
        self._sheet_cache, self._header_cache = {}, {}
        dxf = dxf_colors(z)
        self.rules = {}                      # col -> [(r1, r2, base_row, pt_col, pt_row, key, meta, idx)]
        unreadable = set()
        for block_attrs, body in CF_BLOCK_RE.findall(tab.xml):
            ranges = [m for m in (RANGE_RE.match(x) for x in attrs(block_attrs).get("sqref", "").split()) if m]
            if not ranges:
                continue
            base_row = int(ranges[0].group(2))
            for rule_attrs, rule_body in CFRULE_RE.findall(body):
                d = attrs(rule_attrs).get("dxfId")
                if d is None or int(d) >= len(dxf) or not is_grey(dxf[int(d)]):
                    continue
                formula = html.unescape("".join(FORMULA_RE.findall(rule_body)))
                m = LOOKUP_RE.search(formula)
                for rg in ranges:
                    c1, r1 = col_to_num(rg.group(1)), int(rg.group(2))
                    c2, r2 = col_to_num(rg.group(3) or rg.group(1)), int(rg.group(4) or rg.group(2))
                    for c in range(c1, c2 + 1):
                        if not m:
                            unreadable.add(c)
                            continue
                        key = m.group(5) if m.group(3) is None else \
                            tab.value(int(m.group(4)), col_to_num(m.group(3)))
                        self.rules.setdefault(c, []).append(
                            (r1, r2, base_row, col_to_num(m.group(1)), int(m.group(2)), key, m.group(6), int(m.group(7))))
        if unreadable:
            notes.append("A grey colour rule could not be read for columns "
                         + ", ".join(num_to_col(c) for c in sorted(unreadable))
                         + "; those cells were treated as white (must be filled).")

    def _load_tables(self):
        sheet_of = {}
        for p in self.paths.values():
            rel = posixpath.join(posixpath.dirname(p), "_rels", posixpath.basename(p) + ".rels")
            if rel not in self.z.namelist():
                continue
            for rr in ET.fromstring(self.z.read(rel)):
                if rr.get("TargetMode") == "External" or not rr.get("Type", "").endswith("/table"):
                    continue
                sheet_of[posixpath.normpath(posixpath.join(posixpath.dirname(p), rr.get("Target", "")))] = p
        tables = {}
        for n in self.z.namelist():
            if n.startswith("xl/tables/") and n.endswith(".xml"):
                root = ET.fromstring(self.z.read(n))
                info = {"ref": root.get("ref", ""), "hdr": int(root.get("headerRowCount", "1")),
                        "cols": [tc.get("name", "") for tc in root.iter("{%s}tableColumn" % MAIN_NS)],
                        "sheet": sheet_of.get(n)}
                for nm in (root.get("name"), root.get("displayName")):
                    if nm:
                        tables.setdefault(nm.casefold(), info)
        return tables

    def _sheet_cells(self, path):
        if path not in self._sheet_cache:
            rows = read_rows(self.z.read(path).decode("utf-8"), self.sst)
            self._sheet_cache[path] = {r: c for r, _, c in rows}
        return self._sheet_cache[path]

    def _vlookup(self, table_name, value, idx):
        t = self.tables.get(table_name.casefold())
        if not t or not t["sheet"]:
            return None
        m = RANGE_RE.match(t["ref"])
        if not m:
            return None
        c1, r1 = col_to_num(m.group(1)), int(m.group(2))
        r2 = int(m.group(4) or m.group(2))
        cells = self._sheet_cells(t["sheet"])
        for r in range(r1 + t["hdr"], r2 + 1):
            if cells.get(r, {}).get(c1, "").casefold() == value.casefold():
                return cells[r].get(c1 + idx - 1, "")
        return None

    def _headers(self, table_name):
        key = table_name.casefold()
        if key not in self._header_cache:
            t = self.tables.get(key)
            self._header_cache[key] = None if t is None else {c.casefold() for c in t["cols"]}
        return self._header_cache[key]

    def grey(self, r, c):
        style = self.tab.styles.get(r, {}).get(c)
        if style is not None and style < len(self.fills) and is_grey(self.fills[style]):
            return True
        for r1, r2, base_row, pt_col, pt_row, key, meta, idx in self.rules.get(c, []):
            if not r1 <= r <= r2:
                continue
            product_type = self.tab.value(pt_row + (r - base_row), pt_col)
            if product_type == "":                              # IF($E7<>"", ...) is FALSE
                continue
            target = self._vlookup(meta, product_type, idx)
            headers = self._headers(target) if target else None
            if headers is None:                                 # lookup error: Excel applies no colour
                continue
            if (product_type.replace(" ", "_") + "_" + key).casefold() not in headers:
                return True
        return False


# ---------------------------------------------------------------- checking

class WalmartReport:
    def __init__(self):
        self.errors, self.notes, self.skus = [], [], {}

    def register(self, tab, r):
        self.skus.setdefault(tab.sku(r), 0)

    def add(self, tab, r, column, value, error, rule):
        sku = tab.sku(r) if r else ""
        if r:
            self.skus[sku] = self.skus.get(sku, 0) + 1
        self.errors.append({"Tab": tab.name, "Row": r if r else "", "SKU": sku, "Column": column,
                            "Current Value": value if value is not None else "", "Error": error, "Rule": rule})

    def missing_column(self, tab, label, rule, what="Column not found"):
        self.add(tab, None, label, "", what, rule)


def find_cols(tab, report, labels, rule):
    found = []
    for label in labels:
        c = tab.col(label)
        if c is None:
            report.missing_column(tab, label, rule)
        else:
            found.append(c)
    return found


def check_trade(tab, report):
    rule = "Trade Item Configurations: always mandatory"
    cols = find_cols(tab, report, TRADE_REQUIRED, rule)
    for r in in_batches(tab.sku_rows, share=(0, 2)):
        report.register(tab, r)
        for c in cols:
            if is_blank(tab.value(r, c)):
                report.add(tab, r, tab.column_name(c), tab.value(r, c), "Must be filled in", rule)


def check_product(tab, grey, report):
    rule_a = "A. Always mandatory"
    always = []
    for label in ALWAYS:
        c = tab.col(label)
        if c is None and label == "Condition":
            c = tab.col(CONDITION_FALLBACK)
        if c is None:
            report.missing_column(tab, label, rule_a)
        else:
            always.append(c)

    rule_vis = f"A. Under '{VISIBLE_SECTION}' (grey = does not apply)"
    visible = tab.section_cols(VISIBLE_SECTION)
    if not visible:
        report.missing_column(tab, VISIBLE_SECTION, rule_a, "Section not found")

    p65_flag, p65_text = tab.col(PROP65_FLAG), tab.col(PROP65_TEXT)
    if p65_text is None:
        report.missing_column(tab, PROP65_TEXT, "A. Prop 65")
    elif p65_flag is None:
        report.notes.append(f"No '{PROP65_FLAG}' column, so {PROP65_TEXT} was treated as always mandatory.")

    rule_b = "B. Conditionally required: white cell must be filled"
    conditional = tab.section_cols(CONDITIONAL_SECTION, startswith=True)
    if not conditional:
        report.notes.append(f"This file has no '{CONDITIONAL_SECTION}' section, so rule B (white/grey cells) "
                            f"was not applied.")

    st_reason, st_states, st_zips = tab.col(STATE_REASON), tab.col(STATES), tab.col(ZIPS)
    for label, c in ((STATE_REASON, st_reason), (STATES, st_states), (ZIPS, st_zips)):
        if c is None:
            report.missing_column(tab, label, "C. State restrictions")
    lb_contains, lb_url, lb_sds, lb_haz = (tab.col(x) for x in (LABEL_CONTAINS, LABEL_URL, SDS, HAZARD_COUNT))
    for label, c in ((LABEL_CONTAINS, lb_contains), (LABEL_URL, lb_url), (SDS, lb_sds), (HAZARD_COUNT, lb_haz)):
        if c is None:
            report.missing_column(tab, label, "D. Label image and safety data")
    bt_inc, bt_size, bt_type = tab.col(BATT_INCLUDED), tab.col(BATT_SIZE), tab.col(BATT_TYPE)
    ion, metal = tab.group_cols(ION_GROUP), tab.group_cols(METAL_GROUP)
    for label, ok in ((BATT_INCLUDED, bt_inc), (BATT_SIZE, bt_size),
                      (f"Lithium Ion Batteries ({ION_GROUP})", ion), (f"Lithium Metal Batteries ({METAL_GROUP})", metal)):
        if not ok:
            report.missing_column(tab, label, "E. Batteries")
    if bt_type is None:
        report.notes.append(f"No '{BATT_TYPE}' column, so lithium battery fields were required for every "
                            f"SKU with Batteries Included = Yes.")

    for r in in_batches(tab.sku_rows, share=(1, 2)):
        report.register(tab, r)
        flagged = set()

        def need(c, rule):
            if c is not None and c not in flagged and is_blank(tab.value(r, c)):
                flagged.add(c)
                report.add(tab, r, tab.column_name(c), tab.value(r, c), "Must be filled in", rule)

        def must_be_blank(c, rule):
            if c is not None and not is_blank(tab.value(r, c)):
                report.add(tab, r, tab.column_name(c), tab.value(r, c), "Must be blank", rule)

        def lower(c):
            return tab.value(r, c).strip().casefold() if c is not None else ""

        # A
        for c in always:
            need(c, rule_a)
        for c in visible:
            if not grey.grey(r, c):
                need(c, rule_vis)
        if p65_text is not None:
            if p65_flag is None or lower(p65_flag) == "yes":
                need(p65_text, f"A. Prop 65: {PROP65_FLAG} = Yes" if p65_flag else rule_a)

        # B
        for c in conditional:
            if not grey.grey(r, c):
                need(c, rule_b)

        # C
        reason = lower(st_reason)
        reason_text = tab.value(r, st_reason).strip() if st_reason else ""
        if reason in STATE_NEEDS_LOCATION:
            present = [c for c in (st_states, st_zips) if c is not None]
            if present and all(is_blank(tab.value(r, c)) for c in present):
                report.add(tab, r, " / ".join(tab.column_name(c) for c in present), "",
                           "States or ZIP Codes must be filled in",
                           f"C. State Restrictions Reason = {reason_text}")
        elif reason == "none":
            for c in (st_states, st_zips):
                must_be_blank(c, f"C. State Restrictions Reason = {reason_text}")

        # D
        label = lower(lb_contains)
        if label and label != "no label":
            rule_d = f"D. Label Image Contains = {tab.value(r, lb_contains).strip()}"
            need(lb_url, rule_d)
            if label != "ingredient list":
                need(lb_sds, rule_d)
                need(lb_haz, rule_d)

        # E
        batteries = lower(bt_inc)
        rule_e = f"E. Batteries Included = {tab.value(r, bt_inc).strip()}" if bt_inc else "E. Batteries"
        if batteries == "yes":
            need(bt_size, rule_e)
            lithium = bt_type is None or "lithium" in lower(bt_type)
            group = ion + metal
            if lithium and group and all(is_blank(tab.value(r, c)) for c in group):
                report.add(tab, r, "Lithium Ion Batteries / Lithium Metal Batteries", "",
                           "At least one Lithium Ion or Lithium Metal battery field must be filled in",
                           rule_e + (f"; {BATT_TYPE} = {tab.value(r, bt_type).strip()}" if bt_type else ""))
        elif batteries == "no":
            must_be_blank(bt_size, rule_e)
            for c in ion + metal:
                must_be_blank(c, rule_e)


# ---------------------------------------------------------------- report file

def _xml_text(value):
    return html.escape(BAD_XML_CHARS.sub("", str(value)), quote=False)


def _sheet_xml(rows, widths, autofilter=False, row_styles=None):
    """row_styles: optional {sheet row number: cell style index} for shaded rows."""
    row_styles = row_styles or {}
    out = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
           f'<worksheet xmlns="{MAIN_NS}">',
           '<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" '
           'state="frozen"/></sheetView></sheetViews>',
           "<cols>" + "".join(f'<col min="{i}" max="{i}" width="{w}" customWidth="1"/>'
                              for i, w in enumerate(widths, 1)) + "</cols>",
           "<sheetData>"]
    for r, row in enumerate(rows, 1):
        cells = []
        for c, value in enumerate(row, 1):
            ref = f"{num_to_col(c)}{r}"
            style = ' s="1"' if r == 1 else (f' s="{row_styles[r]}"' if r in row_styles else "")
            if isinstance(value, (int, float)) and not isinstance(value, bool):
                cells.append(f'<c r="{ref}"{style}><v>{value}</v></c>')
            elif value not in (None, ""):
                cells.append(f'<c r="{ref}" t="inlineStr"{style}><is><t xml:space="preserve">'
                             f'{_xml_text(value)}</t></is></c>')
        out.append(f'<row r="{r}">' + "".join(cells) + "</row>")
    out.append("</sheetData>")
    if autofilter:
        out.append(f'<autoFilter ref="A1:{num_to_col(len(widths))}{max(len(rows), 1)}"/>')
    out.append("</worksheet>")
    return "".join(out)


WALMART_COLUMNS = ["Tab", "Row", "SKU", "Column", "Current Value", "Error", "Rule"]
WALMART_WIDTHS = [28, 7, 26, 44, 40, 44, 60]


YELLOW_RGB = "FFFFEB9C"


def report_xlsx(summary_rows, errors, columns=WALMART_COLUMNS, widths=WALMART_WIDTHS, yellow_rows=None):
    """A small two-sheet workbook (Summary, Errors), written with the standard library only.
    yellow_rows: optional indexes into errors whose rows are shaded yellow (warnings)."""
    error_rows = [columns] + [[e.get(k, "") for k in columns] for e in errors]
    shaded = {i + 2: 2 for i in (yellow_rows or [])}          # +2: header row, 1-based rows
    sheets = [("Summary", _sheet_xml([["Item", "Value"]] + summary_rows, [28, 100])),
              ("Errors", _sheet_xml(error_rows, widths, autofilter=True, row_styles=shaded))]
    yellow_fill = (f'<fill><patternFill patternType="solid"><fgColor rgb="{YELLOW_RGB}"/></patternFill></fill>'
                   if shaded else "")
    yellow_xf = ('<xf numFmtId="0" fontId="0" fillId="3" borderId="0" xfId="0" applyFill="1"/>'
                 if shaded else "")
    last = f"$A$1:${num_to_col(len(columns))}${max(len(error_rows), 1)}"
    parts = {
        "[Content_Types].xml":
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/>'
            '<Override PartName="/xl/workbook.xml" '
            'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
            '<Override PartName="/xl/styles.xml" '
            'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
            + "".join(f'<Override PartName="/xl/worksheets/sheet{i}.xml" '
                      f'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
                      for i in range(1, len(sheets) + 1))
            + "</Types>",
        "_rels/.rels":
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" '
            'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" '
            'Target="xl/workbook.xml"/></Relationships>',
        "xl/workbook.xml":
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            f'<workbook xmlns="{MAIN_NS}" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>'
            + "".join(f'<sheet name="{n}" sheetId="{i}" r:id="rId{i}"/>' for i, (n, _) in enumerate(sheets, 1))
            + '</sheets><definedNames><definedName name="_xlnm._FilterDatabase" localSheetId="1" hidden="1">'
            f"Errors!{last}</definedName></definedNames></workbook>",
        "xl/_rels/workbook.xml.rels":
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            + "".join(f'<Relationship Id="rId{i}" '
                      f'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" '
                      f'Target="worksheets/sheet{i}.xml"/>' for i in range(1, len(sheets) + 1))
            + f'<Relationship Id="rId{len(sheets) + 1}" '
              'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" '
              'Target="styles.xml"/></Relationships>',
        "xl/styles.xml":
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            f'<styleSheet xmlns="{MAIN_NS}">'
            '<fonts count="2"><font><sz val="11"/><name val="Calibri"/></font>'
            '<font><b/><sz val="11"/><name val="Calibri"/></font></fonts>'
            f'<fills count="{4 if shaded else 3}"><fill><patternFill patternType="none"/></fill>'
            '<fill><patternFill patternType="gray125"/></fill>'
            '<fill><patternFill patternType="solid"><fgColor rgb="FFD9E1F2"/></patternFill></fill>'
            + yellow_fill + '</fills>'
            '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>'
            '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
            f'<cellXfs count="{3 if shaded else 2}"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
            '<xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/>'
            + yellow_xf + '</cellXfs>'
            '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>'
            "</styleSheet>",
    }
    for i, (_, xml) in enumerate(sheets, 1):
        parts[f"xl/worksheets/sheet{i}.xml"] = xml
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
        for name, text in parts.items():
            z.writestr(name, text.encode("utf-8"))
    return buf.getvalue()


# ---------------------------------------------------------------- entry points

def validate_walmart(source, name):
    """Validate one Walmart masterfile. source: path or binary file-like; name: original file name.
    Returns counts, errors (list of dicts), notes and the report workbook as bytes (report_xlsx)."""
    report = WalmartReport()
    with zipfile.ZipFile(source) as z:
        paths = sheet_paths(z)
        if PRODUCT_TAB not in paths:
            raise ValueError(f"no '{PRODUCT_TAB}' tab (tabs: {', '.join(paths)}); is this a Walmart masterfile?")
        sst = shared_strings(z)
        trade = None
        if TRADE_TAB in paths:
            trade = WalmartTab(z, paths, sst, TRADE_TAB)
            check_trade(trade, report)
        else:
            report.notes.append(f"No '{TRADE_TAB}' tab in this file, so it was not checked.")
        product = WalmartTab(z, paths, sst, PRODUCT_TAB)
        check_product(product, GreyCells(z, paths, sst, product, report.notes), report)
    split_tabs = [_walmart_split_info(t) for t in (product, trade) if t is not None]

    stem, _ = os.path.splitext(os.path.basename(name))
    result = {
        "kind": "validate",
        "name": os.path.basename(name),
        "stem": stem,
        "errors": report.errors,
        "notes": report.notes,
        "file_level_label": "of which column/section not found",
    }
    return finish_result(source, result, split_tabs, "Walmart US", WALMART_COLUMNS, WALMART_WIDTHS)


def _walmart_split_info(tab):
    """What finish_result needs to split one Walmart tab by its SKU rows."""
    first = tab.header_row + 3                     # below the technical-name and description rows
    return {"tab": tab.name, "path": tab.path, "first_data": first, "label_row": tab.header_row,
            "rows": tab.sku_rows, "sku": {r: tab.sku(r) for r in tab.sku_rows},
            "skipped": _rows_without_sku(tab.cells, first, tab.sku_rows)}


def report_name(result):
    if result.get("region"):
        return f"{result['stem']} - {result['region']} - Error Report.xlsx"
    return f"{result['stem']} - Error Report.xlsx"


# ================================================================ eBay validator
# Reports errors only; the masterfile is never changed. Rules come from the
# "Ebay Sample for US, UK, DE, AU" file (grey cells = mandatory), with the corrections
# confirmed by the Marketplace Masterfile team. Edit EBAY_COMMON / EBAY_REGIONS to change them.
#   EBAY_ANY   = mandatory, any value accepted
#   EBAY_BLANK = must be left blank
#   any other text = mandatory and must be exactly that value
#                    (capital letters and spaces at the start or end are ignored)

EBAY_ANY = "Any value"
EBAY_BLANK = "(blank)"

EBAY_COMMON = (
    [("SKU", EBAY_ANY), ("Title", EBAY_ANY)]
    + [(f"Bullet {i}", EBAY_ANY) for i in range(1, 6)]
    + [("Product Description", EBAY_ANY)]
    + [(f"Picture URL {i}", EBAY_ANY) for i in range(1, 6)]
    + [("MPN", EBAY_ANY), ("Brand", EBAY_ANY),
       ("Attribute Name 1", "Brand"), ("Attribute Value 1", EBAY_ANY),
       ("Condition", "New"),
       ("Length", EBAY_ANY), ("Width", EBAY_ANY), ("Height", EBAY_ANY),
       ("Total Ship To Home Quantity", "0"),
       ("Category", EBAY_ANY), ("List Price", EBAY_ANY)]
)
# Attribute Name / Value 2-5: mandatory for eBay US only.
EBAY_ATTRIBUTES_2_5 = [(f"Attribute {kind} {i}", EBAY_ANY) for i in range(2, 6) for kind in ("Name", "Value")]

EBAY_REGIONS = {
    "eBay US": [
        ("Localized For", "en_US"), ("Measurement System", "ENGLISH"), ("Channel ID", "EBAY_US"),
        ("Shipping Policy", "FBM Shipping"), ("Payment Policy", "iServe Payment Policy"),
        ("Return Policy", "Returns"), ("Warehouse Location ID", "Default-EBAY_US"),
        ("UPC", EBAY_ANY), ("EAN", EBAY_BLANK), ("Max Quantity Per Buyer", "10"),
    ] + EBAY_ATTRIBUTES_2_5,
    "eBay UK": [
        ("Localized For", "en_GB"), ("Measurement System", "METRIC"), ("Channel ID", "EBAY_UK"),
        ("Shipping Policy", "UK Postage"), ("Payment Policy", "eBay Managed Payments 2991cb2cb6eb000"),
        ("Return Policy", "Returns Policy Standard"), ("Warehouse Location ID", "Default-EBAY_GB"),
        ("UPC", EBAY_BLANK), ("EAN", EBAY_ANY), ("Max Quantity Per Buyer", EBAY_BLANK),
    ],
    "eBay DE": [
        ("Localized For", "de_DE"), ("Measurement System", "METRIC"), ("Channel ID", "EBAY_DE"),
        ("Shipping Policy", "Versandbedingungen"), ("Payment Policy", "eBay Managed Payments 30d42901a0ac000"),
        ("Return Policy", "Ruecknahmebedingungen"), ("Warehouse Location ID", "Default-EBAY_DE"),
        ("UPC", EBAY_BLANK), ("EAN", EBAY_ANY), ("Max Quantity Per Buyer", EBAY_BLANK),
    ],
    "eBay AU": [
        ("Localized For", "en_AU"), ("Measurement System", "METRIC"), ("Channel ID", "EBAY_AU"),
        ("Shipping Policy", "Shipping Copy"), ("Payment Policy", "eBay Managed Payments 3171f5fba184000"),
        ("Return Policy", "eBay returns"), ("Warehouse Location ID", "Default-EBAY_AU"),
        ("UPC", EBAY_BLANK), ("EAN", EBAY_ANY), ("Max Quantity Per Buyer", EBAY_BLANK),
    ],
}
EBAY_RULES = {region: EBAY_COMMON + specific for region, specific in EBAY_REGIONS.items()}

EBAY_COLUMNS = ["Row", "SKU", "Column", "Current Value", "Expected Value", "Error"]
EBAY_WIDTHS = [7, 26, 40, 40, 40, 30]
EBAY_HEADER_SEARCH_ROWS = 30


def _ebay_error(row, sku, column, value, expected, error):
    return {"Row": row, "SKU": sku, "Column": column, "Current Value": value,
            "Expected Value": expected, "Error": error}


def _find_ebay_sheet(z, paths, sst):
    """The first sheet with a 'SKU' header in its top rows: (sheet name, cells, header row, SKU column)."""
    for sheet, path in paths.items():
        cells = {r: c for r, _, c in read_rows(z.read(path).decode("utf-8"), sst)}
        for r in sorted(cells)[:EBAY_HEADER_SEARCH_ROWS]:
            for c in sorted(cells[r]):
                if norm(cells[r][c]) == "sku":
                    return sheet, cells, r, c
    raise ValueError("no sheet has a 'SKU' column header; is this an eBay masterfile?")


def validate_ebay(source, name, region):
    """Validate one eBay masterfile against one region's rules (a key of EBAY_RULES).
    Returns the same shape as validate_walmart, plus 'region'."""
    if region not in EBAY_RULES:
        raise ValueError(f"unknown eBay region '{region}' (choose one of: {', '.join(EBAY_RULES)})")
    errors, notes = [], []
    with zipfile.ZipFile(source) as z:
        paths = sheet_paths(z)
        sheet, cells, header_row, sku_col = _find_ebay_sheet(z, paths, shared_strings(z))
    if len(paths) > 1:
        notes.append(f"The workbook has {len(paths)} sheets; the sheet '{sheet}' was checked.")

    labels = cells[header_row]
    by_label = {}
    for c in sorted(labels):
        by_label.setdefault(norm(labels[c]), c)

    checks = []
    for label, expected in EBAY_RULES[region]:
        c = by_label.get(norm(label))
        if c is None:
            if expected != EBAY_BLANK:          # a column that must be blank may simply be absent
                errors.append(_ebay_error("", "", label, "", expected, "Column not found"))
            continue
        checks.append((c, expected))
    checks.sort()

    sku_rows = [r for r in sorted(cells) if r > header_row and not is_blank(cells[r].get(sku_col))]
    for r in in_batches(sku_rows):
        row = cells[r]
        sku = row[sku_col].strip()
        for c, expected in checks:
            value = row.get(c, "") or ""
            column = f"{labels[c].strip()} ({num_to_col(c)})"
            if expected == EBAY_BLANK:
                if not is_blank(value):
                    errors.append(_ebay_error(r, sku, column, value, expected, "Must be blank"))
            elif is_blank(value):
                errors.append(_ebay_error(r, sku, column, value, expected, "Must be filled in"))
            elif expected != EBAY_ANY and value.strip().casefold() != expected.strip().casefold():
                errors.append(_ebay_error(r, sku, column, value, expected, "Value does not match"))

    stem, _ = os.path.splitext(os.path.basename(name))
    result = {
        "kind": "validate",
        "name": os.path.basename(name),
        "stem": stem,
        "region": region,
        "errors": errors,
        "notes": notes,
    }
    first = header_row + 1
    split = {"tab": None, "path": paths[sheet], "first_data": first, "label_row": header_row,
             "rows": sku_rows, "sku": {r: cells[r][sku_col].strip() for r in sku_rows},
             "skipped": _rows_without_sku(cells, first, sku_rows)}
    return finish_result(source, result, [split], region, EBAY_COLUMNS, EBAY_WIDTHS)


# ================================================================ TikTok validator
# Reports errors only; the masterfile is never changed. Every TikTok Shop template follows the
# same logic, so the rules are read from each uploaded file itself:
#   * the headings row (Mandatory / Optional / Conditionally mandatory): "Mandatory" = always required
#   * the hidden HiddenStyle tab: for each category, a column marked "Mandatory" gets a red border
#     when blank (required) and "Forbid" is greyed out (must be blank)
#   * the template's dropdown lists, fixed or per category (HiddenAttr): values must come from the list
# plus the rules confirmed by the Marketplace Masterfile team (TIKTOK_* below). Format checks are
# yellow warnings: they are listed but do not count as errors.

TIKTOK_SHEET = "Template"
TIKTOK_STYLE_SHEET = "HiddenStyle"
TIKTOK_HEADINGS = {"mandatory", "optional", "conditionally mandatory"}
TIKTOK_COLUMNS = ["Row", "SKU", "Column", "Current Value", "Error", "Rule"]
TIKTOK_WIDTHS = [7, 26, 44, 40, 50, 60]
WARNING_PREFIX = "Warning: "

TT_CATEGORY, TT_PRODUCT_NAME = "Category", "Product name"
TT_SELLER_SKU, TT_STATUS, TT_STARTING_BID = "Seller SKU", "Product Status", "Starting bid"
TT_PRIMARY_NAME, TT_PRIMARY_VALUE = "Primary variation name (theme)", "Primary variation value (option)"
TT_PRIMARY_IMAGE = "Primary variation image 1"
TT_SECONDARY_NAME, TT_SECONDARY_VALUE = "Secondary variation name (theme)", "Secondary variation value (option)"
TT_REPRO_FLAG, TT_REPRO = "CA prop 65: repro. chems", "Reprotoxic chemicals"
TT_CARC_FLAG, TT_CARC = "CA prop 65: carcinogens", "Carcinogen"
TT_DANGEROUS, TT_SDS = "Dangerous goods", "Safety Data Sheet (SDS)"          # headers start with these
TT_WEIGHT_DIMS = ["Package weight", "Package length", "Package width", "Package height"]  # start with
TT_PRICE = "Retail Price"                                                     # header starts with this
TT_WAREHOUSE_PREFIX = "Quantity in"                                           # every warehouse column
TT_ALWAYS = [TT_SELLER_SKU, TT_STATUS]               # mandatory on top of the template's own rules
TT_MAX_SKU_LEN, TT_MAX_VARIATION_NAME_LEN = 100, 20
TT_PRICE_MIN, TT_PRICE_MAX = 0.01, 7600
TT_IMAGE_RE = re.compile(r"^(main image|(product )?image \d+|primary variation image \d+)$")

X14_DV_RE = re.compile(r"<x14:dataValidation\b([^>]*)>(.*?)</x14:dataValidation>", re.S)
DV_RE = re.compile(r"<dataValidation\b([^>]*?)(?:/>|>(.*?)</dataValidation>)", re.S)
XM_F_RE = re.compile(r"<xm:f>(.*?)</xm:f>", re.S)
XM_SQREF_RE = re.compile(r"<xm:sqref>(.*?)</xm:sqref>", re.S)
FORMULA1_RE = re.compile(r"<formula1>(.*?)</formula1>", re.S)
SHEET_RANGE_RE = re.compile(r"^'?([^'!]+)'?!\$?([A-Z]+)\$?(\d*)(?::\$?([A-Z]+)\$?(\d*))?$")
# OFFSET(HiddenAttr!$B$1,MATCH($A$7,HiddenAttr!$A$1:$A$4909,0)-1,0,COUNTIF(HiddenAttr!$A:$A,$A$7))
OFFSET_LIST_RE = re.compile(r"OFFSET\(\s*'?([^'!]+)'?!\$?([A-Z]+)\$?1\s*,\s*MATCH\(\s*\$?[A-Z]+\$?\d+\s*,"
                            r"\s*'?[^'!]+'?!\$?([A-Z]+)\$?1\s*:")
SQREF_PART_RE = re.compile(r"^([A-Z]+)\d+(?::([A-Z]+)\d+)?$")


def _tt_parse_list(formula):
    """A dropdown's source: ('fixed', values) | ('range', sheet, c1, c2, r1, r2) | ('category', sheet,
    key column, value column), or None if the formula is not a form this tool reads."""
    formula = formula.strip().lstrip("=")
    if len(formula) >= 2 and formula[0] == formula[-1] == '"':
        return ("fixed", formula[1:-1].split(","))
    m = OFFSET_LIST_RE.search(formula)
    if m:
        return ("category", m.group(1), col_to_num(m.group(3)), col_to_num(m.group(2)))
    m = SHEET_RANGE_RE.match(formula)
    if m:
        c1 = col_to_num(m.group(2))
        c2 = col_to_num(m.group(4) or m.group(2))
        r1 = int(m.group(3)) if m.group(3) else 1
        if m.group(4) is None:
            r2 = r1 if m.group(3) else None            # one cell, or a whole column
        else:
            r2 = int(m.group(5)) if m.group(5) else None
        return ("range", m.group(1), c1, c2, r1, r2)
    return None


def _tt_dropdowns(sheet_xml):
    """{column number: dropdown source} for every list-type data validation on the sheet."""
    items = []
    for a, body in DV_RE.findall(sheet_xml):
        f = FORMULA1_RE.search(body or "")
        if attrs(a).get("type") == "list" and f:
            items.append((attrs(a).get("sqref", ""), html.unescape(f.group(1))))
    for a, body in X14_DV_RE.findall(sheet_xml):
        f, sq = XM_F_RE.search(body), XM_SQREF_RE.search(body)
        if attrs(a).get("type") == "list" and f and sq:
            items.append((sq.group(1), html.unescape(f.group(1))))
    found = {}
    for sqref, formula in items:
        source = _tt_parse_list(formula)
        if source is None:
            continue
        for part in sqref.split():
            m = SQREF_PART_RE.match(part.replace("$", ""))
            if m:
                for c in range(col_to_num(m.group(1)), col_to_num(m.group(2) or m.group(1)) + 1):
                    found.setdefault(c, source)
    return found


def _tt_styles(cells):
    """HiddenStyle tab -> {category (casefolded): {column: 'mandatory' | 'forbid' | 'optional'}}."""
    out = {}
    for r in sorted(cells):
        category = cells[r].get(1, "").strip()
        if category:
            out.setdefault(category.casefold(), {
                c: v.strip().casefold() for c, v in cells[r].items()
                if c > 1 and v.strip().casefold() in ("mandatory", "forbid", "optional")})
    return out


def _tt_heading_row(cells):
    """The row holding Mandatory / Optional / Conditionally mandatory for most columns."""
    for r in sorted(cells)[:15]:
        if r > 1 and sum(1 for v in cells[r].values() if norm(v) in TIKTOK_HEADINGS) >= 3:
            return r
    return None


def _tt_number(value):
    try:
        return float(value.strip())
    except (ValueError, AttributeError):
        return None


def _tt_check(cells, heading_row, dropdowns, styles, sheet_cells, notes):
    """Check every data row of the TikTok Template sheet.
    Returns (issues, rows checked, number of file-level issues, {row: Seller SKU})."""
    labels = cells.get(heading_row - 1, {})
    headings = cells.get(heading_row, {})
    first_data = heading_row + 3                  # headings, instructions, TikTok's own example row
    by_label = {}
    for c in sorted(labels):
        by_label.setdefault(norm(labels[c]), c)

    def col(label, prefix=False):
        key = norm(label)
        if key in by_label:
            return by_label[key]
        if prefix:
            for c in sorted(labels):
                if norm(labels[c]).startswith(key):
                    return c
        return None

    def name(c):
        return f"{(labels.get(c) or '').strip() or num_to_col(c)} ({num_to_col(c)})"

    issues = []

    def add(r, sku, c, value, error, rule, warn=False, column=None):
        issues.append({"_row": r or 0, "_col": c or 0, "_warn": warn,
                       "Row": r or "", "SKU": sku, "Column": column or name(c),
                       "Current Value": value, "Error": (WARNING_PREFIX + error) if warn else error,
                       "Rule": rule})

    # ---- columns the rules need
    c_cat, c_name, c_sku, c_status = (col(x) for x in (TT_CATEGORY, TT_PRODUCT_NAME, TT_SELLER_SKU, TT_STATUS))
    c_bid = col(TT_STARTING_BID)
    c_pname, c_pval, c_pimg = col(TT_PRIMARY_NAME), col(TT_PRIMARY_VALUE), col(TT_PRIMARY_IMAGE)
    c_sname, c_sval = col(TT_SECONDARY_NAME), col(TT_SECONDARY_VALUE)
    c_repro_flag, c_repro = col(TT_REPRO_FLAG), col(TT_REPRO)
    c_carc_flag, c_carc = col(TT_CARC_FLAG), col(TT_CARC)
    c_danger, c_sds = col(TT_DANGEROUS, prefix=True), col(TT_SDS, prefix=True)
    c_price = col(TT_PRICE, prefix=True)
    c_dims = [col(x, prefix=True) for x in TT_WEIGHT_DIMS]
    warehouses = [c for c in sorted(labels) if norm(labels[c]).startswith(norm(TT_WAREHOUSE_PREFIX))]
    images = [c for c in sorted(labels) if TT_IMAGE_RE.match(norm(labels[c]))]

    always = [(TT_CATEGORY, c_cat), (TT_PRODUCT_NAME, c_name), (TT_SELLER_SKU, c_sku), (TT_STATUS, c_status),
              (TT_PRICE, c_price), (TT_PRIMARY_NAME, c_pname), (TT_PRIMARY_VALUE, c_pval),
              (TT_PRIMARY_IMAGE, c_pimg), (TT_SECONDARY_NAME, c_sname), (TT_SECONDARY_VALUE, c_sval)]
    always += list(zip(TT_WEIGHT_DIMS, c_dims))
    for label, c in always:
        if c is None:
            add(None, "", None, "", "Column not found", "Column needed by the TikTok rules", column=label)
    if not warehouses:
        add(None, "", None, "", "Column not found", "At least one warehouse quantity column is needed",
            column=f"{TT_WAREHOUSE_PREFIX} ... Warehouse")
    for flag, flag_c, dep, dep_c in ((TT_REPRO_FLAG, c_repro_flag, TT_REPRO, c_repro),
                                     (TT_CARC_FLAG, c_carc_flag, TT_CARC, c_carc),
                                     (TT_DANGEROUS, c_danger, TT_SDS, c_sds)):
        if flag_c is not None and dep_c is None:      # a category without these columns is fine
            add(None, "", None, "", "Column not found", f"Needed when '{flag}' = Yes", column=dep)
    if styles is None:
        notes.append(f"No '{TIKTOK_STYLE_SHEET}' tab, so only the headings-row rules and the agreed "
                     f"rules were applied (no category highlighting).")
    file_level = len(issues)

    heading_mandatory = [c for c, v in headings.items() if norm(v) == "mandatory" and c not in warehouses]
    always_cols = [c for c in (c_sku, c_status) if c is not None]

    def v(r, c):
        return (cells.get(r, {}).get(c, "") or "") if c is not None else ""

    def key(x):
        return (x or "").strip().casefold()

    rows = [r for r in sorted(cells) if r >= first_data and any(not is_blank(x) for x in cells[r].values())]

    # ---- variation groups (same Product name on 2 or more rows)
    by_product = {}
    if c_name is not None:
        for r in rows:
            if not is_blank(v(r, c_name)):
                by_product.setdefault(key(v(r, c_name)), []).append(r)
    multi = {r for g in by_product.values() if len(g) > 1 for r in g}
    by_primary = {}
    for g in by_product.values():
        if len(g) > 1:
            for r in g:
                if not is_blank(v(r, c_pname)) and not is_blank(v(r, c_pval)):
                    by_primary.setdefault((key(v(r, c_name)), key(v(r, c_pname)), key(v(r, c_pval))), []).append(r)
    needs_secondary = {r for g in by_primary.values() if len(g) > 1 for r in g}
    by_variation = {}
    for g in by_product.values():
        for r in g:
            by_variation.setdefault((key(v(r, c_name)), key(v(r, c_pval)), key(v(r, c_sval))), []).append(r)
    duplicates = {r for g in by_variation.values() if len(g) > 1 for r in g}

    # ---- dropdown lists (cached)
    list_cache = {}

    def allowed(c, source, category):
        kind = source[0]
        cache_key = (c, key(category) if kind == "category" else "")
        if cache_key in list_cache:
            return list_cache[cache_key]
        values = None
        if kind == "fixed":
            values = [x.strip() for x in source[1]]
        elif kind == "range":
            _, sheet, c1, c2, r1, r2 = source
            sc = sheet_cells(sheet)
            if sc is not None:
                values = [sc[r][cc].strip() for r in sorted(sc) if r >= r1 and (r2 is None or r <= r2)
                          for cc in range(c1, c2 + 1) if sc[r].get(cc, "").strip()]
        else:
            _, sheet, key_col, value_col = source
            sc = sheet_cells(sheet)
            if sc is not None and category.strip():
                values = [sc[r][value_col].strip() for r in sorted(sc)
                          if key(sc[r].get(key_col)) == key(category) and sc[r].get(value_col, "").strip()]
        result = {x.casefold() for x in values if x} if values else None
        list_cache[cache_key] = result
        return result

    for r in in_batches(rows):
        sku = v(r, c_sku).strip()
        flagged = set()

        def need(c, rule):
            if c is not None and c not in flagged and is_blank(v(r, c)):
                flagged.add(c)
                add(r, sku, c, v(r, c), "Must be filled in", rule)

        def blank(c, rule):
            if c is not None and not is_blank(v(r, c)):
                add(r, sku, c, v(r, c), "Must be blank", rule)

        def warn(c, error, rule):
            add(r, sku, c, v(r, c), error, rule, warn=True)

        category = v(r, c_cat).strip()
        status = {}
        if styles is not None and category:
            status = styles.get(category.casefold())
            if status is None:
                add(r, sku, c_cat, category, "Category not found in template",
                    f"The category must be listed in the template's '{TIKTOK_STYLE_SHEET}' tab")
                status = {}

        # Mandatory: headings row, category highlighting (red border), and the agreed extras
        for c in heading_mandatory:
            need(c, "Mandatory (headings row)")
        for c, s in sorted(status.items()):
            if s == "mandatory" and c not in warehouses:
                need(c, f"Highlighted as mandatory for category '{category}'")
        for c in always_cols:
            need(c, f"{labels.get(c, '').strip()} is mandatory")

        # Grey (Forbid) cells and Starting bid must be blank
        required = set(heading_mandatory) | set(always_cols)
        for c, s in sorted(status.items()):
            if s == "forbid" and c not in required:
                blank(c, f"Grey (Forbid) for category '{category}'")
        blank(c_bid, "Starting bid must always be blank")

        # Warehouses: at least one filled (grey ones excluded), and every filled quantity is 0
        if warehouses:
            usable = [c for c in warehouses if status.get(c) != "forbid"]
            if usable and all(is_blank(v(r, c)) for c in usable):
                add(r, sku, usable[0], "", "At least one warehouse quantity must be filled in",
                    "Every SKU needs at least one warehouse", column=" / ".join(name(c) for c in usable))
            for c in warehouses:
                if not is_blank(v(r, c)) and _tt_number(v(r, c)) != 0:
                    add(r, sku, c, v(r, c), "Must be 0", "Warehouse quantity must be 0")

        # CA prop 65 and dangerous goods
        for flag_c, dep_c, label in ((c_repro_flag, c_repro, TT_REPRO_FLAG), (c_carc_flag, c_carc, TT_CARC_FLAG)):
            answer = key(v(r, flag_c))
            if answer == "yes":
                need(dep_c, f"{label} = Yes")
            elif answer == "no":
                blank(dep_c, f"{label} = No (grey)")
        if key(v(r, c_danger)) == "yes":
            need(c_sds, "Dangerous goods = Yes")

        # Variations
        if r in multi:
            for c in (c_pname, c_pval, c_pimg):
                need(c, "Same Product name on 2 or more rows")
        if r in needs_secondary:
            for c in (c_sname, c_sval):
                need(c, "Same Product name and primary variation name/value on 2 or more rows")
        if r in duplicates:
            add(r, sku, c_name, " | ".join(v(r, c) for c in (c_name, c_pval, c_sval)), "Duplicate variation",
                "Product name, primary variation value and secondary variation value must not all repeat",
                column="Product name / Primary variation value / Secondary variation value")

        # Dropdowns: a filled cell must use a value from its list
        for c, source in sorted(dropdowns.items()):
            value = v(r, c)
            if is_blank(value):
                continue
            values = allowed(c, source, category)
            if values and value.strip().casefold() not in values:
                add(r, sku, c, value, "Not in the dropdown list", "Value must be chosen from the template's dropdown")

        # Yellow warnings (format checks)
        if c_sku is not None and len(sku) > TT_MAX_SKU_LEN:
            warn(c_sku, f"Longer than {TT_MAX_SKU_LEN} characters", "Seller SKU length")
        for c in (c_pname, c_sname):
            if c is not None and len(v(r, c).strip()) > TT_MAX_VARIATION_NAME_LEN:
                warn(c, f"Longer than {TT_MAX_VARIATION_NAME_LEN} characters", "Variation name length")
        for c in c_dims:
            if c is not None and not is_blank(v(r, c)):
                n = _tt_number(v(r, c))
                if n is None or n <= 0:
                    warn(c, "Must be a number greater than 0", "Package weight and dimensions")
        if c_price is not None and not is_blank(v(r, c_price)):
            n = _tt_number(v(r, c_price))
            if n is None or not TT_PRICE_MIN <= n <= TT_PRICE_MAX:
                warn(c_price, f"Must be a number between {TT_PRICE_MIN} and {TT_PRICE_MAX:,}", "Retail price range")
        for c in images:
            value = v(r, c).strip()
            if value and not value.casefold().startswith(("http://", "https://")):
                warn(c, "Must start with http:// or https://", "Image URL format")

    issues.sort(key=lambda i: (i["_row"], i["_col"]))
    return issues, rows, file_level, {r: v(r, c_sku).strip() for r in rows}


def validate_tiktok(source, name):
    """Validate one TikTok Shop masterfile. Returns the same shape as validate_walmart, plus
    'total_warnings'; warnings are in 'errors' too, with an Error text starting 'Warning: '."""
    notes = []
    with zipfile.ZipFile(source) as z:
        paths = sheet_paths(z)
        sst = shared_strings(z)
        cache = {}

        def sheet_cells(sheet):
            if sheet not in paths:
                return None
            if sheet not in cache:
                cache[sheet] = {r: c for r, _, c in read_rows(z.read(paths[sheet]).decode("utf-8"), sst)}
            return cache[sheet]

        order = ([TIKTOK_SHEET] if TIKTOK_SHEET in paths else []) + [s for s in paths if s != TIKTOK_SHEET]
        sheet = heading_row = None
        for s in order:
            heading_row = _tt_heading_row(sheet_cells(s))
            if heading_row:
                sheet = s
                break
        if sheet is None:
            raise ValueError("no 'Mandatory / Optional' headings row found; is this a TikTok Shop template?")
        if sheet != TIKTOK_SHEET:
            notes.append(f"No '{TIKTOK_SHEET}' tab, so the tab '{sheet}' was checked.")
        dropdowns = _tt_dropdowns(z.read(paths[sheet]).decode("utf-8"))
        style_cells = sheet_cells(TIKTOK_STYLE_SHEET)
        styles = _tt_styles(style_cells) if style_cells is not None else None
        issues, rows, file_level, sku_of = _tt_check(sheet_cells(sheet), heading_row, dropdowns, styles,
                                                      sheet_cells, notes)
        sheet_path = paths[sheet]

    errors = [{k: i[k] for k in TIKTOK_COLUMNS} for i in issues]      # warnings start with WARNING_PREFIX
    stem, _ = os.path.splitext(os.path.basename(name))
    result = {
        "kind": "validate",
        "name": os.path.basename(name),
        "stem": stem,
        "total_warnings": 0,            # counted (and shown) by finish_result
        "errors": errors,
        "notes": notes,
    }
    split = {"tab": None, "path": sheet_path, "first_data": heading_row + 3, "label_row": heading_row - 1,
             "rows": rows, "sku": sku_of, "skipped": 0}       # every row with data is checked
    return finish_result(source, result, [split], "TikTok", TIKTOK_COLUMNS, TIKTOK_WIDTHS)


# ================================================================ Noon validator
# Rules confirmed by the Marketplace Masterfile team. Columns are found by their header name (row 8 in
# the template, technical codes in row 9, data from row 10):
#   * the NOON_MANDATORY columns must be filled; only these decide Complete / Incomplete
#   * a row is product data when any NOON_MANDATORY column has a value
#   * a filled dropdown cell must be exactly a value of its list (capitals and spaces count);
#     Product Type uses the list of its Family and Product Subtype the list of its Product Type,
#     the same way the template's INDIRECT dropdowns work. Wrong values are errors in the report,
#     but don't make a SKU Incomplete.
#   * duplicated Partner SKUs: see finish_result (Duplicate file + yellow lines in the report)

NOON_SHEET = "template_data"
NOON_SKU = "Partner SKU Unique"
NOON_MANDATORY = (["Family", "Product Type", "Product Subtype", NOON_SKU, "Brand", "Product Title",
                   "Long Description"]
                  + [f"Feature Bullet {i}" for i in range(1, 6)]
                  + ["Item Condition"]
                  + [f"Image URL {i}" for i in range(1, 6)])
NOON_HEADER_SEARCH_ROWS = 30

DEFINED_NAME_RE = re.compile(r"<definedName\b([^>]*)>(.*?)</definedName>", re.S)
NAME_ONLY_RE = re.compile(r"^[A-Za-z_\\][\w.]*$")
# INDIRECT(CONCATENATE("fm",LOWER(SUBSTITUTE(SUBSTITUTE($A10," ","-"),"&","")...)))
INDIRECT_SOURCE_RE = re.compile(r"[(,]\s*\$?([A-Z]{1,3})\$?\d+\s*[,)]")
INDIRECT_PREFIX_RE = re.compile(r'CONCATENATE\(\s*"([^"]*)"\s*,')
SUBSTITUTE_PAIR_RE = re.compile(r',\s*"([^"]*)"\s*,\s*"([^"]*)"\s*\)')


def _defined_names(z):
    """{name in lower case: reference} for the workbook-level defined names."""
    names = {}
    for a, body in DEFINED_NAME_RE.findall(z.read("xl/workbook.xml").decode("utf-8")):
        a = attrs(a)
        if "localSheetId" not in a and a.get("name"):
            names.setdefault(a["name"].casefold(), html.unescape(body).strip())
    return names


def _dv_formulas(sheet_xml):
    """{column number: list formula} for every list-type data validation on the sheet."""
    items = []
    for a, body in DV_RE.findall(sheet_xml):
        f = FORMULA1_RE.search(body or "")
        if attrs(a).get("type") == "list" and f:
            items.append((attrs(a).get("sqref", ""), html.unescape(f.group(1))))
    for a, body in X14_DV_RE.findall(sheet_xml):
        f, sq = XM_F_RE.search(body), XM_SQREF_RE.search(body)
        if attrs(a).get("type") == "list" and f and sq:
            items.append((sq.group(1), html.unescape(f.group(1))))
    found = {}
    for sqref, formula in items:
        for part in sqref.split():
            m = SQREF_PART_RE.match(part.replace("$", ""))
            if m:
                for c in range(col_to_num(m.group(1)), col_to_num(m.group(2) or m.group(1)) + 1):
                    found.setdefault(c, formula)
    return found


def _noon_source(formula, names):
    """A dropdown's source: ('fixed', values) | ('range', sheet, c1, c2, r1, r2) |
    ('dependent', parent column, prefix, [(old, new) substitutions], lower case?) | None."""
    f = formula.strip().lstrip("=")
    if f.upper().startswith("INDIRECT("):
        parent = INDIRECT_SOURCE_RE.search(f)
        if not parent:
            return None
        prefix = INDIRECT_PREFIX_RE.search(f)
        return ("dependent", col_to_num(parent.group(1)), prefix.group(1) if prefix else "",
                SUBSTITUTE_PAIR_RE.findall(f), "LOWER(" in f.upper())
    if NAME_ONLY_RE.match(f) and f.casefold() in names:
        f = names[f.casefold()]
    source = _tt_parse_list(f)
    return source if source and source[0] in ("fixed", "range") else None


def _noon_list_name(value, prefix, pairs, lower):
    """The defined name a dependent dropdown looks up, worked out the way the template formula does."""
    for old, new in pairs:
        value = value.replace(old, new)
    return prefix + (value.lower() if lower else value)


def validate_noon(source, name):
    """Validate one Noon masterfile. Returns the same shape as the other validators (see finish_result)."""
    errors, notes = [], []
    with zipfile.ZipFile(source) as z:
        paths = sheet_paths(z)
        sst = shared_strings(z)
        cache = {}

        def sheet_cells(sheet):
            if sheet not in paths:
                return None
            if sheet not in cache:
                cache[sheet] = {r: c for r, _, c in read_rows(z.read(paths[sheet]).decode("utf-8"), sst)}
            return cache[sheet]

        sheet = header_row = sku_col = None
        for s in ([NOON_SHEET] if NOON_SHEET in paths else []) + [s for s in paths if s != NOON_SHEET]:
            cells = sheet_cells(s)
            for r in sorted(cells)[:NOON_HEADER_SEARCH_ROWS]:
                hit = [c for c in sorted(cells[r]) if norm(cells[r][c]) == norm(NOON_SKU)]
                if hit:
                    sheet, header_row, sku_col = s, r, hit[0]
                    break
            if sheet:
                break
        if sheet is None:
            raise ValueError(f"no '{NOON_SKU}' header found; is this a Noon masterfile?")
        if sheet != NOON_SHEET:
            notes.append(f"No '{NOON_SHEET}' tab, so the tab '{sheet}' was checked.")
        cells = sheet_cells(sheet)
        names = _defined_names(z)
        dropdowns = {c: _noon_source(f, names) for c, f in _dv_formulas(z.read(paths[sheet]).decode("utf-8")).items()}

        labels = cells[header_row]
        by_label = {}
        for c in sorted(labels):
            by_label.setdefault(norm(labels[c]), c)
        codes_row = cells.get(header_row + 1, {})
        first = header_row + 2 if norm(codes_row.get(sku_col)) == "seller_sku" else header_row + 1

        def column(c):
            return f"{(labels.get(c) or '').strip() or num_to_col(c)} ({num_to_col(c)})"

        mandatory = []
        for label in NOON_MANDATORY:
            c = by_label.get(norm(label))
            if c is None:
                errors.append({"Row": "", "SKU": "", "Column": label, "Current Value": "",
                               "Error": "Column not found"})
            else:
                mandatory.append(c)
        mandatory.sort()
        unread = sorted(c for c, src in dropdowns.items() if src is None and c in labels)
        if unread:
            notes.append("These dropdowns use a list this tool can't read, so they were not checked: "
                         + ", ".join(column(c) for c in unread) + ".")

        list_cache = {}

        def list_values(src):
            """The values of a ('fixed', ...) or ('range', ...) source, or None if its sheet is missing."""
            key = repr(src)
            if key not in list_cache:
                if src[0] == "fixed":
                    list_cache[key] = set(src[1])
                else:
                    _, list_sheet, c1, c2, r1, r2 = src
                    data = sheet_cells(list_sheet)
                    list_cache[key] = None if data is None else {
                        data[r][c] for r in data if r >= r1 and (r2 is None or r <= r2)
                        for c in range(c1, c2 + 1) if not is_blank(data[r].get(c))}
            return list_cache[key]

        rows = [r for r in sorted(cells) if r >= first and any(not is_blank(cells[r].get(c)) for c in mandatory)]
        sku_of = {}
        for r in in_batches(rows):
            row = cells[r]
            sku = (row.get(sku_col) or "").strip()
            sku_of[r] = sku
            found = []
            for c in mandatory:
                if is_blank(row.get(c)):
                    found.append((c, row.get(c) or "", "Must be filled in"))
            for c in sorted(dropdowns):
                src, value = dropdowns[c], row.get(c)
                if src is None or c not in labels or is_blank(value):
                    continue
                parent_note = ""
                if src[0] == "dependent":
                    _, parent_col, prefix, pairs, lower = src
                    parent = row.get(parent_col)
                    if is_blank(parent):
                        continue            # the blank parent is reported on its own
                    parent_note = f" for {(labels.get(parent_col) or num_to_col(parent_col)).strip()} '{parent}'"
                    ref = names.get(_noon_list_name(parent, prefix, pairs, lower).casefold())
                    list_src = _tt_parse_list(ref) if ref else None
                    allowed = list_values(list_src) if list_src and list_src[0] in ("fixed", "range") else None
                    if allowed is None:
                        found.append((c, value, f"Not in the dropdown list (no list{parent_note})"))
                        continue
                else:
                    allowed = list_values(src)
                    if allowed is None:
                        continue
                if value not in allowed:
                    found.append((c, value, f"Not in the dropdown list{parent_note}"))
            for c, value, error in sorted(found, key=lambda x: x[0]):
                errors.append({"Row": r, "SKU": sku, "Column": column(c), "Current Value": value, "Error": error})
        sheet_path = paths[sheet]

    stem, _ = os.path.splitext(os.path.basename(name))
    result = {
        "kind": "validate",
        "name": os.path.basename(name),
        "stem": stem,
        "errors": errors,
        "notes": notes,
    }
    split = {"tab": None, "path": sheet_path, "first_data": first, "label_row": header_row,
             "rows": rows, "sku": sku_of, "skipped": _rows_without_sku(cells, first, rows),
             "skip_reason": "have data but none of the mandatory fields filled"}
    return finish_result(source, result, [split], "Noon", COMMON_COLUMNS, COMMON_WIDTHS, incomplete_on="missing")


# ================================================================ Mercado Libre validator
# Every tab except Help and Legal that has a "SKU" header is a category, checked with its own rules:
#   * always mandatory: Title, SKU, Description, Warranty type, Photos, at least one Official Store
#     column (the columns under the "Official Store" section title) and at least one price that is a number
#   * mandatory by colour: every column the tab's own red conditional-formatting rule paints when blank
#   * the tab's red format rules (Title length, number-only columns, import declaration number) are
#     errors too, and make the SKU Incomplete
#   * a dropdown that only accepts its list: the value must be exactly in the list (reported only;
#     it doesn't make the SKU Incomplete). Dropdowns that also accept typed values are not checked.
# A row is a product when Title or SKU is filled. "Select" / "Type or choose a value" count as filled.
# A Photos cell that holds only the template's formula counts as blank.
# Duplicates (SKU, Universal product code) are checked across all category tabs.

ML_RULES = "Mercado Libre"
ML_SKIP_TABS = {"help", "legal"}
ML_HEADER_SEARCH_ROWS = 15
ML_FILLERS = {"select", "type or choose a value"}      # only used to spot rows with typed data
ML_STORE_SECTION = "official store"
ML_ALWAYS = [("Title", lambda k: k.startswith("title")),
             ("SKU", lambda k: k == "sku"),
             ("Description", lambda k: k.startswith("description")),
             ("Warranty type", lambda k: k == "warranty type"),
             ("Photos", lambda k: k.startswith("photos"))]
ML_UPC = "Universal product code"
ML_COLUMNS = ["Category", "Row", "SKU", "Column", "Current Value", "Error"]
ML_WIDTHS = [24, 7, 26, 44, 40, 60]
ML_CATEGORY_COLUMNS = ["Category", "SKUs", "Complete", "Incomplete", "Duplicate", "Errors"]

ML_REQUIRED_RE = re.compile(r"\(\s*\*\s*required\s*\)", re.I)
F_RE = re.compile(r"<f\b([^>]*?)(?:/>|>(.*?)</f>)", re.S)
REF_TOKEN_RE = re.compile(r"(?<![A-Za-z0-9_.$])(\$?)([A-Z]{1,3})(\$?)(\d+)(?![\w(!.])")
FORMULA_STRING_RE = re.compile(r'("(?:[^"]|"")*")')
ISNUMBER_REF_RE = re.compile(r"ISNUMBER\(\$?([A-Z]{1,3})\$?\d+\)")
ML_LEN_OWN_RE = re.compile(r"^LEN\(INDIRECT\(ADDRESS\(ROW\(\),COLUMN\(\)\)\)\)>(\d+)$")
ML_LEN_OTHER_RE = re.compile(r"^LEN\(INDIRECT\(ADDRESS\(ROW\(\)\+\(-?\d+\),COLUMN\(\)\+\(-?\d+\)\)\)\)>\d+$")
ML_DECLARATION_LEN_RE = re.compile(r'LEN\(\$?[A-Z]{1,3}\$?\d+&""\)=(\d+)')
ML_SQREF_RE = re.compile(r"^\$?([A-Z]{1,3})\$?(\d+)(?::\$?([A-Z]{1,3})\$?(\d+))?$")


def _shift_refs(formula, dr, dc):
    """Move the relative cell references of a formula by dr rows and dc columns, the way Excel
    fills a shared formula into another cell. Text in quotes is left alone."""
    if not (dr or dc):
        return formula

    def fix(m):
        col_abs, col, row_abs, row = m.groups()
        c = col_to_num(col) + (0 if col_abs else dc)
        r = int(row) + (0 if row_abs else dr)
        if c < 1 or r < 1:
            return "#REF!"
        return f"{col_abs}{num_to_col(c)}{row_abs}{r}"

    parts = FORMULA_STRING_RE.split(formula)
    return "".join(p if i % 2 else REF_TOKEN_RE.sub(fix, p) for i, p in enumerate(parts))


def _unshare_formulas(rows):
    """{row: row xml} with every shared formula written out in full in each cell, so rows can be
    removed or moved without breaking the formulas of the rows that stay."""
    masters = {}
    for r, row_xml in rows.items():
        for col, _, inner in _cells(row_xml):
            if not inner or "<f" not in inner:
                continue
            m = F_RE.search(inner)
            fa = attrs(m.group(1)) if m else {}
            if m and fa.get("t") == "shared" and m.group(2) and "si" in fa:
                masters.setdefault(fa["si"], (r, col, html.unescape(m.group(2))))

    def fix_cell(cm):
        inner = cm.group(2)
        if not inner or "<f" not in inner:
            return cm.group(0)
        ref = REF_RE.match(attrs(cm.group(1)).get("r", ""))

        def fix_f(fm):
            fa = attrs(fm.group(1))
            if fa.get("t") != "shared":
                return fm.group(0)
            if fm.group(2):                                  # the master cell: keep its own text
                text = html.unescape(fm.group(2))
            else:
                master = masters.get(fa.get("si"))
                if master is None:
                    return fm.group(0)
                mr, mc, text = master
                if ref:
                    text = _shift_refs(text, int(ref.group(2)) - mr, col_to_num(ref.group(1)) - mc)
            keep = "".join(f' {k}="{v}"' for k, v in fa.items() if k not in ("t", "ref", "si"))
            return f"<f{keep}>{html.escape(text, quote=False)}</f>"

        new_inner = F_RE.sub(fix_f, inner)
        if new_inner == inner:
            return cm.group(0)
        return f"<c{cm.group(1)}>{new_inner}</c>"

    return {r: CELL_RE.sub(fix_cell, row_xml) if "<f" in row_xml else row_xml for r, row_xml in rows.items()}


def _ml_label(text):
    """Header text as shown in the report: one line, without '*' and '(*Required)'; a long header
    with a colon is cut at the colon ('Title: include product, ...' -> 'Title')."""
    t = " ".join(ML_REQUIRED_RE.sub("", text or "").replace("*", "").split())
    if len(t) > 40 and ":" in t:
        t = t.split(":", 1)[0].strip()
    return t


def _ml_cells(row_xml, sst):
    """{column: (text, has a formula, is a number)} for one row."""
    out = {}
    for col, a, inner in _cells(row_xml):
        text = cell_text(a, inner, sst)
        out[col] = (text, bool(inner) and "<f" in inner, a.get("t", "n") == "n" and not is_blank(text))
    return out


def _sheet_states(z):
    """{sheet name: state} ('visible', 'hidden' or 'veryHidden')."""
    wb = ET.fromstring(z.read("xl/workbook.xml"))
    return {s.get("name"): s.get("state", "visible") for s in wb.find("m:sheets", NS)}


def _ml_red_dxfs(z):
    """For each conditional-formatting style: True if it paints the cell red (pink fill or red text)."""
    root = ET.fromstring(z.read("xl/styles.xml"))
    dxfs = root.find("m:dxfs", NS)
    out = []
    for dxf in (dxfs if dxfs is not None else []):
        fill = None
        for tag in ("bgColor", "fgColor"):
            fill = fill or _color_rgb(dxf.find(".//m:fill/m:patternFill/m:%s" % tag, NS))
        font = _color_rgb(dxf.find("m:font/m:color", NS))
        pink = bool(fill) and int(fill[0:2], 16) >= 0xE0 and \
            int(fill[0:2], 16) - max(int(fill[2:4], 16), int(fill[4:6], 16)) >= 0x20
        out.append(pink or is_red(font))
    return out


def _sqref_columns(sqref):
    """[(column, first column of its range)] for every column of a space-separated sqref."""
    cols = []
    for part in sqref.split():
        m = ML_SQREF_RE.match(part)
        if m:
            c1 = col_to_num(m.group(1))
            for c in range(c1, col_to_num(m.group(3) or m.group(1)) + 1):
                cols.append((c, c1))
    return cols


def _ml_red_rules(sheet_xml, red):
    """Read the tab's red rules: (mandatory columns, price columns, {column: format checks}, unread).
    Format checks: ('maxlen', n), ('number',), ('nonneg',), ('declaration', length)."""
    mandatory, price, formats, unread = set(), [], {}, []
    for block_attrs, body in CF_BLOCK_RE.findall(sheet_xml):
        cols = _sqref_columns(attrs(block_attrs).get("sqref", ""))
        for rule_attrs, rule_body in CFRULE_RE.findall(body):
            d = attrs(rule_attrs).get("dxfId")
            if d is None or not d.isdigit() or int(d) >= len(red) or not red[int(d)]:
                continue
            formula = html.unescape("".join(FORMULA_RE.findall(rule_body)))
            if not formula or not cols:
                continue
            flat = re.sub(r"\s+", "", formula)
            if flat.count("NOT(ISNUMBER(") >= 2:            # "at least one price must be a number"
                for c in ISNUMBER_REF_RE.findall(flat):
                    if col_to_num(c) not in price:
                        price.append(col_to_num(c))
                continue
            if ML_LEN_OTHER_RE.match(flat):                  # length of another column: checked there
                continue
            own_len = ML_LEN_OWN_RE.match(flat)
            if own_len and int(own_len.group(1)) == 0:       # "has any text": not a check of its own
                continue
            for c, first in cols:
                f = _shift_refs(flat, 0, c - first)
                L = num_to_col(c)
                checks = []
                blank = (re.search(rf'TRIM\(\$?{L}\$?\d+\)=""', f)
                         or re.search(rf'(?<![A-Z$])\$?{L}\$?\d+=""', f)
                         or re.search(rf'INDIRECT\("{L}"&ROW\(\)\)=""', f))
                if own_len:
                    checks.append(("maxlen", int(own_len.group(1))))
                if "ISTEXT(INDIRECT(ADDRESS(ROW(),COLUMN())))" in f or re.search(rf"ISTEXT\(\$?{L}\$?\d+\)", f):
                    checks.append(("number",))
                if re.search(rf"(?<![A-Z$])\$?{L}\$?\d+<0", f):
                    checks.append(("nonneg",))
                if "SUBSTITUTE(" in f and "YEAR(TODAY())" in f:
                    n = ML_DECLARATION_LEN_RE.search(f)
                    checks.append(("declaration", int(n.group(1)) if n else 15))
                if blank:
                    mandatory.add(c)
                elif not checks:
                    unread.append((c, formula))
                    continue
                for check in checks:
                    if check not in formats.setdefault(c, []):
                        formats[c].append(check)
    return mandatory, price, formats, unread


def _ml_dropdowns(sheet_xml):
    """{column: (list formula, strict)} for every list dropdown. strict = Excel refuses other values."""
    items = []
    for a, body in DV_RE.findall(sheet_xml):
        f = FORMULA1_RE.search(body or "")
        if attrs(a).get("type") == "list" and f:
            items.append((attrs(a), attrs(a).get("sqref", ""), html.unescape(f.group(1))))
    for a, body in X14_DV_RE.findall(sheet_xml):
        f, sq = XM_F_RE.search(body), XM_SQREF_RE.search(body)
        if attrs(a).get("type") == "list" and f and sq:
            items.append((attrs(a), sq.group(1), html.unescape(f.group(1))))
    found = {}
    for a, sqref, formula in items:
        strict = a.get("showErrorMessage") == "1" and a.get("errorStyle", "stop") == "stop"
        for c, _ in _sqref_columns(sqref):
            found.setdefault(c, (formula, strict))
    return found


def _ml_first_data(sheet_xml, header_row):
    """First product row: where the template's dropdowns and checks start (below the instruction rows)."""
    starts = Counter()
    sqrefs = [attrs(a).get("sqref", "") for a, _ in DV_RE.findall(sheet_xml)]
    sqrefs += [m.group(1) for m in XM_SQREF_RE.finditer(sheet_xml)]
    for sqref in sqrefs:
        for part in sqref.split():
            m = ML_SQREF_RE.match(part)
            if m and int(m.group(2)) > header_row:
                starts[int(m.group(2))] += 1
    return starts.most_common(1)[0][0] if starts else header_row + 1


def _ml_declaration_ok(value, length):
    """The template's import-declaration rule: `length` digits, starting with a year from 21 to this
    year and then 01-99."""
    v = value.strip()
    if len(v) != length or not v.isdigit():
        return False
    year = int(v[:2])
    return 21 <= year <= datetime.date.today().year % 100 and 1 <= int(v[2:4]) <= 99


def validate_mercado_libre(source, name):
    """Validate one Mercado Libre masterfile; every category tab is checked with its own rules.
    Returns the same shape as the other validators (see finish_result), plus 'categories'."""
    errors, notes, splits = [], [], []
    with zipfile.ZipFile(source) as z:
        paths = sheet_paths(z)
        states = _sheet_states(z)
        sst = shared_strings(z)
        red = _ml_red_dxfs(z)
        list_cache, sheet_cache = {}, {}

        def list_values(src):
            key = repr(src)
            if key not in list_cache:
                if src[0] == "fixed":
                    list_cache[key] = set(src[1])
                elif src[1] not in paths:
                    list_cache[key] = None
                else:
                    _, list_sheet, c1, c2, r1, r2 = src
                    if list_sheet not in sheet_cache:
                        sheet_cache[list_sheet] = {r: c for r, _, c in
                                                   read_rows(z.read(paths[list_sheet]).decode("utf-8"), sst)}
                    data = sheet_cache[list_sheet]
                    list_cache[key] = {data[r][c] for r in data if r >= r1 and (r2 is None or r <= r2)
                                       for c in range(c1, c2 + 1) if not is_blank(data[r].get(c))}
            return list_cache[key]

        for tab_index, (tab, path) in enumerate(paths.items()):
            if norm(tab) in ML_SKIP_TABS:
                continue
            sheet_xml = z.read(path).decode("utf-8")
            table = {}                                       # {row: {column: (text, formula?, number?)}}
            prev = 0
            for row_xml in split_sheet_xml(sheet_xml)[1]:
                prev = row_number(row_xml, prev)
                table[prev] = _ml_cells(row_xml, sst)
            header_row = None
            for r in sorted(table)[:ML_HEADER_SEARCH_ROWS]:
                if any(_ml_label(v[0]).casefold() == "sku" for v in table[r].values()):
                    header_row = r                           # the last header row holding "SKU"
            if header_row is None:
                if states.get(tab, "visible") == "visible":
                    notes.append(f"Tab '{tab}' has no SKU header, so it was not checked (it is kept as it is).")
                continue

            text = lambda r, c: table.get(r, {}).get(c, ("", False, False))[0]
            first = _ml_first_data(sheet_xml, header_row)
            top = table[header_row]
            labels = {}
            for c in sorted(top):
                here, above = _ml_label(text(header_row, c)), _ml_label(text(header_row - 1, c))
                if here and above and above.casefold() != here.casefold():
                    labels[c] = f"{here} - {above}"          # "Net proceeds in US$ - Chile"
                else:
                    labels[c] = here or above
            keys = {c: _ml_label(text(header_row, c)).casefold() for c in top}
            column = lambda c: f"{labels.get(c) or num_to_col(c)} ({num_to_col(c)})"

            def not_found(what):
                errors.append({"Tab": tab, "Row": "", "SKU": "", "Column": what, "Current Value": "",
                               "Error": "Column not found"})

            always = {}
            for label, test in ML_ALWAYS:
                c = next((c for c in sorted(keys) if keys[c] and test(keys[c])), None)
                if c is None:
                    not_found(label)
                else:
                    always[label] = c
            sku_col, title_col, photos_col = always.get("SKU"), always.get("Title"), always.get("Photos")

            # Official Store: the columns under the "Official Store" section title (rows above the header)
            store_cols = []
            for r in sorted(table):
                if r >= header_row:
                    break
                row = table[r]
                start = next((c for c in sorted(row) if norm(row[c][0]) == ML_STORE_SECTION), None)
                if start:
                    later = [c for c in sorted(row) if c > start and not is_blank(row[c][0])]
                    end = (later[0] - 1) if later else max(top)
                    store_cols = [c for c in range(start, end + 1) if c in top and keys.get(c)]
                    break
            if not store_cols:
                not_found("Official Store")

            mandatory, price_cols, formats, unread = _ml_red_rules(sheet_xml, red)
            if not price_cols:
                price_cols = [c for c in sorted(keys) if keys[c].startswith(("listing price", "net proceeds"))]
            if not price_cols:
                not_found("Price")
            mandatory |= set(always.values())
            mandatory -= set(store_cols) | set(price_cols)
            if unread:
                notes.append(f"'{tab}': a red rule could not be read for "
                             + ", ".join(column(c) for c, _ in unread) + ", so it was not checked.")

            dropdowns, loose, unread_lists = {}, [], []
            for c, (formula, strict) in sorted(_ml_dropdowns(sheet_xml).items()):
                if c not in top:
                    continue
                if not strict:
                    loose.append(c)
                    continue
                src = _tt_parse_list(formula)
                allowed = list_values(src) if src and src[0] in ("fixed", "range") else None
                if allowed is None:
                    unread_lists.append(c)
                else:
                    dropdowns[c] = allowed
            if unread_lists:
                notes.append(f"'{tab}': these dropdowns use a list this tool can't read, so they were not "
                             "checked: " + ", ".join(column(c) for c in unread_lists) + ".")
            if loose:
                notes.append(f"'{tab}': these dropdowns also accept typed values, so they were not checked "
                             "against their list: " + ", ".join(column(c) for c in loose) + ".")

            id_cols = {}
            if sku_col:
                id_cols[sku_col] = "SKU"
            upc = next((c for c in sorted(keys) if keys[c].startswith(ML_UPC.casefold())
                        or keys[c] in ID_HEADERS and c != sku_col), None)
            if upc:
                id_cols[upc] = ML_UPC

            rows, sku_of, skipped = [], {}, 0
            for r in in_batches(sorted(table), share=(tab_index, len(paths))):
                if r < first:
                    continue
                if is_blank(text(r, title_col)) and is_blank(text(r, sku_col)):
                    typed = [v for v, f, _ in table[r].values()
                             if not f and not is_blank(v) and norm(v) not in ML_FILLERS]
                    skipped += bool(typed)
                    continue
                rows.append(r)
                sku = text(r, sku_col).strip()
                sku_of[r] = sku
                cell = lambda c: table[r].get(c, ("", False, False))
                found = []
                for c in sorted(mandatory):
                    value, formula, _ = cell(c)
                    if is_blank(value) or (c == photos_col and formula):
                        found.append((c, {"Column": column(c), "Current Value": value, "Error": "Must be filled in",
                                          "_label": labels.get(c) or num_to_col(c), "_col": c}))
                if store_cols and all(is_blank(cell(c)[0]) for c in store_cols):
                    found.append((store_cols[0], {
                        "Column": "Official Store (" + ", ".join(num_to_col(c) for c in store_cols) + ")",
                        "Current Value": "", "Error": "At least one Official Store column must be filled in",
                        "_label": "Official Store"}))
                if price_cols and not any(cell(c)[2] for c in price_cols):
                    found.append((min(price_cols), {
                        "Column": "Price (" + ", ".join(num_to_col(c) for c in price_cols) + ")",
                        "Current Value": "", "Error": "At least one price must be filled in (as a number)",
                        "_label": "Price"}))
                for c in sorted(formats):
                    value, _, is_number = cell(c)
                    if is_blank(value):
                        continue
                    problem = None
                    for check in formats[c]:
                        if check[0] == "maxlen" and len(value) > check[1]:
                            problem = f"Too long: {len(value)} characters (max {check[1]})"
                        elif check[0] in ("number", "nonneg") and not is_number:
                            problem = "Must be a number"
                        elif check[0] == "nonneg" and is_number and float(value) < 0:
                            problem = "Must be 0 or more"
                        elif check[0] == "declaration" and not _ml_declaration_ok(value, check[1]):
                            problem = (f"Must be {check[1]} digits, starting with a year from 21 to "
                                       f"{datetime.date.today().year % 100:02d}")
                        if problem:
                            break
                    if problem:
                        found.append((c, {"Column": column(c), "Current Value": value, "Error": problem, "_col": c}))
                for c in sorted(dropdowns):
                    value = cell(c)[0]
                    if not is_blank(value) and value not in dropdowns[c]:
                        found.append((c, {"Column": column(c), "Current Value": value,
                                          "Error": "Not in the dropdown list", "_col": c, "_report_only": True}))
                for _, e in sorted(found, key=lambda x: x[0]):
                    errors.append({"Tab": tab, "Row": r, "SKU": sku, **e})

            splits.append({"tab": tab, "path": path, "first_data": first, "label_row": header_row,
                           "label_rows": {header_row}, "rows": rows, "sku": sku_of, "skipped": skipped,
                           "skip_reason": "have data but no Title or SKU", "labels": labels, "codes": {},
                           "id_cols": id_cols, "unshare": True})
    if not splits:
        raise ValueError("no category tab with a SKU header found; is this a Mercado Libre masterfile?")

    stem, _ = os.path.splitext(os.path.basename(name))
    result = {"kind": "validate", "name": os.path.basename(name), "stem": stem, "errors": errors, "notes": notes}
    return finish_result(source, result, splits, ML_RULES, ML_COLUMNS, ML_WIDTHS, categories=True)


# ================================================================ Error report, duplicates and split (all marketplaces)
# Every marketplace ends in finish_result(), which gives the same outputs for all of them:
#   * duplicate check: a SKU / UPC / EAN / GTIN value (ID_HEADERS, exact text as provided, blanks
#     ignored) on 2+ rows -> every copy is reported (yellow) and goes to the Duplicate file only
#   * a SKU with any error goes to Incomplete (TikTok's yellow warnings don't count); Noon only
#     counts blank mandatory fields (incomplete_on="missing")
#   * a column missing from the whole file ("Column not found") makes every SKU Incomplete
#   * Walmart: a SKU with an error in either tab is Incomplete, and both tabs are split by SKU
#   * the Incomplete file gets a "Missing Attributes" column listing the blank mandatory fields;
#     a SKU with only other problems gets NO_MISSING_TEXT (the details are in the error report)
#   * the error report (Summary + Errors sheets) and the Summary CSV

NO_MISSING_TEXT = "No missing fields - see error report"
COLUMN_LETTERS_RE = re.compile(r"\s\(([A-Z]{1,3})\)(?=$|\s/)")      # the " (AB)" after a column name


def _column_label(text):
    """'Brand (AO)' -> ('Brand', 'AO'); 'States (X) / ZIP Codes (Y)' -> ('States / ZIP Codes', 'X/Y')."""
    text = str(text or "")
    return COLUMN_LETTERS_RE.sub("", text).strip(), "/".join(COLUMN_LETTERS_RE.findall(text))


def _is_missing(error):
    error = str(error or "")
    return "must be filled in" in error.casefold() or error in ("Column not found", "Section not found")


def _rows_without_sku(cells, first_data, rows):
    """Rows below the headers that hold data but no SKU (left out of both output files)."""
    keep = set(rows)
    return sum(1 for r in cells if r >= first_data and r not in keep
               and any(not is_blank(x) for x in cells[r].values()))


# Column headers checked for duplicates (case, extra spaces, '(+)' and '*' ignored). Columns that may
# repeat on purpose, such as Parent SKU or Variant Group, are not in the list.
ID_HEADERS = {"sku", "shop sku", "seller sku", "partner sku", "partner sku unique",
              "upc", "ean", "gtin", "barcode", "product id", "external product id", "identifier code"}
DUPLICATE_RULE = "Duplicate check"
COMMON_COLUMNS = ["Row", "SKU", "Column", "Current Value", "Error"]
COMMON_WIDTHS = [7, 26, 44, 40, 60]


def _id_key(label):
    return norm((label or "").replace("(+)", "").replace("*", ""))


def find_duplicates(cells, label_row, rows):
    """{row: [(column, header, value, other rows with that value)]} for the ID columns
    (ID_HEADERS) of one sheet. Values are compared exactly as they are in the file."""
    labels = cells.get(label_row, {})
    found = {}
    for c in sorted(labels):
        if _id_key(labels[c]) not in ID_HEADERS:
            continue
        where = {}
        for r in rows:
            value = cells.get(r, {}).get(c)
            if not is_blank(value):
                where.setdefault(value, []).append(r)
        for value, same in where.items():
            if len(same) > 1:
                for r in same:
                    found.setdefault(r, []).append((c, labels[c].strip(), value, [x for x in same if x != r]))
    return found


def _missing_entry(e, labels):
    """(text for Missing Attributes, column letters, attribute name for the ranking) of one error."""
    label, letters = _column_label(e["Column"])
    if "_col" in e:
        letters = num_to_col(e["_col"])
        label = (labels.get(e["_col"]) or label).strip()
    return e.get("_label", label), letters, label


def _counts_as_missing(e):
    """True for errors that name a blank mandatory field (listed under Missing Attributes)."""
    return _is_missing(e.get("Error")) or "_label" in e


def error_sentence(e):
    """The error as one sentence that says what to fix, e.g. 'Size (AB) is mandatory and is blank'.
    Used for the Error column of the report and the screen, after Complete / Incomplete is decided."""
    column = str(e.get("Column") or "").strip() or "This field"
    text = str(e.get("Error") or "").strip()
    warning = text.startswith(WARNING_PREFIX)
    if warning:
        text = text[len(WARNING_PREFIX):]
    lower = text[:1].lower() + text[1:]
    expected = str(e.get("Expected Value") or "").strip()
    if text == "Must be filled in":
        sentence = f"{column} is mandatory and is blank"
    elif text == "Column not found":
        sentence = f"{column} is mandatory, but this column is not in the file"
    elif text == "Section not found":
        sentence = f"The section \"{column}\" is not in the file"
    elif text == "Value does not match":
        sentence = f"{column} must be \"{expected}\"" if expected else f"{column} does not have the expected value"
    elif text == "Duplicate variation":
        sentence = (f"{column}: duplicate variation - another row has the same product name, primary and "
                    "secondary variation value")
    elif text.startswith("Duplicate ") and " - same value in " in text:
        sentence = f"{column} is duplicated: the same value is in {text.split(' - same value in ', 1)[1]}"
    elif text.startswith("Category not found in "):
        sentence = f"{column}: the category is not in {text[len('Category not found in '):]}"
    elif text.startswith("Not in the dropdown list"):
        sentence = f"{column}: the value is {lower}"
    elif text.startswith(("Must ", "Longer than", "Too long")):
        sentence = f"{column} {'is ' if not text.startswith('Must ') else ''}{lower}"
    elif text.startswith("At least one") or " must " in text:
        sentence = text                                  # already says what to fill in
    else:
        sentence = f"{column}: {text}"
    return (WARNING_PREFIX + sentence) if warning else sentence


def _duplicates_across(sheets, parsed):
    """Mercado Libre: {(sheet index, row): [(column, header, value, [(sheet index, row), ...])]} for the
    id_cols of every sheet together, so the same SKU / UPC in two category tabs is a duplicate too."""
    where = {}
    for i, s in enumerate(sheets):
        cells = parsed[i][3]
        for c, label in sorted(s.get("id_cols", {}).items()):
            for r in s["rows"]:
                value = cells.get(r, {}).get(c)
                if not is_blank(value):
                    where.setdefault((label.casefold(), value), []).append((i, r, c, label))
    found = {}
    for (_, value), hits in where.items():
        if len(hits) > 1:
            for i, r, c, label in hits:
                found.setdefault((i, r), []).append(
                    (c, label, value, [(j, r2) for j, r2, _, _ in hits if (j, r2) != (i, r)]))
    return found


def finish_result(source, result, sheets, rules_name, columns, widths, incomplete_on="any", categories=False):
    """Finish a marketplace result: duplicate check, counts, error report, Summary CSV and the
    Complete / Incomplete / Duplicate files.

    result: dict with name, stem, errors (list of dicts with Row, SKU, Column, Current Value, Error,
    and Tab for several tabs), notes; optional region, total_warnings (show the warnings line),
    blank_rows, file_level_label.
    sheets: list of dicts with keys tab (as in the errors' 'Tab', or None), path, first_data,
    label_row (the header row: Missing Attributes heading and duplicate-column names), rows (checked
    row numbers), sku ({row: SKU}), skipped (rows left out), optional skip_reason, label_rows
    (None = every header row gets the Missing Attributes heading), labels / codes ({col: text}).
    The first sheet is the one counted in the summary.
    incomplete_on: "any" = any error makes a SKU Incomplete; "missing" = only blank mandatory fields.
    Errors with "_report_only" are listed but never make a SKU Incomplete.
    categories (Mercado Libre): every sheet is its own category of different products: rows are counted
    per tab, a "Column not found" applies to its own tab only, duplicates are checked across all tabs
    (sheet key id_cols {column: name}), and the result gets 'categories' and the file list. A sheet with
    "unshare" has its shared formulas written out in full, and calcChain.xml is left out of the outputs."""
    errors = result["errors"]
    notes = result["notes"] = list(result.get("notes", []))
    several_tabs = len(sheets) > 1 and not categories
    is_warning = lambda e: str(e.get("Error", "")).startswith(WARNING_PREFIX)
    fix_formulas = any(s.get("unshare") for s in sheets)

    with zipfile.ZipFile(source) as z:
        sst = shared_strings(z)
        parsed = []
        for s in sheets:
            prefix, row_xmls, suffix = split_sheet_xml(z.read(s["path"]).decode("utf-8"))
            rows, prev = {}, 0
            for row_xml in row_xmls:
                prev = row_number(row_xml, prev)
                rows[prev] = row_xml
            if s.get("unshare"):
                rows = _unshare_formulas(rows)
            cells = {r: parse_cells(rows[r], sst) for r in set(s["rows"]) | {s["label_row"]} if r in rows}
            parsed.append((prefix, rows, suffix, cells))

        # ---- duplicates: every copy is reported and goes to the Duplicate file
        first_dup = len(errors)
        dup_rows = []
        if categories:
            found_all = _duplicates_across(sheets, parsed)
            dup_rows = [{r for (j, r) in found_all if j == i} for i in range(len(sheets))]
            for i, r in sorted(found_all):
                s = sheets[i]
                for c, label, value, others in found_all[(i, r)]:
                    where = ", ".join(f"row {r2}" if j == i else f"'{sheets[j]['tab']}' row {r2}"
                                      for j, r2 in others)
                    errors.append({"Tab": s["tab"], "Row": r, "SKU": s["sku"].get(r, ""),
                                   "Column": f"{label} ({num_to_col(c)})", "Current Value": value,
                                   "Expected Value": "", "Error": f"Duplicate {label} - same value in {where}",
                                   "Rule": DUPLICATE_RULE})
        for s, (_, _, _, cells) in ([] if categories else zip(sheets, parsed)):
            found = find_duplicates(cells, s["label_row"], s["rows"])
            dup_rows.append(set(found))
            for r in sorted(found):
                for c, label, value, others in found[r]:
                    e = {"Row": r, "SKU": s["sku"].get(r, ""), "Column": f"{label} ({num_to_col(c)})",
                         "Current Value": value, "Expected Value": "",
                         "Error": f"Duplicate {label} - same value in row{'s' if len(others) > 1 else ''} "
                                  + ", ".join(str(x) for x in others),
                         "Rule": DUPLICATE_RULE}
                    if s["tab"] is not None:
                        e["Tab"] = s["tab"]
                    errors.append(e)
        if several_tabs:                    # Walmart: a duplicated SKU leaves both tabs
            dup_skus = {s["sku"].get(r, "") for s, d in zip(sheets, dup_rows) for r in d} - {""}
            dup_rows = [d | {r for r in s["rows"] if s["sku"].get(r, "") in dup_skus}
                        for s, d in zip(sheets, dup_rows)]

        # ---- which errors make a SKU Incomplete
        file_missing, by_row, bad_skus = {}, {}, set()     # file_missing: {tab (categories) or None: [...]}
        for e in errors[:first_dup]:
            if is_warning(e) or e.get("_report_only") or (incomplete_on == "missing" and not _counts_as_missing(e)):
                continue
            if e["Row"] == "":
                label, letters = _column_label(e["Column"])
                file_missing.setdefault(e.get("Tab") if categories else None, []).append((label, letters, label))
                continue
            by_row.setdefault((e.get("Tab"), e["Row"]), []).append(e)
            if e.get("SKU"):
                bad_skus.add(e["SKU"])

        counts, plans = Counter(), []
        for s, dups in zip(sheets, dup_rows):
            complete, incomplete, duplicate, missing = [], [], [], {}
            labels = s.get("labels", {})
            tab_missing = file_missing.get(s["tab"] if categories else None, [])
            for r in s["rows"]:
                if r in dups:
                    duplicate.append(r)
                    continue
                here = by_row.get((s["tab"], r), [])
                if not (tab_missing or here or (several_tabs and s["sku"].get(r, "") in bad_skus)):
                    complete.append(r)
                    continue
                names, seen = [], set()
                for shown, letters, attribute in tab_missing + [_missing_entry(e, labels) for e in here
                                                                if _counts_as_missing(e)]:
                    if (shown, letters) in seen:
                        continue
                    seen.add((shown, letters))
                    names.append(shown)
                    counts[(s["tab"], attribute, letters)] += 1
                incomplete.append(r)
                missing[r] = ", ".join(names) if names else NO_MISSING_TEXT
            plans.append((complete, incomplete, duplicate, missing))

        # ---- output workbooks: the original template with only the selected SKU rows
        report_progress(0.80)
        parts = {"complete_xlsx": {}, "incomplete_xlsx": {}, "duplicate_xlsx": {}}
        for s, (prefix, rows, suffix, _), (complete, incomplete, duplicate, missing) in zip(sheets, parsed, plans):
            header = [(r, rows[r]) for r in sorted(rows) if r < s["first_data"]]
            used = [x for _, x in header] + [rows[r] for r in complete + incomplete + duplicate if r in rows]
            last_col = max([1] + [c for x in used for c, _, _ in _cells(x)])
            label_rows = s["label_rows"] if "label_rows" in s else {s["label_row"]}
            pick = lambda selected: [rows[r] for r in selected if r in rows]
            parts["complete_xlsx"][s["path"]] = build_sheet(prefix, header, pick(complete), suffix, last_col,
                                                            first_data=s["first_data"])
            parts["incomplete_xlsx"][s["path"]] = build_sheet(
                prefix, header, pick(incomplete), suffix, last_col, [missing[r] for r in incomplete if r in rows],
                first_data=s["first_data"], label_rows=label_rows)
            parts["duplicate_xlsx"][s["path"]] = build_sheet(prefix, header, pick(duplicate), suffix, last_col,
                                                             first_data=s["first_data"])
        result["complete_xlsx"] = xlsx_bytes_many(z, parts["complete_xlsx"], fix_formulas)
        result["incomplete_xlsx"] = xlsx_bytes_many(z, parts["incomplete_xlsx"], fix_formulas)
        result["duplicate_xlsx"] = (xlsx_bytes_many(z, parts["duplicate_xlsx"], fix_formulas)
                                    if any(plan[2] for plan in plans) else None)

    # ---- counts (Walmart counts SKUs across both tabs; Mercado Libre rows of every tab; the others rows)
    row_errors = [e for e in errors if e["Row"] != "" and not is_warning(e)]
    if categories:
        units = {(s["tab"], r) for s in sheets for r in s["rows"]}
        bad_units = {(e.get("Tab"), e["Row"]) for e in row_errors} & units
    elif several_tabs:
        units = {s["sku"].get(r, "") for s in sheets for r in s["rows"]} - {""}
        bad_units = {e.get("SKU", "") for e in row_errors} & units
    else:
        units = set(sheets[0]["rows"])
        bad_units = {e["Row"] for e in row_errors} & units
    warnings = sum(1 for e in errors if is_warning(e))
    file_level = sum(1 for e in errors if e["Row"] == "")
    if categories:
        complete, incomplete, duplicate = ([x for plan in plans for x in plan[k]] for k in range(3))
    else:
        complete, incomplete, duplicate, _ = plans[0]
    for s in sheets:
        if s.get("skipped"):
            where = f" in '{s['tab']}'" if several_tabs or categories else ""
            notes.append(f"{s['skipped']} row(s){where} {s.get('skip_reason', 'have data but no SKU')}, "
                         "so they were left out of every output file.")
    first_tab = sheets[0]["tab"]
    codes = sheets[0].get("codes", {})
    _, ext = os.path.splitext(result["name"])
    show_warnings = "total_warnings" in result
    result.update({
        "ext": ext or ".xlsx",
        "rules": rules_name,
        "skus_checked": len(units),
        "skus_passed": len(units) - len(bad_units),
        "skus_with_errors": len(bad_units),
        "total_errors": len(errors) - warnings,
        "duplicate_errors": len(errors) - first_dup,
        "file_level_errors": file_level,
        "total": len(complete) + len(incomplete) + len(duplicate),
        "complete": len(complete),
        "incomplete": len(incomplete),
        "duplicate": len(duplicate),
        "missing_counts": [
            {"attribute": attribute + (f" [{tab}]" if categories or (several_tabs and tab != first_tab) else ""),
             "column": letters,
             "code": codes.get(col_to_num(letters), "") if letters.isalpha() and tab == first_tab
             and not categories else "",
             "skus": n}
            for (tab, attribute, letters), n in counts.most_common()],
        "report_columns": columns,
        "yellow_rows": [i for i, e in enumerate(errors) if i >= first_dup or is_warning(e)],
    })
    if show_warnings:
        result["total_warnings"] = warnings

    summary = [["Masterfile", result["name"]]]
    if result.get("region"):
        summary.append(["Region", result["region"]])
    summary += [["SKUs checked", result["skus_checked"]],
                ["SKUs passed", result["skus_passed"]],
                ["SKUs with errors", result["skus_with_errors"]],
                ["Total errors", result["total_errors"]],
                ["of which duplicated values (yellow)", result["duplicate_errors"]]]
    if show_warnings:
        summary.append(["Warnings (yellow, not counted as errors)", warnings])
    if file_level:
        summary.append([result.get("file_level_label", "of which column not found"), file_level])
    summary += [["Complete SKUs", result["complete"]],
                ["Incomplete SKUs", result["incomplete"]],
                ["Duplicate SKUs", result["duplicate"]]]
    if categories:
        per = []
        for s, plan in zip(sheets, plans):
            per.append({"Category": s["tab"], "SKUs": sum(len(plan[k]) for k in range(3)),
                        "Complete": len(plan[0]), "Incomplete": len(plan[1]), "Duplicate": len(plan[2]),
                        "Errors": sum(1 for e in errors if e.get("Tab") == s["tab"] and not is_warning(e))})
        result["categories"] = per
        for e in errors:
            e["Category"] = e.get("Tab", "")
        summary += [[f"Category: {p['Category']}",
                     f"{p['SKUs']} SKUs - {p['Complete']} Complete, {p['Incomplete']} Incomplete, "
                     f"{p['Duplicate']} Duplicate, {p['Errors']} errors"] for p in per]
    summary += [["Note", n] for n in notes]
    report_progress(0.95)
    for e in errors:                   # say what to fix, e.g. "Size (AB) is mandatory and is blank"
        e["Error"] = error_sentence(e)
    result["report_xlsx"] = report_xlsx(summary, errors, columns, widths, yellow_rows=result["yellow_rows"])
    result["summary_csv"] = summary_csv({**result, "warnings": notes}).encode("utf-8")
    if categories:                     # the split files' names and SKU counts per category
        names = output_names(result)
        listing = []
        for key, k in (("complete_xlsx", 0), ("incomplete_xlsx", 1), ("duplicate_xlsx", 2)):
            if key not in names:
                continue
            listing += [{"File": names[key], "Category": s["tab"], "SKUs": len(plan[k])}
                        for s, plan in zip(sheets, plans)]
            listing.append({"File": names[key], "Category": "All categories",
                            "SKUs": sum(len(plan[k]) for plan in plans)})
        buf = io.StringIO()
        w = csv.writer(buf, lineterminator="\n")
        w.writerow(["File", "Category", "SKUs"])
        w.writerows([x["File"], x["Category"], x["SKUs"]] for x in listing)
        result["file_list"] = listing
        result["file_list_csv"] = ("﻿" + buf.getvalue()).encode("utf-8")
    report_progress(1.0)
    return result


VALIDATORS = {"walmart": validate_walmart, "ebay": validate_ebay, "tiktok": validate_tiktok, "noon": validate_noon,
              "mercadolibre": validate_mercado_libre}
RUNNERS = {**SPLITTERS, **VALIDATORS}          # every marketplace gives the same outputs
EBAY_CLI_REGIONS = {r.split()[-1].lower(): r for r in EBAY_RULES}     # "us" -> "eBay US"


# ------------------------------------------------------------ command line

def process_file(path, args):
    """Check one masterfile and write the outputs of the chosen mode:
    validate = error report + summary; split = Complete / Incomplete / Duplicate files as well."""
    if args.marketplace == "ebay":
        result = validate_ebay(path, path, EBAY_CLI_REGIONS[args.region])
    else:
        result = RUNNERS[args.marketplace](path, path)
    os.makedirs(args.out_dir, exist_ok=True)
    names = output_names(result)
    keys = list(names) if args.mode == "split" else ["summary_csv"]
    outputs = {"report_xlsx": report_name(result), **{k: names[k] for k in keys}}
    saved = []
    for key, filename in outputs.items():
        out = os.path.join(args.out_dir, filename)
        if os.path.abspath(out) == os.path.abspath(path):
            raise ValueError("output would overwrite the input file; choose another --out-dir")
        with open(out, "wb") as f:
            f.write(result[key])
        saved.append(out)

    print(path + (f"  ({result['region']})" if result.get("region") else ""))
    print(f"  SKUs checked: {result['skus_checked']}  passed: {result['skus_passed']}  "
          f"with errors: {result['skus_with_errors']}  total errors: {result['total_errors']}  "
          f"duplicated values: {result['duplicate_errors']}")
    print(f"  Complete: {result['complete']}  Incomplete: {result['incomplete']}  Duplicate: {result['duplicate']}"
          + (f"  (blank rows skipped: {result['blank_rows']})" if result.get("blank_rows") else ""))
    for note in result["notes"]:
        print(f"  Note: {note}")
    for e in result["errors"][:args.top]:
        tab = f"{e['Tab']} " if e.get("Tab") else ""
        rule = f" [{e['Rule']}]" if e.get("Rule") else ""
        expected = f" (expected: {e['Expected Value']})" if e.get("Expected Value") else ""
        print(f"    {tab}row {e['Row']} {e['SKU']}: {e['Column']} - {e['Error']}{expected}{rule}")
    for out in saved:
        print(f"  Saved {out}")
    return result["total"], result["complete"], result["incomplete"], result["duplicate"], result["total_errors"]


def main():
    parser = argparse.ArgumentParser(description="Validate marketplace masterfiles (error report + summary) "
                                                 "or split them into Complete / Incomplete / Duplicate SKUs.")
    parser.add_argument("files", nargs="*", help="masterfile .xlsx paths")
    parser.add_argument("-m", "--marketplace", choices=sorted(RUNNERS), default="mirakl",
                        help="which template rules to use (default: mirakl)")
    parser.add_argument("--mode", choices=["validate", "split"], default="split",
                        help="validate = error report + summary; split = also the Complete / Incomplete / "
                             "Duplicate files (default: split)")
    parser.add_argument("-r", "--region", choices=sorted(EBAY_CLI_REGIONS),
                        help="eBay region (required with --marketplace ebay)")
    parser.add_argument("-l", "--list-file", help="text file with one masterfile path per line")
    parser.add_argument("-o", "--out-dir", default="split_output", help="output folder (default: split_output)")
    parser.add_argument("--top", type=int, default=10, help="how many errors to print (default 10)")
    args = parser.parse_args()

    targets = list(args.files)
    if args.list_file:
        with open(args.list_file, encoding="utf-8") as f:
            targets += [ln.strip().strip('"') for ln in f if ln.strip() and not ln.startswith("#")]
    if not targets:
        parser.error("provide at least one masterfile or --list-file")
    if args.marketplace == "ebay" and not args.region:
        parser.error("--marketplace ebay needs --region (us, uk, de or au)")

    done = failed = 0
    grand = [0, 0, 0, 0, 0]
    for target in targets:
        try:
            grand = [a + b for a, b in zip(grand, process_file(target, args))]
            done += 1
        except PermissionError as e:
            print(f"Failed {target}: {e} (is an output file open in Excel?)", file=sys.stderr)
            failed += 1
        except Exception as e:
            print(f"Failed {target}: {e}", file=sys.stderr)
            failed += 1

    print(f"Done. Files: {done}, failed: {failed}. SKUs: {grand[0]}, Complete: {grand[1]}, "
          f"Incomplete: {grand[2]}, Duplicate: {grand[3]}, errors: {grand[4]}. Output: {args.out_dir}")
    sys.exit(1 if failed else 0)


if __name__ == "__main__":
    main()
