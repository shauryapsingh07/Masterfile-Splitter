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

Walmart, eBay and TikTok are also split into Complete / Incomplete / Summary files with those
same rules: any error -> Incomplete (warnings don't count); "Missing Attributes" lists only blank
mandatory fields, or "No missing fields - see error report"; a column missing from the whole file
makes every SKU Incomplete; Walmart keeps both tabs, each with only that file's SKUs.

Used two ways:
    * command line:  python split_masterfile.py "Tesco UK All Catalog.xlsx" -o split
    * Streamlit app: app.py calls split_workbook() / split_target() / validate_walmart() / validate_ebay()
                     / validate_tiktok()

Examples:
    python split_masterfile.py "Tesco UK All Catalog.xlsx"
    python split_masterfile.py "Tesco UK All Catalog.xlsx" "Macy's All Catalog.xlsx" -o split
    python split_masterfile.py --marketplace target "Item Type Template Dietary Supplements.xlsx"
    python split_masterfile.py --marketplace walmart "Walmart-Full-Swanson-22 SKUs-Updated.xlsx" -o reports
    python split_masterfile.py --marketplace ebay --region uk "eBay UK masterfile.xlsx" -o reports
    python split_masterfile.py --marketplace tiktok "TTS-Full-Prompt Template.xlsx" -o reports
    python split_masterfile.py -l files.txt
"""
import argparse
import csv
import html
import io
import os
import posixpath
import re
import sys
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


def xlsx_bytes_many(src, replacements):
    """Copy every part of the source workbook unchanged, except the replaced sheets {zip path: xml text}."""
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zout:
        for info in src.infolist():
            data = (replacements[info.filename].encode("utf-8") if info.filename in replacements
                    else src.read(info.filename))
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
    w.writerow(["Blank rows skipped", result["blank_rows"]])
    for note in result["warnings"]:
        w.writerow(["Note", note])
    w.writerow([])
    w.writerow(["Rank", "Missing attribute", "Column", "Attribute code", "SKUs missing it", "% of all SKUs"])
    for rank, m in enumerate(result["missing_counts"], 1):
        w.writerow([rank, m["attribute"], m["column"], m["code"], m["skus"], pct(m["skus"])])
    return "﻿" + buf.getvalue()     # BOM so Excel opens it as UTF-8


# ------------------------------------------------------------ main logic

def _split(source, name, sheet_name, make_checker, rules_name, fallback_first_sheet=False):
    """Shared splitting flow. make_checker(ctx) returns (check(cells) -> [(col, name)], warnings)."""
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

        complete, incomplete, missing_texts = [], [], []
        counts, blank_rows, last_col = Counter(), 0, max(list(labels) + [1])
        for r, row_xml in rows:
            if r <= HEADER_ROWS:
                continue
            cells = parse_cells(row_xml, sst)
            if all(is_blank(v) for v in cells.values()):
                blank_rows += 1
                continue
            last_col = max([last_col] + list(cells))
            missing = check(cells)
            if missing:
                counts.update(c for c, _ in missing)
                incomplete.append(row_xml)
                missing_texts.append(", ".join(n for _, n in missing))
            else:
                complete.append(row_xml)

        complete_xlsx = xlsx_bytes(z, data_name, build_sheet(prefix, header_rows, complete, suffix, last_col))
        incomplete_xlsx = xlsx_bytes(z, data_name, build_sheet(prefix, header_rows, incomplete, suffix,
                                                               last_col, missing_texts))

    stem, ext = os.path.splitext(os.path.basename(name))
    result = {
        "name": os.path.basename(name),
        "stem": stem,
        "ext": ext or ".xlsx",
        "rules": rules_name,
        "total": len(complete) + len(incomplete),
        "complete": len(complete),
        "incomplete": len(incomplete),
        "blank_rows": blank_rows,
        "warnings": warnings,
        "missing_counts": [{"attribute": labels.get(c, ""), "column": num_to_col(c),
                            "code": codes.get(c, ""), "skus": n} for c, n in counts.most_common()],
        "complete_xlsx": complete_xlsx,
        "incomplete_xlsx": incomplete_xlsx,
    }
    result["summary_csv"] = summary_csv(result).encode("utf-8")
    return result


def split_workbook(source, name):
    """Split a Mirakl masterfile. source: path or binary file-like; name: original file name.
    Returns counts, ranked missing attributes, warnings, and the output files as bytes:
    complete_xlsx, incomplete_xlsx, summary_csv."""
    return _split(source, name, MIRAKL_SHEET, mirakl_checker, "Mirakl")


def split_target(source, name):
    """Split a Target item-type template (same return value as split_workbook)."""
    return _split(source, name, TARGET_RULES["sheet"], target_checker, "Target", fallback_first_sheet=True)


SPLITTERS = {"mirakl": split_workbook, "target": split_target}


def output_names(result):
    stem, ext = result["stem"], result["ext"]
    if result.get("region"):                       # eBay: say which region's rules were used
        stem = f"{stem} - {result['region']}"
    return {"complete_xlsx": f"{stem} - Complete{ext}",
            "incomplete_xlsx": f"{stem} - Incomplete{ext}",
            "summary_csv": f"{stem} - Summary.csv"}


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
    for r in tab.sku_rows:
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

    for r in tab.sku_rows:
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
    error_rows = [columns] + [[e[k] for k in columns] for e in errors]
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

    skus = {k: v for k, v in report.skus.items() if k}
    with_errors = sum(1 for v in skus.values() if v)
    file_level = sum(1 for e in report.errors if e["Row"] == "")
    stem, _ = os.path.splitext(os.path.basename(name))
    result = {
        "kind": "validate",
        "name": os.path.basename(name),
        "stem": stem,
        "skus_checked": len(skus),
        "skus_passed": len(skus) - with_errors,
        "skus_with_errors": with_errors,
        "total_errors": len(report.errors),
        "file_level_errors": file_level,
        "errors": report.errors,
        "notes": report.notes,
    }
    summary_rows = [["Masterfile", result["name"]],
                    ["SKUs checked", result["skus_checked"]],
                    ["SKUs passed", result["skus_passed"]],
                    ["SKUs with errors", result["skus_with_errors"]],
                    ["Total errors", result["total_errors"]]]
    if file_level:
        summary_rows.append(["of which column/section not found", file_level])
    summary_rows += [["Note", n] for n in report.notes]
    result["report_xlsx"] = report_xlsx(summary_rows, report.errors)
    return add_split_outputs(source, result, split_tabs, "Walmart US")


def _walmart_split_info(tab):
    """What add_split_outputs needs to split one Walmart tab by its SKU rows."""
    first = tab.header_row + 3                     # below the technical-name and description rows
    return {"tab": tab.name, "path": tab.path, "first_data": first, "label_row": tab.header_row,
            "rows": tab.sku_rows, "sku": {r: tab.sku(r) for r in tab.sku_rows},
            "skipped": _rows_without_sku(tab.cells, first, tab.sku_rows)}


def report_name(result):
    if result.get("region"):
        return f"{result['stem']} - {result['region']} Error Report.xlsx"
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
    file_level = len(errors)

    sku_rows = [r for r in sorted(cells) if r > header_row and not is_blank(cells[r].get(sku_col))]
    rows_with_errors = 0
    for r in sku_rows:
        row = cells[r]
        sku = row[sku_col].strip()
        before = len(errors)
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
        if len(errors) > before:
            rows_with_errors += 1

    stem, _ = os.path.splitext(os.path.basename(name))
    result = {
        "kind": "validate",
        "name": os.path.basename(name),
        "stem": stem,
        "region": region,
        "skus_checked": len(sku_rows),
        "skus_passed": len(sku_rows) - rows_with_errors,
        "skus_with_errors": rows_with_errors,
        "total_errors": len(errors),
        "file_level_errors": file_level,
        "errors": errors,
        "notes": notes,
    }
    summary_rows = [["Masterfile", result["name"]],
                    ["Region", region],
                    ["SKUs checked", result["skus_checked"]],
                    ["SKUs passed", result["skus_passed"]],
                    ["SKUs with errors", result["skus_with_errors"]],
                    ["Total errors", result["total_errors"]]]
    if file_level:
        summary_rows.append(["of which column not found", file_level])
    summary_rows += [["Note", n] for n in notes]
    result["report_xlsx"] = report_xlsx(summary_rows, errors, EBAY_COLUMNS, EBAY_WIDTHS)
    first = header_row + 1
    split = {"tab": None, "path": paths[sheet], "first_data": first, "label_row": header_row,
             "rows": sku_rows, "sku": {r: cells[r][sku_col].strip() for r in sku_rows},
             "skipped": _rows_without_sku(cells, first, sku_rows)}
    return add_split_outputs(source, result, [split], region)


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

    for r in rows:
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

    error_rows = {i["_row"] for i in issues if not i["_warn"] and i["_row"]}
    total_errors = sum(1 for i in issues if not i["_warn"])
    yellow = [n for n, i in enumerate(issues) if i["_warn"]]
    errors = [{k: i[k] for k in TIKTOK_COLUMNS} for i in issues]
    stem, _ = os.path.splitext(os.path.basename(name))
    result = {
        "kind": "validate",
        "name": os.path.basename(name),
        "stem": stem,
        "skus_checked": len(rows),
        "skus_passed": len(rows) - len(error_rows),
        "skus_with_errors": len(error_rows),
        "total_errors": total_errors,
        "total_warnings": len(yellow),
        "file_level_errors": file_level,
        "errors": errors,
        "notes": notes,
    }
    summary_rows = [["Masterfile", result["name"]],
                    ["SKUs checked", result["skus_checked"]],
                    ["SKUs passed", result["skus_passed"]],
                    ["SKUs with errors", result["skus_with_errors"]],
                    ["Total errors", result["total_errors"]],
                    ["Warnings (yellow, not counted as errors)", result["total_warnings"]]]
    if file_level:
        summary_rows.append(["of which column not found", file_level])
    summary_rows += [["Note", n] for n in notes]
    result["report_xlsx"] = report_xlsx(summary_rows, errors, TIKTOK_COLUMNS, TIKTOK_WIDTHS, yellow_rows=yellow)
    split = {"tab": None, "path": sheet_path, "first_data": heading_row + 3, "label_row": heading_row - 1,
             "rows": rows, "sku": sku_of, "skipped": 0}       # every row with data is checked
    return add_split_outputs(source, result, [split], "TikTok")


# ================================================================ Complete / Incomplete for validators
# Walmart US, eBay and TikTok are split like Mirakl and Target, using their own validation rules:
#   * a SKU with any error goes to Incomplete (TikTok's yellow warnings don't count)
#   * a column missing from the whole file ("Column not found") makes every SKU Incomplete
#   * Walmart: a SKU with an error in either tab is Incomplete, and both tabs are split by SKU
#   * the Incomplete file gets a "Missing Attributes" column listing the blank mandatory fields;
#     a SKU with only other problems gets NO_MISSING_TEXT (the details are in the error report)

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


def add_split_outputs(source, result, sheets, rules_name):
    """Add complete_xlsx, incomplete_xlsx, summary_csv and the Complete/Incomplete counts to a
    validator result. sheets: list of dicts with keys tab (as in the errors' 'Tab', or None), path,
    first_data, label_row, rows (checked row numbers), sku ({row: SKU}) and skipped (rows left out).
    The first sheet is the one counted in the summary."""
    errors = [e for e in result["errors"] if not str(e.get("Error", "")).startswith(WARNING_PREFIX)]
    file_missing = []
    by_row, bad_skus = {}, set()
    for e in errors:
        if e["Row"] == "":
            file_missing.append(_column_label(e["Column"]))
            continue
        by_row.setdefault((e.get("Tab"), e["Row"]), []).append(e)
        if e.get("SKU"):
            bad_skus.add(e["SKU"])
    several_tabs = len(sheets) > 1

    counts, letters_of, plans = Counter(), {}, []
    for s in sheets:
        complete, incomplete, missing = [], [], {}
        for r in s["rows"]:
            here = by_row.get((s["tab"], r), [])
            if not (file_missing or here or (several_tabs and s["sku"].get(r, "") in bad_skus)):
                complete.append(r)
                continue
            names = []
            for label, letters in file_missing + [_column_label(e["Column"]) for e in here if _is_missing(e["Error"])]:
                if label not in names:
                    names.append(label)
                    letters_of.setdefault((s["tab"], label), letters)
                    counts[(s["tab"], label)] += 1
            incomplete.append(r)
            missing[r] = ", ".join(names) if names else NO_MISSING_TEXT
        plans.append((complete, incomplete, missing))

    with zipfile.ZipFile(source) as z:
        complete_parts, incomplete_parts = {}, {}
        for s, (complete, incomplete, missing) in zip(sheets, plans):
            prefix, row_xmls, suffix = split_sheet_xml(z.read(s["path"]).decode("utf-8"))
            rows, prev = {}, 0
            for row_xml in row_xmls:
                prev = row_number(row_xml, prev)
                rows[prev] = row_xml
            header = [(r, rows[r]) for r in sorted(rows) if r < s["first_data"]]
            used = [x for _, x in header] + [rows[r] for r in complete + incomplete if r in rows]
            last_col = max([1] + [c for x in used for c, _, _ in _cells(x)])
            complete_parts[s["path"]] = build_sheet(
                prefix, header, [rows[r] for r in complete if r in rows], suffix, last_col,
                first_data=s["first_data"])
            incomplete_parts[s["path"]] = build_sheet(
                prefix, header, [rows[r] for r in incomplete if r in rows], suffix, last_col,
                [missing[r] for r in incomplete if r in rows], first_data=s["first_data"],
                label_rows={s["label_row"]})
        result["complete_xlsx"] = xlsx_bytes_many(z, complete_parts)
        result["incomplete_xlsx"] = xlsx_bytes_many(z, incomplete_parts)

    first_tab = sheets[0]["tab"]
    complete, incomplete, _ = plans[0]
    notes = list(result.get("notes", []))
    for s in sheets:
        if s.get("skipped"):
            where = f" in '{s['tab']}'" if several_tabs else ""
            notes.append(f"{s['skipped']} row(s){where} have data but no SKU, so they were left out of both files.")
    _, ext = os.path.splitext(result["name"])
    result.update({
        "ext": ext or ".xlsx",
        "rules": rules_name,
        "total": len(complete) + len(incomplete),
        "complete": len(complete),
        "incomplete": len(incomplete),
        "missing_counts": [
            {"attribute": label + (f" [{tab}]" if several_tabs and tab != first_tab else ""),
             "column": letters_of[(tab, label)], "code": "", "skus": n}
            for (tab, label), n in counts.most_common()],
    })
    result["summary_csv"] = summary_csv({**result, "blank_rows": 0, "warnings": notes}).encode("utf-8")
    return result


VALIDATORS = {"walmart": validate_walmart, "ebay": validate_ebay, "tiktok": validate_tiktok}
EBAY_CLI_REGIONS = {r.split()[-1].lower(): r for r in EBAY_RULES}     # "us" -> "eBay US"


# ------------------------------------------------------------ command line

def validate_file(path, args):
    if args.marketplace == "ebay":
        result = validate_ebay(path, path, EBAY_CLI_REGIONS[args.region])
    else:
        result = VALIDATORS[args.marketplace](path, path)
    os.makedirs(args.out_dir, exist_ok=True)
    outputs = {"report_xlsx": report_name(result), **output_names(result)}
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
          f"with errors: {result['skus_with_errors']}  total errors: {result['total_errors']}")
    print(f"  Complete: {result['complete']}  Incomplete: {result['incomplete']}")
    for note in result["notes"]:
        print(f"  Note: {note}")
    for e in result["errors"][:args.top]:
        if "Rule" in e:
            tab = f"{e['Tab']} " if "Tab" in e else ""
            print(f"    {tab}row {e['Row']} {e['SKU']}: {e['Column']} - {e['Error']} [{e['Rule']}]")
        else:
            print(f"    row {e['Row']} {e['SKU']}: {e['Column']} - {e['Error']} (expected: {e['Expected Value']})")
    for out in saved:
        print(f"  Saved {out}")
    return result["skus_checked"], result["skus_passed"], result["skus_with_errors"]


def split_file(path, args):
    result = SPLITTERS[args.marketplace](path, path)
    os.makedirs(args.out_dir, exist_ok=True)
    saved = []
    for key, filename in output_names(result).items():
        out = os.path.join(args.out_dir, filename)
        if os.path.abspath(out) == os.path.abspath(path):
            raise ValueError("output would overwrite the input file; choose another --out-dir")
        with open(out, "wb") as f:
            f.write(result[key])
        saved.append(out)

    print(path)
    print(f"  SKUs: {result['total']}  Complete: {result['complete']}  Incomplete: {result['incomplete']}"
          + (f"  (blank rows skipped: {result['blank_rows']})" if result["blank_rows"] else ""))
    for note in result["warnings"]:
        print(f"  Note: {note}")
    for m in result["missing_counts"][:args.top]:
        print(f"    missing {m['attribute']} [{m['column']}]: {m['skus']} SKU(s)")
    for out in saved:
        print(f"  Saved {out}")
    return result["total"], result["complete"], result["incomplete"]


def main():
    parser = argparse.ArgumentParser(description="Split masterfiles into Complete and Incomplete SKUs "
                                                 "using the template's mandatory (red) fields, or "
                                                 "validate Walmart / eBay / TikTok masterfiles (--marketplace "
                                                 "walmart, --marketplace ebay --region us|uk|de|au, "
                                                 "--marketplace tiktok).")
    parser.add_argument("files", nargs="*", help="masterfile .xlsx paths")
    parser.add_argument("-m", "--marketplace", choices=sorted(list(SPLITTERS) + list(VALIDATORS)),
                        default="mirakl", help="which template rules to use (default: mirakl)")
    parser.add_argument("-r", "--region", choices=sorted(EBAY_CLI_REGIONS),
                        help="eBay region (required with --marketplace ebay)")
    parser.add_argument("-l", "--list-file", help="text file with one masterfile path per line")
    parser.add_argument("-o", "--out-dir", default="split_output", help="output folder (default: split_output)")
    parser.add_argument("--top", type=int, default=10,
                        help="how many top missing attributes / errors to print (default 10)")
    args = parser.parse_args()

    targets = list(args.files)
    if args.list_file:
        with open(args.list_file, encoding="utf-8") as f:
            targets += [ln.strip().strip('"') for ln in f if ln.strip() and not ln.startswith("#")]
    if not targets:
        parser.error("provide at least one masterfile or --list-file")
    if args.marketplace == "ebay" and not args.region:
        parser.error("--marketplace ebay needs --region (us, uk, de or au)")

    validating = args.marketplace in VALIDATORS
    run = validate_file if validating else split_file
    done = failed = 0
    grand = [0, 0, 0]
    for target in targets:
        try:
            grand = [a + b for a, b in zip(grand, run(target, args))]
            done += 1
        except PermissionError as e:
            print(f"Failed {target}: {e} (is an output file open in Excel?)", file=sys.stderr)
            failed += 1
        except Exception as e:
            print(f"Failed {target}: {e}", file=sys.stderr)
            failed += 1

    if validating:
        print(f"Done. Files validated: {done}, failed: {failed}. "
              f"SKUs checked: {grand[0]}, passed: {grand[1]}, with errors: {grand[2]}. Output: {args.out_dir}")
    else:
        print(f"Done. Files split: {done}, failed: {failed}. "
              f"SKUs: {grand[0]}, Complete: {grand[1]}, Incomplete: {grand[2]}. Output: {args.out_dir}")
    sys.exit(1 if failed else 0)


if __name__ == "__main__":
    main()
