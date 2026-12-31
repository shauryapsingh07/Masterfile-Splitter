"""Streamlit front end for the Masterfile Splitter.

Run locally:   streamlit run app.py
Deploy:        push this folder to GitHub, then create an app on Streamlit Community Cloud
               with app.py as the main file.
"""
import importlib
import io
import zipfile

import streamlit as st

import split_masterfile

# Streamlit reruns app.py after a GitHub upload but can keep the old split_masterfile in memory,
# which breaks the import below until the app is rebooted. Reloading it every run avoids that.
importlib.reload(split_masterfile)

from split_masterfile import (EBAY_ANY, EBAY_BLANK, EBAY_RULES, NOON_MANDATORY, TARGET_RULES, YELLOW_RGB,
                              output_names, report_name, split_target, split_workbook, validate_ebay,
                              validate_mercado_libre, validate_noon, validate_tiktok, validate_walmart)

MODE_VALIDATE = "Validate (error report + summary)"
MODE_SPLIT = "Split into Complete / Incomplete"
DUPLICATE_TEXT = ("**Duplicates (all marketplaces):** a SKU, UPC, EAN or GTIN value (exact text, as in the file) "
                  "on two or more rows is reported in yellow with the other row numbers, and every copy goes to "
                  "the **Duplicate** file instead of Complete / Incomplete. Parent SKU and Variant Group may repeat.")


def ebay_rules_text(region):
    """The selected eBay region's rules, as shown above the uploader."""
    rules = EBAY_RULES[region]
    any_value = [label for label, expected in rules if expected == EBAY_ANY]
    fixed = [(label, expected) for label, expected in rules if expected not in (EBAY_ANY, EBAY_BLANK)]
    blank = [label for label, expected in rules if expected == EBAY_BLANK]
    text = (f"Every SKU row is checked against the **{region}** rules and every problem is listed:\n"
            "- **Mandatory (any value):** " + ", ".join(any_value) + "\n"
            "- **Mandatory, must be exactly:** " + "; ".join(f'{label} = "{value}"' for label, value in fixed) + "\n")
    if blank:
        text += "- **Must be blank:** " + ", ".join(blank) + "\n"
    return text + ("\nFixed values ignore capital letters and spaces at the start or end. "
                   "Cells holding only spaces count as blank. Values are never changed or guessed.")

st.set_page_config(page_title="Masterfile Splitter", page_icon="📑", layout="wide")

# Marketplaces shown in the dropdown.
#   splitter: the function that splits that marketplace's file (None = not built yet).
#   note:     one line shown under the dropdown.
# To add a marketplace, add an entry here; to give it logic, point "splitter" at its function.
MARKETPLACES = {
    "Mirakl": {
        "splitter": split_workbook,
        "note": "Mirakl templates (e.g. Tesco UK, Macy's). Mandatory = cells highlighted in red "
                "for the SKU's category, read from the template's Columns sheet.",
        "rules": "Each SKU is checked against the cells the template highlights in **red** "
                 "(mandatory for that SKU's category). A SKU is **Complete** when every red cell has a value. "
                 "Values are never judged or changed, and any non-blank entry counts as filled.",
    },
    "Target": {
        "splitter": split_target,
        "note": "Target item-type templates (sheet 'Bulk Product Data'). Mandatory = red header columns, "
                "plus the always-mandatory columns and the conditional rules listed below.",
        "rules": "A SKU is **Complete** when every mandatory column has a value:\n"
                 "- every column whose header is **red**\n"
                 "- always: " + ", ".join(TARGET_RULES["always"]) + "\n"
                 + "".join(f"- **{needed}** when **{trigger}** is \"{value}\"\n"
                           for trigger, value, needed in TARGET_RULES["conditional"])
                 + "\nValues are never changed, and any non-blank entry counts as filled.",
    },
    "eBay": {
        "splitter": validate_ebay,
        "regions": list(EBAY_RULES),     # shows the Region dropdown; each region has its own rules
        "note": "eBay masterfiles (US, UK, DE, AU). Pick the region, then upload; columns are found by header "
                "name and the file is not changed.",
    },
    "TikTok": {
        "splitter": validate_tiktok,
        "label": "TikTok",
        "note": "TikTok Shop templates (tab 'Template'). The rules are read from each file: the Mandatory "
                "headings row, the category highlighting in the hidden HiddenStyle tab, and the dropdown lists. "
                "The file is not changed.",
        "rules": "Every row from the first data row down that has any data is checked:\n"
                 "- **Mandatory:** columns headed *Mandatory*, columns highlighted (red border) for the row's "
                 "category, plus **Seller SKU** and **Product Status**\n"
                 "- **Must be blank:** grey (Forbid) cells for the category, and **Starting bid** always\n"
                 "- **Warehouses:** at least one warehouse quantity filled, and every filled quantity must be **0**\n"
                 "- **CA prop 65:** Yes → Reprotoxic chemicals / Carcinogen filled; No → left blank. "
                 "**Dangerous goods** = Yes → Safety Data Sheet filled\n"
                 "- **Variations:** same Product name on 2+ rows → Primary variation name, value and image 1; "
                 "same Product name and primary name/value on 2+ rows → Secondary variation name and value; "
                 "same Product name + primary value + secondary value → *Duplicate variation*\n"
                 "- **Dropdowns:** a filled dropdown cell must use a value from its list\n"
                 "- **Unknown category:** *Category not found in template*, the other rules still apply\n"
                 "- **Yellow warnings** (not counted as errors): Seller SKU over 100 characters, variation names "
                 "over 20 characters, weight/dimensions not above 0, Retail Price outside 0.01–7,600, image URLs "
                 "not starting with http:// or https://\n\n"
                 "Cells holding only spaces count as blank. Values are never changed or guessed.",
    },
    "Noon": {
        "splitter": validate_noon,
        "note": "Noon templates (tab 'template_data': headers in row 8, codes in row 9, data from row 10). "
                "Columns are found by header name; the file is not changed.",
        "rules": "Every row from row 10 with a value in any mandatory column is checked:\n"
                 "- **Mandatory (decide Complete / Incomplete):** " + ", ".join(NOON_MANDATORY) + "\n"
                 "- **Dropdowns:** a filled dropdown cell must be exactly a value of its list (capital letters "
                 "and spaces count). Product Type must be in the list of its Family, and Product Subtype in the "
                 "list of its Product Type. Wrong values are listed in the error report but don't make a SKU "
                 "Incomplete.\n"
                 "- Every other column is optional.\n\n"
                 "Cells holding only spaces count as blank. Values are never changed or guessed.",
    },
    "Mercado Libre": {
        "splitter": validate_mercado_libre,
        "note": "Mercado Libre templates. Every tab except Help and Legal with a SKU header is a category, "
                "checked with its own rules. Columns are found by header name; the file is not changed.",
        "rules": "Every row with a **Title** or **SKU** in a category tab is checked with that tab's rules:\n"
                 "- **Always mandatory:** Title, SKU, Description, Warranty type, Photos, at least one "
                 "**Official Store** column and at least one **price** filled in as a number\n"
                 "- **Mandatory by colour:** every column the tab highlights in **red** when blank (read "
                 "separately for each category)\n"
                 "- **Format checks** (also make a SKU Incomplete): the tab's red rules, such as Title over 60 "
                 "characters, number-only columns and the import declaration number\n"
                 "- **Dropdowns:** a value must be in the dropdown list (listed in the error report, doesn't make "
                 "a SKU Incomplete). Dropdowns that also accept typed values are not checked\n"
                 "- **Photos:** a cell holding only the template's formula counts as blank\n"
                 "- \"Select\" and \"Type or choose a value\" count as filled; cells holding only spaces count "
                 "as blank\n\n"
                 "The split files keep every tab (Help, Legal and the dropdown lists too); each category tab "
                 "holds only its own SKUs. Values are never changed or guessed.",
    },
    "Walmart US": {
        "splitter": validate_walmart,
        "label": "Walmart",
        "note": "Walmart US masterfiles (tabs 'Product Content And Site Exp' and, if present, "
                "'Trade Item Configurations'). Checks the file and reports every error; the file is not changed.",
        "rules": "Every SKU row is checked and every problem is listed:\n"
                 "- **Trade Item Configurations:** SKU, Country of Origin, Width, Height, Depth and Weight filled\n"
                 "- **A. Always mandatory:** SKU, Spec Product Type, Condition, Required Storage Condition, "
                 "Additional Image URL to URL 3, Manufacturer Name and Part Number, Size, Total Count, "
                 "Site Start and End Date, Third Party Product Fulfillment Type, and every column under "
                 "*Required for the item to be visible on Walmart website* (grey cells there don't apply). "
                 "California Prop 65 Warning Text is mandatory when *Is Prop 65 Warning Required* = Yes\n"
                 "- **B. Conditionally Required section (if the file has one):** white cell must be filled, "
                 "grey may be blank, worked out from the template's own colour rule for each row\n"
                 "- **C. State restrictions:** Commercial or Illegal for Sale needs States or ZIP Codes; "
                 "None needs both blank\n"
                 "- **D. Label image:** Ingredient List needs Label Image URL; any value other than No Label "
                 "also needs Safety Data Sheet and Number of Unique Hazardous Components\n"
                 "- **E. Batteries:** Yes needs Battery Size, and a lithium battery field when the battery type "
                 "is lithium; No needs all battery fields blank\n\n"
                 "Cells holding only spaces count as blank. Values are never changed or guessed.",
    },
}
# Marketplaces whose logic is still to be built: shown in the dropdown as "not built yet".
_ORDER = ["Mirakl", "Bol", "cDiscount", "Zalando", "Allegro", "OTTO", "eBay", "TikTok", "Noon",
          "Walmart US", "Walmart CA", "Target", "Mercado Libre"]
for _name in _ORDER:
    MARKETPLACES.setdefault(_name, {"splitter": None, "note": f"{_name} masterfile template."})
MARKETPLACES = {k: MARKETPLACES[k] for k in _ORDER}   # dropdown order


@st.cache_data(show_spinner=False, max_entries=20)
def run_split(marketplace: str, data: bytes, name: str, region: str = ""):
    splitter = MARKETPLACES[marketplace]["splitter"]
    if region:
        return splitter(io.BytesIO(data), name, region)
    return splitter(io.BytesIO(data), name)


st.title("Masterfile Splitter")

marketplace = st.selectbox("Marketplace", list(MARKETPLACES))
config = MARKETPLACES[marketplace]
st.caption(config["note"])
if config["splitter"] is None:
    st.warning(f"The splitting logic for **{marketplace}** hasn't been built yet.")
    st.stop()

# Region dropdown: only for marketplaces that have regions (eBay). Nothing runs until one is picked.
region = ""
if config.get("regions"):
    region = st.selectbox("Region", config["regions"], index=None, placeholder="Select a region",
                          key=f"region-{marketplace}")
    if region is None:
        st.info("Select a region to start.")
        st.stop()

rules_text = ebay_rules_text(region) if region else config["rules"]
st.markdown("Upload one or more masterfiles. " + rules_text + "\n\n" + DUPLICATE_TEXT)

# The uploader's key includes the marketplace and region, so changing either clears the files and results.
files = st.file_uploader("Masterfiles (.xlsx)", type=["xlsx", "xlsm"], accept_multiple_files=True,
                         key=f"files-{marketplace}-{region}")

if not files:
    st.info("Waiting for files. Your files are only read, never changed.")
    st.stop()

# After the upload: what should the tool do with the files?
mode = st.radio("What do you want to do with these files?", [MODE_VALIDATE, MODE_SPLIT], index=None,
                horizontal=True, key=f"mode-{marketplace}-{region}")
if mode is None:
    st.info("Choose **Validate** (error report and summary) or **Split** (Complete, Incomplete and Duplicate "
            "files, plus the error report and summary).")
    st.stop()
SPLIT = mode == MODE_SPLIT

results = []
for f in files:
    with st.spinner(f"Checking {f.name} ..."):
        try:
            results.append(run_split(marketplace, f.getvalue(), f.name, region))
        except Exception as e:  # show the problem, keep going with the other files
            st.error(f"**{f.name}** could not be checked: {e}")

if not results:
    st.stop()

XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


def downloads(res):
    """(button label, file name, bytes, mime) for one result, in the chosen mode."""
    names = output_names(res)
    items = []
    if SPLIT:
        items += [("Complete SKUs (.xlsx)", names["complete_xlsx"], res["complete_xlsx"], XLSX_MIME),
                  ("Incomplete SKUs (.xlsx)", names["incomplete_xlsx"], res["incomplete_xlsx"], XLSX_MIME)]
        if "duplicate_xlsx" in names:
            items.append(("Duplicate SKUs (.xlsx)", names["duplicate_xlsx"], res["duplicate_xlsx"], XLSX_MIME))
        if "file_list_csv" in names:
            items.append(("File list (.csv)", names["file_list_csv"], res["file_list_csv"], "text/csv"))
    items += [("Error report (.xlsx)", report_name(res), res["report_xlsx"], XLSX_MIME),
              ("Summary report (.csv)", names["summary_csv"], res["summary_csv"], "text/csv")]
    return items


# One zip with every output, for convenience.
bundle = io.BytesIO()
with zipfile.ZipFile(bundle, "w", zipfile.ZIP_DEFLATED) as z:
    for res in results:
        for _, filename, data, _ in downloads(res):
            z.writestr(filename, data)

plural = "s" if len(results) > 1 else ""
total = sum(r["total"] for r in results)
st.download_button(
    f"Download all {'outputs' if SPLIT else 'reports'} ({len(results)} file{plural}, {total} SKUs) as .zip",
    bundle.getvalue(),
    file_name="masterfile_split_outputs.zip" if SPLIT else "masterfile_reports.zip",
    mime="application/zip",
    type="primary",
)

for res in results:
    st.divider()
    st.subheader(res["name"])
    if res.get("region"):
        st.caption(f"Region: **{res['region']}**")
    pct = (lambda n: f"{100.0 * n / res['total']:.1f}%") if res["total"] else (lambda n: "0%")

    c1, c2, c3, c4 = st.columns(4)
    if SPLIT:
        c1.metric("Total SKUs", f"{res['total']:,}")
        c2.metric("Complete", f"{res['complete']:,}", pct(res["complete"]), delta_color="off")
        c3.metric("Incomplete", f"{res['incomplete']:,}", pct(res["incomplete"]), delta_color="off")
        c4.metric("Duplicate", f"{res['duplicate']:,}", pct(res["duplicate"]), delta_color="off")
    else:
        c1.metric("SKUs checked", f"{res['skus_checked']:,}")
        c2.metric("SKUs passed", f"{res['skus_passed']:,}")
        c3.metric("SKUs with errors", f"{res['skus_with_errors']:,}")
        c4.metric("Total errors", f"{res['total_errors']:,}")
    if res["duplicate_errors"]:
        st.warning(f"{res['duplicate_errors']:,} duplicated SKU / UPC / EAN / GTIN value(s) found; they are shown "
                   "in yellow" + (" and those SKUs are in the Duplicate file." if SPLIT else "."))
    if res.get("total_warnings"):
        st.caption(f"Plus {res['total_warnings']:,} warning(s), shown in yellow. Warnings don't count as errors.")
    if res.get("blank_rows"):
        st.caption(f"{res['blank_rows']} completely blank row(s) were skipped.")
    if res["file_level_errors"]:
        if res.get("categories"):
            st.warning(f"{res['file_level_errors']} listed column(s) were not found; they are listed first for "
                       "their category" + (", and every SKU of that category is Incomplete." if SPLIT else "."))
        else:
            st.warning(f"{res['file_level_errors']} listed column(s) or section(s) were not found in this file; "
                       "they are at the top of the error table" + (", and every SKU is Incomplete." if SPLIT else "."))
    for note in res["notes"]:
        st.info(note)
    if res.get("categories"):
        st.markdown("**Summary by category**")
        st.dataframe(res["categories"], hide_index=True, use_container_width=True)

    items = downloads(res)
    for col, (label, filename, data, mime) in zip(st.columns(len(items)), items):
        col.download_button(label, data, file_name=filename, mime=mime,
                            key=f"{label}-{res['name']}-{region}", use_container_width=True)
    if SPLIT and res.get("file_list"):
        st.markdown("**Split files** (all of them are in the .zip above)")
        st.dataframe(res["file_list"], hide_index=True, use_container_width=True)

    if SPLIT:
        if res["missing_counts"]:
            st.markdown("**Most commonly missing attributes** (Incomplete SKUs)")
            rows = [{"Attribute": m["attribute"], "Column": m["column"], "Code": m["code"],
                     "SKUs missing": m["skus"],
                     "% of SKUs": round(100.0 * m["skus"] / res["total"], 1) if res["total"] else 0.0}
                    for m in res["missing_counts"]]
            st.dataframe(rows, hide_index=True, use_container_width=True,
                         column_config={"% of SKUs": st.column_config.ProgressColumn(
                             "% of SKUs", min_value=0, max_value=100, format="%.1f%%")})
        elif res["incomplete"]:
            st.info("The Incomplete SKUs have no blank mandatory fields; see the error report for their errors.")
        elif not res["duplicate"]:
            st.success("Every SKU is Complete.")
        continue

    if res["errors"]:
        import pandas as pd   # installed with Streamlit

        text_cols = ("Row", "Current Value", "Expected Value")
        columns = res["report_columns"]
        table = pd.DataFrame([{k: (str(e.get(k, "")) if k in text_cols else e.get(k, "")) for k in columns}
                              for e in res["errors"]], columns=columns)
        yellow_rows = set(res["yellow_rows"])
        if yellow_rows:
            yellow = f"background-color: #{YELLOW_RGB[2:]}"
            styled = table.style.apply(lambda row: [yellow if row.name in yellow_rows else ""] * len(row), axis=1)
            st.dataframe(styled, hide_index=True, use_container_width=True)
        else:
            st.dataframe(table, hide_index=True, use_container_width=True)
    else:
        st.success(f"No errors: every SKU meets all the {res.get('region') or config.get('label', marketplace)} rules.")
