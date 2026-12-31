"""Backend for the Masterfile Splitter app: which marketplaces exist, how a file is checked, the
downloads and the error log. The rules themselves are in split_masterfile.py. app.py only draws the
screen and calls the functions here, so no rule text, code or technical error reaches the user.
"""
import io
import logging
import zipfile

import split_masterfile as engine

log = logging.getLogger("masterfile")
if not log.handlers:                         # technical details go to the app log (Manage app -> logs)
    _handler = logging.StreamHandler()
    _handler.setFormatter(logging.Formatter("%(asctime)s %(levelname)s %(name)s: %(message)s"))
    log.addHandler(_handler)
    log.setLevel(logging.INFO)
    log.propagate = False

VALIDATE, SPLIT = "validate", "split"

# Marketplaces in dropdown order. runner = the function that checks the file (None = not built yet);
# regions = the Region dropdown (eBay only).
MARKETPLACES = {
    "Mirakl": {"runner": engine.split_workbook},
    "Bol": {"runner": None},
    "cDiscount": {"runner": None},
    "Zalando": {"runner": None},
    "Allegro": {"runner": None},
    "OTTO": {"runner": None},
    "eBay": {"runner": engine.validate_ebay, "regions": list(engine.EBAY_RULES)},
    "TikTok": {"runner": engine.validate_tiktok},
    "Noon": {"runner": engine.validate_noon},
    "Walmart US": {"runner": engine.validate_walmart},
    "Walmart CA": {"runner": None},
    "Target": {"runner": engine.split_target},
    "Mercado Libre": {"runner": engine.validate_mercado_libre},
}

FAILED_TEXT = ("**{name}** could not be checked. Make sure you picked the right marketplace{region} and that "
               "the file is that marketplace's masterfile template (.xlsx), then try again.")

XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


def marketplace_names():
    return list(MARKETPLACES)


def is_built(marketplace):
    return MARKETPLACES[marketplace]["runner"] is not None


def regions(marketplace):
    return MARKETPLACES[marketplace].get("regions", [])


def check_file(marketplace, region, name, data, progress=None):
    """Check one uploaded file. Returns (result, None) or (None, short message for the user).
    progress(fraction) is called while the rows are checked in batches."""
    runner = MARKETPLACES[marketplace]["runner"]
    try:
        with engine.progress_reporting(progress):
            if region:
                return runner(io.BytesIO(data), name, region), None
            return runner(io.BytesIO(data), name), None
    except Exception:
        log.exception("Checking %r failed (marketplace %s%s)", name, marketplace, f", region {region}" if region else "")
        return None, FAILED_TEXT.format(name=name, region=f" and region" if region else "")


def output_files(result, mode):
    """[(file name, bytes)] of one result for the chosen mode."""
    names = engine.output_names(result)
    files = []
    if mode == SPLIT:
        for key in ("complete_xlsx", "incomplete_xlsx", "duplicate_xlsx", "file_list_csv"):
            if key in names:
                files.append((names[key], result[key]))
    files.append((engine.report_name(result), result["report_xlsx"]))
    files.append((names["summary_csv"], result["summary_csv"]))
    return files


def bundle(results, mode):
    """(zip file name, zip bytes) with every output file of every result."""
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
        seen = set()
        for res in results:
            for filename, data in output_files(res, mode):
                if filename in seen:                 # two uploads with the same name
                    stem, dot, ext = filename.rpartition(".")
                    n = 2
                    while f"{stem} ({n}).{ext}" in seen:
                        n += 1
                    filename = f"{stem} ({n}).{ext}"
                seen.add(filename)
                z.writestr(filename, data)
    return ("masterfile_split_outputs.zip" if mode == SPLIT else "masterfile_reports.zip"), buf.getvalue()


def error_table(result):
    """(rows as dicts, indexes of the yellow rows) for the on-screen error table."""
    text_cols = ("Row", "Current Value", "Expected Value")
    columns = result["report_columns"]
    rows = [{k: (str(e.get(k, "")) if k in text_cols else e.get(k, "")) for k in columns} for e in result["errors"]]
    return columns, rows, set(result["yellow_rows"])


def missing_table(result):
    """The 'most commonly missing attributes' rows for the screen."""
    total = result["total"]
    return [{"Attribute": m["attribute"], "Column": m["column"], "Code": m["code"], "SKUs missing": m["skus"],
             "% of SKUs": round(100.0 * m["skus"] / total, 1) if total else 0.0}
            for m in result["missing_counts"]]


YELLOW_HEX = "#" + engine.YELLOW_RGB[2:]
