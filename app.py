"""Streamlit screen for the Masterfile Splitter. Only the interface is here; the rules and the
checking are in the backend (backend.py and split_masterfile.py).

Run locally:   streamlit run app.py
"""
import hashlib
import importlib

import streamlit as st

import backend
import split_masterfile

# Streamlit reruns app.py after a GitHub upload but can keep the old modules in memory; reload them
# (engine first, then the backend that uses it) so the app always runs the uploaded code.
importlib.reload(split_masterfile)
importlib.reload(backend)

st.set_page_config(page_title="Masterfile Splitter", page_icon="📑", layout="wide")
st.title("Masterfile Splitter")

marketplace = st.selectbox("Marketplace", backend.marketplace_names())
if not backend.is_built(marketplace):
    st.warning(f"**{marketplace}** isn't available yet.")
    st.stop()

region = ""
if backend.regions(marketplace):
    region = st.selectbox("Region", backend.regions(marketplace), index=None, placeholder="Select a region",
                          key=f"region-{marketplace}")
    if region is None:
        st.info("Select a region to start.")
        st.stop()

# The uploader's key includes the marketplace and region, so changing either clears the files and results.
files = st.file_uploader("Masterfiles (.xlsx)", type=["xlsx", "xlsm"], accept_multiple_files=True,
                         key=f"files-{marketplace}-{region}")
if not files:
    st.info("Upload one or more masterfiles. Your files are only read, never changed.")
    st.stop()

b1, b2, _ = st.columns([1, 1, 3])
clicked = None
if b1.button("Validate", type="primary", use_container_width=True):
    clicked = backend.VALIDATE
if b2.button("Split", type="primary", use_container_width=True):
    clicked = backend.SPLIT

# Results stay on screen (for example while downloading) until the files, marketplace or region change.
batch_key = hashlib.sha1("|".join([marketplace, region] + [f"{f.name}:{f.size}:{getattr(f, 'file_id', '')}"
                                                           for f in files]).encode("utf-8")).hexdigest()
run = st.session_state.get("run")
if clicked:
    bar = st.progress(0.0, text="Checking...")
    results, failures = [], []
    for i, f in enumerate(files):
        label = f"Checking {f.name} ({i + 1} of {len(files)})..." if len(files) > 1 else f"Checking {f.name}..."
        bar.progress(i / len(files), text=label)

        def show(fraction, i=i, label=label):
            bar.progress(min((i + fraction) / len(files), 1.0), text=label)

        res, failure = backend.check_file(marketplace, region, f.name, f.getvalue(), show)
        if res is not None:
            results.append(res)
        else:
            failures.append(failure)
    bar.empty()
    run = {"key": batch_key, "mode": clicked, "results": results, "failures": failures}
    st.session_state["run"] = run

if not run or run["key"] != batch_key:
    st.info("Choose **Validate** for the error report and summary, or **Split** for the Complete, Incomplete "
            "and Duplicate files as well.")
    st.stop()

mode, results = run["mode"], run["results"]
SPLIT = mode == backend.SPLIT
for failure in run["failures"]:
    st.error(failure)
if not results:
    st.stop()

zip_name, zip_bytes = backend.bundle(results, mode)
total = sum(r["total"] for r in results)
plural = "s" if len(results) > 1 else ""
st.download_button(f"Download {'all files' if SPLIT else 'reports'} ({len(results)} masterfile{plural}, "
                   f"{total:,} SKUs) as .zip", zip_bytes, file_name=zip_name, mime="application/zip",
                   type="primary", key=f"zip-{batch_key}-{mode}")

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
        st.warning(f"{res['file_level_errors']} mandatory column(s) were not found in this file; see the error "
                   "table" + (". The SKUs they apply to are Incomplete." if SPLIT else "."))
    for note in res["notes"]:
        st.info(note)
    if res.get("categories"):
        st.markdown("**Summary by category**")
        st.dataframe(res["categories"], hide_index=True, use_container_width=True)

    if SPLIT:
        if res.get("file_list"):
            st.markdown("**Split files** (all of them are in the .zip above)")
            st.dataframe(res["file_list"], hide_index=True, use_container_width=True)
        missing = backend.missing_table(res)
        if missing:
            st.markdown("**Most commonly missing attributes** (Incomplete SKUs)")
            st.dataframe(missing, hide_index=True, use_container_width=True,
                         column_config={"% of SKUs": st.column_config.ProgressColumn(
                             "% of SKUs", min_value=0, max_value=100, format="%.1f%%")})

    if res["errors"]:
        import pandas as pd   # installed with Streamlit

        columns, rows, yellow_rows = backend.error_table(res)
        st.markdown("**Errors to fix**")
        table = pd.DataFrame(rows, columns=columns)
        if yellow_rows:
            yellow = f"background-color: {backend.YELLOW_HEX}"
            styled = table.style.apply(lambda row: [yellow if row.name in yellow_rows else ""] * len(row), axis=1)
            st.dataframe(styled, hide_index=True, use_container_width=True)
        else:
            st.dataframe(table, hide_index=True, use_container_width=True)
    elif not res["duplicate"]:
        st.success("No errors found: every SKU is Complete." if SPLIT else "No errors found.")
