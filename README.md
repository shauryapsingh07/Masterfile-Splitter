# Masterfile Splitter

Validates a marketplace masterfile (.xlsx) and splits it into **Complete**, **Incomplete** and **Duplicate** SKUs. It runs as a Streamlit web app or from the command line. The engine uses only the Python standard library.

| File | What it holds |
|---|---|
| `app.py` | The screen only: dropdowns, upload, Validate / Split buttons, progress bar, results, error table, one download button |
| `backend.py` | The marketplace list, how a file is checked, the download ZIP and the error log |
| `split_masterfile.py` | Every marketplace's rules and the splitting (also the command line) |
| `.streamlit/config.toml` | Hides technical error details and the developer menu on the page |

The screen shows no rules, code or technical errors. If a file can't be checked, the user sees a short message, and the details are written to the app log (Streamlit **Manage app** → logs).

**Large files:** the rows are checked in batches of 500 (`ROW_BATCH`), and the progress bar moves after each batch. The file is read once and stays whole in memory, so checks that need every row (duplicates, TikTok variations) run across all rows, row numbers are the file's own, and the result is the same as checking every row at once. Nothing is written to disk.

## Marketplaces

The app opens with a **Marketplace** dropdown. Each marketplace has its own rules.

| Marketplace | Status |
|---|---|
| Mirakl (e.g. Tesco UK, Macy's) | Built, see "How it decides (Mirakl)" |
| Target | Built, see "How it decides (Target)" |
| Walmart US | Built, see "Walmart US validator" |
| eBay (US, UK, DE, AU) | Built, see "eBay validator" |
| TikTok | Built, see "TikTok validator" |
| Noon | Built, see "Noon validator" |
| Mercado Libre | Built, see "Mercado Libre validator" |
| Bol, cDiscount, Zalando, Allegro, OTTO, Walmart CA | In the dropdown, logic not built yet |

## Validate or Split (every marketplace)

After the files are uploaded, click a button. Everything comes in one .zip download:

| Button | Files in the .zip |
|---|---|
| **Validate** | Error report (`<name> - Error Report.xlsx`) and summary (`<name> - Summary.csv`) |
| **Split** | `<name> - Complete.xlsx`, `<name> - Incomplete.xlsx`, `<name> - Duplicate.xlsx` (only when there are duplicates), plus the error report and summary |

The error report has a Summary sheet and an Errors sheet (Row, SKU, Column, Current Value, Error, plus Tab / Expected Value / Rule where that marketplace has them). The **Error** column says what to fix in one sentence, for example "Size (AB) is mandatory and is blank", "Color (E): the value is not in the dropdown list" or "SKU (C) is duplicated: the same value is in rows 12, 15" (`error_sentence` in `split_masterfile.py`). The SKU column comes from **SKU** (Mirakl; **Shop SKU** if there's no SKU column, as in Macy's), **Partner SKU** (Target), **SKU** (Walmart, eBay), **Seller SKU** (TikTok) and **Partner SKU Unique** (Noon).

## Duplicates (every marketplace)

- **Checked columns:** any column whose header is SKU, Shop SKU, Seller SKU, Partner SKU, Partner SKU Unique, UPC, EAN, GTIN, Barcode, Product ID, External Product ID or Identifier Code. Case, extra spaces, `(+)` and `*` in the header are ignored. Columns that repeat on purpose, such as Parent SKU and Variant Group, aren't checked.
- **Comparison:** values are compared exactly as they are in the file; blank cells are ignored.
- **Error report:** every copy gets a yellow line, for example "UPC (F) is duplicated: the same value is in rows 12, 15". Duplicates count as errors.
- **Split:** every row that shares a duplicated value goes to the Duplicate file and is left out of Complete and Incomplete. For Walmart, a duplicated SKU leaves both tabs. The Duplicate file is the original template with only those rows, like Complete.

The list is `ID_HEADERS` in `split_masterfile.py`.

The marketplace list is `MARKETPLACES` in `backend.py`. To build one, write its function in `split_masterfile.py` and set it as that marketplace's `runner`. Until then the app shows "isn't available yet" for it.

## Walmart US validator

The validator checks a Walmart masterfile, reports every error, and splits it into Complete and Incomplete (see "Complete / Incomplete (every marketplace)"). The uploaded file itself is never changed.

- **How it reads the file:** columns are found by header name (the header row is the one with "SKU" above the technical name "sku"), so their position doesn't matter. A "(+)" in a header is optional when matching.
- **Which rows:** only rows that contain a SKU are checked, starting below the descriptions row.
- **Blank cells:** a cell holding only spaces counts as blank.

**Trade Item Configurations** (checked only if the tab exists): SKU, Country of Origin (+), Width (in), Height (in), Depth (in) and Weight (lbs) must be filled.

**Product Content And Site Exp**

| Rule | What's checked |
|---|---|
| A. Always mandatory | SKU, Spec Product Type, Condition, Required Storage Condition (+), Additional Image URL (+) to URL 3 (+), Manufacturer Name, Manufacturer Part Number, Size, Total Count, Site Start Date, Site End Date, Third Party Product Fulfillment Type (+), and every column under *Required for the item to be visible on Walmart website*. A grey cell in that section means the attribute doesn't apply to the product type, so it isn't flagged. California Prop 65 Warning Text is mandatory when *Is Prop 65 Warning Required* = Yes. |
| B. Cell colour | Under *Conditionally Required for the item to be visible on Walmart website*: a white cell must be filled, a grey cell may be blank. Grey is worked out by evaluating the template's own conditional-formatting rule for each row, the same product-type lookup Excel does, plus any static grey fill. If the file has no such section, rule B is skipped with a note. |
| C. State restrictions | If the reason is Commercial or Illegal for Sale, States or ZIP Codes must be filled. If it's None, States and ZIP Codes must both be blank. |
| D. Label image | No Label: nothing is required. Ingredient List: Label Image URL is required. Any other value: Label Image URL, Safety Data Sheet (+) and Number of Unique Hazardous Components are all required. |
| E. Batteries | If Batteries Included is Yes, Battery Size must be filled. When *Product is or Contains this Battery Type* says lithium, at least one Lithium Ion or Lithium Metal battery field must also be filled. If Batteries Included is No, Battery Size and every lithium field must be blank. |

**Missing columns:** a listed column that isn't in the file is reported as "Column not found", and a missing section as "Section not found".

**Output:**
- **Summary:** SKUs checked, SKUs passed, SKUs with errors and total errors.
- **Error table:** Tab, Row, SKU, Column, Current Value, Error and Rule.
- **Download:** the same report as `<name> - Error Report.xlsx`.

The rule lists are in the "Walmart validator" section of `split_masterfile.py`.

## eBay validator

When **eBay** is chosen, a second **Region** dropdown appears: eBay US, eBay UK, eBay DE or eBay AU. Nothing runs until a region is picked. Changing the marketplace or the region clears the uploaded files and results. Only the selected region's rules are applied, and the file is never changed.

- **How it reads the file:** columns are found by header name. The header row is the first row (within the top 30) that has a "SKU" column, on the first sheet that has one.
- **Which rows:** only rows below the header that contain a SKU.
- **Blank cells:** a cell holding only spaces counts as blank.
- **Fixed values:** capital letters and spaces at the start or end are ignored, so " new " matches "New".

**Mandatory in every region (any value):** SKU, Title, Bullet 1–5, Product Description, Picture URL 1–5, MPN, Brand, Attribute Value 1, Length, Width, Height, Category, List Price.

**Mandatory with a fixed value:**

| Column | eBay US | eBay UK | eBay DE | eBay AU |
|---|---|---|---|---|
| Localized For | en_US | en_GB | de_DE | en_AU |
| Attribute Name 1 | Brand | Brand | Brand | Brand |
| Condition | New | New | New | New |
| Measurement System | ENGLISH | METRIC | METRIC | METRIC |
| Total Ship To Home Quantity | 0 | 0 | 0 | 0 |
| Channel ID | EBAY_US | EBAY_UK | EBAY_DE | EBAY_AU |
| Shipping Policy | FBM Shipping | UK Postage | Versandbedingungen | Shipping Copy |
| Payment Policy | iServe Payment Policy | eBay Managed Payments 2991cb2cb6eb000 | eBay Managed Payments 30d42901a0ac000 | eBay Managed Payments 3171f5fba184000 |
| Return Policy | Returns | Returns Policy Standard | Ruecknahmebedingungen | eBay returns |
| Warehouse Location ID | Default-EBAY_US | Default-EBAY_GB | Default-EBAY_DE | Default-EBAY_AU |

**Differences between regions:**

| Column | eBay US | eBay UK, DE, AU |
|---|---|---|
| UPC | Mandatory | Must be blank |
| EAN | Must be blank | Mandatory |
| Max Quantity Per Buyer | Mandatory, must be 10 | Must be blank |
| Attribute Name / Value 2–5 | Mandatory | Optional |

Every other column is optional.

**Errors reported:** "<column> is mandatory and is blank", "<column> must be "<expected value>"", "<column> must be blank", and "<column> is mandatory, but this column is not in the file". A column that must be blank may be absent.

**Output:** a summary (region, SKUs checked, SKUs passed, SKUs with errors, total errors), an error table (Row, SKU, Column, Current Value, Expected Value, Error), and the same report as `<name> - <region> - Error Report.xlsx`.

The rules are in `EBAY_COMMON` and `EBAY_REGIONS` in the "eBay validator" section of `split_masterfile.py`.

## TikTok validator

Every TikTok Shop template follows the same logic, so the rules are read from each uploaded file. The file is never changed.

- **How it reads the file:** it uses the **Template** tab. The headings row is the one holding Mandatory / Optional / Conditionally mandatory; column names are in the row above it. Data starts 3 rows below the headings, after the instructions row and TikTok's own example row (row 7 in the standard template).
- **Highlighting:** the hidden **HiddenStyle** tab lists, for each category, which columns are Mandatory (red border when blank) or Forbid (grey). The row's Category decides which line applies.
- **Which rows:** every data row that has any value is checked.
- **Blank cells:** a cell holding only spaces counts as blank.

**Errors**

| Rule | What's checked |
|---|---|
| Mandatory | Columns headed *Mandatory*, columns highlighted for the row's category, plus Seller SKU and Product Status |
| Grey (Forbid) | Must be blank |
| Starting bid | Must always be blank |
| Warehouses | At least one "Quantity in … Warehouse" filled, and every filled quantity must be 0 |
| CA prop 65: repro. chems | Yes → Reprotoxic chemicals filled; No → Reprotoxic chemicals blank |
| CA prop 65: carcinogens | Yes → Carcinogen filled; No → Carcinogen blank |
| Dangerous goods | Yes → Safety Data Sheet (SDS) filled |
| Variations | Same Product name on 2+ rows → Primary variation name, value and image 1 needed on those rows. Same Product name and primary name/value on 2+ rows → Secondary variation name and value needed |
| Duplicate variation | Same Product name, primary variation value and secondary variation value on 2+ rows |
| Dropdowns | A filled dropdown cell must use a value from its list (fixed lists and per-category lists, including ones that allow custom values) |
| Unknown category | "Category not found in template"; the other rules still apply |
| Missing columns | "Column not found" for a column the rules need |

**Yellow warnings** (listed in yellow, not counted as errors): Seller SKU over 100 characters, variation names over 20 characters, package weight/dimensions not greater than 0, Retail Price outside 0.01–7,600, image URLs not starting with http:// or https://.

**Output:** a summary (SKUs checked, SKUs passed, SKUs with errors, total errors, warnings), an error table (Row, SKU, Column, Current Value, Error, Rule) with warnings in yellow, and the same report as `<name> - Error Report.xlsx`.

The fixed rules are the `TT_*` settings in the "TikTok validator" section of `split_masterfile.py`.

## Noon validator

- **How it reads the file:** tab `template_data` (or the first tab with a "Partner SKU Unique" header). Headers are in row 8 and technical codes in row 9, and data starts at row 10. Columns are found by header name. Rows 1–7 are copied unchanged and not checked.
- **Which rows:** every row from row 10 with a value in any mandatory column.
- **Mandatory (these alone decide Complete / Incomplete):** Family, Product Type, Product Subtype, Partner SKU Unique, Brand, Product Title, Long Description, Feature Bullet 1–5, Item Condition, Image URL 1–5.
- **Dropdowns:** a filled dropdown cell must be **exactly** a value of its list; capital letters and spaces count. Product Type must be in the list for its Family and Product Subtype in the list for its Product Type, worked out the way the template's own dropdown formula does. Parent Child Variation, Item Condition and the VAT rates are checked against their lists. A wrong dropdown value is an error in the report, but on its own it doesn't make the SKU Incomplete.
- **Optional:** every other column.

The list is `NOON_MANDATORY` in the "Noon validator" section of `split_masterfile.py`.

## Mercado Libre validator

- **Categories:** every tab except Help and Legal that has a **SKU** header is a category (for example Floating Belts, Sports Bags, Goggles - Snorkels), and each one is checked with its own rules. A category tab added in a later file is read the same way. The hidden dropdown-list tab is not checked.
- **How it reads a tab:** the header row is the last row near the top with a **SKU** header (row 4). Columns are found by header name, so they can be in different places in each category. Product rows start where the template's dropdowns start (row 7 or 8, below the instruction rows).
- **Which rows:** a row is a product when **Title** or **SKU** is filled. Rows with typed data but no Title or SKU are left out and counted in a note.
- **Always mandatory:** Title, SKU, Description, Warranty type, Photos, at least one **Official Store** column (the columns under the "Official Store" section title), and at least one **price** filled in as a number.
- **Mandatory by colour:** every column the tab's own red rule paints when it is blank, read separately for each category.
- **Format checks:** the tab's other red rules: Title over 60 characters, number-only columns (Warranty time, sizes, package weight and dimensions, which must also be 0 or more) and the import declaration number (15 digits, starting with a year from 21 to this year). They are errors and make the SKU Incomplete.
- **Dropdowns:** in a dropdown that only accepts its list, the value must be exactly in the list. A wrong value is listed in the error report but doesn't make the SKU Incomplete. Dropdowns that also accept typed values, such as the colour, aren't checked against their list, and a note names them.
- **Blank and filled:** "Select" and "Type or choose a value" count as filled. Cells holding only spaces count as blank. A **Photos** cell that holds only the template's formula counts as blank.
- **Column not found:** only the SKUs of that category become Incomplete.
- **Duplicates:** SKU and Universal product code are checked across all category tabs together.
- **Outputs:** the error report has a Category column (Category, Row, SKU, Column, Current Value, Error), and the summary has a line per category. When you split, each file keeps every tab (Help, Legal and the dropdown lists too), each category tab holds only its own SKUs, and `<name> - File List.csv` lists every split file with its SKU count per category. The template's formulas are copied as they are, and Excel rebuilds its formula list when the file opens.

## Complete / Incomplete (every marketplace)

- **Complete:** the SKU has no errors. TikTok's yellow warnings don't count as errors. For Noon, only blank mandatory fields count.
- **Incomplete:** the SKU has at least one error. The **Missing Attributes** column lists only the mandatory fields that are blank. If a SKU has other errors but no blank fields (a wrong fixed value, a value outside a dropdown, a field that must be blank), the column says **No missing fields - see error report**.
- **Duplicate:** see "Duplicates".
- **Column not found:** if a listed column (or Walmart section) is missing from the whole file, every SKU is Incomplete and that column is listed as missing for each one.
- **Walmart:** both tabs (Product Content And Site Exp and Trade Item Configurations) are kept in every file, each holding only that file's SKUs. A SKU with an error in either tab is Incomplete in both tabs.
- **Rows without a SKU** (Walmart, eBay), or Noon rows with no mandatory value, aren't checked, so they're left out of every file and counted in a note.

eBay file names also include the region, for example `<name> - eBay UK - Complete.xlsx`. The template rows above the first SKU (headers, instructions, TikTok's example row) are kept unchanged, and SKU rows are renumbered from the first data row.

## How it decides (Target)

This works for any Target item-type file, whatever the item type or data. The rules are applied to each uploaded file's own headers.

The tool expects labels in row 1, codes in row 2 and SKUs from row 3. It reads the sheet **Bulk Product Data**, or the first sheet if no sheet has that name. A column is mandatory if any of these apply:

1. **Red header:** its row-1 header cell is filled red.
2. **Always mandatory:** it's Additional Image 1–5 or Bullet Feature 1–5, even though those headers are gray.
3. **Conditional:** it's **Prop 65 Warning** on a row where **Prop 65** is "Yes".

A SKU is Complete when every mandatory cell has a value. These rules are in `TARGET_RULES` at the top of `split_masterfile.py`, so they can be changed without touching the rest of the code. If a listed column isn't in an uploaded file, the app shows a note instead of failing.

## How it decides (Mirakl)

- **Mandatory means red.** The templates paint a cell red when that attribute is mandatory for the SKU's category. They do this with a conditional-formatting rule that looks up the category in the `Columns` sheet. The tool reads that rule from the workbook, so it marks exactly the cells Excel shows in red, row by row.
- **Complete** means every red cell in the row has something in it. **Incomplete** means at least one red cell is blank.
- **Cell values are never judged or changed.** Any non-blank entry (including "NA") counts as filled. Yellow (recommended) and gray (NA) cells are ignored.
- **Category problems.** If a row's category is blank, or isn't listed in the `Columns` sheet, the row goes to Incomplete with Category Code listed as missing.

## Output (per masterfile)

| File | Contents |
|---|---|
| `<name> - Complete.xlsx` | Complete SKUs in the original template, ready to upload |
| `<name> - Incomplete.xlsx` | Incomplete SKUs in the original template, with a **Missing Attributes** column added after the last column |
| `<name> - Duplicate.xlsx` | SKUs with a duplicated SKU / UPC / EAN / GTIN value, in the original template (only when there are duplicates) |
| `<name> - File List.csv` | Mercado Libre only: every split file with its SKU count per category |
| `<name> - Error Report.xlsx` | Summary and every error, duplicates in yellow |
| `<name> - Summary.csv` | Total, Complete, Incomplete and Duplicate counts, error counts, plus every missing attribute ranked by how many SKUs miss it |

**What stays unchanged:** every sheet, style, dropdown, colour rule, named range and macro is copied as-is. Only the SKU rows on the `Data` sheet are selected and renumbered from row 3. The `Error Details` sheet is copied unchanged, so its line numbers still refer to the original file. Completely blank rows are skipped and counted in the summary.

## Deploy on Streamlit Community Cloud (via GitHub)

1. **Create the repo.** On GitHub, create a new repository, for example `masterfile-splitter`. Make it private if your plan allows.
2. **Upload the files.** Click **Add file → Upload files** and drag in the contents of this folder: `app.py`, `backend.py`, `split_masterfile.py`, `requirements.txt`, `README.md`, `.gitignore` and the `.streamlit` folder (with `config.toml` inside). Commit to `main`. Don't upload any catalog `.xlsx` files.
3. **Create the app.** Go to <https://share.streamlit.io>, sign in with GitHub, and click **Create app → Deploy a public app from GitHub**.
4. **Point it at the repo.** Choose your repository, branch `main`, and main file path `app.py`. Under **Advanced settings**, pick Python 3.11 or 3.12.
5. **Deploy.** Click **Deploy**. The first build takes a minute or two. You'll get a URL like `https://<your-app>.streamlit.app`.
6. **Restrict who can open it.** In the app's **Settings → Sharing**, limit viewers to specific emails, because people will upload catalog data.

Any later commit to `main` redeploys the app automatically.

## Run locally

```bash
pip install -r requirements.txt
streamlit run app.py
```

## Command line

```bash
python split_masterfile.py "Tesco UK All Catalog.xlsx"
python split_masterfile.py "Tesco UK All Catalog.xlsx" "Macy's All Catalog.xlsx" -o split
python split_masterfile.py --marketplace target "Item Type Template Dietary Supplements.xlsx"
python split_masterfile.py -l files.txt
python split_masterfile.py --marketplace walmart "Walmart-Full-Swanson-22 SKUs-Updated.xlsx" -o reports
python split_masterfile.py --marketplace ebay --region uk "eBay UK masterfile.xlsx" -o reports
python split_masterfile.py --marketplace tiktok "TTS-Full-Prompt Template.xlsx" -o reports
python split_masterfile.py --marketplace noon --mode validate "Noon-Full-Animigo-Uploaded.xlsx" -o reports
python split_masterfile.py --marketplace mercadolibre "ML-Full-Finis-90 SKUs.xlsx" -o split
```

| Option | Description |
|---|---|
| `files` | One or more masterfile paths |
| `-m`, `--marketplace` | `mirakl` (default), `target`, `walmart`, `ebay`, `tiktok`, `noon` or `mercadolibre` |
| `--mode` | `split` (default): every file; `validate`: only the error report and summary |
| `-r`, `--region` | eBay region: `us`, `uk`, `de` or `au` (required with `ebay`) |
| `-l`, `--list-file` | Text file with one masterfile path per line (`#` lines ignored) |
| `-o`, `--out-dir` | Output folder (default `split_output`) |
| `--top` | How many errors to print (default 10) |
