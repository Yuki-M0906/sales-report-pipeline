# Adaptation Guide (using it in another organisation)

[日本語](adaptation-guide.md) | **English** / [Back to the README](../README.en.md)

How to fit this tool to your own wholesalers, master data and business rules.
It assumes **one person who can write a little Python** (someone who has read an Excel file with pandas).

| What you want to do | Read | Needed? |
| --- | --- | --- |
| See how much work it is and plan the introduction | [1. Overview](#1-overview-what-to-prepare-what-to-change) → [2. Steps to introduce it](#2-steps-to-introduce-it) | Always |
| Make a wholesaler's report readable | [3. Writing a converter](#3-writing-a-converter) | Always |
| Prepare the lists of products, customers, prices and so on | [4. Preparing the master files](#4-preparing-the-master-files) | Always |
| Change conventions such as the first month of the fiscal year | [5. Changing the business rules](#5-changing-the-business-rules) | If needed |
| Add or remove output columns | [6. Changing the columns](#6-changing-the-columns) | If needed |
| Analyse together with past months | [7. Keeping history across months](#7-keeping-history-across-months) | Always (choose a method) |
| Check that a change broke nothing | [8. Keeping your own tests](#8-keeping-your-own-tests) | Recommended |
| Share your own version outside | [9. Keeping confidential data out](#9-keeping-confidential-data-out) | If you publish |
| Judge whether it fits at all | [10. Where it fits and where it does not](#10-where-it-fits-and-where-it-does-not) | First |

The on-screen procedure and loading into Power BI are in the [user guide](user-guide.en.md).

The column names, sheet names and headers that the code expects are Japanese. They are shown here as they must be typed,
with the English meaning beside them. Renaming them is possible ([section 6](#6-changing-the-columns)) but not required.

---

## 1. Overview: what to prepare, what to change

| | What | Where | Effort |
| --- | --- | --- | --- |
| **Must prepare** | A converter per wholesaler | `suppliers/process_*.py` | 10–50 lines each |
| **Must prepare** | Five master files | Anywhere (Excel) | Arrange your existing lists under the fixed headers |
| **Must set** | Locations of folders and masters | The 「設定」 (Settings) tab | Minutes |
| Change if needed | Business rules (first month of the fiscal year, etc.) | Top of `pipeline_app/steps.py` | Edit constants |
| Change if needed | The output columns | `pipeline_app/state.py` and `steps.py` | See [section 6](#6-changing-the-columns) |
| No need to change | GUI, execution control, stage detection, saving | `gui.py` `runner.py` `state.py` | — |

**Replace the sample wholesalers and data with your own.**
Delete `suppliers/process_sample_*.py` (or keep them and untick them on the Settings tab) and only your wholesalers are processed.

## 2. Steps to introduce it

1. **See it work with the sample.** Run it once with `run_sample.bat` and compare the inputs (`sample/input/`), the masters (`sample/masters/`) and the output.
2. **Pick one wholesaler and write its converter** ([section 3](#3-writing-a-converter)). Start with the plainest form.
3. **Prepare the masters** ([section 4](#4-preparing-the-master-files)). Copying the sample masters and replacing their contents is the quickest start.
4. **Start with `run_gui.bat` and fill in the Settings tab.** Create a new empty folder as the work folder.
5. **Run only STEP 0 and look at `sales_work.xlsx`.** Check that the wholesaler's data is in the ten standard columns correctly.
6. **Run STEP 1–7 and clear the "needs review" items one by one.** Whatever the masters lack shows up there.
7. **Compare with an answer made by hand.** Check one month against your existing method: total quantity, total amount, row count, and a few rows in detail.
8. **Add wholesalers one at a time**, repeating 5–7 each time.

Do not load every wholesaler at once. One at a time, the cause of a mismatch is obvious.

## 3. Writing a converter

### 3.1 The contract

Copy `suppliers/_template.py` to `process_<alphanumeric name>.py` and write two things.

```python
from pipeline_app import plugin

SUPPLIER_NAME = "サンプル卸A"          # (1) the wholesaler's name


def load_file(path):                    # (2) read one file and return a table in the standard form
    df = plugin.read_sheet(path, sheet="売上明細", header_row=1)
    return plugin.select(df, {
        "得意先名称": "得意先名",       # standard column name: header in this file
        "商品名称": "商品名",
        "販売本数": "数量",
        "容量": "規格",
        "入数": "ケース入数",
        "住所": "届け先住所",
        "業態": "業種",
    })
```

**(1) `SUPPLIER_NAME`** is used in three places, which must agree:

- the name of the input folder (`<input root>/<SUPPLIER_NAME>/input/`)
- the 「卸名」 (wholesaler) column of the output
- 「卸名」 in the 「卸マスタ」 sheet of the ID master (the key for the wholesaler ID)

**(2) `load_file(path)`** returns a pandas DataFrame with one row per customer × product.

| Column | Required | Meaning |
| --- | --- | --- |
| 得意先名称 | yes | Customer (store) name |
| 商品名称 | yes | Product name, as the wholesaler writes it |
| 販売本数 | yes | Quantity sold (units) |
| 容量 | | Capacity; text such as "720ml" or "1.8L" is fine |
| 入数 | | Units per case |
| 住所 | | Customer address |
| 業態 | | Business type (restaurant, retailer …) |
| 計上月 | | Month (YYYYMM), only if you want to take it from inside the file. Otherwise the first six digits of the file name are used |

Returning a column with any other name is an error for that file (so that a mistyped column name is noticed).

### 3.2 What a converter does, and what it need not do

**It does**

- pick the needed columns and give them the standard names
- **remove rows that are not detail** (totals, subtotals, notes, blank rows)
- turn a cross-tab into one row per sale
- **raise an exception** when the file is not what it expects

**It need not** (the common steps do these for every wholesaler)

- trim spaces or unify full-width and half-width characters
- turn "1,200" into 1200 or "1.8L" into 1800 (only the columns you **calculate with** inside the converter are converted there, with `plugin.to_number`; see [3.3](#33-helpers-for-converters))
- replace product or customer names with standard names
- add the source file name, the wholesaler name or the month

A converter fixes the *shape*; fixing the *values* is left to the common steps.
If each converter cleaned values in its own way, the wholesalers would end up cleaned differently.

### 3.3 Helpers for converters

`pipeline_app/plugin.py` collects what converters often need. Using them is optional; plain pandas is fine too.

| Helper | What it does | Returns |
| --- | --- | --- |
| `plugin.read_sheet(path, sheet=0, header_row=1)` | Reads a sheet as a table. `sheet` is a sheet name or a zero-based index. `header_row` is the Excel row number of the headers; `None` reads every row without headers | A DataFrame. Value types are kept (empty cells are NaN). Line breaks and repeated spaces inside a header become a single space |
| `plugin.select(df, {standard name: original header})` | Picks the needed columns and renames them. If a header is missing, it stops and shows the missing headers and the actual ones | A DataFrame |
| `plugin.drop_rows_containing(df, column, [word, ...])` | Removes the rows whose value in that column contains any of the words (totals, subtotals) | A DataFrame |
| `plugin.cell(path, sheet, "B2")` | Reads one cell (a month written outside the table, for example) | The cell value |
| `plugin.to_number(value, blank=0)` | Turns a value into a number ("1,200" and full-width digits are read). An empty cell gives `blank`. Text that is not a number raises an error instead of silently becoming 0 | A number |

### 3.4 Common shapes

The three bundled converters serve as examples.

| Shape of the form | Example | Key point |
| --- | --- | --- |
| A plain detail table with headers on row 1 | `process_sample_a.py` | Just `read_sheet` and `select` |
| Title rows above, a total row below | `process_sample_b.py` | `header_row=4` gives the header row; `drop_rows_containing` removes the total |
| A store × product cross-tab | `process_sample_c.py` | Read everything with `header_row=None` and create one row per filled cell |

Other shapes:

| Shape | Approach |
| --- | --- |
| The customer name appears only on the first row of each group | Fill down: `df["得意先名称"] = df["得意先名称"].ffill()`. Do it **after removing subtotal and total rows** (otherwise those rows receive a customer name and look like detail) |
| The month is written inside the sheet, not in the file name | Read it with `plugin.cell()`, turn it into YYYYMM and return it in the 「計上月」 column |
| Product name and volume are in separate columns, while the master's product name is "name + volume" | Join them in the converter (for example `df["品名"] + " " + df["規格"]`) |
| A header cell contains a line break | `read_sheet` turns the line break into one space, so write the header with a space, as in `"バラ (本)"` |
| One workbook has a sheet per customer or per month | Read all sheets with `pd.read_excel(path, sheet_name=None)` and `pd.concat` them |
| The address is split into prefecture, city and street columns | Join them as text into 「住所」 |
| Quantity is split into cases and loose units | Convert to units (cases × units per case + loose units). Turn the values into numbers with `plugin.to_number` before calculating |
| Returns are entered as negative numbers | Pass them through (they cancel in totals). If they must be excluded, exclude them explicitly here |
| The file arrives as csv / xls | Convert it with the pre-processing button first; a converter only ever deals with xlsx |

### 3.5 A messy report, worked through

This example combines several of the approaches above. The report looks like this:

| Row | A | B | C | D | E | F | G |
| --- | --- | --- | --- | --- | --- | --- | --- |
| 1 | 販売実績報告書 (title) | | | | | | |
| 2 | 対象月 (month) | 2026/10 | | | | | |
| 4 | 納品先 (customer) | 住所 (address) | 品名 (product) | 規格 (volume) | 入数 (units per case) | ケース (cases) | バラ, line break, (本) (loose units) |
| 5 | A食堂 | 東京都千代田区… | りんごジュース | 1L | 12 | 2 | 3 |
| 6 | | | みかんジュース | 500ml | 24 | | 5 |
| 7 | | | 小計 (subtotal) | | | 2 | 8 |
| 8 | B商店 | 横浜市中区… | りんごジュース | 1L | 12 | 1 | |
| … | | | | | | | |
| 11 | 合計 (total) | | | | | 3 | 8 |
| 12 | ※ a note | | | | | | |

```python
import pandas as pd

from pipeline_app import plugin

SUPPLIER_NAME = "サンプル卸D"


def load_file(path):
    # The month is outside the table (B2). Turn "2026/10" into YYYYMM
    month = pd.to_datetime(str(plugin.cell(path, "実績", "B2"))).strftime("%Y%m")

    df = plugin.read_sheet(path, sheet="実績", header_row=4)
    df = plugin.select(df, {
        "得意先名称": "納品先",
        "住所": "住所",
        "商品名称": "品名",
        "容量": "規格",
        "入数": "入数",
        "ケース": "ケース",          # used only for the calculation (dropped at the end)
        "バラ": "バラ (本)",         # the line break inside the header has become one space
    })

    # Remove the rows that are not detail, before filling the customer name down
    df = plugin.drop_rows_containing(df, "商品名称", ["小計"])
    df = plugin.drop_rows_containing(df, "得意先名称", ["合計", "※"])
    df = df[df["商品名称"].notna()].reset_index(drop=True)      # blank rows

    # Customer name and address appear only on the first row of each group
    df["得意先名称"] = df["得意先名称"].ffill()
    df["住所"] = df["住所"].ffill()

    # cases × units per case + loose units (an empty cell is 0; text that is not a number raises an error)
    df["販売本数"] = [plugin.to_number(cases) * plugin.to_number(per_case) + plugin.to_number(loose)
                      for cases, per_case, loose in zip(df["ケース"], df["入数"], df["バラ"])]
    df["計上月"] = month
    return df.drop(columns=["ケース", "バラ"])
```

Check it as described in [3.7](#37-trying-a-converter-on-its-own). Here the returned quantities add up to 44, which matches the total row: 3 cases × 12 units + 8 loose units.

### 3.6 Never skip silently

Wholesalers change their forms without notice. The worst outcome is **a converter that raises no error and returns an empty or incomplete table.**

- `plugin.select()` stops and names the missing header. Avoid code such as `df.get("数量")` that silently yields nothing.
- When reading by position (a cross-tab), **check a landmark first** (`process_sample_c.py` checks that row 1 starts with the three expected headers).
- Do not swallow exceptions with `try: ... except: pass`.

A file that raises an exception is not merged, stays in the input folder, and is reported on screen as "needs review" with the reason. That is the correct behaviour.

### 3.7 Trying a converter on its own

A converter can be tried without the GUI. In the repository folder:

```
python -c "import sys; sys.path.insert(0, '.'); from suppliers import process_sample_a as p; print(p.load_file(r'sample\input\サンプル卸A\input\202610_サンプル卸A.xlsx'))"
```

Compare the returned table with the original file: row count, first row, last row, and the sum of the quantities.
**Comparing the quantity sum with the total row of the original file** is the easiest reliable check.

## 4. Preparing the master files

There are five Excel files. **Use the sheet names and headers exactly as below** (header order does not matter, and extra columns are allowed).
It helps to have the samples in `sample/masters/` open while reading.

### 4.1 Product master (`product_master.xlsx`)

| Sheet | Headers | Contents |
| --- | --- | --- |
| 変換表 (conversion table) | 元の表記 (original spelling), 標準商品名 (standard product name) | Wholesaler's spelling → standard product name |
| 標準商品 (standard products) | 商品名称 (product name) | The list of valid product names |

- A spelling that differs from the standard name **only in full-width/half-width characters or spaces** need not be listed; it is aligned automatically.
- A name not in 「標準商品」 becomes "needs review" at STEP 1 and is written to `unmatched_products.xlsx`. Adding those to the conversion table each month is how the master grows.

### 4.2 Customer master (`customer_master.xlsx`)

| Sheet | Headers |
| --- | --- |
| 顧客 (customers) | 得意先名称 (customer name), 企業名 (company), 担当部署 (department), 担当者 (person in charge) |

- A customer not listed gets 「(空白)」 as company and blank department and person (not an error; a list is written to `unmatched_customers.xlsx`).
- If the same customer appears on several rows with different contents, the upper row is used and the step shows "needs review".
- **Customers have no conversion table like the one for products.** Only full-width/half-width and spacing differences are treated as the same; two spellings such as an abbreviated and a full company form are treated as different customers. There are two ways to deal with it:
  - If a wholesaler always writes it its own way, replace it in that wholesaler's converter (`df["得意先名称"].replace({...})`).
  - If the difference is common to every wholesaler (how a legal form is written, for example), add the replacement to `normalize_key()` in `steps.py` ([section 5](#5-changing-the-business-rules)).

### 4.3 Price master (`price_master.xlsx`)

| Sheet | Headers |
| --- | --- |
| 価格 (prices) | 商品名称 (product name), 上代 (list price), 仕切 (wholesale price) |

- Write product names in their **standard** form.
- Prices must be numbers. "1,200" and full-width digits are read as numbers; text such as "ask us" is not, and becomes "needs review".

### 4.4 Prefecture table (`prefecture_table.xlsx`)

| Sheet | Headers | Contents |
| --- | --- | --- |
| 市区町村 (municipalities) | 都道府県 (prefecture), 市区町村 (municipality) | Used to find the prefecture from a municipality name when the address omits the prefecture |
| 都内区分 (Tokyo divisions) | 都内区分 | Names of wards and cities to extract from Tokyo addresses |

- If the address contains a prefecture name, that is used as it is. The table is consulted only for addresses that omit it.
- **The bundled table lists only major cities as an example.** For real use, build it from a nationwide list of municipalities (published by public bodies).
- Where the same municipality name exists in more than one prefecture, register it in a distinguishable form, for example with the county name in front. Longer names are matched first, so such an entry takes precedence over the bare name.
- This part is specific to Japanese addresses. For another country, replace `PREFECTURES`, `find_prefecture()` and `KEY_REGION` in `steps.py` with your own regions.

### 4.5 ID master (`id_master.xlsx`)

| Sheet | Required headers | Looked up by this sales column |
| --- | --- | --- |
| 商品マスタ (products) | 商品名称, 商品ID | 商品名称 (product name) |
| 都道府県マスタ (prefectures) | 都道府県, 都道府県ID | 都道府県 (prefecture) |
| エリアマスタ (areas) | エリア, エリアID | 都内区分 (Tokyo ward/city) |
| 卸マスタ (wholesalers) | 卸名, 卸ID | 卸名 (wholesaler) |
| 部署マスタ (departments) | 担当部署, 担当部署ID | 担当部署 (department) |
| 担当者マスタ (people) | 担当者, 担当者ID | 担当者 (person in charge) |
| カレンダーマスタ (calendar) | (free) | Not looked up; copied to the output for the BI tool |

- The seven sheets are copied to the finished file as they are. Add any attributes you want in the BI tool (product category, region of a prefecture, quarter …) as extra columns here.
- IDs may be text or numbers; they are output in the type they have in the master.

### 4.6 Consistency between the masters

The masters are linked to each other by name. Where they disagree, something ends up blank (and "needs review" tells you).

```
product name in 「標準商品」  =  product name in the price master  =  product name in 「商品マスタ」 of the ID master
department in the customer master  =  department in 「部署マスタ」
person in the customer master      =  person in 「担当者マスタ」
SUPPLIER_NAME of the converter     =  wholesaler in 「卸マスタ」
「都内区分」 in the prefecture table  =  area in 「エリアマスタ」
```

To add one product, add it in three places: 「標準商品」, the price master and 「商品マスタ」 of the ID master.

## 5. Changing the business rules

The business rules are constants at the top of `pipeline_app/steps.py`.

```python
FISCAL_YEAR_START_MONTH = 1          # first month of the fiscal year: 1 = calendar year, 4 = April start
DISCONTINUED_MARK = "終売"           # a product whose name contains this is classed as discontinued
PRODUCT_CLASS_NORMAL, PRODUCT_CLASS_DISCONTINUED = "通常商品", "終売商品"
BLANK_COMPANY = "(空白)"             # written where the company is unknown
KEY_REGION = "東京都"                # the one prefecture that gets a finer division
```

| To change | Change this |
| --- | --- |
| Fiscal year starting in April | `FISCAL_YEAR_START_MONTH = 4` |
| A different region to see in fine detail | `KEY_REGION`, plus the contents of the 「都内区分」 sheet and of 「エリアマスタ」 |
| Sales amount based on list price instead of wholesale price | The 「売上金額」 expression in `final_adjustment()` |
| More units of capacity (g, kg …) | `parse_capacity()` |
| More or fewer conditions for "needs review" | `_run_step()` in `runner.py`, where each step's result is turned into a message |
| What counts as "the same" when matching (letter case, company suffixes …) | `normalize_key()`; a change there applies to every lookup |
| The labels written into the data (「通常商品」, 「(空白)」 …) | The constants above |

After changing a constant, update the expected values of the tests ([section 8](#8-keeping-your-own-tests)).

## 6. Changing the columns

The places to touch when adding, removing or renaming an output column are fixed.

**Example: pass a barcode column from the wholesalers' files through to the output**

1. `pipeline_app/state.py`
   - add the column to `MERGED_COLUMNS` (output of STEP 0)
   - add it to `FINAL_COLUMNS` at the position you want (output from STEP 4 on)
   - `GEO_LAYOUT` and `OUTPUT_COLUMNS` are built from `FINAL_COLUMNS` by slicing **"the first 16 columns, up to the address"**; if you add a column before the address, change that number (`[:16]`) too
2. `pipeline_app/plugin.py`: add the column to `OPTIONAL_COLUMNS` (converters may then return it), and mention it in the template
3. Return the column from the converters
4. Update the description of STEP 4 in `runner.py` ("17 columns")
5. Update the expected values of the tests

**Example: add another attribute from a master (a rank for each customer)**

1. Add the column to the customer master
2. Add it to `ACCOUNT_COLUMNS` in `state.py`, and to `FINAL_COLUMNS` at the position you want (if that is before the address, change `[:16]` as above)

STEP 2 looks up whatever `ACCOUNT_COLUMNS` lists, so the processing itself needs no change.

**Example: add another ID**

Add a line to `LOOKUPS` and the sheet name to `MASTER_SHEETS` in `steps.py`, and the ID column name to `ID_COLUMNS` in `state.py`.

**Renaming columns to another language** works the same way: the names appear in `state.py` (column lists), `plugin.py` (converter columns), `steps.py` (sheet names, master headers, `LOOKUPS`) and in the masters themselves.

After a change, **a work file created before the change is judged "unexpected column layout".** Start again from STEP 0.
This is not a defect; it is the mechanism that keeps new processing away from files in the old shape.

## 7. Keeping history across months

The tool processes "the files that are in the input folders now". It does not combine them with past months.
To analyse several months together, choose one of two methods when you introduce the tool.

| | Method A: collect each month's finished file | Method B: reprocess every month, every time |
| --- | --- | --- |
| How | Copy each month's `sales_for_bi.xlsx` to the BI folder under a name that shows the month, and let the BI tool combine the folder | Move the files in `processed` back to `input` and run every month from STEP 0. There is always one finished file |
| When a master is corrected | Past months are not affected (they keep the masters of their time) | Past months are corrected too |
| Processing time | Only that month, each month | Grows with the period (minutes for tens of thousands of rows) |
| Watch out for | Two files for the same month | The row count keeps growing; beyond a few hundred thousand rows, switch to method A |
| Fits when | Masters change little; you want to keep each month's settled figures | Product names or owners are reassigned often; you always want the latest masters |

For method A, loading into Power BI and the relationships are described in [section 9 of the user guide](user-guide.en.md#9-loading-into-power-bi).

With method B, STEP 0 does not report "a file of the same name is in the processed folder", because the files are **moved** from `processed` to `input`. If you copy them instead, it does.

The finished file contains:

| Table name | Contents |
| --- | --- |
| `Data_売上データ` | Sales detail (the fact table). The columns and how values are stored are in [section 8 of the user guide](user-guide.en.md#8-the-output-file) |
| `Data_商品マスタ` and six others | Masters (dimension tables): the sheets of the ID master as they are |

## 8. Keeping your own tests

`tests/test_pipeline.py` tests the bundled sample. Once you have adapted the tool, test against **your own expected values.**

The recommended way is the one `tools/make_sample_data.py` uses.

1. Generate **small fictional data** in the shapes of your wholesalers (by script, not by cutting out real data)
2. In the same script, build the expected values **without calling the processing code**
3. Compare the output with the expected values cell by cell

Fictional data is not only for confidentiality.
With fictional data you can **plant exactly the conditions you want to check**: a store name in full-width characters, a quantity entered as text, an address without a prefecture, a total row.

When a wholesaler changes its form, when the masters are restructured, when pandas is upgraded —
with tests, you can confirm in under a minute that the output has not changed.

## 9. Keeping confidential data out

Points to watch when sharing this tool outside your organisation (publishing it, handing it to another company, pasting it into a question site).
Sales reports are a concentration of the most sensitive information there is: trading partners, prices and quantities.

**Do not put these in the repository**

- real input files, masters, output files or logs (logs contain file names, product names and customer names)
- your own settings file (`pipeline_config.json`; folder paths can contain a user name or an organisation name)
- converters that carry the names of real wholesalers (`SUPPLIER_NAME`, header names, example file names)

The bundled `.gitignore` excludes `pipeline_config.json`, `work/`, `data/` and `logs/` at the root.
**Keeping real data and real masters outside the repository folder** is the surest way.

**Easily overlooked**

| Place | What remains |
| --- | --- |
| Properties of Excel, Word and PDF files | Names of the author and of the last editor, company name |
| Screenshots | A user name in the title bar or in a path; customer and product names in the log |
| Text inside programs | Absolute paths (with user or organisation names); partner or staff names in comments |
| Test data | "Just a small extract" of real data is still real data |
| Shortcuts (.lnk) | Paths of the PC they were created on |
| Version-control history | A file that was once committed stays in the history after it is deleted |
| Commit metadata | The author name and e-mail address recorded in every commit |

**Check mechanically before publishing**

Looking for "what should not be there" by eye has limits. Build a list like the following and search every file in the folder to be published (including the contents of Excel files and of binaries other than images).

- your company name, group company names, user names, employee numbers, the domain of your e-mail addresses
- the names of all your wholesalers
- every customer, product and staff name in the masters (generate the list from the masters and match automatically)
- names of internal systems, folders and projects

Publish only after confirming that nothing matches the real data.
Images cannot be searched this way; look at every screenshot yourself.
The sample in this repository uses symbolic names for wholesalers, stores and staff so that they cannot coincide with real ones.

## 10. Where it fits and where it does not

**It fits when**

- there are a handful to a few dozen report sources, each with a different form
- processing happens in batches on a fixed cycle, such as monthly
- one run is up to tens of thousands of rows
- users want to open the result in Excel and check it
- business staff maintain the master data in Excel

**It does not fit (consider a different design) when**

- there are millions of rows, or processing is needed daily or hourly → a database and scheduled jobs
- several people operate it at the same time → a server-side system
- the report sources support automated exchange (EDI or an API) → use that instead

**What it cannot do as it is (and what a change would involve)**

| Cannot | If you change it |
| --- | --- |
| Match products by code (JAN/EAN and the like) | Add the column ([section 6](#6-changing-the-columns)) and switch the key of STEP 1 from the product name to the code |
| Fuzzy matching, suggested candidates | The intended practice is for a person to grow the conversion table from the unmatched list (`unmatched_products.xlsx`) |
| Absorb other spellings of a customer | The two approaches in [4.2](#42-customer-master-customer_masterxlsx) |
| Use the amount reported by the wholesaler | Add the column ([section 6](#6-changing-the-columns)) and adjust the formula of the sales amount ([section 5](#5-changing-the-business-rules)) |
| Daily detail | Replacing the month with a date column reaches the columns, the fiscal-year calculation and the calendar |
| Other units of count (weight, amount only) | Rename the columns and change `parse_capacity()` ([section 5](#5-changing-the-business-rules), [section 6](#6-changing-the-columns)) |
| Detect files that overlap only partly | Only files with identical content and files named like an already processed one are reported |

Even so, the ideas in the [design document](design.en.md) —
**absorb differences at the entrance, keep knowledge in master data, always show a person what is doubtful, refuse to run in a wrong order, save by writing and then replacing**
— hold whatever tools you use.
