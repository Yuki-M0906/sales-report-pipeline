# User Guide

[日本語](user-guide.md) | **English** / [Back to the README](../README.en.md)

This guide follows the monthly work on screen. No knowledge of Python is needed.

The GUI and its messages are in Japanese. [Section 3](#3-the-screen-and-its-labels) lists the on-screen labels with their English meaning,
and the screenshots are the same ones used in the Japanese guide.

| Where you are | Read |
| --- | --- |
| Using it for the first time | [1. Setup](#1-setup-once) → [2. Run the sample](#2-run-the-sample) |
| Doing the monthly work | [4. The monthly procedure](#4-the-monthly-procedure) |
| A step shows "needs review" | [5. When a step "needs review"](#5-when-a-step-needs-review) |
| You see "error" or "cannot run" | [6. When you see "error" or "cannot run"](#6-when-you-see-error-or-cannot-run) |
| You corrected a master or a file and want to run again | [7. Rules for running again](#7-rules-for-running-again) |
| You want the meaning of the columns, or to load the result into Power BI | [8. The output file](#8-the-output-file) → [9. Loading into Power BI](#9-loading-into-power-bi) |
| It does not start | [11. Troubleshooting](#11-troubleshooting) |

Other sections: [3. The screen and its labels](#3-the-screen-and-its-labels) / [10. Files created in the work folder](#10-files-created-in-the-work-folder)

How to fit the tool to your own organisation (converters and master data) is in the [adaptation guide](adaptation-guide.en.md).

---

## 1. Setup (once)

1. **Install Python** 3.10 or later. Get it from [python.org](https://www.python.org/downloads/) and tick "Add python.exe to PATH" on the first screen of the installer.
2. **Get this tool.** On the GitHub page choose "Code" → "Download ZIP", then extract it anywhere.
3. **Install the libraries.** Double-click `setup.bat`. It is done when the console shows `Setup finished.`

If Windows shows a warning when you open a batch file, check its contents (it opens in Notepad) and then choose to run it.

There are two launchers.

| File | Settings used | When to use |
| --- | --- | --- |
| `run_sample.bat` | The bundled sample (`sample/pipeline_config.json`) | To see how it works, or to practise |
| `run_gui.bat` | Your own settings (`pipeline_config.json`) | Real work |

When started with the sample, the window title shows `[SAMPLE]`, so that it is not mistaken for the real one.

## 2. Run the sample

1. Double-click `run_sample.bat`.
2. Check that STEP 0–7 are ticked on the left and press **「選択したステップを実行」** (Run the selected steps).
3. Within a few seconds every step shows a green **「完了」** (Done).

![All steps done](images/run_done.png)

4. Press **「作業フォルダを開く」** (Open the work folder). `sales_for_bi.xlsx` is the finished file: a 「売上データ」 (sales data) sheet with 52 rows and 25 columns, plus the master sheets.

Double-click `reset_sample.bat` to put the sample back to its initial state.

## 3. The screen and its labels

### 3.1 The 「実行」 (Run) tab

![Run tab](images/run_initial.png)

| No. | Part | Description |
| --- | --- | --- |
| ① | 処理ステップ (Steps) | The ticked steps run from top to bottom. The result of each appears on its right |
| ② | 選択したステップを実行 (Run the selected steps) | Runs the ticked steps |
| ③ | 現在のステップ終了後に中止 (Stop after the current step) | Available only while running. It stops **after the current step finishes**, so no file is cut off halfway |
| ④ | Tool buttons | 作業フォルダを開く (Open the work folder) / 未一致の商品名リスト (Open the list of unmatched products) / 前処理: csv/xls → xlsx 変換… (Convert csv/xls to xlsx) / ログをコピー (Copy the log) / ログを消去 (Clear the log) |
| ⑤ | 実行ログ (Log) | Progress. Red is an error, brown a caution, green a completion. The same text is saved under `logs` in the work folder |

Result labels: 実行中… (Running) / 完了 (Done) / 要確認 (Needs review) / エラー (Error) / 未実行 (Not run).
The two small buttons under the step list are 「0〜7 を選択」 (Select 0–7) and 「すべて外す」 (Clear all).

| Step (on screen) | What it does | Master used |
| --- | --- | --- |
| STEP 0 データ統合 (Merge) | Converts each wholesaler's files to the standard form and merges them | — |
| STEP 1 商品名の標準化 (Standardise product names) | Replaces product names with standard names; lists names missing from the master | Product master |
| STEP 2 顧客情報の付与 (Add customer information) | Adds company, department and person in charge | Customer master |
| STEP 3 価格の付与 (Add prices) | Adds list price and wholesale price | Price master |
| STEP 4 最終調整 (Final adjustment) | Calculates sales amount, fiscal year and product class; arranges 17 columns | — |
| STEP 5 都道府県の抽出 (Extract prefecture) | Extracts prefecture and Tokyo ward/city from the address | Prefecture table |
| STEP 6 ID の付与 (Add IDs) | Adds six ID columns and creates the finished file `sales_for_bi.xlsx` | ID master |
| STEP 7 テーブル設定 (Create tables) | Turns every sheet into an Excel table (so the BI tool can refer to it by name) | — |
| STEP 8 後処理 (Clean up) | Moves the input files to `processed` and the outputs to `backup` | — |

Only STEP 8 is unticked at first, because it is run after the output has been checked.

### 3.2 The 「設定」 (Settings) tab

![Settings tab](images/settings.png)

| No. | Item | Description |
| --- | --- | --- |
| ① | 作業フォルダ (出力先) — Work folder | Where the work file, the finished file and the logs are created |
| ② | 入力データのルートフォルダ — Input root folder / 仕入先フォルダ内の入力サブフォルダ名 — Input subfolder name | Put each wholesaler's files in `<root>/<wholesaler name>/<subfolder>/`. The subfolder is normally `input` |
| ③ | Master files | 商品マスタ (Product master) / 顧客マスタ (Customer master) / 価格マスタ (Price master) / 都道府県テーブル (Prefecture table) / ID マスタ (ID master) |
| ④ | 処理対象の仕入先 — Wholesalers to process | An unticked wholesaler is skipped. The number after each name is the count of files in its input folder (「フォルダなし」 means the input folder was not found). 「入力ファイル件数を再確認」 recounts the files |
| ⑤ | 設定を保存 — Save settings | Settings are also saved automatically when you press Run and when you close the window |

## 4. The monthly procedure

The whole procedure looks like this. Once you are used to it, steps 1, 4, 6, 7 and 8 are all you need.

| Step | What you do | When |
| --- | --- | --- |
| 1 | Place the wholesalers' files in the input folders | Every month |
| 2 | Convert files that are not xlsx | When a file arrives as csv or xls |
| 3 | Check the counts | When you placed many files |
| 4 | Run STEP 0–7 | Every month |
| 5 | Answer the confirmation dialog | When a step "needs review" |
| 6 | Check the output | Every month |
| 7 | Copy the result to the BI folder and load it | Every month |
| 8 | Run the clean-up (STEP 8) | Every month |

### Step 1: Place the wholesalers' files

Put each wholesaler's file in its input folder.

```
<input root>/
  ├─ <wholesaler A>/
  │    ├─ input/        ← put this month's file here
  │    └─ processed/    ← processed files are moved here (created automatically)
  ├─ <wholesaler B>/
  │    └─ input/
  └─ ...
```

**Start each file name with the six-digit year and month and an underscore**, for example `202610_<wholesaler>.xlsx`.
Those six digits become the month of the data. A file without them is still merged, but its month is blank and the step shows "needs review".

Several files for one wholesaler are fine (two months at once, for example).
But **if you place the same file twice, it is counted twice.** STEP 0 reports, as "needs review", files whose content is identical and files named like one already in `processed`.

### Step 2: Convert files that are not xlsx (only when needed)

Only `.xlsx` files are merged. For `.csv`, `.xls` or `.xlsm`, press **「前処理: csv/xls → xlsx 変換…」** and choose the input root folder.

![Conversion confirmation](images/dialog_convert.png)

- Subfolders are included.
- The original files are not deleted; they are moved to a `converted_originals` folder next to them.
- Existing `.xlsx` files are not touched. If an `.xlsx` of the same name already exists, the file is not converted and you are told.

### Step 3: Check the counts

Open the Settings tab and press **「入力ファイル件数を再確認」** (Recount input files).
Check that the count for each wholesaler matches the files you placed.

### Step 4: Run STEP 0–7

On the Run tab make sure STEP 0–7 are ticked (「0〜7 を選択」 does it in one click) and press the Run button.

- If every step shows 「完了」, go to Step 6.
- If a confirmation dialog appears, see Step 5.

### Step 5: Answer the confirmation dialog

When something should be checked, a dialog like this appears.

![Confirmation dialog](images/dialog_confirm.png)

This example says: "1 product name is not in the product master (written to unmatched_products.xlsx). If you continue, these products get no price and no ID. Adding them to the product master and starting again from STEP 0 is the safe way. Continue to the next step?"

- **「はい」 (Yes)** continues to the next step.
- **「いいえ」 (No)** stops there, so that you can correct the master and run again.

[Section 5](#5-when-a-step-needs-review) lists what to do in each case. If in doubt, answer No and look at the details.

### Step 6: Check the output

Press 「作業フォルダを開く」 and open `sales_for_bi.xlsx`. At the very least, check:

- that the number of rows is plausible (the log of STEP 0 shows the rows merged per wholesaler)
- that 「計上月」 (month) is the month you expect
- that there are not more rows with a blank 「売上金額」 (sales amount) than you expect — those are rows that got no price
- whether `unmatched_customers.xlsx` was created (customers missing from the customer master; those rows get 「(空白)」 as company and a blank department and person. This is not shown as "needs review", so check it here)

### Step 7: Copy the result to the BI folder and load it

Copy `sales_for_bi.xlsx` to **the fixed folder your BI tool reads from**, under a name that shows the month (for example `sales_for_bi_202610.xlsx`), so that the months accumulate side by side.

Do not point the BI tool directly at `sales_for_bi.xlsx` in the work folder: Step 8 moves it to the `backup` folder, and the BI tool would lose its source.

[Section 9](#9-loading-into-power-bi) describes the loading itself.

### Step 8: Run the clean-up (STEP 8)

After copying, press 「すべて外す」 (Clear all), tick only STEP 8 and run it. A confirmation dialog appears.

![Clean-up confirmation](images/dialog_step8.png)

On 「はい」 (Yes):

- the input files merged in this run are moved to each wholesaler's `processed` folder;
- `sales_work.xlsx`, `sales_for_bi.xlsx` and the other outputs are moved to `backup/<date and time>/` in the work folder.

The input folders are then empty and ready for next month.
Files that arrived after the merge, or that could not be read, are **left where they are**, and you are told.

## 5. When a step "needs review"

"Needs review" (要確認) means **the step ran to the end, but there is something a person should check.**
The details appear in the log after 「△ 確認」.

![A run with steps needing review](images/run_warn.png)

| Step | What is reported | What to do |
| --- | --- | --- |
| STEP 0 | A file could not be merged | The log gives the reason. Check whether the headers changed or the file is damaged. If the wholesaler changed its form, the converter must be updated |
| STEP 0 | A wholesaler had no input file | Fine if there is no report from that wholesaler this month. Otherwise check the folder and the file type (xlsx?) |
| STEP 0 | An input folder contains files that are not xlsx | They are still csv or xls. Convert them with the pre-processing button and run STEP 0 again |
| STEP 0 | A file name does not start with six digits | Rename it to `202610_…` and start again from STEP 0 |
| STEP 0 | Two files have identical content | The same file was placed twice (both were merged, so the quantities are doubled). Remove one from the input folder and start again from STEP 0 |
| STEP 0 | A file of the same name is in the `processed` folder | A month that was already processed may be being loaded again. If that is intended (a corrected report arrived, for example), go on, and replace the earlier file on the BI side if it is still there |
| STEP 1 | Product names missing from the product master | Open the list with 「未一致の商品名リスト」. For a **new spelling**, add it to the 「変換表」 (conversion table) sheet; for a **new product**, add it to 「標準商品」 (standard products), the price master and the ID master. Then start again from STEP 0 |
| STEP 2 | The same customer appears twice in the customer master with different contents | Tidy the duplicates (the upper row is the one used) |
| STEP 3 | A price in the price master is not a number | Correct the price master. That product's price and sales amount are blank |
| STEP 3 | A product got no wholesale price | Add the product to the price master |
| STEP 4 | A value could not be read as a number | The column, the file and the value are shown. Check that cell in the original file. The value is blank in the output |
| STEP 5 | The prefecture of an address is unknown | Add the municipality to the 「市区町村」 (municipalities) sheet of the prefecture table |
| STEP 6 | A value got no ID | Add it to the relevant sheet of the ID master |
| STEP 6 | The ID master has two different IDs for the same value | Tidy the duplicates (the upper row is the one used) |
| STEP 7 | A sheet without data rows was not made into a table | That sheet of the ID master has only a header. Fill it in and run from STEP 6 |
| STEP 8 | A file was saved under another name because one already existed | Check whether the same month was processed twice |
| STEP 8 | Files were left in the input folder | They were not part of this merge. Process them next time, or remove them by hand |
| STEP 8 | No input file was moved because there is no record of STEP 0 | The tool cannot tell which files were merged (STEP 8 was run twice, or the record file was deleted). Check the input folders and move the finished files to `processed` by hand |

**After correcting a master, starting again from STEP 0 is the safe way.**
If you want to go on this month even though a few products have no price, answer Yes; those rows are output with a blank price and a blank sales amount.

## 6. When you see "error" or "cannot run"

### 「実行できません」 (Cannot run)

Shown immediately after pressing Run. **Nothing has been executed yet.**

![Cannot run](images/dialog_blocked.png)

This example says: "STEP 2: sales_work.xlsx has already finished STEP 4 (final adjustment). To redo STEP 2, run from STEP 0."

| Message (meaning) | What it means and what to do |
| --- | --- |
| "…" was not found | A folder or master file location is wrong. Check the Settings tab |
| The work folder has no sales_work.xlsx | STEP 0 has not been run. Run from STEP 0 |
| Already finished STEP 4 (final adjustment) | The same processing cannot be applied twice to a finished file. Start again from STEP 0 |
| STEP 1 (standardise product names) has not been run | STEP 1 was skipped. Select STEP 1 as well |
| Run STEP 2 … before STEP 4 | Customer information or prices have not been added yet |
| sales_for_bi.xlsx still has the old contents, made before the current sales_work.xlsx | STEP 0–5 were run again after the finished file was created. To keep the outdated file from being used, run STEP 6 and STEP 7 as well |
| No wholesaler is selected | Tick the wholesalers on the Settings tab |

### 「エラー」 (Error)

Shown when a step cannot continue. The run stops at that step and the later steps show 「未実行」 (Not run).
The work file and the finished file remain **as they were before that step.**

![Error](images/run_error.png)

| Message (meaning) | What to do |
| --- | --- |
| The file cannot be saved; check whether it is open in Excel | Close the output file or the master in Excel and run again |
| A sheet or a required column is missing from a master | A sheet name or a header in the master has changed. Compare with the sample master and correct it |
| There was no data to merge | No xlsx file is in any input folder. Check the location and the subfolder name |
| Not a single file could be merged | There were files, but none could be read. The lines starting with 「注意:」 in the log give the reason for each. Either a wholesaler changed its form or a converter has a mistake |
| A required library is not installed | Run `setup.bat` |
| An unexpected error occurred | Press **「ログをコピー」** (Copy the log) and send the text to whoever maintains the tool |

After removing the cause, select **the step that failed and the steps after it** and run; the work continues from there.

## 7. Rules for running again

| Situation | What to do |
| --- | --- |
| An input file was replaced or added | Start again from STEP 0 |
| The product master was corrected | Start again from STEP 0 (before STEP 4, re-running STEP 1 and STEP 3 also works; re-running STEP 1 removes the prices already added) |
| The customer or price master was corrected (before STEP 4) | Run from STEP 2 or STEP 3 |
| The customer or price master was corrected (after STEP 4) | Start again from STEP 0 |
| The prefecture table was corrected | Run from STEP 5 |
| The ID master was corrected | Run from STEP 6 |
| Not sure | Run **all of STEP 0–7** (the surest way; a few minutes even for tens of thousands of rows) |

When you run again from a step in the middle, **always go on to STEP 7.** Running STEP 0–5 again makes the finished file outdated (STEP 7 and STEP 8 refuse to run on an outdated file).

STEP 0 rebuilds the work file from the files in the input folders, and gives the same result every time.
**After STEP 8**, however, the input files are in `processed`; move them back to `input` before starting again.

## 8. The output file

The 「売上データ」 (sales data) sheet of `sales_for_bi.xlsx` (table name `Data_売上データ`). One row is one wholesaler, one month, one customer and one product.

| Col | Header | Meaning | Source |
| --- | --- | --- | --- |
| A | 卸名 | Wholesaler | `SUPPLIER_NAME` of the converter |
| B | 計上月 | Month (e.g. 202610) | First six digits of the file name |
| C | 担当部署 | Department in charge | Customer master |
| D | 担当者 | Person in charge | Customer master |
| E | 得意先名称 | Customer (store) name, in the master's spelling when matched | Wholesaler's file |
| F | 企業名 | Company the customer belongs to; 「(空白)」 (blank) if unknown | Customer master |
| G | 商品名称 | Standard product name | Wholesaler's file + product master |
| H | 容量 | Capacity in ml ("1.8L" → 1800) | Wholesaler's file |
| I | 入数 | Units per case | Wholesaler's file |
| J | 上代 | List price | Price master |
| K | 販売本数 | Quantity sold (units) | Wholesaler's file |
| L | 仕切 | Wholesale price | Price master |
| M | 売上金額 | Sales amount = quantity × wholesale price | Calculated |
| N | 年度 | Fiscal year (the year of the month, by default) | Calculated |
| O | 商品区分 | Product class: 「通常商品」 (regular) or 「終売商品」 (discontinued — the product name contains 「終売」) | Calculated |
| P | 住所 | Customer address | Wholesaler's file |
| Q | 都道府県 | Prefecture extracted from the address | Address + prefecture table |
| R | 都内区分 | Ward or city, for addresses in Tokyo | Address + prefecture table |
| S | 商品ID | Product ID | ID master, sheet 「商品マスタ」 |
| T | 都道府県ID | Prefecture ID | ID master, sheet 「都道府県マスタ」 |
| U | エリアID | Area ID for the Tokyo ward/city | ID master, sheet 「エリアマスタ」 |
| V | 卸ID | Wholesaler ID | ID master, sheet 「卸マスタ」 |
| W | 担当部署ID | Department ID | ID master, sheet 「部署マスタ」 |
| X | 担当者ID | Person ID | ID master, sheet 「担当者マスタ」 |
| Y | 業態 | Business type (restaurant, retailer …) | Wholesaler's file |

How the values are stored:

| Column | Stored as |
| --- | --- |
| 計上月 (month) | An **integer** (202610), not a date. Use the calendar master for ordering and display names |
| 容量, 入数, 販売本数, 上代, 仕切, 売上金額, 年度 | Numbers |
| The ID columns | Exactly as written in the ID master (text or number) |
| A value that could not be determined | An **empty cell** (never 0 or "unknown"). Only 企業名 (company) gets the text 「(空白)」 |

The same file also contains the seven sheets of the ID master as they are
(product, prefecture, area, wholesaler, department, person and calendar masters).
Every sheet is an Excel table named `Data_<sheet name>`, such as `Data_売上データ` (sales data) and `Data_商品マスタ` (product master).

## 9. Loading into Power BI

Power BI Desktop is used as the example (menu names vary a little between versions). The idea is the same for other BI tools.

### 9.1 Decide where the files live

Choose one folder for the BI tool and copy each month's finished file into it under a name that shows the month ([Step 7 of the monthly procedure](#step-7-copy-the-result-to-the-bi-folder-and-load-it)).

```
<BI folder>/
  ├─ sales_for_bi_202609.xlsx
  ├─ sales_for_bi_202610.xlsx
  └─ ...
```

### 9.2 Set up once

1. **Load the sales data from the folder.** "Get data" → "Folder", choose the BI folder, then "Combine & Transform Data". When asked what to combine, choose the table `Data_売上データ`. The sales data of every file in the folder becomes one table.
2. **Load the masters.** "Get data" → "Excel workbook", choose the latest finished file and select the master tables such as `Data_商品マスタ`.
3. **Create the relationships** between the sales data (many) and each master (one):

| Column in the sales data | Master table | Column in the master |
| --- | --- | --- |
| 商品ID | Data_商品マスタ | 商品ID |
| 都道府県ID | Data_都道府県マスタ | 都道府県ID |
| エリアID | Data_エリアマスタ | エリアID |
| 卸ID | Data_卸マスタ | 卸ID |
| 担当部署ID | Data_部署マスタ | 担当部署ID |
| 担当者ID | Data_担当者マスタ | 担当者ID |
| 計上月 | Data_カレンダーマスタ | 計上月 |

### 9.3 Refresh each month

Add this month's file to the BI folder and press "Refresh" in Power BI. Because the folder is the source, the sales data grows by the files you add.

Points to watch:

- **Never keep two files for the same month.** When a corrected file is produced, replace the old one; with both in the folder, that month is doubled.
- **Keep the file the masters come from up to date.** If the master tables are loaded from one particular file, replace that file with the latest finished file in a month when products or staff were added.
- **Decide whether master corrections should reach past months.** A finished file reflects the masters at the time it was made. To apply corrections to past months too, use "reprocess every month" in [section 7 of the adaptation guide](adaptation-guide.en.md#7-keeping-history-across-months).

## 10. Files created in the work folder

| File | Contents |
| --- | --- |
| `sales_work.xlsx` | The work file, processed in turn by STEP 0–5 |
| `sales_for_bi.xlsx` | **The finished file**, to be loaded into the BI tool |
| `unmatched_products.xlsx` | Product names missing from the product master (not created if there are none) |
| `unmatched_customers.xlsx` | Customers missing from the customer master (not created if there are none) |
| `pipeline_state.json` | Record of progress. Do not edit it by hand |
| `logs/` | Logs (one file per day) |
| `backup/<date and time>/` | Outputs moved by STEP 8 |

## 11. Troubleshooting

| Symptom | Check |
| --- | --- |
| Nothing happens when a batch file is double-clicked | Look for `startup_error.log` in the same folder. If Python is not installed, install it and run `setup.bat` |
| A wholesaler shows 「フォルダなし」 (no folder) | The path must be `<root>/<wholesaler name>/<subfolder>/`, and the folder name must match the name on screen **exactly** (mind full-width and half-width characters) |
| The count is 0 | Is the file `.xlsx`? Convert `.csv` and `.xls` first |
| It does not finish | A step can take tens of seconds on many rows. If the bottom line says 「実行中…」 (Running), it is working |
| Windows shows a warning when a batch file is opened | It is the warning for files obtained from the internet. Check the contents and then choose to run |
| You need to ask for help | Press **「ログをコピー」** (Copy the log) and paste the whole log into your mail or chat |
