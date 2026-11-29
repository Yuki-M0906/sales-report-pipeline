# Sales Report Pipeline

[日本語](README.md) | **English**

A small Python tool that turns the sales reports (sell-out data) your wholesalers send — each in a different Excel layout — into **one standard dataset** that Power BI or another BI tool can analyse as it is.
Tick the steps in the GUI and press one button: it merges the files, matches names against master data, and adds prices, owners and IDs in order.

![Run tab](docs/images/run_done.png)

## Read this first

| | |
| --- | --- |
| **Who it is for** | Manufacturers and brand owners who consolidate the monthly sales reports of wholesalers, distributors or retailers in Excel |
| **To try it** | Windows and Python only. Fictional sample data is bundled, and five minutes is enough |
| **To use your own data** | You write a small Python converter (10–50 lines) for each wholesaler. **Someone who can write a little Python is needed once.** The monthly work is done in the GUI |
| **What it is** | Not a finished product but a **technical skeleton**: the ideas, plus a minimal implementation you can try. All bundled data is fictional |
| **Language** | The documentation is bilingual. The GUI, the log messages, the sample data and the column names are in Japanese; the [user guide](docs/user-guide.en.md) has a glossary |

What it cannot do is listed under [What it does and does not do](#what-it-does-and-does-not-do). Reading that first is the quickest way to judge the fit.

## Does this sound familiar?

- Every wholesaler sends a different layout, so each month you delete columns, rename headers and copy-paste everything into one sheet
- Title rows, total rows and subtotal rows are mixed in, and the sums do not match if you paste them as they are
- You unpivot store × product cross-tabs by hand
- Numbers arrive as text, volumes carry a unit such as "ml", and csv or old `.xls` files are mixed in
- The same product is written differently by each wholesaler, so VLOOKUP / XLOOKUP fails to match
- Products or customers missing from the master data silently drop out of the totals
- The same file has been loaded twice and the figures doubled
- The procedure lives in one person's head and a manual, and is hard to hand over

A manufacturer's own shipment data only shows what was sold *to* the wholesaler.
Which store sold which product, and how many, is known only from the wholesalers' reports.
This tool was built to replace the monthly manual work of consolidating those reports.

## What changes

| Before (manual work in Excel) | With this tool |
| --- | --- |
| Delete columns, rename headers and paste the reports together | A **converter** per wholesaler brings every report into the same shape |
| Fix numbers stored as text; strip units by find-and-replace | Values are converted when read. Values that cannot be converted are reported with the file name and the value |
| Correct product names by eye; hunt for rows where VLOOKUP failed | Names are matched against the master and replaced by the standard name; only the unmatched names are listed |
| Look up prices, owners, regions and IDs from other sheets | They are added from master data, and the sales amount is calculated |
| Notice pasting mistakes and double loading only when the totals stop matching | A wrong step order is refused before anything runs. Files with identical content, and files named like an already processed one, are reported |
| Only people who can follow the manual can do the work | Run the steps from the top of the screen |
| One more wholesaler means one more manual procedure | Add one converter file |

A step that found something doubtful does not stop: it runs to the end and stays on screen as **"needs review"** (「要確認」). Nothing is dropped or filled in silently.

![A run with steps that need review](docs/images/run_warn.png)

## How it flows

```mermaid
flowchart LR
    A1[Wholesaler A file] --> P1[Converter A]
    A2[Wholesaler B file] --> P2[Converter B]
    A3[Wholesaler C file] --> P3[Converter C]
    P1 --> M[STEP 0<br>merge into the standard form]
    P2 --> M
    P3 --> M
    M --> S1[STEP 1<br>standard product names]
    S1 --> S2[STEP 2<br>customer information]
    S2 --> S3[STEP 3<br>prices]
    S3 --> S4[STEP 4<br>final adjustment]
    S4 --> S5[STEP 5<br>prefecture]
    S5 --> S6[STEP 6<br>IDs]
    S6 --> S7[STEP 7<br>Excel tables]
    S7 --> O[(sales_for_bi.xlsx<br>25 columns + masters)]
    O --> BI[BI tool]
    MA[(5 master files)] -.-> S1 & S2 & S3 & S5 & S6
```

The differences between wholesalers are absorbed at the entrance by the converters; after that, every report takes the same single road.

## Try it in five minutes

Requirements: Windows, Python 3.10 or later, and Excel (to open the result).

1. **Install Python.** Get it from [python.org](https://www.python.org/downloads/) and tick "Add python.exe to PATH" on the first screen of the installer.
2. **Get this tool.** [Download the ZIP](https://github.com/Yuki-M0906/sales-report-pipeline/archive/refs/heads/main.zip) and extract it anywhere.
3. **Double-click `setup.bat`.** It installs the required libraries (needed once). It is done when it shows `Setup finished.`
4. **Double-click `run_sample.bat`.** A window with `[SAMPLE]` in its title opens.
5. **Press the large button 「選択したステップを実行」** (Run the selected steps). Within a few seconds STEP 0–7 all show 「完了」 (Done).
6. **Press 「作業フォルダを開く」** (Open the work folder) and open `sales_for_bi.xlsx`. That is the finished file for the BI tool.

> If Windows shows a warning when you open a batch file, check its contents (it opens in Notepad) and then choose to run it.

The sample has three wholesalers and 52 detail rows. The three reports deliberately differ in shape: a plain detail table, a form with title rows and a total row, and a store × product cross-tab.
`reset_sample.bat` puts the sample back to its initial state at any time.

<details>
<summary>To see what "needs review" looks like</summary>

Open a command prompt in the extracted folder (type `cmd` in the Explorer address bar and press Enter), run the following, then start `run_sample.bat`.
The sample then contains one product missing from the master, one non-numeric quantity and one address whose prefecture cannot be determined.

```
python tools\make_sample_data.py --with-issues
```

</details>

## Use it with your own data

It helps to think of two roles.

| Role | What they do | What they need to know |
| --- | --- | --- |
| The person who sets it up (once) | Writes a converter per wholesaler, shapes the five master files to the expected headers, sets the folders and master files on the 「設定」 (Settings) tab | A little Python, Excel |
| The person who runs it each month | Puts the received files in their folders, runs the steps, deals with "needs review" | Excel |

The steps to introduce it are below; the [adaptation guide](docs/adaptation-guide.en.md) has the details.

1. Run the sample and see how it behaves.
2. Pick one wholesaler and write its converter (copy `suppliers/_template.py`).
3. Prepare the five master files in the same form as `sample/masters/`.
4. Start with `run_gui.bat` and fill in the Settings tab.
5. Compare one month with the result of your current manual work.
6. Add the other wholesalers one at a time.

## What it does and does not do

| | Does | Does not (as it is) |
| --- | --- | --- |
| Report layouts | Absorbs each wholesaler's layout in a converter | Guess a layout automatically (you state it in the converter) |
| Product names | Replaces them with the standard name through a conversion table; full-width/half-width and stray spaces are absorbed | Fuzzy matching, matching by code (JAN/EAN and the like) |
| Customer names | Absorbs full-width/half-width and spaces, and uses the master's spelling | Absorb other spellings of the same customer (there is no conversion table for customers) |
| Quantity and amount | Takes units sold and calculates the amount as units × the price in the master | Pass through an amount column reported by the wholesaler (needs a column to be added) |
| Period | Monthly (the year and month at the start of the file name, or returned by the converter) | Daily detail |
| History across months | Produces the finished file of each month | Combine it with past months (do that with a folder query in the BI tool, or by reprocessing every month) |
| Double loading | Reports files with identical content and files named like an already processed one | Detect files that overlap only partly |
| Scale and use | Tens of thousands of rows, one person on one PC, once a month | Millions of rows, daily unattended runs, several users at once |
| Platform | Windows | macOS and Linux (the processing itself is expected to work, but the launchers and the GUI assume Windows and this has not been checked) |

The [adaptation guide](docs/adaptation-guide.en.md) explains how to add columns and change the business rules.
The standard columns are named for goods counted in units, volume and units per case, such as beverages.

## Documentation

| What you want to know | Read |
| --- | --- |
| The monthly procedure, what to do on "needs review" and "error", the columns of the output | [User guide](docs/user-guide.en.md) |
| How to fit it to your organisation (converters, master data, columns, loading into Power BI) | [Adaptation guide](docs/adaptation-guide.en.md) |
| Why it is built this way (the ideas, the design principles, what is deliberately left out) | [Design](docs/design.en.md) |

## More detail

<details>
<summary>Folder layout</summary>

```
sales-report-pipeline/
├─ run_gui.bat / run_gui.py     start the GUI (your own settings)
├─ run_sample.bat               start the GUI (sample data)
├─ reset_sample.bat             rebuild the sample
├─ setup.bat / requirements.txt install the required libraries
├─ LICENSE                      licence (MIT)
├─ pipeline_app/                the application
│   ├─ config.py                  settings, discovery of converters
│   ├─ state.py                   column definitions, stage detection and record
│   ├─ steps.py                   the processing steps
│   ├─ runner.py                  step list and execution control
│   ├─ gui.py                     the GUI
│   └─ plugin.py                  helpers for converters
├─ suppliers/                   one converter per wholesaler (process_*.py) and a template
├─ sample/                      the sample set (input, masters, expected output, settings)
├─ tools/make_sample_data.py    builds the sample
├─ tests/                       automated tests
└─ docs/                        documentation
```

</details>

<details>
<summary>Tests</summary>

```
python -m unittest discover -s tests -v
```

The tests build the sample in a temporary folder, run every step and compare the output with the expected values cell by cell (value and type).
The expected values are assembled inside `tools/make_sample_data.py` from the underlying facts, without calling the processing code.
The tests also check that a wrong step order, double loading, an outdated finished file, a failed save or a broken input file cannot produce a wrong output.

</details>

<details>
<summary>Environment and processing time</summary>

- Windows (checked on Windows 11)
- Python 3.10 or later, pandas 2.x / 3.x, openpyxl 3.1 or later (xlrd only when converting `.xls`)
- Processing time: a few seconds for the bundled sample, 1–3 minutes for all steps on 30,000 rows (measured on the development PC)

</details>

## Notes

- This is a skeleton implementation. Verify the results with your own data before using it for real work.
- The bundled prefecture table lists only major cities as an example. Prepare a nationwide list for real use.
- Questions and bug reports are welcome in [Issues](https://github.com/Yuki-M0906/sales-report-pipeline/issues). Please do not attach files that contain real customer names or figures.

## Licence

[MIT License](LICENSE). You may use, modify, redistribute and use it commercially. Keep the copyright notice and the licence text. There is no warranty.

Related terms: sales report consolidation, sell-out / sell-through data, merging Excel files, name matching, master data matching, data cleaning, Power BI data preparation, pandas, openpyxl.
