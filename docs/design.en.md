# Design

[日本語](design.md) | **English** / [Back to the README](../README.en.md)

This document explains what the tool is for and the thinking behind it.
Read it before reading the code or adapting the tool to your organisation.
If you only want to use the tool, the [user guide](user-guide.en.md) is enough.

There are five main points. **Absorb the differences at the entrance / keep knowledge in master data / always show doubtful points to a person / refuse a wrong order / save by writing first and then replacing.**

- [1. Purpose](#1-purpose)
- [2. The core ideas](#2-the-core-ideas)
- [3. Data flow](#3-data-flow)
- [4. Design principles](#4-design-principles)
- [5. The "needs review" state](#5-the-needs-review-state)
- [6. Stopping wrong operations](#6-stopping-wrong-operations)
- [7. Structure of the code](#7-structure-of-the-code)
- [8. What it deliberately does not do](#8-what-it-deliberately-does-not-do)
- [9. Common pitfalls and safeguards](#9-common-pitfalls-and-safeguards)

## 1. Purpose

A manufacturer or a distributor learns "which store sold what, and how many" from the sales reports its wholesalers send.
Those reports all look different.

- The header names differ (the customer column may be called by three different names)
- There are title rows above the table and a total row below it
- Some are detail tables with one row per sale; others are store × product cross-tabs
- The same product or store is written differently by each wholesaler
- What analysis needs — prices, the company's own person in charge, region — is not in the report

A BI tool needs the opposite:
**one table in which every wholesaler has the same columns, the same thing has the same name, and every row carries IDs that link to master tables.**

The purpose of this tool is to do that conversion every month **quickly, by the same procedure, and in a way that makes mistakes visible.**
The final product is a file in a standard form for the BI tool (`sales_for_bi.xlsx`: 25 columns plus the master sheets).

## 2. The core ideas

### 2.1 Absorb the differences at the entrance; one road after that

The differences between wholesalers are confined to **one small converter per wholesaler** (`suppliers/process_*.py`).
A converter does one thing: read that wholesaler's file and return a table in the standard form.

```
Wholesaler A file ─→ converter A ─┐
Wholesaler B file ─→ converter B ─┼─→ standard form (same columns) ─→ common steps (STEP 1–7) ─→ finished file
Wholesaler C file ─→ converter C ─┘
```

After the merge, every wholesaler's data goes through the same processing.
Adding a wholesaler means writing one converter (a few dozen lines); the common steps are not touched.
Fixing a common step fixes it for every wholesaler at once.

### 2.2 Align the meaning by matching against master data

Aligning the shape is not enough. The same thing must get the same name, and the missing information must be added.

| What is aligned or added | Master used | Step |
| --- | --- | --- |
| Product names become standard names | Product master (conversion table, standard products) | STEP 1 |
| Company, department and person in charge are added to each customer | Customer master | STEP 2 |
| List price and wholesale price are added to each product | Price master | STEP 3 |
| Prefecture and Tokyo ward/city are extracted from the address | Prefecture table | STEP 5 |
| IDs are added for product, region, wholesaler, department and person | ID master | STEP 6 |

Knowledge — which spelling means which product, who is in charge of which store — lives **in the master files (Excel), not in the program**,
so that the people who know the business can correct it without touching code.

### 2.3 Protect against "wrong output" by mechanism

The real danger in data processing is not that it stops with an error.
It is that **it finishes without an error and the numbers are wrong.** Three mechanisms address this.

1. **Anything doubtful is always shown to a person ("needs review").** Unknown products, non-numeric quantities and unreadable files are never silently dropped or filled in. ([section 5](#5-the-needs-review-state))
2. **A step cannot run in an order in which it must not run.** The stage of a file is determined from its header row, and a step refuses a file at an unexpected stage. ([section 6](#6-stopping-wrong-operations))
3. **A failed save does not corrupt a file.** Everything is written to a temporary file and then swapped in.

## 3. Data flow

STEP 0–5 process the work file `sales_work.xlsx` in turn; STEP 6 creates the finished file `sales_for_bi.xlsx`.
The column names are Japanese; the English meaning of each is listed in the [user guide](user-guide.en.md).

| Step | What it does | Columns afterwards |
| --- | --- | --- |
| STEP 0 Merge | Converts each wholesaler's files to the standard form and merges them | 10 columns: source file, month, wholesaler, customer, product, capacity, units per case, quantity, address, business type |
| STEP 1 Standardise product names | Replaces product names with standard names; lists names missing from the master | (same) |
| STEP 2 Add customer information | Looks up the customer master by customer name | + company, department, person in charge |
| STEP 3 Add prices | Looks up the price master by product name | + list price, wholesale price |
| STEP 4 Final adjustment | Makes numeric columns numeric; calculates sales amount, fiscal year and product class; reorders columns | 17 columns |
| STEP 5 Extract prefecture | Extracts prefecture and Tokyo ward/city from the address | 19 columns |
| STEP 6 Add IDs | Adds six IDs and saves the finished file together with the master sheets | 25 columns |
| STEP 7 Create tables | Turns every sheet into an Excel table (`Data_<sheet name>`) | (same) |
| STEP 8 Clean up | Moves the input files to `processed` and the outputs to `backup` | — |

All column definitions are in one place: `pipeline_app/state.py`.

## 4. Design principles

### Principle 1: Never drop silently, never fill in silently

When the program meets data it does not expect and processes it with a guess, the mistake ends up in the output.
This tool **leaves blank what it cannot decide and reports the fact.**

- A price that is not a number → not written; the product and the value are shown
- A product missing from the master → no price, no ID; a list is written to a file
- A file whose headers have changed → that file is not merged; it stays in the input folder

### Principle 2: Handle columns by name, not by position

Code written as "the fifth column from the left is the product name" keeps running when a column is added — on the wrong column.
Every column here is addressed by its header name, and processing stops immediately if a required header is missing.

### Principle 3: Normalise matching keys in one place

To a person, a store name written in full-width characters and the same name in half-width characters are the same store. As text they are different.
If each lookup deals with this on its own, one of them will be forgotten and "it is in the master but does not match" will happen.

One function, `normalize_key()`, evens out full-width/half-width differences, leading and trailing spaces and repeated spaces.
**Every comparison between master data and report data goes through it** — product names, customer names, ID keys.
The original data is not rewritten; the function is used only for comparison (on a match, the spelling in the master is adopted).

### Principle 4: Running a step again gives the same result

STEP 2 (customer information) and STEP 3 (prices) rebuild their columns every time.
Correct the master and run the step again, and the correction is reflected. Results never pile up on top of earlier results.

STEP 1 (rewriting product names) and STEP 4 (reordering columns) lose the original information when repeated.
For these the rule is "start again from STEP 0", and repeating them from the middle is blocked ([section 6](#6-stopping-wrong-operations)).

### Principle 5: Save by "write, then replace"

Saving a large Excel file can take tens of seconds, and a failure in the middle leaves a broken file.
Every save writes to a temporary file in the same folder and renames it only after it has succeeded.
If it fails, the previous file is still there, untouched.

### Principle 6: Never delete the original data

- Input files are not deleted; they are **moved** to a `processed` folder (never overwritten — a timestamp is added if the name exists)
- The csv / xls files that were converted are moved to `converted_originals`, not deleted
- Outputs are kept under `backup/<date and time>/`

This makes it possible to answer later questions such as "what did that month's original look like?" or "was the conversion right?".

### Principle 7: Put each thing that changes where its reason for changing lives

| What changes | Where it lives | Who changes it |
| --- | --- | --- |
| The shape of each wholesaler's form | `suppliers/process_*.py` | Whoever writes converters |
| Knowledge about products, customers, prices, staff, IDs | Master files (Excel) | Business staff |
| Locations of folders and master files | Settings file (the Settings tab) | The user |
| Business rules such as the first month of the fiscal year | Constants at the top of `steps.py` | Whoever introduces the tool |
| The output columns | Column definitions in `state.py` | Whoever introduces the tool |

### Principle 8: Keep the GUI and the processing apart

The processing (`steps.py`, `runner.py`) knows nothing about the GUI. It only prints its progress, and the GUI shows that in the log pane.
Because of this the same processing can be called without a GUI and verified by automated tests.

### Principle 9: Verify against expected values

"It ran" and "it is right" are different things. The tests compare every output cell, value and type, with the expected values.
The expected values are built by separate code from the facts behind the sample, not by the processing code
(so that the same mistake cannot enter both).
The processing was also broken on purpose to confirm that the tests fail — that the tests are not merely decorative.

## 5. The "needs review" state

Each step ends in one of these states.

| On screen | Meaning |
| --- | --- |
| 完了 (Done) | Finished without problems |
| **要確認 (Needs review)** | **Ran to the end, but there is something a person should check** |
| エラー (Error) | Stopped because it could not continue (the work file and the finished file are as they were before the step) |
| 未実行 (Not run) | Not executed because an earlier step stopped or the run was cancelled |

"Needs review" is the most important state in this tool.
Most tools have only success and failure, but most real data processing ends as **"done, with something that looks odd"**.
Rounding that up to success buries the problem; rounding it down to failure stops the work every month.

When a step needs review, the details appear in the log and the user is asked whether to continue to the next step.
Either answer is acceptable. The decision belongs to the person who knows the data.

| Step | Becomes "needs review" when |
| --- | --- |
| STEP 0 | A file could not be merged / a wholesaler has no input file / the month cannot be read from a file name / product names or quantities are blank in every row |
| STEP 1 | A product name is missing from the product master / the conversion table maps one spelling to two standard names |
| STEP 2 | The customer master has the same customer twice with different contents |
| STEP 3 | A price is not a number / one product has two different prices / a product got no wholesale price |
| STEP 4 | Capacity, units per case, quantity or price contains a value that cannot be read as a number |
| STEP 5 | An address is present but its prefecture cannot be determined |
| STEP 6 | A value is missing from the ID master / the ID master has two different IDs for the same value |
| STEP 7 | A sheet has no data rows and was not made into a table |
| STEP 8 | A file of the same name already existed at the destination / files not part of this run were left in the input folder / there is no record of which files were merged, so no input file was moved |

Where to draw the line is a business decision.
In this implementation a customer missing from the customer master is not flagged (new stores appear every month, and they can still be aggregated under a blank-company label; a list is written to a file).
If your organisation wants to stop and check, a few lines in `runner.py` change that.

## 6. Stopping wrong operations

Each step takes the file produced by the previous step.
Skipping a step or applying one twice can produce a wrong output without any error.

So the tool **decides the current stage from the file itself.**

- It reads the header row of the work file and determines the stage from the set of columns
  (10 columns: just after STEP 0; a company column: STEP 2 done; 17 columns: STEP 4 done; 19 columns: STEP 5 done)
- What the header cannot tell (whether STEP 1 has run, which files STEP 0 merged) is recorded in `pipeline_state.json` in the work folder
- The record stores the size and modification time of the work file; if the file has been replaced, the record is not trusted
- When the finished file is created (STEP 6), the size and modification time of the work file it was built from are recorded. If the work file changes afterwards, the finished file is judged to be outdated

When the Run button is pressed, the tool looks ahead through the selected steps in order and, if the combination cannot run, shows the reason **without running anything.**

| Attempt | Result |
| --- | --- |
| STEP 1 without STEP 0 | Blocked (no work file) |
| STEP 3 skipping STEP 1 | Blocked (prices cannot be matched to unstandardised names) |
| STEP 4 skipping STEP 2 or 3 | Blocked (the finished file would lack company or prices) |
| STEP 1–4 again on a file that has finished STEP 4 | Blocked ("start again from STEP 0") |
| STEP 2 or STEP 3 again before STEP 4 | Allowed (the result is rebuilt) |
| STEP 1 again after STEP 3 | Allowed, but the prices are removed (they were looked up by product name); STEP 4 is blocked until STEP 3 is run again |
| STEP 0–5 again after the finished file was created, then STEP 7 or 8 without STEP 6 | Blocked (an outdated finished file would be completed, and the clean-up would archive the inputs) |
| STEP 8 with a file that arrived after the merge | Not moved (only merged files are moved) |
| STEP 8 with no record of which files were merged | No input file is moved, and the user is told |

The point is that the decision rests on **the contents of the file**, not on its name or on a memory of what was run last time.
If a file is swapped by hand, the decision follows the contents.

## 7. Structure of the code

```
pipeline_app/
  state.py    column definitions / stage detection / record file      ← the only definition of "the right shape"
  steps.py    the steps (each takes file paths and returns a dictionary)
  runner.py   step list / pre-run check / ordered execution / wording of "needs review"
  gui.py      the GUI (processing runs in a worker thread and talks through a queue)
  config.py   settings file / discovery of converters
  plugin.py   small helpers for converters
suppliers/
  process_*.py  one converter per wholesaler
```

Dependencies point one way: `gui → runner → steps → state`. A lower layer knows nothing about the layers above it.

The GUI runs the processing in a separate thread. The worker never touches a widget;
it puts log text, status changes and confirmation requests on a queue, and the GUI takes them off every 0.1 second.
A confirmation dialog is shown by the GUI while the worker waits for the answer.

## 8. What it deliberately does not do

- **No database.** Inputs, outputs and master data are Excel files, so users can open and check them.
- **No automatic collection.** It does not fetch files from mail or web sites. A person places the files.
- **No guessing of layouts.** The interpretation of a form is written explicitly in a converter; a wrong guess would go unnoticed.
- **No concurrent use.** One person, one PC, once a month.
- **No large data.** Up to tens of thousands of rows (everything is loaded into memory). Millions of rows need a different design.

## 9. Common pitfalls and safeguards

Problems that tend to occur when sales data is exchanged as Excel files, and how to guard against them. The design above is built with these in mind.

- **How total and subtotal rows should be treated differs by wholesaler.**
  In some forms a row labelled "subtotal" is the detail itself. The rule for dropping rows belongs in each converter, not in the common steps.
- **Do not strip the unit from a number.**
  Taking only the digits turns "1.8L" into 1.8 and "720ml" into 720 — two units in one column. Interpret the unit and convert to one unit.
- **One text value turns a whole numeric column into text.**
  A single "ask us" in a price column can make multiplication repeat a string. Read numeric columns cell by cell before calculating, and report what cannot be read.
- **Master data contains duplicates.**
  The same customer on two rows with different people in charge is normal. Decide which one wins (here: the upper row) and report the conflict.
- **"Write only into empty cells" does not survive a re-run.**
  After the master is corrected, the old value is still there. Rebuilding the added columns every time is safer.
- **The same file gets loaded twice.**
  During the merge, report files with identical content and files named like an already processed one. A person decides which is right, so neither is dropped silently.
  If a file of the same name is already in the archive folder, keep both under different names and say so.
- **An earlier output survives a partial re-run.**
  Stopping a re-run halfway leaves a new work file beside an old finished file. Record which work file the finished file was built from, and refuse the next stage when they disagree.
- **A table without data rows makes a file Excel cannot open.**
  The save succeeds, but Excel refuses the file. Check the output with the tool that will use it (Excel), not only with the tool that wrote it.
- **A cloud-synchronised folder is not quite an ordinary folder.**
  The sync client may mark folders read-only or hold a file briefly. Write saves and deletions with retries and clear messages.
- **Copies of scripts slip into the processing.**
  A mechanism that loads every script in a folder also loads "… - copy.py". Fix the naming pattern, and use only one converter per wholesaler.
- **"Works only on the author's PC" is usually paths and libraries.**
  Move absolute paths into a settings file. Check required libraries at start-up and show how to install what is missing.
- **A program started by double-click has nowhere to show an error.**
  If start-up fails, write the details to a file and show a message box. Make the on-screen log copyable in one click, so that users can paste it into a support request.
