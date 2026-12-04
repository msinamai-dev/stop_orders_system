# Stop Orders system

Checks and captures stop-order bales for the **FTF** and **OLD COORD** coordinators, writes updated
copies of your three documents, makes a breakdown per creditor number and builds an Excel dashboard of
**captured, hanging and recovery** (hessians and paper separated, by province and week).
The files in the `data` folder are never changed.

## 1. Set up in VS Code (Windows, one time)

1. Unzip, then in VS Code: **File > Open Folder** and choose `stop_orders_system`.
2. Open a terminal (**Terminal > New Terminal**) and run:
   ```
   python -m venv .venv
   .venv\Scripts\activate
   .venv\Scripts\python.exe -m pip install -r requirements.txt
   ```
   Then choose the `.venv` interpreter (`Ctrl+Shift+P` > *Python: Select Interpreter*).
3. Press **F5** and pick **Stop Orders - form** (or run `python main.py`).

## 2. Every day

**Morning - the stop orders.** Add the day's stop-order sheet to `STOP ORDERS DOC.xlsx` (sheet named with the date,
e.g. `08-04-2026`) and press **Reload files** (or *Add documents...* if you have a new copy of the file).
For every stop-order day that has no sheet yet in the FTF / OLD COORD report, the system **makes that day's sheet
automatically**: same layout as the latest day, the same date, and only the coordinators that belong there
(an FTF coordinator's lines go to the FTF report, an OLD coordinator's lines to the OLD COORD report; the same grower is
never listed twice). An empty tab with that date (like the empty `02-04-2026` in the FTF file) is filled in.
The new sheets are written when you press **Export the 3 documents**, and the lines can be checked and captured straight away.
*Bales delivered* is pre-filled with the stop-order bales - correct it with the receipts when you collect them.
Which channel a coordinator belongs to is learned from the reports; for a brand-new coordinator add one line to
`data\coordinator_channels.csv` (`NAME,FTF` or `NAME,OLD`).

**After the sale - the receipts.** Type **Creditor number**, **Grower number**, **Number of bales** (date is today) and press **CHECK**.

| You see | Meaning |
|---|---|
| green **DONE** | The grower's bales were found over all days from day one to today (e.g. 4 on one day + 6 on another + ...). |
| green **DONE - 2 captured, 5 LEFT** | Only part was captured. The rest stays **LEFT** and the next capture **starts from it**. |
| red **NOT FOUND** | The grower is not in the FTF / OLD COORD reports, or fewer bales were found than you typed (the message says how many). Nothing is captured. |
| blue **ALREADY CAPTURED** | Everything delivered by this grower is already captured. |
| purple **ALREADY ENTERED** | The same creditor + grower + bales was already captured today - a grower is never repeated twice. |

When it says DONE, press **CAPTURE & SAVE** (oldest day first).  **Undo last capture** removes a mistake.

## 3. The buttons at the bottom

* **Export the 3 documents** - writes `STOP ORDERS DOC.xlsx`, `FTF report (2).xlsx` and `OLD COORDreport.xlsx`
  into `output` with **the same names as in `data`**:
  * STOP ORDERS: every captured line is highlighted **yellow**; two columns *CAPTURED (system)* and *LEFT (system)* are
    added. Part captured (7 brought, 2 captured): the line is yellow and LEFT (5) is orange.
  * FTF / OLD COORD: *CAPTURED STOP ORDERS* is completed (green = fully, orange = part), a *LEFT TO CAPTURE* column is
    added and every line with bales left is highlighted.
* **Build Excel dashboard** - `output\DASHBOARD.xlsx`.
* **Breakdown for this creditor** - `output\breakdowns\BREAKDOWN <creditor> - <coordinator>.xlsx` (summary, by grower,
  by day, every line, every stop order). **Breakdowns for ALL creditors** makes one for every creditor number.
* **Add documents...** - pick Excel files; they are copied into `data` (same names) and read straight away.
* **Open data folder / Open output folder / Reload files** - *Reload* re-reads whatever is in `data` now and lists
  the file it is using for each document.

### Adding new documents
The system recognises a document by **what is inside it** (not its name): STOP ORDERS sheets, FTF report sheets, OLD COORD
report sheets, collection records.  Drop a newer file into `data` (or use *Add documents...*) and press *Reload*;
**for each kind the newest file is used**.  Keep the old file name if you want the output to keep the same name.
The output name is always the data file's name.

## 4. The dashboard (`output\DASHBOARD.xlsx`)

* **DASHBOARD** - totals, **hessians vs paper**, **old vs new hessian**, the prices found on the stop orders,
  top 10 hanging growers, **province by week** (yellow *Show* cell: DELIVERED / CAPTURED / HANGING) and charts.
* **BY PROVINCE** - every province with totals and week-by-week tables (delivered, captured, hanging, overall).
* **PRICES** (the price list and every price found on the stop orders), **BY COORDINATOR** (with creditor #, province, hessian/paper $ and the hessians/paper counts from the collection
  records), **BY DAY**, **LEDGER** (one line per grower), **HANGING**, **EXCEPTIONS**, **NOTES**.

Weeks start on Monday.  A coordinator's **province** is taken from the collection records; any that are missing show as
UNASSIGNED - type them into `data\coordinator_provinces.csv` (they are listed on the EXCEPTIONS sheet).

## 5. How the numbers work

* **Delivered** = bales on the FTF / OLD COORD report lines.  **Captured** = the *CAPTURED STOP ORDERS* column plus
  what you capture in the form.  **Hanging (LEFT)** = delivered - captured, line by line.
* **Recovery $** = captured bales x price per bale.  Each bale is 1 hessian + 1 paper.
* **The price per bale is read from your stop orders**: AMOUNT divided by NO. OF BALES on the stop-order lines of the same
  grower and day (nothing is taken from the program settings). It is shown on the dashboard (*PRICES ON THE STOP ORDERS*)
  and on the **PRICES** sheet.
* **`data\prices.csv`** - one line per price change: `from_date, old hessian, new hessian, paper`. It tells the system which
  lines are **old** or **new** hessian (the price the amount is closest to) and gives the paper price, so each amount splits
  into hessian and paper. **When a price changes, add a line with the date it starts** (for example
  `01-05-2026,3.80,4.30,1.40`) and press Reload: days before that date keep their old price, nothing from the past changes.
* The **creditor number** identifies the coordinator (from the STOP ORDERS file).  If the grower is listed under another
  coordinator you get a warning, but the check still runs.
* Coordinator spellings (GARIKAI / GARIKAYI MAVHUNGA ...) are joined automatically; fix any mistake in
  `data\coordinator_aliases.csv`.
* Every capture is stored in `state\entries_log.csv` (it is not shown on the dashboard).  If you replace your files by the
  exported copies nothing is counted twice.  After adding new documents, Reload tells you if a saved capture no longer
  matches a line.

## 6. Things to know

* Lines made from the stop orders are marked *made from stop orders* on the DELIVERIES sheet and named in the dashboard
  heading, because their delivered bales are the stop-order bales until you confirm them with the receipts.
* An exported copy can be used as your new data file straight away (the system also works out simple formulas such as
  `=25+12`, which Python-saved files do not store results for). Do not run the export into the `data` folder.
* Hidden sheets, scratch `Sheet5`, and coordinator detail tabs (e.g. PATRICK MBEVE, ZVIITO) are ignored.
* The sheet date is read from the sheet name; MTRADE sheets use the date in their title.
* Lines that look wrong (bad grower number, captured > delivered, fractional bales) are listed on EXCEPTIONS.
* Terminal alternative: `python main.py cli`, or one-liners such as `python main.py capture 149 197332 24`,
  `python main.py breakdown 149`, `python main.py breakdown all`, `python main.py export`, `python main.py add "C:\path\file.xlsx"`.
* Needs Python 3.10+ and `openpyxl` only; the form uses tkinter (included with Python on Windows).
