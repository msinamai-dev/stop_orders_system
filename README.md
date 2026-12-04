Stop Orders Management System

A desktop application for managing stop orders, recording bale collections, tracking outstanding balances, and generating Excel reports for FTF and OLD COORD operations.

The system provides a central workflow for processing collections, monitoring recoveries, and analysing outstanding bales by creditor, coordinator, province, and week.

Features

- Stop Order Processing – Import and manage daily stop-order records.
- Collection Tracking – Record bale collections and maintain outstanding balances.
- Capture Validation – Check available bales before processing a collection.
- Coordinator Management – Automatically classify coordinators into FTF and OLD COORD reporting groups.
- Excel Reporting – Export updated operational reports and creditor breakdowns.
- Analytics Dashboard – Monitor captured, outstanding, and recovered bales across provinces and reporting periods.
- Price Management – Track hessian and paper prices, including historical price changes.
- Data Validation – Identify inconsistencies, missing information, and duplicate capture attempts.
- Audit Trail – Maintain a record of collection transactions and support corrections through undo functionality.

Technology Stack

- Python 3.10+
- Tkinter
- OpenPyXL
- Microsoft Excel-compatible workbooks
- CSV-based configuration and transaction records

Installation

Requirements

- Windows
- Python 3.10 or later
- Visual Studio Code (recommended)

Setup

1. Clone the repository:
   
   git clone <repository-url>
cd stop_orders_system

2. Create a virtual environment:
   
   python -m venv .venv

3. Activate the environment:
   
   .venv\Scripts\activate

4. Install dependencies:
   
   pip install -r requirements.txt

5. Launch the application:
   
   python main.py

Alternatively, open the project in VS Code and run it using the configured launch profile.

Application Workflow

1. Import Stop Orders

Add the latest stop-order workbook to the "data" directory or import it through the application.

Daily records are identified using worksheet dates. The application reads the available reports and identifies the relevant coordinators and collection records.

When a reporting date is missing from the FTF or OLD COORD workbooks, the system can create the corresponding worksheet using the existing report layout.

Coordinator classification is maintained through:

"data/coordinator_channels.csv"

Example:

NAME,CHANNEL
Coordinator A,FTF
Coordinator B,OLD

2. Validate Collections

After receiving collection receipts, enter:

- Creditor number
- Grower number
- Number of bales collected

The system checks collection availability across the reporting history.

Status| Description
DONE| The requested collection can be fully captured.
PARTIAL| Some bales are available, with the remainder staying outstanding.
NOT FOUND| The requested collection cannot be validated.
ALREADY CAPTURED| The grower's available bales have already been captured.
DUPLICATE| The same collection has already been entered for the day.

Collections are processed against the oldest outstanding records first.

The application also supports undoing the most recent capture.

3. Export Reports

The export function generates updated copies of the source workbooks in the "output" directory.

The exported reports include:

- Updated capture totals
- Outstanding bale balances
- Collection status highlighting
- Additional system tracking columns
- Automatically generated daily worksheets

Original files stored in "data" remain unchanged.

4. Generate Creditor Breakdowns

The system generates detailed Excel breakdowns for individual creditors or all creditors.

Each breakdown contains:

- Summary
- Grower-level details
- Daily collection records
- Transaction history
- Stop-order information

Files are stored in:

"output/breakdowns/"

5. Build the Analytics Dashboard

The dashboard provides operational and financial insights into collection activity.

Worksheet| Description
DASHBOARD| Key metrics, charts, recovery totals, and outstanding collections
BY PROVINCE| Provincial summaries and weekly comparisons
PRICES| Historical pricing and prices extracted from stop orders
BY COORDINATOR| Creditor, coordinator, province, pricing, and collection details
BY DAY| Daily collection performance
LEDGER| Grower-level collection balances
HANGING| Outstanding collections
EXCEPTIONS| Data validation issues and missing information
NOTES| Supporting reporting information

Dashboard Metrics

The dashboard tracks:

- Delivered bales
- Captured bales
- Outstanding bales
- Recovery amounts
- Hessian and paper breakdowns
- Old and new hessian classifications
- Provincial collection performance
- Weekly capture trends
- Top outstanding growers

Weekly reporting begins on Monday.

The dashboard supports filtering provincial weekly results by delivered, captured, or outstanding bales.

Pricing and Recovery Calculations

Recovery amounts are calculated using the prices identified from the stop-order records.

Delivered bales

Total bales recorded in the FTF and OLD COORD reports.

Captured bales

Previously captured quantities plus collections processed through the application.

Outstanding bales

Delivered quantities less captured quantities, calculated at record level.

Recovery amount

Captured bales multiplied by the applicable price per bale.

Each bale represents one hessian and one paper component.

Historical pricing is maintained through:

"data/prices.csv"

Example:

from_date,old_hessian,new_hessian,paper
01-01-2026,3.80,4.30,1.40

Price changes are applied according to their effective dates, preserving historical pricing for earlier records.

Configuration

The application supports several CSV configuration files.

File| Purpose
"coordinator_channels.csv"| Assign coordinators to reporting channels
"coordinator_provinces.csv"| Maintain coordinator province information
"coordinator_aliases.csv"| Standardise coordinator names
"prices.csv"| Configure effective pricing periods

Missing coordinator provinces and other data inconsistencies are reported through the dashboard's exception sheet.

Data Management

The application separates source data, generated reports, and persistent transaction records.

stop_orders_system/
├── data/
│   ├── STOP ORDERS DOC.xlsx
│   ├── FTF report.xlsx
│   ├── OLD COORD report.xlsx
│   ├── coordinator_channels.csv
│   ├── coordinator_provinces.csv
│   ├── coordinator_aliases.csv
│   └── prices.csv
├── output/
│   ├── DASHBOARD.xlsx
│   └── breakdowns/
├── state/
│   └── entries_log.csv
├── main.py
├── requirements.txt
└── README.md

The original source documents are preserved. Exported workbooks are generated separately, reducing the risk of accidental changes to source records.

Capture history is maintained independently, allowing the system to identify previously processed transactions and flag discrepancies when updated source documents are loaded.

Command-Line Interface

The application supports command-line operations for common tasks.

python main.py cli

Capture collections:

python main.py capture 149 197332 24

Generate a creditor breakdown:

python main.py breakdown 149

Generate breakdowns for all creditors:

python main.py breakdown all

Export reports:

python main.py export

Import a document:

python main.py add "C:\path\file.xlsx"

Data Validation

The application identifies potential reporting issues, including:

- Invalid grower numbers
- Captured quantities exceeding delivered quantities
- Fractional bale quantities
- Missing coordinator province assignments
- Duplicate captures
- Transactions that no longer match updated source records

These issues are listed in the dashboard's EXCEPTIONS worksheet.

Safety and Integrity

- Original source documents are not modified during processing.
- Exported workbooks are generated in a separate output directory.
- Capture records are maintained in a persistent transaction log.
- Previously captured collections are checked to prevent duplicate processing.
- Historical pricing is retained through effective-date configuration.

Usage

1. Import the latest stop-order and reporting documents.
2. Reload the source files.
3. Validate and capture collections.
4. Export the updated operational reports.
5. Generate creditor breakdowns when required.
6. Build the dashboard to review performance and outstanding balances.

