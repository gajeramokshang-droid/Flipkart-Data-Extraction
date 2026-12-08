# Flipkart Electronics Price Tracker

This script collects product prices from Flipkart search results for
`Electronics`, tracks changes between successful runs, writes an Excel report,
and emails the report through Gmail.

## What it tracks

The script checks the first 10 pages of Flipkart search results for
`Electronics`. It includes all brands appearing in those results, but does not
cover Flipkart's entire Electronics catalog.

The **Current Products** worksheet includes:

- Product ID, product name, and search category
- Selling price, MRP, and Flipkart's displayed discount (when shown)
- Price change in INR compared with the previous saved run
- Listing availability, product URL, and scrape date

The **Price Changes** worksheet lists products whose selling price or MRP
changed since the previous successful run.

Price change is calculated as the current selling price minus the previous
selling price for the same Product ID. Positive values mean an increase;
negative values mean a decrease. The first successful run creates the
baseline, so its price-change values are blank. New products also have no
previous price to compare.

Availability is a `Yes`/`No` status inferred from text on the listing card; it
is not a count of product variants.

## Requirements

- Python 3.10 or later
- Playwright, pandas, and openpyxl
- Chromium installed for Playwright
- A Gmail account configured to send the report

Install the Python dependencies and browser:

```powershell
python -m pip install pandas openpyxl playwright
python -m playwright install chromium
```

## Email configuration

Set these Windows **user** environment variables before running the script:

- `BOAT_GMAIL_ADDRESS`: Gmail address used to send the report
- `BOAT_GMAIL_APP_PASSWORD`: Gmail app password
- `BOAT_REPORT_TO`: email address that receives the report

Use a Gmail app password, not your regular account password. Keep these values
out of source files and do not commit them.

## Run

From the project directory:

```powershell
python flipkart.py
```

The script saves `Flipkart_Daily_Price_Report_YYYY-MM-DD.xlsx` and
`flipkart_price_history.csv` beside `flipkart.py`. The history CSV is used as
the comparison baseline; moving or removing it causes the next successful run
to establish a new baseline.

If the daily workbook is locked by another program, the script saves a
timestamped copy instead and attaches that copy to the email.

## Daily scheduling

To run it automatically, configure Windows Task Scheduler to run `flipkart.py`
daily at 8:00 AM. Ensure the task uses the Python installation with the
requirements above and has the project directory as its working directory.
The computer must be awake and the configured Windows account available for
the task to run. For an interactive task, that account must be signed in.

## Limitations

Flipkart may change its page layout or limit access, which can prevent product
details from being read. The script reports an error if it cannot extract
products; it does not collect every product on Flipkart.
