# Automated Multi-Source ETL & Reporting Pipeline

> Demo project — I built this to show how I work. All sample data is fictional.

A Python script that pulls raw data from three sources, cleans it, saves it to a
database, and automatically builds an Excel report and a PDF report — with no
API keys, no paid services, and no accounts needed.

## What it does, in plain language

1. **Extract (get the data)**
   - **Open-Meteo API** — a free 7-day weather forecast for Eden, NC
     (https://api.open-meteo.com, no key needed)
   - **ExchangeRate-API** — free live US dollar exchange rates for EUR, GBP,
     CAD, MXN, JPY and AUD (https://api.exchangerate-api.com, no key needed)
   - **sample_input.csv** — messy local sales data, on purpose: blank rows,
     duplicate rows, mixed date formats (`2026-09-05` and `09/12/2026`),
     messy capital letters, and one missing price
2. **Transform (clean it)** — with pandas: removes blank rows and duplicates,
   trims spaces, standardises categories and dates, fills the missing price
   with the median price for that product, and recalculates
   Total = Quantity x Unit Price. Weather is converted from Celsius to
   Fahrenheit.
3. **Load (save it)** — cleaned data goes to SQLite (`pipeline.db`, tables
   `sales`, `weather`, `exchange_rates`) and to `cleaned_sales.csv`.
4. **Report (build the reports automatically)**
   - `sales_report.xlsx` — 4 sheets: Cleaned Sales, Weather, Exchange Rates,
     Summary, with formatted headers and money formatting
   - `report.pdf` — summary totals, a sales-by-category table, a bar chart,
     and the 7-day Eden weather forecast

If the internet is off, the two APIs fall back to sample data saved in
`main.py`, so the pipeline still runs end to end.

## Files

- `main.py` — the whole pipeline (extract, transform, load, report)
- `sample_input.csv` — the messy sales file it cleans (32 rows in)
- `requirements.txt` — pandas, requests, openpyxl, reportlab
- `README.md` — this file

Files the script creates when you run it:
`pipeline.db`, `cleaned_sales.csv`, `sales_report.xlsx`, `report.pdf`

## How to run it in PyCharm (on a Mac)

1. Open the `etl-reporting-pipeline` folder in PyCharm.
2. In the Terminal at the bottom, install the libraries:
   ```
   python3 -m pip install -r requirements.txt
   ```
   (Use the Terminal, not the green Run button, if PyCharm says
   "No interpreter".)
3. Run it:
   ```
   python3 main.py
   ```
4. Open `sales_report.xlsx` in Excel or Numbers (not in PyCharm) and
   open `report.pdf` to see the finished reports.

## What it found (example run, 6 Dec 2026)

- 32 messy CSV rows in → **27 clean sales rows** (2 blank rows and
  3 duplicates removed, 1 missing price filled in)
- **Total items sold: 86**
- **Total sales: $557.32**
- Sales by category: **Electronics $179.80, Office $167.59,
  Kitchen $159.93, Home $50.00**
- Best-selling product: **Pen Pack** (27 sold), then USB Cable and
  Notebook (16 each)
- Weather: 7 days for Eden, NC; exchange rates: 6 currencies
  (weather and exchange-rate numbers change every run, because they are
  live — if an API is ever unreachable that day, the script falls back
  to sample data saved in `main.py`, so it still runs end to end)

## Resume bullet

> Built an Automated Multi-Source ETL & Reporting Pipeline in Python with
> pandas and requests: pulls live data from two free public APIs (weather and
> exchange rates) plus a messy local CSV, cleans it (removes blanks and
> duplicates, standardises dates and categories, fills missing values),
> loads it into SQLite, and automatically generates a formatted multi-sheet
> Excel report and a PDF report with totals, summary tables and a bar chart.
