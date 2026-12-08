"""
Automated Multi-Source ETL & Reporting Pipeline
================================================
A beginner-friendly ETL pipeline in plain Python.

What it does, in 4 steps:
  1. EXTRACT - pulls raw data from 3 sources:
       a) Open-Meteo API - 7-day weather forecast for Eden, NC
          (free, no API key needed)
       b) ExchangeRate-API - live US dollar exchange rates
          (free, no API key needed)
       c) sample_input.csv - messy local sales data
  2. TRANSFORM - cleans the sales data with pandas:
       removes blank rows and duplicates, trims spaces,
       standardises categories and dates, fills in a missing
       price, and recalculates Total = Quantity x Unit Price.
       Weather temperatures are converted from C to F.
  3. LOAD - saves the cleaned data to SQLite (pipeline.db)
       and to cleaned_sales.csv.
  4. REPORT - automatically builds two reports:
       sales_report.xlsx (openpyxl, 4 sheets, totals, formatting)
       report.pdf (reportlab, totals, summary tables, bar chart)

Run it with:  python3 main.py
No API keys, no paid services, no accounts needed.
If the internet is off, the APIs fall back to the sample
weather / exchange-rate data saved in this file, so the
pipeline still runs end to end.
"""

import sqlite3
from datetime import date

import pandas as pd
import requests
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.graphics.charts.barcharts import VerticalBarChart
from reportlab.graphics.shapes import Drawing
from reportlab.platypus import (
    Paragraph,
    SimpleDocTemplate,
    Spacer,
    Table,
    TableStyle,
)

# ------------------------------------------------------------------
# Settings
# ------------------------------------------------------------------
EDEN_LAT = 36.49
EDEN_LON = -79.77
WEATHER_URL = (
    "https://api.open-meteo.com/v1/forecast"
    f"?latitude={EDEN_LAT}&longitude={EDEN_LON}"
    "&daily=temperature_2m_max,temperature_2m_min,precipitation_sum"
    "&timezone=America%2FNew_York&forecast_days=7"
)
RATES_URL = "https://api.exchangerate-api.com/v4/latest/USD"
RATES_TO_KEEP = ["EUR", "GBP", "CAD", "MXN", "JPY", "AUD"]

# Fallback data, used only if the APIs cannot be reached.
FALLBACK_WEATHER = [
    ("2026-12-06", 19.7, 8.8, 59.50),
    ("2026-12-07", 18.7, 4.3, 2.50),
    ("2026-12-08", 9.5, 0.9, 0.00),
    ("2026-12-09", 11.9, 4.5, 0.00),
    ("2026-12-10", 8.5, 6.0, 7.00),
    ("2026-12-11", 9.9, 3.4, 0.10),
    ("2026-12-12", 13.9, 2.3, 0.00),
]
FALLBACK_RATES = {"EUR": 0.86, "GBP": 0.74, "CAD": 1.39,
                  "MXN": 18.20, "JPY": 155.00, "AUD": 1.52}


# ------------------------------------------------------------------
# 1. EXTRACT
# ------------------------------------------------------------------
def fetch_weather():
    """Get the 7-day forecast for Eden, NC from Open-Meteo."""
    try:
        data = requests.get(WEATHER_URL, timeout=15).json()
        daily = data["daily"]
        rows = []
        for day, hi_c, lo_c, rain in zip(
            daily["time"],
            daily["temperature_2m_max"],
            daily["temperature_2m_min"],
            daily["precipitation_sum"],
        ):
            # Convert Celsius to Fahrenheit.
            rows.append({
                "date": day,
                "high_f": round(hi_c * 9 / 5 + 32, 1),
                "low_f": round(lo_c * 9 / 5 + 32, 1),
                "precipitation_mm": rain,
            })
        print(f"Weather API: got {len(rows)} days for Eden, NC")
        return pd.DataFrame(rows)
    except Exception as error:  # offline? use the fallback data
        print(f"Weather API failed ({error}) - using fallback data")
        rows = [
            {"date": d, "high_f": round(hi * 9 / 5 + 32, 1),
             "low_f": round(lo * 9 / 5 + 32, 1),
             "precipitation_mm": rain}
            for d, hi, lo, rain in FALLBACK_WEATHER
        ]
        return pd.DataFrame(rows)


def fetch_exchange_rates():
    """Get live USD exchange rates from ExchangeRate-API."""
    try:
        data = requests.get(RATES_URL, timeout=15).json()
        rates = data["rates"]
        rows = [
            {"currency": code, "rate_per_usd": round(float(rates[code]), 4),
             "as_of": data.get("date", "")}
            for code in RATES_TO_KEEP
        ]
        print(f"Exchange-rate API: got {len(rows)} currencies")
        return pd.DataFrame(rows)
    except Exception as error:
        print(f"Exchange-rate API failed ({error}) - using fallback data")
        return pd.DataFrame([
            {"currency": code, "rate_per_usd": rate, "as_of": "fallback"}
            for code, rate in FALLBACK_RATES.items()
        ])


def load_sales_csv(path="sample_input.csv"):
    """Read the messy local sales file, exactly as it is."""
    raw = pd.read_csv(path)
    print(f"CSV: read {len(raw)} rows from {path}")
    return raw


# ------------------------------------------------------------------
# 2. TRANSFORM
# ------------------------------------------------------------------
def clean_sales(raw):
    """Clean the messy sales data and return a tidy DataFrame."""
    rows_in = len(raw)
    df = raw.copy()

    # 1. Drop rows with no product at all (blank rows).
    df = df.dropna(subset=["Product"])
    df = df[df["Product"].astype(str).str.strip() != ""]

    # 2. Trim spaces and tidy up the text columns.
    for col in ["Product", "Category", "Customer"]:
        df[col] = df[col].astype(str).str.strip()
    df["Product"] = df["Product"].str.strip()
    df["Category"] = df["Category"].str.strip().str.title()
    df["Customer"] = df["Customer"].str.strip().str.title()

    # 3. Standardise the dates - the file mixes 2026-09-05 and
    #    09/12/2026, so tell pandas the format is mixed, otherwise
    #    it guesses one format from the first rows and drops the rest.
    df["Sale Date"] = pd.to_datetime(df["Sale Date"], format="mixed",
                                     errors="coerce")
    df = df.dropna(subset=["Sale Date"])

    # 4. Numbers: quantity and price must be numbers.
    df["Quantity"] = pd.to_numeric(df["Quantity"], errors="coerce")
    df["Unit Price"] = pd.to_numeric(df["Unit Price"], errors="coerce")
    df = df.dropna(subset=["Quantity"])

    # 5. One row has a missing price. Fill it with the median
    #    price for that product, so no sale is lost.
    df["Unit Price"] = df.groupby("Product")["Unit Price"].transform(
        lambda s: s.fillna(s.median())
    )

    # 6. Recalculate the total - never trust the file's maths.
    df["Total"] = (df["Quantity"] * df["Unit Price"]).round(2)

    # 7. Remove exact duplicates (same product, date, customer,
    #    quantity and price), then sort by date.
    before_dupes = len(df)
    df = df.drop_duplicates(
        subset=["Product", "Category", "Quantity", "Unit Price",
                "Sale Date", "Customer"]
    )
    dupes_removed = before_dupes - len(df)
    df = df.sort_values("Sale Date").reset_index(drop=True)

    print(f"Cleaned sales: {rows_in} rows in -> {len(df)} clean rows "
          f"({dupes_removed} duplicates removed)")
    return df


# ------------------------------------------------------------------
# 3. LOAD
# ------------------------------------------------------------------
def save_to_sqlite(sales, weather, rates, db_path="pipeline.db"):
    """Save all three cleaned tables to SQLite."""
    with sqlite3.connect(db_path) as conn:
        sales.to_sql("sales", conn, if_exists="replace", index=False)
        weather.to_sql("weather", conn, if_exists="replace", index=False)
        rates.to_sql("exchange_rates", conn, if_exists="replace",
                     index=False)
    print(f"SQLite: saved {len(sales)} sales, {len(weather)} weather "
          f"days, {len(rates)} exchange rates to {db_path}")


# ------------------------------------------------------------------
# 4a. REPORT - Excel
# ------------------------------------------------------------------
HEADER_FILL = PatternFill("solid", fgColor="4472C4")
HEADER_FONT = Font(bold=True, color="FFFFFF")
MONEY = '"$"#,##0.00'


def _format_sheet(ws, money_cols=()):
    """Bold blue header row, money formatting, sized columns."""
    for cell in ws[1]:
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
    for col in money_cols:
        for cell in ws[col]:
            if cell.row > 1:
                cell.number_format = MONEY
    for col in ws.columns:
        width = max(len(str(c.value)) if c.value is not None else 0
                    for c in col) + 3
        ws.column_dimensions[get_column_letter(col[0].column)].width = width


def build_excel_report(sales, weather, rates, summary, path="sales_report.xlsx"):
    """Multi-sheet Excel report with totals and formatting."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Cleaned Sales"
    ws.append(list(sales.columns))
    for row in sales.itertuples(index=False):
        ws.append(list(row))
    _format_sheet(ws, money_cols=["D", "E"])

    ws2 = wb.create_sheet("Weather")
    ws2.append(list(weather.columns))
    for row in weather.itertuples(index=False):
        ws2.append(list(row))
    _format_sheet(ws2)

    ws3 = wb.create_sheet("Exchange Rates")
    ws3.append(list(rates.columns))
    for row in rates.itertuples(index=False):
        ws3.append(list(row))
    _format_sheet(ws3)

    ws4 = wb.create_sheet("Summary")
    ws4.append(["Metric", "Value"])
    for key, value in summary.items():
        ws4.append([key, value])
    _format_sheet(ws4)

    wb.save(path)
    print(f"Excel: wrote {path}")


# ------------------------------------------------------------------
# 4b. REPORT - PDF
# ------------------------------------------------------------------
def build_pdf_report(sales, weather, summary, by_category, path="report.pdf"):
    """Formatted PDF report with totals, tables and a bar chart."""
    doc = SimpleDocTemplate(path, pagesize=A4)
    styles = getSampleStyleSheet()
    story = []
    story.append(Paragraph("Sales & Weather Report", styles["Title"]))
    story.append(Paragraph(
        f"Automated ETL pipeline - run on {date.today()} - "
        "sources: Open-Meteo API, ExchangeRate-API, sample_input.csv",
        styles["Normal"]))
    story.append(Spacer(1, 12))

    story.append(Paragraph("Summary", styles["Heading2"]))
    table_data = [["Metric", "Value"]] + [
        [key, str(value)] for key, value in summary.items()
    ]
    table = Table(table_data, colWidths=[260, 200])
    table.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#4472C4")),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("GRID", (0, 0), (-1, -1), 0.5, colors.grey),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1),
         [colors.white, colors.HexColor("#D9E2F3")]),
    ]))
    story.append(table)
    story.append(Spacer(1, 12))

    story.append(Paragraph("Sales by Category", styles["Heading2"]))
    cat_data = [["Category", "Items Sold", "Total Sales"]] + [
        [row["Category"], int(row["Quantity"]), f"${row['Total']:.2f}"]
        for _, row in by_category.iterrows()
    ]
    cat_table = Table(cat_data, colWidths=[160, 140, 160])
    cat_table.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#4472C4")),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("GRID", (0, 0), (-1, -1), 0.5, colors.grey),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1),
         [colors.white, colors.HexColor("#D9E2F3")]),
    ]))
    story.append(cat_table)
    story.append(Spacer(1, 12))

    # Bar chart: total sales by category.
    story.append(Paragraph("Chart: Total Sales by Category", styles["Heading2"]))
    drawing = Drawing(400, 200)
    chart = VerticalBarChart()
    chart.x = 50
    chart.y = 30
    chart.height = 150
    chart.width = 300
    chart.data = [list(by_category["Total"])]
    chart.categoryAxis.categoryNames = list(by_category["Category"])
    chart.valueAxis.valueMin = 0
    chart.bars[0].fillColor = colors.HexColor("#4472C4")
    drawing.add(chart)
    story.append(drawing)
    story.append(Spacer(1, 12))

    story.append(Paragraph("7-Day Weather Forecast - Eden, NC", styles["Heading2"]))
    weather_data = [["Date", "High (F)", "Low (F)", "Rain (mm)"]] + [
        [str(row["date"]), row["high_f"], row["low_f"],
         row["precipitation_mm"]]
        for _, row in weather.iterrows()
    ]
    weather_table = Table(weather_data, colWidths=[120, 100, 100, 140])
    weather_table.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#4472C4")),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("GRID", (0, 0), (-1, -1), 0.5, colors.grey),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1),
         [colors.white, colors.HexColor("#D9E2F3")]),
    ]))
    story.append(weather_table)

    doc.build(story)
    print(f"PDF: wrote {path}")


# ------------------------------------------------------------------
# Main pipeline
# ------------------------------------------------------------------
def main():
    print("=== ETL Pipeline: Extract ===")
    weather = fetch_weather()
    rates = fetch_exchange_rates()
    raw_sales = load_sales_csv()

    print("=== ETL Pipeline: Transform ===")
    sales = clean_sales(raw_sales)

    # Summary numbers, used by both reports.
    by_category = (
        sales.groupby("Category")
        .agg(Quantity=("Quantity", "sum"), Total=("Total", "sum"))
        .reset_index()
        .sort_values("Total", ascending=False)
    )
    summary = {
        "Clean sales rows": int(len(sales)),
        "Total items sold": int(sales["Quantity"].sum()),
        "Total sales": f"${sales['Total'].sum():.2f}",
        "Best-selling category": str(by_category.iloc[0]["Category"]),
        "Best-selling product": str(
            sales.groupby("Product")["Quantity"].sum().idxmax()),
        "Weather days (Eden, NC)": int(len(weather)),
        "Warmest day (F)": float(weather["high_f"].max()),
        "Total rain forecast (mm)": float(weather["precipitation_mm"].sum()),
        "Currencies tracked (USD)": int(len(rates)),
    }
    print("Summary:", summary)

    print("=== ETL Pipeline: Load ===")
    sales.to_csv("cleaned_sales.csv", index=False)
    print("CSV: wrote cleaned_sales.csv")
    save_to_sqlite(sales, weather, rates)

    print("=== ETL Pipeline: Report ===")
    build_excel_report(sales, weather, rates, summary)
    build_pdf_report(sales, weather, summary, by_category)

    print("=== Done ===")
    print(f"Total sales: ${sales['Total'].sum():.2f} "
          f"from {len(sales)} clean sales rows.")


if __name__ == "__main__":
    main()
