import csv
import re

from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.styles import Border, Side

# Folder setup
BASE_DIR = Path(__file__).resolve().parent

INPUT_FILE = BASE_DIR / "output" / "all_books.csv"
OUTPUT_FILE = BASE_DIR / "output" / "professional_report.xlsx"


def create_report():

    books = []

    # Read CSV
    with open(
        INPUT_FILE,
        "r",
        encoding="utf-8-sig",
        newline=""
    ) as file:

        reader = csv.DictReader(file)

        for row in reader:

            price = float(
                re.sub(r"[^\d.]", "", row["Price"])
            )

            if price < 30:

                books.append({
                    "Title": row["Title"],
                    "Price": price,
                    "Availability": row["Availability"],
                    "Rating": row["Rating"]
                })

    # Sort books
    books.sort(key=lambda x: x["Price"])

    # Statistics
    total_books = len(books)

    average_price = (
        sum(b["Price"] for b in books) / total_books
        if total_books else 0
    )

    cheapest = min(
        (b["Price"] for b in books),
        default=0
    )

    # Create workbook
    workbook = Workbook()

    # Sheet 1: Books
    sheet = workbook.active
    sheet.title = "Cheap Books"

    headers = [
        "Title",
        "Price",
        "Availability",
        "Rating"
    ]

    sheet.append(headers)

    for book in books:
        sheet.append([
            book["Title"],
            book["Price"],
            book["Availability"],
            book["Rating"]
        ])

    # Header styling
    for cell in sheet[1]:

        cell.fill = PatternFill(
            "solid",
            fgColor="1F4E78"
        )

        cell.font = Font(
            bold=True,
            color="FFFFFF",
            size=12
        )

        cell.alignment = Alignment(
            horizontal="center"
        )

    # Column widths
    sheet.column_dimensions["A"].width = 55
    sheet.column_dimensions["B"].width = 15
    sheet.column_dimensions["C"].width = 25
    sheet.column_dimensions["D"].width = 15

    # Currency format
    for row in range(2, sheet.max_row + 1):
        sheet.cell(row=row, column=2).number_format = (
            '£#,##0.00'
        )

    # Table features
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions
    sheet.sheet_view.showGridLines = False

    # Sheet 2: Summary
    summary = workbook.create_sheet("Summary")

    summary.append(["BOOK REPORT SUMMARY", "VALUE"])

    summary.append(["Total Filtered Books", total_books])
    summary.append(["Average Price", average_price])
    summary.append(["Cheapest Book Price", cheapest])

    # Summary styling
    for cell in summary[1]:

        cell.fill = PatternFill(
            "solid",
            fgColor="1F4E78"
        )

        cell.font = Font(
            bold=True,
            color="FFFFFF",
            size=12
        )

    summary.column_dimensions["A"].width = 30
    summary.column_dimensions["B"].width = 20

    summary["B3"].number_format = '£#,##0.00'
    summary["B4"].number_format = '£#,##0.00'

    summary.freeze_panes = "A2"
    summary.sheet_view.showGridLines = False

    # Save report
    workbook.save(OUTPUT_FILE)

    print("\n===== PROFESSIONAL REPORT =====")
    print("Filtered Books:", total_books)
    print("Average Price:", round(average_price, 2))
    print("Cheapest Price:", cheapest)
    print("Report Saved:", OUTPUT_FILE)
    print("Success!")


if __name__ == "__main__":

    try:
        create_report()

    except FileNotFoundError:
        print("Error: CSV File not found!")

    except Exception as error:
        print("Error:", error)
