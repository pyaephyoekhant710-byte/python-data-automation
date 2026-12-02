import csv
import re
from pathlib import Path
from openpyxl import Workbook

BASE_DIR = Path(__file__).resolve().parent

INPUT_FILE = BASE_DIR / "output" / "all_books.csv"
OUTPUT_FILE = BASE_DIR / "output" / "cheap_books.xlsx"

books = []

with open(
    INPUT_FILE,
    "r",
    encoding="utf-8-sig",
    newline=""
) as file:

    reader = csv.DictReader(file)

    for row in reader:

        raw_price = row["Price"]

        price = float(
            re.sub(r"[^\d.]", "", raw_price)
        )

        row["Price"] = price

        if price < 30:
            books.append(row)

# Sort by price
books.sort(key=lambda book: book["Price"])

# Average price
average_price = (
    sum(book["Price"] for book in books) / len(books)
    if books else 0
)

# Create Excel
workbook = Workbook()
sheet = workbook.active
sheet.title = "Cheap Books"

sheet.append([
    "Title",
    "Price",
    "Availability",
    "Rating"
])

for book in books:
    sheet.append([
        book["Title"],
        book["Price"],
        book["Availability"],
        book["Rating"]
    ])

workbook.save(OUTPUT_FILE)

print("===== REPORT COMPLETED =====")
print("Total Filtered Books:", len(books))
print("Average Price:", round(average_price, 2))
print("Excel File:", OUTPUT_FILE)
print("Success!")
