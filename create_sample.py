
import openpyxl
import csv
from pathlib import Path

samples = Path("samples")
samples.mkdir(exist_ok=True)

headers = ["Name", "Email", "Phone"]

customers = [
    ["Ahmed", "ahmed@example.com", "123456"],
    ["Sara", "sara@example.com", "987654"],
    ["Ahmed", "ahmed@example.com", "123456"],
    ["Omar", "", "555555"],
    ["Khaled", "khaled-example.com", "111222"]
]

# Create Excel sample
workbook = openpyxl.Workbook()
sheet = workbook.active
sheet.title = "Customers"

sheet.append(headers)

for customer in customers:
    sheet.append(customer)

workbook.save(samples / "customers.xlsx")

# Create CSV sample
with open(
    samples / "customers.csv",
    "w",
    newline="",
    encoding="utf-8-sig"
) as file:
    writer = csv.writer(file)
    writer.writerow(headers)
    writer.writerows(customers)

print("Excel and CSV test files created successfully.")