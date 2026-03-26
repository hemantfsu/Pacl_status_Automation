#!/usr/bin/env python3
"""Create a sample Excel file with test certificate numbers."""
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment

wb = Workbook()
ws = wb.active
ws.title = "Certificates"

# Header
ws.cell(row=1, column=1, value="Certificate Number")
ws.cell(row=1, column=1).font = Font(bold=True, size=12)

# Sample certificate numbers (these are test values)
test_certs = [
    "1234567890",
    "9876543210",
    "1111111111",
]

for i, cert in enumerate(test_certs, 2):
    ws.cell(row=i, column=1, value=cert)

ws.column_dimensions["A"].width = 25

output_path = "sample.xlsx"
wb.save(output_path)
print(f"Created {output_path} with {len(test_certs)} test certificate numbers.")
