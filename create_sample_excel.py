import openpyxl

# Create a new workbook and select active sheet
wb = openpyxl.Workbook()
sheet = wb.active

# Add some sample data to Column A and Column B
data = [
    (10, 5),
    (20, 3),
    (15, 4),
    (7, 8),
    (100, 2)
]

for row, (val_a, val_b) in enumerate(data, start=1):
    sheet.cell(row=row, column=1).value = val_a
    sheet.cell(row=row, column=2).value = val_b

# Save the workbook
file_path = 'c:\\paythonexe\\test_data.xlsx'
wb.save(file_path)
print(f"Sample Excel file created at {file_path}")
