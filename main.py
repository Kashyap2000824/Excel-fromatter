import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font

df = pd.read_excel("before.xlsx")
df.columns = df.columns.str.strip()
df["Total"] = df["Quantity"] * df["Price"]
df.to_excel("formatted_sales.xlsx", index=False)

wb = load_workbook("formatted_sales.xlsx")
ws = wb.active

for cell in ws[1]:
    cell.font = Font(bold=True)

for col in ws.columns:
    max_length = max(len(str(cell.value)) if cell.value else 0 for cell in col)
    ws.column_dimensions[col[0].column_letter].width = max_length + 2

wb.save("formatted_sales.xlsx")
print("Excel file formatted and saved as formatted_sales.xlsx")