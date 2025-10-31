# 📊 Excel Report Formatter with Total Column

Hi! This is a Python script I built to format Excel sales reports. It reads a raw `.xlsx` file, calculates totals, applies styling, and saves a clean version — perfect for business reporting, inventory tracking, or Fiverr delivery.

---

## 🔧 What It Does
- Reads Excel file (`before.xlsx`)
- Adds a `Total` column (`Quantity × Price`)
- Bolds header row
- Auto-adjusts column widths
- Saves formatted output as `formatted_sales.xlsx`

---

## 🛠️ Tools Used
- `pandas` for reading and writing Excel
- `openpyxl` for formatting headers and column widths

---

## 🚀 How to Run It
1. Make sure you have Python installed
2. Install the required libraries:
    pip install pandas openpyxl
  
3. Place your input file as `before.xlsx` in the same folder
4. Run the script:
    python excel_formatter.py
    
5. Check your folder for `formatted_sales.xlsx` — it’ll have totals and styling

---

## 📦 Sample Input

| Date       | Product   | Quantity | Price |
|------------|-----------|----------|-------|
| 2025-10-01 | Widget A  | 10       | 250   |
| 2025-10-01 | Widget B  | 5        | 400   |

---

## 📦 Sample Output

| Date       | Product   | Quantity | Price | Total |
|------------|-----------|----------|-------|-------|
| 2025-10-01 | Widget A  | 10       | 250   | 2500  |
| 2025-10-01 | Widget B  | 5        | 400   | 2000  |

---

## 🖼️ Script Output

Here’s a screenshot of the script running successfully:

![Formatted Excel Output](project_excelformatter_output.png)

---

## 📌 Use Cases
- Sales report formatting
- Inventory tracking
- Freelance automation gigs
- Business data cleanup