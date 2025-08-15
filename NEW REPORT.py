# --------------------------------------------
# AUTO-INSTALL MISSING PACKAGES
# --------------------------------------------
import sys
import subprocess
import importlib
import os

required = {
    'pandas': 'pandas',
    'pyodbc': 'pyodbc',
    'openpyxl': 'openpyxl',
    'xlrd': 'xlrd'
}

for pkg, mod in required.items():
    try:
        importlib.import_module(mod)
    except ImportError:
        print(f"Installing {pkg}...")
        subprocess.check_call([sys.executable, "-m", "pip", "install", pkg])

# --------------------------------------------
# ACTUAL SCRIPT STARTS HERE
# --------------------------------------------
import pandas as pd
import pyodbc
import openpyxl
import datetime
import dateutil.relativedelta
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from datetime import datetime, timedelta
from openpyxl.styles import PatternFill, Border, Side, Alignment, Font
from dateutil.relativedelta import relativedelta

# Step 1: Create safe output directory
safe_output_dir = r"FILE_PATH"
os.makedirs(safe_output_dir, exist_ok=True)

# Get the previous month
last_month = datetime.now() - relativedelta(months=1)
timestamp = last_month.strftime("%b_%y").upper()  # e.g., JUL_25

output_filename = f"Product_Report_{timestamp}.xlsx"
output_file = os.path.join(safe_output_dir, output_filename)


# Step 3: Set path for existing NAME3 file
existing_NAME3_file = r'FILE_PATH'

# Create safe output directory
#safe_output_dir = r"C:\\Product_excel_files"
#os.makedirs(safe_output_dir, exist_ok=True)

#existing_NAME3_file = r'C:\Users\kyere.ramankona\OneDrive - cbg.com.gh\Desktop\Fees_by_Product.xlsx'
#output_file = os.path.join(safe_output_dir, 'C:\Product_excel_files\Product_Report.xlsx')

# Check if output file is locked
if os.path.exists(output_file):
    try:
        os.rename(output_file, output_file)  # test if locked
    except PermissionError:
        print("❌ Output file is locked or in use. Please close any app using it.")
        sys.exit()
    os.remove(output_file)  # delete file before overwriting

# Database connection
# CON CONNECTION TO DB

# Fetch data
df_branch = pd.read_sql("PROCEDURE 1", conn)
df_prods = pd.read_sql("EXEC PROCEDURE 2", conn)
df_NAME3 = pd.read_excel(existing_NAME3_file, sheet_name="----", engine="openpyxl")
df_pb = pd.read_sql("EXEC PROCEDURE 3", conn)

# Export to Excel
with pd.ExcelWriter(output_file, engine="openpyxl") as writer:
    df_branch.to_excel(writer, sheet_name="NAME1", index=False)
    df_prods.to_excel(writer, sheet_name="NAME2", index=False)
    df_NAME3.to_excel(writer, sheet_name="NAME3", index=False)
    df_pb.to_excel(writer, sheet_name="NAME4", index=False)

# Begin formatting logic
wb = load_workbook(output_file)
ws = wb["T"]

# Rename VAR headers to VARIANCE
var_columns = []
for cell in ws[2]:
    if isinstance(cell.value, str) and 'VAR (MAY-APR)' in cell.value.lower():
        cell.value = "VARIANCE"
        var_columns.append(cell.column)

# Insert dynamic headers before NAME3 columns

# Get current date and subtract one month safely
today = datetime.today()
first_of_this_month = today.replace(day=1)
last_month = first_of_this_month - timedelta(days=1)
current_header = last_month.strftime('%b').upper() + ' - ' + last_month.strftime('%Y')

NAME3_col_indices = [
    cell.column for cell in ws[2] if cell.value and 'NAME3' in str(cell.value).lower()
]
if len(NAME3_col_indices) != 3:
    raise ValueError(f"Expected exactly 3 'NAME3' columns, found {len(NAME3_col_indices)}.")

for col_idx in reversed(NAME3_col_indices):
    ws.insert_cols(col_idx)
    ws.cell(row=2, column=col_idx, value=current_header)


# Perform lookups
max_row = ws.max_row
lookup_key = [ws.cell(row=row, column=1).value for row in range(3, max_row + 1)]
df_prods = pd.read_excel(output_file, sheet_name="Product")
grouped_k = df_prods.groupby(df_prods.columns[1]).agg({df_prods.columns[10]: 'first'})
grouped_g = df_prods.groupby(df_prods.columns[1]).agg({df_prods.columns[6]: 'first'})
grouped_o = df_prods.groupby(df_prods.columns[1]).agg({df_prods.columns[14]: 'first'})
res_k = [grouped_k[df_prods.columns[10]].get(val) for val in lookup_key]
res_g = [grouped_g[df_prods.columns[6]].get(val) for val in lookup_key]
res_o = [grouped_o[df_prods.columns[14]].get(val) for val in lookup_key]
for i, val in enumerate(res_k, start=3):
    ws.cell(row=i, column=NAME3_col_indices[0], value=val)
for i, val in enumerate(res_g, start=3):
    ws.cell(row=i, column=NAME3_col_indices[1] + 1, value=val)
for i, val in enumerate(res_o, start=3):
    ws.cell(row=i, column=NAME3_col_indices[2] + 2, value=val)

# Clear first row
for cell in ws[1]:
    cell.value = None

# Merge and label headers
def merge_header(start_col, end_col, label):
    start = get_column_letter(start_col) + "1"
    end = get_column_letter(end_col) + "1"
    ws.merge_cells(f"{start}:{end}")
    cell = ws[start]
    cell.value = label
    cell.alignment = Alignment(horizontal="center", vertical="center")

merge_header(1, NAME3_col_indices[0] + 2, "C1")
merge_header(NAME3_col_indices[0] + 3, NAME3_col_indices[1] + 3, "C2")
merge_header(NAME3_col_indices[1] + 4, ws.max_column, "C3")

# Rename all VAR to VARIANCE and calculate differences
var_cols = []
for cell in ws[2]:
    if isinstance(cell.value, str) and 'var' in cell.value.lower():
        cell.value = "VARIANCE"
        var_cols.append(cell.column)
for col in var_cols:
    inserted_col = col - 2
    prev_col = col - 3
    for row in range(3, ws.max_row + 1):
        new_val = ws.cell(row=row, column=inserted_col).value
        old_val = ws.cell(row=row, column=prev_col).value
        ws.cell(row=row, column=col).value = (new_val - old_val) if isinstance(new_val, (int, float)) and isinstance(old_val, (int, float)) else 0

#_____CLEARING EVERYTHING IN THE SUM ROW_______#
for row in range(1, ws.max_row + 1):
    if ws.cell(row=row, column=1).value == "SUM":
        for col in range(1, ws.max_column + 1):
            ws.cell(row=row, column=col).value = None
        break  # Stop after clearing the first "SUM" row

# Add SUM row
sum_row = ws.max_row + 1
ws.cell(row=sum_row, column=1).value = "SUM"
for col in range(2, ws.max_column + 1):
    if isinstance(ws.cell(row=2, column=col).value, str) and 'NAME3' in ws.cell(row=2, column=col).value.lower():
        continue
    ws.cell(row=sum_row, column=col).value = sum(
        ws.cell(row=row, column=col).value or 0 for row in range(3, sum_row)
        if isinstance(ws.cell(row=row, column=col).value, (int, float))
    )

# Auto-fit columns
for sheet in wb.worksheets:
    for col_cells in sheet.columns:
        max_len = max((len(str(cell.value)) for cell in col_cells if cell.value and cell.coordinate not in sheet.merged_cells), default=0)
        col_letter = get_column_letter(col_cells[0].column)
        sheet.column_dimensions[col_letter].width = (max_len + 2) * 1.2

# Format PRODUCTS sheet
ws_products = wb["Product"]
ws_products.insert_rows(1)
headers = [
    ("A", "D", "C1"),
    ("E", "H", "C2"),
    ("I", "L", "C3"),
    ("M", "P", "C4")
]
for start, end, label in headers:
    ws_products.merge_cells(f"{start}1:{end}1")
    top_left = f"{start}1"
    cell = ws_products[top_left]
    cell.value = label
    cell.alignment = Alignment(horizontal="center", vertical="center")
    cell.font = Font(bold=True)


# Format BRANCH sheet
ws_products = wb["Branch"]
ws_products.insert_rows(1)
headers = [
    ("A", "B", "C1"),
    ("C", "D", "C2"),
    ("E", "F", "C3"),
    ("G", "H", "C4")
]
for start, end, label in headers:
    ws_products.merge_cells(f"{start}1:{end}1")
    top_left = f"{start}1"
    cell = ws_products[top_left]
    cell.value = label
    cell.alignment = Alignment(horizontal="center", vertical="center")
    cell.font = Font(bold=True)

# Merge I1 and I2 safely (I = column 9)
col = 9  # Column I
start_cell = f"{get_column_letter(col)}1"  # I1
end_cell = f"{get_column_letter(col)}2"    # I2
merge_range = f"{start_cell}:{end_cell}"   # I1:I2

# Copy value from I2 to I1 before merging
ws_products[start_cell].value = ws_products[end_cell].value

# Merge I1:I2
ws_products.merge_cells(merge_range)

#FORMATTING THE 'RECYCLE' PART
cell = ws_products[start_cell]
cell.alignment = Alignment(horizontal="center", vertical="center")
cell.font = Font(bold=True)


# Now append the full formatting logic#

# Define styles
header_fill = PatternFill(fill_type='solid', start_color='000000', end_color='000000')
header_font = Font(color='FFFFFF', bold=True)
thin_red = Side(style='thin', color='FF0000')
red_border = Border(left=thin_red, right=thin_red, top=thin_red, bottom=thin_red)
center_align = Alignment(horizontal='center', vertical='center')

# Loop through all sheets
for sheet in wb.worksheets:
    max_row = sheet.max_row
    max_col = sheet.max_column

    # Determine header rows to style
    if sheet.title.strip().lower() == "C3":
        header_rows = [1]  # Only row 1 for this sheet
    else:
        header_rows = [1, 2]  # First two rows for all others

    # Apply header styling
    for r in header_rows:
        for c in range(1, max_col + 1):
            cell = sheet.cell(row=r, column=c)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = center_align
            cell.border = red_border

    # Apply red borders to entire sheet
    for row in sheet.iter_rows(min_row=1, max_row=max_row, min_col=1, max_col=max_col):
        for cell in row:
            cell.border = red_border


# Auto-fit column widths and cap at 50 chars
for sheet in wb.worksheets:
    for col_cells in sheet.columns:
        max_len = max((len(str(c.value)) for c in col_cells if c.value), default=0)
        col_letter = get_column_letter(col_cells[0].column)
        width = min((max_len + 2) * 1.2, 50)
        sheet.column_dimensions[col_letter].width = width

# Save the fully formatted workbook
wb.save(output_file)
