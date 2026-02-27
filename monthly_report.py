import os
import pyodbc
import pandas as pd
import logging
from sqlalchemy import create_engine, text
from datetime import datetime, timedelta
from dotenv import load_dotenv
from urllib.parse import quote_plus
from openpyxl import load_workbook
from openpyxl.styles import (
    Font, PatternFill, Alignment, Border, Side, numbers
)
from openpyxl.utils import get_column_letter

# ==============================
# BASE DIRECTORY (script's folder)
# ==============================
BASE_DIR = os.path.dirname(os.path.abspath(__file__))

# ==============================
# LOAD ENVIRONMENT VARIABLES
# ==============================
load_dotenv(os.path.join(BASE_DIR, ".env"))

SQL_SERVER = os.getenv("SQL_SERVER")
SQL_DB     = os.getenv("SQL_DB")
SQL_USER   = os.getenv("SQL_USER")
SQL_PASS   = os.getenv("SQL_PASS")
SQL_DRIVER = os.getenv("SQL_DRIVER")

EMAIL_HOST = os.getenv("EMAIL_HOST")
EMAIL_PORT = os.getenv("EMAIL_PORT")
EMAIL_USER = os.getenv("EMAIL_USER")
EMAIL_PASS = os.getenv("EMAIL_PASS")
EMAIL_TO   = os.getenv("EMAIL_TO")

# ==============================
# LOGGING SETUP
# ==============================
logging.basicConfig(
    filename=os.path.join(BASE_DIR, "monthly_report.log"),
    level=logging.INFO,
    format="%(asctime)s - %(levelname)s - %(message)s"
)

# ==============================
# GET PREVIOUS MONTH DATE RANGE
# ==============================
today                = datetime.today()
first_day_this_month = today.replace(day=1)
last_day_last_month  = first_day_this_month - timedelta(days=1)
first_day_last_month = last_day_last_month.replace(day=1)

start_date = first_day_last_month
end_date   = last_day_last_month

# ==============================
# DATABASE CONNECTION (SQLAlchemy)
# ==============================
try:
    connection_string = (
        f"DRIVER={{{SQL_DRIVER}}};"
        f"SERVER={SQL_SERVER};"
        f"DATABASE={SQL_DB};"
        f"UID={SQL_USER};"
        f"PWD={SQL_PASS};"
    )
    encoded = quote_plus(connection_string)
    engine = create_engine(f"mssql+pyodbc:///?odbc_connect={encoded}")
    logging.info("Database engine created successfully.")

except Exception as e:
    logging.error(f"Database connection failed: {e}")
    raise

# ==============================
# SQL QUERY (PARAMETERIZED)
# ==============================
query = text("""
SELECT
    T0.U_DocNum AS [JO No.],
    T0.U_CustName AS [Customer],
    T0.U_RMTagNo AS [RM TagNo.],
    T0.U_Specs AS [Specs],
    T0.U_Thick AS [Thick],
    T0.U_RMActWt AS [RM Weight],
    GI.Credit AS [Issuance Amount],
    GI.AcctName AS [Issuance Account],
    T4.U_TagNo AS [Output Tag],
    T4.U_ActWt AS [Output Weight],
    T0.U_RMActWt - ISNULL(
        (SELECT SUM(T4_2.U_ActWt)
         FROM [@FTOJOB2] T4_2
         WHERE T4_2.DocEntry = T0.DocEntry), 0
    ) AS [Yield Loss],
    GR.Debit AS [Receipt Amount],
    GR.AcctName AS [Receipt Account]
FROM [@FTOJOB] T0
LEFT JOIN
    (SELECT TOP 1 DocEntry AS Docnum, U_JONo, Ref1, TransId
     FROM OIGE
     ORDER BY DocEntry DESC) T1
    ON T0.DocNum = T1.U_JONo
LEFT JOIN
    (SELECT x.TransID, x.BaseRef, y.Credit, z.AcctName
     FROM OJDT x
     LEFT JOIN JDT1 y ON y.TransId = x.TransId AND x.BaseRef = y.Ref1
     LEFT JOIN OACT z ON z.AcctCode = y.Account
     WHERE y.Line_ID = 0) GI
    ON GI.BaseRef = T1.Ref1 AND GI.TransID = T1.TransID
LEFT JOIN [@FTOJOB2] T4
    ON T4.DocEntry = T0.DocEntry
LEFT JOIN OIGN T5
    ON T4.U_GRNo = T5.DocEntry AND T4.DocEntry = T5.U_JONo
LEFT JOIN
    (SELECT a.TransID, a.BaseRef, b.Debit, c.AcctName
     FROM OJDT a
     LEFT JOIN JDT1 b ON b.TransId = a.TransId AND a.BaseRef = b.Ref1
     LEFT JOIN OACT c ON c.AcctCode = b.Account
     WHERE b.Line_ID = 1) GR
    ON GR.BaseRef = T5.Ref1 AND GR.TransID = T5.TransID
WHERE T0.U_CloseDt >= :start_date
AND T0.U_CloseDt <= :end_date
AND T0.U_Group <> 'T'
ORDER BY T0.U_CustName, T0.U_DocNum
""")

# ==============================
# EXECUTE QUERY
# ==============================
try:
    with engine.connect() as conn:
        df = pd.read_sql(query, conn, params={"start_date": start_date, "end_date": end_date})
    logging.info("Query executed successfully.")
except Exception as e:
    logging.error(f"Query failed: {e}")
    raise

# ==============================
# EXPORT TO EXCEL (RAW FIRST)
# ==============================
file_name = os.path.join(BASE_DIR, f"Yield_Report_{start_date.strftime('%Y_%m')}.xlsx")

try:
    df.to_excel(file_name, index=False, sheet_name="Yield Report")
    logging.info(f"Excel file created: {file_name}")
except Exception as e:
    logging.error(f"Excel export failed: {e}")
    raise

# ==============================
# FORMAT EXCEL WITH OPENPYXL
# ==============================
try:
    wb = load_workbook(file_name)
    ws = wb.active
    ws.title = "Yield Report"

    num_rows = ws.max_row
    num_cols = ws.max_column

    # --- Style Definitions ---
    DARK_BLUE   = "1F3864"
    LIGHT_BLUE  = "D9E1F2"
    WHITE       = "FFFFFF"
    ACCENT_BLUE = "2E75B6"
    LIGHT_GRAY  = "F2F2F2"

    header_font      = Font(name="Arial", bold=True, color=WHITE, size=10)
    data_font        = Font(name="Arial", size=10)
    total_font       = Font(name="Arial", bold=True, size=10, color=WHITE)
    header_fill      = PatternFill("solid", start_color=DARK_BLUE)
    alt_fill         = PatternFill("solid", start_color=LIGHT_BLUE)
    white_fill       = PatternFill("solid", start_color=WHITE)
    total_fill       = PatternFill("solid", start_color=ACCENT_BLUE)
    center_align     = Alignment(horizontal="center", vertical="center", wrap_text=True)
    left_align       = Alignment(horizontal="left",   vertical="center")
    right_align      = Alignment(horizontal="right",  vertical="center")

    thin_side  = Side(style="thin",   color="BFBFBF")
    thick_side = Side(style="medium", color=DARK_BLUE)
    thin_border  = Border(left=thin_side,  right=thin_side,  top=thin_side,  bottom=thin_side)
    thick_border = Border(left=thick_side, right=thick_side, top=thick_side, bottom=thick_side)

    # Numeric columns (0-indexed based on SELECT order)
    # RM Weight=5, Issuance Amount=6, Output Weight=9, Yield Loss=10, Receipt Amount=11
    numeric_cols = {6: "RM Weight", 7: "Issuance Amount", 10: "Output Weight",
                    11: "Yield Loss", 12: "Receipt Amount"}
    num_format   = '#,##0.00'

    # --- Title Row (insert above headers) ---
    ws.insert_rows(1)
    ws.insert_rows(1)
    title_text = f"MONTHLY YIELD REPORT — {start_date.strftime('%B %Y').upper()}"
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=num_cols)
    title_cell = ws.cell(row=1, column=1)
    title_cell.value       = title_text
    title_cell.font        = Font(name="Arial", bold=True, size=13, color=WHITE)
    title_cell.fill        = PatternFill("solid", start_color=DARK_BLUE)
    title_cell.alignment   = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 28

    subtitle_text = f"Date Range: {start_date.strftime('%B %d, %Y')} — {end_date.strftime('%B %d, %Y')}"
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=num_cols)
    sub_cell = ws.cell(row=2, column=1)
    sub_cell.value     = subtitle_text
    sub_cell.font      = Font(name="Arial", italic=True, size=9, color="595959")
    sub_cell.fill      = PatternFill("solid", start_color=LIGHT_GRAY)
    sub_cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[2].height = 16

    # --- Header Row (now row 3) ---
    header_row = 3
    for col in range(1, num_cols + 1):
        cell = ws.cell(row=header_row, column=col)
        cell.font      = header_font
        cell.fill      = header_fill
        cell.alignment = center_align
        cell.border    = thin_border
    ws.row_dimensions[header_row].height = 30

    # --- Data Rows ---
    data_start = header_row + 1
    data_end   = ws.max_row

    for row in range(data_start, data_end + 1):
        fill = alt_fill if (row - data_start) % 2 == 0 else white_fill
        for col in range(1, num_cols + 1):
            cell        = ws.cell(row=row, column=col)
            cell.font   = data_font
            cell.fill   = fill
            cell.border = thin_border
            if col in numeric_cols:
                cell.number_format = num_format
                cell.alignment     = right_align
            else:
                cell.alignment = left_align
        ws.row_dimensions[row].height = 15

    # --- Totals Row ---
    total_row = data_end + 1
    ws.cell(row=total_row, column=1).value     = "TOTAL"
    ws.cell(row=total_row, column=1).font      = total_font
    ws.cell(row=total_row, column=1).fill      = total_fill
    ws.cell(row=total_row, column=1).alignment = center_align
    ws.cell(row=total_row, column=1).border    = thin_border

    for col in range(2, num_cols + 1):
        cell        = ws.cell(row=total_row, column=col)
        cell.fill   = total_fill
        cell.border = thin_border
        if col in numeric_cols:
            col_letter         = get_column_letter(col)
            cell.value         = f"=SUM({col_letter}{data_start}:{col_letter}{data_end})"
            cell.font          = total_font
            cell.number_format = num_format
            cell.alignment     = right_align
        else:
            cell.value = ""
            cell.font  = total_font
    ws.row_dimensions[total_row].height = 18

    # --- Column Widths ---
    col_widths = {
        1: 12,   # JO No.
        2: 28,   # Customer
        3: 14,   # RM TagNo.
        4: 20,   # Specs
        5: 10,   # Thick
        6: 14,   # RM Weight
        7: 18,   # Issuance Amount
        8: 24,   # Issuance Account
        9: 14,   # Output Tag
        10: 16,  # Output Weight
        11: 14,  # Yield Loss
        12: 18,  # Receipt Amount
        13: 24,  # Receipt Account
    }
    for col, width in col_widths.items():
        ws.column_dimensions[get_column_letter(col)].width = width

    # --- Freeze panes below header ---
    ws.freeze_panes = f"A{data_start}"

    wb.save(file_name)
    logging.info("Excel formatting applied successfully.")

except Exception as e:
    logging.error(f"Excel formatting failed: {e}")
    raise

# ==============================
# SEND EMAIL (SKIPPED)
# ==============================
logging.info("Email functionality skipped.")
logging.info("Process completed successfully.")