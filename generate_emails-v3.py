#!/usr/bin/env python3
"""
Generate BOTH:
  1. An updated Excel workbook with a formatted 'Summary' sheet using dynamic
     formulas across columns C:Z (NO extra columns added to Lsn/Spk/Rdg/Wrt)
  2. Personalized student email drafts (.txt) from a customizable template

Usage:
    python3 generate_emails.py
    (Uses default files in the same folder: RCP-FRE-803-IMH2627.xlsx and email_template.txt)
"""

import os
import re
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# --- Configuration ---
EXCEL_FILE = "RCP-FRE-803-IMH2627.xlsx"
OUTPUT_EXCEL_FILE = "RCP-FRE-803-IMH2627_Dynamic_Summary.xlsx"
TEMPLATE_FILE = "email_template.txt"
OUTPUT_DIR = "student_emails"

LSN_SHEET = "Lsn"
SPK_SHEET = "Spk"
RDG_SHEET = "Rdg"
WRT_SHEET = "Wrt"
NAME_COL = 2        # Col B: Student Name
START_DATA_COL = 3  # Col C: First grade column
END_DATA_COL = 26   # Col Z: Last dynamic grade column
START_ROW = 3
END_ROW = 24


def sanitize_filename(name: str) -> str:
    return re.sub(r'[\\/*?:"<>|]', "", name).strip()


def format_grade(val):
    if val is None or val == "":
        return "N/A"
    if isinstance(val, float):
        return f"{val:.1f}".rstrip("0").rstrip(".") if val.is_integer() else f"{val:.1f}"
    return str(val)


def dynamic_row_average(ws, row: int, start_col: int = START_DATA_COL, end_col: int = END_DATA_COL):
    """Compute average across all numeric cells in [start_col, end_col] for the given row."""
    max_c = max(end_col, ws.max_column)
    nums = []
    for col in range(start_col, max_c + 1):
        val = ws.cell(row, col).value
        if isinstance(val, (int, float)):
            nums.append(float(val))
    return round(sum(nums) / len(nums), 1) if nums else None


def build_summary_sheet(wb_formulas, student_rows):
    if "Summary" in wb_formulas.sheetnames:
        del wb_formulas["Summary"]

    ws_sum = wb_formulas.create_sheet(title="Summary")

    # Styling
    header_fill = PatternFill(start_color="2C3E50", end_color="2C3E50", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    title_font = Font(name="Calibri", size=14, bold=True, color="2C3E50")
    avg_fill = PatternFill(start_color="EBF5FB", end_color="EBF5FB", fill_type="solid")
    avg_font = Font(name="Calibri", size=11, bold=True, color="1B4F72")
    zebra_fill = PatternFill(start_color="F8F9F9", end_color="F8F9F9", fill_type="solid")
    regular_font = Font(name="Calibri", size=11, color="212F3D")
    bold_font = Font(name="Calibri", size=11, bold=True, color="212F3D")

    thin_side = Side(border_style="thin", color="D5D8DC")
    medium_bottom = Side(border_style="medium", color="2C3E50")
    cell_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
    header_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=medium_bottom)

    # Title
    ws_sum["A1"] = "Student Grade Summary (Dynamic Columns: Lsn, Spk, Rdg, Wrt)"
    ws_sum["A1"].font = title_font
    ws_sum.merge_cells("A1:F1")
    ws_sum.row_dimensions[1].height = 28
    ws_sum["A1"].alignment = Alignment(vertical="center", horizontal="left")

    # Headers
    headers = [
        "Student Name",
        "Lsn (Listening)",
        "Spk (Speaking)",
        "Rdg (Reading)",
        "Wrt (Writing)",
        "Overall Average",
    ]
    ws_sum.row_dimensions[2].height = 24
    for col_idx, text in enumerate(headers, start=1):
        cell = ws_sum.cell(row=2, column=col_idx, value=text)
        cell.fill = header_fill
        cell.font = header_font
        cell.border = header_border
        cell.alignment = Alignment(horizontal="center" if col_idx > 1 else "left", vertical="center")

    # Class Averages row
    ws_sum.cell(row=3, column=1, value="Class Averages").font = avg_font
    ws_sum.cell(row=3, column=1).fill = avg_fill
    ws_sum.cell(row=3, column=1).border = cell_border
    ws_sum.cell(row=3, column=1).alignment = Alignment(horizontal="left", vertical="center")

    for col_idx in range(2, 7):
        col_letter = get_column_letter(col_idx)
        c = ws_sum.cell(
            row=3,
            column=col_idx,
            value=f"=AVERAGE({col_letter}4:{col_letter}{3 + len(student_rows)})",
        )
        c.fill = avg_fill
        c.font = avg_font
        c.border = cell_border
        c.number_format = "0.0"
        c.alignment = Alignment(horizontal="center", vertical="center")

    # Student rows with dynamic Excel formulas across C:Z
    start_let = get_column_letter(START_DATA_COL)
    end_let = get_column_letter(END_DATA_COL)

    for idx, orig_row in enumerate(student_rows):
        sum_row = 4 + idx
        fill = zebra_fill if idx % 2 == 1 else None

        c_name = ws_sum.cell(row=sum_row, column=1, value=f"={LSN_SHEET}!{get_column_letter(NAME_COL)}{orig_row}")
        c_lsn = ws_sum.cell(row=sum_row, column=2, value=f'=IFERROR(AVERAGE({LSN_SHEET}!{start_let}{orig_row}:{end_let}{orig_row}), "")')
        c_spk = ws_sum.cell(row=sum_row, column=3, value=f'=IFERROR(AVERAGE({SPK_SHEET}!{start_let}{orig_row}:{end_let}{orig_row}), "")')
        c_rdg = ws_sum.cell(row=sum_row, column=4, value=f'=IFERROR(AVERAGE({RDG_SHEET}!{start_let}{orig_row}:{end_let}{orig_row}), "")')
        c_wrt = ws_sum.cell(row=sum_row, column=5, value=f'=IFERROR(AVERAGE({WRT_SHEET}!{start_let}{orig_row}:{end_let}{orig_row}), "")')
        c_avg = ws_sum.cell(row=sum_row, column=6, value=f'=IFERROR(AVERAGE(B{sum_row}:E{sum_row}), "")')

        for col_idx, cell in enumerate([c_name, c_lsn, c_spk, c_rdg, c_wrt, c_avg], start=1):
            cell.border = cell_border
            cell.font = bold_font if col_idx == 6 else regular_font
            if fill:
                cell.fill = fill
            if col_idx == 1:
                cell.alignment = Alignment(horizontal="left", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="center", vertical="center")
                cell.number_format = "0.0"

    for col_letter, width in {"A": 28, "B": 18, "C": 18, "D": 18, "E": 18, "F": 18}.items():
        ws_sum.column_dimensions[col_letter].width = width

    ws_sum.freeze_panes = "B4"
    ws_sum.auto_filter.ref = f"A2:F{3 + len(student_rows)}"


def main():
    if not os.path.exists(EXCEL_FILE):
        raise FileNotFoundError(f"Could not find '{EXCEL_FILE}' in {os.getcwd()}")
    if not os.path.exists(TEMPLATE_FILE):
        raise FileNotFoundError(f"Could not find '{TEMPLATE_FILE}' in {os.getcwd()}")

    with open(TEMPLATE_FILE, "r", encoding="utf-8") as f:
        template = f.read()

    # 1. Load values for email generation (reads numeric cells dynamically across C:Z+)
    wb_val = openpyxl.load_workbook(EXCEL_FILE, data_only=True)
    ws_lsn = wb_val[LSN_SHEET]
    ws_spk = wb_val[SPK_SHEET]
    ws_rdg = wb_val[RDG_SHEET]
    ws_wrt = wb_val[WRT_SHEET]

    os.makedirs(OUTPUT_DIR, exist_ok=True)
    student_rows = []
    count = 0

    for row in range(START_ROW, END_ROW + 1):
        name = ws_lsn.cell(row, NAME_COL).value
        if not name or str(name).strip() == "":
            continue
        name = str(name).strip()
        student_rows.append(row)

        lsn = dynamic_row_average(ws_lsn, row)
        spk = dynamic_row_average(ws_spk, row)
        rdg = dynamic_row_average(ws_rdg, row)
        wrt = dynamic_row_average(ws_wrt, row)

        numeric_grades = [v for v in (lsn, spk, rdg, wrt) if isinstance(v, (int, float))]
        avg = round(sum(numeric_grades) / len(numeric_grades), 1) if numeric_grades else "N/A"

        email_body = template.format(
            name=name,
            lsn=format_grade(lsn),
            spk=format_grade(spk),
            rdg=format_grade(rdg),
            wrt=format_grade(wrt),
            avg=avg,
        )

        out_path = os.path.join(OUTPUT_DIR, f"{sanitize_filename(name)}.txt")
        with open(out_path, "w", encoding="utf-8") as f:
            f.write(email_body)
        count += 1

    # 2. Load formulas and add/refresh the dynamic Summary sheet
    wb_formulas = openpyxl.load_workbook(EXCEL_FILE, data_only=False)
    build_summary_sheet(wb_formulas, student_rows)
    wb_formulas.save(OUTPUT_EXCEL_FILE)

    print("Done!")
    print(f" - Updated Excel workbook with dynamic 'Summary' tab: ./{OUTPUT_EXCEL_FILE}")
    print(f" - Generated {count} student email files in: ./{OUTPUT_DIR}/")


if __name__ == "__main__":
    main()
