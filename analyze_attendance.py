"""
Attendance Punch Analyzer
=========================
Reads all .xlsx files in the same folder, detects whether each file is:
  - Detailed format (daily Entry/Exit grid per employee)
  - Summary format (monthly totals with a 'Present' column)

Then combines results and outputs a ranked Excel report.

Usage:
  1. Put this script in the same folder as your 12 Excel files
  2. Run:  python analyze_attendance.py
  3. Open: attendance_report.xlsx
"""

import os
import sys
import re
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ── helpers ──────────────────────────────────────────────────────────────────

def detect_format(raw):
    """Return 'detailed' or 'summary' based on sheet content."""
    for i in range(min(10, len(raw))):
        row_vals = [str(v).strip() for v in raw[i] if pd.notna(v)]
        joined = " ".join(row_vals)
        if "Entry" in row_vals and "Exit" in row_vals:
            return "detailed"
        if "Present" in row_vals and "Absent" in row_vals:
            return "summary"
    return "unknown"


def find_header_row(raw, markers):
    """Return index of first row containing all marker strings."""
    for i, row in enumerate(raw):
        vals = [str(v).strip() for v in row if pd.notna(v)]
        if all(m in vals for m in markers):
            return i
    return -1


def parse_detailed(raw):
    """
    Wide-format file: each row = 1 employee, columns = daily Entry/Exit/Total.
    Returns list of dicts: {name, id, entry_count, exit_count, punch_count, days_present}
    """
    hrow = find_header_row(raw, ["Name"])
    if hrow == -1:
        return []

    results = []
    skip = {"", "nan", "Absent", "Off Day", "-", "absent", "off day"}

    for r in range(hrow + 2, len(raw)):
        row = raw[r]
        name = str(row[2] if len(row) > 2 else "").strip()
        emp_id = str(row[1] if len(row) > 1 else "").strip()
        if not name or name.lower() in skip:
            continue

        entry_count = exit_count = days_present = 0
        # Every 3 columns starting at col 9: Entry, Exit, Total
        for c in range(9, len(row) - 1, 3):
            entry = str(row[c]).strip() if c < len(row) else ""
            exit_ = str(row[c + 1]).strip() if c + 1 < len(row) else ""
            if entry.lower() not in skip:
                entry_count += 1
                days_present += 1
            if exit_.lower() not in skip:
                exit_count += 1

        results.append({
            "name": name,
            "id": emp_id,
            "entry_count": entry_count,
            "exit_count": exit_count,
            "punch_count": entry_count + exit_count,
            "days_present": days_present,
        })
    return results


def parse_summary(raw):
    """
    Summary file: each row = 1 employee, columns include 'Present', 'Late', etc.
    We treat 'Present' days as proxy for punch count (each present day = 2 punches).
    """
    hrow = find_header_row(raw, ["Employee Name"])
    if hrow == -1:
        hrow = find_header_row(raw, ["Name"])
    if hrow == -1:
        return []

    headers = [str(v).strip() for v in raw[hrow]]

    def col(name):
        try:
            return headers.index(name)
        except ValueError:
            return -1

    i_name    = col("Employee Name") if col("Employee Name") != -1 else col("Name")
    i_id      = col("ID")
    i_present = col("Present")

    if i_name == -1 or i_present == -1:
        return []

    results = []
    skip = {"", "nan", "employee name", "name"}

    for r in range(hrow + 1, len(raw)):
        row = raw[r]
        name = str(row[i_name] if i_name < len(row) else "").strip()
        if not name or name.lower() in skip:
            continue
        emp_id = str(row[i_id] if i_id != -1 and i_id < len(row) else "").strip()
        present = 0
        try:
            present = int(float(str(row[i_present]).strip()))
        except (ValueError, TypeError):
            pass

        results.append({
            "name": name,
            "id": emp_id,
            "entry_count": present,
            "exit_count": present,           # assume each present day = entry + exit
            "punch_count": present * 2,
            "days_present": present,
        })
    return results


def process_file(path):
    """Read one Excel file, auto-detect format, return list of employee records."""
    try:
        raw_df = pd.read_excel(path, header=None, dtype=str)
        raw = raw_df.values.tolist()
        fmt = detect_format(raw)
        fname = os.path.basename(path)

        if fmt == "detailed":
            records = parse_detailed(raw)
        elif fmt == "summary":
            records = parse_summary(raw)
        else:
            print(f"  [SKIP] {fname} — could not detect format")
            return [], fmt

        print(f"  [OK]   {fname} ({fmt}) — {len(records)} employees")
        return records, fmt
    except Exception as e:
        print(f"  [ERR]  {os.path.basename(path)} — {e}")
        return [], "error"


# ── aggregation ──────────────────────────────────────────────────────────────

def aggregate(all_records):
    """Combine records from all files, summing per employee (matched by name)."""
    combined = {}
    for rec in all_records:
        key = rec["name"].strip().lower()
        if key not in combined:
            combined[key] = {
                "name": rec["name"],
                "id": rec["id"],
                "entry_count": 0,
                "exit_count": 0,
                "punch_count": 0,
                "days_present": 0,
            }
        combined[key]["entry_count"]  += rec["entry_count"]
        combined[key]["exit_count"]   += rec["exit_count"]
        combined[key]["punch_count"]  += rec["punch_count"]
        combined[key]["days_present"] += rec["days_present"]
        # keep non-empty ID
        if not combined[key]["id"] and rec["id"]:
            combined[key]["id"] = rec["id"]

    df = pd.DataFrame(list(combined.values()))
    df = df.sort_values("punch_count", ascending=False).reset_index(drop=True)
    df.index += 1
    return df


# ── Excel report ─────────────────────────────────────────────────────────────

def write_report(df, out_path, file_count):
    wb = Workbook()

    # ── colours ──
    DARK_BLUE  = "1F3864"
    MID_BLUE   = "2E75B6"
    LIGHT_BLUE = "D6E4F0"
    GOLD       = "FFD700"
    WHITE      = "FFFFFF"
    GRAY_ROW   = "F2F7FC"
    GREEN      = "1D9E75"

    thin = Side(style="thin", color="BFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    def cell_style(ws, row, col, value, bold=False, bg=None, fg="000000",
                   align="left", num_fmt=None):
        c = ws.cell(row=row, column=col, value=value)
        c.font = Font(name="Arial", bold=bold, color=fg, size=11)
        c.alignment = Alignment(horizontal=align, vertical="center", wrap_text=True)
        c.border = border
        if bg:
            c.fill = PatternFill("solid", start_color=bg)
        if num_fmt:
            c.number_format = num_fmt
        return c

    # ════════════════════════════════════════════════════════
    # Sheet 1 — Full Ranking
    # ════════════════════════════════════════════════════════
    ws = wb.active
    ws.title = "Full Ranking"
    ws.sheet_view.showGridLines = False

    # Title block
    ws.merge_cells("A1:H1")
    t = ws["A1"]
    t.value = "ATTENDANCE PUNCH REPORT — FULL YEAR"
    t.font = Font(name="Arial", bold=True, size=14, color=WHITE)
    t.fill = PatternFill("solid", start_color=DARK_BLUE)
    t.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 32

    ws.merge_cells("A2:H2")
    s = ws["A2"]
    s.value = f"Based on {file_count} monthly file(s) — ranked by total punch count"
    s.font = Font(name="Arial", italic=True, size=10, color="444444")
    s.fill = PatternFill("solid", start_color=LIGHT_BLUE)
    s.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[2].height = 18

    # Header row
    headers = ["Rank", "Employee Name", "ID", "Total Punches",
               "Entry Punches", "Exit Punches", "Days Present", "Notes"]
    ws.row_dimensions[3].height = 22
    for ci, h in enumerate(headers, 1):
        c = ws.cell(row=3, column=ci, value=h)
        c.font = Font(name="Arial", bold=True, color=WHITE, size=11)
        c.fill = PatternFill("solid", start_color=MID_BLUE)
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = border

    col_widths = [7, 34, 12, 16, 16, 14, 14, 14]
    for ci, w in enumerate(col_widths, 1):
        ws.column_dimensions[get_column_letter(ci)].width = w

    # Data rows
    for idx, row in df.iterrows():
        r = idx + 3
        ws.row_dimensions[r].height = 20
        bg = None
        note = ""
        if idx == 1:
            bg = GOLD
            note = "🏆 Top Attendance"
        elif idx == 2:
            bg = "C0C0C0"
            note = "2nd Place"
        elif idx == 3:
            bg = "CD7F32"
            note = "3rd Place"
        elif idx % 2 == 0:
            bg = GRAY_ROW

        vals = [idx, row["name"], row["id"], row["punch_count"],
                row["entry_count"], row["exit_count"], row["days_present"], note]
        aligns = ["center", "left", "center", "center",
                  "center", "center", "center", "center"]
        bolds  = [True, idx <= 3, False, idx == 1,
                  False, False, False, idx == 1]

        for ci, (val, al, bd) in enumerate(zip(vals, aligns, bolds), 1):
            cell_style(ws, r, ci, val, bold=bd, bg=bg, align=al)

    # Freeze panes
    ws.freeze_panes = "A4"

    # ════════════════════════════════════════════════════════
    # Sheet 2 — Top 10 Summary
    # ════════════════════════════════════════════════════════
    ws2 = wb.create_sheet("Top 10")
    ws2.sheet_view.showGridLines = False

    ws2.merge_cells("A1:F1")
    t2 = ws2["A1"]
    t2.value = "TOP 10 EMPLOYEES BY ATTENDANCE"
    t2.font = Font(name="Arial", bold=True, size=13, color=WHITE)
    t2.fill = PatternFill("solid", start_color=DARK_BLUE)
    t2.alignment = Alignment(horizontal="center", vertical="center")
    ws2.row_dimensions[1].height = 30

    heads2 = ["Rank", "Employee Name", "ID", "Total Punches", "Days Present", "Award"]
    ws2.row_dimensions[2].height = 22
    for ci, h in enumerate(heads2, 1):
        c = ws2.cell(row=2, column=ci, value=h)
        c.font = Font(name="Arial", bold=True, color=WHITE, size=11)
        c.fill = PatternFill("solid", start_color=GREEN)
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = border

    for ci, w in zip(range(1, 7), [7, 34, 12, 16, 14, 18]):
        ws2.column_dimensions[get_column_letter(ci)].width = w

    awards = ["🏆 Champion", "🥈 Runner-up", "🥉 Third Place"] + [""] * 7
    for i, (idx, row) in enumerate(df.head(10).iterrows()):
        r = i + 3
        ws2.row_dimensions[r].height = 22
        bg = GOLD if i == 0 else ("C0C0C0" if i == 1 else ("CD7F32" if i == 2 else (GRAY_ROW if i % 2 == 0 else None)))
        vals = [idx, row["name"], row["id"], row["punch_count"], row["days_present"], awards[i]]
        aligns = ["center", "left", "center", "center", "center", "center"]
        for ci, (val, al) in enumerate(zip(vals, aligns), 1):
            cell_style(ws2, r, ci, val, bold=(i == 0), bg=bg, align=al)

    ws2.freeze_panes = "A3"

    # ════════════════════════════════════════════════════════
    # Sheet 3 — Summary Stats
    # ════════════════════════════════════════════════════════
    ws3 = wb.create_sheet("Summary Stats")
    ws3.sheet_view.showGridLines = False
    ws3.column_dimensions["A"].width = 30
    ws3.column_dimensions["B"].width = 22

    ws3.merge_cells("A1:B1")
    t3 = ws3["A1"]
    t3.value = "SUMMARY STATISTICS"
    t3.font = Font(name="Arial", bold=True, size=13, color=WHITE)
    t3.fill = PatternFill("solid", start_color=DARK_BLUE)
    t3.alignment = Alignment(horizontal="center", vertical="center")
    ws3.row_dimensions[1].height = 28

    stats = [
        ("Files processed", file_count),
        ("Total employees tracked", len(df)),
        ("Total punches (all employees)", int(df["punch_count"].sum())),
        ("Total days present (all employees)", int(df["days_present"].sum())),
        ("Average punches per employee", round(df["punch_count"].mean(), 1)),
        ("Average days present per employee", round(df["days_present"].mean(), 1)),
        ("Highest punch count", int(df["punch_count"].iloc[0])),
        ("Top employee", df["name"].iloc[0]),
        ("Employees with 0 punches", int((df["punch_count"] == 0).sum())),
    ]

    for i, (label, val) in enumerate(stats, 2):
        ws3.row_dimensions[i].height = 20
        bg = LIGHT_BLUE if i % 2 == 0 else WHITE
        lc = ws3.cell(row=i, column=1, value=label)
        lc.font = Font(name="Arial", size=11)
        lc.fill = PatternFill("solid", start_color=bg)
        lc.alignment = Alignment(horizontal="left", vertical="center")
        lc.border = border

        vc = ws3.cell(row=i, column=2, value=val)
        vc.font = Font(name="Arial", bold=True, size=11, color=MID_BLUE)
        vc.fill = PatternFill("solid", start_color=bg)
        vc.alignment = Alignment(horizontal="center", vertical="center")
        vc.border = border

    wb.save(out_path)
    print(f"\n✅ Report saved: {out_path}")


# ── main ─────────────────────────────────────────────────────────────────────

def main():
    script_dir = os.path.dirname(os.path.abspath(__file__))
    out_path   = os.path.join(script_dir, "attendance_report.xlsx")

    # Find all xlsx files except the output file itself
    xlsx_files = [
        os.path.join(script_dir, f)
        for f in os.listdir(script_dir)
        if f.endswith(".xlsx") and f != "attendance_report.xlsx"
    ]

    if not xlsx_files:
        print("❌ No .xlsx files found in the same folder as this script.")
        sys.exit(1)

    print(f"Found {len(xlsx_files)} Excel file(s) — processing...\n")

    all_records = []
    for path in sorted(xlsx_files):
        records, _ = process_file(path)
        all_records.extend(records)

    if not all_records:
        print("❌ No data could be parsed from any file.")
        sys.exit(1)

    print(f"\nTotal records collected: {len(all_records)}")
    print("Aggregating by employee name...")

    df = aggregate(all_records)

    print(f"\n🏆 TOP 5 EMPLOYEES BY PUNCH COUNT:")
    print("-" * 55)
    for i, row in df.head(5).iterrows():
        print(f"  #{i:2d}  {row['name']:<30}  {row['punch_count']:>4} punches  |  {row['days_present']} days")

    write_report(df, out_path, len(xlsx_files))
    print(f"\nOpen 'attendance_report.xlsx' to see the full ranked report.")


if __name__ == "__main__":
    main()
