"""
Excel File Merger
=================
Merges multiple daily Excel files (up to 31, one per day of the month) into
a single consolidated Excel file.

Each input file is expected to have the following columns:
    Grouping | Time | Sensor | Value

The merged output preserves all rows from every input file, stacked in
chronological order with a single header row at the top.

Usage
-----
    python merge_excel_files.py <input_folder> [--output merged_output.xlsx]

Parameters
----------
    input_folder : str
        Path to the folder containing the daily .xlsx files to merge.
    --output : str, optional
        Name/path of the merged output file (default: merged_output.xlsx).

Example
-------
    # Place all 31 daily files in a folder called "daily_files/"
    python merge_excel_files.py daily_files/
    python merge_excel_files.py daily_files/ --output February_2026_Report.xlsx
"""

import argparse
import os
import sys

import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter


# ── Constants ────────────────────────────────────────────────────────────────
EXPECTED_HEADERS = ["Grouping", "Time", "Sensor", "Value"]
SUPPORTED_EXTENSIONS = (".xlsx", ".xlsm", ".xltx", ".xltm")


def collect_excel_files(input_folder: str) -> list[str]:
    """Return a sorted list of Excel file paths found in *input_folder*."""
    if not os.path.isdir(input_folder):
        print(f"Error: '{input_folder}' is not a valid directory.")
        sys.exit(1)

    files = [
        os.path.join(input_folder, f)
        for f in os.listdir(input_folder)
        if f.lower().endswith(SUPPORTED_EXTENSIONS) and not f.startswith("~$")
    ]

    if not files:
        print(f"Error: No Excel files found in '{input_folder}'.")
        sys.exit(1)

    # Sort alphabetically so files named by date come in order
    files.sort()
    return files


def read_workbook_data(filepath: str) -> list[list]:
    """
    Read all data rows from the first sheet of an Excel workbook.

    Returns a list of rows, where each row is a list of cell values.
    The header row (if it matches EXPECTED_HEADERS) is excluded.
    """
    wb = openpyxl.load_workbook(filepath, read_only=True, data_only=True)
    ws = wb.active

    rows = []
    for row_idx, row in enumerate(ws.iter_rows(values_only=True), start=1):
        # Convert the row tuple to a list (take first 4 columns only)
        values = list(row[:4])

        # Skip the header row if it matches expected headers
        if row_idx == 1:
            header_check = [str(v).strip() if v else "" for v in values]
            if header_check == EXPECTED_HEADERS:
                continue

        # Skip completely empty rows
        if all(v is None for v in values):
            continue

        rows.append(values)

    wb.close()
    return rows


def apply_header_style(ws, header_row: int = 1) -> None:
    """Apply professional formatting to the header row."""
    header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    header_alignment = Alignment(horizontal="center", vertical="center")
    thin_border = Border(
        left=Side(style="thin"),
        right=Side(style="thin"),
        top=Side(style="thin"),
        bottom=Side(style="thin"),
    )

    for col_idx in range(1, len(EXPECTED_HEADERS) + 1):
        cell = ws.cell(row=header_row, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = header_alignment
        cell.border = thin_border


def apply_total_row_style(ws, row_num: int) -> None:
    """Apply bold styling to 'Total' rows so they stand out."""
    total_font = Font(name="Calibri", size=11, bold=True)
    total_fill = PatternFill(start_color="D9E2F3", end_color="D9E2F3", fill_type="solid")
    for col_idx in range(1, len(EXPECTED_HEADERS) + 1):
        cell = ws.cell(row=row_num, column=col_idx)
        cell.font = total_font
        cell.fill = total_fill


def auto_fit_columns(ws) -> None:
    """Auto-fit column widths based on content (approximate)."""
    for col_idx in range(1, len(EXPECTED_HEADERS) + 1):
        max_length = len(EXPECTED_HEADERS[col_idx - 1])  # start with header length
        col_letter = get_column_letter(col_idx)

        for row in ws.iter_rows(min_col=col_idx, max_col=col_idx, values_only=True):
            cell_value = row[0]
            if cell_value is not None:
                max_length = max(max_length, len(str(cell_value)))

        # Add a small buffer and cap at a reasonable width
        adjusted_width = min(max_length + 4, 60)
        ws.column_dimensions[col_letter].width = adjusted_width


def merge_files(input_folder: str, output_path: str) -> None:
    """
    Main merge logic:
    1. Collect all Excel files from the input folder.
    2. Read data from each file (skipping duplicate headers).
    3. Write everything into a single output workbook with formatting.
    """
    files = collect_excel_files(input_folder)
    print(f"Found {len(files)} Excel file(s) to merge:")
    for f in files:
        print(f"  - {os.path.basename(f)}")

    # ── Create the output workbook ───────────────────────────────────────
    wb_out = openpyxl.Workbook()
    ws_out = wb_out.active
    ws_out.title = "Merged Data"

    # Write header row
    for col_idx, header in enumerate(EXPECTED_HEADERS, start=1):
        ws_out.cell(row=1, column=col_idx, value=header)
    apply_header_style(ws_out)

    current_row = 2  # start writing data after the header
    total_rows_written = 0
    files_processed = 0

    for filepath in files:
        filename = os.path.basename(filepath)
        print(f"\nProcessing: {filename} ...")

        rows = read_workbook_data(filepath)
        if not rows:
            print(f"  Warning: '{filename}' has no data rows. Skipping.")
            continue

        for row_data in rows:
            for col_idx, value in enumerate(row_data, start=1):
                ws_out.cell(row=current_row, column=col_idx, value=value)

            # Style 'Total' rows
            if row_data and str(row_data[0]).strip() == "Total":
                apply_total_row_style(ws_out, current_row)

            current_row += 1
            total_rows_written += 1

        files_processed += 1
        print(f"  Added {len(rows)} rows from '{filename}'.")

    # ── Final formatting ─────────────────────────────────────────────────
    auto_fit_columns(ws_out)

    # Freeze the header row for easy scrolling
    ws_out.freeze_panes = "A2"

    # Add auto-filter
    if total_rows_written > 0:
        last_col_letter = get_column_letter(len(EXPECTED_HEADERS))
        ws_out.auto_filter.ref = f"A1:{last_col_letter}{current_row - 1}"

    # ── Save ─────────────────────────────────────────────────────────────
    wb_out.save(output_path)
    print(f"\n{'=' * 50}")
    print(f"Merge complete!")
    print(f"  Files merged  : {files_processed}")
    print(f"  Total rows    : {total_rows_written}")
    print(f"  Output file   : {output_path}")
    print(f"{'=' * 50}")


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Merge multiple daily Excel files into one consolidated file."
    )
    parser.add_argument(
        "input_folder",
        help="Path to the folder containing the daily .xlsx files.",
    )
    parser.add_argument(
        "--output",
        default="merged_output.xlsx",
        help="Name/path of the merged output file (default: merged_output.xlsx).",
    )
    args = parser.parse_args()

    merge_files(args.input_folder, args.output)


if __name__ == "__main__":
    main()
