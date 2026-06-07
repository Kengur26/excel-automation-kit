# reporter.py — Calculate sum/average/max/min per numeric column, write to 'Report' sheet

from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment


def generate_report(input_path, output_path):
    wb = load_workbook(input_path)
    ws = wb.active

    rows = list(ws.iter_rows(values_only=True))
    if not rows:
        print("Sheet is empty. No report generated.")
        return

    headers = rows[0]
    data_rows = rows[1:]

    # Build column data — collect numeric values per column index
    col_data = {i: [] for i in range(len(headers))}
    for row in data_rows:
        for i, cell in enumerate(row):
            if isinstance(cell, (int, float)):
                col_data[i].append(cell)

    # Remove 'Report' sheet if it already exists to avoid duplicates
    if "Report" in wb.sheetnames:
        del wb["Report"]

    report_ws = wb.create_sheet("Report")

    # Style helpers
    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill("solid", fgColor="2E75B6")
    center = Alignment(horizontal="center")

    # Write report header row
    report_headers = ["Column", "Sum", "Average", "Max", "Min", "Count"]
    for col_idx, title in enumerate(report_headers, start=1):
        cell = report_ws.cell(row=1, column=col_idx, value=title)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = center

    # Write stats for each numeric column
    row_num = 2
    for col_idx, values in col_data.items():
        if not values:
            continue  # Skip non-numeric columns
        col_name = headers[col_idx] if headers[col_idx] is not None else f"Col {col_idx+1}"
        stats = [
            col_name,
            round(sum(values), 4),
            round(sum(values) / len(values), 4),
            max(values),
            min(values),
            len(values),
        ]
        report_ws.append(stats)
        row_num += 1

    # Auto-size columns for readability
    for col in report_ws.columns:
        max_len = max((len(str(c.value)) for c in col if c.value), default=10)
        report_ws.column_dimensions[col[0].column_letter].width = max_len + 4

    wb.save(output_path)
    print(f"Report generated with {row_num - 2} numeric column(s) summarised.")
    print(f"Saved to: {output_path}")


# --- Quick test ---
if __name__ == "__main__":
    generate_report("sample.xlsx", "sample_report.xlsx")