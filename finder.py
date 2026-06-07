# finder.py — Find duplicate rows, empty cells, and statistical outliers in an Excel file

from openpyxl import load_workbook
from statistics import mean, stdev


def find_anomalies(input_path):
    wb = load_workbook(input_path)
    ws = wb.active

    rows = list(ws.iter_rows(values_only=True))
    if not rows:
        print("Sheet is empty.")
        return

    headers = rows[0]
    data_rows = rows[1:]

    print(f"\n{'='*55}")
    print(f"  Anomaly Report: {input_path}")
    print(f"{'='*55}")

    # --- 1. Duplicate row detection ---
    seen = set()
    duplicate_indices = []
    for i, row in enumerate(data_rows, start=2):   # row 2 = first data row in Excel
        key = tuple(str(c).strip() if c is not None else "" for c in row)
        if key in seen:
            duplicate_indices.append(i)
        else:
            seen.add(key)

    print(f"\n[Duplicates] Found {len(duplicate_indices)} duplicate row(s):")
    for idx in duplicate_indices:
        print(f"  Row {idx}: {data_rows[idx - 2]}")

    # --- 2. Empty cell detection ---
    print(f"\n[Empty Cells] Scanning for blank or None values:")
    empty_count = 0
    for row_idx, row in enumerate(data_rows, start=2):
        for col_idx, cell in enumerate(row):
            if cell is None or str(cell).strip() == "":
                col_name = headers[col_idx] if col_idx < len(headers) else f"Col {col_idx+1}"
                print(f"  Row {row_idx}, Column '{col_name}' is empty.")
                empty_count += 1
    if empty_count == 0:
        print("  No empty cells found.")

    # --- 3. Statistical outlier detection (> 3 std deviations from mean) ---
    print(f"\n[Outliers] Values more than 3 standard deviations from the column mean:")
    outlier_count = 0
    for col_idx, col_name in enumerate(headers):
        values = [(i + 2, row[col_idx]) for i, row in enumerate(data_rows)
                  if col_idx < len(row) and isinstance(row[col_idx], (int, float))]
        nums = [v for _, v in values]
        if len(nums) < 3:
            continue                        # Need at least 3 points for meaningful std dev
        col_mean = mean(nums)
        col_std = stdev(nums)
        if col_std == 0:
            continue                        # No variation — skip
        for row_idx, val in values:
            if abs(val - col_mean) > 3 * col_std:
                print(f"  Row {row_idx}, Column '{col_name}': {val} "
                      f"(mean={col_mean:.2f}, std={col_std:.2f})")
                outlier_count += 1
    if outlier_count == 0:
        print("  No outliers detected.")

    print(f"\n{'='*55}")
    print(f"  Summary: {len(duplicate_indices)} duplicate(s), "
          f"{empty_count} empty cell(s), {outlier_count} outlier(s).")
    print(f"{'='*55}\n")


# --- Quick test ---
if __name__ == "__main__":
    find_anomalies("sample.xlsx")