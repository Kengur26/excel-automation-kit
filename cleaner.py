# cleaner.py — Remove duplicates, strip whitespace, fill empty cells, save clean copy

from openpyxl import load_workbook


def clean_excel(input_path, output_path):
    wb = load_workbook(input_path)
    ws = wb.active

    # Collect all rows as lists for duplicate detection
    all_rows = list(ws.iter_rows(values_only=True))
    if not all_rows:
        print("Sheet is empty. Nothing to clean.")
        return

    header = all_rows[0]
    data_rows = all_rows[1:]

    # Track seen rows to remove duplicates
    seen = set()
    unique_rows = []
    duplicates_removed = 0

    for row in data_rows:
        row_key = tuple(str(cell).strip() if cell is not None else "N/A" for cell in row)
        if row_key not in seen:
            seen.add(row_key)
            unique_rows.append(row)
        else:
            duplicates_removed += 1

    # Clear sheet and rewrite with cleaned data
    ws.delete_rows(1, ws.max_row)

    # Write header back (strip whitespace from header strings)
    clean_header = tuple(str(h).strip() if h is not None else "N/A" for h in header)
    ws.append(clean_header)

    # Write cleaned data rows
    for row in unique_rows:
        clean_row = []
        for cell in row:
            if cell is None or str(cell).strip() == "":
                clean_row.append("N/A")          # Fill empty cells
            elif isinstance(cell, str):
                clean_row.append(cell.strip())    # Strip whitespace
            else:
                clean_row.append(cell)            # Keep numeric/date values as-is
        ws.append(clean_row)

    wb.save(output_path)
    print(f"Cleaning complete.")
    print(f"  Duplicates removed : {duplicates_removed}")
    print(f"  Rows kept          : {len(unique_rows)}")
    print(f"  Saved to           : {output_path}")


# --- Quick test ---
if __name__ == "__main__":
    clean_excel("sample.xlsx", "sample_clean.xlsx")