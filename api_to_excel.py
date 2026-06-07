# api_to_excel.py — Fetch JSON from a URL, flatten top-level keys, write to Excel

import requests
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment


def fetch_to_excel(api_url, output_path, sheet_name="Data"):
    print(f"Fetching data from: {api_url}")
    response = requests.get(api_url, timeout=15)
    response.raise_for_status()          # Raise error on bad HTTP status

    payload = response.json()

    # Support top-level list OR a dict containing a list value
    if isinstance(payload, list):
        records = payload
    elif isinstance(payload, dict):
        # Find the first value that is a list
        records = next((v for v in payload.values() if isinstance(v, list)), [payload])
    else:
        raise ValueError("API response is not a JSON array or object containing an array.")

    if not records:
        print("No records found in API response.")
        return

    # Flatten only the first level of each record (nested dicts become strings)
    def flatten(record):
        flat = {}
        for k, v in record.items():
            flat[k] = str(v) if isinstance(v, (dict, list)) else v
        return flat

    flat_records = [flatten(r) for r in records if isinstance(r, dict)]

    # Collect all unique keys across records as column headers
    all_keys = list(dict.fromkeys(k for r in flat_records for k in r.keys()))

    wb = Workbook()
    ws = wb.active
    ws.title = sheet_name

    # Write styled header row
    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill("solid", fgColor="375623")
    for col_idx, key in enumerate(all_keys, start=1):
        cell = ws.cell(row=1, column=col_idx, value=key)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center")

    # Write data rows
    for row_idx, record in enumerate(flat_records, start=2):
        for col_idx, key in enumerate(all_keys, start=1):
            ws.cell(row=row_idx, column=col_idx, value=record.get(key, "N/A"))

    wb.save(output_path)
    print(f"Written {len(flat_records)} rows x {len(all_keys)} columns to '{output_path}'.")


# --- Quick test (public placeholder API) ---
if __name__ == "__main__":
    fetch_to_excel("https://jsonplaceholder.typicode.com/users", "api_output.xlsx")