import csv
import os
import requests
from dotenv import load_dotenv
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

load_dotenv()

URL = "https://euroformat.d5.ua/wapi/Erp_StorageNomenclature/List"
USERNAME = os.getenv("API_USERNAME")
PASSWORD = os.getenv("API_PASSWORD")

COLUMNS = [
    "Nomenclature1CID.Name",
    "Nomenclature1CID.Code",
    "ID",
    "Name",
]

BASE_PAYLOAD = {
    "Columns": COLUMNS,
    "Filters": {
        "FirmID": {"=": 28},
        "Nomenclature1CID": {"!=": None},
        "IsArchive": {"=": 0},
    },
    "Sorts": ["Name"],
    "RowsPerPage": 50,
    "PagesPredict": 1,
    "Language": "ua",
}

OUTPUT_CSV  = "storage_nomenclature.csv"
OUTPUT_XLSX = "storage_nomenclature.xlsx"
DEBUG_MAX_PAGES = None  # None — без обмежень


def fetch_page(session: requests.Session, page: int) -> list[dict]:
    payload = {**BASE_PAYLOAD, "Page": page}
    response = session.post(URL, json=payload)
    response.raise_for_status()
    data = response.json()
    return data["Response"]["Erp_StorageNomenclature"]


def main():
    with requests.Session() as session:
        session.auth = (USERNAME, PASSWORD)

        all_rows: list[dict] = []
        page = 1

        while True:
            print(f"Завантаження сторінки {page}...")
            rows = fetch_page(session, page)
            if not rows:
                break
            all_rows.extend(rows)
            if len(rows) < BASE_PAYLOAD["RowsPerPage"]:
                break
            if DEBUG_MAX_PAGES and page >= DEBUG_MAX_PAGES:
                print(f"[DEBUG] Зупинено на сторінці {page}")
                break
            page += 1

    print(f"Всього записів: {len(all_rows)}")

    with open(OUTPUT_CSV, "w", newline="", encoding="utf-8-sig") as f:
        writer = csv.DictWriter(f, fieldnames=COLUMNS, extrasaction="ignore")
        writer.writeheader()
        writer.writerows(all_rows)
    print(f"Збережено у {OUTPUT_CSV}")

    wb = Workbook()
    ws = wb.active
    ws.title = "Nomenclature"

    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill(fill_type="solid", fgColor="2F75B6")
    header_align = Alignment(horizontal="center", vertical="center", wrap_text=True)

    for col_idx, col_name in enumerate(COLUMNS, start=1):
        cell = ws.cell(row=1, column=col_idx, value=col_name)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_align

    for row in all_rows:
        ws.append([row.get(col) for col in COLUMNS])

    for col_idx in range(1, len(COLUMNS) + 1):
        max_len = max(
            (len(str(ws.cell(row=r, column=col_idx).value or "")) for r in range(1, ws.max_row + 1)),
            default=10,
        )
        ws.column_dimensions[get_column_letter(col_idx)].width = min(max_len + 4, 60)

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions

    wb.save(OUTPUT_XLSX)
    print(f"Збережено у {OUTPUT_XLSX}")


if __name__ == "__main__":
    main()
