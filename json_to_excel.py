import csv
import gzip
import zipfile

import ijson
from openpyxl import Workbook

ZIP_PATH = "MagnaCarePPO_In-Network.zip"#inpuit file
CSV_PATH = "output.csv"
EXCEL_PATH = "output.xlsx"
MAX_ROWS = 1_048_575  # data rows per Excel sheet

# "JSON field": "Excel column name"
COLUMNS = {
    "billing_code_type": "Code Type",
    "billing_code": "Billing Code",
    "name": "Service Name",
    "provider_references": "Provider Reference IDs",
    "negotiated_type": "Negotiated Type",
    "negotiated_rate": "Negotiated Rate",
    "billing_class": "Billing Class",
    "service_code": "Place of Service",
    "billing_code_modifier": "Modifier",
    "expiration_date": "Expiration Date",
}

#turns list into text with comma separated values
def join(values):
    return "|".join(map(str, values or []))

#converts zip file to csv file
def zip_to_csv():
    count = 0
    with zipfile.ZipFile(ZIP_PATH) as z, \
         open(CSV_PATH, "w", newline="", encoding="utf-8-sig") as out:
        writer = csv.DictWriter(out, fieldnames=list(COLUMNS), extrasaction="ignore")
        writer.writeheader()
        for filename in z.namelist():
            lower = filename.lower()
            if not lower.endswith((".json", ".json.gz")) or filename.startswith("__MACOSX/"):
                continue
            print(f"Reading {filename}")
            with z.open(filename) as raw:
                f = gzip.open(raw) if lower.endswith(".gz") else raw
                for item in ijson.items(f, "in_network.item", use_float=True):
                    for rate in item.get("negotiated_rates", []):
                        for price in rate.get("negotiated_prices", []):
                            row = {**item, **price}
                            row["provider_references"] = join(rate.get("provider_references"))
                            row["service_code"] = join(price.get("service_code"))
                            row["billing_code_modifier"] = join(price.get("billing_code_modifier"))
                            writer.writerow(row)
                            count += 1
    print(f"Created {CSV_PATH} with {count} rows")

#convert csv file to excel file
def csv_to_excel():
    book = Workbook(write_only=True)
    sheet, rows = None, 0
    headers = list(COLUMNS.values())
    with open(CSV_PATH, newline="", encoding="utf-8-sig") as f:
        for record in csv.DictReader(f):
            if sheet is None or rows == MAX_ROWS:
                sheet = book.create_sheet(f"Data {len(book.worksheets) + 1}")
                sheet.append(headers)#add headings
                rows = 0
            if record["negotiated_rate"]:
                record["negotiated_rate"] = float(record["negotiated_rate"])
            sheet.append([record[key] for key in COLUMNS])
            rows += 1
    if sheet is None:
        book.create_sheet("Data 1").append(headers)
    book.save(EXCEL_PATH)
    print(f"Created {EXCEL_PATH}")

#start of the program
if __name__ == "__main__":
    zip_to_csv()
    csv_to_excel()