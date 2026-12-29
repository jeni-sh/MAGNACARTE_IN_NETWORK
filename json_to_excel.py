import json
import zipfile

import ijson
import xlsxwriter

ZIP_PATH = "MagnaCarePPO_In-Network.zip"
EXCEL_PATH = "magnacare_auto_columns.xlsx"
MAX_ROWS = 1_048_575  # data rows per sheet (header takes one row)


def read(path):
    """Read one object at a time from the JSON inside the zip."""
    with zipfile.ZipFile(ZIP_PATH) as z, z.open(z.namelist()[0]) as f:
        yield from ijson.items(f, path, use_float=True)


def flatten(data, skip=None, prefix=""):
    """Turn nested data into {column: value}. 'tin': {'value': x} -> 'tin.value'."""
    row = {}
    for key, value in data.items():
        if key == skip:                      # handled at the next level
            continue
        name = prefix + key
        if isinstance(value, dict):
            row.update(flatten(value, prefix=name + "."))
        elif isinstance(value, list):
            if any(isinstance(v, (dict, list)) for v in value):
                row[name] = json.dumps(value)
            else:
                row[name] = "|".join(map(str, value))
        else:
            row[name] = value
    return row


def rate_rows():
    """One row per negotiated price."""
    for item in read("in_network.item"):
        service = flatten(item, skip="negotiated_rates")
        for group in item.get("negotiated_rates", []):
            shared = {**service, **flatten(group, skip="negotiated_prices")}
            for price in group.get("negotiated_prices", []):
                yield {**shared, **flatten(price)}


def provider_rows():
    """One row per NPI."""
    for ref in read("provider_references.item"):
        shared = flatten(ref, skip="provider_groups")
        for group in ref.get("provider_groups", []):
            for npi in group.get("npi") or [None]:
                yield {**shared, **flatten({**group, "npi": npi})}


def title(field):
    """'billing_code' -> 'Billing Code', 'tin.value' -> 'TIN Value'."""
    words = field.replace(".", " ").replace("_", " ").split()
    return " ".join(w.upper() if w in ("npi", "tin", "id") else w.capitalize()
                    for w in words)


def write_sheets(book, name, make_rows):
    # Pass 1: collect every field name found in the data
    columns = {}                             # a dict keeps the order
    for row in make_rows():
        columns.update(dict.fromkeys(row))
    columns = list(columns)
    print(f"{name} columns: {columns}")

    # Pass 2: write the data under those names
    bold = book.add_format({"bold": True})
    number, count, total = 0, MAX_ROWS, 0
    for row in make_rows():
        if count == MAX_ROWS:                # start a new sheet
            number += 1
            count = 0
            sheet = book.add_worksheet(f"{name} {number}")
            sheet.freeze_panes(1, 0)
            sheet.set_column(0, len(columns) - 1, 22)
            sheet.write_row(0, 0, [title(c) for c in columns], bold)
        count += 1
        total += 1
        sheet.write_row(count, 0, [row.get(c) for c in columns])
    print(f"{name}: {total} rows")


def main():
    book = xlsxwriter.Workbook(EXCEL_PATH, {"constant_memory": True,
                                            "strings_to_urls": False,
                                            "strings_to_formulas": False})
    write_sheets(book, "Rates", rate_rows)
    write_sheets(book, "Providers", provider_rows)
    print("Saving, please wait...")
    book.close()
    print(f"Created {EXCEL_PATH}")


if __name__ == "__main__":
    main()