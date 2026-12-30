import json
import zipfile

import ijson
import xlsxwriter

ZIP_PATH = "MagnaCarePPO_In-Network.zip"
EXCEL_PATH = "magnacare_auto_columns.xlsx"
MAX_ROWS = 1_048_575  # data rows per sheet (header takes one row)

# scrub rules: text in the file -> number code (keys in lower case) ----
CODES = {
    "billing_class": {"institutional": 1, "professional": 2},
    "negotiation_arrangement": {"ffs": 1, "bundle": 2, "capitation": 3},
    "negotiated_type": {"negotiated": 1, "derived": 2, "fee schedule": 3,
                        "percentage": 4, "per diem": 5},
    "billing_code_type": {"cpt": 1, "hipps": 2, "ms-drg": 3, "rc": 4,
                          "local": 5, "icd": 6, "hcpcs": 7, "cdt": 8,
                          "apc": 9},
    "tin.type": {"ein": 1, "npi": 2},
}

# column header used in Excel
NAMES = {
    "billing_class": "bCLs",
    "negotiation_arrangement": "negA",
    "negotiated_type": "negT",
    "billing_code_type": "bCT",
    "negotiated_rate": "negR",
    "billing_code_modifier": "bCModifier",
    "service_code": "svcCode",
    "tin.value": "TIN",
    "tin.type": "tinT",
}

TIN_DIGITS = {1: 9, 2: 10}  # EIN = 9 digits, NPI = 10 digits
problems = set()            # values that did not match the rules


def scrub(row):
    """Replace words with number codes and clean the TIN."""
    for field, mapping in CODES.items():
        value = row.get(field)
        if value is None:
            continue
        code = mapping.get(str(value).strip().lower())
        if code is None:
            problems.add(f"{NAMES[field]}: no code for {value!r}")
        else:
            row[field] = code

    tin = row.get("tin.value")
    if tin is not None:
        tin = str(tin).replace("-", "").strip()  # stays text, keeps zeros
        row["tin.value"] = tin
        digits = TIN_DIGITS.get(row.get("tin.type"))
        if digits and not (tin.isdigit() and len(tin) == digits):
            problems.add(f"TIN {tin!r} is not {digits} digits")
    return row


def read(path):
    """Read one object at a time from the JSON inside the zip."""
    with zipfile.ZipFile(ZIP_PATH) as z, z.open(z.namelist()[0]) as f:
        yield from ijson.items(f, path, use_float=True)


def flatten(data, skip=None, prefix=""):
    """Turn nested data into {column: value}. 'tin': {'value': x} -> 'tin.value'."""
    row = {}
    for key, value in data.items():
        if key == skip:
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
                yield scrub({**shared, **flatten(price)})


def provider_rows():
    """One row per NPI."""
    for ref in read("provider_references.item"):
        shared = flatten(ref, skip="provider_groups")
        for group in ref.get("provider_groups", []):
            for npi in group.get("npi") or [None]:
                yield scrub({**shared, **flatten({**group, "npi": npi})})


def title(field):
    """Short name if defined, else 'billing_code' -> 'Billing Code'."""
    if field in NAMES:
        return NAMES[field]
    words = field.replace(".", " ").replace("_", " ").split()
    return " ".join(w.upper() if w in ("npi", "tin", "id") else w.capitalize()
                    for w in words)


def write_sheets(book, name, make_rows):
    # collect every field name found in the data
    columns = {}                             # a dict keeps the order
    for row in make_rows():
        columns.update(dict.fromkeys(row))
    columns = list(columns)
    print(f"{name} columns: {[title(c) for c in columns]}")

    # write the data under those names
    bold = book.add_format({"bold": True})
    number, count, total = 0, MAX_ROWS, 0
    for row in make_rows():
        if count == MAX_ROWS:      # start a new sheet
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
    if problems:
        print(f"\n{len(problems)} values to check (first 50):")
        for p in sorted(problems)[:50]:
            print(" ", p)


if __name__ == "__main__":
    main()