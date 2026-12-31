# FULL FORMS
# SQL  = Structured Query Language
# DDL  = Data Definition Language (commands that create tables)
# ID   = Identifier
# NPI  = National Provider Identifier
# TIN  = Taxpayer Identification Number
# PPO  = Preferred Provider Organization
# DRG  = Diagnosis Related Group
# Likely meanings of the data columns (please confirm with your data source):
# neg_a = negotiation arrangement     neg_t = negotiated type
# neg_r = negotiated rate             bct   = billing code type
# bcls  = billing class               bc_modifier = billing code modifier
# svc_code = service code (place of service)
# tin_type = type of Taxpayer Identification Number

# WHY: openpyxl reads Excel files; pymysql lets Python talk to MariaDB
import openpyxl
import pymysql
import os

# WHY: settings are kept at the top so they are easy to change
# Change these three
FILE = r"magnacare_auto_columns.xlsx"
PASSWORD = os.environ["DB_PASSWORD"]
DATABASE = "mydb"

# WHY: the rates table holds both Rates sheets, as their columns are the same.
# Billing codes are text to keep leading zeros; DECIMAL keeps money exact.
RATES_DDL = """
CREATE TABLE rates (
    id BIGINT AUTO_INCREMENT PRIMARY KEY,
    source_sheet VARCHAR(20),
    neg_a INT,
    name VARCHAR(255),
    bct VARCHAR(10),
    billing_code_type_version INT,
    billing_code VARCHAR(10),
    description VARCHAR(255),
    provider_references TEXT,
    setting VARCHAR(20),
    neg_t INT,
    neg_r DECIMAL(14,4),
    expiration_date DATE,
    svc_code INT,
    bcls INT,
    bc_modifier VARCHAR(5),
    additional_information VARCHAR(255)
)"""

# WHY: provider details are different data, so they get their own table
PROVIDERS_DDL = """
CREATE TABLE providers (
    id BIGINT AUTO_INCREMENT PRIMARY KEY,
    source_sheet VARCHAR(20),
    provider_group_id BIGINT,
    network_name VARCHAR(50),
    npi BIGINT,
    tin_type INT,
    tin VARCHAR(10),
    tin_business_name VARCHAR(100)
)"""

# WHY: column names are listed once, in the same order as the Excel columns
RATES_COLS = ("source_sheet, neg_a, name, bct, billing_code_type_version, billing_code, "
              "description, provider_references, setting, neg_t, neg_r, expiration_date, "
              "svc_code, bcls, bc_modifier, additional_information")
PROVIDERS_COLS = ("source_sheet, provider_group_id, network_name, npi, tin_type, tin, "
                  "tin_business_name")


# WHY: inserting many rows at once is much faster than one at a time
# insert(): adds a batch of rows to the given table.
# cur = database cursor, table = table name,
# cols = comma-separated column names, rows = list of rows to add.
def insert(cur, table, cols, rows):
    marks = ",".join(["%s"] * len(rows[0]))
    cur.executemany(f"INSERT INTO {table} ({cols}) VALUES ({marks})", rows)


# Connect to MariaDB
# WHY: every command is sent through this connection
conn = pymysql.connect(host="localhost", user="root", password=PASSWORD,
                       database=DATABASE, charset="utf8mb4")
cur = conn.cursor()
# WHY: strict mode stops the import instead of silently changing bad values
cur.execute("SET SESSION sql_mode='STRICT_ALL_TABLES'")  # stop on bad data
# WHY: tables must exist before data can be loaded
# Create the two tables
cur.execute(RATES_DDL)        # fails if the table already exists
cur.execute(PROVIDERS_DDL)

# WHY: the file has about 2 million rows, too many to load comfortably at once
# Open the Excel file in read-only mode to save memory
wb = openpyxl.load_workbook(FILE, read_only=True, data_only=True)

# WHY: saving in batches limits memory use and shows progress
# Read each sheet and load it in batches of 5,000 rows
for ws in wb.worksheets:
    if ws.title.startswith("Rates"):
        table, cols, width = "rates", RATES_COLS, 15
    elif ws.title.startswith("Providers"):
        table, cols, width = "providers", PROVIDERS_COLS, 6
    else:
        print("Skipped sheet:", ws.title)
        continue

    batch, total = [], 0
    for row in ws.iter_rows(min_row=2, max_col=width, values_only=True):
        values = [None if v == "" else v for v in row]
        values += [None] * (width - len(values))
        if all(v is None for v in values):
            continue
        # Excel drops leading zeros from 9-digit tax IDs; put them back
        if table == "providers" and values[3] == 1 and values[4] is not None:
            values[4] = str(values[4]).zfill(9)
        batch.append([ws.title] + values)
        if len(batch) == 5000:
            insert(cur, table, cols, batch)
            conn.commit()
            total += len(batch)
            batch = []
            print(ws.title, total, "rows", end="\r")
    if batch:
        insert(cur, table, cols, batch)
        conn.commit()
        total += len(batch)
    print(f"{ws.title}: {total} rows imported")

# WHY: indexes speed up searches; building them after loading is faster
# Index the columns used for searching, then close the connection
print("Creating indexes...")
cur.execute("CREATE INDEX idx_rates_code ON rates (billing_code)")
cur.execute("CREATE INDEX idx_prov_group ON providers (provider_group_id)")
conn.close()
print("Done")