# MagnaCare In-Network JSON to Excel

A Python script that reads a zipped in-network price transparency JSON file
and converts it to Excel.

## Features
- Reads the JSON directly from the ZIP, without unzipping
- Streams large files with `ijson`
- Creates column names from the fields in the data
- Splits rows across sheets when Excel's row limit is reached

## Requirements
```bash
pip install ijson xlsxwriter
```

## Usage
1. Put `MagnaCarePPO_In-Network.zip` in the same folder as the script.
2. Run:
```bash
python json_to_excel.py
```

## Output
`magnacare_auto_columns.xlsx`, with `Rates` and `Providers` sheets.

## Note
Data files are not included in this repository.
