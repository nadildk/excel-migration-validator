# Excel Data Migration Validator
 
A Python tool that validates supplier site data in an Excel template before it is loaded into a target system, such as an ERP. It checks every row against field-level business rules and reference lists, then writes a plain-text error log that tells data owners exactly which cell to fix.
 
> No data files are included in this repository. Supply your own workbook, using synthetic test data only.
 
## Project structure
 
```
excel-migration-validator/
├── validate.py          # the validator
├── requirements.txt     # pandas, openpyxl, validators
├── .gitignore           # keeps workbooks and logs out of Git
├── README.md
└── LICENSE              # MIT
```
 
## Why this exists
 
In data migration projects, source data is usually collected in spreadsheet templates and loaded into the new system in bulk. A failed load is expensive: the load has to be investigated, rows are fixed by hand and the load is rerun. Validating the template before the load catches errors early, when they are cheapest to fix, and gives data owners a clear list of corrections instead of a failed batch.
 
## Features
 
- Validates each column with its own rule: format, length, allowed characters and required or optional status
- Checks coded fields (payment method, payment terms, currencies) against a reference list held in a `Lookups` sheet
- Handles common Excel quirks: numbers stored as floats (`1234567.0`), blank cells, whitespace-only cells
- Skips the instruction row that migration templates often place under the header
- Reports the **Excel row number**, not the pandas index, so users can go straight to the cell
- Validates only the columns present, so partial templates still run
 
## Validation rules
 
| Field | Rule | Required |
| --- | --- | --- |
| Legacy Vendor Number | Integer, exactly 7 digits | Yes |
| Site Name (Unique Identifier) | Two or more words, letters only (plus `' - .`), each word capitalised | Yes |
| Address Line 1 | Letters, numbers, spaces and common address punctuation | Yes |
| Address Lines 2–4 | Same as Address Line 1 | No, checked only if filled |
| City | Letters, spaces, hyphens and apostrophes; no digits | Yes |
| State | 2–3 uppercase letters | Yes |
| ZIP Code | Letters, numbers, spaces and hyphens | Yes |
| Country | 2 uppercase letters (ISO 3166-1 alpha-2 style) | Yes |
| Area Code | Exactly 1 digit | Yes |
| Phone Number | Exactly 8 digits | Yes |
| Payment Method | Must match a value in `Lookups` → `Payment Method` | Yes |
| Payment Priority | `10` or `11` | Yes |
| Payment Terms | Must match a value in `Lookups` → `Payment Term` | Yes |
| Invoice Currency | 3 uppercase letters and in `Lookups` → `Currencies` | Yes |
| Payment Currency | 3 uppercase letters and in `Lookups` → `Currencies` | Yes |
| Email Address | Valid email format | Yes |
 
These rules are examples of a typical supplier template. Change them to suit your own target system's requirements (see [Customising the rules](#customising-the-rules)).
 
## Input format
 
The workbook needs two sheets:
 
- **`Supplier Sites`**: one row per supplier site, with the column headers above in row 1. Row 2 may be an instruction row; it is skipped automatically if its Legacy Vendor Number is not a number.
- **`Lookups`**: one column per reference list (`Payment Method`, `Payment Term`, `Currencies`), with the allowed values listed down each column.
 
## Getting started
 
**Requirements:** Python 3.10 or newer.
 
```bash
git clone https://github.com/nadildk/excel-migration-validator.git
cd excel-migration-validator
python3 -m venv .venv
source .venv/bin/activate        # Windows: .venv\Scripts\activate
pip install -r requirements.txt
```
 
Create an `excel_data/` folder and place your workbook in it as `Dummy_Supplier_Sites_Demo.xlsx`, or change `FILE_PATH` at the top of `validate.py`. Then run:
 
```bash
python validate.py
```
 
## Output
 
The script prints a summary:
 
```
Found 12 errors
Wrote error log to: error.log
```
 
`error.log` holds one line per problem, in the format `Header (Value), Row (Excel row), Message`:
 
```
Legacy Vendor Number (12345), Row (4), Legacy Vendor Number must be a 7-digit integer.
City (Melb0urne), Row (7), City must be letters only (spaces/hyphens allowed), no numbers.
Payment Currency (aud), Row (9), Payment Currency must be 3 uppercase letters.
Email Address (<missing>), Row (11), Missing value.
```
 
Empty cells display as `<missing>`.
 
## How it works
 
1. **Load:** reads the data sheet and the lookups sheet with pandas.
2. **Build reference sets:** turns each lookup column into a Python set for fast membership checks.
3. **Skip the instruction row:** drops the first data row if it is not real data.
4. **Validate:** for each row and each column present, calls that column's validator. A validator returns `None` when the value is valid, or an error message when it is not.
5. **Log:** collects every error with its column, value and Excel row, then writes the log file.
 
## Customising the rules
 
Each field has its own small validator function, so rules are easy to change or add:
 
```python
def validate_my_field(v) -> str | None:
    if is_missing(v):
        return "Missing value."
    if not re.fullmatch(r"[A-Z]{4}", normalize_str(v)):
        return "My Field must be 4 uppercase letters."
    return None
```
 
Then add a matching check in `main()`. Helper functions (`is_missing`, `to_int_string`, `normalize_str`) handle blank cells and Excel's number formatting for you.
 
## Limitations and next steps
 
- Rules are hard-coded; moving them to a config file (YAML or JSON) would let non-developers maintain them.
- No cross-row checks yet, such as duplicate Site Names or Legacy Vendor Numbers.
- Output is a text file; a CSV or an annotated copy of the workbook would be easier for data owners to work through.
- Unit tests for each validator would make rule changes safer.
 
## Tech stack
 
Python · pandas · openpyxl · validators · regular expressions
 