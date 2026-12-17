import re
import pandas as pd
import validators


FILE_PATH = "excel_data/Dummy_Supplier_Sites_Demo.xlsx"
DATA_SHEET = "Supplier Sites"
LOOKUPS_SHEET = "Lookups"
ERROR_LOG_PATH = "error.log"


# Helpers -----------------------------------------------------------------------------------------


def is_missing(x) -> bool:
    """
    Validate missing cells
    """
    if x is None:
        return True
    # NaN check (empty cells)
    if isinstance(x, float) and pd.isna(x):
        return True
    # Blankspace/Whitespace
    if isinstance(x, str) and x.strip() == "":
        return True
    return False


def display_value(x) -> str:
    """
    Logging helper to show value
    """
    if is_missing(x):
        return "<missing>"
    return str(x).strip()


def to_int_string(x) -> str | None:
    """
    Helper to accept Excel numeric cells as string for validation
    """
    if is_missing(x):
        return None

    if isinstance(x, (int,)):
        return str(x)

    if isinstance(x, float):
        if x.is_integer():
            return str(int(x))
        return None

    s = str(x).strip()
    if re.fullmatch(r"\d+", s):
        return s
    return None


def log_error(errors: list[str], header: str, value, excel_row: int, message: str):
    """
    Output log helper in format:
    Header (Value), Row (Value), Error Message (Value)
    """
    errors.append(f"{header} ({display_value(value)}), Row ({excel_row}), {message}")


def normalize_str(x) -> str:
    """
    Helper which trims space & turn value to string for comparisons
    """
    return str(x).strip()


# Load Lookups  -----------------------------------------------------------------------------------


def load_lookup_sets(lookups_df: pd.DataFrame):
    """
    For fields that require match to predefined list of values in Lookups sheet, create Python sets for quick
    cross checking
    """
    payment_methods = set(
        lookups_df.get("Payment Method", pd.Series([], dtype=object))
        .dropna()
        .astype(str)
        .str.strip()
        .unique()
    )

    payment_terms = set(
        lookups_df.get("Payment Term", pd.Series([], dtype=object))
        .dropna()
        .astype(str)
        .str.strip()
        .unique()
    )

    currencies = set(
        lookups_df.get("Currencies", pd.Series([], dtype=object))
        .dropna()
        .astype(str)
        .str.strip()
        .unique()
    )

    return payment_methods, payment_terms, currencies


# Validators --------------------------------------------------------------------------------------
# - One validator per header


def validate_legacy_vendor_number(v) -> str | None:
    s = to_int_string(v)
    if s is None:
        return "The value is not a valid number."
    if len(s) != 7:
        return "Legacy Vendor Number must be a 7-digit integer."
    return None


NAME_PATTERN = re.compile(r"^[A-Za-z][A-Za-z'\-\.]*$")


def validate_site_name(v) -> str | None:
    if is_missing(v):
        return "Missing value."
    s = normalize_str(v)
    words = s.split()
    if len(words) < 2:
        return "Site Name should look like a first and last name (2+ words)."
    for w in words:
        if not NAME_PATTERN.fullmatch(w):
            return "Site Name contains invalid characters."
        if not w[0].isupper():
            return "Each name must start with an uppercase letter."
    return None


ADDRESS_ALLOWED = re.compile(r"^[0-9A-Za-z\s\#\/\,\.\-\'\(\)&@:+%]+$")


def validate_address_line(v) -> str | None:
    if is_missing(v):
        return "Missing value."
    s = normalize_str(v)
    if not ADDRESS_ALLOWED.fullmatch(s):
        return "Address contains invalid characters."
    return None


CITY_ALLOWED = re.compile(r"^[A-Za-z,]+(?:[ \-'.][A-Za-z,]+)*$")


def validate_city(v) -> str | None:
    if is_missing(v):
        return "Missing value."
    s = normalize_str(v)
    if not CITY_ALLOWED.fullmatch(s):
        return "City must be letters only (spaces/hyphens allowed), no numbers."
    return None


def validate_state(v) -> str | None:
    if is_missing(v):
        return "Missing value."
    s = normalize_str(v)
    if not re.fullmatch(r"[A-Z]{2,3}", s):
        return "State must be 2–3 uppercase letters."
    return None


ZIP_ALLOWED = re.compile(r"^[A-Za-z0-9\s\-]+$")


def validate_zip(v) -> str | None:
    if is_missing(v):
        return "Missing value."
    s = normalize_str(v)
    if not ZIP_ALLOWED.fullmatch(s):
        return "ZIP Code contains invalid characters."
    return None


def validate_country(v) -> str | None:
    if is_missing(v):
        return "Missing value."
    s = normalize_str(v)
    if not re.fullmatch(r"[A-Z]{2}", s):
        return "Country must be 2 uppercase letters."
    return None


def validate_area_code(v) -> str | None:
    s = to_int_string(v)
    if s is None:
        return "Area Code must be numeric."
    if not re.fullmatch(r"\d{1}", s):
        return "Area Code must be exactly 1 digit."
    return None


def validate_phone_number(v) -> str | None:
    s = to_int_string(v)
    if s is None:
        return "Phone Number must be numeric."
    if not re.fullmatch(r"\d{8}", s):
        return "Phone Number must be exactly 8 digits."
    return None


def validate_payment_method(v, allowed_methods: set[str]) -> str | None:
    if is_missing(v):
        return "Missing value."
    s = normalize_str(v)
    if s not in allowed_methods:
        return f"Payment Method must match one of Lookups values. Got '{s}'."
    return None


def validate_payment_priority(v) -> str | None:
    s = to_int_string(v)
    if s is None:
        return "Payment Priority must be numeric."
    if s not in {"10", "11"}:
        return "Payment Priority must be exactly 10 or 11."
    return None


def validate_payment_terms(v, allowed_terms: set[str]) -> str | None:
    if is_missing(v):
        return "Missing value."
    s = normalize_str(v)
    if s not in allowed_terms:
        return "Payment Terms must match one of the Lookups 'Payment Term' options."
    return None


def validate_currency(v, allowed_currencies: set[str], field_name: str) -> str | None:
    if is_missing(v):
        return "Missing value."
    s = normalize_str(v)
    if not re.fullmatch(r"[A-Z]{3}", s):
        return f"{field_name} must be 3 uppercase letters."
    if s not in allowed_currencies:
        return f"{field_name} must match one of the Lookups currency codes."
    return None


def validate_email(v) -> str | None:
    if is_missing(v):
        return "Missing value."
    s = normalize_str(v)
    if not validators.email(s):
        return "Email Address is not a valid email."
    return None


# Main Validation Runner --------------------------------------------------------------------------


def main():
    df = pd.read_excel(FILE_PATH, sheet_name=DATA_SHEET)
    lookups_df = pd.read_excel(FILE_PATH, sheet_name=LOOKUPS_SHEET)
    payment_methods, payment_terms, currencies = load_lookup_sets(lookups_df)

    # Skip the instruction row that templates often place under the header.
    # It is detected by a non-numeric Legacy Vendor Number in the first data row.
    if "Legacy Vendor Number" in df.columns:
        first_val = df.iloc[0]["Legacy Vendor Number"]
        if to_int_string(first_val) is None:
            df = df.iloc[1:].copy()

    # List to collect errors (to eventually write into file)
    errors: list[str] = []

    # Run each column's validator and log any errors
    # * Excel row number = pandas dataframe index + 2 (since row 1 is header)
    for idx, row in df.iterrows():
        excel_row = idx + 2

        if "Legacy Vendor Number" in df.columns:
            msg = validate_legacy_vendor_number(row["Legacy Vendor Number"])
            if msg:
                log_error(
                    errors,
                    "Legacy Vendor Number",
                    row["Legacy Vendor Number"],
                    excel_row,
                    msg,
                )

        if "Site Name (Unique Identifier)" in df.columns:
            msg = validate_site_name(row["Site Name (Unique Identifier)"])
            if msg:
                log_error(
                    errors,
                    "Site Name (Unique Identifier)",
                    row["Site Name (Unique Identifier)"],
                    excel_row,
                    msg,
                )

        # Address Line 1
        # * Address Line 2-4 are optionally validated - only if present
        for col in [
            "Address Line 1",
            "Address Line 2",
            "Address Line 3",
            "Address Line 4",
        ]:
            if col in df.columns:
                v = row[col]
                if col == "Address Line 1":
                    msg = validate_address_line(v)
                    if msg:
                        log_error(errors, col, v, excel_row, msg)
                else:
                    if not is_missing(v):
                        msg = validate_address_line(v)
                        if msg:
                            log_error(errors, col, v, excel_row, msg)

        if "City" in df.columns:
            msg = validate_city(row["City"])
            if msg:
                log_error(errors, "City", row["City"], excel_row, msg)

        if "State" in df.columns:
            msg = validate_state(row["State"])
            if msg:
                log_error(errors, "State", row["State"], excel_row, msg)

        if "ZIP Code" in df.columns:
            msg = validate_zip(row["ZIP Code"])
            if msg:
                log_error(errors, "ZIP Code", row["ZIP Code"], excel_row, msg)

        if "Country" in df.columns:
            msg = validate_country(row["Country"])
            if msg:
                log_error(errors, "Country", row["Country"], excel_row, msg)

        if "Area Code" in df.columns:
            msg = validate_area_code(row["Area Code"])
            if msg:
                log_error(errors, "Area Code", row["Area Code"], excel_row, msg)

        if "Phone Number" in df.columns:
            msg = validate_phone_number(row["Phone Number"])
            if msg:
                log_error(errors, "Phone Number", row["Phone Number"], excel_row, msg)

        if "Payment Method" in df.columns:
            msg = validate_payment_method(row["Payment Method"], payment_methods)
            if msg:
                log_error(
                    errors, "Payment Method", row["Payment Method"], excel_row, msg
                )

        if "Payment Priority" in df.columns:
            msg = validate_payment_priority(row["Payment Priority"])
            if msg:
                log_error(
                    errors, "Payment Priority", row["Payment Priority"], excel_row, msg
                )

        if "Payment Terms" in df.columns:
            msg = validate_payment_terms(row["Payment Terms"], payment_terms)
            if msg:
                log_error(errors, "Payment Terms", row["Payment Terms"], excel_row, msg)

        if "Invoice Currency" in df.columns:
            msg = validate_currency(
                row["Invoice Currency"], currencies, "Invoice Currency"
            )
            if msg:
                log_error(
                    errors, "Invoice Currency", row["Invoice Currency"], excel_row, msg
                )

        if "Payment Currency" in df.columns:
            msg = validate_currency(
                row["Payment Currency"], currencies, "Payment Currency"
            )
            if msg:
                log_error(
                    errors, "Payment Currency", row["Payment Currency"], excel_row, msg
                )

        if "Email Address" in df.columns:
            msg = validate_email(row["Email Address"])
            if msg:
                log_error(errors, "Email Address", row["Email Address"], excel_row, msg)

    with open(ERROR_LOG_PATH, "w", encoding="utf-8") as f:
        for line in errors:
            f.write(line + "\n")

    print(f"Found {len(errors)} errors")
    print(f"Wrote error log to: {ERROR_LOG_PATH}")


if __name__ == "__main__":
    main()