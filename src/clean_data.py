"""
clean_data.py
-------------
Reads the messy file and fixes it, step by step.
Every fix is written into a "cleaning log" so we can show it in the report.
"""

import pandas as pd

TEXT_COLUMNS = ["Customer Name", "Product", "Category", "Region"]
NUMBER_COLUMNS = ["Quantity", "Price", "Total Sales"]

# ------------------------------------------------------------------
# COLUMN TRANSLATION TABLE
# Different files use different names for the same thing.
# Left side  = a name we might find in a file (written in small letters)
# Right side = the standard name the rest of our code uses
# To support a new file, just add its column names here.
# ------------------------------------------------------------------
COLUMN_NAMES = {
    # Order ID
    "order id": "Order ID", "order no": "Order ID", "order number": "Order ID",
    "invoice id": "Order ID", "invoice no": "Order ID", "invoice number": "Order ID",
    "bill no": "Order ID", "transaction id": "Order ID",
    # Order Date
    "order date": "Order Date", "date": "Order Date", "sale date": "Order Date",
    "sales date": "Order Date", "invoice date": "Order Date", "purchase date": "Order Date",
    "transaction date": "Order Date",
    # Customer Name
    "customer name": "Customer Name", "customer": "Customer Name", "client": "Customer Name",
    "client name": "Customer Name", "buyer": "Customer Name", "buyer name": "Customer Name",
    # Product
    "product": "Product", "product name": "Product", "item": "Product", "item name": "Product",
    # Category
    "category": "Category", "product category": "Category", "item category": "Category",
    "type": "Category", "product type": "Category",
    # Region
    "region": "Region", "zone": "Region", "area": "Region", "sales region": "Region",
    # Quantity
    "quantity": "Quantity", "qty": "Quantity", "units": "Quantity", "units sold": "Quantity",
    "quantity sold": "Quantity", "no of units": "Quantity",
    # Price
    "price": "Price", "unit price": "Price", "price per unit": "Price", "rate": "Price",
    "selling price": "Price", "mrp": "Price",
    # Total Sales
    "total sales": "Total Sales", "total": "Total Sales", "amount": "Total Sales",
    "total amount": "Total Sales", "sales": "Total Sales", "sales amount": "Total Sales",
    "revenue": "Total Sales", "net amount": "Total Sales",
}

# The program cannot work without these columns
REQUIRED_COLUMNS = ["Order Date", "Product", "Quantity", "Price"]
# If these are missing, we can still work: we create them
OPTIONAL_TEXT_COLUMNS = ["Customer Name", "Category", "Region"]


def load_data(file_path):
    """Read a CSV or Excel file into a pandas DataFrame (a table)."""
    if file_path.endswith(".csv"):
        return pd.read_csv(file_path)
    elif file_path.endswith(".xlsx") or file_path.endswith(".xls"):
        return pd.read_excel(file_path)
    else:
        raise ValueError("Please give a .csv or .xlsx file")


def simplify_name(name):
    """'  Unit_Price ' -> 'unit price' so small differences don't matter."""
    name = str(name).strip().lower()
    for symbol in ["_", "-", "."]:
        name = name.replace(symbol, " ")
    return " ".join(name.split())        # also turns double spaces into one space


def standardize_columns(df, log):
    """Rename the file's columns to our standard names, using COLUMN_NAMES."""
    new_names = {}
    for column in df.columns:
        standard = COLUMN_NAMES.get(simplify_name(column))
        # Rename only if we know this name and haven't already used that standard name
        if standard is not None and standard not in new_names.values():
            new_names[column] = standard

    df = df.rename(columns=new_names)
    for old, new in new_names.items():
        if old != new:
            log.append(["Columns", f"Column '{old}' renamed to '{new}'", 1])

    # Stop with a clear message if an essential column is missing
    missing = [c for c in REQUIRED_COLUMNS if c not in df.columns]
    if missing:
        raise ValueError(
            "These required columns were not found: " + ", ".join(missing) + "\n"
            "Columns in your file: " + ", ".join(str(c) for c in df.columns) + "\n"
            "Fix: rename them in your file, or add your names to COLUMN_NAMES in src/clean_data.py"
        )

    # Create optional columns that are missing, so the rest of the code still works
    for column in OPTIONAL_TEXT_COLUMNS:
        if column not in df.columns:
            df[column] = "Unknown"
            log.append(["Columns", f"Column '{column}' not in file, created as 'Unknown'", len(df)])
    if "Total Sales" not in df.columns:
        df["Total Sales"] = None         # will be calculated as Quantity x Price later
        log.append(["Columns", "Column 'Total Sales' not in file, will be calculated", len(df)])
    return df


def add_order_ids_if_missing(df, log):
    """Some files have no Order ID. Give each row one: ORD-1, ORD-2, ..."""
    if "Order ID" not in df.columns:
        df.insert(0, "Order ID", ["ORD-" + str(i + 1) for i in range(len(df))])
        log.append(["Columns", "Column 'Order ID' not in file, created (ORD-1, ORD-2, ...)", len(df)])
    return df


def put_columns_in_order(df):
    """Standard columns first, then any extra columns the file had."""
    standard = ["Order ID", "Order Date", "Customer Name", "Product", "Category",
                "Region", "Quantity", "Price", "Total Sales"]
    extras = [c for c in df.columns if c not in standard]
    return df[standard + extras]


def remove_duplicates(df, log):
    """Remove rows that are exact copies of another row."""
    rows_before = len(df)
    df = df.drop_duplicates()            # keeps the first copy, removes the rest
    removed = rows_before - len(df)
    log.append(["Duplicates", "Exact duplicate rows removed", removed])
    return df


def fix_text(df, log):
    """Remove extra spaces and make capital letters consistent (Title Case)."""
    for column in TEXT_COLUMNS:
        before = df[column].copy()
        # .str.strip() removes spaces at the start/end
        # .str.title() makes "nORTH" -> "North" and "aarav shah" -> "Aarav Shah"
        df[column] = df[column].str.strip().str.title()
        # Count how many cells actually changed (ignore empty cells)
        changed = ((before != df[column]) & before.notnull()).sum()
        log.append(["Text Fix", f"'{column}' values fixed (spaces / capital letters)", int(changed)])
    return df


def fix_numbers(df, log):
    """
    Number columns sometimes contain text like "₹49,192".
    Python cannot do maths on text, so we remove the ₹ sign, commas and spaces,
    then turn the column into real numbers.
    """
    for column in NUMBER_COLUMNS:
        original = df[column]
        # Step 1: turn everything into text and remove ₹ , and spaces
        text = original.astype(str).str.replace("₹", "").str.replace(",", "").str.strip()
        # Step 2: turn the text into numbers. errors="coerce" means:
        # "if something still isn't a number, make it empty (NaN) instead of crashing"
        numbers = pd.to_numeric(text, errors="coerce")

        # Count cells that were text before but are numbers now (₹ / commas removed)
        was_number = pd.to_numeric(original, errors="coerce").notnull()
        fixed = (numbers.notnull() & ~was_number).sum()
        # Count cells that had something in them but still could not be read
        unreadable = (original.notnull() & numbers.isnull()).sum()

        df[column] = numbers
        log.append(["Numbers", f"'{column}' values cleaned (removed ₹ / commas)", int(fixed)])
        if unreadable > 0:
            log.append(["Numbers", f"'{column}' values unreadable, treated as missing", int(unreadable)])
    return df


def fix_dates(df, log):
    """Dates come in 3 formats. Convert all of them into one real date."""
    # If the file was Excel, the dates may ALREADY be real dates. Nothing to fix then.
    if pd.api.types.is_datetime64_any_dtype(df["Order Date"]):
        log.append(["Dates", "Dates were already real dates (no change needed)", len(df)])
        return df

    # Excel can also mix real dates and text in one column. Turn real dates
    # into "YYYY-MM-DD" text first, so the 3 formats below can read them.
    def to_text(value):
        if hasattr(value, "strftime"):
            return value.strftime("%Y-%m-%d")
        return str(value)

    text = df["Order Date"].apply(to_text).str.strip()

    # Try each format separately. errors="coerce" means:
    # "if this row is not in this format, put NaT (empty date) instead of crashing"
    format_1 = pd.to_datetime(text, format="%Y-%m-%d", errors="coerce")   # 2024-03-05
    format_2 = pd.to_datetime(text, format="%d/%m/%Y", errors="coerce")   # 05/03/2024
    format_3 = pd.to_datetime(text, format="%d-%b-%Y", errors="coerce")   # 05-Mar-2024
    format_4 = pd.to_datetime(text, format="%d-%m-%Y", errors="coerce")   # 05-03-2024

    # Use format 1 where it worked, otherwise format 2, then 3, then 4
    df["Order Date"] = format_1.fillna(format_2).fillna(format_3).fillna(format_4)

    # Only log a format if the file actually had dates in it
    counts = [
        ("Dates in YYYY-MM-DD format", format_1),
        ("Dates in DD/MM/YYYY format converted", format_2),
        ("Dates in DD-Mon-YYYY format converted", format_3),
        ("Dates in DD-MM-YYYY format converted", format_4),
    ]
    for description, parsed in counts:
        if parsed.notnull().sum() > 0:
            log.append(["Dates", description, int(parsed.notnull().sum())])

    bad_dates = df["Order Date"].isnull().sum()
    if bad_dates > 0:
        df = df.dropna(subset=["Order Date"])
    log.append(["Dates", "Rows dropped because date could not be read", int(bad_dates)])
    return df


def fill_missing_values(df, log):
    """Fill empty cells with sensible values."""
    # 1. Unknown customer / region -> write "Unknown"
    for column in ["Customer Name", "Region"]:
        missing = df[column].isnull().sum()
        df[column] = df[column].fillna("Unknown")
        log.append(["Missing Values", f"'{column}' filled with 'Unknown'", int(missing)])

    # 2. Missing category -> every product belongs to one category, so copy the
    #    category from other rows of the same product (e.g. Laptop -> Electronics)
    missing = df["Category"].isnull().sum()
    usual_category = df.groupby("Product")["Category"].transform(
        lambda values: values.mode().iloc[0] if values.notnull().any() else "Unknown"
    )
    df["Category"] = df["Category"].fillna(usual_category)
    log.append(["Missing Values", "'Category' filled from the same product's category", int(missing)])

    # 3. Missing price -> use the usual price of that same product
    missing = df["Price"].isnull().sum()
    usual_price = df.groupby("Product")["Price"].transform("median")
    df["Price"] = df["Price"].fillna(usual_price)
    log.append(["Missing Values", "'Price' filled with that product's usual price", int(missing)])

    # 3. Missing quantity -> if Total Sales is known, Quantity = Total / Price,
    #    otherwise use the median (middle) quantity
    missing = df["Quantity"].isnull().sum()
    df["Quantity"] = df["Quantity"].fillna(round(df["Total Sales"] / df["Price"]))
    df["Quantity"] = df["Quantity"].fillna(df["Quantity"].median())
    df["Quantity"] = df["Quantity"].astype(int)
    log.append(["Missing Values", "'Quantity' filled (from Total / Price or median)", int(missing)])

    # 5. Total Sales should always be Quantity x Price.
    #    Count the empty ones and the wrong ones, then calculate every total again.
    missing = df["Total Sales"].isnull().sum()
    correct_total = df["Quantity"] * df["Price"]
    wrong = (df["Total Sales"].notnull() & ((df["Total Sales"] - correct_total).abs() > 0.01)).sum()
    df["Total Sales"] = correct_total
    log.append(["Missing Values", "'Total Sales' filled as Quantity x Price", int(missing)])
    log.append(["Wrong Values", "'Total Sales' corrected (did not equal Quantity x Price)", int(wrong)])
    return df


def clean_data(file_path):
    """Run every cleaning step. Returns (clean table, cleaning log table)."""
    log = []    # each item: [Step, Description, Count]

    df = load_data(file_path)
    rows_at_start = len(df)
    log.append(["Start", "Rows in raw file", rows_at_start])

    df = standardize_columns(df, log)        # translate column names first
    df = remove_duplicates(df, log)
    df = add_order_ids_if_missing(df, log)   # only after duplicates are gone
    df = put_columns_in_order(df)
    df = fix_text(df, log)
    df = fix_numbers(df, log)
    df = fix_dates(df, log)
    df = fill_missing_values(df, log)

    # Sort by date so the data looks neat, and renumber the rows 0, 1, 2...
    df = df.sort_values("Order Date").reset_index(drop=True)
    log.append(["End", "Rows in cleaned data", len(df)])

    log_df = pd.DataFrame(log, columns=["Step", "Description", "Count"])
    return df, log_df


# Quick test: run this file directly to see the cleaning log
if __name__ == "__main__":
    clean_df, log_df = clean_data("data/raw/messy_sales_data.csv")
    print(log_df.to_string(index=False))
    print()
    print(clean_df.head())
