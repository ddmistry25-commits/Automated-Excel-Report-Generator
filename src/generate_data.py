"""
generate_data.py
----------------
Creates a MESSY sample sales file so the cleaning code has real problems to fix.

The file has exactly 1,245 rows:
    1,200 unique orders  +  45 duplicate rows  =  1,245 rows

Problems we add on purpose:
    - 45 exact duplicate rows
    - Missing values in Customer Name, Region, Quantity, Price and Total Sales
    - Dates written in 3 different formats
    - Messy text: extra spaces and random CAPITAL / small letters
"""

import random
import os
import pandas as pd

# A "seed" makes the random numbers the same every time we run the script.
# So you (and anyone on GitHub) always get the exact same messy file.
random.seed(42)

NUMBER_OF_UNIQUE_ORDERS = 1200
NUMBER_OF_DUPLICATES = 45

# Where the messy file will be saved
OUTPUT_FILE = os.path.join("data", "raw", "messy_sales_data.csv")

# Each product has a category and a fixed price (in Rupees)
PRODUCTS = {
    "Wireless Mouse":       ("Electronics", 799),
    "Bluetooth Speaker":    ("Electronics", 2499),
    "Laptop Stand":         ("Electronics", 1299),
    "Smart Watch":          ("Electronics", 4999),
    "Wireless Earbuds":     ("Electronics", 3499),
    "Power Bank":           ("Electronics", 1599),
    "Office Chair":         ("Furniture", 8999),
    "Study Table":          ("Furniture", 6499),
    "Book Shelf":           ("Furniture", 4299),
    "Desk Lamp":            ("Furniture", 1199),
    "Cotton T-Shirt":       ("Clothing", 499),
    "Denim Jeans":          ("Clothing", 1499),
    "Running Shoes":        ("Clothing", 2999),
    "Winter Jacket":        ("Clothing", 3999),
    "Notebook Pack":        ("Stationery", 249),
    "Gel Pen Set":          ("Stationery", 199),
    "Office Backpack":      ("Stationery", 1799),
    "Desk Organizer":       ("Stationery", 699),
    "Coffee Maker":         ("Home Appliances", 3299),
    "Electric Kettle":      ("Home Appliances", 1399),
    "Mixer Grinder":        ("Home Appliances", 4599),
    "Air Fryer":            ("Home Appliances", 6999),
}

REGIONS = ["North", "South", "East", "West", "Central"]

FIRST_NAMES = ["Aarav", "Vivaan", "Aditya", "Priya", "Ananya", "Rohan", "Sneha",
               "Karan", "Isha", "Rahul", "Neha", "Arjun", "Pooja", "Vikram",
               "Kavya", "Siddharth", "Riya", "Manish", "Divya", "Amit"]
LAST_NAMES = ["Sharma", "Patel", "Mehta", "Iyer", "Reddy", "Gupta", "Shah",
              "Nair", "Joshi", "Desai", "Kulkarni", "Singh", "Verma", "Rao"]


def make_messy_text(text):
    """Randomly spoil a piece of text: extra spaces or wrong capital letters."""
    choice = random.randint(1, 10)
    if choice == 1:
        return text.upper()              # "NORTH"
    elif choice == 2:
        return text.lower()              # "north"
    elif choice == 3:
        return "  " + text + "   "       # "  North   "
    elif choice == 4:
        return " " + text.lower() + " "  # " north "
    else:
        return text                      # 60% of the time keep it clean


def make_date_text(day, month, year):
    """Write the date in one of 3 different formats (picked at random)."""
    month_names = ["Jan", "Feb", "Mar", "Apr", "May", "Jun",
                   "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
    choice = random.randint(1, 3)
    if choice == 1:
        return f"{year}-{month:02d}-{day:02d}"                     # 2024-03-05
    elif choice == 2:
        return f"{day:02d}/{month:02d}/{year}"                     # 05/03/2024
    else:
        return f"{day:02d}-{month_names[month - 1]}-{year}"        # 05-Mar-2024


def create_clean_orders():
    """Create 1,200 normal (correct) orders as a list of dictionaries."""
    orders = []
    product_names = list(PRODUCTS.keys())

    for i in range(NUMBER_OF_UNIQUE_ORDERS):
        product = random.choice(product_names)
        category, price = PRODUCTS[product]
        quantity = random.randint(1, 10)

        month = random.randint(1, 12)
        day = random.randint(1, 28)      # 28 so every month is valid

        order = {
            "Order ID": f"ORD-{10001 + i}",
            "Order Date": make_date_text(day, month, 2024),
            "Customer Name": random.choice(FIRST_NAMES) + " " + random.choice(LAST_NAMES),
            "Product": product,
            "Category": category,
            "Region": random.choice(REGIONS),
            "Quantity": quantity,
            "Price": price,
            "Total Sales": quantity * price,
        }
        orders.append(order)
    return orders


def add_messy_text(orders):
    """Spoil the text columns in some rows."""
    for order in orders:
        order["Customer Name"] = make_messy_text(order["Customer Name"])
        order["Product"] = make_messy_text(order["Product"])
        order["Category"] = make_messy_text(order["Category"])
        order["Region"] = make_messy_text(order["Region"])


def add_missing_values(orders):
    """Blank out some cells. None becomes an empty cell in the CSV file."""
    # (column name, how many cells to blank out)
    missing_plan = [
        ("Customer Name", 30),
        ("Region", 25),
        ("Quantity", 20),
        ("Price", 18),
        ("Total Sales", 15),
    ]
    for column, how_many in missing_plan:
        # random.sample picks DIFFERENT rows, so we blank exactly 'how_many' cells
        chosen_rows = random.sample(range(len(orders)), how_many)
        for row_number in chosen_rows:
            orders[row_number][column] = None


def add_duplicates(orders):
    """Copy 45 random rows and add the copies to the end, then shuffle."""
    chosen_rows = random.sample(range(len(orders)), NUMBER_OF_DUPLICATES)
    for row_number in chosen_rows:
        copy_of_row = dict(orders[row_number])   # an exact copy
        orders.append(copy_of_row)
    random.shuffle(orders)                       # mix them in so they are hidden


def main():
    orders = create_clean_orders()
    add_messy_text(orders)
    add_missing_values(orders)
    add_duplicates(orders)

    # Turn the list of dictionaries into a table (DataFrame) and save as CSV
    df = pd.DataFrame(orders)
    os.makedirs(os.path.dirname(OUTPUT_FILE), exist_ok=True)
    df.to_csv(OUTPUT_FILE, index=False)

    print("Messy sample data created!")
    print("Saved to:", OUTPUT_FILE)
    print("Total rows:", len(df))
    print("Duplicate rows:", df.duplicated().sum())
    print("Missing values per column:")
    print(df.isnull().sum())


# This line means: run main() only when we run THIS file directly
if __name__ == "__main__":
    main()
