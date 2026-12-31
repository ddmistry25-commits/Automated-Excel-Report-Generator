"""
main.py
-------
The ONE file you run. It does everything in order:
    1. Clean the messy data
    2. Analyse it
    3. Build the Excel report

How to run (in the VS Code terminal):
    python main.py
    python main.py path/to/your_file.csv      <- use your own file instead
"""

import os
import sys

# Tell Python it can find our code inside the "src" folder
sys.path.append("src")

from clean_data import clean_data
from analyze_data import analyze
from create_report import create_report

DEFAULT_INPUT = os.path.join("data", "raw", "messy_sales_data.csv")
OUTPUT_FILE = os.path.join("output", "Sales_Report.xlsx")
CLEAN_CSV_FILE = os.path.join("output", "cleaned_sales_data.csv")


def main():
    # If the user typed a file name after "python main.py", use it
    if len(sys.argv) > 1:
        input_file = sys.argv[1]
    else:
        input_file = DEFAULT_INPUT

    if not os.path.exists(input_file):
        print("File not found:", input_file)
        print("Tip: first run  python src/generate_data.py  to create sample data.")
        return

    print("Step 1/3: Cleaning data from", input_file)
    try:
        clean_df, log_df = clean_data(input_file)
    except ValueError as problem:
        # A problem with the file (e.g. a missing column): show a clear message, not a crash
        print()
        print("Could not use this file:")
        print(problem)
        return
    print(f"          {len(clean_df)} clean rows ready")

    # Also save the cleaned data as its own CSV file, so it can be used anywhere.
    # date_format writes every date the same way: 2024-03-05
    os.makedirs("output", exist_ok=True)
    clean_df.to_csv(CLEAN_CSV_FILE, index=False, date_format="%Y-%m-%d")
    print("          Cleaned data saved to:", CLEAN_CSV_FILE)

    print("Step 2/3: Analysing data")
    results = analyze(clean_df)

    print("Step 3/3: Creating Excel report")
    os.makedirs("output", exist_ok=True)
    create_report(clean_df, results, log_df, OUTPUT_FILE)

    print()
    print("Done! Report saved to:", OUTPUT_FILE)
    print()
    print("Cleaning log:")
    print(log_df.to_string(index=False))


if __name__ == "__main__":
    main()
