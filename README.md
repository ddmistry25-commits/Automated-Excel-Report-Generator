# Automated Excel Report Generator

A Python project that takes a **messy sales data file**, cleans it, analyses it, and automatically creates a **formatted Excel report with KPIs and charts**, so nobody has to build the report by hand every month.

**Tech stack:** Python · Pandas · OpenPyXL · Excel

---

## What it does

1. **Reads** raw sales data from a CSV or Excel file.
2. **Cleans** the data:
   - translates different column names into standard ones (e.g. `Qty` → `Quantity`)
   - removes exact duplicate rows
   - fills missing values (customer, region, category, price, quantity, total)
   - converts dates written in 4 different formats into one real date
   - removes ₹ signs and commas from numbers (`₹49,192` → `49192`)
   - corrects totals that do not equal Quantity x Price
   - fixes messy text (extra spaces, random CAPITAL/small letters)
3. **Analyses** the clean data with Pandas `groupby`:
   - total sales and other KPIs
   - monthly sales trend
   - top 10 products
   - sales by region and by category
4. **Creates an Excel report** (`output/Sales_Report.xlsx`) with 5 sheets and 4 charts:

| Sheet | Contents |
|---|---|
| KPI Summary | Total sales, orders, quantity, average order value, unique customers, top product/region, best month |
| Cleaned Data | All 1,200 clean rows, with a frozen header and filter arrows |
| Monthly Trend & Top 10 | Monthly table + **line chart**, Top 10 products table + **bar chart** |
| Region & Category | Region and category tables + **pie chart** (category) + **bar chart** (region) |
| Data Cleaning Log | Every fix made, with counts |

The report is formatted with bold coloured headers, borders, striped rows, ₹ currency formats, percentages, column widths and frozen header rows.

---

## Data

The report in `output/` was made from **`data/raw/raw_sales_data.csv`**, a messy sales file with:

- **1,245 rows**, including **45 exact duplicate rows**
- Missing values in Customer Name, Category, Region, Quantity, Price and Total Sales
- Dates in 3 formats: `2026-03-05`, `05/03/2026`, `05-03-2026`
- Money written as text, such as `₹49,192`
- Totals that do not equal Quantity x Price
- Messy text such as `"  Karan Iyer "`, `"STATIONERY"`, `"west"`

### Cleaning results (from the Data Cleaning Log)

| Step | Count |
|---|---|
| Rows in raw file | 1,245 |
| Duplicate rows removed | 45 |
| ₹ signs and commas removed (Price + Total Sales) | 115 + 112 |
| Dates converted (3 formats) | 405 + 386 + 409 |
| Missing values filled | 83 |
| Wrong totals corrected | 46 |
| Rows in cleaned data | 1,200 |

### Generate your own sample data

`src/generate_data.py` creates a separate messy file, `data/raw/messy_sales_data.csv`, with 1,245 rows and 45 duplicates.
It uses a fixed random **seed**, so everyone gets the same values.

---

## Project structure

```
Automated-Excel-Report-Generator/
├── data/
│   └── raw/
│       └── raw_sales_data.csv     # the messy input file
├── output/
│   ├── Sales_Report.xlsx          # the final report (created by main.py)
│   └── cleaned_sales_data.csv     # the cleaned data as a plain CSV file
├── src/
│   ├── generate_data.py           # creates the messy sample data
│   ├── clean_data.py              # cleaning steps + cleaning log
│   ├── analyze_data.py            # groupby analysis + KPIs
│   └── create_report.py           # Excel sheets, formatting and charts
├── main.py                        # runs everything: clean -> analyse -> report
├── requirements.txt               # libraries needed
└── README.md
```

---

## How to run it

```bash
# 1. Download the project
git clone https://github.com/ddmistry25-commits/Automated-Excel-Report-Generator.git
cd Automated-Excel-Report-Generator

# 2. Create and switch on a virtual environment
python3 -m venv venv
source venv/bin/activate          # Windows: venv\Scripts\activate

# 3. Install the libraries
pip install -r requirements.txt

# 4. Build the report from the included file
python main.py data/raw/raw_sales_data.csv
```

Open `output/Sales_Report.xlsx` to see the report. The cleaned data is also saved on its own as `output/cleaned_sales_data.csv`.

To try it on freshly generated sample data instead (this replaces the files in `output/`):

```bash
python src/generate_data.py
python main.py
```

To use **your own file**, give its path (CSV or Excel):

```bash
python main.py path/to/your_sales.xlsx
```

### Different column names? No problem
The tool translates common column names automatically, for example `Date` → `Order Date`, `Client` → `Customer Name`,
`Item` → `Product`, `Qty` → `Quantity`, `Unit_Price` → `Price`, `Amount` → `Total Sales`.
Capital letters, spaces and `_` don't matter. To support a new name, add it to `COLUMN_NAMES` in `src/clean_data.py`.

- **Required columns:** Order Date, Product, Quantity, Price
- **Optional columns:** Order ID, Customer Name, Category, Region, Total Sales. If one is missing, it is created
  (IDs are numbered, text columns become "Unknown", and Total Sales is calculated as Quantity x Price).
- Extra columns (like `Salesperson`) are kept in the cleaned data.
- If a required column is missing, the tool stops with a clear message listing what it found.

---

## What I learned

- Loading, cleaning and transforming data with **Pandas**
- Handling duplicates, missing values, mixed date formats and messy text
- Summarising data with `groupby` and `agg`
- Writing, styling and charting Excel files with **OpenPyXL**
- Organising a Python project into modules and publishing it with **Git and GitHub**
