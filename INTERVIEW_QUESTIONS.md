# Interview Questions: Automated Excel Report Generator

Simple answers you can learn and say in your own words.

---

## About the project

**1. Explain your project in 30 seconds.**
I built a Python tool that takes a messy sales file, cleans it, analyses it, and automatically creates a formatted Excel report. Cleaning means removing duplicates, filling missing values, fixing 3 date formats and fixing messy text. The report has 5 sheets: KPIs, clean data, monthly trend with top 10 products, region and category sales, and a cleaning log. It also has 4 charts. A report that took hours by hand now takes one command and a few seconds.

**2. Why did you build it?**
Many companies make the same Excel sales report every week or month by hand. That is slow and people make mistakes. Automating it saves time, and every report looks the same and uses the same rules.

**3. Where did the data come from?**
I wrote a script that creates realistic sample data: 1,245 rows with exactly 45 duplicates, missing values, 3 date formats and messy text. I used a fixed random seed, so the data is the same every time and my results can be repeated.

**4. Walk me through the flow.**
`main.py` calls three parts in order:
1. `clean_data.py` cleans the data and writes a log.
2. `analyze_data.py` calculates the KPIs and groupby summaries.
3. `create_report.py` writes the Excel file with formatting and charts.

**5. What results did you get?**
1,245 raw rows became 1,200 clean rows. I removed 45 duplicates, filled 108 missing values and converted 1,200 dates into one format. Total sales were about ₹1.99 crore. Office Chair was the top product, Central the top region and March the best month.

---

## Pandas questions

**6. What is Pandas? What is a DataFrame?**
Pandas is a Python library for working with tables of data. A DataFrame is a table with rows and columns, like an Excel sheet inside Python.

**7. How did you remove duplicates?**
With `df.drop_duplicates()`. It keeps the first copy of each row and removes the exact copies. I counted the rows before and after to log how many were removed (45).

**8. How did you handle missing values? Why not just delete those rows?**
Deleting rows loses real sales, so I filled them instead:
- Customer Name / Region → `"Unknown"` (we can't guess a person or place)
- Price → the usual (median) price of the same product
- Quantity → Total ÷ Price if the total was known, otherwise the median quantity
- Total Sales → recalculated as Quantity × Price

I used `isnull().sum()` to count missing values and `fillna()` to fill them.

**9. Why median and not mean?**
The median is the middle value. One very large or very small value can pull the mean up or down a lot, but it barely changes the median.

**10. How did you fix the 3 date formats?**
I used `pd.to_datetime()` once for each format, with `errors="coerce"`. Rows that don't match the format become empty (NaT) instead of crashing. Then I joined the results with `fillna()`. I gave the exact format each time, because a date like `05/03/2024` could mean 5 March or 3 May. Saying "day first" removes that confusion.

**11. How did you clean the text?**
`.str.strip()` removes extra spaces at the start and end. `.str.title()` makes every word start with a capital letter. So `"  north "` and `"NORTH"` both become `"North"`. Without this, groupby would treat them as 3 different regions.

**12. What does groupby do?**
It splits rows into groups, runs a calculation on each group, then joins the results back into a table (split → apply → combine). For example, `df.groupby("Region")["Total Sales"].sum()` gives total sales for each region.

**13. What is `agg()`?**
It lets you do several calculations in one groupby. For example, count the orders and sum the sales at the same time.

**14. How did you get the monthly trend?**
I turned each date into a month with `.dt.to_period("M")`, grouped by that month and added up the sales. Using a period instead of text keeps the months in calendar order (Jan, Feb, Mar…) and not alphabetical order.

**15. How did you get the top 10 products?**
I grouped by Product, summed Total Sales, sorted from biggest to smallest with `sort_values(ascending=False)`, and took the first 10 with `head(10)`.

---

## OpenPyXL / Excel questions

**16. What is OpenPyXL? Why use it with Pandas?**
OpenPyXL is a Python library for reading and writing Excel `.xlsx` files. Pandas is great for calculations, but it can't easily add colours, borders, number formats or charts. OpenPyXL can do all of that.

**17. How did you format the report?**
- `Font(bold=True)` for headings
- `PatternFill` for background colours (blue header, striped rows)
- `Border` with thin lines
- `number_format` for ₹ currency, commas and percentages
- `column_dimensions[...].width` for column widths
- `freeze_panes` so the header stays visible when scrolling
- `auto_filter` for filter arrows on the data sheet

**18. How did you make the charts?**
I created a chart object (`LineChart`, `BarChart` or `PieChart`). Then I used `Reference` to point it at the data cells and the label cells, and placed it on the sheet with `ws.add_chart(chart, "I4")`. The charts read the cells directly, so they show the real numbers in the sheet.

**19. Why a line chart for months, bar for products, pie for categories?**
- Line chart: shows how something changes over time.
- Bar chart: easy to compare sizes, like products or regions.
- Pie chart: shows parts of a whole, like each category's share of total sales. It works best with only a few slices (we have 5).

**20. Does number formatting change the value?**
No. It only changes how the number looks. The cell still holds `16577.894`, but Excel shows `₹16,577.89`, so calculations stay exact.

---

## Design and improvement questions

**21. Why split the code into several files?**
Each file has one job: generate, clean, analyse or report. That makes the code easier to read, test and change. For example, I can change the report design without touching the cleaning code.

**22. Why keep a cleaning log?**
So whoever reads the report can trust it. They can see exactly what was changed and how many rows were affected, instead of the data changing secretly.

**23. What problems did you face?**
- Dates in mixed formats. I solved it by parsing each format separately with an exact pattern.
- Messy text making "North" and "north" two different groups. I solved it with strip + title before grouping.
- Chart axis labels overlapping and colours changing on every point. I fixed the axis number format and turned off `varyColors`.

**24. How would you improve it?**
- Email the report automatically or run it on a schedule
- Let users choose the input file and date range from a simple web page (Streamlit)
- Add year-over-year comparison and profit columns
- Write unit tests for the cleaning functions
- Read data straight from a database with SQL

**25. Can it work on a different file?**
Yes. Run `python main.py your_file.xlsx`. It accepts CSV and Excel. A column translation table renames common names automatically (`Date` → `Order Date`, `Qty` → `Quantity`, `Amount` → `Total Sales`). Only Order Date, Product, Quantity and Price are required; missing optional columns are created. If a required column is missing, it shows a clear message instead of crashing.

**26. What are `requirements.txt` and `.gitignore`?**
`requirements.txt` lists the libraries and their versions. Anyone can install them with `pip install -r requirements.txt`. `.gitignore` tells Git which files not to upload, like the `venv` folder and cache files.

**27. What is a virtual environment?**
It is a separate Python setup just for this project, with its own libraries. Different projects can then use different library versions without clashing.

---

## Git questions

**28. What is the difference between Git and GitHub?**
Git is a tool on your computer that saves versions (history) of your code. GitHub is a website that stores Git projects online, so others can see them and work on them with you.

**29. Explain these commands.**
- `git init`: start tracking this folder with Git
- `git add .`: choose all changed files for the next save
- `git commit -m "message"`: save a snapshot with a message
- `git branch -M main`: name the main branch "main"
- `git remote add origin <url>`: connect the folder to the GitHub repository
- `git push -u origin main`: upload the commits to GitHub
