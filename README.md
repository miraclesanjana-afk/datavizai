# DataViz AI

**DataViz AI** is a lightweight, mobile-friendly data visualization dashboard built with **Python, Streamlit, Pandas, Plotly Express, and openpyxl**. Upload a CSV or Excel file (or start with the built-in student-performance sample), explore a clean overview, build interactive charts, and download the cleaned data plus a statistical summary.

It is a college project designed to be simple to read, run, submit, and deploy for free. There is no login, database, payment, external API, or AI chatbot — everything runs with free and open-source tools.

---

## Features

**Data**
- Built-in student-performance sample (`sample_data.csv`), loaded by default so the app works immediately.
- Upload your own `.csv` or `.xlsx` file (up to 25 MB).
- Friendly inline error messages for empty, corrupt, ragged, binary, or unsupported files — the app never crashes on bad input.
- Handles CSV files saved with commas, semicolons, tabs, or pipes, and common encodings (UTF-8, UTF-16 "Unicode Text", Windows-1252).
- Reads the first worksheet of an Excel workbook.
- Conservative, transparent cleaning reported in a green status strip.

**Overview tab**
- Five KPI cards: total rows, total columns, missing cells, numeric columns, categorical columns.
- Column profile table: type, non-null count, missing count and percentage, unique values, most frequent entry, and its frequency.
- Data preview: the first 10 rows of the cleaned data.

**Visualize tab**
- Five interactive chart types: **Bar, Line, Pie, Histogram, Scatter**.
- Pick the chart type and the X / Y columns; the chart updates instantly.
- Sensible defaults chosen automatically for the loaded dataset (for example, the sample opens with a Line chart of average score over exam date).
- Aggregations: Average, Sum, Count — or "Count of rows" to count records per group.
- Adjustable histogram bins (3–30).
- Charts are interactive: hover tooltips, zoom, pan, save as PNG, and fullscreen.

**Download tab**
- Cleaned dataset as a CSV file.
- Statistical summary as a CSV file (one row per column).
- On-screen preview of the summary table.

**Design**
- Clean white background with blue/purple accents and rounded cards.
- Fully responsive: works on desktop, tablet, and phone with no horizontal page scrolling.
- Large tap targets: tabs, dropdowns, and download buttons are about 44–46 px tall.
- KPI cards reflow from 5 across on desktop → 3 + 2 on tablets → 2 per row on phones; cards, charts, and download buttons stack on small screens.

---

## Project structure

```
DataViz AI/
├── app.py                  # The entire dashboard (UI, cleaning, charts, downloads)
├── sample_data.csv         # Student-performance sample dataset (24 rows × 12 columns)
├── requirements.txt        # Pinned Python dependencies
├── README.md               # This guide
└── .streamlit/
    └── config.toml         # Theme colors, 25 MB upload limit, usage stats off
```

Both `sample_data.csv` and `.streamlit/config.toml` are read automatically when the app starts — keep them next to `app.py`.

---

## Requirements

- **Python 3.11 or newer** (developed and tested on **Python 3.12**).
- The four packages pinned in `requirements.txt`:

| Package | Version | Used for |
|---|---|---|
| `streamlit` | 1.69.0 | Web interface and widgets |
| `pandas` | 3.1.2 | Reading, cleaning, and summarizing data |
| `plotly` | 7.3.0 | Interactive charts (Plotly Express) |
| `openpyxl` | 3.1.5 | Reading `.xlsx` workbooks |

Everything is free and open source. No API keys or accounts are needed.

> **About the local `.venv` folder:** this project folder may already contain a `.venv` created with a newer Python version (3.15) that does **not** have these packages installed. Streamlit 1.69 needs Python 3.11+, and very new Python releases may not have compatible packages yet. If `pip install -r requirements.txt` fails or `streamlit` is not found inside `.venv`, recreate the environment with Python 3.12 as shown below.

---

## Run it locally

### Windows (PowerShell)

```powershell
# 1. Go to the project folder
cd "DataViz AI"

# 2. (Recommended) Create a fresh virtual environment with Python 3.12
Remove-Item -Recurse -Force .venv -ErrorAction SilentlyContinue
py -3.12 -m venv .venv

# 3. Activate it
.\.venv\Scripts\Activate.ps1

# 4. Install the dependencies
python -m pip install --upgrade pip
pip install -r requirements.txt

# 5. Start the app
streamlit run app.py
```

If PowerShell blocks the activation script, you can skip activation and run the environment's Python directly:

```powershell
.\.venv\Scripts\python -m streamlit run app.py
```

### macOS / Linux

```bash
cd "DataViz AI"
python3 -m venv .venv
source .venv/bin/activate
python -m pip install --upgrade pip
pip install -r requirements.txt
streamlit run app.py
```

### What you should see

- Streamlit prints `Local URL: http://localhost:8501` and opens your browser. If it does not open automatically, visit <http://localhost:8501>.
- The DataViz AI banner appears, the **Sample dataset** is selected, and the Overview tab shows **23 rows × 12 columns** with **5 missing cells**, **6 numeric**, and **6 categorical** columns.
- Press `Ctrl + C` in the terminal to stop the server.
- If port 8501 is already in use, run `streamlit run app.py --server.port 8502`.

> `python -m streamlit run app.py` and `streamlit run app.py` do the same thing. Use the `python -m` form if the `streamlit` command is not recognized.

---

## Using the app

### 1. Choose a data source

At the top, the **Data source** card offers two options:

- **Sample dataset** — the built-in `sample_data.csv` student-performance file.
- **Upload a file** — opens a file picker that accepts `.csv` and `.xlsx` files up to 25 MB.

When you upload a file, the app reads it, cleans it, and shows the active file name, the cleaned size, and a green strip describing what cleaning was done (or "No cleaning changes were needed."). If something is wrong with the file, a red message explains the problem in plain language and suggests what to try next; switch back to the sample or upload another file to continue.

### 2. Overview tab

| Section | What it shows |
|---|---|
| **KPI cards** | Total rows, total columns, missing cells (across the whole table), numeric columns, and categorical columns (text columns plus any auto-detected date columns). Hover the small `?` icon for a reminder. |
| **Column profile** | One row per column: data type, non-null count, missing count, missing %, unique values, most frequent value, and how many times it occurs. |
| **Data preview** | The first 10 rows of the cleaned data, with the same column names. Scroll horizontally inside the table if there are many columns. |

### 3. Visualize tab

The **Chart builder** card holds all the controls:

- **Chart type** — Bar, Line, Pie, Histogram, or Scatter.
- **X-axis / Y-axis** — choose which columns to compare. For Bar, Line, and Pie the Y-axis list contains numeric columns plus **Count of rows**. Histogram and Scatter use numeric-only pickers.
- **Aggregation** — Average, Sum, or Count for numeric Y values. It is disabled when Y is **Count of rows**, because counting rows needs no aggregation.
- **Histogram bins** — a slider from 3 to 30 (default 10) when the chart type is Histogram.

The chart card below shows the chart, a short caption with the number of rows/values/groups plotted, and the Plotly toolbar (camera = download PNG, expand = fullscreen). Hover over any mark to see exact values.

### 4. Download tab

- **Cleaned dataset** card → **Download cleaned CSV** — every cleaned row and column as a CSV file.
- **Statistical summary** card → **Download summary CSV** — one row per column with types, missing values, unique counts, and key statistics.
- **Summary preview** — the same summary table shown on screen.

Both files are UTF-8 encoded **with a BOM** (`utf-8-sig`) so Microsoft Excel opens accented characters correctly.

---

## How cleaning works

Cleaning is deliberately **conservative**: it fixes structure and removes exact duplicates, but it never invents data. Real missing values are kept as blank cells so the KPI cards and profile can report them. The green strip lists exactly what happened:

1. **Column names are tidied.** Leading/trailing spaces are trimmed. Blank headers or pandas placeholders such as `Unnamed: 1` become `Column 1`, `Column 2`, … Duplicate names get a number suffix (`Name`, `Name 2`, …).
2. **Blank-looking text becomes missing.** A cell containing only spaces is treated as empty.
3. **Completely empty columns are removed.**
4. **Completely empty rows are removed.**
5. **Exact duplicate rows are removed** (the first copy is kept). Partial duplicates — rows that differ in at least one cell — are kept.

Example messages:

- `Cleaning applied: removed 1 duplicate row. Missing values were kept as blank cells.` (the built-in sample)
- `Cleaning applied: tidied 2 column names; removed 1 empty column; removed 3 duplicate rows. Missing values were kept as blank cells.`
- `No cleaning changes were needed. Missing values were kept as blank cells.`

Cleaning does **not** fill in missing values, delete outliers, or convert numbers stored as text.

---

## How column types are detected

After cleaning, each column is sorted into one of three types shown in the profile and summary:

| Type | How it is recognized | Statistics included |
|---|---|---|
| **Numeric** | The column was recognized by pandas as integers or decimals. | Mean, median, standard deviation, minimum, maximum |
| **Date** | A real date/datetime column (for example from Excel), or a text column whose non-empty values mostly parse as dates. Columns with date-like names such as `Exam Date` get a more lenient threshold. Both month-first and day-first formats are tried. | Most frequent date (shown as `YYYY-MM-DD`) and its frequency |
| **Text (categorical)** | Everything else. | Most frequent value and its frequency |

Date columns are reported as **Date** in the profile/summary but are counted under **Categorical** in the KPI cards, because they behave like categories when grouping charts. On the sample: 6 numeric columns and 6 categorical columns (5 text + `Exam Date`).

Missing values are ignored when computing statistics, unique counts, and frequencies (blank cells never count as a unique category).

---

## Chart behaviour and limits

| Chart | Good for | Defaults on the sample | Controls | Safeguards |
|---|---|---|---|---|
| **Bar** | Comparing a numeric measure across categories | `Department` × `Average Score` (Average) | X, Y, Aggregation | Horizontal bars; top **15 groups** shown, sorted highest-first with the largest bar at the top; the caption notes when more groups exist. |
| **Line** | Trends over time or another ordered X | `Exam Date` × `Average Score` (Average) | X, Y, Aggregation | Grouped by X and sorted; a true date axis is used when X holds dates (titled "… **over** Date"); up to **1,000 points** — larger sets are evenly step-sampled and the caption says so; point markers appear when there are 40 or fewer points. |
| **Pie** | Part-to-whole shares | `Department` × `Count of rows` | X, Y, Aggregation | Donut chart; if there are more than 5 groups, the top **5** are shown plus **Other**; zero/blank groups are dropped; negative values cannot be shown as slices and produce a clear message instead. |
| **Histogram** | Distribution of one numeric column | `Average Score` with 10 bins | X-axis (numeric), bins slider | Bins range from **3 to 30**; the caption reads `{n} values · {bins} bins`; rows with missing values are skipped. |
| **Scatter** | Relationship between two numeric columns | `Study Hours` × `Average Score` | X-axis (numeric), Y-axis (numeric) | The two columns must be different; up to **5,000 points** are drawn (evenly step-sampled, noted in the caption); rows missing either value are skipped and the caption shows how many. |

**Helpful details**

- **Chart titles** are written as short phrases: `Average Score by Department`, `Row count by Department`, `Share of rows by Department`, `Average Score over Exam Date`, `Distribution of Average Score`, `Average Score vs Study Hours`.
- **Axis labels** avoid clumsy repeats: an `Average Score` column with the Average aggregation is labelled `Average Score`, and `Total Sales` with Sum stays `Total Sales`. Otherwise the label is `Column (aggregation)` such as `Math (sum)`. Counting rows is labelled `Number of rows`.
- **Automatic chart choice** for a newly loaded dataset:
  - dates + numeric columns → **Line**
  - categories + numeric columns → **Bar**
  - numeric columns only → **Histogram**
  - everything else (for example text-only or date-only) → **Bar** counting rows
- **Charts that cannot be drawn** (for example Histogram on a text-only file) show a friendly tip and suggest an alternative instead of an error.
- **Scrolling on phones:** charts do not capture the mouse wheel or single-finger drag, so the page scrolls normally on touch screens. Use the Plotly toolbar to zoom, or two-finger pinch on touch devices.
- **Chart selection is remembered per dataset and chart type**, so switching back and forth keeps your chosen columns.

---

## Download formats

| Download | File name | Contents |
|---|---|---|
| Cleaned dataset | `{stem}_cleaned.csv` | The cleaned table exactly as shown in the Overview (all rows, all columns). |
| Statistical summary | `{stem}_summary.csv` | One row per column. |

`{stem}` is `sample_data` for the built-in dataset. For uploads it comes from the original file name: characters other than letters, digits, `.`, `_`, and `-` become `_`, leading/trailing dots, underscores, and hyphens are trimmed, and the stem is capped at 60 characters (falling back to `dataset` if nothing is left). For example, `Quarterly Sales (2025)!.csv` produces `Quarterly_Sales_2025_cleaned.csv` and `Quarterly_Sales_2025_summary.csv`.

### Summary CSV columns

| Column | Meaning |
|---|---|
| `Column` | Column name from the cleaned dataset (same order as the data). |
| `Type` | `Numeric`, `Date`, or `Text`. |
| `Non-null` | Number of non-missing cells. |
| `Missing` | Number of missing cells. |
| `Missing (%)` | Percentage of rows that are missing, rounded to two decimals. |
| `Unique` | Number of distinct non-missing values. |
| `Mean`, `Median`, `Std dev`, `Min`, `Max` | Numeric columns only; blank for Text and Date columns. |
| `Most frequent` | The mode: the value that appears most often. If several values tie, the one that appears first in the data is used. Dates are written as `YYYY-MM-DD`; whole-number modes are written without a trailing `.0`. |
| `Top frequency` | How many times the most frequent value appears (a whole number). |

Rows with missing values are excluded from each column's statistics, so the mean of `Study Hours` in the sample uses the 22 rows that have a value.

---

## About the sample dataset

`sample_data.csv` contains **24 rows × 12 columns** of fictional student performance data:

`Student ID, Name, Gender, Department, Semester, Exam Date, Study Hours, Attendance, Math, Science, English, Average Score`

It intentionally includes realistic data-quality issues so the cleaning step has something to show:

| Item | Where | What happens |
|---|---|---|
| **1 exact duplicate row** | `STU-1003` (Vihaan Reddy) appears twice | The second copy is removed: **24 → 23 rows**. |
| **5 blank cells** | `STU-1004` Attendance, `STU-1011` Math, `STU-1016` Science, `STU-1020` English, `STU-1021` Study Hours | Kept as missing values; reported as **5 missing cells** and skipped in statistics and chart points that need them. |
| **Decimal scores** | e.g. `STU-1013` Math `92.1`, `STU-1023` Math `75.2`, and Average Scores such as `78.33` | Preserved as decimals. |
| **Dates** | `Exam Date`: `2026-01-18`, `2026-02-15`, `2026-03-22` | Detected as a Date column and used as the X-axis for the default Line chart. |

**After cleaning you should see:** 23 rows × 12 columns · 5 missing cells · 6 numeric columns (`Study Hours`, `Attendance`, `Math`, `Science`, `English`, `Average Score`) · 6 categorical columns (`Student ID`, `Name`, `Gender`, `Department`, `Semester`, and the detected date column `Exam Date`).

A few numbers for reference: the overall average of `Average Score` is about **77.33**, and the average score by exam date (the default Line chart) is **78.50** on 2026-01-18, **75.59** on 2026-02-15, and **77.99** on 2026-03-22.

---

## Deploy for free (Streamlit Community Cloud)

The project is ready to deploy as-is:

1. **Create a GitHub repository** (public) and upload `app.py`, `sample_data.csv`, `requirements.txt`, `README.md`, and the `.streamlit/config.toml` file. Do **not** upload your local `.venv` folder or `__pycache__`.
2. Go to <https://share.streamlit.io> and sign in with your GitHub account.
3. Click **Create app** (or **New app**) → **Deploy a public app from GitHub**.
4. Choose your repository, branch (for example `main`), and enter `app.py` as the main file path. Optionally pick a custom subdomain.
5. Click **Deploy**. Streamlit Cloud installs the packages from `requirements.txt` and applies `.streamlit/config.toml` automatically. The first launch takes a minute or two.

Notes:

- No secrets, environment variables, or API keys are needed.
- Each visitor gets an isolated session. Uploaded files are processed in memory for that session only and are never saved to disk or a database.
- The upload limit (25 MB) is enforced by `.streamlit/config.toml` and checked again in `app.py`.
- Any other host that can run a Streamlit app (for example Render, Railway, or Hugging Face Spaces with the Streamlit SDK) also works — the start command is `streamlit run app.py`.

---

## Troubleshooting

| Problem | Likely cause | Fix |
|---|---|---|
| `streamlit : The term 'streamlit' is not recognized…` | The virtual environment is not active, or Streamlit is not installed. | Activate `.venv`, run `pip install -r requirements.txt`, or use `python -m streamlit run app.py`. |
| `pip install` fails or cannot find a compatible version | The environment is using a very new Python version (such as 3.15). | Install Python 3.12 and recreate the environment: `py -3.12 -m venv .venv` (remove the old `.venv` first). |
| PowerShell says running scripts is disabled | Execution policy blocks `Activate.ps1`. | Run `.\.venv\Scripts\python -m streamlit run app.py` directly, or `Set-ExecutionPolicy -Scope Process Bypass` for the current window. |
| `Port 8501 is already in use` | Another Streamlit app is running. | Stop it, or run `streamlit run app.py --server.port 8502`. |
| "We could not open this Excel file…" | The file is corrupt, password-protected, an old `.xls`, or not really an Excel workbook. | Open it in Excel or Google Sheets and re-save as `.xlsx`. Only the first worksheet is read. |
| "We could not read this CSV file: data row N has X values, but the header has Y columns…" | A row has extra or missing separators — often an unquoted comma inside text. | Fix the row, put the field in quotes (`"Gadget, Pro"`), or re-export the file. Commas, semicolons, tabs, and pipes are all supported as separators. |
| "This CSV file is empty…" / "This file is empty…" | The file has no bytes or only blank lines. | Choose a file that actually contains data. |
| Histogram or Scatter shows a tip instead of a chart | The data has no numeric column (Histogram) or fewer than two numeric columns (Scatter). | Use Bar, Line, or Pie to count or compare rows, or upload data with numeric columns. |
| A number column is treated as Text | The column contains units, currency symbols, or mixed text such as `N/A`. | Clean the column in your spreadsheet so it holds plain numbers, or use a numeric column for the Y-axis. |
| Dates show up as Text | The date format is inconsistent or unusual. | Use one consistent date format (for example `2026-01-18`), or use real date cells in Excel. Columns with "date" in the name are detected more leniently. |
| Chart shows fewer rows than the dataset | Missing values, sampling, or grouping. | Check the caption under the chart title — it states the number of values/points and notes skipped or sampled rows. Bar shows the top 15 groups and Pie shows the top 5 + Other. |
| Downloaded CSV looks odd in another program | The file starts with a UTF-8 BOM for Excel compatibility. | Open it directly in Excel, Google Sheets, or a UTF-8-aware editor. |

---

## Limitations and good-to-know notes

- **File types:** only `.csv` and `.xlsx`. Formats such as `.xls`, `.ods`, `.json`, or Google Sheets links are not supported — export to `.xlsx` or `.csv` first.
- **First worksheet only:** if an Excel workbook has several sheets, only the first one is read. Move the sheet you want to the front first.
- **Size limit:** 25 MB per upload (set in `.streamlit/config.toml` and `MAX_UPLOAD_MB` in `app.py`). The file is processed in memory.
- **No persistence:** there are no accounts, saved history, or sharing links. Refreshing the page or opening a new session starts again from the sample dataset. Nothing is stored on the server.
- **Cleaning is conservative:** no imputation, outlier removal, or automatic text-to-number conversion.
- **Large datasets stay responsive:** previews show the first 10 rows, and charts cap what they draw (15 bars, 5 pie slices + Other, 1,000 line points, 5,000 scatter points). The cleaned CSV download always contains every cleaned row.
- **High-cardinality categories:** a Bar or Pie of a column where almost every row is unique (for example full names) works but is hard to read — choose a column with a handful of groups for clearer charts.
- **No AI or paid services:** despite the name, DataViz AI does not call any AI model or external API. All parsing, cleaning, statistics, and charting happen locally with the four open-source packages.
- **Styling is pinned to Streamlit 1.69:** `app.py` uses small CSS adjustments keyed to Streamlit's current layout for the rounded cards, tabs, and mobile polish. If you upgrade Streamlit to a much newer version, double-check the look in a browser.

---

## Tech stack

| Tool | Role | License |
|---|---|---|
| [Streamlit](https://streamlit.io) | Web app framework and UI widgets | Apache-2.0 |
| [Pandas](https://pandas.pydata.org) | Data loading, cleaning, profiling | BSD-3-Clause |
| [Plotly Express / Plotly.py](https://plotly.com/python/plotly-express/) | Interactive charts | MIT |
| [openpyxl](https://openpyxl.readthedocs.io) | Excel `.xlsx` reader | MIT |

Built as a college project using only free and open-source software.
