"""DataViz AI - a friendly CSV / Excel dashboard built with Streamlit.

Run locally with:
    streamlit run app.py

The app is intentionally a single file so it is easy to read and submit:
1. Load and clean a dataset
2. Show an overview
3. Build an interactive Plotly Express chart
4. Download the cleaned data and a statistical summary
"""

from __future__ import annotations

import csv
import hashlib
import html
import io
import math
import re
import warnings
from pathlib import Path

import pandas as pd
import plotly.express as px
import streamlit as st

# ---------------------------------------------------------------------------
# App-wide settings and small constants
# ---------------------------------------------------------------------------

st.set_page_config(
    page_title="DataViz AI - Data Visualization Dashboard",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="collapsed",
    menu_items={
        "About": (
            "DataViz AI is a lightweight college project built with Streamlit, "
            "Pandas, and Plotly Express. Upload a CSV or Excel file to explore it."
        )
    },
)

BASE_DIR = Path(__file__).resolve().parent
SAMPLE_PATH = BASE_DIR / "sample_data.csv"
ALLOWED_EXTENSIONS = {".csv", ".xlsx"}
MAX_UPLOAD_MB = 25
MAX_UPLOAD_BYTES = MAX_UPLOAD_MB * 1024 * 1024

COUNT_LABEL = "Count of rows"
CHART_TYPES = ["Bar", "Line", "Pie", "Histogram", "Scatter"]
AGGREGATIONS = ["Average", "Sum", "Count"]
AGG_FUNCTIONS = {"Average": "mean", "Sum": "sum", "Count": "count"}
CHART_ICONS = {
    "Bar": ":material/bar_chart:",
    "Line": ":material/show_chart:",
    "Pie": ":material/pie_chart:",
    "Histogram": ":material/bar_chart:",
    "Scatter": ":material/scatter_plot:",
}

MAX_BAR_CATEGORIES = 15
MAX_PIE_SLICES = 5
MAX_LINE_POINTS = 1000
MAX_SCATTER_POINTS = 5000

BLUE = "#2563EB"
PURPLE = "#7C3AED"
SLATE = "#64748B"
PALETTE = [
    "#2563EB", "#7C3AED", "#0D9488", "#F59E0B",
    "#EC4899", "#0EA5E9", "#4F46E5", "#9333EA",
]
FONT_STACK = "Inter, Segoe UI, system-ui, -apple-system, sans-serif"

# Plotly toolbar settings: no logo, no scroll-zoom capture (better on phones).
PLOTLY_CONFIG = {
    "displaylogo": False,
    "responsive": True,
    "scrollZoom": False,
    "modeBarButtonsToRemove": ["lasso2d", "select2d"],
}


# ---------------------------------------------------------------------------
# Styling (CSS + hero banner)
# ---------------------------------------------------------------------------

APP_CSS = """
:root {
  --dv-blue: #2563EB;
  --dv-purple: #7C3AED;
  --dv-ink: #0F172A;
  --dv-muted: #64748B;
  --dv-border: #E5EAF3;
}

/* Keep the page white and prevent sideways page scrolling. */
.stApp { background: #FFFFFF; overflow-x: clip; }

/* Hide Streamlit's top header (Deploy button, menu, status bar) so it never
   covers the hero banner and the page looks like a standalone app. */
header[data-testid="stHeader"] {
  display: none !important;
}
.block-container {
  max-width: 1180px;
  padding-top: 1.35rem;
  padding-bottom: 3rem;
}

/* ---------- Hero banner ---------- */
.hero {
  position: relative;
  overflow: hidden;
  display: grid;
  grid-template-columns: 1.35fr 0.85fr;
  gap: 1.25rem;
  align-items: center;
  padding: 2rem 2.25rem;
  margin-bottom: 1.1rem;
  border: 1px solid #E6EAF7;
  border-radius: 28px;
  background:
    radial-gradient(circle at 88% 12%, rgba(124, 58, 237, 0.13), transparent 34%),
    radial-gradient(circle at 8% 100%, rgba(37, 99, 235, 0.10), transparent 38%),
    linear-gradient(135deg, #F8FAFF 0%, #F5F2FF 55%, #EEF6FF 100%);
}
.hero-eyebrow {
  display: inline-flex;
  align-items: center;
  gap: 8px;
  padding: 6px 12px;
  border: 1px solid #E2E8F0;
  border-radius: 999px;
  background: rgba(255, 255, 255, 0.85);
  color: #4338CA;
  font-size: 0.76rem;
  font-weight: 700;
  letter-spacing: 0.05em;
  text-transform: uppercase;
}
.hero-eyebrow::before {
  content: "";
  width: 8px;
  height: 8px;
  border-radius: 50%;
  background: linear-gradient(135deg, var(--dv-blue), var(--dv-purple));
}
.hero h1 {
  margin: 0.7rem 0 0.4rem;
  color: var(--dv-ink);
  font-size: clamp(2.35rem, 5vw, 3.45rem);
  font-weight: 800;
  letter-spacing: -0.045em;
  line-height: 1.03;
}
.hero-gradient {
  background: linear-gradient(100deg, #2563EB 5%, #7C3AED 92%);
  -webkit-background-clip: text;
  background-clip: text;
  color: transparent;
}
.hero p {
  max-width: 37rem;
  margin: 0;
  color: #475569;
  font-size: 1.03rem;
  line-height: 1.6;
}
.hero-points {
  display: flex;
  flex-wrap: wrap;
  gap: 0.5rem;
  margin-top: 1.15rem;
}
.hero-points span {
  display: inline-flex;
  align-items: center;
  gap: 0.45rem;
  padding: 0.4rem 0.75rem;
  border: 1px solid #E2E8F0;
  border-radius: 999px;
  background: #FFFFFF;
  color: #334155;
  font-size: 0.8rem;
  font-weight: 600;
  white-space: nowrap;
}
.hero-points span::before {
  content: "";
  width: 7px;
  height: 7px;
  border-radius: 50%;
  background: linear-gradient(135deg, var(--dv-blue), var(--dv-purple));
}
.hero-art { display: flex; justify-content: center; }
.art-card {
  width: 100%;
  max-width: 315px;
  padding: 1rem 1.05rem 0.9rem;
  border: 1px solid rgba(226, 232, 240, 0.95);
  border-radius: 22px;
  background: rgba(255, 255, 255, 0.9);
  box-shadow: 0 18px 50px rgba(37, 99, 235, 0.14);
}
.art-top { display: flex; align-items: center; gap: 0.4rem; margin-bottom: 0.85rem; }
.art-dot { width: 9px; height: 9px; border-radius: 50%; background: #CBD5E1; }
.art-dot.one { background: var(--dv-blue); }
.art-dot.two { background: var(--dv-purple); }
.art-title {
  margin-left: auto;
  color: #64748B;
  font-size: 0.68rem;
  font-weight: 700;
  letter-spacing: 0.06em;
  text-transform: uppercase;
}
.art-bars {
  display: flex;
  align-items: flex-end;
  gap: 10px;
  height: 132px;
  padding: 0.25rem 0.2rem 0;
  border-bottom: 1px solid #E2E8F0;
}
.art-bar {
  flex: 1;
  min-height: 18px;
  border-radius: 8px 8px 4px 4px;
  background: linear-gradient(180deg, #60A5FA, #2563EB);
}
.art-bar.purple { background: linear-gradient(180deg, #A78BFA, #7C3AED); }
.art-bar.tall { height: 94%; }
.art-bar.mid { height: 69%; }
.art-bar.low { height: 46%; }
.art-bar.midlow { height: 58%; }
.art-bar.small { height: 34%; }
.art-foot {
  display: flex;
  align-items: center;
  justify-content: space-between;
  margin-top: 0.7rem;
  color: #64748B;
  font-size: 0.72rem;
  font-weight: 600;
}
.art-badge {
  padding: 0.22rem 0.55rem;
  border-radius: 999px;
  background: #EEF2FF;
  color: #4338CA;
}

/* ---------- Cleaning note ---------- */
.clean-strip {
  display: flex;
  align-items: flex-start;
  gap: 0.6rem;
  margin-top: 0.85rem;
  padding: 0.72rem 0.85rem;
  border: 1px solid #DCFCE7;
  border-radius: 14px;
  background: #F0FDF4;
  color: #166534;
  font-size: 0.86rem;
  line-height: 1.45;
}
.clean-strip .tick {
  display: grid;
  flex: 0 0 auto;
  place-items: center;
  width: 1.3rem;
  height: 1.3rem;
  border-radius: 50%;
  background: #DCFCE7;
  color: #15803D;
  font-size: 0.75rem;
  font-weight: 800;
}

/* ---------- Cards ---------- */
.st-key-source_card [data-testid="stCard"],
.st-key-builder_card [data-testid="stCard"],
.st-key-chart_card [data-testid="stCard"],
.st-key-profile_card [data-testid="stCard"],
.st-key-preview_card [data-testid="stCard"],
.st-key-download_data_card [data-testid="stCard"],
.st-key-download_summary_card [data-testid="stCard"],
.st-key-summary_preview_card [data-testid="stCard"] {
  border-radius: 22px;
  border-color: var(--dv-border);
  box-shadow: 0 10px 28px rgba(15, 23, 42, 0.05);
}
.st-key-chart_card [data-testid="stCard"] {
  padding-bottom: 0.6rem;
}

/* ---------- Tabs ---------- */
.st-key-main_tabs {
  margin-top: 0.35rem;
}
.st-key-main_tabs [data-testid="stTab"] {
  min-height: 46px;
  padding-left: 1rem;
  padding-right: 1rem;
  font-weight: 600;
  font-size: 0.97rem;
  border-radius: 12px;
  cursor: pointer;
}

/* ---------- Download cards ---------- */
.download-meta {
  display: flex;
  flex-wrap: wrap;
  align-items: center;
  gap: 0.5rem;
  margin-bottom: 0.9rem;
}
.meta-pill {
  display: inline-flex;
  align-items: center;
  padding: 0.32rem 0.65rem;
  border-radius: 999px;
  background: #EEF2FF;
  color: #3730A3;
  font-size: 0.78rem;
  font-weight: 700;
}
.meta-file {
  color: var(--dv-muted);
  font-family: ui-monospace, SFMono-Regular, Menlo, Consolas, monospace;
  font-size: 0.78rem;
  word-break: break-all;
}
.st-key-download_data_button button,
.st-key-download_summary_button button {
  min-height: 46px;
  border-radius: 12px;
  font-weight: 600;
}

/* ---------- Tap-friendly controls inside our cards ---------- */
.st-key-source_card button,
.st-key-builder_card button,
.st-key-profile_card button,
.st-key-preview_card button {
  min-height: 42px;
}
/* Keep labels with a help tooltip the same height as plain labels so every
   control in the row lines up. */
.st-key-chart_controls label[data-testid="stWidgetLabel"] {
  height: 24px;
  min-height: 24px;
  flex-wrap: nowrap;
  overflow: visible;
}
.st-key-chart_controls [role="combobox"] {
  min-height: 44px;
}
.st-key-chart_controls [role="combobox"] ~ button {
  min-height: 44px;
  min-width: 44px;
}

/* ---------- Mobile & tablet ---------- */
/* On tablets, lay the five KPI cards out as 3 + 2 instead of leaving one alone. */
@media (min-width: 701px) and (max-width: 1023px) {
  .st-key-kpi_grid {
    grid-template-columns: repeat(3, minmax(0, 1fr)) !important;
  }
}
/* On phones, always show two KPI cards per row (even on 360px screens). */
@media (max-width: 480px) {
  .st-key-kpi_grid {
    grid-template-columns: repeat(2, minmax(0, 1fr)) !important;
  }
}

@media (max-width: 820px) {
  .hero {
    grid-template-columns: 1fr;
    padding: 1.5rem 1.25rem;
    border-radius: 22px;
  }
  .hero-art { display: none; }
}
@media (max-width: 700px) {
  .block-container {
    padding-top: 0.8rem;
    padding-left: 1rem;
    padding-right: 1rem;
    padding-bottom: 2rem;
  }
  .hero { margin-bottom: 0.85rem; }
  .hero h1 { font-size: 2.25rem; }
  .hero p { font-size: 0.95rem; }
  .hero-points span { font-size: 0.75rem; padding: 0.34rem 0.62rem; }
  .st-key-main_tabs [data-testid="stTab"] {
    padding-left: 0.6rem;
    padding-right: 0.6rem;
    font-size: 0.92rem;
  }
  .clean-strip { font-size: 0.82rem; }

  /* Compact KPI cards so two fit side by side on a phone. */
  .st-key-kpi_grid [data-testid="stMetric"] {
    padding: 0.8rem 0.7rem;
    border-radius: 16px;
  }
  .st-key-kpi_grid [data-testid="stTooltipIcon"] {
    display: none; /* hover tooltips are not usable on touch screens */
  }
  .st-key-kpi_grid [data-testid="stMetricLabel"] p {
    font-size: 0.82rem;
  }

  /* The floating table toolbar is tiny and gets clipped at the screen edge on
     phones; tables already scroll smoothly inside their own card. */
  [data-testid="stElementToolbar"] {
    display: none !important;
  }
}
@media (max-width: 380px) {
  /* Very narrow phones: trim the KPI cards slightly so no label is cut off. */
  .st-key-kpi_grid [data-testid="stMetric"] {
    padding: 0.75rem 0.45rem;
  }
  .st-key-kpi_grid [data-testid="stMetricLabel"] p {
    font-size: 0.73rem;
  }
}
"""

HERO_HTML = """
<div class="hero">
  <div class="hero-copy">
    <span class="hero-eyebrow">Your data, made visual</span>
    <h1>DataViz <span class="hero-gradient">AI</span></h1>
    <p>Turn a spreadsheet into a clear, interactive dashboard in seconds.
       Upload a CSV or Excel file, explore its story, and download your results.</p>
    <div class="hero-points">
      <span>CSV &amp; Excel</span>
      <span>5 chart types</span>
      <span>Clean data export</span>
    </div>
  </div>
  <div class="hero-art" aria-hidden="true">
    <div class="art-card">
      <div class="art-top">
        <span class="art-dot one"></span>
        <span class="art-dot two"></span>
        <span class="art-dot"></span>
        <span class="art-title">Performance snapshot</span>
      </div>
      <div class="art-bars">
        <div class="art-bar low"></div>
        <div class="art-bar mid"></div>
        <div class="art-bar purple tall"></div>
        <div class="art-bar midlow"></div>
        <div class="art-bar mid"></div>
        <div class="art-bar purple small"></div>
      </div>
      <div class="art-foot">
        <span>Study hours vs. scores</span>
        <span class="art-badge">Live chart</span>
      </div>
    </div>
  </div>
</div>
"""


# ---------------------------------------------------------------------------
# Data loading & cleaning
# ---------------------------------------------------------------------------

class DataProblem(Exception):
    """An error with a friendly message that can be shown directly to the user."""


def _guess_csv_delimiter(text: str) -> str:
    """Detect comma, semicolon, tab, or pipe separators; default to a comma."""
    lines = [line for line in text.splitlines() if line.strip()][:30]
    sample = "\n".join(lines)
    try:
        return csv.Sniffer().sniff(sample, delimiters=",;\t|").delimiter
    except csv.Error:
        pass

    # Fallback: prefer the candidate that appears most consistently on each line.
    best_delimiter = ","
    best_score = 0.0
    for candidate in (",", ";", "\t", "|"):
        counts = [line.count(candidate) for line in lines]
        positive = [count for count in counts if count > 0]
        if not positive or len(positive) < max(1, len(lines) // 2):
            continue
        most_common = max(set(positive), key=positive.count)
        consistency = counts.count(most_common) / len(lines)
        score = consistency * 10 + len(positive)
        if score > best_score:
            best_delimiter, best_score = candidate, score
    return best_delimiter


def _validate_csv_rows(text: str, delimiter: str) -> None:
    """Check that every non-empty CSV row has the same number of fields as the header."""
    try:
        reader = csv.reader(io.StringIO(text), delimiter=delimiter, skipinitialspace=True)
        expected = None
        row_number = 0
        for row in reader:
            if not row or not any(str(cell).strip() for cell in row):
                continue  # ignore completely blank lines
            row_number += 1
            if expected is None:
                expected = len(row)
            elif len(row) != expected:
                raise DataProblem(
                    f"We could not read this CSV file: data row {row_number - 1} has "
                    f"{len(row)} value{'s' if len(row) != 1 else ''}, but the header has "
                    f"{expected} column{'s' if expected != 1 else ''}. Check for extra commas, "
                    "missing values, or broken lines, then try again."
                )
    except csv.Error as exc:
        raise DataProblem(
            "We could not read this CSV file. Check that it is a valid CSV and try again."
        ) from exc


@st.cache_data(show_spinner=False)
def read_csv_bytes(data: bytes) -> pd.DataFrame:
    """Read CSV bytes with pandas, trying common encodings and separators."""
    if not data.strip():
        raise DataProblem("This CSV file is empty. Add some rows and try again.")

    # Excel's "Unicode Text" export uses UTF-16 and starts with a BOM.
    has_utf16_bom = data.startswith((b"\xff\xfe", b"\xfe\xff"))

    # Binary files (for example an .xlsx renamed to .csv) usually contain NUL bytes.
    if not has_utf16_bom and b"\x00" in data[:4096]:
        raise DataProblem(
            "This file does not look like a text-based CSV. "
            "If it is an Excel workbook, upload it with the .xlsx extension."
        )

    encodings = ["utf-8-sig"]
    if has_utf16_bom:
        encodings.append("utf-16")
    encodings.extend(["cp1252", "latin-1"])

    last_error: Exception | None = None
    for encoding in encodings:
        try:
            text = data.decode(encoding)
        except (UnicodeDecodeError, LookupError) as exc:
            last_error = exc
            continue
        # Reject mostly-binary text that happens to decode as latin-1.
        bad_chars = sum(1 for ch in text[:4000] if ord(ch) < 32 and ch not in "\n\r\t")
        if bad_chars > max(10, len(text[:4000]) * 0.02):
            raise DataProblem(
                "This file does not look like a readable CSV. "
                "Try exporting it again from Excel or Google Sheets."
            )
        try:
            delimiter = _guess_csv_delimiter(text)
            _validate_csv_rows(text, delimiter)
            frame = pd.read_csv(
                io.StringIO(text),
                sep=delimiter,     # comma, semicolon, tab, or pipe
                skipinitialspace=True,
            )
            return frame
        except pd.errors.EmptyDataError as exc:
            raise DataProblem("This CSV file has no data to read.") from exc
        except pd.errors.ParserError as exc:
            raise DataProblem(
                "We could not read this CSV file. It may have broken rows or "
                "an inconsistent number of columns. Try saving it again as a standard CSV."
            ) from exc
        except (UnicodeError, ValueError) as exc:
            last_error = exc

    raise DataProblem(
        "We could not read this CSV file. Check that it is a valid CSV and try again."
    ) from last_error


@st.cache_data(show_spinner=False)
def read_excel_bytes(data: bytes) -> pd.DataFrame:
    """Read the first worksheet from an .xlsx workbook using openpyxl."""
    try:
        # sheet_name=0 reads the first worksheet in the workbook.
        frame = pd.read_excel(io.BytesIO(data), sheet_name=0, engine="openpyxl")
    except Exception as exc:  # openpyxl raises several different error types
        raise DataProblem(
            "We could not open this Excel file. Make sure it is a valid, "
            "unprotected .xlsx workbook with at least one worksheet, saved in "
            "Excel or Google Sheets."
        ) from exc
    return frame


def read_uploaded_file(file_name: str, data: bytes) -> pd.DataFrame:
    """Validate an uploaded file and send it to the right pandas reader."""
    suffix = Path(file_name).suffix.lower()
    if suffix not in ALLOWED_EXTENSIONS:
        raise DataProblem(
            f"Unsupported file type '{suffix or 'unknown'}'. "
            "Please upload a .csv or .xlsx file."
        )
    if not data:
        raise DataProblem("This file is empty. Choose a file that contains data.")
    if len(data) > MAX_UPLOAD_BYTES:
        raise DataProblem(
            f"This file is larger than {MAX_UPLOAD_MB} MB. "
            "Try removing unnecessary rows or columns before uploading."
        )
    if suffix == ".csv":
        return read_csv_bytes(data)
    return read_excel_bytes(data)


def clean_dataset(df: pd.DataFrame) -> tuple[pd.DataFrame, str]:
    """Apply conservative cleaning and return the cleaned data plus a note.

    Rules: tidy column names, treat whitespace-only text as missing, drop
    completely empty rows/columns, and remove exact duplicate rows. Real
    missing values are kept so they can be reported in the overview.
    """
    working = df.copy()
    notes: list[str] = []

    # 1. Tidy column names (trim spaces, replace blank/Unnamed headers, de-duplicate).
    used_names: set[str] = set()
    new_columns: list[str] = []
    renamed = 0
    for position, column in enumerate(working.columns, start=1):
        original = str(column)
        name = original.strip()
        if not name or re.fullmatch(r"unnamed:\s*\d+(\.\d+)?", name, flags=re.IGNORECASE):
            name = f"Column {position}"
        base_name = name
        counter = 2
        while name in used_names:
            name = f"{base_name} {counter}"
            counter += 1
        used_names.add(name)
        if name != original:
            renamed += 1
        new_columns.append(name)
    working.columns = new_columns
    if renamed:
        notes.append(f"tidied {renamed} column name{'s' if renamed != 1 else ''}")

    # 2. Turn whitespace-only text cells into proper missing values.
    whitespace_blanks = 0
    for column in working.columns:
        series = working[column]
        if pd.api.types.is_object_dtype(series) or pd.api.types.is_string_dtype(series):
            mask = series.map(lambda value: isinstance(value, str) and not value.strip())
            whitespace_blanks += int(mask.sum())
            if mask.any():
                working.loc[mask, column] = pd.NA
    if whitespace_blanks:
        notes.append(
            f"treated {whitespace_blanks:,} blank-looking text cell"
            f"{'s' if whitespace_blanks != 1 else ''} as missing"
        )

    # 3. Remove completely empty columns, then completely empty rows.
    before_columns = working.shape[1]
    working = working.dropna(axis=1, how="all")
    empty_columns = before_columns - working.shape[1]
    if empty_columns:
        notes.append(f"removed {empty_columns} empty column{'s' if empty_columns != 1 else ''}")

    before_rows = working.shape[0]
    working = working.dropna(axis=0, how="all")
    empty_rows = before_rows - working.shape[0]
    if empty_rows:
        notes.append(f"removed {empty_rows} empty row{'s' if empty_rows != 1 else ''}")

    if working.empty or working.shape[1] == 0:
        raise DataProblem(
            "No usable data was left after removing empty rows and columns. "
            "Check the file and try again."
        )

    # 4. Remove exact duplicate rows (the first copy is kept).
    before_duplicates = working.shape[0]
    working = working.drop_duplicates(keep="first")
    duplicates = before_duplicates - working.shape[0]
    if duplicates:
        notes.append(
            f"removed {duplicates:,} duplicate row{'s' if duplicates != 1 else ''}"
        )

    working = working.reset_index(drop=True)

    if notes:
        message = "Cleaning applied: " + "; ".join(notes) + ". Missing values were kept as blank cells."
    else:
        message = "No cleaning changes were needed. Missing values were kept as blank cells."
    return working, message


def detect_date_columns(df: pd.DataFrame, numeric_columns: list[str]) -> list[str]:
    """Find likely date columns without changing the underlying data."""
    date_name_hints = (
        "date", "time", "timestamp", "dob", "birthday", "created", "updated",
    )
    date_pattern = re.compile(
        r"^(\d{4}[-/.]\d{1,2}[-/.]\d{1,2}([ T]\d{1,2}:\d{2}(:\d{2})?)?"
        r"|\d{1,2}[-/.]\d{1,2}[-/.]\d{2,4}([ T]\d{1,2}:\d{2}(:\d{2})?)?"
        r"|[A-Za-z]{3,9}\.?\s+\d{1,2},?\s+\d{4}"
        r"|\d{1,2}\s+[A-Za-z]{3,9}\.?,?\s+\d{4})$"
    )
    date_columns: list[str] = []

    for column in df.columns:
        if column in numeric_columns:
            continue
        series = df[column]
        if pd.api.types.is_datetime64_any_dtype(series):
            date_columns.append(column)
            continue
        non_null = series.dropna()
        if non_null.empty:
            continue
        if not (
            pd.api.types.is_object_dtype(non_null)
            or pd.api.types.is_string_dtype(non_null)
            or isinstance(non_null.dtype, pd.CategoricalDtype)
        ):
            continue

        text = non_null.astype(str).str.strip()
        pattern_ratio = float(text.map(lambda value: bool(date_pattern.match(value))).mean())
        has_date_name = any(hint in column.lower() for hint in date_name_hints)
        if not has_date_name and pattern_ratio < 0.9:
            continue

        parsed = parse_dates_safely(text)
        # A column called "date"/"time"/"updated" can contain a few typos.
        required_ratio = 0.7 if has_date_name else 0.9
        if float(parsed.notna().mean()) >= required_ratio:
            date_columns.append(column)
    return date_columns


def parse_dates_safely(series: pd.Series) -> pd.Series:
    """Convert text to dates, trying both month-first and day-first layouts."""
    best: pd.Series | None = None
    best_count = -1
    for dayfirst in (False, True):
        try:
            with warnings.catch_warnings():
                warnings.simplefilter("ignore")
                candidate = pd.to_datetime(
                    series, errors="coerce", format="mixed", dayfirst=dayfirst
                )
        except (ValueError, TypeError):
            continue
        count = int(candidate.notna().sum())
        if count > best_count:
            best, best_count = candidate, count
    if best is None:
        return pd.Series(pd.NaT, index=series.index)
    return best


def _format_frequent_number(value: object) -> str:
    """Show whole-number modes as '6' instead of '6.0' in the summary table."""
    try:
        numeric = float(value)
    except (TypeError, ValueError):
        return str(value)
    if math.isfinite(numeric) and numeric.is_integer():
        return str(int(numeric))
    return str(value)


def build_column_profile(df: pd.DataFrame, numeric_columns: list[str], date_columns: list[str]) -> pd.DataFrame:
    """Build the summary table used for both the preview and the CSV download."""
    rows: list[dict[str, object]] = []
    total_rows = len(df)

    for column in df.columns:
        series = df[column]
        non_null = series.dropna()
        missing = int(series.isna().sum())
        unique = int(non_null.nunique())

        if column in numeric_columns:
            kind = "Numeric"
        elif column in date_columns:
            kind = "Date"
        else:
            kind = "Text"

        row: dict[str, object] = {
            "Column": column,
            "Type": kind,
            "Non-null": int(non_null.shape[0]),
            "Missing": missing,
            "Missing (%)": round(missing / total_rows * 100, 2) if total_rows else 0.0,
            "Unique": unique,
            "Mean": None,
            "Median": None,
            "Std dev": None,
            "Min": None,
            "Max": None,
            "Most frequent": None,
            "Top frequency": None,
        }

        if kind == "Numeric" and not non_null.empty:
            numeric_values = pd.to_numeric(non_null, errors="coerce")
            row.update(
                {
                    "Mean": round(float(numeric_values.mean()), 2),
                    "Median": round(float(numeric_values.median()), 2),
                    "Std dev": round(float(numeric_values.std()), 2)
                    if len(numeric_values) > 1 else None,
                    "Min": round(float(numeric_values.min()), 2),
                    "Max": round(float(numeric_values.max()), 2),
                }
            )

        if not non_null.empty:
            if kind == "Date" and pd.api.types.is_datetime64_any_dtype(non_null):
                text_values = non_null.dt.strftime("%Y-%m-%d")
            elif kind == "Numeric":
                text_values = non_null.map(_format_frequent_number)
            else:
                text_values = non_null.astype(str)
            counts = text_values.value_counts(dropna=True)
            if not counts.empty:
                row["Most frequent"] = str(counts.index[0])
                row["Top frequency"] = int(counts.iloc[0])

        rows.append(row)

    return pd.DataFrame(rows)


@st.cache_data(show_spinner=False)
def dataframe_to_csv_bytes(df: pd.DataFrame) -> bytes:
    """Convert a DataFrame to CSV bytes with a BOM so Excel opens it cleanly."""
    return df.to_csv(index=False).encode("utf-8-sig")


def make_download_stem(file_name: str) -> str:
    """Turn any uploaded file name into a safe download file name stem."""
    stem = Path(file_name).stem
    stem = re.sub(r"[^A-Za-z0-9._-]+", "_", stem).strip("._-")
    return (stem or "dataset")[:60]


# ---------------------------------------------------------------------------
# Choosing sensible default columns (used when a dataset loads or chart changes)
# ---------------------------------------------------------------------------

def has_id_like_name(column: str) -> bool:
    """Return True for columns such as 'Student ID', 'Name', or 'Email'."""
    tokens = set(re.sub(r"[^a-z0-9]+", " ", column.lower()).split())
    id_words = {"id", "identifier", "name", "email", "mail", "phone", "mobile",
                "address", "roll", "uuid", "key", "code"}
    return bool(tokens & id_words)


def pick_category_column(
    df: pd.DataFrame,
    category_columns: list[str],
    date_columns: list[str],
    allow_date: bool = True,
) -> str | None:
    """Pick a readable category column, skipping ID/name-like columns first."""
    candidates: list[tuple[str, bool]] = [(c, False) for c in category_columns]
    if allow_date:
        candidates.extend((c, True) for c in date_columns)
    order = {column: index for index, column in enumerate(df.columns)}
    scored: list[tuple[int, int, str]] = []

    for column, is_date in candidates:
        if column not in df.columns:
            continue
        non_null = df[column].dropna()
        unique_count = int(non_null.nunique())
        if unique_count < 2:
            continue
        if not is_date:
            if has_id_like_name(column):
                continue
            # Many unique short text values usually means names or IDs.
            if len(non_null) >= 8 and unique_count / len(non_null) > 0.9:
                continue
        if 3 <= unique_count <= 12:
            score = 10
        elif unique_count == 2:
            score = 6
        elif 13 <= unique_count <= 25:
            score = 5
        else:
            score = 1
        if is_date:
            score -= 2  # ordinary categories make friendlier bars/pies
        scored.append((-score, order[column], column))

    if scored:
        return min(scored)[2]

    # Fallback: use any column with at least two different values.
    for column, _ in candidates:
        if column in df.columns and int(df[column].dropna().nunique()) >= 2:
            return column
    for column, _ in candidates:
        if column in df.columns:
            return column
    return None


def pick_date_column(df: pd.DataFrame, date_columns: list[str]) -> str | None:
    """Return the first detected date column that contains at least one value."""
    for column in date_columns:
        if column in df.columns and bool(df[column].notna().any()):
            return column
    return None


def pick_numeric_column(
    df: pd.DataFrame,
    numeric_columns: list[str],
    exclude: set[str] | None = None,
) -> str | None:
    """Pick a friendly numeric column, preferring measures such as scores/sales."""
    exclude = exclude or set()
    pool = [c for c in numeric_columns if c not in exclude]
    if not pool:
        return None
    non_id = [c for c in pool if not has_id_like_name(c)]
    pool = non_id or pool

    strong_hints = ("score", "sales", "revenue", "profit", "amount", "price",
                    "total", "value", "rating", "marks", "salary", "cost")
    gentle_hints = ("hours", "attendance", "quantity", "qty", "count", "income")

    def preference(column: str) -> tuple[int, int]:
        lowered = column.lower()
        hint_score = 0
        if any(word in lowered for word in strong_hints):
            hint_score = 3
        elif any(word in lowered for word in gentle_hints):
            hint_score = 1
        original_order = numeric_columns.index(column) if column in numeric_columns else 999
        return (-hint_score, original_order)

    return min(pool, key=preference)


def choose_chart_type(
    numeric_columns: list[str],
    date_columns: list[str],
    category_columns: list[str],
) -> str:
    """Pick a suitable chart automatically for a newly loaded dataset."""
    if date_columns and numeric_columns:
        return "Line"
    if category_columns and numeric_columns:
        return "Bar"
    if numeric_columns and not category_columns and not date_columns:
        return "Histogram"
    return "Bar"  # category-only datasets use a count bar chart


def choose_defaults(
    chart_type: str,
    df: pd.DataFrame,
    numeric_columns: list[str],
    date_columns: list[str],
    category_columns: list[str],
) -> dict[str, str | None]:
    """Return valid starting X, Y, and aggregation values for a chart type."""
    preferred_y = pick_numeric_column(df, numeric_columns) or COUNT_LABEL

    if chart_type == "Histogram":
        x = preferred_y if preferred_y != COUNT_LABEL else None
        return {"x": x, "y": None, "agg": "Average"}

    if chart_type == "Scatter":
        if len(numeric_columns) < 2:
            return {"x": None, "y": None, "agg": "Average"}
        y = preferred_y if preferred_y in numeric_columns else numeric_columns[0]
        x = (
            pick_numeric_column(df, numeric_columns, exclude={y})
            or next(c for c in numeric_columns if c != y)
        )
        return {"x": x, "y": y, "agg": "Average"}

    if chart_type == "Line":
        x = pick_date_column(df, date_columns)
        if x is None:
            x = pick_category_column(df, category_columns, date_columns, allow_date=False)
        if x is None:
            x = pick_numeric_column(df, numeric_columns, exclude={preferred_y})
        if x is None:
            x = next((c for c in df.columns if c != preferred_y), df.columns[0])
        y = preferred_y
        if x == y:
            y = COUNT_LABEL
        return {"x": x, "y": y, "agg": "Average"}

    # Bar: categories/dates first, then numeric-only fallbacks.
    x = pick_category_column(df, category_columns, date_columns, allow_date=True)

    if chart_type == "Pie":
        # A pie chart is easiest to read as a share of rows (counts).
        x = x or pick_numeric_column(df, numeric_columns) or df.columns[0]
        return {"x": x, "y": COUNT_LABEL, "agg": "Average"}

    if x is not None:
        return {"x": x, "y": preferred_y, "agg": "Average"}

    if len(numeric_columns) >= 2:
        y = preferred_y if preferred_y in numeric_columns else numeric_columns[0]
        x = (
            pick_numeric_column(df, numeric_columns, exclude={y})
            or next(c for c in numeric_columns if c != y)
        )
        return {"x": x, "y": y, "agg": "Average"}

    x = numeric_columns[0] if numeric_columns else df.columns[0]
    return {"x": x, "y": COUNT_LABEL, "agg": "Average"}


# ---------------------------------------------------------------------------
# Chart building (Plotly Express + consistent styling)
# ---------------------------------------------------------------------------

def _internal_key(df: pd.DataFrame, stem: str) -> str:
    """Make a temporary plotting column name that cannot clash with user columns."""
    key = stem
    while key in df.columns:
        key += "_"
    return key


def _omitted_suffix(omitted: int) -> str:
    return f" · {omitted:,} skipped (missing/invalid)" if omitted else ""


def _value_axis_label(y_col: str | None, aggregation: str) -> str:
    if not y_col or y_col == COUNT_LABEL:
        return "Number of rows"
    lowered = y_col.lower()
    # Avoid clumsy labels such as "Average Score (average)".
    if aggregation == "Average" and lowered.startswith(("average", "avg", "mean")):
        return y_col
    if aggregation == "Sum" and lowered.startswith("total"):
        return y_col
    return f"{y_col} ({aggregation.lower()})"


def _chart_title_noun(y_col: str | None, aggregation: str) -> str:
    """A short noun phrase such as 'Average Score' or 'Row count'."""
    if not y_col or y_col == COUNT_LABEL:
        return "Row count"
    lowered = y_col.lower()
    if aggregation == "Average":
        if lowered.startswith(("average", "avg", "mean")):
            return y_col
        return f"Average {y_col}"
    if aggregation == "Sum":
        return f"Total {y_col}"
    return f"Count of {y_col}"


def style_figure(
    fig,
    *,
    height: int,
    x_title: str | None = None,
    y_title: str | None = None,
    showlegend: bool = False,
    legend_right: bool = False,
    grid_axis: str = "y",
):
    """Apply the shared DataViz AI look to a Plotly figure."""
    fig.update_layout(
        height=height,
        margin=dict(l=10, r=150 if legend_right else 16, t=18, b=10),
        paper_bgcolor="rgba(0,0,0,0)",
        plot_bgcolor="rgba(0,0,0,0)",
        font=dict(family=FONT_STACK, size=13, color="#334155"),
        hoverlabel=dict(
            bgcolor="#0F172A",
            bordercolor="#0F172A",
            font=dict(family=FONT_STACK, size=13, color="#FFFFFF"),
        ),
        showlegend=showlegend,
        dragmode=False,  # stops charts swallowing page scroll on touch screens
        colorway=PALETTE,
        modebar=dict(
            orientation="h",
            bgcolor="rgba(0,0,0,0)",
            color="#94A3B8",
            activecolor=BLUE,
        ),
        legend=dict(
            orientation="v",
            x=1.02,
            xanchor="left",
            y=0.5,
            yanchor="middle",
            bgcolor="rgba(0,0,0,0)",
            font=dict(size=12, color="#334155"),
            itemsizing="constant",
        ),
    )

    if x_title is None:
        fig.update_xaxes(visible=False)
    else:
        fig.update_xaxes(
            title=dict(text=x_title, font=dict(size=13, color="#475569"), standoff=10),
            showgrid=grid_axis in ("x", "both"),
            gridcolor="#EEF2F7",
            gridwidth=1,
            zeroline=False,
            showline=True,
            linecolor="#E2E8F0",
            tickfont=dict(size=12, color="#64748B"),
            automargin=True,
            ticks="outside",
            tickcolor="#E2E8F0",
        )

    if y_title is None:
        fig.update_yaxes(visible=False)
    else:
        fig.update_yaxes(
            title=dict(text=y_title, font=dict(size=13, color="#475569"), standoff=10),
            showgrid=grid_axis in ("y", "both"),
            gridcolor="#EEF2F7",
            gridwidth=1,
            zeroline=False,
            showline=False,
            tickfont=dict(size=12, color="#64748B"),
            automargin=True,
            ticks="outside",
            tickcolor="#E2E8F0",
        )
    return fig


def build_chart(
    df: pd.DataFrame,
    chart_type: str,
    x_col: str | None,
    y_col: str | None,
    aggregation: str,
    bins: int,
    numeric_columns: list[str],
    date_columns: list[str],
) -> tuple[object | None, str, str, str]:
    """Build one chart and return (figure, title, caption, error_message).

    If error_message is not empty, figure is None and the message explains
    how to fix the column selection.
    """
    if not x_col or x_col not in df.columns:
        return None, "", "", "Choose an X-axis column to draw the chart."

    # ---------------------------- Histogram ----------------------------
    if chart_type == "Histogram":
        if x_col not in numeric_columns:
            return None, "", "", (
                "Histogram needs a numeric X-axis column. "
                "Choose a numeric column or try a Bar chart instead."
            )
        values = df[x_col].dropna()
        omitted = len(df) - len(values)
        if values.empty:
            return None, "", "", "No data to plot: the selected column is empty."
        bins = max(3, min(30, int(bins)))
        hist_data = pd.DataFrame({x_col: values})
        fig = px.histogram(
            hist_data,
            x=x_col,
            nbins=bins,
            labels={x_col: x_col, "count": "Number of rows"},
            color_discrete_sequence=[BLUE],
        )
        fig.update_traces(marker_line_width=1.5, marker_line_color="#FFFFFF", opacity=0.94)
        style_figure(fig, height=420, x_title=x_col, y_title="Number of rows", grid_axis="y")
        title = f"Distribution of {x_col}"
        caption = f"{len(values):,} values · {bins} bins{_omitted_suffix(omitted)}"
        return fig, title, caption, ""

    # ----------------------------- Scatter -----------------------------
    if chart_type == "Scatter":
        if x_col not in numeric_columns or y_col not in numeric_columns:
            return None, "", "", (
                "Scatter plots need two numeric columns. "
                "Choose numeric columns for both X-axis and Y-axis."
            )
        if x_col == y_col:
            return None, "", "", (
                "Choose two different numeric columns so the scatter plot "
                "compares one measure against another."
            )
        base = df[[x_col, y_col]].copy()
        omitted = int(base.isna().any(axis=1).sum())
        base = base.dropna()
        if base.empty:
            return None, "", "", "No data to plot: the selected columns have no complete rows."
        total_points = len(base)
        sampled = total_points > MAX_SCATTER_POINTS
        plot = base
        if sampled:
            step = max(1, math.ceil(total_points / MAX_SCATTER_POINTS))
            plot = base.iloc[::step].copy()

        fig = px.scatter(plot, x=x_col, y=y_col, labels={x_col: x_col, y_col: y_col})
        fig.update_traces(
            mode="markers",
            marker=dict(
                size=9,
                opacity=0.82,
                color=PURPLE,
                line=dict(width=1.5, color="#FFFFFF"),
            ),
        )
        style_figure(fig, height=440, x_title=x_col, y_title=y_col, grid_axis="both")
        title = f"{y_col} vs {x_col}"
        if sampled:
            caption = f"{len(plot):,} of {total_points:,} points shown (evenly sampled)"
        else:
            caption = f"{total_points:,} points"
        caption += _omitted_suffix(omitted)
        return fig, title, caption, ""

    # ------------- Bar, Line, and Pie share the grouped data prep -------------
    use_count = (not y_col) or y_col == COUNT_LABEL
    if not use_count and (y_col not in df.columns or y_col not in numeric_columns):
        return None, "", "", "Choose a numeric Y-axis column or 'Count of rows'."
    if aggregation not in AGG_FUNCTIONS:
        aggregation = "Average"

    needed = [x_col] if use_count else [x_col, y_col]
    base = df[needed].copy()
    omitted = int(base.isna().any(axis=1).sum())
    base = base.dropna()
    if base.empty:
        return None, "", "", "No data to plot: the selected columns have no complete rows."

    is_date = x_col in date_columns or pd.api.types.is_datetime64_any_dtype(base[x_col])
    if is_date:
        parsed = (
            base[x_col]
            if pd.api.types.is_datetime64_any_dtype(base[x_col])
            else parse_dates_safely(base[x_col].astype(str).str.strip())
        )
        good_dates = parsed.notna()
        omitted += int((~good_dates).sum())
        base = base.loc[good_dates].copy()
        base[x_col] = parsed.loc[good_dates]
        if base.empty:
            return None, "", "", "No valid dates were found in the selected X-axis column."
    elif chart_type in ("Bar", "Pie") or not pd.api.types.is_numeric_dtype(base[x_col]):
        # Categories on a bar/pie/line axis are easiest to plot as text labels.
        base[x_col] = base[x_col].astype(str)

    x_key = _internal_key(df, "__dataviz_x__")
    value_key = _internal_key(df, "__dataviz_value__")
    if value_key == x_key:
        value_key += "_"

    if use_count:
        grouped = base.groupby(x_col, dropna=False, observed=True).size().reset_index(name=value_key)
    else:
        grouped = (
            base.groupby(x_col, dropna=False, observed=True)[y_col]
            .agg(AGG_FUNCTIONS[aggregation])
            .reset_index(name=value_key)
        )
    grouped = grouped.rename(columns={x_col: x_key})
    if grouped.empty:
        return None, "", "", "No data to plot for the selected columns."

    valid_rows = len(base)
    value_axis = _value_axis_label(y_col, aggregation)
    use_integer_format = use_count or aggregation == "Count"
    number_format = ",.0f" if use_integer_format else ",.2f"

    # ------------------------------- Bar -------------------------------
    if chart_type == "Bar":
        full = grouped.sort_values(value_key, ascending=False, kind="mergesort")
        total_groups = len(full)
        plot = full.head(MAX_BAR_CATEGORIES).sort_values(value_key, ascending=True, kind="mergesort")
        fig = px.bar(
            plot,
            x=value_key,
            y=x_key,
            orientation="h",
            labels={x_key: x_col, value_key: value_axis},
            color_discrete_sequence=[BLUE],
        )
        fig.update_traces(
            marker_line_width=0,
            hovertemplate=(
                f"<b>%{{y}}</b><br>{value_axis}: %{{x:{number_format}}}<extra></extra>"
            ),
        )
        height = max(360, min(620, 58 + 34 * len(plot)))
        style_figure(fig, height=height, x_title=value_axis, y_title=x_col, grid_axis="x")
        title = f"{_chart_title_noun(y_col, aggregation)} by {x_col}"
        caption = f"{valid_rows:,} rows grouped into {total_groups:,} groups"
        if total_groups > MAX_BAR_CATEGORIES:
            caption += f" · top {MAX_BAR_CATEGORIES} shown"
        caption += _omitted_suffix(omitted)
        return fig, title, caption, ""

    # ------------------------------- Pie -------------------------------
    if chart_type == "Pie":
        full = grouped.sort_values(value_key, ascending=False, kind="mergesort")
        if bool((full[value_key] < 0).any()):
            return None, "", "", (
                "Pie charts cannot show negative values. "
                "Choose a different Y-axis column, use 'Count of rows', or try a Bar chart."
            )
        positive = full[full[value_key] > 0].copy()
        zero_groups = len(full) - len(positive)
        if positive.empty:
            return None, "", "", (
                "No positive values are available for a pie chart. "
                "Try another Y-axis column or use 'Count of rows'."
            )

        remaining = len(positive) - MAX_PIE_SLICES
        other_label: str | None = None
        plot = positive
        if remaining > 0:
            top = positive.head(MAX_PIE_SLICES).copy()
            rest_sum = float(positive.iloc[MAX_PIE_SLICES:][value_key].sum())
            other_label = "Other"
            suffix = 2
            existing = set(top[x_key].astype(str))
            while other_label in existing:
                other_label = f"Other {suffix}"
                suffix += 1
            other_row = pd.DataFrame({x_key: [other_label], value_key: [rest_sum]})
            plot = pd.concat([top, other_row], ignore_index=True)

        colors = []
        for index, label in enumerate(plot[x_key].astype(str)):
            if other_label is not None and label == other_label and index == len(plot) - 1:
                colors.append("#94A3B8")
            else:
                colors.append(PALETTE[index % len(PALETTE)])

        fig = px.pie(
            plot,
            names=x_key,
            values=value_key,
            hole=0.55,
            color_discrete_sequence=colors,
            # Keep slices in descending-value order with "Other" last.
            category_orders={x_key: plot[x_key].tolist()},
        )
        fig.update_traces(
            marker=dict(colors=colors, line=dict(color="#FFFFFF", width=2.5)),
            textposition="inside",
            textinfo="percent",
            sort=False,
            hovertemplate=(
                f"<b>%{{label}}</b><br>{value_axis}: %{{value:{number_format}}}"
                "<br>%{percent}<extra></extra>"
            ),
        )
        style_figure(
            fig,
            height=410,
            x_title=None,
            y_title=None,
            showlegend=True,
            legend_right=True,
        )
        title = (
            f"Share of rows by {x_col}"
            if use_count
            else f"{_chart_title_noun(y_col, aggregation)} by {x_col}"
        )
        if other_label is not None:
            caption = f"Top {MAX_PIE_SLICES} groups + {other_label} · {valid_rows:,} rows"
        else:
            caption = f"{len(plot):,} groups · {valid_rows:,} rows"
        if zero_groups:
            caption += f" · {zero_groups} zero-value group{'s' if zero_groups != 1 else ''} omitted"
        caption += _omitted_suffix(omitted)
        return fig, title, caption, ""

    # ------------------------------- Line ------------------------------
    full = grouped.sort_values(x_key, ascending=True, kind="mergesort")
    total_points = len(full)
    sampled = total_points > MAX_LINE_POINTS
    plot = full
    if sampled:
        step = max(1, math.ceil(total_points / MAX_LINE_POINTS))
        plot = full.iloc[::step].copy()

    show_markers = len(plot) <= 40
    fig = px.line(
        plot,
        x=x_key,
        y=value_key,
        markers=show_markers,
        labels={x_key: x_col, value_key: value_axis},
        color_discrete_sequence=[BLUE],
    )
    fig.update_traces(
        line=dict(color=BLUE, width=3),
        marker=dict(size=8, color=BLUE, line=dict(width=1.5, color="#FFFFFF")),
        hovertemplate=(
            f"<b>%{{x}}</b><br>{value_axis}: %{{y:{number_format}}}<extra></extra>"
        ),
    )
    style_figure(fig, height=420, x_title=x_col, y_title=value_axis, grid_axis="y")
    if is_date:
        fig.update_xaxes(type="date")
    noun = _chart_title_noun(y_col, aggregation)
    title = f"{noun} over {x_col}" if is_date else f"{noun} by {x_col}"
    caption = f"{valid_rows:,} rows grouped into {total_points:,} points"
    if sampled:
        caption += f" · showing {len(plot):,} evenly spaced points"
    caption += _omitted_suffix(omitted)
    return fig, title, caption, ""


# ---------------------------------------------------------------------------
# Streamlit user interface
# ---------------------------------------------------------------------------

def inject_styles() -> None:
    """Add the small amount of custom CSS needed for the hero and mobile polish."""
    st.html(f"<style>{APP_CSS}</style>")


def render_hero() -> None:
    """Show the gradient title banner at the top of the page."""
    st.html(HERO_HTML)


def render_clean_note(message: str) -> None:
    """Show a friendly green note describing what cleaning was applied."""
    st.html(
        '<div class="clean-strip" role="status">'
        '<span class="tick" aria-hidden="true">&#10003;</span>'
        f"<span>{html.escape(message)}</span></div>"
    )


def _safe_display_name(file_name: str) -> str:
    """Make a file name safe to show inside Markdown/inline code."""
    return file_name.replace("`", "'").replace("\r", " ").replace("\n", " ")[:120]


def _option_index(options: list[str], value: str | None) -> int:
    return options.index(value) if value in options else 0


def load_active_dataset() -> tuple[pd.DataFrame, str, str, str, str]:
    """Render the data-source card and return the cleaned active dataset.

    Returns (dataframe, cleaning_message, display_file_name, download_stem,
    dataset_signature). Invalid or missing files show a friendly message and
    stop the page before any dashboard is drawn.
    """
    with st.card(
        label="Data source",
        icon=":material/database:",
        caption=(
            "Start with the built-in student sample, or upload your own "
            "CSV / Excel file. Files are processed only for this session."
        ),
        key="source_card",
        elevated=True,
        border=True,
    ):
        source = st.segmented_control(
            "Choose a data source",
            options=["Sample dataset", "Upload a file"],
            default="Sample dataset",
            selection_mode="single",
            required=True,
            key="data_source",
            label_visibility="collapsed",
            width="stretch",
        )
        source = source or "Sample dataset"

        file_name = ""
        raw_bytes = b""
        is_upload = source == "Upload a file"

        if is_upload:
            uploaded_file = st.file_uploader(
                "Upload a CSV or Excel file",
                type=["csv", "xlsx"],
                accept_multiple_files=False,
                key="uploaded_file",
                help=f"Accepted formats: .csv and .xlsx, up to {MAX_UPLOAD_MB} MB each.",
            )
            if uploaded_file is None:
                st.info(
                    "Choose a .csv or .xlsx file to build your dashboard. "
                    "Your file stays in this browser session and is not saved anywhere.",
                    icon=":material/upload_file:",
                )
                st.stop()
            file_name = uploaded_file.name or "uploaded_file"
            raw_bytes = uploaded_file.getvalue()
        else:
            if not SAMPLE_PATH.exists():
                st.error(
                    "The built-in sample_data.csv file could not be found. "
                    "Make sure it sits next to app.py, or upload your own CSV / Excel file.",
                    icon=":material/error:",
                )
                st.stop()
            file_name = SAMPLE_PATH.name
            raw_bytes = SAMPLE_PATH.read_bytes()

        # Read and clean inside one guarded block so every problem gets a clear message.
        try:
            raw_df = (
                read_uploaded_file(file_name, raw_bytes)
                if is_upload
                else read_csv_bytes(raw_bytes)
            )
            df, cleaning_message = clean_dataset(raw_df)
        except DataProblem as problem:
            st.error(str(problem), icon=":material/error:")
            st.caption(
                "Try another file, or switch the data source to **Sample dataset** "
                "to explore the demo."
            )
            st.stop()
        except Exception:
            st.error(
                "Something unexpected went wrong while reading this file. "
                "Check that it is a valid CSV or .xlsx file and try again.",
                icon=":material/error:",
            )
            st.caption(
                "If the problem continues, try re-saving the file or switch to the sample dataset."
            )
            st.stop()

        signature = hashlib.sha256(raw_bytes).hexdigest()[:12]
        st.caption(
            f"**Active dataset:** `{_safe_display_name(file_name)}` · "
            f"{len(df):,} rows × {len(df.columns):,} columns after cleaning"
        )
        render_clean_note(cleaning_message)

    return df, cleaning_message, file_name, make_download_stem(file_name), signature


def render_overview_tab(
    df: pd.DataFrame,
    numeric_columns: list[str],
    date_columns: list[str],
    category_columns: list[str],
    summary: pd.DataFrame,
) -> None:
    """KPI cards, a column profile table, and a preview of the first 10 rows."""
    missing_cells = int(df.isna().sum().sum())
    categorical_count = len(df.columns) - len(numeric_columns)

    # 160px lets phones show two KPI cards per row while desktops keep all five.
    with st.grid(columns="auto", min_column_width=160, gap="small", key="kpi_grid"):
        st.metric(
            "Total rows",
            f"{len(df):,}",
            icon=":material/table_rows:",
            border=True,
            help="Rows left after removing empty and duplicate rows.",
        )
        st.metric(
            "Total columns",
            f"{len(df.columns):,}",
            icon=":material/view_column:",
            border=True,
            help="Columns left after removing completely empty columns.",
        )
        st.metric(
            "Missing cells",
            f"{missing_cells:,}",
            icon=":material/report:",
            border=True,
            help="Empty cells that were kept and counted as missing values.",
        )
        st.metric(
            "Numeric",
            f"{len(numeric_columns):,}",
            icon=":material/numbers:",
            border=True,
            help="Numeric columns: values pandas recognizes as numbers (integers or decimals).",
        )
        st.metric(
            "Categorical",
            f"{categorical_count:,}",
            icon=":material/category:",
            border=True,
            help="Categorical columns: text columns plus any automatically detected date columns.",
        )

    profile_display = summary[
        ["Column", "Type", "Non-null", "Missing", "Missing (%)", "Unique", "Most frequent", "Top frequency"]
    ].copy()
    profile_height = min(520, max(150, 38 * (len(profile_display) + 1) + 3))

    with st.card(
        label="Column profile",
        icon=":material/view_column:",
        caption="Every column with its type, missing-value count, unique count, and most common entry.",
        key="profile_card",
        elevated=True,
        border=True,
    ):
        st.dataframe(
            profile_display,
            hide_index=True,
            width="stretch",
            height=profile_height,
            placeholder="—",
            alt="Column profile showing each column's type, non-null count, missing count, missing percentage, unique count, and most frequent value",
            column_config={
                "Column": st.column_config.TextColumn("Column", width="medium"),
                "Type": st.column_config.TextColumn("Type", width="small"),
                "Non-null": st.column_config.NumberColumn("Non-null", format="%d"),
                "Missing": st.column_config.NumberColumn("Missing", format="%d"),
                "Missing (%)": st.column_config.NumberColumn("Missing (%)", format="%.2f%%"),
                "Unique": st.column_config.NumberColumn("Unique", format="%d"),
                "Most frequent": st.column_config.TextColumn("Most frequent", width="medium"),
                "Top frequency": st.column_config.NumberColumn("Top freq.", format="%d"),
            },
        )
        notes: list[str] = []
        if numeric_columns:
            notes.append(f"Numeric: {', '.join(numeric_columns)}.")
        if category_columns:
            notes.append(f"Categorical: {', '.join(category_columns)}.")
        if date_columns:
            notes.append(f"Date (used for line charts): {', '.join(date_columns)}.")
        if notes:
            st.caption(" ".join(notes))

    shown_rows = min(10, len(df))
    with st.card(
        label="Data preview",
        icon=":material/table_view:",
        caption=f"First {shown_rows} of {len(df):,} rows after cleaning.",
        key="preview_card",
        elevated=True,
        border=True,
    ):
        st.dataframe(
            df.head(10),
            hide_index=True,
            width="stretch",
            height="auto",
            placeholder="—",
            alt=f"Preview of the first {shown_rows} rows of the cleaned dataset",
        )


def render_visualize_tab(
    df: pd.DataFrame,
    numeric_columns: list[str],
    date_columns: list[str],
    category_columns: list[str],
    signature: str,
) -> None:
    """Chart builder controls and one interactive Plotly Express chart."""
    default_chart = choose_chart_type(numeric_columns, date_columns, category_columns)
    blocked_message = ""
    chart_type = default_chart

    with st.card(
        label="Chart builder",
        icon=":material/tune:",
        caption="Pick a chart type, then choose the columns to compare. The chart updates instantly.",
        key="builder_card",
        elevated=True,
        border=True,
    ):
        with st.grid(columns="auto", min_column_width=178, gap="medium", key="chart_controls"):
            chart_type = st.selectbox(
                "Chart type",
                CHART_TYPES,
                index=_option_index(CHART_TYPES, default_chart),
                key=f"chart_type_{signature}",
            )
            defaults = choose_defaults(
                chart_type, df, numeric_columns, date_columns, category_columns
            )

            x_col: str | None = None
            y_col: str | None = None
            aggregation = "Average"
            bins = 10

            if chart_type == "Histogram":
                if not numeric_columns:
                    blocked_message = (
                        "Histogram needs at least one numeric column, and this dataset has none. "
                        "Try a Bar, Line, or Pie chart to count rows instead."
                    )
                else:
                    x_options = list(numeric_columns)
                    x_col = st.selectbox(
                        "X-axis (numeric)",
                        x_options,
                        index=_option_index(x_options, defaults["x"]),
                        key=f"x_{signature}_{chart_type}",
                    )
                    bins = st.slider(
                        "Histogram bins",
                        min_value=3,
                        max_value=30,
                        value=10,
                        step=1,
                        key=f"bins_{signature}",
                        help="More bins show finer detail; fewer bins show a broader shape.",
                    )
            elif chart_type == "Scatter":
                if len(numeric_columns) < 2:
                    blocked_message = (
                        "Scatter plots need two numeric columns. This dataset has "
                        f"{len(numeric_columns)}. Try a Histogram, Bar, Line, or Pie chart instead."
                    )
                else:
                    x_options = list(numeric_columns)
                    y_options = list(numeric_columns)
                    x_col = st.selectbox(
                        "X-axis (numeric)",
                        x_options,
                        index=_option_index(x_options, defaults["x"]),
                        key=f"x_{signature}_{chart_type}",
                    )
                    y_col = st.selectbox(
                        "Y-axis (numeric)",
                        y_options,
                        index=_option_index(y_options, defaults["y"]),
                        key=f"y_{signature}_{chart_type}",
                    )
            else:
                x_options = list(df.columns)
                y_options = list(numeric_columns) + [COUNT_LABEL]
                y_default = defaults["y"] if defaults["y"] in y_options else COUNT_LABEL
                x_col = st.selectbox(
                    "X-axis",
                    x_options,
                    index=_option_index(x_options, defaults["x"]),
                    key=f"x_{signature}_{chart_type}",
                )
                y_col = st.selectbox(
                    "Y-axis",
                    y_options,
                    index=_option_index(y_options, y_default),
                    key=f"y_{signature}_{chart_type}",
                )
                aggregation = st.selectbox(
                    "Aggregation",
                    AGGREGATIONS,
                    index=_option_index(AGGREGATIONS, defaults["agg"]),
                    key=f"agg_{signature}_{chart_type}",
                    disabled=(y_col == COUNT_LABEL),
                    help=(
                        "How numeric Y values are combined for each X value."
                        if y_col != COUNT_LABEL
                        else "Counting rows does not need an aggregation, so this is disabled."
                    ),
                )

        if blocked_message:
            st.info(blocked_message, icon=":material/lightbulb:")

    fig = None
    title = ""
    caption = ""
    error_message = ""

    if not blocked_message:
        fig, title, caption, error_message = build_chart(
            df=df,
            chart_type=chart_type,
            x_col=x_col,
            y_col=y_col,
            aggregation=aggregation,
            bins=bins,
            numeric_columns=numeric_columns,
            date_columns=date_columns,
        )

    if fig is not None:
        chart_alt = f"{title}. {caption}" if caption else title
        with st.card(
            label=title,
            icon=CHART_ICONS.get(chart_type, ":material/insights:"),
            caption=caption,
            key="chart_card",
            elevated=True,
            border=True,
        ):
            st.plotly_chart(
                fig,
                width="stretch",
                theme=None,  # use our own blue/purple Plotly styling
                config=PLOTLY_CONFIG,
                alt=chart_alt,
                key=f"chart_plot_{signature}_{chart_type}",
            )
    else:
        message = error_message or blocked_message or "Choose valid columns to draw a chart."
        with st.card(
            label="Chart preview",
            icon=":material/insights:",
            key="chart_card",
            elevated=True,
            border=True,
        ):
            st.info(message, icon=":material/lightbulb:")


def render_download_tab(df: pd.DataFrame, summary: pd.DataFrame, download_stem: str) -> None:
    """Download cards for cleaned data and the statistical summary, plus a preview."""
    cleaned_bytes = dataframe_to_csv_bytes(df)
    summary_bytes = dataframe_to_csv_bytes(summary)
    cleaned_name = f"{download_stem}_cleaned.csv"
    summary_name = f"{download_stem}_summary.csv"

    # Up to two cards side by side; they stack into one column on narrow screens.
    with st.grid(columns=2, min_column_width=295, gap="medium", key="download_grid"):
        with st.card(
            label="Cleaned dataset",
            icon=":material/table_view:",
            caption="Your cleaned table as a CSV file, ready for Excel or Google Sheets.",
            key="download_data_card",
            elevated=True,
            border=True,
        ):
            st.html(
                '<div class="download-meta">'
                f'<span class="meta-pill">{len(df):,} rows × {len(df.columns):,} columns</span>'
                f'<span class="meta-file">{html.escape(cleaned_name)}</span>'
                "</div>"
            )
            st.download_button(
                "Download cleaned CSV",
                data=cleaned_bytes,
                file_name=cleaned_name,
                mime="text/csv",
                icon=":material/download:",
                type="primary",
                on_click="ignore",
                width="stretch",
                key="download_data_button",
            )

        with st.card(
            label="Statistical summary",
            icon=":material/report:",
            caption="One row per column with types, missing values, unique counts, and key statistics.",
            key="download_summary_card",
            elevated=True,
            border=True,
        ):
            st.html(
                '<div class="download-meta">'
                f'<span class="meta-pill">{len(summary):,} columns profiled</span>'
                f'<span class="meta-file">{html.escape(summary_name)}</span>'
                "</div>"
            )
            st.download_button(
                "Download summary CSV",
                data=summary_bytes,
                file_name=summary_name,
                mime="text/csv",
                icon=":material/download:",
                type="secondary",
                on_click="ignore",
                width="stretch",
                key="download_summary_button",
            )

    preview_height = min(560, max(150, 38 * (len(summary) + 1) + 3))
    with st.card(
        label="Summary preview",
        icon=":material/description:",
        caption="This is the table inside the statistical summary download. Scroll inside the table to see every column.",
        key="summary_preview_card",
        elevated=True,
        border=True,
    ):
        st.dataframe(
            summary,
            hide_index=True,
            width="stretch",
            height=preview_height,
            placeholder="—",
            alt="Statistical summary table with one row per column, including type, missing values, unique counts, mean, median, standard deviation, minimum, maximum, and most frequent value",
            column_config={
                "Column": st.column_config.TextColumn("Column", width="medium"),
                "Type": st.column_config.TextColumn("Type", width="small"),
                "Non-null": st.column_config.NumberColumn("Non-null", format="%d"),
                "Missing": st.column_config.NumberColumn("Missing", format="%d"),
                "Missing (%)": st.column_config.NumberColumn("Missing (%)", format="%.2f%%"),
                "Unique": st.column_config.NumberColumn("Unique", format="%d"),
                "Mean": st.column_config.NumberColumn("Mean", format="%.2f"),
                "Median": st.column_config.NumberColumn("Median", format="%.2f"),
                "Std dev": st.column_config.NumberColumn("Std dev", format="%.2f"),
                "Min": st.column_config.NumberColumn("Min", format="%.2f"),
                "Max": st.column_config.NumberColumn("Max", format="%.2f"),
                "Most frequent": st.column_config.TextColumn("Most frequent", width="medium"),
                "Top frequency": st.column_config.NumberColumn("Top frequency", format="%d"),
            },
        )


def main() -> None:
    """Run the whole app from top to bottom."""
    inject_styles()
    render_hero()

    df, _cleaning_message, _file_name, download_stem, signature = load_active_dataset()

    # Classify columns once so every tab agrees on types and totals.
    numeric_columns = df.select_dtypes(include="number").columns.tolist()
    date_columns = detect_date_columns(df, numeric_columns)
    category_columns = [
        column for column in df.columns
        if column not in numeric_columns and column not in date_columns
    ]
    summary = build_column_profile(df, numeric_columns, date_columns)

    overview_tab, visualize_tab, download_tab = st.tabs(
        ["Overview", "Visualize", "Download"], key="main_tabs"
    )
    with overview_tab:
        render_overview_tab(
            df, numeric_columns, date_columns, category_columns, summary
        )
    with visualize_tab:
        render_visualize_tab(
            df, numeric_columns, date_columns, category_columns, signature
        )
    with download_tab:
        render_download_tab(df, summary, download_stem)


if __name__ == "__main__":
    main()
