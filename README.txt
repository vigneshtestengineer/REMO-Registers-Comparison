PDF DOCUMENT VALIDATION TOOL — Enhanced Edition
================================================

HOW TO RUN
----------
GUI Mode (double-click or run without arguments):
    python "Doc Validation.py"

CLI Mode:
    python "Doc Validation.py" expected.pdf actual.pdf --excel report.xlsx --html report.html

FILTER OPTIONS (CLI --filter flag):
    full       - All comparisons (default)
    headers    - Header lines only
    footers    - Footer lines only
    data       - Data rows & columns
    fields     - Field-wise (key:value pairs)
    employees  - Employee attendance rows

INSTALL DEPENDENCIES
--------------------
    pip install pdfplumber openpyxl

OUTPUT FILES
------------
• Excel (.xlsx) — Multi-sheet report:
    1. Overview            — Summary with overall result
    2. Document & Header   — Header line comparison
    3. Establishment Details — Field-wise comparison
    4. Table Headers       — Column data comparison
    5. Employee Attendance — Per-employee breakdown
    6. Totals & Footer     — Footer lines
    2. All Differences     — Every difference in one table
    Summary                — Quick stats

• HTML report — Interactive browser report:
    - Color-coded match/mismatch
    - Filter tabs: All / Headers / Footers / Data / Columns / Field-wise / Employee-wise / Mismatches Only
    - Summary cards per section
    - Match rate progress bar
