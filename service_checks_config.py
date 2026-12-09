"""
Settings for service_checks_report.py  --  edit only this file.
"""

from pathlib import Path

# ----------------------------------------------------------------------
# 1. WHERE THE EXCEL FILE IS  (fill this in)
# ----------------------------------------------------------------------
EXCEL_PATH = Path(r"T:/Security/Ծառայողական ստուգումներ.xlsx")

# Where report.docx / report.pdf are saved (a folder next to the script).
OUTPUT_DIR = Path(__file__).resolve().parent / "output"

# ----------------------------------------------------------------------
# 2. WHICH PERIOD THE REPORT COVERS
# ----------------------------------------------------------------------
# PERIOD_MODE:
#   "month" -> one month           uses YEAR and MONTH
#   "range" -> several months      uses YEAR, START_MONTH and END_MONTH
#   "year"  -> the whole year      uses YEAR only
PERIOD_MODE = "range"

YEAR = 2026
MONTH = 8            # used when PERIOD_MODE = "month"       (1-12)
START_MONTH = 2      # used when PERIOD_MODE = "range"       (1-12)
END_MONTH = 4        # used when PERIOD_MODE = "range"       (1-12, >= START_MONTH)

# Which date decides whether a check belongs to the period:
#   "created"   -> checks created in the period
#   "completed" -> checks completed in the period (unfinished ones are left out)
DATE_FIELD = "created"

# ----------------------------------------------------------------------
# 3. SHEETS  (title shown in the report, sheet name in the Excel file)
#    Sheet names are matched ignoring upper/lower case and extra spaces.
# ----------------------------------------------------------------------
SHEETS = [
    ("Внутренняя безопасность",     "Internal Security"),
    ("Экономическая безопасность",  "Economic Security"),
    ("Информационная безопасность", "Information Security"),
]

# Common typo accepted automatically, in case a sheet is named that way.
SHEET_ALIASES = {
    "Information Security": ["Infomration Securiy", "Infomration Security", "Information Securiy"],
    "Economic Security":    ["Economic Securiy"],
}

# ----------------------------------------------------------------------
# 4. LOOK OF THE REPORT
# ----------------------------------------------------------------------
REPORT_TITLE_PREFIX = "Отчет по служебным проверкам"
INCLUDE_MONTHLY_BREAKDOWN = True   # month-by-month table for "range" and "year"
INCLUDE_SUMMARY_TABLES = True      # Количество table after each department
