"""
Builds a Word + PDF report from the "Ծառայողական ստուգումներ" Excel file.

The file has one sheet per department with the columns
    Name | Created Date | Completed Date | Assignment No. | (Outcome, optional)

Settings (path, month / range / year) are in service_checks_config.py.
They can also be overridden from the command line:

    python service_checks_report.py
    python service_checks_report.py --mode month --year 2026 --month 8
    python service_checks_report.py --mode range --year 2026 --start 2 --end 4
    python service_checks_report.py --mode year  --year 2026
    python service_checks_report.py --excel "D:/data/file.xlsx"
"""

from __future__ import annotations

import argparse
import calendar
import re
import sys
from datetime import date, datetime
from pathlib import Path
from typing import Dict, List, Optional, Tuple

from docx import Document
from docx.enum.section import WD_ORIENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Inches
from openpyxl import load_workbook
from openpyxl.utils.datetime import from_excel
from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

import service_checks_config as cfg

MONTHS_RU = ["Январь", "Февраль", "Март", "Апрель", "Май", "Июнь", "Июль",
             "Август", "Сентябрь", "Октябрь", "Ноябрь", "Декабрь"]

# Header names accepted for each column (compared in lower case, letters and digits only).
COLUMN_ALIASES = {
    "name":       {"name", "title", "checkname"},
    "created":    {"createddate", "created", "datecreated", "createdon"},
    "completed":  {"completeddate", "completed", "datecompleted", "completedon"},
    "assignment": {"assignmentno", "assignmentnumber", "assignment", "assignmentn", "no"},
    "outcome":    {"outcome", "decision", "result"},
}
REQUIRED_COLUMNS = ("name", "created", "completed", "assignment")


# ----------------------------------------------------------------------
# Period
# ----------------------------------------------------------------------

def build_period(mode: str, year: int, month: int, start: int, end: int) -> Tuple[date, date, str, str]:
    """Return (first_day, last_day, label_for_title, file_suffix)."""
    mode = mode.strip().lower()

    def check_month(value: int, name: str) -> None:
        if not 1 <= value <= 12:
            raise ValueError(f"{name} must be between 1 and 12, got {value}")

    if mode == "month":
        check_month(month, "MONTH")
        last = calendar.monthrange(year, month)[1]
        return (date(year, month, 1), date(year, month, last),
                f"{MONTHS_RU[month - 1]} {year}", f"{year}_{month:02d}")

    if mode == "range":
        check_month(start, "START_MONTH")
        check_month(end, "END_MONTH")
        if start > end:
            raise ValueError(f"START_MONTH ({start}) is after END_MONTH ({end})")
        last = calendar.monthrange(year, end)[1]
        return (date(year, start, 1), date(year, end, last),
                f"{MONTHS_RU[start - 1]} – {MONTHS_RU[end - 1]} {year}",
                f"{year}_{start:02d}-{end:02d}")

    if mode == "year":
        return date(year, 1, 1), date(year, 12, 31), f"{year} год", f"{year}"

    raise ValueError(f'PERIOD_MODE must be "month", "range" or "year", got "{mode}"')


# ----------------------------------------------------------------------
# Reading Excel
# ----------------------------------------------------------------------

def norm_key(value: object) -> str:
    return re.sub(r"[^0-9a-zA-Z\u0400-\u04FF\u0530-\u058F]", "", str(value or "")).lower()


def to_date(value: object, warnings: List[str], where: str) -> Optional[date]:
    """Convert a cell to a date. Empty -> None; unreadable text -> None + warning."""
    if value is None:
        return None
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    if isinstance(value, (int, float)):
        try:
            return from_excel(value).date()
        except Exception:
            warnings.append(f"{where}: cannot read date number {value!r}")
            return None

    text = str(value).strip()
    if text in ("", "-", "—", "–"):
        return None

    m = re.match(r"^(\d{1,2})[./-](\d{1,2})[./-](\d{4})", text)
    if m:
        try:
            return date(int(m.group(3)), int(m.group(2)), int(m.group(1)))
        except ValueError:
            pass
    m = re.match(r"^(\d{4})[./-](\d{1,2})[./-](\d{1,2})", text)
    if m:
        try:
            return date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        except ValueError:
            pass

    warnings.append(f"{where}: cannot read date {text!r}")
    return None


def clean_text(value: object) -> str:
    return "" if value is None else str(value).strip()


def find_sheet(workbook, sheet_name: str):
    wanted = {norm_key(sheet_name)}
    wanted.update(norm_key(a) for a in cfg.SHEET_ALIASES.get(sheet_name, []))
    for ws in workbook.worksheets:
        if norm_key(ws.title) in wanted:
            return ws
    return None


def read_sheet(ws, warnings: List[str]) -> Tuple[List[Dict[str, object]], bool]:
    """Return (rows, has_outcome_column)."""
    header_row = next(ws.iter_rows(min_row=1, max_row=1, values_only=True), None)
    if not header_row:
        raise ValueError(f"Sheet '{ws.title}' is empty")

    columns: Dict[str, int] = {}
    for index, header in enumerate(header_row):
        key = norm_key(header)
        for field, aliases in COLUMN_ALIASES.items():
            if key in aliases and field not in columns:
                columns[field] = index

    missing = [f for f in REQUIRED_COLUMNS if f not in columns]
    if missing:
        found = [str(h) for h in header_row if h is not None]
        raise ValueError(
            f"Sheet '{ws.title}': column(s) not found: {', '.join(missing)}. "
            f"Headers in the sheet: {found}"
        )

    def cell(row: tuple, field: str) -> object:
        index = columns.get(field)
        return row[index] if index is not None and index < len(row) else None

    rows: List[Dict[str, object]] = []
    for excel_row, row in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
        if not any(v is not None and str(v).strip() != "" for v in row):
            continue
        where = f"{ws.title} row {excel_row}"
        rows.append({
            "name": clean_text(cell(row, "name")),
            "created": to_date(cell(row, "created"), warnings, where + " (Created Date)"),
            "completed": to_date(cell(row, "completed"), warnings, where + " (Completed Date)"),
            "assignment": clean_text(cell(row, "assignment")),
            "outcome": clean_text(cell(row, "outcome")),
        })
    return rows, "outcome" in columns


def load_departments(excel_path: Path, warnings: List[str]) -> List[Dict[str, object]]:
    if not excel_path.exists():
        parent = excel_path.parent
        hint = ""
        if parent.exists():
            names = ", ".join(p.name for p in parent.glob("*.xls*"))
            hint = f"\nFiles actually in {parent}: {names}"
        else:
            hint = f"\nFolder not reachable: {parent}"
        raise FileNotFoundError(f"Excel file not found: {excel_path}{hint}")

    workbook = load_workbook(excel_path, data_only=True)
    departments = []
    for title, sheet_name in cfg.SHEETS:
        ws = find_sheet(workbook, sheet_name)
        if ws is None:
            warnings.append(
                f"Sheet '{sheet_name}' not found (sheets in file: {', '.join(workbook.sheetnames)})"
            )
            continue
        rows, has_outcome = read_sheet(ws, warnings)
        departments.append({"title": title, "rows": rows, "has_outcome": has_outcome})
    if not departments:
        raise ValueError("None of the configured sheets were found in the Excel file")
    return departments


# ----------------------------------------------------------------------
# Filtering and statistics
# ----------------------------------------------------------------------

def filter_rows(rows: List[Dict[str, object]], start: date, end: date, field: str,
                warnings: List[str], title: str) -> List[Dict[str, object]]:
    selected = []
    no_date = 0
    for row in rows:
        d = row[field]
        if d is None:
            if field == "created":
                no_date += 1
            continue
        if start <= d <= end:
            selected.append(row)
    if no_date:
        warnings.append(f"{title}: {no_date} row(s) have no Created Date and were skipped")
    selected.sort(key=lambda r: (r[field], r["assignment"]))
    return selected


def fmt_date(value: Optional[date]) -> str:
    return value.strftime("%d.%m.%Y") if value else ""


def counts(rows: List[Dict[str, object]]) -> Tuple[int, int, int]:
    done = sum(1 for r in rows if r["completed"] is not None)
    return len(rows), done, len(rows) - done


def monthly_breakdown(rows: List[Dict[str, object]], start: date, end: date, field: str) -> List[List[str]]:
    result = []
    year, month = start.year, start.month
    while (year, month) <= (end.year, end.month):
        in_month = [r for r in rows if r[field].year == year and r[field].month == month]
        total, done, pending = counts(in_month)
        result.append([f"{MONTHS_RU[month - 1]} {year}", str(total), str(done), str(pending)])
        month += 1
        if month == 13:
            year, month = year + 1, 1
    return result


def table_headers(has_outcome: bool) -> List[str]:
    headers = ["№", "Название", "Дата создания", "Дата завершения", "№ задания"]
    if has_outcome:
        headers.append("Результат")
    return headers


def table_rows(rows: List[Dict[str, object]], has_outcome: bool) -> List[List[str]]:
    result = []
    for number, r in enumerate(rows, start=1):
        line = [str(number), r["name"], fmt_date(r["created"]), fmt_date(r["completed"]), r["assignment"]]
        if has_outcome:
            line.append(r["outcome"])
        result.append(line)
    return result


def summary_rows(rows: List[Dict[str, object]]) -> List[List[str]]:
    total, done, pending = counts(rows)
    return [["Показатель", "Количество"],
            ["Всего проверок", str(total)],
            ["Завершено", str(done)],
            ["В работе", str(pending)]]


BREAKDOWN_HEADERS = ["Месяц", "Всего", "Завершено", "В работе"]


# ----------------------------------------------------------------------
# Word
# ----------------------------------------------------------------------

def add_word_table(document: Document, headers: List[str], body: List[List[str]]) -> None:
    table = document.add_table(rows=1, cols=len(headers))
    table.style = "Table Grid"
    for index, header in enumerate(headers):
        run = table.rows[0].cells[index].paragraphs[0].add_run(header)
        run.bold = True
    for line in body:
        cells = table.add_row().cells
        for index, value in enumerate(line):
            cells[index].text = value
    document.add_paragraph()


def create_word(path: Path, title: str, sections: List[Dict[str, object]]) -> None:
    document = Document()
    section = document.sections[0]
    section.orientation = WD_ORIENT.LANDSCAPE
    section.page_width, section.page_height = section.page_height, section.page_width
    section.left_margin = section.right_margin = Inches(0.5)

    heading = document.add_heading(title, level=1)
    heading.alignment = WD_ALIGN_PARAGRAPH.CENTER

    for sec in sections:
        document.add_heading("•   " + sec["title"], level=2)
        if sec["body"]:
            add_word_table(document, sec["headers"], sec["body"])
        else:
            document.add_paragraph("За выбранный период проверок нет.")
        if sec["breakdown"]:
            document.add_paragraph("По месяцам:")
            add_word_table(document, BREAKDOWN_HEADERS, sec["breakdown"])
        if sec["summary"]:
            add_word_table(document, sec["summary"][0], sec["summary"][1:])

    path.parent.mkdir(parents=True, exist_ok=True)
    document.save(path)


# ----------------------------------------------------------------------
# PDF
# ----------------------------------------------------------------------

def register_fonts() -> Tuple[str, str]:
    def first(paths):
        return next((p for p in paths if Path(p).exists()), None)

    regular = first(["C:/Windows/Fonts/arial.ttf", "/Library/Fonts/Arial.ttf",
                     "/System/Library/Fonts/Supplemental/Arial.ttf",
                     "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"])
    bold = first(["C:/Windows/Fonts/arialbd.ttf", "/Library/Fonts/Arial Bold.ttf",
                  "/System/Library/Fonts/Supplemental/Arial Bold.ttf",
                  "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"])
    if not regular or not bold:
        raise FileNotFoundError("No Unicode TrueType font found for PDF generation.")
    pdfmetrics.registerFont(TTFont("ReportFont", regular))
    pdfmetrics.registerFont(TTFont("ReportFont-Bold", bold))
    return "ReportFont", "ReportFont-Bold"


def column_widths(headers: List[str], body: List[List[str]], total: float) -> List[float]:
    weights = []
    for index, header in enumerate(headers):
        longest = max([len(header)] + [len(line[index]) for line in body if index < len(line)])
        weights.append(max(6, min(45, longest)))
    scale = total / sum(weights)
    return [w * scale for w in weights]


def pdf_table(headers: List[str], body: List[List[str]], width: float, fonts, styles, fit: bool = True) -> Table:
    normal, bold = fonts
    cell_style, head_style = styles
    data = [[Paragraph(h, head_style) for h in headers]]
    for line in body:
        data.append([Paragraph(value, cell_style) for value in line])
    widths = column_widths(headers, body, width) if fit else [width / len(headers)] * len(headers)
    table = Table(data, colWidths=widths, repeatRows=1, hAlign="LEFT")
    table.setStyle(TableStyle([
        ("GRID", (0, 0), (-1, -1), 0.5, colors.black),
        ("BACKGROUND", (0, 0), (-1, 0), colors.whitesmoke),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("LEFTPADDING", (0, 0), (-1, -1), 4), ("RIGHTPADDING", (0, 0), (-1, -1), 4),
        ("TOPPADDING", (0, 0), (-1, -1), 3), ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
    ]))
    return table


def create_pdf(path: Path, title: str, sections: List[Dict[str, object]]) -> None:
    normal, bold = register_fonts()
    base = getSampleStyleSheet()
    cell_style = ParagraphStyle("Cell", parent=base["BodyText"], fontName=normal, fontSize=8, leading=10, wordWrap="CJK")
    head_style = ParagraphStyle("Head", parent=cell_style, fontName=bold)
    title_style = ParagraphStyle("Title", parent=base["Heading1"], fontName=bold, fontSize=18,
                                 leading=22, alignment=TA_CENTER, spaceAfter=18)
    h2 = ParagraphStyle("H2", parent=base["Heading2"], fontName=bold, fontSize=13, leading=16,
                        spaceBefore=12, spaceAfter=8)

    path.parent.mkdir(parents=True, exist_ok=True)
    doc = SimpleDocTemplate(str(path), pagesize=landscape(A4), leftMargin=28, rightMargin=28,
                            topMargin=36, bottomMargin=36)
    width = landscape(A4)[0] - 56
    story = [Paragraph(title, title_style)]
    fonts, styles = (normal, bold), (cell_style, head_style)

    for sec in sections:
        story.append(Paragraph("•   " + sec["title"], h2))
        if sec["body"]:
            story.append(pdf_table(sec["headers"], sec["body"], width, fonts, styles))
        else:
            story.append(Paragraph("За выбранный период проверок нет.", cell_style))
        story.append(Spacer(1, 12))
        if sec["breakdown"]:
            story.append(Paragraph("По месяцам:", cell_style))
            story.append(Spacer(1, 4))
            story.append(pdf_table(BREAKDOWN_HEADERS, sec["breakdown"], width / 2, fonts, styles, fit=False))
            story.append(Spacer(1, 12))
        if sec["summary"]:
            story.append(pdf_table(sec["summary"][0], sec["summary"][1:], width / 2, fonts, styles, fit=False))
            story.append(Spacer(1, 14))
    doc.build(story)


# ----------------------------------------------------------------------
# Main
# ----------------------------------------------------------------------

def parse_args() -> argparse.Namespace:
    p = argparse.ArgumentParser(description="Report on service checks (Ծառայողական ստուգումներ)")
    p.add_argument("--excel", help="path to the Excel file (overrides EXCEL_PATH)")
    p.add_argument("--mode", choices=["month", "range", "year"], help="overrides PERIOD_MODE")
    p.add_argument("--year", type=int)
    p.add_argument("--month", type=int)
    p.add_argument("--start", type=int, help="first month of the range")
    p.add_argument("--end", type=int, help="last month of the range")
    p.add_argument("--field", choices=["created", "completed"], help="overrides DATE_FIELD")
    return p.parse_args()


def main() -> None:
    args = parse_args()
    excel_path = Path(args.excel) if args.excel else Path(cfg.EXCEL_PATH)
    mode = args.mode or cfg.PERIOD_MODE
    year = args.year or cfg.YEAR
    month = args.month or cfg.MONTH
    start_month = args.start or cfg.START_MONTH
    end_month = args.end or cfg.END_MONTH
    field = args.field or cfg.DATE_FIELD
    if field not in ("created", "completed"):
        raise ValueError(f'DATE_FIELD must be "created" or "completed", got "{field}"')

    start, end, label, suffix = build_period(mode, year, month, start_month, end_month)
    title = f"{cfg.REPORT_TITLE_PREFIX} за {label}"
    print("Excel file:", excel_path)
    print("Period:", start, "-", end, f"(by {field} date)")

    warnings: List[str] = []
    departments = load_departments(excel_path, warnings)

    sections = []
    for dept in departments:
        rows = filter_rows(dept["rows"], start, end, field, warnings, dept["title"])
        has_outcome = dept["has_outcome"]
        sections.append({
            "title": dept["title"],
            "headers": table_headers(has_outcome),
            "body": table_rows(rows, has_outcome),
            "breakdown": (monthly_breakdown(rows, start, end, field)
                          if cfg.INCLUDE_MONTHLY_BREAKDOWN and mode != "month" else None),
            "summary": summary_rows(rows) if cfg.INCLUDE_SUMMARY_TABLES else None,
        })
        print(f"  {dept['title']}: {len(rows)} check(s)")

    cfg.OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    docx_path = cfg.OUTPUT_DIR / f"service_checks_{suffix}.docx"
    pdf_path = cfg.OUTPUT_DIR / f"service_checks_{suffix}.pdf"
    create_word(docx_path, title, sections)
    create_pdf(pdf_path, title, sections)

    for w in warnings:
        print("WARNING:", w)
    print("\nWord created:", docx_path)
    print("PDF created: ", pdf_path)


if __name__ == "__main__":
    try:
        main()
    except (FileNotFoundError, ValueError) as error:
        print("ERROR:", error)
        sys.exit(1)
