"""
Charts-style report from the "Ծառայողական ստուգումներ" Excel file.

The file has one sheet per department with the columns
    Name | Created Date | Completed Date | Assignment No. | (Outcome, optional)

The report (Word + PDF) has key takeaways, charts and one short auto-generated
note under each chart -- the same style as the analysis report.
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
import textwrap
from datetime import date, datetime
from pathlib import Path
from typing import Dict, List, Optional, Tuple

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.ticker import MaxNLocator

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Inches, Pt
from openpyxl import load_workbook
from openpyxl.utils.datetime import from_excel
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import cm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import Image as RLImage
from reportlab.platypus import KeepTogether, Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

import service_checks_config as cfg

MONTHS_RU = ["Январь", "Февраль", "Март", "Апрель", "Май", "Июнь", "Июль",
             "Август", "Сентябрь", "Октябрь", "Ноябрь", "Декабрь"]

COLOR_TOTAL = "#2f6fdd"
COLOR_DONE = "#2e9e5b"
COLOR_PENDING = "#e08a1e"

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


def month_keys(start: date, end: date) -> List[Tuple[int, int]]:
    keys = []
    year, month = start.year, start.month
    while (year, month) <= (end.year, end.month):
        keys.append((year, month))
        month += 1
        if month == 13:
            year, month = year + 1, 1
    return keys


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


def fmt_num(value: float) -> str:
    return f"{round(value, 1):g}"


def counts(rows: List[Dict[str, object]]) -> Tuple[int, int, int]:
    done = sum(1 for r in rows if r["completed"] is not None)
    return len(rows), done, len(rows) - done


def pct(part: float, whole: float) -> str:
    return f"{part / whole * 100:.0f}%" if whole else "0%"


def compute_stats(dept: Dict[str, object], rows: List[Dict[str, object]],
                  keys: List[Tuple[int, int]], field: str) -> Dict[str, object]:
    month_total, month_done, month_pending = [], [], []
    for year, month in keys:
        sub = [r for r in rows if r[field].year == year and r[field].month == month]
        total, done, pending = counts(sub)
        month_total.append(total)
        month_done.append(done)
        month_pending.append(pending)

    durations = [(r["completed"] - r["created"]).days for r in rows
                 if r["completed"] and r["created"] and r["completed"] >= r["created"]]
    total, done, pending = counts(rows)
    return {
        "title": dept["title"], "rows": rows, "has_outcome": dept["has_outcome"],
        "total": total, "done": done, "pending": pending,
        "month_total": month_total, "month_done": month_done, "month_pending": month_pending,
        "avg_days": sum(durations) / len(durations) if durations else None,
        "duration_count": len(durations),
    }


# ----------------------------------------------------------------------
# Charts
# ----------------------------------------------------------------------

def finish_axes(ax, values: List[float]) -> None:
    ax.set_ylim(bottom=0)
    ax.margins(y=0.15)
    ax.yaxis.set_major_locator(MaxNLocator(integer=True))
    if not any(values):
        ax.set_ylim(0, 1)
        ax.text(0.5, 0.5, "нет данных / 0", transform=ax.transAxes,
                ha="center", va="center", fontsize=12, color="#888888")


def draw_grouped_bar_chart(categories: List[str], series: Dict[str, List[float]], title: str,
                           path: Path, series_colors: Optional[List[str]] = None,
                           decimals: bool = False) -> Path:
    path.parent.mkdir(parents=True, exist_ok=True)
    fig, ax = plt.subplots(figsize=(8, 4.2))
    count = len(series)
    width = 0.8 / max(count, 1)
    positions = range(len(categories))

    all_values: List[float] = []
    for index, (name, values) in enumerate(series.items()):
        plot_values = [v if v is not None else 0 for v in values]
        all_values.extend(plot_values)
        offsets = [x + index * width for x in positions]
        color = series_colors[index] if series_colors and index < len(series_colors) else None
        bars = ax.bar(offsets, plot_values, width=width, label=name, color=color)
        labels = [(f"{v:.1f}" if decimals else f"{v:g}") if v else "" for v in plot_values]
        ax.bar_label(bars, labels=labels, fontsize=8, padding=2)

    ax.set_title(title, fontsize=12)
    ax.set_xticks([x + width * (count - 1) / 2 for x in positions])
    ax.set_xticklabels([textwrap.fill(c, 14) for c in categories], fontsize=9)
    if count > 1:
        ax.legend(fontsize=8, loc="upper left", bbox_to_anchor=(1.0, 1.0))
    ax.grid(axis="y", linestyle="--", alpha=0.4)
    finish_axes(ax, all_values)
    if decimals:
        ax.yaxis.set_major_locator(MaxNLocator(nbins=6))
    fig.tight_layout()
    fig.savefig(path, dpi=150, bbox_inches="tight")
    plt.close(fig)
    return path


def peak_note(labels: List[str], values: List[int], what: str) -> str:
    if not any(values):
        return f"{what}: за выбранный период нет данных."
    best = max(range(len(values)), key=lambda i: values[i])
    worst = min(range(len(values)), key=lambda i: values[i])
    if values[best] == values[worst]:
        return f"{what}: без изменений по месяцам ({values[best]})."
    return (f"{what}: максимум — {labels[best]} ({values[best]}), "
            f"минимум — {labels[worst]} ({values[worst]}).")


def build_charts(stats: List[Dict[str, object]], keys: List[Tuple[int, int]], field: str,
                 charts_dir: Path) -> List[Tuple[str, Path, str]]:
    """Returns a list of (section_title, chart_path, auto_note)."""
    charts: List[Tuple[str, Path, str]] = []
    months = [MONTHS_RU[m - 1] for _, m in keys]
    titles = [s["title"] for s in stats]
    created_mode = field == "created"

    # --- 1. Departments side by side -----------------------------------
    if created_mode:
        series = {"Всего": [s["total"] for s in stats],
                  "Завершено": [s["done"] for s in stats],
                  "В работе": [s["pending"] for s in stats]}
        series_colors = [COLOR_TOTAL, COLOR_DONE, COLOR_PENDING]
    else:
        series = {"Завершено": [s["done"] for s in stats]}
        series_colors = [COLOR_DONE]
    path = draw_grouped_bar_chart(titles, series, "Служебные проверки по подразделениям",
                                  charts_dir / "departments.png", series_colors)
    if created_mode:
        note = " ".join(f"{s['title']}: всего {s['total']}, завершено {s['done']} "
                        f"({pct(s['done'], s['total'])}), в работе {s['pending']}." for s in stats)
    else:
        note = " ".join(f"{s['title']}: завершено {s['done']}." for s in stats)
    charts.append(("Проверки по подразделениям", path, note))

    # --- 2. Each department by month (only when the period has >1 month) --
    if len(keys) > 1:
        for index, s in enumerate(stats):
            if created_mode:
                month_series = {"Всего": s["month_total"], "Завершено": s["month_done"],
                                "В работе": s["month_pending"]}
                month_colors = [COLOR_TOTAL, COLOR_DONE, COLOR_PENDING]
            else:
                month_series = {"Завершено": s["month_done"]}
                month_colors = [COLOR_DONE]
            path = draw_grouped_bar_chart(months, month_series, s["title"],
                                          charts_dir / f"department_{index + 1}_months.png", month_colors)
            what = "Всего проверок" if created_mode else "Завершено проверок"
            note = peak_note(months, s["month_total"] if created_mode else s["month_done"], what)
            charts.append((f"{s['title']} — по месяцам", path, note))

        # --- 3. All departments by month ---------------------------------
        key = "month_total" if created_mode else "month_done"
        by_dept = {s["title"]: s[key] for s in stats}
        path = draw_grouped_bar_chart(months, by_dept, "Сравнение подразделений по месяцам",
                                      charts_dir / "departments_by_month.png")
        combined = [sum(s[key][i] for s in stats) for i in range(len(keys))]
        charts.append(("Сравнение подразделений по месяцам", path,
                       peak_note(months, combined, "Все подразделения")))

    # --- 4. Average time to complete ------------------------------------
    averages = [s["avg_days"] for s in stats]
    path = draw_grouped_bar_chart(titles, {"Среднее время выполнения, дней": averages},
                                  "Среднее время выполнения проверки (дней)",
                                  charts_dir / "avg_duration.png", ["#7a5cc7"], decimals=True)
    parts = [f"{s['title']}: {fmt_num(s['avg_days'])} дн. ({s['duration_count']} завершённых)"
             for s in stats if s["avg_days"] is not None]
    note = "; ".join(parts) + "." if parts else "Нет завершённых проверок с обеими датами."
    charts.append(("Среднее время выполнения", path, note))

    return charts


def build_summary_bullets(stats: List[Dict[str, object]], keys: List[Tuple[int, int]],
                          field: str, label: str) -> List[str]:
    months = [MONTHS_RU[m - 1] for _, m in keys]
    basis = "создания" if field == "created" else "завершения"
    total = sum(s["total"] for s in stats)
    done = sum(s["done"] for s in stats)
    pending = total - done

    bullets = [f"Период анализа: {label} (по дате {basis}), {len(keys)} мес."]
    if total == 0:
        bullets.append("За выбранный период проверок не найдено.")
        return bullets

    if field == "created":
        bullets.append(f"Всего проверок: {total}, завершено: {done} ({pct(done, total)}), в работе: {pending}.")
    else:
        bullets.append(f"Завершено проверок: {total}.")

    for s in stats:
        if field == "created":
            bullets.append(f"{s['title']}: {s['total']} (завершено {s['done']}, в работе {s['pending']}).")
        else:
            bullets.append(f"{s['title']}: {s['total']}.")

    busiest = max(stats, key=lambda s: s["total"])
    if len(stats) > 1 and busiest["total"]:
        bullets.append(f"Больше всего проверок — {busiest['title']} ({busiest['total']}).")

    if len(keys) > 1:
        combined = [sum(s["month_total"][i] for s in stats) for i in range(len(keys))]
        peak = max(range(len(combined)), key=lambda i: combined[i])
        bullets.append(f"Пик нагрузки по месяцам — {months[peak]} ({combined[peak]}).")

    durations = [(s["avg_days"], s["duration_count"]) for s in stats if s["avg_days"] is not None]
    if durations:
        count = sum(c for _, c in durations)
        mean_days = sum(a * c for a, c in durations) / count
        bullets.append(f"Среднее время выполнения: {fmt_num(mean_days)} дн. (по {count} завершённым).")
    return bullets


# ----------------------------------------------------------------------
# Optional appendix: list of checks
# ----------------------------------------------------------------------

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


# ----------------------------------------------------------------------
# Word
# ----------------------------------------------------------------------

def create_word(path: Path, title: str, label: str, bullets: List[str],
                charts: List[Tuple[str, Path, str]], stats: List[Dict[str, object]]) -> None:
    document = Document()

    heading = document.add_heading(title, level=1)
    heading.alignment = WD_ALIGN_PARAGRAPH.CENTER
    subtitle = document.add_paragraph(f"Период: {label}")
    subtitle.alignment = WD_ALIGN_PARAGRAPH.CENTER
    subtitle.runs[0].italic = True

    document.add_heading("Ключевые выводы", level=2)
    for bullet in bullets:
        document.add_paragraph(bullet, style="List Bullet")
    document.add_paragraph()

    for section_title, chart_path, note in charts:
        document.add_heading(section_title, level=2)
        document.add_picture(str(chart_path), width=Inches(6.2))
        if note:
            paragraph = document.add_paragraph(note)
            paragraph.runs[0].font.size = Pt(9)
            paragraph.runs[0].italic = True
        document.add_paragraph()

    if getattr(cfg, "INCLUDE_TABLES", False):
        document.add_page_break()
        document.add_heading("Приложение. Список проверок", level=1)
        for s in stats:
            document.add_heading(s["title"], level=2)
            if not s["rows"]:
                document.add_paragraph("За выбранный период проверок нет.")
                continue
            headers = table_headers(s["has_outcome"])
            table = document.add_table(rows=1, cols=len(headers))
            table.style = "Table Grid"
            for index, header in enumerate(headers):
                table.rows[0].cells[index].paragraphs[0].add_run(header).bold = True
            for line in table_rows(s["rows"], s["has_outcome"]):
                cells = table.add_row().cells
                for index, value in enumerate(line):
                    cells[index].text = value
            document.add_paragraph()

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


def appendix_table(headers: List[str], body: List[List[str]], width: float, cell_style, head_style) -> Table:
    data = [[Paragraph(h, head_style) for h in headers]]
    for line in body:
        data.append([Paragraph(value, cell_style) for value in line])
    weights = []
    for index, header in enumerate(headers):
        longest = max([len(header)] + [len(line[index]) for line in body])
        weights.append(max(5, min(40, longest)))
    scale = width / sum(weights)
    table = Table(data, colWidths=[w * scale for w in weights], repeatRows=1, hAlign="LEFT")
    table.setStyle(TableStyle([
        ("GRID", (0, 0), (-1, -1), 0.5, colors.black),
        ("BACKGROUND", (0, 0), (-1, 0), colors.whitesmoke),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("LEFTPADDING", (0, 0), (-1, -1), 3), ("RIGHTPADDING", (0, 0), (-1, -1), 3),
        ("TOPPADDING", (0, 0), (-1, -1), 3), ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
    ]))
    return table


def create_pdf(path: Path, title: str, label: str, bullets: List[str],
               charts: List[Tuple[str, Path, str]], stats: List[Dict[str, object]]) -> None:
    normal, bold = register_fonts()
    base = getSampleStyleSheet()
    title_style = ParagraphStyle("TitleRu", parent=base["Title"], fontName=bold, fontSize=16)
    subtitle_style = ParagraphStyle("SubtitleRu", parent=base["Normal"], fontName=normal, fontSize=10, alignment=1)
    heading_style = ParagraphStyle("HeadingRu", parent=base["Heading2"], fontName=bold, fontSize=12)
    note_style = ParagraphStyle("NoteRu", parent=base["Normal"], fontName=normal, fontSize=8,
                                textColor=colors.HexColor("#555555"))
    bullet_style = ParagraphStyle("BulletRu", parent=base["Normal"], fontName=normal, fontSize=9.5,
                                  leftIndent=12, spaceAfter=4)
    cell_style = ParagraphStyle("CellRu", parent=base["BodyText"], fontName=normal, fontSize=8,
                                leading=10, wordWrap="CJK")
    head_style = ParagraphStyle("CellHeadRu", parent=cell_style, fontName=bold)

    path.parent.mkdir(parents=True, exist_ok=True)
    doc = SimpleDocTemplate(str(path), pagesize=A4, topMargin=1.5 * cm, bottomMargin=1.5 * cm)
    max_width = A4[0] - 3 * cm

    story = [
        Paragraph(title, title_style),
        Paragraph(f"Период: {label}", subtitle_style),
        Spacer(1, 0.5 * cm),
        Paragraph("Ключевые выводы", heading_style),
    ]
    for bullet in bullets:
        story.append(Paragraph(f"• {bullet}", bullet_style))
    story.append(Spacer(1, 0.4 * cm))

    for section_title, chart_path, note in charts:
        image = RLImage(str(chart_path))
        aspect = image.imageHeight / image.imageWidth
        image.drawWidth = max_width
        image.drawHeight = max_width * aspect
        block = [Paragraph(section_title, heading_style), image]
        if note:
            block.append(Paragraph(note, note_style))
        block.append(Spacer(1, 0.4 * cm))
        story.append(KeepTogether(block))

    if getattr(cfg, "INCLUDE_TABLES", False):
        story.append(Spacer(1, 0.6 * cm))
        story.append(Paragraph("Приложение. Список проверок", title_style))
        for s in stats:
            story.append(Paragraph(s["title"], heading_style))
            if s["rows"]:
                story.append(appendix_table(table_headers(s["has_outcome"]),
                                            table_rows(s["rows"], s["has_outcome"]),
                                            max_width, cell_style, head_style))
            else:
                story.append(Paragraph("За выбранный период проверок нет.", cell_style))
            story.append(Spacer(1, 0.4 * cm))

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
    keys = month_keys(start, end)
    title = f"{cfg.REPORT_TITLE_PREFIX} за {label}"
    print("Excel file:", excel_path)
    print("Period:", start, "-", end, f"(by {field} date)")

    warnings: List[str] = []
    departments = load_departments(excel_path, warnings)

    stats = []
    for dept in departments:
        rows = filter_rows(dept["rows"], start, end, field, warnings, dept["title"])
        stats.append(compute_stats(dept, rows, keys, field))
        print(f"  {dept['title']}: {len(rows)} check(s)")

    charts_dir = cfg.OUTPUT_DIR / f"charts_{suffix}"
    charts = build_charts(stats, keys, field, charts_dir)
    bullets = build_summary_bullets(stats, keys, field, label)

    docx_path = cfg.OUTPUT_DIR / f"service_checks_{suffix}.docx"
    pdf_path = cfg.OUTPUT_DIR / f"service_checks_{suffix}.pdf"
    create_word(docx_path, title, label, bullets, charts, stats)
    create_pdf(pdf_path, title, label, bullets, charts, stats)

    for w in warnings:
        print("WARNING:", w)
    print("\nWord created:", docx_path)
    print("PDF created: ", pdf_path)
    print("Charts saved in:", charts_dir)


if __name__ == "__main__":
    try:
        main()
    except (FileNotFoundError, ValueError) as error:
        print("ERROR:", error)
        sys.exit(1)
