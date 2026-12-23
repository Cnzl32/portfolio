"""Reads all PDF invoices in a folder and writes one checked Excel list.

Usage:  python invoices_to_excel.py <folder with PDFs> <output.xlsx>
Needs:  pip install pdfplumber openpyxl
Anything the script is not sure about is marked "Check" and left out of the totals.
"""
import re
import sys
from datetime import date, datetime
from decimal import Decimal, InvalidOperation
from pathlib import Path

import pdfplumber
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.properties import PageSetupProperties

LABELS = {  # words that can stand in front of each value (English and German)
    "number": r"invoice number|invoice no\.?|invoice #|rechnungsnummer|rechnungs-nr\.?",
    "date": r"invoice date|issued|rechnungsdatum",
    "due": r"due date|payment due|zahlbar bis|f\u00e4llig am",
    "net": r"subtotal|net amount|nettobetrag",
    "vat": r"vat|tax|mwst\.?|ust\.?",
    "total": r"total eur|amount due|gesamtbetrag|total",
}
MONEY = re.compile(r"\d[\d.,]*[.,]\d{2}(?!\d)")
DATE_FORMATS = ("%Y-%m-%d", "%d.%m.%Y", "%B %d, %Y", "%d/%m/%Y")


def to_amount(text):
    """'1,234.50' and '1.234,50' both become 1234.50"""
    hits = MONEY.findall(text)
    if not hits:
        return None
    raw = hits[-1]
    digits = re.sub(r"[.,]", "", raw)
    try:
        return Decimal(digits[:-2] + "." + digits[-2:])
    except InvalidOperation:
        return None


def to_date(text):
    for fmt in DATE_FORMATS:
        try:
            return datetime.strptime(text.strip(), fmt).date()
        except ValueError:
            pass
    return None


def read_invoice(path):
    row = dict.fromkeys(("supplier", *LABELS))
    with pdfplumber.open(path) as pdf:
        text = "\n".join(page.extract_text() or "" for page in pdf.pages)
    lines = [line.strip() for line in text.splitlines() if line.strip()]
    if not lines:
        return row, "Check: no readable text"
    row["supplier"] = lines[0]
    for line in lines:
        for field, words in LABELS.items():
            # the label may follow other text on the same line (two-column layouts)
            match = re.search(rf"(?:^|\s)(?:{words})(?=[\s:(]|$)[:\s]*(.*)$", line, re.I)
            if not match or row[field] is not None:
                continue
            value = match.group(1).strip()
            if field == "number":
                row[field] = value or None
            elif field in ("date", "due"):
                row[field] = to_date(value)
            else:
                row[field] = to_amount(value)
    missing = [name for name in LABELS if row[name] is None]
    if missing:
        return row, "Check: missing " + ", ".join(missing)
    if row["net"] + row["vat"] != row["total"]:
        return row, "Check: total does not match"
    return row, "OK"


def style_header(sheet, row, columns):
    for column in range(1, columns + 1):
        cell = sheet.cell(row, column)
        cell.font = Font(name="Arial", bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="14213D")
        cell.alignment = Alignment(vertical="center", wrap_text=True)


def write_excel(rows, output):
    book = Workbook()
    summary, sheet = book.active, book.create_sheet("Invoices")
    summary.title = "Summary"
    heads = ["File", "Supplier", "Invoice no.", "Date", "Due", "Net EUR", "VAT EUR", "Total EUR", "Difference", "Status"]
    sheet.append(heads)
    for number, (name, row, status) in enumerate(rows, 2):
        money = [None if row[k] is None else float(row[k]) for k in ("net", "vat", "total")]
        control = f'=IF(COUNT(F{number}:H{number})=3,ROUND(H{number}-F{number}-G{number},2),"")'
        sheet.append([name, row["supplier"], row["number"], row["date"], row["due"], *money, control, status])
        color = {"OK": "E2F0D9", "Duplicate": "FFE699"}.get(status, "F8CBAD")
        sheet.cell(number, 10).fill = PatternFill("solid", fgColor=color)
        for column in range(1, 11):
            sheet.cell(number, column).font = Font(name="Arial")
        for column in (4, 5):
            sheet.cell(number, column).number_format = "yyyy-mm-dd"
        for column in range(6, 10):
            sheet.cell(number, column).number_format = "#,##0.00"
    last = len(rows) + 1
    style_header(sheet, 1, 10)
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = f"A1:J{last}"
    for column, width in enumerate((25, 28, 14, 12, 12, 12, 12, 12, 12, 30), 1):
        sheet.column_dimensions[get_column_letter(column)].width = width

    rng = lambda c: f"Invoices!${c}$2:${c}${last}"
    summary["A1"] = "Invoice summary"
    summary["A1"].font = Font(name="Arial", bold=True, size=16)
    summary["A2"] = "Only invoices with status OK are counted. Change the Status in the Invoices sheet to OK after you have checked one."
    facts = [("Files read", f"=COUNTA({rng('A')})"), ("OK", f'=COUNTIF({rng("J")},"OK")'),
             ("Duplicates", f'=COUNTIF({rng("J")},"Duplicate")'), ("To check by hand", f'=COUNTIF({rng("J")},"Check*")')]
    for index, (label, formula) in enumerate(facts, 4):
        summary.cell(index, 1, label)
        summary.cell(index, 2, formula)
    months = sorted({(r["date"].year, r["date"].month) for _, r, _ in rows if r["date"]})
    suppliers = sorted({r["supplier"] for _, r, _ in rows if r["supplier"]})
    top = 10
    summary.cell(top, 1, "Total EUR by supplier")
    for column, (year, month) in enumerate(months, 2):
        summary.cell(top, column, date(year, month, 1)).number_format = "mmm yyyy"
    end = len(months) + 2
    summary.cell(top, end, "Total")
    style_header(summary, top, end)
    for column in range(2, end + 1):
        summary.cell(top, column).alignment = Alignment(horizontal="right")
    for index, supplier in enumerate(suppliers, top + 1):
        summary.cell(index, 1, supplier)
        for column in range(2, end):
            c = get_column_letter(column)
            summary.cell(index, column, f'=SUMIFS({rng("H")},{rng("B")},$A{index},{rng("J")},"OK",{rng("D")},">="&{c}${top},{rng("D")},"<"&EDATE({c}${top},1))')
        summary.cell(index, end, f"=SUM(B{index}:{get_column_letter(end - 1)}{index})")
    foot = top + len(suppliers) + 1
    summary.cell(foot, 1, "Total")
    for column in range(2, end + 1):
        c = get_column_letter(column)
        summary.cell(foot, column, f"=SUM({c}{top + 1}:{c}{foot - 1})")
    for line in summary.iter_rows(min_row=2, max_row=foot):
        for cell in line:
            if cell.row != top:
                cell.font = Font(name="Arial", bold=cell.row == foot, italic=cell.row == 2)
            if cell.row > top and cell.column > 1:
                cell.number_format = "#,##0.00"
    summary.column_dimensions["A"].width = 32
    for column in range(2, end + 1):
        summary.column_dimensions[get_column_letter(column)].width = 14
    for page in (summary, sheet):
        page.page_setup.orientation = "landscape"
        page.page_setup.fitToWidth, page.page_setup.fitToHeight = 1, 0
        page.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    book.save(output)


def main():
    if len(sys.argv) != 3:
        sys.exit(__doc__)
    rows, seen = [], set()
    for path in sorted(Path(sys.argv[1]).glob("*.pdf"), key=lambda p: (len(p.stem), p.name)):
        try:
            row, status = read_invoice(path)
        except Exception as error:  # a damaged file must not stop the whole run
            row, status = dict.fromkeys(("supplier", *LABELS)), f"Check: cannot open ({type(error).__name__})"
        key = (row["supplier"], row["number"])
        if row["number"] and key in seen:
            status = "Duplicate"
        seen.add(key)
        rows.append((path.name, row, status))
        print(f"{status:32} {path.name}")
    if not rows:
        sys.exit("No PDF files found in this folder.")
    rows.sort(key=lambda r: (r[1]["date"] or date.max, r[0]))
    write_excel(rows, sys.argv[2])
    print(f"{len(rows)} files -> {sys.argv[2]}")


if __name__ == "__main__":
    main()
