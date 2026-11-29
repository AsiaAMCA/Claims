"""Rebuild the Excel claim form templates embedded in index.html.

The form sheet is laid out to match the PDF the app prints: same columns,
same header, total box, signature block, exchange rates and summary by
expense code. The Mileage sheet (RM form) and the logo are kept as they are.

Run from the repo root:  python3 tools/build_templates.py
It rewrites the `const TPL = {...}` line in index.html in place.

Cell positions used by buildExcel() in index.html (keep in sync):
  C1 company   C3 name   C4 travel period
  row 6 header, rows 7..46 claim lines (last line always on row 46)
  G47/H47 total   rows 50..60 summary by code   H61 summary total
  A58.. exchange rates (A label, C rate)
"""
import base64, io, re, sys
from openpyxl import load_workbook, Workbook
from openpyxl.drawing.image import Image
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.styles.differential import DifferentialStyle
from openpyxl.worksheet.datavalidation import DataValidation

HTML = "index.html"
EXPENSE_TYPES = [
    ("Air Fare - Local", "AL"), ("Air Fare - Oversea", "AO"), ("Hotel - Local", "HL"), ("Hotel - Oversea", "HO"),
    ("Transport - Local", "TL"), ("Transport - Oversea", "TO"), ("Staff Refreshment", "SR"),
    ("Entertainment - Customer", "EC"), ("Telephone", "T"), ("Medical fee", "M"), ("General expenses", "GE")]
COMPANY = {"MYR": "Asia AMCA Sdn Bhd", "SGD": "ASIA AIR MOVEMENT AND CONTROL ASSOCIATION, PTE. LTD."}
SHEET = {"MYR": "Claim Form", "SGD": "Claim Form (SGD)"}
FIRST, LAST = 7, 46  # claim line rows (40 lines)

# Colours from the PDF
RED, INK, GREY, LINE, SHADE = "BF0D1A", "1A1A1F", "737379", "999999", "EBEBED"
# Column widths from the PDF (points) -> Excel character widths
PDF_COLS = [22, 46, 110, 82, 96, 28, 68, 71]
HEADERS = ["No", "Date", "Description", "Purpose", "Expenses Description", "Code", "Original", None]


def font(size=8, bold=False, color=INK):
    return Font(name="Arial", size=size, bold=bold, color=color)


thin = Side(style="thin", color=LINE)
GRID = Border(left=thin, right=thin, top=thin, bottom=thin)
TOP = Alignment(vertical="top")
TOPWRAP = Alignment(vertical="top", wrap_text=True)


def build_form(ws, cur, logo_bytes):
    short = "RM" if cur == "MYR" else "SGD"
    for i, pt in enumerate(PDF_COLS):
        ws.column_dimensions["ABCDEFGH"[i]].width = round((pt * 96 / 72 - 5) / 7 * 1.12, 2)

    # Header block
    ws.row_dimensions[1].height = 46
    ws.row_dimensions[2].height = 8
    ws.row_dimensions[5].height = 10
    if logo_bytes:
        img = Image(io.BytesIO(logo_bytes))
        w0, h0 = img.width, img.height
        img.width = 96; img.height = round(96 * h0 / w0)  # fits inside columns A:B
        ws.add_image(img, "A1")
    ws["C1"] = COMPANY[cur]; ws["C1"].font = font(11, True)
    ws["C1"].alignment = Alignment(vertical="center", indent=1)
    ws["A3"] = "Name:"; ws["A3"].font = font(9, True)
    ws["C3"].font = font(9)
    ws["H3"] = "EXPENSE CLAIM"; ws["H3"].font = font(9, True, RED); ws["H3"].alignment = Alignment(horizontal="right")
    ws["A4"] = "Travel Period:"; ws["A4"].font = font(9, True)
    ws["C4"].font = font(9); ws["C4"].number_format = "mmm-yy"; ws["C4"].alignment = Alignment(horizontal="left")

    # Table header
    ws.row_dimensions[6].height = 22
    for i, h in enumerate(HEADERS):
        c = ws.cell(6, i + 1, h or f"Amount ({short})")
        c.font = font(8, True, "FFFFFF"); c.fill = PatternFill("solid", fgColor=RED)
        c.alignment = Alignment(vertical="top", wrap_text=True)

    # Claim lines
    for r in range(FIRST, LAST + 1):
        for col in range(1, 9):
            c = ws.cell(r, col); c.border = GRID; c.font = font(8)
            c.alignment = TOPWRAP if col in (3, 4, 5) else TOP
        ws.cell(r, 1).alignment = Alignment(vertical="top", horizontal="center")
        ws.cell(r, 2).number_format = "dd/mm/yy"; ws.cell(r, 2).alignment = Alignment(vertical="top", horizontal="left")
        f = ws.cell(r, 6); f.value = f'=IFERROR(VLOOKUP(E{r},$E$50:$F$60,2,0),"")'
        f.alignment = Alignment(vertical="top", horizontal="center")
        ws.cell(r, 7).font = font(8, color=GREY); ws.cell(r, 7).number_format = "#,##0.00"
        ws.cell(r, 8).number_format = "#,##0.00"
    dv = DataValidation(type="list", formula1="$E$50:$E$60", allow_blank=True)
    ws.add_data_validation(dv); dv.add(f"E{FIRST}:E{LAST}")

    # Total box
    ws.row_dimensions[47].height = 18
    shade = PatternFill("solid", fgColor=SHADE)
    ws["G47"] = f"Total ({short}):"; ws["H47"] = f"=SUM(H{FIRST}:H{LAST})"
    for ref in ("G47", "H47"):
        ws[ref].font = font(9, True); ws[ref].fill = shade
        ws[ref].alignment = Alignment(horizontal="right", vertical="center")
    ws["H47"].number_format = "#,##0.00"
    ws.row_dimensions[48].height = 16

    # Summary by expense code (right) and signatures / rates (left)
    ws["E49"] = "Summary by expense code"; ws["E49"].font = font(8.5, True)
    for k, (t, code) in enumerate(EXPENSE_TYPES):
        r = 50 + k
        ws.row_dimensions[r].height = 13
        ws.cell(r, 5, t).font = font(8, color=GREY)
        ws.cell(r, 6, code).font = font(8, color=GREY)
        h = ws.cell(r, 8, f'=SUMIF($F${FIRST}:$F${LAST},"{code}",$H${FIRST}:$H${LAST})')
        h.font = font(8, color=GREY); h.number_format = "#,##0.00"
    ws.conditional_formatting.add("E50:E60", FormulaRule(formula=["$H50<>0"], font=Font(color=INK)))
    ws.conditional_formatting.add("H50:H60", FormulaRule(formula=["$H50<>0"], font=Font(color=INK, bold=True)))
    ws.row_dimensions[61].height = 18
    med = Side(style="medium", color=INK)
    for col in "EFGH":
        ws[f"{col}61"].border = Border(top=med)
    ws["H61"] = "=SUM(H50:H60)"; ws["H61"].font = font(9, True); ws["H61"].number_format = "#,##0.00"
    ws["H61"].alignment = Alignment(vertical="center")

    ws["A50"] = "Signature: ________________________"
    ws["A52"] = "Approved: ________________________"
    ws["A54"] = "Date: ____________________________"
    for ref in ("A50", "A52", "A54"):
        ws[ref].font = font(9)
    ws["A57"] = "Exchange rates used"; ws["A57"].font = font(8.5, True)
    for r in range(58, 70):
        ws.cell(r, 1).font = font(8); ws.cell(r, 3).font = font(8)
        ws.cell(r, 3).alignment = Alignment(horizontal="left")
        ws.cell(r, 3).number_format = f'General" {short}"'
    ws["A58"] = f"None - all amounts in {short}"; ws["A58"].font = font(8, color=GREY)

    # Page setup: A4 portrait, one page wide, header row repeats, 0.5in margins like the PDF
    ws.sheet_view.showGridLines = False
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.orientation = "portrait"
    ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins.left = ws.page_margins.right = ws.page_margins.top = ws.page_margins.bottom = 0.5
    ws.page_margins.header = ws.page_margins.footer = 0.3
    ws.print_title_rows = "6:6"
    ws.print_area = "A1:H69"


def rebuild(cur, data):
    src = load_workbook(io.BytesIO(data))
    import zipfile
    z = zipfile.ZipFile(io.BytesIO(data))
    logos = [n for n in z.namelist() if re.match(r"xl/media/.*\.jpe?g$", n)]
    logo = z.read(sorted(logos)[0]) if logos else None
    if cur == "MYR":
        wb = src
        old = wb[SHEET[cur]]; wb.remove(old)
        ws = wb.create_sheet(SHEET[cur], 0)
        wb.active = 0
    else:
        wb = Workbook(); ws = wb.active; ws.title = SHEET[cur]
    build_form(ws, cur, logo)
    out = io.BytesIO(); wb.save(out); return out.getvalue()


def main():
    html = open(HTML, encoding="utf-8").read()
    m = re.search(r'^const TPL = \{ MYR: "([A-Za-z0-9+/=]+)", SGD: "([A-Za-z0-9+/=]+)" \};$', html, re.M)
    if not m:
        sys.exit("TPL line not found")
    new = {cur: base64.b64encode(rebuild(cur, base64.b64decode(m.group(i + 1)))).decode()
           for i, cur in enumerate(("MYR", "SGD"))}
    line = f'const TPL = {{ MYR: "{new["MYR"]}", SGD: "{new["SGD"]}" }};'
    html = html[:m.start()] + line + html[m.end():]
    open(HTML, "w", encoding="utf-8").write(html)
    print("templates rebuilt")


if __name__ == "__main__":
    main()
