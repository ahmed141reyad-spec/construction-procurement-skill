"""Shared Excel styling for the procurement workbooks."""
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

FONT = "Arial"
NAVY, GREY, LIGHT, YELLOW = "1F3A5F", "6B7280", "EEF2F7", "FFF9DB"
RED, AMBER, GREEN = "F8D0CE", "FCE8B8", "D5EDDB"
SAMPLE_RED = "B42318"

_thin = Side(style="thin", color="D0D5DD")
BORDER = Border(left=_thin, right=_thin, top=_thin, bottom=_thin)
MONEY, QTY, DATE, PCT = '#,##0.00;[Red]-#,##0.00;0.00', '#,##0.###', 'yyyy-mm-dd', '0.0%'


def fill(color):
    return PatternFill("solid", start_color=color, end_color=color)


def font(bold=False, color="1F2937", size=10, italic=False):
    return Font(name=FONT, bold=bold, color=color, size=size, italic=italic)


def title(ws, text, subtitle="", sample=False):
    ws.sheet_view.showGridLines = False
    ws["A1"] = text
    ws["A1"].font = font(True, NAVY, 14)
    ws.row_dimensions[1].height = 24
    if subtitle:
        ws["A2"] = subtitle
        ws["A2"].font = font(color=GREY, size=9, italic=True)
    if sample:
        ws["A3"] = "SAMPLE DATA - NOT REAL. For demonstration only."
        ws["A3"].font = font(True, SAMPLE_RED, 10)


def header(ws, row, labels, col=1, colors=None, height=30):
    for i, label in enumerate(labels):
        c = ws.cell(row, col + i, label)
        c.font = font(True, "FFFFFF")
        c.fill = fill(colors[i] if colors else NAVY)
        c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
        c.border = BORDER
    ws.row_dimensions[row].height = height


def cell(ws, row, col, value, fmt=None, bold=False, bg=None, color="1F2937", wrap=True, align=None):
    c = ws.cell(row, col, value)
    c.font = font(bold, color)
    c.border = BORDER
    text = isinstance(value, str) and not value.startswith("=") and align is None
    c.alignment = Alignment(wrap_text=wrap, vertical="top", horizontal="left" if text else align, indent=1 if text else 0)
    if fmt:
        c.number_format = fmt
    if bg:
        c.fill = fill(bg)
    return c


def widths(ws, values, col=1):
    for i, w in enumerate(values):
        ws.column_dimensions[get_column_letter(col + i)].width = w


def page(ws, landscape=True, repeat_row=None):
    ws.page_setup.orientation = "landscape" if landscape else "portrait"
    ws.page_setup.paperSize = 9  # A4
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins.left = ws.page_margins.right = 0.4
    if repeat_row:
        ws.print_title_rows = f"{repeat_row}:{repeat_row}"
