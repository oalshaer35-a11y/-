"""Shared building blocks for every template: styles, sheets, tables, KPI cards, charts.

Every template module calls these helpers so that all products share one look and
one set of conventions:

* navy header  -> input column (the buyer types here)
* teal header + grey cells -> automatic column (formula, do not type)
"""
from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, PieChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.formatting.rule import CellIsRule, DataBarRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Protection, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

FONT = "Arial"
NAVY = "1F3864"
TEAL = "0E7C7B"
GOLD = "C9A227"
LIGHT = "EEF3FA"
CALC = "F2F2F2"
WHITE = "FFFFFF"
GRID = "C8D1E0"
RED_BG, RED_FG = "F8D7DA", "9C0006"
AMB_BG, AMB_FG = "FFF3CD", "7F6000"
GRN_BG, GRN_FG = "D4EDDA", "155724"

FMT_MONEY = '#,##0.00;-#,##0.00;"-"'
FMT_MONEY0 = '#,##0;-#,##0;"-"'
FMT_QTY = '#,##0;-#,##0;"-"'
FMT_PCT = '0.0%;-0.0%;"-"'
FMT_DATE = "yyyy-mm-dd"
FMT_INT_HIDE0 = '0;-0;""'

_thin = Side(style="thin", color=GRID)
BORDER = Border(left=_thin, right=_thin, top=_thin, bottom=_thin)


def F(size=10, bold=False, color="000000", italic=False):
    return Font(name=FONT, size=size, bold=bold, color=color, italic=italic)


def fill(color):
    return PatternFill("solid", start_color=color, end_color=color)


class Ctx:
    """Language context. ``ctx.L(ar, en)`` picks the right string."""

    def __init__(self, lang):
        self.lang = lang
        self.rtl = lang == "ar"
        self.settings = {}  # key -> absolute reference, e.g. 'Settings'!$C$5

    def L(self, ar, en):
        return ar if self.lang == "ar" else en


def q(sheet):
    """Quoted sheet prefix for formulas."""
    return "'" + sheet.replace("'", "''") + "'!"


def rng(sheet, col, start, n):
    return f"{q(sheet)}${col}${start}:${col}${start + n - 1}"


def cell_ref(sheet, col, row):
    return f"{q(sheet)}${col}${row}"


def new_workbook():
    wb = Workbook()
    wb.remove(wb.active)
    return wb


def new_sheet(wb, ctx, name, tab_color=NAVY):
    ws = wb.create_sheet(name)
    ws.sheet_view.rightToLeft = ctx.rtl
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.tabColor = tab_color
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    return ws


def title_block(ws, ctx, title, ncols, subtitle=None):
    """Row 1 = title band, row 2 = company name (from Settings) + hint."""
    last = get_column_letter(max(ncols, 4))
    ws.merge_cells(f"A1:{last}1")
    c = ws["A1"]
    c.value = title
    c.font = F(16, True, WHITE)
    c.fill = fill(NAVY)
    c.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 32
    ws.merge_cells(f"A2:{last}2")
    c = ws["A2"]
    if subtitle is None and "company" in ctx.settings:
        c.value = f"={ctx.settings['company']}"
    else:
        c.value = subtitle
    c.font = F(11, True, NAVY)
    c.alignment = Alignment(horizontal="center", vertical="center")
    c.fill = fill(LIGHT)
    ws.row_dimensions[2].height = 20


def header_cell(c, text, calc=False):
    c.value = text
    c.font = F(10, True, WHITE)
    c.fill = fill(TEAL if calc else NAVY)
    c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    c.border = BORDER


def build_table(ws, ctx, title, cols, samples, nrows, start=5, hint=True, protect=False):
    """Write a data table.

    cols: list of dicts with keys
        k   - key used to look up the column letter
        h   - (ar, en) header text
        w   - column width
        fmt - number format
        f   - optional ``lambda r, C: "=..."`` formula (makes the column automatic)
        dv  - optional list-validation source, e.g. "'Lists'!$A$2:$A$30"
    samples: list of dicts key -> value for input columns.
    Returns dict key -> column letter.
    """
    C = {c["k"]: get_column_letter(j) for j, c in enumerate(cols, 1)}
    title_block(ws, ctx, title, len(cols))
    hr = start - 1
    if hint:
        ws.merge_cells(start_row=3, start_column=1, end_row=3, end_column=max(len(cols), 4))
        h = ws.cell(3, 1, ctx.L(
            "الأعمدة ذات العنوان الكحلي = إدخال يدوي  |  الأعمدة الرمادية ذات العنوان الأخضر = تُحسب تلقائياً (لا تكتب فيها)",
            "Navy headers = your input  |  Grey columns with teal headers = automatic formulas (do not type)"))
        h.font = F(9, False, "595959", italic=True)
        h.alignment = Alignment(horizontal="center")
    ws.row_dimensions[hr].height = 34
    for j, c in enumerate(cols, 1):
        header_cell(ws.cell(hr, j), ctx.L(*c["h"]), calc=bool(c.get("f")))
        ws.column_dimensions[get_column_letter(j)].width = c.get("w", 14)
    calc_fill = fill(CALC)
    data_font = F(10)
    for i in range(nrows):
        r = start + i
        s = samples[i] if i < len(samples) else {}
        for j, c in enumerate(cols, 1):
            cell = ws.cell(r, j)
            if c.get("f"):
                cell.value = c["f"](r, C)
                cell.fill = calc_fill
            else:
                v = s.get(c["k"])
                if v is not None:
                    cell.value = v
                cell.protection = Protection(locked=False)
            cell.font = data_font
            cell.border = BORDER
            if c.get("fmt"):
                cell.number_format = c["fmt"]
            if c.get("align"):
                cell.alignment = Alignment(horizontal=c["align"])
    for c in cols:
        if c.get("dv"):
            dv = DataValidation(type="list", formula1=c["dv"], allow_blank=True,
                                showErrorMessage=True,
                                errorTitle=ctx.L("قيمة غير صحيحة", "Invalid value"),
                                error=ctx.L("اختر من القائمة المنسدلة", "Pick a value from the drop-down list"))
            ws.add_data_validation(dv)
            dv.add(f"{C[c['k']]}{start}:{C[c['k']]}{start + nrows - 1}")
    ws.freeze_panes = ws.cell(start, 1)
    ws.auto_filter.ref = f"A{hr}:{get_column_letter(len(cols))}{start + nrows - 1}"
    if protect:
        lock(ws)
    return C


def lock(ws):
    """Protect a fully-calculated sheet (no password) so formulas are not overwritten."""
    ws.protection.sheet = True
    ws.protection.autoFilter = False
    ws.protection.sort = False
    ws.protection.formatColumns = False
    ws.protection.formatRows = False


def lists_sheet(wb, ctx, name, columns, cap=30):
    """columns: list of ((ar,en) header, [values]). Returns list of absolute ranges."""
    ws = new_sheet(wb, ctx, name, tab_color="7F7F7F")
    refs = []
    for j, (hdr, values) in enumerate(columns, 1):
        col = get_column_letter(j)
        header_cell(ws.cell(1, j), ctx.L(*hdr))
        ws.column_dimensions[col].width = 24
        for i in range(cap):
            c = ws.cell(2 + i, j)
            if i < len(values):
                c.value = values[i]
            c.font = F(10)
            c.border = BORDER
        refs.append(rng(name, col, 2, cap))
    ws.freeze_panes = "A2"
    return ws, refs


def settings_sheet(wb, ctx, name, rows):
    """rows: list of (key, (ar,en) label, value, fmt, (ar,en) note, dv or None).

    Fills ctx.settings[key] with the absolute reference of each value cell.
    """
    ws = new_sheet(wb, ctx, name, tab_color=GOLD)
    ctx.settings["company"] = cell_ref(name, "C", 5)
    title_block(ws, ctx, ctx.L("الإعدادات", "Settings"), 4,
                subtitle=ctx.L("غيّر الخلايا الصفراء فقط", "Only change the yellow cells"))
    for j, t in enumerate([ctx.L("الإعداد", "Setting"), ctx.L("", ""), ctx.L("القيمة", "Value"),
                           ctx.L("ملاحظة", "Note")], 1):
        header_cell(ws.cell(4, j), t)
    ws.merge_cells("A4:B4")
    ws.column_dimensions["A"].width = 26
    ws.column_dimensions["B"].width = 4
    ws.column_dimensions["C"].width = 26
    ws.column_dimensions["D"].width = 60
    for i, (k, label, value, fmt, note, dv) in enumerate(rows):
        r = 5 + i
        ws.merge_cells(f"A{r}:B{r}")
        a = ws.cell(r, 1, ctx.L(*label))
        a.font = F(10, True, NAVY)
        a.border = BORDER
        ws.cell(r, 2).border = BORDER
        v = ws.cell(r, 3, value)
        v.fill = fill("FFF2CC")
        v.font = F(11, True, "0000FF")
        v.border = BORDER
        v.alignment = Alignment(horizontal="center")
        v.protection = Protection(locked=False)
        if fmt:
            v.number_format = fmt
        n = ws.cell(r, 4, ctx.L(*note) if note else None)
        n.font = F(9, False, "595959", italic=True)
        n.border = BORDER
        n.alignment = Alignment(wrap_text=True, vertical="center")
        ctx.settings[k] = cell_ref(name, "C", r)
        if dv:
            d = DataValidation(type="list", formula1=dv, allow_blank=False)
            ws.add_data_validation(d)
            d.add(f"C{r}")
    return ws


def instructions_sheet(wb, ctx, name, product_title, intro, steps, sheets_desc):
    ws = new_sheet(wb, ctx, name, tab_color=GOLD)
    ws.column_dimensions["A"].width = 4
    ws.column_dimensions["B"].width = 28
    ws.column_dimensions["C"].width = 90
    ws.merge_cells("A1:C1")
    c = ws["A1"]
    c.value = product_title
    c.font = F(18, True, WHITE)
    c.fill = fill(NAVY)
    c.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 40
    ws.merge_cells("A2:C2")
    c = ws["A2"]
    c.value = intro
    c.font = F(11, False, NAVY, italic=True)
    c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[2].height = 36

    r = 4
    ws.cell(r, 2, ctx.L("طريقة الاستخدام", "How to use")).font = F(13, True, TEAL)
    r += 1
    for i, s in enumerate(steps, 1):
        ws.cell(r, 1, i).font = F(10, True, WHITE)
        ws.cell(r, 1).fill = fill(TEAL)
        ws.cell(r, 1).alignment = Alignment(horizontal="center", vertical="center")
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=3)
        cc = ws.cell(r, 2, s)
        cc.font = F(10)
        cc.alignment = Alignment(wrap_text=True, vertical="center")
        ws.row_dimensions[r].height = 30
        r += 1

    r += 1
    ws.cell(r, 2, ctx.L("أوراق الملف", "Sheets in this file")).font = F(13, True, TEAL)
    r += 1
    for sheet, desc in sheets_desc:
        a = ws.cell(r, 2, sheet)
        a.font = F(10, True, NAVY)
        a.border = BORDER
        a.alignment = Alignment(vertical="center")
        b = ws.cell(r, 3, desc)
        b.font = F(10)
        b.border = BORDER
        b.alignment = Alignment(wrap_text=True, vertical="center")
        ws.row_dimensions[r].height = 28
        r += 1

    r += 1
    ws.cell(r, 2, ctx.L("دليل الألوان", "Colour legend")).font = F(13, True, TEAL)
    r += 1
    legend = [
        (NAVY, WHITE, ctx.L("عنوان كحلي", "Navy header"),
         ctx.L("عمود إدخال: اكتب بياناتك هنا أو اختر من القائمة المنسدلة.",
               "Input column: type your data or pick from the drop-down.")),
        (TEAL, WHITE, ctx.L("عنوان أخضر + خلايا رمادية", "Teal header + grey cells"),
         ctx.L("عمود محسوب تلقائياً بالمعادلات. لا تكتب فيه ولا تحذفه.",
               "Automatic column calculated by formulas. Do not type over or delete it.")),
        ("FFF2CC", "0000FF", ctx.L("خلية صفراء", "Yellow cell"),
         ctx.L("إعداد يمكنك تغييره (ورقة الإعدادات).", "A setting you may change (Settings sheet).")),
    ]
    for bg, fg, label, desc in legend:
        a = ws.cell(r, 2, label)
        a.fill = fill(bg)
        a.font = F(10, True, fg)
        a.border = BORDER
        b = ws.cell(r, 3, desc)
        b.font = F(10)
        b.border = BORDER
        r += 1

    r += 1
    ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=3)
    c = ws.cell(r, 2, ctx.L(
        "البيانات الموجودة بيانات تجريبية للتوضيح. لحذفها: حدّد خلايا الأعمدة الكحلية فقط (من الصف الخامس) واضغط Delete — لا تحذف صفوفاً كاملة ولا الأعمدة الرمادية.",
        "The data provided is sample data. To clear it: select only the navy-header (input) cells from row 5 down and press Delete — never delete whole rows or the grey columns."))
    c.font = F(10, True, RED_FG)
    c.fill = fill(RED_BG)
    c.alignment = Alignment(wrap_text=True, vertical="center")
    ws.row_dimensions[r].height = 36
    r += 2
    ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=3)
    c = ws.cell(r, 2, ctx.L(
        "يعمل الملف على Microsoft Excel 2010 أو أحدث، و Google Sheets، و LibreOffice، و Excel للجوال — بدون ماكرو.",
        "Works in Microsoft Excel 2010+, Google Sheets, LibreOffice and Excel mobile — no macros."))
    c.font = F(9, False, "595959", italic=True)
    return ws


def kpi(ws, row, col, label, formula, fmt, color=NAVY, span=2):
    """A two-row KPI card starting at (row, col) spanning ``span`` columns."""
    end = col + span - 1
    ws.merge_cells(start_row=row, start_column=col, end_row=row, end_column=end)
    ws.merge_cells(start_row=row + 1, start_column=col, end_row=row + 1, end_column=end)
    a = ws.cell(row, col, label)
    a.font = F(9, True, WHITE)
    a.fill = fill(color)
    a.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    b = ws.cell(row + 1, col, formula)
    b.font = F(16, True, color)
    b.fill = fill(LIGHT)
    b.number_format = fmt
    b.alignment = Alignment(horizontal="center", vertical="center")
    for rr in (row, row + 1):
        for cc in range(col, end + 1):
            ws.cell(rr, cc).border = BORDER
    ws.row_dimensions[row].height = 28
    ws.row_dimensions[row + 1].height = 34


def section(ws, row, col, text, span):
    ws.merge_cells(start_row=row, start_column=col, end_row=row, end_column=col + span - 1)
    c = ws.cell(row, col, text)
    c.font = F(12, True, WHITE)
    c.fill = fill(TEAL)
    c.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[row].height = 22


def mini_table(ws, row, col, headers, rows_formulas, fmts):
    """headers: list of str; rows_formulas: list of lists of values/formulas; fmts per column."""
    for j, h in enumerate(headers):
        header_cell(ws.cell(row, col + j), h, calc=True)
    for i, vals in enumerate(rows_formulas, 1):
        for j, v in enumerate(vals):
            c = ws.cell(row + i, col + j, v)
            c.font = F(10)
            c.border = BORDER
            if fmts[j]:
                c.number_format = fmts[j]
            if i % 2 == 0:
                c.fill = fill(LIGHT)
    return row + 1, row + len(rows_formulas)


def _fix_chart(ch, axes=True):
    ch.roundedCorners = False
    if ch.legend is not None:
        ch.legend.overlay = False
        ch.legend.position = "b"
    if axes:
        ch.x_axis.delete = False
        ch.y_axis.delete = False
    return ch


def bar_chart(title, ws, cats, data_cols, first_row, last_row, header_row, horizontal=False,
              width=16, height=8, legend=True, stacked=False):
    """Bar chart from columns on ``ws``. cats/data_cols are column indexes."""
    ch = BarChart()
    ch.type = "bar" if horizontal else "col"
    ch.title = title
    ch.style = 10
    ch.width, ch.height = width, height
    for dc in data_cols:
        ch.add_data(Reference(ws, min_col=dc, min_row=header_row, max_row=last_row), titles_from_data=True)
    ch.set_categories(Reference(ws, min_col=cats, min_row=first_row, max_row=last_row))
    if stacked:
        ch.grouping = "stacked"
        ch.overlap = 100
    if not legend:
        ch.legend = None
    colors = [NAVY, TEAL, GOLD, "8E44AD"]
    for i, s in enumerate(ch.series):
        s.graphicalProperties.solidFill = colors[i % len(colors)]
        s.graphicalProperties.line.solidFill = colors[i % len(colors)]
    if horizontal:
        ch.x_axis.scaling.orientation = "maxMin"
    _fix_chart(ch)
    ch.title.overlay = False
    return ch


def line_chart(title, ws, cats, data_cols, first_row, last_row, header_row, width=18, height=8):
    ch = LineChart()
    ch.title = title
    ch.style = 12
    ch.width, ch.height = width, height
    for dc in data_cols:
        ch.add_data(Reference(ws, min_col=dc, min_row=header_row, max_row=last_row), titles_from_data=True)
    ch.set_categories(Reference(ws, min_col=cats, min_row=first_row, max_row=last_row))
    colors = [NAVY, GOLD, TEAL]
    for i, s in enumerate(ch.series):
        s.graphicalProperties.line.solidFill = colors[i % len(colors)]
        s.graphicalProperties.line.width = 28000
        s.smooth = False
    _fix_chart(ch)
    ch.title.overlay = False
    return ch


def pie_chart(title, ws, cats, data_col, first_row, last_row, header_row, width=12, height=8):
    ch = PieChart()
    ch.title = title
    ch.width, ch.height = width, height
    ch.add_data(Reference(ws, min_col=data_col, min_row=header_row, max_row=last_row), titles_from_data=True)
    ch.set_categories(Reference(ws, min_col=cats, min_row=first_row, max_row=last_row))
    ch.dataLabels = DataLabelList()
    ch.dataLabels.showPercent = True
    ch.dataLabels.showVal = False
    ch.dataLabels.showCatName = False
    ch.dataLabels.showSerName = False
    ch.dataLabels.showLeaderLines = False
    _fix_chart(ch, axes=False)
    ch.title.overlay = False
    return ch


def status_formatting(ws, rng_a1, ok, warn, bad):
    """Colour a status column: ok=green, warn=amber, bad=red (values are absolute refs)."""
    first = rng_a1.split(":")[0].replace("$", "")
    ws.conditional_formatting.add(rng_a1, FormulaRule(formula=[f"{first}={bad}"],
                                  fill=fill(RED_BG), font=Font(name=FONT, color=RED_FG, bold=True)))
    ws.conditional_formatting.add(rng_a1, FormulaRule(formula=[f"{first}={warn}"],
                                  fill=fill(AMB_BG), font=Font(name=FONT, color=AMB_FG, bold=True)))
    ws.conditional_formatting.add(rng_a1, FormulaRule(formula=[f"{first}={ok}"],
                                  fill=fill(GRN_BG), font=Font(name=FONT, color=GRN_FG)))


def pct_formatting(ws, rng_a1, good=1, warn=0.8):
    ws.conditional_formatting.add(rng_a1, CellIsRule(operator="greaterThanOrEqual", formula=[str(good)],
                                  fill=fill(GRN_BG), font=Font(name=FONT, color=GRN_FG, bold=True)))
    ws.conditional_formatting.add(rng_a1, CellIsRule(operator="between", formula=[str(warn), str(good - 1e-9)],
                                  fill=fill(AMB_BG), font=Font(name=FONT, color=AMB_FG, bold=True)))
    ws.conditional_formatting.add(rng_a1, FormulaRule(formula=[f"AND(ISNUMBER({rng_a1.split(':')[0]}),{rng_a1.split(':')[0]}<{warn})"],
                                  fill=fill(RED_BG), font=Font(name=FONT, color=RED_FG, bold=True)))


def databar(ws, rng_a1, color=TEAL):
    ws.conditional_formatting.add(rng_a1, DataBarRule(start_type="min", end_type="max", color=color))


def set_widths(ws, widths):
    for col, w in widths.items():
        ws.column_dimensions[col].width = w


def month_names(ctx):
    if ctx.lang == "ar":
        return ["يناير", "فبراير", "مارس", "أبريل", "مايو", "يونيو", "يوليو", "أغسطس",
                "سبتمبر", "أكتوبر", "نوفمبر", "ديسمبر"]
    return ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
