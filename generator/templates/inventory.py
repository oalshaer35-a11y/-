"""Inventory management template (items, stock movements, reorder alerts, dashboard)."""
import datetime as dt
import random

from common import (FMT_DATE, FMT_MONEY, FMT_MONEY0, FMT_QTY, Ctx, bar_chart, build_table, databar,
                    instructions_sheet, kpi, line_chart, lists_sheet, lock, mini_table, month_names,
                    new_sheet, new_workbook, pie_chart, rng, section, set_widths, settings_sheet,
                    status_formatting, cell_ref)
from i18n import common_settings, sheet

N_ITEMS = 500
N_MOV = 2000
N_CAT = 8

CATS = [("إلكترونيات", "Electronics"), ("مواد غذائية", "Food"), ("قرطاسية", "Stationery"),
        ("أدوات منزلية", "Household"), ("منظفات", "Cleaning"), ("مشروبات", "Beverages"),
        ("عناية شخصية", "Personal care"), ("قطع غيار", "Spare parts")]
UNITS = [("حبة", "Piece"), ("كرتون", "Carton"), ("كيلو", "Kg"), ("لتر", "Liter"), ("علبة", "Box")]

PRODUCTS = [
    ("سماعة بلوتوث", "Bluetooth headset", 0, 0, 85, 149), ("شاحن سريع", "Fast charger", 0, 0, 35, 69),
    ("كابل USB-C", "USB-C cable", 0, 0, 9, 25), ("ماوس لاسلكي", "Wireless mouse", 0, 0, 40, 79),
    ("أرز بسمتي 5كجم", "Basmati rice 5kg", 1, 1, 38, 55), ("زيت دوار الشمس", "Sunflower oil", 1, 3, 18, 27),
    ("سكر 2كجم", "Sugar 2kg", 1, 0, 9, 14), ("تمر سكري", "Sukkari dates", 1, 4, 30, 48),
    ("دفتر A4", "A4 notebook", 2, 0, 4, 9), ("قلم حبر أزرق", "Blue pen", 2, 4, 12, 24),
    ("ورق تصوير A4", "A4 copy paper", 2, 1, 95, 135), ("مقص مكتبي", "Office scissors", 2, 0, 6, 13),
    ("طقم أكواب", "Cup set", 3, 4, 28, 59), ("مقلاة 28سم", "Frying pan 28cm", 3, 0, 55, 99),
    ("سلة غسيل", "Laundry basket", 3, 0, 17, 35), ("منظف أرضيات", "Floor cleaner", 4, 3, 8, 15),
    ("مناديل ورقية", "Tissue pack", 4, 1, 22, 34), ("معطر جو", "Air freshener", 4, 0, 7, 16),
    ("مياه معدنية", "Mineral water", 5, 1, 11, 18), ("عصير برتقال", "Orange juice", 5, 3, 5, 9),
    ("قهوة عربية 500غ", "Arabic coffee 500g", 5, 4, 32, 52), ("شامبو", "Shampoo", 6, 0, 12, 23),
    ("معجون أسنان", "Toothpaste", 6, 0, 6, 12), ("فلتر زيت", "Oil filter", 7, 0, 15, 32),
    ("بطارية سيارة", "Car battery", 7, 0, 210, 320),
]


def build(lang):
    ctx = Ctx(lang)
    random.seed(11)
    wb = new_workbook()
    S_INS, S_SET, S_LST, S_DASH = (sheet(ctx, k) for k in ("ins", "set", "lst", "dash"))
    S_ITEMS = ctx.L("الأصناف", "Items")
    S_MOV = ctx.L("حركة المخزون", "Movements")

    status = [ctx.L("متوفر", "In stock"), ctx.L("إعادة طلب", "Reorder"), ctx.L("نفد", "Out of stock")]
    mtypes = [ctx.L("وارد", "In"), ctx.L("صادر", "Out")]

    title = ctx.L("نظام إدارة المخزون", "Inventory Management System")
    ins = instructions_sheet(
        wb, ctx, S_INS, title,
        ctx.L("تتبّع الأصناف والكميات وقيمة المخزون وتنبيهات إعادة الطلب تلقائياً.",
              "Track items, quantities, stock value and reorder alerts automatically."),
        [ctx.L("افتح ورقة «الإعدادات» واكتب اسم شركتك والعملة وسنة التقرير.",
               "Open «Settings» and enter your company name, currency and report year."),
         ctx.L("عدّل الفئات والوحدات في ورقة «القوائم» حسب نشاطك.",
               "Edit categories and units in «Lists» to match your business."),
         ctx.L("أضف أصنافك في ورقة «الأصناف»: الكود، الاسم، الفئة، التكلفة، سعر البيع، حد إعادة الطلب، الكمية الافتتاحية.",
               "Add your products in «Items»: code, name, category, cost, price, reorder level, opening quantity."),
         ctx.L("سجّل كل عملية وارد أو صادر في ورقة «حركة المخزون» — اختر كود الصنف ونوع الحركة والكمية.",
               "Record every stock in / stock out in «Movements» — choose the item code, type and quantity."),
         ctx.L("الرصيد الحالي وقيمة المخزون والحالة (متوفر / إعادة طلب / نفد) تُحسب تلقائياً.",
               "Current stock, value and status (In stock / Reorder / Out of stock) are calculated automatically."),
         ctx.L("راجع «لوحة التحكم» لمعرفة قيمة المخزون حسب الفئة والأصناف الحرجة والحركة الشهرية.",
               "Check the «Dashboard» for value by category, critical items and monthly movement.")],
        [(S_DASH, ctx.L("ملخص ومؤشرات ورسوم بيانية.", "Summary KPIs and charts.")),
         (S_ITEMS, ctx.L(f"قائمة الأصناف (حتى {N_ITEMS} صنف) مع الأرصدة والحالة.", f"Item master (up to {N_ITEMS} items) with balances and status.")),
         (S_MOV, ctx.L(f"سجل الوارد والصادر (حتى {N_MOV} حركة).", f"In / out log (up to {N_MOV} movements).")),
         (S_LST, ctx.L("القوائم المنسدلة: الفئات، الوحدات، أنواع الحركة.", "Drop-down lists: categories, units, movement types.")),
         (S_SET, ctx.L("اسم الشركة والعملة وسنة التقرير.", "Company name, currency, report year."))])

    dash = new_sheet(wb, ctx, S_DASH, tab_color="C00000")
    items_ws = new_sheet(wb, ctx, S_ITEMS)
    mov_ws = new_sheet(wb, ctx, S_MOV)
    lst, (R_CAT, R_UNIT, R_TYPE, R_STAT) = lists_sheet(wb, ctx, S_LST, [
        (("الفئات", "Categories"), [ctx.L(*c) for c in CATS]),
        (("الوحدات", "Units"), [ctx.L(*u) for u in UNITS]),
        (("نوع الحركة", "Movement type"), mtypes),
        (("الحالة", "Status"), status),
    ])
    T_IN, T_OUT = cell_ref(S_LST, "C", 2), cell_ref(S_LST, "C", 3)
    ST_OK, ST_RE, ST_OUT = (cell_ref(S_LST, "D", r) for r in (2, 3, 4))

    settings_sheet(wb, ctx, S_SET, common_settings(ctx, "شركتك للتجارة", "Your Company Ltd.") + [
        ("year", ("سنة التقرير", "Report year"), 2026, "0",
         ("السنة المعروضة في رسم الحركة الشهرية", "Year shown in the monthly movement chart"), None),
    ])
    Y = ctx.settings["year"]
    CUR = ctx.settings["currency"]

    # ---------------- Items ----------------
    MS = 5
    m_code, m_type, m_qty, m_val, m_date = (rng(S_MOV, c, MS, N_MOV) for c in ("C", "E", "F", "H", "A"))
    item_cols = [
        dict(k="code", h=("كود الصنف", "Item code"), w=13),
        dict(k="name", h=("اسم الصنف", "Item name"), w=24),
        dict(k="cat", h=("الفئة", "Category"), w=16, dv=R_CAT),
        dict(k="unit", h=("الوحدة", "Unit"), w=10, dv=R_UNIT),
        dict(k="cost", h=("سعر التكلفة", "Unit cost"), w=12, fmt=FMT_MONEY),
        dict(k="price", h=("سعر البيع", "Sale price"), w=12, fmt=FMT_MONEY),
        dict(k="reorder", h=("حد إعادة الطلب", "Reorder level"), w=12, fmt=FMT_QTY),
        dict(k="open", h=("الكمية الافتتاحية", "Opening qty"), w=12, fmt=FMT_QTY),
        dict(k="in", h=("إجمالي الوارد", "Total in"), w=12, fmt=FMT_QTY,
             f=lambda r, C: f'=IF($A{r}="","",SUMIFS({m_qty},{m_code},$A{r},{m_type},{T_IN}))'),
        dict(k="out", h=("إجمالي الصادر", "Total out"), w=12, fmt=FMT_QTY,
             f=lambda r, C: f'=IF($A{r}="","",SUMIFS({m_qty},{m_code},$A{r},{m_type},{T_OUT}))'),
        dict(k="bal", h=("الرصيد الحالي", "Current stock"), w=12, fmt=FMT_QTY,
             f=lambda r, C: f'=IF($A{r}="","",N({C["open"]}{r})+{C["in"]}{r}-{C["out"]}{r})'),
        dict(k="val", h=("قيمة المخزون (تكلفة)", "Stock value (cost)"), w=15, fmt=FMT_MONEY,
             f=lambda r, C: f'=IF($A{r}="","",{C["bal"]}{r}*N({C["cost"]}{r}))'),
        dict(k="sval", h=("القيمة البيعية", "Sales value"), w=15, fmt=FMT_MONEY,
             f=lambda r, C: f'=IF($A{r}="","",{C["bal"]}{r}*N({C["price"]}{r}))'),
        dict(k="status", h=("الحالة", "Status"), w=13, align="center",
             f=lambda r, C: f'=IF($A{r}="","",IF({C["bal"]}{r}<=0,{ST_OUT},IF({C["bal"]}{r}<=N({C["reorder"]}{r}),{ST_RE},{ST_OK})))'),
    ]
    items, balance = [], {}
    for i, (ar, en, cat, unit, cost, price) in enumerate(PRODUCTS, 1):
        code = f"ITM-{i:03d}"
        reorder = random.choice([10, 15, 20, 25, 30])
        opening = random.randint(20, 120)
        items.append(dict(code=code, name=ctx.L(ar, en), cat=ctx.L(*CATS[cat]), unit=ctx.L(*UNITS[unit]),
                          cost=cost, price=price, reorder=reorder, open=opening))
        balance[code] = opening
    C = build_table(items_ws, ctx, ctx.L("الأصناف", "Items"), item_cols, items, N_ITEMS)
    status_formatting(items_ws, f"{C['status']}5:{C['status']}{4 + N_ITEMS}", ST_OK, ST_RE, ST_OUT)
    databar(items_ws, f"{C['val']}5:{C['val']}{4 + N_ITEMS}")
    IS = 5
    i_code = rng(S_ITEMS, "A", IS, N_ITEMS)
    i_name = rng(S_ITEMS, "B", IS, N_ITEMS)
    i_cost = rng(S_ITEMS, "E", IS, N_ITEMS)

    # ---------------- Movements ----------------
    movs = []
    d = dt.date(2026, 1, 3)
    codes = list(balance)
    while d < dt.date(2026, 11, 18):
        code = random.choice(codes)
        if random.random() < 0.36:
            q = random.choice([20, 24, 30, 40, 50, 60])
            movs.append(dict(date=d, ref=f"PO-{len(movs) + 1001}", code=code, type=mtypes[0], qty=q,
                             note=ctx.L("فاتورة مورد", "Supplier invoice")))
            balance[code] += q
        else:
            q = min(balance[code], random.randint(3, 25))
            if q <= 0:
                d += dt.timedelta(days=1)
                continue
            movs.append(dict(date=d, ref=f"SO-{len(movs) + 5001}", code=code, type=mtypes[1], qty=q,
                             note=ctx.L("أمر بيع", "Sales order")))
            balance[code] -= q
        d += dt.timedelta(days=random.choice([1, 1, 2, 3]))
    mov_cols = [
        dict(k="date", h=("التاريخ", "Date"), w=12, fmt=FMT_DATE),
        dict(k="ref", h=("رقم المستند", "Document no."), w=13),
        dict(k="code", h=("كود الصنف", "Item code"), w=13, dv=i_code),
        dict(k="name", h=("اسم الصنف", "Item name"), w=24,
             f=lambda r, C: f'=IF($C{r}="","",IFERROR(INDEX({i_name},MATCH($C{r},{i_code},0)),"{ctx.L("⚠ كود غير موجود", "⚠ Unknown code")}"))'),
        dict(k="type", h=("نوع الحركة", "Type"), w=11, dv=R_TYPE, align="center"),
        dict(k="qty", h=("الكمية", "Quantity"), w=10, fmt=FMT_QTY),
        dict(k="ucost", h=("سعر التكلفة", "Unit cost"), w=12, fmt=FMT_MONEY,
             f=lambda r, C: f'=IF($C{r}="","",IFERROR(INDEX({i_cost},MATCH($C{r},{i_code},0)),0))'),
        dict(k="val", h=("القيمة", "Value"), w=13, fmt=FMT_MONEY,
             f=lambda r, C: f'=IF($C{r}="","",N($F{r})*$G{r})'),
        dict(k="note", h=("ملاحظات", "Notes"), w=24),
    ]
    build_table(mov_ws, ctx, ctx.L("حركة المخزون (وارد / صادر)", "Stock Movements (In / Out)"), mov_cols, movs, N_MOV)

    # ---------------- Dashboard ----------------
    title_block_cols = 12
    from common import title_block
    title_block(dash, ctx, ctx.L("لوحة تحكم المخزون", "Inventory Dashboard"), title_block_cols)
    set_widths(dash, {c: 13 for c in "ABCDEFGHIJKL"})
    i_bal = rng(S_ITEMS, C["bal"], IS, N_ITEMS)
    i_val = rng(S_ITEMS, C["val"], IS, N_ITEMS)
    i_sval = rng(S_ITEMS, C["sval"], IS, N_ITEMS)
    i_stat = rng(S_ITEMS, C["status"], IS, N_ITEMS)
    i_cat = rng(S_ITEMS, C["cat"], IS, N_ITEMS)
    kpi(dash, 4, 1, ctx.L("عدد الأصناف", "Items"), f"=COUNTA({i_code})", FMT_QTY)
    kpi(dash, 4, 3, f'="{ctx.L("قيمة المخزون", "Stock value")} ("&{CUR}&")"', f"=SUM({i_val})", FMT_MONEY0, "0E7C7B")
    kpi(dash, 4, 5, f'="{ctx.L("القيمة البيعية", "Sales value")} ("&{CUR}&")"', f"=SUM({i_sval})", FMT_MONEY0, "1F3864")
    kpi(dash, 4, 7, f'="{ctx.L("ربح متوقع", "Potential profit")} ("&{CUR}&")"', f"=SUM({i_sval})-SUM({i_val})", FMT_MONEY0, "2E7D32")
    kpi(dash, 4, 9, ctx.L("أصناف تحتاج إعادة طلب", "Items to reorder"), f"=COUNTIF({i_stat},{ST_RE})", FMT_QTY, "B8860B")
    kpi(dash, 4, 11, ctx.L("أصناف نفدت", "Out of stock"), f"=COUNTIF({i_stat},{ST_OUT})", FMT_QTY, "C00000")

    # category table
    section(dash, 7, 1, ctx.L("المخزون حسب الفئة", "Stock by category"), 4)
    rows = []
    for i in range(N_CAT):
        lr = 2 + i
        cat = f"{q_(S_LST)}$A${lr}"
        r = 9 + i
        rows.append([f'=IF({cat}="","",{cat})', f'=IF($A{r}="","",COUNTIF({i_cat},$A{r}))',
                     f'=IF($A{r}="","",SUMIFS({i_bal},{i_cat},$A{r}))', f'=IF($A{r}="","",SUMIFS({i_val},{i_cat},$A{r}))'])
    mini_table(dash, 8, 1, [ctx.L("الفئة", "Category"), ctx.L("الأصناف", "Items"), ctx.L("الكمية", "Qty"),
                            ctx.L("القيمة", "Value")], rows, [None, FMT_QTY, FMT_QTY, FMT_MONEY0])
    databar(dash, f"D9:D{8 + N_CAT}")
    dash.add_chart(bar_chart(ctx.L("قيمة المخزون حسب الفئة", "Stock value by category"), dash, 1, [4], 9, 8 + N_CAT, 8,
                             legend=False, width=15, height=7.5), "F7")

    # status table
    section(dash, 18, 1, ctx.L("حالة الأصناف", "Item status"), 4)
    srows = [[f"={s}", f"=COUNTIF({i_stat},{s})"] for s in (ST_OK, ST_RE, ST_OUT)]
    mini_table(dash, 19, 1, [ctx.L("الحالة", "Status"), ctx.L("العدد", "Count")], srows, [None, FMT_QTY])
    status_formatting(dash, "A20:A22", ST_OK, ST_RE, ST_OUT)
    pie = pie_chart(ctx.L("توزيع حالة الأصناف", "Item status split"), dash, 1, 2, 20, 22, 19, width=10, height=7)
    from openpyxl.chart.series import DataPoint
    for idx, col in enumerate(["2E7D32", "C9A227", "C00000"]):
        pt = DataPoint(idx=idx)
        pt.graphicalProperties.solidFill = col
        pie.series[0].dPt.append(pt)
    dash.add_chart(pie, "F23")

    # monthly movement
    section(dash, 24, 1, ctx.L("الحركة الشهرية (قيمة)", "Monthly movement (value)"), 4)
    mrows = []
    for m, name in enumerate(month_names(ctx), 1):
        start = f"DATE({Y},{m},1)"
        end = f"DATE({Y},{m}+1,1)"
        mrows.append([name,
                      f'=SUMIFS({m_val},{m_type},{T_IN},{m_date},">="&{start},{m_date},"<"&{end})',
                      f'=SUMIFS({m_val},{m_type},{T_OUT},{m_date},">="&{start},{m_date},"<"&{end})',
                      f"=B{26 + m - 1}-C{26 + m - 1}"])
    mini_table(dash, 25, 1, [ctx.L("الشهر", "Month"), ctx.L("وارد", "In"), ctx.L("صادر", "Out"),
                             ctx.L("الصافي", "Net")], mrows, [None, FMT_MONEY0, FMT_MONEY0, FMT_MONEY0])
    dash.add_chart(bar_chart(ctx.L("الوارد مقابل الصادر شهرياً", "Monthly in vs out"), dash, 1, [2, 3], 26, 37, 25,
                             width=18, height=8), "F38")
    lock(dash)

    wb.active = 0
    return wb


def q_(s):
    from common import q
    return q(s)
