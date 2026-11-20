"""Sales analysis template: products, sales log, KPI dashboard, monthly/region/category/top-10 analysis."""
import datetime as dt
import random

from openpyxl.styles import Alignment

from common import (BORDER, FMT_DATE, FMT_INT_HIDE0, FMT_MONEY, FMT_MONEY0, FMT_PCT, FMT_QTY, Ctx, F,
                    bar_chart, build_table, cell_ref, databar, fill, header_cell, instructions_sheet, kpi,
                    line_chart, lists_sheet, lock, mini_table, month_names, new_sheet, new_workbook,
                    pct_formatting, pie_chart, q, rng, section, set_widths, settings_sheet, title_block)
from i18n import common_settings, sheet

N_PROD = 100
N_SALES = 3000
N_REG = 6
N_CAT = 6

REGIONS = [("الرياض", "Riyadh"), ("جدة", "Jeddah"), ("الدمام", "Dammam"), ("مكة", "Makkah"),
           ("المدينة", "Madinah"), ("أبها", "Abha")]
CATS = [("أجهزة", "Devices"), ("إكسسوارات", "Accessories"), ("أثاث مكتبي", "Office furniture"),
        ("مستلزمات مكتبية", "Office supplies"), ("برمجيات", "Software"), ("خدمات", "Services")]
PRODUCTS = [
    ("لابتوب أعمال", "Business laptop", 0, 2600, 3499), ("شاشة 27 بوصة", "27-inch monitor", 0, 650, 999),
    ("طابعة ليزر", "Laser printer", 0, 520, 849), ("جهاز لوحي", "Tablet", 0, 1100, 1599),
    ("لوحة مفاتيح", "Keyboard", 1, 55, 119), ("ماوس لاسلكي", "Wireless mouse", 1, 35, 79),
    ("سماعة رأس", "Headset", 1, 120, 229), ("حقيبة لابتوب", "Laptop bag", 1, 60, 139),
    ("كرسي مكتب", "Office chair", 2, 380, 699), ("مكتب عمل", "Work desk", 2, 520, 899),
    ("خزانة ملفات", "File cabinet", 2, 300, 549), ("ورق A4 (كرتون)", "A4 paper (carton)", 3, 95, 139),
    ("حبر طابعة", "Printer toner", 3, 160, 289), ("أقلام (علبة)", "Pens (box)", 3, 18, 39),
    ("رخصة برنامج محاسبة", "Accounting software licence", 4, 700, 1499),
    ("مضاد فيروسات", "Antivirus licence", 4, 60, 149), ("حزمة مكتبية", "Office suite", 4, 250, 449),
    ("تركيب وتهيئة", "Installation & setup", 5, 100, 350), ("عقد صيانة سنوي", "Annual maintenance", 5, 600, 1500),
    ("تدريب موظفين", "Staff training", 5, 400, 1200),
]
CUSTOMERS = [("شركة الريادة", "Riyada Co."), ("مؤسسة النخبة", "Elite Est."), ("مجموعة الأفق", "Horizon Group"),
             ("مكتب المستقبل", "Future Office"), ("شركة المدار", "Madar Co."), ("مدارس الإبداع", "Ibdaa Schools"),
             ("مستشفى الشفاء", "Shifa Hospital"), ("شركة البناء الحديث", "Modern Build Co."), ("عميل نقدي", "Walk-in customer")]


def build(lang):
    ctx = Ctx(lang)
    random.seed(33)
    wb = new_workbook()
    S_INS, S_SET, S_LST, S_DASH = (sheet(ctx, k) for k in ("ins", "set", "lst", "dash"))
    S_PROD = ctx.L("المنتجات", "Products")
    S_SALES = ctx.L("المبيعات", "Sales")
    S_PA = ctx.L("تحليل المنتجات", "Product Analysis")

    title = ctx.L("نظام تحليل المبيعات", "Sales Analysis System")
    instructions_sheet(
        wb, ctx, S_INS, title,
        ctx.L("حلّل إيراداتك وأرباحك حسب الشهر والمنطقة والفئة والمنتج مع مقارنة بالسنة السابقة.",
              "Analyse revenue and profit by month, region, category and product, with prior-year comparison."),
        [ctx.L("في «الإعدادات»: اسم الشركة، العملة، نسبة ضريبة القيمة المضافة (15% افتراضياً)، وسنة التحليل.",
               "In «Settings»: company name, currency, VAT rate (15% by default) and the analysis year."),
         ctx.L("في «القوائم»: عدّل المناطق والفئات.", "In «Lists»: edit regions and categories."),
         ctx.L("في «المنتجات»: أضف منتجاتك مع الفئة وسعر التكلفة وسعر البيع.",
               "In «Products»: add products with category, unit cost and list price."),
         ctx.L("في «المبيعات»: سجّل كل سطر بيع (التاريخ، الفاتورة، العميل، المنطقة، كود المنتج، الكمية، السعر، الخصم). الصافي والضريبة والتكلفة والربح تُحسب تلقائياً.",
               "In «Sales»: log each sales line (date, invoice, customer, region, product code, qty, price, discount). Net, VAT, cost and profit are automatic."),
         ctx.L("راجع «لوحة التحكم» و«تحليل المنتجات». غيّر سنة التحليل من الإعدادات لعرض أي سنة.",
               "Review the «Dashboard» and «Product Analysis». Change the analysis year in Settings to view any year."),
         ctx.L("النمو يقارن نفس الأشهر من السنة السابقة (حتى آخر شهر فيه مبيعات) لمقارنة عادلة.",
               "Growth compares the same months of the prior year (up to the latest month with sales) for a fair comparison.")],
        [(S_DASH, ctx.L("مؤشرات الأداء والرسوم البيانية.", "KPIs and charts.")),
         (S_PA, ctx.L("أداء كل منتج وترتيبه.", "Performance and rank of every product.")),
         (S_SALES, ctx.L(f"سجل المبيعات (حتى {N_SALES} سطر).", f"Sales log (up to {N_SALES} lines).")),
         (S_PROD, ctx.L(f"قائمة المنتجات (حتى {N_PROD} منتج).", f"Product list (up to {N_PROD} products).")),
         (S_LST, ctx.L("المناطق والفئات.", "Regions and categories.")),
         (S_SET, ctx.L("الإعدادات العامة.", "General settings."))])

    dash = new_sheet(wb, ctx, S_DASH, tab_color="C00000")
    pa = new_sheet(wb, ctx, S_PA, tab_color="0E7C7B")
    sales_ws = new_sheet(wb, ctx, S_SALES)
    prod_ws = new_sheet(wb, ctx, S_PROD)
    _, (R_REG, R_CAT) = lists_sheet(wb, ctx, S_LST, [
        (("المناطق", "Regions"), [ctx.L(*r) for r in REGIONS]),
        (("الفئات", "Categories"), [ctx.L(*c) for c in CATS]),
    ])
    settings_sheet(wb, ctx, S_SET, common_settings(ctx, "شركتك للتجارة", "Your Company Ltd.") + [
        ("vat", ("نسبة ضريبة القيمة المضافة", "VAT rate"), 0.15, "0%",
         ("تُضاف على صافي المبيعات", "Applied to net sales"), None),
        ("year", ("سنة التحليل", "Analysis year"), 2026, "0",
         ("كل مؤشرات لوحة التحكم تخص هذه السنة، والمقارنة مع السنة السابقة لها",
          "All dashboard figures use this year and compare with the year before"), None),
    ])
    S = ctx.settings
    Y = S["year"]

    # ---------------- Products ----------------
    prod_cols = [
        dict(k="code", h=("كود المنتج", "Product code"), w=13),
        dict(k="name", h=("اسم المنتج", "Product name"), w=28),
        dict(k="cat", h=("الفئة", "Category"), w=18, dv=R_CAT),
        dict(k="cost", h=("سعر التكلفة", "Unit cost"), w=13, fmt=FMT_MONEY),
        dict(k="price", h=("سعر البيع", "List price"), w=13, fmt=FMT_MONEY),
        dict(k="margin", h=("هامش الربح", "Margin"), w=11, fmt=FMT_PCT,
             f=lambda r, C: f'=IF(OR($A{r}="",N($E{r})=0),"",(E{r}-N(D{r}))/E{r})'),
    ]
    prods = [dict(code=f"P-{i:03d}", name=ctx.L(a, e), cat=ctx.L(*CATS[c]), cost=co, price=pr)
             for i, (a, e, c, co, pr) in enumerate(PRODUCTS, 1)]
    build_table(prod_ws, ctx, ctx.L("المنتجات", "Products"), prod_cols, prods, N_PROD)
    p_code, p_name, p_cat, p_cost = (rng(S_PROD, c, 5, N_PROD) for c in "ABCD")

    # ---------------- Sales ----------------
    rows = []
    inv = 20001
    weights = [5, 8, 4, 3, 9, 10, 6, 4, 5, 4, 2, 10, 7, 8, 3, 6, 4, 6, 3, 2]
    reg_w = [30, 22, 18, 12, 10, 8]
    for year, n, mmax in ((2025, 620, 12), (2026, 610, 11)):
        for _ in range(n):
            m = random.randint(1, mmax)
            season = 1 + 0.25 * (m in (3, 4, 9, 11, 12))
            if random.random() > season / 1.25:
                m = random.randint(1, mmax)
            day = random.randint(1, 28 if (year, m) != (2026, 11) else 17)
            pi = random.choices(range(len(PRODUCTS)), weights)[0]
            price = PRODUCTS[pi][4]
            rows.append(dict(date=dt.date(year, m, day), inv=None, cust=ctx.L(*random.choice(CUSTOMERS)),
                             reg=ctx.L(*REGIONS[random.choices(range(N_REG), reg_w)[0]]),
                             prod=f"P-{pi + 1:03d}", qty=random.choice([1, 1, 2, 2, 3, 5, 10]),
                             price=price, disc=random.choice([0, 0, 0, 0.05, 0.1])))
    rows.sort(key=lambda r: r["date"])
    for r in rows:
        r["inv"] = f"INV-{inv}"
        inv += 1
    VAT = S["vat"]
    sale_cols = [
        dict(k="date", h=("التاريخ", "Date"), w=12, fmt=FMT_DATE),
        dict(k="inv", h=("رقم الفاتورة", "Invoice no."), w=12),
        dict(k="cust", h=("العميل", "Customer"), w=20),
        dict(k="reg", h=("المنطقة", "Region"), w=12, dv=R_REG),
        dict(k="prod", h=("كود المنتج", "Product code"), w=12, dv=p_code),
        dict(k="pname", h=("اسم المنتج", "Product name"), w=24,
             f=lambda r, C: f'=IF($E{r}="","",IFERROR(INDEX({p_name},MATCH($E{r},{p_code},0)),"{ctx.L("⚠ كود غير موجود", "⚠ Unknown code")}"))'),
        dict(k="cat", h=("الفئة", "Category"), w=16,
             f=lambda r, C: f'=IF($E{r}="","",IFERROR(INDEX({p_cat},MATCH($E{r},{p_code},0)),""))'),
        dict(k="qty", h=("الكمية", "Qty"), w=8, fmt=FMT_QTY),
        dict(k="price", h=("سعر الوحدة", "Unit price"), w=12, fmt=FMT_MONEY),
        dict(k="disc", h=("الخصم %", "Discount %"), w=10, fmt=FMT_PCT),
        dict(k="net", h=("صافي المبيعات", "Net sales"), w=13, fmt=FMT_MONEY,
             f=lambda r, C: f'=IF($A{r}="",0,N($H{r})*N($I{r})*(1-N($J{r})))'),
        dict(k="vat", h=("الضريبة", "VAT"), w=11, fmt=FMT_MONEY, f=lambda r, C: f"=K{r}*{VAT}"),
        dict(k="total", h=("الإجمالي مع الضريبة", "Total incl. VAT"), w=14, fmt=FMT_MONEY, f=lambda r, C: f"=K{r}+L{r}"),
        dict(k="cost", h=("التكلفة", "Cost"), w=12, fmt=FMT_MONEY,
             f=lambda r, C: f'=IF($E{r}="",0,N($H{r})*IFERROR(INDEX({p_cost},MATCH($E{r},{p_code},0)),0))'),
        dict(k="profit", h=("الربح", "Profit"), w=12, fmt=FMT_MONEY, f=lambda r, C: f"=K{r}-N{r}"),
        dict(k="y", h=("السنة", "Year"), w=8, fmt=FMT_INT_HIDE0, f=lambda r, C: f'=IF($A{r}="",0,YEAR($A{r}))'),
        dict(k="m", h=("الشهر", "Month"), w=8, fmt=FMT_INT_HIDE0, f=lambda r, C: f'=IF($A{r}="",0,MONTH($A{r}))'),
    ]
    build_table(sales_ws, ctx, ctx.L("سجل المبيعات", "Sales Log"), sale_cols, rows, N_SALES)
    s = {k: rng(S_SALES, c, 5, N_SALES) for k, c in
         dict(date="A", reg="D", prod="E", cat="G", qty="H", net="K", cost="N", profit="O", y="P", m="Q").items()}

    # ---------------- Product analysis ----------------
    title_block(pa, ctx, ctx.L("تحليل أداء المنتجات", "Product Performance"), 9)
    pa.merge_cells("A3:I3")
    pa["A3"] = f'="{ctx.L("السنة", "Year")}: "&{Y}'
    pa["A3"].font = F(10, True, "0E7C7B")
    pa["A3"].alignment = Alignment(horizontal="center")
    heads = [ctx.L("كود المنتج", "Code"), ctx.L("اسم المنتج", "Product"), ctx.L("الفئة", "Category"),
             ctx.L("الكمية المباعة", "Qty sold"), ctx.L("صافي المبيعات", "Net sales"), ctx.L("الربح", "Profit"),
             ctx.L("هامش الربح", "Margin"), ctx.L("الترتيب", "Rank"), ctx.L("مفتاح الترتيب", "Sort key")]
    fm = [None, None, None, FMT_QTY, FMT_MONEY0, FMT_MONEY0, FMT_PCT, "0", "0.000000"]
    for j, h in enumerate(heads, 1):
        header_cell(pa.cell(4, j), h, calc=True)
    set_widths(pa, dict(A=12, B=28, C=18, D=12, E=14, F=14, G=11, H=9, I=12))
    P = q(S_PROD)
    lastp = 4 + N_PROD
    for i in range(N_PROD):
        r = 5 + i
        vals = [f'=IF({P}$A${r}="","",{P}$A${r})', f'=IF($A{r}="","",{P}$B${r})', f'=IF($A{r}="","",{P}$C${r})',
                f'=IF($A{r}="","",SUMIFS({s["qty"]},{s["prod"]},$A{r},{s["y"]},{Y}))',
                f'=IF($A{r}="","",SUMIFS({s["net"]},{s["prod"]},$A{r},{s["y"]},{Y}))',
                f'=IF($A{r}="","",SUMIFS({s["profit"]},{s["prod"]},$A{r},{s["y"]},{Y}))',
                f'=IF($A{r}="","",IF(E{r}>0,F{r}/E{r},0))',
                f'=IF($A{r}="","",RANK(E{r},$E$5:$E${lastp}))',
                f'=IF($A{r}="",-1,E{r}-ROW()/1000000)']
        for j, v in enumerate(vals, 1):
            c = pa.cell(r, j, v)
            c.font = F(10, False, "A6A6A6" if j == 9 else "000000")
            c.border = BORDER
            c.number_format = fm[j - 1] or "General"
            if i % 2:
                c.fill = fill("EEF3FA")
    databar(pa, f"E5:E{lastp}")
    pa.freeze_panes = "C5"
    pa.auto_filter.ref = f"A4:I{lastp}"
    lock(pa)

    # ---------------- Dashboard ----------------
    CUR = S["currency"]
    title_block(dash, ctx, ctx.L("لوحة تحكم المبيعات", "Sales Dashboard"), 12)
    set_widths(dash, {c: 13 for c in "ABCDEFGHIJKL"})
    dash.column_dimensions["A"].width = 22
    dash.merge_cells("A3:L3")
    dash["A3"] = f'="{ctx.L("سنة التحليل", "Analysis year")}: "&{Y}&"   |   {ctx.L("مقارنة مع", "vs")} "&({Y}-1)'
    dash["A3"].font = F(10, True, "0E7C7B")
    dash["A3"].alignment = Alignment(horizontal="center")
    # hidden helper: latest month with sales in the analysis year
    LASTM = "$N$5"
    dash["N4"] = ctx.L("آخر شهر", "Last month")
    dash["N5"] = f'=SUMPRODUCT(MAX(({s["y"]}={Y})*{s["m"]}))'
    for c in ("N4", "N5"):
        dash[c].font = F(8, False, "A6A6A6")
    dash.column_dimensions["N"].hidden = True
    rev = f"SUMIFS({s['net']},{s['y']},{Y})"
    prof = f"SUMIFS({s['profit']},{s['y']},{Y})"
    cnt = f'COUNTIFS({s["y"]},{Y})'
    prev = f'SUMIFS({s["net"]},{s["y"]},{Y}-1,{s["m"]},"<="&{LASTM})'
    kpi(dash, 4, 1, f'="{ctx.L("صافي المبيعات", "Net sales")} ("&{CUR}&")"', f"={rev}", FMT_MONEY0)
    kpi(dash, 4, 3, f'="{ctx.L("إجمالي الربح", "Gross profit")} ("&{CUR}&")"', f"={prof}", FMT_MONEY0, "2E7D32")
    kpi(dash, 4, 5, ctx.L("هامش الربح", "Profit margin"), f"=IFERROR({prof}/{rev},0)", FMT_PCT, "0E7C7B")
    kpi(dash, 4, 7, ctx.L("عدد عمليات البيع", "Sales lines"), f"={cnt}", FMT_QTY, "B8860B")
    kpi(dash, 4, 9, f'="{ctx.L("متوسط العملية", "Avg. sale")} ("&{CUR}&")"', f"=IFERROR({rev}/{cnt},0)", FMT_MONEY0, "8E44AD")
    kpi(dash, 4, 11, ctx.L("النمو عن السنة السابقة", "Growth vs last year"), f"=IFERROR({rev}/{prev}-1,0)", FMT_PCT, "C00000")
    pct_formatting(dash, "K5:L5", good=0.0, warn=-0.05)

    # monthly
    section(dash, 7, 1, ctx.L("الأداء الشهري", "Monthly performance"), 5)
    mrows = []
    for m, name in enumerate(month_names(ctx), 1):
        r = 9 + m - 1
        mrows.append([name,
                      f"=SUMIFS({s['net']},{s['y']},{Y},{s['m']},{m})",
                      f"=SUMIFS({s['net']},{s['y']},{Y}-1,{s['m']},{m})",
                      f"=IF(OR(C{r}=0,{m}>{LASTM}),\"\",B{r}/C{r}-1)",
                      f"=SUMIFS({s['profit']},{s['y']},{Y},{s['m']},{m})"])
    mrows.append([ctx.L("الإجمالي", "Total"), "=SUM(B9:B20)", "=SUM(C9:C20)", f'=IFERROR(B21/{prev}-1,"")', "=SUM(E9:E20)"])
    mini_table(dash, 8, 1, [ctx.L("الشهر", "Month"), f'={Y}', f'={Y}-1',
                            ctx.L("النمو", "Growth"), ctx.L("الربح", "Profit")], mrows,
               [None, FMT_MONEY0, FMT_MONEY0, FMT_PCT, FMT_MONEY0])
    for c in ("B8", "C8"):
        dash[c].number_format = "0"
    for j in range(1, 6):
        dash.cell(21, j).font = F(10, True)
    dash.add_chart(line_chart(ctx.L("المبيعات الشهرية مقارنة بالسنة السابقة", "Monthly sales vs prior year"),
                              dash, 1, [2, 3], 9, 20, 8, width=19, height=8), "G7")

    # region
    section(dash, 24, 1, ctx.L("حسب المنطقة", "By region"), 4)
    rrows = []
    for i in range(N_REG):
        r = 26 + i
        lr = f"{q(S_LST)}$A${2 + i}"
        rrows.append([f'=IF({lr}="","",{lr})', f'=IF(A{r}="",0,SUMIFS({s["net"]},{s["reg"]},A{r},{s["y"]},{Y}))',
                      f'=IF(A{r}="",0,SUMIFS({s["profit"]},{s["reg"]},A{r},{s["y"]},{Y}))',
                      f"=IFERROR(B{r}/SUM($B$26:$B${25 + N_REG}),0)"])
    mini_table(dash, 25, 1, [ctx.L("المنطقة", "Region"), ctx.L("المبيعات", "Sales"), ctx.L("الربح", "Profit"),
                             ctx.L("الحصة", "Share")], rrows, [None, FMT_MONEY0, FMT_MONEY0, FMT_PCT])
    dash.add_chart(bar_chart(ctx.L("المبيعات والربح حسب المنطقة", "Sales & profit by region"), dash, 1, [2, 3],
                             26, 25 + N_REG, 25, width=19, height=7.5), "G24")

    # category
    section(dash, 40, 1, ctx.L("حسب الفئة", "By category"), 4)
    crows = []
    for i in range(N_CAT):
        r = 42 + i
        lc = f"{q(S_LST)}$B${2 + i}"
        crows.append([f'=IF({lc}="","",{lc})', f'=IF(A{r}="",0,SUMIFS({s["net"]},{s["cat"]},A{r},{s["y"]},{Y}))',
                      f'=IF(A{r}="",0,SUMIFS({s["profit"]},{s["cat"]},A{r},{s["y"]},{Y}))',
                      f"=IFERROR(C{r}/B{r},0)"])
    mini_table(dash, 41, 1, [ctx.L("الفئة", "Category"), ctx.L("المبيعات", "Sales"), ctx.L("الربح", "Profit"),
                             ctx.L("الهامش", "Margin")], crows, [None, FMT_MONEY0, FMT_MONEY0, FMT_PCT])
    dash.add_chart(pie_chart(ctx.L("حصة المبيعات حسب الفئة", "Sales share by category"), dash, 1, 2, 42, 41 + N_CAT, 41,
                             width=12, height=7.5), "G40")

    # top 10
    section(dash, 56, 1, ctx.L("أفضل 10 منتجات", "Top 10 products"), 4)
    PA = q(S_PA)
    key = f"{PA}$I$5:$I${lastp}"
    trows = []
    for k in range(1, 11):
        r = 57 + k
        idx = f"MATCH(LARGE({key},{k}),{key},0)"
        trows.append([k, f'=IFERROR(IF(LARGE({key},{k})<=0,"",INDEX({PA}$B$5:$B${lastp},{idx})),"")',
                      f'=IF(B{r}="",0,INDEX({PA}$E$5:$E${lastp},{idx}))',
                      f'=IF(B{r}="",0,INDEX({PA}$F$5:$F${lastp},{idx}))'])
    mini_table(dash, 57, 1, ["#", ctx.L("المنتج", "Product"), ctx.L("المبيعات", "Sales"), ctx.L("الربح", "Profit")],
               trows, ["0", None, FMT_MONEY0, FMT_MONEY0])
    dash.column_dimensions["B"].width = 24
    databar(dash, "C58:C67")
    dash.add_chart(bar_chart(ctx.L("أفضل 10 منتجات", "Top 10 products"), dash, 2, [3], 58, 67, 57,
                             horizontal=True, legend=False, width=19, height=8), "G56")
    lock(dash)

    wb.active = 0
    return wb
