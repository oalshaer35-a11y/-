"""Sales-rep commission template: reps, tiered rates, sales log, monthly & annual commission."""
import datetime as dt
import random

from openpyxl.styles import Alignment

from common import (BORDER, FMT_DATE, FMT_MONEY, FMT_MONEY0, FMT_PCT, FMT_QTY, Ctx, F, bar_chart,
                    build_table, cell_ref, databar, header_cell, instructions_sheet, kpi, line_chart,
                    lists_sheet, lock, mini_table, month_names, new_sheet, new_workbook, pct_formatting,
                    rng, section, set_widths, settings_sheet, title_block, fill, CALC)
from i18n import common_settings, sheet

N_REPS = 30
N_SALES = 3000
N_TIERS = 6

REPS = [("أحمد العتيبي", "Ahmed Al-Otaibi", 0, 120000), ("سارة القحطاني", "Sara Al-Qahtani", 0, 110000),
        ("محمد الشهري", "Mohammed Al-Shehri", 1, 100000), ("نورة الدوسري", "Noura Al-Dosari", 1, 95000),
        ("خالد الزهراني", "Khalid Al-Zahrani", 2, 90000), ("ريم الحربي", "Reem Al-Harbi", 2, 85000),
        ("فهد المطيري", "Fahad Al-Mutairi", 3, 80000), ("ليلى الغامدي", "Layla Al-Ghamdi", 3, 75000),
        ("عبدالله السبيعي", "Abdullah Al-Subaie", 4, 70000), ("هند العنزي", "Hind Al-Enezi", 4, 65000)]
REGIONS = [("الرياض", "Riyadh"), ("جدة", "Jeddah"), ("الدمام", "Dammam"), ("مكة", "Makkah"), ("المدينة", "Madinah")]
CUSTOMERS = [("مؤسسة النخبة", "Elite Est."), ("شركة الريادة", "Riyada Co."), ("متاجر الوفاء", "Wafa Stores"),
             ("مجموعة الأفق", "Horizon Group"), ("شركة البناء الحديث", "Modern Build Co."),
             ("مؤسسة السلام", "Salam Est."), ("أسواق الخير", "Khair Markets"), ("شركة المدار", "Madar Co.")]
TIERS = [(0, 0.0), (0.5, 0.015), (0.8, 0.03), (1.0, 0.05), (1.2, 0.065), (1.5, 0.08)]


def build(lang):
    ctx = Ctx(lang)
    random.seed(22)
    wb = new_workbook()
    S_INS, S_SET, S_LST, S_DASH = (sheet(ctx, k) for k in ("ins", "set", "lst", "dash"))
    S_REPS = ctx.L("المندوبون", "Reps")
    S_TIER = ctx.L("شرائح العمولة", "Commission Tiers")
    S_SALES = ctx.L("المبيعات", "Sales")
    S_MON = ctx.L("العمولة الشهرية", "Monthly Commission")
    S_YEAR = ctx.L("العمولة السنوية", "Annual Commission")

    title = ctx.L("نظام حساب عمولات المندوبين", "Sales Commission Calculator")
    instructions_sheet(
        wb, ctx, S_INS, title,
        ctx.L("احسب عمولة كل مندوب تلقائياً حسب نسبة تحقيق الهدف بشرائح متدرجة ومكافأة تحقيق الهدف.",
              "Automatically calculate each rep's commission from target achievement using tiered rates plus a target bonus."),
        [ctx.L("في «الإعدادات»: اكتب اسم الشركة، واختر السنة والشهر المراد حسابهما، وأساس العمولة (المحصّل فقط أو كل المبيعات)، ومبلغ مكافأة تحقيق الهدف.",
               "In «Settings»: company name, the year and month to calculate, commission basis (collected only or all sales) and the target bonus."),
         ctx.L("في «المندوبون»: أضف المندوبين مع المنطقة والهدف الشهري.", "In «Reps»: add your reps with region and monthly target."),
         ctx.L("في «شرائح العمولة»: عدّل نسب التحقيق ونسب العمولة (يجب أن تبقى «من نسبة التحقيق» مرتبة تصاعدياً وتبدأ من 0%).",
               "In «Commission Tiers»: edit achievement thresholds and rates (keep «From achievement» ascending and starting at 0%)."),
         ctx.L("في «المبيعات»: سجّل كل فاتورة: التاريخ، المندوب، العميل، المبلغ، وحالة التحصيل.",
               "In «Sales»: log every invoice: date, rep, customer, amount and collection status."),
         ctx.L("«العمولة الشهرية» تعرض الشهر المختار في الإعدادات: المبيعات، نسبة التحقيق، النسبة، العمولة، المكافأة، الترتيب.",
               "«Monthly Commission» shows the month selected in Settings: sales, achievement, rate, commission, bonus and rank."),
         ctx.L("«العمولة السنوية» تعرض عمولة كل مندوب لكل شهر من السنة المختارة لتسهيل إعداد مسير الرواتب.",
               "«Annual Commission» shows every rep's commission for each month of the selected year — ready for payroll.")],
        [(S_DASH, ctx.L("مؤشرات الشهر وأفضل مندوب ورسوم بيانية.", "Month KPIs, top rep and charts.")),
         (S_MON, ctx.L("حساب عمولة الشهر المختار.", "Commission for the selected month.")),
         (S_YEAR, ctx.L("مصفوفة العمولة الشهرية للسنة.", "Month-by-month commission for the year.")),
         (S_SALES, ctx.L(f"سجل الفواتير (حتى {N_SALES} فاتورة).", f"Invoice log (up to {N_SALES} invoices).")),
         (S_REPS, ctx.L(f"بيانات المندوبين والأهداف (حتى {N_REPS} مندوب).", f"Reps and monthly targets (up to {N_REPS} reps).")),
         (S_TIER, ctx.L("شرائح نسب العمولة.", "Commission rate tiers.")),
         (S_LST, ctx.L("القوائم المنسدلة.", "Drop-down lists.")),
         (S_SET, ctx.L("الإعدادات العامة.", "General settings."))])

    dash = new_sheet(wb, ctx, S_DASH, tab_color="C00000")
    mon = new_sheet(wb, ctx, S_MON, tab_color="0E7C7B")
    yr = new_sheet(wb, ctx, S_YEAR, tab_color="0E7C7B")
    sales_ws = new_sheet(wb, ctx, S_SALES)
    reps_ws = new_sheet(wb, ctx, S_REPS)
    tier_ws = new_sheet(wb, ctx, S_TIER)
    paid = [ctx.L("محصّل", "Collected"), ctx.L("غير محصّل", "Pending")]
    basis = [ctx.L("المحصّل فقط", "Collected only"), ctx.L("كل المبيعات", "All sales")]
    _, (R_REG, R_PAID, R_BASIS) = lists_sheet(wb, ctx, S_LST, [
        (("المناطق", "Regions"), [ctx.L(*r) for r in REGIONS]),
        (("حالة التحصيل", "Collection status"), paid),
        (("أساس العمولة", "Commission basis"), basis),
    ])
    P_COLLECTED = cell_ref(S_LST, "B", 2)
    B_ALL = cell_ref(S_LST, "C", 3)
    settings_sheet(wb, ctx, S_SET, common_settings(ctx, "شركتك للتجارة", "Your Company Ltd.") + [
        ("year", ("السنة", "Year"), 2026, "0", ("سنة الحساب", "Year to calculate"), None),
        ("month", ("الشهر (1-12)", "Month (1-12)"), 10, "0",
         ("الشهر المعروض في «العمولة الشهرية» ولوحة التحكم", "Month shown in «Monthly Commission» and the dashboard"),
         '"1,2,3,4,5,6,7,8,9,10,11,12"'),
        ("basis", ("أساس العمولة", "Commission basis"), basis[0], None,
         ("«المحصّل فقط»: العمولة على الفواتير المحصّلة فقط. «كل المبيعات»: على كل الفواتير.",
          "«Collected only»: commission on collected invoices only. «All sales»: on every invoice."), R_BASIS.replace("$31", "$3")),
        ("bonus", ("مكافأة تحقيق الهدف", "Target bonus"), 1500, FMT_MONEY0,
         ("مبلغ ثابت يُضاف عند بلوغ نسبة التحقيق أدناه", "Fixed amount added when achievement reaches the threshold below"), None),
        ("thr", ("نسبة استحقاق المكافأة", "Bonus threshold"), 1.0, "0%",
         ("مثال: 100% = تحقيق الهدف كاملاً", "e.g. 100% = full target achieved"), None),
    ])
    S = ctx.settings
    KEY = f"({S['year']}*100+{S['month']})"

    # ---------------- Reps ----------------
    rep_cols = [
        dict(k="id", h=("رقم المندوب", "Rep ID"), w=11),
        dict(k="name", h=("اسم المندوب", "Rep name"), w=24),
        dict(k="reg", h=("المنطقة", "Region"), w=14, dv=R_REG),
        dict(k="target", h=("الهدف الشهري", "Monthly target"), w=15, fmt=FMT_MONEY0),
        dict(k="phone", h=("الجوال", "Mobile"), w=14),
    ]
    reps = [dict(id=f"R-{i:02d}", name=ctx.L(a, e), reg=ctx.L(*REGIONS[g]), target=t, phone=f"05{random.randint(10000000, 99999999)}")
            for i, (a, e, g, t) in enumerate(REPS, 1)]
    build_table(reps_ws, ctx, ctx.L("المندوبون والأهداف", "Reps & Targets"), rep_cols, reps, N_REPS)
    R_NAMES = rng(S_REPS, "B", 5, N_REPS)

    # ---------------- Tiers ----------------
    tier_cols = [
        dict(k="from", h=("من نسبة التحقيق", "From achievement"), w=18, fmt="0%"),
        dict(k="to", h=("إلى", "To"), w=14, fmt="0%",
             f=lambda r, C: (f"=A{r + 1}" if r < 4 + N_TIERS else '="∞"')),
        dict(k="rate", h=("نسبة العمولة", "Commission rate"), w=16, fmt="0.0%"),
        dict(k="desc", h=("الوصف", "Description"), w=40,
             f=lambda r, C: (f'=TEXT(A{r},"0%")&" - "&TEXT(B{r},"0%")&" → "&TEXT(C{r},"0.0%")' if r < 4 + N_TIERS
                             else f'="≥ "&TEXT(A{r},"0%")&" → "&TEXT(C{r},"0.0%")')),
    ]
    build_table(tier_ws, ctx, ctx.L("شرائح العمولة المتدرجة", "Tiered Commission Rates"), tier_cols,
                [dict(**{"from": a, "rate": b}) for a, b in TIERS], N_TIERS, hint=True)
    tier_ws.auto_filter.ref = None
    note = tier_ws.cell(6 + N_TIERS, 1, ctx.L(
        "تُطبَّق نسبة الشريحة على كامل مبيعات المندوب المؤهلة في الشهر. أبقِ العمود الأول مرتباً تصاعدياً.",
        "The tier rate applies to the rep's full eligible sales for the month. Keep the first column ascending."))
    note.font = F(9, False, "595959", italic=True)
    T_FROM = rng(S_TIER, "A", 5, N_TIERS)
    T_RATE = rng(S_TIER, "C", 5, N_TIERS)

    # ---------------- Sales ----------------
    sales = []
    rep_names = [r["name"] for r in reps]
    perf = {n: random.uniform(0.55, 1.45) for n in rep_names}
    inv = 10001
    for month in range(1, 12):
        for rep, (_, _, _, target) in zip(rep_names, REPS):
            goal = target * perf[rep] * random.uniform(0.85, 1.15)
            total = 0
            while total < goal and (month < 11 or total < goal * 0.5):
                amt = round(random.uniform(4000, 22000), -1)
                day = random.randint(1, 28 if month != 11 else 17)
                status = paid[0] if (month < 10 or random.random() < 0.7) else paid[1]
                sales.append(dict(date=dt.date(2026, month, day), inv=f"INV-{inv}", rep=rep,
                                  cust=ctx.L(*random.choice(CUSTOMERS)), amt=amt, st=status))
                inv += 1
                total += amt
    sales.sort(key=lambda s: s["date"])
    sale_cols = [
        dict(k="date", h=("التاريخ", "Date"), w=12, fmt=FMT_DATE),
        dict(k="inv", h=("رقم الفاتورة", "Invoice no."), w=13),
        dict(k="rep", h=("المندوب", "Rep"), w=22, dv=R_NAMES),
        dict(k="cust", h=("العميل", "Customer"), w=22),
        dict(k="amt", h=("المبلغ (قبل الضريبة)", "Amount (excl. VAT)"), w=15, fmt=FMT_MONEY),
        dict(k="st", h=("حالة التحصيل", "Collection status"), w=13, dv=R_PAID, align="center"),
        dict(k="key", h=("السنة-الشهر", "Year-month"), w=11, fmt="0",
             f=lambda r, C: f'=IF($A{r}="","",YEAR($A{r})*100+MONTH($A{r}))'),
        dict(k="elig", h=("المبلغ المؤهل للعمولة", "Eligible amount"), w=15, fmt=FMT_MONEY,
             f=lambda r, C: f'=IF($A{r}="","",IF(OR({S["basis"]}={B_ALL},$F{r}={P_COLLECTED}),N($E{r}),0))'),
    ]
    build_table(sales_ws, ctx, ctx.L("سجل المبيعات", "Sales Log"), sale_cols, sales, N_SALES)
    s_rep, s_amt, s_key, s_elig = (rng(S_SALES, c, 5, N_SALES) for c in ("C", "E", "G", "H"))

    # ---------------- Monthly commission ----------------
    mon_cols_n = 10
    title_block(mon, ctx, ctx.L("العمولة الشهرية", "Monthly Commission"), mon_cols_n)
    mon.merge_cells("A3:J3")
    mon["A3"] = f'="{ctx.L("الفترة", "Period")}: "&{S["year"]}&"-"&TEXT({S["month"]},"00")&"   |   {ctx.L("أساس العمولة", "Basis")}: "&{S["basis"]}'
    mon["A3"].font = F(10, True, "0E7C7B")
    mon["A3"].alignment = Alignment(horizontal="center")
    heads = [ctx.L("المندوب", "Rep"), ctx.L("الهدف", "Target"), ctx.L("المبيعات", "Sales"),
             ctx.L("المؤهل للعمولة", "Eligible"), ctx.L("نسبة التحقيق", "Achievement"), ctx.L("نسبة العمولة", "Rate"),
             ctx.L("العمولة", "Commission"), ctx.L("المكافأة", "Bonus"), ctx.L("الإجمالي المستحق", "Total payable"),
             ctx.L("الترتيب", "Rank")]
    widths = [24, 13, 14, 14, 13, 11, 13, 11, 15, 9]
    fmts = [None, FMT_MONEY0, FMT_MONEY0, FMT_MONEY0, FMT_PCT, "0.0%", FMT_MONEY, FMT_MONEY0, FMT_MONEY, "0"]
    for j, (h, w) in enumerate(zip(heads, widths), 1):
        header_cell(mon.cell(4, j), h, calc=True)
        mon.column_dimensions[chr(64 + j)].width = w
    mon.row_dimensions[4].height = 30
    last = 4 + N_REPS
    for i in range(N_REPS):
        r = 5 + i
        rr = 5 + i
        vals = [
            f'=IF({q_(S_REPS)}$B${rr}="","",{q_(S_REPS)}$B${rr})',
            f'=IF($A{r}="","",N({q_(S_REPS)}$D${rr}))',
            f'=IF($A{r}="","",SUMIFS({s_amt},{s_rep},$A{r},{s_key},{KEY}))',
            f'=IF($A{r}="","",SUMIFS({s_elig},{s_rep},$A{r},{s_key},{KEY}))',
            f'=IF($A{r}="","",IF(B{r}>0,C{r}/B{r},0))',
            f'=IF($A{r}="","",INDEX({T_RATE},MATCH(E{r},{T_FROM},1)))',
            f'=IF($A{r}="","",D{r}*F{r})',
            f'=IF($A{r}="","",IF(AND(B{r}>0,E{r}>={S["thr"]}),{S["bonus"]},0))',
            f'=IF($A{r}="","",G{r}+H{r})',
            f'=IF($A{r}="","",RANK(I{r},$I$5:$I${last}))',
        ]
        for j, v in enumerate(vals, 1):
            c = mon.cell(r, j, v)
            c.font = F(10, j in (1, 9))
            c.border = BORDER
            c.number_format = fmts[j - 1] or "General"
            if i % 2:
                c.fill = fill("EEF3FA")
    tr = last + 1
    mon.cell(tr, 1, ctx.L("الإجمالي", "Total"))
    for j, col in enumerate("BCDEFGHI", 2):
        if col in "EF":
            continue
        mon.cell(tr, j, f"=SUM({col}5:{col}{last})")
    mon.cell(tr, 5, f"=IF(B{tr}>0,C{tr}/B{tr},0)")
    for j in range(1, 11):
        c = mon.cell(tr, j)
        c.font = F(11, True, "FFFFFF")
        c.fill = fill("1F3864")
        c.border = BORDER
        c.number_format = fmts[j - 1] or "General"
    pct_formatting(mon, f"E5:E{last}")
    databar(mon, f"I5:I{last}")
    mon.freeze_panes = "B5"
    lock(mon)

    # ---------------- Annual commission ----------------
    names = month_names(ctx)
    title_block(yr, ctx, ctx.L("العمولة السنوية لكل مندوب", "Annual Commission by Rep"), 15)
    yr.merge_cells("A3:O3")
    yr["A3"] = f'="{ctx.L("السنة", "Year")}: "&{S["year"]}&"   |   {ctx.L("تشمل العمولة + المكافأة", "Commission + bonus")}"'
    yr["A3"].font = F(10, True, "0E7C7B")
    yr["A3"].alignment = Alignment(horizontal="center")
    for j, h in enumerate([ctx.L("المندوب", "Rep"), ctx.L("الهدف", "Target")] + names + [ctx.L("الإجمالي", "Total")], 1):
        header_cell(yr.cell(4, j), h, calc=True)
    set_widths(yr, {"A": 24, "B": 12})
    for j in range(3, 16):
        yr.column_dimensions[chr(64 + j)].width = 11
    for i in range(N_REPS):
        r = 5 + i
        yr.cell(r, 1, f'={q_(S_MON)}A{r}')
        yr.cell(r, 2, f'={q_(S_MON)}B{r}')
        for m in range(1, 13):
            k = f"({S['year']}*100+{m})"
            sales_m = f"SUMIFS({s_amt},{s_rep},$A{r},{s_key},{k})"
            elig_m = f"SUMIFS({s_elig},{s_rep},$A{r},{s_key},{k})"
            ach = f"IF($B{r}>0,{sales_m}/$B{r},0)"
            f = (f'=IF($A{r}="","",{elig_m}*INDEX({T_RATE},MATCH({ach},{T_FROM},1))'
                 f'+IF(AND($B{r}>0,{ach}>={S["thr"]}),{S["bonus"]},0))')
            yr.cell(r, 2 + m, f)
        yr.cell(r, 15, f'=IF($A{r}="","",SUM(C{r}:N{r}))')
        for j in range(1, 16):
            c = yr.cell(r, j)
            c.font = F(10, j in (1, 15))
            c.border = BORDER
            c.number_format = FMT_MONEY0 if j > 1 else "General"
            if i % 2:
                c.fill = fill("EEF3FA")
    tr = 5 + N_REPS
    yr.cell(tr, 1, ctx.L("الإجمالي", "Total"))
    for j in range(2, 16):
        col = chr(64 + j)
        yr.cell(tr, j, f"=SUM({col}5:{col}{tr - 1})")
    for j in range(1, 16):
        c = yr.cell(tr, j)
        c.font = F(10, True, "FFFFFF")
        c.fill = fill("1F3864")
        c.border = BORDER
        c.number_format = FMT_MONEY0
    yr.freeze_panes = "C5"
    lock(yr)

    # ---------------- Dashboard ----------------
    CUR = S["currency"]
    title_block(dash, ctx, ctx.L("لوحة تحكم العمولات", "Commission Dashboard"), 12)
    set_widths(dash, {c: 13 for c in "ABCDEFGHIJKL"})
    dash.merge_cells("A3:L3")
    dash["A3"] = f'="{ctx.L("الشهر", "Month")}: "&{S["year"]}&"-"&TEXT({S["month"]},"00")'
    dash["A3"].font = F(10, True, "0E7C7B")
    dash["A3"].alignment = Alignment(horizontal="center")
    M = q_(S_MON)
    kpi(dash, 4, 1, f'="{ctx.L("مبيعات الشهر", "Month sales")} ("&{CUR}&")"', f"={M}C{tr}", FMT_MONEY0)
    kpi(dash, 4, 3, ctx.L("نسبة تحقيق الفريق", "Team achievement"), f"={M}E{tr}", FMT_PCT, "0E7C7B")
    kpi(dash, 4, 5, f'="{ctx.L("إجمالي العمولات", "Total commission")} ("&{CUR}&")"', f"={M}I{tr}", FMT_MONEY0, "2E7D32")
    kpi(dash, 4, 7, ctx.L("حققوا الهدف", "Reps on target"), f'=COUNTIF({M}$E$5:$E${last},">="&{S["thr"]})', FMT_QTY, "B8860B")
    kpi(dash, 4, 9, ctx.L("أفضل مندوب", "Top rep"),
        f'=IFERROR(INDEX({M}$A$5:$A${last},MATCH(1,{M}$J$5:$J${last},0)),"-")', "General", "8E44AD")
    kpi(dash, 4, 11, f'="{ctx.L("عمولات السنة", "Year commission")} ("&{CUR}&")"', f"={q_(S_YEAR)}O{tr}", FMT_MONEY0, "C00000")

    # rep table (first 10 reps) for chart
    NR = 10
    section(dash, 7, 1, ctx.L("المبيعات مقابل الهدف", "Sales vs target"), 4)
    rows = [[f"={M}A{5 + i}", f"={M}B{5 + i}", f"={M}C{5 + i}", f"={M}E{5 + i}"] for i in range(NR)]
    mini_table(dash, 8, 1, [ctx.L("المندوب", "Rep"), ctx.L("الهدف", "Target"), ctx.L("المبيعات", "Sales"),
                            ctx.L("التحقيق", "Achiev.")], rows, [None, FMT_MONEY0, FMT_MONEY0, FMT_PCT])
    pct_formatting(dash, f"D9:D{8 + NR}")
    dash.column_dimensions["A"].width = 22
    dash.add_chart(bar_chart(ctx.L("المبيعات مقابل الهدف", "Sales vs target"), dash, 1, [2, 3], 9, 8 + NR, 8,
                             width=17, height=7.5), "F7")

    # monthly trend
    section(dash, 21, 1, ctx.L("الاتجاه الشهري", "Monthly trend"), 4)
    mrows = []
    for m, name in enumerate(names, 1):
        k = f"({S['year']}*100+{m})"
        mrows.append([name, f"=SUMIFS({s_amt},{s_key},{k})", f"={q_(S_YEAR)}{chr(66 + m)}{tr}"])
    mini_table(dash, 22, 1, [ctx.L("الشهر", "Month"), ctx.L("المبيعات", "Sales"), ctx.L("العمولات", "Commission")],
               mrows, [None, FMT_MONEY0, FMT_MONEY0])
    dash.add_chart(line_chart(ctx.L("المبيعات الشهرية", "Monthly sales"), dash, 1, [2], 23, 34, 22, width=17, height=7.5), "F22")
    lock(dash)

    wb.active = 0
    return wb


def q_(s):
    from common import q
    return q(s)
