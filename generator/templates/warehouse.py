"""Multi-warehouse management: warehouses, bin locations, items, receipts/issues/transfers/adjustments,
balance per warehouse, stock count variance and dashboard."""
import datetime as dt
import random

from openpyxl.styles import Alignment
from openpyxl.utils import get_column_letter as gcl

from common import (BORDER, FMT_DATE, FMT_MONEY, FMT_MONEY0, FMT_PCT, FMT_QTY, Ctx, F, bar_chart,
                    build_table, cell_ref, databar, fill, header_cell, instructions_sheet, kpi, lists_sheet,
                    lock, mini_table, new_sheet, new_workbook, pct_formatting, q, rng, section, set_widths,
                    settings_sheet, status_formatting, title_block)
from i18n import common_settings, sheet

N_WH = 8
N_LOC = 300
N_ITEMS = 300
N_MOV = 2000
N_COUNT = 300

WAREHOUSES = [("WH-RUH", "المستودع الرئيسي - الرياض", "Main warehouse - Riyadh", "الرياض", "Riyadh", 20000),
              ("WH-JED", "مستودع جدة", "Jeddah warehouse", "جدة", "Jeddah", 12000),
              ("WH-DMM", "مستودع الدمام", "Dammam warehouse", "الدمام", "Dammam", 10000),
              ("WH-MED", "مستودع المدينة", "Madinah warehouse", "المدينة", "Madinah", 6000),
              ("WH-ABH", "مستودع أبها", "Abha warehouse", "أبها", "Abha", 5000),
              ("WH-RET", "مستودع المرتجعات", "Returns warehouse", "الرياض", "Riyadh", 3000)]
MANAGERS = [("فيصل", "Faisal"), ("ماجد", "Majed"), ("سلطان", "Sultan"), ("تركي", "Turki"), ("بندر", "Bandar"), ("نايف", "Naif")]
CATS = [("مواد بناء", "Building materials"), ("كهربائيات", "Electrical"), ("سباكة", "Plumbing"),
        ("دهانات", "Paints"), ("عدد وأدوات", "Tools"), ("مستلزمات سلامة", "Safety gear")]
UNITS = [("حبة", "Piece"), ("كرتون", "Carton"), ("كيس", "Bag"), ("لفة", "Roll"), ("جالون", "Gallon"), ("متر", "Meter")]
ITEMS = [("أسمنت 50كجم", "Cement 50kg", 0, 2, 16), ("حديد تسليح 12مم", "Rebar 12mm", 0, 0, 28),
         ("بلك 20سم", "Concrete block 20cm", 0, 0, 3), ("جبس بورد", "Gypsum board", 0, 0, 22),
         ("كيبل 2.5مم", "Cable 2.5mm", 1, 3, 95), ("مفتاح إنارة", "Light switch", 1, 0, 9),
         ("لمبة LED", "LED bulb", 1, 1, 48), ("قاطع كهربائي", "Circuit breaker", 1, 0, 35),
         ("ماسورة PVC 4", "PVC pipe 4in", 2, 5, 14), ("خلاط مغسلة", "Basin mixer", 2, 0, 120),
         ("سخان مياه 50ل", "Water heater 50L", 2, 0, 390), ("دهان داخلي", "Interior paint", 3, 4, 85),
         ("دهان خارجي", "Exterior paint", 3, 4, 110), ("فرشاة دهان", "Paint brush", 3, 1, 25),
         ("دريل كهربائي", "Power drill", 4, 0, 240), ("طقم مفكات", "Screwdriver set", 4, 0, 45),
         ("خوذة سلامة", "Safety helmet", 5, 0, 18), ("قفازات عمل", "Work gloves", 5, 1, 30),
         ("نظارة سلامة", "Safety glasses", 5, 0, 12), ("حذاء سلامة", "Safety shoes", 5, 0, 95)]


def build(lang):
    ctx = Ctx(lang)
    random.seed(44)
    wb = new_workbook()
    S_INS, S_SET, S_LST, S_DASH = (sheet(ctx, k) for k in ("ins", "set", "lst", "dash"))
    S_WH = ctx.L("المستودعات", "Warehouses")
    S_LOC = ctx.L("المواقع", "Locations")
    S_ITEMS = ctx.L("الأصناف", "Items")
    S_MOV = ctx.L("الحركات", "Transactions")
    S_BAL = ctx.L("الأرصدة", "Stock by Warehouse")
    S_CNT = ctx.L("الجرد", "Stock Count")

    title = ctx.L("نظام إدارة المستودعات", "Warehouse Management System")
    instructions_sheet(
        wb, ctx, S_INS, title,
        ctx.L("إدارة عدة مستودعات: استلام، صرف، تحويل بين المستودعات، جرد وتسويات، مع رصيد كل صنف في كل مستودع.",
              "Run multiple warehouses: receipts, issues, inter-warehouse transfers, stock counts and adjustments, with the balance of every item in every warehouse."),
        [ctx.L(f"في «المستودعات»: عرّف حتى {N_WH} مستودعات (الكود، الاسم، المدينة، المسؤول، السعة).",
               f"In «Warehouses»: define up to {N_WH} warehouses (code, name, city, manager, capacity)."),
         ctx.L("في «المواقع» (اختياري): عرّف الممرات والرفوف وخصّص لكل صنف موقعه.",
               "In «Locations» (optional): define aisles/racks/levels and assign items to bins."),
         ctx.L("في «الأصناف»: أضف الأصناف مع التكلفة والحد الأدنى للمخزون.",
               "In «Items»: add items with unit cost and minimum stock level."),
         ctx.L("في «الحركات»: استلام = اختر «إلى مستودع». صرف = اختر «من مستودع». تحويل = اختر الاثنين. تسوية جرد = «إلى مستودع» مع كمية موجبة (زيادة) أو سالبة (عجز).",
               "In «Transactions»: Receipt = choose «To warehouse». Issue = choose «From warehouse». Transfer = choose both. Adjustment = «To warehouse» with a positive (gain) or negative (loss) quantity."),
         ctx.L("عمود «التحقق» ينبّهك إن كانت الحركة ناقصة أو خاطئة.",
               "The «Check» column warns you when a transaction is incomplete or inconsistent."),
         ctx.L("«الأرصدة» تعرض رصيد كل صنف في كل مستودع تلقائياً، و«الجرد» يقارن العدّ الفعلي بالرصيد الدفتري ويحسب الفروقات — سجّل الفرق كحركة «تسوية جرد».",
               "«Stock by Warehouse» shows every balance automatically; «Stock Count» compares physical counts to book stock — post the variance as an «Adjustment»."),
         ctx.L("«لوحة التحكم» تعرض القيمة ونسبة الإشغال والحركة لكل مستودع للشهر المختار في الإعدادات.",
               "The «Dashboard» shows value, occupancy and activity per warehouse for the month chosen in Settings.")],
        [(S_DASH, ctx.L("مؤشرات ورسوم بيانية.", "KPIs and charts.")),
         (S_BAL, ctx.L("مصفوفة الرصيد: صنف × مستودع.", "Balance matrix: item × warehouse.")),
         (S_MOV, ctx.L(f"سجل الحركات (حتى {N_MOV} حركة).", f"Transaction log (up to {N_MOV}).")),
         (S_CNT, ctx.L("أوراق الجرد الفعلي والفروقات.", "Physical count sheets and variances.")),
         (S_ITEMS, ctx.L(f"الأصناف (حتى {N_ITEMS} صنف).", f"Items (up to {N_ITEMS}).")),
         (S_WH, ctx.L("بيانات المستودعات وسعتها.", "Warehouses and capacity.")),
         (S_LOC, ctx.L("مواقع التخزين (ممر/رف/مستوى).", "Bin locations (aisle/rack/level).")),
         (S_LST, ctx.L("القوائم المنسدلة.", "Drop-down lists.")),
         (S_SET, ctx.L("الإعدادات العامة.", "General settings."))])

    dash = new_sheet(wb, ctx, S_DASH, tab_color="C00000")
    bal = new_sheet(wb, ctx, S_BAL, tab_color="0E7C7B")
    mov_ws = new_sheet(wb, ctx, S_MOV)
    cnt_ws = new_sheet(wb, ctx, S_CNT)
    items_ws = new_sheet(wb, ctx, S_ITEMS)
    wh_ws = new_sheet(wb, ctx, S_WH)
    loc_ws = new_sheet(wb, ctx, S_LOC)
    types = [ctx.L("استلام", "Receipt"), ctx.L("صرف", "Issue"), ctx.L("تحويل", "Transfer"), ctx.L("تسوية جرد", "Adjustment")]
    status = [ctx.L("متوفر", "OK"), ctx.L("أقل من الحد الأدنى", "Below minimum"), ctx.L("نفد", "Out of stock")]
    _, (R_CAT, R_UNIT, R_TYPE, R_STAT) = lists_sheet(wb, ctx, S_LST, [
        (("الفئات", "Categories"), [ctx.L(*c) for c in CATS]),
        (("الوحدات", "Units"), [ctx.L(*u) for u in UNITS]),
        (("نوع الحركة", "Transaction type"), types),
        (("الحالة", "Status"), status),
    ])
    T = [cell_ref(S_LST, "C", 2 + i) for i in range(4)]
    ST = [cell_ref(S_LST, "D", 2 + i) for i in range(3)]
    settings_sheet(wb, ctx, S_SET, common_settings(ctx, "شركتك للتجارة", "Your Company Ltd.") + [
        ("year", ("السنة", "Year"), 2026, "0", ("سنة مؤشرات الحركة في لوحة التحكم", "Year for activity figures on the dashboard"), None),
        ("month", ("الشهر (1-12)", "Month (1-12)"), 11, "0", ("شهر مؤشرات الحركة في لوحة التحكم", "Month for activity figures on the dashboard"),
         '"1,2,3,4,5,6,7,8,9,10,11,12"'),
    ])
    S = ctx.settings

    # ---------------- Warehouses ----------------
    wh_cols = [
        dict(k="code", h=("كود المستودع", "Warehouse code"), w=14),
        dict(k="name", h=("اسم المستودع", "Warehouse name"), w=28),
        dict(k="city", h=("المدينة", "City"), w=14),
        dict(k="mgr", h=("المسؤول", "Manager"), w=14),
        dict(k="cap", h=("السعة (وحدات)", "Capacity (units)"), w=15, fmt=FMT_QTY),
    ]
    whs = [dict(code=c, name=ctx.L(a, e), city=ctx.L(ca, ce), mgr=ctx.L(*MANAGERS[i]), cap=cap)
           for i, (c, a, e, ca, ce, cap) in enumerate(WAREHOUSES)]
    build_table(wh_ws, ctx, ctx.L("المستودعات", "Warehouses"), wh_cols, whs, N_WH)
    W_CODE = rng(S_WH, "A", 5, N_WH)

    # ---------------- Items ----------------
    item_cols = [
        dict(k="code", h=("كود الصنف", "Item code"), w=12),
        dict(k="name", h=("اسم الصنف", "Item name"), w=24),
        dict(k="cat", h=("الفئة", "Category"), w=17, dv=R_CAT),
        dict(k="unit", h=("الوحدة", "Unit"), w=10, dv=R_UNIT),
        dict(k="cost", h=("سعر التكلفة", "Unit cost"), w=12, fmt=FMT_MONEY),
        dict(k="min", h=("الحد الأدنى", "Min. level"), w=11, fmt=FMT_QTY),
        dict(k="qty", h=("الرصيد الإجمالي", "Total stock"), w=13, fmt=FMT_QTY,
             f=lambda r, C: f'=IF($A{r}="","",{q(S_BAL)}$K${r})'),
        dict(k="val", h=("القيمة", "Value"), w=14, fmt=FMT_MONEY,
             f=lambda r, C: f'=IF($A{r}="","",G{r}*N(E{r}))'),
        dict(k="st", h=("الحالة", "Status"), w=16, align="center",
             f=lambda r, C: f'=IF($A{r}="","",IF(G{r}<=0,{ST[2]},IF(G{r}<N(F{r}),{ST[1]},{ST[0]})))'),
    ]
    items = [dict(code=f"SKU-{i:03d}", name=ctx.L(a, e), cat=ctx.L(*CATS[c]), unit=ctx.L(*UNITS[u]), cost=cost,
                  min=random.choice([100, 150, 250, 400, 600]))
             for i, (a, e, c, u, cost) in enumerate(ITEMS, 1)]
    build_table(items_ws, ctx, ctx.L("الأصناف", "Items"), item_cols, items, N_ITEMS)
    status_formatting(items_ws, f"I5:I{4 + N_ITEMS}", *ST)
    I_CODE = rng(S_ITEMS, "A", 5, N_ITEMS)
    I_NAME = rng(S_ITEMS, "B", 5, N_ITEMS)

    # ---------------- Locations ----------------
    loc_cols = [
        dict(k="loc", h=("كود الموقع", "Location code"), w=16),
        dict(k="wh", h=("المستودع", "Warehouse"), w=13, dv=W_CODE),
        dict(k="aisle", h=("الممر", "Aisle"), w=9, align="center"),
        dict(k="rack", h=("الرف", "Rack"), w=9, align="center"),
        dict(k="lvl", h=("المستوى", "Level"), w=9, align="center"),
        dict(k="item", h=("الصنف المخصص", "Assigned item"), w=13, dv=I_CODE),
        dict(k="iname", h=("اسم الصنف", "Item name"), w=24,
             f=lambda r, C: f'=IF($F{r}="","",IFERROR(INDEX({I_NAME},MATCH($F{r},{I_CODE},0)),"⚠"))'),
        dict(k="note", h=("ملاحظات", "Notes"), w=20),
    ]
    locs = []
    for i, it in enumerate(items):
        wh = WAREHOUSES[i % 3][0]
        a, rk, lv = 1 + i // 6, 1 + (i % 6) // 2, 1 + i % 2
        locs.append(dict(loc=f"{wh[3:]}-A{a:02d}-R{rk}-L{lv}", wh=wh, aisle=f"A{a:02d}", rack=f"R{rk}", lvl=f"L{lv}",
                         item=it["code"]))
    build_table(loc_ws, ctx, ctx.L("مواقع التخزين", "Bin Locations"), loc_cols, locs, N_LOC)
    L_CODE = rng(S_LOC, "A", 5, N_LOC)

    # ---------------- Transactions ----------------
    stock = {(it["code"], w[0]): 0 for it in items for w in WAREHOUSES}
    movs = []
    doc = {0: 1000, 1: 5000, 2: 8000, 3: 9000}
    d = dt.date(2026, 1, 4)
    main = [w[0] for w in WAREHOUSES[:5]]
    loc_of = {l["item"]: l["loc"] for l in locs}

    def add(t, code, qty, frm="", to=""):
        doc[t] += 1
        pre = ["GRN", "GIN", "TRF", "ADJ"][t]
        movs.append(dict(date=d, doc=f"{pre}-{doc[t]}", type=types[t], item=code, qty=qty, frm=frm or None,
                         to=to or None, loc=loc_of.get(code) if t == 0 else None))

    for it in items:  # opening receipts
        add(0, it["code"], random.choice([200, 300, 400, 500]), to="WH-RUH")
        stock[(it["code"], "WH-RUH")] += movs[-1]["qty"]
    while d < dt.date(2026, 11, 18):
        d += dt.timedelta(days=random.choice([1, 1, 2]))
        code = random.choice(items)["code"]
        p = random.random()
        if p < 0.25:
            w = random.choice(main)
            qn = random.choice([50, 100, 150])
            add(0, code, qn, to=w)
            stock[(code, w)] += qn
        elif p < 0.40:
            dest = random.choice(main[1:])
            qn = min(stock[(code, "WH-RUH")], random.choice([30, 50, 80]))
            if qn > 0:
                add(2, code, qn, frm="WH-RUH", to=dest)
                stock[(code, "WH-RUH")] -= qn
                stock[(code, dest)] += qn
        elif p < 0.97:
            w = random.choice(main)
            qn = min(stock[(code, w)], random.randint(5, 40))
            if qn > 0:
                add(1, code, qn, frm=w)
                stock[(code, w)] -= qn
        else:
            w = random.choice(main)
            if stock[(code, w)] > 5:
                add(3, code, random.choice([-3, -2, -1, 2]), to=w)
                stock[(code, w)] += movs[-1]["qty"]
    # returns warehouse gets a few returns
    for it in items[:6]:
        add(0, it["code"], random.randint(2, 9), to="WH-RET")
        stock[(it["code"], "WH-RET")] += movs[-1]["qty"]
    movs.sort(key=lambda m: m["date"])

    def check(r, C):
        rc, iss, tr, adj = T
        bad = ctx.L("⚠ ", "⚠ ")
        msg_to = ctx.L("حدد «إلى مستودع»", "Set «To warehouse»")
        msg_from = ctx.L("حدد «من مستودع»", "Set «From warehouse»")
        msg_both = ctx.L("حدد مستودعين مختلفين", "Set two different warehouses")
        msg_extra = ctx.L("احذف المستودع الزائد", "Remove the extra warehouse")
        msg_wh = ctx.L("كود مستودع غير معروف", "Unknown warehouse code")
        msg_item = ctx.L("كود صنف غير معروف", "Unknown item code")
        msg_qty = ctx.L("الكمية يجب أن تكون موجبة", "Quantity must be positive")
        return (f'=IF($D{r}="","",'
                f'IF(ISNA(MATCH($D{r},{I_CODE},0)),"{bad}{msg_item}",'
                f'IF(OR(AND($G{r}<>"",ISNA(MATCH($G{r},{W_CODE},0))),AND($H{r}<>"",ISNA(MATCH($H{r},{W_CODE},0)))),"{bad}{msg_wh}",'
                f'IF(AND($C{r}<>{adj},N($F{r})<=0),"{bad}{msg_qty}",'
                f'IF(AND($C{r}={rc},$H{r}=""),"{bad}{msg_to}",IF(AND($C{r}={rc},$G{r}<>""),"{bad}{msg_extra}",'
                f'IF(AND($C{r}={iss},$G{r}=""),"{bad}{msg_from}",IF(AND($C{r}={iss},$H{r}<>""),"{bad}{msg_extra}",'
                f'IF(AND($C{r}={tr},OR($G{r}="",$H{r}="",$G{r}=$H{r})),"{bad}{msg_both}",'
                f'IF(AND($C{r}={adj},$H{r}=""),"{bad}{msg_to}",IF(AND($C{r}={adj},$G{r}<>""),"{bad}{msg_extra}","✓")))))))))))')

    mov_cols = [
        dict(k="date", h=("التاريخ", "Date"), w=12, fmt=FMT_DATE),
        dict(k="doc", h=("رقم المستند", "Document no."), w=12),
        dict(k="type", h=("نوع الحركة", "Type"), w=12, dv=R_TYPE, align="center"),
        dict(k="item", h=("كود الصنف", "Item code"), w=11, dv=I_CODE),
        dict(k="iname", h=("اسم الصنف", "Item name"), w=22,
             f=lambda r, C: f'=IF($D{r}="","",IFERROR(INDEX({I_NAME},MATCH($D{r},{I_CODE},0)),"⚠"))'),
        dict(k="qty", h=("الكمية", "Quantity"), w=9, fmt=FMT_QTY),
        dict(k="frm", h=("من مستودع", "From warehouse"), w=12, dv=W_CODE, align="center"),
        dict(k="to", h=("إلى مستودع", "To warehouse"), w=12, dv=W_CODE, align="center"),
        dict(k="loc", h=("الموقع", "Location"), w=18, dv=L_CODE),
        dict(k="note", h=("ملاحظات", "Notes"), w=18),
        dict(k="chk", h=("التحقق", "Check"), w=26, f=check),
    ]
    build_table(mov_ws, ctx, ctx.L("حركات المستودعات", "Warehouse Transactions"), mov_cols, movs, N_MOV)
    from openpyxl.formatting.rule import FormulaRule
    from common import RED_BG, RED_FG, GRN_FG, FONT
    from openpyxl.styles import Font
    mov_ws.conditional_formatting.add(f"K5:K{4 + N_MOV}", FormulaRule(formula=['LEFT(K5,1)="⚠"'], fill=fill(RED_BG),
                                      font=Font(name=FONT, color=RED_FG, bold=True)))
    mov_ws.conditional_formatting.add(f"K5:K{4 + N_MOV}", FormulaRule(formula=['K5="✓"'], font=Font(name=FONT, color=GRN_FG, bold=True)))
    m_item, m_qty, m_from, m_to, m_date, m_chk = (rng(S_MOV, c, 5, N_MOV) for c in "DFGHAK")

    # ---------------- Balance matrix ----------------
    title_block(bal, ctx, ctx.L("رصيد الأصناف في كل مستودع", "Stock by Item and Warehouse"), 13)
    bal.merge_cells("A3:M3")
    bal["A3"] = ctx.L("يُحسب تلقائياً من الحركات: الوارد إلى المستودع − الصادر منه", "Calculated from transactions: quantity into the warehouse − quantity out of it")
    bal["A3"].font = F(9, False, "595959", italic=True)
    bal["A3"].alignment = Alignment(horizontal="center")
    header_cell(bal.cell(4, 1), ctx.L("كود الصنف", "Item code"), True)
    header_cell(bal.cell(4, 2), ctx.L("اسم الصنف", "Item name"), True)
    for j in range(N_WH):
        header_cell(bal.cell(4, 3 + j), f'=IF({q(S_WH)}$A${5 + j}="","",{q(S_WH)}$A${5 + j})', True)
    header_cell(bal.cell(4, 11), ctx.L("الإجمالي", "Total"), True)
    header_cell(bal.cell(4, 12), ctx.L("سعر التكلفة", "Unit cost"), True)
    header_cell(bal.cell(4, 13), ctx.L("القيمة", "Value"), True)
    set_widths(bal, dict(A=12, B=24, K=12, L=12, M=14))
    for j in range(N_WH):
        bal.column_dimensions[gcl(3 + j)].width = 10
    IT = q(S_ITEMS)
    for i in range(N_ITEMS):
        r = 5 + i
        bal.cell(r, 1, f'=IF({IT}$A${r}="","",{IT}$A${r})')
        bal.cell(r, 2, f'=IF($A{r}="","",{IT}$B${r})')
        for j in range(N_WH):
            col = gcl(3 + j)
            bal.cell(r, 3 + j, f'=IF(OR($A{r}="",{col}$4=""),0,SUMIFS({m_qty},{m_item},$A{r},{m_to},{col}$4)'
                               f'-SUMIFS({m_qty},{m_item},$A{r},{m_from},{col}$4))')
        bal.cell(r, 11, f"=SUM(C{r}:J{r})")
        bal.cell(r, 12, f'=IF($A{r}="",0,N({IT}$E${r}))')
        bal.cell(r, 13, f"=K{r}*L{r}")
        for j in range(1, 14):
            c = bal.cell(r, j)
            c.font = F(10, j in (1, 11))
            c.border = BORDER
            c.number_format = FMT_MONEY if j in (12, 13) else (FMT_QTY if j > 2 else "General")
            if i % 2:
                c.fill = fill("EEF3FA")
    lastb = 4 + N_ITEMS
    from openpyxl.formatting.rule import CellIsRule
    bal.conditional_formatting.add(f"C5:J{lastb}", CellIsRule(operator="lessThan", formula=["0"], fill=fill(RED_BG),
                                   font=Font(name=FONT, color=RED_FG, bold=True)))
    bal.freeze_panes = "C5"
    bal.auto_filter.ref = f"A4:M{lastb}"
    lock(bal)

    # ---------------- Stock count ----------------
    I_COST = rng(S_ITEMS, "E", 5, N_ITEMS)
    cnt_cols = [
        dict(k="date", h=("تاريخ الجرد", "Count date"), w=12, fmt=FMT_DATE),
        dict(k="wh", h=("المستودع", "Warehouse"), w=12, dv=W_CODE, align="center"),
        dict(k="item", h=("كود الصنف", "Item code"), w=12, dv=I_CODE),
        dict(k="iname", h=("اسم الصنف", "Item name"), w=22,
             f=lambda r, C: f'=IF($C{r}="","",IFERROR(INDEX({I_NAME},MATCH($C{r},{I_CODE},0)),"⚠"))'),
        dict(k="sys", h=("الرصيد الدفتري حتى تاريخ الجرد", "Book stock at count date"), w=16, fmt=FMT_QTY,
             f=lambda r, C: (f'=IF(OR($B{r}="",$C{r}=""),"",'
                             f'SUMIFS({m_qty},{m_item},$C{r},{m_to},$B{r},{m_date},"<="&N($A{r}))'
                             f'-SUMIFS({m_qty},{m_item},$C{r},{m_from},$B{r},{m_date},"<="&N($A{r})))')),
        dict(k="cnt", h=("الكمية الفعلية", "Counted qty"), w=13, fmt=FMT_QTY),
        dict(k="var", h=("الفرق", "Variance"), w=11, fmt=FMT_QTY,
             f=lambda r, C: f'=IF(OR($F{r}="",$E{r}=""),"",$F{r}-$E{r})'),
        dict(k="vval", h=("قيمة الفرق", "Variance value"), w=14, fmt=FMT_MONEY,
             f=lambda r, C: f'=IF($G{r}="","",$G{r}*IFERROR(INDEX({I_COST},MATCH($C{r},{I_CODE},0)),0))'),
        dict(k="by", h=("القائم بالجرد", "Counted by"), w=14),
    ]
    count_date = dt.date(2026, 11, 17)
    counts = []
    for it in items[:8]:
        code = it["code"]
        book = sum((m["qty"] if m["to"] == "WH-RUH" else 0) - (m["qty"] if m["frm"] == "WH-RUH" else 0)
                   for m in movs if m["item"] == code and m["date"] <= count_date)
        counts.append(dict(date=count_date, wh="WH-RUH", item=code, cnt=max(0, book + random.choice([0, 0, 0, -1, -2, 1])),
                           by=ctx.L(*MANAGERS[0])))
    build_table(cnt_ws, ctx, ctx.L("الجرد الفعلي والفروقات", "Physical Count & Variances"), cnt_cols, counts, N_COUNT)
    cnt_ws.conditional_formatting.add(f"G5:G{4 + N_COUNT}", CellIsRule(operator="lessThan", formula=["0"], fill=fill(RED_BG),
                                      font=Font(name=FONT, color=RED_FG, bold=True)))
    cnt_ws.conditional_formatting.add(f"G5:G{4 + N_COUNT}", CellIsRule(operator="greaterThan", formula=["0"],
                                      fill=fill("D4EDDA"), font=Font(name=FONT, color=GRN_FG, bold=True)))

    # ---------------- Dashboard ----------------
    CUR = S["currency"]
    title_block(dash, ctx, ctx.L("لوحة تحكم المستودعات", "Warehouse Dashboard"), 12)
    set_widths(dash, {c: 13 for c in "ABCDEFGHIJKL"})
    dash.column_dimensions["B"].width = 26
    dash.merge_cells("A3:L3")
    dash["A3"] = f'="{ctx.L("شهر الحركة", "Activity month")}: "&{S["year"]}&"-"&TEXT({S["month"]},"00")'
    dash["A3"].font = F(10, True, "0E7C7B")
    dash["A3"].alignment = Alignment(horizontal="center")
    BAL = q(S_BAL)
    ITS = rng(S_ITEMS, "I", 5, N_ITEMS)
    start = f"DATE({S['year']},{S['month']},1)"
    end = f"DATE({S['year']},{S['month']}+1,1)"
    kpi(dash, 4, 1, ctx.L("عدد الأصناف", "Items (SKUs)"), f"=COUNTA({I_CODE})", FMT_QTY)
    kpi(dash, 4, 3, ctx.L("إجمالي الكميات", "Total units"), f"=SUM({BAL}$K$5:$K${lastb})", FMT_QTY, "0E7C7B")
    kpi(dash, 4, 5, f'="{ctx.L("قيمة المخزون", "Stock value")} ("&{CUR}&")"', f"=SUM({BAL}$M$5:$M${lastb})", FMT_MONEY0, "2E7D32")
    kpi(dash, 4, 7, ctx.L("أقل من الحد الأدنى", "Below minimum"), f"=COUNTIF({ITS},{ST[1]})+COUNTIF({ITS},{ST[2]})", FMT_QTY, "B8860B")
    kpi(dash, 4, 9, ctx.L("حركات الشهر", "Transactions this month"),
        f'=COUNTIFS({m_date},">="&{start},{m_date},"<"&{end})', FMT_QTY, "8E44AD")
    kpi(dash, 4, 11, ctx.L("حركات بها أخطاء", "Transactions with errors"), f'=COUNTIF({m_chk},"⚠*")', FMT_QTY, "C00000")

    section(dash, 7, 1, ctx.L("ملخص المستودعات", "Warehouse summary"), 8)
    rows = []
    for j in range(N_WH):
        r = 9 + j
        col = gcl(3 + j)
        w = f"{q(S_WH)}$A${5 + j}"
        rows.append([f'=IF({w}="","",{w})', f'=IF(A{r}="","",{q(S_WH)}$B${5 + j})',
                     f"=SUM({BAL}${col}$5:${col}${lastb})",
                     f"=SUMPRODUCT({BAL}${col}$5:${col}${lastb},{BAL}$L$5:$L${lastb})",
                     f'=IF(A{r}="",0,N({q(S_WH)}$E${5 + j}))',
                     f'=IF(E{r}>0,C{r}/E{r},0)',
                     f'=IF(A{r}="",0,COUNTIFS({m_to},A{r},{m_date},">="&{start},{m_date},"<"&{end}))',
                     f'=IF(A{r}="",0,COUNTIFS({m_from},A{r},{m_date},">="&{start},{m_date},"<"&{end}))'])
    mini_table(dash, 8, 1, [ctx.L("الكود", "Code"), ctx.L("المستودع", "Warehouse"), ctx.L("الكمية", "Units"),
                            ctx.L("القيمة", "Value"), ctx.L("السعة", "Capacity"), ctx.L("الإشغال", "Occupancy"),
                            ctx.L("حركات داخلة", "In (month)"), ctx.L("حركات خارجة", "Out (month)")],
               rows, [None, None, FMT_QTY, FMT_MONEY0, FMT_QTY, FMT_PCT, FMT_QTY, FMT_QTY])
    last = 8 + N_WH
    # occupancy: green < 70%, amber 70-90%, red > 90%
    dash.conditional_formatting.add(f"F9:F{last}", CellIsRule(operator="greaterThan", formula=["0.9"], fill=fill(RED_BG),
                                    font=Font(name=FONT, color=RED_FG, bold=True)))
    dash.conditional_formatting.add(f"F9:F{last}", CellIsRule(operator="between", formula=["0.7", "0.9"], fill=fill("FFF3CD"),
                                    font=Font(name=FONT, color="7F6000", bold=True)))
    databar(dash, f"D9:D{last}")
    tr = last + 1
    dash.cell(tr, 1, ctx.L("الإجمالي", "Total"))
    for j, col in enumerate("CDE", 3):
        dash.cell(tr, j, f"=SUM({col}9:{col}{last})")
    dash.cell(tr, 6, f"=IF(E{tr}>0,C{tr}/E{tr},0)")
    dash.cell(tr, 7, f"=SUM(G9:G{last})")
    dash.cell(tr, 8, f"=SUM(H9:H{last})")
    for j, fm in enumerate([None, None, FMT_QTY, FMT_MONEY0, FMT_QTY, FMT_PCT, FMT_QTY, FMT_QTY], 1):
        c = dash.cell(tr, j)
        c.font = F(10, True, "FFFFFF")
        c.fill = fill("1F3864")
        c.border = BORDER
        if fm:
            c.number_format = fm
    dash.add_chart(bar_chart(ctx.L("قيمة المخزون حسب المستودع", "Stock value by warehouse"), dash, 1, [4], 9, last, 8,
                             legend=False, width=14, height=7.5), "A20")
    dash.add_chart(bar_chart(ctx.L("نسبة الإشغال", "Occupancy"), dash, 1, [6], 9, last, 8,
                             legend=False, width=14, height=7.5), "F20")

    # status split
    section(dash, 36, 1, ctx.L("حالة الأصناف", "Item status"), 3)
    mini_table(dash, 37, 1, [ctx.L("الحالة", "Status"), ctx.L("العدد", "Count")],
               [[f"={s}", f"=COUNTIF({ITS},{s})"] for s in ST], [None, FMT_QTY])
    status_formatting(dash, "A38:A40", *ST)
    lock(dash)

    wb.active = 0
    return wb
