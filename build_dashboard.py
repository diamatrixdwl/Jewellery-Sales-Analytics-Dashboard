"""Builds Jewellery_Sales_Analytics_Dashboard.xlsx (sample data, formula-driven).
Run:  python build_dashboard.py
"""
import random, math, datetime as dt, os
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.formatting.rule import ColorScaleRule, DataBarRule, CellIsRule
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.chart import BarChart, LineChart, DoughnutChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.comments import Comment
from openpyxl.utils import get_column_letter as CL

OUT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "Jewellery_Sales_Analytics_Dashboard.xlsx")
random.seed(42)

# ---------------------------------------------------------------- sample data
OUTLETS = ["Gulshan", "Banani", "Dhanmondi", "Uttara", "Bashundhara", "Chattogram"]
OUT_W = [.24, .17, .18, .15, .14, .12]
STAFF = {"Gulshan": ["Rafi Ahmed", "Nusrat Jahan"], "Banani": ["Tanvir Hasan", "Sadia Islam"],
         "Dhanmondi": ["Imran Kabir", "Farhana Akter"], "Uttara": ["Arif Hossain", "Mitu Rahman"],
         "Bashundhara": ["Shakil Khan", "Jannat Ara"], "Chattogram": ["Rakib Chowdhury", "Tania Sultana"]}
CATS = {"Ring": (.27, 45000, "RG"), "Earring": (.19, 60000, "ER"), "Pendant": (.14, 40000, "PD"),
        "Necklace": (.10, 220000, "NK"), "Bracelet": (.09, 90000, "BR"), "Bangle": (.08, 130000, "BG"),
        "Nose Pin": (.13, 12000, "NP")}
METALS = {"22K Gold": (.34, 1.0), "18K Gold": (.26, .9), "White Gold": (.18, 1.0), "Rose Gold": (.14, .95), "Platinum": (.08, 1.6)}
STONES = {"Diamond": (.55, 1.8, .58), "Plain Gold": (.35, 1.0, .84), "Gemstone": (.10, 1.3, .68)}  # share, price mult, cost ratio
CHANNELS = {"Showroom": .78, "Online": .12, "Fair / Exhibition": .10}
PAY = {"Card": .34, "Cash": .30, "MFS (bKash/Nagad)": .14, "Bank Transfer": .12, "EMI": .10}
SEASON = {1: 1.25, 2: 1.10, 3: 1.30, 4: 1.40, 5: .80, 6: 1.10, 7: .70, 8: .80, 9: .90, 10: 1.0, 11: 1.15, 12: 1.55}
WDAY = {0: .85, 1: .85, 2: .9, 3: 1.0, 4: 1.45, 5: 1.35, 6: .9}  # Mon..Sun (Fri/Sat busy)
DESIGNS = {c: [f"{p}-{100 + i * 7}" for i in range(6)] for c, (_, _, p) in CATS.items()}
DESIGN_POP = [.30, .22, .17, .13, .10, .08]

def pick(d):
    keys = list(d); w = [v[0] if isinstance(v, tuple) else v for v in d.values()]
    return random.choices(keys, w)[0]

def poisson(lam):
    L, k, p = math.exp(-lam), 0, 1.0
    while True:
        p *= random.random()
        if p < L: return k
        k += 1

rows = []
day = dt.date(2024, 1, 1)
n = 0
while day <= dt.date(2025, 12, 31):
    growth = 1.0 if day.year == 2024 else 1.13
    lam = 4.6 * SEASON[day.month] * WDAY[day.weekday()] * growth
    for _ in range(poisson(lam)):
        n += 1
        cat = pick(CATS); metal = pick(METALS); stone = pick(STONES)
        if cat == "Nose Pin" and stone == "Gemstone": stone = "Diamond"
        base = CATS[cat][1] * METALS[metal][1] * STONES[stone][1]
        price = round(base * math.exp(random.gauss(0, .42)) * (1.06 if day.year == 2025 else 1) / 100) * 100
        qty = 2 if (cat in ("Bangle", "Earring") and random.random() < .12) else 1
        channel = pick(CHANNELS)
        disc = random.choices([0, .03, .05, .08, .10, .15], [.38, .18, .2, .1, .09, .05])[0]
        if channel == "Fair / Exhibition": disc = max(disc, .08)
        net = price * qty * (1 - disc)
        cost = round(net * STONES[stone][2] * random.uniform(.93, 1.07) / (1 - disc * .6))
        cost = min(cost, round(net * .97))
        outlet = random.choices(OUTLETS, OUT_W)[0]
        rate = 14500 if day.year == 2025 else 12800
        gold_g = round(price * qty * (.82 if stone == "Plain Gold" else .28) / rate, 2)
        ct = round(max(.05, price * qty * .45 / 95000), 2) if stone == "Diamond" else 0
        rows.append([
            f"INV-{str(day.year)[2:]}-{n:05d}", day, outlet, channel, cat,
            random.choices(DESIGNS[cat], DESIGN_POP)[0], metal, stone, ct, gold_g, qty, price, disc, cost,
            random.choice(STAFF[outlet]), "Repeat" if random.random() < .38 else "New", pick(PAY)])
    day += dt.timedelta(days=1)
N = len(rows); LAST = N + 1

# ---------------------------------------------------------------- styles
NAVY, NAVY2, GOLD, GOLD_L, CREAM, GREY, WHITE = "0F1B33", "1C2C4F", "C9A227", "F3E6B8", "FBF8EF", "6B7280", "FFFFFF"
F = "Arial"
def font(sz=10, b=False, c="1F2937", i=False): return Font(name=F, size=sz, bold=b, color=c, italic=i)
def fill(c): return PatternFill("solid", fgColor=c)
thin = Side(style="thin", color="D9D3C1")
box = Border(left=thin, right=thin, top=thin, bottom=thin)
center = Alignment(horizontal="center", vertical="center", wrap_text=True)
left = Alignment(horizontal="left", vertical="center", wrap_text=True)
TK = '"Tk "#,##0;("Tk "#,##0);"-"'
TKM = '"Tk "0.00,,"M";("Tk "0.00,,"M");"-"'
PCT = '0.0%;(0.0%);"-"'
NUM = '#,##0;(#,##0);"-"'

wb = Workbook()
dash = wb.active; dash.title = "Dashboard"
an = wb.create_sheet("Analysis")
data = wb.create_sheet("Data")
tg = wb.create_sheet("Targets")
ls = wb.create_sheet("Lists")
notes = wb.create_sheet("Read Me")

# ---------------------------------------------------------------- Lists
MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
DAYS = ["Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun"]
BANDS = [(0, "Under 25K"), (25000, "25K-50K"), (50000, "50K-100K"), (100000, "100K-200K"), (200000, "200K-500K"), (500000, "500K+")]
ls["A1"], ls["B1"] = "Band From (Tk)", "Price Band"
for i, (lo, lab) in enumerate(BANDS, 2):
    ls.cell(i, 1, lo).font = font(c="0000FF"); ls.cell(i, 2, lab)
ls["D1"] = "Year"; ls["E1"] = "Outlet"; ls["F1"] = "Channel"; ls["G1"] = "Category"
for i, v in enumerate(["All", "2024", "2025"], 2): ls.cell(i, 4, v)
for i, v in enumerate(["All"] + OUTLETS, 2): ls.cell(i, 5, v)
for i, v in enumerate(["All"] + list(CHANNELS), 2): ls.cell(i, 6, v)
for i, v in enumerate(["All"] + list(CATS), 2): ls.cell(i, 7, v)
for c in "ABDEFG": ls[f"{c}1"].font = font(b=True, c=WHITE); ls[f"{c}1"].fill = fill(NAVY)
for c, w in zip("ABCDEFG", [16, 14, 3, 10, 14, 18, 12]): ls.column_dimensions[c].width = w
ls["A9"] = "Blue numbers are editable assumptions (price band lower limits)."; ls["A9"].font = font(9, i=True, c=GREY)

# ---------------------------------------------------------------- Data sheet
HEAD = ["Invoice No", "Date", "Year", "Month", "Quarter", "Weekday", "Outlet", "Channel", "Category", "Design Code",
        "Metal", "Stone", "Diamond Ct", "Gold Wt (g)", "Qty", "Unit Price (Tk)", "Gross Amount (Tk)", "Discount %",
        "Net Sales (Tk)", "Cost (Tk)", "Gross Profit (Tk)", "GP Margin %", "Salesperson", "Customer Type", "Payment Mode", "Price Band"]
data.append(HEAD)
for r, v in enumerate(rows, 2):
    inv, d, outlet, ch, cat, des, metal, stone, ct, gw, qty, price, disc, cost, sp, ctype, pay = v
    data.append([inv, d, f'=TEXT(YEAR(B{r}),"0")', f"=MONTH(B{r})", f'="Q"&ROUNDUP(D{r}/3,0)', f"=WEEKDAY(B{r},2)",
                 outlet, ch, cat, des, metal, stone, ct, gw, qty, price, f"=O{r}*P{r}", disc, f"=Q{r}*(1-R{r})", cost,
                 f"=S{r}-T{r}", f"=IF(S{r}=0,0,U{r}/S{r})", sp, ctype, pay,
                 f"=LOOKUP(P{r},Lists!$A$2:$A$7,Lists!$B$2:$B$7)"])
fmt = {"B": "dd-mmm-yyyy", "M": "0.00", "N": "0.00", "P": TK, "Q": TK, "R": PCT, "S": TK, "T": TK, "U": TK, "V": PCT}
for col, f_ in fmt.items():
    for r in range(2, LAST + 1): data[f"{col}{r}"].number_format = f_
widths = [14, 12, 7, 7, 8, 8, 13, 16, 10, 11, 11, 11, 10, 10, 5, 14, 15, 10, 14, 13, 15, 11, 16, 12, 18, 12]
for i, w in enumerate(widths, 1): data.column_dimensions[CL(i)].width = w
tab = Table(displayName="SalesData", ref=f"A1:Z{LAST}")
tab.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
data.add_table(tab); data.freeze_panes = "C2"
for c in range(1, 27): data.cell(1, c).font = font(b=True, c=WHITE)
data["B1"].comment = Comment("Sample (synthetic) transactions generated for demonstration. Replace rows with real ERP export; formulas in C:F, Q, S, U, V, Z recalc automatically.", "Dashboard")

def col(c): return f"Data!${c}$2:${c}${LAST}"
YR, MO, WD, OUTL, CH, CAT, DES, MET, STN, CT, GW, QTY, GROSS, NET, GP, SP, CTYPE, BAND = (
    col("C"), col("D"), col("F"), col("G"), col("H"), col("I"), col("J"), col("K"), col("L"), col("M"), col("N"),
    col("O"), col("Q"), col("S"), col("U"), col("W"), col("X"), col("Z"))

# ---------------------------------------------------------------- Targets (inputs)
tg.append(["Year", "Month", "Month Name", "Outlet", "Sales Target (Tk)"])
agg = {}
for v in rows:
    k = (v[1].year, v[1].month, v[2]); agg[k] = agg.get(k, 0) + v[11] * v[10] * (1 - v[12])
r = 2
for y in (2024, 2025):
    for m in range(1, 13):
        for o in OUTLETS:
            t = round(agg.get((y, m, o), 0) * random.uniform(.92, 1.12) / 50000) * 50000
            tg.append([str(y), m, MONTHS[m - 1], o, t]); tg.cell(r, 5).number_format = TK
            tg.cell(r, 5).font = font(c="0000FF"); tg.cell(r, 5).fill = fill("FFFF00" if False else "FFFDE7"); r += 1
TLAST = r - 1
for c in range(1, 6): tg.cell(1, c).font = font(b=True, c=WHITE); tg.cell(1, c).fill = fill(NAVY)
for c, w in zip("ABCDE", [8, 8, 12, 14, 18]): tg.column_dimensions[c].width = w
tg["G2"] = "Blue cells = monthly sales targets per outlet (inputs). Edit them to update Target Achievement on the Dashboard."
tg["G2"].font = font(9, i=True, c=GREY); tg.freeze_panes = "A2"
T_YR, T_MO, T_OUT, T_VAL = (f"Targets!${c}$2:${c}${TLAST}" for c in "ABDE")

# ---------------------------------------------------------------- Analysis (engine)
an.sheet_properties.tabColor = "9CA3AF"
def H(ws, r, c, txt, w=None):
    cell = ws.cell(r, c, txt); cell.font = font(b=True, c=WHITE); cell.fill = fill(NAVY2); cell.alignment = center
an["A1"] = "ANALYSIS ENGINE — all figures are formulas driven by Dashboard filters"; an["A1"].font = font(12, True, NAVY)
labels = [("Year filter", '=IF(Dashboard!$C$5="All","*",TEXT(Dashboard!$C$5,"0"))'),
          ("Outlet filter", '=IF(Dashboard!$G$5="All","*",Dashboard!$G$5)'),
          ("Channel filter", '=IF(Dashboard!$K$5="All","*",Dashboard!$K$5)'),
          ("Category filter", '=IF(Dashboard!$O$5="All","*",Dashboard!$O$5)'),
          ("Prior-year filter", '=IF(Dashboard!$C$5="All","n/a",TEXT(VALUE(Dashboard!$C$5)-1,"0"))')]
for i, (l, f_) in enumerate(labels, 2):
    an.cell(i, 1, l).font = font(b=True); an.cell(i, 2, f_).font = font(c="008000")
YC, OC, CC, KC, PC = "Analysis!$B$2", "Analysis!$B$3", "Analysis!$B$4", "Analysis!$B$5", "Analysis!$B$6"

def crit(year=YC, extra=(), skip=()):
    parts = [(YR, year), (OUTL, OC), (CH, CC), (CAT, KC)]
    parts = [p for p in parts if p[0] not in skip] + list(extra)
    return ",".join(f"{a},{b}" for a, b in parts)
def S(rng, **kw): return f"SUMIFS({rng},{crit(**kw)})"
def C(**kw): return f"COUNTIFS({crit(**kw)})"

# KPI block (D..E)
an["D1"] = "KPI"; an["E1"] = "Current"; an["F1"] = "Prior Year"
for c in "DEF": H(an, 1, " DEF".index(c) + 3, an[f"{c}1"].value)
kpis = [("Net Sales", lambda y: S(NET, year=y), TK), ("Gross Profit", lambda y: S(GP, year=y), TK),
        ("GP Margin %", None, PCT), ("Invoices", lambda y: C(year=y), NUM), ("Avg Order Value", None, TK),
        ("Units Sold", lambda y: S(QTY, year=y), NUM), ("Gross Amount", lambda y: S(GROSS, year=y), TK),
        ("Avg Discount %", None, PCT), ("Repeat Customer %", None, PCT),
        ("Diamond Jewellery Sales", lambda y: S(NET, year=y, extra=[(STN, '"Diamond"')]), TK), ("Diamond Share %", None, PCT),
        ("Gold Sold (g)", lambda y: S(GW, year=y), '#,##0" g"'), ("Diamond Carats Sold", lambda y: S(CT, year=y), '#,##0.0" ct"'),
        ("Repeat Invoices", lambda y: C(year=y, extra=[(CTYPE, '"Repeat"')]), NUM),
        ("Sales for Target (Yr+Outlet)", lambda y: f"SUMIFS({NET},{YR},{y},{OUTL},{OC})", TK),
        ("Sales Target", lambda y: f"SUMIFS({T_VAL},{T_YR},{y},{T_OUT},{OC})", TK), ("Target Achievement %", None, PCT)]
KR = {}
for i, (name, fn, nf) in enumerate(kpis, 2):
    KR[name] = i; an.cell(i, 4, name)
for i, (name, fn, nf) in enumerate(kpis, 2):
    for c, y in ((5, YC), (6, PC)):
        L = CL(c)
        if fn: f_ = "=" + fn(y)
        elif name == "GP Margin %": f_ = f"=IFERROR({L}{KR['Gross Profit']}/{L}{KR['Net Sales']},0)"
        elif name == "Avg Order Value": f_ = f"=IFERROR({L}{KR['Net Sales']}/{L}{KR['Invoices']},0)"
        elif name == "Avg Discount %": f_ = f"=IFERROR(1-{L}{KR['Net Sales']}/{L}{KR['Gross Amount']},0)"
        elif name == "Repeat Customer %": f_ = f"=IFERROR({L}{KR['Repeat Invoices']}/{L}{KR['Invoices']},0)"
        elif name == "Diamond Share %": f_ = f"=IFERROR({L}{KR['Diamond Jewellery Sales']}/{L}{KR['Net Sales']},0)"
        elif name == "Target Achievement %": f_ = f"=IFERROR({L}{KR['Sales for Target (Yr+Outlet)']}/{L}{KR['Sales Target']},0)"
        cell = an.cell(i, c, f_); cell.number_format = nf
an.cell(KR["Sales Target"], 7, "Target ignores Channel/Category filters (targets are set per outlet per month).").font = font(8, i=True, c=GREY)

# Section helper
def section(r, title, headers):
    an.cell(r - 1, 1, title).font = font(11, True, NAVY)
    for j, h in enumerate(headers, 1): H(an, r, j, h)

# Monthly (rows 22..34)
r0 = 22; section(r0, "Monthly performance", ["Month #", "Month", "Net Sales", "Prior Year", "Target", "Gross Profit", "GP %", "Invoices"])
for i, m in enumerate(MONTHS, 1):
    r = r0 + i; ex = [(MO, f"A{r}")]
    an.cell(r, 1, i); an.cell(r, 2, m)
    an.cell(r, 3, "=" + S(NET, extra=ex)).number_format = TK
    an.cell(r, 4, "=" + S(NET, year=PC, extra=ex)).number_format = TK
    an.cell(r, 5, f"=SUMIFS({T_VAL},{T_YR},{YC},{T_OUT},{OC},{T_MO},A{r})").number_format = TK
    an.cell(r, 6, "=" + S(GP, extra=ex)).number_format = TK
    an.cell(r, 7, f"=IFERROR(F{r}/C{r},0)").number_format = PCT
    an.cell(r, 8, "=" + C(extra=ex)).number_format = NUM
MO_R = (r0 + 1, r0 + 12)

def dim_table(r0, title, key_rng, keys, label="Item", extra_cols=True):
    section(r0, title, [label, "Net Sales", "Gross Profit", "GP %", "Units", "Share %", "Rank score"])
    for i, k in enumerate(keys, 1):
        r = r0 + i; ex = [(key_rng, f"$A{r}")]
        an.cell(r, 1, k)
        an.cell(r, 2, "=" + S(NET, extra=ex)).number_format = TK
        an.cell(r, 3, "=" + S(GP, extra=ex)).number_format = TK
        an.cell(r, 4, f"=IFERROR(C{r}/B{r},0)").number_format = PCT
        an.cell(r, 5, "=" + S(QTY, extra=ex)).number_format = NUM
        an.cell(r, 6, f"=IFERROR(B{r}/SUM($B${r0+1}:$B${r0+len(keys)}),0)").number_format = PCT
        an.cell(r, 7, f"=B{r}+ROW()/1000000")
    return (r0 + 1, r0 + len(keys))

CAT_R = dim_table(38, "By category", CAT, list(CATS), "Category")
MET_R = dim_table(48, "By metal", MET, list(METALS), "Metal")
CH_R = dim_table(56, "By channel", CH, list(CHANNELS), "Channel")
STN_R = dim_table(62, "By stone type", STN, list(STONES), "Stone")
CT_R = dim_table(68, "By customer type", CTYPE, ["New", "Repeat"], "Customer")

# Outlet (rows 74..)
r0 = 74; section(r0, "By outlet", ["Outlet", "Net Sales", "Gross Profit", "GP %", "Invoices", "Avg Order Value", "Target", "Achievement %"])
for i, o in enumerate(OUTLETS, 1):
    r = r0 + i; ex = [(OUTL, f"$A{r}")]
    an.cell(r, 1, o)
    an.cell(r, 2, "=" + S(NET, extra=ex, skip=(OUTL,))).number_format = TK
    an.cell(r, 3, "=" + S(GP, extra=ex, skip=(OUTL,))).number_format = TK
    an.cell(r, 4, f"=IFERROR(C{r}/B{r},0)").number_format = PCT
    an.cell(r, 5, "=" + C(extra=ex, skip=(OUTL,))).number_format = NUM
    an.cell(r, 6, f"=IFERROR(B{r}/E{r},0)").number_format = TK
    an.cell(r, 7, f"=SUMIFS({T_VAL},{T_YR},{YC},{T_OUT},$A{r})").number_format = TK
    an.cell(r, 8, f"=IFERROR(SUMIFS({NET},{YR},{YC},{OUTL},$A{r})/G{r},0)").number_format = PCT
OUT_R = (r0 + 1, r0 + 6)
an.cell(r0 - 1, 4, "Outlet table ignores the Outlet filter so all branches can be compared.").font = font(8, i=True, c=GREY)

# Price band (rows 84..)
r0 = 84; section(r0, "By price band (unit price)", ["Price Band", "Pieces Sold", "Net Sales", "Share %"])
for i, (_, b) in enumerate(BANDS, 1):
    r = r0 + i; ex = [(BAND, f"$A{r}")]
    an.cell(r, 1, b)
    an.cell(r, 2, "=" + S(QTY, extra=ex)).number_format = NUM
    an.cell(r, 3, "=" + S(NET, extra=ex)).number_format = TK
    an.cell(r, 4, f"=IFERROR(C{r}/SUM($C${r0+1}:$C${r0+6}),0)").number_format = PCT
BAND_R = (r0 + 1, r0 + 6)

# Weekday (rows 93..)
r0 = 93; section(r0, "By weekday", ["Day #", "Day", "Net Sales", "Invoices", "Avg / Invoice"])
for i, d in enumerate(DAYS, 1):
    r = r0 + i; ex = [(WD, f"$A{r}")]
    an.cell(r, 1, i); an.cell(r, 2, d)
    an.cell(r, 3, "=" + S(NET, extra=ex)).number_format = TK
    an.cell(r, 4, "=" + C(extra=ex)).number_format = NUM
    an.cell(r, 5, f"=IFERROR(C{r}/D{r},0)").number_format = TK
WD_R = (r0 + 1, r0 + 7)

# Salesperson (rows 103..)
r0 = 103; section(r0, "By salesperson", ["Salesperson", "Outlet", "Net Sales", "Gross Profit", "GP %", "Invoices", "Avg Order Value", "Rank score"])
i = 0
for o, ppl in STAFF.items():
    for p in ppl:
        i += 1; r = r0 + i; ex = [(SP, f"$A{r}")]
        an.cell(r, 1, p); an.cell(r, 2, o)
        an.cell(r, 3, "=" + S(NET, extra=ex)).number_format = TK
        an.cell(r, 4, "=" + S(GP, extra=ex)).number_format = TK
        an.cell(r, 5, f"=IFERROR(D{r}/C{r},0)").number_format = PCT
        an.cell(r, 6, "=" + C(extra=ex)).number_format = NUM
        an.cell(r, 7, f"=IFERROR(C{r}/F{r},0)").number_format = TK
        an.cell(r, 8, f"=C{r}+ROW()/1000000")
SP_R = (r0 + 1, r0 + i)

# Designs (rows 118..)
r0 = 118; section(r0, "By design code", ["Design Code", "Category", "Net Sales", "Units", "GP %", "Rank score"])
i = 0
for c_, codes in DESIGNS.items():
    for code in codes:
        i += 1; r = r0 + i; ex = [(DES, f"$A{r}")]
        an.cell(r, 1, code); an.cell(r, 2, c_)
        an.cell(r, 3, "=" + S(NET, extra=ex)).number_format = TK
        an.cell(r, 4, "=" + S(QTY, extra=ex)).number_format = NUM
        an.cell(r, 5, f"=IFERROR({S(GP, extra=ex)}/C{r},0)").number_format = PCT
        an.cell(r, 6, f"=C{r}+ROW()/1000000")
DES_R = (r0 + 1, r0 + i)

# Heatmap outlet x month (rows 164..)
r0 = 164; an.cell(r0 - 1, 1, "Heatmap: outlet x month net sales (ignores Outlet filter)").font = font(11, True, NAVY)
H(an, r0, 1, "Outlet")
for j, m in enumerate(MONTHS, 1): H(an, r0, 1 + j, m)
H(an, r0, 14, "Total")
for i, o in enumerate(OUTLETS, 1):
    r = r0 + i; an.cell(r, 1, o)
    for j in range(1, 13):
        an.cell(r, 1 + j, "=" + S(NET, extra=[(OUTL, f"$A{r}"), (MO, str(j))], skip=(OUTL,))).number_format = TK
    an.cell(r, 14, f"=SUM(B{r}:M{r})").number_format = TK
HM_R = (r0 + 1, r0 + 6)

an.column_dimensions["A"].width = 18
for c in "BCDEFGHIJKLMN": an.column_dimensions[c].width = 15
an.column_dimensions["D"].width = 26
an.freeze_panes = "A2"

# ---------------------------------------------------------------- Dashboard
d = dash
d.sheet_view.showGridLines = False
d.sheet_view.zoomScale = 85
d.sheet_properties.tabColor = GOLD
d.column_dimensions["A"].width = 2
for c in range(2, 20): d.column_dimensions[CL(c)].width = 11.5
d.column_dimensions["T"].width = 2
for r in range(1, 140):
    for c in range(1, 21): d.cell(r, c).fill = fill(CREAM)

def merge(rng, val=None, f=None, fl=None, al=center, nf=None, br=None):
    d.merge_cells(rng); c = d[rng.split(":")[0]]
    if val is not None: c.value = val
    if f: c.font = f
    if al: c.alignment = al
    if nf: c.number_format = nf
    if fl:
        for row in d[rng]:
            for x in row: x.fill = fill(fl)
    if br:
        for row in d[rng]:
            for x in row: x.border = br
    return c

d.row_dimensions[1].height = 8
d.row_dimensions[2].height = 40
merge("B2:S2", "JEWELLERY SALES ANALYTICS DASHBOARD", font(22, True, GOLD), NAVY)
merge("B3:S3", '="Period: "&IF($C$5="All","2024 – 2025",$C$5)&"   |   Outlet: "&$G$5&"   |   Channel: "&$K$5&"   |   Category: "&$O$5&"   |   "&TEXT(Analysis!$E$5,"#,##0")&" invoices analysed   |   Currency: BDT (Tk)"',
      font(10, False, GOLD_L), NAVY2)
d.row_dimensions[3].height = 22
d.row_dimensions[4].height = 8

# Filters
d.row_dimensions[5].height = 26
filters = [("B5", "C5:D5", "YEAR", "All", "$D$2:$D$4"), ("F5", "G5:H5", "OUTLET", "All", "$E$2:$E$8"),
           ("J5", "K5:L5", "CHANNEL", "All", "$F$2:$F$5"), ("N5", "O5:P5", "CATEGORY", "All", "$G$2:$G$9")]
for lab, rng, txt, dflt, src in filters:
    d[lab] = txt + " ▸"; d[lab].font = font(9, True, NAVY); d[lab].alignment = Alignment(horizontal="right", vertical="center")
    merge(rng, dflt, font(11, True, "0000FF"), "FFFFFF", br=Border(left=Side("medium", GOLD), right=Side("medium", GOLD), top=Side("medium", GOLD), bottom=Side("medium", GOLD)))
    dv = DataValidation(type="list", formula1=f"=Lists!{src}", allow_blank=False)
    d.add_data_validation(dv); dv.add(rng.split(":")[0])
d["C5"] = "2025"
merge("R5:S5", "◀ Pick filters", font(9, False, GREY, True), al=Alignment(horizontal="left", vertical="center"))

# KPI tiles
def tile(col0, row0, title, cur, prev, nf, delta_kind="pct"):
    c1, c3 = CL(col0), CL(col0 + 2)
    merge(f"{c1}{row0}:{c3}{row0}", title, font(9, True, GOLD_L), NAVY, br=None)
    merge(f"{c1}{row0+1}:{c3}{row0+2}", f"={cur}", font(20, True, WHITE), NAVY, nf=nf)
    if delta_kind == "pct":
        f_ = f'=IF($C$5="All","All years selected",IF({prev}=0,"No prior-year data",IF({cur}/{prev}-1>=0,"▲ ","▼ ")&TEXT(ABS({cur}/{prev}-1),"0.0%")&" vs PY"))'
    elif delta_kind == "pp":
        f_ = f'=IF($C$5="All","All years selected",IF({prev}=0,"No prior-year data",IF({cur}-{prev}>=0,"▲ ","▼ ")&TEXT(ABS({cur}-{prev})*100,"0.0")&" pts vs PY"))'
    else:
        f_ = prev
    cell = merge(f"{c1}{row0+3}:{c3}{row0+3}", f_, font(9, True, "86EFAC"), NAVY2)
    rng = f"{c1}{row0+3}"
    d.conditional_formatting.add(rng, CellIsRule(operator="beginsWith", formula=['"▼"'], font=Font(color="FCA5A5", bold=True))) if False else None
    from openpyxl.formatting.rule import FormulaRule
    d.conditional_formatting.add(rng, FormulaRule(formula=[f'LEFT({rng},1)="▼"'], font=Font(name=F, color="FCA5A5", bold=True)))
    # gold accent bar
    for c in range(col0, col0 + 3): d.cell(row0 + 4, c).fill = fill(GOLD)

def K(name, cur=True): return f"Analysis!${'E' if cur else 'F'}${KR[name]}"
for r_, h in ((7, 18), (8, 22), (9, 22), (10, 18), (11, 4), (12, 8), (13, 18), (14, 22), (15, 22), (16, 18), (17, 4)):
    d.row_dimensions[r_].height = h
row1 = [("NET SALES", "Net Sales", TKM, "pct"), ("GROSS PROFIT", "Gross Profit", TKM, "pct"),
        ("GROSS MARGIN", "GP Margin %", "0.0%", "pp"), ("INVOICES", "Invoices", "#,##0", "pct"),
        ("AVG ORDER VALUE", "Avg Order Value", TK, "pct"), ("UNITS SOLD", "Units Sold", "#,##0", "pct")]
row2 = [("TARGET ACHIEVEMENT", "Target Achievement %", "0.0%", "custom"), ("AVG DISCOUNT", "Avg Discount %", "0.0%", "pp"),
        ("REPEAT CUSTOMERS", "Repeat Customer %", "0.0%", "pp"), ("DIAMOND SHARE", "Diamond Share %", "0.0%", "pp"),
        ("GOLD SOLD", "Gold Sold (g)", '#,##0" g"', "pct"), ("DIAMOND CARATS", "Diamond Carats Sold", '#,##0.0" ct"', "pct")]
for i, (t, k, nf, kind) in enumerate(row1):
    tile(2 + i * 3, 7, t, K(k), K(k, False), nf, kind)
for i, (t, k, nf, kind) in enumerate(row2):
    prev = K(k, False)
    if kind == "custom":
        prev = f'="Target: "&TEXT({K("Sales Target")}/1000000,"#,##0.0")&"M  |  Gap: "&TEXT(({K("Sales for Target (Yr+Outlet)")}-{K("Sales Target")})/1000000,"+#,##0.0;-#,##0.0")&"M"'
    tile(2 + i * 3, 13, t, K(k), prev, nf, kind)

def sec_head(rng, txt):
    merge(rng, txt, font(11, True, NAVY), GOLD_L, al=Alignment(horizontal="left", vertical="center", indent=1))

# Chart styling helper
COLORS = ["0F1B33", "C9A227", "6B8CAE", "B4533B", "4E8C6A", "8E6BAE", "D98E04", "5C6B7A"]
def style(ch, title, h=7.5, w=15):
    ch.title = title; ch.height = h; ch.width = w; ch.roundedCorners = False
    if ch.legend is not None: ch.legend.overlay = False
    try:
        ch.x_axis.delete = False; ch.y_axis.delete = False
    except AttributeError: pass
    return ch

# Monthly trend combo
sec_head("B19:L19", "MONTHLY NET SALES vs TARGET & PRIOR YEAR")
sec_head("N19:S19", "AUTO INSIGHTS (update with filters)")
bar = BarChart(); bar.type = "col"; bar.gapWidth = 60
bar.add_data(Reference(an, min_col=3, min_row=MO_R[0] - 1, max_row=MO_R[1]), titles_from_data=True)
bar.set_categories(Reference(an, min_col=2, min_row=MO_R[0], max_row=MO_R[1]))
bar.series[0].graphicalProperties.solidFill = NAVY
ln = LineChart()
ln.add_data(Reference(an, min_col=4, max_col=5, min_row=MO_R[0] - 1, max_row=MO_R[1]), titles_from_data=True)
ln.series[0].graphicalProperties.line.solidFill = "9CA3AF"; ln.series[0].graphicalProperties.line.dashStyle = "dash"
ln.series[1].graphicalProperties.line.solidFill = GOLD; ln.series[1].graphicalProperties.line.width = 28000
ln.series[1].smooth = False; ln.series[0].smooth = False
bar.y_axis.numFmt = '"Tk "0,,"M"'; bar.y_axis.majorGridlines = None
bar += ln
style(bar, None, 9.2, 24.6); bar.legend.position = "b"
d.add_chart(bar, "B20")

# Insights
ins = [
    f'="▸ Best month: "&INDEX(Analysis!$B${MO_R[0]}:$B${MO_R[1]},MATCH(MAX(Analysis!$C${MO_R[0]}:$C${MO_R[1]}),Analysis!$C${MO_R[0]}:$C${MO_R[1]},0))&" with Tk "&TEXT(MAX(Analysis!$C${MO_R[0]}:$C${MO_R[1]})/1000000,"0.0")&"M net sales."',
    f'="▸ Slowest month: "&INDEX(Analysis!$B${MO_R[0]}:$B${MO_R[1]},MATCH(MIN(Analysis!$C${MO_R[0]}:$C${MO_R[1]}),Analysis!$C${MO_R[0]}:$C${MO_R[1]},0))&" — plan promotions here."',
    f'="▸ "&INDEX(Analysis!$A${CAT_R[0]}:$A${CAT_R[1]},MATCH(MAX(Analysis!$B${CAT_R[0]}:$B${CAT_R[1]}),Analysis!$B${CAT_R[0]}:$B${CAT_R[1]},0))&"s lead revenue with "&TEXT(MAX(Analysis!$F${CAT_R[0]}:$F${CAT_R[1]}),"0%")&" share of sales."',
    f'="▸ Highest margin category: "&INDEX(Analysis!$A${CAT_R[0]}:$A${CAT_R[1]},MATCH(MAX(Analysis!$D${CAT_R[0]}:$D${CAT_R[1]}),Analysis!$D${CAT_R[0]}:$D${CAT_R[1]},0))&" at "&TEXT(MAX(Analysis!$D${CAT_R[0]}:$D${CAT_R[1]}),"0.0%")&" GP."',
    f'="▸ Top outlet: "&INDEX(Analysis!$A${OUT_R[0]}:$A${OUT_R[1]},MATCH(MAX(Analysis!$B${OUT_R[0]}:$B${OUT_R[1]}),Analysis!$B${OUT_R[0]}:$B${OUT_R[1]},0))&" (Tk "&TEXT(MAX(Analysis!$B${OUT_R[0]}:$B${OUT_R[1]})/1000000,"0.0")&"M)."',
    f'="▸ Star seller: "&INDEX(Analysis!$A${SP_R[0]}:$A${SP_R[1]},MATCH(MAX(Analysis!$H${SP_R[0]}:$H${SP_R[1]}),Analysis!$H${SP_R[0]}:$H${SP_R[1]},0))&" — Tk "&TEXT(MAX(Analysis!$C${SP_R[0]}:$C${SP_R[1]})/1000000,"0.0")&"M sold."',
    f'="▸ Busiest day: "&INDEX(Analysis!$B${WD_R[0]}:$B${WD_R[1]},MATCH(MAX(Analysis!$C${WD_R[0]}:$C${WD_R[1]}),Analysis!$C${WD_R[0]}:$C${WD_R[1]},0))&" brings "&TEXT(MAX(Analysis!$C${WD_R[0]}:$C${WD_R[1]})/MAX(1,SUM(Analysis!$C${WD_R[0]}:$C${WD_R[1]})),"0%")&" of weekly sales."',
    f'="▸ Diamond pieces = "&TEXT({K("Diamond Share %")},"0%")&" of sales; "&TEXT({K("Repeat Customer %")},"0%")&" of invoices are repeat buyers."',
    f'=IF($C$5="All","▸ Select one year to see year-on-year growth.",IF({K("Net Sales", False)}=0,"▸ No "&Analysis!$B$6&" data to compare with.","▸ Net sales "&IF({K("Net Sales")}>={K("Net Sales", False)},"grew ","fell ")&TEXT(ABS(IFERROR({K("Net Sales")}/{K("Net Sales", False)}-1,0)),"0.0%")&" vs "&Analysis!$B$6&"."))',
]
for i, f_ in enumerate(ins):
    r = 20 + i * 2
    merge(f"N{r}:S{r+1}", f_, font(10, False, "1F2937"), "FFFFFF", al=Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1))
for r in range(20, 38):
    for c in range(14, 20): d.cell(r, c).border = Border(left=Side("thin", "E5DCC0") if c == 14 else None, right=Side("thin", "E5DCC0") if c == 19 else None)

# Row 2 of charts (row 39)
sec_head("B39:G39", "SALES BY CATEGORY"); sec_head("H39:M39", "METAL MIX"); sec_head("N39:S39", "SALES CHANNEL MIX")
cb = BarChart(); cb.type = "bar"; cb.gapWidth = 40
cb.add_data(Reference(an, min_col=2, min_row=CAT_R[0] - 1, max_row=CAT_R[1]), titles_from_data=True)
cb.set_categories(Reference(an, min_col=1, min_row=CAT_R[0], max_row=CAT_R[1]))
cb.series[0].graphicalProperties.solidFill = GOLD; cb.legend = None
cb.x_axis.scaling.orientation = "maxMin"; cb.y_axis.numFmt = '"Tk "0,,"M"'; cb.y_axis.majorGridlines = None
style(cb, None, 7.6, 13.2); d.add_chart(cb, "B40")

def donut(rng_r, anchor):
    dn = DoughnutChart(); dn.holeSize = 55
    dn.add_data(Reference(an, min_col=2, min_row=rng_r[0] - 1, max_row=rng_r[1]), titles_from_data=True)
    dn.set_categories(Reference(an, min_col=1, min_row=rng_r[0], max_row=rng_r[1]))
    from openpyxl.chart.series import DataPoint
    for i in range(rng_r[1] - rng_r[0] + 1):
        pt = DataPoint(idx=i); pt.graphicalProperties.solidFill = COLORS[i % len(COLORS)]; dn.series[0].dPt.append(pt)
    dn.dataLabels = DataLabelList(); dn.dataLabels.showPercent = True; dn.dataLabels.showVal = False
    dn.dataLabels.showCatName = False; dn.dataLabels.showSerName = False; dn.dataLabels.showLeaderLines = False
    dn.title = None; dn.height = 7.6; dn.width = 13.2; dn.roundedCorners = False
    dn.legend.position = "r"; dn.legend.overlay = False
    d.add_chart(dn, anchor)
donut(MET_R, "H40"); donut(CH_R, "N40")

# Outlet table + Top designs (row 56)
sec_head("B56:J56", "OUTLET SCORECARD (all outlets, current filters)")
sec_head("L56:S56", "TOP 10 BEST-SELLING DESIGNS")
heads = ["Outlet", "Net Sales", "Gross Profit", "GP %", "Invoices", "AOV", "Target", "Achv %"]
spans = [("B", "C"), ("D", None), ("E", None), ("F", None), ("G", None), ("H", None), ("I", None), ("J", None)]
for (a, b), h in zip(spans, heads):
    c = d[f"{a}57"]; c.value = h; c.font = font(9, True, WHITE); c.fill = fill(NAVY); c.alignment = center
    if b: d.merge_cells(f"{a}57:{b}57"); d[f"{b}57"].fill = fill(NAVY)
for i in range(6):
    r = 58 + i; ar = OUT_R[0] + i
    vals = [(f"=Analysis!A{ar}", None), (f"=Analysis!B{ar}", TKM), (f"=Analysis!C{ar}", TKM), (f"=Analysis!D{ar}", "0.0%"),
            (f"=Analysis!E{ar}", "#,##0"), (f"=Analysis!F{ar}", TK), (f"=Analysis!G{ar}", TKM), (f"=Analysis!H{ar}", "0.0%")]
    for (a, b), (f_, nf) in zip(spans, vals):
        c = d[f"{a}{r}"]; c.value = f_; c.font = font(9, a == "B"); c.border = box
        c.fill = fill("FFFFFF" if i % 2 == 0 else "F7F3E6"); c.alignment = left if a == "B" else Alignment(horizontal="right", vertical="center")
        if nf: c.number_format = nf
        if b: d.merge_cells(f"{a}{r}:{b}{r}")
r = 64
d[f"B{r}"] = "TOTAL"; d.merge_cells(f"B{r}:C{r}")
for a, f_, nf in [("D", "=SUM(D58:D63)", TKM), ("E", "=SUM(E58:E63)", TKM), ("F", "=IFERROR(E64/D64,0)", "0.0%"),
                  ("G", "=SUM(G58:G63)", "#,##0"), ("H", "=IFERROR(D64/G64,0)", TK), ("I", "=SUM(I58:I63)", TKM),
                  ("J", f"=IFERROR(SUMIFS({NET},{YR},{YC})/I64,0)", "0.0%")]:
    d[f"{a}{r}"] = f_; d[f"{a}{r}"].number_format = nf
for c in "BCDEFGHIJ":
    d[f"{c}{r}"].font = font(9, True, WHITE); d[f"{c}{r}"].fill = fill(NAVY2); d[f"{c}{r}"].border = box
d.conditional_formatting.add("D58:D63", DataBarRule(start_type="num", start_value=0, end_type="max", color=GOLD, showValue=True))
d.conditional_formatting.add("J58:J63", CellIsRule(operator="greaterThanOrEqual", formula=["1"], font=Font(name=F, color="15803D", bold=True), fill=fill("DCFCE7")))
d.conditional_formatting.add("J58:J63", CellIsRule(operator="lessThan", formula=["0.95"], font=Font(name=F, color="B91C1C", bold=True), fill=fill("FEE2E2")))
d.conditional_formatting.add("F58:F63", ColorScaleRule(start_type="min", start_color="FDE68A", end_type="max", end_color="86EFAC"))

th = [("L", "#"), ("M", "Design"), ("N", "Category"), ("O", "Net Sales"), ("Q", "Units"), ("R", "GP %"), ("S", "Share")]
for a, h in th:
    c = d[f"{a}57"]; c.value = h; c.font = font(9, True, WHITE); c.fill = fill(NAVY); c.alignment = center
d.merge_cells("O57:P57")
DR = f"Analysis!$F${DES_R[0]}:$F${DES_R[1]}"
for k in range(1, 11):
    r = 57 + k
    m = f"MATCH(LARGE({DR},{k}),{DR},0)"
    def idx(colL): return f"INDEX(Analysis!${colL}${DES_R[0]}:${colL}${DES_R[1]},{m})"
    cells = [("L", k, None), ("M", f"={idx('A')}", None), ("N", f"={idx('B')}", None), ("O", f"={idx('C')}", TK),
             ("Q", f"={idx('D')}", "#,##0"), ("R", f"={idx('E')}", "0.0%"),
             ("S", f"=IFERROR(O{r}/{K('Net Sales')},0)", "0.0%")]
    for a, v, nf in cells:
        c = d[f"{a}{r}"]; c.value = v; c.border = box; c.font = font(9, a == "M")
        c.fill = fill("FFFFFF" if k % 2 else "F7F3E6"); c.alignment = center if a in "LN" else Alignment(horizontal="right" if a not in "M" else "left", vertical="center")
        if nf: c.number_format = nf
    d.merge_cells(f"O{r}:P{r}")
    if k <= 3: d[f"L{r}"].value = ["🥇", "🥈", "🥉"][k - 1]
d.conditional_formatting.add("O58:O67", DataBarRule(start_type="num", start_value=0, end_type="max", color="6B8CAE", showValue=True))

# Heatmap (row 70)
sec_head("B70:S70", "SEASONALITY HEATMAP — NET SALES BY OUTLET x MONTH (darker = stronger)")
d["B71"] = "Outlet"; d.merge_cells("B71:C71")
for j, m in enumerate(MONTHS): d.cell(71, 4 + j, m)
d["P71"] = "Total"; d.merge_cells("P71:Q71"); d["R71"] = "Peak Month"; d.merge_cells("R71:S71")
for c in range(2, 20):
    x = d.cell(71, c); x.font = font(9, True, WHITE); x.fill = fill(NAVY); x.alignment = center
for i in range(6):
    r = 72 + i; ar = HM_R[0] + i
    d[f"B{r}"] = f"=Analysis!A{ar}"; d.merge_cells(f"B{r}:C{r}"); d[f"B{r}"].font = font(9, True)
    for j in range(12):
        c = d.cell(r, 4 + j, f"=Analysis!{CL(2 + j)}{ar}"); c.number_format = '0.0,,"M";;"-"'; c.font = font(9); c.alignment = center; c.border = box
    d[f"P{r}"] = f"=Analysis!N{ar}"; d.merge_cells(f"P{r}:Q{r}"); d[f"P{r}"].number_format = TKM; d[f"P{r}"].font = font(9, True)
    d[f"R{r}"] = f'=IF(P{r}=0,"-",INDEX($D$71:$O$71,MATCH(MAX(D{r}:O{r}),D{r}:O{r},0)))'; d.merge_cells(f"R{r}:S{r}")
    d[f"R{r}"].font = font(9, True, "B45309"); d[f"R{r}"].alignment = center
    for c in "BCPQRS": d[f"{c}{r}"].border = box; d[f"{c}{r}"].fill = fill("FFFFFF")
d.conditional_formatting.add("D72:O77", ColorScaleRule(start_type="min", start_color="FFFBEB", mid_type="percentile", mid_value=50, mid_color="F5C451", end_type="max", end_color="B45309"))

# Row 80: salesperson leaderboard + price band chart + weekday chart
sec_head("B80:G80", "SALESPERSON LEADERBOARD"); sec_head("H80:M80", "PRICE BAND — PIECES SOLD"); sec_head("N80:S80", "SALES BY WEEKDAY")
for a, h in [("B", "#"), ("C", "Salesperson"), ("E", "Outlet"), ("F", "Net Sales"), ("G", "GP %")]:
    c = d[f"{a}81"]; c.value = h; c.font = font(9, True, WHITE); c.fill = fill(NAVY); c.alignment = center
d.merge_cells("C81:D81"); d["D81"].fill = fill(NAVY)
SR = f"Analysis!$H${SP_R[0]}:$H${SP_R[1]}"
for k in range(1, 13):
    r = 81 + k; m = f"MATCH(LARGE({SR},{k}),{SR},0)"
    def idx(colL): return f"INDEX(Analysis!${colL}${SP_R[0]}:${colL}${SP_R[1]},{m})"
    for a, v, nf in [("B", k, None), ("C", f"={idx('A')}", None), ("E", f"={idx('B')}", None), ("F", f"={idx('C')}", TKM), ("G", f"={idx('E')}", "0.0%")]:
        c = d[f"{a}{r}"]; c.value = v; c.font = font(9, a == "C"); c.border = box; c.fill = fill("FFFFFF" if k % 2 else "F7F3E6")
        c.alignment = center if a in "BE" else (left if a == "C" else Alignment(horizontal="right", vertical="center"))
        if nf: c.number_format = nf
    d.merge_cells(f"C{r}:D{r}")
d.conditional_formatting.add("F82:F93", DataBarRule(start_type="num", start_value=0, end_type="max", color=GOLD, showValue=True))

pb = BarChart(); pb.type = "col"; pb.gapWidth = 50
pb.add_data(Reference(an, min_col=2, min_row=BAND_R[0] - 1, max_row=BAND_R[1]), titles_from_data=True)
pb.set_categories(Reference(an, min_col=1, min_row=BAND_R[0], max_row=BAND_R[1]))
pb.series[0].graphicalProperties.solidFill = "6B8CAE"; pb.legend = None; pb.y_axis.majorGridlines = None
pb.dataLabels = DataLabelList(); pb.dataLabels.showVal = True; pb.dataLabels.showSerName = False; pb.dataLabels.showCatName = False; pb.dataLabels.showLegendKey = False
style(pb, None, 6.6, 13.2); d.add_chart(pb, "H81")

wk = BarChart(); wk.type = "col"; wk.gapWidth = 50
wk.add_data(Reference(an, min_col=3, min_row=WD_R[0] - 1, max_row=WD_R[1]), titles_from_data=True)
wk.set_categories(Reference(an, min_col=2, min_row=WD_R[0], max_row=WD_R[1]))
wk.series[0].graphicalProperties.solidFill = NAVY; wk.legend = None; wk.y_axis.numFmt = '"Tk "0,,"M"'; wk.y_axis.majorGridlines = None
style(wk, None, 6.6, 13.2); d.add_chart(wk, "N81")

# ================================================================ ADVANCED ANALYTICS
from openpyxl.chart.series import DataPoint
from openpyxl.formatting.rule import FormulaRule
YELLOW = "FFF59D"

# ---- Analysis: forecast engine (rows 175..)
r0 = 175; section(r0, "2026 forecast engine (seasonal index x trend; ignores Year filter)",
                  ["Month #", "Month", "2024 Actual", "2025 Actual", "Seasonal Index", "2026 Forecast", "Low band", "High band", "YoY growth"])
for i, m in enumerate(MONTHS, 1):
    r = r0 + i; ex = [(MO, f"$A{r}")]
    an.cell(r, 1, i); an.cell(r, 2, m)
    an.cell(r, 3, "=" + S(NET, year='"2024"', extra=ex)).number_format = TK
    an.cell(r, 4, "=" + S(NET, year='"2025"', extra=ex)).number_format = TK
    an.cell(r, 5, f"=IFERROR((C{r}+D{r})/(SUM($C${r0+1}:$C${r0+12})+SUM($D${r0+1}:$D${r0+12})),0)").number_format = "0.0000"
    an.cell(r, 6, f"=$C${r0+16}*E{r}").number_format = TK
    an.cell(r, 7, f"=F{r}*(1-$C${r0+17})").number_format = TK
    an.cell(r, 8, f"=F{r}*(1+$C${r0+17})").number_format = TK
    an.cell(r, 9, f"=IFERROR(D{r}/C{r}-1,0)").number_format = PCT
FC = (r0 + 1, r0 + 12)
an.cell(r0 + 14, 2, "Annual growth 2025 vs 2024"); an.cell(r0 + 14, 3, f"=IFERROR(SUM(D{FC[0]}:D{FC[1]})/SUM(C{FC[0]}:C{FC[1]})-1,0)").number_format = PCT
an.cell(r0 + 15, 2, "Growth damping (assumption)"); c = an.cell(r0 + 15, 3, 0.8); c.font = font(c="0000FF"); c.fill = fill(YELLOW); c.number_format = "0.00"
c.comment = Comment("Assumption: next year keeps 80% of this year's growth rate (conservative). Edit to change the forecast.", "Dashboard")
an.cell(r0 + 16, 2, "2026 total forecast"); an.cell(r0 + 16, 3, f"=SUM(D{FC[0]}:D{FC[1]})*(1+C{r0+14}*C{r0+15})").number_format = TK
an.cell(r0 + 17, 2, "Uncertainty (stdev of monthly YoY)"); an.cell(r0 + 17, 3, f"=STDEV(I{FC[0]}:I{FC[1]})").number_format = PCT
FC_G, FC_T, FC_U = f"Analysis!$C${r0+14}", f"Analysis!$C${r0+16}", f"Analysis!$C${r0+17}"

# ---- Analysis: Pareto / ABC (rows 197..)
r0 = 197; section(r0, "Pareto / ABC of designs (follows all filters)", ["Rank", "Design", "Category", "Net Sales", "Cumulative %", "ABC Class", "Item share"])
DSC = f"Analysis!$F${DES_R[0]}:$F${DES_R[1]}"; ND = DES_R[1] - DES_R[0] + 1
for k in range(1, ND + 1):
    r = r0 + k; m = f"MATCH(LARGE({DSC},{k}),{DSC},0)"
    an.cell(r, 1, k)
    an.cell(r, 2, f"=INDEX($A${DES_R[0]}:$A${DES_R[1]},{m})")
    an.cell(r, 3, f"=INDEX($B${DES_R[0]}:$B${DES_R[1]},{m})")
    an.cell(r, 4, f"=INDEX($C${DES_R[0]}:$C${DES_R[1]},{m})").number_format = TK
    an.cell(r, 5, f"=IFERROR(SUM($D${r0+1}:D{r})/SUM($D${r0+1}:$D${r0+ND}),0)").number_format = PCT
    an.cell(r, 6, f'=IF(D{r}=0,"-",IF(E{r}-IFERROR(D{r}/SUM($D${r0+1}:$D${r0+ND}),0)<0.8,"A",IF(E{r}-IFERROR(D{r}/SUM($D${r0+1}:$D${r0+ND}),0)<0.95,"B","C")))')
    an.cell(r, 7, f"=A{r}/{ND}").number_format = PCT
PA = (r0 + 1, r0 + ND)

# ---- Analysis: gauge (rows 243..)
r0 = 243; section(r0, "Target gauge helper (0-150%)", ["Segment", "Value"])
for i, (lab, f_) in enumerate([("Achieved", f"=MIN(MAX({K('Target Achievement %')},0),1.5)"),
                               ("Remaining", f"=1.5-B{r0+1}"), ("Hidden half", "=1.5")], 1):
    an.cell(r0 + i, 1, lab); an.cell(r0 + i, 2, f_).number_format = "0.00"
GA = (r0 + 1, r0 + 3)

for r in range(97, 160):
    for c in range(1, 21): d.cell(r, c).fill = fill(CREAM)

# ---- Dashboard: forecast
sec_head("B98:L98", "2026 SALES FORECAST — SEASONALITY x TREND MODEL")
sec_head("N98:S98", "FORECAST SUMMARY")
fl = LineChart()
fl.add_data(Reference(an, min_col=3, max_col=4, min_row=FC[0] - 1, max_row=FC[1]), titles_from_data=True)
fl.add_data(Reference(an, min_col=6, max_col=8, min_row=FC[0] - 1, max_row=FC[1]), titles_from_data=True)
fl.set_categories(Reference(an, min_col=2, min_row=FC[0], max_row=FC[1]))
sty = [("9CA3AF", 15000, None), (NAVY, 22000, None), (GOLD, 32000, "dash"), ("B98E1E", 12000, "sysDot"), ("B98E1E", 12000, "sysDot")]
for s, (col_, w, dash_) in zip(fl.series, sty):
    s.graphicalProperties.line.solidFill = col_; s.graphicalProperties.line.width = w; s.smooth = True
    if dash_: s.graphicalProperties.line.dashStyle = dash_
fl.y_axis.numFmt = '"Tk "0,,"M"'; fl.y_axis.majorGridlines = None
style(fl, None, 8.2, 24.6); fl.legend.position = "b"
d.add_chart(fl, "B99")
fsum = [("2024 actual", f"=SUM(Analysis!$C${FC[0]}:$C${FC[1]})", TKM),
        ("2025 actual", f"=SUM(Analysis!$D${FC[0]}:$D${FC[1]})", TKM),
        ("YoY growth", f"={FC_G}", "+0.0%;-0.0%"),
        ("2026 forecast", f"={FC_T}", TKM),
        ("Range (low – high)", f'=TEXT({FC_T}*(1-{FC_U})/1000000,"0.0")&"M – "&TEXT({FC_T}*(1+{FC_U})/1000000,"0.0")&"M"', None),
        ("Peak month 2026", f"=INDEX(Analysis!$B${FC[0]}:$B${FC[1]},MATCH(MAX(Analysis!$F${FC[0]}:$F${FC[1]}),Analysis!$F${FC[0]}:$F${FC[1]},0))", None),
        ("Weakest month 2026", f"=INDEX(Analysis!$B${FC[0]}:$B${FC[1]},MATCH(MIN(Analysis!$F${FC[0]}:$F${FC[1]}),Analysis!$F${FC[0]}:$F${FC[1]},0))", None)]
for i, (lab, f_, nf) in enumerate(fsum):
    r = 100 + i * 2
    merge(f"N{r}:P{r+1}", lab, font(9, True, NAVY), "FFFFFF", al=Alignment(horizontal="left", vertical="center", indent=1), br=box)
    merge(f"Q{r}:S{r+1}", f_, font(12, True, GOLD if i == 3 else NAVY), "FFFFFF", nf=nf, br=box)
merge("N114:S114", "Model: 2026 = 2025 total x (1 + growth x damping) spread by 2-year seasonal index; band = ± stdev of monthly YoY growth.",
      font(7, False, GREY, True), al=Alignment(horizontal="left", vertical="center", wrap_text=True))
d.row_dimensions[114].height = 24

# ---- Dashboard: What-if simulator
sec_head("B116:L116", "WHAT-IF SCENARIO SIMULATOR — change the yellow cells")
sec_head("N116:S116", "TARGET ACHIEVEMENT GAUGE")
for a, h in [("B", "Lever"), ("E", "Your input"), ("F", "Range")]:
    c = d[f"{a}117"]; c.value = h; c.font = font(9, True, WHITE); c.fill = fill(NAVY); c.alignment = center
d.merge_cells("B117:D117")
levers = [("Price change %", 0.05, "-20% to +20%", -0.2, 0.2, "+0%;-0%;0%"),
          ("Extra discount (pts)", 0.02, "-10 to +10 pts", -0.1, 0.1, "+0.0%;-0.0%;0.0%"),
          ("Gold rate change %", 0.08, "-30% to +30%", -0.3, 0.3, "+0%;-0%;0%"),
          ("Footfall / volume change %", 0.10, "-30% to +50%", -0.3, 0.5, "+0%;-0%;0%"),
          ("Price elasticity (assumption)", -1.2, "-3 to 0", -3, 0, "0.0"),
          ("Gold share of cost (assumption)", 0.55, "0% to 100%", 0, 1, "0%")]
LV = {}
for i, (lab, v, rng_, lo, hi, nf) in enumerate(levers):
    r = 118 + i; LV[i] = f"$E${r}"
    d[f"B{r}"] = lab; d.merge_cells(f"B{r}:D{r}"); d[f"B{r}"].font = font(9, True); d[f"B{r}"].alignment = left
    c = d[f"E{r}"]; c.value = v; c.font = font(10, True, "0000FF"); c.fill = fill(YELLOW); c.number_format = nf; c.alignment = center
    d[f"F{r}"] = rng_; d[f"F{r}"].font = font(8, False, GREY, True); d[f"F{r}"].alignment = center
    for cc in "BCDEF": d[f"{cc}{r}"].border = box
    d[f"B{r}"].fill = fill("FFFFFF"); d[f"F{r}"].fill = fill("FFFFFF")
    dv = DataValidation(type="decimal", operator="between", formula1=str(lo), formula2=str(hi), showErrorMessage=True,
                        errorTitle="Out of range", error=f"Enter a value between {lo} and {hi}.")
    d.add_data_validation(dv); dv.add(f"E{r}")
d["E122"].comment = Comment("Assumption: 1% price rise reduces units by 1.2% (typical for discretionary jewellery). Edit to test.", "Dashboard")
d["E123"].comment = Comment("Assumption: 55% of cost of goods is gold metal; the rest is diamonds, stones, making charge.", "Dashboard")
# scenario maths
base_net, base_gross, base_gp = K("Net Sales"), K("Gross Amount"), K("Gross Profit")
UF = f"MAX(0,(1+{LV[3]})*(1+{LV[4]}*{LV[0]}))"
DISC0 = f"IFERROR(1-{base_net}/{base_gross},0)"
sc_net = f"{base_gross}*(1+{LV[0]})*{UF}*(1-MIN(0.9,MAX(0,{DISC0}+{LV[1]})))"
sc_cost = f"({base_net}-{base_gp})*{UF}*(1+{LV[5]}*{LV[2]})"
for a, h in [("H", "Metric"), ("J", "Base"), ("K", "Scenario"), ("L", "Change")]:
    c = d[f"{a}117"]; c.value = h; c.font = font(9, True, WHITE); c.fill = fill(NAVY); c.alignment = center
d.merge_cells("H117:I117")
res = [("Net Sales", f"={base_net}", f"={sc_net}", TKM),
       ("Cost of Goods", f"={base_net}-{base_gp}", f"={sc_cost}", TKM),
       ("Gross Profit", "=J118-J119", "=K118-K119", TKM),
       ("GP Margin %", "=IFERROR(J120/J118,0)", "=IFERROR(K120/K118,0)", "0.0%"),
       ("Units Sold", f"={K('Units Sold')}", f"=J122*{UF}", "#,##0"),
       ("Profit impact", None, "=K120-J120", TKM)]
for i, (lab, b, s_, nf) in enumerate(res):
    r = 118 + i
    d[f"H{r}"] = lab; d.merge_cells(f"H{r}:I{r}"); d[f"H{r}"].font = font(9, True); d[f"H{r}"].alignment = left
    if b: d[f"J{r}"] = b
    d[f"K{r}"] = s_
    if lab == "GP Margin %": d[f"L{r}"] = "=(K121-J121)*100"; d[f"L{r}"].number_format = '+0.0" pts";-0.0" pts"'
    elif lab == "Profit impact": d[f"L{r}"] = '=IF(K123>=0,"GAIN","LOSS")'
    else: d[f"L{r}"] = f"=IFERROR(K{r}/J{r}-1,0)"; d[f"L{r}"].number_format = "+0.0%;-0.0%;0.0%"
    for cc in "JK": d[f"{cc}{r}"].number_format = nf
    for cc in "HIJKL":
        x = d[f"{cc}{r}"]; x.border = box; x.fill = fill("FFFFFF" if i < 5 else NAVY)
        if cc in "JKL": x.font = font(10, cc == "K", WHITE if i == 5 else "1F2937"); x.alignment = center
    if i == 5: d[f"H{r}"].font = font(10, True, GOLD)
d.conditional_formatting.add("L118:L122", FormulaRule(formula=["AND(ISNUMBER(L118),L118<0)"], font=Font(name=F, color="B91C1C", bold=True)))
d.conditional_formatting.add("L118:L122", FormulaRule(formula=["AND(ISNUMBER(L118),L118>0)"], font=Font(name=F, color="15803D", bold=True)))
d.conditional_formatting.add("K123:L123", FormulaRule(formula=["$K$123<0"], font=Font(name=F, color="FCA5A5", bold=True)))
d.conditional_formatting.add("K123:L123", FormulaRule(formula=["$K$123>=0"], font=Font(name=F, color="86EFAC", bold=True)))
merge("B125:L125", '="Verdict: this scenario "&IF(K123>=0,"ADDS ","REMOVES ")&"Tk "&TEXT(ABS(K123)/1000000,"0.00")&"M gross profit ("&TEXT(L118,"+0.0%;-0.0%")&" sales, margin "&TEXT(L121,"+0.0;-0.0")&" pts) vs the current filter selection."',
      font(10, True, NAVY), GOLD_L, al=Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1))
d.row_dimensions[125].height = 30
an["K175"] = "Scenario chart"; an["K176"] = "Metric"; an["L176"] = "Base"; an["M176"] = "Scenario"
an["K177"] = "Net Sales"; an["L177"] = "=Dashboard!J118"; an["M177"] = "=Dashboard!K118"
an["K178"] = "Gross Profit"; an["L178"] = "=Dashboard!J120"; an["M178"] = "=Dashboard!K120"
for a in ("L177", "M177", "L178", "M178"): an[a].number_format = TK; an[a].font = font(c="008000")
sb = BarChart(); sb.type = "col"; sb.gapWidth = 70; sb.overlap = -10
sb.add_data(Reference(an, min_col=12, max_col=13, min_row=176, max_row=178), titles_from_data=True)
sb.set_categories(Reference(an, min_col=11, min_row=177, max_row=178))
sb.series[0].graphicalProperties.solidFill = "9CA3AF"; sb.series[1].graphicalProperties.solidFill = GOLD
sb.y_axis.numFmt = '"Tk "0,,"M"'; sb.y_axis.majorGridlines = None
style(sb, None, 5.2, 24.6); sb.legend.position = "r"
d.add_chart(sb, "B126")

# Gauge
gz = DoughnutChart(); gz.holeSize = 62; gz.firstSliceAng = 270
gz.add_data(Reference(an, min_col=2, min_row=GA[0], max_row=GA[1]), titles_from_data=False)
for i, col_ in enumerate([GOLD, "E5E7EB", None]):
    pt = DataPoint(idx=i)
    if col_: pt.graphicalProperties.solidFill = col_
    else: pt.graphicalProperties.noFill = True; pt.graphicalProperties.line.noFill = True
    gz.series[0].dPt.append(pt)
gz.legend = None; gz.title = None; gz.height = 6.4; gz.width = 9.6; gz.roundedCorners = False
gz.graphical_properties = GraphicalProperties(noFill=True); gz.graphical_properties.line.noFill = True
d.add_chart(gz, "O117")
merge("N124:S125", f"={K('Target Achievement %')}", font(22, True, NAVY), "FFFFFF", nf="0.0%")
merge("N126:S126", '="of target  •  0% ◂ gauge ▸ 150%  •  "&IF(Dashboard!$G$5="All","all outlets",Dashboard!$G$5)',
      font(8, False, GREY, True), "FFFFFF")
d.conditional_formatting.add("N124", CellIsRule(operator="lessThan", formula=["0.95"], font=Font(name=F, size=22, bold=True, color="B91C1C")))
d.conditional_formatting.add("N124", CellIsRule(operator="greaterThanOrEqual", formula=["1"], font=Font(name=F, size=22, bold=True, color="15803D")))

# ---- Dashboard: Pareto + stats
sec_head("B137:L137", "PARETO (80/20) — WHICH DESIGNS REALLY MAKE THE MONEY")
sec_head("N137:S137", "STATISTICAL HEALTH CHECK")
pc = BarChart(); pc.type = "col"; pc.gapWidth = 20
pc.add_data(Reference(an, min_col=4, min_row=PA[0] - 1, max_row=PA[1]), titles_from_data=True)
pc.set_categories(Reference(an, min_col=2, min_row=PA[0], max_row=PA[1]))
pc.series[0].graphicalProperties.solidFill = NAVY
pc.y_axis.numFmt = '"Tk "0,,"M"'; pc.y_axis.majorGridlines = None
pl = LineChart()
pl.add_data(Reference(an, min_col=5, min_row=PA[0] - 1, max_row=PA[1]), titles_from_data=True)
pl.series[0].graphicalProperties.line.solidFill = GOLD; pl.series[0].graphicalProperties.line.width = 28000; pl.series[0].smooth = True
pl.y_axis.axId = 200; pl.y_axis.crosses = "max"; pl.y_axis.numFmt = "0%"; pl.y_axis.scaling.min = 0; pl.y_axis.scaling.max = 1
pl.y_axis.delete = False; pl.y_axis.majorGridlines = None
pc += pl
style(pc, None, 8.6, 24.6); pc.legend.position = "b"
d.add_chart(pc, "B138")

DM = f"Analysis!$C${MO_R[0]}:$C${MO_R[1]}"
OS = f"Analysis!$B${OUT_R[0]}:$B${OUT_R[1]}"
WS = f"Analysis!$C${WD_R[0]}:$C${WD_R[1]}"
stats = [
    ("Designs = 80% of revenue", f'=COUNTIF(Analysis!$F${PA[0]}:$F${PA[1]},"A")/MAX(1,COUNTIF(Analysis!$D${PA[0]}:$D${PA[1]},">0"))', "0%",
     '=IF(Q{r}<=0.4,"Strong 80/20 — protect A-class stock","Revenue spread widely")'),
    ("Monthly volatility (CV)", f"=IFERROR(STDEV({DM})/AVERAGE({DM}),0)", "0.0%",
     '=IF(Q{r}>0.3,"High — plan stock by season","Stable month to month")'),
    ("Peak-season share (Dec–Apr)", f"=IFERROR((SUM(Analysis!$C${MO_R[0]}:$C${MO_R[0]+3})+Analysis!$C${MO_R[1]})/SUM({DM}),0)", "0.0%",
     '=IF(Q{r}>5/12,"Above even share ("&TEXT(5/12,"0%")&")","Not season-driven")'),
    ("Discount ↔ margin correlation", f"=CORREL(Data!$R$2:$R${LAST},Data!$V$2:$V${LAST})", "+0.00;-0.00",
     '=IF(Q{r}<-0.3,"Discounts clearly eat margin",IF(Q{r}<0,"Mild margin pressure","No margin pressure"))'),
    ("Fri+Sat uplift vs other days", f"=IFERROR(AVERAGE(Analysis!$C${WD_R[0]+4}:$C${WD_R[0]+5})/AVERAGE(Analysis!$C${WD_R[0]}:$C${WD_R[0]+3},Analysis!$C${WD_R[1]})-1,0)", "+0%;-0%",
     '="Weekend staff & stock need "&IF(Q{r}>0.3,"boosting","no change")'),
    ("Top-3 outlet concentration", f"=IFERROR(SUMPRODUCT(LARGE({OS},{{1,2,3}}))/SUM({OS}),0)", "0.0%",
     '=IF(Q{r}>0.6,"Dependent on few branches","Healthy spread")'),
    ("Avg diamond price / carat", f"=IFERROR({K('Diamond Jewellery Sales')}/{K('Diamond Carats Sold')},0)", TK,
     '="Value of each carat sold"'),
]
for i, (lab, f_, nf, verdict) in enumerate(stats):
    r = 138 + i * 2
    merge(f"N{r}:P{r}", lab, font(9, True, NAVY), "FFFFFF", al=Alignment(horizontal="left", vertical="center", indent=1, wrap_text=True), br=box)
    merge(f"Q{r}:S{r}", f_, font(12, True, GOLD), "FFFFFF", nf=nf, br=box)
    merge(f"N{r+1}:S{r+1}", verdict.format(r=r), font(8, False, GREY, True), "FFFFFF", al=Alignment(horizontal="left", vertical="center", indent=1), br=box)
d.row_dimensions[152].height = 8

# Footer
merge("B154:S154", f"100% formula-driven Excel · Sample data: {N:,} transactions, 6 outlets, 2024–2025", font(8, False, GREY, True), al=Alignment(horizontal="center", vertical="center"))

d.freeze_panes = "A6"
d.page_setup.orientation = "portrait"; d.page_setup.fitToWidth = 1; d.page_setup.fitToHeight = 0
d.sheet_properties.pageSetUpPr.fitToPage = True
d.print_area = "A1:T155"
from openpyxl.worksheet.pagebreak import Break
d.row_breaks.append(Break(id=96))

# ---------------------------------------------------------------- Read Me
notes.column_dimensions["A"].width = 110
lines = [("Jewellery Sales Analytics Dashboard — how it works", True),
         ("", False),
         ("1. Dashboard: pick Year / Outlet / Channel / Category in the white boxes (row 5). Every KPI, chart, table and insight recalculates.", False),
         ("2. Analysis: the calculation engine. Every number is a SUMIFS / COUNTIFS formula reading the Data sheet with the dashboard filters.", False),
         ("3. Data: one row per invoice (Excel Table 'SalesData'). Paste a real ERP export into columns A,B,G:P,R,T,W:Y; grey formula columns fill themselves.", False),
         ("4. Targets: monthly sales target per outlet (blue = input). Edit to change Target Achievement.", False),
         ("5. Lists: dropdown values and price-band limits (blue = input).", False),
         ("", False),
         ("Data note: all transactions, names and targets are SAMPLE (synthetic) data generated for demonstration. They are not real company figures.", True),
         ("Assumptions used to generate the sample: wedding/Eid/Pohela Boishakh seasonality, Fri/Sat peak days, +13% volume growth in 2025, cost ratios by stone type.", False),
         ("Colour code: blue text = inputs, black = formulas, green = cross-sheet links.", False)]
for i, (t, b) in enumerate(lines, 1):
    c = notes.cell(i, 1, t); c.font = font(13 if i == 1 else 10, b, NAVY if b else "1F2937"); c.alignment = Alignment(wrap_text=True)

wb.move_sheet("Read Me", offset=-4)
wb.active = 0
wb.save(OUT)
print("saved", OUT, "rows", N)
