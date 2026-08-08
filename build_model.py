"""D2C Profitability Model — fully formula-driven Excel workbook.
Sheets: Inputs | P&L | Scenarios | Sensitivity | BreakEven | MonteCarlo | Dashboard
Industry color coding: blue = inputs, black = formulas, green = cross-sheet links."""
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.formatting.rule import CellIsRule, ColorScaleRule
from openpyxl.utils import get_column_letter

ARIAL = "Arial"
BLUE = Font(name=ARIAL, color="0000FF")
BLACK = Font(name=ARIAL)
GREEN = Font(name=ARIAL, color="008000")
BOLD = Font(name=ARIAL, bold=True)
HDR = Font(name=ARIAL, bold=True, color="FFFFFF", size=12)
HDR_FILL = PatternFill("solid", start_color="1F3864")
YEL = PatternFill("solid", start_color="FFFF00")
GREY = PatternFill("solid", start_color="F2F2F2")
thin = Side(style="thin", color="BFBFBF")
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)
INR = '#,##0;(#,##0);"-"'
PCT = '0.0%;(0.0%);"-"'

wb = Workbook()

def style_header(ws, cell, text, span=None):
    ws[cell] = text; ws[cell].font = HDR; ws[cell].fill = HDR_FILL
    if span: ws.merge_cells(span)

def lbl(ws, cell, text, bold=False):
    ws[cell] = text; ws[cell].font = BOLD if bold else BLACK

def inp(ws, cell, val, fmt=INR, yellow=True):
    c = ws[cell]; c.value = val; c.font = BLUE; c.number_format = fmt
    if yellow: c.fill = YEL
    c.border = BORDER

def fml(ws, cell, formula, fmt=INR, font=BLACK):
    c = ws[cell]; c.value = formula; c.font = font; c.number_format = fmt; c.border = BORDER

# ============ SHEET 1: INPUTS ============
ws = wb.active; ws.title = "Inputs"
style_header(ws, "A1", "MODEL INPUTS — D2C DENIM BRAND (all yellow cells editable)", "A1:D1")
rows = [
 ("Average Selling Price (INR/unit)", 1899, INR),
 ("Monthly Units Sold (base)", 850, INR),
 ("COGS per Unit (INR)", 720, INR),
 ("Return Rate (% of orders)", 0.12, PCT),
 ("Refund Cost per Return (INR)", 180, INR),   # reverse logistics
 ("Monthly Ad Spend (INR)", 240000, INR),
 ("CAC — blended (INR/new customer)", 410, INR),
 ("Shipping Cost per Order (INR)", 85, INR),
 ("Payment Gateway Fee (% of revenue)", 0.021, PCT),
 ("Packaging per Order (INR)", 38, INR),
 ("Fixed Overheads / month (INR)", 95000, INR),
 ("Monthly Revenue Growth (%)", 0.05, PCT),
]
r = 3
lbl(ws, "A2", "Driver", True); lbl(ws, "B2", "Value", True)
for name, val, fmt in rows:
    lbl(ws, f"A{r}", name); inp(ws, f"B{r}", val, fmt); r += 1
ws.column_dimensions["A"].width = 38; ws.column_dimensions["B"].width = 14

# named ranges via defined names
from openpyxl.workbook.defined_name import DefinedName
names = ["ASP","Units","COGS_u","RetRate","RefundCost","AdSpend","CAC","ShipCost","PGFee","PackCost","FixedOH","Growth"]
for i, nm in enumerate(names):
    wb.defined_names[nm] = DefinedName(nm, attr_text=f"Inputs!$B${3+i}")

# ============ SHEET 2: P&L (12-month) ============
ws = wb.create_sheet("P&L")
style_header(ws, "A1", "MONTHLY P&L — 12 MONTH PROJECTION (INR)", "A1:N1")
months = [f"M{i}" for i in range(1, 13)]
lbl(ws, "A3", "Line Item", True)
for j, m in enumerate(months):
    c = ws.cell(row=3, column=2+j, value=m); c.font = BOLD; c.fill = GREY; c.border = BORDER
ws.cell(row=3, column=14, value="FY Total").font = BOLD
ws.cell(row=3, column=14).fill = GREY

items = [
 ("Units Sold",          lambda col, j: "=Units" if j==0 else f"={get_column_letter(col-1)}4*(1+Growth)", INR),
 ("Gross Revenue",       lambda col, j: f"={get_column_letter(col)}4*ASP", INR),
 ("Returns (units)",     lambda col, j: f"={get_column_letter(col)}4*RetRate", INR),
 ("Net Revenue",         lambda col, j: f"=({get_column_letter(col)}4-{get_column_letter(col)}6)*ASP", INR),
 ("COGS",                lambda col, j: f"=({get_column_letter(col)}4-{get_column_letter(col)}6)*COGS_u", INR),
 ("Reverse Logistics",   lambda col, j: f"={get_column_letter(col)}6*RefundCost", INR),
 ("Gross Profit",        lambda col, j: f"={get_column_letter(col)}7-{get_column_letter(col)}8-{get_column_letter(col)}9", INR),
 ("Gross Margin %",      lambda col, j: f"=IFERROR({get_column_letter(col)}10/{get_column_letter(col)}7,0)", PCT),
 ("Ad Spend",            lambda col, j: "=AdSpend", INR),
 ("Shipping",            lambda col, j: f"={get_column_letter(col)}4*ShipCost", INR),
 ("Payment Gateway",     lambda col, j: f"={get_column_letter(col)}7*PGFee", INR),
 ("Packaging",           lambda col, j: f"={get_column_letter(col)}4*PackCost", INR),
 ("Fixed Overheads",     lambda col, j: "=FixedOH", INR),
 ("EBITDA",              lambda col, j: f"={get_column_letter(col)}10-SUM({get_column_letter(col)}12:{get_column_letter(col)}16)", INR),
 ("EBITDA Margin %",     lambda col, j: f"=IFERROR({get_column_letter(col)}17/{get_column_letter(col)}7,0)", PCT),
 ("TACOS %",             lambda col, j: f"=IFERROR({get_column_letter(col)}12/{get_column_letter(col)}7,0)", PCT),
]
for i, (name, gen, fmt) in enumerate(items):
    rr = 4 + i
    lbl(ws, f"A{rr}", name, name in ("Gross Profit","EBITDA"))
    for j in range(12):
        col = 2 + j
        fml(ws, f"{get_column_letter(col)}{rr}", gen(col, j), fmt)
    # FY total
    if fmt == INR:
        fml(ws, f"N{rr}", f"=SUM(B{rr}:M{rr})", INR, BOLD)
    else:
        fml(ws, f"N{rr}", f"=IFERROR(N{ {'Gross Margin %':10,'EBITDA Margin %':17,'TACOS %':12}.get(name,10) }/N7,0)" if name!="Units Sold" else f"=SUM(B{rr}:M{rr})", PCT, BOLD)
# fix FY pct formulas explicitly
fml(ws, "N11", "=IFERROR(N10/N7,0)", PCT, BOLD)
fml(ws, "N18", "=IFERROR(N17/N7,0)", PCT, BOLD)
fml(ws, "N19", "=IFERROR(N12/N7,0)", PCT, BOLD)
ws.column_dimensions["A"].width = 22
for j in range(2, 15): ws.column_dimensions[get_column_letter(j)].width = 11

# Health flag
lbl(ws, "A21", "HEALTH FLAG", True)
fml(ws, "B21", '=IF(N17<0,"LOSS-MAKING",IF(N19>0.15,"TACOS > 15% — CHECK AD EFFICIENCY","HEALTHY"))', "General", BOLD)
ws["B21"].alignment = Alignment(horizontal="left")
# conditional formatting on EBITDA row + flag
ws.conditional_formatting.add("B17:N17", CellIsRule(operator="lessThan", formula=["0"], fill=PatternFill("solid", start_color="FFC7CE")))
ws.conditional_formatting.add("B19:N19", CellIsRule(operator="greaterThan", formula=["0.15"], fill=PatternFill("solid", start_color="FFEB9C")))
ws.conditional_formatting.add("B21", CellIsRule(operator="equal", formula=['"HEALTHY"'], fill=PatternFill("solid", start_color="C6EFCE")))
ws.conditional_formatting.add("B21", CellIsRule(operator="equal", formula=['"LOSS-MAKING"'], fill=PatternFill("solid", start_color="FFC7CE")))

# ============ SHEET 3: SCENARIOS ============
ws = wb.create_sheet("Scenarios")
style_header(ws, "A1", "SCENARIO MANAGER — Base / Bull / Bear (select in B3)", "A1:F1")
lbl(ws, "A3", "Active Scenario (1=Base, 2=Bull, 3=Bear)", True)
inp(ws, "B3", 1, "0")
lbl(ws, "A5", "Driver", True); lbl(ws, "B5", "Base", True); lbl(ws, "C5", "Bull", True); lbl(ws, "D5", "Bear", True); lbl(ws, "E5", "Active", True)
scen = [
 ("ASP (INR)",        1899, 1999, 1749, INR),
 ("Monthly Units",     850, 1100,  600, INR),
 ("COGS / unit",       720,  690,  780, INR),
 ("Return Rate",      0.12, 0.09, 0.17, PCT),
 ("Ad Spend / month",240000,300000,180000, INR),
 ("Growth / month",   0.05, 0.08, 0.01, PCT),
]
for i,(nm,b,u,brr,fmt) in enumerate(scen):
    rr = 6+i
    lbl(ws, f"A{rr}", nm)
    inp(ws, f"B{rr}", b, fmt); inp(ws, f"C{rr}", u, fmt); inp(ws, f"D{rr}", brr, fmt)
    fml(ws, f"E{rr}", f"=CHOOSE($B$3,B{rr},C{rr},D{rr})", fmt, GREEN)
lbl(ws, "A13", "Scenario FY EBITDA (annualised quick calc)", True)
# quick FY EBITDA using active scenario drivers with geometric unit growth
fml(ws, "B13",
    "=SUMPRODUCT(E7*(1+E11)^(ROW(INDIRECT(\"1:12\"))-1)*((E6*(1-E9))-(E8*(1-E9))-(E9*RefundCost)))"
    "-12*(E10+FixedOH)-SUMPRODUCT(E7*(1+E11)^(ROW(INDIRECT(\"1:12\"))-1))*(ShipCost+PackCost)"
    "-SUMPRODUCT(E7*(1+E11)^(ROW(INDIRECT(\"1:12\"))-1)*(1-E9)*E6)*PGFee", INR, BOLD)
lbl(ws, "A14", "Note: P&L sheet uses Inputs sheet; this block compares scenarios standalone.")
ws.column_dimensions["A"].width = 38
for c in "BCDE": ws.column_dimensions[c].width = 13

# ============ SHEET 4: SENSITIVITY ============
ws = wb.create_sheet("Sensitivity")
style_header(ws, "A1", "2-WAY SENSITIVITY — Monthly EBITDA (INR) | Price vs Units", "A1:J1")
lbl(ws, "A3", "Formula: EBITDA(price, units) at month-1 economics", )
prices = [1599, 1699, 1799, 1899, 1999, 2099, 2199]
units  = [500, 650, 800, 950, 1100, 1250]
lbl(ws, "A5", "Units \\ Price", True); ws["A5"].fill = GREY
for j,p in enumerate(prices):
    c = ws.cell(row=5, column=2+j, value=p); c.font = BLUE; c.fill = YEL; c.number_format = INR; c.border=BORDER
for i,u in enumerate(units):
    c = ws.cell(row=6+i, column=1, value=u); c.font = BLUE; c.fill = YEL; c.number_format = INR; c.border=BORDER
for i in range(len(units)):
    for j in range(len(prices)):
        rr, cc = 6+i, 2+j
        P = f"{get_column_letter(cc)}$5"; U = f"$A{rr}"
        f = (f"=({U}*(1-RetRate))*({P}-COGS_u)-{U}*RetRate*RefundCost"
             f"-AdSpend-{U}*(ShipCost+PackCost)-({U}*(1-RetRate)*{P})*PGFee-FixedOH")
        fml(ws, f"{get_column_letter(cc)}{rr}", f, INR)
ws.conditional_formatting.add(f"B6:{get_column_letter(1+len(prices))}{5+len(units)}",
    ColorScaleRule(start_type="min", start_color="F8696B", mid_type="num", mid_value=0, mid_color="FFEB84", end_type="max", end_color="63BE7B"))
ws.column_dimensions["A"].width = 14
for j in range(2, 10): ws.column_dimensions[get_column_letter(j)].width = 11

# ============ SHEET 5: BREAK-EVEN ============
ws = wb.create_sheet("BreakEven")
style_header(ws, "A1", "BREAK-EVEN ANALYSIS", "A1:D1")
lbl(ws, "A3", "Contribution per unit (net of returns, variable costs)", True)
fml(ws, "B3", "=(1-RetRate)*(ASP-COGS_u)-RetRate*RefundCost-(ShipCost+PackCost)-(1-RetRate)*ASP*PGFee", INR, BOLD)
lbl(ws, "A4", "Total fixed costs / month (Ad + Overheads)")
fml(ws, "B4", "=AdSpend+FixedOH", INR)
lbl(ws, "A5", "Break-even units / month", True)
fml(ws, "B5", "=IFERROR(ROUNDUP(B4/B3,0),\"n/a\")", INR, BOLD)
lbl(ws, "A6", "Break-even revenue / month")
fml(ws, "B6", "=IFERROR(B5*ASP,\"n/a\")", INR)
lbl(ws, "A7", "Margin of safety vs current units", True)
fml(ws, "B7", "=IFERROR((Units-B5)/Units,\"n/a\")", PCT, BOLD)
lbl(ws, "A9", "Units", True); lbl(ws, "B9", "Profit (INR)", True)
for i in range(13):
    u = 200 + i*100
    rr = 10+i
    fml(ws, f"A{rr}", f"={u}", INR)
    fml(ws, f"B{rr}", f"=A{rr}*$B$3-$B$4", INR)
ws.column_dimensions["A"].width = 40; ws.column_dimensions["B"].width = 15

# line chart for break-even
from openpyxl.chart import LineChart, Reference
ch = LineChart(); ch.title = "Profit vs Units Sold (Break-even where line crosses 0)"
data = Reference(ws, min_col=2, min_row=9, max_row=22)
cats = Reference(ws, min_col=1, min_row=10, max_row=22)
ch.add_data(data, titles_from_data=True); ch.set_categories(cats)
ch.height = 9; ch.width = 18
ws.add_chart(ch, "D3")

# ============ SHEET 6: MONTE CARLO ============
ws = wb.create_sheet("MonteCarlo")
style_header(ws, "A1", "MONTE CARLO (LITE) — 500 trials of Monthly EBITDA | Press F9 to re-simulate", "A1:F1")
lbl(ws, "A3", "Randomized: Units ~ N(base, 15%), Return rate ~ N(base, 20%), ASP discount U(0%, 12%)")
lbl(ws, "A5", "Trial", True); lbl(ws, "B5", "Units", True); lbl(ws, "C5", "RetRate", True); lbl(ws, "D5", "Eff. ASP", True); lbl(ws, "E5", "EBITDA", True)
NT = 500
for i in range(NT):
    rr = 6+i
    fml(ws, f"A{rr}", f"={i+1}", "0")
    fml(ws, f"B{rr}", "=MAX(0,NORMINV(RAND(),Units,Units*0.15))", INR)
    fml(ws, f"C{rr}", "=MIN(0.5,MAX(0,NORMINV(RAND(),RetRate,RetRate*0.2)))", PCT)
    fml(ws, f"D{rr}", "=ASP*(1-RAND()*0.12)", INR)
    fml(ws, f"E{rr}", f"=(B{rr}*(1-C{rr}))*(D{rr}-COGS_u)-B{rr}*C{rr}*RefundCost-AdSpend-B{rr}*(ShipCost+PackCost)-(B{rr}*(1-C{rr})*D{rr})*PGFee-FixedOH", INR)
lbl(ws, "G5", "SIMULATION SUMMARY", True)
stats = [("Mean EBITDA","=AVERAGE(E6:E505)",INR),("Median","=MEDIAN(E6:E505)",INR),
         ("P10 (downside)","=PERCENTILE(E6:E505,0.1)",INR),("P90 (upside)","=PERCENTILE(E6:E505,0.9)",INR),
         ("Std Dev","=STDEV(E6:E505)",INR),("P(EBITDA < 0)","=COUNTIF(E6:E505,\"<0\")/COUNT(E6:E505)",PCT)]
for i,(nm,f,fmt) in enumerate(stats):
    lbl(ws, f"G{6+i}", nm); fml(ws, f"H{6+i}", f, fmt, BOLD)
ws.column_dimensions["G"].width = 18; ws.column_dimensions["H"].width = 14

# ============ SHEET 7: DASHBOARD ============
ws = wb.create_sheet("Dashboard", 0)
style_header(ws, "A1", "D2C PROFITABILITY MODEL — EXECUTIVE DASHBOARD", "A1:F1")
lbl(ws, "A3", "FY Net Revenue", True);    fml(ws, "B3", "='P&L'!N7", INR, GREEN)
lbl(ws, "A4", "FY Gross Profit", True);   fml(ws, "B4", "='P&L'!N10", INR, GREEN)
lbl(ws, "A5", "FY EBITDA", True);         fml(ws, "B5", "='P&L'!N17", INR, GREEN)
lbl(ws, "A6", "FY EBITDA Margin", True);  fml(ws, "B6", "='P&L'!N18", PCT, GREEN)
lbl(ws, "A7", "FY TACOS", True);          fml(ws, "B7", "='P&L'!N19", PCT, GREEN)
lbl(ws, "A8", "Break-even Units/mo", True); fml(ws, "B8", "=BreakEven!B5", INR, GREEN)
lbl(ws, "A9", "Margin of Safety", True);  fml(ws, "B9", "=BreakEven!B7", PCT, GREEN)
lbl(ws, "A10", "Health Flag", True);      fml(ws, "B10", "='P&L'!B21", "General", BOLD)
ws.conditional_formatting.add("B5", CellIsRule(operator="lessThan", formula=["0"], fill=PatternFill("solid", start_color="FFC7CE")))
ws.conditional_formatting.add("B7", CellIsRule(operator="greaterThan", formula=["0.15"], fill=PatternFill("solid", start_color="FFEB9C")))
ws.conditional_formatting.add("B10", CellIsRule(operator="equal", formula=['"HEALTHY"'], fill=PatternFill("solid", start_color="C6EFCE")))
ws.column_dimensions["A"].width = 24; ws.column_dimensions["B"].width = 16
lbl(ws, "A12", "How to use:", True)
for i, t in enumerate(["1. Edit yellow cells on Inputs sheet — everything recalculates.",
                       "2. Scenarios sheet: set B3 to 1/2/3 for Base/Bull/Bear comparison.",
                       "3. Sensitivity: price x units EBITDA grid with heatmap.",
                       "4. MonteCarlo: press F9 to re-run 500 randomized trials.",
                       "5. Blue = inputs | Black = formulas | Green = cross-sheet links."]):
    lbl(ws, f"A{13+i}", t)

# revenue chart on dashboard
ch2 = LineChart(); ch2.title = "Monthly Net Revenue & EBITDA"
pl = wb["P&L"]
d1 = Reference(pl, min_col=1, min_row=7, max_col=13, max_row=7)
d2 = Reference(pl, min_col=1, min_row=17, max_col=13, max_row=17)
ch2.add_data(d1, titles_from_data=True, from_rows=True)
ch2.add_data(d2, titles_from_data=True, from_rows=True)
ch2.height = 9; ch2.width = 20
ws.add_chart(ch2, "D3")

wb.save("D2C_Profitability_Model.xlsx")
print("saved")
