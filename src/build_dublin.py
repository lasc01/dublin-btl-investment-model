"""Builds the Dublin 2-bed buy-to-let 10-year investment model (Excel) with openpyxl.
Every number is a live formula driven by the Assumptions tab. Includes Irish tax
(income tax, USC, PRSI on rental profit with loss carry-forward; CGT on exit).
Run: python src/build_dublin.py [output_path]
"""
import os, sys
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.chart import LineChart, BarChart, Reference
from openpyxl.formatting.rule import ColorScaleRule, CellIsRule
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.utils import get_column_letter as CL

HERE = os.path.dirname(os.path.abspath(__file__))
OUT = sys.argv[1] if len(sys.argv) > 1 else os.path.join(HERE, "..", "model", "Dublin_BTL_10yr_Investment_Model.xlsx")

F = "Arial"
NAVY = "1F4E3D"   # deep green for Dublin
f_base = Font(name=F, size=10)
f_bold = Font(name=F, size=10, bold=True)
f_title = Font(name=F, size=15, bold=True, color=NAVY)
f_sub = Font(name=F, size=10, italic=True, color="595959")
f_hdr = Font(name=F, size=10, bold=True, color="FFFFFF")
f_in = Font(name=F, size=10, color="0000FF")
f_inb = Font(name=F, size=10, color="0000FF", bold=True)
f_link = Font(name=F, size=10, color="008000")
f_note = Font(name=F, size=9, italic=True, color="595959")
fill_hdr = PatternFill("solid", fgColor=NAVY)
fill_sec = PatternFill("solid", fgColor="E2EFDA")
fill_key = PatternFill("solid", fgColor="FFFF00")
fill_in = PatternFill("solid", fgColor="FFF2CC")
fill_kpi = PatternFill("solid", fgColor="F2F2F2")
thin = Side(style="thin", color="BFBFBF")
box = Border(left=thin, right=thin, top=thin, bottom=thin)
topline = Border(top=Side(style="thin", color="000000"))
wrap = Alignment(wrap_text=True, vertical="top")
center = Alignment(horizontal="center", vertical="center")

CUR = '€#,##0;(€#,##0);"-"'
CUR2 = '€#,##0.00;(€#,##0.00);"-"'
PCT = '0.0%;(0.0%);"-"'
PCT2 = '0.00%;(0.00%);"-"'
MULT = '0.00"x";(0.00"x");"-"'
NUM = '#,##0;(#,##0);"-"'
YR = '0'

wb = Workbook()

def style_ws(ws):
    ws.sheet_view.showGridLines = False

def put(ws, ref, val, font=f_base, fmt=None, fill=None, align=None, border=None):
    c = ws[ref]
    if font is f_note and isinstance(val, str) and val.startswith("="):
        val = "Calc: " + val[1:].strip()
    c.value = val
    c.font = font
    if fmt: c.number_format = fmt
    if fill: c.fill = fill
    if align: c.alignment = align
    if border: c.border = border
    return c

def section(ws, row, text, c1=1, c2=8):
    for c in range(c1, c2 + 1):
        ws.cell(row=row, column=c).fill = fill_hdr
    ws.cell(row=row, column=c1, value=text).font = f_hdr

# =====================================================================
# ASSUMPTIONS
# =====================================================================
A = wb.active
A.title = "Assumptions"
style_ws(A)
A.column_dimensions["A"].width = 50
for col, w in zip("BCDEF", [16, 14, 14, 14, 3]):
    A.column_dimensions[col].width = w
A.column_dimensions["G"].width = 100
put(A, "A1", "Dublin Buy-to-Let: Assumptions & Scenario Inputs", f_title)
put(A, "A2", "Blue = hardcoded input (edit these). Black = formula. Yellow fill = key assumption. All other tabs recalculate from this sheet.", f_sub)

AS = {}
def arow(r, key, label, val, fmt, note="", is_input=True, key_fill=False):
    put(A, f"A{r}", label)
    c = put(A, f"B{r}", val, f_in if is_input else f_base, fmt)
    if is_input:
        c.fill = fill_key if key_fill else fill_in
    c.border = box
    if note:
        put(A, f"G{r}", note, f_note)
    AS[key] = f"Assumptions!$B${r}"

section(A, 4, "1. PROPERTY & ACQUISITION", 1, 7)
arow(5, "price", "Purchase price (€): typical Dublin city 2-bed apartment", 425000, CUR,
     "Dublin 1/2/7/8 2-bed resale listings mostly €385k-€450k (Daft, Nov 2026). CSO: Dublin prices +3.9% y/y (Sep 2026). Verify against Property Price Register comps.", key_fill=True)
arow(6, "dp_pct", "Deposit (% of price)", 0.30, PCT, "Central Bank macroprudential rules cap buy-to-let lending at 70% LTV (AIB, BOI lending criteria).", key_fill=True)
arow(7, "dp", "Deposit (€)", f"=B5*B6", CUR, "= Price x Deposit %", False)
arow(8, "loan", "Mortgage principal (€)", "=B5-B7", CUR, "= Price - Deposit", False)
arow(9, "ltv", "Loan-to-value", "=B8/B5", PCT, "= Loan / Price", False)
arow(10, "stamp", "Stamp duty (€)", "=MIN(B5,1000000)*0.01+MAX(0,MIN(B5,1500000)-1000000)*0.02+MAX(0,B5-1500000)*0.06", CUR,
     "Residential stamp duty: 1% to €1M, 2% €1M-€1.5M, 6% above €1.5M.", False)
arow(11, "legal", "Buyer's solicitor (€, incl. 23% VAT)", 3075, CUR, "Estimate: €2,500 + VAT. Get quotes.")
arow(12, "survey", "Survey & valuation (€)", 500, CUR, "Estimate.")
arow(13, "banklegal", "Lender's legal fee, buy-to-let (€, incl. VAT)", 1169, CUR, "BTL borrowers reimburse the bank's legal costs (e.g. €950 + VAT, BOI/ICS terms).")
arow(14, "fitout", "Furnishing / fit-out (€)", 6000, CUR, "Furniture & appliances. Claimable as capital allowances (12.5% a year over 8 years).")
arow(15, "acq", "Acquisition costs for CGT base (€)", "=B10+B11+B12+B13", CUR, "= Stamp + legal + survey + lender legal (allowable incidental costs)", False)
arow(16, "equity0", "TOTAL INITIAL EQUITY (Year 0 outflow)", "=B7+B15+B14", CUR, "= Deposit + acquisition costs + fit-out", False)
A["A16"].font = f_bold; A["B16"].font = f_bold

section(A, 18, "2. FINANCING", 1, 7)
arow(19, "r1", "Mortgage rate (annual, buy-to-let variable)", 0.05, PCT2,
     "BOI BTL example at 4.85% variable; ICS 5.45% (<=70% LTV); AIB SVR 5.20%. ECB deposit rate 2.50% (held Oct 2026 after a Sept hike).", key_fill=True)
arow(20, "spread", "Rate change from Year 6 (+/-)", 0.0, PCT2, "Variable-rate risk lever: e.g. +1.00% stresses a higher ECB cycle from 2032.")
arow(21, "r2", "Mortgage rate from Year 6", "=B19+B20", PCT2, "= Rate + change", False)
arow(22, "amort", "Mortgage term (years)", 30, NUM, "BOI offers BTL terms up to 30 years (AIB up to 25). Shorter term = higher payment.", key_fill=True)
arow(23, "term", "Years before rate change", 5, NUM, "Rate in row 21 applies after this year.")
arow(24, "rm1", "Monthly rate, Years 1-5", "=B19/12", '0.00000%', "Irish mortgages: monthly compounding (r/12)", False)
arow(25, "rm2", "Monthly rate, after change", "=B21/12", '0.00000%', "", False)
arow(26, "pmt1", "Monthly repayment, Years 1-5", "=PMT(B24,B22*12,-B8)", CUR2, "= PMT(r/12, term x 12, -loan)", False)
arow(27, "bal_term", "Loan balance at rate change", "=-FV(B24,B23*12,-B26,B8)", CUR, "= -FV(r/12, years x 12, -payment, loan)", False)
arow(28, "pmt2", "Monthly repayment after rate change", "=PMT(B25,(B22-B23)*12,-B27)", CUR2, "Re-amortized over the remaining term", False)

section(A, 30, "3. RENT & OPERATING COSTS", 1, 7)
arow(31, "rent", "Monthly rent, Year 1 (€)", 2650, CUR,
     "Daft.ie: Dublin 2-bed apartment average €2,634/month (Q2 2026). RTB new-tenancy Dublin 2-bed (73 m2) avg €2,241 (Q4 2025). Verify comps.", key_fill=True)
arow(32, "vac", "Vacancy & re-letting loss (% of rent)", 0.03, PCT, "Dublin rental availability is extremely tight; 3% covers changeover gaps and arrears.", key_fill=True)
arow(33, "cap", "Annual rent increase cap", 0.02, PCT, "National rent control from 1 Mar 2026: increases limited to 2% or CPI if lower (RTB).")
arow(34, "cpi", "CPI assumption (for rent cap test)", 0.025, PCT, "ESRI forecasts inflation of 3.6% (2026) and 3.3% (2027); 2.5% assumed longer run, so the 2% cap binds.")
arow(35, "cycle", "Rent reset to market after (years)", 6, NUM, "New tenancies from 1 Mar 2026 are 6-year Tenancies of Minimum Duration; rent may reset to market at the end of the cycle.")
put(A, "A36", "Operating costs (annual, Year 1):", f_bold)
arow(37, "svc", "   Apartment service charge / OMC fee (€)", 2400, CUR, "Typical Dublin 2-bed: ~€2,000-€3,000/yr (Irish Times reader case: €2,750 in 2026). Deductible.")
arow(38, "lpt", "   Local Property Tax (€)", 428, CUR, "LPT band 4 (€420,001-€525,000) basic charge €428 (2026-2030 bands). NOT deductible against rental income.")
arow(39, "ins", "   Landlord insurance (€)", 300, CUR, "Contents & liability; building cover via OMC. Deductible.")
arow(40, "rm", "   Repairs & maintenance (€)", 1000, CUR, "Estimate. Deductible.")
arow(41, "admin", "   RTB registration & accountancy (€)", 440, CUR, "RTB €40 + accountant ~€400 for the Form 11 rental schedule. Deductible.")
arow(42, "mgmt", "   Letting/management fee (% of EGI)", 0.0, PCT, "0% = self-managed. Agents typically charge 10-12% + VAT; set ~0.13 to test.")
arow(43, "opex_g", "   Cost growth (% per year)", 0.03, PCT, "Service charges have risen faster than CPI (e.g. +50% in 7 years in the Irish Times case).")
arow(44, "opexY1", "   Total Year-1 operating costs (€)", "=B37+B38+B39+B40+B41+B42*B31*12*(1-B32)", CUR, "", False)
arow(45, "opexY1pct", "   As % of Year-1 effective rent", "=B44/(B31*12*(1-B32))", PCT, "", False)

section(A, 47, "4. IRISH TAX (individual landlord)", 1, 7)
arow(48, "taxon", "Include tax (1 = yes, 0 = pre-tax only)", 1, NUM, "Rental profit is taxed at the landlord's marginal rate; principal repayments are NOT deductible.", key_fill=True)
arow(49, "it", "Income tax, marginal rate", 0.40, PCT, "Higher rate 40% (most BTL buyers are higher-rate taxpayers). Set 0.20 if within the standard band.")
arow(50, "usc", "USC, marginal rate", 0.03, PCT, "3% band (to ~€70k); 8% above. Set 0.08 for higher earners.")
arow(51, "prsi", "PRSI on rental income", 0.045, PCT, "Class A/S ~4.35% from Oct 2026, rising 0.15% from Oct 2027 (4.5% used for the hold).")
arow(52, "marg", "Combined marginal rate on rental profit", "=B49+B50+B51", PCT, "= Income tax + USC + PRSI", False)
arow(53, "carate", "Capital allowance rate on fit-out", 0.125, PCT, "Wear & tear: 12.5% a year for 8 years.")
arow(54, "rprir", "Residential Premises Rental Income Relief, 2027 (€ max)", 1000, CUR, "Credit of up to €1,000 (20% of net rental income, capped at tax due) for 2026-2027; only Year 1 (2027) falls in the hold. Clawed back if not let for 4 years.")
arow(55, "cgt", "Capital gains tax rate", 0.33, PCT, "CGT 33% on the gain after allowable costs; no indexation relief.")
arow(56, "cgtex", "CGT annual exemption (€)", 1270, CUR, "Personal exemption per year.")

section(A, 58, "5. EXIT & RETURN HURDLE", 1, 7)
arow(59, "hold", "Holding period (years, 1-10)", 10, NUM, "Model grid supports exit in any year 1-10.", key_fill=True)
arow(60, "sell", "Selling costs (% of sale price)", 0.025, PCT, "Agent ~1.5% + VAT plus legal and marketing.")
arow(61, "hurdle", "Hurdle / discount rate (after-tax equity)", 0.07, PCT, "Same 7% hurdle as the Toronto model for comparability.")
arow(62, "scen", "ACTIVE SCENARIO (Bear / Base / Bull)", "Base", None, "Drop-down. Drives Model and Amortization. Dashboard always shows all three.", key_fill=True)
A["B62"].alignment = center
dv = DataValidation(type="list", formula1='"Bear,Base,Bull"', allow_blank=False)
A.add_data_validation(dv); dv.add("B62")

section(A, 64, "6. PRICE & MARKET-RENT SCENARIOS (research-justified; see Research tab)", 1, 7)
for i, h in enumerate(["Driver", "Bear", "Base", "Bull", "ACTIVE"]):
    c = A.cell(row=65, column=1 + i, value=h); c.font = f_bold; c.fill = fill_sec; c.border = box
    if i: c.alignment = center
A.cell(row=65, column=7, value="Justification (summary)").font = f_bold
A.cell(row=65, column=7).fill = fill_sec
scen_rows = [
    (66, "app1", "Price appreciation, Year 1 (2027)", [-0.03, 0.025, 0.04],
     "CSO Dublin +3.9% y/y (Sep 2026) and decelerating; Daft: Dublin transaction prices fell 2.3% y/y in June. Bear: ESRI's 17% overvaluation starts to unwind."),
    (67, "app2", "Price appreciation, Year 2 (2028)", [-0.05, 0.03, 0.05],
     "Base: in line with income growth. Bull: supply still short of need (CBI: 41k completions 2027 vs ~50k needed). Bear: affordability limits bite (avg price 8x earnings)."),
    (68, "app3", "Price appreciation, Years 3-10 (2029-2036)", [0.01, 0.03, 0.045],
     "Base ~ nominal income growth; population +1.2%/yr supports demand. Bull: chronic undersupply persists. Bear: slow drift after correction (real decline)."),
    (69, "mrg2", "Market-rent growth, Year 2", [-0.01, 0.03, 0.04],
     "Daft: Dublin rents +3% (2025); rent inflation slowing as availability recovers (Q3 2026). Only matters at reset; sitting-tenant rent is capped."),
    (70, "mrg3", "Market-rent growth, Years 3-10", [0.015, 0.03, 0.04],
     "Market rent drives the Year-7 reset. Base assumes rents grow with wages; Bear assumes supply catch-up."),
]
for r, key, label, vals, note in scen_rows:
    put(A, f"A{r}", label)
    for j, v in enumerate(vals):
        c = A.cell(row=r, column=2 + j, value=v); c.font = f_in; c.fill = fill_in; c.number_format = PCT; c.border = box
    act = A.cell(row=r, column=5, value=f"=INDEX(B{r}:D{r},MATCH($B$62,$B$65:$D$65,0))")
    act.font = f_bold; act.number_format = PCT; act.border = box; act.fill = fill_kpi
    put(A, f"G{r}", note, f_note)
    AS[key] = f"Assumptions!$E${r}"
    for j, s in enumerate(["bear", "base", "bull"]):
        AS[f"{key}_{s}"] = f"Assumptions!${CL(2+j)}${r}"
put(A, "A71", "Implied 10-year price CAGR")
put(A, "A72", "Implied Year-10 value (€)")
for j in range(4):
    col = CL(2 + j)
    c = A.cell(row=71, column=2 + j, value=f"=((1+{col}66)*(1+{col}67)*(1+{col}68)^8)^(1/10)-1"); c.number_format = PCT2; c.font = f_bold; c.border = box
    c = A.cell(row=72, column=2 + j, value=f"=$B$5*(1+{col}66)*(1+{col}67)*(1+{col}68)^8"); c.number_format = CUR; c.border = box
put(A, "G71", "= [(1+Y1) x (1+Y2) x (1+Y3-10)^8]^(1/10) - 1", f_note)
A.freeze_panes = "B4"

# =====================================================================
# MODEL
# =====================================================================
M = wb.create_sheet("Model")
style_ws(M)
M.column_dimensions["A"].width = 42
M.column_dimensions["B"].width = 56
for i in range(3, 14):
    M.column_dimensions[CL(i)].width = 13
put(M, "A1", "10-Year Buy-to-Let Model with Irish Tax (active scenario)", f_title)
M["A2"] = '="Scenario: "&Assumptions!$B$62&"  |  Price "&TEXT(Assumptions!$B$5,"€#,##0")&"  |  Rate "&TEXT(Assumptions!$B$19,"0.00%")&"  |  Marginal tax "&TEXT(Assumptions!$B$52*Assumptions!$B$48,"0.0%")&"  |  Hold "&Assumptions!$B$59&" yrs"'
M["A2"].font = f_sub
YC = [CL(i) for i in range(3, 14)]
Y1 = YC[1:]
R = {}
row = [4]

def msec(text):
    row[0] += 1
    r = row[0]
    for c in range(1, 14):
        M.cell(row=r, column=c).fill = fill_sec
    M.cell(row=r, column=1, value=text).font = f_bold
    return r

def mrow(key, label, logic, f0, fn, fmt=CUR, bold=False, f1=None):
    row[0] += 1
    r = row[0]
    R[key] = r
    put(M, f"A{r}", label, f_bold if bold else f_base)
    put(M, f"B{r}", logic, f_note)
    if f0 is not None:
        c = M[f"C{r}"]; c.value = f0(r) if callable(f0) else f0; c.number_format = fmt; c.font = f_bold if bold else f_base
    for k, col in enumerate(Y1):
        prev = YC[k]
        v = f1(col, prev, r) if (f1 and k == 0) else fn(col, prev, r)
        c = M[f"{col}{r}"]; c.value = v; c.number_format = fmt
        c.font = f_bold if bold else f_base
        if bold: c.border = topline
    return r

for c in range(1, 14):
    M.cell(row=4, column=c).fill = fill_hdr
put(M, "A4", "Line item", f_hdr); put(M, "B4", "Formula logic", f_hdr)
for k, col in enumerate(YC):
    c = M[f"{col}4"]; c.value = f"Year {k}"; c.font = f_hdr; c.alignment = center
row[0] = 4
R["t"] = mrow("t", "Year index", "t", 0, lambda c, p, r: f"={p}{r}+1", NUM)
mrow("cal", "Calendar year", "Purchase end-2026; Year 1 = 2027", 2026, lambda c, p, r: f"={p}{r}+1", YR)
mrow("held", "Held flag (1 = owned during year)", "= IF(t <= Holding period, 1, 0)", None, lambda c, p, r: f"=IF({c}{R['t']}<={AS['hold']},1,0)", NUM)
T, H = R["t"], R["held"]

msec("PROPERTY VALUE")
mrow("app", "Appreciation rate", "Y1 / Y2 / Y3-10 rate of active scenario", None,
     lambda c, p, r: f"=IF({c}{T}=1,{AS['app1']},IF({c}{T}=2,{AS['app2']},{AS['app3']}))", PCT)
mrow("val", "Property value (end of year)", "= Prior value x (1 + appreciation)", f"={AS['price']}", lambda c, p, r: f"={p}{r}*(1+{c}{R['app']})")

msec("RENT (national rent control: 2%/CPI cap, market reset after 6-year tenancy)")
mrow("mrent", "Market rent (monthly, index)", "Yr1 = given rent; grows at scenario market-rent growth", None,
     lambda c, p, r: f"={p}{r}*(1+IF({c}{T}=2,{AS['mrg2']},{AS['mrg3']}))", CUR, f1=lambda c, p, r: f"={AS['rent']}")
mrow("rent", "Contract rent (monthly)", "= Market rent at each reset year; otherwise prior x (1 + MIN(cap, CPI))", None,
     lambda c, p, r: f"=IF(MOD({c}{T}-1,{AS['cycle']})=0,{c}{R['mrent']},{p}{r}*(1+MIN({AS['cap']},{AS['cpi']})))", CUR, f1=lambda c, p, r: f"={AS['rent']}")
mrow("gpr", "Gross rent (annual)", "= Contract rent x 12 x Held flag", None, lambda c, p, r: f"={c}{R['rent']}*12*{c}{H}")
mrow("vacl", "Less: vacancy & re-letting loss", "= -Gross rent x Vacancy %", None, lambda c, p, r: f"=-{c}{R['gpr']}*{AS['vac']}")
mrow("egi", "Effective rental income (EGI)", "= Gross rent + vacancy loss", None, lambda c, p, r: f"={c}{R['gpr']}+{c}{R['vacl']}", bold=True)

msec("OPERATING COSTS & NOI")
grow = lambda c: f"(1+{AS['opex_g']})^({c}{T}-1)*{c}{H}"
mrow("o_svc", "Service charge (OMC)", "= -Fee x (1+g)^(t-1)", None, lambda c, p, r: f"=-{AS['svc']}*{grow(c)}")
mrow("o_ins", "Insurance", "= -Premium x (1+g)^(t-1)", None, lambda c, p, r: f"=-{AS['ins']}*{grow(c)}")
mrow("o_rm", "Repairs & maintenance", "= -R&M x (1+g)^(t-1)", None, lambda c, p, r: f"=-{AS['rm']}*{grow(c)}")
mrow("o_adm", "RTB & accountancy", "= -Admin x (1+g)^(t-1)", None, lambda c, p, r: f"=-{AS['admin']}*{grow(c)}")
mrow("o_mgmt", "Letting/management fee", "= -EGI x Mgmt %", None, lambda c, p, r: f"=-{c}{R['egi']}*{AS['mgmt']}")
mrow("o_ded", "Total tax-deductible costs", "= Sum of above", None, lambda c, p, r: f"=SUM({c}{R['o_svc']}:{c}{R['o_mgmt']})", bold=True)
mrow("o_lpt", "Local Property Tax (not deductible)", "= -LPT x (1+g)^(t-1)", None, lambda c, p, r: f"=-{AS['lpt']}*{grow(c)}")
mrow("noi", "Net Operating Income (NOI)", "= EGI + deductible costs + LPT (costs negative)", None,
     lambda c, p, r: f"={c}{R['egi']}+{c}{R['o_ded']}+{c}{R['o_lpt']}", bold=True)
mrow("opexpct", "Operating costs as % of EGI", "= -(Costs) / EGI", None, lambda c, p, r: f"=IFERROR(1-{c}{R['noi']}/{c}{R['egi']},0)", PCT)

msec("DEBT SERVICE (annual summary of monthly repayments)")
mrow("rate", "Mortgage rate in year", "= Initial rate, or changed rate after Year 5", None,
     lambda c, p, r: f"=IF({c}{T}<={AS['term']},{AS['r1']},{AS['r2']})", PCT2)
r_open = row[0] + 1
mrow("open", "Opening loan balance", "= Prior closing balance", None, lambda c, p, r: f"={p}{r+5}")
mrow("pmt", "Monthly repayment", "= PMT for the rate period", None, lambda c, p, r: f"=IF({c}{T}<={AS['term']},{AS['pmt1']},{AS['pmt2']})", CUR2)
mrow("int", "Interest paid (tax-deductible)", "= Payments - principal", None, lambda c, p, r: f"={c}{R['pmt']}*12-{c}{r+1}")
mrow("prin", "Principal repaid (not deductible)", "= Opening - closing balance", None, lambda c, p, r: f"={c}{R['open']}-{c}{r+2}")
mrow("ds", "Total debt service (if held)", "= -(Monthly repayment x 12) x Held flag", None, lambda c, p, r: f"=-{c}{R['pmt']}*12*{c}{H}", bold=True)
mrow("close", "Closing loan balance", "= -FV(monthly rate, 12, -payment, opening)", f"={AS['loan']}",
     lambda c, p, r: f"=MAX(0,-FV(IF({c}{T}<={AS['term']},{AS['rm1']},{AS['rm2']}),12,-{c}{R['pmt']},{c}{R['open']}))")

msec("PRE-TAX CASH FLOW")
mrow("pcf", "Before-tax cash flow", "= NOI - debt service", None, lambda c, p, r: f"={c}{R['noi']}+{c}{R['ds']}", bold=True)
mrow("dscr", "Debt service coverage ratio", "= NOI / debt service", None, lambda c, p, r: f"=IFERROR({c}{R['noi']}/-{c}{R['ds']},0)", MULT)

msec("IRISH INCOME TAX ON RENTAL PROFIT (Case V)")
mrow("ca", "Capital allowances (fit-out)", "= Fit-out x 12.5% for Years 1-8", None,
     lambda c, p, r: f"=IF({c}{T}<=8,{AS['fitout']}*{AS['carate']},0)*{c}{H}")
mrow("tpre", "Rental profit before losses", "= EGI + deductible costs - interest - capital allowances", None,
     lambda c, p, r: f"={c}{R['egi']}+{c}{R['o_ded']}-{c}{R['int']}*{c}{H}-{c}{R['ca']}")
mrow("lbeg", "Losses brought forward", "= Prior year losses carried forward", 0, lambda c, p, r: f"={p}{r+2}")
mrow("taxable", "Taxable rental profit", "= MAX(0, profit - losses b/f)", None, lambda c, p, r: f"=MAX(0,{c}{R['tpre']}-{c}{R['lbeg']})")
mrow("lend", "Losses carried forward", "= MAX(0, losses b/f - profit)", 0, lambda c, p, r: f"=MAX(0,{c}{R['lbeg']}-{c}{R['tpre']})")
mrow("taxdue", "Income tax + USC + PRSI", "= Taxable x combined marginal rate x tax switch", None,
     lambda c, p, r: f"={c}{R['taxable']}*{AS['marg']}*{AS['taxon']}")
mrow("rprir", "Less: Rental Income Relief (2027 only)", "= MIN(€1,000, 20% x taxable, tax due) in Year 1 if held >= 4 yrs", None,
     lambda c, p, r: f"=IF(AND({c}{T}=1,{AS['hold']}>=4),MIN({AS['rprir']},0.2*{c}{R['taxable']},{c}{R['taxdue']}),0)")
mrow("tax", "Net income tax payable", "= Tax due - relief", None, lambda c, p, r: f"={c}{R['taxdue']}-{c}{R['rprir']}", bold=True)
mrow("etr", "Tax as % of before-tax cash flow", "Shows the 'phantom income' squeeze: tax on principal", None,
     lambda c, p, r: f"=IFERROR({c}{R['tax']}/{c}{R['pcf']},0)", PCT)

msec("AFTER-TAX CASH FLOW")
mrow("acf", "After-tax cash flow", "= Before-tax cash flow - net income tax", None, lambda c, p, r: f"={c}{R['pcf']}-{c}{R['tax']}", bold=True)
mrow("cumacf", "Cumulative after-tax cash flow", "= Prior + after-tax cash flow", 0, lambda c, p, r: f"={p}{r}+{c}{R['acf']}")
mrow("cumtax", "Cumulative income tax paid", "= Prior + net tax", 0, lambda c, p, r: f"={p}{r}+{c}{R['tax']}")

msec("EQUITY BUILD-UP")
mrow("eq", "Total equity (value - loan)", "= Value - loan balance", lambda r: f"=C{R['val']}-C{R['close']}", lambda c, p, r: f"={c}{R['val']}-{c}{R['close']}", bold=True)
mrow("eq_dp", "  of which: deposit", "= Deposit", f"={AS['dp']}", lambda c, p, r: f"={AS['dp']}")
mrow("eq_pp", "  of which: cumulative principal paydown", "= Loan - balance", 0, lambda c, p, r: f"={AS['loan']}-{c}{R['close']}")
mrow("eq_ap", "  of which: cumulative appreciation", "= Value - price", 0, lambda c, p, r: f"={c}{R['val']}-{AS['price']}")
mrow("eqchk", "Check (should be 0)", "= Equity - components", lambda r: f"=ROUND(C{R['eq']}-C{R['eq_dp']}-C{R['eq_pp']}-C{R['eq_ap']},2)",
     lambda c, p, r: f"=ROUND({c}{R['eq']}-{c}{R['eq_dp']}-{c}{R['eq_pp']}-{c}{R['eq_ap']},2)", NUM)

msec("EXIT & CAPITAL GAINS TAX")
mrow("sale", "Gross sale price", "= Value if t = Hold", None, lambda c, p, r: f"=IF({c}{T}={AS['hold']},{c}{R['val']},0)")
mrow("scost", "Less: selling costs", "= -Sale x selling %", None, lambda c, p, r: f"=-{c}{R['sale']}*{AS['sell']}")
mrow("payoff", "Less: mortgage redemption", "= -Balance if t = Hold", None, lambda c, p, r: f"=-IF({c}{T}={AS['hold']},{c}{R['close']},0)")
mrow("nsp", "Net sale proceeds (before CGT)", "= Sale - costs - redemption", None, lambda c, p, r: f"=SUM({c}{R['sale']}:{c}{R['payoff']})", bold=True)
mrow("gain", "Chargeable gain", "= Sale - selling costs - price - acquisition costs - exemption", None,
     lambda c, p, r: f"=IF({c}{R['sale']}>0,MAX(0,{c}{R['sale']}+{c}{R['scost']}-{AS['price']}-{AS['acq']}-{AS['cgtex']}),0)")
mrow("cgtpay", "Capital gains tax", "= Gain x 33% x tax switch", None, lambda c, p, r: f"={c}{R['gain']}*{AS['cgt']}*{AS['taxon']}")
mrow("ansp", "Net sale proceeds after CGT", "= Net proceeds - CGT", None, lambda c, p, r: f"={c}{R['nsp']}-{c}{R['cgtpay']}", bold=True)

msec("EQUITY CASH FLOWS")
mrow("pecf", "Pre-tax equity cash flow", "Yr0 = -initial equity; Yr t = before-tax CF + net sale proceeds", f"=-{AS['equity0']}",
     lambda c, p, r: f"={c}{R['pcf']}+{c}{R['nsp']}")
mrow("aecf", "After-tax equity cash flow (for IRR)", "Yr0 = -initial equity; Yr t = after-tax CF + after-CGT proceeds", f"=-{AS['equity0']}",
     lambda c, p, r: f"={c}{R['acf']}+{c}{R['ansp']}", bold=True)
mrow("netpos", "Cumulative net cash position (after tax)", "= Prior + after-tax equity cash flow", lambda r: f"=C{R['aecf']}", lambda c, p, r: f"={p}{r}+{c}{R['aecf']}")
mrow("ucf", "Unlevered cash flow (all-cash, pre-tax)", "Yr0 = -(price + acquisition + fit-out); Yr t = NOI + net sale before debt",
     f"=-({AS['price']}+{AS['acq']}+{AS['fitout']})", lambda c, p, r: f"={c}{R['noi']}+{c}{R['sale']}+{c}{R['scost']}")

msec("RETURN METRICS")
MET = {}
def met(key, label, formula, fmt, logic=""):
    row[0] += 1
    r = row[0]
    put(M, f"A{r}", label, f_bold)
    c = put(M, f"C{r}", formula, f_bold, fmt, border=box); c.fill = fill_kpi
    put(M, f"D{r}", logic, f_note)
    MET[key] = f"Model!$C${r}"
    return r
rg = lambda k: f"C{R[k]}:M{R[k]}"
irr = lambda k: f'=IFERROR(IRR({rg(k)},IF(SUM({rg(k)})<0,-0.2,0.05)),"n/m")'
met("airr", "After-tax levered IRR", irr("aecf"), PCT2, "Headline return. IRR of after-tax equity cash flows")
met("pirr", "Pre-tax levered IRR", irr("pecf"), PCT2, "Comparable to the Toronto model (pre-tax)")
met("anpv", "After-tax NPV at hurdle", f"=C{R['aecf']}+NPV({AS['hurdle']},D{R['aecf']}:M{R['aecf']})", CUR)
met("inv", "Total cash invested (after tax)", f'=-SUMIF({rg("aecf")},"<0")', CUR)
met("ret", "Total cash returned (after tax)", f'=SUMIF({rg("aecf")},">0")', CUR)
met("aprofit", "Net profit after all taxes", f"=SUM({rg('aecf')})", CUR)
met("pprofit", "Net profit before tax", f"=SUM({rg('pecf')})", CUR)
met("aem", "After-tax equity multiple", f"=IFERROR({MET['ret'].split('!')[1]}/{MET['inv'].split('!')[1]},0)", MULT)
met("taxtot", "Total tax paid (income tax + CGT)", f"=SUM(D{R['tax']}:M{R['tax']})+SUM(D{R['cgtpay']}:M{R['cgtpay']})", CUR)
met("taxshare", "Tax as % of pre-tax profit", f"=IFERROR({MET['taxtot'].split('!')[1]}/{MET['pprofit'].split('!')[1]},0)", PCT)
met("cumacf", "Cumulative after-tax operating cash flow", f"=INDEX(D{R['cumacf']}:M{R['cumacf']},{AS['hold']})", CUR)
met("eqexit", "Equity at exit (value - loan, before costs)", f"=INDEX(D{R['eq']}:M{R['eq']},{AS['hold']})", CUR)
met("ansp", "Net sale proceeds after CGT", f"=SUM(D{R['ansp']}:M{R['ansp']})", CUR)
met("gy", "Gross rental yield (Year 1)", f"={AS['rent']}*12/{AS['price']}", PCT2)
met("cap", "Net yield / cap rate (Year 1)", f"=D{R['noi']}/{AS['price']}", PCT2, "NOI / price")
met("coc", "Year-1 after-tax cash-on-cash", f"=D{R['acf']}/{AS['equity0']}", PCT2)
met("dscr", "Year-1 DSCR", f"=D{R['dscr']}", MULT)
met("be_rent", "Break-even monthly rent, pre-tax (Year 1)",
    f"=(-D{R['ds']}-SUM(D{R['o_svc']}:D{R['o_adm']})-D{R['o_lpt']})/(12*(1-{AS['vac']})*(1-{AS['mgmt']}))", CUR, "Rent at which NOI covers the mortgage")
met("uirr", "Unlevered IRR (all-cash, pre-tax)", f'=IFERROR(IRR({rg("ucf")},0.03),"n/m")', PCT2)
met("spread", "Leverage spread (unlevered IRR - mortgage rate)", f"=IFERROR({MET['uirr'].split('!')[1]}-{AS['r1']},0)", PCT2, "Positive = borrowing adds value")
# required exit values (after tax), closed form incl. CGT
fv_out = lambda h: f"(C{R['aecf']}*(1+{h})^{AS['hold']}+SUMPRODUCT(D{R['acf']}:M{R['acf']},(1+{h})^({AS['hold']}-D{T}:M{T}),D{H}:M{H}))"
bal = f"INDEX(D{R['close']}:M{R['close']},{AS['hold']})"
basis = f"({AS['price']}+{AS['acq']}+{AS['cgtex']})"
cg = f"({AS['cgt']}*{AS['taxon']})"
def reqv(h):
    X = f"(-{fv_out(h)})"
    v1 = f"(({X}+{bal})/(1-{AS['sell']}))"
    v2 = f"(({X}+{bal}-{cg}*{basis})/((1-{AS['sell']})*(1-{cg})))"
    return f"=IF({v1}*(1-{AS['sell']})>{basis},{v2},{v1})"
r_rv = met("req_h", "Exit value needed for hurdle IRR (after tax)", reqv(AS['hurdle']), CUR, "Closed form incl. CGT; no Goal Seek")
met("req_h_cagr", "Implied annual appreciation for hurdle", f"=(C{r_rv}/{AS['price']})^(1/{AS['hold']})-1", PCT2)
r_rv0 = met("req_0", "Exit value needed to break even (after tax)", reqv("0"), CUR)
met("req_0_cagr", "Implied annual appreciation to break even", f"=(C{r_rv0}/{AS['price']})^(1/{AS['hold']})-1", PCT2)
M.freeze_panes = "C5"

# =====================================================================
# AMORTIZATION
# =====================================================================
AM = wb.create_sheet("Amortization")
style_ws(AM)
put(AM, "A1", "Mortgage Amortization Schedule (annual)", f_title)
put(AM, "A2", "Monthly repayments aggregated to annual totals. Irish monthly compounding. Interest is tax-deductible; principal is not.", f_sub)
heads = ["Year", "Calendar", "Rate", "Opening balance", "Monthly repayment", "Annual repayments", "Interest", "Principal", "Closing balance", "Cum. principal", "Cum. interest", "In hold?"]
for i, h in enumerate(heads):
    c = AM.cell(row=4, column=1 + i, value=h); c.font = f_hdr; c.fill = fill_hdr; c.alignment = center
    AM.column_dimensions[CL(1 + i)].width = 15
NY = 30
for y in range(1, NY + 1):
    r = 4 + y
    AM[f"A{r}"] = y; AM[f"B{r}"] = 2026 + y
    AM[f"C{r}"] = f"=IF(A{r}<={AS['term']},{AS['r1']},{AS['r2']})"
    AM[f"D{r}"] = f"={AS['loan']}" if y == 1 else f"=I{r-1}"
    AM[f"E{r}"] = f"=IF(D{r}<=0,0,IF(A{r}<={AS['term']},{AS['pmt1']},{AS['pmt2']}))"
    AM[f"F{r}"] = f"=E{r}*12"
    AM[f"I{r}"] = f"=MAX(0,-FV(IF(A{r}<={AS['term']},{AS['rm1']},{AS['rm2']}),12,-E{r},D{r}))"
    AM[f"H{r}"] = f"=D{r}-I{r}"
    AM[f"G{r}"] = f"=F{r}-H{r}"
    AM[f"J{r}"] = f"=H{r}" if y == 1 else f"=J{r-1}+H{r}"
    AM[f"K{r}"] = f"=G{r}" if y == 1 else f"=K{r-1}+G{r}"
    AM[f"L{r}"] = f'=IF(A{r}<={AS["hold"]},"Yes","")'
    for col, fmt in zip("ABCDEFGHIJKL", [NUM, YR, PCT2, CUR, CUR2, CUR, CUR, CUR, CUR, CUR, CUR, None]):
        c = AM[f"{col}{r}"]; c.font = f_base; c.border = box
        if fmt: c.number_format = fmt
        if col in "ABL": c.alignment = center
put(AM, "A36", "Totals (full term)", f_bold)
put(AM, "A37", "Totals (holding period)", f_bold)
for col in "FGH":
    put(AM, f"{col}36", f"=SUM({col}5:{col}34)", f_bold, CUR)
    put(AM, f"{col}37", f'=SUMIF($L$5:$L$34,"Yes",{col}5:{col}34)', f_bold, CUR)
AM.conditional_formatting.add("A5:L34", CellIsRule(operator="equal", formula=['"Yes"'], fill=PatternFill("solid", fgColor="E2EFDA")))
AM.freeze_panes = "A5"

exec(open(os.path.join(HERE, "dublin_part2.py")).read())
