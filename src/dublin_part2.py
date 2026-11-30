# executed inside build_dublin.py namespace
# =====================================================================
# SENSITIVITY ENGINE
# =====================================================================
S = wb.create_sheet("Sensitivity")
SC = wb.create_sheet("Sens_Calc")
style_ws(S); style_ws(SC)
put(SC, "A1", "Sensitivity engine: one full 10-year levered, after-tax run per row (feeds the Sensitivity tab). Do not edit.", f_bold)

col_i = [1]
def alloc(n=1):
    s = col_i[0]; col_i[0] += n
    return [CL(s + k) for k in range(n)]
cA, cRate, cApp, cMarg, cRm, cPmt, cDS = alloc(7)
cBal = alloc(11)      # t0..t10
cInt = alloc(10)
cPcf = alloc(10)
cTpre = alloc(10)
cLend = alloc(10)
cTaxable = alloc(10)
cTax = alloc(10)
cAcf = alloc(10)
cVal, cBalH, cNsp, cCgt, cAnsp = alloc(5)
cA0 = alloc(11)
cP0 = alloc(11)
cAIRR, cPIRR, cEQ, cAPROF, cY1P, cY1A = alloc(6)
heads = {cA: "Case", cRate: "Rate", cApp: "Appreciation", cMarg: "Marginal tax", cRm: "r/12", cPmt: "Monthly pmt", cDS: "Annual DS",
         cVal: "Value @ exit", cBalH: "Loan @ exit", cNsp: "Net sale", cCgt: "CGT", cAnsp: "Net sale after CGT",
         cAIRR: "After-tax IRR", cPIRR: "Pre-tax IRR", cEQ: "Equity @ exit", cAPROF: "After-tax profit", cY1P: "Yr1 pre-tax CF", cY1A: "Yr1 after-tax CF"}
for lst, nm, start in [(cBal, "Bal", 0), (cInt, "Int", 1), (cPcf, "PreCF", 1), (cTpre, "Profit", 1), (cLend, "Loss c/f", 1),
                       (cTaxable, "Taxable", 1), (cTax, "Tax", 1), (cAcf, "ATCF", 1), (cA0, "AT eqCF", 0), (cP0, "PT eqCF", 0)]:
    for k, c in enumerate(lst):
        heads[c] = f"{nm} Y{start+k}"
for c, h in heads.items():
    cell = SC[f"{c}3"]; cell.value = h; cell.font = f_hdr; cell.fill = fill_hdr; cell.alignment = Alignment(wrap_text=True, horizontal="center")
    SC.column_dimensions[c].width = 11
SC.row_dimensions[3].height = 30

def sc_row(r, rate_ref, app_ref, marg_ref, label):
    def w(c, v, fmt=CUR):
        cell = SC[f"{c}{r}"]; cell.value = v; cell.font = f_base
        if fmt: cell.number_format = fmt
    w(cA, label, None)
    w(cRate, f"={rate_ref}", PCT2); w(cApp, f"={app_ref}", PCT); w(cMarg, f"={marg_ref}", PCT)
    w(cRm, f"={cRate}{r}/12", '0.0000%'); w(cPmt, f"=PMT({cRm}{r},{AS['amort']}*12,-{AS['loan']})", CUR2); w(cDS, f"={cPmt}{r}*12")
    w(cBal[0], f"={AS['loan']}")
    for t in range(1, 11):
        mc = Y1[t - 1]
        i = t - 1
        w(cBal[t], f"=MAX(0,-FV({cRm}{r},{t}*12,-{cPmt}{r},{AS['loan']}))")
        w(cInt[i], f"={cDS}{r}-({cBal[t-1]}{r}-{cBal[t]}{r})")
        w(cPcf[i], f"=(Model!{mc}${R['noi']}-{cDS}{r})*Model!{mc}${H}")
        w(cTpre[i], f"=Model!{mc}${R['egi']}+Model!{mc}${R['o_ded']}-{cInt[i]}{r}*Model!{mc}${H}-Model!{mc}${R['ca']}")
        lbeg = "0" if t == 1 else f"{cLend[i-1]}{r}"
        w(cTaxable[i], f"=MAX(0,{cTpre[i]}{r}-{lbeg})")
        w(cLend[i], f"=MAX(0,{lbeg}-{cTpre[i]}{r})")
        due = f"{cTaxable[i]}{r}*{cMarg}{r}*{AS['taxon']}"
        rel = f"IF(AND({t}=1,{AS['hold']}>=4),MIN({AS['rprir']},0.2*{cTaxable[i]}{r},{due}),0)" if t == 1 else "0"
        w(cTax[i], f"={due}-{rel}")
        w(cAcf[i], f"={cPcf[i]}{r}-{cTax[i]}{r}")
    w(cVal, f"={AS['price']}*(1+{cApp}{r})^{AS['hold']}")
    w(cBalH, f"=INDEX({cBal[1]}{r}:{cBal[10]}{r},{AS['hold']})")
    w(cNsp, f"={cVal}{r}*(1-{AS['sell']})-{cBalH}{r}")
    w(cCgt, f"=MAX(0,{cVal}{r}*(1-{AS['sell']})-{AS['price']}-{AS['acq']}-{AS['cgtex']})*{AS['cgt']}*{AS['taxon']}")
    w(cAnsp, f"={cNsp}{r}-{cCgt}{r}")
    w(cA0[0], f"=-{AS['equity0']}"); w(cP0[0], f"=-{AS['equity0']}")
    for t in range(1, 11):
        w(cA0[t], f"={cAcf[t-1]}{r}+IF({t}={AS['hold']},{cAnsp}{r},0)")
        w(cP0[t], f"={cPcf[t-1]}{r}+IF({t}={AS['hold']},{cNsp}{r},0)")
    ra = f"{cA0[0]}{r}:{cA0[10]}{r}"; rp = f"{cP0[0]}{r}:{cP0[10]}{r}"
    w(cAIRR, f'=IFERROR(IRR({ra},IF(SUM({ra})<0,-0.2,0.05)),"n/m")', PCT2)
    w(cPIRR, f'=IFERROR(IRR({rp},IF(SUM({rp})<0,-0.2,0.05)),"n/m")', PCT2)
    w(cEQ, f"={cVal}{r}-{cBalH}{r}")
    w(cAPROF, f"=SUM({ra})")
    w(cY1P, f"={cPcf[0]}{r}"); w(cY1A, f"={cAcf[0]}{r}")

S.column_dimensions["A"].width = 36
for i in range(2, 12):
    S.column_dimensions[CL(i)].width = 12
put(S, "A1", "Sensitivity Analysis: Mortgage Rate, Appreciation and Tax Rate", f_title)
put(S, "A2", "Flat appreciation every year (overrides scenario path). One mortgage rate for the whole hold. Rent path, costs and tax rules from Assumptions. Blue axis values are editable.", f_sub)
rates = [0.04, 0.045, 0.05, 0.055, 0.06]
apps = [-0.02, -0.01, 0.0, 0.01, 0.02, 0.03, 0.04, 0.05]
margs = [0.0, 0.25, 0.35, 0.475, 0.53]
NA = len(apps)

def grid(top, title, subtitle, row_vals, row_label, row_fmt, metric_col, metric_fmt, block_start):
    put(S, f"A{top}", title, Font(name=F, size=11, bold=True, color=NAVY))
    put(S, f"A{top+1}", subtitle, f_note)
    put(S, f"A{top+2}", f"{row_label} ↓ / Appreciation →", f_bold, fill=fill_sec)
    for j, a in enumerate(apps):
        c = S.cell(row=top + 2, column=2 + j, value=a); c.font = f_inb; c.number_format = '+0.0%;-0.0%;0.0%'; c.alignment = center; c.fill = fill_sec; c.border = box
    refs = []
    for i, rv in enumerate(row_vals):
        rr = top + 3 + i
        c = S.cell(row=rr, column=1, value=rv); c.font = f_inb; c.number_format = row_fmt; c.alignment = center; c.fill = fill_sec; c.border = box
        for j in range(NA):
            er = block_start + i * NA + j
            refs.append((rr, j, er))
            c = S.cell(row=rr, column=2 + j, value=f"=Sens_Calc!{metric_col}{er}")
            c.number_format = metric_fmt; c.alignment = center; c.border = box; c.font = f_base
    return f"B{top+3}:{CL(1+NA)}{top+2+len(row_vals)}", refs

ENG1 = 5
ENG2 = ENG1 + len(rates) * NA + 2
rng1, refs1 = grid(4, "Table 1. AFTER-TAX levered IRR: mortgage rate vs annual appreciation",
                   "Red = negative (capital loss). Amber = positive but below hurdle. Green = clears the after-tax hurdle (Assumptions!B61).",
                   rates, "Mortgage rate", '0.0%', cAIRR, PCT, ENG1)
rng2, _ = grid(14, "Table 2. PRE-TAX levered IRR: mortgage rate vs annual appreciation",
               "Compare with Table 1: the gap is what Irish tax costs you. Directly comparable with the Toronto model.",
               rates, "Mortgage rate", '0.0%', cPIRR, PCT, ENG1)
rng3, _ = grid(24, "Table 3. Equity at exit (value - loan, before selling costs and CGT)",
               "Compare with total initial equity on the Dashboard.",
               rates, "Mortgage rate", '0.0%', cEQ, CUR, ENG1)
rng4, _ = grid(34, "Table 4. Net profit after ALL taxes (€, sum of after-tax equity cash flows)",
               "Negative = the investor loses money in nominal euro after income tax and CGT.",
               rates, "Mortgage rate", '0.0%', cAPROF, CUR, ENG1)
rng5, refs5 = grid(44, "Table 5. AFTER-TAX IRR: your combined marginal tax rate vs appreciation (at Assumptions mortgage rate)",
                   "0% = pre-tax. ~25% ≈ 20% income tax + USC + PRSI. 47.5% = higher-rate (base). 53% = higher rate with 8% USC.",
                   margs, "Marginal tax rate", '0.0%', cAIRR, PCT, ENG2)
put(S, "A54", "Table 6. Year-1 cash flow by mortgage rate", Font(name=F, size=11, bold=True, color=NAVY))
for rr, lab in zip(range(55, 60), ["Mortgage rate", "Pre-tax annual cash flow", "After-tax annual cash flow", "After-tax monthly cash flow", "Year-1 DSCR"]):
    put(S, f"A{rr}", lab, f_bold)
for i in range(len(rates)):
    col = CL(2 + i); er = ENG1 + i * NA
    S[f"{col}55"] = f"=A{7+i}"; S[f"{col}55"].number_format = '0.0%'; S[f"{col}55"].font = f_bold
    S[f"{col}56"] = f"=Sens_Calc!{cY1P}{er}"; S[f"{col}57"] = f"=Sens_Calc!{cY1A}{er}"; S[f"{col}58"] = f"={col}57/12"
    S[f"{col}59"] = f"=IFERROR(Model!$D${R['noi']}/Sens_Calc!{cDS}{er},0)"
    for rr, fmt in zip(range(55, 60), ['0.0%', CUR, CUR, CUR, MULT]):
        S[f"{col}{rr}"].number_format = fmt; S[f"{col}{rr}"].border = box; S[f"{col}{rr}"].alignment = center
        if rr > 55: S[f"{col}{rr}"].font = f_base
for (rr, j, er) in refs1:
    sc_row(er, f"Sensitivity!$A${rr}", f"Sensitivity!{CL(2+j)}$6", AS['marg'], "Rate x App")
for (rr, j, er) in refs5:
    sc_row(er, AS['r1'], f"Sensitivity!{CL(2+j)}$46", f"Sensitivity!$A${rr}", "Tax x App")
put(SC, f"A{ENG1-1}", "Block 1: Mortgage rate x appreciation", f_bold)
put(SC, f"A{ENG2-1}", "Block 2: Marginal tax rate x appreciation", f_bold)
SC.freeze_panes = "B4"

red_fill = PatternFill("solid", fgColor="F8CBAD"); amber_fill = PatternFill("solid", fgColor="FFE699"); green_fill = PatternFill("solid", fgColor="C6EFCE")
for rng in (rng1, rng2, rng5):
    S.conditional_formatting.add(rng, CellIsRule(operator="lessThan", formula=["0"], fill=red_fill, font=Font(name=F, color="9C0006", bold=True)))
    S.conditional_formatting.add(rng, CellIsRule(operator="between", formula=["0", f"{AS['hurdle']}-0.000001"], fill=amber_fill))
    S.conditional_formatting.add(rng, CellIsRule(operator="greaterThanOrEqual", formula=[AS['hurdle']], fill=green_fill))
S.conditional_formatting.add(rng3, ColorScaleRule(start_type="min", start_color="F8CBAD", mid_type="percentile", mid_value=50, mid_color="FFFFFF", end_type="max", end_color="C6EFCE"))
S.conditional_formatting.add(rng4, CellIsRule(operator="lessThan", formula=["0"], fill=red_fill, font=Font(name=F, color="9C0006", bold=True)))
S.conditional_formatting.add(rng4, CellIsRule(operator="greaterThanOrEqual", formula=["0"], fill=green_fill))
S.conditional_formatting.add("B56:F58", CellIsRule(operator="lessThan", formula=["0"], font=Font(name=F, color="C00000", bold=True)))
S.freeze_panes = "B4"

# =====================================================================
# SCENARIO ENGINE (Bear / Base / Bull side by side)
# =====================================================================
SN = wb.create_sheet("Scenario_Calc")
style_ws(SN)
SN.column_dimensions["A"].width = 32
for i in range(2, 14):
    SN.column_dimensions[CL(i)].width = 12
put(SN, "A1", "Scenario engine: Bear / Base / Bull (debt and cost inputs shared with Model)", f_bold)
SCN = {}
labs = ["Appreciation", "Property value", "Market rent", "Contract rent", "EGI", "Deductible costs", "LPT", "NOI", "Debt service",
        "Pre-tax cash flow", "Rental profit", "Losses c/f", "Taxable", "Net income tax", "After-tax cash flow", "Cum. after-tax CF",
        "Loan balance", "Equity", "Net sale proceeds", "CGT", "AT equity cash flow", "PT equity cash flow"]
BLK = len(labs) + 2
for s_i, s in enumerate(["bear", "base", "bull"]):
    top = 3 + s_i * BLK
    for c in range(1, 14):
        SN.cell(row=top, column=c).fill = fill_hdr
    SN.cell(row=top, column=1, value=f"{s.upper()} CASE").font = f_hdr
    for k, col in enumerate(YC):
        cc = SN[f"{col}{top}"]; cc.value = f"Year {k}"; cc.font = f_hdr; cc.alignment = center
    Q = {n: top + 1 + i for i, n in enumerate(labs)}
    for n, rr in Q.items():
        SN[f"A{rr}"] = n; SN[f"A{rr}"].font = f_base
    SN[f"C{Q['Property value']}"] = f"={AS['price']}"
    SN[f"C{Q['Cum. after-tax CF']}"] = 0
    SN[f"C{Q['Losses c/f']}"] = 0
    SN[f"C{Q['Loan balance']}"] = f"={AS['loan']}"
    SN[f"C{Q['Equity']}"] = f"=C{Q['Property value']}-C{Q['Loan balance']}"
    SN[f"C{Q['AT equity cash flow']}"] = f"=-{AS['equity0']}"
    SN[f"C{Q['PT equity cash flow']}"] = f"=-{AS['equity0']}"
    for k, col in enumerate(Y1):
        p = YC[k]
        tt = f"Model!{col}${T}"; hh = f"Model!{col}${H}"
        SN[f"{col}{Q['Appreciation']}"] = f"=IF({tt}=1,{AS['app1_'+s]},IF({tt}=2,{AS['app2_'+s]},{AS['app3_'+s]}))"
        SN[f"{col}{Q['Property value']}"] = f"={p}{Q['Property value']}*(1+{col}{Q['Appreciation']})"
        if k == 0:
            SN[f"{col}{Q['Market rent']}"] = f"={AS['rent']}"
            SN[f"{col}{Q['Contract rent']}"] = f"={AS['rent']}"
        else:
            SN[f"{col}{Q['Market rent']}"] = f"={p}{Q['Market rent']}*(1+IF({tt}=2,{AS['mrg2_'+s]},{AS['mrg3_'+s]}))"
            SN[f"{col}{Q['Contract rent']}"] = f"=IF(MOD({tt}-1,{AS['cycle']})=0,{col}{Q['Market rent']},{p}{Q['Contract rent']}*(1+MIN({AS['cap']},{AS['cpi']})))"
        SN[f"{col}{Q['EGI']}"] = f"={col}{Q['Contract rent']}*12*(1-{AS['vac']})*{hh}"
        SN[f"{col}{Q['Deductible costs']}"] = f"=SUM(Model!{col}${R['o_svc']}:Model!{col}${R['o_adm']})-{col}{Q['EGI']}*{AS['mgmt']}"
        SN[f"{col}{Q['LPT']}"] = f"=Model!{col}${R['o_lpt']}"
        SN[f"{col}{Q['NOI']}"] = f"={col}{Q['EGI']}+{col}{Q['Deductible costs']}+{col}{Q['LPT']}"
        SN[f"{col}{Q['Debt service']}"] = f"=Model!{col}${R['ds']}"
        SN[f"{col}{Q['Pre-tax cash flow']}"] = f"={col}{Q['NOI']}+{col}{Q['Debt service']}"
        SN[f"{col}{Q['Rental profit']}"] = f"={col}{Q['EGI']}+{col}{Q['Deductible costs']}-Model!{col}${R['int']}*{hh}-Model!{col}${R['ca']}"
        SN[f"{col}{Q['Taxable']}"] = f"=MAX(0,{col}{Q['Rental profit']}-{p}{Q['Losses c/f']})"
        SN[f"{col}{Q['Losses c/f']}"] = f"=MAX(0,{p}{Q['Losses c/f']}-{col}{Q['Rental profit']})"
        due = f"{col}{Q['Taxable']}*{AS['marg']}*{AS['taxon']}"
        rel = f"IF(AND({tt}=1,{AS['hold']}>=4),MIN({AS['rprir']},0.2*{col}{Q['Taxable']},{due}),0)"
        SN[f"{col}{Q['Net income tax']}"] = f"={due}-{rel}"
        SN[f"{col}{Q['After-tax cash flow']}"] = f"={col}{Q['Pre-tax cash flow']}-{col}{Q['Net income tax']}"
        SN[f"{col}{Q['Cum. after-tax CF']}"] = f"={p}{Q['Cum. after-tax CF']}+{col}{Q['After-tax cash flow']}"
        SN[f"{col}{Q['Loan balance']}"] = f"=Model!{col}${R['close']}"
        SN[f"{col}{Q['Equity']}"] = f"={col}{Q['Property value']}-{col}{Q['Loan balance']}"
        SN[f"{col}{Q['Net sale proceeds']}"] = f"=IF({tt}={AS['hold']},{col}{Q['Property value']}*(1-{AS['sell']})-{col}{Q['Loan balance']},0)"
        SN[f"{col}{Q['CGT']}"] = f"=IF({tt}={AS['hold']},MAX(0,{col}{Q['Property value']}*(1-{AS['sell']})-{AS['price']}-{AS['acq']}-{AS['cgtex']})*{AS['cgt']}*{AS['taxon']},0)"
        SN[f"{col}{Q['AT equity cash flow']}"] = f"={col}{Q['After-tax cash flow']}+{col}{Q['Net sale proceeds']}-{col}{Q['CGT']}"
        SN[f"{col}{Q['PT equity cash flow']}"] = f"={col}{Q['Pre-tax cash flow']}+{col}{Q['Net sale proceeds']}"
    for n, rr in Q.items():
        for col in YC:
            cc = SN[f"{col}{rr}"]; cc.font = f_base; cc.number_format = PCT if n == "Appreciation" else CUR
    a = f"C{Q['AT equity cash flow']}:M{Q['AT equity cash flow']}"; pq = f"C{Q['PT equity cash flow']}:M{Q['PT equity cash flow']}"
    mtop = top + 1
    mets = [
        ("After-tax IRR", f'=IFERROR(IRR({a},IF(SUM({a})<0,-0.2,0.05)),"n/m")', PCT2),
        ("Pre-tax IRR", f'=IFERROR(IRR({pq},IF(SUM({pq})<0,-0.2,0.05)),"n/m")', PCT2),
        ("After-tax NPV", f"=C{Q['AT equity cash flow']}+NPV({AS['hurdle']},D{Q['AT equity cash flow']}:M{Q['AT equity cash flow']})", CUR),
        ("After-tax profit", f"=SUM({a})", CUR),
        ("Cash invested", f'=-SUMIF({a},"<0")', CUR),
        ("Equity multiple", f'=IFERROR(SUMIF({a},">0")/O{mtop+4},0)', MULT),
        ("Exit value", f"=INDEX(D{Q['Property value']}:M{Q['Property value']},{AS['hold']})", CUR),
        ("Equity at exit", f"=INDEX(D{Q['Equity']}:M{Q['Equity']},{AS['hold']})", CUR),
        ("Cum. after-tax CF", f"=INDEX(D{Q['Cum. after-tax CF']}:M{Q['Cum. after-tax CF']},{AS['hold']})", CUR),
        ("Total tax", f"=SUM(D{Q['Net income tax']}:M{Q['Net income tax']})+SUM(D{Q['CGT']}:M{Q['CGT']})", CUR),
        ("10-yr price CAGR", f"=(O{mtop+6}/{AS['price']})^(1/{AS['hold']})-1", PCT2),
    ]
    SCN[s] = {}
    for i, (n, fml, fmt) in enumerate(mets):
        SN[f"N{mtop+i}"] = n; SN[f"N{mtop+i}"].font = f_bold
        SN[f"O{mtop+i}"] = fml; SN[f"O{mtop+i}"].number_format = fmt; SN[f"O{mtop+i}"].font = f_bold
        SCN[s][n] = f"Scenario_Calc!$O${mtop+i}"
SN.column_dimensions["N"].width = 20; SN.column_dimensions["O"].width = 15

# =====================================================================
# DASHBOARD
# =====================================================================
D = wb.create_sheet("Dashboard", 0)
style_ws(D)
D.column_dimensions["A"].width = 2
for col, w in zip("BCDEFGHIJK", [36, 21, 3, 36, 21, 3, 14, 16, 16, 16]):
    D.column_dimensions[col].width = w
put(D, "B1", "Dublin Buy-to-Let: Summary Dashboard", f_title)
D["B2"] = '="Active scenario: "&Assumptions!$B$62&"   |   €"&TEXT(Assumptions!$B$5,"#,##0")&" 2-bed, "&TEXT(Assumptions!$B$6,"0%")&" deposit, "&TEXT(Assumptions!$B$19,"0.00%")&" BTL rate, €"&TEXT(Assumptions!$B$31,"#,##0")&"/month rent, "&TEXT(Assumptions!$B$52*Assumptions!$B$48,"0.0%")&" marginal tax, "&Assumptions!$B$59&"-yr hold"'
D["B2"].font = f_sub

def kpi(r, col_l, col_v, label, ref, fmt):
    put(D, f"{col_l}{r}", label, f_base, fill=fill_kpi, border=box)
    c = put(D, f"{col_v}{r}", f"={ref}", f_bold, fmt, fill=fill_kpi, border=box); c.alignment = Alignment(horizontal="right")
for c in range(2, 7):
    D.cell(row=4, column=c).fill = fill_hdr
D["B4"] = "RETURNS (active scenario)"; D["B4"].font = f_hdr
D["E4"] = "CASH FLOW, TAX & RISK (active scenario)"; D["E4"].font = f_hdr
left = [("After-tax levered IRR", MET["airr"], PCT2), ("Pre-tax levered IRR", MET["pirr"], PCT2), ("After-tax NPV at hurdle", MET["anpv"], CUR),
        ("Net profit after all taxes", MET["aprofit"], CUR), ("After-tax equity multiple", MET["aem"], MULT), ("Total initial equity (Year 0)", AS["equity0"], CUR),
        ("Equity at exit (value - loan)", MET["eqexit"], CUR), ("Net sale proceeds after CGT", MET["ansp"], CUR), ("Total tax paid (income + CGT)", MET["taxtot"], CUR),
        ("Unlevered IRR (all-cash, pre-tax)", MET["uirr"], PCT2)]
right = [("Gross yield (Year 1)", MET["gy"], PCT2), ("Net yield / cap rate (Year 1)", MET["cap"], PCT2), ("Year-1 pre-tax cash flow", f"Model!$D${R['pcf']}", CUR),
         ("Year-1 income tax", f"Model!$D${R['tax']}", CUR), ("Year-1 after-tax cash flow", f"Model!$D${R['acf']}", CUR),
         ("Year-1 after-tax cash flow per month", f"Model!$D${R['acf']}/12", CUR), ("Year-1 DSCR", MET["dscr"], MULT),
         ("Break-even monthly rent (pre-tax)", MET["be_rent"], CUR), ("Appreciation needed for hurdle (p.a.)", MET["req_h_cagr"], PCT2),
         ("Leverage spread (unlevered IRR - rate)", MET["spread"], PCT2)]
for i, (l, ref, fmt) in enumerate(left):
    kpi(5 + i, "B", "C", l, ref, fmt)
for i, (l, ref, fmt) in enumerate(right):
    kpi(5 + i, "E", "F", l, ref, fmt)
D.conditional_formatting.add("C5:C9", CellIsRule(operator="lessThan", formula=["0"], font=Font(name=F, color="C00000", bold=True)))
D.conditional_formatting.add("F7:F10", CellIsRule(operator="lessThan", formula=["0"], font=Font(name=F, color="C00000", bold=True)))
D.conditional_formatting.add("F14", CellIsRule(operator="lessThan", formula=["0"], font=Font(name=F, color="C00000", bold=True)))

for c in range(2, 7):
    D.cell(row=16, column=c).fill = fill_hdr
D["B16"] = "SCENARIO COMPARISON (always live, independent of drop-down)"; D["B16"].font = f_hdr
put(D, "B17", "Metric", f_bold, fill=fill_sec, border=box)
cols = {"bear": "C", "base": "E", "bull": "F"}
for s, col in cols.items():
    put(D, f"{col}17", s.capitalize(), f_bold, fill=fill_sec, border=box, align=center)
rowsdef = [("Appreciation Yr1 / Yr2 / Yr3-10", None, None), ("10-yr price CAGR", "10-yr price CAGR", PCT2), ("Exit value", "Exit value", CUR),
           ("After-tax IRR", "After-tax IRR", PCT2), ("Pre-tax IRR", "Pre-tax IRR", PCT2), ("After-tax NPV at hurdle", "After-tax NPV", CUR),
           ("Net profit after all taxes", "After-tax profit", CUR), ("After-tax equity multiple", "Equity multiple", MULT),
           ("Equity at exit", "Equity at exit", CUR), ("Cumulative after-tax cash flow", "Cum. after-tax CF", CUR), ("Total tax paid", "Total tax", CUR)]
for i, (lab, key, fmt) in enumerate(rowsdef):
    r = 18 + i
    put(D, f"B{r}", lab, f_base, border=box)
    for s, col in cols.items():
        if key is None:
            v = f'=TEXT({AS["app1_"+s]},"+0.0%;-0.0%")&" / "&TEXT({AS["app2_"+s]},"+0.0%;-0.0%")&" / "&TEXT({AS["app3_"+s]},"+0.0%;-0.0%")'
            put(D, f"{col}{r}", v, f_base, border=box, align=center)
        else:
            put(D, f"{col}{r}", f"={SCN[s][key]}", f_bold if "IRR" in key else f_base, fmt, border=box, align=Alignment(horizontal="right"))
D.conditional_formatting.add("C21:F25", CellIsRule(operator="lessThan", formula=["0"], font=Font(name=F, color="C00000", bold=True)))

put(D, "H4", "Chart data (linked to Model)", f_hdr, fill=fill_hdr)
for cc in "IJK": D[f"{cc}4"].fill = fill_hdr
for cc, h in zip("HIJK", ["Year", "Total equity", "Cum. after-tax CF", "Net position"]):
    put(D, f"{cc}5", h, f_bold, fill=fill_sec)
for k, col in enumerate(YC):
    r = 6 + k
    D[f"H{r}"] = f'="Yr "&Model!{col}${T}'
    D[f"I{r}"] = f"=Model!{col}${R['eq']}"; D[f"J{r}"] = f"=Model!{col}${R['cumacf']}"; D[f"K{r}"] = f"=Model!{col}${R['netpos']}"
    for cc in "HIJK":
        D[f"{cc}{r}"].font = f_link
        if cc != "H": D[f"{cc}{r}"].number_format = CUR
for cc, h in zip("HIJK", ["Equity components", "Deposit", "Principal paydown", "Appreciation"]):
    put(D, f"{cc}18", h, f_bold, fill=fill_sec)
for k, col in enumerate(YC):
    r = 19 + k
    D[f"H{r}"] = f'="Yr "&Model!{col}${T}'
    D[f"I{r}"] = f"=Model!{col}${R['eq_dp']}"; D[f"J{r}"] = f"=Model!{col}${R['eq_pp']}"; D[f"K{r}"] = f"=Model!{col}${R['eq_ap']}"
    for cc in "HIJK":
        D[f"{cc}{r}"].font = f_link
        if cc != "H": D[f"{cc}{r}"].number_format = CUR

def finish_chart(ch):
    ch.roundedCorners = False
    if ch.legend is not None:
        ch.legend.overlay = False; ch.legend.position = "b"
    ch.x_axis.delete = False; ch.y_axis.delete = False
    ch.x_axis.tickLblPos = "low"
    if ch.title is not None: ch.title.overlay = False

lc = LineChart()
lc.title = "Equity growth vs cumulative after-tax cash flow (active scenario)"
lc.y_axis.title = "EUR"; lc.x_axis.title = "Year"; lc.y_axis.number_format = '€#,##0'
lc.add_data(Reference(D, min_col=9, max_col=11, min_row=5, max_row=16), titles_from_data=True)
lc.set_categories(Reference(D, min_col=8, min_row=6, max_row=16))
for sser, colr in zip(lc.series, ["1F4E3D", "C00000", "4472C4"]):
    sser.graphicalProperties.line.solidFill = colr; sser.graphicalProperties.line.width = 28000; sser.smooth = False
lc.height = 9; lc.width = 22
finish_chart(lc)
D.add_chart(lc, "B32")
bc = BarChart(); bc.type = "col"; bc.grouping = "stacked"; bc.overlap = 100
bc.title = "Equity build-up: deposit + principal paydown + appreciation"
bc.y_axis.number_format = '€#,##0'
bc.add_data(Reference(D, min_col=9, max_col=11, min_row=18, max_row=29), titles_from_data=True)
bc.set_categories(Reference(D, min_col=8, min_row=19, max_row=29))
for sser, colr in zip(bc.series, ["A9D08E", "1F4E3D", "4472C4"]):
    sser.graphicalProperties.solidFill = colr
bc.height = 9; bc.width = 22
finish_chart(bc)
D.add_chart(bc, "B51")
put(D, "B30", "Line chart: total equity (value minus loan), cumulative after-tax operating cash flow, and net cash position after all taxes (including the Year-0 equity). Stacked chart decomposes equity.", f_note)

exec(open(os.path.join(HERE, "dublin_part3.py")).read())
