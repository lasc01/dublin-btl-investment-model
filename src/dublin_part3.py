# executed inside build_dublin.py namespace
S["A45"].value = "0% = no income tax on rent (CGT still applies). ~25% = standard-rate taxpayer. 47.5% = higher rate + 3% USC + PRSI (base). 53% = higher rate with 8% USC."

# =====================================================================
# RESEARCH
# =====================================================================
RS = wb.create_sheet("Research")
style_ws(RS)
RS.column_dimensions["A"].width = 36
for col, w in zip("BCDE", [20, 20, 18, 64]):
    RS.column_dimensions[col].width = w
put(RS, "A1", "Market Research: Dublin Apartment Outlook (as of 30 Nov 2026)", f_title)
put(RS, "A2", "Sources: CSO, Daft.ie, RTB, ESRI, Central Bank of Ireland, Bank of Ireland, Sherry FitzGerald, ECB, Revenue, lenders. Full list at bottom.", f_sub)

def rsec(r, t):
    for c in range(1, 6):
        RS.cell(row=r, column=c).fill = fill_hdr
    RS.cell(row=r, column=1, value=t).font = f_hdr
def para(r, text, h=30):
    RS.merge_cells(start_row=r, start_column=1, end_row=r, end_column=5)
    c = RS.cell(row=r, column=1, value=text); c.font = f_base; c.alignment = wrap
    RS.row_dimensions[r].height = h
def tbl(r, a, b, n, hgt=30, bold_a=False):
    put(RS, f"A{r}", a, f_bold if bold_a else f_base, align=wrap)
    RS.merge_cells(start_row=r, start_column=2, end_row=r, end_column=4)
    put(RS, f"B{r}", b, align=wrap)
    put(RS, f"E{r}", n, f_note, align=wrap)
    RS.row_dimensions[r].height = hgt

rsec(4, "A. HISTORICAL PRICE CYCLE (CSO Residential Property Price Index)")
for i, h in enumerate(["Data point", "Value", "", "", "Source / note"]):
    if h: c = RS.cell(row=5, column=1 + i, value=h); c.font = f_bold; c.fill = fill_sec
hist = [
    ("Dublin peak", "February 2007", "CSO RPPI"),
    ("Dublin fall, peak to trough (2007-2012)", "-59.1%", "Deeper than the national fall of -54.4% (CSO)"),
    ("Dublin apartments vs 2007 peak, 2016", "-40.1% (after +68.9% from trough)", "Apartments recovered more slowly than houses"),
    ("National index, Nov 2025 (2015 = 100)", "202.7, i.e. 23.9% above the 2007 peak", "CSO RPPI Nov 2025"),
    ("National prices vs 2007 peak, mid-2026", "~28% above (nominal)", "Irish Times / CSO, Sept 2026"),
    ("Dublin prices, 12 months to Sep 2026", "+3.9% (national +4.7%)", "Slowest national rise since Dec 2023"),
    ("Dublin apartments, 12 months to Jul 2026", "+6.8% (Dublin houses +3.7%)", "Apartments outpacing houses"),
    ("Median dwelling price, 12 months to Sep 2026", "€400,000 national; €680,000 Dún Laoghaire-Rathdown", "CSO"),
]
for i, (a, b, n) in enumerate(hist):
    tbl(6 + i, a, b, n, 20)
put(RS, "A15", "Derived growth rates", f_bold, fill=fill_sec)
for cc in "BCDE": RS[f"{cc}15"].fill = fill_sec
derived = [
    ("National CAGR 2015 to Nov 2025 (index 100 to 202.7)", "=(202.7/100)^(1/10.9)-1", "Recovery decade from a depressed base"),
    ("National CAGR, 2007 peak to mid-2026 (~+28%)", "=(1.28)^(1/19.3)-1", "Full-cycle nominal growth, peak to peak"),
    ("Dublin: required gain to recover a -59% fall", "=1/(1-0.591)-1", "Why leverage at the top is so dangerous"),
]
for i, (lab, fml, n) in enumerate(derived):
    r = 16 + i
    put(RS, f"A{r}", lab, align=wrap); put(RS, f"B{r}", fml, f_bold, PCT2); put(RS, f"E{r}", n, f_note)
    RS.row_dimensions[r].height = 26
para(20, "Takeaway: Dublin's last decade (6-7% a year) was a recovery from a crash, not a normal trend. Measured peak to peak, Irish prices grew only ~1.3% a year over 19 years. The Base case (2.9%/yr) sits between the two, roughly in line with income growth.", 42)

rsec(22, "B. CURRENT MARKET: PRICES, RENTS AND YIELDS")
cur = [
    ("Dublin 2-bed apartment rent (Daft.ie)", "€2,634/month (Q2 2026); €2,609 (Q1 2026, +7.6% y/y)", "Model uses €2,650 for a city 2-bed"),
    ("RTB new-tenancy rent, Dublin 2-bed (73 m2)", "€2,241/month (Q4 2025); sitting tenants ~€1,892", "Registered rents run below asking rents: a downside check on €2,650"),
    ("National rent trend (Daft Q3 2026)", "+7.3% y/y, but smallest Q3 rise since 2020", "Availability recovering (2,795 homes listed nationally)"),
    ("Dublin asking prices (Daft Q3 2026)", "+2.7% y/y; 3-bed semi €635,000", "Lyons: falling Dublin sales are 'the clearest sign of genuinely softer demand'"),
    ("Dublin 2-bed apartment listings", "Mostly €385k-€450k in Dublin 1/2/7/8", "Model uses €425,000"),
    ("Implied gross yield", "=Assumptions!B31*12/Assumptions!B5", "vs 4.8% for the Toronto condo"),
]
for i, (a, b, n) in enumerate(cur):
    tbl(23 + i, a, b, n, 26)
RS["B28"].number_format = PCT2; RS["B28"].font = f_bold

rsec(30, "C. FORECASTS")
for i, h in enumerate(["Source (date)", "View", "", "", "Implication for model"]):
    if h: c = RS.cell(row=31, column=1 + i, value=h); c.font = f_bold; c.fill = fill_sec
fc = [
    ("Bank of Ireland (May 2026)", "RPPI +4% in 2026, down from +7% in 2025; affordability 'stretched' (avg price 8x earnings).", "Supports +2.5% to +3% near term."),
    ("Sherry FitzGerald (Dec 2025)", "Price growth close to 5% in 2026; ~48,000 homes a year needed to 2030 (Knight Frank).", "Bull-case anchor."),
    ("ESRI (Sept 2026)", "House prices ~17% above fundamentals (incomes, rates, demographics), up from 8-10% in Dec 2024.", "Bear case: partial unwind of overvaluation."),
    ("ESRI QEC (Oct 2026)", "Domestic demand +2.6% (2026), +3.4% (2027); inflation 3.6% and 3.3%.", "CPI above 2%, so the rent cap binds."),
    ("Central Bank (2026)", "Completions 39,500 (2026), 41,000 (2027), 45,000 (2028); build times nearly twice 2017 levels.", "Supply stays below need: supports Base/Bull."),
    ("Daft.ie / Ronan Lyons (Q3 2026)", "Dublin listed prices +2.7%; transaction prices nationally +0.8%, slowest since 2020.", "Momentum fading: Year-1 Base only +2.5%."),
]
for i, (a, b, n) in enumerate(fc):
    tbl(32 + i, a, b, n, 34, True)

rsec(39, "D. MACRO DRIVERS")
macro = [
    ("Interest rates", "ECB deposit rate 2.50% after a September 2026 hike; held 29 Oct 2026. Irish BTL variable rates ~4.85%-5.45%. Variable-rate exposure is tested with the Year-6 rate lever and Sensitivity Tables 1, 2 and 6."),
    ("Population & migration", "Population 5.53M (Apr 2026), +1.2% in a year; net migration +48,100, down from 59,700 and 79,300. Still among the fastest-growing in Europe (Bank of Ireland): steady rental demand in Dublin."),
    ("Supply pipeline", "Completions rising but short of the ~48-50k a year needed; apartment viability is weak, so new Dublin apartment supply stays thin. Supports rents and resale apartment values."),
    ("Rent regulation", "From 1 Mar 2026: national rent control, rises capped at 2% or CPI if lower; new tenancies run for 6 years, with rent reset to market at the end of the cycle (RTB). The model applies the cap and resets in Year 7."),
    ("Tax environment", "Rental profit taxed at the marginal rate (up to ~52% with USC/PRSI); interest is deductible but principal is not. PRSI rising 0.15% from Oct 2026 and Oct 2027. Residential Premises Rental Income Relief (up to €1,000) ends after 2027."),
]
for i, (a, b) in enumerate(macro):
    r = 40 + i
    put(RS, f"A{r}", a, f_bold, align=wrap)
    RS.merge_cells(start_row=r, start_column=2, end_row=r, end_column=5)
    put(RS, f"B{r}", b, align=wrap)
    RS.row_dimensions[r].height = 46

rsec(46, "E. SCENARIO DERIVATION (Assumptions rows 66-70)")
sj = [
    ("BASE: +2.5% / +3% / +3% (CAGR ~2.9%)", "Dublin RPPI +3.9% and slowing; BOI forecasts 4% nationally for 2026. Long-run 3% ~ nominal income growth, below the 6-7% recovery decade because ESRI flags 17% overvaluation and affordability is stretched. Market rents +3% a year; sitting-tenant rent capped at 2%."),
    ("BULL: +4% / +5% / +4.5% (CAGR ~4.5%)", "Supply shortfall persists (completions below 50k a year), population keeps growing ~1%, and ECB stops hiking. Close to Sherry FitzGerald's ~5% view. Market rents +4% a year."),
    ("BEAR: -3% / -5% / +1% (CAGR ~0%)", "ESRI's overvaluation partly unwinds (about -8% over two years), followed by slow growth. Year-10 value roughly equals today's price, a real loss of ~20%. Market rents -1% then +1.5%."),
]
for i, (a, b) in enumerate(sj):
    r = 47 + i
    put(RS, f"A{r}", a, f_bold, align=wrap)
    RS.merge_cells(start_row=r, start_column=2, end_row=r, end_column=5)
    put(RS, f"B{r}", b, align=wrap)
    RS.row_dimensions[r].height = 52

rsec(51, "F. SOURCES")
srcs = [
    ("CSO RPPI Sept 2026 (Law Society Gazette)", "https://www.lawsociety.ie/gazette/top-stories/2026/november/house-costs-in-dublin-rose-by-3.9-over-year"),
    ("CSO RPPI: Dublin price index history", "https://www.cso.ie/en/releasesandpublications/ep/p-rppi/rppi16/dub"),
    ("CSO RPPI Nov 2025", "https://www.cso.ie/en/releasesandpublications/ep/p-rppi/residentialpropertypriceindexnovember2025"),
    ("CSO RPPI July 2026 houses vs apartments (Irish Examiner)", "https://www.irishexaminer.com/business/economy/arid-41911684.html"),
    ("Daft.ie Rental Report Q1 2026 (PDF)", "https://www.rte.ie/documents/news/2026/05/daft.ie-rental-report-2026q1.pdf"),
    ("Daft.ie Dublin 2-bed rent Q2 2026 (Dublin People)", "https://dublinpeople.com/news/dublin/articles/2026/08/24/dub-rents-25/"),
    ("Daft.ie Rental Report Q3 2026", "https://www.daft.ie/report/marc-coleman"),
    ("Daft.ie Sales Report Q3 2026 (Irish Examiner)", "https://www.irishexaminer.com/news/arid-41916280.html"),
    ("RTB rents in Europe comparison (RTE)", "https://www.rte.ie/news/business/2026/0405/1566492-rents-europe"),
    ("ESRI: house prices ~17% above fundamentals", "https://www.esri.ie/node/10950"),
    ("ESRI Autumn 2026 QEC (Chartered Accountants)", "https://www.charteredaccountants.ie/News/knowledge-centre-news-item/autumn-2026-quarterly-economic-commentary-published-by-the-esri"),
    ("Bank of Ireland 2026 house price forecast", "https://www.bankofireland.com/about-bank-of-ireland/press-releases/2026/irish-housing-market-set-for-steady-price-growth-despite-early-year-softness/"),
    ("Property experts 2026 outlook (Irish Times)", "https://www.irishtimes.com/property/residential/2025/12/05/what-does-the-housing-market-have-in-store-in-2026-property-experts-weigh-in/"),
    ("Central Bank completions forecast (Irish Examiner)", "https://www.irishexaminer.com/business/economy/arid-41911285.html"),
    ("CSO Population & Migration April 2026", "https://www-cloud.cso.ie/en/releasesandpublications/ep/p-pme/populationandmigrationestimatesapril2026/keyfindings/"),
    ("ECB monetary policy decision 29 Oct 2026", "https://ecb.europa.eu/press/pr/date/2026/html/ecb.mp261029~9a493adf17.en.html"),
    ("Bank of Ireland buy-to-let (70% LTV, terms)", "https://personalbanking.bankofireland.com/borrow/mortgages/investor/application-process"),
    ("Bank of Ireland buy-to-let rates example", "https://personalbanking.bankofireland.com/borrow/mortgages/investor/"),
    ("ICS Mortgages buy-to-let rates", "https://www.icsmortgages.ie/mortgages/buy-to-let-rates"),
    ("RTB: rental law changes from 1 March 2026", "https://rtb.ie/?p=55320"),
    ("Revenue: Residential Premises Rental Income Relief", "https://www.revenue.ie/en/tax-professionals/tdm/income-tax-capital-gains-tax-corporation-tax/part-15/15-03-04.pdf"),
    ("LPT bands 2026-2030 (Forvis Mazars)", "https://www.forvismazars.com/ie/en/insights/news-opinions/irelands-local-property-tax-update-2025"),
    ("Budget 2027 highlights, PRSI (Crowe)", "https://www.crowe.com/ie/insights/budget-2027-highlights"),
    ("Apartment management fees (Irish Times)", "https://www.irishtimes.com/property/residential/2026/03/16/our-apartment-management-fee-has-risen-by-more-than-50-in-seven-years-is-this-justified/"),
]
for i, (a, u) in enumerate(srcs):
    r = 52 + i
    put(RS, f"A{r}", a, f_base, align=Alignment(vertical="top"))
    RS.merge_cells(start_row=r, start_column=2, end_row=r, end_column=5)
    c = put(RS, f"B{r}", u, Font(name=F, size=9, color="0563C1", underline="single")); c.hyperlink = u

# =====================================================================
# EXEC SUMMARY
# =====================================================================
EX = wb.create_sheet("Exec_Summary")
style_ws(EX)
EX.column_dimensions["A"].width = 2; EX.column_dimensions["B"].width = 32; EX.column_dimensions["C"].width = 112
put(EX, "B1", "Executive Investment Assessment: Dublin 2-Bed Buy-to-Let", f_title)
put(EX, "B2", "€425k city 2-bed, 70% LTV at 5% variable, €2,650 rent, higher-rate taxpayer, 10-year hold. Rows 5-10 are live formulas.", f_sub)
def exrow(r, label, val, h=30, bold=False, fill=None):
    c1 = put(EX, f"B{r}", label, f_bold, align=wrap); c2 = put(EX, f"C{r}", val, f_bold if bold else f_base, align=wrap)
    if fill: c1.fill = fill; c2.fill = fill
    EX.row_dimensions[r].height = h
for c in (2, 3): EX.cell(row=4, column=c).fill = fill_hdr
EX["B4"] = "VERDICT"; EX["B4"].font = f_hdr
m = lambda k: MET[k]
exrow(5, "Recommendation",
      f'=IF({m("anpv")}>=0,"CONDITIONAL PROCEED. After-tax IRR of "&TEXT({m("airr")},"0.0%")&" clears the "&TEXT({AS["hurdle"]},"0%")&" hurdle (NPV "&TEXT({m("anpv")},"€#,##0")&"), but only just, and almost all of the return comes from appreciation at exit. Proceed only if you can buy at or below €425k with rent verified at ~€2,650 and a clean OMC/defects history.","DO NOT PROCEED at these terms. After-tax IRR of "&TEXT({m("airr")},"0.0%")&" is below the "&TEXT({AS["hurdle"]},"0%")&" hurdle (NPV "&TEXT({m("anpv")},"€#,##0;(€#,##0)")&").")',
      58, True, PatternFill("solid", fgColor="FFF2CC"))
exrow(6, "Scenario after-tax IRRs (Bear / Base / Bull)",
      f'=TEXT({SCN["bear"]["After-tax IRR"]},"0.0%")&"  /  "&TEXT({SCN["base"]["After-tax IRR"]},"0.0%")&"  /  "&TEXT({SCN["bull"]["After-tax IRR"]},"0.0%")&"   |   Pre-tax: "&TEXT({SCN["bear"]["Pre-tax IRR"]},"0.0%")&" / "&TEXT({SCN["base"]["Pre-tax IRR"]},"0.0%")&" / "&TEXT({SCN["bull"]["Pre-tax IRR"]},"0.0%")', 22)
exrow(7, "Why Dublin beats Toronto",
      f'="Gross yield "&TEXT({m("gy")},"0.0%")&" and net yield "&TEXT({m("cap")},"0.0%")&" vs a "&TEXT({AS["r1"]},"0.0%")&" mortgage: unlevered IRR "&TEXT({m("uirr")},"0.0%")&", leverage spread "&TEXT({m("spread")},"+0.0%;-0.0%")&". Borrowing adds value here (the Toronto condo had a 3.2% yield against a 6% loan). DSCR "&TEXT({m("dscr")},"0.00x")&"."', 34)
exrow(8, "The tax squeeze",
      f'="Year-1 pre-tax cash flow "&TEXT(Model!$D${R["pcf"]},"€#,##0")&" shrinks to "&TEXT(Model!$D${R["acf"]},"€#,##0")&" after tax (~"&TEXT(Model!$D${R["acf"]}/12,"€#,##0")&"/month), because principal repayments are taxed as profit. Over the hold, tax takes "&TEXT({m("taxtot")},"€#,##0")&" ("&TEXT({m("taxshare")},"0%")&" of pre-tax profit)."', 34)
exrow(9, "Margin of safety",
      f'="Break-even (after-tax IRR 0%) needs "&TEXT({m("req_0_cagr")},"+0.0%;-0.0%")&"/yr appreciation; the 7% hurdle needs "&TEXT({m("req_h_cagr")},"0.0%")&"/yr vs a Base of "&TEXT(Assumptions!$C$71,"0.0%")&". Rent can fall to "&TEXT({m("be_rent")},"€#,##0")&"/month before the mortgage is uncovered."', 34)
exrow(10, "Capital required",
      f'="Total upfront: "&TEXT({AS["equity0"]},"€#,##0")&" (30% deposit "&TEXT({AS["dp"]},"€#,##0")&" + costs + fit-out). Lenders also test your income: buy-to-let loans typically cap repayments at ~35% of income (AIB)."', 30)
for c in (2, 3): EX.cell(row=12, column=c).fill = fill_hdr
EX["B12"] = "KEY RISKS"; EX["B12"].font = f_hdr
risks = [
    ("1. Valuation risk", "ESRI estimates Irish prices are ~17% above fundamentals, and Dublin momentum is fading (transaction prices fell 2.3% y/y in June 2026; asking prices +2.7%). In the Bear case the after-tax IRR falls to ~3%; at 0% appreciation it is ~3.8%, and at -2% a year it turns negative (Sensitivity Table 1)."),
    ("2. Return is back-ended", "Cumulative after-tax cash flow over 10 years is only ~€29k on €142k invested. About 80% of the profit arrives at sale, so a forced early sale or a weak market in 2036 hits returns hard."),
    ("3. Rent regulation", "Sitting-tenant rent can only rise 2% (or CPI if lower) while costs rise ~3%, until the 6-year reset. A tenant in situ may also reduce the buyer pool on exit; take legal advice on the termination grounds that apply to your tenancy."),
    ("4. Tax", "A higher-rate landlord pays ~47.5% on rental profit (53% with 8% USC) and 33% CGT. Table 5 shows the after-tax IRR drops ~1 point for each 10 points of marginal rate. The €1,000 landlord relief ends after 2027 and PRSI is rising."),
    ("5. Interest rates", "Variable BTL rates track the ECB, which hiked in Sept 2026. +1% from Year 6 (Assumptions!B20) or a 6% rate throughout (Table 1) cuts the after-tax IRR by roughly 0.5-1.5 points; cash flow stays positive (DSCR 1.23x at 6%)."),
    ("6. Management & apartment costs", "Self-management is assumed. Paying a letting agent (~13% incl. VAT, Assumptions!B42) drops the after-tax IRR to ~7.0%, right on the hurdle. Service charges have been rising faster than inflation, and older Dublin blocks can face special levies for fire-safety or structural defect remediation. Review the OMC accounts, sinking fund and any defect reports before buying."),
    ("7. Rent assumption", "€2,650 is the Daft asking-rent average for a Dublin 2-bed; RTB registered new-tenancy rents are lower (~€2,241). Verify with comparable leases in the specific building."),
]
for i, (a, b) in enumerate(risks):
    exrow(13 + i, a, b, 46)
for c in (2, 3): EX.cell(row=21, column=c).fill = fill_hdr
EX["B21"] = "TORONTO vs DUBLIN (same framework)"; EX["B21"].font = f_hdr
cmp_rows = [
    ("Toronto condo (CAD 1M)", "Gross yield 4.8%, cap rate 3.2% vs 6% mortgage: negative leverage. Pre-tax IRR 3.6%, -$2,060/month cash drain. Verdict: do not proceed."),
    ("Dublin 2-bed (€425k)", f'="Gross yield "&TEXT({m("gy")},"0.0%")&", cap rate "&TEXT({m("cap")},"0.0%")&" vs 5% mortgage: positive leverage. Pre-tax IRR "&TEXT({m("pirr")},"0.0%")&", after-tax "&TEXT({m("airr")},"0.0%")&", cash-flow positive. The main drag is tax, not the deal itself."'),
    ("The lesson", "The rent-to-price ratio decides whether leverage helps or hurts. Toronto's problem was price relative to rent; Dublin's is tax and regulation. Same model, very different answers."),
]
for i, (a, b) in enumerate(cmp_rows):
    exrow(22 + i, a, b, 34)
for c in (2, 3): EX.cell(row=26, column=c).fill = fill_hdr
EX["B26"] = "NEXT STEPS"; EX["B26"].font = f_hdr
steps = [
    ("If buying your own home first", "A first-time buyer gets 90% LTV and owner-occupier rates (~3.2%-3.5% fixed vs ~5% BTL) and pays no tax on the gain (principal private residence relief). A buy-vs-rent model would answer that question directly."),
    ("Due diligence", "Property Price Register comps for the exact block; 3+ comparable lease quotes; OMC accounts, sinking fund and defect history; BER rating (better BER = cheaper green rates); tenancy status if buying with a tenant in situ."),
    ("Tax advice", "Confirm your marginal rate, PRSI class and the treatment of pre-letting expenses with a Chartered Tax Adviser before committing."),
]
for i, (a, b) in enumerate(steps):
    exrow(27 + i, a, b, 40)
EX.freeze_panes = "B4"

wb._sheets = [wb[n] for n in ["Dashboard", "Exec_Summary", "Research", "Assumptions", "Model", "Amortization", "Sensitivity", "Scenario_Calc", "Sens_Calc"]]
wb.save(OUT)
print("saved", OUT)
