# Dublin Buy-to-Let: 10-Year Financial Model with Irish Tax

A fully dynamic Excel model that evaluates a typical Dublin city 2-bed apartment as a leveraged buy-to-let investment over a 10-year hold. It combines current Irish market research (CSO, Daft.ie, RTB, ESRI, Central Bank, Bank of Ireland) with Irish lending rules, the March 2026 rent-control regime and a full landlord tax layer: income tax, USC and PRSI on rental profit, plus capital gains tax on exit.

It's the companion to my [Toronto condo investment model](https://github.com/lasc01/toronto-condo-investment-model). Same framework, very different answer.

![Dashboard](images/dashboard.png)

## The question

Should a higher-rate taxpayer buy a €425,000 Dublin 2-bed with a 30% deposit and a 5% buy-to-let mortgage, let it at €2,650/month and hold it for 10 years?

## Headline findings (Base case)

| Metric | Result |
|---|---|
| After-tax levered IRR | **8.2%** (vs 7% hurdle) |
| Pre-tax levered IRR | **13.1%** |
| After-tax NPV at 7% | **€15.8k** |
| Gross yield / net yield | **7.5% / 6.2%** vs a 5% mortgage, so borrowing adds value |
| Year-1 cash flow | **€7,113 pre-tax, €2,803 after tax** (~€234/month) |
| Tax over the hold | **€113k**, 41% of pre-tax profit |
| Appreciation needed for the 7% hurdle | **2.1%/yr** |

**Verdict: conditional proceed.** The deal clears the hurdle, but only just, and about 80% of the profit arrives at sale. Using a letting agent (~13% incl. VAT) drops the after-tax IRR to ~7.0%, right on the hurdle.

### Scenarios

| Scenario | Appreciation Yr1 / Yr2 / Yr3-10 | 10-yr CAGR | After-tax IRR | Pre-tax IRR | Net profit after tax |
|---|---|---|---|---|---|
| Bear | -3% / -5% / +1% | 0.0% | 3.2% | 7.4% | €49k |
| Base | +2.5% / +3% / +3% | 2.9% | 8.2% | 13.1% | €159k |
| Bull | +4% / +5% / +4.5% | 4.5% | 10.4% | 15.6% | €224k |

## Toronto vs Dublin

| | Toronto condo (CAD 1M) | Dublin 2-bed (€425k) |
|---|---|---|
| Gross yield | 4.8% | 7.5% |
| Net yield vs mortgage rate | 3.2% vs 6.0% (negative leverage) | 6.2% vs 5.0% (positive leverage) |
| Year-1 cash flow | -$24.7k pre-tax | +€7.1k pre-tax, +€2.8k after tax |
| Pre-tax IRR (base) | 3.6% | 13.1% |
| Main problem | Price relative to rent | Tax and rent regulation |
| Verdict | Don't proceed | Conditional proceed |

The rent-to-price ratio decides whether leverage helps or hurts.

## How the assumptions were set

* **Price & rent:** Daft.ie Dublin 2-bed average rent €2,634/month (Q2 2026); city 2-bed listings mostly €385k-€450k. RTB registered rents are lower (~€2,241), so rent is flagged as a key check.
* **History:** Dublin prices fell 59% from the Feb 2007 peak to 2012. National prices then roughly doubled from 2015 to 2025, but peak to peak (2007 to 2026) they grew only ~1.3% a year.
* **Forecasts:** Bank of Ireland expects +4% in 2026; Sherry FitzGerald ~5%; the ESRI estimates prices are ~17% above fundamentals; CSO shows Dublin growth slowing to +3.9% (Sep 2026).
* **Macro:** ECB deposit rate 2.50%; population +1.2% a year; completions forecast at 39.5k-45k against a need of ~50k a year.
* **Lending:** Central Bank rules cap buy-to-let at 70% LTV; BTL variable rates ~4.85%-5.45%.
* **Rent control (from 1 March 2026):** increases capped at 2% or CPI if lower; 6-year tenancies; reset to market at the end of the cycle. The model applies the cap and resets the rent in Year 7.

## Irish tax layer

* Rental profit = rent - deductible costs - mortgage **interest** - capital allowances. **Principal repayments aren't deductible**, so a landlord pays tax on cash they don't receive.
* Local Property Tax is modelled as a cost but excluded from deductions.
* Taxed at the combined marginal rate (40% income tax + 3% USC + 4.5% PRSI = 47.5%, all adjustable), with **rental losses carried forward**.
* Residential Premises Rental Income Relief (up to €1,000) for 2027.
* Capital allowances on fit-out at 12.5% a year over 8 years.
* CGT at 33% on exit after acquisition and selling costs and the €1,270 annual exemption.
* A switch turns tax off for a pre-tax view.

## Sensitivity analysis

![Sensitivity](images/sensitivity.png)

Six tables:

1. After-tax IRR across mortgage rates (4%-6%) and appreciation (-2% to +5%)
2. Pre-tax IRR on the same grid
3. Equity at exit
4. Net profit after all taxes
5. After-tax IRR by the investor's own marginal tax rate
6. Year-1 cash flow by mortgage rate

At 0% appreciation the after-tax IRR is still 3.8%; at -2% a year it turns negative.

## Workbook structure

| Tab | What it does |
|---|---|
| Dashboard | KPIs, live Bear/Base/Bull comparison, equity and after-tax cash flow charts |
| Exec_Summary | Verdict, risks, Toronto comparison and next steps; headline numbers are live formulas |
| Research | Price history, current market, forecasts, macro drivers, scenario derivation, sources |
| Assumptions | Every input in one place (blue = editable), with a scenario drop-down |
| Model | 10-year model: rent cap and reset, itemized costs, NOI, debt service, Case V tax with loss carry-forward, after-tax cash flow, equity build-up, CGT, IRR/NPV. Formula logic is written next to each row |
| Amortization | Full-term annual mortgage schedule |
| Sensitivity | Six sensitivity tables |
| Scenario_Calc / Sens_Calc | Calculation engines behind the scenario comparison and sensitivity grids |

## Validation

* The base-case after-tax IRR (8.198%) and pre-tax IRR (13.065%) are reproduced exactly by an independent Python calculation.
* An equity reconciliation row (deposit + principal paydown + appreciation = equity) checks to zero every year.
* Stress-tested toggles: tax off (after-tax = pre-tax), 5-year exit, Bear scenario, letting agent, rate shock, 8% USC. No formula errors.

## Rebuilding the workbook

```bash
pip install openpyxl
python src/build_dublin.py
```

Open the output in Excel to calculate the formulas.

## Skills demonstrated

Financial modelling (levered DCF, IRR/NPV, amortization), tax modelling (Irish Case V rules, loss carry-forward, CGT), regulatory modelling (rent control), scenario and sensitivity analysis, market research and synthesis, model validation and reconciliation, Excel model design, and Python automation (openpyxl).

## Disclaimer

This is an analytical portfolio project, not financial or tax advice. Market data reflects sources available as of November 2026; tax rules are simplified for an individual Irish-resident landlord.

---
**Author:** Olamide Abioro, Data Analyst · MSc Data Analytics (First Class), National College of Ireland · Dublin
