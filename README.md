# Multifamily Development Underwriting Toolkit

A ground-up multifamily development model built two ways that must agree:

- a **Python engine** (`mfdev/`, numpy-financial + pandas) that runs the deal month by month, and
- a **generated Excel model** (`output/mf_dev_model.xlsx`) where every number on the model sheets is a live formula tracing back to the Inputs tab.

The tests hold the two together: Microsoft Excel recalculates the workbook, and its IRRs, multiples and waterfall results must match Python to 1e-9.

> **The sample deal is hypothetical.** It is a made-up 300-unit Sun Belt garden-style project with illustrative 2026 assumptions. It is not a Rosewood deal and not a real transaction.

## Start here (no coding needed)

**To open the Excel model:**
1. Click **[Download the Excel model](https://github.com/mrbarnett937/multifamily-dev-underwriting/raw/main/output/mf_dev_model.xlsx)**. The file (`mf_dev_model.xlsx`) saves to your Downloads folder.
2. Open it in Excel. If Excel shows a yellow "Protected View" bar, click **Enable Editing** so the formulas recalculate.
3. Start on the **Returns** tab for the answer, then go to **Inputs**. The blue cells on Inputs are assumptions. Change any one (rent growth, exit cap, hard cost per unit) and every other tab reprices.
4. The tabs in order: **Inputs → Budget → CashFlow** (monthly) **→ Waterfall** (LP/GP split) **→ Returns**, plus **Sensitivity** grids.

**To try it without downloading:** the [interactive version on my portfolio](https://mrbarnett937.github.io/#model) runs in any browser. Drag the two sliders to change rent growth and exit cap.

**To read the code:** the files above this page are the Python engine (`mfdev/`) and its tests (`tests/`). The sections below explain how it works and how it was checked. You don't need to run anything to review it.

## Sample deal at a glance

| | |
|---|---|
| Program | 300 units, garden-style, hypothetical Sun Belt suburb |
| Total development cost (before interest) | $65.8M ($219,308 / unit) |
| Capital stack | 40% equity funded first ($26.3M), 60% construction loan at 7.0% |
| Schedule | 20-month build, first units delivered month 16, 22 leases / month, stabilized month 28 |
| Untrended yield on cost | 5.82%, a 57 bp spread to the 5.25% exit cap |
| Sale (month 60) | $86.0M on forward 12-month NOI ($286,559 / unit) |
| Unlevered / levered IRR | 10.4% / 13.3% |
| Equity multiple / profit | 1.80x / $21.1M |
| LP / GP IRR after promote | 12.7% / 18.6% |

### Levered IRR: rent growth vs. exit cap

| Rent growth \ Exit cap | 4.75% | 5.00% | **5.25%** | 5.50% | 5.75% | 6.00% |
|---|---|---|---|---|---|---|
| 0% | 4.6% | 2.1% | -0.5% | -3.0% | -5.6% | -8.3% |
| 1% | 9.4% | 7.0% | 4.7% | 2.4% | 0.1% | -2.2% |
| 2% | 13.6% | 11.4% | 9.2% | 7.1% | 5.0% | 2.9% |
| **3%** | 17.5% | 15.4% | **13.3%** | 11.3% | 9.4% | 7.4% |
| 4% | 21.1% | 19.1% | 17.1% | 15.2% | 13.3% | 11.5% |
| 5% | 24.5% | 22.5% | 20.6% | 18.8% | 17.0% | 15.2% |

The read: with a ~57 bp development spread, this deal depends on rent growth. Flat rents at today's cap rates lose money, and each 25 bp of exit cap expansion costs about 2 points of levered IRR. Hard cost matters more than lease-up pace: $7,500 / unit moves IRR about 2 points, while 4 extra leases a month moves it less than 1 point.

## Model walk-through

1. **Budget** (`Budget` tab): land, hard cost, contingency (5% of hard), soft cost (15% of hard), loan fee. Land, the loan fee and 40% of soft costs land at closing; the rest is spread evenly over construction.
2. **Lease-up**: units deliver in phases from month 16. Occupancy grows by the lease-up pace but can't exceed 94% of delivered units. Concessions (8% of rent) apply until the property stabilizes.
3. **Operations**: rents and other income are trended monthly at the rent-growth rate from today's dollars. Opex is charged per delivered unit and grows at 3%.
4. **Construction loan**: equity is fully funded first, then the loan. Interest accrues on the prior balance. Any month NOI can't cover interest, the loan funds the shortfall, so interest carry is capitalized without circular references.
5. **Exit**: the buyer's forward 12-month NOI is capitalized at the exit cap, less 1.5% selling costs, and the loan is repaid.
6. **JV waterfall** (`Waterfall` tab): 90% LP / 10% GP equity. Tier 1 is pro rata until the LP earns an 8% IRR, tier 2 is 80/20 until the LP earns 12%, and tier 3 is 70/30 after that. Each hurdle has its own LP account that compounds monthly, so clearing an account means the LP's IRR equals that hurdle exactly (tested).
7. **Returns**: monthly IRRs are annualized as `(1+IRR)^12-1` in both Python and Excel.

## Running it

```bash
pip install -e ".[test]"
python -m mfdev.build_excel examples/sample_deal.yaml output/mf_dev_model.xlsx
scripts/recalc_excel.sh output/mf_dev_model.xlsx   # macOS + Microsoft Excel: Excel recalculates and saves
pytest -v
```

To underwrite a different deal, copy `examples/sample_deal.yaml`, change the inputs and rebuild.

## How this was built

I built this with Claude Code as a pair-programmer. The split of work was deliberate:

**What I decided**
- The deal logic and the order of the cash flow: equity first, then the loan; shortfalls capitalized; exit on forward NOI rather than trailing.
- The waterfall structure: IRR hurdles with compounding hurdle accounts, not a simple pref-plus-split, because that's how JV agreements are actually written.
- The assumptions in `sample_deal.yaml`, and which sensitivities matter for a development deal (rent growth × exit cap, hard cost × lease-up pace).
- What "correct" means, and therefore what to test.

**What the AI did**
- Wrote the first draft of the engine, the openpyxl workbook builder and the test scaffolding from that spec.
- Wrote the Excel formulas row by row to mirror the Python.

**How I verified it**
- Every Excel number is recomputed by Microsoft Excel itself, not openpyxl, and compared with Python (`tests/test_excel_matches_python.py`).
- The waterfall is tested against cases I can work by hand: exactly meeting the 8% pref gives the LP 8.000% with no promote, clearing tier 2 gives exactly 12%, residual cash splits 70/30, and losses are shared pro rata (`tests/test_waterfall.py`).
- Structural checks: sources equal uses, the budget is fully spent, equity goes in before debt, the loan is repaid at sale, and IRR moves in the right direction for cap, growth and cost (`tests/test_model.py`).
- The Sensitivity tab has check cells that tie each grid's base case to the live formulas.

## Limitations

- **Hypothetical deal.** Assumptions are illustrative, not sourced comps.
- **The JV waterfall runs on the hypothetical deal only.** It is not drawn from any real transaction.
- The sensitivity grids in Excel are values from the Python engine (openpyxl can't author Excel data tables). The check cells confirm they tie to the live model.
- Simplifications: one construction loan held to sale (no permanent refinance), straight-line cost draws, no property-tax reassessment at sale, no GP catch-up, monthly rather than daily IRR.
