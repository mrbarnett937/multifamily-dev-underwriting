"""Write the deal to an .xlsx with live formulas (openpyxl).

Sheets: Inputs (named cells) -> Budget -> CashFlow (monthly) -> Waterfall -> Returns,
plus Sensitivity. Every number on CashFlow, Waterfall and Returns is a formula that
traces back to Inputs, so changing an input in Excel reprices the deal.

The two-way sensitivity grids are values written by the Python engine (Excel data
tables can't be authored with openpyxl). A live check cell compares the grid's
base-case cell to the formula-driven IRR on Returns.

Usage: python -m mfdev.build_excel [deal.yaml] [out.xlsx]
"""
from __future__ import annotations

import sys
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName

from .inputs import Deal, load_deal
from . import sensitivity as sens

BLUE = Font(color="1F4E9E")          # hard-coded inputs
BOLD = Font(bold=True)
HDR = PatternFill("solid", fgColor="1F3A5F")
HDR_FONT = Font(bold=True, color="FFFFFF")
INPUT_FILL = PatternFill("solid", fgColor="FFF7E0")
THIN = Border(bottom=Side(style="thin", color="999999"))
USD = '#,##0;(#,##0);"-"'
USD2 = '$#,##0;($#,##0);"-"'
PCT = "0.00%"
MULT = '0.00"x"'

FIRST_COL = 3  # CashFlow / Waterfall: column C is month 0


def _name(wb, name, ref):
    wb.defined_names[name] = DefinedName(name, attr_text=ref)


def _title(ws, text, sub):
    ws["A1"] = text
    ws["A1"].font = Font(bold=True, size=14)
    ws["A2"] = sub
    ws["A2"].font = Font(italic=True, color="B45309")


INPUTS = [
    # (label, name, attr, fmt)
    ("Program & budget", None, None, None),
    ("Units", "Units", "units", "#,##0"),
    ("Land cost", "LandCost", "land_cost", USD2),
    ("Hard cost per unit", "HardPerUnit", "hard_cost_per_unit", USD2),
    ("Soft cost (% of hard)", "SoftPct", "soft_cost_pct_of_hard", PCT),
    ("Contingency (% of hard)", "ContPct", "contingency_pct_of_hard", PCT),
    ("Soft cost spent at closing (%)", "UpfrontSoft", "upfront_soft_cost_share", PCT),
    ("Schedule (months from land closing)", None, None, None),
    ("Construction start month", "ConStart", "construction_start_month", "0"),
    ("Construction duration (months)", "ConMonths", "construction_months", "0"),
    ("First delivery month", "FirstDelivery", "first_delivery_month", "0"),
    ("Units delivered per month", "DeliveriesPerMonth", "units_delivered_per_month", "0"),
    ("Revenue", None, None, None),
    ("Market rent ($/unit/mo, today)", "MarketRent", "market_rent", USD2),
    ("Other income ($/unit/mo)", "OtherIncome", "other_income_per_unit", USD2),
    ("Annual rent growth", "RentGrowth", "rent_growth", PCT),
    ("Lease-up pace (units/mo)", "LeaseupPace", "leaseup_units_per_month", "0"),
    ("Stabilized occupancy", "StabOcc", "stabilized_occupancy", PCT),
    ("Lease-up concessions (% of rent)", "ConcessionPct", "leaseup_concession_pct", PCT),
    ("Expenses", None, None, None),
    ("Opex per unit per year", "OpexPerUnit", "opex_per_unit_year", USD2),
    ("Annual expense growth", "ExpenseGrowth", "expense_growth", PCT),
    ("Construction loan", None, None, None),
    ("Loan-to-cost", "LTC", "loan_to_cost", PCT),
    ("Interest rate", "InterestRate", "interest_rate", PCT),
    ("Loan fee (% of loan)", "LoanFeePct", "loan_fee_pct", PCT),
    ("Exit", None, None, None),
    ("Hold / sale month", "Hold", "hold_months", "0"),
    ("Exit cap rate (forward NOI)", "ExitCap", "exit_cap_rate", PCT),
    ("Selling costs", "SellCost", "selling_cost_pct", PCT),
    ("JV structure", None, None, None),
    ("LP share of equity", "LPShare", "lp_share", PCT),
]


def _inputs_sheet(wb, deal: Deal):
    ws = wb.active
    ws.title = "Inputs"
    _title(ws, deal.deal_name, "HYPOTHETICAL sample deal for demonstration. Blue cells are inputs.")
    r = 4
    for label, name, attr, fmt in INPUTS:
        if name is None:
            ws.cell(r, 1, label).font = BOLD
            r += 1
            continue
        ws.cell(r, 1, label)
        c = ws.cell(r, 2, getattr(deal, attr))
        c.font, c.fill, c.number_format = BLUE, INPUT_FILL, fmt
        _name(wb, name, f"Inputs!$B${r}")
        r += 1
    ws.cell(r, 1, "Waterfall tiers").font = BOLD
    r += 1
    ws.cell(r, 1, "Tier"); ws.cell(r, 2, "LP IRR hurdle"); ws.cell(r, 3, "LP split"); ws.cell(r, 4, "GP split")
    for c in range(1, 5):
        ws.cell(r, c).font = BOLD
    r += 1
    for k, tr in enumerate(deal.tiers, start=1):
        ws.cell(r, 1, f"Tier {k}")
        h = ws.cell(r, 2, tr.hurdle_irr if tr.hurdle_irr is not None else "residual")
        s = ws.cell(r, 3, tr.lp_split)
        ws.cell(r, 4, f"=1-C{r}").number_format = PCT
        for cell in (h, s):
            cell.font, cell.fill, cell.number_format = BLUE, INPUT_FILL, PCT
        if tr.hurdle_irr is not None:
            _name(wb, f"Hurdle{k}", f"Inputs!$B${r}")
        _name(wb, f"Split{k}", f"Inputs!$C${r}")
        r += 1
    ws.column_dimensions["A"].width = 36
    ws.column_dimensions["B"].width = 16


def _budget_sheet(wb):
    ws = wb.create_sheet("Budget")
    _title(ws, "Development budget", "All formulas, driven by Inputs.")
    rows = [
        ("Land", "LandCost", "BudLand"),
        ("Hard cost", "Units*HardPerUnit", "BudHard"),
        ("Contingency", "BudHard*ContPct", "BudCont"),
        ("Soft cost", "BudHard*SoftPct", "BudSoft"),
        ("Loan fee", "LoanFeePct*LTC*(BudLand+BudHard+BudCont+BudSoft)", "BudFee"),
        ("Total development cost (before interest)", "BudLand+BudHard+BudCont+BudSoft+BudFee", "TDC"),
        ("Equity commitment (funded first)", "(1-LTC)*TDC", "EquityCommit"),
    ]
    ws.cell(4, 1, "Line").font = BOLD; ws.cell(4, 2, "Total").font = BOLD
    ws.cell(4, 3, "Per unit").font = BOLD; ws.cell(4, 4, "% of TDC").font = BOLD
    for i, (label, f, name) in enumerate(rows, start=5):
        ws.cell(i, 1, label)
        ws.cell(i, 2, f"={f}").number_format = USD2
        ws.cell(i, 3, f"=B{i}/Units").number_format = USD2
        ws.cell(i, 4, f"=B{i}/TDC").number_format = "0.0%"
        _name(wb, name, f"Budget!$B${i}")
        if name in ("TDC", "EquityCommit"):
            ws.cell(i, 1).font = BOLD
    ws.column_dimensions["A"].width = 42
    for col in "BCD":
        ws.column_dimensions[col].width = 16


def _cashflow_sheet(wb, deal: Deal):
    ws = wb.create_sheet("CashFlow")
    _title(ws, "Monthly cash flow", "Month 0 = land closing. Runs 12 months past the sale to capitalize forward NOI.")
    T = deal.hold_months + 12
    last = get_column_letter(FIRST_COL + T)
    rows = {}
    spec = [
        ("month", "Month", None),
        ("rentidx", "Rent growth index", "=(1+RentGrowth)^({m}/12)"),
        ("expidx", "Expense growth index", "=(1+ExpenseGrowth)^({m}/12)"),
        (None, "DEVELOPMENT COSTS", None),
        ("land", "Land", "=IF({m}=0,LandCost,0)"),
        ("fee", "Loan fee", "=IF({m}=0,BudFee,0)"),
        ("soft", "Soft cost", "=IF({m}=0,BudSoft*UpfrontSoft,0)+IF(AND({m}>=ConStart,{m}<ConStart+ConMonths),BudSoft*(1-UpfrontSoft)/ConMonths,0)"),
        ("hard", "Hard cost + contingency", "=IF(AND({m}>=ConStart,{m}<ConStart+ConMonths),(BudHard+BudCont)/ConMonths,0)"),
        ("cost", "Total development cost", "=IF({m}<=Hold,{land}+{fee}+{soft}+{hard},0)"),
        (None, "LEASE-UP", None),
        ("delivered", "Units delivered (cumulative)", "=IF({m}>=FirstDelivery,MIN(Units,({m}-FirstDelivery+1)*DeliveriesPerMonth),0)"),
        ("occupied", "Units occupied", "=MIN({occupied_prev}+LeaseupPace,StabOcc*{delivered})"),
        ("conc", "Concession rate", "=IF({occupied}<StabOcc*Units-0.0001,ConcessionPct,0)"),
        (None, "OPERATIONS", None),
        ("rent", "Rental revenue", "={occupied}*MarketRent*{rentidx}*(1-{conc})"),
        ("other", "Other income", "={occupied}*OtherIncome*{rentidx}"),
        ("opex", "Operating expenses", "={delivered}*OpexPerUnit/12*{expidx}"),
        ("noi", "Net operating income", "={rent}+{other}-{opex}"),
        (None, "CONSTRUCTION LOAN (equity first, then loan; shortfalls capitalized)", None),
        ("int", "Interest", "=InterestRate/12*{bal_prev}"),
        ("need", "Funding need", "=IF({m}<=Hold,{cost}+MAX(0,{int}-{noi}),0)"),
        ("eq", "Equity draw", "=MIN({need},EquityCommit-{eq_cum_prev})"),
        ("loan", "Loan draw", "={need}-{eq}"),
        ("bal", "Loan balance", "={bal_prev}+{loan}"),
        ("opcash", "Operating cash after interest", "=IF({m}<=Hold,MAX(0,{noi}-{int}),0)"),
        (None, "EXIT & EQUITY CASH FLOW", None),
        ("sale", "Net sale proceeds", "=IF({m}=Hold,NetSale,0)"),
        ("payoff", "Loan payoff", "=IF({m}=Hold,{bal},0)"),
        ("lev", "Levered cash flow", "=IF({m}<=Hold,-{eq}+{opcash}+{sale}-{payoff},0)"),
        ("unlev", "Unlevered cash flow", "=IF({m}<=Hold,-{cost}+{noi}+{sale},0)"),
    ]
    r = 4
    for key, label, _ in spec:
        if key:
            rows[key] = r
        r += 1

    ws.cell(4, 2, "Total").font = BOLD
    for key, label, f in spec:
        row = rows.get(key)
        if key is None:
            rr = [k for k, (kk, ll, _) in enumerate(spec) if ll == label][0] + 4
            ws.cell(rr, 1, label).font = BOLD
            continue
        ws.cell(row, 1, label)
        if key == "month":
            for m in range(T + 1):
                c = ws.cell(row, FIRST_COL + m, m)
                c.font, c.fill = HDR_FONT, HDR
            continue
        for m in range(T + 1):
            col = get_column_letter(FIRST_COL + m)
            prev = get_column_letter(FIRST_COL + m - 1) if m else None
            refs = {k: f"{col}{v}" for k, v in rows.items()}
            refs["m"] = f"{col}${rows['month']}"
            refs["occupied_prev"] = f"{prev}{rows['occupied']}" if prev else "0"
            refs["bal_prev"] = f"{prev}{rows['bal']}" if prev else "0"
            refs["eq_cum_prev"] = f"SUM($C{rows['eq']}:{prev}{rows['eq']})" if prev else "0"
            c = ws.cell(row, FIRST_COL + m, f.format(**refs))
            c.number_format = PCT if key == "conc" else ("0.000" if key.endswith("idx") else ("#,##0.0" if key in ("delivered", "occupied") else USD))
        if key not in ("rentidx", "expidx", "delivered", "occupied", "conc", "bal"):
            ws.cell(row, 2, f"=SUM(C{row}:{last}{row})").number_format = USD
        if key in ("noi", "cost", "lev", "bal"):
            ws.cell(row, 1).font = BOLD
    for k in ("month", "noi", "bal", "eq", "lev", "unlev", "opcash", "sale", "payoff"):
        _name(wb, f"CF_{k}", f"CashFlow!$C${rows[k]}:${last}${rows[k]}")
    ws.column_dimensions["A"].width = 34
    ws.column_dimensions["B"].width = 15
    for m in range(T + 1):
        ws.column_dimensions[get_column_letter(FIRST_COL + m)].width = 12
    ws.freeze_panes = "C5"
    return rows


def _waterfall_sheet(wb, deal: Deal):
    ws = wb.create_sheet("Waterfall")
    _title(ws, "JV waterfall (IRR hurdles)", "Hurdle accounts compound monthly at (1+hurdle)^(1/12), grow with LP contributions and shrink with LP distributions.")
    H = deal.hold_months
    last = get_column_letter(FIRST_COL + H)
    hurdle_tiers = [k for k, t in enumerate(deal.tiers, start=1) if t.hurdle_irr is not None]
    ntiers = len(deal.tiers)
    rows, r = {}, 4
    order = ["month", "contrib", "dist", "lpc", "gpc"]
    order += [f"pre{k}" for k in hurdle_tiers]
    order += [f"t{k}" for k in range(1, ntiers + 1)]
    order += ["lpd", "gpd"] + [f"end{k}" for k in hurdle_tiers] + ["lpcf", "gpcf"]
    for key in order:
        rows[key] = r
        r += 1
    labels = {"month": "Month", "contrib": "Equity contributions", "dist": "Cash available to distribute",
              "lpc": "LP contribution", "gpc": "GP contribution", "lpd": "LP distributions",
              "gpd": "GP distributions", "lpcf": "LP net cash flow", "gpcf": "GP net cash flow"}
    for k in hurdle_tiers:
        labels[f"pre{k}"] = f"Tier {k} hurdle account (before distributions)"
        labels[f"end{k}"] = f"Tier {k} hurdle account (end of month)"
    for k in range(1, ntiers + 1):
        labels[f"t{k}"] = f"Cash to tier {k}"
    for key in order:
        ws.cell(rows[key], 1, labels[key])
        if key in ("lpd", "gpd", "lpcf", "gpcf"):
            ws.cell(rows[key], 1).font = BOLD

    for m in range(H + 1):
        col = get_column_letter(FIRST_COL + m)
        prev = get_column_letter(FIRST_COL + m - 1) if m else None
        cfcol = get_column_letter(FIRST_COL + m)  # same column layout as CashFlow
        R = lambda k: f"{col}{rows[k]}"
        f = {}
        f["month"] = m
        f["contrib"] = f"=CashFlow!{cfcol}{CF_ROWS['eq']}"
        f["dist"] = f"=MAX(0,CashFlow!{cfcol}{CF_ROWS['opcash']}+CashFlow!{cfcol}{CF_ROWS['sale']}-CashFlow!{cfcol}{CF_ROWS['payoff']})"
        f["lpc"] = f"=LPShare*{R('contrib')}"
        f["gpc"] = f"={R('contrib')}-{R('lpc')}"
        for k in hurdle_tiers:
            prev_end = f"{prev}{rows[f'end{k}']}" if prev else "0"
            f[f"pre{k}"] = f"={prev_end}*(1+Hurdle{k})^(1/12)+{R('lpc')}"
        lp_so_far = []
        for k in range(1, ntiers + 1):
            remaining = R("dist") + "".join(f"-{R(f't{j}')}" for j in range(1, k))
            if k in hurdle_tiers:
                paid = "+".join(lp_so_far) if lp_so_far else "0"
                f[f"t{k}"] = f"=MIN({remaining},MAX(0,{R(f'pre{k}')}-({paid}))/Split{k})"
            else:
                f[f"t{k}"] = f"={remaining}"
            lp_so_far.append(f"Split{k}*{R(f't{k}')}")
        f["lpd"] = "=" + "+".join(lp_so_far)
        f["gpd"] = f"={R('dist')}-{R('lpd')}"
        for k in hurdle_tiers:
            f[f"end{k}"] = f"=MAX(0,{R(f'pre{k}')}-{R('lpd')})"
        f["lpcf"] = f"={R('lpd')}-{R('lpc')}"
        f["gpcf"] = f"={R('gpd')}-{R('gpc')}"
        for key in order:
            c = ws.cell(rows[key], FIRST_COL + m, f[key])
            if key == "month":
                c.font, c.fill = HDR_FONT, HDR
            else:
                c.number_format = USD
    ws.cell(4, 2, "Total").font = BOLD
    for key in order[1:]:
        if not key.startswith(("pre", "end")):
            ws.cell(rows[key], 2, f"=SUM(C{rows[key]}:{last}{rows[key]})").number_format = USD
    _name(wb, "WF_lpcf", f"Waterfall!$C${rows['lpcf']}:${last}${rows['lpcf']}")
    _name(wb, "WF_gpcf", f"Waterfall!$C${rows['gpcf']}:${last}${rows['gpcf']}")
    ws.column_dimensions["A"].width = 44
    ws.column_dimensions["B"].width = 15
    ws.freeze_panes = "C5"


def _returns_sheet(wb):
    ws = wb.create_sheet("Returns", 1)
    _title(ws, "Returns summary", "Monthly IRRs annualized as (1+IRR)^12-1.")
    rows = [
        ("Exit", None, None, None),
        ("Forward 12-month NOI at sale", "SUMPRODUCT((CF_month>Hold)*(CF_month<=Hold+12)*CF_noi)", USD2, "FwdNOI"),
        ("Gross sale price", "FwdNOI/ExitCap", USD2, "GrossSale"),
        ("Sale price per unit", "GrossSale/Units", USD2, None),
        ("Net sale proceeds", "GrossSale*(1-SellCost)", USD2, "NetSale"),
        ("Development", None, None, None),
        ("Total development cost (before interest)", "TDC", USD2, None),
        ("Cost per unit", "TDC/Units", USD2, None),
        ("Untrended yield on cost", "(StabOcc*Units*(MarketRent+OtherIncome)*12-Units*OpexPerUnit)/TDC", PCT, "YOC"),
        ("Development spread vs. exit cap (bps)", "(YOC-ExitCap)*10000", "0", None),
        ("Peak construction loan", "MAX(CashFlow!C1:ZZ1)", USD2, None),
        ("Project", None, None, None),
        ("Unlevered IRR", "(1+IRR(CashFlow!$C$UNLEV,0.01))^12-1", PCT, "UnlevIRR"),
        ("Levered IRR", "(1+IRR(CF_lev,0.01))^12-1", PCT, "LevIRR"),
        ("Equity multiple", "SUMIF(CF_lev,\">0\")/-SUMIF(CF_lev,\"<0\")", MULT, "LevEM"),
        ("Levered profit", "SUM(CF_lev)", USD2, "LevProfit"),
        ("JV partners", None, None, None),
        ("LP IRR", "(1+IRR(WF_lpcf,0.01))^12-1", PCT, "LPIRR"),
        ("LP equity multiple", "SUMIF(WF_lpcf,\">0\")/-SUMIF(WF_lpcf,\"<0\")", MULT, "LPEM"),
        ("GP IRR (incl. promote)", "(1+IRR(WF_gpcf,0.01))^12-1", PCT, "GPIRR"),
        ("GP equity multiple", "SUMIF(WF_gpcf,\">0\")/-SUMIF(WF_gpcf,\"<0\")", MULT, "GPEM"),
    ]
    r = 4
    for label, f, fmt, name in rows:
        if f is None:
            ws.cell(r, 1, label).font = BOLD
        else:
            ws.cell(r, 1, label)
            c = ws.cell(r, 2, "=" + f)
            c.number_format = fmt
            if name:
                _name(wb, name, f"Returns!$B${r}")
        r += 1
    ws.column_dimensions["A"].width = 42
    ws.column_dimensions["B"].width = 18
    return ws


def _sensitivity_sheet(wb, deal: Deal):
    ws = wb.create_sheet("Sensitivity")
    _title(ws, "Sensitivity tables", "Values from the Python engine (full model re-run per cell). Check cells compare the base case to the live formulas.")
    r = 4
    tables = [
        ("Levered IRR: annual rent growth (rows) x exit cap (columns)", "rent_growth", sens.RENT_GROWTH,
         "exit_cap_rate", sens.EXIT_CAP, "levered_irr", PCT, PCT, PCT, "LevIRR"),
        ("LP IRR after promote: annual rent growth (rows) x exit cap (columns)", "rent_growth", sens.RENT_GROWTH,
         "exit_cap_rate", sens.EXIT_CAP, "lp_irr", PCT, PCT, PCT, "LPIRR"),
        ("Levered IRR: hard cost per unit (rows) x lease-up pace, units/mo (columns)", "hard_cost_per_unit", sens.HARD_COST,
         "leaseup_units_per_month", sens.LEASEUP_PACE, "levered_irr", USD2, "0", PCT, "LevIRR"),
    ]
    for title, rf, rv, cf, cv, metric, rfmt, cfmt, vfmt, live in tables:
        ws.cell(r, 1, title).font = BOLD
        g = sens.grid(deal, rf, rv, cf, cv, metric)
        r += 1
        for j, c in enumerate(cv):
            cell = ws.cell(r, 2 + j, c)
            cell.number_format, cell.font, cell.fill = cfmt, HDR_FONT, HDR
        base_cell = None
        for i, rvv in enumerate(rv):
            rc = ws.cell(r + 1 + i, 1, rvv)
            rc.number_format, rc.font = rfmt, BOLD
            for j, c in enumerate(cv):
                cell = ws.cell(r + 1 + i, 2 + j, float(g.loc[rvv, c]))
                cell.number_format = vfmt
                if rvv == getattr(deal, rf) and c == getattr(deal, cf):
                    cell.fill = PatternFill("solid", fgColor="FDE68A")
                    base_cell = cell.coordinate
        r += 1 + len(rv)
        ws.cell(r, 1, "Check: base case cell minus live model")
        ws.cell(r, 2, f"={base_cell}-{live}").number_format = "0.0000%"
        r += 2
    ws.column_dimensions["A"].width = 30
    for j in range(8):
        ws.column_dimensions[get_column_letter(2 + j)].width = 11


CF_ROWS: dict = {}


def build(deal: Deal, out: Path) -> Path:
    wb = Workbook()
    _inputs_sheet(wb, deal)
    _budget_sheet(wb)
    CF_ROWS.clear()
    CF_ROWS.update(_cashflow_sheet(wb, deal))
    ret = _returns_sheet(wb)
    # fix the two placeholder formulas that need CashFlow row numbers
    T = deal.hold_months + 12
    last = get_column_letter(FIRST_COL + T)
    for row in ret.iter_rows(min_col=2, max_col=2):
        c = row[0]
        if isinstance(c.value, str):
            c.value = (c.value.replace("CashFlow!C1:ZZ1", f"CashFlow!C{CF_ROWS['bal']}:{last}{CF_ROWS['bal']}")
                       .replace("CashFlow!$C$UNLEV", f"CashFlow!$C${CF_ROWS['unlev']}:${last}${CF_ROWS['unlev']}"))
    _waterfall_sheet(wb, deal)
    _sensitivity_sheet(wb, deal)
    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out)
    return out


def main(argv=None):
    argv = argv or sys.argv[1:]
    deal_path = Path(argv[0]) if argv else Path("examples/sample_deal.yaml")
    out = Path(argv[1]) if len(argv) > 1 else Path("output/mf_dev_model.xlsx")
    print(build(load_deal(deal_path), out))


if __name__ == "__main__":
    main()
