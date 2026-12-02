"""Hold the Excel model to the Python engine.

1. The generated workbook is formula-driven (no pasted values on the model sheets).
2. After Microsoft Excel recalculates it (scripts/recalc_excel.sh), Excel's own
   IRR / multiple / waterfall results match Python. The committed
   output/mf_dev_model.xlsx was recalculated by Excel, so its cached values are
   Excel's answers, not openpyxl's.
"""
from pathlib import Path

import openpyxl
import pytest

from mfdev.build_excel import build
from mfdev.inputs import load_deal
from mfdev.model import run
from mfdev.waterfall import deal_waterfall

ROOT = Path(__file__).parents[1]
DEAL = load_deal(ROOT / "examples" / "sample_deal.yaml")
RECALCULATED = ROOT / "output" / "mf_dev_model.xlsx"


def test_model_sheets_are_formulas(tmp_path):
    wb = openpyxl.load_workbook(build(DEAL, tmp_path / "m.xlsx"))
    for sheet in ("Budget", "CashFlow", "Waterfall", "Returns"):
        ws = wb[sheet]
        numbers = formulas = 0
        for row in ws.iter_rows(min_row=5, min_col=2):
            for c in row:
                if isinstance(c.value, str) and c.value.startswith("="):
                    formulas += 1
                elif isinstance(c.value, (int, float)):
                    numbers += 1
        assert formulas > 0
        # the only literal numbers allowed on model sheets are month labels (row 4, not scanned)
        assert numbers == 0, f"{sheet} has {numbers} hard-coded numbers"


def _excel_values():
    if not RECALCULATED.exists():
        pytest.skip("run build + scripts/recalc_excel.sh first")
    wb = openpyxl.load_workbook(RECALCULATED, data_only=True)
    ws = wb["Returns"]
    vals = {ws.cell(r, 1).value: ws.cell(r, 2).value for r in range(4, ws.max_row + 1)}
    if vals.get("Levered IRR") is None:
        pytest.skip("workbook has no cached values; recalculate it in Excel")
    return vals


def test_excel_matches_python():
    xl = _excel_values()
    res = run(DEAL)
    wf = deal_waterfall(DEAL, res)
    expected = {
        "Forward 12-month NOI at sale": res.forward_noi,
        "Gross sale price": res.gross_sale,
        "Total development cost (before interest)": DEAL.total_dev_cost,
        "Peak construction loan": res.peak_loan,
        "Untrended yield on cost": res.untrended_yoc,
        "Unlevered IRR": res.unlevered_irr,
        "Levered IRR": res.levered_irr,
        "Equity multiple": res.equity_multiple,
        "Levered profit": res.profit,
        "LP IRR": wf.lp_irr,
        "LP equity multiple": wf.lp_multiple,
        "GP IRR (incl. promote)": wf.gp_irr,
        "GP equity multiple": wf.gp_multiple,
    }
    for label, value in expected.items():
        assert xl[label] == pytest.approx(value, rel=1e-9, abs=1e-6), label


def test_sensitivity_base_cells_tie_to_live_model():
    _excel_values()
    ws = openpyxl.load_workbook(RECALCULATED, data_only=True)["Sensitivity"]
    checks = [row[1].value for row in ws.iter_rows() if row[0].value == "Check: base case cell minus live model"]
    assert len(checks) == 3
    assert all(abs(v) < 1e-10 for v in checks)
