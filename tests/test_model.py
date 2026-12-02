"""Structural checks on the development cash flow."""
from pathlib import Path

import numpy as np
import pytest

from mfdev.inputs import load_deal
from mfdev.model import run
from mfdev.waterfall import deal_waterfall

DEAL = load_deal(Path(__file__).parents[1] / "examples" / "sample_deal.yaml")
RES = run(DEAL)
CF = RES.cf


def test_budget_is_fully_spent_by_the_end_of_construction():
    assert CF.total_cost.sum() == pytest.approx(DEAL.total_dev_cost)
    last = DEAL.construction_start_month + DEAL.construction_months - 1
    assert CF.total_cost.loc[last + 1:].sum() == 0


def test_equity_goes_in_first_then_the_loan():
    assert CF.equity_draw.sum() == pytest.approx(DEAL.equity_commitment)
    first_loan = CF.index[CF.loan_draw > 0][0]
    assert CF.equity_draw.loc[first_loan + 1:].sum() == pytest.approx(0)


def test_sources_equal_uses():
    funded = CF.equity_draw.sum() + CF.loan_draw.sum()
    shortfalls = (CF.interest - CF.noi).clip(lower=0).loc[: DEAL.hold_months].sum()
    assert funded == pytest.approx(DEAL.total_dev_cost + shortfalls)


def test_leaseup_never_exceeds_delivered_units_or_stabilized_occupancy():
    assert (CF.occupied <= CF.delivered * DEAL.stabilized_occupancy + 1e-9).all()
    assert CF.occupied.max() == pytest.approx(DEAL.units * DEAL.stabilized_occupancy)


def test_loan_is_repaid_at_sale():
    H = DEAL.hold_months
    assert CF.loan_payoff.loc[H] == pytest.approx(CF.loan_balance.loc[H])
    assert CF.levered_cf.loc[H + 1:].abs().sum() == 0


def test_exit_value_uses_forward_noi():
    H = DEAL.hold_months
    fwd = CF.noi.loc[H + 1: H + 12].sum()
    assert RES.gross_sale == pytest.approx(fwd / DEAL.exit_cap_rate)


def test_levered_profit_equals_partner_profits():
    w = deal_waterfall(DEAL, RES)
    assert w.lp_profit + w.gp_profit == pytest.approx(RES.profit)


def test_irr_moves_the_right_way():
    lower_cap = run(DEAL.with_(exit_cap_rate=DEAL.exit_cap_rate - 0.0025)).levered_irr
    more_growth = run(DEAL.with_(rent_growth=DEAL.rent_growth + 0.01)).levered_irr
    pricier = run(DEAL.with_(hard_cost_per_unit=DEAL.hard_cost_per_unit * 1.05)).levered_irr
    assert lower_cap > RES.levered_irr
    assert more_growth > RES.levered_irr
    assert pricier < RES.levered_irr


def test_leverage_amplifies_returns_on_a_positive_spread_deal():
    assert RES.levered_irr > RES.unlevered_irr > DEAL.interest_rate
