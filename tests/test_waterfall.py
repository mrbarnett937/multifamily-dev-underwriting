"""Waterfall math checks that don't depend on the sample deal."""
import numpy as np
import pytest

from mfdev.inputs import Tier
from mfdev.returns import annualized_irr
from mfdev.waterfall import run_waterfall

TIERS = [Tier(0.08, 0.90), Tier(0.12, 0.80), Tier(None, 0.70)]


def _two_flows(amount_back, months=24, equity=1_000_000):
    c = np.zeros(months + 1); c[0] = equity
    d = np.zeros(months + 1); d[-1] = amount_back
    return c, d


def test_cash_is_conserved():
    c, d = _two_flows(1_600_000)
    w = run_waterfall(c, d, 0.90, TIERS)
    t = w.table
    assert np.allclose(t.lp_distribution + t.gp_distribution, d)
    assert np.allclose(t[[f"tier{k}_cash" for k in (1, 2, 3)]].sum(axis=1), d)
    assert np.allclose(t.lp_contribution + t.gp_contribution, c)


def test_exactly_meeting_the_pref_gives_lp_an_8pct_irr():
    equity, months = 1_000_000, 24
    lp_needed = 0.9 * equity * 1.08 ** (months / 12)   # LP hurdle account at month 24
    c, d = _two_flows(lp_needed / 0.90, months, equity)  # all of it lands in tier 1
    w = run_waterfall(c, d, 0.90, TIERS)
    assert w.lp_irr == pytest.approx(0.08, abs=1e-9)
    assert w.gp_irr == pytest.approx(0.08, abs=1e-9)          # pro rata, no promote yet
    assert w.table.tier2_cash.sum() == pytest.approx(0, abs=1e-6)


def test_lp_hits_12pct_when_tier2_is_cleared():
    equity, months = 1_000_000, 24
    t1 = 0.9 * equity * 1.08 ** 2 / 0.90
    lp_at_12 = 0.9 * equity * 1.12 ** 2
    t2 = (lp_at_12 - 0.90 * t1) / 0.80
    c, d = _two_flows(t1 + t2, months, equity)
    w = run_waterfall(c, d, 0.90, TIERS)
    assert w.lp_irr == pytest.approx(0.12, abs=1e-9)
    assert w.table.tier3_cash.sum() == pytest.approx(0, abs=1e-6)
    assert w.gp_irr > 0.12                                     # promote kicked in


def test_residual_tier_splits_70_30():
    c, d = _two_flows(3_000_000)
    w = run_waterfall(c, d, 0.90, TIERS)
    base = run_waterfall(*_two_flows(2_900_000), 0.90, TIERS)
    extra_lp = w.table.lp_distribution.sum() - base.table.lp_distribution.sum()
    assert extra_lp == pytest.approx(0.70 * 100_000)


def test_losses_are_shared_pro_rata():
    c, d = _two_flows(800_000)
    w = run_waterfall(c, d, 0.90, TIERS)
    assert w.table.lp_distribution.sum() == pytest.approx(720_000)
    assert w.lp_irr == pytest.approx(w.gp_irr)


def test_annualized_irr_hand_check():
    # 100 in, 121 back after 24 months -> exactly 10% a year
    cf = np.zeros(25); cf[0] = -100; cf[-1] = 121
    assert annualized_irr(cf) == pytest.approx(0.10, abs=1e-10)
