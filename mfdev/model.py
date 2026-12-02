"""Monthly development cash flow: budget draws -> lease-up -> NOI -> debt -> exit.

Month 0 is land closing. The model runs 12 months past the sale so the buyer's
forward NOI can be capitalized. Each line mirrors one row of the Excel CashFlow
sheet, and the tests hold the two to the same answer.
"""
from __future__ import annotations

from dataclasses import dataclass

import numpy as np
import pandas as pd

from .inputs import Deal
from .returns import annualized_irr, equity_multiple


@dataclass
class Result:
    cf: pd.DataFrame
    forward_noi: float
    gross_sale: float
    net_sale: float
    levered_irr: float
    unlevered_irr: float
    equity_multiple: float
    profit: float
    peak_loan: float
    untrended_yoc: float


def run(deal: Deal) -> Result:
    H = deal.hold_months
    T = H + 12
    t = np.arange(T + 1)
    rent_idx = (1 + deal.rent_growth) ** (t / 12)
    exp_idx = (1 + deal.expense_growth) ** (t / 12)

    # ---- development budget draws ---------------------------------------
    cs, cm = deal.construction_start_month, deal.construction_months
    in_con = (t >= cs) & (t < cs + cm)
    land = np.where(t == 0, deal.land_cost, 0.0)
    fee = np.where(t == 0, deal.loan_fee, 0.0)
    soft = np.where(t == 0, deal.soft_cost * deal.upfront_soft_cost_share, 0.0) + np.where(
        in_con, deal.soft_cost * (1 - deal.upfront_soft_cost_share) / cm, 0.0
    )
    hard = np.where(in_con, (deal.hard_cost + deal.contingency) / cm, 0.0)
    cost = np.where(t <= H, land + fee + soft + hard, 0.0)

    # ---- deliveries and lease-up ----------------------------------------
    fd = deal.first_delivery_month
    delivered = np.where(
        t >= fd, np.minimum(deal.units, (t - fd + 1) * deal.units_delivered_per_month), 0
    ).astype(float)
    occupied = np.zeros(T + 1)
    prev = 0.0
    for i in range(T + 1):
        prev = min(prev + deal.leaseup_units_per_month, deal.stabilized_occupancy * delivered[i])
        occupied[i] = prev
    stab_units = deal.stabilized_occupancy * deal.units
    concession = np.where(occupied < stab_units - 1e-4, deal.leaseup_concession_pct, 0.0)

    # ---- operations ------------------------------------------------------
    rent_rev = occupied * deal.market_rent * rent_idx * (1 - concession)
    other_rev = occupied * deal.other_income_per_unit * rent_idx
    opex = delivered * deal.opex_per_unit_year / 12 * exp_idx
    noi = rent_rev + other_rev - opex

    # ---- construction loan: equity first, then loan; shortfalls capitalized
    interest = np.zeros(T + 1)
    eq_draw = np.zeros(T + 1)
    loan_draw = np.zeros(T + 1)
    balance = np.zeros(T + 1)
    op_cash = np.zeros(T + 1)
    bal_prev, eq_cum = 0.0, 0.0
    for i in range(T + 1):
        interest[i] = deal.interest_rate / 12 * bal_prev
        need = cost[i] + max(0.0, interest[i] - noi[i]) if i <= H else 0.0
        eq_draw[i] = min(need, deal.equity_commitment - eq_cum)
        loan_draw[i] = need - eq_draw[i]
        eq_cum += eq_draw[i]
        bal_prev = bal_prev + loan_draw[i]
        balance[i] = bal_prev
        op_cash[i] = max(0.0, noi[i] - interest[i]) if i <= H else 0.0

    # ---- exit: capitalize the buyer's forward 12-month NOI ---------------
    forward_noi = float(noi[(t > H) & (t <= H + 12)].sum())
    gross_sale = forward_noi / deal.exit_cap_rate
    net_sale = gross_sale * (1 - deal.selling_cost_pct)
    sale = np.where(t == H, net_sale, 0.0)
    payoff = np.where(t == H, balance, 0.0)

    lev_cf = np.where(t <= H, -eq_draw + op_cash + sale - payoff, 0.0)
    unlev_cf = np.where(t <= H, -cost + noi + sale, 0.0)

    cf = pd.DataFrame(
        {
            "month": t,
            "land": land, "loan_fee": fee, "soft": soft, "hard": hard, "total_cost": cost,
            "delivered": delivered, "occupied": occupied, "concession": concession,
            "rent_revenue": rent_rev, "other_revenue": other_rev, "opex": opex, "noi": noi,
            "interest": interest, "equity_draw": eq_draw, "loan_draw": loan_draw,
            "loan_balance": balance, "operating_cash": op_cash, "net_sale": sale,
            "loan_payoff": payoff, "levered_cf": lev_cf, "unlevered_cf": unlev_cf,
        }
    ).set_index("month")

    stab_noi_today = (
        stab_units * (deal.market_rent + deal.other_income_per_unit) * 12
        - deal.units * deal.opex_per_unit_year
    )
    lev = lev_cf[: H + 1]
    return Result(
        cf=cf,
        forward_noi=forward_noi,
        gross_sale=gross_sale,
        net_sale=net_sale,
        levered_irr=annualized_irr(lev),
        unlevered_irr=annualized_irr(unlev_cf[: H + 1]),
        equity_multiple=equity_multiple(lev),
        profit=float(lev.sum()),
        peak_loan=float(balance.max()),
        untrended_yoc=stab_noi_today / deal.total_dev_cost,
    )
