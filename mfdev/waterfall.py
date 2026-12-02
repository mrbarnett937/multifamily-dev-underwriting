"""JV waterfall with IRR hurdles.

Each hurdle k keeps an LP "hurdle account": it compounds monthly at the hurdle
rate ((1+h)^(1/12)), grows with LP contributions and shrinks with every dollar
the LP receives. Cash in tier k is split lp_split / (1 - lp_split) until the LP
account for that hurdle is cleared; the last tier (hurdle None) takes the rest.
When an account is exactly cleared, the LP's IRR equals that hurdle, and a test
checks that.

The GP's promote is the extra share it takes in each tier above its pro rata
equity share (for example 20% in a 80/20 tier vs. a 10% co-invest).
"""
from __future__ import annotations

from dataclasses import dataclass
from typing import List

import numpy as np
import pandas as pd

from .inputs import Tier
from .returns import annualized_irr, equity_multiple


@dataclass
class WaterfallResult:
    table: pd.DataFrame
    lp_irr: float
    gp_irr: float
    lp_multiple: float
    gp_multiple: float
    lp_profit: float
    gp_profit: float


def run_waterfall(contributions, distributions, lp_share: float, tiers: List[Tier]) -> WaterfallResult:
    contributions = np.asarray(contributions, dtype=float)
    distributions = np.asarray(distributions, dtype=float)
    n = len(contributions)
    lp_c = lp_share * contributions
    gp_c = contributions - lp_c

    hurdles = [tr for tr in tiers if tr.hurdle_irr is not None]
    bal = np.zeros(len(hurdles))
    tier_cash = np.zeros((n, len(tiers)))
    lp_d = np.zeros(n)

    for i in range(n):
        pre = bal * (1 + np.array([h.hurdle_irr for h in hurdles])) ** (1 / 12) + lp_c[i]
        remaining = distributions[i]
        lp_so_far = 0.0
        for k, tr in enumerate(tiers):
            if tr.hurdle_irr is None:
                amt = remaining
            else:
                need = max(0.0, pre[k] - lp_so_far) / tr.lp_split
                amt = min(remaining, need)
            tier_cash[i, k] = amt
            lp_so_far += tr.lp_split * amt
            remaining -= amt
        lp_d[i] = lp_so_far
        bal = np.maximum(0.0, pre - lp_so_far)

    gp_d = distributions - lp_d
    lp_cf = lp_d - lp_c
    gp_cf = gp_d - gp_c
    table = pd.DataFrame(
        {"lp_contribution": lp_c, "gp_contribution": gp_c,
         **{f"tier{k + 1}_cash": tier_cash[:, k] for k in range(len(tiers))},
         "lp_distribution": lp_d, "gp_distribution": gp_d, "lp_cf": lp_cf, "gp_cf": gp_cf}
    )
    return WaterfallResult(
        table=table,
        lp_irr=annualized_irr(lp_cf),
        gp_irr=annualized_irr(gp_cf),
        lp_multiple=equity_multiple(lp_cf),
        gp_multiple=equity_multiple(gp_cf),
        lp_profit=float(lp_cf.sum()),
        gp_profit=float(gp_cf.sum()),
    )


def deal_waterfall(deal, result) -> WaterfallResult:
    """Waterfall on the deal's levered equity flows (through the sale month)."""
    cf = result.cf.loc[: deal.hold_months]
    distributions = (cf["operating_cash"] + cf["net_sale"] - cf["loan_payoff"]).clip(lower=0)
    return run_waterfall(cf["equity_draw"], distributions, deal.lp_share, deal.tiers)
