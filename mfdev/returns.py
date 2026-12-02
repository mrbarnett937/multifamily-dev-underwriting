"""Return metrics on monthly cash flows. IRR is monthly, annualized as (1+r)^12 - 1,
which is exactly what the Excel model does: =(1+IRR(range))^12-1."""
from __future__ import annotations

import numpy as np
import numpy_financial as npf


def annualized_irr(monthly_cf) -> float:
    r = npf.irr(np.asarray(monthly_cf, dtype=float))
    return float("nan") if r is None or np.isnan(r) else float((1 + r) ** 12 - 1)


def equity_multiple(cf) -> float:
    cf = np.asarray(cf, dtype=float)
    paid_in = -cf[cf < 0].sum()
    return float(cf[cf > 0].sum() / paid_in) if paid_in else float("nan")
