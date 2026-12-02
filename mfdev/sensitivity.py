"""Two-way sensitivity grids: rerun the full model for every cell."""
from __future__ import annotations

from typing import Sequence

import pandas as pd

from .inputs import Deal
from .model import run
from .waterfall import deal_waterfall


def grid(deal: Deal, row_field: str, row_values: Sequence[float],
         col_field: str, col_values: Sequence[float], metric: str = "levered_irr") -> pd.DataFrame:
    out = pd.DataFrame(index=list(row_values), columns=list(col_values), dtype=float)
    out.index.name, out.columns.name = row_field, col_field
    for r in row_values:
        for c in col_values:
            d = deal.with_(**{row_field: r, col_field: c})
            res = run(d)
            if metric in ("lp_irr", "gp_irr"):
                out.loc[r, c] = getattr(deal_waterfall(d, res), metric)
            else:
                out.loc[r, c] = getattr(res, metric)
    return out


RENT_GROWTH = [0.00, 0.01, 0.02, 0.03, 0.04, 0.05]
EXIT_CAP = [0.0475, 0.0500, 0.0525, 0.0550, 0.0575, 0.0600]
HARD_COST = [150000, 157500, 165000, 172500, 180000]
LEASEUP_PACE = [14, 18, 22, 26, 30]
