"""Deal inputs: one dataclass, loaded from YAML. Every assumption lives here."""
from __future__ import annotations

from dataclasses import dataclass, field, replace
from pathlib import Path
from typing import List, Optional

import yaml


@dataclass(frozen=True)
class Tier:
    hurdle_irr: Optional[float]  # None = residual tier
    lp_split: float


@dataclass(frozen=True)
class Deal:
    deal_name: str
    units: int
    land_cost: float
    hard_cost_per_unit: float
    soft_cost_pct_of_hard: float
    contingency_pct_of_hard: float
    upfront_soft_cost_share: float
    construction_start_month: int
    construction_months: int
    first_delivery_month: int
    units_delivered_per_month: int
    market_rent: float
    other_income_per_unit: float
    rent_growth: float
    leaseup_units_per_month: float
    stabilized_occupancy: float
    leaseup_concession_pct: float
    opex_per_unit_year: float
    expense_growth: float
    loan_to_cost: float
    interest_rate: float
    loan_fee_pct: float
    hold_months: int
    exit_cap_rate: float
    selling_cost_pct: float
    lp_share: float
    tiers: List[Tier] = field(default_factory=list)

    # ---- derived budget lines -------------------------------------------
    @property
    def hard_cost(self) -> float:
        return self.units * self.hard_cost_per_unit

    @property
    def contingency(self) -> float:
        return self.hard_cost * self.contingency_pct_of_hard

    @property
    def soft_cost(self) -> float:
        return self.hard_cost * self.soft_cost_pct_of_hard

    @property
    def loan_fee(self) -> float:
        base = self.land_cost + self.hard_cost + self.contingency + self.soft_cost
        return self.loan_fee_pct * self.loan_to_cost * base

    @property
    def total_dev_cost(self) -> float:
        """Total development cost before interest carry."""
        return self.land_cost + self.hard_cost + self.contingency + self.soft_cost + self.loan_fee

    @property
    def equity_commitment(self) -> float:
        return (1 - self.loan_to_cost) * self.total_dev_cost

    def with_(self, **changes) -> "Deal":
        return replace(self, **changes)


def load_deal(path: str | Path) -> Deal:
    raw = yaml.safe_load(Path(path).read_text())
    wf = raw.pop("waterfall")
    tiers = [Tier(t["hurdle_irr"], t["lp_split"]) for t in wf["tiers"]]
    return Deal(**raw, lp_share=wf["lp_share"], tiers=tiers)
