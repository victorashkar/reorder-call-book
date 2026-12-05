"""What the workbook writer is given: the Data rows, the scored accounts and the totals to check.

The pipeline fills a BookInputs; every sheet module reads from it and none
of them computes a number Python already knows except to write it as an input.
"""

from __future__ import annotations

import datetime as dt
from dataclasses import dataclass, field

from .backtest_sheet import BacktestRow, BacktestSettings
from .cadence import DEFAULT_THRESHOLD
from .sensitivity import SensitivityResult

# The Data sheet's columns: one AccountMonth per row, in this order.
DATA_HEADERS = ["Customer ID", "Month", "Order days", "Revenue (GBP)", "Country"]


@dataclass(frozen=True)
class AccountMonth:
    customer_id: int
    month_start: dt.date
    order_days: int
    revenue: float
    country: str  # as on the invoice lines


@dataclass(frozen=True)
class Account:
    customer_id: int
    country: str
    orders: int
    last_order: dt.date
    median_gap_days: float


@dataclass
class BookInputs:
    as_of: dt.date
    months: list[AccountMonth]
    accounts: list[Account]  # scorable accounts, already in call order
    expected: dict[str, float]  # totals computed in SQL, for the Checks sheet
    notes: list[tuple[str, str]] = field(default_factory=list)
    threshold: float = DEFAULT_THRESHOLD
    min_orders: int = 3
    min_gap: float = 0.0  # floor on the usual gap; the pipeline passes cadence.DEFAULT_MIN_GAP
    # One row per backtest cutoff; no Backtest sheet when None.
    backtest: list[BacktestRow] | None = None
    backtest_settings: BacktestSettings | None = None
    # The threshold x window grid; no Sensitivity sheet when None.
    sensitivity: SensitivityResult | None = None
