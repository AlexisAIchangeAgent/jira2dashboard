"""The Flow Time histogram (SAFe, Measure and Grow, figure 8; AL, 2026-12-08): how many Features took each range of days.

The Features of the Flow Time of the metrics, every PI together: a ticket of the team ART (its type has the Role Feature), done in a PI of good
dates (trace.ACCOUNT_COUNTED) and not left out of Flow Time (ItemFlow.excluded_from_flow_time). A bin [lower, lower + width) counts their Flow Time
days; the last bin (lower = last) counts every Flow Time of `last` days or more. A margin of half a second on each bound, as the workbook
(dashboard_spec.bin_point): Excel's days are a difference of two doubles, a Feature of exactly 5 days may read 4.99999999.
The note under the chart gives their average and median (SAFe shows the average) and how many done Features Flow Time leaves out.
"""
import statistics
from dataclasses import dataclass
from decimal import ROUND_HALF_UP, Decimal

from jira2dashboard.flow.itemflow import ItemFlow
from jira2dashboard.flow.model import ART, Period
from jira2dashboard.flow.trace import done_period

MARGIN = 0.5 / 86400                    # half a second, in days (refs.HALF)


@dataclass(frozen=True)
class Bin:
    lower: int                          # the first day of the range (the label of the bar)
    count: int


@dataclass(frozen=True)
class Summary:
    count: int                          # the Features of the histogram
    average: float | None
    median: float | None
    left_out: int                       # Features done in a PI that Flow Time leaves out (WhyNotInFlowTime)


def lowers(width: int, last: int) -> list[int]:
    """The first day of each bin: 0, width, ..., last."""
    return list(range(0, last + 1, width))


def _done_features(items: list[ItemFlow], periods: list[Period]) -> list[ItemFlow]:
    return [i for i in items if i.team == ART and done_period(i, periods) is not None]


def feature_days(items: list[ItemFlow], periods: list[Period]) -> list[float]:
    """The Flow Time days of the Features of the histogram."""
    return [i.flow_time_days for i in _done_features(items, periods) if not i.excluded_from_flow_time and i.flow_time_days is not None]


def histogram(days: list[float], width: int, last: int) -> list[Bin]:
    return [Bin(lower, sum(1 for d in days if d >= lower - MARGIN and (lower >= last or d < lower + width - MARGIN)))
            for lower in lowers(width, last)]


def summary(items: list[ItemFlow], periods: list[Period]) -> Summary:
    days = feature_days(items, periods)
    left = sum(1 for i in _done_features(items, periods) if i.excluded_from_flow_time)
    if not days:
        return Summary(0, None, None, left)
    return Summary(len(days), sum(days) / len(days), statistics.median(days), left)


def one_decimal(value: float) -> str:
    """A number of days with one decimal and a dot, rounded half away from zero, whatever the language: the workbook builds the same text from
    ROUND(ROUND(x,9),1) (dashboard_spec.histogram_note). The first rounding drops the noise of a difference of two dates (36.449999999996 is
    36.45 in Python); a day count of whole seconds never sits halfway at the 9th decimal."""
    return str(Decimal(repr(round(value, 9))).quantize(Decimal("0.1"), rounding=ROUND_HALF_UP))
