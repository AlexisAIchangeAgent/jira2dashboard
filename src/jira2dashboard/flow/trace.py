"""The trace of a ticket: where it sits in the figures (AL, 2026-11-18: "c'est de la comptabilite", every ticket in exactly one account).

Every figure is per PI (AL, 2026-12-06): the periods are the PIs of the sheet PIs whose dates are good (model.periods), in their order.
For each ticket of ItemFlow:
* DonePI (and its Start, End): the first PI whose window [Start, End) holds its DoneUtc, "" when none (or not done);
* Account: the ONE bucket of the population it sits in (a partition, so the buckets add up to the tickets read): done in a PI (it is in
  Velocity, Flow Time, Flow Efficiency and Flow Distribution), done outside the PIs, removed, open;
* WhyNotInFlowTime: "Reopened" and / or why it has no start, the reasons that leave a done ticket out of Flow Time and Flow Efficiency: "No start
  status in the rules" (its workflow has no IsStart status: a setting to fix, AL 2026-11-22), "Never entered the start status" (it skipped it, or
  was created after it) or "Back to the backlog after the start" (it started, went back to a Backlog status, never started again: the SAFe Program
  Backlog between Analyzing and Implementing; AL 2026-11-24);
* BoundaryHours: how many hours its DoneUtc is from the nearest PI boundary (cut-off test: a ticket done a few hours from a boundary is the
  one that could fall on the other side).
Excel: the columns of ItemFlow (formulas.ITEMFLOW_COLUMNS), the lists of the sheet MetricItems and the table Reconciliation are built on them.
"""
import datetime as dt
from dataclasses import dataclass, field

from jira2dashboard.flow.itemflow import ItemFlow
from jira2dashboard.flow.model import Iteration, work_type_bucket

ACCOUNT_COUNTED = "Done in a PI"
ACCOUNT_OUTSIDE = "Done outside the PIs"
ACCOUNT_REMOVED = "Removed"
ACCOUNT_OPEN = "Open"
ACCOUNTS = (ACCOUNT_COUNTED, ACCOUNT_OUTSIDE, ACCOUNT_REMOVED, ACCOUNT_OPEN)
REOPENED, NO_START_RULE = "Reopened", "No start status in the rules"
NEVER_STARTED, BACK_TO_BACKLOG = "Never entered the start status", "Back to the backlog after the start"


@dataclass(frozen=True)
class Trace:
    done_pi: str
    start: dt.datetime | None            # of that PI
    end: dt.datetime | None
    account: str
    why_not_in_flow_time: str
    boundary_hours: float | None         # None when the ticket is not done


def done_period(item: ItemFlow, periods: list[Iteration]) -> Iteration | None:
    """The first PI (in the order of the periods) that holds the DoneUtc: two PIs that overlap give the first."""
    return next((p for p in periods if p.contains(item.done)), None)


def account(item: ItemFlow, in_period: bool) -> str:
    if item.done is not None:
        return ACCOUNT_COUNTED if in_period else ACCOUNT_OUTSIDE
    return ACCOUNT_REMOVED if item.removed is not None else ACCOUNT_OPEN


def why_not_in_flow_time(item: ItemFlow) -> str:
    """The reasons of ItemFlow.excluded_from_flow_time, reopened first; "" for a ticket that Flow Time does not leave out."""
    no_start = NO_START_RULE if not item.start_rule else NEVER_STARTED if item.first_start is None else BACK_TO_BACKLOG
    return ", ".join(reason for reason, applies in ((REOPENED, item.reopened > 0), (no_start, item.skipped_start)) if applies)


def boundary_hours(item: ItemFlow, periods: list[Iteration]) -> float | None:
    """The distance in hours from DoneUtc to the nearest start or end of a PI."""
    if item.done is None or not periods:
        return None
    return min(abs((item.done - boundary).total_seconds()) for p in periods for boundary in (p.start, p.end)) / 3600


def trace(item: ItemFlow, periods: list[Iteration]) -> Trace:
    found = done_period(item, periods)
    return Trace(found.name if found else "", found.start if found else None, found.end if found else None,
                 account(item, found is not None), why_not_in_flow_time(item), boundary_hours(item, periods))


# --- the lists of the sheet MetricItems (the tickets behind the figures) ---------------------------------------------------------

CUTOFF_HOURS = 24                       # a ticket done this close to a PI boundary is listed for a cut-off review


@dataclass(frozen=True)
class MetricItems:
    """Three lists, as the three spilled blocks of the sheet MetricItems.
    done: PI, start, end, team, key, type, DoneUtc, FlowTimeCounted (1/0), FlowTimeDays ("" when none), WhyNotInFlowTime, ActiveDays, WaitDays,
    UnclassifiedDays ("" when none), WorkTypeBucket - the tickets behind Velocity, Flow Time, Flow Efficiency and Flow Distribution (the Velocity of a team
    and PI = its rows), by PI start, team, date, key;
    left_out: key, type, team, PI, DoneUtc, account - the done tickets that no figure counts, with the reason;
    cutoff: key, team, PI, DoneUtc, hours to the boundary (1 decimal) - done within CUTOFF_HOURS of a boundary, by distance;
    at_end: PI, start, team, key, type, WorkTypeBucket - in process at the end of each PI (metric_checks.in_process_at_end: it needs the
    rules, the mode and AsOf, so metric_items leaves it empty)."""
    done: list[tuple]
    left_out: list[tuple]
    cutoff: list[tuple]
    at_end: list[tuple] = field(default_factory=list)


def _blank(days: float | None):
    return "" if days is None else days


def metric_items(items: list[ItemFlow], periods: list[Iteration]) -> MetricItems:
    done, left_out, cutoff = [], [], []
    for item in items:
        t = trace(item, periods)
        if t.account == ACCOUNT_COUNTED:
            done.append((t.done_pi, t.start, t.end, item.team, item.key, item.type, item.done, 0 if item.excluded_from_flow_time else 1,
                         _blank(item.flow_time_days), t.why_not_in_flow_time, _blank(item.active_days), _blank(item.wait_days),
                         _blank(item.unclassified_days), work_type_bucket(item.work_type)))
        if item.done is not None and t.account != ACCOUNT_COUNTED:
            left_out.append((item.key, item.type, item.team, t.done_pi, item.done, t.account))
        if t.boundary_hours is not None and t.boundary_hours <= CUTOFF_HOURS:
            cutoff.append((item.key, item.team, t.done_pi, item.done, round(t.boundary_hours, 1)))
    done.sort(key=lambda r: (r[1], r[3], r[6], r[4]))
    left_out.sort(key=lambda r: (r[5], r[4], r[0]))
    cutoff.sort(key=lambda r: (r[4], r[0]))
    return MetricItems(done, left_out, cutoff)
