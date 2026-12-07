"""The six flow metrics per PI and team (docs/safe-flow-metrics-and-data-checks.md section 2.2; AL, 2026-12-06: the period of every metric
is the PI, model.periods), and Feature Predictability per PI (the variant of Flow Predictability that AL chose). The class Iteration is the
period: a PI of the sheet PIs with good dates."""
import datetime as dt
from dataclasses import dataclass

from jira2dashboard.flow.checks import CheckSettings
from jira2dashboard.flow.itemflow import ItemFlow
from jira2dashboard.flow.load import ONE_DAY, in_process_at, snapshot_days
from jira2dashboard.flow.pi_history import PIInterval, interval_at, pi_intervals
from jira2dashboard.flow.model import (ART, NOT_COMPUTABLE, UNMAPPED, WORK_TYPES, FlowIssue, Iteration, ordered_pis, pi_sort_key,
                                       work_type_bucket)

BUCKETS = WORK_TYPES + (UNMAPPED,)


@dataclass(frozen=True)
class TeamIterationMetrics:
    """The metrics of one team over one iteration. A figure that cannot be computed is NOT_COMPUTABLE."""
    iteration: str
    team: str
    velocity: int                          # issues done in the iteration
    flow_time_count: int                   # issues behind the Flow Time and Flow Efficiency figures
    flow_time_excluded: int                # done in the iteration but left out: no valid start, or reopened
    flow_time_median: float | str
    flow_time_p85: float | str
    flow_load_average: float | str
    flow_load_end: int | str
    flow_efficiency: float | str
    distribution_done: dict[str, float] | str      # work type -> share of the issues done in the iteration
    distribution_wip: dict[str, float] | str       # work type -> share of the work in process at the iteration end
    flow_predictability: str                       # always NOT_COMPUTABLE: there are no PI objectives in Jira


def percentile_inc(values: list[float], p: float) -> float:
    """Same as Excel PERCENTILE.INC: linear interpolation at position (n - 1) * p of the sorted values."""
    ordered = sorted(values)
    position = (len(ordered) - 1) * p
    low = int(position)
    high = min(low + 1, len(ordered) - 1)
    return ordered[low] + (ordered[high] - ordered[low]) * (position - low)


def _bucket(work_type: str | None) -> str:
    return work_type_bucket(work_type)


def _shares(items: list[ItemFlow]):
    if not items:
        return NOT_COMPUTABLE
    counts = {bucket: 0 for bucket in BUCKETS}
    for item in items:
        counts[_bucket(item.work_type)] += 1
    return {bucket: counts[bucket] / len(items) for bucket in BUCKETS}


def team_iteration_metrics(items: list[ItemFlow], team: str, iteration: Iteration, mode: str,
                        as_of: dt.datetime, waits: bool = True, starts: bool = True) -> TeamIterationMetrics:
    """`waits`: a status is declared Wait (Rules.waits). Without one Flow Efficiency would be 100 % by construction: it is not computable.
    `starts`: the workflow of the team has a start status (Rules.has_start). Without one Flow Load would read 0: it is not computable."""
    mine = [i for i in items if i.team == team]
    done = [i for i in mine if iteration.contains(i.done)]
    counted = [i for i in done if not i.excluded_from_flow_time]

    times = [i.flow_time_days for i in counted]
    median = percentile_inc(times, 0.5) if times else NOT_COMPUTABLE
    p85 = percentile_inc(times, 0.85) if times else NOT_COMPUTABLE

    active = sum(i.active_days for i in counted)
    wait = sum(i.wait_days for i in counted)
    unclassified = sum(i.unclassified_days for i in counted)
    efficiency = active / (active + wait) if waits and counted and unclassified == 0 and active + wait > 0 else NOT_COMPUTABLE

    days = snapshot_days(iteration.start, iteration.end, as_of) if starts else []
    loads = [sum(1 for i in mine if in_process_at(i, day + ONE_DAY, mode)) for day in days]
    wip_at_end = [i for i in mine if days and in_process_at(i, days[-1] + ONE_DAY, mode)]
    return TeamIterationMetrics(
        iteration=iteration.name, team=team, velocity=len(done), flow_time_count=len(counted),
        flow_time_excluded=len(done) - len(counted), flow_time_median=median, flow_time_p85=p85,
        flow_load_average=sum(loads) / len(loads) if loads else NOT_COMPUTABLE,
        flow_load_end=loads[-1] if loads else NOT_COMPUTABLE,
        flow_efficiency=efficiency, distribution_done=_shares(done), distribution_wip=_shares(wip_at_end),
        flow_predictability=NOT_COMPUTABLE)


def flow_metrics(items: list[ItemFlow], iterations: list[Iteration], mode: str,
                 as_of: dt.datetime) -> list[TeamIterationMetrics]:
    """Every (iteration, team) of the issues, iterations in the given order, teams alphabetical."""
    teams = sorted({i.team for i in items})
    return [team_iteration_metrics(items, team, iteration, mode, as_of) for iteration in iterations for team in teams]


@dataclass(frozen=True)
class PIPredictability:
    """Feature Predictability of one PI, for the ART: the Features released in the PI over those engaged at its start."""
    pi: str
    planned: int                           # Features that carried the PI at its Start and were not done yet, whatever their status since
    done: int | None                       # released in [Start, End) (mode A: among the planned); None: the PI has no dates
    ratio: float | str                     # done / planned; NOT_COMPUTABLE when nothing is planned or the PI has no dates


def _holds(stretches: list[PIInterval], moment: dt.datetime) -> bool:
    return interval_at(stretches, moment) is not None


def feature_predictability(issues: list[FlowIssue], items: list[ItemFlow], settings: CheckSettings, mode: str = "A") -> list[PIPredictability]:
    """The variant of Flow Predictability chosen by AL (2026-11-12): Flow Predictability itself needs the business value of the PI objectives,
    which Jira does not hold (docs section 2.2). `items[n]` is the ItemFlow of `issues[n]`. One row per PI whose dates are good (settings.pis,
    ordered_pis), read in the history of the PI field (pi_history: a deferred Feature lost the PI, an added one got it late), whatever it says today
    (AL, 2026-12-06):
      planned  the Features that carried the PI at its Start and were not done before it: engaged at the start, so a Feature deferred later is
               still planned and a cancelled one stays planned, not done;
      done     mode A: among the planned, those released (DoneUtc) in [Start, End); mode B: the Features released in [Start, End) that carried
               the PI at its Start or at its End, so also those added after the start (the ratio can pass 100 %).
    The PI field is compared without case, as COUNTIFS. Then one row per PI that Features carry but the sheet lacks or leaves out (no good dates:
    AL, 2026-11-12), in the natural order of the names (pi_sort_key): planned = the Features that carry it now, not computable. Any name is a PI
    (AL, 2026-11-25)."""
    features = [(issue, item) for issue, item in zip(issues, items) if issue.type in settings.feature_types]
    histories = [(item, pi_intervals(issue)) for issue, item in features]
    out = []
    for pi, (start, end) in ordered_pis(settings.pis):
        planned = released_planned = released = 0
        for item, history in histories:
            mine = [s for s in history if s.pi.upper() == pi.upper()]
            at_start, at_end = _holds(mine, start), _holds(mine, end)
            not_done_before = item.done is None or item.done >= start
            done_in = item.done is not None and start <= item.done < end
            planned += at_start and not_done_before
            released_planned += at_start and done_in
            released += done_in and (at_start or at_end)
        done = released if mode == "B" else released_planned
        out.append(PIPredictability(pi, planned, done, done / planned if planned else NOT_COMPUTABLE))
    seen = {pi.upper() for pi in settings.pis}               # MATCH and COUNTIFS of the workbook ignore the case
    missing = []
    for issue, _item in features:                            # the first spelling of a name, in the order of the issues (modFlowBuild.FeaturePis)
        if issue.pi and issue.pi.upper() not in seen:
            seen.add(issue.pi.upper())
            missing.append(issue.pi)
    out += [PIPredictability(pi, sum(1 for i, _ in features if (i.pi or "").strip().upper() == pi.upper()), None, NOT_COMPUTABLE)
            for pi in sorted(missing, key=lambda name: (pi_sort_key(name), name))]
    return out
