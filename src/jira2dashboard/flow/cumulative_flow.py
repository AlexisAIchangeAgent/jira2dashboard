"""The Cumulative Flow Diagram (SAFe, Measure and Grow, figure 9; AL, 2026-12-08): the items of a team in each state at the end of each day.

One stacked area per state, from the bottom: Done (an interval of category Done), then the statuses in process from the LAST of the flow to the
first, then Backlog on top. Removed is out of the system: no band. A status in process is one of a category that Flow Load counts (load.COUNTED:
Active, Wait, Unclassified); an item counts in its band only from its first start (ItemFlow.first_start, the rule of Flow Load mode A), so the
bands between Done and Backlog add up to the Flow Load of mode A of that day; before its first start an item in such a status is in Backlog.
The team is the one of the selector (ART = the Features; ALL_TEAMS: every item).

The statuses of a team: those its items visited in a category in process, in the order of the flow: by the earliest position (Seq) at which an
item visited it, then by name (binary). Excel compares status names without case (COUNTIFS): two spellings that differ only by case are one
status, written as the first in that order. VBA twin: modFlowBuild.CfdStatuses; the workbook: dashboard_spec.cfd_point.
"""
import datetime as dt
from dataclasses import dataclass

from jira2dashboard.flow.itemflow import ItemFlow
from jira2dashboard.flow.load import COUNTED, ONE_DAY
from jira2dashboard.flow.model import BACKLOG, DONE

ALL_TEAMS = "All teams"                  # dashboard_spec.ALL_TEAMS (that module reads this one)


@dataclass(frozen=True)
class Day:
    day: dt.datetime
    done: int
    statuses: tuple[int, ...]            # one count per status of band_statuses, in the order of the flow (the first of the flow first)
    backlog: int

    @property
    def in_process(self) -> int:
        return sum(self.statuses)


def _mine(items: list[ItemFlow], team: str) -> list[ItemFlow]:
    return [i for i in items if team == ALL_TEAMS or i.team == team]


def band_statuses(items: list[ItemFlow], team: str) -> list[str]:
    """The statuses in process of the team, in the order of the flow (see the module)."""
    first: dict[str, tuple[int, str]] = {}                      # lower-case name -> (earliest Seq, its name)
    for item in _mine(items, team):
        for interval in item.intervals:
            if interval.category in COUNTED:
                key, seen = interval.status.lower(), (interval.seq, interval.status)
                if key not in first or seen < first[key]:
                    first[key] = seen
    return [name for _seq, name in sorted(first.values())]


def _live(interval, moment: dt.datetime) -> bool:
    return interval.entered <= moment and (interval.left is None or moment < interval.left)


def cumulative_flow(items: list[ItemFlow], team: str, days: list[dt.datetime]) -> tuple[list[str], list[Day]]:
    """The statuses of the team and, for each day, its items in each band at the end of the day (midnight UTC of the next day)."""
    statuses = band_statuses(items, team)
    index = {s.lower(): n for n, s in enumerate(statuses)}
    mine, rows = _mine(items, team), []
    for day in days:
        moment = day + ONE_DAY
        done = backlog = 0
        counts = [0] * len(statuses)
        for item in mine:
            for interval in item.intervals:
                if not _live(interval, moment):
                    continue
                if interval.category == DONE:
                    done += 1
                elif interval.category == BACKLOG:
                    backlog += 1
                elif interval.category in COUNTED:
                    if item.first_start is not None and item.first_start <= moment:
                        counts[index[interval.status.lower()]] += 1
                    else:
                        backlog += 1                            # not started yet: still in the backlog of the flow
        rows.append(Day(day, done, tuple(counts), backlog))
    return statuses, rows
