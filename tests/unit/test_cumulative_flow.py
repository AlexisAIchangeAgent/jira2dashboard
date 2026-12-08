"""The Cumulative Flow Diagram (SAFe figure 9, AL 2026-12-08): hand-counted cases of flow/cumulative_flow.py."""
import datetime as dt

from jira2dashboard.flow import cumulative_flow as C
from jira2dashboard.flow.itemflow import ItemFlow
from jira2dashboard.flow.load import daily_load
from jira2dashboard.flow.model import Interval

D0 = dt.datetime(2026, 3, 2)


def at(day, hours=0):
    return D0 + dt.timedelta(days=day, hours=hours)


def item(key, team, visits, first_start=None):
    """visits: (status, category, entered day, left day or None) in their order."""
    intervals = tuple(Interval(key, seq, status, category, at(a), None if b is None else at(b), 0.0, b is None, None)
                      for seq, (status, category, a, b) in enumerate(visits, start=1))
    return ItemFlow(key=key, team=team, type="Story", work_type=None, created=at(0), start=first_start, first_start=first_start,
                    backlog_returns=0, done=None, removed=None, flow_time_days=None, lead_time_days=None, active_days=None, wait_days=None,
                    unclassified_days=None, reopened=0, skipped_start=False, intervals=intervals)


A = item("T-1", "TTT", [("To do", "Backlog", 0, 2), ("Dev", "Active", 2, 5), ("Review", "Wait", 5, 7), ("Closed", "Done", 7, None)], at(2))
B = item("T-2", "TTT", [("Analysis", "Active", 1, None)])                                        # never started: in the backlog of the flow
R = item("T-3", "TTT", [("To do", "Backlog", 0, 3), ("Gone", "Removed", 3, None)])                # removed: out of the system
F = item("F-1", "ART", [("Funnel", "Backlog", 0, 1), ("Implementing", "Active", 1, None)], at(1))
ITEMS = [A, B, R, F]
DAYS = [at(d) for d in range(9)]


def test_the_bands_of_a_team_are_its_statuses_in_process_in_the_order_of_the_flow():
    assert C.band_statuses(ITEMS, "TTT") == ["Analysis", "Dev", "Review"]           # Seq 1, 2, 3: Backlog, Done and Removed are not bands
    assert C.band_statuses(ITEMS, "ART") == ["Implementing"]
    assert C.band_statuses(ITEMS, C.ALL_TEAMS) == ["Analysis", "Dev", "Implementing", "Review"]   # same Seq 2: by name
    assert C.band_statuses(ITEMS, "Nobody") == []


def test_two_spellings_of_a_status_that_differ_by_case_are_one_band_as_excel_compares_them():
    other = item("T-4", "TTT", [("dev", "Active", 0, None)], at(0))                      # Seq 1: earlier than "Dev" (Seq 2)
    assert C.band_statuses([A, other], "TTT") == ["dev", "Review"]
    statuses, rows = C.cumulative_flow([A, other], "TTT", [at(3)])
    assert rows[0].statuses == (2, 0)                                                  # both items in the one band "dev"


def test_each_day_counts_the_items_of_the_team_in_each_band_at_its_end():
    statuses, rows = C.cumulative_flow(ITEMS, "TTT", DAYS)
    assert statuses == ["Analysis", "Dev", "Review"]
    got = [(r.done, r.statuses, r.backlog) for r in rows]
    assert got == [            # the end of day d is the midnight that starts day d + 1
        (0, (0, 0, 0), 3),     # day 0: A and R in To do, B entered Analysis at its end but never started: backlog
        (0, (0, 1, 0), 2),     # day 1: A in Dev from its end (started then)
        (0, (0, 1, 0), 1),     # day 2: R removed at its end: out of every band
        (0, (0, 1, 0), 1),
        (0, (0, 0, 1), 1),     # day 4: A in Review
        (0, (0, 0, 1), 1),
        (1, (0, 0, 0), 1),     # day 6: A closed
        (1, (0, 0, 0), 1),
        (1, (0, 0, 0), 1),
    ]


def test_a_move_at_midnight_counts_in_the_day_that_ends_then():
    _s, rows = C.cumulative_flow([A], "TTT", [at(1), at(4)])
    assert (rows[0].statuses, rows[0].backlog) == ((1, 0), 0)                          # entered Dev at at(2) = the end of day 1, left To do then
    assert [r.in_process for r in rows] == [1, 1]


def test_the_bands_in_process_add_up_to_the_flow_load_of_mode_a():
    for team in ("TTT", "ART"):
        load = daily_load(ITEMS, "A", team, DAYS[0], DAYS[-1] + dt.timedelta(days=1), at(30))
        _s, rows = C.cumulative_flow(ITEMS, team, DAYS)
        assert [r.in_process for r in rows] == [load[d] for d in DAYS], team


def test_all_teams_counts_every_item():
    _s, rows = C.cumulative_flow(ITEMS, C.ALL_TEAMS, [at(2)])
    assert (rows[0].done, rows[0].statuses, rows[0].backlog) == (0, (0, 1, 1, 0), 1)  # Dev: A, Implementing: F; backlog: B (R removed)


def test_the_last_day_of_the_scenario_art_metrics_is_the_hand_typed_one():
    """The hand-typed oracle (tests/art_oracle.py) judges the reference: at the end of PI-4 nothing is in process, 22 tickets are done, the 6
    deferred Features are back in their backlog."""
    from art_oracle import CFD_LAST_DAY
    from jira2dashboard.flow.itemflow import item_flow
    from jira2dashboard.flow.load import snapshot_days
    from jira2dashboard.mockjira.flow_adapter import jira_rules, to_flow_issues
    from jira2dashboard.mockjira.scenarios import get
    scenario = get("art-metrics")
    ds = scenario.dataset
    items = [item_flow(i, ds.as_of, jira_rules(ds)) for i in to_flow_issues(ds)]
    days = snapshot_days(min(p.start for p in scenario.pis), max(p.end for p in scenario.pis), ds.as_of)
    _statuses, rows = C.cumulative_flow(items, C.ALL_TEAMS, days)
    assert (rows[-1].in_process, rows[-1].done, rows[-1].backlog) == CFD_LAST_DAY
    assert max(r.in_process for r in rows) > 0                                       # Features went through the statuses in process
