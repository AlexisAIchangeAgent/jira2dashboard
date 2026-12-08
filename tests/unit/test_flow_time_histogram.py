"""The Flow Time histogram (SAFe figure 8, AL 2026-12-08): hand-counted cases of flow/flow_time_histogram.py."""
import datetime as dt

from jira2dashboard.flow import dashboard_spec as D
from jira2dashboard.flow import flow_time_histogram as H
from jira2dashboard.flow.itemflow import ItemFlow
from jira2dashboard.flow.model import ART, Period

PI1 = Period("PI#1", dt.datetime(2026, 1, 1), dt.datetime(2026, 4, 1))
PI2 = Period("PI#2", dt.datetime(2026, 4, 1), dt.datetime(2026, 7, 1))
START = dt.datetime(2026, 1, 5, 9, 30, 15)


def item(key, days, team=ART, done=None, reopened=0, skipped=False):
    """A done ticket whose Flow Time is `days` (from START, seconds included), done at `done` (default: START + days)."""
    finish = done or START + dt.timedelta(days=days)
    return ItemFlow(key=key, team=team, type="Feature", work_type=None, created=START, start=None if skipped else START,
                    first_start=START, backlog_returns=0, done=finish, removed=None, flow_time_days=None if skipped else days,
                    lead_time_days=days, active_days=None, wait_days=None, unclassified_days=None, reopened=reopened,
                    skipped_start=skipped, intervals=())


def counts(items, periods=(PI1, PI2)):
    return {b.lower: b.count for b in H.histogram(H.feature_days(items, list(periods)), 5, 120) if b.count}


def test_the_ranges_start_at_0_and_step_by_5_up_to_the_open_last_one():
    assert H.lowers(5, 120) == list(range(0, 121, 5))
    assert D.histogram_rows() == 25


def test_a_feature_falls_in_the_range_of_its_days_and_a_bound_belongs_to_the_next_range():
    # 4.9 days -> [0, 5); exactly 5 days -> [5, 10); 9.99 -> [5, 10); 10 -> [10, 15)
    assert counts([item("F-1", 4.9), item("F-2", 5.0), item("F-3", 9.99), item("F-4", 10.0)]) == {0: 1, 5: 2, 10: 1}


def test_a_feature_a_hair_under_a_bound_as_excel_computes_it_still_falls_on_the_bound():
    # Excel's days are a difference of two doubles: 5 days may read 4.9999999999 (well under half a second)
    assert counts([item("F-1", 5 - 1e-10)]) == {5: 1}
    assert counts([item("F-1", 5 - 1 / 86400)]) == {0: 1}            # one second short: still the range before


def test_the_last_range_counts_every_feature_of_120_days_or_more():
    assert counts([item("F-1", 119.9), item("F-2", 120.0), item("F-3", 400.0, done=dt.datetime(2026, 6, 1))]) == {115: 1, 120: 2}


def test_only_the_features_done_in_a_pi_and_counted_in_flow_time_make_the_histogram():
    items = [item("F-1", 8.0), item("T-1", 8.0, team="TTT"),                         # a ticket of a team: never
             item("F-2", 8.0, done=dt.datetime(2027, 1, 1)),                         # done after every PI: never
             item("F-3", 8.0, reopened=1), item("F-4", 8.0, skipped=True)]           # left out of Flow Time
    assert counts(items) == {5: 1}
    summary = H.summary(items, [PI1, PI2])
    assert (summary.count, summary.left_out) == (1, 2)


def test_the_summary_gives_the_average_and_the_median_of_the_histogram():
    summary = H.summary([item("F-1", 2.0), item("F-2", 3.0), item("F-3", 10.0)], [PI1, PI2])
    assert (summary.count, summary.average, summary.median, summary.left_out) == (3, 5.0, 3.0, 0)
    assert H.summary([], [PI1]) == H.Summary(0, None, None, 0)


def test_without_a_pi_of_good_dates_no_feature_is_in_the_histogram():
    assert counts([item("F-1", 8.0)], periods=()) == {}


def test_one_decimal_rounds_half_away_from_zero_as_excel_round():
    assert [H.one_decimal(v) for v in (36.45, 8.0, 2.25, 0.04, 9.96)] == ["36.5", "8.0", "2.3", "0.0", "10.0"]
    assert H.one_decimal(36.449999999996) == "36.5"           # Excel's 36.45 days, a difference of two dates: the same text as Python's


def test_the_note_gives_the_average_the_median_and_the_left_out():
    assert D.histogram_note_text(19, 8.0, 8.0, 0) == "Average Flow Time: 8.0 days, median 8.0, 19 Features (every PI)"
    assert D.histogram_note_text(0, None, None, 2) == ("No Feature done in a PI: no Flow Time to show; 2 left out (WhyNotInFlowTime, "
                                                       "the sheet MetricItems_from_excel)")
