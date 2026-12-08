"""The SVG charts of the Python path (pure): what they draw, gaps for "not computable", well-formed SVG."""
import datetime as dt
import re
from xml.etree import ElementTree

import pytest

from jira2dashboard.flow.metrics import PIPredictability
from jira2dashboard.flow import dashboard_spec as D
from jira2dashboard.flow.cumulative_flow import Day
from jira2dashboard.flow.metrics import BUCKETS, TeamPeriodMetrics
from jira2dashboard.flow.model import NOT_COMPUTABLE
from jira2dashboard.flow.pi_status_time import PIStatusTime
from jira2dashboard.standalone import charts_svg as C

SVG = "{http://www.w3.org/2000/svg}"


def shapes(svg: str, tag: str):
    return ElementTree.fromstring(svg).findall(f".//{SVG}{tag}")


def texts(svg: str) -> list[str]:
    return [t.text for t in shapes(svg, "text")]


@pytest.mark.parametrize("highest, top, step", [(0, 1.0, 0.2), (7, 8, 2), (10, 10, 2), (23, 25, 5), (0.83, 1.0, 0.2),
                                                (130, 150, 50), (4.2, 5, 1)])
def test_the_axis_ends_on_a_round_number(highest, top, step):
    assert C.nice_top(highest) == (pytest.approx(top), pytest.approx(step))


def test_columns_one_bar_per_figure_and_none_for_a_gap():
    svg = C.draw("Velocity", ["I1", "I2"], {"ART": [3, None], "Alpha": [0, 5]}, C.COLUMNS)
    bars = [r for r in shapes(svg, "rect") if r.get("fill") in C.PALETTE]
    assert len(bars) == 3 + 2                         # 3 figures (a 0 is a bar of no height) + 2 legend boxes
    assert "Velocity" in texts(svg) and "ART" in texts(svg) and "Alpha" in texts(svg)


def test_a_line_breaks_at_a_gap_and_keeps_its_markers():
    svg = C.draw("Flow Time", ["I1", "I2", "I3", "I4"], {"ART": [1.5, 2.0, None, 4.0]}, C.LINES)
    assert len(shapes(svg, "polyline")) == 1 and len(shapes(svg, "circle")) == 3
    assert len(shapes(C.draw("Load", ["d1", "d2"], {"A": [1, 2]}, C.LINE_ONLY), "circle")) == 0


def test_shares_stack_to_the_full_height_in_percent():
    svg = C.draw("Distribution", ["I1"], {"Feature": [0.5], "Enabler": [0.25], "Defect": [0.25], "Autre": [0.0],
                                          "Unmapped": [None]}, C.STACKED)
    assert "100%" in texts(svg) and "50%" not in texts(svg) and "40%" in texts(svg)
    assert len([r for r in shapes(svg, "rect") if r.get("fill") in C.PALETTE]) == 3 + 5


def test_nothing_to_draw_says_not_computable_with_the_band_and_the_note():
    series = {"ART": [None, None]}
    svg = C.draw("Flow Predictability", ["I1", "I2"], series, C.LINES, True, (0.8, 1.0),
                 C.gaps_note(series, "it needs the PI objectives, which are not in Jira"))
    assert NOT_COMPUTABLE in texts(svg)
    assert "2 of 2 points are not computable (gaps) - it needs the PI objectives, which are not in Jira" in texts(svg)
    assert any(r.get("fill") == "#e3f2e1" for r in shapes(svg, "rect"))
    assert C.gaps_note({"A": [1, 2]}, "why") == ""


def test_text_is_escaped():
    svg = C.draw("A <b> & c", ["I<1>"], {"R&D": [1]}, C.COLUMNS)
    assert "A <b> & c" in texts(svg) and "R&D" in texts(svg)


def metrics(period, team, velocity, done=None, median=NOT_COMPUTABLE):
    shares = done or {b: (1.0 if b == "Feature" else 0.0) for b in BUCKETS}
    return TeamPeriodMetrics(period, team, velocity, velocity, 0, median, median, 1.0, 1, 0.5,
                             shares if velocity else NOT_COMPUTABLE, NOT_COMPUTABLE, NOT_COMPUTABLE)


def test_all_teams_weights_each_team_by_its_velocity():
    defects = {b: (1.0 if b == "Defect" else 0.0) for b in BUCKETS}
    rows = [metrics("I1", "ART", 1), metrics("I1", "Alpha", 3, defects), metrics("I2", "ART", 0)]
    shares = C.distribution(rows, ["I1", "I2"], D.ALL_TEAMS)
    assert shares["Feature"] == [0.25, None] and shares["Defect"] == [0.75, None]
    assert C.distribution(rows, ["I1"], "Alpha")["Defect"] == [1.0]


def test_the_eight_charts_of_the_dashboard():
    teams, iterations = ["ART", "Alpha"], ["I1", "I2"]
    rows = [metrics(p, t, v, median=2.5) for p in iterations for t, v in zip(teams, (2, 0))]
    days = [dt.datetime(2026, 10, 1) + dt.timedelta(days=n) for n in range(5)]
    cumulative = (["Dev", "Test"], [Day(d, n, (1, n), 2) for n, d in enumerate(days[:3])])      # three days before the as-of date
    pictures = C.chart_pictures(rows, teams, iterations, cumulative, "ART",
                                [PIPredictability("PI#01-2026", 4, 1, 0.25), PIPredictability("PI#02-2026", 0, 0, NOT_COMPUTABLE)])
    assert [p.name for p in pictures] == [spec.name for spec in D.CHARTS]
    feature = next(p for p in pictures if p.name == "feature_predictability")
    assert "PI#01-2026" in texts(feature.svg) and "PI#02-2026" in texts(feature.svg)        # one bar per PI, a gap for PI 2
    assert C.chart_pictures(rows, teams, iterations, cumulative, "ART")[-3].name == "feature_predictability"
    for picture in pictures:
        ElementTree.fromstring(picture.svg)
    by_name = {p.name: p for p in pictures}
    assert "Flow Distribution - items done by work type (ART)" in texts(by_name["flow_distribution"].svg)
    cfd = by_name["cumulative_flow"].svg
    assert "Cumulative Flow - items in each status at the end of each day (ART)" in texts(cfd)
    assert D.cfd_note_text(3, 2, 2) in texts(cfd) and any(t == "10-03" for t in texts(cfd)) and "10-04" not in texts(cfd)
    assert cfd.count("<polygon") == 4                                   # Done, Test, Dev (the last of the flow just above Done), Backlog
    assert [t for t in texts(cfd) if t in ("Done", "Test", "Dev", "Backlog")] == ["Done", "Test", "Dev", "Backlog"]   # the legend, bottom up


def test_the_cumulative_flow_without_a_day_before_the_as_of_date_says_so():
    svg = next(p for p in C.chart_pictures([], ["ART"], ["I1"]) if p.name == "cumulative_flow").svg
    assert D.NO_CFD_DAY in texts(svg) and "<polygon" not in svg


def test_counts_get_whole_gridlines():
    labels = texts(C.draw("Velocity", ["I1"], {"ART": [2]}, C.COLUMNS))
    assert "1" in labels and "2" in labels and "0.5" not in labels and "1.5" not in labels
    assert "0.5" in texts(C.draw("Flow Time", ["I1"], {"ART": [1.6]}, C.LINES))


def test_labels_write_the_value_above_each_bar_of_the_first_series_even_for_a_zero():
    svg = C.draw("v", ["a", "b", "c"], {"ART": [2.0, 0.0, 1.0], "team": [1.0, 1.0, 1.0]}, C.COLUMNS, labels=True)
    texts = re.findall(r'text-anchor="middle"[^>]*font-size="10" fill="#333">([^<]*)<', svg)
    assert texts == ["2", "0", "1"]                                    # the ART only: the team series has no label
    assert ">2<" not in C.draw("v", ["a"], {"ART": [2.0]}, C.COLUMNS).replace('fill="#555">2<', "")      # no label unless asked for


def test_the_velocity_note_counts_the_points_that_are_0_as_the_workbook_does():
    series = {"ART": [1, 0, 0, 2], "team": [0, 1, 0, 0]}
    assert C.gaps_note(series, "", zeros=True) == "5 of 8 points are 0 - no item was done (no bar)"
    assert C.gaps_note({"ART": [1, 2]}, "", zeros=True) == "0 of 2 points are 0 - no item was done (no bar)"      # always written


def test_the_cycle_time_by_status_chart_stacks_the_shares_of_each_pi_and_leaves_a_gap_for_a_pi_without_release():
    rows = [PIStatusTime("PI-1", "doing", 2, 4.0, 2.0, 0.5), PIStatusTime("PI-1", "testing", 2, 4.0, 2.0, 0.5),
            PIStatusTime("PI-2", "doing", 0, 0, NOT_COMPUTABLE, NOT_COMPUTABLE), PIStatusTime("PI-2", "testing", 0, 0, NOT_COMPUTABLE, NOT_COMPUTABLE)]
    metrics_rows = [metrics("I1", "ART", 1, median=2.5)]
    pictures = {p.name: p for p in C.chart_pictures(metrics_rows, ["ART"], ["I1"], ([], []), "ART", (), rows)}
    picture = pictures["pi_status_time"]
    ElementTree.fromstring(picture.svg)
    found = texts(picture.svg)
    assert "PI-1" in found and "PI-2" in found and "doing" in found and "testing" in found       # the PIs on the X axis, a legend of statuses
    assert "100%" in found                                                                          # a 100 % scale
    assert "2 of 4 points are not computable (gaps) - no Feature was released in the PI, or the PI is not in the sheet PIs_from_user" in found



def test_the_note_names_the_most_frequent_cause_of_the_check_table_and_else_every_possible_one():
    series = {"ART": [1.0, None, None, 2.0]}
    causes = ["", "no item done in the PI", "no item done in the PI", "", "every done item left out, mostly: reopened"]
    assert C.gaps_note(series, "why", causes=causes, table="FlowTimeCheck") == (
        "2 of 4 points are not computable (gaps) - most often (2 of 3 rows of FlowTimeCheck_from_excel): no item done in the PI")
    assert C.gaps_note(series, "why", causes=["", ""], table="FlowTimeCheck") == "2 of 4 points are not computable (gaps) - why"
    assert C.gaps_note({"ART": [1.0]}, "why", causes=causes, table="FlowTimeCheck") == ""


def test_the_flow_time_histogram_has_one_bar_per_range_the_last_one_open_and_its_note():
    from jira2dashboard.flow.flow_time_histogram import Bin
    bins = [Bin(lower, 2 if lower == 5 else 1 if lower == D.HISTOGRAM_LAST else 0) for lower in range(0, D.HISTOGRAM_LAST + 1, 5)]
    note = D.histogram_note_text(3, 50.0, 8.0, 1)
    pictures = C.chart_pictures([], ["ART"], ["I1"], ([], []), "ART", histogram=(bins, note))
    histogram = next(p for p in pictures if p.name == "flow_time_histogram")
    labels = texts(histogram.svg)
    assert "0" in labels and "120+" in labels and note in labels and D.FEATURES in labels
    bars = re.findall(r'<rect x="[^"]*" y="[^"]*" width="([^"]*)" height="[^"]*" fill="#2a6fb0"/>', histogram.svg)
    assert len([w for w in bars if w != "10"]) == 25                     # one bar per range (a 0 has no height); the other: the legend box
