"""Feature Predictability, the variant of Flow Predictability AL chose (2026-11-12): for each PI, the Features released in it
over the Features engaged in it at its start (their PI field, read in its history). A Feature cancelled stays planned, not done;
one done after the end of its PI is not done for that PI; one deferred out of the PI (PI field emptied or moved) after the start is
still planned; one added after the start is not planned (mode B counts it as done). ART only: one ratio per PI, read in the
stretches of the PI field (pi_history; AL, 2026-12-06: no iterations any more). Hand-written cases, results by hand.
"""
import dataclasses

from conftest import FLOW_AS_OF, at, flow_issue
from jira2dashboard.flow.checks import CheckSettings
from jira2dashboard.flow.itemflow import item_flow
from jira2dashboard.flow.metrics import PIPredictability, feature_predictability
from jira2dashboard.flow.model import NOT_COMPUTABLE, PIChange, Rules

FEATURE_FLOW = [("10-02", "En analyse"), ("10-03", "Prêt"), ("10-04", "Planifié"), ("10-05", "En développement"),
                ("10-08", "En test / recette"), ("10-09", "À déployer")]
SETTINGS = CheckSettings(feature_types=frozenset({"Feature"}),
                         pis={"PI#01-2026": (at("10-01"), at("10-20")), "PI#02-2026": (at("10-20"), at("11-30")),
                              "PI#03-2026": (at("12-01"), at("12-31"))})


def feature(key, pi, moves, type_="Feature"):
    return dataclasses.replace(flow_issue(key, "ART", type_, "Feature", "09-30", moves, workflow="Feature"), pi=pi)


def cases():
    return [
        feature("F-1", "PI#01-2026", FEATURE_FLOW + [("10-10", "Terminé")]),           # done before the end of PI 1
        feature("F-2", "PI#01-2026", FEATURE_FLOW + [("10-25", "Terminé")]),           # done, but after the end of PI 1
        feature("F-3", "PI#01-2026", FEATURE_FLOW[:3] + [("10-06", "Annulé")]),        # cancelled: planned, not done
        feature("F-4", "PI#01-2026", FEATURE_FLOW[:4]),                                # still in progress
        feature("F-5", "PI#02-2026", FEATURE_FLOW + [("10-21", "Terminé")]),           # PI 2: done
        feature("S-1", "PI#01-2026", FEATURE_FLOW + [("10-10", "Terminé")], "Story"),  # not a Feature type: left out
        feature("F-6", None, FEATURE_FLOW + [("10-10", "Terminé")]),                   # no PI: in no PI
    ]


def test_each_pi_gives_its_features_done_before_its_end_over_its_features_planned():
    issues = cases()
    items = [item_flow(issue, FLOW_AS_OF, Rules.from_params()) for issue in issues]
    assert feature_predictability(issues, items, SETTINGS) == [
        PIPredictability("PI#01-2026", planned=4, done=1, ratio=0.25),       # F-1 of F-1..F-4 (F-2 late, F-3 cancelled, F-4 open)
        PIPredictability("PI#02-2026", planned=1, done=1, ratio=1.0),
        PIPredictability("PI#03-2026", planned=0, done=0, ratio=NOT_COMPUTABLE),        # nothing planned: a gap, never 0
    ]


def test_a_pi_that_features_carry_but_the_sheet_lacks_is_shown_after_them_not_computable():
    """AL (2026-11-12): a PI missing from the sheet PIs has no end date, so its ratio is not computable, but the RTE sees it. Any name is a PI
    (AL, 2026-11-25), in the natural order of the names (the numbers as numbers), one row per name whatever its case (the first spelling, as
    MATCH and COUNTIFS ignore the case); another type, or a PI the sheet holds, add no row."""
    issues = cases() + [
        feature("F-7", "PI#01-2027", FEATURE_FLOW),
        feature("F-8", "PI#04-2026", FEATURE_FLOW + [("10-10", "Terminé")]),         # done, but no end date to compare with
        feature("F-9", "PI#04-2026", FEATURE_FLOW[:2]),
        feature("F-10", "PI 4", FEATURE_FLOW),                                       # any name is a PI
        feature("F-11", "pi#05-2026", FEATURE_FLOW),
        feature("F-13", "PI#05-2026", FEATURE_FLOW),                                 # the same PI in capitals: one row, counted with F-11
        feature("F-14", "PI#10-2026", FEATURE_FLOW),                                 # 10 after 5
        feature("F-12", "PI#02-2026", FEATURE_FLOW),                                 # in the sheet: counted there
        feature("S-2", "PI#06-2026", FEATURE_FLOW, "Story"),                         # not a Feature type
    ]
    items = [item_flow(issue, FLOW_AS_OF, Rules.from_params()) for issue in issues]
    rows = feature_predictability(issues, items, SETTINGS)
    assert [p.pi for p in rows[:3]] == list(SETTINGS.pis) and rows[1].planned == 2
    assert rows[3:] == [PIPredictability("PI 4", planned=1, done=None, ratio=NOT_COMPUTABLE),
                        PIPredictability("PI#01-2027", planned=1, done=None, ratio=NOT_COMPUTABLE),
                        PIPredictability("PI#04-2026", planned=2, done=None, ratio=NOT_COMPUTABLE),
                        PIPredictability("pi#05-2026", planned=2, done=None, ratio=NOT_COMPUTABLE),
                        PIPredictability("PI#10-2026", planned=1, done=None, ratio=NOT_COMPUTABLE)]


def test_the_pis_of_the_sheet_come_by_start_whatever_the_order_of_its_rows():
    """AL, 2026-11-25: the order of the PIs is their Start; the order of the rows of the sheet PIs does not count."""
    issues = cases()
    items = [item_flow(issue, FLOW_AS_OF, Rules.from_params()) for issue in issues]
    reversed_sheet = dataclasses.replace(SETTINGS, pis=dict(reversed(list(SETTINGS.pis.items()))))
    got = feature_predictability(issues, items, reversed_sheet)
    assert [p.pi for p in got[:3]] == ["PI#01-2026", "PI#02-2026", "PI#03-2026"]
    assert got == feature_predictability(issues, items, SETTINGS)


def test_without_any_pi_in_the_sheet_the_pis_of_the_features_are_listed():
    issues = cases()
    items = [item_flow(issue, FLOW_AS_OF, Rules.from_params()) for issue in issues]
    no_sheet = CheckSettings(feature_types=frozenset({"Feature"}))
    assert feature_predictability(issues, items, no_sheet) == [
        PIPredictability("PI#01-2026", planned=4, done=None, ratio=NOT_COMPUTABLE),
        PIPredictability("PI#02-2026", planned=1, done=None, ratio=NOT_COMPUTABLE)]
    no_pi = [dataclasses.replace(issue, pi=None) for issue in issues]
    assert feature_predictability(no_pi, items, no_sheet) == []                 # nothing to show: the row NO_PI


def test_pimetrics_rows_are_the_table_of_the_workbook_one_row_per_pi_or_the_row_no_pi():
    from types import SimpleNamespace
    from jira2dashboard.flow import dashboard_spec as D
    from jira2dashboard.flow import formulas as F
    from jira2dashboard.standalone import results as R
    start, end = SETTINGS.pis["PI#01-2026"]
    s = SimpleNamespace(checks=SETTINGS)
    found = SimpleNamespace(predictability=[PIPredictability("PI#01-2026", 4, 1, 0.25),
                                            PIPredictability("PI#04-2026", 2, None, NOT_COMPUTABLE)])     # not in the sheet
    rows = R.pimetrics_rows(found, s)
    assert rows == [("PI#01-2026", start, end, 4, 1, 0.25), ("PI#04-2026", None, None, 2, None, NOT_COMPUTABLE)]
    assert len(rows[0]) == len(F.TABLES["PIMetrics"])
    assert R.pimetrics_rows(SimpleNamespace(predictability=[]), s) == [(D.NO_PI, None, None, 0, None, NOT_COMPUTABLE)]


def test_a_feature_deferred_after_the_start_stays_planned_and_one_added_after_it_is_not_planned():
    """The pitfall of the current PI field: F-3 had its PI field emptied on 10-10 and F-4 was moved to PI 3: both were engaged in
    PI 1 at its start, so PI 1 plans F-1..F-4 (4), whatever the field says today. F-5 got the PI on 10-12: added, not planned."""
    issues = [
        feature("F-1", "PI#01-2026", FEATURE_FLOW + [("10-10", "Terminé")]),
        feature("F-2", "PI#01-2026", FEATURE_FLOW + [("10-15", "Terminé")]),
        dataclasses.replace(feature("F-3", None, FEATURE_FLOW[:3]),
                            pi_changes=(PIChange("1", at("10-10"), "PI#01-2026", None),)),
        dataclasses.replace(feature("F-4", "PI#03-2026", FEATURE_FLOW[:3]),
                            pi_changes=(PIChange("1", at("10-10"), "PI#01-2026", "PI#03-2026"),)),
        dataclasses.replace(feature("F-5", "PI#01-2026", FEATURE_FLOW + [("10-16", "Terminé")]),
                            pi_changes=(PIChange("1", at("10-12"), None, "PI#01-2026"),)),
    ]
    items = [item_flow(issue, FLOW_AS_OF, Rules.from_params()) for issue in issues]
    committed = feature_predictability(issues, items, SETTINGS)
    assert committed[0] == PIPredictability("PI#01-2026", planned=4, done=2, ratio=0.5)           # F-1, F-2 of F-1..F-4
    counted = feature_predictability(issues, items, SETTINGS, "B")
    assert counted[0] == PIPredictability("PI#01-2026", planned=4, done=3, ratio=0.75)             # + F-5, added and released
    assert sum(1 for i in issues if i.pi == "PI#01-2026") == 3                                    # the field today: F-1, F-2, F-5


def test_a_feature_that_lost_the_pi_and_got_it_back_is_counted_once():
    """F-6 held PI 1 at its start, lost it on 10-05, got it back on 10-08 and was released on 10-12: planned and done (mode A), and mode B,
    which counts a Feature released in the PI that held it at its Start OR at its End, counts it once, not once per stretch (the workbook
    counts the UNIQUE keys of PIIntervals). F-7 got PI 1 on 10-08 only and was released on 10-12: mode B only (it holds the PI at its End, not
    at its Start)."""
    issues = [
        feature("F-1", "PI#01-2026", FEATURE_FLOW + [("10-10", "Terminé")]),
        dataclasses.replace(feature("F-6", "PI#01-2026", FEATURE_FLOW + [("10-12", "Terminé")]),
                            pi_changes=(PIChange("1", at("10-05"), "PI#01-2026", None), PIChange("2", at("10-08"), None, "PI#01-2026"))),
        dataclasses.replace(feature("F-7", "PI#01-2026", FEATURE_FLOW + [("10-12", "Terminé")]),
                            pi_changes=(PIChange("1", at("10-08"), None, "PI#01-2026"),)),
    ]
    items = [item_flow(issue, FLOW_AS_OF, Rules.from_params()) for issue in issues]
    assert feature_predictability(issues, items, SETTINGS)[0] == PIPredictability("PI#01-2026", planned=2, done=2, ratio=1.0)
    assert feature_predictability(issues, items, SETTINGS, "B")[0] == PIPredictability("PI#01-2026", planned=2, done=3, ratio=1.5)
