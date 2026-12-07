"""What the person should look at after a run (flow/health.py, the Python twin of modHealth.HealthFields): the same fields, the same words, each one
only when there is something to see. AL, 2026-11-22: "flow metrics are still not computable", so the fields say WHY (no start status, no Wait status,
AsOf before the data, a start in the second of the backlog entry...). Every figure is typed by hand from the small tickets below.
"""
import datetime as dt
import re
from pathlib import Path

from jira2dashboard import sheet_names as S
from jira2dashboard.flow import health as H
from jira2dashboard.flow.itemflow import item_flow
from jira2dashboard.flow.model import ART, Change, FlowIssue, Period, Rules, StatusRule
from jira2dashboard.flow.velocity_check import VelocityCheck

PI1 = Period("PI-1", dt.datetime(2025, 5, 1), dt.datetime(2025, 5, 11))
AS_OF = dt.datetime(2025, 6, 1)
# Team: To Do (Backlog) -> Dev (Active, start) -> Review (Wait) -> Done (end). Feature: Funnel (Backlog) -> Build (Active, start) -> Shipped (end).
RULES = Rules({("Team", "To Do"): StatusRule("Backlog", False, False, False), ("Team", "Dev"): StatusRule("Active", True, False, False),
               ("Team", "Review"): StatusRule("Wait", False, False, False), ("Team", "Done"): StatusRule("Done", False, True, False),
               ("Feature", "Funnel"): StatusRule("Backlog", False, False, False), ("Feature", "Build"): StatusRule("Active", True, False, False),
               ("Feature", "Shipped"): StatusRule("Done", False, True, False)})


def day(text):
    return dt.datetime.fromisoformat(text)


def issue(key, moves, workflow="Team", team="Alpha", type_="Story", first=None, created="2025-04-01T00:00"):
    changes, previous = [], first or ("To Do" if workflow == "Team" else "Funnel")
    for n, (at, status) in enumerate(moves, start=1):
        changes.append(Change(f"{key}-{n}", day(at), previous, status))
        previous = status
    return FlowIssue(key=key, team=team, type=type_, work_type=None, workflow=workflow, created=day(created), status=previous, changes=tuple(changes))


def fields(issues, rules=RULES, as_of=AS_OF, checks=(), verdicts=(), feature_types="Feature", left_out=(), periods=(PI1,), header=()):
    items = [item_flow(i, as_of, rules) for i in issues]
    return H.health_fields(issues, items, rules, list(periods), as_of, list(checks), list(verdicts), feature_types, left_out, (), header)


CLEAN = [issue("T-1", [("2025-05-02T00:00", "Dev"), ("2025-05-03T00:00", "Review"), ("2025-05-04T00:00", "Done")]),
         issue("F-1", [("2025-05-02T00:00", "Build"), ("2025-05-05T00:00", "Shipped")], workflow="Feature", team=ART, type_="Feature")]


def test_a_clean_run_says_nothing():
    assert fields(CLEAN) == []


def test_a_kind_with_tickets_and_no_start_status_is_named():
    rules = Rules({k: StatusRule(r.category, False, r.is_end, False) if k[0] == "Team" else r for k, r in RULES._rows.items()})
    assert fields(CLEAN, rules) == [f" | No start status: Team (no Flow Time, Flow Efficiency or Flow Load): no status in progress, or a start status "
                                    f"that Jira does not know in {S.of('Config')}"]


def test_both_kinds_without_a_start_are_named_in_one_field_and_a_kind_without_tickets_is_not():
    rules = Rules({k: StatusRule(r.category, False, r.is_end, False) for k, r in RULES._rows.items()})
    assert fields(CLEAN, rules)[0].startswith(" | No start status: Feature, Team (")
    assert fields(CLEAN[:1], rules)[0].startswith(" | No start status: Team (")              # no Feature ticket: the Feature workflow does not matter


def test_no_wait_status_is_told():
    rules = Rules({k: StatusRule("Active" if r.category == "Wait" else r.category, r.is_start, r.is_end, False) for k, r in RULES._rows.items()})
    assert fields(CLEAN, rules) == [f" | No Wait status (no Flow Efficiency): set Category = Wait on the statuses where the work waits in "
                                    f"{S.of('Workflows')}"]


def test_a_feature_types_that_matches_no_ticket_is_named_with_the_types_read():
    """AL, 2026-11-27: the client's Features are "Fonctionnalité"; a FeatureTypes that matches no ticket leaves the ART empty."""
    sub = issue("T-2", [("2025-05-02T00:00", "Dev")], type_="Sub-task")
    epic = issue("T-3", [], type_="Epic")
    assert fields(CLEAN + [sub]) == []                                                  # one Feature (F-1) at least: nothing to say
    got = fields(CLEAN[:1] + [sub, epic], feature_types="Fonctionnalite")
    assert got == [f' | FeatureTypes "Fonctionnalite" matches no ticket (types read: Story, Sub-task, Epic): give the type of the '
                   f"Features of Jira the Role Feature in {S.of('IssueTypes')}"]
    assert fields([], feature_types="Fonctionnalite") == []                              # no ticket at all: nothing to match


def test_the_tickets_done_outside_the_pis():
    late = issue("T-2", [("2025-05-12T00:00", "Dev"), ("2025-05-13T00:00", "Done")])
    got = fields(CLEAN + [late])
    assert got == [f" | Done outside the PIs: 1 of 3 done tickets (no metric counts them): add PIs to {S.of('PIs')}"]


def test_the_pis_left_out_are_named_with_why():
    """AL, 2026-12-06: nothing about the PIs stops a button; a PI whose dates cannot be read is left out of the metrics, and the status says why."""
    why = [("PI#11-2027", "no dates"), ("PI#3-2024", "one date only"), ("PI#4.1-2024", "End not after Start"), ("PI#4.2-2024", "a time of day"),
           ("PI#5-2025", "outside 2000 to 2099"), ("PI#6-2025", "listed twice")]
    assert fields(CLEAN, left_out=why[:1]) == [
        f" | PIs left out: 1 (PI#11-2027: no dates): type whole days such as 2026-10-05 as Start and End in {S.of('PIs')}"]
    assert fields(CLEAN, left_out=why) == [
        " | PIs left out: 6 (PI#11-2027: no dates, PI#3-2024: one date only, PI#4.1-2024: End not after Start, PI#4.2-2024: a time of day, "
        f"PI#5-2025: outside 2000 to 2099, ...): type whole days such as 2026-10-05 as Start and End in {S.of('PIs')}"]


def test_no_pi_with_dates_says_that_every_figure_per_pi_is_a_gap():
    assert fields(CLEAN, periods=()) == [f" | No PI with dates in {S.of('PIs')}: every figure per PI is a gap; type each PI with its Start and End"]


def test_a_wrong_header_of_the_pis_says_that_no_pi_is_read_and_nothing_more_about_the_pis():
    got = fields(CLEAN, periods=(), header=("Name", "Start", "", "End"))
    assert got == [f" | No PI read: the first row of {S.of('PIs')} must hold PI, Start, End (found: Name, Start, End)"]
    assert fields(CLEAN, header=("PI", "Start", "End")) == []                            # the right header: nothing to say
    assert fields(CLEAN, periods=(), header=("", "", "")) == [                            # an empty first row: no PI with dates, as modHealth.NoPiRead
        f" | No PI with dates in {S.of('PIs')}: every figure per PI is a gap; type each PI with its Start and End"]


def test_the_statuses_no_rule_knows_are_named_once_in_their_order():
    odd = [issue(f"T-{n}", [("2025-05-02T00:00", s)]) for n, s in enumerate(("Odd", "Strange", "Odd", "A", "B", "C", "D"), start=10)]
    assert fields(CLEAN + odd) == [f" | Statuses not in Workflows: 6 (Odd, Strange, A, B, C, ...): add them to {S.of('Workflows')} with a Category"]


def test_a_start_in_the_second_of_the_backlog_entry_leaves_the_ticket_without_a_start():
    # created at 09:00:00 in To Do, moved to Dev in the same second by an automation (the milliseconds are dropped): no StartUtc
    quick = issue("T-3", [("2025-05-02T09:00:00", "Dev"), ("2025-05-04T00:00", "Done")], created="2025-05-02T09:00:00")
    assert fields(CLEAN + [quick]) == [" | Started in the second of the backlog entry: 1 tickets (no StartUtc, so left out of Flow Time and Flow Load)"]
    later = issue("T-4", [("2025-05-02T09:00:01", "Dev"), ("2025-05-04T00:00", "Done")], created="2025-05-02T09:00:00")
    assert fields(CLEAN + [later]) == []                                                  # one second later is a start


def test_status_changes_after_asof_say_that_asof_is_before_the_data():
    got = fields(CLEAN, as_of=day("2025-05-03T12:00"))                                    # T-1 Done 05-04, F-1 Shipped 05-05: 2 changes after
    assert got == [f" | AsOf before the data: 2 status changes after AsOf (Flow Load stops at AsOf): set AsOf in {S.of('Config')} to the time of "
                   "the extraction"]


def test_a_velocity_check_with_a_gap_and_the_controls_to_review():
    ok = VelocityCheck("I1", "Alpha", 1, 0, 0, 1, 0, 0, 0)
    gap = VelocityCheck("I1", ART, 1, 1, 0, 0, 0, 0, 1)
    assert fields(CLEAN, checks=[ok, gap]) == [f" | VelocityCheck gap: 1 of 2 rows (sheet {S.of('VelocityCheck')})"]
    assert fields(CLEAN, verdicts=["OK", "REVIEW", "INFO", "REVIEW"]) == [
        f" | Reconciliation: 2 of 4 controls to review (sheet {S.of('Reconciliation')})"]


def test_the_fields_come_in_the_order_of_the_vba():
    rules = Rules({k: StatusRule(r.category, False, r.is_end, False) for k, r in RULES._rows.items()})
    lost = issue("X-1", [("2025-05-02T00:00", "Odd")])
    got = [f.split(":")[0] for f in fields(CLEAN + [lost], rules, as_of=day("2025-05-03T12:00"), verdicts=["REVIEW"], left_out=[("PI#11-2027", "no dates")])]
    assert got == [" | No start status", " | PIs left out", " | Statuses not in Workflows", " | AsOf before the data",
                   " | Reconciliation"]


def test_the_vba_says_the_same_words():
    vba = (Path(__file__).resolve().parents[2] / "vba" / "modHealth.bas").read_text(encoding="ascii")
    for text in H.VBA_TEXTS:
        assert f'"{text}"' in vba, text
    order = vba.split("Public Function HealthFields", 1)[1].split("Exit Function", 1)[0]
    names = ("NoStartStatus", "NoWaitStatus", "NoFeature", "NoPiRead", "NoDatedPi", "OutsidePis", "PisLeftOut", "UnclassifiedStatuses",
             "UnknownStatuses",
             "EmptyFields", "SameSecondStarts",
             "AsOfBeforeData", "VelocityCheckGap", "ReconciliationFindings")
    assert [order.index(n + "(") for n in names] == sorted(order.index(n + "(") for n in names)


# --- the settings that match nothing (AL, 2026-11-27: the exception "À déployer" ruled nothing, WorkTypeField held the name "Activité") --------

def _rules_from_jira(exceptions=(), config=()):
    from jira2dashboard.params.model import ParamSheet
    sheets = [ParamSheet("Workflows", ("Workflow", "Status", "Category", "IsEnd", "IsFree"), tuple(exceptions)),
              ParamSheet("Config", ("Parameter", "Value", "Example", "Mandatory", "Description"), tuple(config))]
    return Rules.from_params(sheets, {"To Do": "new", "Dev": "indeterminate", "A déployer": "indeterminate", "Done": "done"}, {})


def test_a_status_that_a_setting_names_and_jira_does_not_know_is_named_with_where_it_is_typed():
    rules = _rules_from_jira([("Team", "À déployer", "Wait", None, None), (None, "dev", "Active", None, None)],
                             [("FeatureStartStatuses", "En cours, Dev", None, None, None)])
    got = [f for f in fields(CLEAN, rules) if f.startswith(H.UNKNOWN_STATUSES)]
    assert got == [f" | Statuses unknown to Jira: 2 (À déployer ({S.of('Workflows')}), En cours (FeatureStartStatuses)): type each name as Jira spells it"]


def test_a_status_known_only_by_a_history_is_known_and_jira_not_read_says_nothing():
    rules = _rules_from_jira([(None, "Review", "Wait", None, None)])                    # not in the catalog, but T-1 went through it
    assert not [f for f in fields(CLEAN, rules) if f.startswith(H.UNKNOWN_STATUSES)]
    assert H.unknown_statuses(RULES, []) == ""                                           # no catalog, no current status: nothing to compare with


def test_a_field_of_config_empty_in_every_ticket_is_named_and_a_name_is_no_id():
    config = {"WorkTypeField": "Activité", "StoryPointsField": "customfield_1", "PIField": "customfield_2", "TeamField": ""}
    header = ("Key", "WorkType", "StoryPoints", "PI", "BV", "TeamValue", "SprintState", "TargetStart", "TargetEnd")
    rows = [("A-1", None, "", "PI-1", None, None, None, None, None), ("A-2", "", None, None, None, None, None, None, None)]
    filled = H.fields_filled(config, header, rows)
    assert filled[:3] == [("WorkTypeField", "Activité", 0), ("StoryPointsField", "customfield_1", 0), ("PIField", "customfield_2", 1)]
    assert H.empty_fields(filled, 2) == (f" | Fields empty in every ticket: 2 (WorkTypeField (Activité: not a field id), StoryPointsField): type the id "
                                         f"of the field (customfield_ and digits) in {S.of('Config')}, or empty it: 1. Extract from Jira fills it from Jira")
    assert H.empty_fields(filled, 0) == ""                                               # no ticket read: nothing to say
    assert H.empty_fields([("TeamField", "", 0)], 2) == ""                               # a field that is not set is not asked for


def test_the_fields_of_config_are_the_columns_of_issues_on_both_sides():
    from jira2dashboard.flow.formulas import ISSUES
    vba = (Path(__file__).resolve().parents[2] / "vba" / "modHealth.bas").read_text(encoding="ascii")
    assert all(column in ISSUES for _p, column in H.FIELD_COLUMNS)
    flat = re.sub(r" _\n\s+", " ", vba)                                                   # the VBA lines continued with " _"
    assert ", ".join(f'"{p}", "{c}"' for p, c in H.FIELD_COLUMNS) in flat
