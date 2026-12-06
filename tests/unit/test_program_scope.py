"""Feature or team without a sheet Projects (AL, 2026-12-06): a ticket whose type is in Config.FeatureTypes is a Feature of the team ART (Feature
workflow), whatever its project; any other ticket belongs to the team named by its project key (Team workflow). Every ticket the Filter returns counts.

Why: on the client PC a wrong sheet Projects or calendar kept the data of Jira out of the workbook; the Filter alone now says what is read.
"""
import datetime as dt

from jira2dashboard.flow.model import ART, FlowIssue, kind_of, team_of
from jira2dashboard.mockjira import flow_adapter
from jira2dashboard.mockjira.scenarios import get
from jira2dashboard.standalone import mapping
from jira2dashboard.standalone.results import fill_teams

FEATURES = frozenset({"Fonctionnalité"})
DAY = dt.datetime(2026, 10, 1)


def row(key, project, type_):
    """A row of the sheet Issues (the 22 columns that mapping.flow_issue unpacks), nothing else filled."""
    return (key, "1", project, type_, None, DAY, "Nouveau", None, "new", None, "", None, None, None, None, "", None, None, 0, None, None, 0)


def test_a_feature_type_is_the_art_and_any_other_ticket_the_team_of_its_project():
    assert (kind_of("Fonctionnalité", FEATURES), team_of("Fonctionnalité", "TEAM", FEATURES)) == ("Feature", ART)    # a Feature, in any project
    assert (kind_of("Sous-tâche", FEATURES), team_of("Sous-tâche", "TSF", FEATURES)) == ("Team", "TSF")
    assert (kind_of("fonctionnalité", FEATURES), team_of("Fonctionnalité", "TSF", frozenset())) == ("Team", "TSF")   # case-sensitive; empty = none


def test_the_extraction_of_the_python_path_does_the_same():
    got = {key: (mapping.flow_issue(row(key, project, type_), [], (), (), feature_types=FEATURES).team,
                 mapping.flow_issue(row(key, project, type_), [], (), (), feature_types=FEATURES).workflow)
           for key, project, type_ in (("T-1", "TSF", "Fonctionnalité"), ("T-2", "TSF", "Sous-tâche"), ("U-1", "TEAM", "Sous-tâche"))}
    assert got == {"T-1": (ART, "Feature"), "T-2": ("TSF", "Team"), "U-1": ("TEAM", "Team")}


def test_the_adapter_of_the_fake_jira_does_the_same():
    ds = get("art-metrics").dataset
    default = {i.key: (i.team, i.workflow) for i in flow_adapter.to_flow_issues(ds)}                 # default: FeatureTypes of the sheet Config (Feature)
    assert {k: t for k, t in default.items() if k.split("-")[1] in ("26", "27", "28")} == {f"TTT-{n}": ("TTT", "Team") for n in (26, 27, 28)}
    assert {t for k, t in default.items() if k.split("-")[1] not in ("26", "27", "28")} == {(ART, "Feature")}     # the 25 Features
    assert {i.team for i in flow_adapter.to_flow_issues(ds, feature_types=frozenset({"Epic"}))} == {"TTT"}
    assert {i.team for i in flow_adapter.to_flow_issues(ds, feature_types=frozenset({"Feature", "Sub-task"}))} == {ART}


def test_fill_rates_of_the_python_path_list_the_art_and_the_projects():
    issues = [FlowIssue(key="T-1", team=ART, type="Fonctionnalité", work_type=None, workflow="Feature", created=DAY, status="Nouveau"),
              FlowIssue(key="T-2", team="TSF", type="Sous-tâche", work_type=None, workflow="Team", created=DAY, status="Nouveau"),
              FlowIssue(key="U-1", team="TEAM", type="Story", work_type=None, workflow="Team", created=DAY, status="Nouveau")]
    assert fill_teams(issues) == [ART, "TEAM", "TSF"]
