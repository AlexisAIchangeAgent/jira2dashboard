"""What 1. Extract from Jira takes from Jira for Config (AL, 2026-12-07): the Python twin of modPropose (T_ConfigProposals has the same cases)."""
from jira2dashboard.params.model import ParamSheet
from jira2dashboard.standalone import config_from_jira as A

HEADER = ("Parameter", "Value", "Example", "Mandatory", "Description")


def config(**values) -> ParamSheet:
    return ParamSheet("Config", HEADER, tuple((name, value, "Blocks" if name == "BlocksLinkType" else "x", "False", "")
                                              for name, value in values.items()))


def field(fid, name, custom=""):
    return {"id": fid, "name": name, "schema": {"type": "string", "custom": custom} if custom else {"type": "string", "system": fid}}


FIELDS = [field("customfield_1", "Sprint", "com.pyxis.greenhopper.jira:gh-sprint"),
          field("customfield_2", "Team", "com.atlassian.teams:rm-teams-custom-field-team"),
          field("customfield_3", "Story Points"), field("customfield_4", "PI"),
          field("customfield_5", "Business Value"), field("customfield_6", "business value")]
LINKS = [{"name": "Bloquant", "inward": "est bloque par", "outward": "blocks"}, {"name": "Relates", "inward": "relates to", "outward": "relates to"}]
BOOK = config(SprintField="", TeamField="customfield_9", StoryPointsField="", PIField="", BusinessValueField="", TargetStartField="",
              BlocksLinkType="Blocks")


def test_an_empty_id_gets_the_one_field_that_fits_by_its_type_else_its_name_and_two_that_fit_give_a_note():
    got = A.proposals(BOOK, FIELDS, LINKS)
    assert [(p.parameter, p.value) for p in got] == [("SprintField", "customfield_1"), ("StoryPointsField", "customfield_3"),
                                                     ("PIField", "customfield_4"), ("BusinessValueField", ""), ("BlocksLinkType", "Bloquant")]
    assert got[0].note == A.TO_CONFIRM == "To confirm: proposed from Jira"
    assert got[3].note == "2 Jira fields fit: customfield_5 (Business Value), customfield_6 (business value). Type the id of one"


def test_a_typed_value_is_never_changed_and_a_second_run_proposes_only_the_note_of_the_two_fields():
    again = A.applied([BOOK], A.proposals(BOOK, FIELDS, LINKS))[0]
    values = {row[0]: row[1] for row in again.rows}
    assert (values["SprintField"], values["TeamField"], values["BlocksLinkType"], values["BusinessValueField"]) == (
        "customfield_1", "customfield_9", "Bloquant", "")
    assert [(p.parameter, p.value) for p in A.proposals(again, FIELDS, LINKS)] == [("BusinessValueField", "")]


def test_blocks_link_type_jira_agrees_with_the_default_or_two_types_block_nothing():
    assert A.proposals(BOOK, [], [{"name": "Blocks", "inward": "is blocked by", "outward": "blocks"}]) == []
    assert A.proposals(config(BlocksLinkType=""), [], LINKS)[0].value == "Bloquant"          # empty: Jira's
    assert A.proposals(config(BlocksLinkType="Depends"), [], LINKS) == []                    # typed by the person: kept
    two = LINKS + [{"name": "Stops", "inward": "is stopped by", "outward": " Blocks "}]
    assert A.blocks_link_name(two) == "" and A.proposals(config(BlocksLinkType=""), [], two) == []


def test_a_field_list_without_the_parameter_row_or_with_odd_entries_gives_nothing():
    assert A.proposals(config(TeamField=""), [{"name": "no id"}, "x", field("customfield_7", "Sprint")], []) == []
    assert A.proposals(ParamSheet("Config", ("Name",), (("SprintField",),)), FIELDS, LINKS) == []


def test_a_link_type_without_a_name_is_no_type():
    """modJiraConfig.ReadLinkTypes keeps only the types with a name: a nameless one that blocks is not a second candidate."""
    assert A.blocks_link_name([{"name": "", "outward": "blocks"}, {"name": "Bloque", "outward": "blocks"}]) == "Bloque"


# --- the roles of the issue types (AL, 2026-12-07: the sheet IssueTypes replaces FeatureTypes and SubTaskTypes) -----------------------------

TYPES = ParamSheet("IssueTypes", ("IssueType", "Role"), (("Feature", "Feature"), ("Sub-task", "Sub-task")))


def kind(name, level, subtask=False):
    return {"id": name, "name": name, "subtask": subtask, "hierarchyLevel": level}


def test_a_type_the_sheet_lacks_gets_sub_task_feature_at_the_top_level_or_team():
    found = [kind("Epic", 1), kind("Story", 0), kind("Sous-tâche", -1, subtask=True), kind("Initiative", 2), kind("Bug", 0)]
    assert A.type_roles(TYPES, found) == [("Epic", "Team"), ("Story", "Team"), ("Sous-tâche", "Sub-task"), ("Initiative", "Feature"),
                                          ("Bug", "Team")]


def test_two_types_at_the_top_level_are_both_features_and_a_sub_task_is_never_one_whatever_its_level():
    found = [kind("Fonctionnalité", 1), kind("Epic", 1), kind("Odd", 3, subtask=True)]
    assert A.type_roles(None, found) == [("Fonctionnalité", "Feature"), ("Epic", "Feature"), ("Odd", "Sub-task")]


def test_a_site_without_a_level_above_the_stories_has_no_feature():
    assert A.type_roles(None, [kind("Story", 0), kind("Task", 0), kind("Weird", None), kind("Flag", True)]) == [
        ("Story", "Team"), ("Task", "Team"), ("Weird", "Team"), ("Flag", "Team")]


def test_a_row_already_there_keeps_its_role_case_ignored_and_a_type_comes_once():
    kept = ParamSheet("IssueTypes", ("IssueType", "Role"), (("feature ", "Team"), ("Story", None)))
    found = [kind("Feature", 1), kind("Story", 0), kind("Task", 0), kind("Task", 0), kind(" ", 0), "x"]
    assert A.type_roles(kept, found) == [("Task", "Team")]
    assert A.with_types([kept], [("Task", "Team")])[0].rows == kept.rows + (("Task", "Team"),)
    assert A.with_types([kept], []) == [kept]


# --- the PIs of the Features (AL, 2026-12-07) ---------------------------------------------------------------------------------------------

def test_the_pis_the_sheet_lacks_come_once_in_the_natural_order_of_the_names_the_first_spelling_kept():
    sheet = ParamSheet("PIs", ("PI", "Start", "End"), ((" pi#02-2026 ", "2026-01-05", "2026-03-02"), (None, None, None)))
    carried = ["PI#10-2026", "PI#02-2026", "PI#3-2026", "pi#3-2026", " ", "", "PI#3-2026", "Alpha"]
    assert A.pi_names(sheet, carried) == ["Alpha", "PI#3-2026", "PI#10-2026"]
    assert A.pi_names(None, carried) == [] and A.pi_names(ParamSheet("PIs", ("Name", "Start", "End"), ()), carried) == []
    assert A.pi_names(ParamSheet("PIs", ("PI", "Start"), ()), carried) == []           # no PI read: nothing added (params_book reads no row)


def test_the_pis_come_at_the_end_of_the_sheet_pis_their_dates_empty():
    pis, other = ParamSheet("PIs", ("PI", "Start", "End"), (("PI-1", "2026-01-05", "2026-03-02"),)), ParamSheet("Config", ("Parameter",), ())
    assert A.with_pis([other, pis], ["PI-2"]) == [other, ParamSheet("PIs", pis.header, pis.rows + (("PI-2", None, None),))]
    assert A.with_pis([pis], []) == [pis]


def test_the_pis_of_the_features_now_and_in_their_history_never_those_of_the_others():
    import datetime as dt
    from jira2dashboard.flow.model import FlowIssue, PIChange
    def issue(key, kind, pi, changes=()):
        return FlowIssue(key=key, team="ART", type=kind, work_type=None, workflow="Feature", created=dt.datetime(2026, 1, 1), status="Done",
                         pi=pi, pi_changes=changes)
    feature = issue("F-1", "Feature", "PI-2", (PIChange("1", dt.datetime(2026, 2, 1), "PI-1", "PI-2"),))
    story = issue("S-1", "Story", "PI-9")
    assert A.feature_pis([feature, story], {"Feature"}) == ["PI-2", "PI-1", "PI-2"]
    assert A.feature_pis([feature, story], {"feature"}) == []
