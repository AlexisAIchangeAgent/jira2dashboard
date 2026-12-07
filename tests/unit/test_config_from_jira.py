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
