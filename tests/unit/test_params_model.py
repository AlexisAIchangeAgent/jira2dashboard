"""Parameters: load params\\*.md, type the cells, validate. Pure Python, no Excel."""
import shutil

import pytest

from jira2dashboard.params import model
from jira2dashboard.params.model import ParamsError
from jira2dashboard.paths import PARAMS_DIR


@pytest.fixture
def params_copy(tmp_path):
    """A writable copy of the real params folder."""
    target = tmp_path / "params"
    shutil.copytree(PARAMS_DIR, target)
    return target


def edit(folder, filename, old, new, count=1):
    path = folder / filename
    text = path.read_text(encoding="utf-8")
    assert old in text, old
    path.write_text(text.replace(old, new, count), encoding="utf-8")


def sheet(sheets, name):
    return next(s for s in sheets if s.name == name)


# --- the real parameters of the repo ---------------------------------------------------------------

def test_real_parameters_load_in_the_order_of_the_workbook_sheets():
    sheets = model.load_all()
    assert [s.name for s in sheets] == ["Config", "PIs", "Workflows", "Transitions", "IssueTypes"]


def test_real_parameters_have_the_documented_sizes():
    sheets = model.load_all()
    assert len(sheet(sheets, "Workflows").rows) == 20        # 10 statuses x 2 workflows
    assert len(sheet(sheets, "Transitions").rows) == 26      # 13 moves x 2 workflows


def test_workflows_cells_are_typed():
    rows = sheet(model.load_all(), "Workflows").rows
    assert rows[0] == ("Team", "Nouveau", "Backlog", 0, 0)
    assert rows[9] == ("Team", "Dépriorisé", "Backlog", 0, 1)


def test_every_row_has_as_many_cells_as_the_header():
    for s in model.load_all():
        assert all(len(r) == len(s.header) for r in s.rows), s.name


# --- validation: clear messages, all problems at once -----------------------------------------------

def test_unknown_category_is_refused(params_copy):
    edit(params_copy, "workflows.md", "| Team | En analyse | Active |", "| Team | En analyse | Actif |")
    with pytest.raises(ParamsError, match=r"Workflows_from_user row 2.*Category 'Actif'"):
        model.load_all(params_copy)


def test_flag_must_be_0_or_1(params_copy):
    edit(params_copy, "workflows.md", "| Done | 1 | 0 |", "| Done | 2 | 0 |")
    with pytest.raises(ParamsError, match="IsEnd"):
        model.load_all(params_copy)


def test_a_status_cannot_appear_twice_in_a_workflow(params_copy):
    edit(params_copy, "workflows.md", "| Team | Planifié |", "| Team | Prêt |")
    with pytest.raises(ParamsError, match="Team.*'Prêt'.*twice"):
        model.load_all(params_copy)


def test_unknown_workflow_name_is_refused(params_copy):
    edit(params_copy, "workflows.md", "| Team | Nouveau | Backlog |", "| Equipe | Nouveau | Backlog |")
    with pytest.raises(ParamsError, match="Workflow 'Equipe'"):
        model.load_all(params_copy)


def test_transition_to_an_unknown_status_is_refused(params_copy):
    edit(params_copy, "transitions.md", "| Team | Nouveau | En analyse |", "| Team | Nouveau | En analyze |")
    with pytest.raises(ParamsError, match=r"Transitions_from_user row 1.*'En analyze'.*Team"):
        model.load_all(params_copy)


def test_duplicate_transition_is_refused(params_copy):
    edit(params_copy, "transitions.md", "| Team | Prêt | En analyse |", "| Team | Nouveau | En analyse |")
    with pytest.raises(ParamsError, match="twice"):
        model.load_all(params_copy)


def test_wrong_header_is_refused(params_copy):
    edit(params_copy, "workflows.md", "| Workflow | Status |", "| Flow | Status |")
    with pytest.raises(ParamsError, match="workflows.md.*header"):
        model.load_all(params_copy)


def test_missing_file_is_refused_with_its_name(params_copy):
    (params_copy / "transitions.md").unlink()
    with pytest.raises(ParamsError, match="transitions.md"):
        model.load_all(params_copy)


def test_a_file_without_a_table_is_refused(params_copy):
    (params_copy / "workflows.md").write_text("# nothing here\n", encoding="utf-8")
    with pytest.raises(ParamsError, match="workflows.md: no table found"):
        model.load_all(params_copy)


def test_an_empty_status_is_refused(params_copy):
    edit(params_copy, "workflows.md", "| Team | Prêt | Wait |", "| Team |  | Wait |")
    with pytest.raises(ParamsError) as err:
        model.load_all(params_copy)
    assert "Workflows_from_user row 3: Status is empty" in str(err.value)


def test_transition_with_an_unknown_workflow_is_refused(params_copy):
    edit(params_copy, "transitions.md", "| Team | Nouveau | En analyse |", "| Equipe | Nouveau | En analyse |")
    with pytest.raises(ParamsError, match="Transitions_from_user row 1: Workflow 'Equipe'"):
        model.load_all(params_copy)


# --- no sheet Projects (AL, 2026-12-06): the Filter of Config is the whole JQL ---------------------------------------------------

def test_there_is_no_sheet_projects_and_the_filter_is_mandatory_and_typed_at_the_client():
    assert "Projects" not in [spec.name for spec in model.SPECS] and not hasattr(model, "project_keys")
    config = {row[0]: row for row in sheet(model.load_all(), "Config").rows}
    assert config["Filter"][1] is None and config["Filter"][3] == "True" and "Filter" in model.TYPED_AT_CLIENT
    assert config["Filter"][2] == "project in (ABC, DEF) AND updated >= -90d"


# --- Config: the connection parameters, proxy included, live in the workbook ------------------------

def test_config_has_the_connection_and_proxy_parameters_with_safe_defaults():
    config = {row[0]: row[1] for row in sheet(model.load_all(), "Config").rows}
    assert list(config) == list(model.CONFIG_PARAMETERS)
    assert config["ProxyWindowsAuth"] == "Yes" and config["TimeoutSeconds"] == "60" and config["MaxRetries"] == "4"
    for client_value in ("BaseUrl", "Email", "ApiToken", "Filter", "WorkTypeField", "ProxyServer", "ProxyBypass",
                         "StoryPointsField", "BusinessValueField", "PIField", "TeamField", "SprintField",
                         "TargetStartField", "TargetEndField"):
        assert config[client_value] is None, f"{client_value} must stay empty in the repo"


def test_data_check_parameters_have_defaults_and_are_checked(params_copy):
    config = {row[0]: row[1] for row in sheet(model.load_all(), "Config").rows}
    assert (config["PointsRequiredTypes"], config["BlocksLinkType"], config["FillRateThreshold"]) == ("Story", "Blocks", "90")
    types = sheet(model.load_all(), "IssueTypes")                     # AL, 2026-12-07: the roles replace FeatureTypes and SubTaskTypes
    assert "FeatureTypes" not in config and types.rows == (("Feature", "Feature"), ("Sub-task", "Sub-task"))
    edit(params_copy, "config.md", "| FillRateThreshold | 90 |", "| FillRateThreshold | 120 |")
    with pytest.raises(ParamsError, match="FillRateThreshold must be a whole number between 0 and 100"):
        model.load_all(params_copy)


def test_pis_are_empty_in_the_repo_and_never_refused(params_copy):
    """AL, 2026-12-06: nothing about the PIs stops a button, so the sheet PIs has no rule that refuses a row: a row is left out of the metrics
    (read_pis) and the health field "PIs left out" says why."""
    pis = sheet(model.load_all(), "PIs")
    assert pis.header == model.PI_COLUMNS == ("PI", "Start", "End") and pis.rows == ()
    path = params_copy / "pis.md"
    rows = ["| PI#01-2026 | 2026-01-05 | 2026-03-30 |", "| PI#01-2026 | 2026-04-01 | tomorrow |", "| PI#02-2026 | 2026-06-01 | 2026-05-01 |",
            "| PI#11-2027 |  |  |"]
    path.write_text(path.read_text(encoding="utf-8") + "".join(row + chr(10) for row in rows), encoding="utf-8")
    assert len(sheet(model.load_all(params_copy), "PIs").rows) == 4


@pytest.mark.parametrize("start, end, why", [
    ("2026-10-05", "2027-02-08", ""),
    ("2026-10-05T00:00:00", "2027-02-08 00:00", ""),                     # a time of midnight is a whole day
    (None, None, "no dates"), (" ", "", "no dates"),
    ("05/10/2026", "08/02/2027", "not a date such as 2026-10-05"),       # a French date pasted as text
    ("2026-10-05", "soon", "not a date such as 2026-10-05"),
    ("2026-10-05", None, "one date only"), (None, "2027-02-08", "one date only"),
    ("2126-10-05", "2127-02-08", "outside 2000 to 2099"), ("1999-10-05", "2027-02-08", "outside 2000 to 2099"),
    ("2026-10-05 08:00", "2027-02-08", "a time of day"),
    ("2027-02-08", "2026-10-05", "End not after Start"), ("2026-10-05", "2026-10-05", "End not after Start"),
])
def test_why_a_pi_row_is_left_out(start, end, why):
    assert model.pi_problem(start, end) == why


def test_the_vba_says_the_same_reasons_as_python():
    import re
    from jira2dashboard.paths import VBA_DIR
    text = (VBA_DIR / "modFlowBuild.bas").read_text(encoding="ascii")
    vba = dict(re.findall(r'Private Const (PI_[A-Z_]+) As String = "([^"]*)"', text))
    assert vba == {name: getattr(model, name) for name in ("PI_NO_DATES", "PI_NOT_A_DATE", "PI_ONE_DATE", "PI_OUT_OF_RANGE", "PI_TIME",
                                                           "PI_REVERSED", "PI_TWICE")}


def test_the_pis_read_are_those_of_good_dates_and_the_others_are_left_out_with_why_in_the_order_of_the_sheet():
    import datetime as dt
    rows = (("PI#01-2026", "2026-01-05", "2026-03-30"), ("pi#01-2026", "2026-04-01", "2026-06-01"),      # the same name, case ignored (MATCH)
            ("PI#02-2026", "2026-06-01", "2026-05-01"), (None, "2026-06-01", "2026-09-01"), ("  ", None, None),   # no name: not read
            ("PI#11-2027", None, None), (" PI#03-2026 ", "2026-06-01", "2026-09-01"))
    dated, left_out = model.read_pis(rows)
    assert dated == {"PI#01-2026": (dt.datetime(2026, 1, 5), dt.datetime(2026, 3, 30)), "PI#03-2026": (dt.datetime(2026, 6, 1), dt.datetime(2026, 9, 1))}
    assert left_out == (("pi#01-2026", "listed twice"), ("PI#02-2026", "End not after Start"), ("PI#11-2027", "no dates"))
    assert model.read_pis(()) == ({}, ())


def test_flow_parameters_default_to_mode_a_and_no_fixed_as_of_date():
    config = {row[0]: row[1] for row in sheet(model.load_all(), "Config").rows}
    assert config["FlowLoadMode"] == "A" and config["AsOf"] is None


def test_log_level_defaults_to_steps():
    config = {row[0]: row[1] for row in sheet(model.load_all(), "Config").rows}
    assert config["LogLevel"] == "Steps"


def test_log_level_must_be_steps_or_errors(params_copy):
    edit(params_copy, "config.md", "| LogLevel | Steps |", "| LogLevel | Debug |")
    with pytest.raises(ParamsError) as err:
        model.load_all(params_copy)
    assert "LogLevel must be Steps or Errors" in str(err.value)


def test_flow_load_mode_and_as_of_are_checked(params_copy):
    edit(params_copy, "config.md", "| FlowLoadMode | A |", "| FlowLoadMode | C |")
    edit(params_copy, "config.md", "| AsOf |  |", "| AsOf | tomorrow |")
    with pytest.raises(ParamsError) as err:
        model.load_all(params_copy)
    assert "FlowLoadMode must be A or B" in str(err.value) and "AsOf must be a UTC date" in str(err.value)


@pytest.mark.parametrize("moment", ["2026-11-03", "2026-11-03 18:00", "2026-11-03T18:00:00"])
def test_as_of_accepts_a_date_or_a_date_and_time(params_copy, moment):
    edit(params_copy, "config.md", "| AsOf |  |", f"| AsOf | {moment} |")
    config = {row[0]: row[1] for row in sheet(model.load_all(params_copy), "Config").rows}
    assert config["AsOf"] == moment


def test_a_moment_may_end_with_z_but_an_offset_is_refused():
    assert model._parse_moment("2026-11-03T18:00:00Z") == model._parse_moment("2026-11-03 18:00:00")
    assert model._parse_moment("2026-11-03T18:00:00+01:00") is None and model._parse_moment("2026-11-03T18:00:00.000Z") is None


def test_an_api_token_in_the_repo_is_refused(params_copy):
    edit(params_copy, "config.md", "| ApiToken |  |", "| ApiToken | abc123 |")
    with pytest.raises(ParamsError, match="ApiToken must stay empty"):
        model.load_all(params_copy)


def test_config_values_are_checked(params_copy):
    edit(params_copy, "config.md", "| ProxyWindowsAuth | Yes |", "| ProxyWindowsAuth | Maybe |")
    edit(params_copy, "config.md", "| TimeoutSeconds | 60 |", "| TimeoutSeconds | soon |")
    edit(params_copy, "config.md", "| BaseUrl |  |", "| BaseUrl | digitalplatform |")
    with pytest.raises(ParamsError) as err:
        model.load_all(params_copy)
    text = str(err.value)
    assert "ProxyWindowsAuth must be Yes or No" in text and "TimeoutSeconds must be a whole number" in text
    assert "BaseUrl must start with http" in text


def test_config_parameter_names_are_checked(params_copy):
    edit(params_copy, "config.md", "| ProxyBypass |", "| ProxyBypas |")
    with pytest.raises(ParamsError) as err:
        model.load_all(params_copy)
    assert "unknown parameter 'ProxyBypas'" in str(err.value) and "'ProxyBypass' is missing" in str(err.value)


def test_all_problems_are_reported_together(params_copy):
    edit(params_copy, "workflows.md", "| Team | En analyse | Active |", "| Team | En analyse | Actif |")
    edit(params_copy, "transitions.md", "| Team | Nouveau | En analyse |", "| Team | Nouveau | En analyze |")
    with pytest.raises(ParamsError) as err:
        model.load_all(params_copy)
    assert "Actif" in str(err.value) and "En analyze" in str(err.value)


# --- Config: an example of each value, next to it ----------------------------------------------------

def test_config_shows_an_example_next_to_each_value():
    config = sheet(model.load_all(), "Config")
    assert config.header == ("Parameter", "Value", "Example", "Mandatory", "Description")
    examples = {row[0]: row[2] for row in config.rows}
    assert [name for name, example in examples.items() if not example] == []
    assert examples["BaseUrl"].startswith("https://") and examples["AsOf"] == "2026-11-03 18:00"


def test_an_empty_example_is_refused(params_copy):
    edit(params_copy, "config.md", "| Filter |  | project in (ABC, DEF) AND updated >= -90d |", "| Filter |  |  |")
    with pytest.raises(ParamsError, match="Config_from_user: give Filter an example"):
        model.load_all(params_copy)


def test_open_log_on_error_defaults_to_yes_and_must_be_yes_or_no(params_copy):
    config = {row[0]: row[1] for row in sheet(model.load_all(), "Config").rows}
    assert config["OpenLogOnError"] == "Yes"
    edit(params_copy, "config.md", "| OpenLogOnError | Yes |", "| OpenLogOnError | Maybe |")
    with pytest.raises(ParamsError) as err:
        model.load_all(params_copy)
    assert "OpenLogOnError must be Yes or No" in str(err.value)


# --- the sheet Workflows holds exceptions to what Jira says (AL, 2026-11-18) ---------------------------------------------------


def _feature_only(workflows):
    return model.ParamSheet("Workflows", ("Workflow", "Status", "Category", "IsStart", "IsEnd", "IsFree"),
                            tuple(r for r in workflows.rows if r[0] == "Feature"))



def test_the_sheet_workflows_may_be_empty_and_a_row_may_leave_any_cell_empty():
    """Exceptions only: no workflow needs a status, a start or an end here; an empty cell takes Jira's value, an empty Workflow touches both."""
    header = ("Workflow", "Status", "Category", "IsStart", "IsEnd", "IsFree")
    assert model.shape_problems({"Workflows": model.ParamSheet("Workflows", header, ())}) == []
    rows = (("Team", "Attente", "Wait", None, None, None), (None, "Annule", "Removed", None, None, None), ("Feature", "Analyse", None, 1, None, None))
    assert model.shape_problems({"Workflows": model.ParamSheet("Workflows", header, rows)}) == []


def test_an_exception_is_still_checked_when_it_is_given():
    header = ("Workflow", "Status", "Category", "IsEnd", "IsFree")
    rows = (("Equipe", "A", None, None, None), (None, "", None, None, None), (None, "C", "Actif", None, None),
            (None, "D", None, 2, None), (None, "E", None, None, None), (None, "e ", None, None, None))
    assert model.shape_problems({"Workflows": model.ParamSheet("Workflows", header, rows)}) == [
        "Workflows_from_user row 1: Workflow 'Equipe' is not one of Team, Feature (or empty: both)", "Workflows_from_user row 2: Status is empty",
        "Workflows_from_user row 3: Category 'Actif' is not one of Active, Wait, Done, Removed, Backlog, Unclassified (or empty: Jira's)",
        "Workflows_from_user row 4: IsEnd must be 0, 1 or empty, got 2", "Workflows_from_user: workflow None lists status 'E' twice"]


# --- IssueTypes: the role of each issue type (AL, 2026-12-07) ---------------------------------------------------------------------------

def test_the_types_of_a_role_are_read_as_excel_compares_the_role_in_the_order_of_the_sheet():
    types = model.ParamSheet("IssueTypes", ("IssueType", "Role"), (("Fonctionnalité", " feature\xa0"), ("Story", "Team"), ("Epic", "FEATURE"),
                                                                   (" Epic ", "Feature"), ("Sous-tâche", "Sub-task"), (None, "Feature")))
    assert model.types_of_role(types, "Feature") == ("Fonctionnalité", "Epic")
    assert model.types_of_role(types, "Sub-task") == ("Sous-tâche",)
    assert model.types_of_role(None, "Feature") == () and model.types_of_role(model.ParamSheet("IssueTypes", ("A",), ()), "Feature") == ()


def test_issue_types_with_a_role_out_of_the_list_or_twice_are_refused(params_copy):
    edit(params_copy, "issuetypes.md", "| Sub-task | Sub-task |", "| Sub-task | Subtask |\n| feature |  |\n|  | Team |\n| Bug, Task | Team |")
    with pytest.raises(ParamsError) as err:
        model.load_all(params_copy)
    assert str(err.value).splitlines() == [
        "IssueTypes_from_user row 2: Role 'Subtask' is not one of Feature, Team, Sub-task (or empty)",
        "IssueTypes_from_user row 4: IssueType is empty",
        "IssueTypes_from_user row 5: IssueType 'Bug, Task' holds a comma (the lists of types are joined by commas)",
        "IssueTypes_from_user: issue type 'feature' listed twice"]
