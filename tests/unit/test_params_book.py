"""The parameters of a filled workbook, read as a file by the Python extraction (no Excel)."""
import datetime as dt

import pytest

from jira2dashboard import mock_workbook as M
from jira2dashboard.flow.checks import CHECKS
from jira2dashboard.flow.model import ACTIVE
from jira2dashboard.mockjira.generator import AS_OF
from jira2dashboard.mockjira.server import MOCK_EMAIL, MOCK_TOKEN
from jira2dashboard.params.model import ParamsError, load_all
from jira2dashboard.standalone import params_book as P
from jira2dashboard import sheet_names as S
from jira2dashboard.standalone.xlsx_write import Sheet, write_xlsx

URL = "http://127.0.0.1:8099"


def book(tmp_path, values=None, change=None):
    """A parameters workbook of the fake Jira; `change(sheets)` edits the sheets before they are written."""
    sheets = M.params_book(URL, values)
    if change:
        change(sheets)
    return write_xlsx(tmp_path / "params.xlsx", sheets)


def named(sheets, name):
    return next(s for s in sheets if S.logical(s.name) == name)


def replace(sheets, name, new):
    index = next(n for n, s in enumerate(sheets) if S.logical(s.name) == name)
    sheets[index] = new


def test_the_sheets_come_back_in_the_form_of_the_md_files(tmp_path):
    sheets = P.read_params(book(tmp_path))
    assert [s.name for s in sheets] == list(P.SHEETS)
    config = {row[0]: row[1] for row in named(sheets, "Config").rows}
    assert (config["BaseUrl"], config["Email"], config["ApiToken"], config["AsOf"]) == (
        URL, MOCK_EMAIL, MOCK_TOKEN, "2026-11-03 18:00")
    assert named(sheets, "PIs").rows == (("PI#01-2026", "2026-06-01", "2026-08-31"), ("PI#02-2026", "2026-08-31", "2026-12-31"))   # serials
    md = {s.name: s for s in load_all()}
    assert config["Filter"] == "project in (TTT, AAA, EEE, FFFF, TTTT, SSSS, SSS, TETET, CCCC)"     # what the fake Jira holds
    for name in ("Workflows", "Transitions"):
        assert named(sheets, name).rows == md[name].rows, name


def test_the_settings_of_a_run(tmp_path):
    settings = P.run_settings(P.read_params(book(tmp_path)))
    c = settings.connection
    assert (c.base_url, c.email, c.token, c.proxy_server, c.windows_auth, c.timeout_s, c.max_retries) == (
        URL, MOCK_EMAIL, MOCK_TOKEN, "", True, 60, 4)
    assert settings.as_of == AS_OF and settings.mode == "A" and settings.periods == M.PIS
    assert settings.fields["StoryPointsField"] == "customfield_10016" and settings.blocks_link_type == "Blocks"
    assert settings.rules.rule("Team", "En analyse").category == ACTIVE
    assert settings.checks.ready(next(c for c in CHECKS if c.id == "DC18"))
    assert settings.filter == "project in (TTT, AAA, EEE, FFFF, TTTT, SSSS, SSS, TETET, CCCC)"


def test_an_empty_mandatory_value_stops_with_the_message_of_the_vba(tmp_path):
    sheets = P.read_params(book(tmp_path, {"Email": "", "FlowLoadMode": ""}))
    with pytest.raises(ParamsError, match=r"^Fill these values of the sheet Config_from_user first \(Mandatory = True\): "
                                          r"Email, FlowLoadMode$"):
        P.run_settings(sheets)


def test_an_empty_as_of_is_left_to_the_run_the_clock_of_jira_or_the_moment_kept(tmp_path):
    """AL, 2026-11-29: AsOf empty = the clock of Jira at the extraction, kept in the workbook (J2D_AsOfUsed) for compute."""
    settings = P.run_settings(P.read_params(book(tmp_path, {"AsOf": ""})))
    assert settings.as_of is None
    assert P.run_settings(P.read_params(book(tmp_path, {"AsOf": ""})), kept="2026-11-03 18:00:00").as_of == AS_OF
    assert P.run_settings(P.read_params(book(tmp_path)), kept="2027-01-01 00:00:00").as_of == AS_OF     # a typed AsOf wins
    assert P.moment_text(dt.datetime(2026, 11, 3, 18, 0, 5)) == "2026-11-03 18:00:05"


def test_a_workbook_built_before_the_columns_example_and_mandatory_is_read(tmp_path):
    def old(sheets):
        config = named(sheets, "Config")
        keep = [config.header.index(c) for c in ("Parameter", "Value", "Description")]
        replace(sheets, "Config", Sheet(S.of("Config"), tuple(config.header[i] for i in keep),
                                        [tuple(row[i] for i in keep) for row in config.rows]))
    sheets = P.read_params(book(tmp_path, change=old))
    config = named(sheets, "Config")
    assert config.header == ("Parameter", "Value", "Example", "Mandatory", "Description")
    assert P.missing_mandatory(config) == [] and P.run_settings(sheets).as_of == AS_OF


def test_a_flag_typed_as_text_boolean_or_decimal_stays_a_number(tmp_path):
    def typed(sheets):
        workflows = named(sheets, "Workflows")
        rows = [list(r) for r in workflows.rows]
        rows[0][3], rows[1][3], rows[2][3] = "0", False, 0.0          # Nouveau, En analyse (the start), Prêt: IsStart
        rows[1][3] = True
        replace(sheets, "Workflows", Sheet(S.of("Workflows"), workflows.header, [tuple(r) for r in rows]))
    sheets = P.read_params(book(tmp_path, change=typed))
    rows = named(sheets, "Workflows").rows
    assert (rows[0][3], rows[1][3], rows[2][3]) == (0, 1, 0)
    rules = P.run_settings(sheets).rules
    assert not rules.rule("Team", "Nouveau").is_start and rules.rule("Team", "En analyse").is_start


def test_as_of_typed_as_a_date_in_excel_is_read(tmp_path):
    sheets = P.read_params(book(tmp_path, {"AsOf": dt.datetime(2026, 11, 3, 18, 0)}))
    assert P.run_settings(sheets).as_of == dt.datetime(2026, 11, 3, 18, 0)


def test_the_defaults_and_the_readings_of_the_vba(tmp_path):
    def connection(values):
        return P.run_settings(P.read_params(book(tmp_path, values))).connection
    c = connection({"TimeoutSeconds": "", "MaxRetries": "", "ProxyWindowsAuth": ""})
    assert (c.timeout_s, c.max_retries, c.windows_auth) == (60, 4, True)
    c = connection({"TimeoutSeconds": "0", "MaxRetries": "-2", "ProxyWindowsAuth": "oui"})
    assert (c.timeout_s, c.max_retries, c.windows_auth) == (60, 0, True)
    c = connection({"TimeoutSeconds": 30, "MaxRetries": "abc", "ProxyWindowsAuth": "No"})
    assert (c.timeout_s, c.max_retries, c.windows_auth) == (30, 0, False)
    assert P.run_settings(P.read_params(book(tmp_path, {"FlowLoadMode": " b "}))).mode == "B"


@pytest.mark.parametrize("values, message", [
    ({"FlowLoadMode": "C"}, "FlowLoadMode must be A or B"),
    ({"FillRateThreshold": "120"}, "FillRateThreshold must be a whole number between 0 and 100"),
    ({"AsOf": "3 novembre"}, "AsOf must be a UTC date"),
    ({"BaseUrl": "https://me:tok@site.atlassian.net"}, "must not contain a user name"),
])
def test_a_config_value_the_vba_could_not_use_is_refused(tmp_path, values, message):
    with pytest.raises(ParamsError, match=message):
        P.read_params(book(tmp_path, values))


def test_the_rules_of_the_md_files_apply_to_the_sheets(tmp_path):
    def wrong(sheets):
        workflows = named(sheets, "Workflows")
        rows = [list(r) for r in workflows.rows]
        rows[1][2] = "Actif"
        replace(sheets, "Workflows", Sheet(S.of("Workflows"), workflows.header, [tuple(r) for r in rows]))
    with pytest.raises(ParamsError, match=r"Workflows_from_user row 2: Category 'Actif'"):
        P.read_params(book(tmp_path, change=wrong))


def test_a_missing_sheet_or_column_is_named(tmp_path):
    def broken(sheets):
        sheets.remove(named(sheets, "PIs"))
        transitions = named(sheets, "Transitions")
        replace(sheets, "Transitions", Sheet(S.of("Transitions"), ("Workflow", "To"), [(r[0], r[2]) for r in transitions.rows]))
    with pytest.raises(ParamsError) as error:
        P.read_params(book(tmp_path, change=broken))
    assert "The workbook has no sheet PIs" in str(error.value)
    assert "Sheet Transitions_from_user: no column From in its first row" in str(error.value)


def test_nothing_about_the_pis_stops_the_run(tmp_path):
    """AL, 2026-12-06: an empty sheet PIs, a PI whose dates cannot be read or a wrong first row: the run goes on, with no period (every figure
    per PI is a gap) or without the PI left out; the health fields say it."""
    def sheet_of(rows, header=("PI", "Start", "End")):
        return lambda sheets: replace(sheets, "PIs", Sheet(S.of("PIs"), header, rows))
    empty = P.run_settings(P.read_params(book(tmp_path, change=sheet_of([]))))
    assert (empty.periods, empty.checks.pis, empty.checks.left_out_pis) == ([], {}, ())
    typo = P.run_settings(P.read_params(book(tmp_path, change=sheet_of([("PI-1", "05/10/2026", "2027-02-08"), ("PI-2", "2026-10-05", "2027-02-08")]))))
    assert [p.name for p in typo.periods] == ["PI-2"] and typo.checks.left_out_pis == (("PI-1", "not a date such as 2026-10-05"),)
    header = P.run_settings(P.read_params(book(tmp_path, change=sheet_of([("PI-2", "2026-10-05", "2027-02-08")], ("Name", "Start", "End")))))
    assert header.periods == [] and header.checks.pis_header == ("Name", "Start", "End")


def test_a_cell_is_read_like_a_pasted_value():
    assert [P.text(v) for v in (None, "", "  x\t\r\n", True, False, 60.0, 2.5, 7)] == [
        None, None, "x", "True", "False", "60", "2.5", "7"]
    assert P.serial_to_iso(46329.75) == "2026-11-03 18:00:00" and P.serial_to_iso(46174) == "2026-06-01"


def test_dates_of_pis_that_end_with_z_are_read_as_naive_utc():
    """The check accepts a final Z (as the VBA): the run must read it as the check does, never as an aware datetime (a TypeError later)."""
    from jira2dashboard.flow.checks import CheckSettings
    from jira2dashboard.params.model import ParamSheet
    filled = [s if s.name != "PIs" else ParamSheet(s.name, s.header, (("PI#01-2026", "2026-10-05Z", "2026-12-01T00:00:00Z"),)) for s in load_all()]
    pis = CheckSettings.from_params(filled).pis
    assert pis == {"PI#01-2026": (dt.datetime(2026, 10, 5), dt.datetime(2026, 12, 1))} and pis["PI#01-2026"][0].tzinfo is None


def test_a_pi_that_ends_with_z_is_read_by_the_run_as_naive_utc(tmp_path):
    def change(sheets):
        pis = named(sheets, "PIs")
        replace(sheets, "PIs", Sheet(pis.name, pis.header, [("PI-1", "2026-10-05T00:00:00Z", "2026-10-19Z")]))
    settings = P.run_settings(P.read_params(book(tmp_path, change=change)))
    assert [(i.start, i.end) for i in settings.periods] == [(dt.datetime(2026, 10, 5), dt.datetime(2026, 10, 19))]
    assert settings.periods[0].start.tzinfo is None


def test_a_number_that_is_no_date_from_2000_to_2099_stays_a_number_for_the_checks():
    """20261005 typed for a date was the year 57 000 (OverflowError); 5 was 1900-01-04. The VBA refuses both (errors 701, 604)."""
    assert P.serial_to_iso(20261005) == "20261005" and P.serial_to_iso(5) == "5" and P.serial_to_iso(46300) == "2026-10-05"
    config = next(s for s in load_all() if s.name == "Config")
    value = config.header.index("Value")

    def problems_with(as_of):
        rows = tuple(r[:value] + (as_of,) + r[value + 1:] if r[0] == "AsOf" else r for r in config.rows)
        return P.config_problems(config.__class__(config.name, config.header, rows))
    assert any("AsOf must be a UTC date" in p for p in problems_with("2126-11-03 18:00"))
    assert any("AsOf must be a UTC date" in p for p in problems_with("2026-11-03T18:00:00+01:00"))
    assert not any("AsOf" in p for p in problems_with("2026-11-03T18:00:00Z"))


def test_the_issue_types_are_read_as_the_formula_reads_them_rows_2_to_500_an_error_cell_no_text():
    spec = next(s for s in P.SPECS if s.name == "IssueTypes")
    grid = [["Role", "Comment", "IssueType"], ["Feature", "x", "Epic"], ["Feature", None, "#N/A"], ["#N/A", None, "Story"]]
    grid += [[None, None, None]] * (P.ROLE_ROWS - len(grid)) + [["Feature", None, "Row 501"]]
    problems = []
    sheet = P.sheet_from_grid(spec, grid, problems)
    assert problems == [] and sheet.rows == (("Epic", "Feature"), (None, "Feature"), ("Story", None))
