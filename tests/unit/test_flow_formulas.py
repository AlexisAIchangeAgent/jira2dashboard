"""The text of the Excel formulas, checked without Excel: references resolve, no mapping is written in them."""
import re
import unicodedata

import pytest

from jira2dashboard.flow import formulas as f
from jira2dashboard.flow import metrics, model
from jira2dashboard.mockjira.generator import project_keys
from jira2dashboard.params.model import load_all

OWN_TABLE = {}
for name, text in f.INTERVAL_HELPERS:
    OWN_TABLE[("StatusIntervals", name)] = text
for name, text in f.ITEMFLOW_COLUMNS:
    OWN_TABLE[("ItemFlow", name)] = text
for name, text in f.METRICS_COLUMNS:
    OWN_TABLE[("Metrics", name)] = text
OWN_TABLE[("DailyLoad", "Load")] = f.DAILYLOAD_LOAD

ALL = list(OWN_TABLE.items())
TABLE_REF = re.compile(r"\b(Issues|StatusIntervals|ItemFlow|DailyLoad|Metrics)\[(#Headers|\w+)\]")
ROW_REF = re.compile(r"\[@(\w+)\]")


def ascii_fold(text: str) -> str:
    return unicodedata.normalize("NFKD", text).encode("ascii", "ignore").decode("ascii")


@pytest.mark.parametrize("key,formula", ALL, ids=[f"{t}.{c}" for (t, c), _ in ALL])
def test_every_reference_points_to_an_existing_column(key, formula):
    table, _column = key
    for ref_table, column in TABLE_REF.findall(formula):
        assert column == "#Headers" or column in f.TABLES[ref_table], f"{ref_table}[{column}]"
    for column in ROW_REF.findall(formula):
        assert column in f.TABLES[table], f"[@{column}] in {table}"


@pytest.mark.parametrize("key,formula", ALL, ids=[f"{t}.{c}" for (t, c), _ in ALL])
def test_formulas_are_balanced(key, formula):
    assert formula.startswith("=")
    assert formula.count("(") == formula.count(")")
    assert formula.count('"') % 2 == 0
    assert formula.count("[") == formula.count("]")


def test_a_column_only_uses_columns_computed_before_it_or_raw_data():
    """No formula of ItemFlow reads another ItemFlow column that is defined after it, except through its own row
    (Excel would accept it, but the order of the table then hides the dependencies)."""
    names = [n for n, _ in f.ITEMFLOW_COLUMNS]
    for index, (name, formula) in enumerate(f.ITEMFLOW_COLUMNS):
        for used in ROW_REF.findall(formula):
            assert names.index(used) < index, f"{name} reads [@{used}] defined later"


def test_table_column_names_are_unique():
    for table, columns in f.TABLES.items():
        assert len(columns) == len(set(columns)), table


def test_no_status_name_and_no_mapping_is_written_in_a_formula():
    sheets = {s.name: s for s in load_all()}
    statuses = {ascii_fold(row[1]) for row in sheets["Workflows"].rows}
    team_names = set(project_keys())                                  # the teams are project keys (AL, 2026-12-06)
    for (table, column), formula in ALL + [(("Metrics", "AsOf"), f.AS_OF_CELL), (("Metrics", "Mode"), f.MODE_CELL)]:
        folded = ascii_fold(formula)
        for status in statuses:
            assert f'"{status}"' not in folded, f"{status} in {table}.{column}"
        for team in team_names - {"ART"}:
            assert f'"{team}"' not in formula, f"{team} in {table}.{column}"


def test_the_only_names_used_are_the_control_cells():
    names = {"AsOfUtc", "cfg_FlowLoadMode", "cfg_TransitionsLast", "cfg_FeatureTypes", "cfg_SubTaskTypes"}
    pattern = re.compile(r"\b(AsOfUtc|cfg_\w+)\b")
    used = {m for _k, formula in ALL for m in pattern.findall(formula)}
    assert used == names


def test_the_vocabulary_is_the_one_of_the_python_reference():
    assert f.BUCKETS == metrics.BUCKETS and f.WORK_TYPES == model.WORK_TYPES
    assert f.NOT_COMPUTABLE == model.NOT_COMPUTABLE
    assert set(f.CATEGORIES_IN_PROCESS) == {model.ACTIVE, model.WAIT, model.UNCLASSIFIED}
    assert f.INTERVALS_RAW[:2] == ("Key", "Workflow")


def test_the_metrics_cover_every_metric_and_bucket():
    columns = [n for n, _ in f.METRICS_COLUMNS]
    for expected in ("Velocity", "FlowTimeMedian", "FlowTimeP85", "FlowLoadAverage", "FlowLoadEnd", "FlowEfficiency",
                     "FlowPredictability"):
        assert expected in columns
    for prefix in ("DistDone", "WipCount", "DistWip"):
        assert [c for c in columns if c.startswith(prefix)] == [prefix + b for b in f.BUCKETS]


def test_dates_are_compared_with_a_half_second_margin():
    assert f.HALF in dict(f.ITEMFLOW_COLUMNS)["StartUtc"]
    checked = 0
    for table, formulas in (("ItemFlow", f.ITEMFLOW_COLUMNS), ("Metrics", f.METRICS_COLUMNS),
                            ("StatusIntervals", f.INTERVAL_HELPERS)):
        for name, formula in formulas:
            for bound in re.findall(r'"[<>]=?"&(\([^"]*)', formula):       # every bound built from a date
                assert "0.5/86400" in bound, (table, name, bound)
                checked += 1
    assert checked > 10
    assert all("0.5/86400" in b for b in re.findall(r'"[<>]=?"&(\([^"]*)', f.DAILYLOAD_LOAD))


def test_flow_predictability_is_always_not_computable():
    assert dict(f.METRICS_COLUMNS)["FlowPredictability"] == '=IF(ISNUMBER([@PIStart]),"not computable","not computable")'


CUT_COLUMN = re.compile(r"INDEX\(\w+!\$[A-Z]+:\$[A-Z]+")        # INDEX(Sheet!$A:$A, n) is how a range is cut at its last row
WHOLE_COLUMN = re.compile(r"\w+!\$[A-Z]+:\$[A-Z]+")


def whole_columns(call: str) -> list[str]:
    return WHOLE_COLUMN.findall(CUT_COLUMN.sub("", call))


def _countifs_calls(formula: str):
    for call in re.finditer(r"COUNTIFS?\(", formula):
        depth, i = 1, call.end()
        while depth:
            depth += {"(": 1, ")": -1}.get(formula[i], 0)
            i += 1
        yield formula[call.end():i]


def test_no_countifs_reads_a_whole_column():
    # COUNTIFS scans the 1 048 576 rows of a whole column: 11 s for the 7 284 rows of StatusIntervals.BadMove against a
    # sheet of 27 rows. Cut the range at the last row (refs.bounded); SUMIFS and MATCH stop at the used range, COUNTIFS does not.
    calls = [(key, call) for key, formula in ALL for call in _countifs_calls(formula)]
    assert calls                                                     # the scan finds the calls it forbids on whole columns
    assert [key for key, call in calls if whole_columns(call)] == []


def test_the_scan_sees_a_whole_column_inside_countifs():
    old = "=IF(COUNTIFS(Transitions!$A:$A,[@Workflow])>0,0,1)"
    assert [c for c in _countifs_calls(old) if whole_columns(c)]
    cut = "=IF(COUNTIFS(Transitions!$A$2:INDEX(Transitions!$A:$A,cfg_TransitionsLast),[@Workflow])>0,0,1)"
    assert not [c for c in _countifs_calls(cut) if whole_columns(c)]


def test_the_flags_of_an_interval_are_1_or_0_never_a_sum_of_rules():
    """AL, 2026-11-27: SUMIFS ignores case and ADDS the rules it matches; two spellings of one status gave IsStart 2 at the client, which
    COUNTIFS(IsStart, 1) never counted. The rules hold one row per status key, and the formula keeps 1 or 0 whatever the sheet holds."""
    from jira2dashboard.flow.formulas import INTERVAL_HELPERS
    helpers = dict(INTERVAL_HELPERS)
    for name in ("IsStart", "IsEnd"):
        assert helpers[name].startswith("=IF(SUMIFS(StatusRules_from_excel!") and helpers[name].endswith(")>0,1,0)"), name


def test_an_empty_as_of_falls_back_on_the_moment_the_extraction_kept():
    """AL, 2026-11-29: AsOf empty = the clock of Jira at the extraction, kept in the hidden name J2D_AsOfUsed (ISO text, "" before any
    extraction: #N/A as before). The control cell reads the name only when the cell of Config is empty (a typed AsOf wins)."""
    assert f.AS_OF_USED == "J2D_AsOfUsed"
    assert f.AS_OF_CELL.startswith('=LET(v0,INDEX(Config_from_user!$B:$B,MATCH("AsOf",Config_from_user!$A:$A,0)),v,IF(v0="",J2D_AsOfUsed,v0),')
    assert 'IF(t="",NA(),' in f.AS_OF_CELL


def test_dc18_and_its_ready_read_the_pis_of_good_dates_only_never_the_raw_sheet():
    """AL, 2026-12-06: nothing about the PIs stops a button, so a row whose dates cannot be read reaches the formulas. DC18 reads its window in the
    keys of Metrics (values written by the VBA from the PIs of good dates, as checks.pi_window reads CheckSettings.pis): the raw sheet would judge a
    French 05/10/2026, an End before its Start or 20261005 that the Python reference leaves out."""
    from jira2dashboard.flow import check_formulas as C
    texts = [formula for _name, formula in f.ITEMFLOW_COLUMNS] + [formula for _name, formula in C.DATACHECKS_COLUMNS]
    assert not [t for t in texts if "PIs_from_user" in t]
    assert "MATCH([@PI],Metrics[PI],0)" in C.FLAGS["DC18"] and C.PIS_READY in C.FLAGS["DC18"]
    assert C.PIS_READY in C.DATACHECKS_COLUMNS[0][1]                      # Ready: the same rule
