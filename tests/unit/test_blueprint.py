"""The plan written into the workbook (FlowFormulas, ChartSpec), without Excel."""
import re

from jira2dashboard.flow import blueprint as B
from jira2dashboard.flow import dashboard_spec as D
from jira2dashboard.flow import formulas as F


def test_every_table_column_of_the_formulas_is_in_the_plan_in_order():
    rows = B.formula_rows()
    for table, columns in F.TABLES.items():
        assert [c for t, c, _f in rows if t == table] == list(columns), table


def test_values_columns_come_first_and_formula_columns_after():
    """modFlowBuild counts the raw columns as the columns without formula: they must be the first ones."""
    for table in ("Issues", "StatusIntervals", "ItemFlow", "DailyLoad", "Metrics"):
        flags = [bool(f) for t, _c, f in B.formula_rows() if t == table]
        assert flags == sorted(flags), table                      # False... then True...
    assert not any(f for t, _c, f in B.formula_rows() if t == "Issues")
    assert all(f for t, _c, f in B.formula_rows() if t == "ItemFlow")


def test_the_control_cells_are_named_as_the_formulas_expect():
    names = [c for t, c, _f in B.formula_rows() if t == "Controls"]
    assert tuple(names) == B.CONTROL_NAMES
    uses = set(re.findall(r"\b(AsOfUtc|cfg_\w+)\b", " ".join(f for _t, _c, f in B.formula_rows())))
    assert uses == set(B.CONTROL_NAMES)


def test_a_formula_fits_in_a_cell():
    assert max(len(f) for _t, _c, f in B.formula_rows()) < 32000
    assert max(len(r[5]) for r in B.chart_rows()) < 32000


# The Excel functions the formulas may use (2026-11-24). Every test runs on a current Microsoft 365, so none can see a function the client's Excel
# lacks: there, the IFERROR around it hides a #NAME? (an empty list, a control to REVIEW). TEXTSPLIT (Excel for Microsoft 365 or Excel 2024, not
# Excel 2021; since 2026-11-04, in the lists of FeatureTypes) is the newest one: modFlowBuild.RequireDynamicArrays stops a build on an Excel without
# it (error 708); the client's version is to confirm. A new function goes here on
# purpose, after checking which Excel has it (the 4th list of MetricItems was rewritten with INDEX and CHOOSE instead of TOCOL, HSTACK, CHOOSEROWS).
ALLOWED_FUNCTIONS = {
    "ABS", "AND", "AVERAGEIFS", "CHAR", "CHOOSE", "CLEAN", "COLUMNS", "COUNT", "COUNTA", "COUNTIF", "COUNTIFS", "DATEVALUE", "EXACT", "FILTER", "FIND", "IF",
    "IFERROR", "INDEX", "INT", "ISNA", "ISNUMBER", "LEFT", "LEN", "LET", "MATCH", "MAX", "MAXIFS", "MEDIAN", "MID", "MIN", "MINIFS", "MMULT", "MOD", "NA", "NOT", "OR",
    "PERCENTILE.INC", "REPT", "ROUND", "ROW", "ROWS", "SEQUENCE", "SORT", "SORTBY", "SUBSTITUTE", "SUM", "SUMIFS", "SUMPRODUCT", "TEXTJOIN", "TEXTSPLIT",
    "TIMEVALUE", "TRANSPOSE", "TRIM", "UNIQUE", "UPPER", "VALUE", "XLOOKUP"}


def test_the_formulas_use_only_the_excel_functions_allowed():
    texts = [f for _t, _c, f in B.formula_rows()] + [str(r[i]) for r in B.chart_rows() for i in (5, 6, 16)]   # points, notes, band names
    used = {name for text in texts for name in re.findall(r"\b([A-Z][A-Z0-9.]*)\(", text)}
    assert used - ALLOWED_FUNCTIONS == set(), sorted(used - ALLOWED_FUNCTIONS)


def test_one_chart_row_per_chart_with_the_tokens_the_vba_replaces():
    rows = B.chart_rows()
    assert [r[0] for r in rows] == [c.name for c in D.CHARTS] and D.CHARTS[-1].axis == D.DAY_AXIS   # the Cumulative Flow stays last
    assert [r[13] for r in rows] == [D.CHARTS_SHEET] * 8                                             # one sheet of charts (AL, 2026-12-06)
    for name, title, kind, axis, series, point, note, row, column, height, width, day_or_pi, band, sheet, labels, bins, header in rows:
        assert "{axis}" in point and ("{range}" in note) == (day_or_pi != D.BIN_AXIS)
        assert bool(bins) == (day_or_pi == D.BIN_AXIS) and bool(header) == (day_or_pi == D.DAY_AXIS), name
        if day_or_pi == D.DAY_AXIS:                   # the Cumulative Flow: Done, the bands named by a formula on the selector, Backlog
            assert series == "Done,{bands},Backlog" and "{series}" in point and "{name}" in point and note == D.cfd_note(), name
            assert all(token in header for token in ("{k}", "{teams}", "{statuses}")), name
        elif day_or_pi == D.BIN_AXIS:                   # one fixed series (the Features), its own note: the average Flow Time
            assert series == D.FEATURES and "{series}" not in point and "{name}" not in point and bins == "5;120", name
            assert note == D.histogram_note()
        elif series == D.STATUSES_TOKEN:                       # one series per status, read from the sheet Workflows at the build
            assert day_or_pi == D.PI_AXIS and "{name}" in point and "{series}" not in point, name
        elif day_or_pi == D.PI_AXIS:                  # one fixed series (ART), its point names neither
            assert series == "ART" and "{series}" not in point and "{name}" not in point, name
        else:
            assert ("{series}" in point) == bool(series) and ("{name}" in point) == (not series), name
        assert kind in (D.XL_COLUMN_CLUSTERED, D.XL_LINE_MARKERS, D.XL_COLUMN_STACKED_100, D.XL_AREA_STACKED)
        assert day_or_pi in (D.PERIOD_AXIS, D.DAY_AXIS, D.PI_AXIS, D.BIN_AXIS)
        assert row >= 4 and column >= 1 and height > 0 and width > 0
    assert len(B.CHARTS_HEADER) == len(rows[0]) and B.CHARTS_HEADER[-3:] == ("Labels", "Bins", "Header")


def test_the_dashboard_settings_are_in_the_plan():
    settings = {c: f for t, c, f in B.formula_rows() if t == "Dashboard"}
    assert settings == {"ProgramTeam": "ART", "AllTeams": D.ALL_TEAMS, "SelectorCell": D.SELECTOR_CELL, "NoPI": D.NO_PI}


def test_teams_are_art_then_the_projects_of_the_other_tickets_each_once_in_binary_order():
    """AL, 2026-12-06 (no sheet Projects): the Features make the ART, any other ticket the team of its project (modFlowBuild.TeamNames)."""
    tickets = [("TTT", "Feature"), ("bbb", "Story"), ("AAA", "Story"), ("TTT", "Sub-task"), ("AAA", "Bug"), ("CCC", "Feature"), (" ", "Story")]
    assert B.team_names(tickets, frozenset({"Feature"})) == ["ART", "AAA", "TTT", "bbb"]    # capitals before lower case, as Python sorted
    assert B.team_names([], frozenset({"Feature"})) == ["ART"]                               # the ART always has its row


def test_only_the_velocity_chart_asks_for_labels_and_counts_zeros_in_its_note():
    rows = {r[0]: r for r in B.chart_rows()}
    assert [name for name, r in rows.items() if r[14] == "yes"] == ["velocity"]            # text "yes", never a Boolean
    assert "COUNTIF(" in rows["velocity"][6] and "points are 0" in rows["velocity"][6]
    assert all("COUNTIF(" not in r[6] for name, r in rows.items() if name != "velocity")


def test_the_charts_of_the_flow_figures_say_why_a_pi_has_a_gap():
    rows = {r[0]: r for r in B.chart_rows()}
    assert "no item was done in these PIs" in rows["flow_efficiency"][6]


def test_the_labels_of_the_dates_of_the_parameters_in_force_are_the_ones_that_modflowbuild_formats():
    """modFlowBuild.BuildReconciliation gives the date format to the rows whose label holds "PI start", "PI end" or "AsOf": a renamed label would
    lose it."""
    dated = {name for name, formula in F.PARAMETERS_IN_FORCE if "PIStart" in formula or "PIEnd" in formula or "AsOfUtc" in formula}
    assert dated == {"First PI start", "Last PI end (excluded)", "AsOf (UTC)"}
    assert all(any(mark in name for mark in ("PI start", "PI end", "AsOf")) for name in dated)
    assert not any(mark in name for name, _ in F.PARAMETERS_IN_FORCE if name not in dated for mark in ("PI start", "PI end", "AsOf"))
