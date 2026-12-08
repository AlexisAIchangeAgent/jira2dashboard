"""The dashboard description, without Excel: every chart draws an existing column, layouts do not overlap."""
import re

from jira2dashboard.flow import dashboard_spec as d
from jira2dashboard.flow import formulas as f
from jira2dashboard.mockjira.generator import project_keys

METRICS_COLUMNS = set(f.TABLES["Metrics"])


def test_one_chart_per_flow_metric():
    assert [c.name for c in d.CHARTS] == ["velocity", "flow_time_histogram", "flow_efficiency",
                                           "flow_distribution", "flow_predictability", "feature_predictability",
                                           "pi_status_time", "cumulative_flow"]
    assert len({c.name for c in d.CHARTS}) == len(d.CHARTS)


def test_every_chart_draws_a_column_of_the_metrics_table():
    for chart in d.CHARTS:
        if chart.axis == d.DAY_AXIS:                         # the Cumulative Flow reads StatusIntervals
            assert chart.column is None and chart.series == d.CFD_SERIES and chart.chart_type == d.XL_AREA_STACKED
            assert {"EnteredUtc", "LeftEff", "Team", "Status", "Category", "Counted", "FirstStart"} <= set(f.TABLES["StatusIntervals"])
        elif chart.axis == d.BIN_AXIS:                        # the Flow Time histogram reads ItemFlow
            assert chart.column is None and d.series_names(chart) == (d.FEATURES,)
            assert {"Team", "Account", "Excluded", "FlowTimeDays"} <= set(f.TABLES["ItemFlow"])
        elif chart.series == d.STATUS_SERIES:                 # the statuses come from the sheet Workflows, the shares from PIStatusTime
            assert chart.column is None and chart.axis == d.PI_AXIS and d.series_names(chart) is None
            assert {"PI", "Status", "Share"} <= set(f.TABLES["PIStatusTime"]) and chart.chart_type == d.XL_COLUMN_STACKED_100
        elif chart.axis == d.PI_AXIS:
            assert chart.column is None and d.series_names(chart) == ("ART",)
            assert {"IsFeature", "PI", "DoneUtc"} <= set(f.TABLES["ItemFlow"]) and "FeaturePredictability" in f.TABLES["PIMetrics"]
        elif chart.series == d.TEAMS:
            assert chart.column in METRICS_COLUMNS, chart.name
        else:
            assert chart.column is None and d.series_names(chart) == f.BUCKETS
            assert all(f"DistDone{b}" in METRICS_COLUMNS for b in f.BUCKETS)


def test_formulas_only_use_existing_columns_and_are_balanced():
    texts = [d.team_point(c.column, "$A6", "B$5") for c in d.CHARTS if c.column]
    texts += [d.bucket_point(b, "$A6") for b in f.BUCKETS] + [d.pi_point("$A6")]
    texts += [d.cfd_point("$A6", "$C$5", role) for role in (d.DONE_BAND, d.BACKLOG_BAND, d.BANDS_TOKEN)]
    texts += [d.cfd_header("1", "ChartData!$L$2:$L$9", "ChartData!$M$2:$M$9"), d.cfd_note().replace("{range}", "ChartData!$B$6:$J$16")]
    texts.append(d.note_formula("ChartData!$B$6:$J$16", "a reason"))
    for text in texts:
        assert text.startswith("=") and text.count("(") == text.count(")") and text.count('"') % 2 == 0
        for table, column in re.findall(r"\b(\w+)\[(\w+)\]", text):
            assert column in f.TABLES[table], (table, column)


def test_not_computable_becomes_a_gap_not_a_zero():
    assert "NA()" in d.team_point("FlowTimeMedian", "$A6", "B$5")
    assert d.bucket_point("Defect", "$A6").endswith("NA())")


def test_no_team_name_is_written_in_the_formulas():
    names = set(project_keys())                                       # the teams are project keys (AL, 2026-12-06)
    text = d.bucket_point("Feature", "$A6") + d.team_point("Velocity", "$A6", "B$5")
    for name in names - {"ART"}:
        assert f'"{name}"' not in text


def test_predictability_explains_why_it_has_gaps():
    spec = next(c for c in d.CHARTS if c.name == "flow_predictability")
    assert spec.reason and "PI objectives" in spec.reason
    assert "PI objectives" in d.note_formula("A1:B2", spec.reason)


def test_blocks_of_chart_data_do_not_overlap():
    iterations = 11
    tops = [d.block_top(i, iterations) for i in range(len(d.CHARTS))]
    assert tops[0] == 1
    for first, second in zip(tops, tops[1:]):
        assert second - first >= iterations + 3          # title + series names + iterations, and a blank row


def test_charts_on_the_dashboard_do_not_overlap():
    boxes = []
    for i in range(len(d.CHARTS)):
        row, column = d.chart_anchor(i)
        boxes.append((row, row + d.ROWS_PER_CHART, column, column + d.COLUMNS_PER_CHART))
    for i, a in enumerate(boxes):
        for b in boxes[i + 1:]:
            apart = a[1] < b[0] or b[1] < a[0] or a[3] < b[2] or b[3] < a[2]
            assert apart, (a, b)
    assert d.CHART_SPACING > d.ROWS_PER_CHART                # a row for the note under each chart


def test_the_cumulative_flow_is_last_and_has_a_gap_without_a_day_or_after_the_as_of_date():
    """AL, 2026-12-08 (SAFe figure 9). Its block is the longest (one row per day). A point: the intervals of the team of the selector that hold the
    end of the day; a status counts from the first start (Flow Load mode A), its name is an exact text (~ * ? escaped) read in the header cell."""
    cfd = d.CHARTS[-1]
    assert cfd.axis == d.DAY_AXIS and all(c.axis != d.DAY_AXIS for c in d.CHARTS[:-1])
    assert d.series_names(cfd) == ("Done", "{bands}", "Backlog") and d.header_text(cfd) and not d.header_text(d.CHARTS[0])
    band = d.cfd_point("$A6", "$C$5", d.BANDS_TOKEN)
    assert band.startswith('=IF($A6="",NA(),IF(ROUND(($A6+1-AsOfUtc)*86400,0)>0,NA(),LET(t,$A6+1+(0.5/86400),h,$C$5,')
    assert 'StatusIntervals[Status],"="&SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(h,"~","~~"),"*","~*"),"?","~?"),StatusIntervals[Counted],1,' in band
    assert 'StatusIntervals[FirstStart],"<="&t' in band and 'IF(dashTeam="All teams",COUNTIFS(' in band and "StatusIntervals[Team],dashTeam," in band
    assert 'IF(h="",0,' in band                                                      # a band the team does not use
    header = d.cfd_header("{k}", "{teams}", "{statuses}")
    assert header == '=LET(l,FILTER({statuses},{teams}=dashTeam,""),n,SUM(--({teams}=dashTeam)),IF({k}>n,"",INDEX(l,n+1-{k})))'


def test_the_note_of_the_cumulative_flow_reads_its_last_day():
    assert d.cfd_note_text(3, 5, 7) == ("At the end of the last day before the as-of date: 3 items in process (the bands between Done and Backlog: "
                                        "the Flow Load of mode A), 5 done, 7 in the backlog")
    assert d.cfd_note_text(None) == d.NO_CFD_DAY
    note = d.cfd_note()
    assert note.startswith("=IFERROR(LET(rw,{range},") and note.endswith(f'"{d.NO_CFD_DAY}")')
    # the last row whose Done is a number: an AsOf moved back since 3. Draw leaves #N/A rows at the end (parity check, 2026-12-08)
    assert "k,MAX(ISNUMBER(INDEX(rw,0,1))*SEQUENCE(ROWS(rw)))" in note and "IF(k=0,NA()," in note


def test_no_let_name_of_a_chart_formula_is_an_r1c1_reference():
    """Excel refuses a LET name r or c (R1C1): the note of the Cumulative Flow once had one, and every build stopped at its last chart."""
    from jira2dashboard.flow import blueprint
    for row in blueprint.chart_rows():
        for text in (row[5], row[6], row[16]):
            assert not re.search(r"LET\((?:[^()]*,)?(r|c|R|C),", text) and not re.search(r"[(,](r|c|R|C),", text), (row[0], text[:80])


def test_the_predictability_band_is_a_proposal_text_the_vba_can_read():
    banded = [c for c in d.CHARTS if c.name in ("flow_predictability", "feature_predictability")]
    assert all(c.band == (0.8, 1.0) and d.band_text(c) == "0.8;1.0" for c in banded)
    assert all(d.band_text(c) == "" for c in d.CHARTS if c not in banded)


def test_the_vba_names_the_same_sheet_of_charts_and_the_same_status_rows():
    """modFlowBuild draws the charts, modActions names them in the status Done and writes the status rows: their constants
    are those of dashboard_spec (the build makes the sheet Charts and formats the rows)."""
    from jira2dashboard.testbench import run_vba_tests as rvt
    sources = rvt.module_sources(rvt.ORDER)
    for module in ("modFlowBuild", "modActions"):
        assert f'Private Const CHARTS_SHEET As String = "{d.CHARTS_SHEET}"' in sources[module], module
    assert f"Private Const STATUS_ROWS As Long = {d.STATUS_ROWS}" in sources["modActions"]
    for name, caption in (("EXTRACT_CAPTION", d.EXTRACT_CAPTION), ("COMPUTE_CAPTION", d.COMPUTE_CAPTION), ("DRAW_CAPTION", d.DRAW_CAPTION)):
        assert f'Private Const {name} As String = "{caption}"' in sources["modActions"], name      # the run lines and the statuses name the buttons
    assert f"Private Const BAND_MARKER As Long = {d.BAND_MARKER}" in sources["modFlowBuild"]
    assert "s.MarkerStyle = BAND_MARKER" in sources["modFlowBuild"]


def test_the_feature_predictability_point_is_a_gap_without_a_planned_feature_or_a_pi():
    """AL's variant (2026-11-12): released in the PI / engaged at its start (the stretches of the PI field in PIIntervals); #N/A when nothing
    is planned."""
    text = d.pi_point("$A6")
    assert "XLOOKUP($A6,PIMetrics[PI],PIMetrics[FeaturePredictability]" in text and "NA()" in text
    assert {"PI", "FeaturePredictability"} <= set(f.TABLES["PIMetrics"])
    planned, done, ratio = (dict(f.PIMETRICS_COLUMNS)[c] for c in ("FeaturesPlanned", "FeaturesDone", "FeaturePredictability"))
    assert "COUNTIFS(PIIntervals[PI],[@PI],PIIntervals[IsFeature],1,PIIntervals[FromUtc]" in planned
    assert "COUNTIFS(ItemFlow[IsFeature],1,ItemFlow[PI],[@PI])" in planned          # a PI the sheet lacks: the PI field as it is now
    assert "ROWS(UNIQUE(FILTER(PIIntervals[Key]" in done and 'cfg_PredictabilityMode="B"' in done     # mode B: a Feature once, whatever its stretches
    assert '"not computable"' in ratio
    assert f.PIMETRICS_KEYS == ("PI", "Start", "End")          # the dates are values that VBA writes (modFlowBuild.MetricPeriods), no lookup



def test_the_note_of_a_flow_chart_names_the_most_frequent_cause_of_its_gaps():
    """AL, 2026-11-24: the cause read in the check table (FlowTimeCheck[Cause]...), counted without a COUNTIF (a criterion over 255 characters, or
    with a wildcard, would be wrong): MMULT of the equalities. The LET names are no R1C1 reference."""
    import re
    causes = {spec.name: spec.causes for spec in d.CHARTS if spec.causes}
    assert causes == {"flow_efficiency": ("FlowEfficiencyCheck", "Cause")}
    text = d.note_formula("ChartData!$B$2:$C$4", "why", causes=("FlowTimeCheck", "Cause"))
    assert "FILTER(FlowTimeCheck[Cause],FlowTimeCheck[Cause]<>\"\")" in text and "MMULT(" in text and "COUNTIF(" not in text
    assert " rows of FlowTimeCheck_from_excel): " in text and text.endswith('IFERROR(' + text.split("IFERROR(", 1)[1])
    assert not re.search(r"[(,](r|c|R|C),", text)
    assert d.most_often(["", "b", "a", "b", "a"]) == ("b", 2, 4) and d.most_often(["", ""]) is None    # equal counts: the first met


def test_a_bar_of_the_histogram_counts_the_features_of_the_flow_time_with_half_a_second_of_margin_on_each_bound():
    """The margin lives in the formula and in the reference (flow_time_histogram.MARGIN): a Feature of exactly 5 days falls in [5, 10) in both."""
    point = d.bin_point("$A5")
    assert point.startswith('=COUNTIFS(ItemFlow[Team],"ART",ItemFlow[Account],"Done in a PI",ItemFlow[Excluded],0,')
    assert '">="&($A5-(0.5/86400))' in point and '"<"&IF($A5>=120,9E+99,$A5+5-(0.5/86400))' in point


def test_the_note_of_the_histogram_uses_only_allowed_functions_and_no_r1c1_name():
    from tests.unit.test_blueprint import ALLOWED_FUNCTIONS
    text = d.histogram_note()
    assert {name for name in re.findall(r"\b([A-Z][A-Z0-9.]*)\(", text)} <= ALLOWED_FUNCTIONS
    assert not re.search(r"[(,](r|c|R|C),", text) and text.count("(") == text.count(")")
