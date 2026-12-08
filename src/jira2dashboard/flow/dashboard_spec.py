"""The dashboard: which charts, and the formulas of the data behind them (pure, nothing here touches Excel).

The sheet ChartData holds one block per chart: a row of series names, one row per PI (or day), one formula per point.
A point that is "not computable" is the Excel error #N/A, so the chart leaves a gap there and never shows a 0.
blueprint.py writes this description into the sheet ChartSpec; modFlowBuild.bas builds ChartData and the charts from it.
"""
from dataclasses import dataclass

from jira2dashboard import sheet_names as S
from jira2dashboard.flow import trace as T
from jira2dashboard.flow.cumulative_flow import ALL_TEAMS
from jira2dashboard.flow.flow_time_histogram import one_decimal
from jira2dashboard.flow.formulas import BUCKETS
from jira2dashboard.flow.model import ART, BACKLOG, DONE
from jira2dashboard.flow.refs import HALF, IF_, SI

CHARTS_SHEET = "Charts"                       # the sheet of the charts and of the team selector, right of the Dashboard
SELECTOR = "dashTeam"                         # name of the cell that picks the team of the Distribution and Cumulative Flow charts
SELECTOR_CELL = "B2"                          # on the sheet Charts
STATUS = "dashStatus"                          # name of the cell where the extraction tells what it does (its headline)
# Top left, one under the other (AL's order): the progress bar, then the three steps (AL, 2026-11-22: correct and compute again
# without reading Jira): 1. Extract from Jira, 2. Compute the metrics, 3. Draw the charts, Cancel; then the status, so that no text of
# the status runs under a button (the Rovo buttons: removed 2026-12-06; Read the Jira configuration and Propose values from Jira:
# removed 2026-12-07, 1. Extract from Jira reads what they read).
BAR_CELL = "A2"                               # the progress bar (rectangles pbBack, pbFill)
EXTRACT_CELL = "A3"                           # the button 1. Extract from Jira
COMPUTE_CELL = "A5"                           # the button 2. Compute the metrics
DRAW_CELL = "A7"                              # the button 3. Draw the charts
CANCEL_CELL = "A9"                            # the button Cancel
STATUS_CELL = "A22"
STATUS_ROWS = 20                              # rows of fields under it (A23:A42): name in A, value in B (modActions.ShowProgress)
BUTTON_WIDTH, BUTTON_HEIGHT, BAR_HEIGHT = 190, 26, 14

XL_COLUMN_CLUSTERED, XL_LINE_MARKERS, XL_COLUMN_STACKED_100, XL_LINE, XL_AREA_STACKED = 51, 65, 53, 4, 76

TEAMS, BUCKET_SERIES, ART_SERIES = "team", "bucket", "art"     # one series per team, per work type, or ART alone
STATUS_SERIES = "status"                       # one series per Active / Wait status of the Feature workflow (read from the sheet Workflows)
NO_STATUS = "(no status)"                      # the one status of PIStatusTime when the Feature workflow has no Active or Wait status (modFlowBuild.NO_STATUS)
STATUSES_TOKEN = "{statuses}"                  # the plan column SeriesNames of such a chart: modFlowBuild.BuildChart replaces it by StatusNames
PERIOD_AXIS, DAY_AXIS, PI_AXIS = "period", "day", "pi"   # one point per PI of good dates (the rows of the table Metrics: AL, 2026-12-06,
#                                                           every metric is per PI), per day (the Cumulative Flow) or per PI of PIMetrics (with those
#                                                           that Features carry and the sheet lacks)
BIN_AXIS = "bin"                               # one point per range of days of the Flow Time histogram (flow/flow_time_histogram.py)
FEATURES_SERIES = "features"                   # one series, the Features
FEATURES = "Features"
# SAFe, figure 8 (AL, 2026-12-08): ranges of 5 days; the last bar counts 120 days or more (a Feature that spans a PI). A display setting.
HISTOGRAM_WIDTH, HISTOGRAM_LAST = 5, 120
# SAFe, figure 9 (AL, 2026-12-08): the Cumulative Flow of the team of the selector, one stacked area per state (flow/cumulative_flow.py)
CFD_SERIES = "cfd"
DONE_BAND, BACKLOG_BAND = "Done", "Backlog"
BANDS_TOKEN = "{bands}"                        # SeriesNames "Done,{bands},Backlog": modFlowBuild puts one series per status in process there
NO_PI = "(no PI in the sheet PIs)"                             # the one row of a PI chart while the sheet PIs is empty
BAND_NAMES = ("Target band low", "Target band high")
BAND_MARKER = -4115         # xlMarkerStyleDash: a band line has a long bar on each point, so one PI still shows it (AL)


@dataclass(frozen=True)
class ChartSpec:
    name: str                       # name of the chart in the sheet, and of its PNG file
    title: str
    column: str | None              # the Metrics column drawn (the Distribution chart draws DistDone<bucket>)
    chart_type: int
    axis_format: str | None = None
    series: str = TEAMS             # one series per team, or one per work type bucket
    reason: str = ""                # shown under the chart when points are not computable
    axis: str = PERIOD_AXIS         # what a row of the block of ChartData is: a PI or a day
    band: tuple[float, float] | None = None     # a target band drawn as two constant series (proposal: SAFe 80-100 %)
    labels: bool = False            # the value above each bar of the first series (the ART), so that a 0 is seen: no bar has no height
    zeros: bool = False             # the note counts the points that are 0 (no bar) instead of the gaps
    causes: tuple[str, str] | None = None   # (table, column) of the cause of each point: the note names the most frequent one (AL, 2026-11-24)


EXTRACT_CAPTION = "1. Extract from Jira"              # the captions of the Dashboard buttons (flow/sheets.py; modActions has the three steps)
COMPUTE_CAPTION = "2. Compute the metrics"
DRAW_CAPTION = "3. Draw the charts"
CANCEL_CAPTION = "Cancel"
STEPS_CELL = "T1"           # the first steps (manual.first_steps), right of the status rows

# AL, 2026-11-17: a PI where nothing was done (every Feature deferred, say) has Velocity 0 (no bar) and no Flow Time or Flow
# Efficiency (a gap: never 0, never a guess). The value is written above the bar and the note under the chart says why.
NO_ITEM_DONE = "no item was done in these PIs, so there is nothing to measure"
# AL, 2026-11-22: the note names every cause of a gap (WhyNotInFlowTime of the sheet MetricItems says it per ticket)
EFFICIENCY_REASON = ("no item was done in these PIs, or every done item was left out (no start status, never in the start status, back to the backlog after it, or reopened: WhyNotInFlowTime, the sheet MetricItems_from_excel), or no status is "
                     "declared Wait (the sheet Workflows_from_user): Jira cannot say which in-progress statuses wait")
PI_STATUS_REASON = "no Feature was released in the PI, or the PI is not in the sheet PIs_from_user"
ZERO_NOTE = "no item was done (no bar)"

CHARTS = (
    ChartSpec("velocity", "Velocity - items done per PI", "Velocity", XL_COLUMN_CLUSTERED, labels=True, zeros=True),
    # AL, 2026-12-08: the histogram of SAFe (figure 8) replaces the curves of the median and the 85th percentile (still in the table Metrics)
    ChartSpec("flow_time_histogram", f"Flow Time - Features done in the PIs, per range of {HISTOGRAM_WIDTH} days", None, XL_COLUMN_CLUSTERED,
              series=FEATURES_SERIES, axis=BIN_AXIS),
    ChartSpec("flow_efficiency", "Flow Efficiency - active time / (active + wait)", "FlowEfficiency",
              XL_COLUMN_CLUSTERED, "0%", reason=EFFICIENCY_REASON, causes=("FlowEfficiencyCheck", "Cause")),
    ChartSpec("flow_distribution", "Flow Distribution - items done by work type (team of the selector)", None,
              XL_COLUMN_STACKED_100, "0%", series=BUCKET_SERIES),
    ChartSpec("flow_predictability", "Flow Predictability", "FlowPredictability", XL_LINE_MARKERS, "0%",
              reason="it needs the PI objectives, which are not in Jira", band=(0.8, 1.0)),
    # AL's variant (2026-11-12): the Features done before the end of the PI over the Features planned in it (flow/metrics.py)
    ChartSpec("feature_predictability", "Feature Predictability - features released in the PI / features engaged at its start",
              None, XL_COLUMN_CLUSTERED, "0%", series=ART_SERIES, axis=PI_AXIS, band=(0.8, 1.0),
              reason="no feature planned in the PI, or the PI is not in the sheet PIs_from_user"),
    # AL, 2026-11-17: where the cycle time goes. One bar per PI, one colour per status; the bars add up to 100 %. The purpose is to
    # see the statuses that take most of it (flow/pi_status_time.py, table PIStatusTime).
    ChartSpec("pi_status_time", "Cycle time by status - share of the average cycle time of the Features released in each PI", None,
              XL_COLUMN_STACKED_100, "0%", series=STATUS_SERIES, axis=PI_AXIS,
              reason=PI_STATUS_REASON),
    # AL, 2026-12-08: the Cumulative Flow Diagram of SAFe (figure 9) replaces the curves of the Flow Load (still in the tables Metrics and DailyLoad).
    # Last: its block has one row per day, not per PI
    ChartSpec("cumulative_flow", "Cumulative Flow - items in each status at the end of each day (team of the selector)", None, XL_AREA_STACKED,
              series=CFD_SERIES, axis=DAY_AXIS),
)

COLUMNS_PER_CHART, ROWS_PER_CHART = 8, 18       # size of the area of a chart on the sheet Charts
CHART_SPACING = 20                              # rows between two charts (chart, then its note)
CHARTS_PER_ROW = 2


def block_top(index: int, rows: int) -> int:
    """First row of the block of chart `index` in ChartData: title, series names, then one row per PI. `rows` is the larger of the
    counts of the two PI axes (at least 1 row each), as in modFlowBuild.BuildCharts; the daily curve, last, is longer."""
    return 1 + index * (rows + 4)


def chart_anchor(index: int) -> tuple[int, int]:
    """(row, column) of the top-left cell of chart `index` on the sheet Charts (rows 1-2: its title and the selector)."""
    return 4 + (index // CHARTS_PER_ROW) * CHART_SPACING, 1 + (index % CHARTS_PER_ROW) * (COLUMNS_PER_CHART + 1)


_FEATURE_FLOW = f'{IF_}[Team],"{ART}",{IF_}[Account],"{T.ACCOUNT_COUNTED}",{IF_}[Excluded],0'      # the Features of the Flow Time, every PI


def team_point(column: str, pi_cell: str, team_cell: str) -> str:
    """One point of a team series: the figure of Metrics for this PI and team, or #N/A."""
    return (f'=LET(v,XLOOKUP(1,(Metrics[PI]={pi_cell})*(Metrics[Team]={team_cell}),Metrics[{column}],""),'
            "IF(ISNUMBER(v),v,NA()))")


def pi_point(pi_cell: str) -> str:
    """One point of the Feature Predictability chart (ART): the FeaturePredictability of the PI of the row in the table
    PIMetrics (formulas.PIMETRICS_COLUMNS), or #N/A when it is not computable (no Feature planned in the PI)."""
    return (f'=LET(v,XLOOKUP({pi_cell},PIMetrics[PI],PIMetrics[FeaturePredictability],""),'
            "IF(ISNUMBER(v),v,NA()))")


def status_point(pi_cell: str, name_cell: str) -> str:
    """One point of the Cycle time by status chart: the Share of the status (the series name, in the header cell) in the PI of the row,
    from the table PIStatusTime (formulas.PISTATUSTIME_COLUMNS), or #N/A when it is not computable (no Feature released in the PI)."""
    return (f"=LET(v,XLOOKUP(1,(PIStatusTime[PI]={pi_cell})*(PIStatusTime[Status]={name_cell}),PIStatusTime[Share],\"\"),"
            "IF(ISNUMBER(v),v,NA()))")


def _cfd_count(criteria: str) -> str:
    """The intervals of the team of the selector (every team for All teams) that hold the instant t, with more criteria."""
    live = f'{SI}[EnteredUtc],"<="&t,{SI}[LeftEff],">"&t'
    return f'IF({SELECTOR}="{ALL_TEAMS}",COUNTIFS({live},{criteria}),COUNTIFS({live},{SI}[Team],{SELECTOR},{criteria}))'


def cfd_point(day_cell: str, name_cell: str, role: str) -> str:
    """One point of the Cumulative Flow: the items of the team of the selector in a band at the end of the day (t = midnight of the next day,
    half a second after, as load_count). `role`: DONE_BAND, BACKLOG_BAND, or a band of a status in process whose name is in the header cell
    `name_cell` ("": an unused band, 0). A status counts only from the first start of the item (Flow Load mode A); before it, the item is in the
    backlog. The status is an exact text in COUNTIFS (~ * ? escaped; without case, as Excel compares). A day after the as-of date, or the row
    without a day: #N/A. Reference: flow/cumulative_flow.py."""
    started = f'{SI}[Counted],1,{SI}[FirstStart],"<="&t'
    exact = 'SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(h,"~","~~"),"*","~*"),"?","~?")'
    done = _cfd_count(f'{SI}[Category],"{DONE}"')
    backlog = f'{_cfd_count(f"{SI}[Category],\"{BACKLOG}\"")}+{_cfd_count(f"{SI}[Counted],1")}-{_cfd_count(started)}'
    status = _cfd_count(f'{SI}[Status],"="&{exact},{started}')
    return (f'=IF({day_cell}="",NA(),IF(ROUND(({day_cell}+1-AsOfUtc)*86400,0)>0,NA(),LET(t,{day_cell}+1+{HALF},h,{name_cell},'
            f'IF("{role}"="{DONE_BAND}",{done},IF("{role}"="{BACKLOG_BAND}",{backlog},IF(h="",0,{status}))))))')


def cfd_header(k: str, teams: str, statuses: str) -> str:
    """The name of the band k above Done (1 = the last status of the flow): read in the lists of statuses per team that modFlowBuild writes in
    ChartData (`teams`, `statuses`: their ranges), for the team of the selector; "" when the team has fewer statuses."""
    return (f'=LET(l,FILTER({statuses},{teams}={SELECTOR},""),n,SUM(--({teams}={SELECTOR})),'
            f'IF({k}>n,"",INDEX(l,n+1-{k})))')


NO_CFD_DAY = "No day of the PIs ends before the as-of date: no Cumulative Flow to show"


def cfd_note() -> str:
    """The text under the Cumulative Flow: the bands of the last day, the last row whose Done is a number (an AsOf moved back since 3. Draw
    makes the last rows #N/A until the next draw; no day: NO_CFD_DAY). Twin: cfd_note_text."""
    return ('=IFERROR(LET(rw,{range},k,MAX(ISNUMBER(INDEX(rw,0,1))*SEQUENCE(ROWS(rw))),w,COLUMNS(rw),d,IF(k=0,NA(),INDEX(rw,k,1)),'
            'b,INDEX(rw,k,w),n,SUM(INDEX(rw,k,0))-d-b,'
            '"At the end of the last day before the as-of date: "&n&" items in process (the bands between Done and Backlog: the Flow Load of '
            f'mode A), "&d&" done, "&b&" in the backlog"),"{NO_CFD_DAY}")')


def cfd_note_text(in_process: int | None, done: int = 0, backlog: int = 0) -> str:
    """The note of the Cumulative Flow as the workbook writes it (cfd_note); None: no day."""
    if in_process is None:
        return NO_CFD_DAY
    return (f"At the end of the last day before the as-of date: {in_process} items in process (the bands between Done and Backlog: the Flow "
            f"Load of mode A), {done} done, {backlog} in the backlog")


def header_text(spec: "ChartSpec") -> str:
    """The plan column Header: the formula of the name of a band of the Cumulative Flow ({k}, {teams}, {statuses}), or empty."""
    return cfd_header("{k}", "{teams}", "{statuses}") if spec.series == CFD_SERIES else ""


def bin_point(axis_cell: str) -> str:
    """One bar of the Flow Time histogram: the Features (team ART) done in a PI and counted in Flow Time whose days fall in the range that starts at
    the row's day (`axis_cell`); the last range has no end. Half a second of margin on each bound (Excel's days are a difference of two doubles)."""
    return (f'=COUNTIFS({_FEATURE_FLOW},{IF_}[FlowTimeDays],">="&({axis_cell}-{HALF}),'
            f'{IF_}[FlowTimeDays],"<"&IF({axis_cell}>={HISTOGRAM_LAST},9E+99,{axis_cell}+{HISTOGRAM_WIDTH}-{HALF}))')


NO_FEATURE_DONE = "No Feature done in a PI: no Flow Time to show"
LEFT_OUT_NOTE = "left out (WhyNotInFlowTime, the sheet MetricItems_from_excel)"


def _decimal(value: str) -> str:
    """The text of a number of days with one decimal and a dot, in any language of Excel (flow_time_histogram.one_decimal)."""
    return f'LET(a,ROUND(ROUND({value},9),1),INT(a)&"."&ROUND((a-INT(a))*10,0))'


def histogram_note() -> str:
    """The text under the histogram (SAFe's "Average Flow Time"): average and median of its Features, their count, and the Features done in a PI
    that Flow Time leaves out. Twin: histogram_note_text."""
    days = f'FILTER({IF_}[FlowTimeDays],({IF_}[Team]="{ART}")*({IF_}[Account]="{T.ACCOUNT_COUNTED}")*({IF_}[Excluded]=0),"")'
    left = f'COUNTIFS({IF_}[Team],"{ART}",{IF_}[Account],"{T.ACCOUNT_COUNTED}",{IF_}[Excluded],1)'
    return (f'=LET(d,{days},n,COUNT(d),lo,{left},IF(n=0,"{NO_FEATURE_DONE}","Average Flow Time: "&{_decimal("SUM(d)/n")}'
            f'&" days, median "&{_decimal("MEDIAN(d)")}&", "&n&" Features (every PI)")&IF(lo=0,"","; "&lo&" {LEFT_OUT_NOTE}"))')


def histogram_note_text(count: int, average: float | None, median: float | None, left_out: int) -> str:
    """The note of the histogram as the workbook writes it (histogram_note)."""
    text = NO_FEATURE_DONE if count == 0 else (f"Average Flow Time: {one_decimal(average)} days, median {one_decimal(median)}, "
                                               f"{count} Features (every PI)")
    return text + (f"; {left_out} {LEFT_OUT_NOTE}" if left_out else "")


def histogram_rows() -> int:
    """The rows of the block of the histogram in ChartData: one per range."""
    return HISTOGRAM_LAST // HISTOGRAM_WIDTH + 1


def bins_text(spec: ChartSpec) -> str:
    """The ranges of a histogram as the text that modFlowBuild reads ("5;120": width; first day of the last range), or empty."""
    return f"{HISTOGRAM_WIDTH};{HISTOGRAM_LAST}" if spec.axis == BIN_AXIS else ""


def band_text(spec: ChartSpec) -> str:
    """The band as the text that modFlowBuild reads ("0.8;1", a dot whatever the language of Excel), or empty."""
    return f"{spec.band[0]};{spec.band[1]}" if spec.band else ""


def bucket_point(bucket: str, pi_cell: str) -> str:
    """One point of the Distribution chart: the share of one work type among the items done in the PI, for the
    team picked in the selector, or for all teams together (each team's share weighted by its velocity)."""
    column = f"Metrics[DistDone{bucket}]"
    one_team = f'XLOOKUP(1,(Metrics[PI]={pi_cell})*(Metrics[Team]={SELECTOR}),{column},"")'
    all_teams = (f"SUMPRODUCT((Metrics[PI]={pi_cell})*IFERROR(1*Metrics[Velocity],0)*IFERROR(1*{column},0))"
                 f"/SUMIFS(Metrics[Velocity],Metrics[PI],{pi_cell})")
    return f'=IFERROR(IF({SELECTOR}="{ALL_TEAMS}",{all_teams},1*{one_team}),NA())'


def most_often(causes: list[str]) -> tuple[str, int, int] | None:
    """(the most frequent cause, its count, the rows with a cause) of the rows of a check table, the first met when two are as frequent (SORTBY
    keeps the order of UNIQUE); None when no row has one."""
    named = [c for c in causes if c]
    if not named:
        return None
    counts = {c: named.count(c) for c in dict.fromkeys(named)}
    top = max(counts, key=counts.get)
    return top, counts[top], len(named)


def most_often_text(cause: str, count: int, rows: int, table: str) -> str:
    return f" - most often ({count} of {rows} rows of {S.of(table)}): {cause}"


def note_formula(data_range: str, reason: str, zeros: bool = False, causes: tuple[str, str] | None = None) -> str:
    """The text under a chart: how many points are not computable (gaps in the chart), or with `zeros` how many are 0 (no bar). With `causes`
    (a check table and its column of causes) the most frequent cause of its rows instead of the list of every possible one, which stays
    when no row has a cause; nothing when there is no gap. LET names: no `r` or `c` (Excel reads them as R1C1)."""
    because = f'&" - {reason}"' if reason else ""
    if causes:
        col = f"{causes[0]}[{causes[1]}]"
        top = (f'LET(rs,FILTER({col},{col}<>""),un,UNIQUE(rs),ct,MMULT(--(un=TRANSPOSE(rs)),SEQUENCE(ROWS(rs),1,1,0)),'
               f'" - most often ("&MAX(ct)&" of "&ROWS(rs)&" rows of {S.of(causes[0])}): "&INDEX(SORTBY(un,ct,-1),1))')
        return (f'=LET(n,SUMPRODUCT(--ISNA({data_range})),n&" of "&ROWS({data_range})*COLUMNS({data_range})&" points are not computable (gaps)"'
                f'&IF(n=0,"",IFERROR({top},"{" - " + reason if reason else ""}")))')
    if zeros:
        return (f'=COUNTIF({data_range},0)&" of "&ROWS({data_range})*COLUMNS({data_range})'
                f'&" points are 0 - {ZERO_NOTE}"{because}')
    return (f'=SUMPRODUCT(--ISNA({data_range}))&" of "&ROWS({data_range})*COLUMNS({data_range})'
            f'&" points are not computable (gaps)"{because}')


def series_names(spec: ChartSpec) -> tuple[str, ...] | None:
    """The fixed series names (None when they are the teams: the ART, then the projects of the tickets that are not Features)."""
    if spec.series == ART_SERIES:
        return (ART,)
    if spec.series == FEATURES_SERIES:
        return (FEATURES,)
    if spec.series == CFD_SERIES:
        return (DONE_BAND, BANDS_TOKEN, BACKLOG_BAND)
    return BUCKETS if spec.series == BUCKET_SERIES else None
