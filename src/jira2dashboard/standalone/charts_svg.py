"""The charts of the Dashboard as SVG, drawn by Python from the results (no Excel): those of dashboard_spec.CHARTS.

One series per team (ART first, then the projects of the tickets that are not Features), or per work type for Flow Distribution (the
team of --team, or all teams weighted by their velocity, as the selector of the Dashboard), or per state for the Cumulative Flow (the team of
--team, as the selector). A point that is "not computable" is a gap, never a 0, and the note under the chart counts the gaps as the workbook does.
"""
import datetime as dt
import math
from xml.sax.saxutils import escape

from jira2dashboard.flow import dashboard_spec as D
from jira2dashboard.flow.cumulative_flow import Day
from jira2dashboard.flow import flow_time_histogram as H
from jira2dashboard.flow.flow_time_histogram import Bin
from jira2dashboard.flow.metrics import BUCKETS, PIPredictability, TeamPeriodMetrics
from jira2dashboard.flow.model import NOT_COMPUTABLE
from jira2dashboard.flow.pi_status_time import PIStatusTime
from jira2dashboard.standalone.xlsx_write import Picture

WIDTH, HEIGHT = 640, 380
LEFT, RIGHT, TOP = 58, 18, 44
FONT = 'font-family="Segoe UI, Arial, sans-serif"'
PALETTE = ("#2a6fb0", "#e07b00", "#3a9a4a", "#c0392b", "#7d5ba6", "#8c6d31", "#d6589f", "#5b6770", "#17a2b8",
           "#b5a300")
COLUMNS, STACKED, LINES, LINE_ONLY, AREAS = "columns", "stacked", "lines", "line", "areas"
KINDS = {D.XL_COLUMN_CLUSTERED: COLUMNS, D.XL_COLUMN_STACKED_100: STACKED, D.XL_LINE_MARKERS: LINES,
         D.XL_LINE: LINE_ONLY, D.XL_AREA_STACKED: AREAS}


def nice_top(highest: float) -> tuple[float, float]:
    """(top of the axis, step between two gridlines): 1, 2, 2.5 or 5 times a power of ten, five steps or so."""
    if highest <= 0:
        return 1.0, 0.2
    raw = highest / 5
    power = 10 ** math.floor(math.log10(raw))
    step = next(m * power for m in (1, 2, 2.5, 5, 10) if m * power >= raw)
    return step * math.ceil(highest / step - 1e-9), step


def _label(value: float, percent: bool) -> str:
    if percent:
        return f"{value * 100:.0f}%"
    return f"{value:.0f}" if float(value).is_integer() else f"{value:.1f}"


def _legend(names: list[str], top: float) -> tuple[list[str], float]:
    """Colored boxes and names under the plot, wrapped on as many lines as needed; returns the height used."""
    parts, x, y = [], LEFT, top
    for n, name in enumerate(names):
        width = 18 + 7 * len(name) + 14
        if x + width > WIDTH - RIGHT and x > LEFT:
            x, y = LEFT, y + 18
        parts.append(f'<rect x="{x}" y="{y - 9}" width="10" height="10" fill="{PALETTE[n % len(PALETTE)]}"/>'
                     f'<text x="{x + 14}" y="{y}" {FONT} font-size="11" fill="#333">{escape(name)}</text>')
        x += width
    return parts, y - top + 18


def draw(title: str, categories: list[str], series: dict[str, list[float | None]], kind: str, percent: bool = False,
         band: tuple[float, float] | None = None, note: str = "", labels: bool = False) -> str:
    """An SVG chart: `series` name -> one value per category (None = a gap). `labels`: the value above each bar of the first series."""
    names = list(series)
    legend, legend_height = _legend(names, 0)
    bottom = 34 + legend_height + (16 if note else 0)
    plot_w, plot_h = WIDTH - LEFT - RIGHT, HEIGHT - TOP - bottom
    values = [v for column in series.values() for v in column if v is not None]
    if kind == AREAS:                                                   # stacked counts: the top is the highest total of a day
        values = [sum(v or 0 for v in day) for day in zip(*series.values())] if values else []
    highest = 1.0 if kind == STACKED else max(values + ([band[1]] if band else []) + [0])
    top, step = (1.0, 0.2) if kind == STACKED or (percent and highest <= 1) else nice_top(highest)
    if not percent and kind != STACKED and step < 1 and all(float(v).is_integer() for v in values):
        top, step = float(max(1, math.ceil(highest))), 1.0               # counts: no gridline between 1 and 2
    n = max(len(categories), 1)
    slot = plot_w / n

    def y(value: float) -> float:
        return TOP + plot_h - plot_h * value / top

    out = [f'<svg xmlns="http://www.w3.org/2000/svg" width="{WIDTH}" height="{HEIGHT}" viewBox="0 0 {WIDTH} {HEIGHT}">',
           f'<rect width="{WIDTH}" height="{HEIGHT}" fill="#ffffff"/>',
           f'<text x="{WIDTH / 2}" y="24" text-anchor="middle" {FONT} font-size="14" fill="#222">{escape(title)}</text>']
    if band:
        out.append(f'<rect x="{LEFT}" y="{y(band[1]):.1f}" width="{plot_w}" height="{y(band[0]) - y(band[1]):.1f}" '
                   'fill="#e3f2e1"/>')
    tick = 0.0
    while tick <= top + 1e-9:
        out.append(f'<line x1="{LEFT}" y1="{y(tick):.1f}" x2="{WIDTH - RIGHT}" y2="{y(tick):.1f}" stroke="#e5e5e5"/>'
                   f'<text x="{LEFT - 6}" y="{y(tick) + 4:.1f}" text-anchor="end" {FONT} font-size="10" fill="#555">'
                   f'{_label(tick, percent or kind == STACKED)}</text>')
        tick += step
    out.append(f'<line x1="{LEFT}" y1="{TOP + plot_h}" x2="{WIDTH - RIGHT}" y2="{TOP + plot_h}" stroke="#888"/>')
    every = max(1, math.ceil(n / 12))
    for i, label in enumerate(categories):
        if i % every == 0:
            out.append(f'<text x="{LEFT + slot * (i + 0.5):.1f}" y="{TOP + plot_h + 16}" text-anchor="middle" {FONT} '
                       f'font-size="10" fill="#555">{escape(label)}</text>')
    if kind == COLUMNS:
        width = slot * 0.8 / max(len(names), 1)
        for s, name in enumerate(names):
            for i, value in enumerate(series[name]):
                if value is not None:
                    x = LEFT + slot * i + slot * 0.1 + width * s
                    out.append(f'<rect x="{x:.1f}" y="{y(value):.1f}" width="{width:.1f}" '
                               f'height="{TOP + plot_h - y(value):.1f}" fill="{PALETTE[s % len(PALETTE)]}"/>')
                    if labels and s == 0:                               # a 0 has no bar: its value is written on the axis
                        out.append(f'<text x="{x + width / 2:.1f}" y="{y(value) - 3:.1f}" text-anchor="middle" {FONT} '
                                   f'font-size="10" fill="#333">{_label(value, False)}</text>')
    elif kind == STACKED:
        for i in range(len(categories)):
            base = 0.0
            for s, name in enumerate(names):
                value = series[name][i]
                if value:
                    out.append(f'<rect x="{LEFT + slot * i + slot * 0.15:.1f}" y="{y(base + value):.1f}" '
                               f'width="{slot * 0.7:.1f}" height="{y(base) - y(base + value):.1f}" '
                               f'fill="{PALETTE[s % len(PALETTE)]}"/>')
                    base += value
    elif kind == AREAS:                                                 # one band per series, the first at the bottom (as Excel stacks them)
        base = [0.0] * len(categories)
        for s, name in enumerate(names):
            top_ = [b + (v or 0) for b, v in zip(base, series[name])]
            xs = [LEFT + slot * (i + 0.5) for i in range(len(categories))]
            points = [f"{x:.1f},{y(v):.1f}" for x, v in zip(xs, top_)] + [f"{x:.1f},{y(v):.1f}" for x, v in reversed(list(zip(xs, base)))]
            if any(v for v in series[name]):
                out.append(f'<polygon points="{" ".join(points)}" fill="{PALETTE[s % len(PALETTE)]}"/>')
            base = top_
    else:
        for s, name in enumerate(names):
            color, run = PALETTE[s % len(PALETTE)], []
            for i, value in enumerate(series[name] + [None]):
                if value is not None:
                    run.append((LEFT + slot * (i + 0.5), y(value)))
                    continue
                if len(run) > 1:
                    points = " ".join(f"{a:.1f},{b:.1f}" for a, b in run)
                    out.append(f'<polyline points="{points}" fill="none" stroke="{color}" stroke-width="2"/>')
                if kind == LINES:
                    out += [f'<circle cx="{a:.1f}" cy="{b:.1f}" r="3" fill="{color}"/>' for a, b in run]
                run = []
    if not values:
        out.append(f'<text x="{LEFT + plot_w / 2}" y="{TOP + plot_h / 2}" text-anchor="middle" {FONT} font-size="13" '
                   f'fill="#888">{NOT_COMPUTABLE}</text>')
    legend_top = TOP + plot_h + 34
    out.append(f'<g transform="translate(0,{legend_top})">' + "".join(legend) + "</g>")
    if note:
        out.append(f'<text x="{LEFT}" y="{HEIGHT - 8}" {FONT} font-size="10" fill="#666">{escape(note)}</text>')
    out.append("</svg>")
    return "\n".join(out)


def gaps_note(series: dict[str, list], reason: str, zeros: bool = False, causes: list[str] | None = None, table: str = "") -> str:
    """The text under a chart, as the workbook writes it (dashboard_spec.note_formula); empty when there is no gap.
    With `zeros` (Velocity): how many points are 0 (no bar), as the workbook counts them. With `causes` (the cause of each row of the check table
    `table`): the most frequent one, else the list of every possible one."""
    points = [v for column in series.values() for v in column]
    if zeros:
        return (f"{sum(1 for v in points if v == 0)} of {len(points)} points are 0 - {D.ZERO_NOTE}"
                + (f" - {reason}" if reason else ""))
    gaps = sum(1 for v in points if v is None)
    if not gaps:
        return ""
    note = f"{gaps} of {len(points)} points are not computable (gaps)"
    top = D.most_often(causes) if causes is not None else None
    return note + (D.most_often_text(*top, table) if top else f" - {reason}" if reason else "")


def _number(value) -> float | None:
    return None if value == NOT_COMPUTABLE or value is None else float(value)


def distribution(metrics: list[TeamPeriodMetrics], periods: list[str], team: str) -> dict[str, list[float | None]]:
    """The share of each work type among the items done in each PI: one team, or all teams weighted by velocity."""
    out = {bucket: [] for bucket in BUCKETS}
    for period in periods:
        rows = [m for m in metrics if m.period == period and (team == D.ALL_TEAMS or m.team == team)]
        done = sum(m.velocity for m in rows)
        for bucket in BUCKETS:
            if not done:
                out[bucket].append(None)
            else:
                out[bucket].append(sum(m.velocity * m.distribution_done[bucket] for m in rows if m.velocity) / done)
    return out


def cumulative_flow_series(statuses: list[str], rows: list[Day]) -> dict[str, list[float]]:
    """The stack of the workbook, from the bottom: Done, the statuses in process from the last of the flow to the first, Backlog."""
    series = {D.DONE_BAND: [r.done for r in rows]}
    for n in reversed(range(len(statuses))):
        series[statuses[n]] = [r.statuses[n] for r in rows]
    series[D.BACKLOG_BAND] = [r.backlog for r in rows]
    return series


def cumulative_flow_note(rows: list[Day]) -> str:
    """The note of the Cumulative Flow: the bands of its last day (dashboard_spec.cfd_note)."""
    return D.cfd_note_text(rows[-1].in_process, rows[-1].done, rows[-1].backlog) if rows else D.cfd_note_text(None)


def flow_time_histogram(items, periods) -> tuple[list[Bin], str]:
    """The ranges of the Flow Time histogram and its note, from the ItemFlow rows and the PIs of good dates (as the workbook's ChartData)."""
    summary = H.summary(items, periods)
    return (H.histogram(H.feature_days(items, periods), D.HISTOGRAM_WIDTH, D.HISTOGRAM_LAST),
            D.histogram_note_text(summary.count, summary.average, summary.median, summary.left_out))


def chart_pictures(metrics: list[TeamPeriodMetrics], teams: list[str], periods: list[str],
                   cumulative: tuple[list[str], list[Day]] = ([], []),
                   team: str = D.ALL_TEAMS, predictability: list[PIPredictability] = (),
                   status_time: list[PIStatusTime] = (), causes: dict[str, list[str]] | None = None,
                   histogram: tuple[list[Bin], str] = ((), D.histogram_note_text(0, None, None, 0))) -> list[Picture]:
    """The charts of dashboard_spec.CHARTS, in its order. `periods`: the names of the PIs of good dates (the rows of Metrics; [NO_PI] when
    there is none, every point a gap, as the workbook). `predictability`: Feature Predictability per PI (one row, a gap, when there is no PI).
    `histogram`: the ranges of the Flow Time histogram and its note (flow_time_histogram, dashboard_spec.histogram_note_text). `cumulative`:
    the statuses in process of `team` and its days up to the as-of date (cumulative_flow.cumulative_flow)."""
    by_key = {(m.period, m.team): m for m in metrics}
    attribute = {"Velocity": "velocity", "FlowTimeMedian": "flow_time_median", "FlowTimeP85": "flow_time_p85",
                 "FlowLoadAverage": "flow_load_average", "FlowEfficiency": "flow_efficiency",
                 "FlowPredictability": "flow_predictability"}
    pictures = []
    for spec in D.CHARTS:
        title, note = spec.title, None
        if spec.axis == D.DAY_AXIS:                                # the Cumulative Flow of the team of --team, one point per day up to AsOf
            statuses, rows = cumulative
            categories = [f"{r.day:%m-%d}" for r in rows] or [""]
            series = cumulative_flow_series(statuses, rows) if rows else {D.DONE_BAND: [None], D.BACKLOG_BAND: [None]}
            title = title.replace("team of the selector", team)
            note = cumulative_flow_note(rows)
        elif spec.axis == D.BIN_AXIS:                              # one bar per range of days, the last one open (its label: "120+")
            bins, note = histogram
            categories = [f"{b.lower}+" if b.lower >= D.HISTOGRAM_LAST else str(b.lower) for b in bins]
            series = {name: [b.count for b in bins] for name in D.series_names(spec)}
        elif spec.series == D.STATUS_SERIES:                       # one bar per PI of PIStatusTime, one colour per status
            categories = list(dict.fromkeys(r.pi for r in status_time)) or [D.NO_PI]
            series = {status: [_number(r.share) for r in status_time if r.status == status]
                      for status in dict.fromkeys(r.status for r in status_time)}
        elif spec.axis == D.PI_AXIS:
            categories = [p.pi for p in predictability] or [D.NO_PI]
            series = {name: [_number(p.ratio) for p in predictability] or [None] for name in D.series_names(spec)}
        elif spec.series == D.BUCKET_SERIES:
            categories = periods
            series = distribution(metrics, periods, team)
            title = title.replace("team of the selector", team)
        else:
            categories = periods
            series = {t: [_number(getattr(by_key[(p, t)], attribute[spec.column])) if (p, t) in by_key else None
                          for p in periods] for t in teams}
        if note is None:
            note = gaps_note(series, spec.reason, spec.zeros, (causes or {}).get(spec.causes[0]) if spec.causes else None,
                             spec.causes[0] if spec.causes else "")
        svg = draw(title, categories, series, KINDS[spec.chart_type], spec.axis_format == "0%", spec.band, note, spec.labels)
        pictures.append(Picture(spec.name, title, svg, WIDTH, HEIGHT))
    return pictures
