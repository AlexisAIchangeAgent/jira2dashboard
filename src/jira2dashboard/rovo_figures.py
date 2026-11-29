"""The figures of the workbook in one text file for Rovo (AL, 2026-11-29: the code of the workbook was too big a file, about 505 000 characters;
"the simplest: give every table of computed metrics the charts are made from"). It replaces the button VBA code for Rovo (vba-code.txt of v0.21.0).

The button "Figures for Rovo" (modRovoDebug.WriteFigures) reads each table of TABLES (sheet <Table>_from_excel, the Excel table of the same name)
and writes rovo-debug\\figures.txt next to the workbook, UTF-8 without BOM, lines ended by LF: the title, the version, what the file holds, then one
section per table: its header and one line per row, cells joined by " | ". A cell is written the same in every language of Windows (cell_text): a
number with a dot, rounded to 6 decimals; a date in ISO; a boolean True / False; an error as Excel shows it (#N/A). `file_text` is the twin of
WriteFigures: the Excel scenario compares the file with it, built from the values of the same tables read through COM.
"""

FILE_NAME = "figures.txt"
# The tables the charts read (flow/dashboard_spec.CHARTS and ITERATION_CHARTS), then the tables that explain a figure or a gap. Order of the file;
# modRovoDebug.FIGURE_TABLES is the same list (a test compares them).
TABLES = ("Metrics", "PIMetrics", "IterationFeatures", "PIStatusTime", "DailyLoad", "VelocityCheck", "FlowTimeCheck", "FlowEfficiencyCheck",
          "FlowLoadCheck", "FlowDistCheck", "Reconciliation")
TITLE = "# jira2dashboard - the figures of the workbook, for Rovo"
INTRO = ("This file holds every table the charts are drawn from, one section per table: its header, then one line per row, cells separated by "
         "' | '. Charts: Velocity, Flow Time (median, 85th percentile), Flow Load, Flow Efficiency, Flow Distribution and Flow Predictability read "
         "Metrics (one row per iteration and team); Feature Predictability reads PIMetrics; Cycle time by status reads PIStatusTime; the daily Flow "
         "Load reads DailyLoad; the charts of the sheet IterationCharts_from_excel read IterationFeatures. VelocityCheck, FlowTimeCheck, FlowEfficiencyCheck, "
         "FlowLoadCheck and FlowDistCheck count each metric again and say why a point is not computable; Reconciliation holds the controls. "
         "Numbers have a dot and at most 6 decimals, dates are UTC. The names of the teams, PIs, iterations and statuses come from Jira; no ticket and "
         "no setting is here. Explain a figure from these rows; quote the table and the row.")
SECTION = "===== {table} ({rows} rows) ====="


def number_text(value: float) -> str:
    """A number as modRovoDebug.FigureCell writes it: whole numbers in full, else rounded to 6 decimals, a dot, a 0 before it, never an exponent
    (Str$ of VBA writes 0.00005)."""
    rounded = round(value, 6)
    if rounded == int(rounded):
        return str(int(rounded))
    return f"{rounded:.6f}".rstrip("0")


def cell_text(value) -> str:
    """One cell of a table: "" empty, True / False, a number (number_text), a date (yyyy-mm-dd, with hh:mm:ss when it has a time, to the second),
    else the text with its line breaks as spaces (an error comes as its text: #N/A)."""
    import datetime as dt
    if value is None:
        return ""
    if isinstance(value, bool):
        return "True" if value else "False"
    if isinstance(value, (int, float)):
        return number_text(value)
    if isinstance(value, dt.datetime):
        moment = (value.replace(tzinfo=None) + dt.timedelta(microseconds=500_000)).replace(microsecond=0)
        return f"{moment:%Y-%m-%d}" if moment.time() == dt.time() else f"{moment:%Y-%m-%d %H:%M:%S}"
    return str(value).replace("\r\n", " ").replace("\n", " ").replace("\r", " ")


def file_text(version: str, tables: list[tuple[str, tuple, list[tuple]]]) -> str:
    """The text the button writes, from (sheet name, header, rows) of each table in the order of TABLES. A row whose cells are all empty is left
    out (an empty Excel table keeps one blank row). Twin of modRovoDebug.WriteFigures."""
    out = [TITLE, f"Version: {version}", INTRO]
    for name, header, rows in tables:
        kept = [row for row in rows if any(cell_text(cell) for cell in row)]
        out += ["", SECTION.format(table=name, rows=len(kept)), " | ".join(cell_text(h) for h in header)]
        out += [" | ".join(cell_text(cell) for cell in row) for row in kept]
    return "\n".join(out) + "\n"
