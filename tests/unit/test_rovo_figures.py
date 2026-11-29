"""The button Figures for Rovo (AL, 2026-11-29): every table the charts are drawn from, in one text file (rovo_figures, twin of modRovoDebug)."""
import datetime as dt
import re
from pathlib import Path

import pytest

from jira2dashboard import rovo_figures as RF
from jira2dashboard import sheet_names as S
from jira2dashboard.flow import formulas as F

VBA = Path(__file__).parents[2] / "vba" / "modRovoDebug.bas"


def vba_const(name: str) -> str:
    """The text of a Const of modRovoDebug, its "" as ", its literals joined across the line continuations (" & _")."""
    lines = VBA.read_text(encoding="ascii").split("\n")
    start = next(n for n, line in enumerate(lines) if re.match(rf"(?:Public|Private) Const {name} As String = ", line))
    end = start
    while lines[end].rstrip().endswith(" _"):
        end += 1
    return "".join(re.findall(r'"((?:[^"]|"")*)"', "\n".join(lines[start:end + 1]))).replace('""', '"')


def test_the_tables_are_those_of_the_workbook_and_of_the_vba():
    assert set(RF.TABLES) <= set(F.TABLES) | {"Reconciliation"}            # Reconciliation: rows written one by one, not in TABLES
    assert all(S.of(name) == name + "_from_excel" for name in RF.TABLES)
    assert tuple(vba_const("FIGURE_TABLES").split(",")) == RF.TABLES
    assert all(len(S.of(name)) <= 31 for name in RF.TABLES)


def test_the_texts_of_the_file_are_those_of_the_vba():
    assert (vba_const("TITLE"), vba_const("INTRO"), vba_const("FIGURES_FILE")) == (RF.TITLE, RF.INTRO, RF.FILE_NAME)


def test_the_charts_named_in_the_intro_read_those_tables():
    from jira2dashboard.flow import dashboard_spec as D
    for table in ("Metrics", "PIMetrics", "PIStatusTime", "DailyLoad", "IterationFeatures"):
        assert table in RF.INTRO
    assert {spec.causes[0] for spec in D.CHARTS if spec.causes} <= set(RF.TABLES)


@pytest.mark.parametrize("value, text", [
    (None, ""), (True, "True"), (False, "False"), (0, "0"), (12, "12"), (12.0, "12"), (-3.0, "-3"),
    (0.25, "0.25"), (1 / 3, "0.333333"), (2 / 3, "0.666667"), (-0.5, "-0.5"), (0.0000004, "0"), (0.00005, "0.00005"), (1234567.125, "1234567.125"),
    (dt.datetime(2026, 11, 3), "2026-11-03"), (dt.datetime(2026, 11, 3, 18, 0, 5), "2026-11-03 18:00:05"),
    (dt.datetime(2026, 11, 3, 17, 59, 59, 600_000), "2026-11-03 18:00:00"),                 # Excel doubles: to the nearest second
    (dt.datetime(2026, 11, 3, tzinfo=dt.UTC), "2026-11-03"),                                  # pywin32 gives an aware datetime
    ("Terminé", "Terminé"), ("a\nb\r\nc", "a b c"), ("#N/A", "#N/A"), ("", ""),
])
def test_a_cell_is_written_the_same_in_every_language(value, text):
    assert RF.cell_text(value) == text


def test_the_file_has_one_section_per_table_and_leaves_blank_rows_out():
    text = RF.file_text("v1 commit abc", [("Metrics_from_excel", ("Iteration-label", "Velocity"), [("It1", 3.0), ("It2", None)]),
                                          ("PIMetrics_from_excel", ("PI", "FeaturePredictability"), [(None, None)])])
    assert text == "\n".join([RF.TITLE, "Version: v1 commit abc", RF.INTRO, "",
                              "===== Metrics_from_excel (2 rows) =====", "Iteration-label | Velocity", "It1 | 3", "It2 | ",
                              "", "===== PIMetrics_from_excel (0 rows) =====", "PI | FeaturePredictability"]) + "\n"
