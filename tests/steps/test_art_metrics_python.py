"""Steps of features/art_metrics.feature: the Python path (no Excel) on the scenario art-metrics of the fake Jira.

The expected numbers come from tests/art_oracle.py, worked out by hand; nothing is computed with flow/ here.
"""
import datetime as dt

import pytest
from art_oracle import (CHAIN, DONE_A, DONE_B, FLOW_EFFICIENCY, FLOW_TIME_DAYS, LONG_STATUS, NOT_IN_SHEET, PI_OF_FEATURE, PIS, PLANNED,
                        SUBTASK_TEAM, SUBTASK_VELOCITY, VELOCITY)
from pytest_bdd import given, parsers, scenarios, then, when

from jira2dashboard import mock_workbook as M
from jira2dashboard import sheet_names as S
from jira2dashboard.flow.model import NOT_COMPUTABLE
from jira2dashboard.mockjira.scenarios import get
from jira2dashboard.mockjira.server import MOCK_EMAIL, MOCK_TOKEN, MockJira
from jira2dashboard.standalone import __main__ as extract
from jira2dashboard.standalone.proxy import Detected
from jira2dashboard.standalone.xlsx_read import read_sheets
from jira2dashboard.standalone.xlsx_write import Sheet, write_xlsx

scenarios("../features/art_metrics.feature")

TOLERANCE = 1e-9


@pytest.fixture
def world(tmp_path):
    return {"tmp": tmp_path, "values": {"ProxyServer": "DIRECT"}, "out": tmp_path / "jira2dashboard.xlsx", "log": tmp_path / "python.log"}


@pytest.fixture
def servers():
    started = []
    yield started
    for server in started:
        server.stop()


@given("le faux Jira du scénario art-metrics")
def _jira(world, servers):
    world["scenario"] = get("art-metrics")
    servers.append(MockJira(world["scenario"].dataset, credentials=(MOCK_EMAIL, MOCK_TOKEN)).start())
    world["jira"] = servers[-1]


@given(parsers.parse('le paramètre "{name}" vaut "{value}" dans le classeur de paramètres'))
def _value(world, name, value):
    world["values"][name] = value


@given("le faux Jira refuse la lecture des workflows")
def _no_workflows(world):
    world["jira"].fail_next("POST", "/rest/api/3/workflows/preview", 403, times=50)          # no project administrator right


@given("la feuille Workflows du classeur de paramètres est vide")
def _no_exception(world):
    world["no_exception"] = True


@when("je lance l'extraction Python sur ce scénario")
def _run(world):
    sheets = M.params_book(world["jira"].base_url, world["values"], world["scenario"])
    if world.get("no_exception"):
        sheets = [Sheet(s.name, s.header, []) if S.logical(s.name) == "Workflows" else s for s in sheets]
    book = write_xlsx(world["tmp"] / "params.xlsx", sheets)
    world["code"] = extract.main(["--workbook", str(book), "--out", str(world["out"]), "--log", str(world["log"])],
                                 sleep=lambda seconds: None, detect=lambda url: Detected("", "", "direct (test)"))
    world["log_text"] = world["log"].read_text(encoding="utf-8") if world["log"].exists() else ""


@then(parsers.parse("elle se termine avec le code {code:d}"))
def _code(world, code):
    assert world["code"] == code, world["log_text"][-3000:]


def sheet(world, name: str) -> list[dict]:
    """The rows of a result sheet, by column name."""
    grids = read_sheets(world["out"])
    grid = grids[S.of(name)]
    return [dict(zip(grid[0], row + [None] * (len(grid[0]) - len(row)))) for row in grid[1:]]


def close(value, expected) -> bool:
    return value is not None and abs(float(value) - expected) < TOLERANCE


@then("la feuille PIMetrics donne pour les 4 PI 6 prévues et 6, 5, 3 et 4 faites")
def _pimetrics_a(world):
    rows = sheet(world, "PIMetrics")
    assert [r["PI"] for r in rows] == list(PIS) + list(NOT_IN_SHEET)
    assert [(r["FeaturesPlanned"], r["FeaturesDone"]) for r in rows[:4]] == [(PLANNED[pi], DONE_A[pi]) for pi in PIS]
    assert [(r["FeaturesPlanned"], r["FeaturesDone"] or "", r["FeaturePredictability"]) for r in rows[4:]] == [
        (n, "", NOT_COMPUTABLE) for n in NOT_IN_SHEET.values()]


@then("la feuille PIMetrics donne pour les 4 PI 6 prévues et 6, 5, 3 et 5 faites")
def _pimetrics_b(world):
    rows = sheet(world, "PIMetrics")
    assert [(r["FeaturesPlanned"], r["FeaturesDone"]) for r in rows[:4]] == [(PLANNED[pi], DONE_B[pi]) for pi in PIS]


@then("la Feature Predictability des PI est 100 %, 83,33 %, 50 % et 66,67 %")
def _ratios(world):
    got = [r["FeaturePredictability"] for r in sheet(world, "PIMetrics")]
    assert all(close(value, expected) for value, expected in zip(got, (1.0, 5 / 6, 3 / 6, 4 / 6))), got


@then("la feuille Metrics a pour chaque équipe une ligne par PI, avec ses dates")
def _metric_rows(world):
    rows = sheet(world, "Metrics")
    assert [(r["PI"], r["Team"]) for r in rows] == [(pi, team) for pi in PIS for team in ("ART", SUBTASK_TEAM)]
    serial = {pi: tuple((dt.date.fromisoformat(d) - dt.date(1899, 12, 30)).days for d in dates) for pi, dates in PIS.items()}
    assert {r["PI"]: (float(r["PIStart"]), float(r["PIEnd"])) for r in rows} == serial          # date serials, as Excel keeps them


@then("la vélocité par PI est celle du scénario")
def _velocity(world):
    rows = {r["PI"]: r["Velocity"] for r in sheet(world, "Metrics") if r["Team"] == "ART"}
    assert rows == VELOCITY


@then("l'équipe TTT a la vélocité de ses sous-tâches par PI")
def _subtask_velocity(world):
    rows = {r["PI"]: r["Velocity"] for r in sheet(world, "Metrics") if r["Team"] == SUBTASK_TEAM}
    assert rows == SUBTASK_VELOCITY


@then("chaque PI a un Flow Time de 8 jours et le Flow Efficiency de son PI")
def _flow_time_and_efficiency(world):
    rows = [r for r in sheet(world, "Metrics") if r["Team"] == "ART"]
    assert [r["PI"] for r in rows] == list(VELOCITY)                       # every PI releases (VELOCITY: none is 0)
    for r in rows:
        pi = r["PI"]
        assert close(r["FlowTimeMedian"], FLOW_TIME_DAYS) and close(r["FlowTimeP85"], FLOW_TIME_DAYS), (pi, r["FlowTimeMedian"])
        assert close(r["FlowEfficiency"], FLOW_EFFICIENCY[pi]), (pi, r["FlowEfficiency"])
        assert close(r["DistDoneFeature"], 1.0), pi


@then("chaque statut dure en moyenne 1 jour, 2 jours pour le statut long du PI de la Feature")
def _status_durations(world):
    durations: dict[tuple[str, str], list[float]] = {}
    for r in sheet(world, "StatusIntervals"):
        if r["LeftUtc"] in (None, ""):
            continue                                                       # the visit still open: todo is behind, deferred has no end
        number = int(r["Key"].rsplit("-", 1)[1])
        if number > 25:
            continue                                                       # a sub-task of the Program (not a Feature): its own durations
        durations.setdefault((PI_OF_FEATURE[number], r["Status"]), []).append(float(r["DurationDays"]))
    assert {status for _pi, status in durations} >= set(CHAIN) | {"todo"}
    for (pi, status), days in durations.items():
        if status == "todo":
            continue                                                       # the wait in the backlog before the chain: not a cycle time
        expected = 2.0 if status == LONG_STATUS[pi] else 1.0
        assert all(abs(d - expected) < 1e-6 for d in days), (pi, status, days)


# --- no start status, no Wait status (AL, 2026-11-22) ------------------------------------------------------------------------------------------

@then("Flow Time, Flow Efficiency et Flow Load de l'ART ne sont calculables dans aucun PI")
def _not_computable(world):
    rows = [r for r in sheet(world, "Metrics") if r["Team"] == "ART"]
    assert len(rows) == len(VELOCITY)
    for column in ("FlowTimeMedian", "FlowTimeP85", "FlowEfficiency", "FlowLoadAverage", "FlowLoadEnd"):
        assert {r[column] for r in rows} == {"not computable"}, column
    assert {r["Load"] for r in sheet(world, "DailyLoad") if r["Team"] == "ART"} <= {None, ""}          # no day: never a false 0


@then("chaque Feature livrée est hors du Flow Time faute de statut de départ dans les règles")
def _left_out(world):
    from art_oracle import NO_START_REASON, NO_START_RELEASED
    done = [r for r in sheet(world, "ItemFlow") if r["Account"] == "Done in a PI" and r["Team"] == "ART"]      # the sub-tasks TTT-26..28: team TTT
    assert len(done) == NO_START_RELEASED and {r["WhyNotInFlowTime"] for r in done} == {NO_START_REASON}


@then("le journal et la feuille Run disent pourquoi, avec les codes calculés à la main")
def _told(world):
    from art_oracle import NO_START_HEALTH, NO_START_WARNINGS
    assert all(w in world["log_text"] for w in NO_START_WARNINGS), world["log_text"][-3000:]
    health = next(r[1] for r in read_sheets(world["out"])[extract.RUN_SHEET] if r and r[0] == "Health")
    assert all(field in health for field in NO_START_HEALTH), health


@then("la Reconciliation demande de revoir le statut de départ et le statut Wait")
def _controls(world):
    from art_oracle import NO_START_CONTROLS
    rows = {r["Control"]: (r["Expected"], r["Found"], r["Result"]) for r in sheet(world, "Reconciliation")}
    assert {name: rows[name] for name in NO_START_CONTROLS} == NO_START_CONTROLS


@then("la feuille FlowTimeCheck de l'ART est celle calculée à la main")
def _flow_time_check(world):
    from art_oracle import FLOW_TIME_CHECK
    flow_time_check_of(world, FLOW_TIME_CHECK)


@then("la feuille FlowTimeCheck de l'ART est celle calculée à la main, sans statut de départ")
def _flow_time_check_no_start(world):
    from art_oracle import FLOW_TIME_CHECK_NO_START
    flow_time_check_of(world, FLOW_TIME_CHECK_NO_START)


def flow_time_check_of(world, expected):
    got = {r["PI"]: tuple(r[c] if r[c] is not None else "" for c in ("Done", "ExclReopened", "ExclNoStartRule", "ExclNeverStarted",
                                                                                    "ExclBackToBacklog", "Counted", "Gap", "Reason"))
           for r in sheet(world, "FlowTimeCheck") if r["Team"] == "ART"}
    assert got == expected, {k: (got.get(k), v) for k, v in expected.items() if got.get(k) != v}


@then("la feuille FlowEfficiencyCheck de l'ART est celle calculée à la main")
def _flow_efficiency_check(world):
    from art_oracle import FLOW_EFFICIENCY_CHECK
    flow_efficiency_check_of(world, FLOW_EFFICIENCY_CHECK)


@then("la feuille FlowEfficiencyCheck de l'ART est celle calculée à la main, sans statut Wait")
def _flow_efficiency_check_no_wait(world):
    from art_oracle import FLOW_EFFICIENCY_CHECK_NO_START
    flow_efficiency_check_of(world, FLOW_EFFICIENCY_CHECK_NO_START)


@then("la feuille FlowEfficiencyCheck de l'ART est celle calculée à la main, sans statut Wait mais avec un début")
def _flow_efficiency_check_no_wait_but_a_start(world):
    from art_oracle import FLOW_EFFICIENCY_CHECK_NO_WAIT
    flow_efficiency_check_of(world, FLOW_EFFICIENCY_CHECK_NO_WAIT)


def flow_efficiency_check_of(world, expected):
    got = {r["PI"]: tuple("" if r[c] is None else r[c] for c in ("Counted", "WithUnclassified", "ActiveDays", "WaitDays", "WaitStatuses",
                                                                           "Efficiency", "Gap", "Reason"))
           for r in sheet(world, "FlowEfficiencyCheck") if r["Team"] == "ART"}
    assert set(got) == set(expected)
    for label, want in expected.items():
        assert all((abs(g - w) < 1e-9) if isinstance(w, (int, float)) and not isinstance(w, bool) and w != "" else g == w
                   for g, w in zip(got[label], want)), (label, got[label], want)


@then("la feuille FlowLoadCheck de l'ART est celle calculée à la main")
def _flow_load_check(world):
    from art_oracle import FLOW_LOAD_CHECK
    flow_load_check_of(world, FLOW_LOAD_CHECK)


@then("la feuille FlowLoadCheck de l'ART est celle calculée à la main, sans statut de départ")
def _flow_load_check_no_start(world):
    from art_oracle import FLOW_LOAD_CHECK_NO_START
    flow_load_check_of(world, FLOW_LOAD_CHECK_NO_START)


def flow_load_check_of(world, expected):
    got = {r["PI"]: (tuple("" if r[c] is None else r[c] for c in ("Days", "DaysMeasured", "StartStatuses", "Gap", "Reason")),
                                  "" if r["Average"] is None else r["Average"], "" if r["AtEnd"] is None else r["AtEnd"]) for r in sheet(world, "FlowLoadCheck") if r["Team"] == "ART"}
    assert {label: figures for label, (figures, _average, _end) in got.items()} == expected
    computable = {label: (average != "", at_end != "") for label, (_figures, average, at_end) in got.items()}
    assert set(computable.values()) == ({(False, False)} if "no start status" in next(iter(expected.values()))[4] else {(True, True)}), computable


@then("la feuille FlowDistCheck de l'ART est celle calculée à la main")
def _flow_distribution_check(world):
    from art_oracle import FLOW_DISTRIBUTION_CHECK as expected
    from jira2dashboard.flow.metrics import BUCKETS
    got = {r["PI"]: (r["Done"], tuple(r[b] for b in BUCKETS), r["Gap"], "" if r["Reason"] is None else r["Reason"],
                                  "" if r["Note"] is None else r["Note"]) for r in sheet(world, "FlowDistCheck") if r["Team"] == "ART"}
    assert got == expected, {k: (got.get(k), v) for k, v in expected.items() if got.get(k) != v}
