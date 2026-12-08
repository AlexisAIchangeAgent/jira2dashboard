"""Steps of features/flow_excel.feature (the Excel formulas against the Python reference, cell by cell), of
features/jira_config.feature (what 1. Extract from Jira takes from the configuration of Jira) and of
features/first_use.feature (the first steps, the sheet Manual and the column Mandatory of Config)."""
import dataclasses
import datetime as dt
import gc
import os
import re
import time
from pathlib import Path

import pytest
import pywintypes
from pytest_bdd import given, parsers, scenarios, then, when

from jira2dashboard import sheet_names as S
from jira2dashboard import manual, mock_workbook
from jira2dashboard.build_workbook import build_delivery
from jira2dashboard.excel import com
from jira2dashboard.params import controls
from jira2dashboard.flow import blueprint, sheets
from jira2dashboard.flow import dashboard_spec as D
from jira2dashboard.flow.formulas import AS_OF_USED, CHANGELOG_RAW, METRICS_KEYS
from jira2dashboard.flow.itemflow import item_flow
from jira2dashboard.flow.cumulative_flow import band_statuses, cumulative_flow
from jira2dashboard.flow.load import daily_load, snapshot_days
from jira2dashboard.flow.metrics import BUCKETS, feature_predictability, flow_metrics
from jira2dashboard.flow.model import NOT_COMPUTABLE, Period, Rules, work_type_bucket
from jira2dashboard.flow.checks import CHECKS, IDS, PER_ISSUE, CheckSettings, Moves, fill_rates, run_checks
from jira2dashboard.mockjira.anomalies import EARLIER_PI, PI, PI_WINDOW, UNDATED_PI, with_anomalies
from jira2dashboard.mockjira.flow_adapter import jira_rules, jira_workflows, to_flow_issues
from jira2dashboard.mockjira.generator import generate
from jira2dashboard.mockjira.server import MockJira
import art_oracle as art
from jira2dashboard.params.model import load_all, mandatory_parameters
from jira2dashboard.mockjira.generator import filter_of, project_keys
from jira2dashboard.paths import INTER_DIR
from jira2dashboard.standalone.results import data_check_rows

scenarios("../features/flow_excel.feature")
scenarios("../features/jira_config.feature")             # same workbook and fake Jira steps
scenarios("../features/first_use.feature")
scenarios("../features/config_controls.feature")          # the controls of the sheet Config, AsOf empty = the clock of Jira

WORKER = os.environ.get("PYTEST_XDIST_WORKER", "")       # gw0, gw1... when the module runs under pytest-xdist (`-n 3`), "" otherwise
# Each worker builds and opens its OWN workbook, in its own folder: the VBA log (folder logs next to the workbook) and the files of the scenarios are then never shared.
TARGET = INTER_DIR / f"flow_{WORKER}" / "flow_workbook.xlsm" if WORKER else INTER_DIR / "flow_workbook.xlsm"
TOLERANCE = 1e-6                    # days (0.09 s): Excel dates are doubles, the reference works in whole seconds


@pytest.fixture(scope="module")
def built_workbook():
    """The workbook to deliver, built once per module by the same code as `run.ps1 build` (no test module in it)."""
    TARGET.parent.mkdir(parents=True, exist_ok=True)
    build_delivery(TARGET)
    return TARGET


def excel_scope(fixture_name, config):
    """A fresh Excel per scenario; J2D_ONE_EXCEL=1 shares one Excel across the module (the stress setup of the open defect, CLAUDE.md)."""
    return "module" if os.environ.get("J2D_ONE_EXCEL") == "1" else "function"


@pytest.fixture(scope=excel_scope)
def flow_workbook(built_workbook):
    """A fresh Excel per scenario, on the workbook as built: each scenario stands alone. One Excel for the whole module
    (several extractions and builds in one process) crashed in about 2 runs out of 5 (open defect, CLAUDE.md)."""
    holder = {}
    with com.excel_session() as app:
        app.AutomationSecurity = com.MSO_AUTOMATION_SECURITY_LOW
        holder["wb"] = app.Workbooks.Open(str(built_workbook.resolve()))
        code = holder["wb"].VBProject.VBComponents(holder["wb"].CodeName).CodeModule
        assert "AbortExtraction" in code.Lines(1, code.CountOfLines)       # closing the workbook drops a pending slice
        yield holder                                                     # its logs: keep_excel_logs (tests/conftest.py)
        holder.pop("wb").Close(False)
        del app
        gc.collect()


@pytest.fixture
def world():
    return {}


@pytest.fixture
def jira_server():
    servers = []

    def start(dataset, **options):
        servers.append(MockJira(dataset, **options).start())
        return servers[-1]
    yield start
    for server in servers:
        server.stop()


def set_config(wb, name, value):
    ws = wb.Worksheets(S.of("Config"))
    row = next(r for r in range(2, 100) if ws.Cells(r, 1).Value == name)
    cell = ws.Cells(row, 2)
    cell.Value = controls.checkbox_value(value) if isinstance(cell.Value, bool) else com.as_cell(value)      # a check box takes a boolean


def date_or_none(value):
    return None if value in ("", None) else value


def same_moment(excel, expected: dt.datetime | None) -> bool:
    if expected is None:
        return excel in ("", None)
    return excel not in ("", None) and abs(excel - com.to_excel_serial(expected)) < TOLERANCE


def same_number(excel, expected) -> bool:
    if expected is None:
        return excel in ("", None)
    return excel not in ("", None) and not isinstance(excel, str) and abs(excel - expected) < TOLERANCE


def same_figure(excel, expected) -> bool:
    """A metric: the text 'not computable' on both sides, or numbers that agree."""
    if expected == NOT_COMPUTABLE:
        return excel == NOT_COMPUTABLE
    return not isinstance(excel, str) and abs(excel - expected) < TOLERANCE


def table_dicts(wb, name):
    """The rows of a table as dicts. Through retry: right after a macro (3. Draw the charts) Excel may still refuse a call for a moment
    (2026-11-29: "Corriger la feuille Workflows" failed 7 runs in 7 on the reading of Metrics, RPC_E_CALL_REJECTED)."""
    header, rows = retry(lambda: sheets.read_table(wb, name, name))
    return [dict(zip(header, row)) for row in rows]


# --- given -------------------------------------------------------------------------------------------

@given(parsers.parse("un faux Jira avec {n:d} tickets générés avec les projets des paramètres"))
def _jira(world, jira_server, n):
    world["dataset"] = generate(seed=11, issues=n, projects=project_keys())
    world["jira"] = jira_server(world["dataset"], credentials=("me@example.com", "tok-123"))


@given(parsers.parse('un faux Jira avec {n:d} tickets générés dont les dates de changelog sont sous la clé "{key}" au format "{form}"'))
def _jira_with_another_date_key(world, jira_server, n, key, form):
    """The date of a history under another label and format: the workbook finds it by its value (modJira.FindDateKey)."""
    world["dataset"] = generate(seed=11, issues=n, projects=project_keys())
    world["jira"] = jira_server(world["dataset"], credentials=("me@example.com", "tok-123"), changelog_date=(key, form))


@given(parsers.parse("un faux Jira de {n:d} tickets qui sert un mauvais compte comme Jira Cloud, en visiteur inconnu aux listes vides"))
def _anonymous_jira(world, jira_server, n):
    """JRACLOUD-82932 (AL, 2026-11-26): Jira Cloud answers a wrong Email or ApiToken with 200 and empty lists; only myself says 401."""
    world["dataset"] = generate(seed=11, issues=n, projects=project_keys())
    world["jira"] = jira_server(world["dataset"], credentials=("me@example.com", "tok-123"), anonymous=True)


@given(parsers.parse("un faux Jira lent avec {n:d} tickets générés avec les projets des paramètres"))
def _slow_jira(world, jira_server, n):
    world["dataset"] = generate(seed=11, issues=n, projects=project_keys())
    world["jira"] = jira_server(world["dataset"], credentials=("me@example.com", "tok-123"), delay=0.15, page_clamp=5)


@given(parsers.parse("un faux Jira avec {n:d} tickets générés et les anomalies de données connues"))
def _jira_with_anomalies(world, jira_server, n):
    dataset, world["anomalies"] = with_anomalies(generate(seed=11, issues=n, projects=project_keys()), project_keys())
    world["dataset"] = dataset
    world["jira"] = jira_server(dataset, credentials=("me@example.com", "tok-123"))


@given(parsers.parse('le classeur à livrer dont la feuille Config pointe sur ce faux Jira avec FlowLoadMode "{mode}"'))
def _config(world, flow_workbook, mode):
    wb = world["wb"] = flow_workbook["wb"]
    for name, value in {"BaseUrl": world["jira"].base_url, "Email": "me@example.com", "ApiToken": "tok-123",
                        "Filter": filter_of(project_keys()), "WorkTypeField": world["dataset"].fields.work_type, "FlowLoadMode": mode,
                        "AsOf": f"{world['dataset'].as_of:%Y-%m-%d %H:%M}"}.items():
        set_config(wb, name, value)


@given(parsers.parse("un premier calcul sur un faux Jira de {n:d} tickets a déjà rempli le classeur"))
def _first_run(world, jira_server, n):
    """The workbook holds the results of a bigger extraction: the next one must replace them and leave nothing over."""
    wb, first = world["wb"], generate(seed=11, issues=n, projects=project_keys())
    server = jira_server(first, credentials=("me@example.com", "tok-123"))
    set_config(wb, "BaseUrl", server.base_url)
    set_config(wb, "AsOf", f"{first.as_of:%Y-%m-%d %H:%M}")
    wb.Application.Run(f"'{wb.Name}'!modActions.ExtractAndCompute")
    assert len(table_dicts(wb, "Issues")) == n
    set_config(wb, "BaseUrl", world["jira"].base_url)
    set_config(wb, "AsOf", f"{world['dataset'].as_of:%Y-%m-%d %H:%M}")


FIELD_IDS = mock_workbook.FIELD_IDS          # Config parameter -> attribute of dataset.fields


def put_pis(wb, rows):
    ws = wb.Worksheets(S.of("PIs"))
    ws.Range("A2:C20").ClearContents()
    for n, (name, start, end) in enumerate(rows, start=2):
        ws.Cells(n, 1).Value = com.as_cell(name)
        for column, moment in ((2, start), (3, end)):
            if moment is not None:                                  # None: a PI without dates (AL, 2026-11-25)
                ws.Cells(n, column).Value2 = com.to_excel_serial(moment)




@given("les champs Jira des contrôles, la fenêtre du PI et un PI sans dates sont renseignés dans les feuilles Config et PIs")
def _check_fields(world):
    ids = {name: getattr(world["dataset"].fields, attr) for name, attr in FIELD_IDS.items()}
    for name, value in ids.items():
        set_config(world["wb"], name, value)
    put_pis(world["wb"], [(UNDATED_PI, None, None), (PI, *PI_WINDOW)])
    world["typed_pis"] = (UNDATED_PI, PI)
    added = tuple((name, "no dates") for name in pis_from_jira(world))      # the PIs of the Features that the sheet lacks: added by the extraction
    world["settings"] = dataclasses.replace(CheckSettings.from_params(), fields=ids | {}, pis={PI: PI_WINDOW},
                                            left_out_pis=((UNDATED_PI, "no dates"),) + added)
    world["periods"] = [Period(PI, *PI_WINDOW)]                       # the one PI of good dates: the rows of Metrics


@given("les champs Jira des contrôles et la feuille PIs sont vides, et le faux Jira refuse la liste de ses champs")
def _check_fields_empty(world):
    """1. Extract from Jira fills an empty field id from Jira (AL, 2026-12-07): with no list of fields, they stay empty (a refusal is no stop)."""
    world["jira"].fail_next("GET", "/rest/api/3/field", 403, times=10)
    for name in FIELD_IDS:
        set_config(world["wb"], name, "")
    put_pis(world["wb"], [])
    world["settings"] = dataclasses.replace(CheckSettings.from_params(), fields={n: "" for n in FIELD_IDS}, pis={})
    world["periods"] = []


@given("les PIs du faux Jira sont dans la feuille PIs")
def _pis(world):
    """The two PIs of the generated data, one after the other (mock_workbook.PIS): the periods of every metric; the PIs of an earlier run go."""
    mock_workbook.write_pis(world["wb"].Worksheets(S.of("PIs")), mock_workbook.PIS)
    world["periods"] = list(mock_workbook.PIS)
    world["settings"] = dataclasses.replace(CheckSettings.from_params(), pis={p.name: (p.start, p.end) for p in mock_workbook.PIS},
                                            fields=jira_field_ids(world))      # the scenario typed none: 1. Extract from Jira took them from Jira


# --- when --------------------------------------------------------------------------------------------

@when("j'exécute la macro Extraire et calculer du classeur")
def _extract_and_compute(world):
    wb = world["wb"]
    wb.Application.Run(f"'{wb.Name}'!modActions.ExtractAndCompute")
    reference(world)


def reference(world):
    """The Python reference of the data the fake Jira holds, for the steps that compare with the workbook."""
    rules, as_of = jira_rules(world["dataset"]), world["dataset"].as_of          # Jira's catalog under the exceptions, as the workbook makes them
    world["rules"] = rules
    world["items"] = [item_flow(i, as_of, rules) for i in to_flow_issues(world["dataset"])]


BUSY = (-2147418111, -2147417846)               # Excel is running a macro slice: the call is rejected, try again


def retry(call):
    """Run a COM call between two slices of the extraction: Excel refuses calls while a slice runs."""
    last = None
    for _ in range(400):
        try:
            return call()
        except AttributeError as err:                                    # a busy Excel also fails the lookup of a name
            last = err
            time.sleep(0.02)
        except pywintypes.com_error as err:
            if err.hresult not in BUSY:
                raise
            last = err
            time.sleep(0.02)
    raise TimeoutError("Excel stayed busy") from last                    # the real error stays visible


def put(dash, value):
    dash.Range("R1").Value = value


def macro(world, name):
    """Application.Run of a modActions macro. The Application proxy and the workbook name are read once per scenario:
    each wb.Application is one more COM call (and a type lookup) for an Excel that is running the job."""
    if "app" not in world:
        wb = world["wb"]
        world["app"], world["prefix"] = wb.Application, f"'{wb.Name}'!modActions."
    app, prefix = world["app"], world["prefix"]
    return retry(lambda: app.Run(prefix + name))


def status_and_bar(world):
    """(status text, bar as a fraction of its width) in one call: between two slices Excel answers only a few calls."""
    bar, _sep, text = macro(world, "ProgressSnapshot").partition("|")
    return text, float(bar)


POLL_S = 0.25        # a human pace: fewer COM calls into the Excel that runs the job


def wait_for(world, done, seconds=180):
    """Poll the status cell and the bar until done(status) is true; returns the (status, bar) samples."""
    samples, deadline = [], time.time() + seconds
    while time.time() < deadline:
        try:
            samples.append(status_and_bar(world))
        except Exception as err:                              # noqa: BLE001 - say where the run was when Excel went away
            raise RuntimeError(f"{err!r}; the last samples: {samples[-4:]} (Excel gone? check the EXCEL.EXE exit code: "
                               "CLAUDE.md, open defect)") from err
        if done(samples[-1][0]):
            return samples
        time.sleep(POLL_S)
    raise TimeoutError(samples[-3:])


@when("je clique sur le bouton « 1. Extract from Jira » sans attendre la fin")
def _click(world, request):
    request.addfinalizer(lambda: macro(world, "AbortExtraction"))        # no slice must outlive the scenario
    world["before"] = {name: len(table_dicts(world["wb"], name)) for name in ("Issues", "ItemFlow")}         if "items" in world else None
    world["log_from"] = log_file(world).stat().st_size if log_file(world).exists() else 0
    macro(world, "BtnExtract")
    reference(world)


@when("je clique sur « 2. Compute the metrics » puis sur « 3. Draw the charts »")
def _compute_and_draw(world):
    """The two steps that never call Jira, one go each (AL, 2026-11-22)."""
    world["requests_before"] = len(world["jira"].requests) if "jira" in world else None
    macro(world, "BtnComputeMetrics")
    world["computed"] = macro(world, "ProgressSnapshot").partition("|")[2]
    macro(world, "BtnDrawCharts")
    world["status"] = macro(world, "ProgressSnapshot").partition("|")[2]


@then("le calcul puis le dessin se terminent et les résultats sont complets")
def _drawn(world):
    assert world["computed"].startswith("Computed | Figures: "), world["computed"]
    assert world["status"].startswith("Drawn | Charts: "), world["status"]
    wb = world["wb"]
    assert wb.Worksheets(S.of("ItemFlow")).ListObjects("ItemFlow").ListRows.Count == len(world["items"])
    assert wb.Worksheets(S.of("Charts")).ChartObjects().Count == len(D.CHARTS) == 8


@when("j'annule dès que la barre a avancé")
def _cancel(world):
    world["samples"] = wait_for(world, lambda text: text.startswith("Reading") and "page 2" in text or text.startswith("Extracted"))
    assert not world["samples"][-1][0].startswith("Extracted"), "the extraction ended before the cancel"
    macro(world, "BtnCancelExtraction")
    world["samples"] += wait_for(world, lambda text: text.startswith(("Cancelled", "Stopped", "Extracted")))


@then("la barre de progression avance sans reculer, le classeur répond entre deux tranches et l'extraction se termine")
def _progress(world):
    wb, dash = world["wb"], world["wb"].Worksheets(S.of("Dashboard"))
    ticks = checks = 0

    def usable(text):
        nonlocal ticks, checks
        ticks += 1
        if ticks % 10 == 1:                                              # a cell can be written while the job runs
            checks += 1
            retry(lambda: put(dash, ticks))
            assert retry(lambda: dash.Range("R1").Value2) == ticks
        return text.startswith(("Extracted", "Stopped"))

    samples = wait_for(world, usable)
    assert checks >= 3, f"the workbook was written only {checks} times during the run"
    bars = [bar for _text, bar in samples]
    assert samples[-1][0].startswith("Extracted | Issues: "), samples[-1]
    assert "| Next: click 2. Compute the metrics" in samples[-1][0], samples[-1]
    assert bars == sorted(bars) and bars[-1] > 0.99, bars[-5:]
    assert len({round(b, 2) for b in bars}) >= 4, "the bar did not move step by step"
    kinds = {text.split(":")[0] for text, _bar in samples}
    assert "Reading Jira" in kinds, kinds        # the search has many slices; the other steps are one slice each (not always seen)
    dash.Range("R1").ClearContents()
    assert retry(lambda: wb.Worksheets(S.of("Issues")).UsedRange.Rows.Count) - 1 == len(world["items"])     # the raw sheet: the tables come with 2.


def status_rows(world) -> list[tuple[str, str]]:
    """The rows under the status cell of the Dashboard: (name in column A, value in column B), up to the first empty row."""
    dash = world["wb"].Worksheets(S.of("Dashboard"))
    first = dash.Range(D.STATUS_CELL)
    rows = []
    for offset in range(1, D.STATUS_ROWS + 1):
        name, value = dash.Cells(first.Row + offset, 1).Value, dash.Cells(first.Row + offset, 2).Value
        if name is None and value is None:
            break
        if isinstance(value, float) and value.is_integer():
            value = int(value)                                  # a whole number is written as a number (COM reads 9.0)
        rows.append(("" if name is None else str(name), "" if value is None else str(value)))
    return rows


def log_file(world) -> Path:
    """modLog.LogFile: the folder logs next to the workbook."""
    return Path(world["wb"].Path) / "logs" / "jira2dashboard.log"


TIMED = re.compile(r" \| \d+\.\d{3} s$")                       # "END ... | 0.235 s", "RUN end ok | 11.834 s"


def logged_run(world, how: str | tuple[str, ...]) -> tuple[list[list[str]], str]:
    """The lines of the run(s) in the log since world["log_from"] ([KIND, text]) and their text, checked for what every run
    gives to debug it: its RUN line, then its inputs (PARAM, no value of the client), then steps that each end before the
    next with their time, and RUN end ok with the time of the run. `how` a tuple: one run per button, in that order (the three steps)."""
    raw = log_file(world).read_bytes()
    start = world["log_from"] if len(raw) >= world["log_from"] else 0                 # a new file when the log was big
    text = raw[start:].decode("ascii")                                                  # plain ASCII, or this fails
    lines = [line.split(" ", 3)[2:] for line in text.splitlines()                      # date time KIND text
             if " RUN previous run did not end " not in line]                           # an earlier scenario crashed
    if isinstance(how, tuple):
        starts = [n for n, line in enumerate(lines) if line[0] == "RUN" and not line[1].startswith(("end ", "cancel"))]
        assert len(starts) == len(how), [lines[n] for n in starts]
        for n, (first, name) in enumerate(zip(starts, how)):
            check_run(lines[first:starts[n + 1] if n + 1 < len(starts) else len(lines)], name)
        return lines, text
    check_run(lines, how)
    return lines, text


def check_run(lines: list[list[str]], how: str) -> None:
    """One run of the log: see logged_run."""
    kinds = [kind for kind, *_ in lines]
    assert lines[0][0] == "RUN" and lines[0][1].startswith(how + " | Excel "), lines[0]
    assert re.search(r" \| jira2dashboard commit [0-9a-f]{7,}( with local changes)?, built \d{4}-\d\d-\d\d \d\d:\d\d$",
                     lines[0][1]), lines[0]                                              # the version written at build
    params = [rest[0] for kind, *rest in lines if kind == "PARAM"]
    assert params and kinds[1:1 + len(params)] == ["PARAM"] * len(params), kinds       # the inputs, right after RUN
    assert {"ApiToken = (set)", "Email = (set)", "BaseUrl = (set)"} <= set(params), params
    assert any(p.startswith("AsOf = 2026-") for p in params), params                   # AsOf and the field ids in clear
    assert any(p in params for p in ("FlowLoadMode = A", "FlowLoadMode = B")), params   # a setting of the tool, in clear
    assert any(p.startswith("sheet Workflows = ") and p.endswith(" rows") for p in params), params      # 3 rows: the scenario art-metrics
    assert lines[-1][0] == "RUN" and TIMED.search(" " + lines[-1][1]) and lines[-1][1].startswith("end ok | "), lines[-1]
    steps = [k for k in kinds[1 + len(params):-1] if k not in ("WARN", "INFO")]            # a WARN (J2D-DATA-003) or an INFO is no step
    assert steps == ["BEGIN", "END"] * (len(steps) // 2), kinds                          # each step ends before the next
    ends = [rest[0] for kind, *rest in lines if kind == "END"]
    assert all(TIMED.search(end) for end in ends), ends[:3]                             # each step gives its time


@then("la feuille Steps montre chaque étape avec son statut et son temps")
def _steps_sheet(world):
    rows = sheet_rows(world["wb"], "Steps")
    assert rows and list(rows[0]) == ["Step", "Status", "Time elapsed (s)", "Error code"], rows[:1]
    assert {r["Status"] for r in rows} == {"done"}, [r for r in rows if r["Status"] != "done"]      # none left running
    assert all(isinstance(r["Time elapsed (s)"], float) and r["Time elapsed (s)"] >= 0 for r in rows)
    steps = [r["Step"] for r in rows]
    assert any(s.startswith("search page 1") for s in steps) and any(s.startswith("changelogs from issue") for s in steps), steps


STEPS = ("button 1. Extract from Jira", "button 2. Compute the metrics", "button 3. Draw the charts")     # the runs of the three buttons


@then("le journal local décrit l'exécution étape par étape, avec ses paramètres et le temps de chaque étape, sans jeton, "
      "adresse ni réponse de Jira")
def _log(world):
    lines, text = logged_run(world, STEPS)
    begun = [rest[0] for kind, *rest in lines if kind == "BEGIN"]
    for name in ("search page 1", "changelogs from issue 1 of 150", "raw sheets: write Issues 150", "raw sheets: write StatusIntervals",
                 "status rules", "flow sheets: tables", "flow sheets: charts"):
        assert any(b.startswith(name) for b in begun), (name, begun[:5])      # the write of each table is a step of its own
    for secret in ("tok-123", "me@example.com", "127.0.0.1", "http", "{"):
        assert secret not in text, secret


@then("le journal local dit ce que Jira a envoyé et que chaque colonne écrite a le type de son étiquette")
def _wire_and_types(world):
    """The lines that show a failure such as v0.7.0 at once: the JSON type Jira sent for each field read, then the check of the first
    filled cell of each column; a clean run has no J2D-DATA-004..013 line."""
    lines, text = logged_run(world, STEPS)
    assert " INFO wire types issue | id string, key string, fields.created string, fields.resolutiondate string, fields.status.name string" in text
    assert " INFO wire types configured fields | WorkTypeField string, SprintField array, StoryPointsField number" in text   # ids from Jira
    assert " INFO wire types changelog | id string, created number, fieldId string, from string, to string" in text      # epoch ms, as Jira
    assert re.search(r" INFO column types \| tables \d \| columns \d+ \| checked \d+ \| problems 0\r?\n", text), text[-600:]
    assert " INFO types Issues | rows 150 | filled: Key 150, Id 150" in text
    assert " INFO types Changelog | rows " in text and re.search(r" INFO column types \| tables [3-5] ", text), text[-600:]   # Changelog is a plain range: read too
    assert not re.search(r"J2D-DATA-0(0[4-9]|1[0-3])", text), [line for line in text.splitlines() if "J2D-DATA" in line]
    begun = [rest[0] for kind, *rest in lines if kind == "BEGIN"]
    assert "column types" in begun, begun
    assert " | Column types: " not in macro(world, "ProgressSnapshot").partition("|")[2]


@when("je remplace la première date de création de la feuille Issues par un nombre de millisecondes")
def _break_created(world):
    ws = world["wb"].Worksheets(S.of("Issues"))
    column = list(ws.Range(ws.Cells(1, 1), ws.Cells(1, 30)).Value[0]).index("CreatedUtc") + 1
    cell = ws.Cells(2, column)
    com.put_en_us(cell, "NumberFormat", "General")                                  # the cell had the date format of the column
    cell.Value2 = 1761134538011.0
    world["broken"] = (column, cell.Address.replace("$", ""))                       # "F2"


@when("je remplace la première date de la feuille Changelog par un nombre de millisecondes")
def _break_changelog_created(world):
    """The sheet Changelog is a plain range (no table): the check must read it all the same."""
    ws = world["wb"].Worksheets(S.of("Changelog"))
    column = list(ws.Range(ws.Cells(1, 1), ws.Cells(1, 12)).Value[0]).index("CreatedUtc") + 1
    cell = ws.Cells(2, column)
    com.put_en_us(cell, "NumberFormat", "General")
    cell.Value2 = 1761134538011.0
    world["broken_changelog"] = cell.Address.replace("$", "")                      # "D2"


@then("la vérification des types nomme les colonnes Issues.CreatedUtc et Changelog.CreatedUtc avec le code J2D-DATA-004 et sa cause")
def _types_named(world):
    wb = world["wb"]
    field = wb.Application.Run(f"'{wb.Name}'!modHealth.HealthFields", wb)
    assert " | Column types: 2 column(s), first Issues.CreatedUtc expected datetime found number; Changelog.CreatedUtc expected datetime found number" in field, field
    text = log_file(world).read_bytes().decode("ascii")
    cell_changelog = world["broken_changelog"]
    assert f" WARN J2D-DATA-004 | Changelog.CreatedUtc | expected datetime | found number | source histories[].created | first filled {cell_changelog}\r\n" in text, [l for l in text.splitlines() if "J2D-DATA-004" in l]
    cell = world["broken"][1]
    assert f" WARN J2D-DATA-004 | Issues.CreatedUtc | expected datetime | found number | source fields.created | first filled {cell}\r\n" in text
    assert " INFO J2D-DATA-004 | Issues.CreatedUtc | rows 60, filled 60, empty 0 | kinds in first 20: date x 19, number x 1 | " \
           "value shape Double:9999999999999 | cell format General\r\n" in text, [l for l in text.splitlines() if "J2D-DATA-004" in l]
    assert " INFO J2D-DATA-004 | Issues.CreatedUtc | hint: 13 digits: epoch milliseconds, Jira sent a number" in text
    assert [t for t in table_dicts(wb, "Issues")][0]["CreatedUtc"] == 1761134538011                   # the run went on: the data is there


@then("les résultats du premier calcul sont conservés et l'état dit « Cancelled »")
def _cancelled(world):
    text, bar = world["samples"][-1]
    assert text.startswith("Cancelled"), text
    assert {name: len(table_dicts(world["wb"], name)) for name in ("Issues", "ItemFlow")} == world["before"]
    assert bar == pytest.approx(0, abs=0.01)


@when(parsers.parse('je passe FlowLoadMode à "{mode}" dans la feuille Config'))
def _switch_mode(world, mode):
    set_config(world["wb"], "FlowLoadMode", mode)
    world["wb"].Application.CalculateFull()


# --- then --------------------------------------------------------------------------------------------

@then("aucune cellule des feuilles de flux ne montre une erreur Excel")
def _no_errors(world):
    assert sheets.error_cells(world["wb"]) == {}


# --- PIs missing or mistyped stop nothing (AL, 2026-12-06) ---------------------------------------------------------------------------

@given("la feuille PIs est vide")
def _pis_empty(world):
    put_pis(world["wb"], [])


@given(parsers.re(r'la feuille PIs a la ligne "(?P<pi>[^"]*)" avec Start "(?P<start>[^"]*)" et End "(?P<end>[^"]*)" en texte'))
def _pi_row_as_text(world, pi, start, end):
    """The cells as the person may leave them: a text (a pasted French date, an ISO date), never converted to a date by Excel."""
    ws = world["wb"].Worksheets(S.of("PIs"))
    ws.Range("A2:C20").ClearContents()
    for column, value in ((1, pi), (2, start), (3, end)):
        if value:
            ws.Cells(2, column).Value = "'" + value


@given(parsers.parse('la feuille PIs a "{header}" pour en-tête de sa colonne PI'))
def _pi_header(world, header):
    ws = world["wb"].Worksheets(S.of("PIs"))
    put_pis(world["wb"], [])
    ws.Cells(2, 1).Value, ws.Cells(2, 2).Value, ws.Cells(2, 3).Value = "'PI-1", "'2026-06-01", "'2026-09-01"     # a good row under a wrong header
    ws.Cells(1, 1).Value = header


@then("la feuille Issues a une ligne par ticket du faux Jira")
def _all_issues_read(world):
    assert issue_rows(world) == len(world["dataset"].issues)


@then("la table Metrics a une seule ligne par équipe, pour le PI « (no PI in the sheet PIs) », et chacune de ses mesures est un trou")
def _metrics_are_gaps(world):
    rows = table_dicts(world["wb"], "Metrics")
    assert [r["Team"] for r in rows] == team_names(world["dataset"]) and {r["PI"] for r in rows} == {D.NO_PI}, rows[:3]
    assert all(r["PIStart"] in ("", None) and r["PIEnd"] in ("", None) for r in rows)
    figures = [c for c in rows[0] if c not in METRICS_KEYS]
    assert all(r[c] in (NOT_COMPUTABLE, "", None) for r in rows for c in figures), [(c, rows[0][c]) for c in figures]


@then(parsers.parse('les champs de santé disent "{field}"'))
def _health_says(world, field):
    wb = world["wb"]
    health = wb.Application.Run(f"'{wb.Name}'!modHealth.HealthFields", wb)
    assert f" | {field}" in health, health


@then("la feuille StatusIntervals reproduit les intervalles de la référence Python")
def _intervals(world):
    excel = {}
    for row in table_dicts(world["wb"], "StatusIntervals"):
        excel.setdefault(row["Key"], []).append(row)
    assert len(excel) == len(world["items"]) > 50
    wrong = []
    for item in world["items"]:
        mine = excel[item.key]
        if len(mine) != len(item.intervals):
            wrong.append((item.key, "count", len(mine), len(item.intervals)))
            continue
        for got, want in zip(mine, item.intervals):
            ok = (got["Status"] == want.status and got["Category"] == want.category and got["Seq"] == want.seq
                  and same_moment(got["EnteredUtc"], want.entered) and same_moment(got["LeftUtc"], want.left)
                  and abs(got["DurationDays"] - want.duration_days) < TOLERANCE and got["IsOpen"] is want.is_open)
            if not ok:
                wrong.append((item.key, want.seq))
    assert wrong == [], wrong[:5]


@then("la table ItemFlow reproduit les calculs de la référence Python")
def _itemflow(world):
    excel = {row["Key"]: row for row in table_dicts(world["wb"], "ItemFlow")}
    assert set(excel) == {i.key for i in world["items"]}
    wrong = []
    for item in world["items"]:
        row = excel[item.key]
        checks = {
            "Team": row["Team"] == item.team,
            "WorkTypeBucket": row["WorkTypeBucket"] == work_type_bucket(item.work_type),
            "StartUtc": same_moment(row["StartUtc"], item.start),
            "FirstStartUtc": same_moment(row["FirstStartUtc"], item.first_start),
            "DoneUtc": same_moment(row["DoneUtc"], item.done),
            "RemovedUtc": same_moment(row["RemovedUtc"], item.removed),
            "FlowTimeDays": same_number(row["FlowTimeDays"], item.flow_time_days),
            "LeadTimeDays": same_number(row["LeadTimeDays"], item.lead_time_days),
            "ActiveDays": same_number(row["ActiveDays"], item.active_days),
            "WaitDays": same_number(row["WaitDays"], item.wait_days),
            "UnclassifiedDays": same_number(row["UnclassifiedDays"], item.unclassified_days),
            "BacklogReturns": row["BacklogReturns"] == item.backlog_returns,
            "Reopened": row["Reopened"] == item.reopened,
            "SkippedStart": row["SkippedStart"] == ("Y" if item.skipped_start else "N"),
            "Excluded": row["Excluded"] == (1 if item.excluded_from_flow_time else 0),
        }
        wrong += [(item.key, column, row[column]) for column, ok in checks.items() if not ok]
    assert wrong == [], wrong[:8]
    assert sum(1 for i in world["items"] if i.done) > 20 and any(i.backlog_returns and i.start for i in world["items"])


def expected_flags(world):
    """{key: ids} from the Python reference, with the field ids and PIs that the workbook was given."""
    return run_checks(to_flow_issues(world["dataset"]), world["dataset"].as_of, world["rules"], Moves.from_params(),
                      world["settings"])


def excel_flags(world):
    return {row["Key"]: {c for c in PER_ISSUE if row[c] == 1} for row in table_dicts(world["wb"], "ItemFlow")}


@then("la table PIMetrics et le graphique Feature Predictability donnent pour chaque PI les Features faites avant sa fin "
      "sur les Features planifiées")
def _feature_predictability(world):
    """AL's variant of Flow Predictability (2026-11-12): the table PIMetrics and ChartData against
    flow/metrics.feature_predictability."""
    expected = feature_predictability(to_flow_issues(world["dataset"]), world["items"], world["settings"])
    table = table_dicts(world["wb"], "PIMetrics")
    assert [row["PI"] for row in table] == [p.pi for p in expected], table
    for p, row in zip(expected, table):
        assert (row["FeaturesPlanned"], row["FeaturesDone"]) == (p.planned, "" if p.done is None else p.done), (p, row)
        ratio = row["FeaturePredictability"]
        assert ratio == p.ratio if p.ratio == NOT_COMPUTABLE else same_point(ratio, p.ratio), (p, row)
    assert [p.pi for p in expected if p.done is None] == [EARLIER_PI[0], UNDATED_PI]     # carried by Features: missing from the sheet, without dates
    names, labels, rows = chart_blocks(world["wb"], world)["feature_predictability"]
    assert names == ["ART"] and labels == [p.pi for p in expected], (names, labels)
    for p, row in zip(expected, rows):
        assert same_point(row[0], NA if p.ratio == NOT_COMPUTABLE else p.ratio), (p, row)
    assert any(p.planned > 0 for p in expected), expected                   # the PI of the anomalies holds Features


@then("le PI sans dates n'arrête pas le calcul : il est laissé de côté, DC18 ne juge pas ses Features et l'état le nomme")
def _undated_pi(world):
    """AL, 2026-11-25: a PI of the sheet PIs with no Start and no End no longer stops the compute (J2D-CFG-013). The PIMetrics row of that PI
    (after the dated one, as a PI the sheet lacks) is compared by the step above; here: DC18 flags none of its Features although their stories
    have sprints (an empty cell read as the day 0 would flag them all), and the status names it."""
    wb = world["wb"]
    issues = to_flow_issues(world["dataset"])
    features = {i.key for i in issues if i.type in world["settings"].feature_types and i.pi == UNDATED_PI}
    assert any(i.parent in features and i.sprint_end is not None for i in issues), "no story in a sprint under a Feature of the undated PI"
    flags = {row["Key"]: row["DC18"] for row in table_dicts(wb, "ItemFlow") if row["Key"] in features}
    assert flags and set(flags.values()) == {0}, flags
    assert [row["PI"] for row in table_dicts(wb, "PIMetrics")] == [PI, EARLIER_PI[0], UNDATED_PI]     # the dated PI, then by name
    health = wb.Application.Run(f"'{wb.Name}'!modHealth.HealthFields", wb)
    left_out = world["settings"].left_out_pis
    assert EARLIER_PI[0] in [name for name, _ in left_out], left_out          # a PI of the Features the sheet lacked: added without dates
    assert f" | PIs left out: {len(left_out)} ({UNDATED_PI}: no dates, " in health, health
    pis = [row["PI"] for row in sheet_rows(wb, "PIs")]
    assert pis == [UNDATED_PI, PI] + pis_from_jira(world) and "PI#1-2026" not in pis, pis      # the PI of a story is never added


@then("la table PIStatusTime reproduit la référence Python sur les données générées")
def _pi_status_time_generated(world):
    """The cycle time by status on generated data (the Feature workflow of params/workflows.md, the PIs of the anomalies): the table
    against flow/pi_status_time, cell by cell, and some PI really has released Features (else it would compare gaps with gaps)."""
    from jira2dashboard.flow.pi_status_time import feature_statuses, pi_status_time
    got = table_dicts(world["wb"], "PIStatusTime")
    names = [row["PI"] for row in table_dicts(world["wb"], "PIMetrics")]
    statuses = feature_statuses(world["items"], status_depths(world["dataset"]))
    expected = pi_status_time(world["items"], statuses, names, world["settings"].pis)
    assert [(r["PI"], r["Status"]) for r in got] == [(e.pi, e.status) for e in expected]
    for row, ref in zip(got, expected):
        for column, attribute in (("Items", "items"), ("TotalDays", "total_days"), ("AverageDays", "average_days"), ("Share", "share")):
            value = getattr(ref, attribute)
            assert (row[column] == value) if value == NOT_COMPUTABLE else same_point(row[column], value), (ref.pi, ref.status, column, row[column], value)
    assert any(isinstance(e.items, int) and e.items > 0 and e.total_days > 0 for e in expected), expected[:4]


@then("la table VelocityCheck reproduit la référence Python sur les données générées")
def _velocity_check_generated(world):
    """The Velocity counted again from the status changes, on generated data (reopened items, items closed twice...): every row of the table
    against flow/velocity_check, cell by cell, the control Gap is 0, and the data holds real figures (not only zeros)."""
    from jira2dashboard.flow.velocity_check import velocity_check
    issues, rules = to_flow_issues(world["dataset"]), world["rules"]
    periods = {p.name: p for p in world["periods"]}
    got = table_dicts(world["wb"], "VelocityCheck")
    metrics = table_dicts(world["wb"], "Metrics")
    assert [(r["PI"], r["Team"]) for r in got] == [(r["PI"], r["Team"]) for r in metrics] and got
    expected = [velocity_check(issues, world["items"], periods[r["PI"]], r["Team"], rules, world["settings"].feature_types)
                for r in got]
    for row, ref in zip(got, expected):
        for column, attribute in (("Velocity", "velocity"), ("VelocityFeatures", "velocity_features"),
                                  ("CreatedDone", "created_done"),
                                  ("ChangedToEnd", "changed_to_end"), ("ChangedToEndFeatures", "changed_to_end_features"),
                                  ("ReopenedLater", "reopened_later"), ("Gap", "gap"), ("Reason", "reason")):
            assert row[column] == getattr(ref, attribute), (ref.period, ref.team, column, row[column], getattr(ref, attribute))
    assert [r["Velocity"] for r in got] == [r["Velocity"] for r in metrics]                      # the same figure as the chart's table
    assert all(r["Gap"] == 0 for r in got)
    assert any(e.changed_to_end > 0 for e in expected) and any(e.reopened_later > 0 for e in expected), expected[:6]


@then("la table FlowTimeCheck reproduit la référence Python sur les données générées")
def _flow_time_check_generated(world):
    """Why the Flow Time of each point is what it is, on generated data (reopened and unstarted items): every row against flow/metric_checks, cell by
    cell; the Gap is 0; the Reason is "" exactly where the Flow Time is computable; the data holds left out items."""
    from jira2dashboard.flow.metric_checks import flow_time_check
    from jira2dashboard.flow.metrics import team_period_metrics
    issues, rules = to_flow_issues(world["dataset"]), world["rules"]
    periods = {p.name: p for p in world["periods"]}
    got, metrics = table_dicts(world["wb"], "FlowTimeCheck"), table_dicts(world["wb"], "Metrics")
    assert [(r["PI"], r["Team"]) for r in got] == [(r["PI"], r["Team"]) for r in metrics] and got
    expected = [flow_time_check(issues, world["items"], periods[r["PI"]], r["Team"], rules,
                                team_period_metrics(world["items"], r["Team"], periods[r["PI"]], "A", world["dataset"].as_of)) for r in got]
    for row, ref in zip(got, expected):
        for column, attribute in (("Done", "done"), ("ExclReopened", "excl_reopened"), ("ExclNoStartRule", "excl_no_start_rule"),
                                  ("ExclNeverStarted", "excl_never_started"), ("ExclBackToBacklog", "excl_back_to_backlog"), ("Counted", "counted"),
                                  ("Gap", "gap"), ("Reason", "reason"),
                                  ("Cause", "cause")):
            assert row[column] == getattr(ref, attribute), (ref.period, ref.team, column, row[column], getattr(ref, attribute))
    for row, metric in zip(got, metrics):
        assert (row["Reason"] == "") == (metric["FlowTimeMedian"] != "not computable"), (row, metric["FlowTimeMedian"])
    assert all(r["Gap"] == 0 for r in got) and any(e.excl_reopened + e.excl_never_started + e.excl_back_to_backlog > 0 for e in expected), expected[:6]


@then("la table FlowEfficiencyCheck reproduit la référence Python sur les données générées")
def _flow_efficiency_check_generated(world):
    """Why the Flow Efficiency of each point is what it is, on generated data: every row against flow/metric_checks, cell by cell (days with a
    tolerance); the Gap is 0; the Reason is "" exactly where Flow Efficiency is computable; the data holds active and wait days."""
    from jira2dashboard.flow.metric_checks import flow_efficiency_check
    from jira2dashboard.flow.metrics import team_period_metrics
    rules = world["rules"]
    periods = {p.name: p for p in world["periods"]}
    got, metrics = table_dicts(world["wb"], "FlowEfficiencyCheck"), table_dicts(world["wb"], "Metrics")
    assert [(r["PI"], r["Team"]) for r in got] == [(r["PI"], r["Team"]) for r in metrics] and got
    expected = [flow_efficiency_check(world["items"], periods[r["PI"]], r["Team"], rules,
                                      team_period_metrics(world["items"], r["Team"], periods[r["PI"]], "A", world["dataset"].as_of,
                                                             rules.waits)) for r in got]
    for row, ref in zip(got, expected):
        for column, attribute in (("Counted", "counted"), ("WithUnclassified", "with_unclassified"), ("WaitStatuses", "wait_statuses"),
                                  ("Reason", "reason"), ("Cause", "cause")):
            assert row[column] == getattr(ref, attribute), (ref.period, ref.team, column, row[column], getattr(ref, attribute))
        for column, attribute in (("ActiveDays", "active_days"), ("WaitDays", "wait_days"), ("Gap", "gap")):
            assert abs(row[column] - getattr(ref, attribute)) < 1e-6, (ref.period, ref.team, column, row[column], getattr(ref, attribute))
        assert (row["Efficiency"] == "") == (ref.efficiency is None) and (ref.efficiency is None or abs(row["Efficiency"] - ref.efficiency) < 1e-9)
    for row, metric in zip(got, metrics):
        assert (row["Reason"] == "") == (metric["FlowEfficiency"] != "not computable"), (row, metric["FlowEfficiency"])
    assert all(abs(r["Gap"]) < 1e-9 for r in got) and any(e.active_days > 0 and e.wait_days > 0 for e in expected), expected[:6]


@then("la table FlowLoadCheck reproduit la référence Python sur les données générées")
def _flow_load_check_generated(world):
    """Why the Flow Load of each point is what it is, on generated data: every row against flow/metric_checks, cell by cell; the Gap is 0; the
    Reason is "" exactly where Flow Load is computable; the data holds items in process at the end of an period."""
    from jira2dashboard.flow.metric_checks import flow_load_check
    from jira2dashboard.flow.metrics import team_period_metrics
    rules, as_of = world["rules"], world["dataset"].as_of
    periods = {p.name: p for p in world["periods"]}
    got, metrics = table_dicts(world["wb"], "FlowLoadCheck"), table_dicts(world["wb"], "Metrics")
    assert [(r["PI"], r["Team"]) for r in got] == [(r["PI"], r["Team"]) for r in metrics] and got
    expected = [flow_load_check(world["items"], periods[r["PI"]], r["Team"], rules, "A", as_of,
                                team_period_metrics(world["items"], r["Team"], periods[r["PI"]], "A", as_of)) for r in got]
    for row, ref in zip(got, expected):
        for column, attribute in (("Days", "days"), ("DaysMeasured", "days_measured"), ("StartStatuses", "start_statuses"), ("Reason", "reason"),
                                  ("AtEnd", "at_end")):
            want = "" if getattr(ref, attribute) is None else getattr(ref, attribute)
            assert row[column] == want, (ref.period, ref.team, column, row[column], want)
        assert (row["Average"] == "") == (ref.average is None) and (ref.average is None or abs(row["Average"] - ref.average) < 1e-9), (row, ref)
    for row, metric in zip(got, metrics):
        assert (row["Reason"] == "") == (metric["FlowLoadAverage"] != "not computable"), (row, metric["FlowLoadAverage"])
    assert all(abs(r["Gap"]) < 1e-9 for r in got) and any((e.at_end or 0) > 0 for e in expected), expected[:6]


@then("la table FlowDistCheck reproduit la référence Python sur les données générées")
def _flow_distribution_check_generated(world):
    """What the Flow Distribution counts, on generated data: every row against flow/metric_checks, cell by cell; the Gap is 0; the Reason is ""
    exactly where Flow Distribution is computable; the data holds done items in every bucket. The Note is compared by its presence
    only (the reference is given a WorkTypeField: its text depends on Config)."""
    from jira2dashboard.flow.metric_checks import flow_distribution_check
    from jira2dashboard.flow.metrics import team_period_metrics
    periods = {p.name: p for p in world["periods"]}
    got, metrics = table_dicts(world["wb"], "FlowDistCheck"), table_dicts(world["wb"], "Metrics")
    assert [(r["PI"], r["Team"]) for r in got] == [(r["PI"], r["Team"]) for r in metrics] and got
    expected = [flow_distribution_check(world["items"], periods[r["PI"]], r["Team"],
                                        team_period_metrics(world["items"], r["Team"], periods[r["PI"]], "A", world["dataset"].as_of), "x")
                for r in got]
    for row, ref in zip(got, expected):
        assert (row["Done"], tuple(row[b] for b in BUCKETS), row["Reason"]) == (ref.done, ref.counts, ref.reason), (ref, row)
        assert abs(row["Gap"]) < 1e-9 and (row["Note"] == "") == (ref.note == ""), (ref, row)
    for row, metric in zip(got, metrics):
        assert (row["Reason"] == "") == (metric["DistDoneFeature"] != "not computable"), (row, metric["DistDoneFeature"])
    assert all(any(e.counts[c] for e in expected) for c in range(len(BUCKETS))), [e.counts for e in expected][:6]   # every bucket, Unmapped too
    assert {i.work_type for i in world["items"]} >= {"defect", None}, "the generated data holds a lower-case and a missing work type"


@then("compute --check sur une copie enregistrée du classeur retrouve chaque chiffre")
def _compute_check(world):
    """Step F: a copy of the computed workbook saved by Excel (its formulas' values kept), then run.ps1 compute --check on it: the Python path makes
    every result again from the raw sheets and finds every figure of every table, and the lists of MetricItems (nothing differs, no row on one
    side only)."""
    from jira2dashboard.standalone import __main__ as X
    folder = INTER_DIR / (f"compute_check_{WORKER}" if WORKER else "compute_check")
    folder.mkdir(parents=True, exist_ok=True)
    copy = folder / "computed.xlsm"
    retry(lambda: world["wb"].SaveCopyAs(str(copy)))
    log = folder / "compute.log"
    code = X.main(["--workbook", str(copy), "--out", str(folder / "computed.xlsx"), "--log", str(log), "--check"], command="compute")
    text = log.read_text(encoding="utf-8")
    assert code == 0, text[-2000:]
    line = next(l for l in text.splitlines() if " check | " in l)
    assert " 0 differ, 0 rows on one side only | page: " in line, (line, (folder / "computed.check.html"))


@then("les colonnes de trace de ItemFlow reproduisent la référence Python sur les données générées")
def _trace_generated(world):
    """DonePI, its Start and End, Account, WhyNotInFlowTime and BoundaryHours of every ticket against flow/trace, and the data holds
    each account that the generated population can reach (else it would compare empty texts with empty texts)."""
    from jira2dashboard.flow.trace import trace
    excel = {row["Key"]: row for row in table_dicts(world["wb"], "ItemFlow")}
    wrong, accounts, reasons = [], set(), set()
    for item in world["items"]:
        row, ref = excel[item.key], trace(item, world["periods"])
        accounts.add(ref.account)
        reasons.add(ref.why_not_in_flow_time)
        checks = {"DonePI": row["DonePI"] == ref.done_pi, "DonePIStart": same_moment(row["DonePIStart"], ref.start),
                  "DonePIEnd": same_moment(row["DonePIEnd"], ref.end),
                  "Account": row["Account"] == ref.account, "WhyNotInFlowTime": row["WhyNotInFlowTime"] == ref.why_not_in_flow_time,
                  "BoundaryHours": (row["BoundaryHours"] in ("", None)) if ref.boundary_hours is None else abs(row["BoundaryHours"] - ref.boundary_hours) < 1e-3}
        wrong += [(item.key, column, row[column]) for column, ok in checks.items() if not ok]
    assert wrong == [], wrong[:8]
    assert {"Done in a PI", "Done outside the PIs", "Open"} <= accounts, accounts
    assert any(reasons - {""}), reasons                                                   # some done ticket is left out of the Flow Time, with its reason
    from jira2dashboard.flow.trace import BACK_TO_BACKLOG, NEVER_STARTED                 # both causes of a missing start (the known anomalies hold one each)
    assert {NEVER_STARTED, BACK_TO_BACKLOG} <= {part for reason in reasons for part in reason.split(", ")}, reasons


def metric_blocks(wb):
    """The three lists of the sheet MetricItems as rows of values (dates and numbers as Excel serials, the empty text as ""): row 3 holds the
    spilled formulas, a list with nothing to say shows one empty text. The blocks start where formulas.metricitems_column puts them (a blank between)."""
    from jira2dashboard.flow import formulas as F
    ws = wb.Worksheets(S.of("MetricItems"))
    widths = [len(block) for block in F.METRICITEMS_BLOCKS]
    starts = [F.metricitems_column(b, F.METRICITEMS_BLOCKS[b][0][0]) for b in range(len(widths))]
    assert [ws.Cells(2, c).Value for c in starts] == [block[0][0] for block in F.METRICITEMS_BLOCKS], "the header of each list where it is expected"
    last = max(ws.Cells(ws.Rows.Count, c).End(-4162).Row for c in starts)
    out, first = [], 1
    for width in widths:
        grid = ws.Range(ws.Cells(3, first), ws.Cells(max(last, 3), first + width - 1)).Value2
        rows = [tuple("" if v is None else v for v in row) for row in grid]
        out.append([r for r in rows if any(v != "" for v in r)])                          # a list with nothing to say shows one empty row
        first += width + 1
    return out


def serial_rows(rows):
    """Reference rows with the datetimes as Excel serials and None as the empty text."""
    return [tuple(com.to_excel_serial(v) if isinstance(v, dt.datetime) else ("" if v is None else v) for v in row) for row in rows]


def close_rows(got, expected) -> bool:
    return len(got) == len(expected) and all(
        len(a) == len(b) and all((abs(x - y) < 1e-3) if isinstance(y, float) and not isinstance(x, str) else x == y for x, y in zip(a, b))
        for a, b in zip(got, expected))


@then(parsers.parse('la liste des tickets en cours à la fin des PIs reproduit la référence Python en mode "{mode}"'))
def _at_end_list(world, mode):
    """The 4th list of MetricItems after a change of FlowLoadMode: the tickets of the reference in that mode, and per PI and team as many as
    FlowLoadCheck.AtEnd (the tie-out), and the Reconciliation control on it stays OK."""
    from jira2dashboard.flow.metric_checks import in_process_at_end
    from jira2dashboard.flow.reconciliation import FLOW_LOAD_LIST
    *_lists, at_end = metric_blocks(world["wb"])
    by_name = {i.name: i for i in world["periods"]}
    load_rows = table_dicts(world["wb"], "FlowLoadCheck")
    ref = in_process_at_end(world["items"], [(by_name[r["PI"]], r["Team"]) for r in load_rows], world["rules"], mode,
                            world["dataset"].as_of)
    assert close_rows(sorted(at_end, key=lambda r: (r[0], r[3])), serial_rows(sorted(ref, key=lambda r: (r[0], r[3])))) and len(ref) > 5
    for r in load_rows:
        assert sum(1 for x in at_end if (x[0], x[2]) == (r["PI"], r["Team"])) == (r["AtEnd"] or 0), r
    control = next(r for r in table_dicts(world["wb"], "Reconciliation") if r["Control"] == FLOW_LOAD_LIST)
    assert control["Result"] == "OK" and control["Found"] == len(ref), control


@then("les listes de la feuille MetricItems reproduisent la référence Python sur les données générées")
def _metric_items_generated(world):
    """The three lists against flow/trace.metric_items: the same tickets with the same figures (compared by PI then key: the blocks are
    sorted by the workbook's own text order), the blocks in the order of their keys (start of the PI never goes back), real data in each."""
    from jira2dashboard.flow.metric_checks import in_process_at_end
    from jira2dashboard.flow.trace import metric_items
    done, left_out, cutoff, at_end = metric_blocks(world["wb"])
    ref = metric_items(world["items"], world["periods"])
    by_name = {i.name: i for i in world["periods"]}
    load_rows = table_dicts(world["wb"], "FlowLoadCheck")
    ref_at_end = in_process_at_end(world["items"], [(by_name[r["PI"]], r["Team"]) for r in load_rows], world["rules"], "A",
                                   world["dataset"].as_of)
    assert close_rows(sorted(at_end, key=lambda r: (r[0], r[3])), serial_rows(sorted(ref_at_end, key=lambda r: (r[0], r[3]))))
    assert len(at_end) > 5 and len({r[5] for r in at_end}) >= 2, at_end[:5]                       # real figures, several buckets
    for r in load_rows:                                                                            # the tie-out: the list recounted is AtEnd
        assert sum(1 for x in at_end if (x[0], x[2]) == (r["PI"], r["Team"])) == (r["AtEnd"] or 0), r
    assert len(ref.done) > 5 and len(ref.left_out) > 0, (len(ref.done), len(ref.left_out))
    assert close_rows(sorted(done, key=lambda r: (r[0], r[4])), serial_rows(sorted(ref.done, key=lambda r: (r[0], r[4]))))
    assert close_rows(sorted(left_out), serial_rows(sorted(ref.left_out)))
    assert close_rows(sorted(cutoff), serial_rows(sorted(ref.cutoff)))
    starts = [r[1] for r in done]
    assert starts == sorted(starts), "the first list is sorted by the start of the PI"
    velocity = {}
    for r in table_dicts(world["wb"], "Metrics"):
        velocity[(r["PI"], r["Team"])] = r["Velocity"]
    for (label, team), count in velocity.items():                                           # the tie-out: the list recounted is the figure
        assert sum(1 for r in done if (r[0], r[3]) == (label, team)) == count, (label, team)


@then("les listes de la feuille MetricItems sont celles calculées à la main et leur nombre de lignes est la vélocité")
def _art_metric_items(world):
    from art_oracle import FLOW_TIME_DAYS, RELEASED, SUBTASK_FLOW_TIME_DAYS, SUBTASK_PI, SUBTASK_TEAM, SUBTASK_VELOCITY, VELOCITY
    done, left_out, cutoff, _at_end = metric_blocks(world["wb"])
    features = [r for r in done if r[3] == "ART"]
    assert sorted((r[0], r[4]) for r in features) == sorted(("PI-" + label[3], f"TTT-{n}") for n, label in RELEASED.items())   # 19 released Features
    assert all((r[5], r[7]) == ("Feature", 1) for r in features)                                                 # counted in the flow time, all Features
    assert all(abs(r[10] + r[11] - FLOW_TIME_DAYS) < 1e-9 and (r[12], r[13]) == (0, "Feature") for r in features)   # 8 days active or waiting, no other
    assert {pi: sum(1 for r in features if r[0] == pi) for pi in VELOCITY} == VELOCITY                             # the rows of a PI = its Velocity
    subtasks = [r for r in done if r[3] != "ART"]
    assert sorted((r[4], r[0], r[3], r[5], r[7]) for r in subtasks) == sorted(
        (key, pi, SUBTASK_TEAM, "Sub-task", 1) for key, pi in SUBTASK_PI.items())                               # the 3 sub-tasks, in the team of their project
    assert all(abs(r[8] - SUBTASK_FLOW_TIME_DAYS) < 1e-9 for r in subtasks)                                    # analyzing 1 day, doing 1 day
    assert {pi: sum(1 for r in subtasks if r[0] == pi) for pi in SUBTASK_VELOCITY} == SUBTASK_VELOCITY
    assert [r[1] for r in done] == sorted(r[1] for r in done)                                                  # by the start of the PI
    assert left_out == [], left_out                                                                           # every done ticket is counted
    assert cutoff == [], cutoff                                                                               # every release is at day 10 of an period: far from a PI boundary


@then("la table Reconciliation reproduit la référence Python sur les données générées")
def _reconciliation_generated(world):
    """The controls (expected, found, and the verdict) against flow/reconciliation, and the census of the types against its reference."""
    from jira2dashboard.flow.metrics import team_period_metrics
    from jira2dashboard.flow.reconciliation import census, reconcile
    issues, items, periods = to_flow_issues(world["dataset"]), world["items"], world["periods"]
    metrics_rows = table_dicts(world["wb"], "Metrics")
    by_name = {i.name: i for i in periods}
    metrics = [team_period_metrics(items, r["Team"], by_name[r["PI"]], "A", world["dataset"].as_of) for r in metrics_rows]
    expected = reconcile(issues, items, metrics, periods, world["rules"], expected_flags(world), mode="A", as_of=world["dataset"].as_of)
    got = table_dicts(world["wb"], "Reconciliation")
    assert [r["Control"] for r in got] == [c.name for c in expected]
    for row, ref in zip(got, expected):
        assert abs(row["Expected"] - ref.expected) < 1e-3 and abs(row["Found"] - ref.found) < 1e-3, (ref, row)
        assert row["Result"] == ref.verdict, (ref, row)
    ws = world["wb"].Worksheets(S.of("Reconciliation"))
    from jira2dashboard.flow.reconciliation import unclassified
    ref_unknown = unclassified(items)
    if ref_unknown:                                                                           # the statuses that no rule classifies, by name
        block = ws.Range(ws.Cells(2, 15), ws.Cells(1 + len(ref_unknown), 16)).Value2
        assert sorted(tuple(row) for row in block) == sorted((s, float(c)) for s, c in ref_unknown), (block, ref_unknown)
    from jira2dashboard.flow.reconciliation import done_statuses
    ref_done = done_statuses(issues, world["rules"])                                              # the statuses that end the flow, with the tickets in them
    block = ws.Range(ws.Cells(2, 19), ws.Cells(1 + len(ref_done), 20)).Value2
    assert [tuple(row) for row in block] == [(s, float(n)) for s, n in ref_done] and ref_done, (block, ref_done)
    ref_census = census(items, periods)
    spilled = ws.Range(ws.Cells(2, 8), ws.Cells(1 + len(ref_census), 12)).Value2
    assert [tuple(row) for row in spilled] == [tuple(float(v) if isinstance(v, int) else v for v in row) for row in ref_census], (spilled, ref_census)


@then("tous les contrôles de la feuille Reconciliation sont OK avec les chiffres calculés à la main et le recensement des types est le bon")
def _art_reconciliation(world):
    from art_oracle import ACCOUNTS, FLOW_TIME_DAYS, SUBTASK_FLOW_TIME_DAYS, SUBTASK_VELOCITY, VELOCITY
    got = {r["Control"]: r for r in table_dicts(world["wb"], "Reconciliation")}
    assert len(got) == 19 and {r["Result"] for r in got.values()} == {"OK"}, {k: (r["Expected"], r["Found"], r["Result"]) for k, r in got.items()}
    released, subtasks, tickets = sum(VELOCITY.values()), sum(SUBTASK_VELOCITY.values()), sum(ACCOUNTS.values())
    done, days = released + subtasks, released * FLOW_TIME_DAYS + subtasks * SUBTASK_FLOW_TIME_DAYS
    typed = {"Tickets read from Jira = tickets of ItemFlow": (tickets, tickets), "Every ticket sits in one account": (tickets, tickets),
             "Velocity of all PIs = tickets of the Done list": (done, done),                 # every team: the ART and TTT
             "Flow Time count = tickets counted in the Done list": (done, done),
             "Flow Time days recounted from the list": (days, days),
             "Done tickets of ItemFlow = open end-status intervals of the changelog": (done, done)}
    for name, (expected, found) in typed.items():
        assert abs(got[name]["Expected"] - expected) < 1e-6 and abs(got[name]["Found"] - found) < 1e-6, (name, got[name])
    ws = world["wb"].Worksheets(S.of("Reconciliation"))
    census_rows = [tuple(row) for row in ws.Range("H2:L3").Value2]
    assert census_rows == [("Feature", 25.0, 25.0, released, released), ("Sub-task", 3.0, 0.0, 3.0, 3.0)]              # by hand
    assert [tuple(row) for row in ws.Range("S2:T2").Value2] == [("released", float(done))]        # the one status that ends the flow, with ALL the tickets read in it
    first = len(got) + 4                                                                  # the block of the parameters starts 2 rows under the table
    parameters = {ws.Cells(r, 1).Value: ws.Cells(r, 2).Value for r in range(first, first + 10)}
    assert parameters["FeatureTypes (the types of the ART)"] == "Feature" and parameters["Statuses that end it (IsEnd)"] == "released"


@then("la table DataChecks et les colonnes DC de ItemFlow reproduisent les contrôles de la référence Python")
def _data_checks(world):
    expected, settings = expected_flags(world), world["settings"]
    flags = excel_flags(world)
    assert flags == {key: set(ids) for key, ids in expected.items()}
    assert all(row[c] in (0, 1) for row in table_dicts(world["wb"], "ItemFlow") for c in PER_ISSUE)
    rows = {row["Id"]: row for row in table_dicts(world["wb"], "DataChecks")}
    assert list(rows) == list(IDS)                                         # same ids, same order as the plan
    reference_rows = data_check_rows(expected, world["fill_rates"], settings)     # also what the Python path writes
    for _id, title, severity, *_needs, _source, _ready, items, result in reference_rows:
        row = rows[_id]
        wanted = (title, severity, "" if items is None else items, result)
        assert (row["Title"], row["Severity"], row["Items"], row["Result"]) == wanted, _id


@then("la table FillRates reproduit les taux de remplissage de la référence Python")
def _fill_rates(world):
    dataset, settings = world["dataset"], world["settings"]
    issues = to_flow_issues(dataset)
    teams = sorted({i.team for i in issues})
    types = sorted({i.type for i in issues})
    got = {(r["Field"], r["Team"], r["Type"]): (r["Count"], r["Filled"], r["Below"]) for r in table_dicts(world["wb"], "FillRates")}
    reference = fill_rates(issues, settings, teams, types)
    world["fill_rates"] = reference
    expected = {(r.field, r.team, r.type): (r.count, r.filled, 1 if r.below else 0) for r in reference}
    assert got == expected


@then("chaque anomalie connue est trouvée par les contrôles qui lui correspondent et seulement par eux")
def _known_anomalies(world):
    flags = excel_flags(world)
    assert {key: flags[key] for key in world["anomalies"]} == {k: set(v) for k, v in world["anomalies"].items()}


@then("les contrôles qui lisent un champ non configuré ne signalent aucun ticket")
def _unconfigured(world):
    unready = {c.id for c in CHECKS if not world["settings"].ready(c)}
    assert unready and {"DC11", "DC17"} <= unready
    assert not {c for ids in excel_flags(world).values() for c in ids} & unready


@then(parsers.parse('la table DailyLoad reproduit la référence Python en mode "{mode}"'))
def _daily_load(world, mode):
    as_of, items = world["dataset"].as_of, world["items"]
    first, end = world["periods"][0].start, world["periods"][-1].end
    expected = {team: daily_load(items, mode, team, first, end, as_of) for team in {i.team for i in items}}
    rows = table_dicts(world["wb"], "DailyLoad")
    keys = [(row["Team"], dt.datetime(1899, 12, 30) + dt.timedelta(days=row["Date"])) for row in rows]
    assert len(keys) == len(set(keys)), "a (team, day) appears twice"
    assert {team for team, _day in keys} >= set(expected), "a team is missing from DailyLoad"
    checked = 0
    for row, (team, day) in zip(rows, keys):
        mine = expected.get(team, {})
        if row["Load"] == "":
            assert day not in mine, (team, day)                       # no snapshot for a day that has not finished
        else:
            assert row["Load"] == mine.get(day, 0), (team, day, row["Load"], mine.get(day, 0))
            checked += 1
    for team, loads in expected.items():                              # every reference figure is in the sheet
        assert all(table_load == loads[day] for (t, day), table_load in
                   ((k, r["Load"]) for k, r in zip(keys, rows) if k[0] == team and k[1] in loads))
        assert {day for t, day in keys if t == team and rows[keys.index((t, day))]["Load"] != ""} == set(loads), team
    assert checked > 300


NA = -2146826246                                         # Excel #N/A as read by Value2
REFERENCE_FIELD = {"Velocity": "velocity", "FlowTimeMedian": "flow_time_median", "FlowTimeP85": "flow_time_p85", "FlowLoadAverage": "flow_load_average",
                   "FlowEfficiency": "flow_efficiency", "FlowPredictability": "flow_predictability"}


def pi_names(wb) -> list[str]:
    """The keys of the table PIMetrics (modFlowBuild.PiKeys: the PIs of good dates, then the PIs of Features the sheet lacks, or NO_PI),
    which are also the rows of the PI block of ChartData; the step of Feature Predictability checks them."""
    return [row["PI"] for row in table_dicts(wb, "PIMetrics")]


def world_items(world):
    """The ItemFlow rows of the scenario (the generated data, or the scenario art-metrics read from its fake Jira)."""
    if world.get("items") is not None:
        return world["items"]
    ds = world["scenario"].dataset
    rules = jira_rules(ds)
    return [item_flow(i, ds.as_of, rules) for i in to_flow_issues(ds)]


def world_dataset(world):
    return world["dataset"] if "dataset" in world else world["scenario"].dataset


def cfd_days(world):
    """The rows of the Cumulative Flow: the days of the PIs whose end is not after AsOf (modFlowBuild.DaysBeforeAsOf, load.snapshot_days)."""
    periods = world["periods"]
    if not periods:
        return []
    return snapshot_days(min(p.start for p in periods), max(p.end for p in periods), world_dataset(world).as_of)


def cfd_series_count(world):
    """Done, one band per status in process of the team that has the most (All teams included: modFlowBuild.CfdBands), Backlog."""
    items = world_items(world)
    return 2 + max(len(band_statuses(items, team)) for team in {D.ALL_TEAMS} | {i.team for i in items})


def chart_blocks(wb, world):
    """{chart name: (series names, row keys, rows of points)} read from the sheet ChartData. A row is a PI of Metrics (its one row NO_PI
    without a PI of good dates), a PI of PIMetrics, a range of the histogram, or a day for the Cumulative Flow (up to AsOf; one empty row without
    a day); the series of a band are not in the names (they are checked on their own)."""
    periods = world["periods"]
    ws, rows, pis = wb.Worksheets(S.of("ChartData")), max(len(periods), 1), pi_names(wb)
    days = len(cfd_days(world)) or 1
    stride = max(rows, len(pis), D.histogram_rows())         # a block: one row per PI of Metrics or of PIMetrics, or per range of the histogram
    blocks = {}                                              # (modFlowBuild.BuildCharts)
    for index, spec in enumerate(D.CHARTS):                  # the order of ChartSpec (blueprint.chart_rows): the Cumulative Flow last
        n = {D.DAY_AXIS: days, D.PI_AXIS: len(pis), D.BIN_AXIS: D.histogram_rows()}.get(spec.axis, rows)
        if spec.series == D.CFD_SERIES:
            count = cfd_series_count(world)
        else:
            count = len(D.series_names(spec) or (status_names(world) if spec.series == D.STATUS_SERIES else team_names(world_dataset(world))))
        top = D.block_top(index, stride)
        grid = ws.Range(ws.Cells(top + 1, 1), ws.Cells(top + 1 + n, 1 + count + (2 if spec.band else 0))).Value2
        blocks[spec.name] = ([grid[0][c] for c in range(1, count + 1)], [grid[r][0] for r in range(1, n + 1)],
                             [list(grid[r][1:count + 1]) for r in range(1, n + 1)])
        if spec.band:
            blocks[spec.name + ".band"] = ([grid[0][count + 1], grid[0][count + 2]], blocks[spec.name][1],
                                           [list(grid[r][count + 1:]) for r in range(1, n + 1)])
    return blocks


def status_names(world):
    """The series of the Cycle time by status chart: the Active and Wait statuses the Features visited (modFlowBuild.StatusNames)."""
    from jira2dashboard.flow.pi_status_time import feature_statuses
    items = world.get("items")
    ds = world["dataset"] if "dataset" in world else world["scenario"].dataset
    if items is None:                                                        # the scenario art-metrics: its items from the fake Jira
        rules = jira_rules(ds)
        items = [item_flow(i, ds.as_of, rules) for i in to_flow_issues(ds)]
    return feature_statuses(items, status_depths(ds))


def status_depths(ds):
    """The depth of each status in the Jira workflow of the Feature types (what the sheets JiraIssueTypes, JiraWorkflows and JiraTransitions give the build)."""
    sheets = list(ds.sheets or load_all())
    return jira_workflows(ds).feature_depths(CheckSettings.from_params(sheets).feature_types)


def team_names(ds):
    """The teams of the tables: the ART, then the project of each ticket that is not a Feature (modFlowBuild.TeamNames)."""
    return blueprint.team_names([(i.project, i.type) for i in ds.issues], CheckSettings.from_params(list(ds.sheets or load_all())).feature_types)


@then("la feuille Changelog a une ligne par changement du faux Jira, sans auteur")
def _changelog_sheet(world):
    ds, wb = world["dataset"], world["wb"]
    rows = sheet_rows(wb, "Changelog")
    assert len(rows) == sum(len(i.changes) + len(i.key_changes) for i in ds.issues), len(rows)
    assert list(rows[0]) == list(CHANGELOG_RAW) and {r["FieldId"] for r in rows} <= {"status", "issuekey"}
    assert all(r["CreatedUtc"] != "" and r["CreatedText"] != "" for r in rows)            # every date of the fake is read
    assert all(str(r["CreatedText"]).isdigit() for r in rows)                            # the fake dates a history with milliseconds, as a real Jira
    authors = {c.author for i in ds.issues for c in i.changes if c.author}
    assert authors and not any(a in str(rows) for a in authors)                         # no author anywhere


@then("la feuille Changelog a toutes ses dates lues et chaque date de statut égale à celle du faux Jira")
def _changelog_dates_read(world):
    ds, wb = world["dataset"], world["wb"]
    rows = [r for r in sheet_rows(wb, "Changelog") if r["FieldId"] == "status"]
    assert rows and all(r["CreatedUtc"] != "" for r in rows), [r for r in rows if r["CreatedUtc"] == ""][:3]
    assert not any(str(r["CreatedText"]).isdigit() for r in rows)                        # sent as ISO text here
    read = {(r["Key"], str(r["ChangeId"])): r["CreatedUtc"] for r in rows}
    want = {(i.key, str(c.id)): c.at for i in ds.issues for c in i.changes}
    assert len(read) == len(want) and want
    for key, at in want.items():
        got = read[key]
        got = got if isinstance(got, dt.datetime) else dt.datetime.fromisoformat(str(got))
        got = got.replace(tzinfo=None)                                                  # Excel gives a UTC datetime with its zone
        assert abs((got - at).total_seconds()) < 1, (key, got, at)                      # to the second


@then("chaque feuille du classeur porte le suffixe de sa source")
def _every_sheet_says_its_source(world):
    """_from_user = typed by the person, _from_Jira = read from Jira, _from_excel = calculated or drawn (sheet_names.py)."""
    for sheet in world["wb"].Worksheets:
        kind = S.source(sheet.Name)
        assert kind and S.logical(sheet.Name) != sheet.Name and sheet.Name.endswith(S.SUFFIX[kind]), sheet.Name


@then("les feuilles à saisir sont _from_user, celles lues dans Jira sont _from_Jira et celles calculées sont _from_excel")
def _the_sheets_by_source(world):
    names = {sheet.Name for sheet in world["wb"].Worksheets}
    assert {S.of(n) for n in ("Config", "PIs", "Workflows", "Transitions")} <= names and S.of("Projects") not in names
    assert {name for name in names if name.endswith(S.FROM_USER)} == {S.of(n) for n in S.USER}
    assert {name for name in names if name.endswith(S.FROM_JIRA)} == {S.of(n) for n in ("Issues", "StatusIntervals", "IssueLinks", "Changelog", "PIIntervals",
                                                                                           "JiraIssueTypes", "JiraWorkflows", "JiraTransitions",
                                                                                           "JiraStatusCatalog")}     # read by the extraction, kept for 2. Compute
    assert S.of("Dashboard") in names and S.of("Charts") in names and S.of("Manual") in names


@then("les feuilles de flux ont exactement la taille des nouvelles données")
def _sizes(world):
    wb, teams, periods = world["wb"], team_names(world["dataset"]), world["periods"]
    size = {name: len(table_dicts(wb, name)) for name in ("Issues", "StatusIntervals", "ItemFlow", "DailyLoad", "Metrics")}
    assert size["Issues"] == size["ItemFlow"] == len(world["items"]) == 120
    assert size["StatusIntervals"] == sum(len(item.intervals) for item in world["items"])
    assert size["DailyLoad"] == (periods[-1].end - periods[0].start).days * len(teams)
    assert size["Metrics"] == len(periods) * len(teams)
    assert wb.Worksheets(S.of(D.CHARTS_SHEET)).ChartObjects().Count == len(D.CHARTS) == 8
    assert wb.Worksheets(S.of("Dashboard")).ChartObjects().Count == 0                  # nothing hides the Dashboard
    names = [sheet.Name for sheet in wb.Worksheets]
    assert len(names) == len(set(names)), names


def expected_point(spec, period, team, expected, metrics_rows):
    """Reference figure as drawn: a number, or NA for « not computable ». Where the reference has no row (a team
    without any issue) the figure is the one of the Metrics table (checked against the reference elsewhere)."""
    want = expected.get((period, team))
    value = getattr(want, REFERENCE_FIELD[spec.column]) if want else metrics_rows[(period, team)][spec.column]
    return NA if isinstance(value, str) else value


def same_point(got, wanted) -> bool:
    if wanted == NA:
        return got == NA
    return not isinstance(got, str) and got != NA and abs(got - wanted) < TOLERANCE


def expected_distribution(period, selected, expected, bucket):
    rows = [m for (p, t), m in expected.items() if p == period and (selected == D.ALL_TEAMS or t == selected)]
    if selected == D.ALL_TEAMS:
        total = sum(m.velocity for m in rows)
        return NA if total == 0 else sum(m.distribution_done[bucket] * m.velocity for m in rows
                                         if m.distribution_done != NOT_COMPUTABLE) / total
    if not rows or rows[0].distribution_done == NOT_COMPUTABLE:
        return NA
    return rows[0].distribution_done[bucket]


def cfd_differences(world, block, team):
    """The Cumulative Flow of `team` against the reference (flow/cumulative_flow.py): the names of the bands (Done, the statuses in process from
    the last of the flow to the first, "" for a band the team does not use, Backlog), the days up to AsOf, the count of each band each day."""
    names, days, rows = block
    statuses, reference = cumulative_flow(world_items(world), team, cfd_days(world))
    bands = len(names) - 2
    wanted_names = [D.DONE_BAND] + [statuses[-k] if k <= len(statuses) else "" for k in range(1, bands + 1)] + [D.BACKLOG_BAND]
    wrong = [] if names == wanted_names else [("names", team, names, wanted_names)]
    if [dt.datetime(1899, 12, 30) + dt.timedelta(days=serial) for serial in days] != [d.day for d in reference]:
        wrong.append(("days", team, days[:3], [d.day for d in reference][:3]))
    for day, row in zip(reference, rows):
        wanted = [day.done] + [day.statuses[-k] if k <= len(statuses) else 0 for k in range(1, bands + 1)] + [day.backlog]
        if [int(v) for v in row] != wanted:
            wrong.append((day.day.date(), team, row, wanted))
    return wrong


@then(parsers.parse('la feuille ChartData reproduit les métriques de la référence Python en mode "{mode}", '
                    "avec #N/A pour « not computable »"))
def _chart_data(world, mode):
    wb, as_of = world["wb"], world["dataset"].as_of
    expected = {(m.period, m.team): m for m in flow_metrics(world["items"], world["periods"], mode, as_of)}
    metrics_rows = {(r["PI"], r["Team"]): r for r in table_dicts(wb, "Metrics")}
    blocks, wrong, gaps = chart_blocks(wb, world), [], 0
    for spec in D.CHARTS:
        names, labels, rows = blocks[spec.name]
        if spec.column is None:
            continue
        assert names == team_names(world["dataset"]) and labels == [p.name for p in world["periods"]]
        for label, row in zip(labels, rows):
            for team, got in zip(names, row):
                wanted = expected_point(spec, label, team, expected, metrics_rows)
                gaps += wanted == NA
                if not same_point(got, wanted):
                    wrong.append((spec.name, label, team, got, wanted))
    assert wrong == [], wrong[:8]
    assert gaps > 10                                    # not computable figures are gaps, and they exist in this data
    cfd_wrong = cfd_differences(world, blocks["cumulative_flow"], D.ALL_TEAMS)     # the selector starts on All teams
    assert cfd_wrong == [], cfd_wrong[:8]
    band = blocks["flow_predictability.band"]
    assert band[0] == list(D.BAND_NAMES) and all(row == [0.8, 1.0] for row in band[2])
    assert all(got == NA for _l, row in zip(*blocks["flow_predictability"][1:]) for got in row)


@then("chaque graphique a une série par équipe ou par type de travail avec les valeurs de ChartData")
def _series(world):
    wb, dash = world["wb"], world["wb"].Worksheets(S.of(D.CHARTS_SHEET))
    blocks = chart_blocks(wb, world)
    assert {co.Name for co in dash.ChartObjects()} == {s.name for s in D.CHARTS}
    for spec in D.CHARTS:
        names, _labels, rows = blocks[spec.name]
        chart = dash.ChartObjects(spec.name).Chart
        assert chart.SeriesCollection().Count == len(names) + (2 if spec.band else 0), spec.name
        assert chart.ChartType == spec.chart_type or chart.SeriesCollection(1).ChartType == spec.chart_type, spec.name
        for offset, name in enumerate(names, start=1):
            series = chart.SeriesCollection(offset)
            assert series.Name == name or name == "", (spec.name, series.Name, name)      # "": a band of the Cumulative Flow the team does not use
            drawn = [None if row[offset - 1] == NA else row[offset - 1] for row in rows]   # a gap is read as None
            assert list(series.Values) == drawn, (spec.name, name)
        if spec.band:                                    # two constant series after the data: 80 % and 100 %
            for offset, expected in ((len(names) + 1, 0.8), (len(names) + 2, 1.0)):
                assert set(chart.SeriesCollection(offset).Values) == {expected}, (spec.name, offset)
                assert chart.SeriesCollection(offset).Name == D.BAND_NAMES[offset - len(names) - 1]
                assert chart.SeriesCollection(offset).MarkerStyle == D.BAND_MARKER, (spec.name, offset)  # one PI: no line
        assert chart.HasTitle and chart.ChartTitle.Text == spec.title
    note = dash.Cells(*(lambda a: (a[0] + D.ROWS_PER_CHART, a[1]))(D.chart_anchor([c.name for c in D.CHARTS].index("flow_predictability")))).Value2
    assert "not computable" in note and "PI objectives" in note, note


@then("le graphique Flow Distribution suit l'équipe choisie dans la cellule B2")
def _distribution(world):
    wb, dash, as_of = world["wb"], world["wb"].Worksheets(S.of(D.CHARTS_SHEET)), world["dataset"].as_of
    expected = {(m.period, m.team): m for m in flow_metrics(world["items"], world["periods"], "A", as_of)}
    by_team = {}
    for (_p, team), m in expected.items():
        by_team[team] = by_team.get(team, 0) + m.velocity
    teams = [D.ALL_TEAMS, max(by_team, key=by_team.get), "ART"]
    assert dash.Range(D.SELECTOR_CELL).Value2 == D.ALL_TEAMS                         # the default
    seen = set()
    for selected in teams:
        dash.Range(D.SELECTOR_CELL).Value = com.as_cell(selected)
        wb.Application.Calculate()
        names, labels, rows = chart_blocks(wb, world)["flow_distribution"]
        assert names == list(BUCKETS)
        for label, row in zip(labels, rows):
            for bucket, got in zip(names, row):
                wanted = expected_distribution(label, selected, expected, bucket)
                assert same_point(got, wanted), (selected, label, bucket, got, wanted)
                seen.add((selected, wanted == NA))
        chart = dash.ChartObjects("flow_distribution").Chart
        assert list(chart.SeriesCollection(1).Values) == [None if r[0] == NA else r[0] for r in rows]   # follows B2
    assert {s for s, _na in seen} == set(teams) and any(not na for _s, na in seen)
    dash.Range(D.SELECTOR_CELL).Value = com.as_cell(D.ALL_TEAMS)
    wb.Application.Calculate()


@then("le graphique Cumulative Flow suit l'équipe choisie dans la cellule B2 : Done en bas, une bande par statut en cours, Backlog en haut, comme la référence Python")
def _cumulative_flow(world):
    """AL, 2026-12-08: the Cumulative Flow Diagram of SAFe (figure 9) of the team of the selector: every band of every day against the reference, the
    names of the legend and the note follow B2."""
    from jira2dashboard.standalone.charts_svg import cumulative_flow_note
    wb, dash = world["wb"], world["wb"].Worksheets(S.of(D.CHARTS_SHEET))
    items = world_items(world)
    by_team = {}
    for i in items:
        by_team[i.team] = by_team.get(i.team, 0) + 1
    teams = [D.ALL_TEAMS, max((t for t in by_team if t != "ART"), key=by_team.get), "ART"]
    assert dash.Range(D.SELECTOR_CELL).Value2 == D.ALL_TEAMS
    in_process = set()
    for selected in teams:
        dash.Range(D.SELECTOR_CELL).Value = com.as_cell(selected)
        wb.Application.Calculate()
        block = chart_blocks(wb, world)["cumulative_flow"]
        wrong = cfd_differences(world, block, selected)
        assert wrong == [], (selected, wrong[:6])
        chart = dash.ChartObjects("cumulative_flow").Chart
        assert [chart.SeriesCollection(n).Name for n in range(1, chart.SeriesCollection().Count + 1) if block[0][n - 1]] == [n for n in block[0] if n]
        _statuses, reference = cumulative_flow(items, selected, cfd_days(world))
        assert chart_note(world, "cumulative_flow") == cumulative_flow_note(reference), (selected, chart_note(world, "cumulative_flow"))
        in_process.add(reference[-1].in_process > 0)
    assert True in in_process and len(cfd_days(world)) > 20               # the bands in process hold items, over many days
    assert chart.ChartType == D.XL_AREA_STACKED
    dash.Range(D.SELECTOR_CELL).Value = com.as_cell(D.ALL_TEAMS)
    wb.Application.Calculate()


@then("le graphique Flow Time compte par tranche de 5 jours les Features de la référence Python, et sa note donne leur moyenne et leur médiane")
def _histogram(world):
    """AL, 2026-12-08: the histogram of SAFe (figure 8). The Features done in a PI and counted in Flow Time, every PI; the generated data spreads
    them over several ranges, and the tickets of the teams (left out) took days of the same ranges."""
    from jira2dashboard.flow import flow_time_histogram as H
    from jira2dashboard.standalone.charts_svg import flow_time_histogram
    names, labels, rows = chart_blocks(world["wb"], world)["flow_time_histogram"]
    bins, note = flow_time_histogram(world["items"], world["periods"])
    assert names == [D.FEATURES] and [int(v) for v in labels] == [b.lower for b in bins]
    assert [int(r[0]) for r in rows] == [b.count for b in bins]
    assert sum(1 for b in bins if b.count) >= (2 if len(world["periods"]) > 1 else 1)
    assert chart_note(world, "flow_time_histogram") == note, (chart_note(world, "flow_time_histogram"), note)
    assert any(i.team != "ART" and i.flow_time_days for i in world["items"])        # tickets the histogram must leave out
    assert H.summary(world["items"], world["periods"]).count == sum(b.count for b in bins)


@then("les graphiques sont exportés en PNG")
def _png(world):
    files = sheets.export_charts_to_look_at(world["wb"], "flow")          # kept in out\manual_test\charts\flow
    assert set(files) == {s.name for s in D.CHARTS}
    for path in files.values():
        data = Path(path).read_bytes()
        assert data[:8] == b"\x89PNG\r\n\x1a\n" and len(data) > 5000, path


@then(parsers.parse('la table Metrics reproduit la référence Python en mode "{mode}"'))
def _metrics(world, mode):
    as_of = world["dataset"].as_of
    expected = {(m.period, m.team): m for m in flow_metrics(world["items"], world["periods"], mode, as_of)}
    rows = table_dicts(world["wb"], "Metrics")
    seen, wrong = 0, []
    for row in rows:
        want = expected.get((row["PI"], row["Team"]))
        if want is None:
            assert row["Velocity"] == 0, row                         # a team without any issue
            continue
        seen += 1
        pairs = {
            "Velocity": (row["Velocity"], want.velocity), "FlowTimeCount": (row["FlowTimeCount"], want.flow_time_count),
            "FlowTimeExcluded": (row["FlowTimeExcluded"], want.flow_time_excluded),
            "FlowTimeMedian": (row["FlowTimeMedian"], want.flow_time_median),
            "FlowTimeP85": (row["FlowTimeP85"], want.flow_time_p85),
            "FlowLoadAverage": (row["FlowLoadAverage"], want.flow_load_average),
            "FlowLoadEnd": (row["FlowLoadEnd"], want.flow_load_end),
            "FlowEfficiency": (row["FlowEfficiency"], want.flow_efficiency),
            "FlowPredictability": (row["FlowPredictability"], want.flow_predictability),
        }
        for bucket in BUCKETS:
            for column, shares in (("DistDone", want.distribution_done), ("DistWip", want.distribution_wip)):
                pairs[f"{column}{bucket}"] = (row[f"{column}{bucket}"],
                                              NOT_COMPUTABLE if shares == NOT_COMPUTABLE else shares[bucket])
        for column, (got, wanted) in pairs.items():
            if column == "FlowPredictability":
                ok = got == wanted == NOT_COMPUTABLE
            else:
                ok = same_figure(got, wanted)
            if not ok:
                wrong.append((row["PI"], row["Team"], column, got, wanted))
    assert wrong == [], wrong[:8]
    assert seen == len(expected) > 10                            # 2 PIs x the teams
    figures = [r["FlowTimeMedian"] for r in rows if r["FlowTimeMedian"] != NOT_COMPUTABLE]
    assert len(figures) > 5 and any(r["FlowEfficiency"] != NOT_COMPUTABLE for r in rows)


# --- jira_config.feature: 1. Extract from Jira reads the configuration of Jira (AL, 2026-12-07) ----------------------------

PREVIEW = "/rest/api/3/workflows/preview"
MSO_FORM_CONTROL = 8                 # Shape.Type of a Form button
YELLOW = 255 + 242 * 256 + 204 * 65536          # RGB(255, 242, 204): the colour of a cell filled from Jira, to confirm
TO_CONFIRM = "To confirm: proposed from Jira"
TYPED = ("TeamField", "customfield_99")         # an id the person typed: the extraction never changes it


def sheet_rows(wb, name):
    """Rows of a sheet as dicts (header -> value); empty cells as "". The empty rows at the end are left out: a format reaches further down
    than the data (the dates of PIs are formatted down to row 500, AL 2026-12-08), and the used range with it."""
    values = wb.Worksheets(S.of(name)).UsedRange.Value
    if not isinstance(values, tuple):                         # an empty sheet (no header either): no row
        return []
    header, rows = values[0], list(values[1:])
    while rows and all(v is None or v == "" for v in rows[-1]):
        rows.pop()
    return [{h: ("" if v is None else v) for h, v in zip(header, row)} for row in rows]


def param_rows(sheet):
    return next(s for s in load_all() if s.name == sheet).rows


def number_or_text(value):
    return int(value) if isinstance(value, float) and value.is_integer() else value


def jira_field_ids(world, typed: dict[str, str] | None = None) -> dict[str, str]:
    """The field ids of Config after 1. Extract from Jira when the scenario typed none: the one field of the fake catalog that fits each by its name
    (modPropose), so the id of the data of the fake Jira; `typed` the ones the scenario typed. Never read back from the workbook (the oracle)."""
    return {name: getattr(world["dataset"].fields, attr) or "" for name, attr in FIELD_IDS.items()} | (typed or {})


def config_cell(wb, name):
    ws = wb.Worksheets(S.of("Config"))
    return ws.Cells(next(r for r in range(2, 100) if ws.Cells(r, 1).Value == name), 2)


def note_of(cell) -> str | None:
    return None if cell.Comment is None else cell.Comment.Text()


@given(parsers.parse("le faux Jira refuse l'aperçu des workflows avec {status:d}"))
def _preview_refused(world, status):
    world["jira"].fail_next("POST", PREVIEW, status, times=100)


@given("la feuille Config n'a pas BlocksLinkType ni d'identifiant de champ, sauf celui du champ Team saisi à la main")
def _no_field_ids(world):
    for name in FIELD_IDS:
        set_config(world["wb"], name, "")
    set_config(world["wb"], "BlocksLinkType", "")
    set_config(world["wb"], *TYPED)


@given(parsers.parse('IsUserProjectAdmin vaut "{value}" dans la feuille Config'))
def _is_admin(world, value):
    set_config(world["wb"], "IsUserProjectAdmin", value)


@when("j'attends la fin de l'extraction du bouton")
def _wait_for_the_extraction(world):
    samples = wait_for(world, lambda text: text.startswith(("Extracted", "Stopped")))
    assert samples[-1][0].startswith("Extracted"), samples[-1]
    world["status"] = samples[-1][0]


def filled_from_jira(world) -> list[str]:
    """The cells of Config the first scenario leaves to Jira: every field id the fake Jira has, but the typed one, and BlocksLinkType."""
    return [name for name, value in jira_field_ids(world).items() if value and name != TYPED[0]] + ["BlocksLinkType"]


def types_from_jira(world) -> list[str]:
    """The issue types of the tickets that params/issuetypes.md lacks: the rows the extraction adds to IssueTypes (case ignored)."""
    known = {row[0].lower() for row in param_rows("IssueTypes")}
    return sorted({i.type for i in world["dataset"].issues if i.type.lower() not in known})


def pis_from_jira(world) -> list[str]:
    """The PIs that the Features of the dataset carry (types of the Role Feature in params/issuetypes.md) and that the sheet PIs (as the
    scenario typed it: world["typed_pis"]) lacks: the rows the extraction adds, in their order (standalone/config_from_jira, the twin)."""
    from jira2dashboard.params.model import ParamSheet
    from jira2dashboard.standalone.config_from_jira import feature_pis, pi_names
    features = {row[0] for row in param_rows("IssueTypes") if row[1] == "Feature"}
    typed = tuple((name, None, None) for name in world.get("typed_pis", ()))
    return pi_names(ParamSheet("PIs", ("PI", "Start", "End"), typed), feature_pis(to_flow_issues(world["dataset"]), features))


def pis_status(world) -> str:
    return f" | {S.of('PIs')}: {len(pis_from_jira(world))} PIs of the Features, without dates: type Start and End"


@then("l'état du tableau de bord dit combien de cellules de Config viennent de Jira")
def _status_counts_the_cells(world):
    n, types = len(filled_from_jira(world)), len(types_from_jira(world))
    assert n >= 6 and types >= 2, (n, types)
    assert (f" | {S.of('Config')}: {n} cells from Jira, in yellow: to confirm | {S.of('IssueTypes')}: {types} types from Jira, in yellow: "
            f"to confirm{pis_status(world)} | Next: click ") in world["status"], world["status"]


@then("l'état du tableau de bord dit combien de PIs des Features sont à dater")
def _status_counts_the_pis(world):
    assert pis_from_jira(world) and f"{pis_status(world)} | Next: click " in world["status"], world["status"]


@given("la feuille PIs a le premier PI des Features, écrit en minuscules, avec ses dates")
def _typed_pi(world):
    first = pis_from_jira(world)[0].lower()
    put_pis(world["wb"], [(first, dt.datetime(2026, 1, 5), dt.datetime(2026, 3, 2))])
    world["typed_pis"] = (first,)


@then("la feuille PIs garde la ligne tapée sans jaune")
def _typed_pi_kept(world):
    ws = world["wb"].Worksheets(S.of("PIs"))
    assert ws.Cells(2, 1).Value == world["typed_pis"][0] and ws.Cells(2, 2).Value2 == com.to_excel_serial(dt.datetime(2026, 1, 5))
    assert {ws.Cells(2, c).Interior.Color for c in (1, 2, 3)} != {YELLOW} and note_of(ws.Cells(2, 2)) is None


@then("la feuille PIs reçoit les PIs des Features, sans dates, en jaune avec la note, dans l'ordre naturel des noms")
def _pis_added(world):
    """AL, 2026-12-07: Jira has no PI with dates. The rows under those typed: the PIs of the Features the sheet lacks, Start and End empty and
    yellow, the note on Start; a PI that only tickets of other types carry is never added."""
    from jira2dashboard.standalone.config_from_jira import feature_pis
    ws, typed, expected = world["wb"].Worksheets(S.of("PIs")), len(world.get("typed_pis", ())), pis_from_jira(world)
    assert expected, "no PI carried by the Features of the dataset"
    got = [ws.Cells(2 + typed + n, 1).Value for n in range(len(expected) + 1)]
    assert got == expected + [None], got
    for n in range(len(expected)):
        start, end = ws.Cells(2 + typed + n, 2), ws.Cells(2 + typed + n, 3)
        assert (start.Value, end.Value, start.Interior.Color, end.Interior.Color) == (None, None, YELLOW, YELLOW), n
        assert note_of(start) == "A PI of the Features of Jira: type its Start and End (UTC dates, End excluded)", n
    others = set(feature_pis(to_flow_issues(world["dataset"]), {i.type for i in world["dataset"].issues} - {"Feature"})) - set(expected)
    assert not others & set(got), others


@then("les identifiants de champs vides sont ceux du faux Jira, en jaune avec la note à confirmer")
def _field_ids_from_jira(world):
    wb, expected = world["wb"], jira_field_ids(world, dict([TYPED]))
    for name in filled_from_jira(world)[:-1]:
        cell = config_cell(wb, name)
        assert (cell.Value, cell.Interior.Color, note_of(cell)) == (expected[name], YELLOW, TO_CONFIRM), name


@then("l'identifiant saisi à la main n'a pas changé")
def _typed_id_kept(world):
    cell = config_cell(world["wb"], TYPED[0])
    assert cell.Value == TYPED[1] and cell.Interior.Color != YELLOW and note_of(cell) is None


@then("BlocksLinkType vaut Blocks, en jaune avec la note à confirmer")
def _blocks_from_jira(world):
    cell = config_cell(world["wb"], "BlocksLinkType")
    assert (cell.Value, cell.Interior.Color, note_of(cell)) == ("Blocks", YELLOW, TO_CONFIRM)


@then("la feuille JiraIssueTypes donne le workflow de chaque type de ticket de chaque projet des tickets du Filter")
def _issue_types(world):
    issues = world["dataset"].issues
    expected = {(key, i.type, i.workflow) for key in project_keys() for i in issues if i.project == key}
    rows = sheet_rows(world["wb"], "JiraIssueTypes")
    assert {(r["Project"], r["IssueType"], r["Workflow"]) for r in rows} == expected
    assert len(rows) == len(expected)
    assert {r["Subtask"] for r in rows if r["IssueType"] == "Sub-task"} == {"Yes"}


@then("la feuille JiraWorkflows redonne les statuts de la feuille Workflows, avec une catégorie proposée et les statuts libres")
def _workflows(world):
    proposed = {"Backlog": "Backlog", "Active": "", "Wait": "", "Done": "Done", "Removed": "Done"}  # Jira has 3 categories
    first: dict[str, str] = {}                                                    # the status of creation: the first row of the workflow
    for wf, status, *_rest in param_rows("Workflows"):
        first.setdefault(wf, status)
    expected = {(wf, status): (1 if status == first[wf] else "", proposed[category], free)
                for wf, status, category, _end, free in param_rows("Workflows")}
    rows = sheet_rows(world["wb"], "JiraWorkflows")
    got = {(r["Workflow"], r["Status"]): (number_or_text(r["Initial"]), r["Category"], number_or_text(r["IsFree"])) for r in rows}
    assert got == expected
    assert len(rows) == len(expected)
    from jira2dashboard.flow.status_rules import first_in_progress
    catalog, moves = world["dataset"].catalog, param_rows("Transitions")
    for wf in first:                                                                 # IsEnd: every Done status; IsStart: the first status in progress from the creation
        categories = {status: catalog.jira_category(wf, status)[0] for w, status, *_rest in param_rows("Workflows") if w == wf}
        start = first_in_progress(first[wf], [(a, b) for w, a, b in moves if w == wf], categories)
        got_flags = {r["Status"]: (number_or_text(r["IsStart"]), number_or_text(r["IsEnd"])) for r in rows if r["Workflow"] == wf}
        assert got_flags == {s: (1 if s == start else "", 1 if c == "done" else "") for s, c in categories.items()}, (wf, got_flags)
        assert start, wf


@then("la feuille JiraTransitions redonne les passages de la feuille Transitions")
def _transitions(world):
    rows = sheet_rows(world["wb"], "JiraTransitions")
    assert sorted((r["Workflow"], r["From"], r["To"]) for r in rows) == sorted(row[:3] for row in param_rows("Transitions"))


@then("les feuilles JiraWorkflows et JiraTransitions disent quels projets utilisent chaque workflow")
def _workflow_projects(world):
    users: dict[str, set] = {}
    for i in world["dataset"].issues:
        if i.project in project_keys():
            users.setdefault(i.workflow, set()).add(i.project)
    for name, workflow_column in (("JiraWorkflows", "Workflow"), ("JiraTransitions", "Workflow")):
        rows = sheet_rows(world["wb"], name)
        assert rows and all(set(r["Project"].split(", ")) == users[r[workflow_column]] for r in rows), name
    assert all(r["Scope"] == "DIRECTED" and r["TransitionId"] != "" for r in sheet_rows(world["wb"], "JiraTransitions"))


@then("la feuille IssueTypes garde ses rôles et ajoute les autres types des tickets, avec un rôle proposé, en jaune avec la note à confirmer")
def _type_roles(world):
    """AL, 2026-12-07: the fake Jira's Feature is its top level (1), its Sub-task a sub-task, the other types Team (config.ISSUE_TYPES)."""
    wb = world["wb"]
    rows = sheet_rows(wb, "IssueTypes")
    repo = param_rows("IssueTypes")
    assert [(r["IssueType"], r["Role"]) for r in rows[:len(repo)]] == [tuple(row) for row in repo]
    added = rows[len(repo):]
    assert sorted(r["IssueType"] for r in added) == types_from_jira(world) and {r["Role"] for r in added} == {"Team"}
    ws = wb.Worksheets(S.of("IssueTypes"))
    for n in range(len(rows)):
        cell = ws.Cells(n + 2, 2)
        assert (cell.Interior.Color == YELLOW, note_of(cell)) == ((True, TO_CONFIRM) if n >= len(repo) else (False, None)), n


@when(parsers.parse('je donne le rôle "{role}" au type "{name}" dans la feuille IssueTypes'))
def _set_role(world, role, name):
    ws = world["wb"].Worksheets(S.of("IssueTypes"))
    ws.Cells(next(r for r in range(2, 100) if ws.Cells(r, 1).Value == name), 2).Value = role


@then("la table ItemFlow met chaque ticket de type Feature dans l'équipe de son projet")
def _features_in_their_project(world):
    wb = world["wb"]
    project = {r["Key"]: r["Project"] for r in table_dicts(wb, "Issues")}
    features = [r for r in table_dicts(wb, "ItemFlow") if r["Type"] == "Feature"]
    assert features and all(r["Team"] == project[r["Key"]] for r in features)
    assert "ART" not in {r["Team"] for r in table_dicts(wb, "ItemFlow")}


@then(parsers.parse('le type "{name}" a toujours le rôle "{role}" dans la feuille IssueTypes, sans jaune'))
def _role_kept(world, name, role):
    ws = world["wb"].Worksheets(S.of("IssueTypes"))
    rows = [r for r in range(2, 100) if ws.Cells(r, 1).Value == name]
    assert len(rows) == 1 and ws.Cells(rows[0], 2).Value == role and ws.Cells(rows[0], 2).Interior.Color != YELLOW


@then("les feuilles JiraWorkflows et JiraTransitions n'ont que leurs en-têtes")
def _no_workflow(world):
    for name in ("JiraWorkflows", "JiraTransitions"):
        assert sheet_rows(world["wb"], name) == [], name


@then("le journal local dit combien de champs Jira a donnés et de cellules de Config il a remplies, sans jeton, adresse ni réponse de Jira")
def _config_from_jira_log(world):
    lines, text = logged_run(world, "button " + D.EXTRACT_CAPTION)
    n, config = len(filled_from_jira(world)), S.of("Config")
    ended = [rest[0] for kind, *rest in lines if kind == "END"]
    fields = len(world["dataset"].fields.catalog())
    assert any(e.startswith(f"Jira fields and link types: {fields} fields, {n} cells of {config} from Jira | ") for e in ended), ended
    assert any(e.startswith(f"values from Jira in {config} | ") for e in ended), ended               # written with the raw sheets
    for secret in ("tok-123", "me@example.com", "127.0.0.1", "http", "{", "workflows/preview", "Story point estimate"):   # no name of a field
        assert secret not in text, secret


@then("le journal local dit que les workflows de Jira n'ont pas pu être lus, avec le code J2D-JIRA-030")
def _workflows_refused_log(world):
    _lines, text = logged_run(world, "button " + D.EXTRACT_CAPTION)
    assert " WARN J2D-JIRA-030 | the workflows of Jira could not be read (" in text, text[-800:]


@then("le journal local dit que les workflows de Jira ne sont pas lus faute d'être administrateur")
def _not_admin_log(world):
    _lines, text = logged_run(world, "button " + D.EXTRACT_CAPTION)
    assert " INFO workflows of Jira not read: IsUserProjectAdmin is False" in text, text[-800:]


@then("le faux Jira n'a reçu aucun appel à l'aperçu des workflows")
def _no_preview(world):
    assert not [r for r in world["jira"].requests if r.path.endswith("/workflows/preview")]


# --- first use: the first steps, the sheet Manual and the column Mandatory of Config (first_use.feature) --------------

def dashboard_buttons(wb):
    """{caption: OnAction} of the Form buttons of the Dashboard."""
    return {shape.TextFrame.Characters().Text: shape.OnAction
            for shape in wb.Worksheets(S.of("Dashboard")).Shapes if shape.Type == MSO_FORM_CONTROL}


def column_values(ws, row, column, count):
    return [cells[0] for cells in ws.Range(ws.Cells(row, column), ws.Cells(row + count - 1, column)).Value]


@given("le classeur à livrer")
def _delivered(world, flow_workbook):
    world["wb"] = flow_workbook["wb"]


@then("le Dashboard donne les premières étapes, avec « 1. Extract from Jira » avant « 2. Compute the metrics »")
def _first_steps(world):
    dash, steps = world["wb"].Worksheets(S.of("Dashboard")), manual.first_steps()
    first = dash.Range(D.STEPS_CELL)
    assert column_values(dash, first.Row, first.Column, len(steps) + 1) == steps + [None]     # nothing after the block
    assert first.Font.Bold
    order = [next(n for n, line in enumerate(steps) if caption in line) for caption in (D.EXTRACT_CAPTION, D.COMPUTE_CAPTION)]
    assert order[0] < order[1], order
    cells = {shape.TextFrame.Characters().Text: shape.TopLeftCell.Address.replace("$", "")          # one Jira button (AL, 2026-12-07)
             for shape in dash.Shapes if shape.Type == MSO_FORM_CONTROL}
    assert cells == {D.EXTRACT_CAPTION: D.EXTRACT_CELL, D.COMPUTE_CAPTION: D.COMPUTE_CELL, D.DRAW_CAPTION: D.DRAW_CELL,
                     D.CANCEL_CAPTION: D.CANCEL_CELL}, cells


@then("l'onglet Manual suit le Dashboard et reproduit le manuel")
def _manual_sheet(world):
    wb = world["wb"]
    assert [wb.Worksheets(1).Name, wb.Worksheets(2).Name] == [S.of("Dashboard"), S.of(manual.MANUAL_SHEET)]
    config = next(sheet for sheet in load_all() if sheet.name == "Config")
    rows, ws = manual.manual(mandatory_parameters(config)), wb.Worksheets(S.of(manual.MANUAL_SHEET))
    assert column_values(ws, 1, 1, len(rows) + 1) == [text for _kind, text in rows] + [None]
    assert [bool(ws.Cells(n, 1).Font.Bold) for n in range(1, len(rows) + 1)] == [kind == manual.HEADING
                                                                                 for kind, _text in rows]


@then("la feuille Config a les colonnes Example et Mandatory")
def _mandatory_column(world):
    ws = world["wb"].Worksheets(S.of("Config"))
    assert [ws.Cells(1, column).Value for column in range(1, 6)] == [
        "Parameter", "Value", "Example", "Mandatory", "Description"]


@when(parsers.parse('je vide le paramètre "{name}" de la feuille Config'))
def _empty_parameter(world, name):
    set_config(world["wb"], name, "")


@when("je clique sur le bouton « 1. Extract from Jira »")
def _click_extract(world, request):
    request.addfinalizer(lambda: macro(world, "AbortExtraction"))        # no slice must outlive the scenario
    on_action = dashboard_buttons(world["wb"])[D.EXTRACT_CAPTION]          # the button the user clicks
    macro(world, on_action.rpartition(".")[2])
    world["status"] = macro(world, "ProgressSnapshot").partition("|")[2]


@when("je clique sur le bouton « 2. Compute the metrics »")
def _click_compute(world):
    on_action = dashboard_buttons(world["wb"])[D.COMPUTE_CAPTION]                         # the button the user clicks
    macro(world, on_action.rpartition(".")[2])
    world["status"] = macro(world, "ProgressSnapshot").partition("|")[2]


@then(parsers.parse("l'état du tableau de bord nomme les paramètres obligatoires vides \"{names}\""))
def _mandatory_named(world, names):
    assert world["status"].startswith("Stopped | Code: J2D-CFG-002 | Message: "), world["status"]
    assert f"(Mandatory = True): {names} | Log: " in world["status"], world["status"]          # the log path ends it
    assert world["status"].endswith(str(log_file(world))), world["status"]                   # next to the workbook
    rows = status_rows(world)                                                                 # A3 the title, one row per field
    assert world["wb"].Worksheets(S.of("Dashboard")).Range(D.STATUS_CELL).Value == "Stopped", rows
    assert [name for name, _value in rows] == ["Code", "Message", "Log"] and rows[0][1] == "J2D-CFG-002", rows
    errors = [line for line in log_file(world).read_text(encoding="ascii").splitlines() if " ERROR " in line]
    assert errors and " ERROR J2D-CFG-002 | Btn" in errors[-1] and " | vbObjectError+608 | " in errors[-1], errors   # the code the client reads out
    run = log_file(world).read_text(encoding="ascii").splitlines()
    run = run[max(n for n, line in enumerate(run) if " RUN button " in line):]               # the last run
    assert any(line.endswith(f" PARAM {names} = (empty)") for line in run), run              # its inputs name the empty one
    assert any(line.endswith(" PARAM BaseUrl = (set)") for line in run), run                  # and never the address
    assert not any("127.0.0.1" in line or "http" in line for line in run), run
    assert re.search(r" RUN end stopped J2D-CFG-002 \| \d+\.\d{3} s$", run[-1]), run[-1]  # the code on the last line
    codes = {row["Code"]: row for row in sheet_rows(world["wb"], "ErrorCodes")}                  # the table is in the delivered workbook
    assert "J2D-CFG-002" in codes and "J2D-JIRA-401" in codes, sorted(codes)


@given("le classeur est rouvert en lecture seule")
def _reopen_read_only(world, flow_workbook, tmp_path, request):
    """A copy with the Config of this scenario, opened read-only as Excel does for a locked file (the module's workbook is left
    as it was). The Protected View itself cannot be driven: VBA does not run there; AL checks it by hand."""
    wb = flow_workbook["wb"]
    app, copy = wb.Application, tmp_path / "jira2dashboard_readonly.xlsm"
    wb.SaveCopyAs(str(copy))
    locked = app.Workbooks.Open(str(copy), 0, True)                    # UpdateLinks=0, ReadOnly=True (positional only)
    assert locked.ReadOnly
    request.addfinalizer(lambda: locked.Close(False))
    world["wb"] = locked
    world.pop("app", None), world.pop("prefix", None)                  # macro() reads them again, for this workbook


@then("l'état du tableau de bord dit que le classeur est verrouillé et qu'il faut activer la modification")
def _locked_workbook(world):
    assert world["status"].startswith("Stopped | Code: J2D-SYS-003 | Message: The workbook is locked: it is open read-only. "
                                      "If a yellow bar is shown at the top of Excel, click Enable Editing."), world["status"]
    assert "J2D-SYS-003" in {row["Code"] for row in sheet_rows(world["wb"], "ErrorCodes")}


@given("une première extraction a rempli la feuille Issues")
def _first_extraction(world):
    """The raw sheets only (the extraction of button 1, in one go)."""
    world["wb"].Application.Run(f"'{world['wb'].Name}'!modExtract.ExtractFlowData")
    world["issues_before"] = issue_rows(world)
    assert world["issues_before"] == len(world["dataset"].issues)


def issue_rows(world) -> int:
    return retry(lambda: world["wb"].Worksheets(S.of("Issues")).UsedRange.Rows.Count) - 1      # under the header


@when("le jeton ApiToken de la feuille Config est faux")
def _wrong_token(world):
    world["requests_from"] = len(world["jira"].requests)
    set_config(world["wb"], "ApiToken", "a-wrong-token")


@then("l'état du tableau de bord donne le code J2D-JIRA-401 et dit de vérifier Email et ApiToken dans la feuille Config_from_user")
def _wrong_account_named(world):
    rows = status_rows(world)
    assert world["wb"].Worksheets(S.of("Dashboard")).Range(D.STATUS_CELL).Value == "Stopped", rows
    assert [name for name, _value in rows] == ["Code", "Message", "Log"] and rows[0][1] == "J2D-JIRA-401", rows    # no " | " in the message
    assert f"In the sheet {S.of('Config')} check Email and ApiToken: an API token without scopes, made at id.atlassian.com" in rows[1][1], rows


@then("avec le jeton faux, le faux Jira n'a reçu que la vérification du compte")
def _only_the_login(world):
    asked = [(r.method, r.path) for r in world["jira"].requests[world["requests_from"]:]]
    assert asked == [("GET", "/rest/api/3/myself")], asked                       # never the empty lists of an unknown visitor


@then("la feuille Issues garde les tickets de la première extraction")
def _results_kept(world):
    assert issue_rows(world) == world["issues_before"]                         # the extraction did not clear them


@then("le faux Jira n'a reçu aucune requête")
def _no_request(world):
    assert world["jira"].requests == []


@then("chaque recherche du faux Jira a pour JQL le Filter de la feuille Config seul, trié par clé")
def _jql_is_the_filter(world):
    """No sheet Projects since 2026-12-06 (AL): the extraction asks Jira the Filter of Config alone, as typed, with the order of the pages."""
    searched = [r.query["jql"][0] for r in world["jira"].requests if r.path == "/rest/api/3/search/jql"]
    assert searched and set(searched) == {f"({filter_of(project_keys())}) ORDER BY key ASC"}, sorted(set(searched))


# --- what the status says after an extraction (modHealth) -----------------------------------------------------------------

@given("seul le premier PI reste dans la feuille PIs")
def _one_pi(world):
    ws = world["wb"].Worksheets(S.of("PIs"))
    ws.Range(ws.Cells(3, 1), ws.Cells(ws.Rows.Count, 3)).ClearContents()


@when("j'attends la fin de l'extraction du bouton, puis je calcule et je dessine")
def _wait_for_the_button(world):
    samples = wait_for(world, lambda text: text.startswith(("Extracted", "Stopped")))
    assert samples[-1][0].startswith("Extracted"), samples[-1]
    _compute_and_draw(world)


@then("l'état du tableau de bord dit combien de tickets terminés sont hors des PIs")
def _done_outside(world):
    wb = world["wb"]
    status = macro(world, "ProgressSnapshot").partition("|")[2]
    done = [r for r in table_dicts(wb, "ItemFlow") if r["DoneUtc"] not in ("", None)]
    found = re.search(r" \| Done outside the PIs: (\d+) of (\d+) done tickets", status)
    assert found, status
    assert int(found.group(2)) == len(done) and 0 < int(found.group(1)) <= len(done), (found.groups(), len(done))
    assert "add PIs to " + S.of("PIs") in status
    assert " | Without a team: " not in status and " | Cells in error: " not in status, status      # nothing else to see here
    assert " | Column types: " not in status, status


@then("l'état du tableau de bord ne signale ni ticket sans équipe, ni statut inconnu, ni cellule en erreur")
def _nothing_to_check(world):
    status = macro(world, "ProgressSnapshot").partition("|")[2]
    # not " | Done outside the PIs: ": the fake data holds tickets done before the first PI of the scenario
    for field in (" | Without a team: ", " | Statuses not in Workflows: ", " | Cells in error: ", " | Column types: "):
        assert field not in status, status


# --- art_metrics_excel.feature: the scenario art-metrics on the real workbook ------------------------------------------------
# The expected numbers are the hand-worked ones of tests/art_oracle.py (oracle L0); the tables are also compared with the reference.

def art_table(world, name):
    return table_dicts(world["wb"], name)


@given("le faux Jira du scénario art-metrics")
def _art_jira(world, jira_server):
    from jira2dashboard.mockjira.scenarios import get
    from jira2dashboard.mockjira.server import MOCK_EMAIL, MOCK_TOKEN
    world["scenario"] = get("art-metrics")
    world["jira"] = jira_server(world["scenario"].dataset, credentials=(MOCK_EMAIL, MOCK_TOKEN))


@given("le classeur à livrer rempli pour ce scénario")
def _art_workbook(world, flow_workbook):
    wb = world["wb"] = flow_workbook["wb"]
    mock_workbook.fill_workbook(wb, world["jira"].base_url, world["scenario"])             # the same code as the copy of manual-test.ps1


def set_workflow_exceptions(world, rows):
    """Empties the sheet Workflows (the scenario's own complete rows) and writes `rows` (workflow, status, category, IsStart, IsEnd, IsFree) as exceptions."""
    ws = world["wb"].Worksheets(S.of("Workflows"))
    ws.Range("A2:F500").ClearContents()
    for n, row in enumerate(rows, start=2):
        for c, value in enumerate(row, start=1):
            if value not in (None, ""):
                ws.Cells(n, c).Value = value


@given("la feuille Workflows ne garde que les trois statuts d'attente comme exceptions")
def _only_waits(world):
    set_workflow_exceptions(world, [("", name, "Wait", None, None, None) for name in ("ready4PI", "ready2test", "ready2deploy")])


@given(parsers.parse('le paramètre "{name}" de la feuille Config vaut "{value}"'))
def _config_value(world, name, value):
    set_config(world["wb"], name, value)


@given("la feuille Workflows est vide")
def _no_exception(world):
    set_workflow_exceptions(world, [])


@when("je vide la feuille Workflows puis je calcule et je dessine")
def _art_no_exception_again(world):
    set_workflow_exceptions(world, [])
    _compute_and_draw(world)


@when("je remets les trois statuts d'attente puis je calcule et je dessine")
def _art_waits_again(world):
    set_workflow_exceptions(world, [("", name, "Wait", None, None, None) for name in ("ready4PI", "ready2test", "ready2deploy")])
    _compute_and_draw(world)


@then("le faux Jira n'a reçu aucune requête pendant le calcul et le dessin")
def _art_no_request(world):
    assert len(world["jira"].requests) == world["requests_before"], world["jira"].requests[world["requests_before"]:]
    assert world["status"].startswith("Drawn | "), world["status"]


@given("le faux Jira refuse la lecture des workflows")
def _art_no_workflows(world):
    world["jira"].fail_next("POST", "/rest/api/3/workflows/preview", 403, times=50)          # no project administrator right


@then("Flow Time, Flow Efficiency et Flow Load de l'ART ne sont calculables dans aucun PI")
def _art_not_computable(world):
    from art_oracle import VELOCITY
    rows = [r for r in art_table(world, "Metrics") if r["Team"] == "ART"]
    assert len(rows) == len(VELOCITY)
    for column in ("FlowTimeMedian", "FlowTimeP85", "FlowEfficiency", "FlowLoadAverage", "FlowLoadEnd"):
        assert {r[column] for r in rows} == {"not computable"}, (column, [r[column] for r in rows])
    assert {r["Load"] for r in art_table(world, "DailyLoad") if r["Team"] == "ART"} <= {None, ""}       # no day: never a false 0


@then("chaque Feature livrée est hors du Flow Time faute de statut de départ dans les règles")
def _art_left_out(world):
    from art_oracle import NO_START_REASON, NO_START_RELEASED
    done = [r for r in art_table(world, "ItemFlow") if r["Account"] == "Done in a PI" and r["Team"] == "ART"]       # the sub-tasks: team TTT
    assert len(done) == NO_START_RELEASED and {r["WhyNotInFlowTime"] for r in done} == {NO_START_REASON}


@then("le journal et les champs de santé disent pourquoi, avec les codes calculés à la main")
def _art_told(world):
    from art_oracle import NO_START_HEALTH, NO_START_WARNINGS
    wb = world["wb"]
    health = wb.Application.Run(f"'{wb.Name}'!modHealth.HealthFields", wb)        # first: it writes the WARN J2D-CFG-017 (the synchronous run writes no health)
    text = log_file(world).read_bytes()[world.get("log_from", 0):].decode("ascii")
    assert all(w in text for w in NO_START_WARNINGS), text[-3000:]
    assert all(f" | {field}" in health for field in NO_START_HEALTH), health


@then("la table FlowTimeCheck de l'ART est celle calculée à la main")
def _art_flow_time_check(world):
    from art_oracle import FLOW_TIME_CHECK
    art_flow_time_check(world, FLOW_TIME_CHECK)


@then("la table FlowTimeCheck de l'ART est celle calculée à la main, sans statut de départ")
def _art_flow_time_check_no_start(world):
    from art_oracle import FLOW_TIME_CHECK_NO_START
    art_flow_time_check(world, FLOW_TIME_CHECK_NO_START)


def art_flow_time_check(world, expected):
    got = {r["PI"]: tuple(r[c] for c in ("Done", "ExclReopened", "ExclNoStartRule", "ExclNeverStarted", "ExclBackToBacklog", "Counted", "Gap", "Reason"))
           for r in art_table(world, "FlowTimeCheck") if r["Team"] == "ART"}
    assert got == expected, {k: (got.get(k), v) for k, v in expected.items() if got.get(k) != v}


@then("la table FlowEfficiencyCheck de l'ART est celle calculée à la main")
def _art_flow_efficiency_check(world):
    from art_oracle import FLOW_EFFICIENCY_CHECK
    art_flow_efficiency_check(world, FLOW_EFFICIENCY_CHECK)


@then("la table FlowEfficiencyCheck de l'ART est celle calculée à la main, sans statut Wait")
def _art_flow_efficiency_check_no_wait(world):
    from art_oracle import FLOW_EFFICIENCY_CHECK_NO_START
    art_flow_efficiency_check(world, FLOW_EFFICIENCY_CHECK_NO_START)


def art_flow_efficiency_check(world, expected):
    got = {r["PI"]: tuple("" if r[c] is None else r[c] for c in ("Counted", "WithUnclassified", "ActiveDays", "WaitDays", "WaitStatuses",
                                                                           "Efficiency", "Gap", "Reason"))
           for r in art_table(world, "FlowEfficiencyCheck") if r["Team"] == "ART"}
    assert set(got) == set(expected)
    for label, want in expected.items():
        assert all((abs(g - w) < 1e-9) if isinstance(w, (int, float)) and not isinstance(w, bool) and w != "" else g == w
                   for g, w in zip(got[label], want)), (label, got[label], want)


@then("la table FlowLoadCheck de l'ART est celle calculée à la main")
def _art_flow_load_check(world):
    from art_oracle import FLOW_LOAD_CHECK
    art_flow_load_check(world, FLOW_LOAD_CHECK)


@then("la table FlowLoadCheck de l'ART est celle calculée à la main, sans statut de départ")
def _art_flow_load_check_no_start(world):
    from art_oracle import FLOW_LOAD_CHECK_NO_START
    art_flow_load_check(world, FLOW_LOAD_CHECK_NO_START)


def art_flow_load_check(world, expected):
    got = {r["PI"]: (tuple("" if r[c] is None else r[c] for c in ("Days", "DaysMeasured", "StartStatuses", "Gap", "Reason")),
                                  "" if r["Average"] is None else r["Average"], "" if r["AtEnd"] is None else r["AtEnd"]) for r in art_table(world, "FlowLoadCheck") if r["Team"] == "ART"}
    assert {label: figures for label, (figures, _average, _end) in got.items()} == expected
    computable = {label: (average != "", at_end != "") for label, (_figures, average, at_end) in got.items()}
    assert set(computable.values()) == ({(False, False)} if "no start status" in next(iter(expected.values()))[4] else {(True, True)}), computable


@then("la table FlowDistCheck de l'ART est celle calculée à la main")
def _art_flow_distribution_check(world):
    from art_oracle import FLOW_DISTRIBUTION_CHECK as expected
    from jira2dashboard.flow.metrics import BUCKETS
    got = {r["PI"]: (r["Done"], tuple(r[b] for b in BUCKETS), r["Gap"], "" if r["Reason"] is None else r["Reason"],
                                  "" if r["Note"] is None else r["Note"]) for r in art_table(world, "FlowDistCheck") if r["Team"] == "ART"}
    assert got == expected, {k: (got.get(k), v) for k, v in expected.items() if got.get(k) != v}


@then("la Reconciliation demande de revoir le statut de départ et le statut Wait")
def _art_controls(world):
    from art_oracle import NO_START_CONTROLS
    rows = {r["Control"]: (r["Expected"], r["Found"], r["Result"]) for r in art_table(world, "Reconciliation")}
    assert {name: rows[name] for name in NO_START_CONTROLS} == NO_START_CONTROLS


@when("j'extrais et calcule")
def _art_run(world):
    wb = world["wb"]
    wb.Application.Run(f"'{wb.Name}'!modActions.ExtractAndCompute")


@when(parsers.parse('je passe le paramètre PredictabilityMode à "{mode}"'))
def _art_mode(world, mode):
    set_config(world["wb"], "PredictabilityMode", mode)
    world["wb"].Application.Calculate()


def art_close(value, expected):
    return isinstance(value, (int, float)) and abs(value - expected) < 1e-9


@then("la feuille PIMetrics donne pour les 4 PI 6 prévues et 6, 5, 3 et 4 faites")
def _art_pimetrics_a(world):
    from art_oracle import DONE_A, NOT_IN_SHEET, PIS, PLANNED
    rows = art_table(world, "PIMetrics")
    assert [r["PI"] for r in rows] == list(PIS) + list(NOT_IN_SHEET)
    assert [(r["FeaturesPlanned"], r["FeaturesDone"]) for r in rows[:4]] == [(PLANNED[pi], DONE_A[pi]) for pi in PIS]
    assert [(r["FeaturesPlanned"], r["FeaturesDone"] or "", r["FeaturePredictability"]) for r in rows[4:]] == [
        (n, "", NOT_COMPUTABLE) for n in NOT_IN_SHEET.values()]


@then("la feuille PIMetrics donne pour les 4 PI 6 prévues et 6, 5, 3 et 5 faites")
def _art_pimetrics_b(world):
    from art_oracle import DONE_B, PIS, PLANNED
    rows = art_table(world, "PIMetrics")
    assert [(r["FeaturesPlanned"], r["FeaturesDone"]) for r in rows[:4]] == [(PLANNED[pi], DONE_B[pi]) for pi in PIS]


@then("la Feature Predictability des PI est 100 %, 83,33 %, 50 % et 66,67 %")
def _art_ratios(world):
    got = [r["FeaturePredictability"] for r in art_table(world, "PIMetrics")]
    assert all(art_close(v, e) for v, e in zip(got, (1.0, 5 / 6, 3 / 6, 4 / 6))), got


@then("la table PIMetrics est celle du calcul de référence")
def _art_reference(world):
    scenario = world["scenario"]
    ds = scenario.dataset
    issues = to_flow_issues(ds)
    items = [item_flow(i, ds.as_of, jira_rules(ds)) for i in issues]
    settings = CheckSettings(feature_types=frozenset({"Feature"}), pis={p.name: (p.start, p.end) for p in scenario.pis})
    reference = feature_predictability(issues, items, settings)
    for p, row in zip(reference, art_table(world, "PIMetrics"), strict=True):      # PI-5 too: the sheet lacks it (any name is a PI, AL 2026-11-25)
        ratio = row["FeaturePredictability"]
        same_ratio = ratio == p.ratio if p.ratio == NOT_COMPUTABLE else art_close(ratio, p.ratio)
        assert (row["PI"], row["FeaturesPlanned"], row["FeaturesDone"]) == (p.pi, p.planned, "" if p.done is None else p.done) and same_ratio, (p, row)


@then("la vélocité par PI de l'ART est celle du scénario")
def _art_velocity(world):
    from art_oracle import VELOCITY
    rows = [r for r in art_table(world, "Metrics") if r["Team"] == "ART"]
    assert [r["PI"] for r in rows] == list(VELOCITY) and {r["PI"]: r["Velocity"] for r in rows} == VELOCITY      # the 4 PIs of the sheet, in order


@then("chaque PI qui livre a un Flow Time de 8 jours et le Flow Efficiency calculé à la main")
def _art_flow(world):
    from art_oracle import FLOW_EFFICIENCY, FLOW_TIME_DAYS, VELOCITY
    for r in (r for r in art_table(world, "Metrics") if r["Team"] == "ART"):
        pi = r["PI"]
        if VELOCITY[pi]:
            assert art_close(r["FlowTimeMedian"], FLOW_TIME_DAYS) and art_close(r["FlowTimeP85"], FLOW_TIME_DAYS), (pi, r["FlowTimeMedian"])
            assert art_close(r["FlowEfficiency"], FLOW_EFFICIENCY[pi]), (pi, r["FlowEfficiency"])
        else:
            assert r["FlowTimeMedian"] == NOT_COMPUTABLE and r["FlowEfficiency"] == NOT_COMPUTABLE, pi


@then("chaque statut dure en moyenne 1 jour, 2 jours pour le statut long du PI de la Feature")
def _art_durations(world):
    from art_oracle import CHAIN, LONG_STATUS, PI_OF_FEATURE
    durations = {}
    for r in art_table(world, "StatusIntervals"):
        if r["LeftUtc"] in ("", None) or int(r["Key"].rsplit("-", 1)[1]) > 25:
            continue                                                  # still open, or a sub-task of the Program (not a Feature)
        durations.setdefault((PI_OF_FEATURE[int(r["Key"].rsplit("-", 1)[1])], r["Status"]), []).append(float(r["DurationDays"]))
    assert {status for _pi, status in durations} >= set(CHAIN)
    for (pi, status), days in durations.items():
        if status != "todo":
            expected = 2.0 if status == LONG_STATUS[pi] else 1.0
            assert all(abs(d - expected) < 1e-6 for d in days), (pi, status, days)


@then("la feuille Workflows ne contient que les trois statuts Wait, la feuille Transitions rien, et les feuilles lues dans Jira que le workflow du programme")
def _art_only_its_own_parameters(world):
    """The parameter sheets hold what Jira cannot say (the Wait statuses); the workflow, its statuses and its moves come from Jira (AL, 2026-11-18)."""
    wb = world["wb"]
    assert [(r["Workflow"], r["Status"], r["Category"]) for r in sheet_rows(wb, "Workflows") if any(r.values())] == [
        ("Feature", "ready4PI", "Wait"), ("Feature", "ready2test", "Wait"), ("Feature", "ready2deploy", "Wait")]
    assert [r for r in sheet_rows(wb, "Transitions") if any(r.values())] == []
    assert {r["Workflow"] for r in sheet_rows(wb, "JiraWorkflows")} == {"program-workflow"}
    assert {r["Workflow"] for r in sheet_rows(wb, "JiraTransitions")} == {"program-workflow"}
    assert {(r["Project"], r["Workflow"]) for r in sheet_rows(wb, "JiraIssueTypes")} == {("TTT", "program-workflow")}
    assert {r["JiraWorkflow"] for r in table_dicts(wb, "ItemFlow")} == {"program-workflow"}              # every ticket of the Program


def dc28_flagged(world):
    """The keys of the tickets that DC28 flags (the column DC28 of ItemFlow) and the number of moves BadMove flags in StatusIntervals."""
    wb = world["wb"]
    wb.Application.Calculate()
    flagged = sorted(r["Key"] for r in table_dicts(wb, "ItemFlow") if r["DC28"] == 1)
    return flagged, sum(r["BadMove"] for r in table_dicts(wb, "StatusIntervals"))


@then("aucun passage n'est hors du workflow Jira de son ticket")
def _art_no_bad_move(world):
    wb = world["wb"]
    assert [r for r in sheet_rows(wb, "Transitions") if any(r.values())] == []                     # nothing typed: only Jira knows the moves
    intervals = table_dicts(wb, "StatusIntervals")
    assert {r["JiraWorkflow"] for r in intervals} == {"program-workflow"}                          # the Jira workflow of each ticket, from JiraIssueTypes
    assert sum(1 for r in intervals if r["Seq"] > 1) > 100                                          # many moves were judged
    from art_oracle import DC28_BAD_MOVES_PER_SUBTASK, DC28_SUBTASKS
    assert dc28_flagged(world) == (sorted(DC28_SUBTASKS), len(DC28_SUBTASKS) * DC28_BAD_MOVES_PER_SUBTASK)      # the sub-tasks skip steps; the 25 Features follow Jira


@then("un passage retiré du workflow Jira lève DC28 sur les Features qui l'ont pris et le remettre l'efface")
def _art_removed_move(world):
    """Mutation on the real workbook: the move analyzing -> ready4PI (every Feature of the scenario that went on from analyzing took it) leaves JiraTransitions."""
    from art_oracle import DC28_BAD_MOVES_PER_SUBTASK, DC28_SUBTASKS, PLANS_TAKING_THE_MOVES
    wb = world["wb"]
    ws = wb.Worksheets(S.of("JiraTransitions"))
    header = [c for c in ws.Range("A1:G1").Value2[0]]
    column = header.index("To") + 1
    row = next(r for r in range(2, 200) if ws.Cells(r, header.index("From") + 1).Value2 == "analyzing" and ws.Cells(r, column).Value2 == "ready4PI")
    ws.Cells(row, column).Value2 = "removed-by-the-test"
    try:
        features = PLANS_TAKING_THE_MOVES["analyzing>ready4PI"]
        flagged, moves = dc28_flagged(world)
        assert flagged == sorted([f"TTT-{n}" for n in range(1, features + 1)] + list(DC28_SUBTASKS)), flagged       # the 25 Features, and the sub-tasks as before
        assert moves == features + len(DC28_SUBTASKS) * DC28_BAD_MOVES_PER_SUBTASK, moves
    finally:
        ws.Cells(row, column).Value2 = "ready4PI"
    assert dc28_flagged(world) == (sorted(DC28_SUBTASKS), len(DC28_SUBTASKS) * DC28_BAD_MOVES_PER_SUBTASK)


@then("chaque graphique par équipe de la feuille Charts n'a que les séries ART et TTT")
def _art_only_the_art_series(world):
    ws = world["wb"].Worksheets(S.of(D.CHARTS_SHEET))
    team_charts = [s for s in D.CHARTS if s.series == D.TEAMS and s.band is None]
    assert team_charts
    for spec in team_charts:
        chart = ws.ChartObjects(spec.name).Chart
        assert [chart.SeriesCollection(n).Name for n in range(1, chart.SeriesCollection().Count + 1)] == ["ART", "TTT"], spec.name   # TTT: the sub-tasks


def chart_note(world, name):
    """The text under a chart of the sheet Charts (the cell right below it)."""
    ws = world["wb"].Worksheets(S.of(D.CHARTS_SHEET))
    row, column = D.chart_anchor([s.name for s in D.CHARTS].index(name))
    return str(ws.Cells(row + D.ROWS_PER_CHART, column).Value)


@then("la table PIStatusTime donne pour chaque PI ses Features livrées, la durée moyenne et la part de chaque statut calculées à la main")
def _art_status_time(world):
    from art_oracle import CHAIN, NOT_IN_SHEET, PI_ITEMS, PIS, STATUS_AVERAGE_DAYS, STATUS_SHARE
    rows = art_table(world, "PIStatusTime")
    assert [(r["PI"], r["Status"]) for r in rows] == [(pi, s) for pi in [*PIS, *NOT_IN_SHEET] for s in CHAIN]   # PI order, then the order of the flow (Jira)
    dated = [r for r in rows if r["PI"] in PIS]
    assert {r["PI"]: int(r["Items"]) for r in dated} == PI_ITEMS                                          # the item set, not only the shares
    assert all(art_close(r["AverageDays"], STATUS_AVERAGE_DAYS[r["PI"]][r["Status"]]) for r in dated), dated[:3]
    assert all(art_close(r["Share"], STATUS_SHARE[r["PI"]][r["Status"]]) for r in dated), dated[:3]
    assert all(r["Start"] and r["End"] for r in dated)                                                    # the dates come from the sheet PIs
    assert all(r["Items"] == NOT_COMPUTABLE and not r["Start"] for r in rows if r["PI"] in NOT_IN_SHEET)   # PI-5: no dates, not computable


@then("la table VelocityCheck donne pour chaque PI de l'ART autant de passages vers l'état de fin que de Features livrées, "
      "sans création ni réouverture")
def _art_velocity_check(world):
    from art_oracle import PIS, SUBTASK_TEAM, SUBTASK_VELOCITY, VELOCITY
    rows = [r for r in art_table(world, "VelocityCheck") if r["Team"] == "ART"]
    assert [r["PI"] for r in rows] == list(PIS)
    assert {r["PI"]: r["Velocity"] for r in rows} == VELOCITY                                             # the hand-worked figures
    assert {r["PI"]: r["Velocity"] for r in art_table(world, "VelocityCheck") if r["Team"] == SUBTASK_TEAM} == SUBTASK_VELOCITY   # the sub-tasks
    assert all(r["ChangedToEnd"] == r["Velocity"] == r["VelocityFeatures"] == r["ChangedToEndFeatures"] for r in rows)
    assert all(r["CreatedDone"] == 0 and r["ReopenedLater"] == 0 and r["Gap"] == 0 for r in rows)
    assert sum(r["Velocity"] for r in rows) == sum(VELOCITY.values()) > 0


@then("la table VelocityCheck est celle du calcul de référence et son écart est 0")
def _art_velocity_check_reference(world):
    from jira2dashboard.flow.velocity_check import velocity_check
    scenario, ds = world["scenario"], world["scenario"].dataset
    rules = jira_rules(ds)
    issues = to_flow_issues(ds)
    items = [item_flow(i, ds.as_of, rules) for i in issues]
    periods = {p.name: p for p in scenario.pis}
    from jira2dashboard.flow.checks import CheckSettings
    types = CheckSettings.from_params().feature_types
    got = art_table(world, "VelocityCheck")
    assert got
    for row in got:
        ref = velocity_check(issues, items, periods[row["PI"]], row["Team"], rules, types)
        assert (row["Velocity"], row["VelocityFeatures"], row["CreatedDone"], row["ChangedToEnd"], row["ChangedToEndFeatures"],
                row["ReopenedLater"], row["Gap"], row["Reason"]) == (ref.velocity, ref.velocity_features, ref.created_done,
                                                                     ref.changed_to_end, ref.changed_to_end_features, ref.reopened_later, ref.gap,
                                                                     ref.reason), (row, ref)


@then("les sous-tâches du Program sont dans l'équipe de leur projet TTT et aucun chiffre de l'ART ne les compte")
def _art_subtasks_team(world):
    from art_oracle import SUBTASK_TEAM, SUBTASK_VELOCITY, SUBTASKS
    flow = {r["Key"]: r for r in art_table(world, "ItemFlow")}
    assert {key: flow[key]["Team"] for key in SUBTASKS} == {key: SUBTASK_TEAM for key in SUBTASKS}           # not a Feature: the team of its project
    assert {r["Team"] for k, r in flow.items() if k not in SUBTASKS} == {"ART"}                                # the 25 Features
    assert all(flow[key]["DoneUtc"] not in ("", None) for key in SUBTASKS)
    metrics = art_table(world, "Metrics")
    assert {r["Team"] for r in metrics} == {"ART", SUBTASK_TEAM}
    assert {r["PI"]: r["Velocity"] for r in metrics if r["Team"] == SUBTASK_TEAM} == SUBTASK_VELOCITY


@then("chaque ticket est dans un seul compte de ItemFlow et les comptes sont ceux calculés à la main")
def _art_accounts(world):
    from collections import Counter
    from art_oracle import ACCOUNTS, RELEASED, SUBTASK_PI, SUBTASKS, VELOCITY
    rows = art_table(world, "ItemFlow")
    assert len({r["Key"] for r in rows}) == len(rows) == sum(ACCOUNTS.values())                           # 28 tickets, one line each
    assert Counter(r["Account"] for r in rows) == {k: v for k, v in ACCOUNTS.items() if v}                # the trial balance, typed by hand
    from art_oracle import SUBTASK_VELOCITY
    assert ACCOUNTS["Done in a PI"] == sum(VELOCITY.values()) + sum(SUBTASK_VELOCITY.values())            # the Velocity of the oracle (ART and TTT) is the same population
    by_key = {r["Key"]: r for r in rows}
    assert {n: by_key[f"TTT-{n}"]["DonePI"] for n in RELEASED} == {n: "PI-" + label[3] for n, label in RELEASED.items()}   # the PI of each release
    assert {k: by_key[k]["DonePI"] for k in SUBTASKS} == SUBTASK_PI                                       # the release PI of each sub-task
    assert all(by_key[k]["WhyNotInFlowTime"] == "" for k in by_key)                                       # nothing is reopened or started late here


def status_rules(world):
    ws = world["wb"].Worksheets(S.of("StatusRules"))
    last = ws.Cells(ws.Rows.Count, 1).End(-4162).Row
    return [tuple("" if v is None else v for v in row) for row in ws.Range(ws.Cells(2, 1), ws.Cells(last, 7)).Value2]


@then("la feuille StatusRules donne la catégorie, le début et la fin de chaque statut du scénario avec leur source")
def _art_status_rules(world):
    rules = {(r[0], r[1]): r[2:] for r in status_rules(world)}
    wait = ("Wait", 1.0, 0.0, 0.0, "user")                                    # in progress: a start too (AL, 2026-11-27)
    assert [rules[("Feature", s)] for s in ("ready4PI", "ready2test", "ready2deploy")] == [wait] * 3                      # the exceptions
    assert rules[("Feature", "todo")] == ("Backlog", 0.0, 0.0, 0.0, "Jira")                                         # new -> Backlog
    assert rules[("Feature", "analyzing")] == ("Active", 1.0, 0.0, 0.0, "Jira")                                     # in progress: a start
    assert rules[("Feature", "doing")][:4] == ("Active", 1.0, 0.0, 0.0) and rules[("Feature", "testing")][0] == "Active"
    assert rules[("Feature", "released")] == ("Done", 0.0, 1.0, 0.0, "Jira")                                        # every Done status ends the flow
    assert rules[("Feature", "deferred")] == ("Backlog", 0.0, 0.0, 1.0, "Jira")                                     # reached by a GLOBAL transition: free


@then("chaque PI qui livre a un Flow Time de 8 jours et un Flow Efficiency non calculable")
def _art_no_efficiency(world):
    from art_oracle import FLOW_TIME_DAYS, VELOCITY
    delivering = 0
    for r in (r for r in art_table(world, "Metrics") if r["Team"] == "ART"):
        if VELOCITY[r["PI"]]:
            delivering += 1
            assert art_close(r["FlowTimeMedian"], FLOW_TIME_DAYS) and r["FlowEfficiency"] == "not computable", (r["PI"], r["FlowEfficiency"])
    assert delivering == sum(1 for v in VELOCITY.values() if v)
    assert chart_note(world, "flow_efficiency") == ("8 of 8 points are not computable (gaps) - most often (8 of 8 rows of "
                                                     "FlowEfficiencyCheck_from_excel): no status is declared Wait (set Category = Wait in Workflows_from_user)")


@then("la feuille StatusRules ne contient que des règles venues de Jira, sans statut d'attente")
def _art_rules_from_jira_only(world):
    rules = status_rules(world)
    assert rules and {r[6] for r in rules} == {"Jira"} and "Wait" not in {r[2] for r in rules}, rules[:4]
    assert {r[1]: r[2] for r in rules if r[0] == "Feature"}["ready4PI"] == "Active"                          # in progress, Active by default


@then("la table PIStatusTime est celle du calcul de référence et ses totaux sont les jours actifs et d'attente des mêmes Features")
def _art_status_time_reference(world):
    from jira2dashboard.flow.pi_status_time import feature_statuses, pi_status_time, released_in
    scenario, ds = world["scenario"], world["scenario"].dataset
    rules = jira_rules(ds)
    items = [item_flow(i, ds.as_of, rules) for i in to_flow_issues(ds)]
    windows = {p.name: (p.start, p.end) for p in scenario.pis}
    issues = to_flow_issues(ds)
    names = [p.pi for p in feature_predictability(issues, items, CheckSettings(feature_types=frozenset({"Feature"}), pis=windows))]
    expected = pi_status_time(items, feature_statuses(items, status_depths(ds)), names, windows)       # the keys of PIMetrics: PI-5 too
    got = art_table(world, "PIStatusTime")
    assert [(r["PI"], r["Status"]) for r in got] == [(e.pi, e.status) for e in expected]
    for row, ref in zip(got, expected):
        for column, attribute in (("Items", "items"), ("TotalDays", "total_days"), ("AverageDays", "average_days"), ("Share", "share")):
            value = getattr(ref, attribute)
            assert (row[column] == value) if value == NOT_COMPUTABLE else art_close(row[column], value), (ref.pi, ref.status, column, row[column], value)
    flow = {r["Key"]: r for r in art_table(world, "ItemFlow")}
    for pi, window in windows.items():                                           # the invariant: the statuses add up to Active + Wait days
        mine = released_in(items, window)
        wanted = sum(flow[i.key]["ActiveDays"] + flow[i.key]["WaitDays"] for i in mine)
        assert art_close(sum(r["TotalDays"] for r in got if r["PI"] == pi), wanted), pi


@then("le graphique Cycle time by status empile les parts des statuts de chaque PI")
def _art_status_chart(world):
    from art_oracle import CHAIN, NOT_IN_SHEET, PIS, STATUS_SHARE
    ws = world["wb"].Worksheets(S.of(D.CHARTS_SHEET))
    chart = ws.ChartObjects("pi_status_time").Chart
    assert chart.ChartType == D.XL_COLUMN_STACKED_100                                            # PIs on the X axis, shares stacked to 100 %
    assert [chart.SeriesCollection(n).Name for n in range(1, chart.SeriesCollection().Count + 1)] == CHAIN
    axis = [*PIS, *NOT_IN_SHEET]                                                                  # PI-5: the sheet lacks it, a gap (AL, 2026-11-25)
    for n, status in enumerate(CHAIN, start=1):
        values = list(chart.SeriesCollection(n).Values)
        assert [float(v) for v in values[:len(PIS)]] == [STATUS_SHARE[pi][status] for pi in PIS], status
        assert all(not isinstance(v, float) for v in values[len(PIS):]), (status, values)        # no share for PI-5
    assert list(chart.SeriesCollection(1).XValues) == axis
    gaps = len(CHAIN) * len(NOT_IN_SHEET)
    assert chart_note(world, "pi_status_time") == f"{gaps} of {len(CHAIN) * len(axis)} points are not computable (gaps) - {D.PI_STATUS_REASON}"


@then("le graphique Velocity écrit la valeur au-dessus des barres de l'ART et sa note compte 2 points à 0, ceux de l'équipe TTT")
def _art_velocity_labels(world):
    from art_oracle import PIS, SUBTASK_VELOCITY, VELOCITY
    ws = world["wb"].Worksheets(S.of(D.CHARTS_SHEET))
    assert [bool(ws.ChartObjects(spec.name).Chart.SeriesCollection(1).HasDataLabels) for spec in D.CHARTS] == [spec.labels for spec in D.CHARTS]
    assert [s.name for s in D.CHARTS if s.labels] == ["velocity"]                                # the others have no label
    empty, empty_ttt = sum(1 for v in VELOCITY.values() if v == 0), sum(1 for v in SUBTASK_VELOCITY.values() if v == 0)
    assert (empty, empty_ttt) == (0, 2) and chart_note(world, "velocity") == f"2 of {2 * len(PIS)} points are 0 - {D.ZERO_NOTE}"   # TTT: PI-1, PI-4


@then("le graphique Flow Efficiency a 2 trous expliqués par l'absence de ticket terminé, les notes de l'histogramme Flow Time et du Cumulative Flow donnent les chiffres calculés à la main")
def _art_gap_notes(world):
    """The PIs with no release: none of the ART, 2 of the team TTT (its sub-tasks are done in PI-2 and PI-3; 100 % efficient there, all Active).
    The note says it with the cause read in the check tables, typed here by hand (AL, 2026-11-24)."""
    cause = "2 of 2 rows of FlowEfficiencyCheck_from_excel): no item counted in Flow Time (see FlowTimeCheck)"
    assert chart_note(world, "flow_efficiency") == f"2 of 8 points are not computable (gaps) - most often ({cause}"
    assert chart_note(world, "cumulative_flow") == D.cfd_note_text(*art.CFD_LAST_DAY)                    # All teams, the end of PI-4
    from art_oracle import FLOW_TIME_DAYS, VELOCITY                         # the histogram: every Feature took 8 days (AL, 2026-12-08)
    assert chart_note(world, "flow_time_histogram") == (f"Average Flow Time: {FLOW_TIME_DAYS}.0 days, median {FLOW_TIME_DAYS}.0, "
                                                        f"{sum(VELOCITY.values())} Features (every PI)")


@then("les graphiques Velocity et Flow Time montrent pour l'ART les chiffres calculés à la main")
def _art_chart_values(world):
    from art_oracle import FLOW_TIME_DAYS, VELOCITY
    ws = world["wb"].Worksheets(S.of(D.CHARTS_SHEET))
    series = {name: ws.ChartObjects(name).Chart.SeriesCollection(1) for name in ("velocity", "flow_time_histogram")}
    assert series["velocity"].Name == "ART" and series["flow_time_histogram"].Name == D.FEATURES   # the first series: the ART, the Features
    assert list(series["velocity"].XValues) == list(VELOCITY)                                       # one point per PI of the sheet
    assert [int(v) for v in series["velocity"].Values] == list(VELOCITY.values())
    bars = [int(v) for v in series["flow_time_histogram"].Values]                                    # every Feature in the range [5, 10)
    assert [int(v) for v in series["flow_time_histogram"].XValues] == list(range(0, D.HISTOGRAM_LAST + 1, D.HISTOGRAM_WIDTH))
    assert bars[FLOW_TIME_DAYS // D.HISTOGRAM_WIDTH] == sum(VELOCITY.values()) == sum(bars)
    from art_report import report_for_workbook
    report = report_for_workbook(world["wb"])                              # expected (by hand) / obtained, shown above the charts
    assert "figures differ" not in report and "are the ones worked out by hand" in report
    sheets.export_charts_to_look_at(world["wb"], "art_metrics", report)  # SVG, PNG, index.html in out/manual_test/charts/art_metrics


# --- the controls of the sheet Config, AsOf empty = the clock of Jira (AL, 2026-11-29: config_controls.feature) ---------------------------

def config_cell(wb, name):
    ws = wb.Worksheets(S.of("Config"))
    row = next(r for r in range(2, 100) if ws.Cells(r, 1).Value == name)
    return ws.Cells(row, 2)


XL_TYPE_CHECKBOX, XL_VALIDATE_LIST, XL_VALIDATE_DATE, XL_SPINNER = 2, 3, 4, 9


@then("ProxyWindowsAuth, IsUserProjectAdmin et OpenLogOnError sont des cases cochées")
def _boxes(world):
    for name in controls.CHECKBOXES:
        cell = config_cell(world["wb"], name)
        assert (cell.Value, cell.CellControl.Type) == (True, XL_TYPE_CHECKBOX), name


@then(parsers.parse('FlowLoadMode et PredictabilityMode ont la liste "{modes}", LogLevel la liste "{levels}"'))
def _lists(world, modes, levels):
    separator = world["wb"].Application.International[4]                     # xlListSeparator: ";" on a French PC
    for name, expected in (("FlowLoadMode", modes), ("PredictabilityMode", modes), ("LogLevel", levels)):
        rule = config_cell(world["wb"], name).Validation
        assert (rule.Type, rule.Formula1.split(separator)) == (XL_VALIDATE_LIST, expected.split(", ")), name


@then(parsers.parse('la colonne Role de la feuille IssueTypes a la liste "{roles}" sur ses lignes 2 à 500'))
def _role_list(world, roles):
    """AL, 2026-12-07: the menu of the roles of the issue types."""
    wb = world["wb"]
    separator = wb.Application.International[4]
    ws = wb.Worksheets(S.of("IssueTypes"))
    for row in (2, controls.VALIDATED_ROWS):
        rule = ws.Range(f"B{row}").Validation
        assert (rule.Type, rule.Formula1.split(separator)) == (XL_VALIDATE_LIST, roles.split(", ")), row


@then("AsOf et les colonnes Start et End de la feuille PIs n'acceptent qu'une date de 2000 à 2099")
def _date_rules(world):
    wb = world["wb"]
    cells = [config_cell(wb, "AsOf")] + [wb.Worksheets(S.of(sheet)).Range(f"{column}{row}") for sheet in ("PIs",)
                                         for column in "BC" for row in (2, controls.VALIDATED_ROWS)]
    for cell in cells:
        assert (cell.Validation.Type, cell.Validation.IgnoreBlank) == (XL_VALIDATE_DATE, True), cell.Address
    probe = config_cell(wb, "AsOf")
    for value, valid in ((46329.75, True), (20261120, False), (5, False)):          # 2026-11-03 18:00, yyyymmdd typed as a number, a number
        probe.Value2 = value
        assert probe.Validation.Value is valid, value
    probe.ClearContents()


@then("les colonnes Start et End de la feuille PIs montrent une date aaaa-mm-jj et une bulle d'aide")
def _pi_date_format(world):
    """AL, 2026-12-08: an ISO date, not the serial 46174 that a macro or a paste writes into a General cell; a hint when the cell is selected
    (Excel has no date picker in a cell)."""
    ws = world["wb"].Worksheets(S.of("PIs"))
    for column, letter in (("Start", "B"), ("End", "C")):
        for row in (2, controls.VALIDATED_ROWS):
            cell = ws.Range(f"{letter}{row}")
            cell.Value2 = 46174                                                   # 2026-06-01
            assert cell.Text == "2026-06-01", (cell.Address, cell.Text)
            assert (cell.Validation.ShowInput, cell.Validation.InputTitle, cell.Validation.InputMessage) == (True, *controls.DATE_HINTS[column])
            cell.ClearContents()


@then("AsOf a trois flèches : année, jour, heure")
def _arrows(world):
    ws, as_of = world["wb"].Worksheets(S.of("Config")), config_cell(world["wb"], "AsOf")
    for name, on_action, _unit in controls.SPINNERS:
        shape = ws.Shapes(name)
        assert (shape.FormControlType, shape.TopLeftCell.Row, shape.ControlFormat.Value) == (XL_SPINNER, as_of.Row, controls.SPIN_MIDDLE), name
        assert shape.OnAction.endswith(on_action), shape.OnAction
    assert controls.SPIN_LABEL in [ws.Cells(as_of.Row, c).Value for c in range(6, 12)]


@when(parsers.parse('je tape "{text}" dans AsOf'))
def _type_as_of(world, text):
    config_cell(world["wb"], "AsOf").Value = text                                # as typed by hand: Excel reads the ISO text as a date


@when(parsers.parse('je clique sur la flèche "{name}" {direction}'))
def _click_arrow(world, name, direction):
    """A click moves the spinner by one from the middle, then its macro runs (modActions.SpinAsOf* reads the shape by Application.Caller,
    which a call from outside has not: the step gives the shape to the shared Sub)."""
    wb = world["wb"]
    ws = wb.Worksheets(S.of("Config"))
    shape = ws.Shapes(name)
    unit = next(u for n, _m, u in controls.SPINNERS if n == name)
    shape.ControlFormat.Value = controls.SPIN_MIDDLE + (1 if direction == "vers le haut" else -1)
    wb.Application.Run(f"'{wb.Name}'!modParams.SpinAsOf", ws, shape, unit)
    assert shape.ControlFormat.Value == controls.SPIN_MIDDLE


@then(parsers.parse('AsOf vaut "{text}"'))
def _as_of_is(world, text):
    assert same_moment(config_cell(world["wb"], "AsOf").Value2, dt.datetime.fromisoformat(text))


@given(parsers.parse("un faux Jira avec {n:d} tickets générés dont l'horloge marque la date de référence"))
def _jira_clock(world, jira_server, n):
    world["dataset"] = generate(seed=11, issues=n, projects=project_keys())
    world["jira"] = jira_server(world["dataset"], credentials=("me@example.com", "tok-123"), server_date=world["dataset"].as_of)


@then("le classeur garde la date de référence comme AsOf de l'extraction")
def _kept_as_of(world):
    wb, as_of = world["wb"], world["dataset"].as_of
    assert wb.Names(AS_OF_USED).RefersTo == f'="{as_of:%Y-%m-%d %H:%M:%S}"'
    assert same_moment(wb.Names("AsOfUtc").RefersToRange.Value2, as_of)
    assert config_cell(wb, "AsOf").Value in ("", None)                          # Config stays empty: the next extraction takes the clock again


@then("le journal local dit que l'AsOf vient de l'horloge de Jira")
def _logged_clock(world):
    text = log_file(world).read_text(encoding="ascii")
    assert f"AsOf {world['dataset'].as_of:%Y-%m-%d %H:%M:%S} UTC from the clock of Jira (Config empty)" in text


scenarios("../features/art_metrics_excel.feature")
