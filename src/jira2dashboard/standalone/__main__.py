"""Extract Jira and compute the flow metrics with Python only, without the VBA: writes jira2dashboard.xlsx.

1. Reads the parameter sheets of the filled workbook (Config, PIs, Workflows, Transitions) as a file, without Excel: save
   the workbook in Excel first. The mandatory values of Config must be filled; nothing about the PIs stops it.
2. Finds the proxy (ProxyServer, or the Windows settings when it is empty), then reads Jira with WinHTTP, as the VBA
   does: the search of the projects (and Filter), page after page, then the changelogs.
3. Computes the data and the results with the Python reference: Issues, StatusIntervals, IssueLinks, ItemFlow,
   DailyLoad, Metrics, PIMetrics, FillRates, DataChecks, and the 10 charts of the workbook as SVG pictures.
4. Writes them as values (no formula, no VBA) in jira2dashboard.xlsx, next to the workbook read (or --out), with the
   sheets Run (what was done) and Errors (the warnings of the run) and the parameters used (ApiToken masked).
Nothing is written when Jira fails or a parameter is missing: the previous file stays as it was.

Log: every step, every failed call to Jira with its status, attempt and what Jira said, every error with its Python
traceback, in the folder logs next to the workbook (logs\\python.log, never the API token nor the Authorization header).
Exit code 0 when the file is written, 1 otherwise.
"""
import dataclasses
import datetime as dt
import logging
import tempfile
import logging.handlers
import sys
import time
import zipfile
from pathlib import Path

from jira2dashboard.cli.args import parser
from jira2dashboard.flow import dashboard_spec as D
from jira2dashboard.flow import raw_types
from jira2dashboard.flow.formulas import AS_OF_USED, CHANGELOG_RAW, INTERVALS_RAW, ISSUES, PIINTERVALS_RAW
from jira2dashboard.flow import health as H
from jira2dashboard.flow.health import health_fields
from jira2dashboard.flow import jira_workflows as JW
from jira2dashboard.flow.jira_workflows import JiraWorkflows
from jira2dashboard.flow.model import UNCLASSIFIED, Rules
from jira2dashboard.flow.status_rules import STATUS_RULES_HEADER, counts_line, rule_counts, rule_warnings, status_rule_rows
from jira2dashboard.params.model import ParamsError
from jira2dashboard.paths import RELEASE_DIR
from jira2dashboard.standalone import jira_api as J
from jira2dashboard.standalone import results as R
from jira2dashboard.flow.cumulative_flow import cumulative_flow
from jira2dashboard.flow.load import snapshot_days
from jira2dashboard.flow.metric_checks import NO_PERIOD
from jira2dashboard.standalone.charts_svg import chart_pictures, flow_time_histogram
from jira2dashboard.standalone.http_winhttp import JiraClient, WinHttp, took
from jira2dashboard.standalone import check as C
from jira2dashboard.standalone import config_from_jira as A
from jira2dashboard.standalone import recompute
from jira2dashboard.standalone.mapping import Extract, FieldIds, extracted, interval_rows
from jira2dashboard.standalone.params_book import config_values, moment_text, read_params, run_settings
from jira2dashboard.standalone.proxy import choose_proxy, detect_proxy
from jira2dashboard.standalone.workflows import issue_types, read_project_types, read_workflows
from jira2dashboard.params.model import types_of_role
from jira2dashboard import sheet_names as S
from jira2dashboard import version
from jira2dashboard.standalone.xlsx_read import NotAWorkbook, defined_name, read_sheets
from jira2dashboard.standalone.xlsx_write import Sheet, XlsxLocked, write_xlsx

LOG_NAME = "python.log"


def default_log(workbook: str) -> Path:
    """The folder logs next to the workbook (it runs from a folder not known in advance), as the VBA log."""
    return Path(workbook).resolve().parent / "logs" / LOG_NAME
OUT_NAME = "jira2dashboard.xlsx"
COMPUTE_NAME = "jira2dashboard-compute.xlsx"
# the mandatory parameters of the metrics (modActions.COMPUTE_PARAMETERS, a test reads it): compute calls no Jira, so no connection parameter
COMPUTE_PARAMETERS = ("FlowLoadMode", "PredictabilityMode", "FillRateThreshold")
MASK = "********"
SECRET_PARAMETERS = ("ApiToken",)                  # not copied in clear into the xlsx; the e-mail stays (the existing choice, test_standalone)
log = logging.getLogger("jira2dashboard.extract")
EXAMPLES = """
examples:
  scripts\\run.ps1 extract                                   reads out\\release\\jira2dashboard.xlsm
  scripts\\run.ps1 extract --workbook C:\\Data\\jira2dashboard.xlsm --out C:\\Data\\flow.xlsx
  scripts\\run.ps1 extract --team Alpha --verbose            Flow Distribution of the team Alpha, each call logged
"""


COMPUTE_DOC = """Compute the flow metrics again from a filled workbook, without Jira: writes jira2dashboard-compute.xlsx (step F, the PC of development).

1. Reads the parameter sheets of the workbook as they are now (Config, PIs, Workflows, Transitions) and what the
   extraction left in it: the sheets Issues_from_Jira, Changelog_from_Jira, IssueLinks_from_Jira and the Jira sheets (JiraStatusCatalog, JiraIssueTypes, JiraWorkflows,
   JiraTransitions). The workbook is an .xlsm whose button 1. Extract from Jira ran and that was saved, or the .xlsx of run.ps1 extract.
2. Makes the status rules and the status intervals again (never from StatusIntervals or StatusRules: a corrected sheet Workflows_from_user takes
   effect), then the same results, checks and charts as run.ps1 extract. No call to Jira: BaseUrl, Email and ApiToken are not needed.
3. Writes them as values in jira2dashboard-compute.xlsx next to the workbook read (or --out). The workbook read is never changed.
4. --check: compares every result table with the figures Excel calculated and saved in the .xlsm (the rows joined on their keys, numbers
   within 1e-5) and writes jira2dashboard-compute.check.html next to it: the tables that differ first, each difference with both values.
Log: logs\\python.log next to the workbook. Exit code 0 when the file is written, 1 otherwise.
"""
COMPUTE_EXAMPLES = """
examples:
  scripts\\run.ps1 compute --workbook out\\manual_test\\jira2dashboard4manualtest.xlsm
  scripts\\run.ps1 compute --workbook out\\manual_test\\jira2dashboard.xlsx --out C:\\Temp\\again.xlsx
  scripts\\run.ps1 compute --workbook out\\manual_test\\art-metrics\\jira2dashboard4art-metrics.xlsm --check
"""


def parse(argv: list[str] | None = None, command: str = "extract"):
    p = parser(f"scripts\\run.ps1 {command}", COMPUTE_DOC if command == "compute" else __doc__, COMPUTE_EXAMPLES if command == "compute" else EXAMPLES)
    p.add_argument("--workbook", default=str(RELEASE_DIR / "jira2dashboard.xlsm"),
                   help="the filled workbook whose parameter sheets are read (default out\\release\\jira2dashboard.xlsm)")
    p.add_argument("--out", default="", help=f"the file to write (default: {COMPUTE_NAME if command == 'compute' else OUT_NAME} next to the workbook)")
    p.add_argument("--team", default=D.ALL_TEAMS,
                   help=f"the team of the Flow Distribution and Cumulative Flow charts (default {D.ALL_TEAMS!r}, as the Dashboard)")
    p.add_argument("--log", default="", help=f"the log file (default: logs\\{LOG_NAME} next to the workbook)")
    p.add_argument("--verbose", action="store_true", help="also log each call to Jira that worked")
    if command == "compute":
        p.add_argument("--check", action="store_true",
                       help="then compare with the figures Excel calculated in the workbook (an .xlsm saved by Excel) and write a page next to --out")
    args = p.parse_args(argv)
    args.command = command
    args.check = getattr(args, "check", False)
    if command == "compute" and not args.out and Path(args.workbook).name.lower() == COMPUTE_NAME:
        p.error(f"the workbook is itself {COMPUTE_NAME}: give --out, or compute would write over the workbook it reads")
    if args.check and Path(args.workbook).suffix.lower() != ".xlsm":
        p.error("--check compares with the values Excel calculated: give an .xlsm saved by Excel (an .xlsx of run.ps1 extract holds Python's own)")
    if args.out:                                      # a plain xlsx must never replace the filled workbook (macros, Config)
        out = Path(args.out)
        if out.suffix.lower() != ".xlsx":
            p.error(f"--out must be a file name ending in .xlsx (got {args.out})")
        if out.resolve() == Path(args.workbook).resolve():
            p.error("--out is the workbook itself: the extraction would replace it")
    args.log = args.log or str(default_log(args.workbook))
    return args


class Scrubbed(logging.Formatter):
    """Removes the secrets of the run (API token, Authorization header) from every line, traceback included."""

    def __init__(self, fmt: str):
        super().__init__(fmt)
        self.secrets: list[str] = []

    def format(self, record: logging.LogRecord) -> str:
        text = super().format(record)
        for secret in self.secrets:
            text = text.replace(secret, MASK)
        return text


class Collected(logging.Handler):
    """The warnings and errors of the run, for the sheet Errors."""

    def __init__(self, formatter: Scrubbed):
        super().__init__(logging.WARNING)
        self.rows: list[tuple] = []
        self.scrub = formatter

    def emit(self, record: logging.LogRecord) -> None:
        message = record.getMessage()
        for secret in self.scrub.secrets:
            message = message.replace(secret, MASK)
        moment = dt.datetime.fromtimestamp(record.created, dt.UTC).replace(tzinfo=None)
        self.rows.append((moment, record.levelname, message))


def _handlers(path: Path, verbose: bool, command: str = "extract"):
    formatter = Scrubbed("%(asctime)s %(levelname)s %(message)s")
    path.parent.mkdir(parents=True, exist_ok=True)
    to_file = logging.handlers.RotatingFileHandler(path, maxBytes=1_000_000, backupCount=1, encoding="utf-8")
    to_console = logging.StreamHandler(sys.stdout)
    console = Scrubbed(f"{command}: %(message)s")
    console.secrets = formatter.secrets                 # the same list: a secret added later is masked on both
    to_console.setFormatter(console)
    to_console.setLevel(logging.INFO)
    to_file.setFormatter(formatter)
    collected = Collected(formatter)
    for handler in (to_file, to_console, collected):
        log.addHandler(handler)
    log.setLevel(logging.DEBUG if verbose else logging.INFO)
    log.propagate = False
    return formatter, collected, (to_file, to_console, collected)


def _secrets(token: str, authorization: str) -> list[str]:
    raw = token or ""
    return [s for s in {raw, J.trim_white(raw), authorization, authorization.removeprefix("Basic ")} if len(s) >= 4]


def _masked(sheets) -> list[Sheet]:
    out = []
    for sheet in sheets:
        rows = list(sheet.rows)
        if sheet.name == "Config":
            value = sheet.header.index("Value")
            rows = [r[:value] + (MASK if r[0] in SECRET_PARAMETERS and r[value] else r[value],) + r[value + 1:] for r in rows]
        out.append(Sheet(S.of(sheet.name), sheet.header, rows))
    return out


def as_of_shown(as_of) -> str:
    """AsOf on the END parameters line: the moment, or where it will come from."""
    return "(empty: the clock of Jira)" if as_of is None else str(as_of)


def parameter_lines(sheets) -> list[str]:
    """The inputs of the run for the log (PARAM lines): each value of Config, the API token as (set) or (empty), then the
    number of rows of each other parameter sheet. The log is complete on purpose (AL's choice), never the token."""
    lines = []
    for sheet in sheets:
        if sheet.name == "Config":
            value = sheet.header.index("Value")
            for row in sheet.rows:
                text = "" if row[value] is None else str(row[value]).strip()
                shown = ("(set)" if row[0] in SECRET_PARAMETERS else text) if text else "(empty)"
                lines.append(f"{row[0]} = {shown}")
        else:
            lines.append(f"sheet {sheet.name} = {len(sheet.rows)} row{'' if len(sheet.rows) == 1 else 's'}")
        if sheet.name == "IssueTypes":                                  # the types of each role (modLog.LogParameters)
            for name, role in (("FeatureTypes", "Feature"), ("SubTaskTypes", "Sub-task")):
                lines.append(f"{name} = {','.join(types_of_role(sheet, role)) or '(empty)'}")
    return lines


def log_rules(rules: Rules, kinds_with_tickets: set[str]) -> None:
    """What the status rules hold (an INFO line: starts, actives, waits, ends of each workflow kind) and a WARN with its code when a metric cannot
    be computed from them (no start status, no Wait status). The same lines as modExtract.RulesInit."""
    counts = rule_counts(rules.listed(), ("Feature", "Team"))
    log.info("%s", counts_line(counts))
    for line in rule_warnings(counts, kinds_with_tickets):
        log.warning("%s", line)


def log_health(issues, results, settings, verdicts: list[str], rows=()) -> list[str]:
    """What the person should look at (flow/health.py, the fields of modHealth.HealthFields): one INFO line per field, and the fields for the sheet Run;
    a WARN with its code for a setting that matches nothing (a status Jira does not know, a field empty in every ticket). `rows`: the rows of Issues."""
    config = config_values(next(sheet for sheet in settings.sheets if sheet.name == "Config"))
    filled = H.fields_filled(config, ISSUES, rows)
    fields = health_fields(issues, results.items, settings.rules, list(settings.periods), settings.as_of, results.velocity_check, verdicts,
                           feature_text(settings.sheets), settings.checks.left_out_pis, filled, settings.checks.pis_header)
    for field in fields:
        log.info("health%s", field)
        if field.startswith(H.UNKNOWN_STATUSES):
            log.warning("%s | a status named in the settings is unknown to Jira%s", H.UNKNOWN_STATUSES_CODE, field.removeprefix(H.UNKNOWN_STATUSES[:-2]))
        if field.startswith(H.EMPTY_FIELDS):
            log.warning("%s | a field of Config_from_user is empty in every ticket%s", H.EMPTY_FIELDS_CODE, field.removeprefix(H.EMPTY_FIELDS[:-2]))
    return fields


def feature_text(sheets) -> str:
    """The types of the Role Feature, "A,B" (modParams.TypesOfRole): what the health field names when they match no ticket."""
    return ",".join(types_of_role(next((s for s in sheets if s.name == "IssueTypes"), None), "Feature"))


def log_column_types(extract, intervals) -> raw_types.TypeReport:
    """The first filled value of each column written from Jira against the type of its label (flow/raw_types.py, the VBA side is
    modHealth.TypeProblems): a WARN and two INFO lines per problem with its J2D-DATA code, one INFO line per table and a summary.
    Never stops the run."""
    started = time.monotonic()
    log.info("BEGIN column types")
    report = raw_types.check({"Issues": (ISSUES, extract.rows), "StatusIntervals": (INTERVALS_RAW, intervals),
                              "IssueLinks": (("Blocker", "Blocked"), extract.links), "Changelog": (CHANGELOG_RAW, extract.changelog),
                              "PIIntervals": (PIINTERVALS_RAW, R.piinterval_rows(extract.flow))})
    for level, text in raw_types.log_lines(report):
        (log.warning if level == "WARN" else log.info)("%s", text)
    log.info("END column types%s", took(started))
    return report


def run(args, formatter: Scrubbed, collected: Collected, sleep=time.sleep, detect=detect_proxy,
        transport=WinHttp) -> Path:
    started = time.monotonic()
    started_at = dt.datetime.now(dt.UTC).replace(tzinfo=None)
    workbook = Path(args.workbook)
    out = Path(args.out) if args.out else workbook.with_name(OUT_NAME)
    log.info("BEGIN parameters of %s", workbook)
    sheets = read_params(workbook)
    for line in parameter_lines(sheets):
        log.info("PARAM %s", line)
    settings = run_settings(sheets)
    c = settings.connection
    authorization = J.basic_auth(c.email, c.token)
    formatter.secrets += _secrets(c.token, authorization)
    base = J.check_base_url(c.base_url)
    jql = J.extraction_jql(settings.filter)
    log.info("END parameters: %d PIs with dates, AsOf %s, FlowLoadMode %s%s", len(settings.periods), as_of_shown(settings.as_of),
             settings.mode, took(started))
    step = time.monotonic()
    proxy = choose_proxy(c.proxy_server, c.proxy_bypass, base, detect)
    log.info("END proxy: %s%s%s", proxy.mode, f" ({proxy.server})" if proxy.server else "", took(step))
    client = JiraClient(base, authorization, c.max_retries,
                        transport(c.timeout_s, proxy.server, proxy.bypass, c.windows_auth), sleep=sleep)
    step = time.monotonic()
    log.info("BEGIN login")
    client.require_login()
    log.info("END login%s", took(step))
    if settings.as_of is None:                                          # AsOf empty: the clock of Jira (AL, 2026-11-29)
        clock = client.jira_clock()
        if clock is None:
            raise J.JiraError(609, f"AsOf is empty in the sheet {S.of('Config')} and the answer of Jira has no Date header that can be read (a proxy "
                                   f"that drops it?): type AsOf in the sheet {S.of('Config')}, a UTC date and time such as 2026-11-03 18:00")
        settings = dataclasses.replace(settings, as_of=clock)
        log.info("AsOf %s UTC from the clock of Jira (Config empty)", moment_text(clock))
    sheets, settings = config_from_jira(client, sheets, settings)      # after the clock: it is the Date of the answer of myself
    fields = J.search_fields(settings.work_type_field, settings.fields)
    log.info("BEGIN search: %s", jql)
    step = time.monotonic()
    issues = client.search_all(jql, fields)
    log.info("BEGIN changelogs of %d issues", len(issues))
    pages = client.changelogs([i["key"] for i in issues])
    catalog = client.status_catalog()                                   # first: the names of the statuses by id (a renamed status is one status)
    keys = project_keys(issues)
    projects, failed = read_project_types(client, keys)                 # every run: the roles of the types (AL, 2026-12-07)
    sheets, settings = types_from_jira(sheets, settings, projects)
    extract = extracted(issues, pages, FieldIds(settings.work_type_field, settings.fields),
                        settings.blocks_link_type, client.user_fields(), settings.checks.feature_types, client.status_names)
    sheets, settings = pis_from_jira(sheets, settings, extract)
    current = {row[6]: row[8] for row in extract.rows if row[6] and row[8]}            # the category Jira gives the current status of a ticket
    if settings.project_admin:
        info = read_workflows(client, keys, projects, failed)
    else:
        log.info("workflows of Jira not read: IsUserProjectAdmin is False (they need the project administrator right)")
        info = JiraWorkflows()
    settings = dataclasses.replace(settings, workflows=info, rules=Rules.from_params(settings.sheets, catalog, current, set(info.free)))     # Jira's rules under the exceptions of the sheet
    log_rules(settings.rules, {issue.workflow for issue in extract.flow})
    log.info("END Jira: %d issues, %d changelog items, %d links%s", len(extract.rows), extract.changelog_items,
             len(extract.links), took(step))
    key, kind, others = extract.date_key
    if kind != "none":                                              # key names are Jira's schema, not its data
        log.info("changelog date key: %s (%s)%s", key, kind, f", other keys that hold a date: {', '.join(others)}" if others else "")
    if extract.unreadable_dates:
        log.warning("J2D-DATA-003 | %d status changes ignored: their date cannot be read | created: %s",
                    extract.unreadable_dates, extract.unreadable_shapes)
    for line in extract.wire:                                       # what Jira really sent: the JSON type of each field read
        log.info("%s", line)
    source = [("Made by", "jira2dashboard, Python path without VBA (scripts\\run.ps1 extract): values, no formula"),
              ("Started (UTC)", started_at), ("Workbook read", str(workbook.resolve())), ("Jira", base), ("JQL", jql), ("Proxy", proxy.mode)]
    return finish(args, started, settings, extract, catalog, info, collected, source, client.retries, out, client.status_names)


def config_from_jira(client: JiraClient, sheets, settings):
    """The empty field ids and BlocksLinkType of Config taken from Jira, before the search asks for the fields (modExtract.ConfigFromJira); the
    sheets keep them, so the Config of the results shows them."""
    step = time.monotonic()
    log.info("BEGIN Jira fields and link types")
    config = next(s for s in sheets if s.name == "Config")
    fields = client.jira_fields()
    found = A.proposals(config, fields, client.link_types())
    log.info("END Jira fields and link types: %d fields, %d cells of %s from Jira%s", A.field_count(fields), len(found), S.of("Config"),
             took(step))
    if not any(p.value for p in found):
        return sheets, settings
    sheets = A.applied(sheets, found)
    return sheets, dataclasses.replace(run_settings(sheets), as_of=settings.as_of)


def types_from_jira(sheets, settings, projects: list[dict]):
    """The issue types of the projects of the tickets that the sheet IssueTypes lacks, with their proposed role (modExtract.RulesInit), before the
    rows of the tickets are mapped: the run uses them at once, and the sheet of the results shows them."""
    sheet = next((s for s in sheets if s.name == "IssueTypes"), None)
    found = issue_types(projects)
    rows = A.type_roles(sheet, found)
    log.info("issue types from Jira: %d types, %d rows of %s from Jira", len(found), len(rows), S.of("IssueTypes"))
    if not rows:
        return sheets, settings
    sheets = A.with_types(sheets, rows)
    return sheets, dataclasses.replace(run_settings(sheets), as_of=settings.as_of)


def pis_from_jira(sheets, settings, extract):
    """The PIs that the Features carry and the sheet PIs lacks, added without dates (modExtract.WriteRawSheetsCore: the same log line): the
    status names them under PIs left out, the person types their dates."""
    sheet = next((s for s in sheets if s.name == "PIs"), None)
    names = A.pi_names(sheet, A.feature_pis(extract.flow, settings.checks.feature_types))
    log.info("PIs of the Features without a row of %s: %d", S.of("PIs"), len(names))
    if not names:
        return sheets, settings
    sheets = A.with_pis(sheets, names)
    return sheets, dataclasses.replace(run_settings(sheets), as_of=settings.as_of)


def compute(args, collected: Collected) -> Path:
    """`run.ps1 compute`: the same results as `extract`, from the raw and the Jira sheets of a filled workbook instead of Jira (recompute.py), with
    the parameter sheets as they are now. No call to Jira: no connection parameter is needed."""
    started = time.monotonic()
    started_at = dt.datetime.now(dt.UTC).replace(tzinfo=None)
    workbook = Path(args.workbook)
    out = Path(args.out) if args.out else workbook.with_name(COMPUTE_NAME)
    log.info("BEGIN parameters of %s", workbook)
    sheets = read_params(workbook)
    for line in parameter_lines(sheets):
        log.info("PARAM %s", line)
    settings = run_settings(sheets, COMPUTE_PARAMETERS, defined_name(workbook, AS_OF_USED))
    if settings.as_of is None:
        raise ParamsError(f"{S.of('Config')}: AsOf is empty and the workbook keeps no moment of an extraction: run 1. Extract from Jira (it takes "
                          "the clock of Jira), or type AsOf, a UTC date and time such as 2026-11-03 18:00", "J2D-CFG-004")
    log.info("END parameters: %d PIs with dates, AsOf %s, FlowLoadMode %s%s", len(settings.periods), settings.as_of, settings.mode, took(started))
    step = time.monotonic()
    log.info("BEGIN sheets of the extraction")
    held = recompute.read_workbook(workbook)
    flow = recompute.flow_of(held.rows, held.changelog, held.links, FieldIds(settings.work_type_field, settings.fields).pi,
                             settings.checks.feature_types, held.names)
    current = {row[6]: row[8] for row in held.rows if row[6] and row[8]}
    info = held.workflows
    settings = dataclasses.replace(settings, workflows=info, rules=Rules.from_params(settings.sheets, held.catalog, current, set(info.free)))
    log_rules(settings.rules, {issue.workflow for issue in flow})
    dates, shapes = recompute.unreadable(held.changelog)
    extract = Extract(held.rows, flow, held.links, len(held.changelog), dates, shapes, held.changelog)
    log.info("END sheets of the extraction: %d issues, %d changelog items, %d links, %d statuses in the catalog, %d Jira workflows%s",
             len(held.rows), len(held.changelog), len(held.links), len(held.catalog), len(info.initial), took(step))
    if dates:
        log.warning("J2D-DATA-003 | %d status changes ignored: their date cannot be read | created: %s", dates, shapes)
    source = [("Made by", "jira2dashboard, Python path without VBA (scripts\\run.ps1 compute): the results made again from the sheets of the "
                          "workbook read, no call to Jira"),
              ("Started (UTC)", started_at), ("Workbook read", str(workbook.resolve()))]
    written = finish(args, started, settings, extract, held.catalog, info, collected, source, 0, out, held.names)
    if args.check:
        check_page(workbook, written)
    return written


def check_page(workbook: Path, results: Path) -> Path:
    """compute --check: every result table of the workbook (what Excel calculated and saved) against the file just written (check.py), a page
    next to it, one INFO line, and a WARN J2D-FLOW-012 when a figure differs."""
    started = time.monotonic()
    names = {S.of(name): name for name in (*C.TABLE_KEYS, C.LISTS)}
    excel = {names[k]: grid for k, grid in read_sheets(workbook, set(names)).items()}
    python = {names[k]: grid for k, grid in read_sheets(results, set(names)).items()}
    checks = C.check(excel, python)
    target = results.with_name(results.stem + ".check.html")
    target.write_text(C.page(checks, str(workbook.resolve()), str(results.resolve())), encoding="utf-8")
    log.info("check | %s | page: %s%s", C.summary(checks), target, took(started))
    if not all(c.ok for c in checks):
        log.warning("J2D-FLOW-012 | figures of the workbook differ from the same figures made again by Python: %s", C.summary(checks))
    return target


def finish(args, started: float, settings, extract, catalog: dict[str, str], info: JiraWorkflows, collected: Collected, source: list[tuple],
           retries: int, out: Path, names: dict[str, str] | None = None) -> Path:
    """What both commands do once they hold the extraction: the intervals, the results, the charts, the health, and the xlsx."""
    step = time.monotonic()
    intervals = [row for issue in extract.flow for row in interval_rows(issue, settings.as_of, settings.rules)]
    unknown = sorted({row[3] for row in intervals if row[4] == UNCLASSIFIED})
    if unknown:
        log.warning("statuses not in the sheet Workflows_from_user (category Unclassified, data check DC08): %s",
                    ", ".join(unknown))
    types = log_column_types(extract, intervals)
    results = R.compute(extract.flow, settings)
    span = R.period_span(settings.periods)
    no_period = [NO_PERIOD] * len(results.teams) if not settings.periods else None      # the Cause of the one row per team (formulas.dated)
    days = snapshot_days(*span, settings.as_of) if span else []                         # the days of the Cumulative Flow end at AsOf
    pictures = chart_pictures(results.metrics, results.teams, [p.name for p in settings.periods] or [D.NO_PI],
                              cumulative_flow(results.items, args.team, days), args.team, results.predictability, results.status_time,
                              {"FlowTimeCheck": no_period or [r.cause for r in results.flow_time_check],
                               "FlowEfficiencyCheck": no_period or [r.cause for r in results.flow_efficiency_check]},
                              flow_time_histogram(results.items, settings.periods))
    log.info("END results: %d items, %d metrics rows, %d charts%s", len(results.items), len(results.metrics), len(pictures), took(step))
    reconciliation = R.reconciliation_rows(results, extract.flow, settings)
    health = log_health(extract.flow, results, settings, [row[-1] for row in reconciliation], extract.rows)
    run_rows = [
        *source, ("AsOf (UTC)", settings.as_of), ("FlowLoadMode", settings.mode), ("PredictabilityMode", settings.predictability_mode),
        ("PIs with dates", f"{len(settings.periods)}: {settings.periods[0].name} to {settings.periods[-1].name}" if settings.periods else "0"),
        ("Issues", len(extract.rows)), ("Changelog items", extract.changelog_items),
        ("Status intervals", len(intervals)), ("Blocking links", len(extract.links)),
        ("Column types", raw_types.status_field(types).removeprefix(" | Column types: ") or "every column has the type of its label"),
        ("Health", "".join(health).removeprefix(" | ") or "nothing to look at"),
        ("Retries of a call to Jira", retries), ("Team of the Distribution and Cumulative Flow charts", args.team),
        ("Warnings", f"{len(collected.rows)} (sheet {ERRORS_SHEET})"), ("Log", str(Path(args.log).resolve())),
        ("Duration (s)", round(time.monotonic() - started, 1)),
    ]
    sheets_out = [
        Sheet(RUN_SHEET, ("Item", "Value"), run_rows),
        Sheet(S.of("Charts"), rows=[("The charts of the run, drawn by Python (SVG pictures: Excel 365 shows them).",)],
              pictures=pictures, pictures_per_row=D.CHARTS_PER_ROW),
        Sheet(S.of("Metrics"), R.METRICS, R.metrics_rows(results, settings)),
        Sheet(S.of("PIMetrics"), R.PI_METRICS, R.pimetrics_rows(results, settings)),
        Sheet(S.of("PIStatusTime"), R.PI_STATUS_TIME, R.pistatustime_rows(results, settings)),
        Sheet(S.of("VelocityCheck"), R.VELOCITY_CHECK, R.velocitycheck_rows(results, settings)),
        Sheet(S.of("FlowTimeCheck"), R.FLOW_TIME_CHECK, R.flowtimecheck_rows(results, settings)),
        Sheet(S.of("FlowEfficiencyCheck"), R.FLOW_EFFICIENCY_CHECK, R.flowefficiencycheck_rows(results, settings)),
        Sheet(S.of("FlowLoadCheck"), R.FLOW_LOAD_CHECK, R.flowloadcheck_rows(results, settings)),
        Sheet(S.of("FlowDistCheck"), R.FLOW_DISTRIBUTION_CHECK, R.flowdistributioncheck_rows(results, settings)),
        Sheet(S.of("MetricItems"), *R.metricitems_sheet(results, settings)),
        Sheet(S.of("Reconciliation"), R.RECONCILIATION, reconciliation),
        Sheet(S.of("DataChecks"), R.DATA_CHECKS, R.data_check_rows(results.flags, results.fill, settings.checks)),
        Sheet(S.of("FillRates"), R.FILL_RATES, R.fillrates_rows(results.fill)),
        Sheet(S.of("ItemFlow"), R.ITEMFLOW, R.itemflow_rows(results, extract.rows, R.with_jira_workflow(extract.flow, settings),
                                                                  settings.periods)),
        Sheet(S.of("DailyLoad"), R.DAILY_LOAD, R.dailyload_rows(results, span)),
        Sheet(S.of("Issues"), ISSUES, extract.rows),
        Sheet(S.of("StatusIntervals"), INTERVALS_RAW, intervals),
        Sheet(S.of("PIIntervals"), PIINTERVALS_RAW, R.piinterval_rows(extract.flow)),
        Sheet(S.of("IssueLinks"), ("Blocker", "Blocked"), extract.links),
        Sheet(S.of("Changelog"), CHANGELOG_RAW, extract.changelog),
        *jira_sheets(catalog, info, settings.rules, settings.checks.feature_types, names),
        Sheet(ERRORS_SHEET, ("TimeUtc", "Level", "Message"), collected.rows),
    ] + _masked(settings.sheets)
    write_xlsx(out, sheets_out, {AS_OF_USED: moment_text(settings.as_of)})       # the moment used, for compute when AsOf stays empty
    return out


def project_keys(issues: list[dict]) -> list[str]:
    """The projects of the tickets read, in the order of the search (modExtract.TicketProjects): whose workflows the run reads."""
    return list(dict.fromkeys(key for key in (((i.get("fields") or {}).get("project") or {}).get("key") for i in issues) if key))


def jira_sheets(catalog: dict[str, str], info: JiraWorkflows, rules: Rules, feature_types: frozenset[str],
                names: dict[str, str] | None = None) -> list[Sheet]:
    """What the run read of Jira's configuration, in the sheets and layout of the VBA (flow/jira_workflows), and the rules it made of them (StatusRules):
    a later `compute` reads the first four again, never StatusRules (it makes the rules again under the exceptions of Workflows)."""
    rows = JW.sheet_rows(info)
    return [Sheet(S.of("JiraStatusCatalog"), JW.CATALOG_HEADER, JW.catalog_rows(catalog, names)),
            Sheet(S.of("JiraIssueTypes"), JW.ISSUE_TYPES_HEADER, rows["JiraIssueTypes"]),
            Sheet(S.of("JiraWorkflows"), JW.WORKFLOWS_HEADER, rows["JiraWorkflows"]),
            Sheet(S.of("JiraTransitions"), JW.TRANSITIONS_HEADER, rows["JiraTransitions"]),
            Sheet(S.of("StatusRules"), STATUS_RULES_HEADER, status_rule_rows(rules.entries, JW.jira_workflow_names(info, feature_types)))]


RUN_SHEET = S.of("Run")                     # sheets of this path only: written by the tool, like the calculated ones
ERRORS_SHEET = S.of("Errors")

UNEXPECTED_CODE = "J2D-SYS-099"


def support_code(err: Exception) -> str:
    """The code of an expected error of the run (error_codes.py): the same text as the VBA gives to the same cause."""
    if isinstance(err, (J.JiraError, ParamsError)):
        return err.support_code if isinstance(err, J.JiraError) else err.code
    if isinstance(err, XlsxLocked):
        return "J2D-SYS-010"
    return "J2D-SYS-011"                                # the workbook: not found, not a zip, not a workbook


def main(argv: list[str] | None = None, *, sleep=time.sleep, detect=detect_proxy, transport=WinHttp, command: str = "extract") -> int:
    args = parse(argv, command)
    try:
        formatter, collected, handlers = _handlers(Path(args.log), args.verbose, command)
    except OSError as err:                              # a read-only or locked folder next to the workbook
        args.log = str(Path(tempfile.gettempdir()) / "jira2dashboard" / "logs" / LOG_NAME)
        print(f"{command}: cannot write the log there ({err}); the log goes to {args.log}")
        formatter, collected, handlers = _handlers(Path(args.log), args.verbose, command)
    started = time.monotonic()
    try:
        log.info("RUN %s | Python %s | %s | jira2dashboard %s", command, sys.version.split()[0], Path(args.workbook).name,
                 defined_name(Path(args.workbook), version.NAME) or version.UNKNOWN)
        out = compute(args, collected) if command == "compute" else run(args, formatter, collected, sleep, detect, transport)
        log.info("RUN end ok: %s%s", out, took(started))
        return 0
    except (ParamsError, J.JiraError, XlsxLocked, NotAWorkbook, FileNotFoundError, zipfile.BadZipFile) as err:
        code = support_code(err)
        log.error("%s | %s", code, err)
        log.info("RUN end stopped %s (log: %s)%s", code, args.log, took(started))
        return 1
    except Exception:                                   # noqa: BLE001 - the traceback goes to the log, then exit 1
        log.exception("%s | unexpected error", UNEXPECTED_CODE)
        log.info("RUN end stopped %s (log: %s)%s", UNEXPECTED_CODE, args.log, took(started))
        return 1
    finally:
        for handler in handlers:
            log.removeHandler(handler)
            handler.close()


if __name__ == "__main__":
    sys.exit(main())
