"""The parameters of a filled workbook, read as a file (no Excel): what the Python extraction needs.

The sheets Config, PIs, Workflows, Transitions and IssueTypes are read by header name, so a workbook built
before a column was added still works (Config without Example or Mandatory, as the VBA accepts). Cells are brought to
the form of params/*.md: text trimmed like a pasted value, dates as ISO text (a date typed in Excel is a serial
number), the Workflows numbers as whole numbers. Then the rules shared with params/*.md are applied
(params.model.shape_problems), and those of the VBA for Config: defaults for an empty value, the mandatory values
(error 608 of the VBA), a readable AsOf (604). Nothing about the PIs stops a run (AL, 2026-12-06): a PI whose dates cannot be read is
left out of the metrics and a health field says why (CheckSettings.left_out_pis).
"""
import datetime as dt
import re
from dataclasses import dataclass
from pathlib import Path

from jira2dashboard import sheet_names as S
from jira2dashboard.flow.checks import FIELD_PARAMETERS, CheckSettings, Moves
from jira2dashboard.flow.jira_workflows import JiraWorkflows
from jira2dashboard.flow.model import Period, Rules, periods
from jira2dashboard.params.model import (CONFIG_PARAMETERS, SPECS, ParamSheet, ParamsError, _parse_moment,
                                         shape_problems)
from jira2dashboard.standalone.xlsx_read import read_sheets

SHEETS = ("Config", "PIs", "Workflows", "Transitions", "IssueTypes")
OPTIONAL = {("Config", "Example"), ("Config", "Mandatory"), ("Config", "Description")}
ROLE_ROWS = 500                                        # the rows 2 to 500 of IssueTypes: those the formulas and the VBA read (formulas.ROLE_ROWS)
ERROR_VALUES = {"#N/A", "#VALUE!", "#REF!", "#DIV/0!", "#NUM!", "#NAME?", "#NULL!", "#SPILL!", "#CALC!", "#GETTING_DATA"}
DATE_COLUMNS = {("PIs", "Start"), ("PIs", "End")}
EPOCH = dt.datetime(1899, 12, 30)
WHITE = " \t\r\n "                                # what the VBA TrimWhite removes around a pasted value
YES = ("yes", "oui", "true", "vrai", "1")             # modParams.IsYes
DEFAULTS = {"ProxyWindowsAuth": "Yes", "IsUserProjectAdmin": "True", "TimeoutSeconds": "60", "MaxRetries": "4", "FlowLoadMode": "A",
            "PredictabilityMode": "A", "LogLevel": "Steps", "OpenLogOnError": "Yes"}


def is_yes(value) -> bool:
    return str(value or "").strip(WHITE).lower() in YES


def serial_to_iso(serial: float) -> str:
    """An Excel date as ISO text: 2026-06-01, or 2026-11-03 18:00:00 when it has a time (rounded to the second). A number outside 2000 to 2099
    (20261005 typed for a date, 5) stays a number in text, which the checks refuse (it raised OverflowError)."""
    if not 36526 <= serial < 73051:
        return str(int(serial)) if float(serial).is_integer() else str(serial)
    moment = EPOCH + dt.timedelta(seconds=round(serial * 86400))
    return f"{moment:%Y-%m-%d}" if moment.time() == dt.time() else f"{moment:%Y-%m-%d %H:%M:%S}"


def text(value) -> str | None:
    """A cell as the text the VBA reads: trimmed, None when empty; True/False for a boolean, 60 not 60.0."""
    if value is None:
        return None
    if isinstance(value, bool):
        return "True" if value else "False"
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    return str(value).strip(WHITE) or None


def _whole(value):
    """A Workflows number (IsEnd, IsFree): 1 and 1.0 and TRUE and "1" are 1; empty and "-" are None.
    Anything else stays as it is, for the check to name it (bool("0") would be True: never let text through)."""
    if value is None or isinstance(value, bool):
        return None if value is None else int(value)
    if isinstance(value, (int, float)):
        return int(value) if float(value).is_integer() else value
    cleaned = str(value).strip(WHITE)
    if cleaned in ("", "-"):
        return None
    return int(cleaned) if cleaned.isdecimal() else cleaned


def _cell(spec, column: str, value, parameter: str | None):
    if (spec.name, column) in DATE_COLUMNS and isinstance(value, (int, float)) and not isinstance(value, bool):
        return serial_to_iso(value)
    if column in spec.int_columns:
        return _whole(value)
    if parameter == "AsOf" and column == "Value" and isinstance(value, (int, float)) and not isinstance(value, bool):
        return serial_to_iso(value)
    return text(value)


def sheet_from_grid(spec, grid: list[list], problems: list[str]) -> ParamSheet:
    """The rows of a sheet as a ParamSheet with the columns of `spec`, found by header name."""
    header = [text(h) for h in (grid[0] if grid else [])]
    if spec.name == "PIs" and not all(column in header for column in spec.columns):
        return ParamSheet(spec.name, tuple(h or "" for h in header), ())       # no PI read: the health field names the headers found (AL, 2026-12-06)
    positions = []
    for column in spec.columns:
        if column in header:
            positions.append(header.index(column))
        else:
            positions.append(None)
            if (spec.name, column) not in OPTIONAL:
                problems.append(f"Sheet {S.of(spec.name)}: no column {column} in its first row")
    rows = []
    for raw in (grid[1:ROLE_ROWS] if spec.name == "IssueTypes" else grid[1:]):
        cells = [raw[i] if i is not None and i < len(raw) else None for i in positions]
        if spec.name == "IssueTypes":                  # an error cell is no text, as in the formula of the roles and modParams.IssueTypeRows
            cells = [None if isinstance(c, str) and c in ERROR_VALUES else c for c in cells]
        if all(text(c) is None for c in cells):
            continue
        parameter = text(cells[0]) if spec.name == "Config" else None
        rows.append(tuple(_cell(spec, column, value, parameter) for column, value in zip(spec.columns, cells)))
    return ParamSheet(spec.name, spec.columns, tuple(rows))


def complete_config(config: ParamSheet) -> ParamSheet:
    """Every parameter of CONFIG_PARAMETERS, in that order: a row missing from an older workbook is empty."""
    by_name = {row[0]: row for row in config.rows if row[0]}
    empty = (None,) * (len(config.header) - 1)
    return ParamSheet(config.name, config.header, tuple(by_name.get(name, (name,) + empty) for name in CONFIG_PARAMETERS))


def config_values(config: ParamSheet) -> dict[str, str]:
    """Parameter -> value, the default of the VBA when it is empty (ConfigValue)."""
    column = config.header.index("Value")
    return {row[0]: row[column] or DEFAULTS.get(row[0], "") for row in config.rows}


def missing_mandatory(config: ParamSheet) -> list[str]:
    """The parameters whose Mandatory is yes and whose Value is empty (modParams.MissingMandatory)."""
    value, flag = config.header.index("Value"), config.header.index("Mandatory")
    return [row[0] for row in config.rows if is_yes(row[flag]) and not row[value]]


def read_params(path: Path) -> list[ParamSheet]:
    """The parameter sheets of the workbook at `path`, in workbook order. Raises ParamsError listing every problem."""
    grids = read_sheets(path, {S.of(name) for name in SHEETS})       # the real names: Config_from_user...
    problems: list[str] = []
    sheets: dict[str, ParamSheet] = {}
    for spec in (s for s in SPECS if s.name in SHEETS):
        if S.of(spec.name) not in grids:
            problems.append(f"The workbook has no sheet {S.of(spec.name)}")
            continue
        sheets[spec.name] = sheet_from_grid(spec, grids[S.of(spec.name)], problems)
    if "Config" in sheets:
        sheets["Config"] = complete_config(sheets["Config"])
        problems += config_problems(sheets["Config"])
    problems += shape_problems(sheets)
    if problems:
        raise ParamsError("\n".join(problems))
    return [sheets[name] for name in SHEETS]


def config_problems(config: ParamSheet) -> list[str]:
    """The Config values the VBA would refuse, or would compute wrong from (a value is never refused for being empty
    here: missing_mandatory names those)."""
    values, problems = config_values(config), []
    if values["FlowLoadMode"].strip().upper() not in ("A", "B"):
        problems.append(f"{S.of('Config')}: FlowLoadMode must be A or B, got {values['FlowLoadMode']!r}")
    if values["PredictabilityMode"].strip().upper() not in ("A", "B"):
        problems.append(f"{S.of('Config')}: PredictabilityMode must be A or B, got {values['PredictabilityMode']!r}")
    threshold = values["FillRateThreshold"]
    if threshold and not (threshold.isdecimal() and 0 <= int(threshold) <= 100):
        problems.append(f"{S.of('Config')}: FillRateThreshold must be a whole number between 0 and 100, got {threshold!r}")
    as_of = _parse_moment(values["AsOf"]) if values["AsOf"] else None
    if values["AsOf"] and (as_of is None or not 2000 <= as_of.year <= 2099):
        problems.append(f"{S.of('Config')}: AsOf must be a UTC date or date and time such as 2026-11-03 18:00, "
                        f"got {values['AsOf']!r}")
    base = values["BaseUrl"]
    if base and "@" in base.split("//", 1)[-1].split("/", 1)[0]:
        problems.append(f"{S.of('Config')}: BaseUrl must not contain a user name or a token (user:token@host)")
    return problems


@dataclass(frozen=True)
class Connection:
    base_url: str
    email: str
    token: str
    proxy_server: str                  # "" = find it in the Windows settings; "DIRECT" = no proxy
    proxy_bypass: str
    windows_auth: bool                 # answer the proxy's Windows authentication with the Windows session
    timeout_s: int
    max_retries: int


@dataclass(frozen=True)
class RunSettings:
    sheets: list[ParamSheet]
    connection: Connection
    filter: str
    work_type_field: str
    fields: dict[str, str]             # FIELD_PARAMETERS -> custom field id ("" = not configured)
    blocks_link_type: str
    as_of: dt.datetime | None          # None = AsOf empty and no moment kept: the extraction takes the clock of Jira (AL, 2026-11-29)
    mode: str                          # FlowLoadMode, A or B
    predictability_mode: str           # PredictabilityMode, A or B (Feature Predictability: the commitment only, or also the added)
    periods: list[Period]           # the PIs of good dates, in their order (model.periods): the period of every metric
    rules: Rules
    moves: Moves
    checks: CheckSettings
    workflows: JiraWorkflows = JiraWorkflows()      # what Jira says about the workflows (read at the run: standalone/workflows.py)
    project_admin: bool = True         # IsUserProjectAdmin: False = the workflows of Jira are not read (they need the project administrator right)


def _number(value: str, default: int, minimum: int) -> int:
    """The VBA reads it with Val: no number gives 0; below `minimum` gives `default` (timeout) or the minimum (retries)."""
    digits = value.strip()
    number = int(digits) if re.fullmatch(r"-?[0-9]+", digits) else 0
    return number if number >= minimum else default


def moment_text(moment: dt.datetime) -> str:
    """A moment as the ISO text the workbook keeps in J2D_AsOfUsed (modExtract writes the same): 2026-11-03 18:00:00, read by DATEVALUE and TIMEVALUE."""
    return f"{moment:%Y-%m-%d %H:%M:%S}"


def run_settings(sheets: list[ParamSheet], required: tuple[str, ...] | None = None, kept: str | None = None) -> RunSettings:
    """What a run needs. Raises ParamsError with the message of the VBA when a mandatory value is missing. `required`: the
    mandatory parameters to check (default every one: the extraction); compute checks those of the metrics only (modActions.COMPUTE_PARAMETERS).
    An empty AsOf takes `kept`, the moment the extraction used (J2D_AsOfUsed); without it `as_of` is None: the extraction takes the clock of Jira."""
    by_name = {s.name: s for s in sheets}
    config = by_name["Config"]
    missing = [name for name in missing_mandatory(config) if required is None or name in required]
    if missing:
        raise ParamsError(f"Fill these values of the sheet {S.of('Config')} first (Mandatory = True): {', '.join(missing)}", "J2D-CFG-002")
    values = config_values(config)
    checks = CheckSettings.from_params(sheets)
    as_of = _parse_moment(values["AsOf"] or kept or "")
    connection = Connection(
        base_url=values["BaseUrl"], email=values["Email"], token=values["ApiToken"],
        proxy_server=values["ProxyServer"], proxy_bypass=values["ProxyBypass"],
        windows_auth=is_yes(values["ProxyWindowsAuth"]),
        timeout_s=_number(values["TimeoutSeconds"], 60, 1), max_retries=_number(values["MaxRetries"], 0, 0))
    return RunSettings(
        sheets=sheets, connection=connection, filter=values["Filter"], work_type_field=values["WorkTypeField"],
        fields={name: values[name] for name in FIELD_PARAMETERS}, blocks_link_type=values["BlocksLinkType"],
        as_of=as_of, mode=values["FlowLoadMode"].strip().upper(),
        predictability_mode=values["PredictabilityMode"].strip().upper(), periods=periods(checks.pis),
        rules=Rules.from_params(sheets), moves=Moves.from_params(sheets), checks=checks,
        project_admin=is_yes(values["IsUserProjectAdmin"]))
