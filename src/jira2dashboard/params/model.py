"""Load and validate the parameter tables of params/*.md. Pure (no Excel).

Vocabulary follows docs/safe-flow-metrics-and-data-checks.md. All problems are reported together.
"""
import datetime as dt
import re
from collections import Counter
from dataclasses import dataclass
from pathlib import Path

from jira2dashboard import sheet_names as S
from jira2dashboard.params.mdtable import MarkdownTableError, parse_table
from jira2dashboard.paths import PARAMS_DIR

CONFIG = S.of("Config")                                  # a problem names the sheet as Excel shows it (AL, 2026-11-26)

WORKFLOWS = ("Team", "Feature")
CATEGORIES = ("Active", "Wait", "Done", "Removed", "Backlog", "Unclassified")
ROLES = ("Feature", "Team", "Sub-task")                  # the Role of an issue type (sheet IssueTypes: its list validation)


class ParamsError(ValueError):
    """One or more problems in params/*.md, one per line. `code` is the support code (error_codes.py)."""

    def __init__(self, message: str, code: str = "J2D-CFG-020"):
        super().__init__(message)
        self.code = code


@dataclass(frozen=True)
class SheetSpec:
    name: str                          # sheet name in the workbook
    filename: str                      # file in params/
    columns: tuple[str, ...]           # exact header, same as the sheet header
    int_columns: frozenset[str] = frozenset()


@dataclass(frozen=True)
class ParamSheet:
    name: str
    header: tuple[str, ...]
    rows: tuple[tuple, ...]            # cells: str, int or None (empty)


CONFIG_PARAMETERS = ("BaseUrl", "Email", "ApiToken", "Filter", "WorkTypeField", "ProxyServer", "ProxyBypass",
                     "ProxyWindowsAuth", "IsUserProjectAdmin", "FlowLoadMode",
                     "FeatureStartStatuses", "TeamStartStatuses", "PredictabilityMode", "AsOf", "TimeoutSeconds", "MaxRetries", "ParentRequiredTypes",
                     "PointsRequiredTypes", "StoryPointsField", "BusinessValueField",
                     "PIField", "TeamField", "SprintField", "TargetStartField", "TargetEndField", "BlocksLinkType",
                     "FillRateThreshold", "LogLevel", "OpenLogOnError")
# Mandatory parameters typed in the workbook at the client: they stay empty in the repo. Every other mandatory
# parameter needs a value in params/config.md, or the delivered workbook would refuse to extract.
TYPED_AT_CLIENT = ("BaseUrl", "Email", "ApiToken", "Filter")

SPECS = (
    SheetSpec("Config", "config.md", ("Parameter", "Value", "Example", "Mandatory", "Description")),
    SheetSpec("PIs", "pis.md", ("PI", "Start", "End")),
    SheetSpec("Workflows", "workflows.md",
              ("Workflow", "Status", "Category", "IsEnd", "IsFree"),
              frozenset({"IsEnd", "IsFree"})),
    SheetSpec("Transitions", "transitions.md", ("Workflow", "From", "To")),
    SheetSpec("IssueTypes", "issuetypes.md", ("IssueType", "Role")),
)


def role_key(text) -> str:
    """A Role or an issue type as Excel compares it in the sheet IssueTypes: a non-breaking space is a space, trimmed, case ignored."""
    return str(text or "").replace("\xa0", " ").strip().lower()


def types_of_role(sheet: "ParamSheet | None", role: str) -> tuple[str, ...]:
    """The issue types of the sheet IssueTypes whose Role is `role` (case ignored), in the order of the sheet, each name trimmed and once
    (AL, 2026-12-07: the table replaces FeatureTypes and SubTaskTypes). The name keeps its case: a ticket's type is compared case-sensitively,
    as FIND in the formulas. modParams.TypesOfRole; the control cells cfg_FeatureTypes and cfg_SubTaskTypes."""
    if sheet is None or "IssueType" not in sheet.header or "Role" not in sheet.header:
        return ()
    at, role_at = sheet.header.index("IssueType"), sheet.header.index("Role")
    names = (str(row[at] or "").replace("\xa0", " ").strip() for row in sheet.rows if role_key(row[role_at]) == role_key(role))
    return tuple(dict.fromkeys(name for name in names if name))


def _typed_cell(spec: SheetSpec, column: str, raw: str, where: str, problems: list[str]):
    if column in spec.int_columns:
        if raw in ("", "-"):
            return None
        if raw.isdecimal():
            return int(raw)
        problems.append(f"{where}: {column} must be a whole number or '-', got {raw!r}")
        return None
    return raw or None


def _read(spec: SheetSpec, params_dir: Path, problems: list[str]) -> ParamSheet | None:
    path = params_dir / spec.filename
    try:
        table = parse_table(path.read_text(encoding="utf-8"))
    except FileNotFoundError:
        problems.append(f"{spec.filename}: file not found in {params_dir}")
        return None
    except MarkdownTableError as err:
        problems.append(f"{spec.filename}: {err}")
        return None
    if table.header != spec.columns:
        problems.append(f"{spec.filename}: header is {list(table.header)}, expected {list(spec.columns)}")
        return None
    rows = []
    for number, raw_row in enumerate(table.rows, start=1):
        where = f"{S.of(spec.name)} row {number}"
        rows.append(tuple(_typed_cell(spec, col, raw, where, problems)
                          for col, raw in zip(spec.columns, raw_row)))
    return ParamSheet(spec.name, spec.columns, tuple(rows))


def _records(sheet: ParamSheet):
    """(row number, {column: value}) for each row."""
    return [(n, dict(zip(sheet.header, row))) for n, row in enumerate(sheet.rows, start=1)]


def _check_workflows(sheet: ParamSheet, problems: list[str]) -> None:
    """The sheet Workflows holds EXCEPTIONS to what Jira says (flow/status_rules.py, AL 2026-11-18): a row names a status, optionally a workflow
    (empty = both), and any of Category, IsEnd, IsFree; an empty cell takes Jira's value. So the sheet may be empty, and a workflow needs
    no start or end status here (the start: the statuses in progress, or Config FeatureStartStatuses / TeamStartStatuses, AL 2026-11-27). A status
    is compared as Excel compares it (trimmed, case ignored): "Prêt" and "prêt " are the same row."""
    seen: Counter = Counter()
    first: dict = {}
    for number, rec in _records(sheet):
        where = f"{S.of('Workflows')} row {number}"
        if rec["Workflow"] is not None and rec["Workflow"] not in WORKFLOWS:
            problems.append(f"{where}: Workflow {rec['Workflow']!r} is not one of {', '.join(WORKFLOWS)} (or empty: both)")
        if not rec["Status"]:
            problems.append(f"{where}: Status is empty")
        if rec["Category"] is not None and rec["Category"] not in CATEGORIES:
            problems.append(f"{where}: Category {rec['Category']!r} is not one of {', '.join(CATEGORIES)} (or empty: Jira's)")
        for flag in ("IsEnd", "IsFree"):
            if rec[flag] is not None and rec[flag] not in (0, 1):
                problems.append(f"{where}: {flag} must be 0, 1 or empty, got {rec[flag]!r}")
        key = (rec["Workflow"], str(rec["Status"] or "").strip().lower())
        seen[key] += 1
        first.setdefault(key, rec["Status"])
    for (workflow, key), count in seen.items():
        status = first[(workflow, key)]
        if count > 1:
            problems.append(f"{S.of('Workflows')}: workflow {workflow!r} lists status {status!r} twice")


def _statuses(workflows: ParamSheet) -> dict[str, set[str]]:
    result: dict[str, set[str]] = {wf: set() for wf in WORKFLOWS}
    for _n, rec in _records(workflows):
        if rec["Workflow"] in result and rec["Status"]:
            result[rec["Workflow"]].add(rec["Status"])
    return result


def _check_transitions(sheet: ParamSheet, workflows: ParamSheet, problems: list[str]) -> None:
    statuses = _statuses(workflows)
    seen: Counter = Counter()
    for number, rec in _records(sheet):
        where = f"{S.of('Transitions')} row {number}"
        workflow = rec["Workflow"]
        if workflow not in WORKFLOWS:
            problems.append(f"{where}: Workflow {workflow!r} is not one of {', '.join(WORKFLOWS)}")
            continue
        for column in ("From", "To"):
            if rec[column] not in statuses[workflow]:
                problems.append(f"{where}: {column} {rec[column]!r} is not a status of workflow {workflow!r}")
        seen[(workflow, rec["From"], rec["To"])] += 1
    for (workflow, source, target), count in seen.items():
        if count > 1:
            problems.append(f"{S.of('Transitions')}: {workflow!r} {source!r} -> {target!r} listed twice")


def _check_config(sheet: ParamSheet, problems: list[str]) -> None:
    names = [row[0] for row in sheet.rows]
    for number, name in enumerate(names, start=1):
        if name not in CONFIG_PARAMETERS:
            problems.append(f"{CONFIG} row {number}: unknown parameter {name!r}")
    for missing in (p for p in CONFIG_PARAMETERS if p not in names):
        problems.append(f"{CONFIG}: parameter {missing!r} is missing")
    for name, count in Counter(names).items():
        if count > 1:
            problems.append(f"{CONFIG}: parameter {name!r} listed twice")
    for _n, rec in _records(sheet):
        name, flag = rec["Parameter"], rec["Mandatory"]
        if not rec["Example"]:
            problems.append(f"{CONFIG}: give {name} an example (column Example: the expected form of the value)")
        if flag not in ("True", "False"):
            problems.append(f"{CONFIG}: Mandatory of {name} must be True or False, got {flag!r}")
        elif flag == "True" and name not in TYPED_AT_CLIENT and not rec["Value"]:
            problems.append(f"{CONFIG}: {name} is mandatory: give it a value (only {', '.join(TYPED_AT_CLIENT)} "
                            "are typed at the client)")
    values = {row[0]: row[1] for row in sheet.rows}
    if values.get("ApiToken"):
        problems.append(f"{CONFIG}: ApiToken must stay empty in params/config.md (type the token in the workbook)")
    if values.get("ProxyWindowsAuth") not in ("Yes", "No"):
        problems.append(f"{CONFIG}: ProxyWindowsAuth must be Yes or No, got {values.get('ProxyWindowsAuth')!r}")
    for name, minimum in (("TimeoutSeconds", 1), ("MaxRetries", 0)):
        text = values.get(name)
        if text is None or not text.isdecimal() or int(text) < minimum:
            problems.append(f"{CONFIG}: {name} must be a whole number >= {minimum}, got {text!r}")
    threshold = values.get("FillRateThreshold")
    if threshold is None or not threshold.isdecimal() or not 0 <= int(threshold) <= 100:
        problems.append(f"{CONFIG}: FillRateThreshold must be a whole number between 0 and 100, got {threshold!r}")
    base = values.get("BaseUrl")
    if base and not base.lower().startswith(("http://", "https://")):
        problems.append(f"{CONFIG}: BaseUrl must start with http:// or https://, got {base!r}")
    if base and "@" in base.split("//", 1)[-1].split("/", 1)[0]:
        problems.append(f"{CONFIG}: BaseUrl must not contain a user name or a token (user:token@host)")
    if values.get("LogLevel") not in ("Steps", "Errors"):
        problems.append(f"{CONFIG}: LogLevel must be Steps or Errors, got {values.get('LogLevel')!r}")
    if values.get("OpenLogOnError") not in ("Yes", "No"):
        problems.append(f"{CONFIG}: OpenLogOnError must be Yes or No, got {values.get('OpenLogOnError')!r}")
    if values.get("FlowLoadMode") not in ("A", "B"):
        problems.append(f"{CONFIG}: FlowLoadMode must be A or B, got {values.get('FlowLoadMode')!r}")
    if values.get("PredictabilityMode") not in ("A", "B"):
        problems.append(f"{CONFIG}: PredictabilityMode must be A or B, got {values.get('PredictabilityMode')!r}")
    as_of = values.get("AsOf")
    if as_of and _parse_moment(as_of) is None:
        problems.append(f"{CONFIG}: AsOf must be a UTC date or date and time such as 2026-11-03 18:00, got {as_of!r}")


MOMENT = re.compile(r"^\d{4}-\d{2}-\d{2}([ T]\d{2}:\d{2}(:\d{2})?)?$")


def _parse_moment(text: str):
    """A date or date and time as the workbook reads them (2026-11-03, 2026-11-03 18:00, ...T18:00:00, a Z at the end), else None: an offset
    (+01:00) or milliseconds are refused, not dropped (modParams.ParseMoment)."""
    text = text.strip()
    if text.endswith(("Z", "z")):
        text = text[:-1]
    if not MOMENT.match(text):
        return None
    try:
        return dt.datetime.fromisoformat(text)
    except ValueError:
        return None


# Why a row of the sheet PIs is left out of the metrics (AL, 2026-12-06: nothing about the PIs ever stops a button). The same texts as
# modFlowBuild.PiProblem: the health field "PIs left out" shows them.
PI_NO_DATES, PI_NOT_A_DATE, PI_ONE_DATE = "no dates", "not a date such as 2026-10-05", "one date only"
PI_OUT_OF_RANGE, PI_TIME, PI_REVERSED, PI_TWICE = "outside 2000 to 2099", "a time of day", "End not after Start", "listed twice"
PI_COLUMNS = ("PI", "Start", "End")


def pi_problem(start, end) -> str:
    """"" when the Start and End of a PI row are whole days from 2000 to 2099 (a date, or ISO text 2026-10-05) with Start before End; else why
    the PI is left out, the first that applies: no dates, a text that is no date (a French 05/10/2026 pasted as text), one date only, outside
    2000 to 2099, a time of day, End not after Start."""
    s, e = str(start or "").strip(), str(end or "").strip()
    if not s and not e:
        return PI_NO_DATES
    first, last = _parse_moment(s), _parse_moment(e)
    if (s and first is None) or (e and last is None):
        return PI_NOT_A_DATE
    if first is None or last is None:
        return PI_ONE_DATE
    if not (2000 <= first.year <= 2099 and 2000 <= last.year <= 2099):
        return PI_OUT_OF_RANGE
    if first.time() != dt.time() or last.time() != dt.time():
        return PI_TIME
    return PI_REVERSED if first >= last else ""


def read_pis(rows) -> tuple[dict, tuple[tuple[str, str], ...]]:
    """The rows (PI, Start, End) of the sheet PIs: the PIs whose dates are good, name -> (start, end), and those left out with the reason, in the
    order of the sheet. A row without a name is not read (as the VBA ReadTable); a name already read (case ignored, as MATCH) is left out."""
    dated: dict = {}
    left_out: list[tuple[str, str]] = []
    seen: set[str] = set()
    for name, start, end in rows:
        name = (name or "").strip()
        if not name:
            continue
        why = PI_TWICE if name.upper() in seen else pi_problem(start, end)
        seen.add(name.upper())
        if why:
            left_out.append((name, why))
        else:
            dated[name] = (_parse_moment(str(start).strip()), _parse_moment(str(end).strip()))
    return dated, tuple(left_out)


def _check_issue_types(sheet: ParamSheet, problems: list[str]) -> None:
    """A Role of the list (or empty: no role), a type once (case ignored, as the extraction compares them)."""
    seen: Counter = Counter()
    for number, rec in _records(sheet):
        where = f"{S.of('IssueTypes')} row {number}"
        if not rec["IssueType"]:
            problems.append(f"{where}: IssueType is empty")
        elif "," in rec["IssueType"]:
            problems.append(f"{where}: IssueType {rec['IssueType']!r} holds a comma (the lists of types are joined by commas)")
        if rec["Role"] is not None and rec["Role"] not in ROLES:
            problems.append(f"{where}: Role {rec['Role']!r} is not one of {', '.join(ROLES)} (or empty)")
        seen[role_key(rec["IssueType"])] += 1
    for name, count in seen.items():
        if count > 1 and name:
            problems.append(f"{S.of('IssueTypes')}: issue type {name!r} listed twice")


def mandatory_parameters(config: ParamSheet) -> tuple[str, ...]:
    """The parameters of Config whose Mandatory is True, in the order of the sheet."""
    return tuple(rec["Parameter"] for _n, rec in _records(config) if rec["Mandatory"] == "True")


def load_all(params_dir: Path = PARAMS_DIR) -> list[ParamSheet]:
    """Every parameter sheet, in workbook order. Raises ParamsError listing all the problems."""
    problems: list[str] = []
    sheets = {spec.name: _read(spec, params_dir, problems) for spec in SPECS}
    if sheets["Config"]:
        _check_config(sheets["Config"], problems)
    if sheets["IssueTypes"]:
        _check_issue_types(sheets["IssueTypes"], problems)
    problems += shape_problems(sheets)
    if problems:
        raise ParamsError("\n".join(problems))
    return [sheets[spec.name] for spec in SPECS]


def shape_problems(sheets: dict[str, "ParamSheet | None"]) -> list[str]:
    """The rules of Workflows and Transitions, the same for params/*.md and for the sheets of a filled workbook (the Python extraction reads
    those). Config has its own rules on each side: the repo keeps the client values empty, the workbook holds them. The sheet PIs has none: a
    PI row is left out, never refused (read_pis)."""
    problems: list[str] = []
    if sheets.get("Workflows"):
        _check_workflows(sheets["Workflows"], problems)
    if sheets.get("Transitions") and sheets.get("Workflows"):
        _check_transitions(sheets["Transitions"], sheets["Workflows"], problems)
    return problems
