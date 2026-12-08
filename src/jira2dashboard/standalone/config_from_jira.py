"""The values of Config that the extraction takes from Jira itself (AL, 2026-12-07: the buttons Propose values from Jira and Read the Jira
configuration are gone, 1. Extract from Jira reads what they read). The twin of modPropose (the same rules, in the same order), pure:
  the field ids     (Sprint, Team, Story Points, Target start and end, PI, Business Value, Work type category) where the Value is empty: the one
                    Jira field that fits, by the type of the custom field, else by its name. Two fields that fit: no value, a note names them;
  BlocksLinkType    where the Value is empty or still the delivered default (the column Example): the one link type whose outward text is
                    "blocks". Two of them, or none: nothing.
A value the person typed is never changed. The workbook paints each cell it writes yellow with the note; the Python path uses the values.
The roles of the issue types (sheet IssueTypes, modPropose.TypeRoleProposals): every type of the projects of the tickets that the sheet lacks
(case ignored) gets a row, with the role Sub-task when Jira says it is a sub-task, Feature at the highest hierarchy level read (1 or above),
Team otherwise. A row already there keeps its role.
The PIs of the Features (sheet PIs, modPropose.PiNameProposals, AL 2026-12-07: Jira has no PI object with dates): every PI that a Feature carries
now or carried (its PI history) and that the sheet lacks (trimmed, case ignored) gets a row without dates, in the natural order of the names: the
person types Start and End. A row already there is never changed.
"""
from dataclasses import dataclass

from jira2dashboard.flow.model import FlowIssue, pi_sort_key
from jira2dashboard.flow.pi_history import pi_intervals
from jira2dashboard.params.model import ParamSheet, role_key
from jira2dashboard.standalone.jira_api import trim_white

TO_CONFIRM = "To confirm: proposed from Jira"
# parameter | how to find the field | text: "detail" = the custom type contains the text, "name" = the name is the text. The first rule of a
# parameter that some field fits decides it (modPropose.FieldRules).
FIELD_RULES = (("SprintField", "detail", "com.pyxis.greenhopper.jira:gh-sprint"),
               ("TeamField", "detail", "rm-teams-custom-field-team"),
               ("StoryPointsField", "detail", "jsw-story-points"),
               ("TargetStartField", "detail", "jpo-custom-field-baseline-start"),
               ("TargetEndField", "detail", "jpo-custom-field-baseline-end"),
               ("SprintField", "name", "Sprint"),
               ("TeamField", "name", "Team"),
               ("StoryPointsField", "name", "Story point estimate"),
               ("StoryPointsField", "name", "Story Points"),
               ("TargetStartField", "name", "Target start"),
               ("TargetEndField", "name", "Target end"),
               ("PIField", "name", "PI"),
               ("BusinessValueField", "name", "Business Value"),
               ("WorkTypeField", "name", "Work type category"),
               ("WorkTypeField", "name", "TypeCategorie"))


@dataclass(frozen=True)
class Proposal:
    parameter: str
    value: str               # "" when two fields fit: the note names them
    note: str


def _rows(fields: list) -> list[tuple[str, str, str]]:
    """(id, name, detail) of GET /rest/api/3/field: detail = the custom type, else the system field (modJiraConfig.ReadJiraFields)."""
    out = []
    for f in fields:
        if isinstance(f, dict) and f.get("id"):
            schema = f.get("schema") if isinstance(f.get("schema"), dict) else {}
            out.append((str(f["id"]), str(f.get("name") or ""), str(schema.get("custom") or schema.get("system") or "")))
    return out


def field_count(fields: list) -> int:
    """The fields that have an id (the count the log gives, as ReadJiraFields keeps them)."""
    return len(_rows(fields))


def _fits(rows, how: str, text: str) -> list[tuple[str, str]]:
    if how == "detail":
        return [(fid, name) for fid, name, detail in rows if text.lower() in detail.lower()]
    return [(fid, name) for fid, name, _detail in rows if trim_white(name).lower() == text.lower()]


def _key(text: str) -> str:
    """A list of names as a comparison key: no spaces, lower case."""
    return trim_white(text).replace(" ", "").lower()


def blocks_link_name(link_types: list) -> str:
    """The name of the one link type whose outward text is "blocks"; "" when there is none or more than one (the person chooses)."""
    names = [trim_white(str(t.get("name") or "")) for t in link_types       # a type without a name is no type (ReadLinkTypes)
             if isinstance(t, dict) and str(t.get("name") or "") and trim_white(str(t.get("outward") or "")).lower() == "blocks"]
    return names[0] if len(names) == 1 else ""


def proposals(config: ParamSheet, fields: list, link_types: list) -> list[Proposal]:
    """What the extraction writes into Config (modPropose.ConfigProposals). `fields`: the answer of GET field; `link_types`: the issueLinkTypes of
    GET issueLinkType."""
    if "Parameter" not in config.header or "Value" not in config.header:
        return []
    value_at = config.header.index("Value")
    example_at = config.header.index("Example") if "Example" in config.header else None
    row_of = {str(row[0]): row for row in config.rows}
    rows, done, out = _rows(fields), set(), []
    for parameter, how, text in FIELD_RULES:
        if parameter in done:
            continue
        fit = _fits(rows, how, text)
        if not fit:
            continue
        done.add(parameter)
        row = row_of.get(parameter)
        if row is None or trim_white(str(row[value_at] or "")):
            continue
        if len(fit) == 1:
            out.append(Proposal(parameter, fit[0][0], TO_CONFIRM))
        else:
            named = ", ".join(f"{fid} ({name})" for fid, name in fit)
            out.append(Proposal(parameter, "", f"{len(fit)} Jira fields fit: {named}. Type the id of one"))
    proposed, row = blocks_link_name(link_types), row_of.get("BlocksLinkType")
    if proposed and example_at is not None and row is not None:
        current = trim_white(str(row[value_at] or ""))
        if not current or (_key(current) == _key(str(row[example_at] or "")) and _key(current) != _key(proposed)):
            out.append(Proposal("BlocksLinkType", proposed, TO_CONFIRM))
    return out


def _level(value) -> int | None:
    """The hierarchyLevel of an issue type as a whole number, None when Jira gave none (a bool is no level)."""
    if isinstance(value, bool) or not isinstance(value, (int, float)) or not float(value).is_integer():
        return None
    return int(value)


def type_roles(sheet: ParamSheet | None, issue_types: list) -> list[tuple[str, str]]:
    """(IssueType, Role) of each type of `issue_types` (the issueTypes of project/search, every project, in Jira's order) that the sheet
    IssueTypes lacks (case ignored), once each: Sub-task when Jira says subtask, Feature at the highest hierarchyLevel read when it is 1 or above
    (a site with the standard types only has no Feature level: its Stories are no Features), Team otherwise."""
    types = [t for t in issue_types if isinstance(t, dict) and trim_white(str(t.get("name") or ""))]
    levels = [_level(t.get("hierarchyLevel")) for t in types if t.get("subtask") is not True]
    top = max((level for level in levels if level is not None), default=0)
    known = {role_key(row[0]) for row in (sheet.rows if sheet else ())}
    out = []
    for t in types:
        name = trim_white(str(t["name"]))
        if role_key(name) in known:
            continue
        known.add(role_key(name))
        if t.get("subtask") is True:
            role = "Sub-task"
        elif top >= 1 and _level(t.get("hierarchyLevel")) == top:
            role = "Feature"
        else:
            role = "Team"
        out.append((name, role))
    return out


def with_types(sheets: list[ParamSheet], rows: list[tuple[str, str]]) -> list[ParamSheet]:
    """The sheets with `rows` added at the end of IssueTypes."""
    return [ParamSheet(s.name, s.header, s.rows + tuple(rows)) if s.name == "IssueTypes" and rows else s for s in sheets]


def feature_pis(issues: list[FlowIssue], feature_types) -> list[str]:
    """The PIs that the Features (type in feature_types, case-sensitive) carry now, then those of their PI history (the stretches of
    PIIntervals), in the order of the tickets: modExtract.FeaturePiNames."""
    features = [issue for issue in issues if issue.type in feature_types]
    return [issue.pi for issue in features if issue.pi] + [i.pi for issue in features for i in pi_intervals(issue) if i.pi]


def _pi_key(name) -> str:
    return trim_white(str(name or "")).upper()


def pi_names(sheet: ParamSheet | None, carried: list[str]) -> list[str]:
    """The names of `carried` that the sheet PIs lacks (trimmed, case ignored), the first spelling of each, in the natural order of the names
    (pi_sort_key, then the name). Nothing when the sheet lacks a column PI, Start or End (no PI is read from it: the health field says so)."""
    if sheet is None or not all(column in sheet.header for column in ("PI", "Start", "End")):
        return []
    at = sheet.header.index("PI")
    known, out = {_pi_key(row[at]) for row in sheet.rows}, {}
    for name in carried:
        key = _pi_key(name)
        if key and key not in known and key not in out:
            out[key] = name
    return sorted(out.values(), key=lambda name: (pi_sort_key(name), name))


def with_pis(sheets: list[ParamSheet], names: list[str]) -> list[ParamSheet]:
    """The sheets with a row per name added at the end of PIs, its other cells empty."""
    def row(sheet, name):
        return tuple(name if column == "PI" else None for column in sheet.header)
    return [ParamSheet(s.name, s.header, s.rows + tuple(row(s, n) for n in names)) if s.name == "PIs" and names else s for s in sheets]


def applied(sheets: list[ParamSheet], found: list[Proposal]) -> list[ParamSheet]:
    """The sheets with the values of `found` written into Config (a proposal without a value changes nothing)."""
    values = {p.parameter: p.value for p in found if p.value}
    out = []
    for sheet in sheets:
        if sheet.name == "Config" and values:
            at = sheet.header.index("Value")
            sheet = ParamSheet(sheet.name, sheet.header, tuple(row[:at] + (values[row[0]],) + row[at + 1:] if row[0] in values else row
                                                              for row in sheet.rows))
        out.append(sheet)
    return out
