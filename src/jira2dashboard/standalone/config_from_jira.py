"""The values of Config that the extraction takes from Jira itself (AL, 2026-12-07: the buttons Propose values from Jira and Read the Jira
configuration are gone, 1. Extract from Jira reads what they read). The twin of modPropose (the same rules, in the same order), pure:
  the field ids     (Sprint, Team, Story Points, Target start and end, PI, Business Value, Work type category) where the Value is empty: the one
                    Jira field that fits, by the type of the custom field, else by its name. Two fields that fit: no value, a note names them;
  BlocksLinkType    where the Value is empty or still the delivered default (the column Example): the one link type whose outward text is
                    "blocks". Two of them, or none: nothing.
A value the person typed is never changed. The workbook paints each cell it writes yellow with the note; the Python path uses the values.
"""
from dataclasses import dataclass

from jira2dashboard.params.model import ParamSheet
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
