"""Domain of the fake Jira: issues with their status history, and the catalogue of statuses and fields.

All datetimes are naive UTC. The server formats them with a fixed offset (like Jira, in the user's time zone).
"""
import datetime as dt
from dataclasses import dataclass, field

from jira2dashboard.params.model import ParamSheet, load_all

# Jira status categories (name shown in the French UI) for each category of our Workflows sheet.
_JIRA_CATEGORY = {
    "Backlog": ("new", "À faire"),
    "Active": ("indeterminate", "En cours"),
    "Wait": ("indeterminate", "En cours"),
    "Done": ("done", "Terminé"),
    "Removed": ("done", "Terminé"),
    "Unclassified": ("new", "À faire"),
}


@dataclass(frozen=True)
class FieldIds:
    """Ids of the custom fields in this fake Jira (mock choices: at the client they are read from GET /field). A field set to
    None does not exist in that fake Jira (a scenario keeps only the fields it uses): not in the catalog, not in the issues."""
    story_points: str | None = "customfield_10016"
    work_type: str | None = "customfield_10200"
    pi: str | None = "customfield_10300"
    business_value: str | None = "customfield_10301"
    team: str | None = "customfield_10400"
    sprint: str | None = "customfield_10020"
    target_start: str | None = "customfield_10401"
    target_end: str | None = "customfield_10402"
    iteration: str | None = None       # the Iteration field of a scenario that has one (art-metrics); None = no such field

    def catalog(self) -> list[dict]:
        """GET /rest/api/3/field: system and custom fields (id, name, custom, schema). A field of this fake Jira set to None is left out."""
        def system(fid, name, kind):
            return {"id": fid, "name": name, "custom": False, "schema": {"type": kind, "system": fid}}

        def custom(fid, name, kind):
            return {"id": fid, "name": name, "custom": True, "schema": {"type": kind, "customId": int(fid.split("_")[1])}}
        found = [(custom, self.iteration, "Iteration", "string")]
        found += [(system, fid, name, kind) for fid, name, kind in (
            ("summary", "Summary", "string"), ("status", "Status", "status"), ("issuetype", "Issue Type", "issuetype"),
            ("project", "Project", "project"), ("created", "Created", "datetime"), ("updated", "Updated", "datetime"),
            ("resolution", "Resolution", "resolution"), ("resolutiondate", "Resolved", "datetime"),
            ("duedate", "Due date", "date"), ("labels", "Labels", "array"), ("fixVersions", "Fix versions", "array"),
            ("parent", "Parent", "issuelink"), ("priority", "Priority", "priority"), ("assignee", "Assignee", "user"))]
        found += [(custom, self.story_points, "Story point estimate", "number"), (custom, self.work_type, "Work type", "string"),
                  (custom, self.pi, "PI", "string"), (custom, self.business_value, "Business Value", "number"),
                  (custom, self.team, "Team", "team"), (custom, self.sprint, "Sprint", "array"),
                  (custom, self.target_start, "Target start", "date"), (custom, self.target_end, "Target end", "date"),
                  (system, "issuelinks", "Linked Issues", "array")]
        return [make(fid, name, kind) for make, fid, name, kind in found if fid]


@dataclass(frozen=True)
class StatusCatalog:
    """Status ids and categories, built from the workflow parameters (params/workflows.md)."""
    ids: dict[str, str]                                   # status name -> id
    categories: dict[tuple[str, str], str]                # (workflow, status) -> Active/Wait/Done/Removed/Backlog
    end_statuses: dict[str, str]                          # workflow -> status with IsEnd = 1
    # AL, 2026-11-27 (a real site): statuses/search lists the statuses of EVERY project. `others`: a status of another project, name -> (id, Jira
    # category key), in no workflow of the scenario; the default spells a start status of ours in capitals (one status for Excel, which ignores case:
    # the rules must hold one row for both, or SUMIFS gives IsStart 2). `renamed`: an old name -> the status it is now: the changelog sends the id
    # of the status and the name it had then (a status renamed in Jira keeps its id).
    others: dict = field(default_factory=dict)
    renamed: dict = field(default_factory=dict)

    @classmethod
    def from_params(cls, sheets: list[ParamSheet] | None = None) -> "StatusCatalog":
        workflows = next(s for s in (sheets or load_all()) if s.name == "Workflows")
        names = sorted({row[1] for row in workflows.rows})
        return cls(
            ids={name: str(10000 + i) for i, name in enumerate(names, start=1)},
            categories={(row[0], row[1]): row[2] for row in workflows.rows},
            end_statuses={row[0]: row[1] for row in workflows.rows if row[3] == 1},
            others={name.upper(): (str(10900 + i), "indeterminate") for i, name in enumerate(names, start=1) if name == "En analyse"},
            renamed={"En analyse (ancien)": "En analyse"} if "En analyse" in names else {},
        )

    def status_id(self, name: str) -> str:
        """The id the changelog sends for a status: that of the status it is now when the name is an old one."""
        return self.ids.get(self.renamed.get(name, name), "0")

    def jira_categories(self) -> dict[str, str]:
        """status name -> the key of its Jira category, for every status of the instance (statuses/search): ours (the first workflow that has it),
        then those of the other projects."""
        out: dict[str, str] = {}
        for (workflow, status), _cat in self.categories.items():
            out.setdefault(status, self.jira_category(workflow, status)[0])
        out.update({name: category for name, (_sid, category) in self.others.items()})
        return out

    def jira_category(self, workflow: str, status: str) -> tuple[str, str]:
        """(key, name) of the Jira status category: new / indeterminate / done."""
        return _JIRA_CATEGORY[self.categories.get((workflow, status), "Unclassified")]


@dataclass(frozen=True)
class Change:
    """One status change in an issue history."""
    id: str
    at: dt.datetime
    from_status: str
    to_status: str
    author: str = "Ann Martin"
    author_id: str = "acc-ann"


@dataclass(frozen=True)
class FieldChange:
    """A change of a text field other than the status (the PI field, say): a history of its own. Jira sends the texts in
    fromString / toString (from and to are null); an emptied field has toString null."""
    id: str
    at: dt.datetime
    field_id: str
    field: str                         # the name shown in the history
    from_string: str | None
    to_string: str | None
    author: str = "Ann Martin"
    author_id: str = "acc-ann"


@dataclass(frozen=True)
class Sprint:
    """A sprint an issue belongs to (the Sprint field holds the sprints of the issue, oldest first)."""
    id: int
    name: str
    state: str                         # future, active or closed
    start: dt.datetime
    end: dt.datetime


@dataclass(frozen=True)
class Issue:
    key: str
    id: str
    project: str
    type: str                          # Feature, Story, Task, Bug, Sub-task
    work_type: str | None              # TypeCategorie: Feature, Enabler, Autre, Defect (any case), None
    summary: str
    created: dt.datetime
    changes: tuple[Change, ...] = ()
    initial_status: str = "Nouveau"
    workflow: str = "Team"             # "Feature" for features, "Team" for everything else
    parent: str | None = None
    priority: str = "Medium"
    assignee: str | None = None
    labels: tuple[str, ...] = ()
    fix_versions: tuple[str, ...] = ()
    story_points: float | None = None
    business_value: int | None = None
    pi: str | None = None
    due: dt.date | None = None
    team: str | None = None            # value of the Team field
    sprints: tuple[Sprint, ...] = ()
    target_start: dt.date | None = None
    target_end: dt.date | None = None
    blocks: tuple[str, ...] = ()       # keys of the issues that this issue blocks (issue links of type Blocks)
    key_changes: tuple[dt.datetime, ...] = ()      # moves between projects (the key changed)
    resolution_override: tuple[dt.datetime | None] | None = None    # anomaly: (resolved at,) or (None,) = no resolution date
    field_changes: tuple[FieldChange, ...] = ()    # history of the other fields; the current value is the last one (art-metrics)
    iteration: str | None = None                   # value of the Iteration field (FieldIds.iteration)

    @property
    def status(self) -> str:
        return self.changes[-1].to_status if self.changes else self.initial_status

    @property
    def updated(self) -> dt.datetime:
        return self.changes[-1].at if self.changes else self.created

    @property
    def number(self) -> int:
        return int(self.key.rsplit("-", 1)[1])


@dataclass(frozen=True)
class Dataset:
    issues: tuple[Issue, ...]
    as_of: dt.datetime
    catalog: StatusCatalog = field(default_factory=StatusCatalog.from_params)
    fields: FieldIds = field(default_factory=FieldIds)
    sheets: tuple[ParamSheet, ...] | None = None          # a scenario's own parameter sheets (None = params/*.md)
    workflow_names: dict[str, str] = field(default_factory=dict)    # workflow of the sheets -> its name in Jira
    jira_sheets: tuple[ParamSheet, ...] | None = None     # what Jira itself defines: the sheets Workflows and Transitions IN FULL (statuses with their
                                                          # categories, moves); None = `sheets` (a scenario whose sheets hold exceptions only sets it)

    def __post_init__(self):
        keys = [i.key for i in self.issues]
        ids = [i.id for i in self.issues]
        if len(set(keys)) != len(keys) or len(set(ids)) != len(ids):
            raise ValueError("duplicate issue key or id")

    def by_key_or_id(self, ref: str) -> Issue | None:
        for issue in self.issues:
            if ref in (issue.key, issue.id):
                return issue
        return None

    def projects(self) -> list[str]:
        return sorted({i.project for i in self.issues})

    def resolution(self, issue: Issue) -> tuple[str, dt.datetime] | None:
        """(resolution name, resolved at) when the issue sits in an end or removed status; else None."""
        if issue.resolution_override is not None:
            at = issue.resolution_override[0]
            return None if at is None else ("Done", at)
        status = issue.status
        category = self.catalog.categories.get((issue.workflow, status))
        if category not in ("Done", "Removed"):
            return None
        return ("Done" if category == "Done" else "Won't Do", issue.updated)


@dataclass(frozen=True)
class Scenario:
    """A named case of the fake Jira (mockjira/scenarios.py): its issues, and what a client would type in the workbook for it
    (the PIs; the parameter sheets are in dataset.sheets)."""
    name: str
    dataset: Dataset
    pis: tuple                         # flow.model.Iteration, in order
    iterations: tuple                  # flow.model.Iteration, in order: the calendar the data of the scenario is laid on (no sheet)
    port: int = 8099                   # the port of its own fake Jira instance (the generic one keeps 8099)


def issue(key: str, *, moves: tuple[tuple[str, str], ...] = (), created: str = "2026-10-01T09:00",
          type: str = "Story", project: str | None = None, **fields) -> Issue:
    """Hand-written case: moves = (("2026-10-02T10:00", "En analyse"), ...), each a move to that status.

    The id is 10000 + the key number: pass id=... when several projects share the same numbers.
    """
    number = int(key.rsplit("-", 1)[1])
    changes = []
    previous = fields.pop("initial_status", "Nouveau")
    initial = previous
    for n, (at, status) in enumerate(moves, start=1):
        changes.append(Change(id=f"{number}{n:03d}", at=dt.datetime.fromisoformat(at), from_status=previous,
                              to_status=status))
        previous = status
    return Issue(
        key=key, id=fields.pop("id", str(10000 + number)), project=project or key.rsplit("-", 1)[0], type=type,
        work_type=fields.pop("work_type", "Autre"), summary=fields.pop("summary", f"Summary of {key}"),
        created=dt.datetime.fromisoformat(created), changes=tuple(changes), initial_status=initial,
        workflow=fields.pop("workflow", "Feature" if type == "Feature" else "Team"), **fields)
