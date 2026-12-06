"""Deterministic volume data for the fake Jira: a Program project (features) and team projects (stories, tasks,
bugs, sub-tasks), with status histories that follow the transitions of params/transitions.md.

Same seed, same dataset. The histories include the cases the flow metrics must handle: a step back, a detour
through Dépriorisé then Nouveau (the flow time restarts), a cancellation, issues still open.
"""
import datetime as dt
import random
from collections import defaultdict

import dataclasses

from jira2dashboard.mockjira.dataset import Change, Dataset, FieldIds, Issue, Sprint, StatusCatalog
from jira2dashboard.params.model import ParamSheet, load_all

AS_OF = dt.datetime(2026, 11, 3, 18, 0)       # the reference date of the generated data (Config AsOf)
SINCE = dt.datetime(2026, 6, 1)               # the first issue is created after this date
PIS = ("PI#01-2026", "PI#02-2026")             # the PI field of an issue: one of them, or none
DEFAULT_PROJECTS = ("PRG", "TA", "TB")      # the first project holds the features, the others the work of the teams
# the projects of the fake Jira of the scenarios and of the manual test: the anonymised keys of the old extraction script, the first one holds the
# Features (AL, 2026-12-06: the workbook has no sheet Projects any more, its Filter names them)
FAKE_PROJECTS = ("TTT", "AAA", "EEE", "FFFF", "TTTT", "SSSS", "SSS", "TETET", "CCCC")
AUTHORS = (("Ann Martin", "acc-ann"), ("Bob Durand", "acc-bob"), ("Chloe Petit", "acc-chloe"),
           ("Dan Roux", "acc-dan"), ("Eva Blanc", "acc-eva"))
P_STEP_BACK, P_DETOUR, P_CANCEL_AT_DETOUR = 0.12, 0.06, 0.3


class _Workflow:
    """The moves of one workflow, read from the parameter sheets. The sheets carry no kind of move: the ROW order of Workflows is the
    normal flow (the chain runs from the first row to the IsEnd status), a move to the next status of the chain is forward, to an
    earlier one is back; from the free status, a move to a Removed status is the exit, to a Backlog status the restart."""

    def __init__(self, name: str, sheets: dict[str, ParamSheet]):
        rows = [r for r in sheets["Workflows"].rows if r[0] == name]
        category = {r[1]: r[2] for r in rows}
        self.start = next(r[1] for r in rows if r[2] == "Active")          # the first status in progress: where the flow starts
        self.end = next(r[1] for r in rows if r[3] == 1)
        self.free = next(r[1] for r in rows if r[4] == 1)
        self.first = rows[0][1]
        self.chain = [r[1] for r in rows][: [r[1] for r in rows].index(self.end) + 1]
        self.forward: dict[str, str] = {}
        self.back: dict[str, list[str]] = defaultdict(list)
        self.exit_to: str | None = None
        self.restart_at: str | None = None
        for wf, source, target in sheets["Transitions"].rows:
            if wf != name:
                continue
            if source in self.chain and target in self.chain:
                if self.chain.index(target) == self.chain.index(source) + 1:
                    self.forward[source] = target
                elif self.chain.index(target) < self.chain.index(source):
                    self.back[source].append(target)
            elif source == self.free and category.get(target) == "Removed":
                self.exit_to = target
            elif source == self.free and category.get(target) == "Backlog":
                self.restart_at = target


def _walk(rng: random.Random, wf: _Workflow, created: dt.datetime, as_of: dt.datetime) -> list[tuple[dt.datetime, str]]:
    """The moves (time, status entered) of one issue, never after `as_of`."""
    stop_at = rng.choice(wf.chain[: wf.chain.index(wf.end) + 1] + [wf.end] * 2)
    status, now, moves = wf.first, created, []

    def go(target: str) -> bool:
        nonlocal status, now
        now = now + dt.timedelta(days=rng.uniform(0.2, 9.0))
        if now > as_of:
            return False
        moves.append((now.replace(microsecond=0), target))
        status = target
        return True

    while status != stop_at:
        roll = rng.random()
        if roll < P_STEP_BACK and wf.back.get(status):
            if not go(rng.choice(wf.back[status])):
                break
        elif roll < P_STEP_BACK + P_DETOUR:                     # Dépriorisé is reachable from any status
            if not go(wf.free):
                break
            if rng.random() < P_CANCEL_AT_DETOUR:
                go(wf.exit_to)
                break
            if not go(wf.restart_at):                           # back to Nouveau: the flow time restarts
                break
        elif not go(wf.forward[status]):
            break
    return moves


def _new_issue(rng, key, issue_id, project, type_, work_type, workflow_name, wf, created, as_of, parent):
    moves = _walk(rng, wf, created, as_of)
    changes, previous = [], wf.first
    for n, (at, status) in enumerate(moves, start=1):
        who, who_id = rng.choice(AUTHORS)
        changes.append(Change(id=f"{issue_id}{n:03d}", at=at, from_status=previous, to_status=status,
                              author=who, author_id=who_id))
        previous = status
    return Issue(
        key=key, id=str(issue_id), project=project, type=type_, work_type=work_type,
        summary=f"{type_} {key}", created=created.replace(microsecond=0), changes=tuple(changes),
        initial_status=wf.first, workflow=workflow_name, parent=parent,
        priority=rng.choice(("Low", "Medium", "High")), assignee=rng.choice(AUTHORS)[0],
        labels=tuple(rng.sample(("api", "ui", "data", "ops"), rng.randint(0, 2))),
        story_points=rng.choice((1, 2, 3, 5, 8)) if type_ in ("Story", "Task") else None,
        business_value=rng.randint(1, 100) if type_ == "Feature" else None,
        pi=rng.choice(PIS + (None,)),
        due=None)


SPRINT_DAYS = 14
FIRST_SPRINT = dt.datetime(2026, 6, 1)


def _sprint(number: int, as_of: dt.datetime) -> Sprint:
    start = FIRST_SPRINT + dt.timedelta(days=SPRINT_DAYS * (number - 1))
    end = start + dt.timedelta(days=SPRINT_DAYS)
    state = "closed" if end <= as_of else "active" if start <= as_of else "future"
    return Sprint(number, f"Sprint {number}", state, start, end)


def _decorate(issues: list[Issue], seed: int, as_of: dt.datetime, teams: dict[str, str]) -> list[Issue]:
    """Team, sprints, target dates, fix versions and "blocks" links, from a second random stream so that the status
    histories of a seed stay what they were. Most issues are clean; a share has gaps (no team, no sprint, ...)."""
    rng = random.Random(seed + 7919)
    backlog = random.Random(seed + 104729)                  # a stream of its own: the draws above and below stay what they were
    keys_by_project: dict[str, list[str]] = defaultdict(list)
    out: list[Issue] = []
    for item in issues:
        is_feature = item.type == "Feature"
        if is_feature:                                      # a Feature sits in the backlog before the PIs start (PI planning),
            item = dataclasses.replace(item, created=item.created - dt.timedelta(days=backlog.randint(30, 60)))   # so it is
            # engaged at the start of its PI: Feature Predictability counts what was engaged then
        sprints: tuple[Sprint, ...] = ()
        if not is_feature and rng.random() < 0.8:
            first = int((item.created - FIRST_SPRINT).days // SPRINT_DAYS) + 1
            sprints = tuple(_sprint(max(first, 1) + n, as_of) for n in range(rng.choice((1, 1, 1, 2, 3))))
        target_start = target_end = None
        if is_feature and rng.random() < 0.75:
            target_start = (item.created + dt.timedelta(days=rng.randint(0, 20))).date()
            target_end = target_start + dt.timedelta(days=rng.randint(30, 90))
        blocks: tuple[str, ...] = ()
        if item.type in ("Story", "Task") and keys_by_project[item.project] and rng.random() < 0.08:
            blocks = (rng.choice(keys_by_project[item.project]),)
        out.append(dataclasses.replace(
            item, team=teams.get(item.project) if rng.random() < 0.85 else None, sprints=sprints,
            target_start=target_start, target_end=target_end, blocks=blocks,
            fix_versions=("R1",) if is_feature and rng.random() < 0.5 else ()))
        if item.type in ("Story", "Task"):
            keys_by_project[item.project].append(item.key)
    return out


def generate(seed: int = 1, issues: int = 1200, as_of: dt.datetime = AS_OF,
             since: dt.datetime = SINCE, sheets: list[ParamSheet] | None = None,
             projects: tuple[str, ...] = DEFAULT_PROJECTS, fields: FieldIds | None = None) -> Dataset:
    """`issues` issues: about 10 % features in the first project (Program, Feature workflow), the rest in the
    other projects (teams, Team workflow). `fields` sets the ids of the custom fields (story points, ...)."""
    if len(projects) < 2:
        raise ValueError("need a Program project and at least one team project")
    program, teams = projects[0], projects[1:]
    rng = random.Random(seed)
    sheets_by_name = {s.name: s for s in (sheets or load_all())}
    workflows = {name: _Workflow(name, sheets_by_name) for name in ("Team", "Feature")}
    span = (as_of - since - dt.timedelta(days=1)).total_seconds()
    created_at = sorted(since + dt.timedelta(seconds=rng.uniform(0, span)) for _ in range(issues))
    counters: dict[str, int] = defaultdict(int)
    features: list[str] = []
    stories: dict[str, list[str]] = defaultdict(list)
    result: list[Issue] = []
    for n, created in enumerate(created_at, start=1):
        roll = rng.random()
        if roll < 0.10 or n == 1:
            project, type_, work_type, wf_name = program, "Feature", rng.choice(("Feature", "Enabler")), "Feature"
        else:
            project = rng.choice(teams)
            type_, work_type = rng.choices(
                (("Story", "Feature"), ("Story", "Enabler"), ("Task", "Autre"), ("Bug", "Defect"), ("Sub-task", "Autre")),
                weights=(40, 15, 20, 10, 15))[0]
            wf_name = "Team"
        if type_ == "Sub-task" and not stories[project]:
            type_, work_type = "Task", "Autre"
        if work_type == "Defect" and n % 2:
            work_type = "defect"            # Jira's case: Flow Distribution ignores it (model.work_type_bucket, ItemFlow.WorkTypeBucket)
        elif type_ == "Task" and n % 7 == 0:
            work_type = None                # no work type: Unmapped
        counters[project] += 1
        key = f"{project}-{counters[project]}"
        parent = None
        if type_ == "Story" and features and rng.random() < 0.85:
            parent = rng.choice(features)
        elif type_ == "Sub-task":
            parent = rng.choice(stories[project])
        item = _new_issue(rng, key, 10000 + n, project, type_, work_type, wf_name, workflows[wf_name], created,
                          as_of, parent)
        result.append(item)
        if type_ == "Feature":
            features.append(key)
        elif type_ == "Story":
            stories[project].append(key)
    return Dataset(tuple(_decorate(result, seed, as_of, {team: team for team in teams})), as_of,
                   StatusCatalog.from_params(list(sheets_by_name.values())), fields or FieldIds())


def project_keys() -> tuple[str, ...]:
    """The projects of the fake Jira (FAKE_PROJECTS), the one of the Features first: what the Filter of a filled workbook names."""
    return FAKE_PROJECTS


def filter_of(projects) -> str:
    """The Filter of Config that reads these projects: project in (TTT, AAA, ...)."""
    return f"project in ({', '.join(projects)})"
