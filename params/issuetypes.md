# IssueTypes parameters

Rows of the sheet `IssueTypes`: the role of each issue type of Jira (AL, 2026-12-07: they replace the Config rows FeatureTypes and SubTaskTypes).
`Role` is one of `Feature`, `Team`, `Sub-task` (a list to choose from in the workbook):
- `Feature`: a ticket of this type is a Feature of the team ART (Feature workflow); 2. Compute the metrics reads the roles again, no new
  extraction needed. The name is the one of Jira, with its accents, for example Fonctionnalité.
- `Team`: a ticket of this type belongs to the team named by its project key (Team workflow).
- `Sub-task`: a sub-task (Team workflow too; data checks "Sub-tasks of a team have parents of different types", "Story points on sub-tasks").

1. Extract from Jira adds the types of the projects of the tickets that the sheet lacks (case ignored), with a role proposed in yellow and
the note "To confirm: proposed from Jira": Sub-task when Jira says it is a sub-task, Feature at the highest level of the hierarchy of Jira
(level 1 or above), Team otherwise. A row already there keeps its role; a type Jira no longer has stays. An empty role is no role (Team).
The rows 2 to 500 are read, the columns by their header. The formulas join the types of a role with commas: a type name holds no comma.

| IssueType | Role |
|---|---|
| Feature | Feature |
| Sub-task | Sub-task |
