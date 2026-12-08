# PIs parameters

Rows of the sheet `PIs`: the dates of each Program Increment. Every flow metric is computed per PI and team (AL, 2026-12-06), Feature
Predictability per PI, and the data check DC18 reads them (the sprints of the stories of a feature must fall inside the PI of the feature).
**Empty in the repo**: the calendar is the client's. Type the rows in the workbook, with real dates.
1. Extract from Jira adds the PIs that the Features carry (now or before) and that the sheet lacks (case ignored), without dates, in
yellow with a note: Jira has no PI dates, type Start and End. A row already there never changes.

`PI` is the value of the PI field, any name (for example `PI#01-2026` or `PI#4.1-2024`), one PI per row; the PIs come by `Start`,
those without dates after them in the natural order of their names (PI#3-2024 before PI#10-2026). `Start` is included, `End` is excluded.
Dates are UTC dates (midnight), for example 2026-10-05 and 2027-02-08 (a PI of 18 weeks). Nothing about this sheet ever stops a button: a
PI whose dates cannot be read (no dates, one date only, a text that is no date, a time of day, End not after Start, a name twice) is left
out of the metrics and the status says why (`PIs left out`); with no PI left, every figure per PI is a gap (`No PI with dates`).

| PI | Start | End |
|---|---|---|
