# The Python path: extract and compute

Part of CLAUDE.md (section Architecture), moved here on 2026-11-29 to keep CLAUDE.md short: read this note before changing one of its subjects. The text is the one CLAUDE.md held; keep it up to date as CLAUDE.md was.

- **`run.ps1 compute` (step F, AL 2026-11-22: dev PC, fake data only).** `standalone/recompute.py` reads back what the extraction left in a filled
  workbook (a saved .xlsm whose button 1 ran, or the .xlsx of `extract`): Issues, Changelog (status and PI changes by `Config.PIField`, a date that cannot be
  read left out), IssueLinks and the four Jira sheets; NEVER a derived sheet (StatusIntervals, StatusRules: the rules are made again from the catalog, the
  current categories and the Jira flags under the exceptions of Workflows, so a correction takes effect). Dates come back from serials to the second, ids
  stored as numbers as their digits. `__main__.finish` is shared by `run` (extract) and `compute`; compute checks only `COMPUTE_PARAMETERS` (= modActions,
  a test reads it), never the connection. Oracle without Excel (`tests/unit/test_compute.py`): extract then compute gives the same sheets but Run and
  Errors (generated data and art-metrics), a Workflows corrected in the xlsx = a fresh extraction with it, no request reaches the fake Jira.
  **`compute --check`** (an .xlsm saved by Excel only: an .xlsx of extract holds Python's own values, argparse refuses it): `standalone/check.py`
  joins each result table of the workbook and of the computed xlsx on its keys (`TABLE_KEYS`; a table ends at its first row with no key, the
  parameters in force sit under Reconciliation), compares the columns both hold (numbers within 1e-5, a date half a second; TRUE is no 1), the
  MetricItems lists as sets of rows (texts of 6 digits; the rows left on one side are then paired within 1e-5: 8.203125 read 8.20313 and
  8.20312, a false J2D-FLOW-012 of the manual test, 2026-12-08), writes `<out>.check.html` and `INFO check | n tables, n cells, n differ, n rows on one side only`, a
  `WARN J2D-FLOW-012` when something differs; DailyLoad is not compared (the Python path stops at AsOf). The Excel step "compute --check sur une
  copie enregistrée" (SaveCopyAs, then in process) found 0 of 29 941 cells different on the generated data with anomalies, 0 of 7 028 on art-metrics
  (20 tables, StatusRules of RefreshRules and StatusIntervals included). Every table of `formulas.TABLES` and StatusRules is in `check.TABLE_KEYS` or
  `NOT_COMPARED` with its reason (a test): a new table needs its keys there. A sheet missing on one side is not OK (J2D-FLOW-012).
- **Python path without VBA (`standalone/`, `run.ps1 extract`).** A second consumer of the flow reference: it reads
  the parameter sheets of the filled workbook as a zip (`xlsx_read`, by header name, shape rules shared with
  params/*.md through `params.model.shape_problems`, Config rules of the VBA in `params_book`), calls Jira with the
  WinHTTP COM object (`http_winhttp`: same proxy, Windows auth and retry rules as `modHttp`; body read from
  ResponseBody as UTF-8; injectable sleep) after `proxy.py` (ctypes port of `modProxy`), maps the JSON like
  `modExtract`/`modFlow` (`mapping`, oracle: `test_mapping` against `flow_adapter`), computes with `flow/`
  (`results`, same column names as `formulas.TABLES`), draws the 8 charts as SVG (`charts_svg`) and writes values +
  pictures with zipfile (`xlsx_write`: SVG with a blank PNG fallback, Excel 365 shows msoGraphic). Keep it in step
  with the VBA when an extraction rule changes. Its log (`logs\python.log` next to the workbook, as the VBA log) is complete on
  purpose (AL's choice): status, call, Jira's message, tracebacks; never the token nor the Authorization header
  (`Scrubbed` formatter; `test_extract_main` checks).
