"""Write the parameter sheets into a workbook, and their controls (needs Excel)."""
import math

from jira2dashboard import sheet_names as S
from jira2dashboard.excel import com as R
from jira2dashboard.params import controls as C
from jira2dashboard.params.model import ParamSheet

XL_LIST_SEPARATOR = 5                                  # Application.International: the list separator of the language of Excel
XL_VALIDATE_LIST, XL_VALIDATE_DATE, XL_VALID_ALERT_STOP, XL_BETWEEN = 3, 4, 1, 1
XL_SPINNER = 9


# The PIs are typed at the client: an Example column (D, next to PI | Start | End) shows the form of each
# value. The readers (VBA ReadTable, standalone params_book) find columns by name and skip a row with no first cell,
# so these notes are never read as data.
EXAMPLES = {
    "PIs": ("PI: PI#01-2026 (the value of the PI field of Jira)",
            "Start: 2026-10-05 (a date, included)",
            "End: 2027-02-08 (a date, excluded: the day the next PI starts)"),
}


def write_params(wb, sheets: list[ParamSheet]) -> None:
    """One worksheet per parameter sheet, added after the last one: header row, then the rows."""
    for sheet in sheets:
        ws = R.add_sheet_after_last(wb, sheet.name)
        R.write_block(ws, 1, 1, [list(sheet.header)] + [list(row) for row in sheet.rows])
        if sheet.name in EXAMPLES:
            width = len(sheet.header) + 1
            R.write_block(ws, 1, width, [["Example"]] + [[text] for text in EXAMPLES[sheet.name]])
        del ws


def _validation(cell, kind: int, first: str, second: str | None, message: str) -> None:
    """A data validation that stops a wrong value typed by hand (a value written by a macro or pasted is not checked); empty is allowed."""
    cell.Validation.Delete()
    if second is None:
        cell.Validation.Add(kind, XL_VALID_ALERT_STOP, XL_BETWEEN, first)
    else:
        cell.Validation.Add(kind, XL_VALID_ALERT_STOP, XL_BETWEEN, first, second)
    cell.Validation.IgnoreBlank = True
    cell.Validation.ErrorTitle = "jira2dashboard"
    cell.Validation.ErrorMessage = message


def _headers(ws) -> list[str]:
    last = ws.Cells(1, ws.Columns.Count).End(-4159).Column           # xlToLeft
    return [str(ws.Cells(1, c).Value or "").strip() for c in range(1, last + 1)]


def write_controls(wb) -> None:
    """The controls of params/controls.py on the parameter sheets of the delivered workbook (AL, 2026-11-29): a check box in the cell of each
    yes/no parameter, a drop-down list for the closed lists, a date validation and three arrows for AsOf, a date validation on the Start and
    End of PIs. The rows are found by their parameter name and the columns by their header, as the readers find them."""
    separator = wb.Application.International[XL_LIST_SEPARATOR - 1]
    ws = wb.Worksheets(S.of("Config"))
    headers = _headers(ws)
    value = headers.index("Value") + 1
    last = ws.Cells(ws.Rows.Count, 1).End(-4162).Row                   # xlUp
    rows = {str(ws.Cells(r, 1).Value or "").strip(): r for r in range(2, last + 1)}
    for name in C.CHECKBOXES:
        cell = ws.Cells(rows[name], value)
        cell.Value = C.checkbox_value(cell.Value)
        try:
            cell.CellControl.SetCheckbox()
        except Exception:                                              # noqa: BLE001 - an Excel without check boxes in cells: TRUE / FALSE stays
            pass
    for name, values in C.LISTS.items():
        _validation(ws.Cells(rows[name], value), XL_VALIDATE_LIST, C.validation_list(values, separator), None,
                    f"{name}: {' or '.join(values)}.")
    row = rows[C.DATE_PARAMETER]
    _validation(ws.Cells(row, value), XL_VALIDATE_DATE, str(C.FIRST_DAY), str(C.AFTER_LAST_DAY),
                "AsOf: a UTC date and time from 2000 to 2099, such as 2026-11-03 18:00. Empty = the clock of Jira at 1. Extract from Jira.")
    anchor = ws.Cells(row, len(headers) + 1)                          # right of the table: a column with no header, no reader sees it
    left, top = math.ceil(anchor.Left), math.ceil(anchor.Top)          # Excel rounds a form control down to a whole point (com.add_macro_button)
    for n, (shape_name, macro, _unit) in enumerate(C.SPINNERS):
        spinner = ws.Shapes.AddFormControl(XL_SPINNER, left + 16 * n, top, 14, max(anchor.Height, 15))
        spinner.Name = shape_name
        spinner.ControlFormat.Min = 0
        spinner.ControlFormat.Max = C.SPIN_MAX
        spinner.ControlFormat.SmallChange = 1
        spinner.ControlFormat.Value = C.SPIN_MIDDLE
        spinner.OnAction = macro
    ws.Cells(row, len(headers) + 2).Value = R.as_cell(C.SPIN_LABEL)
    for sheet, columns in C.DATE_COLUMNS.items():
        dated = wb.Worksheets(S.of(sheet))
        names = _headers(dated)
        for column in columns:
            c = names.index(column) + 1
            cells = dated.Range(dated.Cells(2, c), dated.Cells(C.VALIDATED_ROWS, c))
            _validation(cells, XL_VALIDATE_DATE, str(C.FIRST_DAY), str(C.AFTER_LAST_DAY), f"{column}: a date from 2000 to 2099, such as 2026-10-05.")
            cells.Validation.InputTitle, cells.Validation.InputMessage = C.DATE_HINTS[column]     # shown when the cell is selected
            cells.Validation.ShowInput = True
            R.put_en_us(cells, "NumberFormat", C.DATE_FORMAT)         # 2026-06-01, not the serial 46174 (AL, 2026-12-08)
    for (sheet, column), values in C.COLUMN_LISTS.items():
        listed = wb.Worksheets(S.of(sheet))
        c = _headers(listed).index(column) + 1
        _validation(listed.Range(listed.Cells(2, c), listed.Cells(C.VALIDATED_ROWS, c)), XL_VALIDATE_LIST, C.validation_list(values, separator),
                    None, f"{column}: {', '.join(values)}.")
