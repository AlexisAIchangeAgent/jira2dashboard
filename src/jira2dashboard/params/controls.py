"""The controls of the parameter sheets (AL, 2026-11-29: fewer typing mistakes in Config_from_user). Pure: params/write.write_controls puts them
in the workbook at the build, the tests read this spec.

- A yes/no parameter gets a check box in its cell (Excel for Microsoft 365: Range.CellControl.SetCheckbox): the cell holds TRUE or FALSE, which
  the readers already take (modParams.IsYes reads "Vrai" too, params_book.text a boolean). A writer of such a cell writes a boolean, never "Yes":
  a text hides the box.
- A parameter with a closed list gets a drop-down list (data validation).
- AsOf gets a date validation (2000 to 2099, empty allowed: AsOf empty = the clock of Jira) and three arrows (Form spinners) that move it by a
  year, a day or an hour (modActions.SpinAsOfYear / Day / Hour). A spinner holds at most 30 000 and a date of 2026 is about 46 350: it cannot be
  linked to the cell, so each one has no linked cell, its macro reads how far it moved from SPIN_MIDDLE and puts it back there.
- The Start and End of the sheet PIs get the same date validation (at the typing; a wrong date pasted in only leaves its PI out), the ISO
  format DATE_FORMAT (AL, 2026-12-08: a date written by a macro or pasted showed its serial, 46174, in a General cell) and a hint shown when
  the cell is selected (DATE_HINTS: Excel for Windows has no date picker in a cell).
- The Role of the sheet IssueTypes gets a drop-down list Feature, Team, Sub-task (AL, 2026-12-07: a menu of the roles of the types of Jira).
"""
from jira2dashboard.params.model import ROLES

CHECKBOXES = ("ProxyWindowsAuth", "IsUserProjectAdmin", "OpenLogOnError")
LISTS = {"FlowLoadMode": ("A", "B"), "PredictabilityMode": ("A", "B"), "LogLevel": ("Steps", "Errors")}
DATE_PARAMETER = "AsOf"
DATE_COLUMNS = {"PIs": ("Start", "End")}
DATE_FORMAT = "yyyy-mm-dd"                             # ISO 8601, the date only (English codes: written with com.put_en_us)
DATE_HINTS = {                                         # (title, message) of the input message: at most 32 and 255 characters (Excel)
    "Start": ("Start of the PI", "The first day of the PI (included). Type it as yyyy-mm-dd, such as 2026-10-05."),
    "End": ("End of the PI", "The day the next PI starts (excluded). Type it as yyyy-mm-dd, such as 2027-02-08."),
}
COLUMN_LISTS = {("IssueTypes", "Role"): ROLES}
VALIDATED_ROWS = 500                                   # rows 2 to 500 of PIs and IssueTypes
FIRST_DAY, AFTER_LAST_DAY = 36526, 73051               # 2000-01-01 and 2100-01-01 as Excel serials: whole numbers (a validation formula is read
                                                       # in the language of Excel: "73050.99999" is refused on a French PC)
SPIN_MIDDLE, SPIN_MAX = 15000, 30000
SPINNERS = (("spinAsOfYear", "modActions.SpinAsOfYear", "year"),
            ("spinAsOfDay", "modActions.SpinAsOfDay", "day"),
            ("spinAsOfHour", "modActions.SpinAsOfHour", "hour"))
SPIN_LABEL = "< year | day | hour (UTC)"              # written right of the arrows (a column with no header: no reader sees it)
YES = ("yes", "oui", "true", "vrai", "1")


def checkbox_value(value) -> bool:
    """The value of a check box from the text of params/config.md or of a CSV: Yes / True / 1 (and the French words) is checked."""
    if isinstance(value, bool):
        return value
    return str(value or "").strip().lower() in YES


def validation_list(values: tuple[str, ...], separator: str) -> str:
    """The Formula1 of a list validation: Excel reads it with the list separator of its language (";" on a French PC, "," in English)."""
    return separator.join(values)
