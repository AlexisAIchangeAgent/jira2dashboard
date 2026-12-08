"""The controls of the parameter sheets (AL, 2026-11-29): check boxes, drop-down lists, the arrows of AsOf, the date validations."""
import re
from pathlib import Path

import pytest

from jira2dashboard.params import controls as C
from jira2dashboard.params.model import CONFIG_PARAMETERS, load_all

VBA = Path(__file__).parents[2] / "vba"


def config():
    sheet = next(s for s in load_all() if s.name == "Config")
    return {row[0]: row[1] for row in sheet.rows}


def test_every_control_names_a_parameter_of_config():
    named = (*C.CHECKBOXES, *C.LISTS, C.DATE_PARAMETER)
    assert set(named) <= set(CONFIG_PARAMETERS) and len(named) == len(set(named))


def test_the_delivered_values_fit_their_control():
    values = config()
    assert {name: values[name] for name in C.LISTS if values[name] not in C.LISTS[name]} == {}
    assert {name: C.checkbox_value(values[name]) for name in C.CHECKBOXES} == {
        "ProxyWindowsAuth": True, "IsUserProjectAdmin": True, "OpenLogOnError": True}
    assert not values[C.DATE_PARAMETER]                    # AsOf empty: the clock of Jira


@pytest.mark.parametrize("value, checked", [("Yes", True), ("True", True), (" oui ", True), ("Vrai", True), ("1", True), (True, True),
                                            ("No", False), ("False", False), ("", False), (None, False), ("Maybe", False), (False, False)])
def test_a_text_of_yes_or_no_becomes_a_box(value, checked):
    assert C.checkbox_value(value) is checked


def test_a_list_is_written_with_the_separator_of_the_language_of_excel():
    assert C.validation_list(("A", "B"), ";") == "A;B" and C.validation_list(("Steps", "Errors"), ",") == "Steps,Errors"


def test_the_dates_run_from_2000_to_2099_as_whole_serials():
    import datetime as dt
    base = dt.date(1899, 12, 30)
    assert (base + dt.timedelta(C.FIRST_DAY), base + dt.timedelta(C.AFTER_LAST_DAY)) == (dt.date(2000, 1, 1), dt.date(2100, 1, 1))
    assert 0 < C.SPIN_MIDDLE < C.SPIN_MAX <= 30000         # the most a Form spinner holds


def test_each_date_column_has_an_iso_format_and_a_hint_that_fits_excel():
    """AL, 2026-12-08: Start and End of PIs show 2026-06-01, not 46174, and the cell says what to type (Excel: a title of 32 characters at
    most, a message of 255)."""
    assert C.DATE_FORMAT == "yyyy-mm-dd"
    for columns in C.DATE_COLUMNS.values():
        for column in columns:
            title, message = C.DATE_HINTS[column]
            assert 0 < len(title) <= 32 and 0 < len(message) <= 255 and (title + message).isascii(), column
            assert re.search(r"20\d\d-\d\d-\d\d", message), column


def test_each_arrow_runs_a_public_macro_of_modactions():
    text = (VBA / "modActions.bas").read_text(encoding="utf-8")
    for _name, macro, unit in C.SPINNERS:
        module, sub = macro.split(".")
        assert module == "modActions" and re.search(rf"^Public Sub {sub}\(\)$", text, re.M), sub
        assert f'"{unit}"' in text
    assert [unit for _n, _m, unit in C.SPINNERS] == ["year", "day", "hour"]
    assert f"SPIN_MIDDLE As Long = {C.SPIN_MIDDLE}" in (VBA / "modParams.bas").read_text(encoding="utf-8")
