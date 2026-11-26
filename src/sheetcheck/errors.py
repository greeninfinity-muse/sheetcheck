"""Detection of spreadsheet error values.

LibreOffice and Excel both surface a failed formula as a short string in
the cell value, e.g. ``#DIV/0!`` or ``Err:502``. openpyxl returns those
strings when a workbook is loaded with ``data_only=True``.
"""

import re

#: Error strings produced by Excel / LibreOffice for failed formulas.
ERROR_STRINGS = {
    "#DIV/0!",
    "#VALUE!",
    "#REF!",
    "#NAME?",
    "#N/A",
    "#NUM!",
    "#NULL!",
    "#GETTING_DATA",
}

#: ``Err:502`` style LibreOffice error codes.
_ERROR_CODE_RE = re.compile(r"^Err:\d+$")

#: ``#DIV/0!`` style error strings (covers the set above plus any
#: future ``#FOO!`` spelling, while excluding ordinary text).
_ERROR_STRING_RE = re.compile(r"^#[A-Z0-9]+[?!]$")


def is_error_value(value) -> bool:
    """Return True if *value* is a spreadsheet formula error."""
    if not isinstance(value, str):
        return False
    if value in ERROR_STRINGS:
        return True
    if _ERROR_CODE_RE.match(value):
        return True
    # Fall back to the generic shape so unusual errors (e.g. "#SPILL!")
    # are still caught, but only when the string is short — a long
    # sentence starting with "#" is user text, not an error.
    return bool(_ERROR_STRING_RE.match(value)) and len(value) <= 12
