"""Validation of cell values, shared inside the package."""

from __future__ import annotations

import datetime
import math
from decimal import Decimal
from typing import Final

from openpyxl.cell.cell import (
    Cell,
    get_type,
)
from openpyxl.utils.exceptions import IllegalCharacterError
from openpyxl.workbook import Workbook
from openpyxl.worksheet.worksheet import Worksheet


# openpyxl checks a value only when it is assigned to a cell. Trial
# cells belong to this private sheet but are never added to it.
_TRIAL_SHEET: Final[Worksheet] = Workbook().active


def check_cell_value(value: object) -> None:
    """
    Check that a value can be stored in a cell.

    Args:
        value: The value to check.

    Raises:
        TypeError: If openpyxl does not support the type of the value.
        ValueError: If a string holds an illegal character, if a number
            is NaN or infinity, or if a time has a time zone.
    """
    if value is not None and get_type(type(value), value) is None:
        raise TypeError(f"a cell cannot store a {type(value).__name__}")
    # openpyxl accepts NaN and infinity, but they are empty after the
    # file is saved and loaded again.
    if (isinstance(value, float) and not math.isfinite(value)) or (
        isinstance(value, Decimal) and not value.is_finite()
    ):
        raise ValueError(f"a cell cannot store {value!r}")
    # openpyxl accepts a time zone but then fails to save the workbook.
    if (
        isinstance(value, (datetime.datetime, datetime.time))
        and value.tzinfo is not None
    ):
        raise ValueError(f"a cell cannot store a time zone: {value!r}")
    try:
        Cell(_TRIAL_SHEET).value = value
    except IllegalCharacterError as error:
        # This openpyxl error is not a subclass of ValueError.
        raise ValueError(str(error)) from error
