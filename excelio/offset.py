"""Relative movement between cells in a worksheet."""

from __future__ import annotations

import re
from dataclasses import dataclass
from enum import Enum
from typing import (
    Final,
    overload,
)


# re.ASCII keeps \s from matching Unicode spaces such as U+3000.
_TERM_PATTERN: Final[re.Pattern[str]] = re.compile(
    r"\s*(?P<axis>row|col)\s*=\s*(?P<amount>-?[0-9]+)\s*",
    re.ASCII,
)


class _Missing(Enum):
    """Marker type for an argument that was not passed."""

    TOKEN = 0


# A dedicated default tells an omitted argument apart from None.
_MISSING: Final = _Missing.TOKEN


@dataclass(frozen=True, init=False)
class Offset:
    """
    An immutable movement measured in rows and columns.

    Positive values move down (rows) or right (columns). Negative values
    move up or left.

    An ``Offset`` can be created from integers, from a string, or
    from another ``Offset``. Integers must be passed by keyword. A
    string or an ``Offset`` is passed as the only positional argument.

    The string form is a comma-separated list of terms. Each term is
    an axis (``row`` or ``col``), an equals sign, and an integer that
    may start with a minus sign. The integer is a relative movement,
    not a position. An omitted axis is 0, and each axis may appear at
    most once. ASCII whitespace is allowed around every part, but not
    between the minus sign and the digits.

    Examples:
        >>> Offset()
        Offset(row=0, col=0)
        >>> Offset(row=1, col=-2)
        Offset(row=1, col=-2)
        >>> Offset("col=-15, row=1")
        Offset(row=1, col=-15)
        >>> Offset(Offset(row=1))
        Offset(row=1, col=0)

    Attributes:
        row: Number of rows to move.
        col: Number of columns to move.
    """

    row: int
    col: int

    @overload
    def __init__(self, *, row: int = 0, col: int = 0) -> None: ...

    @overload
    def __init__(self, source: str | Offset, /) -> None: ...

    def __init__(
        self,
        *sources: str | Offset,
        row: int | _Missing = _MISSING,
        col: int | _Missing = _MISSING,
    ) -> None:
        """
        Initialize an offset.

        Args:
            *sources: At most one string or ``Offset`` that describes
                both axes. Cannot be combined with ``row`` or ``col``.
            row: Number of rows to move. Defaults to 0.
            col: Number of columns to move. Defaults to 0.

        Raises:
            TypeError: If an argument has an unsupported type, if more
                than one positional argument is given, or if a
                positional argument is combined with ``row`` or ``col``.
            ValueError: If the string is not a valid offset.
        """
        if sources:
            if len(sources) > 1:
                raise TypeError(
                    "at most one positional argument is allowed; "
                    "pass integers as row= and col="
                )
            if row is not _MISSING or col is not _MISSING:
                raise TypeError(
                    "row and col cannot be combined with a positional argument"
                )
            source = sources[0]
            if isinstance(source, str):
                row_value, col_value = self._parse(source)
            elif isinstance(source, Offset):
                row_value, col_value = source.row, source.col
            else:
                raise TypeError(
                    "the positional argument must be a str or an Offset, "
                    f"not {type(source).__name__}; "
                    "pass integers as row= and col="
                )
        else:
            row_value = 0 if row is _MISSING else self._require_int("row", row)
            col_value = 0 if col is _MISSING else self._require_int("col", col)

        # The dataclass is frozen, so normal assignment is blocked.
        object.__setattr__(self, "row", row_value)
        object.__setattr__(self, "col", col_value)

    def __add__(self, other: Offset) -> Offset:
        """Return the sum of two offsets."""
        if not isinstance(other, Offset):
            return NotImplemented
        return Offset(row=self.row + other.row, col=self.col + other.col)

    def __sub__(self, other: Offset) -> Offset:
        """Return the difference between two offsets."""
        if not isinstance(other, Offset):
            return NotImplemented
        return Offset(row=self.row - other.row, col=self.col - other.col)

    def __mul__(self, factor: int) -> Offset:
        """
        Return this offset scaled by an integer.

        Args:
            factor: An integer to multiply both axes by.

        Returns:
            The scaled offset.
        """
        if isinstance(factor, bool) or not isinstance(factor, int):
            return NotImplemented
        return Offset(row=self.row * factor, col=self.col * factor)

    def __rmul__(self, factor: int) -> Offset:
        """Support ``factor * offset``."""
        return self.__mul__(factor)

    @staticmethod
    def _parse(text: str) -> tuple[int, int]:
        """Parse the string form into a ``(row, col)`` pair."""
        amounts: dict[str, int] = {}
        for term in text.split(","):
            match = _TERM_PATTERN.fullmatch(term)
            if match is None:
                raise ValueError(f"invalid offset string: {text!r}")

            axis = match["axis"]
            if axis in amounts:
                raise ValueError(
                    f"axis {axis!r} appears more than once: {text!r}"
                )

            amounts[axis] = int(match["amount"])

        return amounts.get("row", 0), amounts.get("col", 0)

    @staticmethod
    def _require_int(name: str, value: object) -> int:
        """Return ``value`` if it is an int, else raise TypeError."""
        # bool is a subclass of int, but it is not a valid distance.
        if isinstance(value, bool) or not isinstance(value, int):
            raise TypeError(
                f"{name} must be an int, not {type(value).__name__}"
            )
        return value
