"""Cell coordinates in a worksheet."""

from __future__ import annotations

import re
from typing import (
    Final,
    NoReturn,
    Self,
    overload,
)

from openpyxl.utils.cell import (
    coordinate_to_tuple,
    get_column_letter,
)
from openpyxl.xml.constants import (
    MAX_COLUMN,
    MAX_ROW,
)

from .offset import Offset


# openpyxl also accepts "$A$4", "A04", a trailing newline, and
# non-ASCII digits, so the format is checked here first.
_COORDINATE_PATTERN: Final[re.Pattern[str]] = re.compile(
    r"(?P<column>[A-Za-z]{1,3})(?P<row>[1-9][0-9]*)"
)


class Coordinate(str):
    """
    An immutable cell coordinate such as ``A4`` or ``GA29``.

    A ``Coordinate`` is a ``str``, so it can be used wherever openpyxl
    expects a cell address. Column letters are stored in upper case.

    The string must be one to three ASCII letters followed by a row
    number that does not start with 0. Spaces, ``$`` signs, and sheet
    names are not accepted. As in Excel, columns go up to ``XFD``
    and rows go up to 1048576.

    Arithmetic works as follows:

    - ``Coordinate + Offset`` and ``Offset + Coordinate`` give a
      ``Coordinate``.
    - ``Coordinate - Offset`` gives a ``Coordinate``.
    - ``Coordinate - Coordinate`` gives an ``Offset``.

    String concatenation, repetition, and ordering are disabled.
    Equality and hashing are those of ``str``.

    Examples:
        >>> Coordinate("ga29")
        Coordinate('GA29')
        >>> Coordinate("A4") + Offset(row=1, col=2)
        Coordinate('C5')
        >>> Coordinate("C5") - Coordinate("A4")
        Offset(row=1, col=2)
    """

    __slots__ = ()

    def __new__(cls, value: str | Coordinate) -> Self:
        """
        Create a coordinate.

        Args:
            value: A cell address such as ``"A4"``, or a
                ``Coordinate``.

        Returns:
            The new coordinate.

        Raises:
            TypeError: If the value is not a string.
            ValueError: If the string is not a valid coordinate, or if
                it is beyond the last row or column of a worksheet.
        """
        if not isinstance(value, str):
            raise TypeError(
                "value must be a str or a Coordinate, "
                f"not {type(value).__name__}"
            )
        match = _COORDINATE_PATTERN.fullmatch(value)
        if match is None:
            raise ValueError(f"invalid coordinate: {value!r}")
        address = match["column"].upper() + match["row"]
        row, col = coordinate_to_tuple(address)
        if row > MAX_ROW or col > MAX_COLUMN:
            raise ValueError(f"coordinate is out of range: {value!r}")
        return super().__new__(cls, address)

    @property
    def row(self) -> int:
        """The row number, starting at 1."""
        return coordinate_to_tuple(self)[0]

    @property
    def col(self) -> int:
        """The column number, starting at 1 for column ``A``."""
        return coordinate_to_tuple(self)[1]

    def __repr__(self) -> str:
        """Return a representation such as ``Coordinate('A4')``."""
        return f"{type(self).__name__}({str(self)!r})"

    # The operators below raise instead of returning NotImplemented.
    # Otherwise Python would fall back to the behavior of str.

    def __add__(self, other: Offset) -> Coordinate:  # type: ignore[override]
        """
        Return the coordinate moved by an offset.

        Args:
            other: The movement to apply.

        Returns:
            The moved coordinate.

        Raises:
            TypeError: If ``other`` is not an ``Offset``.
            ValueError: If the result is outside the supported range.
        """
        if not isinstance(other, Offset):
            raise TypeError(
                "only an Offset can be added to a Coordinate, "
                f"not {type(other).__name__}"
            )
        return self._from_numbers(self.row + other.row, self.col + other.col)

    def __radd__(self, other: Offset) -> Coordinate:
        """Support ``offset + coordinate``."""
        return self.__add__(other)

    @overload  # type: ignore[override]
    def __sub__(self, other: Coordinate) -> Offset: ...

    @overload
    def __sub__(self, other: Offset) -> Coordinate: ...

    def __sub__(self, other: Coordinate | Offset) -> Coordinate | Offset:
        """
        Subtract a coordinate or an offset.

        Args:
            other: A ``Coordinate`` to measure from, or an ``Offset``
                to move back by.

        Returns:
            The ``Offset`` from ``other`` to this coordinate, or this
            coordinate moved backward by ``other``.

        Raises:
            ValueError: If the result is outside the supported range.
        """
        if isinstance(other, Coordinate):
            return Offset(row=self.row - other.row, col=self.col - other.col)
        if isinstance(other, Offset):
            return self._from_numbers(
                self.row - other.row, self.col - other.col
            )
        return NotImplemented

    def __mul__(self, other: object) -> NoReturn:
        """Reject string repetition."""
        raise TypeError("a Coordinate cannot be multiplied")

    def __rmul__(self, other: object) -> NoReturn:
        """Reject string repetition."""
        raise TypeError("a Coordinate cannot be multiplied")

    def __lt__(self, other: object) -> NoReturn:
        """Reject ordering."""
        self._reject_ordering()

    def __le__(self, other: object) -> NoReturn:
        """Reject ordering."""
        self._reject_ordering()

    def __gt__(self, other: object) -> NoReturn:
        """Reject ordering."""
        self._reject_ordering()

    def __ge__(self, other: object) -> NoReturn:
        """Reject ordering."""
        self._reject_ordering()

    @staticmethod
    def _from_numbers(row: int, col: int) -> Coordinate:
        """Build a coordinate from 1-based row and column numbers."""
        # Checked before get_column_letter, which allows up to ZZZ.
        if not (1 <= row <= MAX_ROW and 1 <= col <= MAX_COLUMN):
            raise ValueError(
                f"coordinate is out of range: row={row}, col={col}"
            )
        return Coordinate(f"{get_column_letter(col)}{row}")

    @staticmethod
    def _reject_ordering() -> NoReturn:
        """Raise TypeError because string ordering would mislead."""
        # As strings, "A10" sorts before "A9".
        raise TypeError("Coordinate objects cannot be ordered")
