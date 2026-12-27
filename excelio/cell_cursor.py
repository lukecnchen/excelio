"""A movable reference to one cell of a worksheet."""

from __future__ import annotations

from typing import (
    Any,
    Final,
)

from openpyxl.cell.cell import Cell
from openpyxl.comments import Comment
from openpyxl.styles import (
    Alignment,
    Border,
    Font,
    Protection,
)
from openpyxl.styles.fills import Fill
from openpyxl.worksheet.hyperlink import Hyperlink
from openpyxl.worksheet.worksheet import Worksheet

from ._internal.cell_value import check_cell_value
from .cell_data import CellData
from .coordinate import Coordinate
from .offset import Offset
from .style_patch import (
    AlignmentPatch,
    BorderPatch,
    FillPatch,
    FontPatch,
    ProtectionPatch,
    StylePatch,
)


# The attributes that can be written, in the order they are written.
# A hyperlink fills an empty value, so it goes before the value. A
# date value replaces a general number format, so the format goes
# after the value.
_WRITE_ORDER: Final[tuple[str, ...]] = (
    "hyperlink",
    "value",
    "number_format",
    "font",
    "fill",
    "border",
    "alignment",
    "protection",
    "comment",
)

# openpyxl accepts any object for these attributes and fails only
# when saving, if at all, so the types are checked here instead.
_ALLOWED_TYPES: Final[dict[str, tuple[type, ...]]] = {
    "hyperlink": (str, Hyperlink, type(None)),
    "number_format": (str,),
    "font": (Font, FontPatch),
    "fill": (Fill, FillPatch),
    "border": (Border, BorderPatch),
    "alignment": (Alignment, AlignmentPatch),
    "protection": (Protection, ProtectionPatch),
    "comment": (Comment, type(None)),
}


class CellCursor:
    """
    A movable reference to one cell of a worksheet.

    A cursor points at one coordinate of one worksheet. It writes into
    that cell, and it can be moved to another coordinate. Moving never
    changes the content of any cell.

    ``write`` accepts a ``CellData`` or any other value. Every
    attribute that a ``CellData`` holds is written, and attributes it
    does not hold keep their current state. Any other value is written
    as the cell value only.

    A style attribute may also be a ``StylePatch``, such as
    ``FontPatch``. It changes only some settings of the style that the
    cell has.

    A cursor may move onto every cell of a merged range, but only the
    top-left cell of the range can be written.

    Examples:
        >>> import openpyxl
        >>> sheet = openpyxl.Workbook().active
        >>> cursor = CellCursor(sheet, "B3")
        >>> cursor.write("Hello")
        >>> cursor.move(Offset(row=1, col=1))
        >>> cursor
        CellCursor(sheet='Sheet', coordinate='C4')
        >>> sheet["B3"].value
        'Hello'
    """

    __slots__ = ("_coordinate", "_sheet")

    _sheet: Worksheet
    _coordinate: Coordinate

    def __init__(self, sheet: Worksheet, coordinate: str | Coordinate) -> None:
        """
        Initialize a cursor.

        Args:
            sheet: The worksheet to write into.
            coordinate: The cell to point at, such as ``"B3"``.

        Raises:
            TypeError: If ``sheet`` is not a normal openpyxl worksheet,
                or if ``coordinate`` is not a string.
            ValueError: If ``coordinate`` is not a valid coordinate.
        """
        if not isinstance(sheet, Worksheet):
            raise TypeError(
                "sheet must be an openpyxl Worksheet, "
                f"not {type(sheet).__name__}"
            )
        self._sheet = sheet
        self._coordinate = Coordinate(coordinate)

    @property
    def sheet(self) -> Worksheet:
        """The worksheet that the cursor writes into."""
        return self._sheet

    @property
    def coordinate(self) -> Coordinate:
        """The coordinate of the cell that the cursor points at."""
        return self._coordinate

    def __repr__(self) -> str:
        """Return a representation with the sheet title."""
        return (
            f"{type(self).__name__}(sheet={self._sheet.title!r}, "
            f"coordinate={str(self._coordinate)!r})"
        )

    def __copy__(self) -> CellCursor:
        """Make ``copy.copy`` behave like the ``copy`` method."""
        return self.copy()

    def move(self, offset: Offset) -> None:
        """
        Move the cursor by an offset.

        Args:
            offset: The movement to apply.

        Raises:
            TypeError: If ``offset`` is not an ``Offset``.
            ValueError: If the new position is outside the worksheet.
                The cursor then stays where it was.
        """
        if not isinstance(offset, Offset):
            raise TypeError(
                f"offset must be an Offset, not {type(offset).__name__}"
            )
        self._coordinate = self._coordinate + offset

    def move_to(self, coordinate: str | Coordinate) -> None:
        """
        Move the cursor to a coordinate.

        Args:
            coordinate: The new position, such as ``"E8"``.

        Raises:
            TypeError: If ``coordinate`` is not a string.
            ValueError: If ``coordinate`` is not a valid coordinate.
                The cursor then stays where it was.
        """
        self._coordinate = Coordinate(coordinate)

    def copy(self) -> CellCursor:
        """
        Return a new cursor at the same position in the same sheet.

        Returns:
            The new cursor. Moving it does not move this cursor.
        """
        return CellCursor(self._sheet, self._coordinate)

    def check_write(
        self,
        data: object,
        *,
        ignore_unknown: bool = False,
    ) -> None:
        """
        Check that ``write`` would succeed, without writing anything.

        The arguments and the errors are those of ``write``. The sheet
        is not changed, and no cell is created.

        Args:
            data: A ``CellData``, whose attributes are all written, or
                any other value, which is written as the cell value.
            ignore_unknown: If true, attributes of a ``CellData`` that
                a cell does not support are skipped instead of
                raising an error.

        Raises:
            AttributeError: If ``data`` holds an attribute that a cell
                does not support and ``ignore_unknown`` is false.
            TypeError: If the value or another attribute has an
                unsupported type, or if ``ignore_unknown`` is not a
                bool.
            ValueError: If the cell is part of a merged range but is
                not its top-left cell, or if the value cannot be
                stored in a cell, such as NaN, infinity, a time with a
                time zone, or a string with an illegal character.
        """
        self._prepare(data, ignore_unknown)

    def write(self, data: object, *, ignore_unknown: bool = False) -> None:
        """
        Write into the cell that the cursor points at.

        Every check of ``check_write`` runs before the first change, so
        a failed write leaves the cell as it was. The values are
        copied, so later changes to ``data`` do not affect the cell.

        Args:
            data: A ``CellData``, whose attributes are all written, or
                any other value, which is written as the cell value.
            ignore_unknown: If true, attributes of a ``CellData`` that
                a cell does not support are skipped instead of
                raising an error.

        Raises:
            AttributeError: As described in ``check_write``.
            TypeError: As described in ``check_write``.
            ValueError: As described in ``check_write``.
        """
        self._apply(self._prepare(data, ignore_unknown))

    # CellCursorTree also uses _prepare and _apply. It prepares every
    # cell first, so that each one is checked only once and nothing is
    # written unless all of them pass. Keep both callers in mind.

    def _apply(self, snapshot: CellData) -> None:
        """Write what ``_prepare`` returned, without checking it."""
        names = [name for name in _WRITE_ORDER if name in snapshot]
        if not names:
            # Reading sheet[...] would create the cell, so stop here.
            return

        cell = self._sheet[self._coordinate]
        for name in names:
            setattr(cell, name, getattr(snapshot, name))

    def _prepare(
        self,
        data: object,
        ignore_unknown: object,
        fallback: CellData | None = None,
        pending: dict[tuple[Coordinate, str], Any] | None = None,
    ) -> CellData:
        """Check a write and return a copy of the data to write."""
        if not isinstance(ignore_unknown, bool):
            raise TypeError(
                "ignore_unknown must be a bool, "
                f"not {type(ignore_unknown).__name__}"
            )
        # Copy first so that the cell never shares an object with data.
        if isinstance(data, CellData):
            snapshot = data.copy()
        else:
            snapshot = CellData(value=data)

        unknown = [
            name for name, _ in snapshot.items() if name not in _WRITE_ORDER
        ]
        if unknown and not ignore_unknown:
            names = ", ".join(repr(name) for name in unknown)
            raise AttributeError(
                f"a cell does not support {names}; "
                "pass ignore_unknown=True to skip them"
            )
        self._check_types(snapshot)
        self._check_not_merged()
        if "value" in snapshot:
            check_cell_value(snapshot.value)
        self._resolve_patches(
            snapshot, fallback, {} if pending is None else pending
        )
        return snapshot

    def _resolve_patches(
        self,
        snapshot: CellData,
        fallback: CellData | None,
        pending: dict[tuple[Coordinate, str], Any],
    ) -> None:
        """
        Replace every patch of a snapshot by the style it results in.

        A patch starts from the style that an earlier item of the same
        write gives the cell, then from the style of the cell, and from
        ``fallback`` if the cell has none. ``pending`` collects the
        styles of this write.
        """
        for name, value in list(snapshot.items()):
            if name not in _ALLOWED_TYPES or name in ("hyperlink", "comment"):
                continue
            key = (self._coordinate, name)
            if isinstance(value, StylePatch):
                if key in pending:
                    base = pending[key]
                else:
                    # sheet[...] would create the cell, so look it up.
                    position = (self._coordinate.row, self._coordinate.col)
                    cell = self._sheet._cells.get(position) or Cell(
                        self._sheet
                    )
                    if fallback is not None and name not in CellData(cell):
                        base = fallback.get(name, getattr(cell, name))
                    else:
                        base = getattr(cell, name)
                value = value.apply(base)
                setattr(snapshot, name, value)
            pending[key] = value

    @staticmethod
    def _check_types(snapshot: CellData) -> None:
        """Raise TypeError if an attribute has an unsupported type."""
        for name, allowed in _ALLOWED_TYPES.items():
            if name not in snapshot:
                continue
            value = getattr(snapshot, name)
            if not isinstance(value, allowed):
                expected = " or ".join(
                    "None" if kind is type(None) else kind.__name__
                    for kind in allowed
                )
                raise TypeError(
                    f"{name} must be {expected}, not {type(value).__name__}"
                )

    def _check_not_merged(self) -> None:
        """Raise ValueError unless the target can hold a value."""
        row, col = self._coordinate.row, self._coordinate.col
        for merged in self._sheet.merged_cells.ranges:
            inside = (
                merged.min_row <= row <= merged.max_row
                and merged.min_col <= col <= merged.max_col
            )
            if inside and (row, col) != (merged.min_row, merged.min_col):
                raise ValueError(
                    f"{self._coordinate} is inside the merged range "
                    f"{merged.coord}; only its top-left cell can be written"
                )
