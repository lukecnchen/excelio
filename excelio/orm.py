"""A cursor tree that moves in steps and reuses its starting styles."""

from __future__ import annotations

from collections.abc import Mapping
from enum import Enum
from typing import (
    Final,
    cast,
    overload,
)

from openpyxl.worksheet.worksheet import Worksheet

from .cell_cursor import CellCursor
from .cell_cursor_tree import (
    CellCursorTree,
    _describe,
)
from .cell_data import CellData
from .cell_data_tree import CellDataTree
from .coordinate import Coordinate
from .offset import Offset


# The attributes that count as styles. Values, hyperlinks, and
# comments are content, so they are never copied to other rows.
_STYLE_ATTRIBUTES: Final[tuple[str, ...]] = (
    "font",
    "fill",
    "border",
    "alignment",
    "number_format",
    "protection",
)

# write and check_write raise only these errors for a single cell.
_CELL_ERRORS: Final[tuple[type[Exception], ...]] = (
    AttributeError,
    TypeError,
    ValueError,
)


class _Missing(Enum):
    """Marker type for an argument that was not passed."""

    TOKEN = 0


# A dedicated default tells an omitted argument apart from None.
_MISSING: Final = _Missing.TOKEN


def _read_styles(sheet: Worksheet, coordinate: Coordinate) -> CellData:
    """Return the styles of a cell that differ from a blank cell."""
    # sheet[...] would create a missing cell, so look it up directly.
    cell = sheet._cells.get((coordinate.row, coordinate.col))
    result = CellData()
    if cell is None:
        return result
    data = CellData(cell)
    for name in _STYLE_ATTRIBUTES:
        if name in data:
            setattr(result, name, getattr(data, name))
    return result


class Orm:
    """
    A cursor tree that moves in steps and fills in default styles.

    An ``Orm`` combines three things:

    - ``tree``: a ``CellCursorTree`` that gives the current position
      of every key.
    - ``default_styles``: a ``CellDataTree`` of the same shape. It
      holds the styles that the cells of ``tree`` had when the
      ``Orm`` was created: ``font``, ``fill``, ``border``,
      ``alignment``, ``number_format``, and ``protection``. They are
      read once and do not change when the tree moves.
    - ``step``: the ``Offset`` that ``next`` and ``prev`` move by.

    ``write`` works like ``CellCursorTree.write``, but every cell of
    the tree also receives the default styles that it lacks. Each
    style attribute of each cell is decided on its own:

    1. If the data for the cell sets the attribute, it is written.
    2. Otherwise, if the target cell already has the attribute, it is
       kept.
    3. Otherwise, the default style is written.

    Keys that are missing from the data get no value, but they still
    get the default styles. A cell that already has a style keeps it,
    so writing only a value into a cell that was written before
    keeps the styles of that earlier write.

    A ``StylePatch``, such as ``FontPatch``, counts as data that sets
    the attribute. It starts from the style of the target cell, or
    from the default style if the cell has none.

    Merged ranges, row heights, data validation, and conditional
    formatting belong to the worksheet, not to cells, so they are not
    copied.

    Instances are not compared by content, so ``==`` is true only for
    the same object. They are not hashable.

    Examples:
        >>> import openpyxl
        >>> from openpyxl.styles import Font
        >>> sheet = openpyxl.Workbook().active
        >>> sheet["A1"].font = Font(bold=True)
        >>> orm = Orm(
        ...     {"name": "A1", "cost": "col=1"},
        ...     sheet=sheet,
        ...     step="row=1",
        ... )
        >>> orm.next()
        >>> orm.write({"name": "Pump"})
        >>> sheet["A2"].value, sheet["A2"].font.b
        ('Pump', True)
        >>> orm.tree["cost"].coordinate
        Coordinate('B2')
    """

    __slots__ = ("_default_styles", "_step", "_tree")

    _tree: CellCursorTree
    _default_styles: CellDataTree
    _step: Offset

    @overload
    def __init__(self, orm: Orm, /) -> None: ...

    @overload
    def __init__(
        self,
        tree: Mapping[str, object],
        /,
        *,
        sheet: Worksheet,
        step: Offset | str | None = None,
    ) -> None: ...

    def __init__(
        self,
        source: Orm | Mapping[str, object],
        /,
        *,
        sheet: Worksheet | _Missing = _MISSING,
        step: Offset | str | None | _Missing = _MISSING,
    ) -> None:
        """
        Initialize an ``Orm``, or copy another one.

        Args:
            source: An ``Orm`` to copy, or the positions of the tree,
                as accepted by ``CellCursorTree``.
            sheet: The worksheet that every cursor points into.
                Required unless ``source`` is an ``Orm``.
            step: The movement of ``next`` and ``prev``: an
                ``Offset``, an offset string such as ``"row=1"``, or
                ``None`` for no movement. Defaults to ``None``.

        Raises:
            TypeError: If ``source`` is neither an ``Orm`` nor a
                mapping, if ``sheet`` or ``step`` is combined with an
                ``Orm``, if ``sheet`` is missing, or if an argument
                has an unsupported type.
            ValueError: If ``step`` is not a valid offset string, or
                for the reasons given by ``CellCursorTree``.
        """
        if isinstance(source, Orm):
            if sheet is not _MISSING or step is not _MISSING:
                raise TypeError(
                    "sheet and step cannot be combined with an Orm"
                )
            # Copies keep the position and do not read the styles again.
            self._tree = source._tree.copy()
            self._default_styles = source._default_styles.copy()
            self._step = source._step
            return

        if not isinstance(source, Mapping):
            raise TypeError(
                "the positional argument must be an Orm or a mapping, "
                f"not {type(source).__name__}"
            )
        if sheet is _MISSING:
            raise TypeError("sheet is required unless an Orm is copied")
        self._step = self._to_step(None if step is _MISSING else step)
        self._tree = CellCursorTree(source, sheet=sheet)
        self._default_styles = self._read_defaults(self._tree)

    @property
    def sheet(self) -> Worksheet:
        """The worksheet that every cursor points into."""
        return self._tree.sheet

    @property
    def tree(self) -> CellCursorTree:
        """A copy of the cursor tree at its current position."""
        return self._tree.copy()

    @property
    def default_styles(self) -> CellDataTree:
        """A copy of the styles that were read when this was created."""
        return self._default_styles.copy()

    @property
    def step(self) -> Offset:
        """The movement of ``next`` and ``prev``."""
        return self._step

    @step.setter
    def step(self, step: Offset | str | None) -> None:
        """Set the movement from an ``Offset``, a str, or ``None``."""
        self._step = self._to_step(step)

    def __eq__(self, other: object) -> bool:
        """Compare by identity instead of content."""
        if self is other:
            return True
        return NotImplemented

    def __repr__(self) -> str:
        """Return a representation with coordinates, sheet, and step."""
        return (
            f"{type(self).__name__}({self._tree._coordinates()!r}, "
            f"sheet={self._tree.sheet.title!r}, step={self._step!r})"
        )

    def __copy__(self) -> Orm:
        """Make ``copy.copy`` behave like the ``copy`` method."""
        return self.copy()

    def copy(self) -> Orm:
        """
        Return a copy at the current position.

        Returns:
            A new ``Orm`` with the same position, default styles, and
            step. Moving it does not move this one.
        """
        return Orm(self)

    def move(self, offset: Offset) -> None:
        """
        Move every cursor of the tree by an offset.

        The default styles do not change.

        Args:
            offset: The movement to apply.

        Raises:
            TypeError: If ``offset`` is not an ``Offset``.
            ValueError: If any cursor would leave the worksheet. No
                cursor moves in that case.
        """
        self._tree.move(offset)

    def next(self, n: int = 1) -> None:
        """
        Move forward by ``step`` a number of times.

        Moving zero times, or with a zero step, does nothing.

        Args:
            n: How many steps to move. Must not be negative.

        Raises:
            TypeError: If ``n`` is not an int.
            ValueError: If ``n`` is negative, or if any cursor would
                leave the worksheet. No cursor moves in that case.
        """
        self._tree.move(self._step * self._require_count(n))

    def prev(self, n: int = 1) -> None:
        """
        Move back by ``step`` a number of times.

        Moving zero times, or with a zero step, does nothing.

        Args:
            n: How many steps to move back. Must not be negative.

        Raises:
            TypeError: If ``n`` is not an int.
            ValueError: If ``n`` is negative, or if any cursor would
                leave the worksheet. No cursor moves in that case.
        """
        self._tree.move(self._step * -self._require_count(n))

    def check_write(
        self,
        data: object,
        *,
        ignore_extra: bool = False,
        ignore_missing: bool = True,
        ignore_unknown: bool = False,
    ) -> None:
        """
        Check that ``write`` would succeed, without writing anything.

        The arguments and the errors are those of ``write``. The sheet
        is not changed, and no cell is created.

        Args:
            data: As for ``CellCursorTree.write``.
            ignore_extra: As for ``CellCursorTree.write``.
            ignore_missing: As for ``CellCursorTree.write``.
            ignore_unknown: As for ``CellCursorTree.write``.

        Raises:
            AttributeError: As for ``CellCursorTree.check_write``.
            TypeError: As for ``CellCursorTree.check_write``.
            ValueError: As for ``CellCursorTree.check_write``, or if
                default styles would go into a merged cell that is not
                the top-left cell of its range.
        """
        self._plan(data, ignore_extra, ignore_missing, ignore_unknown)

    def write(
        self,
        data: object,
        *,
        ignore_extra: bool = False,
        ignore_missing: bool = True,
        ignore_unknown: bool = False,
    ) -> None:
        """
        Write the data and fill in the missing default styles.

        Every cell is checked before the first one is written, so a
        failed write changes nothing. Cells are written in the order
        of the tree, and the later key wins on a shared cell.

        Args:
            data: As described in ``check_write``.
            ignore_extra: As described in ``check_write``.
            ignore_missing: As described in ``check_write``.
            ignore_unknown: As described in ``check_write``.

        Raises:
            AttributeError: As described in ``check_write``.
            TypeError: As described in ``check_write``.
            ValueError: As described in ``check_write``.
        """
        plan = self._plan(data, ignore_extra, ignore_missing, ignore_unknown)
        # Nothing may change the sheet between the checks in _plan and
        # these writes, or the results of the checks become stale.
        for cursor, snapshot in plan:
            cursor._apply(snapshot)

    @staticmethod
    def _read_defaults(tree: CellCursorTree) -> CellDataTree:
        """Read the styles under every cursor of a tree."""
        result = CellDataTree()
        for key, item in tree.items():
            if isinstance(item, CellCursorTree):
                result[key] = Orm._read_defaults(item)
            else:
                result[key] = _read_styles(item.sheet, item.coordinate)
        return result

    @staticmethod
    def _require_count(n: object) -> int:
        """Return ``n`` if it is a non-negative int, else raise."""
        # bool is a subclass of int, but it is not a count.
        if isinstance(n, bool) or not isinstance(n, int):
            raise TypeError(f"n must be an int, not {type(n).__name__}")
        if n < 0:
            raise ValueError(f"n must not be negative, not {n}")
        return n

    @staticmethod
    def _to_step(step: object) -> Offset:
        """Turn the accepted forms of a step into an ``Offset``."""
        if step is None:
            return Offset()
        if isinstance(step, (str, Offset)):
            return Offset(step)
        raise TypeError(
            "step must be an Offset, a str, or None, "
            f"not {type(step).__name__}"
        )

    # This uses CellCursorTree._plan and _cursors, and CellCursor
    # _prepare and _apply. Keep those callers in mind when they change.

    def _plan(
        self,
        data: object,
        ignore_extra: object,
        ignore_missing: object,
        ignore_unknown: object,
    ) -> list[tuple[CellCursor, CellData]]:
        """Check a write and return each cursor with what to write."""
        matched = self._tree._plan(
            data,
            ignore_extra,
            ignore_missing,
            ignore_unknown,
            self._default_styles,
        )
        # _plan returns the cursors stored in the tree, so they can be
        # found again while walking the tree.
        snapshots = {id(cursor): snapshot for cursor, snapshot in matched}
        sheet = self._tree.sheet
        # The styles each cell has, including those that the earlier
        # items of this plan will give it, so that a shared cell is
        # treated as if the items were written one by one.
        present: dict[Coordinate, set[str]] = {}
        plan: list[tuple[CellCursor, CellData]] = []

        for path, cursor in self._tree._cursors(()):
            coordinate = cursor.coordinate
            if coordinate not in present:
                present[coordinate] = set(
                    _read_styles(sheet, coordinate).keys()
                )
            snapshot = snapshots.get(id(cursor))
            is_new = snapshot is None
            if snapshot is None:
                snapshot = CellData()
            for name, value in self._defaults_at(path).items():
                if name not in snapshot and name not in present[coordinate]:
                    setattr(snapshot, name, value)
            if not snapshot:
                continue
            if is_new:
                # Matched items were checked by the tree. Styles alone
                # still have to pass the merged-cell check.
                try:
                    snapshot = cursor._prepare(snapshot, False)
                except _CELL_ERRORS as error:
                    error.add_note(
                        f"while adding default styles to {_describe(path)}"
                    )
                    raise
            present[coordinate].update(snapshot.keys())
            plan.append((cursor, snapshot))
        return plan

    def _defaults_at(self, path: tuple[str, ...]) -> CellData:
        """Return the stored default styles for the cursor at a path."""
        item: CellData | CellDataTree = self._default_styles
        for key in path:
            # Built with the shape of the tree, so every key exists.
            item = cast("CellDataTree", item)[key]
        return cast("CellData", item)
