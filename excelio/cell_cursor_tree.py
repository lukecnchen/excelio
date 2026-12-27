"""A nested mapping of cursors that point into one worksheet."""

from __future__ import annotations

from collections.abc import (
    Iterator,
    Mapping,
)
from typing import (
    Any,
    Final,
    cast,
)

from openpyxl.worksheet.worksheet import Worksheet

from .cell_cursor import CellCursor
from .cell_data import CellData
from .cell_data_tree import CellDataTree
from .coordinate import Coordinate
from .offset import Offset


# write and check_write raise only these errors for a single cell.
_CELL_ERRORS: Final[tuple[type[Exception], ...]] = (
    AttributeError,
    TypeError,
    ValueError,
)


def _describe(path: tuple[str, ...]) -> str:
    """Return a readable location such as ``['info']['cost']``."""
    return "".join(f"[{key!r}]" for key in path)


class CellCursorTree(Mapping[str, "CellCursor | CellCursorTree"]):
    """
    A fixed, nested mapping from names to cursors in one worksheet.

    A ``CellCursorTree`` has the same shape as a ``CellDataTree``, but
    every leaf is a ``CellCursor``. ``write`` sends each item of a
    ``CellDataTree`` to the cursor with the same key.

    The positions are worked out once, when the tree is created. The
    source is read depth first, in the order in which it is written.
    A leaf of the source can be:

    - An absolute position: a coordinate string such as ``"A2"``, a
      ``Coordinate``, or a ``CellCursor``.
    - A relative position: an offset string such as ``"col=1"``, or
      an ``Offset``. It is applied to the position before it, which
      may be the last position inside a preceding subtree.

    The first position must be absolute. Every cursor points into the
    worksheet that is given as ``sheet``.

    Keys cannot be added, changed, or removed. Reading an item returns
    a copy, so a cursor or a subtree that is read can be moved without
    changing the tree. Only ``move`` changes the positions, and it
    moves the whole tree at once.

    Keys keep their order. Instances are not compared by content, so
    ``==`` is true only for the same object. They are not hashable.

    Examples:
        >>> import openpyxl
        >>> sheet = openpyxl.Workbook().active
        >>> tree = CellCursorTree(
        ...     {"a": "A2", "b": {"c": "col=1"}, "d": "col=1"},
        ...     sheet=sheet,
        ... )
        >>> tree["d"].coordinate
        Coordinate('C2')
        >>> tree.write({"a": "x", "b": {"c": 5}})
        >>> sheet["B2"].value
        5
        >>> tree.move(Offset(row=1))
        >>> tree["b"]
        CellCursorTree({'c': 'B3'}, sheet='Sheet')
    """

    __slots__ = ("_items", "_sheet")

    _items: dict[str, CellCursor | CellCursorTree]
    _sheet: Worksheet

    def __init__(
        self,
        source: Mapping[str, object],
        /,
        *,
        sheet: Worksheet,
    ) -> None:
        """
        Initialize a tree.

        Args:
            source: A mapping, such as a ``dict`` or a
                ``CellCursorTree``. Its leaves are positions.
            sheet: The worksheet that every cursor points into.

        Raises:
            TypeError: If ``sheet`` is not a worksheet, if ``source``
                is not a mapping, if a key is not a string, or if a
                leaf is not a supported position.
            ValueError: If a string is neither a coordinate nor an
                offset, if the first position is relative, if a
                position is outside the worksheet, or if a cursor
                points into another worksheet.
        """
        if not isinstance(sheet, Worksheet):
            raise TypeError(
                "sheet must be an openpyxl Worksheet, "
                f"not {type(sheet).__name__}"
            )
        if not isinstance(source, Mapping):
            raise TypeError(
                f"source must be a mapping, not {type(source).__name__}"
            )
        self._sheet = sheet
        self._items = {}
        self._fill(source, (), None)

    @property
    def sheet(self) -> Worksheet:
        """The worksheet that every cursor points into."""
        return self._sheet

    def __getitem__(self, key: str) -> CellCursor | CellCursorTree:
        """Return a copy of the cursor or subtree for a key."""
        # A copy keeps the positions fixed: moving it changes nothing.
        return self._items[key].copy()

    def __iter__(self) -> Iterator[str]:
        """Iterate over the keys in order."""
        return iter(self._items)

    def __len__(self) -> int:
        """Return the number of keys at this level."""
        return len(self._items)

    def __contains__(self, key: object) -> bool:
        """Return whether a key exists, without copying anything."""
        return key in self._items

    def __eq__(self, other: object) -> bool:
        """Compare by identity instead of content."""
        if self is other:
            return True
        return NotImplemented

    def __repr__(self) -> str:
        """Return a representation that shows every coordinate."""
        return (
            f"{type(self).__name__}({self._coordinates()!r}, "
            f"sheet={self._sheet.title!r})"
        )

    def __copy__(self) -> CellCursorTree:
        """Make ``copy.copy`` behave like the ``copy`` method."""
        return self.copy()

    def copy(self) -> CellCursorTree:
        """
        Return a copy of the whole tree.

        Returns:
            A new tree in the same worksheet. Moving it does not move
            this tree.
        """
        result = CellCursorTree._empty(self._sheet)
        for key, item in self._items.items():
            result._items[key] = item.copy()
        return result

    def move(self, offset: Offset) -> None:
        """
        Move every cursor of the tree by an offset.

        Args:
            offset: The movement to apply.

        Raises:
            TypeError: If ``offset`` is not an ``Offset``.
            ValueError: If any cursor would leave the worksheet. No
                cursor moves in that case.
        """
        if not isinstance(offset, Offset):
            raise TypeError(
                f"offset must be an Offset, not {type(offset).__name__}"
            )
        cursors = list(self._cursors(()))
        for path, cursor in cursors:
            try:
                cursor.coordinate + offset
            except ValueError as error:
                error.add_note(f"while moving {_describe(path)}")
                raise
        for _, cursor in cursors:
            cursor.move(offset)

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

        The arguments and the errors are those of ``write``. Only the
        values that have a matching cursor are read and checked.
        Anything under a key that is skipped is not looked at.

        Args:
            data: A ``CellDataTree`` or any other mapping with the
                same nesting. Each leaf is a ``CellData`` or a value.
            ignore_extra: If true, keys of ``data`` that the tree does
                not have are skipped instead of raising an error.
            ignore_missing: If true, keys of the tree that ``data``
                does not have are left alone instead of raising an
                error. A missing subtree is left alone as a whole.
            ignore_unknown: As for ``CellCursor.write``. If true,
                attributes that a cell does not support are skipped.

        Raises:
            TypeError: If ``data`` is not a mapping, if a flag is not a
                bool, if a key is not a string and ``ignore_extra`` is
                false, or if ``data`` has a subtree where the tree has
                a cursor, or the other way round.
            ValueError: If ``data`` has an extra key and
                ``ignore_extra`` is false, or misses a key and
                ``ignore_missing`` is false.
            AttributeError: As for ``CellCursor.check_write``.

            Errors of ``CellCursor.check_write`` are raised unchanged,
            with a note that names the key.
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
        Write each item of ``data`` through the cursor with its key.

        Every item is checked before the first cell is written, so a
        failed write changes nothing. Items are written in the order
        of this tree. If two keys point at the same cell, the later
        one wins.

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
    def _empty(sheet: Worksheet) -> CellCursorTree:
        """Return an empty tree, without reading any source."""
        tree = CellCursorTree.__new__(CellCursorTree)
        tree._sheet = sheet
        tree._items = {}
        return tree

    def _fill(
        self,
        source: Mapping[str, object],
        path: tuple[str, ...],
        previous: Coordinate | None,
    ) -> Coordinate | None:
        """Add the items of a source; return the last position."""
        for key, item in source.items():
            if not isinstance(key, str):
                raise TypeError(f"keys must be str, not {type(key).__name__}")
            here = (*path, key)
            if isinstance(item, Mapping):
                child = CellCursorTree._empty(self._sheet)
                previous = child._fill(item, here, previous)
                self._items[key] = child
            else:
                position = self._resolve(item, here, previous)
                self._items[key] = CellCursor(self._sheet, position)
                previous = position
        return previous

    def _resolve(
        self,
        item: object,
        path: tuple[str, ...],
        previous: Coordinate | None,
    ) -> Coordinate:
        """Turn one leaf of a source into a coordinate."""
        if isinstance(item, CellCursor):
            if item.sheet is not self._sheet:
                raise ValueError(
                    f"{_describe(path)} points into the sheet "
                    f"{item.sheet.title!r}, not {self._sheet.title!r}"
                )
            return item.coordinate
        if isinstance(item, str):
            try:
                return Coordinate(item)
            except ValueError:
                pass
            try:
                offset = Offset(item)
            except ValueError:
                raise ValueError(
                    f"{_describe(path)}: {item!r} is neither a coordinate "
                    "nor an offset"
                ) from None
        elif isinstance(item, Offset):
            offset = item
        else:
            raise TypeError(
                f"{_describe(path)}: a position must be a str, "
                "Coordinate, Offset, or CellCursor, "
                f"not {type(item).__name__}"
            )
        if previous is None:
            raise ValueError(
                f"{_describe(path)}: the first position must be absolute, "
                f"not {item!r}"
            )
        try:
            return previous + offset
        except ValueError as error:
            error.add_note(f"while resolving {_describe(path)}")
            raise

    # Orm also uses _describe, _cursors, _coordinates, and _plan. It
    # relies on _plan returning the stored cursors, not copies of
    # them. Keep that caller in mind.

    def _cursors(
        self,
        path: tuple[str, ...],
    ) -> Iterator[tuple[tuple[str, ...], CellCursor]]:
        """Yield every stored cursor with its path, depth first."""
        for key, item in self._items.items():
            if isinstance(item, CellCursorTree):
                yield from item._cursors((*path, key))
            else:
                yield (*path, key), item

    def _coordinates(self) -> dict[str, object]:
        """Return the coordinates as nested dicts of strings."""
        return {
            key: (
                item._coordinates()
                if isinstance(item, CellCursorTree)
                else str(item.coordinate)
            )
            for key, item in self._items.items()
        }

    def _plan(
        self,
        data: object,
        ignore_extra: object,
        ignore_missing: object,
        ignore_unknown: object,
        defaults: CellDataTree | None = None,
    ) -> list[tuple[CellCursor, CellData]]:
        """Check a write and return each cursor with its snapshot."""
        flags = {
            "ignore_extra": ignore_extra,
            "ignore_missing": ignore_missing,
            "ignore_unknown": ignore_unknown,
        }
        for name, flag in flags.items():
            if not isinstance(flag, bool):
                raise TypeError(
                    f"{name} must be a bool, not {type(flag).__name__}"
                )
        if not isinstance(data, Mapping):
            raise TypeError(
                "data must be a CellDataTree or a mapping, "
                f"not {type(data).__name__}"
            )
        plan: list[tuple[CellCursor, CellData]] = []
        self._match(data, (), plan, defaults, {}, **flags)
        return plan

    def _match(
        self,
        data: Mapping[object, object],
        path: tuple[str, ...],
        plan: list[tuple[CellCursor, CellData]],
        defaults: CellDataTree | None,
        pending: dict[tuple[Coordinate, str], Any],
        *,
        ignore_extra: bool,
        ignore_missing: bool,
        ignore_unknown: bool,
    ) -> None:
        """Pair one level of data with this level of cursors."""
        if not ignore_extra:
            for key in data:
                if not isinstance(key, str):
                    error = TypeError(
                        f"keys must be str, not {type(key).__name__}"
                    )
                    if path:
                        error.add_note(f"while checking {_describe(path)}")
                    raise error
                if key not in self._items:
                    raise ValueError(
                        f"{_describe((*path, key))} is not in the cursor "
                        "tree; pass ignore_extra=True to skip it"
                    )
        for key, target in self._items.items():
            here = (*path, key)
            if key not in data:
                if not ignore_missing:
                    raise ValueError(
                        f"{_describe(here)} is missing from the data; "
                        "pass ignore_missing=True to skip it"
                    )
                continue
            item = data[key]
            if isinstance(target, CellCursorTree):
                if not isinstance(item, Mapping):
                    raise TypeError(
                        f"{_describe(here)} is a subtree of cursors "
                        "but a single cell of data"
                    )
                target._match(
                    item,
                    here,
                    plan,
                    None
                    if defaults is None
                    else cast("CellDataTree", defaults[key]),
                    pending,
                    ignore_extra=ignore_extra,
                    ignore_missing=ignore_missing,
                    ignore_unknown=ignore_unknown,
                )
                continue
            if isinstance(item, Mapping):
                raise TypeError(
                    f"{_describe(here)} is a single cursor "
                    "but a subtree of data"
                )
            try:
                snapshot = target._prepare(
                    item,
                    ignore_unknown,
                    None
                    if defaults is None
                    else cast("CellData", defaults[key]),
                    pending,
                )
            except _CELL_ERRORS as error:
                error.add_note(f"while checking {_describe(here)}")
                raise
            plan.append((target, snapshot))
