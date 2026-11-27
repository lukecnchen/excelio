"""Data to be written into a single worksheet cell."""

from __future__ import annotations

import copy
from collections.abc import (
    ItemsView,
    KeysView,
)
from typing import (
    Any,
    Final,
    overload,
)

from openpyxl.cell.cell import (
    Cell,
    MergedCell,
)
from openpyxl.cell.rich_text import CellRichText
from openpyxl.comments import Comment
from openpyxl.styles import (
    Border,
    Side,
)


# The attributes that are read from an openpyxl cell, in this order.
_CELL_ATTRIBUTES: Final[tuple[str, ...]] = (
    "value",
    "font",
    "fill",
    "border",
    "alignment",
    "number_format",
    "protection",
    "hyperlink",
    "comment",
)

# The attributes of a Border that each hold one side.
_BORDER_SIDES: Final[tuple[str, ...]] = (
    "left",
    "right",
    "top",
    "bottom",
    "diagonal",
    "start",
    "end",
    "vertical",
    "horizontal",
)

# Method names must never match an attribute of an openpyxl cell.
_RESERVED_NAMES: Final[frozenset[str]] = frozenset(
    {"copy", "get", "items", "keys"}
)


class CellData:
    """
    A mutable collection of attributes for one worksheet cell.

    A ``CellData`` holds only the attributes that were given to it, so
    a new one may be empty. Reading an attribute that was never set
    raises ``AttributeError``. This keeps ``value=None``, which means
    an empty value, apart from having no value at all.

    It can be created from keyword arguments or from an openpyxl cell,
    but not from both. Any attribute name is allowed, except names
    that start with an underscore and the method names ``copy``,
    ``get``, ``items``, and ``keys``.

    When created from a cell, only the attributes that differ from
    those of a blank cell are read: ``value``, ``font``, ``fill``,
    ``border``, ``alignment``, ``number_format``, ``protection``,
    ``hyperlink``, and ``comment``.

    Every value is copied when it is stored, so later changes to the
    original do not affect the ``CellData``. Reading an attribute
    returns the stored object itself. The copy is the one made by
    ``copy.copy``, so containers such as lists still share their
    items. Rich text is the exception and is copied deeply. A value
    that cannot be copied is rejected.

    Besides attribute access, ``in``, ``len``, ``del``, ``==``, and
    ``repr`` are supported. An empty ``CellData`` is false. Instances
    are not hashable.

    Examples:
        >>> data = CellData(value="Hello")
        >>> data.value
        'Hello'
        >>> data.value = "3"
        >>> data.note = "any name works"
        >>> data
        CellData(value='3', note='any name works')
        >>> "font" in data
        False
        >>> list(data.items())
        [('value', '3'), ('note', 'any name works')]
    """

    __slots__ = ("_attributes",)

    _attributes: dict[str, Any]

    @overload
    def __init__(self, cell: Cell | MergedCell, /) -> None: ...

    @overload
    def __init__(self, /, **attributes: object) -> None: ...

    def __init__(
        self,
        /,
        *cells: Cell | MergedCell,
        **attributes: object,
    ) -> None:
        """
        Initialize the data.

        Args:
            *cells: At most one openpyxl cell to read from. Cannot be
                combined with keyword arguments.
            **attributes: The attributes to store.

        Raises:
            TypeError: If more than one positional argument is given,
                if it is not a cell, if it is combined with keyword
                arguments, or if a value cannot be copied.
            AttributeError: If an attribute name is not allowed.
        """
        # Bypass __setattr__, which stores into this dictionary.
        object.__setattr__(self, "_attributes", {})

        if cells:
            if len(cells) > 1:
                raise TypeError("at most one cell is allowed")
            if attributes:
                raise TypeError(
                    "a cell cannot be combined with keyword arguments"
                )
            cell = cells[0]
            if not isinstance(cell, (Cell, MergedCell)):
                raise TypeError(
                    "the positional argument must be an openpyxl cell, "
                    f"not {type(cell).__name__}"
                )
            attributes = self._read_cell(cell)

        for name, value in attributes.items():
            setattr(self, name, value)

    def __getattr__(self, name: str) -> Any:  # noqa: ANN401
        """Return a stored attribute."""
        # Private names are never stored. Returning early also avoids
        # recursion while _attributes does not exist yet.
        if not name.startswith("_") and name in self._attributes:
            return self._attributes[name]
        raise AttributeError(f"CellData has no attribute {name!r}")

    def __setattr__(self, name: str, value: object) -> None:
        """Store a copy of a value under an allowed name."""
        if name.startswith("_") or name in _RESERVED_NAMES:
            raise AttributeError(f"{name!r} cannot be used as an attribute")
        self._attributes[name] = self._duplicate(value)

    def __delattr__(self, name: str) -> None:
        """Remove a stored attribute."""
        if name not in self._attributes:
            raise AttributeError(f"CellData has no attribute {name!r}")
        del self._attributes[name]

    def __contains__(self, name: object) -> bool:
        """Return whether an attribute is set."""
        return name in self._attributes

    def __len__(self) -> int:
        """Return the number of attributes that are set."""
        return len(self._attributes)

    def __eq__(self, other: object) -> bool:
        """Compare the attribute names and values, ignoring order."""
        if not isinstance(other, CellData):
            return NotImplemented
        return self._attributes.keys() == other._attributes.keys() and all(
            self._values_equal(value, other._attributes[name])
            for name, value in self._attributes.items()
        )

    def __repr__(self) -> str:
        """Return a representation such as ``CellData(value=1)``."""
        arguments = ", ".join(
            f"{name}={value!r}" for name, value in self._attributes.items()
        )
        return f"{type(self).__name__}({arguments})"

    def __copy__(self) -> CellData:
        """Make ``copy.copy`` behave like the ``copy`` method."""
        return self.copy()

    def __getstate__(self) -> tuple[dict[str, Any]]:
        """Return the state used by pickle and ``copy.deepcopy``."""
        # A tuple is always true, so __setstate__ is always called.
        return (self._attributes,)

    def __setstate__(self, state: tuple[dict[str, Any]]) -> None:
        """Restore the state without copying the values again."""
        object.__setattr__(self, "_attributes", state[0])

    def items(self) -> ItemsView[str, Any]:
        """
        Return the names and values that are set.

        Returns:
            A view of ``(name, value)`` pairs, in the order in which
            the names were first set.
        """
        return self._attributes.items()

    def keys(self) -> KeysView[str]:
        """
        Return the names that are set.

        Returns:
            A view of the names, in the order in which they were first
            set.
        """
        return self._attributes.keys()

    def get(
        self,
        name: str,
        default: Any = None,  # noqa: ANN401
    ) -> Any:  # noqa: ANN401
        """
        Return an attribute, or a default if it is not set.

        Args:
            name: The attribute name.
            default: The value to return if the name is not set.

        Returns:
            The stored value, or ``default``.
        """
        return self._attributes.get(name, default)

    def copy(self) -> CellData:
        """
        Return a new ``CellData`` with a copy of every value.

        Returns:
            The copy.
        """
        result = CellData()
        for name, value in self._attributes.items():
            setattr(result, name, value)
        return result

    @staticmethod
    def _duplicate(value: object) -> Any:  # noqa: ANN401
        """Return the copy of a value that is safe to store."""
        # A shallow copy of rich text still shares its text blocks.
        if isinstance(value, CellRichText):
            return copy.deepcopy(value)
        # deepcopy is not the default: a comment links back to its cell.
        return copy.copy(value)

    @staticmethod
    def _values_equal(first: object, second: object) -> bool:
        """Compare two values, allowing for two openpyxl quirks."""
        # Comment.__eq__ raises AttributeError for a non-comment.
        if isinstance(first, Comment) != isinstance(second, Comment):
            return False
        # A missing side and an empty Side() both mean "no line".
        if isinstance(first, Border) and isinstance(second, Border):
            first = CellData._normalize_border(first)
            second = CellData._normalize_border(second)
        return first is second or first == second

    @staticmethod
    def _normalize_border(border: Border) -> Border:
        """Return a copy in which every missing side is a ``Side()``."""
        result = copy.copy(border)
        for name in _BORDER_SIDES:
            if getattr(result, name) is None:
                setattr(result, name, Side())
        return result

    @staticmethod
    def _read_cell(cell: Cell | MergedCell) -> dict[str, object]:
        """Return the attributes that differ from a blank cell."""
        # This cell is not added to the sheet. It carries the default
        # styles of this workbook, which a template may have changed.
        blank = Cell(cell.parent)
        result: dict[str, object] = {}
        for name in _CELL_ATTRIBUTES:
            # Copies are compared because a style proxy and a style
            # object are never equal.
            value = CellData._duplicate(getattr(cell, name))
            default = CellData._duplicate(getattr(blank, name))
            if not CellData._values_equal(value, default):
                result[name] = value
        return result
