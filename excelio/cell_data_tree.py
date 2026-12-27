"""A nested mapping of data to be written into worksheet cells."""

from __future__ import annotations

from collections.abc import (
    Iterator,
    Mapping,
    MutableMapping,
)
from typing import Any

from ._internal.cell_value import check_cell_value
from .cell_data import CellData


class CellDataTree(MutableMapping[str, "CellData | CellDataTree"]):
    """
    A mutable, nested mapping from names to ``CellData``.

    Every key is a ``str``. Every stored value is either a
    ``CellData`` or another ``CellDataTree``. Keys keep the order in
    which they were first added.

    The constructor and item assignment convert what they are given:

    - A mapping, including a ``CellDataTree``, becomes a new subtree.
    - A ``CellData`` is copied.
    - Any other value ``v`` becomes ``CellData(value=v)``.

    Nothing that was passed in is shared with the tree. Reading an item
    returns the stored object itself, so changing it changes the tree.

    A value of ``None`` means that the cell is to be emptied. A key
    that is absent means that the cell is not part of the data.

    Values are checked when they are stored. A ``CellData`` that is
    changed afterwards is not checked again, and its other attributes
    are not checked by this class.

    The usual mapping methods are available. As with a ``dict``,
    ``popitem`` removes the last item. ``update`` stores one item at a
    time, so an invalid item leaves the earlier ones in place.
    Instances are not compared by content, so ``==`` is true only for
    the same object. They are not hashable.

    Examples:
        >>> tree = CellDataTree({"name": "Pump", "info": {"cost": 5}})
        >>> tree["name"]
        CellData(value='Pump')
        >>> tree["info"]["cost"].value
        5
        >>> tree["info"]["cost"] = 8
        >>> list(tree)
        ['name', 'info']
        >>> tree["info"]
        CellDataTree({'cost': CellData(value=8)})
    """

    __slots__ = ("_items",)

    _items: dict[str, CellData | CellDataTree]

    def __init__(self, source: Mapping[str, object] | None = None, /) -> None:
        """
        Initialize a tree.

        Args:
            source: A mapping to convert, such as a ``dict`` or a
                ``CellDataTree``. Omit it to create an empty tree.

        Raises:
            TypeError: If ``source`` is not a mapping, if a key at
                any level is not a string, or if a value has a type
                that a cell does not support.
            ValueError: If a value of a supported type cannot be stored
                in a cell.
        """
        self._items = {}
        if source is None:
            return
        if not isinstance(source, Mapping):
            raise TypeError(
                f"source must be a mapping, not {type(source).__name__}"
            )
        for key, value in source.items():
            self[key] = value

    def __getitem__(self, key: str) -> CellData | CellDataTree:
        """Return the stored object for a key."""
        return self._items[key]

    def __setitem__(self, key: str, value: object) -> None:
        """Convert a value and store it under a key."""
        if not isinstance(key, str):
            raise TypeError(f"keys must be str, not {type(key).__name__}")
        # Converting first keeps the old item if the value is invalid.
        self._items[key] = self._convert(value)

    def __delitem__(self, key: str) -> None:
        """Remove a key."""
        del self._items[key]

    def __iter__(self) -> Iterator[str]:
        """Iterate over the keys in order."""
        return iter(self._items)

    def __len__(self) -> int:
        """Return the number of keys at this level."""
        return len(self._items)

    def __eq__(self, other: object) -> bool:
        """Compare by identity instead of content."""
        # Mapping would compare the values, but CellData objects are
        # not compared by content, so equal trees would differ.
        if self is other:
            return True
        return NotImplemented

    def __repr__(self) -> str:
        """Return a representation that shows the nested content."""
        return f"{type(self).__name__}({self._items!r})"

    def __copy__(self) -> CellDataTree:
        """Make ``copy.copy`` behave like the ``copy`` method."""
        return self.copy()

    def __getstate__(self) -> tuple[dict[str, Any]]:
        """Return the state used by pickle and ``copy.deepcopy``."""
        # Needed by pickle protocols 0 and 1 for a class with slots.
        return (self._items,)

    def __setstate__(self, state: tuple[dict[str, Any]]) -> None:
        """Restore the state without checking the values again."""
        self._items = state[0]

    def setdefault(
        self,
        key: str,
        default: object = None,
    ) -> CellData | CellDataTree:
        """
        Return the item for a key, adding the default if it is missing.

        Args:
            key: The key to look up.
            default: The value to convert and store if the key is
                missing.

        Returns:
            The stored object, which is not ``default`` itself.
        """
        # MutableMapping would return the unconverted default.
        if key not in self:
            self[key] = default
        return self[key]

    def popitem(self) -> tuple[str, CellData | CellDataTree]:
        """
        Remove and return the last item, as a ``dict`` does.

        Returns:
            The removed key and its object.

        Raises:
            KeyError: If the tree is empty.
        """
        return self._items.popitem()

    def copy(self) -> CellDataTree:
        """
        Return a copy of the whole tree.

        Returns:
            A new tree in which every subtree and ``CellData`` is a
            copy.
        """
        result = CellDataTree()
        # Items are copied directly, so copying never fails because a
        # CellData was changed after it was stored.
        for key, item in self._items.items():
            result._items[key] = item.copy()
        return result

    @staticmethod
    def _convert(value: object) -> CellData | CellDataTree:
        """Turn an input value into an object that a tree can store."""
        if isinstance(value, Mapping):
            return CellDataTree(value)
        if isinstance(value, CellData):
            if "value" in value:
                check_cell_value(value.value)
            return value.copy()
        check_cell_value(value)
        return CellData(value=value)
