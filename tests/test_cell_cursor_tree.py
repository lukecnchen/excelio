"""Unit tests for excelio.cell_cursor_tree."""

from __future__ import annotations

import copy
import datetime
import doctest
import io
import operator
from collections import (
    OrderedDict,
    UserDict,
)
from collections.abc import (
    Callable,
    Mapping,
    MutableMapping,
)
from types import MappingProxyType
from typing import Final

import openpyxl
import pytest
from openpyxl.comments import Comment
from openpyxl.styles import Font
from openpyxl.workbook import Workbook
from openpyxl.worksheet.worksheet import Worksheet

import excelio
from excelio import cell_cursor_tree as cell_cursor_tree_module
from excelio.cell_cursor import CellCursor
from excelio.cell_cursor_tree import CellCursorTree
from excelio.cell_data import CellData
from excelio.cell_data_tree import CellDataTree
from excelio.coordinate import Coordinate
from excelio.offset import Offset


_RED: Final[str] = "00FF0000"
_BLUE: Final[str] = "000000FF"

# These are the errors that a rejected write can raise.
_WRITE_ERRORS: Final[tuple[type[Exception], ...]] = (
    AttributeError,
    TypeError,
    ValueError,
)

# A source with a subtree in the middle of the offset chain.
_LAYOUT: Final[Mapping[str, object]] = MappingProxyType(
    {
        "date": "A2",
        "info": {"tech": "col=1", "cost": "col=1"},
        "note": "col=1",
    }
)
_LAYOUT_COORDINATES: Final[Mapping[str, object]] = MappingProxyType(
    {"date": "A2", "info": {"tech": "B2", "cost": "C2"}, "note": "D2"}
)
# A value for every cursor of the standard layout.
_FULL_DATA: Final[Mapping[str, object]] = MappingProxyType(
    {"date": 1, "info": {"tech": 2, "cost": 3}, "note": 4}
)


@pytest.fixture
def sheet() -> Worksheet:
    """Return an empty worksheet in a new workbook."""
    return openpyxl.Workbook().active


@pytest.fixture
def tree(sheet: Worksheet) -> CellCursorTree:
    """Return a tree with the standard layout."""
    return CellCursorTree(_LAYOUT, sheet=sheet)


def _coordinates(tree: CellCursorTree) -> dict[str, object]:
    """Return the positions of a tree using only its public API."""
    result: dict[str, object] = {}
    for key, item in tree.items():
        if isinstance(item, CellCursorTree):
            result[key] = _coordinates(item)
        else:
            result[key] = str(item.coordinate)
    return result


def _values(sheet: Worksheet, *addresses: str) -> list[object]:
    """Return the values of some cells."""
    return [sheet[address].value for address in addresses]


def _cell_count(sheet: Worksheet) -> int:
    """Return how many cells the sheet has created."""
    # openpyxl has no public way to count cells without creating them.
    return len(sheet._cells)


def _reload(workbook: Workbook) -> Workbook:
    """Save a workbook to memory and load it again."""
    stream = io.BytesIO()
    workbook.save(stream)
    stream.seek(0)
    return openpyxl.load_workbook(stream)


def _notes(error: BaseException) -> list[str]:
    """Return the notes that were added to an exception."""
    return getattr(error, "__notes__", [])


# Resolving positions


def test_relative_positions_continue_through_subtrees(
    tree: CellCursorTree,
) -> None:
    """The position after a subtree follows its last position."""
    assert _coordinates(tree) == _LAYOUT_COORDINATES


@pytest.mark.parametrize(
    ("leaf", "expected"),
    [
        ("E5", "E5"),
        ("e5", "E5"),
        (Coordinate("AA10"), "AA10"),
        ("XFD1048576", "XFD1048576"),
        ("col=1", "D3"),
        ("row=1", "C4"),
        ("col=-2", "A3"),
        ("row=-2,col=-2", "A1"),
        (" col = 1 , row = 1 ", "D4"),
        ("col=0", "C3"),
        (Offset(), "C3"),
        (Offset(row=2, col=3), "F5"),
    ],
    ids=repr,
)
def test_every_kind_of_leaf_is_resolved(
    sheet: Worksheet,
    leaf: object,
    expected: str,
) -> None:
    """Absolute leaves stand alone and relative ones are applied."""
    result = CellCursorTree({"start": "C3", "next": leaf}, sheet=sheet)

    assert str(result["next"].coordinate) == expected


def test_cursor_leaf_is_an_absolute_position(sheet: Worksheet) -> None:
    """A CellCursor contributes its coordinate."""
    source = {
        "a": "C3",
        "b": CellCursor(sheet, "F7"),
        "c": "col=1",
    }

    result = CellCursorTree(source, sheet=sheet)

    assert _coordinates(result) == {"a": "C3", "b": "F7", "c": "G7"}


def test_absolute_leaf_restarts_the_chain(sheet: Worksheet) -> None:
    """Offsets after an absolute leaf start from it."""
    source = {"a": "B2", "b": "row=1", "c": "H10", "d": "col=1"}

    result = CellCursorTree(source, sheet=sheet)

    assert _coordinates(result) == {
        "a": "B2",
        "b": "B3",
        "c": "H10",
        "d": "I10",
    }


def test_chain_passes_through_many_levels(sheet: Worksheet) -> None:
    """Depth does not interrupt the chain."""
    source = {
        "a": {"b": {"c": {"d": "A1"}, "e": "col=1"}},
        "f": {"g": "col=1"},
        "h": "col=1",
    }

    result = CellCursorTree(source, sheet=sheet)

    assert _coordinates(result) == {
        "a": {"b": {"c": {"d": "A1"}, "e": "B1"}},
        "f": {"g": "C1"},
        "h": "D1",
    }


def test_empty_subtrees_do_not_affect_the_chain(sheet: Worksheet) -> None:
    """An empty level holds no position."""
    source = {"x": {}, "a": "A1", "b": {"c": {}}, "d": "col=1"}

    result = CellCursorTree(source, sheet=sheet)

    assert _coordinates(result) == {
        "x": {},
        "a": "A1",
        "b": {"c": {}},
        "d": "B1",
    }


def test_order_of_the_source_decides_the_positions(
    sheet: Worksheet,
) -> None:
    """The same items in another order give other positions."""
    first = CellCursorTree(
        {"a": "A1", "b": "col=1", "c": "row=1"},
        sheet=sheet,
    )
    second = CellCursorTree(
        {"a": "A1", "c": "row=1", "b": "col=1"},
        sheet=sheet,
    )

    assert _coordinates(first) == {"a": "A1", "b": "B1", "c": "B2"}
    assert _coordinates(second) == {"a": "A1", "c": "A2", "b": "B2"}


def test_two_keys_can_point_at_the_same_cell(sheet: Worksheet) -> None:
    """Duplicate positions are allowed."""
    result = CellCursorTree({"a": "A1", "b": "col=0"}, sheet=sheet)

    assert _coordinates(result) == {"a": "A1", "b": "A1"}


def test_long_chain_is_resolved(sheet: Worksheet) -> None:
    """Many relative positions accumulate correctly."""
    source: dict[str, object] = {"k0": "A1"}
    source.update({f"k{i}": "row=1" for i in range(1, 500)})

    result = CellCursorTree(source, sheet=sheet)

    assert str(result["k499"].coordinate) == "A500"


# Construction arguments


@pytest.mark.parametrize(
    "factory",
    [dict, OrderedDict, UserDict, MappingProxyType],
    ids=lambda factory: factory.__name__,
)
def test_any_mapping_is_accepted(
    sheet: Worksheet,
    factory: Callable[[dict[str, object]], Mapping[str, object]],
) -> None:
    """Every kind of mapping works at every level."""
    source = factory({"a": "A1", "s": factory({"b": "col=1"})})

    result = CellCursorTree(source, sheet=sheet)

    assert _coordinates(result) == {"a": "A1", "s": {"b": "B1"}}


def test_tree_can_be_built_from_a_tree(
    sheet: Worksheet,
    tree: CellCursorTree,
) -> None:
    """A CellCursorTree is a valid source for the same sheet."""
    result = CellCursorTree(tree, sheet=sheet)

    assert result is not tree
    assert _coordinates(result) == _LAYOUT_COORDINATES


def test_tree_can_be_a_subtree_of_a_source(sheet: Worksheet) -> None:
    """Its positions are absolute and the chain continues."""
    child = CellCursorTree({"b": "D4"}, sheet=sheet)

    result = CellCursorTree({"s": child, "c": "col=1"}, sheet=sheet)

    assert _coordinates(result) == {"s": {"b": "D4"}, "c": "E4"}


@pytest.mark.parametrize("source", [{}, CellDataTree()], ids=["dict", "tree"])
def test_empty_tree_can_be_created(
    sheet: Worksheet,
    source: Mapping[str, object],
) -> None:
    """A tree without positions still has a sheet."""
    result = CellCursorTree(source, sheet=sheet)

    assert len(result) == 0
    assert not result
    assert result.sheet is sheet


def test_later_changes_to_the_source_have_no_effect(
    sheet: Worksheet,
) -> None:
    """Dicts and cursors of the source are not kept."""
    cursor = CellCursor(sheet, "A1")
    inner = {"b": "col=1"}
    source = {"a": cursor, "s": inner}
    result = CellCursorTree(source, sheet=sheet)

    cursor.move(Offset(row=5))
    inner["b"] = "Z9"
    source["c"] = "A1"

    assert _coordinates(result) == {"a": "A1", "s": {"b": "B1"}}


def test_creating_a_tree_creates_no_cells(sheet: Worksheet) -> None:
    """Positions do not touch the sheet."""
    CellCursorTree(_LAYOUT, sheet=sheet)

    assert _cell_count(sheet) == 0


def test_sheet_argument_is_required() -> None:
    """The sheet is never guessed, even from a cursor leaf."""
    sheet = openpyxl.Workbook().active

    with pytest.raises(TypeError):
        CellCursorTree({"a": CellCursor(sheet, "A1")})


@pytest.mark.parametrize(
    ("args", "kwargs"),
    [
        ((), {}),
        (({}, None), {}),
        ((), {"source": {}, "sheet": None}),
    ],
    ids=["nothing", "positional-sheet", "keyword-source"],
)
def test_unsupported_signature_is_rejected(
    args: tuple[object, ...],
    kwargs: dict[str, object],
) -> None:
    """The source is positional and the sheet is a keyword."""
    with pytest.raises(TypeError):
        CellCursorTree(*args, **kwargs)


@pytest.mark.parametrize(
    "value",
    [None, "Sheet", 1, object()],
    ids=lambda value: type(value).__name__,
)
def test_sheet_must_be_a_worksheet(value: object) -> None:
    """The sheet is checked even if the source is empty."""
    expected = f"openpyxl Worksheet, not {type(value).__name__}$"

    with pytest.raises(TypeError, match=expected):
        CellCursorTree({}, sheet=value)


@pytest.mark.parametrize(
    "source",
    [None, "A1", 1, [("a", "A1")], Coordinate("A1")],
    ids=lambda source: type(source).__name__,
)
def test_source_must_be_a_mapping(sheet: Worksheet, source: object) -> None:
    """Pairs and single positions are not trees."""
    expected = f"^source must be a mapping, not {type(source).__name__}$"

    with pytest.raises(TypeError, match=expected):
        CellCursorTree(source, sheet=sheet)


@pytest.mark.parametrize("key", [1, None, b"a", ("a",)], ids=repr)
@pytest.mark.parametrize("nested", [False, True], ids=["top", "nested"])
def test_keys_must_be_strings(
    sheet: Worksheet,
    key: object,
    nested: bool,
) -> None:
    """Keys are checked at every level."""
    source = {key: "A1"}

    with pytest.raises(TypeError, match="^keys must be str, not "):
        CellCursorTree({"s": source} if nested else source, sheet=sheet)


@pytest.mark.parametrize(
    "leaf",
    [
        None,
        1,
        1.5,
        True,
        b"A1",
        ["A1"],
        ("A1",),
        {"A1"},
        CellData(value="A1"),
        object(),
    ],
    ids=lambda leaf: type(leaf).__name__,
)
def test_unsupported_leaf_type_is_rejected(
    sheet: Worksheet,
    leaf: object,
) -> None:
    """The message names the location and the type."""
    expected = rf"^\['s'\]\['b'\]: .* not {type(leaf).__name__}$"

    with pytest.raises(TypeError, match=expected):
        CellCursorTree({"a": "A1", "s": {"b": leaf}}, sheet=sheet)


def test_data_tree_cannot_be_a_source(sheet: Worksheet) -> None:
    """Its leaves are CellData, which are not positions."""
    with pytest.raises(TypeError, match="not CellData$"):
        CellCursorTree(CellDataTree({"a": "A1"}), sheet=sheet)


@pytest.mark.parametrize(
    "text",
    [
        "",
        " ",
        "A",
        "1",
        "A0",
        "XFE1",
        "A1048577",
        "$A$1",
        " A1",
        "A1 ",
        "A1:B2",
        "Sheet!A1",
        "row",
        "row+=1",
        "col=+1",
        "row=1,row=2",
        "x=1",
        "A1,col=1",
        "nonsense",
    ],
    ids=ascii,
)
def test_text_that_is_not_a_position_is_rejected(
    sheet: Worksheet,
    text: str,
) -> None:
    """The message names the location and quotes the text."""
    with pytest.raises(ValueError) as error:
        CellCursorTree({"a": "A1", "b": text}, sheet=sheet)

    assert str(error.value) == (
        f"['b']: {text!r} is neither a coordinate nor an offset"
    )


@pytest.mark.parametrize(
    ("source", "location"),
    [
        ({"a": "col=1"}, r"\['a'\]"),
        ({"a": Offset(row=1)}, r"\['a'\]"),
        ({"a": "row=0"}, r"\['a'\]"),
        ({"x": {}, "a": "col=1", "b": "A1"}, r"\['a'\]"),
        ({"s": {"t": {"a": "col=1"}}}, r"\['s'\]\['t'\]\['a'\]"),
    ],
    ids=["string", "object", "zero", "after-empty", "nested"],
)
def test_first_position_must_be_absolute(
    sheet: Worksheet,
    source: dict[str, object],
    location: str,
) -> None:
    """There is nothing for a first offset to start from."""
    with pytest.raises(ValueError, match=f"^{location}: .*must be absolute"):
        CellCursorTree(source, sheet=sheet)


@pytest.mark.parametrize(
    ("start", "offset"),
    [
        ("A1", "row=-1"),
        ("A1", "col=-1"),
        ("XFD1", "col=1"),
        ("A1048576", "row=1"),
        ("C3", "row=1,col=-3"),
    ],
)
def test_position_outside_the_sheet_is_rejected(
    sheet: Worksheet,
    start: str,
    offset: str,
) -> None:
    """The error carries a note that names the location."""
    with pytest.raises(ValueError, match="out of range") as error:
        CellCursorTree({"a": start, "s": {"b": offset}}, sheet=sheet)

    assert _notes(error.value) == ["while resolving ['s']['b']"]


def test_cursor_of_another_sheet_is_rejected() -> None:
    """Every cursor must belong to the given sheet."""
    workbook = openpyxl.Workbook()
    other = workbook.create_sheet("Other")
    source = {"s": {"a": CellCursor(other, "A1")}}

    with pytest.raises(ValueError, match="'Other', not 'Sheet'$"):
        CellCursorTree(source, sheet=workbook.active)


def test_sheet_with_the_same_title_is_still_another_sheet() -> None:
    """Sheets are compared by identity, not by title."""
    first = openpyxl.Workbook().active
    second = openpyxl.Workbook().active

    with pytest.raises(ValueError, match="points into the sheet"):
        CellCursorTree({"a": CellCursor(first, "A1")}, sheet=second)


def test_tree_of_another_sheet_is_rejected(tree: CellCursorTree) -> None:
    """A source tree is held to the same rule."""
    other = openpyxl.Workbook().active

    with pytest.raises(ValueError, match="points into the sheet"):
        CellCursorTree(tree, sheet=other)


def test_self_referencing_source_cannot_be_read(sheet: Worksheet) -> None:
    """Pin current behavior: a cycle ends in RecursionError."""
    source: dict[str, object] = {}
    source["self"] = source

    with pytest.raises(RecursionError):
        CellCursorTree(source, sheet=sheet)


# Reading


def test_items_are_cursors_and_trees(tree: CellCursorTree) -> None:
    """Leaves are cursors and levels are trees."""
    assert type(tree["date"]) is CellCursor
    assert type(tree["info"]) is CellCursorTree
    assert type(tree["info"]["cost"]) is CellCursor


def test_every_cursor_uses_the_sheet_of_the_tree(
    sheet: Worksheet,
    tree: CellCursorTree,
) -> None:
    """The sheet is the same at every level."""
    assert tree.sheet is sheet
    assert tree["date"].sheet is sheet
    assert tree["info"].sheet is sheet
    assert tree["info"]["tech"].sheet is sheet


def test_keys_keep_their_order(tree: CellCursorTree) -> None:
    """Iteration follows the source."""
    assert list(tree) == ["date", "info", "note"]
    assert list(tree.keys()) == ["date", "info", "note"]
    assert len(tree) == 3


def test_each_read_returns_a_new_copy(tree: CellCursorTree) -> None:
    """Two reads never return the same object."""
    assert tree["date"] is not tree["date"]
    assert tree["info"] is not tree["info"]


_READERS: Final[dict[str, Callable[[CellCursorTree], list[object]]]] = {
    "getitem": lambda tree: [tree["date"], tree["info"], tree["note"]],
    "get": lambda tree: [tree.get(key) for key in tree],
    "values": lambda tree: list(tree.values()),
    "items": lambda tree: [item for _, item in tree.items()],
}


@pytest.mark.parametrize("read", _READERS.values(), ids=_READERS)
def test_moving_what_was_read_does_not_change_the_tree(
    tree: CellCursorTree,
    read: Callable[[CellCursorTree], list[object]],
) -> None:
    """No way of reading exposes the stored positions."""
    for item in read(tree):
        item.move(Offset(row=10))

    assert _coordinates(tree) == _LAYOUT_COORDINATES


def test_nested_reads_are_also_copies(tree: CellCursorTree) -> None:
    """Moving something deep inside a copy changes nothing."""
    child = tree["info"]

    child["cost"].move(Offset(row=1))
    child.move(Offset(row=2))
    tree["info"]["tech"].move_to("Z9")

    assert _coordinates(tree) == _LAYOUT_COORDINATES
    assert _coordinates(child) == {"tech": "B4", "cost": "C4"}


@pytest.mark.parametrize("key", ["missing", "Date", " date", 1, None])
def test_missing_key_raises_key_error(
    tree: CellCursorTree,
    key: object,
) -> None:
    """Lookups are exact."""
    with pytest.raises(KeyError):
        _ = tree[key]

    assert key not in tree
    assert tree.get(key) is None


def test_membership_does_not_copy(
    tree: CellCursorTree,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    """Testing for a key never builds a copy."""

    def fail(self: CellCursor) -> CellCursor:
        raise AssertionError("copy must not be called")

    monkeypatch.setattr(CellCursor, "copy", fail)

    assert "date" in tree
    assert "missing" not in tree
    assert list(tree) == ["date", "info", "note"]


# Immutability


def test_tree_is_a_read_only_mapping(tree: CellCursorTree) -> None:
    """The class is a Mapping without mutating methods."""
    assert isinstance(tree, Mapping)
    assert not isinstance(tree, MutableMapping)
    assert not isinstance(tree, dict)


@pytest.mark.parametrize(
    "operation",
    [
        lambda tree: tree.__setitem__("date", "A1"),
        lambda tree: tree.__delitem__("date"),
        lambda tree: tree.update({"date": "A1"}),
        lambda tree: tree.pop("date"),
        lambda tree: tree.popitem(),
        lambda tree: tree.clear(),
        lambda tree: tree.setdefault("new", "A1"),
        lambda tree: tree | {"new": "A1"},
    ],
    ids=[
        "setitem",
        "delitem",
        "update",
        "pop",
        "popitem",
        "clear",
        "setdefault",
        "or",
    ],
)
def test_positions_cannot_be_added_changed_or_removed(
    tree: CellCursorTree,
    operation: Callable[[CellCursorTree], object],
) -> None:
    """No mapping operation can alter the tree."""
    with pytest.raises((AttributeError, TypeError)):
        operation(tree)

    assert _coordinates(tree) == _LAYOUT_COORDINATES


@pytest.mark.parametrize("name", ["sheet", "extra"])
def test_attributes_cannot_be_assigned(
    sheet: Worksheet,
    tree: CellCursorTree,
    name: str,
) -> None:
    """The sheet is read-only and there are no other attributes."""
    with pytest.raises(AttributeError):
        setattr(tree, name, openpyxl.Workbook().active)

    assert tree.sheet is sheet
    assert not hasattr(tree, "__dict__")


# Equality, hashing, and representation


def test_tree_is_only_equal_to_itself(
    sheet: Worksheet,
    tree: CellCursorTree,
) -> None:
    """Positions are not compared."""
    same = tree
    twin = CellCursorTree(_LAYOUT, sheet=sheet)

    assert tree == same
    # != is tested on its own because it uses a different path.
    assert not tree != same  # noqa: SIM202
    assert tree != twin
    assert tree != tree.copy()
    assert tree != dict(tree)
    assert dict(_LAYOUT) != tree
    assert CellCursorTree({}, sheet=sheet) != {}


@pytest.mark.parametrize(
    "operation",
    [hash, lambda tree: {tree}, lambda tree: operator.lt(tree, tree)],
    ids=["hash", "set", "ordering"],
)
def test_tree_is_not_hashable_or_ordered(
    tree: CellCursorTree,
    operation: Callable[[CellCursorTree], object],
) -> None:
    """A movable tree cannot be a key."""
    with pytest.raises(TypeError):
        operation(tree)


def test_repr_shows_coordinates_and_the_sheet(tree: CellCursorTree) -> None:
    """The repr is compact and follows moves."""
    expected = (
        "CellCursorTree({'date': 'A2', 'info': {'tech': 'B2', "
        "'cost': 'C2'}, 'note': 'D2'}, sheet='Sheet')"
    )

    assert repr(tree) == expected
    assert str(tree) == expected

    tree.move(Offset(row=1))

    assert "'date': 'A3'" in repr(tree)


# Copying


@pytest.mark.parametrize(
    "duplicate",
    [CellCursorTree.copy, copy.copy],
    ids=["method", "copy"],
)
def test_copy_moves_independently(
    sheet: Worksheet,
    tree: CellCursorTree,
    duplicate: Callable[[CellCursorTree], CellCursorTree],
) -> None:
    """A copy shares the sheet but not the positions."""
    result = duplicate(tree)

    assert type(result) is CellCursorTree
    assert result is not tree
    assert result.sheet is sheet
    assert _coordinates(result) == _LAYOUT_COORDINATES

    result.move(Offset(row=1))
    tree.move(Offset(col=1))

    assert str(result["info"]["cost"].coordinate) == "C3"
    assert str(tree["info"]["cost"].coordinate) == "D2"


# Moving


@pytest.mark.parametrize(
    ("offset", "expected"),
    [
        (Offset(), ["A2", "B2", "C2", "D2"]),
        (Offset(row=1), ["A3", "B3", "C3", "D3"]),
        (Offset(row=-1), ["A1", "B1", "C1", "D1"]),
        (Offset(col=2), ["C2", "D2", "E2", "F2"]),
        (Offset(row=5, col=5), ["F7", "G7", "H7", "I7"]),
    ],
    ids=repr,
)
def test_move_shifts_every_cursor(
    tree: CellCursorTree,
    offset: Offset,
    expected: list[str],
) -> None:
    """The whole tree moves by the same amount."""
    result = tree.move(offset)

    positions = [
        tree["date"].coordinate,
        tree["info"]["tech"].coordinate,
        tree["info"]["cost"].coordinate,
        tree["note"].coordinate,
    ]
    assert result is None
    assert positions == expected


def test_moves_accumulate(tree: CellCursorTree) -> None:
    """Each move starts where the previous one ended."""
    for _ in range(10):
        tree.move(Offset(row=6))

    assert str(tree["note"].coordinate) == "D62"


@pytest.mark.parametrize(
    ("offset", "location"),
    [
        (Offset(col=-1), "['left']"),
        (Offset(col=1), "['s']['right']"),
        (Offset(row=-1), "['s']['right']"),
        (Offset(row=1), "['s']['bottom']"),
        (Offset(row=1, col=1), "['s']['right']"),
    ],
    ids=repr,
)
def test_failed_move_moves_nothing(
    sheet: Worksheet,
    offset: Offset,
    location: str,
) -> None:
    """One cursor at an edge stops the whole tree."""
    source = {
        "left": "A5",
        "middle": "E5",
        "s": {"right": "XFD1", "bottom": "E1048576"},
    }
    result = CellCursorTree(source, sheet=sheet)
    before = _coordinates(result)

    with pytest.raises(ValueError, match="out of range") as error:
        result.move(offset)

    assert _coordinates(result) == before
    assert _notes(error.value) == [f"while moving {location}"]


@pytest.mark.parametrize(
    "offset",
    ["row=1", None, (1, 0), 1, Coordinate("A1")],
    ids=repr,
)
def test_move_requires_an_offset(
    tree: CellCursorTree,
    offset: object,
) -> None:
    """Offset strings are not accepted."""
    with pytest.raises(TypeError, match="offset must be an Offset"):
        tree.move(offset)

    assert _coordinates(tree) == _LAYOUT_COORDINATES


def test_empty_tree_can_be_moved(sheet: Worksheet) -> None:
    """There is nothing that could leave the sheet."""
    CellCursorTree({"s": {}}, sheet=sheet).move(Offset(row=-100))


def test_moving_creates_no_cells(
    sheet: Worksheet,
    tree: CellCursorTree,
) -> None:
    """Only positions change."""
    tree.move(Offset(row=100))

    assert _cell_count(sheet) == 0


# Writing


@pytest.mark.parametrize(
    "factory",
    [CellDataTree, dict, UserDict, MappingProxyType],
    ids=lambda factory: factory.__name__,
)
def test_write_places_every_item(
    sheet: Worksheet,
    tree: CellCursorTree,
    factory: Callable[[dict[str, object]], Mapping[str, object]],
) -> None:
    """Items are paired with cursors by key."""
    data = factory(
        {"note": "n", "date": "d", "info": {"cost": 5, "tech": "t"}}
    )

    result = tree.write(data, ignore_missing=False)

    assert result is None
    assert _values(sheet, "A2", "B2", "C2", "D2") == ["d", "t", 5, "n"]
    assert _cell_count(sheet) == 4


def test_missing_items_are_left_alone(
    sheet: Worksheet,
    tree: CellCursorTree,
) -> None:
    """By default only the given keys are written."""
    sheet["B2"] = "keep"
    sheet["D2"] = "keep too"

    tree.write({"date": "d", "info": {"cost": 5}})

    assert _values(sheet, "A2", "B2", "C2", "D2") == [
        "d",
        "keep",
        5,
        "keep too",
    ]


@pytest.mark.parametrize(
    "data",
    [{}, {"info": {}}, CellDataTree()],
    ids=["dict", "empty-subtree", "tree"],
)
def test_empty_data_writes_nothing(
    sheet: Worksheet,
    tree: CellCursorTree,
    data: Mapping[str, object],
) -> None:
    """No cell is created when there is nothing to write."""
    tree.write(data)

    assert _cell_count(sheet) == 0


def test_none_empties_a_cell(
    sheet: Worksheet,
    tree: CellCursorTree,
) -> None:
    """None differs from a missing key."""
    sheet["A2"] = "old"

    tree.write({"date": None})

    assert sheet["A2"].value is None


def test_cell_data_styles_are_written_and_not_shared(
    sheet: Worksheet,
    tree: CellCursorTree,
) -> None:
    """Later changes to the data do not reach the sheet."""
    data = CellDataTree(
        {"date": CellData(value=1, font=Font(color=_RED), comment=None)}
    )

    tree.write(data)
    data["date"].font.color.rgb = _BLUE
    data["date"].value = 2

    assert sheet["A2"].value == 1
    assert sheet["A2"].font.color.rgb == _RED


def test_write_does_not_change_the_data(tree: CellCursorTree) -> None:
    """The caller's tree and dict stay as they were."""
    data = CellDataTree({"date": "d", "info": {"cost": 5}})
    items = (data["date"], data["info"])
    plain = {"date": "d", "info": {"cost": 5}}

    tree.write(data)
    tree.write(plain)

    assert (data["date"], data["info"]) == items
    assert list(data) == ["date", "info"]
    assert plain == {"date": "d", "info": {"cost": 5}}


def test_one_data_tree_can_be_written_row_by_row(
    sheet: Worksheet,
    tree: CellCursorTree,
) -> None:
    """The typical loop of changing data and moving the tree."""
    data = CellDataTree(
        {"date": CellData(value="a", comment=Comment("c", "x"))}
    )

    tree.write(data)
    tree.move(Offset(row=1))
    data["date"].value = "b"
    tree.write(data)

    assert _values(sheet, "A2", "A3") == ["a", "b"]
    assert sheet["A2"].comment is not sheet["A3"].comment


def test_later_item_wins_on_a_shared_cell(sheet: Worksheet) -> None:
    """The order of the cursor tree decides, not that of the data."""
    result = CellCursorTree({"first": "A1", "second": "A1"}, sheet=sheet)

    result.write({"second": "two", "first": "one"})

    assert sheet["A1"].value == "two"


def test_cells_are_written_in_tree_order(
    tree: CellCursorTree,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    """Writing follows the cursor tree, depth first."""
    order: list[str] = []
    original = CellCursor._apply

    def record(self: CellCursor, snapshot: CellData) -> None:
        order.append(str(self.coordinate))
        original(self, snapshot)

    monkeypatch.setattr(CellCursor, "_apply", record)

    tree.write({"note": 4, "info": {"cost": 3, "tech": 2}, "date": 1})

    assert order == ["A2", "B2", "C2", "D2"]


def test_written_content_survives_saving(
    sheet: Worksheet,
    tree: CellCursorTree,
) -> None:
    """The result can be saved and read back."""
    tree.write({"date": datetime.datetime(2025, 1, 15), "note": "n"})

    loaded = _reload(sheet.parent).active

    assert loaded["A2"].value == datetime.datetime(2025, 1, 15)
    assert loaded["D2"].value == "n"


# Extra keys, missing keys, and shape


@pytest.mark.parametrize(
    ("data", "location"),
    [
        ({"zzz": 1}, r"\['zzz'\]"),
        ({"date": 1, "info": {"zzz": 1}}, r"\['info'\]\['zzz'\]"),
        ({"Date": 1}, r"\['Date'\]"),
        ({"zzz": {}}, r"\['zzz'\]"),
    ],
    ids=["top", "nested", "case", "subtree"],
)
def test_extra_key_is_rejected(
    sheet: Worksheet,
    tree: CellCursorTree,
    data: dict[str, object],
    location: str,
) -> None:
    """An unknown key usually means a spelling mistake."""
    with pytest.raises(ValueError, match=f"^{location} is not in the cursor"):
        tree.write(data)

    assert _cell_count(sheet) == 0


def test_extra_keys_can_be_ignored(
    sheet: Worksheet,
    tree: CellCursorTree,
) -> None:
    """Extra keys are skipped at every level."""
    data = {"date": 1, "zzz": 2, "info": {"yyy": {"x": 1}, "cost": 3}}

    tree.write(data, ignore_extra=True)

    assert _values(sheet, "A2", "C2") == [1, 3]
    assert _cell_count(sheet) == 2


@pytest.mark.parametrize(
    ("data", "location"),
    [
        ({}, r"\['date'\]"),
        ({"date": 1}, r"\['info'\]"),
        ({"date": 1, "info": {"tech": 1}}, r"\['info'\]\['cost'\]"),
        ({"date": 1, "info": {"tech": 1, "cost": 2}}, r"\['note'\]"),
    ],
    ids=["first", "subtree", "nested", "last"],
)
def test_missing_key_can_be_required(
    sheet: Worksheet,
    tree: CellCursorTree,
    data: dict[str, object],
    location: str,
) -> None:
    """With ignore_missing off, the data must be complete."""
    with pytest.raises(ValueError, match=f"^{location} is missing"):
        tree.write(data, ignore_missing=False)

    assert _cell_count(sheet) == 0


def test_missing_subtree_is_skipped_as_a_whole(
    sheet: Worksheet,
    tree: CellCursorTree,
) -> None:
    """A subtree that is absent counts as entirely missing."""
    tree.write({"date": 1})

    assert _cell_count(sheet) == 1


def test_empty_subtree_needs_its_key_when_complete(
    sheet: Worksheet,
) -> None:
    """Even a level without cursors is a key of the tree."""
    result = CellCursorTree({"a": "A1", "s": {}}, sheet=sheet)

    result.write({"a": 1, "s": {}}, ignore_missing=False)
    with pytest.raises(ValueError, match="is missing"):
        result.write({"a": 1}, ignore_missing=False)


@pytest.mark.parametrize(
    ("data", "message"),
    [
        ({"date": {"x": 1}}, r"^\['date'\] is a single cursor"),
        ({"date": {}}, r"^\['date'\] is a single cursor"),
        ({"info": 1}, r"^\['info'\] is a subtree of cursors"),
        ({"info": None}, r"^\['info'\] is a subtree of cursors"),
        (
            {"info": CellData(value=1)},
            r"^\['info'\] is a subtree of cursors",
        ),
        (
            {"info": {"cost": {}}},
            r"^\['info'\]\['cost'\] is a single cursor",
        ),
    ],
    ids=["dict", "empty-dict", "value", "none", "data", "nested"],
)
def test_shape_mismatch_is_rejected(
    sheet: Worksheet,
    tree: CellCursorTree,
    data: dict[str, object],
    message: str,
) -> None:
    """A subtree never matches a single cell."""
    with pytest.raises(TypeError, match=message):
        tree.write(data)

    assert _cell_count(sheet) == 0


@pytest.mark.parametrize(
    "data",
    [None, "x", 1, [("date", 1)], CellData(value=1)],
    ids=lambda data: type(data).__name__,
)
def test_data_must_be_a_mapping(
    tree: CellCursorTree,
    data: object,
) -> None:
    """Pairs and single cells are not accepted."""
    expected = f"CellDataTree or a mapping, not {type(data).__name__}$"

    with pytest.raises(TypeError, match=expected):
        tree.write(data)


def test_cursor_tree_cannot_be_written_as_data(
    tree: CellCursorTree,
) -> None:
    """Its leaves are cursors, which are not cell values."""
    with pytest.raises(TypeError, match="cannot store a CellCursor"):
        tree.write(tree)


# Flags


@pytest.mark.parametrize(
    "method",
    [CellCursorTree.write, CellCursorTree.check_write],
    ids=["write", "check_write"],
)
@pytest.mark.parametrize(
    "name",
    ["ignore_extra", "ignore_missing", "ignore_unknown"],
)
@pytest.mark.parametrize("flag", [0, 1, None, "True"], ids=repr)
def test_flags_must_be_bools(
    sheet: Worksheet,
    tree: CellCursorTree,
    method: Callable[..., None],
    name: str,
    flag: object,
) -> None:
    """Truthy values are rejected, even with nothing to write."""
    with pytest.raises(TypeError, match=f"^{name} must be a bool"):
        method(tree, {}, **{name: flag})

    assert _cell_count(sheet) == 0


@pytest.mark.parametrize(
    "method",
    [CellCursorTree.write, CellCursorTree.check_write],
    ids=["write", "check_write"],
)
def test_flags_are_keyword_only(
    tree: CellCursorTree,
    method: Callable[..., None],
) -> None:
    """Flags cannot be passed by position."""
    with pytest.raises(TypeError):
        method(tree, {}, True)


def test_unknown_attributes_can_be_ignored(
    sheet: Worksheet,
    tree: CellCursorTree,
) -> None:
    """The flag is applied to every cursor."""
    data = {
        "date": CellData(value=1, custom=1),
        "info": {"cost": CellData(value=2, other=2)},
    }

    tree.write(data, ignore_unknown=True)

    assert _values(sheet, "A2", "C2") == [1, 2]


def test_ignore_unknown_does_not_ignore_keys(tree: CellCursorTree) -> None:
    """The three flags are independent."""
    with pytest.raises(ValueError, match="is not in the cursor tree"):
        tree.write({"zzz": 1}, ignore_unknown=True)


# All or nothing


# Each case fails at the last cursor, after valid earlier items.
_LATE_FAILURES: Final[dict[str, tuple[object, type[Exception]]]] = {
    "unknown": (CellData(value=1, custom=1), AttributeError),
    "style": (CellData(value=1, font="red"), TypeError),
    "shape": ({"x": 1}, TypeError),
}


@pytest.mark.parametrize(
    ("last", "error"),
    _LATE_FAILURES.values(),
    ids=_LATE_FAILURES,
)
def test_failure_in_the_last_item_writes_nothing(
    sheet: Worksheet,
    tree: CellCursorTree,
    last: object,
    error: type[Exception],
) -> None:
    """Every item is checked before the first cell is written."""
    sheet["A2"] = "old"
    data = {"date": "new", "info": {"tech": "t", "cost": 5}, "note": last}

    with pytest.raises(error):
        tree.write(data)

    assert sheet["A2"].value == "old"
    assert _cell_count(sheet) == 1


@pytest.mark.parametrize(
    "bad",
    [[1], float("nan"), "bad\x01", datetime.time(1, tzinfo=datetime.UTC)],
    ids=["list", "nan", "character", "time-zone"],
)
def test_value_changed_after_storing_is_checked_again(
    sheet: Worksheet,
    tree: CellCursorTree,
    bad: object,
) -> None:
    """A CellData that became invalid stops the whole write."""
    data = CellDataTree({"date": 1, "note": 2})
    data["note"].value = bad

    with pytest.raises((TypeError, ValueError)) as error:
        tree.write(data)

    assert _notes(error.value) == ["while checking ['note']"]
    assert _cell_count(sheet) == 0


def test_merged_cell_stops_the_whole_write(sheet: Worksheet) -> None:
    """The merged state of every target is checked first."""
    sheet.merge_cells("C1:D1")
    result = CellCursorTree({"a": "A1", "s": {"b": "D1"}}, sheet=sheet)
    count = _cell_count(sheet)

    with pytest.raises(ValueError, match="merged range") as error:
        result.write({"a": 1, "s": {"b": 2}})

    assert _notes(error.value) == ["while checking ['s']['b']"]
    # Count first: reading sheet["A1"] would create that cell.
    assert _cell_count(sheet) == count
    assert sheet["A1"].value is None

    result.write({"a": 1})
    assert sheet["A1"].value == 1


@pytest.mark.parametrize(
    ("data", "error"),
    [
        ({"note": CellData(value=1, custom=1)}, AttributeError),
        ({"note": CellData(font="red")}, TypeError),
    ],
    ids=["attribute", "type"],
)
def test_cell_errors_name_the_key_in_a_note(
    tree: CellCursorTree,
    data: dict[str, object],
    error: type[Exception],
) -> None:
    """The original message is kept and a note is added."""
    with pytest.raises(error) as caught:
        tree.write(data)

    assert "['note']" not in str(caught.value)
    assert _notes(caught.value) == ["while checking ['note']"]


@pytest.mark.parametrize(
    ("value", "error"),
    [
        ([1], TypeError),
        (object(), TypeError),
        (float("nan"), ValueError),
        ("bad\x01", ValueError),
        (datetime.time(1, tzinfo=datetime.UTC), ValueError),
        ((number for number in range(3)), TypeError),
    ],
    ids=["list", "object", "nan", "character", "time-zone", "generator"],
)
@pytest.mark.parametrize("wrapped", [False, True], ids=["dict", "tree"])
def test_invalid_value_names_the_key(
    sheet: Worksheet,
    tree: CellCursorTree,
    value: object,
    error: type[Exception],
    wrapped: bool,
) -> None:
    """A bad value in a plain dict is located as well."""
    inner: Mapping[str, object] = {"cost": value}
    if wrapped:
        inner = MappingProxyType(inner)

    with pytest.raises(error) as caught:
        tree.write({"date": 1, "info": inner})

    assert _notes(caught.value) == ["while checking ['info']['cost']"]
    assert _cell_count(sheet) == 0


def _cyclic() -> dict[str, object]:
    """Return a dict that contains itself."""
    result: dict[str, object] = {}
    result["self"] = result
    return result


@pytest.mark.parametrize(
    "skipped",
    [
        [1],
        float("nan"),
        object(),
        {1: "non-string key"},
        {"deeper": [1]},
        CellData(value=[1], font="red", custom=1),
        _cyclic(),
    ],
    ids=["list", "nan", "object", "bad-key", "nested", "data", "cycle"],
)
@pytest.mark.parametrize("nested", [False, True], ids=["top", "nested"])
def test_skipped_content_is_not_looked_at(
    sheet: Worksheet,
    tree: CellCursorTree,
    skipped: object,
    nested: bool,
) -> None:
    """Whatever is under an ignored key cannot cause an error."""
    data: dict[str, object] = {"date": 1}
    if nested:
        data["info"] = {"zzz": skipped, "cost": 2}
    else:
        data["zzz"] = skipped

    tree.check_write(data, ignore_extra=True)
    tree.write(data, ignore_extra=True)

    assert sheet["A2"].value == 1
    assert _cell_count(sheet) == (2 if nested else 1)


@pytest.mark.parametrize("key", [1, None, b"date", ("date",)], ids=repr)
@pytest.mark.parametrize("nested", [False, True], ids=["top", "nested"])
def test_non_string_key_is_rejected_unless_ignored(
    sheet: Worksheet,
    tree: CellCursorTree,
    key: object,
    nested: bool,
) -> None:
    """Such a key is a TypeError, or skipped like any extra key."""
    data = {"info": {key: 1}} if nested else {key: 1}

    with pytest.raises(TypeError) as caught:
        tree.write(data)

    # match= would also search the notes, so compare them separately.
    assert str(caught.value) == f"keys must be str, not {type(key).__name__}"
    notes = ["while checking ['info']"] if nested else []
    assert _notes(caught.value) == notes

    tree.write(data, ignore_extra=True)

    assert _cell_count(sheet) == 0


def test_data_is_not_converted_to_a_data_tree(
    tree: CellCursorTree,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    """A plain dict is matched as it is."""

    def fail(self: CellDataTree, source: object = None) -> None:
        raise AssertionError("no CellDataTree is needed")

    monkeypatch.setattr(CellDataTree, "__init__", fail)

    tree.write(_FULL_DATA)


# Checking without writing


_BAD_WRITES: Final[dict[str, tuple[object, dict[str, object]]]] = {
    "extra": ({"zzz": 1}, {}),
    "missing": ({}, {"ignore_missing": False}),
    "shape": ({"info": 1}, {}),
    "not-mapping": (1, {}),
    "value": ({"date": [1]}, {}),
    "unknown": ({"note": CellData(custom=1)}, {}),
    "style": ({"note": CellData(font="red")}, {}),
    "flag": ({}, {"ignore_extra": 1}),
}


@pytest.mark.parametrize(
    ("data", "options"),
    _BAD_WRITES.values(),
    ids=_BAD_WRITES,
)
def test_check_write_raises_exactly_like_write(
    sheet: Worksheet,
    tree: CellCursorTree,
    data: object,
    options: dict[str, object],
) -> None:
    """Type, message, and notes are the same."""
    with pytest.raises(_WRITE_ERRORS) as checked:
        tree.check_write(data, **options)
    with pytest.raises(_WRITE_ERRORS) as written:
        tree.write(data, **options)

    assert type(checked.value) is type(written.value)
    assert str(checked.value) == str(written.value)
    assert _notes(checked.value) == _notes(written.value)
    assert _cell_count(sheet) == 0


def test_successful_check_writes_nothing(
    sheet: Worksheet,
    tree: CellCursorTree,
) -> None:
    """A passing check creates no cell."""
    data = {"date": 1, "info": {"tech": 2, "cost": 3}, "note": 4}

    result = tree.check_write(data, ignore_missing=False)

    assert result is None
    assert _cell_count(sheet) == 0
    assert _coordinates(tree) == _LAYOUT_COORDINATES


# Each cell is checked exactly once


@pytest.fixture
def calls(monkeypatch: pytest.MonkeyPatch) -> dict[str, int]:
    """Count how often cursors check and write."""
    counts = {"prepare": 0, "apply": 0}
    prepare = CellCursor._prepare
    apply = CellCursor._apply

    def count_prepare(
        self: CellCursor,
        data: object,
        ignore_unknown: object,
    ) -> CellData:
        counts["prepare"] += 1
        return prepare(self, data, ignore_unknown)

    def count_apply(self: CellCursor, snapshot: CellData) -> None:
        counts["apply"] += 1
        apply(self, snapshot)

    monkeypatch.setattr(CellCursor, "_prepare", count_prepare)
    monkeypatch.setattr(CellCursor, "_apply", count_apply)
    return counts


def test_write_checks_each_cell_once(
    tree: CellCursorTree,
    calls: dict[str, int],
) -> None:
    """Four cells mean four checks and four writes."""
    tree.write(_FULL_DATA)

    assert calls == {"prepare": 4, "apply": 4}


def test_check_write_never_writes(
    tree: CellCursorTree,
    calls: dict[str, int],
) -> None:
    """Checking prepares each cell once."""
    tree.check_write(_FULL_DATA)

    assert calls == {"prepare": 4, "apply": 0}


def test_failed_write_applies_nothing(
    tree: CellCursorTree,
    calls: dict[str, int],
) -> None:
    """No cell is written, even those that were already checked."""
    data = {"date": 1, "note": CellData(font="red")}

    with pytest.raises(TypeError):
        tree.write(data)

    assert calls == {"prepare": 2, "apply": 0}


def test_only_matched_cells_are_checked(
    tree: CellCursorTree,
    calls: dict[str, int],
) -> None:
    """Missing and ignored keys cause no work."""
    tree.write({"date": 1, "zzz": 2}, ignore_extra=True)

    assert calls == {"prepare": 1, "apply": 1}


# Public API and documentation


def test_docstring_examples_are_correct() -> None:
    """Every example in the module docstrings runs as written."""
    result = doctest.testmod(cell_cursor_tree_module)

    assert result.attempted > 0
    assert result.failed == 0


def test_package_exports_the_class() -> None:
    """The top-level package exposes CellCursorTree."""
    assert excelio.CellCursorTree is CellCursorTree
    assert "CellCursorTree" in excelio.__all__
