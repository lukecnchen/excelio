"""Unit tests for excelio.cell_data_tree and the shared value check."""

from __future__ import annotations

import copy
import datetime
import doctest
import operator
import pickle
from collections import (
    OrderedDict,
    UserDict,
)
from collections.abc import (
    Callable,
    MutableMapping,
)
from decimal import Decimal
from fractions import Fraction
from types import MappingProxyType
from typing import Final

import openpyxl
import pytest
from openpyxl.cell.rich_text import (
    CellRichText,
    TextBlock,
)
from openpyxl.cell.text import InlineFont
from openpyxl.styles import Font
from openpyxl.worksheet.formula import ArrayFormula

import excelio
from excelio import cell_data_tree as cell_data_tree_module
from excelio._internal import cell_value as cell_value_module
from excelio._internal.cell_value import check_cell_value
from excelio.cell_cursor import CellCursor
from excelio.cell_data import CellData
from excelio.cell_data_tree import CellDataTree
from excelio.coordinate import Coordinate
from excelio.offset import Offset


_RED: Final[str] = "00FF0000"
_BLUE: Final[str] = "000000FF"

_VALID_VALUES: Final[list[object]] = [
    None,
    "",
    "text",
    "中文\n第二行\t",
    "=SUM(A1:A3)",
    "#N/A",
    b"bytes",
    0,
    -1,
    10**20,
    1.5,
    -0.0,
    True,
    False,
    Decimal("1.5"),
    datetime.date(2025, 1, 15),
    datetime.datetime(2025, 1, 15, 8, 30),
    datetime.time(8, 30),
    datetime.timedelta(hours=5),
]

_UNSUPPORTED_VALUES: Final[list[object]] = [
    [1],
    [],
    (1,),
    {1},
    frozenset(),
    bytearray(b"a"),
    object(),
    1j,
    Fraction(1, 2),
    range(3),
    Offset(),
    Font(),
]

_INVALID_VALUES: Final[list[object]] = [
    float("nan"),
    float("inf"),
    float("-inf"),
    Decimal("NaN"),
    Decimal("sNaN"),
    Decimal("Infinity"),
    "bad\x00",
    "bad\x01",
    "bad\x1f",
    b"\xff",
    datetime.datetime(2025, 1, 1, tzinfo=datetime.UTC),
    datetime.datetime(
        2025,
        1,
        1,
        tzinfo=datetime.timezone(datetime.timedelta(hours=8)),
    ),
    datetime.time(8, 30, tzinfo=datetime.UTC),
]

# Each of these stores one value under the key "a" in some way.
_STORERS: Final[dict[str, Callable[[CellDataTree, object], object]]] = {
    "setitem": lambda tree, value: tree.__setitem__("a", value),
    "update-dict": lambda tree, value: tree.update({"a": value}),
    "update-keyword": lambda tree, value: tree.update(a=value),
}


def _type_name(value: object) -> str:
    """Return a readable test id for a value."""
    return type(value).__name__


def _plain(tree: CellDataTree) -> dict[str, object]:
    """Convert a tree into dicts that can be compared with ==."""
    result: dict[str, object] = {}
    for key, item in tree.items():
        if isinstance(item, CellDataTree):
            result[key] = _plain(item)
        else:
            result[key] = dict(item.items())
    return result


def _sample() -> CellDataTree:
    """Return a tree with three levels and one styled cell."""
    return CellDataTree(
        {
            "name": CellData(value="Pump", font=Font(color=_RED)),
            "info": {"cost": 5, "more": {"note": None}},
        }
    )


# The shared value check


@pytest.mark.parametrize("value", _VALID_VALUES, ids=repr)
def test_check_accepts_supported_values(value: object) -> None:
    """The check returns nothing for a value that a cell can hold."""
    assert check_cell_value(value) is None


@pytest.mark.parametrize(
    "value",
    [
        CellRichText([TextBlock(InlineFont(b=True), "bold"), " x"]),
        ArrayFormula("A1:A2", "=B1:B2"),
        Coordinate("A1"),
    ],
    ids=_type_name,
)
def test_check_accepts_special_openpyxl_values(value: object) -> None:
    """Rich text, array formulas, and str subclasses are values."""
    assert check_cell_value(value) is None


@pytest.mark.parametrize("value", _UNSUPPORTED_VALUES, ids=_type_name)
def test_check_raises_type_error_for_unsupported_types(
    value: object,
) -> None:
    """An unsupported type is a TypeError that names the type."""
    expected = f"^a cell cannot store a {type(value).__name__}$"

    with pytest.raises(TypeError, match=expected):
        check_cell_value(value)


@pytest.mark.parametrize("value", _INVALID_VALUES, ids=repr)
def test_check_raises_value_error_for_invalid_content(
    value: object,
) -> None:
    """A supported type with unusable content is a ValueError."""
    with pytest.raises(ValueError):
        check_cell_value(value)


@pytest.mark.parametrize(
    ("value", "message"),
    [
        (float("nan"), "^a cell cannot store nan$"),
        (
            datetime.time(1, tzinfo=datetime.UTC),
            "^a cell cannot store a time zone: ",
        ),
    ],
    ids=["nan", "time-zone"],
)
def test_check_messages_explain_the_problem(
    value: object,
    message: str,
) -> None:
    """The messages say what cannot be stored."""
    with pytest.raises(ValueError, match=message):
        check_cell_value(value)


def test_check_adds_no_cells_to_the_trial_sheet() -> None:
    """Trial cells are never attached, so memory does not grow."""
    for value in _VALID_VALUES:
        check_cell_value(value)

    # openpyxl has no public way to count cells without creating them.
    assert len(cell_value_module._TRIAL_SHEET._cells) == 0


# Construction


@pytest.mark.parametrize(
    "arguments",
    [(), (None,), ({},), (CellDataTree(),)],
    ids=["no-argument", "none", "dict", "tree"],
)
def test_empty_tree_can_be_created(arguments: tuple[object, ...]) -> None:
    """There are several ways to create an empty tree."""
    tree = CellDataTree(*arguments)

    assert len(tree) == 0
    assert not tree
    assert list(tree) == []
    assert repr(tree) == "CellDataTree({})"


def test_nested_dict_is_converted_at_every_level() -> None:
    """Values become CellData and dicts become subtrees."""
    tree = CellDataTree({"a": "x", "b": {"c": 1, "d": {"e": None}}})

    assert type(tree["a"]) is CellData
    assert type(tree["b"]) is CellDataTree
    assert type(tree["b"]["c"]) is CellData
    assert type(tree["b"]["d"]) is CellDataTree
    assert _plain(tree) == {
        "a": {"value": "x"},
        "b": {"c": {"value": 1}, "d": {"e": {"value": None}}},
    }


@pytest.mark.parametrize(
    "factory",
    [dict, OrderedDict, UserDict, MappingProxyType, CellDataTree],
    ids=lambda factory: factory.__name__,
)
def test_any_mapping_is_accepted(
    factory: Callable[[dict[str, object]], object],
) -> None:
    """Every kind of mapping becomes a tree, also when nested."""
    source = factory({"inner": factory({"a": 1})})

    tree = CellDataTree(source)

    assert type(tree["inner"]) is CellDataTree
    assert tree["inner"]["a"].value == 1


def test_empty_dict_value_becomes_an_empty_subtree() -> None:
    """An empty level is allowed."""
    tree = CellDataTree({"a": {}})

    assert type(tree["a"]) is CellDataTree
    assert len(tree["a"]) == 0


@pytest.mark.parametrize(
    "source",
    [1, "ab", [("a", 1)], (("a", 1),), CellData(value=1), object()],
    ids=_type_name,
)
def test_source_must_be_a_mapping(source: object) -> None:
    """Pairs and other objects are not accepted."""
    expected = f"^source must be a mapping, not {type(source).__name__}$"

    with pytest.raises(TypeError, match=expected):
        CellDataTree(source)


@pytest.mark.parametrize(
    ("args", "kwargs"),
    [
        (({}, {}), {}),
        ((), {"a": 1}),
        ((), {"source": {}}),
    ],
    ids=["two-arguments", "keyword-item", "keyword-source"],
)
def test_unsupported_signature_is_rejected(
    args: tuple[object, ...],
    kwargs: dict[str, object],
) -> None:
    """Only one positional source is accepted."""
    with pytest.raises(TypeError):
        CellDataTree(*args, **kwargs)


def test_self_referencing_dict_cannot_be_converted() -> None:
    """Pin current behavior: a cycle ends in RecursionError."""
    source: dict[str, object] = {}
    source["self"] = source

    with pytest.raises(RecursionError):
        CellDataTree(source)


# Keys


@pytest.mark.parametrize(
    "key",
    [1, None, 1.5, True, b"a", ("a",), frozenset()],
    ids=repr,
)
@pytest.mark.parametrize(
    "operation",
    [
        lambda key: CellDataTree({key: 1}),
        lambda key: CellDataTree({"level": {key: 1}}),
        lambda key: CellDataTree().__setitem__(key, 1),
        lambda key: CellDataTree().setdefault(key, 1),
        lambda key: CellDataTree().update({key: 1}),
    ],
    ids=["init", "nested", "setitem", "setdefault", "update"],
)
def test_key_must_be_a_string(
    key: object,
    operation: Callable[[object], object],
) -> None:
    """Every way of adding a key checks its type."""
    with pytest.raises(TypeError, match="^keys must be str, not "):
        operation(key)


@pytest.mark.parametrize(
    "key",
    [
        "",
        " ",
        "_private",
        "__class__",
        "items",
        "keys",
        "get",
        "copy",
        "popitem",
        "value",
        "中文",
        "with space",
        Coordinate("A1"),
    ],
    ids=ascii,
)
def test_any_string_can_be_a_key(key: str) -> None:
    """Keys never collide with methods because [] is used."""
    tree = CellDataTree({key: 1})

    assert key in tree
    assert tree[key].value == 1
    assert callable(tree.items)
    assert callable(tree.copy)


# Values


@pytest.mark.parametrize("value", _VALID_VALUES, ids=repr)
def test_plain_value_becomes_cell_data(value: object) -> None:
    """The new CellData holds only the value."""
    tree = CellDataTree({"a": value})

    assert type(tree["a"]) is CellData
    assert list(tree["a"].keys()) == ["value"]
    assert type(tree["a"].value) is type(value)
    assert tree["a"].value == value


def test_none_differs_from_an_absent_key() -> None:
    """None is stored as a value, to empty a cell."""
    tree = CellDataTree({"a": None})

    assert "a" in tree
    assert "value" in tree["a"]
    assert tree["a"].value is None
    assert "b" not in tree


@pytest.mark.parametrize(
    "data",
    [
        CellData(),
        CellData(font=Font(bold=True)),
        CellData(value="v", font=Font(bold=True)),
    ],
    ids=["empty", "style-only", "value-and-style"],
)
def test_cell_data_keeps_exactly_its_attributes(data: CellData) -> None:
    """No value is added to data that has none."""
    tree = CellDataTree({"a": data})

    assert list(tree["a"].keys()) == list(data.keys())
    assert tree["a"] is not data


def test_other_attributes_are_not_checked() -> None:
    """Only the value is checked; the rest is left to writing."""
    data = CellData(value=1, font="not a font", custom=[1])

    tree = CellDataTree({"a": data})

    assert tree["a"].font == "not a font"
    assert tree["a"].custom == [1]


@pytest.mark.parametrize(
    ("value", "error"),
    [(value, TypeError) for value in _UNSUPPORTED_VALUES]
    + [(value, ValueError) for value in _INVALID_VALUES],
    ids=_type_name,
)
@pytest.mark.parametrize("wrapped", [False, True], ids=["plain", "data"])
def test_bad_value_is_rejected_by_the_constructor(
    value: object,
    error: type[Exception],
    wrapped: bool,
) -> None:
    """The check also applies to the value inside a CellData."""
    item = CellData(value=value) if wrapped else value

    with pytest.raises(error):
        CellDataTree({"ok": 1, "level": {"bad": item}})


@pytest.mark.parametrize("store", _STORERS.values(), ids=_STORERS)
@pytest.mark.parametrize(
    ("value", "error"),
    [
        ([1], TypeError),
        (float("nan"), ValueError),
        ("bad\x01", ValueError),
        (CellData(value=[1]), TypeError),
        ({"deep": [1]}, TypeError),
        ({1: "key"}, TypeError),
    ],
    ids=["list", "nan", "character", "data", "nested", "nested-key"],
)
def test_failed_store_keeps_the_old_item(
    store: Callable[[CellDataTree, object], object],
    value: object,
    error: type[Exception],
) -> None:
    """A rejected value changes nothing."""
    tree = CellDataTree({"a": "old", "b": 2})
    original = tree["a"]

    with pytest.raises(error):
        store(tree, value)

    assert tree["a"] is original
    assert list(tree) == ["a", "b"]


def test_generator_value_is_a_type_error() -> None:
    """A generator is rejected before anything tries to copy it."""
    with pytest.raises(TypeError, match="cannot store a generator"):
        CellDataTree({"a": (number for number in range(3))})


def test_offset_string_is_just_text() -> None:
    """Positions belong to another class, so nothing is parsed."""
    tree = CellDataTree({"a": "A2", "b": "col=1"})

    assert [tree["a"].value, tree["b"].value] == ["A2", "col=1"]


# Copies on the way in


@pytest.mark.parametrize("store", _STORERS.values(), ids=_STORERS)
def test_stored_cell_data_is_independent(
    store: Callable[[CellDataTree, object], object],
) -> None:
    """Changing the original, even deeply, does not reach the tree."""
    data = CellData(value="v", font=Font(color=_RED))
    tree = CellDataTree()

    store(tree, data)
    data.value = "changed"
    data.font.color.rgb = _BLUE

    assert tree["a"] is not data
    assert tree["a"].value == "v"
    assert tree["a"].font.color.rgb == _RED


@pytest.mark.parametrize("store", _STORERS.values(), ids=_STORERS)
def test_stored_subtree_is_independent(
    store: Callable[[CellDataTree, object], object],
) -> None:
    """A tree that is stored in another tree is copied."""
    child = CellDataTree({"x": 1, "deeper": {"y": 2}})
    tree = CellDataTree()

    store(tree, child)
    child["x"] = "changed"
    child["deeper"]["y"].value = "changed"

    assert tree["a"] is not child
    assert _plain(tree["a"]) == {
        "x": {"value": 1},
        "deeper": {"y": {"value": 2}},
    }


def test_changing_the_source_dict_does_not_change_the_tree() -> None:
    """The source dicts are not kept."""
    inner = {"b": 1}
    source = {"a": inner}
    tree = CellDataTree(source)

    inner["b"] = 2
    source["c"] = 3

    assert _plain(tree) == {"a": {"b": {"value": 1}}}


def test_rich_text_is_not_shared() -> None:
    """Rich text is copied deeply."""
    text = CellRichText([TextBlock(InlineFont(b=True), "bold")])
    tree = CellDataTree({"a": text})

    text[0].text = "changed"

    assert tree["a"].value[0].text == "bold"


def test_tree_can_store_a_copy_of_itself() -> None:
    """Storing a tree inside itself takes a snapshot."""
    tree = CellDataTree({"a": 1})

    tree["self"] = tree

    assert tree["self"] is not tree
    assert list(tree["self"]) == ["a"]
    assert list(tree) == ["a", "self"]


# Reading and changing


def test_reading_returns_the_stored_object() -> None:
    """Changes through an item stay in the tree."""
    tree = _sample()

    tree["name"].value = "changed"
    tree["info"]["more"]["note"].font = Font(italic=True)

    assert tree["name"] is tree["name"]
    assert tree["info"] is tree["info"]
    assert tree["name"].value == "changed"
    assert tree["info"]["more"]["note"].font.i is True


def test_changing_a_value_keeps_the_style() -> None:
    """Only replacing the whole item drops its style."""
    tree = _sample()

    tree["name"].value = "new"

    assert tree["name"].font.color.rgb == _RED


def test_replacing_an_item_drops_its_style() -> None:
    """Assignment stores a new CellData."""
    tree = _sample()

    tree["name"] = "new"

    assert list(tree["name"].keys()) == ["value"]


def test_item_can_change_between_cell_and_subtree() -> None:
    """The kind of an item is not fixed."""
    tree = CellDataTree({"a": 1})

    tree["a"] = {"b": 2}
    assert type(tree["a"]) is CellDataTree

    tree["a"] = 3
    assert type(tree["a"]) is CellData


def test_later_invalid_change_is_not_detected() -> None:
    """A change to a stored CellData is checked when it is written."""
    tree = CellDataTree({"a": 1})

    tree["a"].value = [1]

    assert tree["a"].value == [1]
    sheet = openpyxl.Workbook().active
    with pytest.raises(TypeError):
        CellCursor(sheet, "A1").write(tree["a"])


@pytest.mark.parametrize(
    "key",
    ["missing", "A", " a", 1, None],
    ids=repr,
)
def test_missing_key_raises_key_error(key: object) -> None:
    """Lookups are exact."""
    tree = CellDataTree({"a": 1})

    with pytest.raises(KeyError):
        _ = tree[key]
    with pytest.raises(KeyError):
        del tree[key]
    assert key not in tree
    assert list(tree) == ["a"]


def test_attribute_access_is_not_item_access() -> None:
    """Keys are only reachable with brackets."""
    tree = CellDataTree({"name": 1})

    with pytest.raises(AttributeError):
        _ = tree.name


def test_instance_has_no_attribute_dictionary() -> None:
    """Slots keep the tree free of extra state."""
    tree = CellDataTree()

    assert not hasattr(tree, "__dict__")
    with pytest.raises(AttributeError):
        tree.extra = 1


# Order


def test_order_follows_insertion() -> None:
    """Replacing keeps a position and deleting loses it."""
    tree = CellDataTree({"c": 1, "a": 2, "b": 3})

    tree["a"] = 20
    assert list(tree) == ["c", "a", "b"]

    del tree["c"]
    tree["c"] = 10
    assert list(tree) == ["a", "b", "c"]


# Mapping behavior


def test_tree_is_a_mutable_mapping_but_not_a_dict() -> None:
    """Dict methods cannot bypass the conversion."""
    tree = CellDataTree()

    assert isinstance(tree, MutableMapping)
    assert not isinstance(tree, dict)


def test_length_counts_only_one_level() -> None:
    """Subtrees count as one item."""
    tree = _sample()

    assert len(tree) == 2
    assert tree
    assert CellDataTree({"a": {}})


def test_views_follow_later_changes() -> None:
    """The views are live."""
    tree = CellDataTree()
    keys, values, items = tree.keys(), tree.values(), tree.items()

    tree["a"] = 1

    assert list(keys) == ["a"]
    assert next(iter(values)) is tree["a"]
    assert list(items) == [("a", tree["a"])]


def test_changing_the_size_during_iteration_raises() -> None:
    """As with a dict, keys cannot be added while iterating."""
    tree = CellDataTree({"a": 1})

    with pytest.raises(RuntimeError):
        for _ in tree:
            tree["b"] = 2


def test_get_returns_the_item_or_the_default() -> None:
    """The default is returned as it is and not stored."""
    tree = CellDataTree({"a": 1})
    marker: list[int] = []

    assert tree.get("a") is tree["a"]
    assert tree.get("missing") is None
    assert tree.get("missing", marker) is marker
    assert "missing" not in tree


def test_update_converts_every_item() -> None:
    """Both a mapping and keywords go through the conversion."""
    tree = CellDataTree({"a": 0})

    tree.update({"a": 1, "b": {"c": 2}}, d=3)

    assert list(tree) == ["a", "b", "d"]
    assert type(tree["b"]) is CellDataTree
    assert type(tree["d"]) is CellData
    assert tree["a"].value == 1


def test_update_accepts_pairs() -> None:
    """The update method also takes key and value pairs."""
    tree = CellDataTree()

    tree.update([("a", 1), ("b", {"c": 2})])

    assert _plain(tree) == {"a": {"value": 1}, "b": {"c": {"value": 2}}}


def test_update_keeps_the_items_before_an_invalid_one() -> None:
    """Pin current behavior: update is not all or nothing."""
    tree = CellDataTree()

    with pytest.raises(TypeError):
        tree.update({"a": 1, "b": [2], "c": 3})

    assert list(tree) == ["a"]


@pytest.mark.parametrize(
    ("default", "expected"),
    [
        ("v", {"value": "v"}),
        (None, {"value": None}),
        (CellData(value=1), {"value": 1}),
    ],
    ids=["plain", "none", "data"],
)
def test_setdefault_returns_the_stored_cell_data(
    default: object,
    expected: dict[str, object],
) -> None:
    """The converted object is returned, not the argument."""
    tree = CellDataTree()

    result = tree.setdefault("a", default)

    assert result is tree["a"]
    assert result is not default
    assert dict(result.items()) == expected


def test_setdefault_without_a_default_stores_none() -> None:
    """The default of the default is None."""
    tree = CellDataTree()

    assert tree.setdefault("a").value is None


def test_setdefault_can_create_a_subtree() -> None:
    """The returned subtree can be filled directly."""
    tree = CellDataTree()
    source: dict[str, object] = {}

    tree.setdefault("level", source)["a"] = 1

    assert _plain(tree) == {"level": {"a": {"value": 1}}}
    assert source == {}


@pytest.mark.parametrize("default", ["other", [1]], ids=["valid", "invalid"])
def test_setdefault_keeps_an_existing_item(default: object) -> None:
    """The default is ignored, and not checked, if the key exists."""
    tree = CellDataTree({"a": 1})
    original = tree["a"]

    assert tree.setdefault("a", default) is original
    assert original.value == 1


def test_popitem_removes_the_last_item() -> None:
    """The order of removal matches a dict."""
    tree = CellDataTree({"a": 1, "b": 2, "c": 3})

    key, item = tree.popitem()

    assert (key, item.value) == ("c", 3)
    assert list(tree) == ["a", "b"]


def test_popitem_on_an_empty_tree_raises() -> None:
    """There is nothing to remove."""
    with pytest.raises(KeyError):
        CellDataTree().popitem()


def test_pop_and_clear_remove_items() -> None:
    """The inherited removal methods work."""
    tree = CellDataTree({"a": 1, "b": 2})
    stored = tree["a"]

    assert tree.pop("a") is stored
    assert tree.pop("missing", "fallback") == "fallback"
    with pytest.raises(KeyError):
        tree.pop("missing")

    tree.clear()

    assert len(tree) == 0


@pytest.mark.parametrize(
    "operation",
    [
        reversed,
        lambda tree: tree | {"b": 2},
        lambda tree: {"b": 2} | tree,
        lambda tree: operator.lt(tree, CellDataTree()),
        lambda tree: tree + tree,
    ],
    ids=["reversed", "or", "reverse-or", "ordering", "addition"],
)
def test_dict_only_operations_are_unsupported(
    operation: Callable[[CellDataTree], object],
) -> None:
    """MutableMapping does not provide these."""
    with pytest.raises(TypeError):
        operation(CellDataTree({"a": 1}))


# Equality and hashing


@pytest.mark.parametrize(
    "other",
    [CellDataTree({"a": 1}), CellDataTree(), {"a": 1}, {}, None, 1],
    ids=repr,
)
def test_tree_is_only_equal_to_itself(other: object) -> None:
    """Content is not compared, on either side."""
    tree = CellDataTree({"a": 1})
    same = tree

    assert tree == same
    # != is tested on its own because it uses a different path.
    assert not tree != same  # noqa: SIM202
    assert tree != other
    assert other != tree


def test_two_empty_trees_are_not_equal() -> None:
    """This also holds when there is no content at all."""
    assert CellDataTree() != CellDataTree()
    assert CellDataTree() != {}


@pytest.mark.parametrize(
    "operation",
    [hash, lambda tree: {tree}, lambda tree: {tree: 1}],
    ids=["hash", "set", "dict-key"],
)
def test_tree_is_not_hashable(
    operation: Callable[[CellDataTree], object],
) -> None:
    """A mutable tree cannot be a key."""
    with pytest.raises(TypeError):
        operation(CellDataTree())


# Representation


def test_repr_shows_the_nested_content() -> None:
    """The repr reads like the structure of the tree."""
    tree = CellDataTree({"a": "x", "b": {"c": None}})

    expected = (
        "CellDataTree({'a': CellData(value='x'), "
        "'b': CellDataTree({'c': CellData(value=None)})})"
    )
    assert repr(tree) == expected
    assert str(tree) == expected


# Copying


def _unpickle(tree: CellDataTree) -> CellDataTree:
    """Pickle a tree and load it again."""
    return pickle.loads(pickle.dumps(tree))


_DUPLICATORS: Final[dict[str, Callable[[CellDataTree], CellDataTree]]] = {
    "method": CellDataTree.copy,
    "copy": copy.copy,
    "deepcopy": copy.deepcopy,
    "constructor": CellDataTree,
    "pickle": _unpickle,
}


@pytest.mark.parametrize(
    "duplicate",
    _DUPLICATORS.values(),
    ids=_DUPLICATORS,
)
def test_copies_are_independent_at_every_level(
    duplicate: Callable[[CellDataTree], CellDataTree],
) -> None:
    """No subtree, CellData, or style is shared."""
    original = _sample()

    result = duplicate(original)

    assert type(result) is CellDataTree
    assert result is not original
    assert list(result) == ["name", "info"]
    assert result["name"] is not original["name"]
    assert result["info"] is not original["info"]
    assert result["info"]["more"] is not original["info"]["more"]
    assert result["name"].font.color.rgb == _RED

    result["name"].font.color.rgb = _BLUE
    result["info"]["more"]["note"].value = "changed"
    del result["info"]["cost"]

    assert original["name"].font.color.rgb == _RED
    assert original["info"]["more"]["note"].value is None
    assert original["info"]["cost"].value == 5


@pytest.mark.parametrize("protocol", range(pickle.HIGHEST_PROTOCOL + 1))
@pytest.mark.parametrize(
    "tree",
    [CellDataTree(), _sample()],
    ids=["empty", "nested"],
)
def test_every_pickle_protocol_works(
    tree: CellDataTree,
    protocol: int,
) -> None:
    """A restored tree is complete and usable."""
    restored = pickle.loads(pickle.dumps(tree, protocol))

    assert type(restored) is CellDataTree
    assert list(restored) == list(tree)
    restored["new"] = 1
    assert "new" not in tree


@pytest.mark.parametrize(
    "duplicate",
    [CellDataTree.copy, copy.copy, copy.deepcopy, _unpickle],
    ids=["method", "copy", "deepcopy", "pickle"],
)
def test_copy_does_not_check_changed_values_again(
    duplicate: Callable[[CellDataTree], CellDataTree],
) -> None:
    """Copying never fails because of a later change."""
    tree = CellDataTree({"a": {"b": 1}})
    tree["a"]["b"].value = [1]

    assert duplicate(tree)["a"]["b"].value == [1]


def test_constructor_checks_changed_values_again() -> None:
    """Unlike copy, building from a tree stores items anew."""
    tree = CellDataTree({"a": 1})
    tree["a"].value = [1]

    with pytest.raises(TypeError):
        CellDataTree(tree)


# Public API and documentation


@pytest.mark.parametrize(
    "module",
    [cell_data_tree_module, cell_value_module],
    ids=["cell_data_tree", "cell_value"],
)
def test_docstring_examples_are_correct(module: object) -> None:
    """Every example in the module docstrings runs as written."""
    assert doctest.testmod(module).failed == 0


def test_class_docstring_has_examples() -> None:
    """The examples above are really executed."""
    assert doctest.testmod(cell_data_tree_module).attempted > 0


def test_package_exports_only_the_public_class() -> None:
    """The value check stays internal."""
    assert excelio.CellDataTree is CellDataTree
    assert "CellDataTree" in excelio.__all__
    assert "check_cell_value" not in excelio.__all__
