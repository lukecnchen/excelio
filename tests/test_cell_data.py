"""Unit tests for excelio.cell_data."""

from __future__ import annotations

import copy
import datetime
import doctest
import io
import pickle
from collections.abc import Callable
from typing import Final

import openpyxl
import pytest
from openpyxl.cell.cell import (
    Cell,
    MergedCell,
)
from openpyxl.cell.rich_text import (
    CellRichText,
    TextBlock,
)
from openpyxl.cell.text import InlineFont
from openpyxl.comments import Comment
from openpyxl.styles import (
    Alignment,
    Border,
    Font,
    GradientFill,
    PatternFill,
    Protection,
    Side,
)
from openpyxl.workbook import Workbook
from openpyxl.worksheet.formula import ArrayFormula
from openpyxl.worksheet.worksheet import Worksheet

import excelio
from excelio import cell_data as cell_data_module
from excelio.cell_data import CellData


# Written out so that the tests do not depend on the implementation.
_CELL_NAMES: Final[tuple[str, ...]] = (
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
_METHOD_NAMES: Final[tuple[str, ...]] = ("copy", "get", "items", "keys")

_SIDE_NAMES: Final[tuple[str, ...]] = (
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

_RED: Final[str] = "00FF0000"
_GREEN: Final[str] = "0000FF00"
_BLUE: Final[str] = "000000FF"


@pytest.fixture
def sheet() -> Worksheet:
    """Return an empty worksheet in a new workbook."""
    return openpyxl.Workbook().active


@pytest.fixture
def styled_cell(sheet: Worksheet) -> Cell:
    """Return a cell on which every readable attribute is set."""
    cell = sheet["B3"]
    cell.hyperlink = "https://example.com"
    cell.value = "text"
    cell.font = Font(name="Arial", color=_RED, bold=True)
    cell.fill = PatternFill("solid", fgColor=_GREEN)
    cell.border = Border(left=Side(style="thin", color=_RED))
    cell.alignment = Alignment(horizontal="left", indent=1)
    cell.number_format = "0.00"
    cell.protection = Protection(locked=False)
    cell.comment = Comment("note", "author")
    return cell


def _reload(workbook: Workbook, **options: bool) -> Workbook:
    """Save a workbook to memory and load it again."""
    stream = io.BytesIO()
    workbook.save(stream)
    stream.seek(0)
    return openpyxl.load_workbook(stream, **options)


def _rich_text() -> CellRichText:
    """Return rich text with one bold block and one plain string."""
    return CellRichText([TextBlock(InlineFont(b=True), "bold"), " plain"])


# Construction without a cell


def test_no_arguments_creates_empty_data() -> None:
    """A new instance holds nothing."""
    data = CellData()

    assert len(data) == 0
    assert list(data.keys()) == []
    assert list(data.items()) == []
    assert repr(data) == "CellData()"


def test_keyword_arguments_are_stored_in_order() -> None:
    """Every keyword becomes an attribute, in the given order."""
    data = CellData(value="Hello", font=Font(color=_RED), custom=3)

    assert list(data.keys()) == ["value", "font", "custom"]
    assert data.value == "Hello"
    assert data.font.color.rgb == _RED
    assert data.custom == 3


@pytest.mark.parametrize(
    "value",
    [
        None,
        True,
        False,
        0,
        -1,
        10**100,
        1.5,
        "",
        "Hello",
        "=SUM(A1:A3)",
        "#N/A",
        "中文\n第二行",
        b"bytes",
        datetime.date(2025, 1, 15),
        datetime.datetime(2025, 1, 15, 8, 30),
        datetime.time(8, 30),
        datetime.timedelta(days=1),
        (1, 2),
        [1, 2],
        {"a": 1},
        {1, 2},
    ],
    ids=repr,
)
def test_any_copyable_value_can_be_stored(value: object) -> None:
    """Values of many types are stored with their type unchanged."""
    data = CellData(value=value)

    assert "value" in data
    assert type(data.value) is type(value)
    assert data.value == value


@pytest.mark.parametrize(
    "name",
    [
        "self",
        "cell",
        "cells",
        "attributes",
        "name",
        "default",
        "state",
        "values",
        "offset",
        "Value",
        "Items",
        "items_",
        "djeieofjioe",
        "中文",
        "with space",
        "class",
        "",
    ],
    ids=ascii,
)
def test_any_other_attribute_name_is_allowed(name: str) -> None:
    """Names that are not reserved work, including unusual ones."""
    data = CellData(**{name: 1})

    assert name in data
    assert data.get(name) == 1
    assert getattr(data, name) == 1


# Reserved and private names


_FORBIDDEN_NAMES: Final[tuple[str, ...]] = (
    *_METHOD_NAMES,
    "_",
    "_x",
    "_attributes",
    "__x",
    "__class__",
    "__dict__",
    "__len__",
    "__eq__",
)


@pytest.mark.parametrize("name", _FORBIDDEN_NAMES)
def test_forbidden_name_is_rejected_by_the_constructor(name: str) -> None:
    """Method names and private names cannot be keywords."""
    with pytest.raises(AttributeError, match="cannot be used"):
        CellData(**{name: 1})


@pytest.mark.parametrize("name", _FORBIDDEN_NAMES)
def test_forbidden_name_cannot_be_assigned(name: str) -> None:
    """Method names and private names cannot be assigned."""
    data = CellData(value=1)

    with pytest.raises(AttributeError, match="cannot be used"):
        setattr(data, name, 2)

    assert data == CellData(value=1)
    assert type(data) is CellData


@pytest.mark.parametrize("name", [*_METHOD_NAMES, "_attributes"])
def test_forbidden_name_cannot_be_deleted(name: str) -> None:
    """Methods and internal state cannot be deleted."""
    data = CellData(value=1)

    with pytest.raises(AttributeError):
        delattr(data, name)

    assert data == CellData(value=1)
    assert callable(data.copy)


# Constructor arguments


@pytest.mark.parametrize(
    "argument",
    [None, True, 0, 1.5, "A1", b"A1", ["A1"], {"value": 1}, object()],
    ids=lambda argument: type(argument).__name__,
)
def test_positional_argument_must_be_a_cell(argument: object) -> None:
    """Anything other than an openpyxl cell is rejected."""
    expected = f"must be an openpyxl cell, not {type(argument).__name__}$"

    with pytest.raises(TypeError, match=expected):
        CellData(argument)


def test_workbook_objects_are_not_cells(sheet: Worksheet) -> None:
    """A sheet, a range, or another CellData is not a cell."""
    for argument in [sheet, sheet.parent, sheet["A1:B2"], CellData()]:
        with pytest.raises(TypeError, match="must be an openpyxl cell"):
            CellData(argument)


def test_two_positional_arguments_are_rejected(sheet: Worksheet) -> None:
    """Only one cell can be read."""
    with pytest.raises(TypeError, match="at most one cell"):
        CellData(sheet["A1"], sheet["A2"])


@pytest.mark.parametrize(
    "attributes",
    [{"value": "new"}, {"value": None}, {"font": None}, {"custom": 1}],
    ids=repr,
)
def test_cell_cannot_be_combined_with_keywords(
    sheet: Worksheet,
    attributes: dict[str, object],
) -> None:
    """A cell and keyword arguments are mutually exclusive."""
    with pytest.raises(TypeError, match="cannot be combined"):
        CellData(sheet["A1"], **attributes)


def test_read_only_cell_is_not_supported(sheet: Worksheet) -> None:
    """Pin current behavior: read-only mode cells are rejected."""
    sheet["A1"] = "x"
    workbook = _reload(sheet.parent, read_only=True)
    cell = workbook.active["A1"]

    with pytest.raises(TypeError, match="not ReadOnlyCell"):
        CellData(cell)

    workbook.close()


# Reading, writing, and deleting attributes


@pytest.mark.parametrize("name", [*_CELL_NAMES, "custom"])
def test_unset_attribute_raises(name: str) -> None:
    """Reading an attribute that was never set is an error."""
    data = CellData()

    with pytest.raises(AttributeError, match=f"no attribute '{name}'"):
        getattr(data, name)

    assert not hasattr(data, name)
    assert name not in data


def test_none_value_differs_from_no_value() -> None:
    """An explicit None is a value that has been set."""
    data = CellData(value=None)

    assert "value" in data
    assert data.value is None
    assert len(data) == 1
    assert data != CellData()


def test_assignment_adds_and_replaces_attributes() -> None:
    """Assignment keeps the position of an existing name."""
    data = CellData(value="a", first=1)

    data.value = "3"
    data.second = 2

    assert data.value == "3"
    assert list(data.keys()) == ["value", "first", "second"]


def test_deletion_removes_an_attribute() -> None:
    """A deleted attribute behaves as if it were never set."""
    data = CellData(value=1, font=Font())

    del data.font

    assert "font" not in data
    assert list(data.keys()) == ["value"]
    with pytest.raises(AttributeError):
        _ = data.font


def test_deleting_an_unset_attribute_raises() -> None:
    """Only attributes that are set can be deleted."""
    data = CellData()

    with pytest.raises(AttributeError, match="no attribute 'value'"):
        del data.value


def test_deleted_attribute_moves_to_the_end_when_added_again() -> None:
    """Order reflects when a name was most recently added."""
    data = CellData(a=1, b=2)

    del data.a
    data.a = 3

    assert list(data.keys()) == ["b", "a"]


def test_failed_assignment_keeps_the_previous_value() -> None:
    """A value that cannot be copied does not replace anything."""
    data = CellData(value="old")

    with pytest.raises(TypeError):
        data.value = (number for number in range(3))

    assert data.value == "old"


def test_uncopyable_value_is_rejected_by_the_constructor() -> None:
    """The constructor copies every value as well."""
    with pytest.raises(TypeError):
        CellData(value=(number for number in range(3)))


# Mapping-like methods


def test_items_lists_names_and_values() -> None:
    """The items can be used in a for loop."""
    data = CellData(value="v", custom=2)

    collected = [(name, value) for name, value in data.items()]

    assert collected == [("value", "v"), ("custom", 2)]


@pytest.mark.parametrize("method", ["items", "keys"])
def test_views_follow_later_changes(method: str) -> None:
    """The returned views are live."""
    data = CellData()
    view = getattr(data, method)()

    data.value = 1

    assert len(view) == 1


def test_changing_names_during_iteration_raises() -> None:
    """As with a dict, the size cannot change while iterating."""
    data = CellData(a=1)

    with pytest.raises(RuntimeError):
        # keys() is under test, and iterating data itself fails.
        for _ in data.keys():  # noqa: SIM118
            data.b = 2


@pytest.mark.parametrize(
    ("name", "default", "expected"),
    [
        ("value", None, "v"),
        ("value", "fallback", "v"),
        ("empty", "fallback", None),
        ("missing", None, None),
        ("missing", "fallback", "fallback"),
        ("items", "fallback", "fallback"),
        ("_attributes", "fallback", "fallback"),
        ("__class__", "fallback", "fallback"),
    ],
)
def test_get_returns_the_value_or_the_default(
    name: str,
    default: object,
    expected: object,
) -> None:
    """Only stored attributes are visible through get."""
    data = CellData(value="v", empty=None)

    assert data.get(name, default) == expected


def test_get_default_is_none_and_is_not_copied() -> None:
    """The caller gets back the very default object it passed."""
    marker: list[int] = []
    data = CellData()

    assert data.get("missing") is None
    assert data.get("missing", marker) is marker
    assert "missing" not in data


# Container protocol


@pytest.mark.parametrize(
    "name",
    ["missing", "items", "_attributes", "VALUE", 1, None],
    ids=repr,
)
def test_contains_is_false_for_names_not_set(name: object) -> None:
    """Membership looks only at stored names, case-sensitively."""
    assert name not in CellData(value=1)


def test_truth_value_reflects_whether_anything_is_set() -> None:
    """Empty data is false, even when a stored value is falsy."""
    assert not CellData()
    assert CellData(value=None)
    assert CellData(value=0)


@pytest.mark.parametrize(
    "operation",
    [
        hash,
        iter,
        lambda data: data["value"],
        lambda data: data < CellData(),
        lambda data: data + CellData(),
    ],
    ids=["hash", "iter", "subscript", "ordering", "addition"],
)
def test_unsupported_operation_raises(
    operation: Callable[[CellData], object],
) -> None:
    """CellData is not a dict and is not hashable."""
    with pytest.raises(TypeError):
        operation(CellData(value=1))


# Equality


def test_equality_ignores_order() -> None:
    """The same names and values are equal in any order."""
    assert CellData(a=1, b=2) == CellData(b=2, a=1)


@pytest.mark.parametrize(
    "other",
    [
        CellData(),
        CellData(value=2),
        CellData(other=1),
        CellData(value=1, other=1),
        CellData(value="1"),
        {"value": 1},
        1,
        None,
    ],
    ids=repr,
)
def test_different_data_is_not_equal(other: object) -> None:
    """Names, values, and the type all matter."""
    assert CellData(value=1) != other


def test_equal_styles_make_equal_data() -> None:
    """Style objects are compared by content."""
    first = CellData(font=Font(color=_RED))

    assert first == CellData(font=Font(color=_RED))
    assert first != CellData(font=Font(color=_BLUE))


def test_missing_and_empty_sides_are_equal() -> None:
    """Both spellings of a border without lines compare equal."""
    first = CellData(border=Border())
    second = CellData(border=Border(left=Side(), top=Side()))

    assert first == second
    assert first != CellData(border=Border(left=Side(style="thin")))
    assert first != CellData(border=None)


def test_comparing_borders_does_not_change_them() -> None:
    """The stored border keeps its missing sides."""
    data = CellData(border=Border())

    assert data == CellData(border=Border(left=Side()))
    assert data.border.left is None


def test_equality_returns_not_implemented_for_other_types() -> None:
    """Comparison defers to Python for unknown types."""
    assert CellData().__eq__({}) is NotImplemented


@pytest.mark.parametrize("other", [None, "note", 1, ""], ids=repr)
def test_comment_compared_with_a_non_comment_is_unequal(
    other: object,
) -> None:
    """This must not raise, although Comment.__eq__ itself would."""
    with_comment = CellData(comment=Comment("note", "author"))
    without_comment = CellData(comment=other)

    assert with_comment != without_comment
    assert without_comment != with_comment
    # == is tested on its own because it uses a different path.
    assert not with_comment == without_comment  # noqa: SIM201
    assert not without_comment == with_comment  # noqa: SIM201


def test_comments_are_compared_by_content() -> None:
    """Two comments with the same text and author are equal."""
    first = CellData(comment=Comment("note", "author"))

    assert first == CellData(comment=Comment("note", "author"))
    assert first != CellData(comment=Comment("other", "author"))


def test_the_same_nan_object_is_equal_like_in_a_dict() -> None:
    """An identical object is equal even if == says otherwise."""
    nan = float("nan")

    assert CellData(value=nan) == CellData(value=nan)


def test_array_formulas_are_never_equal_to_their_copies() -> None:
    """Pin current behavior: ArrayFormula has no content equality."""
    data = CellData(value=ArrayFormula("A1:A2", "=B1:B2"))

    assert data != data.copy()


# Representation


def test_repr_lists_attributes_with_their_repr() -> None:
    """The repr shows names in order and quotes strings."""
    data = CellData(value="a", count=1, empty=None)

    assert repr(data) == "CellData(value='a', count=1, empty=None)"
    assert str(data) == repr(data)


# Copying values on the way in


def _by_constructor(value: object) -> CellData:
    """Store a value through the constructor."""
    return CellData(item=value)


def _by_assignment(value: object) -> CellData:
    """Store a value through attribute assignment."""
    data = CellData()
    data.item = value
    return data


@pytest.mark.parametrize("store", [_by_constructor, _by_assignment])
def test_stored_style_is_independent_of_the_original(
    store: Callable[[object], CellData],
) -> None:
    """Changing a nested object later does not affect the data."""
    font = Font(color=_RED)

    data = store(font)
    font.color.rgb = _BLUE

    assert data.item is not font
    assert data.item.color.rgb == _RED


@pytest.mark.parametrize("store", [_by_constructor, _by_assignment])
def test_containers_are_copied_one_level_deep(
    store: Callable[[object], CellData],
) -> None:
    """The container is new, but its items are shared."""
    original = [[1]]

    data = store(original)
    original.append([2])
    original[0].append(3)

    assert data.item == [[1, 3]]


@pytest.mark.parametrize("store", [_by_constructor, _by_assignment])
def test_rich_text_is_copied_deeply(
    store: Callable[[object], CellData],
) -> None:
    """Rich text blocks and their fonts are not shared."""
    original = _rich_text()

    data = store(original)
    original[0].text = "changed"
    original[0].font.b = False
    original.append("more")

    assert type(data.item) is CellRichText
    assert data.item == _rich_text()


def test_two_instances_do_not_share_a_given_object() -> None:
    """Each instance keeps its own copy of the same argument."""
    font = Font(color=_RED)
    first = CellData(font=font)
    second = CellData(font=font)

    first.font.color.rgb = _BLUE

    assert second.font.color.rgb == _RED
    assert font.color.rgb == _RED


def test_reading_returns_the_stored_object() -> None:
    """Changes through an attribute stay in the data."""
    data = CellData(font=Font(color=_RED))

    data.font.color.rgb = _BLUE

    assert data.font is data.font
    assert data.get("font") is data.font
    assert data.font.color.rgb == _BLUE


def test_style_proxy_is_stored_as_a_real_style(sheet: Worksheet) -> None:
    """A proxy passed by the caller becomes a normal object."""
    data = CellData(font=sheet["A1"].font)

    assert type(data.font) is Font


# Copying the whole instance


@pytest.mark.parametrize(
    "duplicate",
    [CellData.copy, copy.copy, copy.deepcopy],
    ids=["method", "copy", "deepcopy"],
)
def test_copies_are_equal_and_independent(
    duplicate: Callable[[CellData], CellData],
) -> None:
    """Changing a copy does not affect the original."""
    original = CellData(value="v", font=Font(color=_RED), text=_rich_text())

    result = duplicate(original)

    assert type(result) is CellData
    assert result == original
    assert result is not original
    assert result.font is not original.font

    result.value = "changed"
    result.font.color.rgb = _BLUE
    result.text[0].text = "changed"
    del result.text

    assert original.value == "v"
    assert original.font.color.rgb == _RED
    assert original.text == _rich_text()


def test_deepcopy_also_copies_nested_containers() -> None:
    """Unlike the copy method, deepcopy shares nothing."""
    original = CellData(item=[[1]])

    deep = copy.deepcopy(original)
    shallow = original.copy()
    original.item[0].append(2)

    assert deep.item == [[1]]
    assert shallow.item == [[1, 2]]


@pytest.mark.parametrize(
    "duplicate",
    [CellData.copy, copy.copy, copy.deepcopy],
    ids=["method", "copy", "deepcopy"],
)
def test_empty_data_can_be_copied_and_then_used(
    duplicate: Callable[[CellData], CellData],
) -> None:
    """An empty copy has working internal storage."""
    result = duplicate(CellData())

    result.value = 1

    assert result == CellData(value=1)


@pytest.mark.parametrize("protocol", range(pickle.HIGHEST_PROTOCOL + 1))
@pytest.mark.parametrize(
    "original",
    [CellData(), CellData(value="v", font=Font(color=_RED), custom=None)],
    ids=["empty", "filled"],
)
def test_pickle_round_trip(original: CellData, protocol: int) -> None:
    """Every pickle protocol restores a usable instance."""
    restored = pickle.loads(pickle.dumps(original, protocol))

    assert type(restored) is CellData
    assert restored == original
    restored.extra = 1
    assert "extra" not in original


@pytest.mark.parametrize("protocol", range(pickle.HIGHEST_PROTOCOL + 1))
def test_data_read_from_a_cell_can_be_pickled(
    styled_cell: Cell,
    protocol: int,
) -> None:
    """Values read from a cell survive pickling."""
    original = CellData(styled_cell)

    restored = pickle.loads(pickle.dumps(original, protocol))

    assert restored == original


# Reading from a cell


def test_blank_cell_gives_empty_data(sheet: Worksheet) -> None:
    """A blank cell is the same as no arguments."""
    assert CellData(sheet["B3"]) == CellData()
    assert CellData(sheet["XFD1048576"]) == CellData()


def test_every_attribute_is_read_in_order(styled_cell: Cell) -> None:
    """A fully styled cell provides all nine attributes."""
    data = CellData(styled_cell)

    assert tuple(data.keys()) == _CELL_NAMES
    assert data.value == "text"
    assert data.font.name == "Arial"
    assert data.font.color.rgb == _RED
    assert data.fill.fgColor.rgb == _GREEN
    assert data.border.left.style == "thin"
    assert data.alignment.indent == 1
    assert data.number_format == "0.00"
    assert data.protection.locked is False
    assert data.hyperlink.target == "https://example.com"
    assert data.comment.text == "note"


def test_styles_read_from_a_cell_are_real_objects(
    styled_cell: Cell,
) -> None:
    """No read-only style proxy is stored."""
    data = CellData(styled_cell)

    assert type(data.font) is Font
    assert type(data.fill) is PatternFill
    assert type(data.border) is Border
    assert type(data.alignment) is Alignment
    assert type(data.protection) is Protection


def test_reading_twice_gives_equal_independent_data(
    styled_cell: Cell,
) -> None:
    """Each read makes new copies."""
    first = CellData(styled_cell)
    second = CellData(styled_cell)

    assert first == second
    assert first.font is not second.font


def test_changing_read_data_does_not_change_the_cell(
    styled_cell: Cell,
) -> None:
    """Even nested changes stay inside the CellData."""
    data = CellData(styled_cell)

    data.value = "changed"
    data.font.color.rgb = _BLUE
    data.fill.fgColor.rgb = _BLUE
    data.border.left.color.rgb = _BLUE
    data.alignment.indent = 5
    data.protection.locked = True
    data.hyperlink.target = "changed"
    data.comment.text = "changed"

    assert styled_cell.value == "text"
    assert styled_cell.font.color.rgb == _RED
    assert styled_cell.fill.fgColor.rgb == _GREEN
    assert styled_cell.border.left.color.rgb == _RED
    assert styled_cell.alignment.indent == 1
    assert styled_cell.protection.locked is False
    assert styled_cell.hyperlink.target == "https://example.com"
    assert styled_cell.comment.text == "note"


def test_changing_the_cell_does_not_change_read_data(
    styled_cell: Cell,
) -> None:
    """The data is a snapshot of the cell."""
    data = CellData(styled_cell)

    styled_cell.value = "changed"
    styled_cell.font = Font(color=_BLUE)
    styled_cell.comment.text = "changed"

    assert data.value == "text"
    assert data.font.color.rgb == _RED
    assert data.comment.text == "note"


def test_read_comment_is_detached_from_the_cell(styled_cell: Cell) -> None:
    """The copied comment does not belong to any cell."""
    assert CellData(styled_cell).comment.parent is None


@pytest.mark.parametrize(
    "value",
    [
        0,
        False,
        "",
        True,
        -1.5,
        "=A1+1",
        datetime.datetime(2025, 1, 15, 8, 30),
    ],
    ids=repr,
)
def test_falsy_and_special_values_are_read(
    sheet: Worksheet,
    value: object,
) -> None:
    """Only None counts as no value."""
    sheet["A1"] = value

    data = CellData(sheet["A1"])

    assert "value" in data
    assert type(data.value) is type(value)
    assert data.value == value


@pytest.mark.parametrize(
    ("name", "setting"),
    [
        ("font", Font(italic=True)),
        ("fill", PatternFill("solid", fgColor=_RED)),
        ("fill", GradientFill(stop=[_RED, _BLUE])),
        ("border", Border(top=Side(style="thick"))),
        ("alignment", Alignment(wrap_text=True)),
        ("number_format", "yyyy-mm-dd"),
        ("protection", Protection(hidden=True)),
        ("comment", Comment("only", "author")),
    ],
    ids=lambda item: item if isinstance(item, str) else type(item).__name__,
)
def test_only_the_changed_attribute_is_read(
    sheet: Worksheet,
    name: str,
    setting: object,
) -> None:
    """Default styles are left out."""
    setattr(sheet["A1"], name, setting)

    data = CellData(sheet["A1"])

    assert list(data.keys()) == [name]


def test_hyperlink_also_sets_a_value(sheet: Worksheet) -> None:
    """The openpyxl library fills an empty cell with the link."""
    sheet["A1"].hyperlink = "https://example.com"

    data = CellData(sheet["A1"])

    assert list(data.keys()) == ["value", "hyperlink"]


def test_explicit_default_style_is_left_out(sheet: Worksheet) -> None:
    """Assigning a default value does not count as a change."""
    cell = sheet["A1"]
    cell.alignment = Alignment()
    cell.border = Border()
    cell.number_format = "General"
    cell.protection = Protection()

    assert CellData(cell) == CellData()


@pytest.mark.parametrize(
    "border",
    [
        Border(),
        Border(left=Side()),
        Border(left=None, right=Side(), diagonal=None),
        Border(start=Side(), end=Side()),
        Border(vertical=Side(), horizontal=Side()),
    ],
    ids=["none", "one-empty", "mixed", "start-end", "inner"],
)
def test_border_without_lines_is_left_out(
    sheet: Worksheet,
    border: Border,
) -> None:
    """A border that draws nothing counts as the default."""
    sheet["A1"].border = border

    assert CellData(sheet["A1"]) == CellData()


@pytest.mark.parametrize("side", _SIDE_NAMES)
@pytest.mark.parametrize(
    "line",
    [Side(style="thin"), Side(color=_RED)],
    ids=["style", "color-only"],
)
def test_border_with_any_side_set_is_read(
    sheet: Worksheet,
    side: str,
    line: Side,
) -> None:
    """Every side is compared, so no real setting is lost."""
    sheet["A1"].border = Border(**{side: line})

    data = CellData(sheet["A1"])

    assert list(data.keys()) == ["border"]
    assert getattr(data.border, side) == line


@pytest.mark.parametrize(
    "border",
    [Border(diagonalUp=True), Border(outline=False)],
    ids=["diagonal-up", "outline"],
)
def test_other_border_settings_are_read(
    sheet: Worksheet,
    border: Border,
) -> None:
    """Settings other than the sides still matter."""
    sheet["A1"].border = border

    assert list(CellData(sheet["A1"]).keys()) == ["border"]


def test_named_style_is_read_as_its_parts(sheet: Worksheet) -> None:
    """The resulting styles are read, but not the style name."""
    sheet["A1"].style = "Good"

    data = CellData(sheet["A1"])

    assert "font" in data
    assert "fill" in data
    assert "style" not in data


def test_reading_does_not_add_cells(sheet: Worksheet) -> None:
    """The blank cell used for comparison stays off the sheet."""
    cell = sheet["B2"]
    cell.value = 1
    dimensions = sheet.calculate_dimension()

    CellData(cell)

    assert sheet.calculate_dimension() == dimensions
    assert (sheet.max_row, sheet.max_column) == (2, 2)


# Merged cells


def test_merged_cells_are_read(sheet: Worksheet) -> None:
    """The anchor keeps the value and the other cells are empty."""
    sheet["A3"] = "Hi"
    sheet.merge_cells("A3:C3")

    assert isinstance(sheet["B3"], MergedCell)
    assert CellData(sheet["A3"]) == CellData(value="Hi")
    assert CellData(sheet["B3"]) == CellData()
    assert CellData(sheet["C3"]) == CellData()


def test_styled_merged_cell_keeps_its_style(sheet: Worksheet) -> None:
    """A merged cell can still carry a style."""
    sheet.merge_cells("A1:B1")
    sheet["B1"].fill = PatternFill("solid", fgColor=_RED)

    data = CellData(sheet["B1"])

    assert list(data.keys()) == ["fill"]


# Saved and loaded workbooks


def test_loaded_workbook_is_read_correctly(styled_cell: Cell) -> None:
    """A template loaded from a file provides the same content."""
    workbook = _reload(styled_cell.parent.parent)

    data = CellData(workbook.active["B3"])

    assert tuple(data.keys()) == _CELL_NAMES
    assert data.value == "text"
    assert data.font.color.rgb == _RED
    assert data.comment.text == "note"
    assert CellData(workbook.active["Z9"]) == CellData()


def test_template_default_font_is_not_reported() -> None:
    """Defaults come from the workbook, not from openpyxl."""
    workbook = openpyxl.Workbook()
    # openpyxl has no public way to change the default font.
    workbook._fonts[0] = Font(name="PMingLiU", sz=12)
    workbook.active["A1"].border = Border(left=Side(style="thin"))
    loaded = _reload(workbook).active

    assert list(CellData(loaded["A1"]).keys()) == ["border"]
    assert CellData(loaded["Z9"]) == CellData()


def test_rich_text_from_a_loaded_workbook_is_copied() -> None:
    """Rich text read from a cell is independent of the cell."""
    workbook = openpyxl.Workbook()
    workbook.active["A1"] = _rich_text()
    cell = _reload(workbook, rich_text=True).active["A1"]

    data = CellData(cell)
    data.value[0].text = "changed"

    assert type(data.value) is CellRichText
    assert cell.value[0].text == "bold"


def test_copied_values_can_be_written_to_another_cell(
    styled_cell: Cell,
) -> None:
    """Everything that was read can be assigned and saved."""
    sheet = styled_cell.parent
    data = CellData(styled_cell)

    for name, value in data.copy().items():
        setattr(sheet["G7"], name, value)
    loaded = _reload(sheet.parent).active["G7"]

    result = CellData(loaded)
    assert tuple(result.keys()) == _CELL_NAMES
    assert result.value == "text"
    assert result.font == data.font
    assert result.fill == data.fill
    assert result.border == data.border
    assert result.alignment == data.alignment
    assert result.protection == data.protection
    assert result.hyperlink.target == data.hyperlink.target
    assert result.comment.text == "note"


# Public API and documentation


def test_method_names_never_collide_with_cell_attributes() -> None:
    """An openpyxl upgrade that adds such a name fails here."""
    methods = {name for name in dir(CellData) if not name.startswith("_")}
    cell_names = set(dir(Cell)) | set(dir(MergedCell))

    assert methods == set(_METHOD_NAMES)
    assert methods.isdisjoint(cell_names)


def test_instance_has_no_attribute_dictionary() -> None:
    """All user data lives in one internal slot."""
    assert not hasattr(CellData(value=1), "__dict__")


def test_docstring_examples_are_correct() -> None:
    """Every example in the module docstrings runs as written."""
    result = doctest.testmod(cell_data_module)

    assert result.attempted > 0
    assert result.failed == 0


def test_package_exports_the_class() -> None:
    """The top-level package exposes CellData."""
    assert excelio.CellData is CellData
    assert "CellData" in excelio.__all__
