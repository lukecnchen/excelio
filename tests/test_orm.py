"""Unit tests for excelio.orm."""

from __future__ import annotations

import copy
import datetime
import doctest
import io
from collections.abc import (
    Callable,
    Mapping,
)
from enum import IntEnum
from types import MappingProxyType
from typing import Final

import openpyxl
import pytest
from openpyxl.comments import Comment
from openpyxl.styles import (
    Alignment,
    Border,
    Font,
    PatternFill,
    Protection,
    Side,
)
from openpyxl.workbook import Workbook
from openpyxl.worksheet.worksheet import Worksheet

import excelio
from excelio import orm as orm_module
from excelio.cell_cursor_tree import CellCursorTree
from excelio.cell_data import CellData
from excelio.cell_data_tree import CellDataTree
from excelio.coordinate import Coordinate
from excelio.offset import Offset
from excelio.orm import Orm


_RED: Final[str] = "00FF0000"
_GREEN: Final[str] = "0000FF00"
_BLUE: Final[str] = "000000FF"
_LINK: Final[str] = "https://example.com"

# Written out so that the tests do not depend on the implementation.
_STYLE_NAMES: Final[list[str]] = [
    "font",
    "fill",
    "border",
    "alignment",
    "number_format",
    "protection",
]

# These are the errors that a rejected write can raise.
_WRITE_ERRORS: Final[tuple[type[Exception], ...]] = (
    AttributeError,
    TypeError,
    ValueError,
)

# A subtree in the middle of the chain: A2, B2, C2.
_LAYOUT: Final[Mapping[str, object]] = MappingProxyType(
    {"a": "A2", "s": {"b": "col=1"}, "c": "col=1"}
)
_LAYOUT_COORDINATES: Final[Mapping[str, object]] = MappingProxyType(
    {"a": "A2", "s": {"b": "B2"}, "c": "C2"}
)


class _Count(IntEnum):
    """An int subclass used to check that subclasses are accepted."""

    TWO = 2


@pytest.fixture
def sheet() -> Worksheet:
    """Return an empty worksheet in a new workbook."""
    return openpyxl.Workbook().active


@pytest.fixture
def template(sheet: Worksheet) -> Worksheet:
    """Return a sheet whose second row is a styled template row."""
    sheet["A2"].value = "-"
    sheet["A2"].font = Font(bold=True, color=_RED)
    sheet["A2"].number_format = "@"
    sheet["B2"].fill = PatternFill("solid", fgColor=_GREEN)
    sheet["B2"].border = Border(left=Side(style="thin"))
    sheet["C2"].alignment = Alignment(horizontal="center")
    sheet["C2"].protection = Protection(locked=False)
    return sheet


@pytest.fixture
def orm(template: Worksheet) -> Orm:
    """Return an Orm on the template row that steps one row down."""
    return Orm(_LAYOUT, sheet=template, step="row=1")


def _coordinates(tree: CellCursorTree) -> dict[str, object]:
    """Return the positions of a tree using only its public API."""
    result: dict[str, object] = {}
    for key, item in tree.items():
        if isinstance(item, CellCursorTree):
            result[key] = _coordinates(item)
        else:
            result[key] = str(item.coordinate)
    return result


def _position(orm: Orm) -> str:
    """Return the coordinate of the first cursor of the layout."""
    return str(orm.tree["a"].coordinate)


def _styles(sheet: Worksheet, address: str) -> tuple[object, ...]:
    """Capture the style attributes of a cell in comparable form."""
    cell = sheet[address]
    color = cell.font.color
    return (
        cell.font.b,
        None if color is None else color.rgb,
        cell.fill.fill_type,
        cell.fill.fgColor.rgb,
        cell.border.left.style,
        cell.alignment.horizontal,
        cell.protection.locked,
        cell.number_format,
    )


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


# Construction


def test_positions_are_resolved_like_a_cursor_tree(orm: Orm) -> None:
    """The source is read by the rules of CellCursorTree."""
    assert _coordinates(orm.tree) == _LAYOUT_COORDINATES


@pytest.mark.parametrize(
    ("step", "expected"),
    [
        (None, Offset()),
        ("row=1", Offset(row=1)),
        (" col = -2 , row = 3 ", Offset(row=3, col=-2)),
        ("row=0", Offset()),
        (Offset(row=1, col=-1), Offset(row=1, col=-1)),
    ],
    ids=repr,
)
def test_step_accepts_every_supported_form(
    sheet: Worksheet,
    step: object,
    expected: Offset,
) -> None:
    """A string, an Offset, or None becomes an Offset."""
    result = Orm({"a": "A1"}, sheet=sheet, step=step)

    assert type(result.step) is Offset
    assert result.step == expected


def test_step_defaults_to_no_movement(sheet: Worksheet) -> None:
    """An omitted step is the same as None."""
    assert Orm({"a": "A1"}, sheet=sheet).step == Offset()


@pytest.mark.parametrize(
    "step",
    ["", "row", "row+=1", "A1", Coordinate("A1"), "row=1,row=2"],
    ids=ascii,
)
def test_invalid_step_string_is_rejected(
    sheet: Worksheet,
    step: str,
) -> None:
    """The rules of Offset apply, and a coordinate is not a step."""
    with pytest.raises(ValueError, match="offset string|appears more"):
        Orm({"a": "A1"}, sheet=sheet, step=step)


@pytest.mark.parametrize(
    "step",
    [1, 0, True, 1.5, ("row=1",), ["row=1"], {"row": 1}, object()],
    ids=lambda step: type(step).__name__,
)
def test_unsupported_step_type_is_rejected(
    sheet: Worksheet,
    step: object,
) -> None:
    """The message names the accepted types."""
    expected = (
        f"^step must be an Offset, a str, or None, not {type(step).__name__}$"
    )

    with pytest.raises(TypeError, match=expected):
        Orm({"a": "A1"}, sheet=sheet, step=step)


def test_sheet_is_required(sheet: Worksheet) -> None:
    """The sheet is never guessed, even from a cursor tree."""
    source = CellCursorTree({"a": "A1"}, sheet=sheet)

    with pytest.raises(TypeError, match="^sheet is required"):
        Orm({"a": "A1"})
    with pytest.raises(TypeError, match="^sheet is required"):
        Orm(source)


@pytest.mark.parametrize(
    "value",
    [None, "Sheet", 1, object()],
    ids=lambda value: type(value).__name__,
)
def test_sheet_must_be_a_worksheet(value: object) -> None:
    """The check of CellCursorTree applies."""
    with pytest.raises(TypeError, match="openpyxl Worksheet"):
        Orm({"a": "A1"}, sheet=value)


@pytest.mark.parametrize(
    "source",
    [None, "A1", 1, [("a", "A1")], CellData(value=1)],
    ids=lambda source: type(source).__name__,
)
def test_source_must_be_an_orm_or_a_mapping(
    sheet: Worksheet,
    source: object,
) -> None:
    """The message names both accepted kinds."""
    expected = (
        "^the positional argument must be an Orm or a mapping, "
        f"not {type(source).__name__}$"
    )

    with pytest.raises(TypeError, match=expected):
        Orm(source, sheet=sheet)


@pytest.mark.parametrize(
    ("args", "kwargs"),
    [
        ((), {}),
        (({"a": "A1"}, None), {}),
        (({"a": "A1"},), {"sheet": None, "extra": 1}),
        ((), {"source": {"a": "A1"}}),
    ],
    ids=["nothing", "positional-sheet", "unknown-keyword", "keyword-source"],
)
def test_unsupported_signature_is_rejected(
    args: tuple[object, ...],
    kwargs: dict[str, object],
) -> None:
    """The tree is positional, and sheet and step are keywords."""
    with pytest.raises(TypeError):
        Orm(*args, **kwargs)


@pytest.mark.parametrize(
    ("source", "message"),
    [
        ({"a": "col=1"}, "must be absolute"),
        ({"a": "A1", "b": "nonsense"}, "neither a coordinate"),
        ({"a": "A1", "b": "row=-1"}, "out of range"),
    ],
    ids=["relative-first", "bad-text", "out-of-range"],
)
def test_errors_of_the_cursor_tree_are_raised(
    sheet: Worksheet,
    source: dict[str, object],
    message: str,
) -> None:
    """Invalid positions are reported as CellCursorTree reports them."""
    with pytest.raises(ValueError, match=message):
        Orm(source, sheet=sheet)


def test_cursor_tree_can_be_the_source(
    template: Worksheet,
) -> None:
    """A CellCursorTree gives its current positions."""
    source = CellCursorTree(_LAYOUT, sheet=template)
    source.move(Offset(row=1))

    result = Orm(source, sheet=template)

    assert _coordinates(result.tree) == {
        "a": "A3",
        "s": {"b": "B3"},
        "c": "C3",
    }


def test_later_changes_to_the_source_have_no_effect(
    sheet: Worksheet,
) -> None:
    """The source dicts are not kept."""
    inner = {"b": "col=1"}
    source = {"a": "A1", "s": inner}
    result = Orm(source, sheet=sheet)

    inner["b"] = "Z9"
    source["c"] = "A1"

    assert _coordinates(result.tree) == {"a": "A1", "s": {"b": "B1"}}


def test_creating_an_orm_creates_no_cells(template: Worksheet) -> None:
    """Reading the styles of blank cells does not add them."""
    count = _cell_count(template)

    Orm({"x": "D5", "y": "col=1", "z": "A2"}, sheet=template)

    assert _cell_count(template) == count


# Default styles


def test_only_style_attributes_are_read(sheet: Worksheet) -> None:
    """Value, hyperlink, and comment are content, not styles."""
    cell = sheet["A1"]
    cell.hyperlink = _LINK
    cell.value = "text"
    cell.font = Font(bold=True)
    cell.fill = PatternFill("solid", fgColor=_GREEN)
    cell.border = Border(left=Side(style="thin"))
    cell.alignment = Alignment(indent=1)
    cell.number_format = "0.00"
    cell.protection = Protection(locked=False)
    cell.comment = Comment("note", "author")

    result = Orm({"a": "A1"}, sheet=sheet).default_styles

    assert list(result["a"].keys()) == _STYLE_NAMES


def test_default_styles_follow_the_shape_of_the_tree(orm: Orm) -> None:
    """Every cursor has a CellData, which may be empty."""
    result = orm.default_styles

    assert type(result) is CellDataTree
    assert list(result) == ["a", "s", "c"]
    assert type(result["s"]) is CellDataTree
    assert list(result["a"].keys()) == ["font", "number_format"]
    assert list(result["s"]["b"].keys()) == ["fill", "border"]
    assert list(result["c"].keys()) == ["alignment", "protection"]


def test_blank_cells_give_empty_styles(sheet: Worksheet) -> None:
    """Empty subtrees and blank cells are kept as empty entries."""
    result = Orm({"a": "A1", "s": {}, "t": {"b": "C3"}}, sheet=sheet)

    styles = result.default_styles

    assert len(styles["a"]) == 0
    assert len(styles["s"]) == 0
    assert len(styles["t"]["b"]) == 0


def test_explicit_default_styles_are_left_out(sheet: Worksheet) -> None:
    """A style equal to that of a blank cell is not a default."""
    sheet["A1"].number_format = "General"
    sheet["A1"].alignment = Alignment()

    result = Orm({"a": "A1"}, sheet=sheet).default_styles

    assert len(result["a"]) == 0


def test_merged_cell_styles_are_read(sheet: Worksheet) -> None:
    """A cell inside a merged range still has styles."""
    sheet.merge_cells("A1:B1")
    sheet["B1"].border = Border(top=Side(style="thick"))

    result = Orm({"a": "A1", "b": "col=1"}, sheet=sheet).default_styles

    assert list(result["b"].keys()) == ["border"]


def test_default_styles_are_read_only_once(
    template: Worksheet,
    orm: Orm,
) -> None:
    """Later changes to the starting cells are not picked up."""
    template["A2"].font = Font(italic=True)

    assert orm.default_styles["a"].font.b is True
    assert orm.default_styles["a"].font.i is not True


def test_moving_does_not_change_the_default_styles(orm: Orm) -> None:
    """The styles come from where the Orm was created."""
    orm.move(Offset(row=10))
    orm.next(3)

    assert list(orm.default_styles["a"].keys()) == ["font", "number_format"]


def test_default_styles_returns_an_independent_copy(orm: Orm) -> None:
    """Changing what was read does not change the Orm."""
    styles = orm.default_styles
    styles["a"].font = Font(italic=True)
    del styles["c"]

    assert orm.default_styles is not orm.default_styles
    assert orm.default_styles["a"].font.b is True
    assert "c" in orm.default_styles


def test_changed_copy_of_the_styles_is_not_written(
    template: Worksheet,
    orm: Orm,
) -> None:
    """Writing uses the stored styles, not a copy that was read."""
    orm.default_styles["a"].font = Font(italic=True)

    orm.next()
    orm.write({"a": "x"})

    assert template["A3"].font.b is True


# Properties


def test_sheet_is_the_given_worksheet(sheet: Worksheet) -> None:
    """The worksheet itself is returned, not a copy."""
    result = Orm({"a": "A1"}, sheet=sheet)

    assert result.sheet is sheet
    assert result.tree.sheet is sheet


def test_tree_returns_an_independent_copy(orm: Orm) -> None:
    """Moving what was read does not move the Orm."""
    tree = orm.tree
    tree.move(Offset(row=5))
    orm.tree["a"].move_to("Z9")

    assert type(tree) is CellCursorTree
    assert orm.tree is not orm.tree
    assert _coordinates(orm.tree) == _LAYOUT_COORDINATES


@pytest.mark.parametrize("name", ["sheet", "tree", "default_styles", "extra"])
def test_attributes_cannot_be_assigned(
    sheet: Worksheet,
    name: str,
) -> None:
    """Only step can be set, and there are no other attributes."""
    result = Orm({"a": "A1"}, sheet=sheet)

    with pytest.raises(AttributeError):
        setattr(result, name, None)

    assert result.sheet is sheet
    assert not hasattr(result, "__dict__")


@pytest.mark.parametrize(
    ("step", "expected"),
    [
        (None, Offset()),
        ("col=1", Offset(col=1)),
        (Offset(row=-2), Offset(row=-2)),
    ],
    ids=repr,
)
def test_step_can_be_set(orm: Orm, step: object, expected: Offset) -> None:
    """The setter accepts the same forms as the constructor."""
    orm.step = step

    assert type(orm.step) is Offset
    assert orm.step == expected


@pytest.mark.parametrize(
    ("step", "error"),
    [("bad", ValueError), ("A1", ValueError), (1, TypeError)],
    ids=repr,
)
def test_failed_step_assignment_keeps_the_old_step(
    orm: Orm,
    step: object,
    error: type[Exception],
) -> None:
    """An invalid step changes nothing."""
    with pytest.raises(error):
        orm.step = step

    assert orm.step == Offset(row=1)


def test_new_step_is_used_by_later_moves(orm: Orm) -> None:
    """Changing the step does not move the tree by itself."""
    orm.step = "col=2"

    assert _position(orm) == "A2"

    orm.next()

    assert _position(orm) == "C2"


# Moving


@pytest.mark.parametrize(
    ("offset", "expected"),
    [
        (Offset(), ["A2", "B2", "C2"]),
        (Offset(row=1), ["A3", "B3", "C3"]),
        (Offset(row=-1, col=3), ["D1", "E1", "F1"]),
    ],
    ids=repr,
)
def test_move_shifts_the_whole_tree(
    orm: Orm,
    offset: Offset,
    expected: list[str],
) -> None:
    """Every cursor moves by the same amount."""
    result = orm.move(offset)

    tree = orm.tree
    positions = [
        str(tree["a"].coordinate),
        str(tree["s"]["b"].coordinate),
        str(tree["c"].coordinate),
    ]
    assert result is None
    assert positions == expected


@pytest.mark.parametrize(
    "offset",
    ["row=1", None, (1, 0), 1, Coordinate("A1")],
    ids=repr,
)
def test_move_requires_an_offset(orm: Orm, offset: object) -> None:
    """Strings are not accepted, unlike for the step."""
    with pytest.raises(TypeError, match="offset must be an Offset"):
        orm.move(offset)

    assert _position(orm) == "A2"


def test_failed_move_moves_nothing(orm: Orm) -> None:
    """One cursor at an edge stops the whole tree."""
    with pytest.raises(ValueError, match="out of range") as error:
        orm.move(Offset(row=-2))

    assert _coordinates(orm.tree) == _LAYOUT_COORDINATES
    assert _notes(error.value) == ["while moving ['a']"]


@pytest.mark.parametrize(
    ("count", "expected"),
    [(0, "A2"), (1, "A3"), (2, "A4"), (_Count.TWO, "A4"), (100, "A102")],
    ids=repr,
)
def test_next_moves_by_the_step_a_number_of_times(
    orm: Orm,
    count: int,
    expected: str,
) -> None:
    """The movement is step times n."""
    result = orm.next(count)

    assert result is None
    assert _position(orm) == expected


@pytest.mark.parametrize(
    ("count", "expected"),
    [(0, "A10"), (1, "A9"), (2, "A8"), (_Count.TWO, "A8"), (9, "A1")],
    ids=repr,
)
def test_prev_moves_back_by_the_step(
    orm: Orm,
    count: int,
    expected: str,
) -> None:
    """The movement is step times -n."""
    orm.move(Offset(row=8))

    result = orm.prev(count)

    assert result is None
    assert _position(orm) == expected


def test_next_and_prev_default_to_one_step(orm: Orm) -> None:
    """Calling without n moves once."""
    orm.next()
    assert _position(orm) == "A3"

    orm.prev()
    assert _position(orm) == "A2"


def test_prev_may_go_before_the_start(orm: Orm) -> None:
    """The starting position is not a limit."""
    orm.prev()

    assert _position(orm) == "A1"


@pytest.mark.parametrize("method", ["next", "prev"])
def test_zero_step_never_moves(sheet: Worksheet, method: str) -> None:
    """Moving by no step is not an error."""
    result = Orm({"a": "B2"}, sheet=sheet)

    getattr(result, method)()
    getattr(result, method)(1000)

    assert str(result.tree["a"].coordinate) == "B2"


@pytest.mark.parametrize("method", ["next", "prev"])
@pytest.mark.parametrize(
    "count",
    [True, False, 1.0, "1", None, Offset(row=1)],
    ids=repr,
)
def test_count_must_be_an_int(orm: Orm, method: str, count: object) -> None:
    """Booleans and other types are rejected without moving."""
    expected = f"^n must be an int, not {type(count).__name__}$"

    with pytest.raises(TypeError, match=expected):
        getattr(orm, method)(count)

    assert _position(orm) == "A2"


@pytest.mark.parametrize("method", ["next", "prev"])
@pytest.mark.parametrize("count", [-1, -100])
def test_count_must_not_be_negative(
    orm: Orm,
    method: str,
    count: int,
) -> None:
    """The other method is the way to move in the other direction."""
    expected = f"^n must not be negative, not {count}$"

    with pytest.raises(ValueError, match=expected):
        getattr(orm, method)(count)

    assert _position(orm) == "A2"


@pytest.mark.parametrize(
    ("method", "count"),
    [("next", 1_048_575), ("next", 10**30), ("prev", 2)],
    ids=repr,
)
def test_moving_off_the_sheet_moves_nothing(
    orm: Orm,
    method: str,
    count: int,
) -> None:
    """The whole tree stays and the error names a cursor."""
    with pytest.raises(ValueError, match="out of range") as error:
        getattr(orm, method)(count)

    assert _coordinates(orm.tree) == _LAYOUT_COORDINATES
    assert _notes(error.value)[0].startswith("while moving ")


def test_moving_creates_no_cells(template: Worksheet, orm: Orm) -> None:
    """Only positions change."""
    count = _cell_count(template)

    orm.next(5)
    orm.prev(2)
    orm.move(Offset(col=3))

    assert _cell_count(template) == count


# Writing values


def test_write_places_every_item(template: Worksheet, orm: Orm) -> None:
    """Items are paired with cursors by key."""
    result = orm.write(
        {"c": 3, "a": 1, "s": {"b": 2}},
        ignore_missing=False,
    )

    assert result is None
    assert [template[name].value for name in ("A2", "B2", "C2")] == [
        1,
        2,
        3,
    ]


@pytest.mark.parametrize(
    "factory",
    [CellDataTree, dict, MappingProxyType],
    ids=lambda factory: factory.__name__,
)
def test_any_mapping_can_be_written(
    template: Worksheet,
    orm: Orm,
    factory: Callable[[dict[str, object]], Mapping[str, object]],
) -> None:
    """The data may be a CellDataTree or a plain mapping."""
    orm.write(factory({"a": "x", "s": {"b": "y"}}))

    assert template["A2"].value == "x"
    assert template["B2"].value == "y"


def test_none_empties_a_value(template: Worksheet, orm: Orm) -> None:
    """None differs from a missing key."""
    orm.write({"a": None})

    assert template["A2"].value is None


def test_missing_key_keeps_its_value(template: Worksheet, orm: Orm) -> None:
    """Only the styles are filled in, never a value."""
    template["B2"].value = "keep"

    orm.write({"a": "x"})

    assert template["B2"].value == "keep"


def test_writing_at_the_start_keeps_every_style(
    template: Worksheet,
    orm: Orm,
) -> None:
    """The template row already has its styles."""
    before = [_styles(template, name) for name in ("A2", "B2", "C2")]

    orm.write({"a": "new"})

    assert [_styles(template, name) for name in ("A2", "B2", "C2")] == before
    assert template["A2"].value == "new"


# Filling in default styles


def test_new_row_receives_every_default_style(
    template: Worksheet,
    orm: Orm,
) -> None:
    """Keys with data and keys without data are styled alike."""
    orm.next()

    orm.write({"a": "x"})

    for column in "ABC":
        assert _styles(template, f"{column}3") == _styles(
            template, f"{column}2"
        )
    assert [template[name].value for name in ("A3", "B3", "C3")] == [
        "x",
        None,
        None,
    ]


@pytest.mark.parametrize(
    "data",
    [{}, {"s": {}}, {"a": None}],
    ids=["empty", "empty-subtree", "none"],
)
def test_styles_are_filled_without_any_value(
    template: Worksheet,
    orm: Orm,
    data: dict[str, object],
) -> None:
    """Even data that writes no value styles the whole row."""
    orm.next()

    orm.write(data)

    assert _styles(template, "B3") == _styles(template, "B2")
    assert template["B3"].value is None


def test_nothing_to_write_creates_no_cell(sheet: Worksheet) -> None:
    """Without default styles, missing keys are not touched."""
    result = Orm({"a": "A1", "b": "col=1"}, sheet=sheet, step="row=1")

    result.write({})
    assert _cell_count(sheet) == 0

    result.write({"a": 1})
    assert _cell_count(sheet) == 1


def test_target_style_is_kept(template: Worksheet, orm: Orm) -> None:
    """A style that the target cell already has beats the default."""
    template["A3"].font = Font(italic=True)
    orm.next()

    orm.write({"a": "x"})

    assert template["A3"].font.i is True
    assert template["A3"].font.b is not True


def test_each_style_attribute_is_decided_on_its_own(
    template: Worksheet,
    orm: Orm,
) -> None:
    """A target fill is kept while the default font is added."""
    template["A3"].fill = PatternFill("solid", fgColor=_BLUE)
    orm.next()

    orm.write({"a": "x"})

    assert template["A3"].fill.fgColor.rgb == _BLUE
    assert template["A3"].font.b is True
    assert template["A3"].number_format == "@"


@pytest.mark.parametrize(
    ("name", "setting", "read"),
    [
        ("font", Font(color=_BLUE), lambda cell: cell.font.color.rgb),
        (
            "fill",
            PatternFill("solid", fgColor=_BLUE),
            lambda cell: cell.fill.fgColor.rgb,
        ),
        ("number_format", "0.00", lambda cell: cell.number_format),
    ],
    ids=["font", "fill", "number_format"],
)
@pytest.mark.parametrize(
    "target_styled",
    [False, True],
    ids=["blank-target", "styled-target"],
)
def test_data_style_wins_over_target_and_default(
    template: Worksheet,
    orm: Orm,
    name: str,
    setting: object,
    read: Callable[[object], object],
    target_styled: bool,
) -> None:
    """A style given with the data is always written."""
    if target_styled:
        template["A3"].font = Font(italic=True)
        template["A3"].fill = PatternFill("solid", fgColor=_GREEN)
        template["A3"].number_format = "yyyy"
    orm.next()

    orm.write({"a": CellData(value="x", **{name: setting})})

    expected = read(CellData(**{name: setting}))
    assert read(template["A3"]) == expected


def test_data_font_replaces_the_whole_default_font(
    template: Worksheet,
    orm: Orm,
) -> None:
    """Attributes are not merged inside a Font."""
    orm.next()

    orm.write({"a": CellData(value="x", font=Font(color=_BLUE))})

    assert template["A3"].font.color.rgb == _BLUE
    assert template["A3"].font.b is not True


def test_copy_of_the_default_font_changes_one_detail(
    template: Worksheet,
    orm: Orm,
) -> None:
    """The documented way to change only the color."""
    font = copy.copy(orm.default_styles["a"].font)
    font.color = _BLUE
    orm.next()

    orm.write({"a": CellData(value="x", font=font)})

    assert template["A3"].font.color.rgb == _BLUE
    assert template["A3"].font.b is True


def test_written_cell_keeps_its_style_when_written_again(
    template: Worksheet,
    orm: Orm,
) -> None:
    """The style of an earlier write wins over the default."""
    orm.next()
    orm.write({"a": CellData(value="first", font=Font(color=_BLUE))})

    orm.write({"a": "second"})

    assert template["A3"].value == "second"
    assert template["A3"].font.color.rgb == _BLUE


def test_content_of_the_start_is_not_copied(sheet: Worksheet) -> None:
    """Hyperlinks and comments stay on the template row."""
    sheet["A1"].hyperlink = _LINK
    sheet["A1"].comment = Comment("note", "author")
    sheet["A1"].font = Font(bold=True)
    result = Orm({"a": "A1"}, sheet=sheet, step="row=1")
    result.next()

    result.write({"a": "x"})

    assert sheet["A2"].hyperlink is None
    assert sheet["A2"].comment is None
    assert sheet["A2"].font.b is True


def test_column_style_does_not_count_as_a_target_style(
    template: Worksheet,
    orm: Orm,
) -> None:
    """New cells do not inherit column styles in openpyxl."""
    template.column_dimensions["A"].font = Font(italic=True)
    orm.next()

    orm.write({"a": "x"})

    assert template["A3"].font.b is True


def test_date_on_a_general_start_gets_a_date_format(
    sheet: Worksheet,
) -> None:
    """A general format is not a default, so openpyxl picks one."""
    result = Orm({"a": "A1"}, sheet=sheet, step="row=1")
    result.next()

    result.write({"a": datetime.date(2025, 1, 15)})

    assert sheet["A2"].number_format == "yyyy-mm-dd"


def test_number_format_of_the_start_is_used(sheet: Worksheet) -> None:
    """A real format of the template row is copied."""
    sheet["A1"].number_format = "0.00"
    result = Orm({"a": "A1"}, sheet=sheet, step="row=1")
    result.next()

    result.write({"a": 1.5})

    assert sheet["A2"].number_format == "0.00"


def test_missing_subtree_is_styled(template: Worksheet, orm: Orm) -> None:
    """An absent subtree still receives its styles."""
    orm.next()

    orm.write({"a": "x"})

    assert template["B3"].fill.fgColor.rgb == _GREEN


def test_styles_are_not_shared_between_rows(
    template: Worksheet,
    orm: Orm,
) -> None:
    """Each row gets its own copy, and the defaults stay intact."""
    orm.next()
    orm.write({})
    orm.next()
    orm.write({})

    assert _styles(template, "A3") == _styles(template, "A4")
    assert list(orm.default_styles["a"].keys()) == ["font", "number_format"]


def test_written_styles_survive_saving(template: Worksheet, orm: Orm) -> None:
    """The result can be saved and read back."""
    orm.next()
    orm.write({"a": "x"})

    loaded = _reload(template.parent).active

    assert loaded["A3"].value == "x"
    assert loaded["A3"].font.b is True
    assert loaded["A3"].number_format == "@"
    assert loaded["B3"].fill.fgColor.rgb == _GREEN
    assert loaded["C3"].protection.locked is False


# Shared cells


def test_earlier_data_style_is_not_overwritten_by_a_default(
    sheet: Worksheet,
) -> None:
    """A later key without data does not undo an earlier key."""
    sheet["A1"].font = Font(bold=True)
    result = Orm({"first": "A1", "second": "col=0"}, sheet=sheet)
    result.move(Offset(row=1))

    result.write({"first": CellData(value=1, font=Font(color=_BLUE))})

    assert sheet["A2"].font.color.rgb == _BLUE
    assert sheet["A2"].font.b is not True


def test_later_data_style_wins_on_a_shared_cell(sheet: Worksheet) -> None:
    """The later key decides, as in CellCursorTree."""
    sheet["A1"].font = Font(bold=True)
    result = Orm({"first": "A1", "second": "col=0"}, sheet=sheet)
    result.move(Offset(row=1))

    result.write({"second": CellData(value=2, font=Font(italic=True))})

    assert sheet["A2"].value == 2
    assert sheet["A2"].font.i is True
    assert sheet["A2"].font.b is not True


# Flags and errors


def test_extra_key_is_rejected_unless_ignored(
    template: Worksheet,
    orm: Orm,
) -> None:
    """The flag is passed on to the cursor tree."""
    count = _cell_count(template)

    with pytest.raises(ValueError, match="is not in the cursor tree"):
        orm.write({"a": 1, "zzz": 2})
    assert _cell_count(template) == count

    orm.write({"a": 1, "zzz": 2}, ignore_extra=True)
    assert template["A2"].value == 1


def test_missing_key_can_be_required(template: Worksheet, orm: Orm) -> None:
    """With ignore_missing off, no style is filled in either."""
    orm.next()
    count = _cell_count(template)

    with pytest.raises(ValueError, match=r"^\['s'\] is missing"):
        orm.write({"a": 1}, ignore_missing=False)

    assert _cell_count(template) == count


def test_unknown_attribute_is_rejected_unless_ignored(
    template: Worksheet,
    orm: Orm,
) -> None:
    """The flag is passed on to the cursors."""
    data = {"a": CellData(value=1, custom=1)}

    with pytest.raises(AttributeError, match="does not support 'custom'"):
        orm.write(data)

    orm.write(data, ignore_unknown=True)
    assert template["A2"].value == 1


@pytest.mark.parametrize(
    "method",
    [Orm.write, Orm.check_write],
    ids=["write", "check_write"],
)
@pytest.mark.parametrize(
    "name",
    ["ignore_extra", "ignore_missing", "ignore_unknown"],
)
@pytest.mark.parametrize("flag", [0, 1, None, "True"], ids=repr)
def test_flags_must_be_bools(
    template: Worksheet,
    orm: Orm,
    method: Callable[..., None],
    name: str,
    flag: object,
) -> None:
    """Truthy values are rejected before any style is filled in."""
    orm.next()
    count = _cell_count(template)

    with pytest.raises(TypeError, match=f"^{name} must be a bool"):
        method(orm, {}, **{name: flag})

    assert _cell_count(template) == count


@pytest.mark.parametrize(
    "method",
    [Orm.write, Orm.check_write],
    ids=["write", "check_write"],
)
def test_flags_are_keyword_only(
    orm: Orm,
    method: Callable[..., None],
) -> None:
    """Flags cannot be passed by position."""
    with pytest.raises(TypeError):
        method(orm, {}, True)


@pytest.mark.parametrize(
    "data",
    [None, "x", 1, [("a", 1)], CellData(value=1)],
    ids=lambda data: type(data).__name__,
)
def test_data_must_be_a_mapping(orm: Orm, data: object) -> None:
    """Pairs and single cells are not accepted."""
    with pytest.raises(TypeError, match="CellDataTree or a mapping"):
        orm.write(data)


@pytest.mark.parametrize(
    ("bad", "error"),
    [
        ([1], TypeError),
        (float("nan"), ValueError),
        (CellData(value=1, font="red"), TypeError),
        ({"x": 1}, TypeError),
    ],
    ids=["value", "nan", "style", "shape"],
)
def test_failure_in_the_last_item_writes_nothing(
    template: Worksheet,
    orm: Orm,
    bad: object,
    error: type[Exception],
) -> None:
    """No value and no default style is written."""
    orm.next()
    count = _cell_count(template)

    with pytest.raises(error):
        orm.write({"a": "x", "s": {"b": "y"}, "c": bad})

    assert _cell_count(template) == count


def test_cell_error_names_the_key(template: Worksheet, orm: Orm) -> None:
    """The note of CellCursorTree is kept."""
    with pytest.raises(TypeError) as error:
        orm.write({"s": {"b": [1]}})

    assert _notes(error.value) == ["while checking ['s']['b']"]


# Merged cells


@pytest.fixture
def merged(template: Worksheet) -> Worksheet:
    """Return the template with a merged range on its third row."""
    template.merge_cells("B3:C3")
    return template


def test_default_styles_cannot_go_into_a_merged_cell(
    merged: Worksheet,
    orm: Orm,
) -> None:
    """Only the top-left cell of a range can be written."""
    orm.next()
    count = _cell_count(merged)

    with pytest.raises(ValueError, match="only its top-left cell") as error:
        orm.write({"a": "x"})

    assert _notes(error.value) == ["while adding default styles to ['c']"]
    assert _cell_count(merged) == count
    assert merged["A3"].value is None


def test_data_for_a_merged_cell_is_rejected_as_before(
    merged: Worksheet,
    orm: Orm,
) -> None:
    """A key with data is checked by the cursor tree."""
    orm.next()

    with pytest.raises(ValueError, match="merged range") as error:
        orm.write({"c": "x"})

    assert _notes(error.value) == ["while checking ['c']"]


def test_merged_cell_without_default_styles_is_skipped(
    sheet: Worksheet,
) -> None:
    """Nothing is written there, so there is nothing to reject."""
    sheet.merge_cells("A2:B2")
    result = Orm({"a": "A1", "b": "col=1"}, sheet=sheet, step="row=1")
    result.next()

    result.write({"a": 1})

    assert sheet["A2"].value == 1


def test_top_left_cell_of_a_range_receives_styles(
    template: Worksheet,
    orm: Orm,
) -> None:
    """The anchor of a range is an ordinary target."""
    template.merge_cells("C3:D3")
    orm.next()

    orm.write({"a": "x"})

    assert template["C3"].alignment.horizontal == "center"
    assert template["C3"].protection.locked is False


# Checking without writing


_BAD_WRITES: Final[dict[str, tuple[object, dict[str, object]]]] = {
    "extra": ({"zzz": 1}, {}),
    "missing": ({}, {"ignore_missing": False}),
    "shape": ({"s": 1}, {}),
    "not-mapping": (1, {}),
    "value": ({"a": [1]}, {}),
    "unknown": ({"c": CellData(custom=1)}, {}),
    "style": ({"c": CellData(font="red")}, {}),
    "flag": ({}, {"ignore_extra": 1}),
}


@pytest.mark.parametrize(
    ("data", "options"),
    _BAD_WRITES.values(),
    ids=_BAD_WRITES,
)
def test_check_write_raises_exactly_like_write(
    template: Worksheet,
    orm: Orm,
    data: object,
    options: dict[str, object],
) -> None:
    """Type, message, and notes are the same."""
    orm.next()
    count = _cell_count(template)

    with pytest.raises(_WRITE_ERRORS) as checked:
        orm.check_write(data, **options)
    with pytest.raises(_WRITE_ERRORS) as written:
        orm.write(data, **options)

    assert type(checked.value) is type(written.value)
    assert str(checked.value) == str(written.value)
    assert _notes(checked.value) == _notes(written.value)
    assert _cell_count(template) == count


def test_check_write_reports_merged_default_styles(
    merged: Worksheet,
    orm: Orm,
) -> None:
    """The styles to fill in are checked as well."""
    orm.next()

    with pytest.raises(ValueError) as checked:
        orm.check_write({"a": "x"})
    with pytest.raises(ValueError) as written:
        orm.write({"a": "x"})

    assert str(checked.value) == str(written.value)
    assert _notes(checked.value) == _notes(written.value)


def test_successful_check_writes_nothing(
    template: Worksheet,
    orm: Orm,
) -> None:
    """A passing check creates no cell, even with styles to fill in."""
    orm.next()
    count = _cell_count(template)

    result = orm.check_write(
        {"a": "x", "s": {"b": "y"}, "c": "z"},
        ignore_missing=False,
    )

    assert result is None
    assert _cell_count(template) == count
    assert _position(orm) == "A3"


# Copying


@pytest.mark.parametrize(
    "duplicate",
    [Orm.copy, copy.copy, Orm],
    ids=["method", "copy", "constructor"],
)
def test_copy_keeps_position_styles_and_step(
    orm: Orm,
    duplicate: Callable[[Orm], Orm],
) -> None:
    """A copy starts where the original is now."""
    orm.next()

    result = duplicate(orm)

    assert type(result) is Orm
    assert result is not orm
    assert result.sheet is orm.sheet
    assert result.step == orm.step
    assert _position(result) == "A3"
    assert list(result.default_styles["a"].keys()) == ["font", "number_format"]


@pytest.mark.parametrize(
    "duplicate",
    [Orm.copy, copy.copy, Orm],
    ids=["method", "copy", "constructor"],
)
def test_copy_moves_independently(
    orm: Orm,
    duplicate: Callable[[Orm], Orm],
) -> None:
    """Moving or changing one does not affect the other."""
    result = duplicate(orm)

    result.next(3)
    result.step = "col=1"
    orm.move(Offset(col=1))

    assert _position(result) == "A5"
    assert _position(orm) == "B2"
    assert orm.step == Offset(row=1)


def test_copy_does_not_read_the_styles_again(
    template: Worksheet,
    orm: Orm,
) -> None:
    """The copy uses the styles of the original start."""
    template["A2"].font = Font(italic=True)
    orm.next()
    result = orm.copy()

    result.write({"a": "x"})

    assert template["A3"].font.b is True
    assert template["A3"].font.i is not True


def test_copy_marks_a_start_for_a_new_block(
    template: Worksheet,
    orm: Orm,
) -> None:
    """The documented way to begin again further down."""
    start = orm.copy()
    orm.next(2)

    block = start.copy()
    block.move(Offset(row=6))
    block.write({"a": "x"})

    assert _position(block) == "A8"
    assert template["A8"].font.b is True
    assert template["B8"].fill.fgColor.rgb == _GREEN


@pytest.mark.parametrize(
    "kwargs",
    [
        {"sheet": None},
        {"step": None},
        {"step": "row=1"},
        {"sheet": None, "step": None},
    ],
    ids=repr,
)
def test_orm_cannot_be_combined_with_keywords(
    template: Worksheet,
    orm: Orm,
    kwargs: dict[str, object],
) -> None:
    """Even values that match the original are rejected."""
    if "sheet" in kwargs:
        kwargs = {**kwargs, "sheet": template}

    with pytest.raises(TypeError, match="cannot be combined with an Orm"):
        Orm(orm, **kwargs)


# Equality, hashing, and representation


def test_orm_is_only_equal_to_itself(orm: Orm) -> None:
    """Content is not compared."""
    same = orm

    assert orm == same
    # != is tested on its own because it uses a different path.
    assert not orm != same  # noqa: SIM202
    assert orm != orm.copy()
    assert orm != Orm(_LAYOUT, sheet=orm.sheet, step="row=1")


def test_orm_is_not_hashable(orm: Orm) -> None:
    """A movable object cannot be a key."""
    with pytest.raises(TypeError):
        hash(orm)


def test_repr_shows_coordinates_sheet_and_step(orm: Orm) -> None:
    """The repr follows moves and step changes."""
    expected = (
        "Orm({'a': 'A2', 's': {'b': 'B2'}, 'c': 'C2'}, "
        "sheet='Sheet', step=Offset(row=1, col=0))"
    )

    assert repr(orm) == expected
    assert str(orm) == expected

    orm.next()
    orm.step = None

    assert repr(orm) == (
        "Orm({'a': 'A3', 's': {'b': 'B3'}, 'c': 'C3'}, "
        "sheet='Sheet', step=Offset(row=0, col=0))"
    )


# Public API and documentation


def test_docstring_examples_are_correct() -> None:
    """Every example in the module docstrings runs as written."""
    result = doctest.testmod(orm_module)

    assert result.attempted > 0
    assert result.failed == 0


def test_package_exports_the_class() -> None:
    """The top-level package exposes Orm."""
    assert excelio.Orm is Orm
    assert "Orm" in excelio.__all__
