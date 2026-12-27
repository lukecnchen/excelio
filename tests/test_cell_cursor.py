"""Unit tests for excelio.cell_cursor."""

from __future__ import annotations

import copy
import datetime
import doctest
import io
from decimal import Decimal
from fractions import Fraction
from typing import Final

import openpyxl
import pytest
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
from openpyxl.utils.exceptions import IllegalCharacterError
from openpyxl.workbook import Workbook
from openpyxl.worksheet.hyperlink import Hyperlink
from openpyxl.worksheet.worksheet import Worksheet

import excelio
from excelio import cell_cursor as cell_cursor_module
from excelio.cell_cursor import CellCursor
from excelio.cell_data import CellData
from excelio.coordinate import Coordinate
from excelio.offset import Offset


_RED: Final[str] = "00FF0000"
_GREEN: Final[str] = "0000FF00"
_BLUE: Final[str] = "000000FF"
_LINK: Final[str] = "https://example.com"


@pytest.fixture
def sheet() -> Worksheet:
    """Return an empty worksheet in a new workbook."""
    return openpyxl.Workbook().active


@pytest.fixture
def prepared(sheet: Worksheet) -> Worksheet:
    """Return a sheet whose cell A1 has a value and several styles."""
    cell = sheet["A1"]
    cell.value = "old"
    cell.font = Font(bold=True, color=_RED)
    cell.fill = PatternFill("solid", fgColor=_GREEN)
    cell.number_format = "0.00"
    cell.comment = Comment("old note", "author")
    return sheet


def _reload(workbook: Workbook) -> Workbook:
    """Save a workbook to memory and load it again."""
    stream = io.BytesIO()
    workbook.save(stream)
    stream.seek(0)
    return openpyxl.load_workbook(stream)


def _cell_count(sheet: Worksheet) -> int:
    """Return how many cells the sheet has created."""
    # openpyxl has no public way to count cells without creating them.
    return len(sheet._cells)


def _snapshot(sheet: Worksheet, address: str) -> tuple[object, ...]:
    """Capture everything about a cell that a write could change."""
    cell = sheet[address]
    return (
        cell.value,
        copy.copy(cell.font),
        copy.copy(cell.fill),
        copy.copy(cell.border),
        copy.copy(cell.alignment),
        copy.copy(cell.protection),
        cell.number_format,
        None if cell.hyperlink is None else cell.hyperlink.target,
        None if cell.comment is None else cell.comment.text,
    )


# Construction


@pytest.mark.parametrize(
    ("coordinate", "expected"),
    [
        ("A1", "A1"),
        ("b3", "B3"),
        ("GA29", "GA29"),
        ("XFD1048576", "XFD1048576"),
        (Coordinate("C5"), "C5"),
    ],
    ids=ascii,
)
def test_new_cursor_points_at_the_coordinate(
    sheet: Worksheet,
    coordinate: str,
    expected: str,
) -> None:
    """The coordinate is stored as a Coordinate."""
    cursor = CellCursor(sheet, coordinate)

    assert type(cursor.coordinate) is Coordinate
    assert str(cursor.coordinate) == expected
    assert cursor.sheet is sheet


def test_arguments_can_be_passed_by_keyword(sheet: Worksheet) -> None:
    """Both parameters have usable names."""
    cursor = CellCursor(sheet=sheet, coordinate="B2")

    assert cursor.coordinate == "B2"


@pytest.mark.parametrize(
    "value",
    [None, "Sheet", 1, object()],
    ids=lambda value: type(value).__name__,
)
def test_sheet_must_be_a_worksheet(value: object) -> None:
    """Other objects are rejected, naming their type."""
    expected = f"openpyxl Worksheet, not {type(value).__name__}$"

    with pytest.raises(TypeError, match=expected):
        CellCursor(value, "A1")


def test_other_openpyxl_objects_are_not_worksheets() -> None:
    """A workbook, a cell, and special sheets are rejected."""
    workbook = openpyxl.Workbook()
    write_only = openpyxl.Workbook(write_only=True).create_sheet()
    candidates = [
        workbook,
        workbook.active["A1"],
        workbook.create_chartsheet(),
        write_only,
    ]

    for candidate in candidates:
        with pytest.raises(TypeError, match="openpyxl Worksheet"):
            CellCursor(candidate, "A1")


def test_sheet_of_a_loaded_workbook_is_accepted(sheet: Worksheet) -> None:
    """A template read from a file can be written."""
    loaded = _reload(sheet.parent).active

    CellCursor(loaded, "A1").write("x")

    assert loaded["A1"].value == "x"


@pytest.mark.parametrize(
    "coordinate",
    ["", "A", "1", "A0", "XFE1", "A1048577", "$A$1", "A1:B2", " A1"],
    ids=ascii,
)
def test_invalid_coordinate_is_rejected(
    sheet: Worksheet,
    coordinate: str,
) -> None:
    """The rules of Coordinate apply."""
    with pytest.raises(ValueError, match="coordinate"):
        CellCursor(sheet, coordinate)


@pytest.mark.parametrize("coordinate", [None, 1, (1, 1), Offset()], ids=repr)
def test_non_string_coordinate_is_rejected(
    sheet: Worksheet,
    coordinate: object,
) -> None:
    """A coordinate must be a string."""
    with pytest.raises(TypeError, match="must be a str or a Coordinate"):
        CellCursor(sheet, coordinate)


# Properties and representation


@pytest.mark.parametrize("name", ["coordinate", "sheet", "extra"])
def test_attributes_cannot_be_assigned(sheet: Worksheet, name: str) -> None:
    """Properties are read-only and new attributes are refused."""
    cursor = CellCursor(sheet, "A1")

    with pytest.raises(AttributeError):
        setattr(cursor, name, "B2")

    assert cursor.coordinate == "A1"
    assert cursor.sheet is sheet


def test_instance_has_no_attribute_dictionary(sheet: Worksheet) -> None:
    """Slots keep the cursor free of extra state."""
    assert not hasattr(CellCursor(sheet, "A1"), "__dict__")


def test_repr_shows_the_title_and_the_coordinate(sheet: Worksheet) -> None:
    """The repr follows the current position and title."""
    sheet.title = "Basic Info"
    cursor = CellCursor(sheet, "b3")

    assert repr(cursor) == "CellCursor(sheet='Basic Info', coordinate='B3')"

    cursor.move_to("C4")
    sheet.title = "Other"

    assert repr(cursor) == "CellCursor(sheet='Other', coordinate='C4')"


# Moving


@pytest.mark.parametrize(
    ("start", "offset", "expected"),
    [
        ("B3", Offset(), "B3"),
        ("B3", Offset(row=1, col=1), "C4"),
        ("C4", Offset(row=-1, col=-1), "B3"),
        ("Z1", Offset(col=1), "AA1"),
        ("A1", Offset(row=1_048_575, col=16_383), "XFD1048576"),
    ],
    ids=repr,
)
def test_move_changes_the_position(
    sheet: Worksheet,
    start: str,
    offset: Offset,
    expected: str,
) -> None:
    """A relative movement is applied to the current position."""
    cursor = CellCursor(sheet, start)

    result = cursor.move(offset)

    assert result is None
    assert cursor.coordinate == expected


def test_moves_accumulate(sheet: Worksheet) -> None:
    """Each move starts where the previous one ended."""
    cursor = CellCursor(sheet, "A1")

    for _ in range(5):
        cursor.move(Offset(row=2, col=1))

    assert cursor.coordinate == "F11"


@pytest.mark.parametrize(
    ("start", "offset"),
    [
        ("A1", Offset(row=-1)),
        ("A1", Offset(col=-1)),
        ("XFD1", Offset(col=1)),
        ("A1048576", Offset(row=1)),
        ("C3", Offset(row=1, col=-3)),
    ],
    ids=repr,
)
def test_move_outside_the_sheet_keeps_the_position(
    sheet: Worksheet,
    start: str,
    offset: Offset,
) -> None:
    """A failed move changes nothing, even if one axis was valid."""
    cursor = CellCursor(sheet, start)

    with pytest.raises(ValueError, match="out of range"):
        cursor.move(offset)

    assert cursor.coordinate == start


@pytest.mark.parametrize(
    "offset",
    [None, "row=1", (1, 0), 1, Coordinate("A1")],
    ids=repr,
)
def test_move_requires_an_offset(sheet: Worksheet, offset: object) -> None:
    """Offset strings and other values are not accepted."""
    cursor = CellCursor(sheet, "B2")

    with pytest.raises(TypeError, match="offset must be an Offset"):
        cursor.move(offset)

    assert cursor.coordinate == "B2"


@pytest.mark.parametrize(
    ("target", "expected"),
    [
        ("E8", "E8"),
        ("e8", "E8"),
        (Coordinate("AA10"), "AA10"),
        ("XFD1048576", "XFD1048576"),
        ("A1", "A1"),
    ],
    ids=ascii,
)
def test_move_to_sets_the_position(
    sheet: Worksheet,
    target: str,
    expected: str,
) -> None:
    """An absolute movement ignores the current position."""
    cursor = CellCursor(sheet, "C3")

    result = cursor.move_to(target)

    assert result is None
    assert type(cursor.coordinate) is Coordinate
    assert str(cursor.coordinate) == expected


@pytest.mark.parametrize(
    ("target", "error"),
    [
        ("XFE1", ValueError),
        ("A0", ValueError),
        ("bad", ValueError),
        ("row=1", ValueError),
        ("", ValueError),
        (None, TypeError),
        (5, TypeError),
        (Offset(row=1), TypeError),
    ],
    ids=repr,
)
def test_failed_move_to_keeps_the_position(
    sheet: Worksheet,
    target: object,
    error: type[Exception],
) -> None:
    """An invalid target changes nothing."""
    cursor = CellCursor(sheet, "C3")

    with pytest.raises(error):
        cursor.move_to(target)

    assert cursor.coordinate == "C3"


def test_moving_does_not_touch_the_sheet(sheet: Worksheet) -> None:
    """Creating and moving a cursor creates no cells."""
    cursor = CellCursor(sheet, "A1")

    cursor.move(Offset(row=100, col=100))
    cursor.move_to("XFD1048576")

    assert _cell_count(sheet) == 0


def test_moving_does_not_move_cell_content(prepared: Worksheet) -> None:
    """Only the cursor moves, never the content."""
    before = _snapshot(prepared, "A1")

    CellCursor(prepared, "A1").move(Offset(row=3))

    assert _snapshot(prepared, "A1") == before
    assert prepared["A4"].value is None


# Copying


@pytest.mark.parametrize(
    "duplicate",
    [CellCursor.copy, copy.copy],
    ids=["method", "copy"],
)
def test_copy_is_an_independent_cursor(
    sheet: Worksheet,
    duplicate: object,
) -> None:
    """A copy shares the sheet but moves on its own."""
    original = CellCursor(sheet, "B2")

    other = duplicate(original)

    assert type(other) is CellCursor
    assert other is not original
    assert other.sheet is sheet
    assert other.coordinate == "B2"

    other.move(Offset(row=1))
    original.move(Offset(col=1))

    assert other.coordinate == "B3"
    assert original.coordinate == "C2"


def test_cursors_are_compared_by_identity(sheet: Worksheet) -> None:
    """Two cursors on one cell are still different cursors."""
    cursor = CellCursor(sheet, "A1")

    assert cursor != CellCursor(sheet, "A1")
    assert cursor != cursor.copy()


# Writing plain values


@pytest.mark.parametrize(
    "value",
    [
        "Hello",
        "",
        "中文\n第二行",
        "123",
        0,
        -5,
        2.5,
        True,
        False,
        None,
        Decimal("1.5"),
        datetime.date(2025, 1, 15),
        datetime.datetime(2025, 1, 15, 8, 30),
        datetime.time(8, 30),
        datetime.timedelta(hours=5),
    ],
    ids=repr,
)
def test_plain_value_is_written(sheet: Worksheet, value: object) -> None:
    """Any value that openpyxl supports can be written."""
    result = CellCursor(sheet, "B3").write(value)

    assert result is None
    assert type(sheet["B3"].value) is type(value)
    assert sheet["B3"].value == value


def test_plain_value_keeps_every_style(prepared: Worksheet) -> None:
    """Only the value changes."""
    before = _snapshot(prepared, "A1")

    CellCursor(prepared, "A1").write("new")

    assert _snapshot(prepared, "A1") == ("new", *before[1:])


def test_writing_only_affects_the_target(sheet: Worksheet) -> None:
    """Exactly one cell is created."""
    CellCursor(sheet, "C3").write("x")

    assert _cell_count(sheet) == 1
    assert sheet.calculate_dimension() == "C3:C3"


def test_writing_again_overwrites(sheet: Worksheet) -> None:
    """Existing content is replaced."""
    cursor = CellCursor(sheet, "A1")

    cursor.write("first")
    cursor.write("second")

    assert sheet["A1"].value == "second"


def test_write_follows_the_cursor(sheet: Worksheet) -> None:
    """Each write goes to the current position."""
    cursor = CellCursor(sheet, "B3")

    cursor.write("a")
    cursor.move(Offset(row=1, col=1))
    cursor.write("b")
    cursor.move_to("E8")
    cursor.write("c")

    assert [sheet[name].value for name in ("B3", "C4", "E8")] == [
        "a",
        "b",
        "c",
    ]


def test_last_cell_of_the_sheet_can_be_written(sheet: Worksheet) -> None:
    """The bottom-right corner works."""
    CellCursor(sheet, "XFD1048576").write("end")

    assert sheet["XFD1048576"].value == "end"


@pytest.mark.parametrize(
    "value",
    [
        [1],
        (1,),
        {"a": 1},
        {1},
        object(),
        Fraction(1, 2),
        1j,
        Offset(),
    ],
    ids=lambda value: type(value).__name__,
)
def test_unsupported_value_is_rejected(
    prepared: Worksheet,
    value: object,
) -> None:
    """A value of an unsupported type changes nothing."""
    before = _snapshot(prepared, "A1")
    expected = f"^a cell cannot store a {type(value).__name__}$"

    with pytest.raises(TypeError, match=expected):
        CellCursor(prepared, "A1").write(value)

    assert _snapshot(prepared, "A1") == before


@pytest.mark.parametrize("character", ["\x00", "\x01", "\x0b", "\x1f"])
def test_illegal_character_raises_value_error(
    prepared: Worksheet,
    character: str,
) -> None:
    """The openpyxl error is converted and kept as the cause."""
    before = _snapshot(prepared, "A1")

    with pytest.raises(ValueError) as error:
        CellCursor(prepared, "A1").write(f"bad{character}")

    assert isinstance(error.value.__cause__, IllegalCharacterError)
    assert _snapshot(prepared, "A1") == before


_NON_FINITE: Final[list[float | Decimal]] = [
    float("nan"),
    float("inf"),
    float("-inf"),
    Decimal("NaN"),
    Decimal("sNaN"),
    Decimal("Infinity"),
    Decimal("-Infinity"),
]


@pytest.mark.parametrize("value", _NON_FINITE, ids=repr)
@pytest.mark.parametrize("wrapped", [False, True], ids=["plain", "data"])
def test_non_finite_number_is_rejected(
    prepared: Worksheet,
    value: float | Decimal,
    wrapped: bool,
) -> None:
    """These would be empty after saving, so nothing is written."""
    before = _snapshot(prepared, "A1")
    data = CellData(value=value, font=Font(italic=True)) if wrapped else value

    with pytest.raises(ValueError, match="a cell cannot store"):
        CellCursor(prepared, "A1").write(data)

    assert _snapshot(prepared, "A1") == before


def test_rejected_number_creates_no_cell(sheet: Worksheet) -> None:
    """The check runs before the sheet is read."""
    with pytest.raises(ValueError):
        CellCursor(sheet, "Z99").write(float("nan"))

    assert _cell_count(sheet) == 0


@pytest.mark.parametrize(
    "value",
    [
        datetime.datetime(2025, 1, 1, 8, tzinfo=datetime.UTC),
        datetime.datetime(
            2025,
            1,
            1,
            tzinfo=datetime.timezone(datetime.timedelta(hours=8)),
        ),
        datetime.time(8, 30, tzinfo=datetime.UTC),
    ],
    ids=["utc-datetime", "offset-datetime", "utc-time"],
)
@pytest.mark.parametrize("wrapped", [False, True], ids=["plain", "data"])
def test_time_zone_is_rejected(
    prepared: Worksheet,
    value: datetime.datetime | datetime.time,
    wrapped: bool,
) -> None:
    """Such a workbook could not be saved, so nothing is written."""
    before = _snapshot(prepared, "A1")
    data = CellData(value=value, font=Font(italic=True)) if wrapped else value

    with pytest.raises(ValueError, match="cannot store a time zone"):
        CellCursor(prepared, "A1").write(data)

    assert _snapshot(prepared, "A1") == before
    _reload(prepared.parent)


@pytest.mark.parametrize(
    "value",
    [0.0, -0.0, 1.7976931348623157e308, 5e-324, Decimal("-0.00")],
    ids=repr,
)
def test_extreme_finite_numbers_are_accepted(
    sheet: Worksheet,
    value: float | Decimal,
) -> None:
    """Only values that are not finite are refused."""
    CellCursor(sheet, "A1").write(value)

    assert sheet["A1"].value == value


def test_string_with_equals_sign_becomes_a_formula(sheet: Worksheet) -> None:
    """Pin current behavior: openpyxl treats it as a formula."""
    CellCursor(sheet, "A1").write("=1+1")

    assert sheet["A1"].data_type == "f"


def test_number_like_string_stays_text(sheet: Worksheet) -> None:
    """Strings are not converted to numbers."""
    CellCursor(sheet, "A1").write("00123")

    loaded = _reload(sheet.parent).active["A1"]

    assert (loaded.value, loaded.data_type) == ("00123", "s")


# Writing CellData


def test_every_attribute_is_written(sheet: Worksheet) -> None:
    """All nine supported attributes reach the cell."""
    data = CellData(
        value="v",
        font=Font(color=_RED),
        fill=PatternFill("solid", fgColor=_GREEN),
        border=Border(left=Side(style="thin")),
        alignment=Alignment(indent=2),
        number_format="0.00",
        protection=Protection(locked=False),
        hyperlink=_LINK,
        comment=Comment("note", "author"),
    )

    CellCursor(sheet, "C5").write(data)

    cell = sheet["C5"]
    assert cell.value == "v"
    assert cell.font.color.rgb == _RED
    assert cell.fill.fgColor.rgb == _GREEN
    assert cell.border.left.style == "thin"
    assert cell.alignment.indent == 2
    assert cell.number_format == "0.00"
    assert cell.protection.locked is False
    assert cell.hyperlink.target == _LINK
    assert cell.hyperlink.ref == "C5"
    assert cell.comment.text == "note"
    assert cell.comment.parent is cell


@pytest.mark.parametrize(
    ("name", "setting", "changed_index"),
    [
        ("value", "new", 0),
        ("font", Font(italic=True), 1),
        ("fill", GradientFill(stop=[_RED, _BLUE]), 2),
        ("border", Border(top=Side(style="thick")), 3),
        ("alignment", Alignment(wrap_text=True), 4),
        ("protection", Protection(hidden=True), 5),
        ("number_format", "yyyy", 6),
        ("hyperlink", _LINK, 7),
        ("comment", Comment("new note", "author"), 8),
    ],
    ids=lambda item: item if isinstance(item, str) else "",
)
def test_only_the_given_attribute_changes(
    prepared: Worksheet,
    name: str,
    setting: object,
    changed_index: int,
) -> None:
    """Attributes that the data does not hold stay as they were."""
    before = _snapshot(prepared, "A1")

    CellCursor(prepared, "A1").write(CellData(**{name: setting}))

    after = _snapshot(prepared, "A1")
    changed = [i for i in range(len(before)) if before[i] != after[i]]
    assert changed == [changed_index]


def test_none_value_clears_the_cell(prepared: Worksheet) -> None:
    """An explicit None empties the value and keeps the styles."""
    CellCursor(prepared, "A1").write(CellData(value=None))

    assert prepared["A1"].value is None
    assert prepared["A1"].font.b is True


def test_none_removes_a_comment(prepared: Worksheet) -> None:
    """A comment of None deletes the existing comment."""
    CellCursor(prepared, "A1").write(CellData(comment=None))

    assert prepared["A1"].comment is None
    assert _reload(prepared.parent).active["A1"].comment is None


def test_none_removes_a_hyperlink(sheet: Worksheet) -> None:
    """A hyperlink of None deletes the existing link."""
    cursor = CellCursor(sheet, "A1")
    cursor.write(CellData(hyperlink=_LINK))

    cursor.write(CellData(hyperlink=None))

    assert sheet["A1"].hyperlink is None
    assert _reload(sheet.parent).active["A1"].hyperlink is None


def test_rich_text_is_written_as_a_copy(sheet: Worksheet) -> None:
    """Later changes to the rich text do not reach the cell."""
    text = CellRichText([TextBlock(InlineFont(b=True), "bold"), " plain"])

    CellCursor(sheet, "A1").write(text)
    text[0].text = "changed"

    assert type(sheet["A1"].value) is CellRichText
    assert sheet["A1"].value[0].text == "bold"


def test_inline_font_is_accepted_as_a_font(sheet: Worksheet) -> None:
    """A subclass of Font passes the check and can be saved."""
    CellCursor(sheet, "A1").write(CellData(value="x", font=InlineFont(b=True)))

    assert _reload(sheet.parent).active["A1"].font.b is True


def test_style_proxy_from_another_cell_can_be_written(
    prepared: Worksheet,
) -> None:
    """A style read directly from a cell is usable."""
    data = CellData(font=prepared["A1"].font)

    CellCursor(prepared, "B1").write(data)

    assert prepared["B1"].font.color.rgb == _RED


def test_hyperlink_object_can_be_written(sheet: Worksheet) -> None:
    """The ref of a Hyperlink object is replaced by the target cell."""
    link = Hyperlink(ref="Z9", target=_LINK, tooltip="tip")

    CellCursor(sheet, "B2").write(CellData(hyperlink=link))

    assert sheet["B2"].hyperlink.ref == "B2"
    assert sheet["B2"].hyperlink.tooltip == "tip"
    assert link.ref == "Z9"


# The cell never shares objects with the data


def test_changing_data_later_does_not_change_the_cell(
    sheet: Worksheet,
) -> None:
    """Every written object is a copy."""
    data = CellData(
        font=Font(color=_RED),
        fill=PatternFill("solid", fgColor=_GREEN),
        hyperlink=Hyperlink(ref="A1", target=_LINK),
        comment=Comment("note", "author"),
    )
    CellCursor(sheet, "A1").write(data)

    data.font.color.rgb = _BLUE
    data.fill.fgColor.rgb = _BLUE
    data.hyperlink.target = "changed"
    data.comment.text = "changed"

    assert sheet["A1"].font.color.rgb == _RED
    assert sheet["A1"].fill.fgColor.rgb == _GREEN
    assert sheet["A1"].hyperlink.target == _LINK
    assert sheet["A1"].comment.text == "note"


def test_writing_does_not_modify_the_data(sheet: Worksheet) -> None:
    """The data keeps its attributes, even skipped ones."""
    link = Hyperlink(ref="Z9", target=_LINK)
    data = CellData(value="v", hyperlink=link, custom=1)

    CellCursor(sheet, "B2").write(data, ignore_unknown=True)

    assert [name for name, _ in data.items()] == [
        "value",
        "hyperlink",
        "custom",
    ]
    assert data.hyperlink.ref == "Z9"


def test_one_data_object_can_be_written_to_many_cells(
    sheet: Worksheet,
) -> None:
    """Each cell gets its own comment and hyperlink."""
    data = CellData(hyperlink=_LINK, comment=Comment("note", "author"))

    CellCursor(sheet, "A1").write(data)
    CellCursor(sheet, "A2").write(data)

    first, second = sheet["A1"], sheet["A2"]
    assert first.comment is not second.comment
    assert first.comment.parent is first
    assert second.comment.parent is second
    assert (first.hyperlink.ref, second.hyperlink.ref) == ("A1", "A2")


# Write order


def test_hyperlink_alone_fills_the_empty_value(sheet: Worksheet) -> None:
    """The openpyxl library uses the address as the value."""
    CellCursor(sheet, "A1").write(CellData(hyperlink=_LINK))

    assert sheet["A1"].value == _LINK


@pytest.mark.parametrize("value", [None, "text", 0, ""], ids=repr)
def test_explicit_value_wins_over_the_hyperlink(
    sheet: Worksheet,
    value: object,
) -> None:
    """The value is written after the hyperlink."""
    data = CellData(value=value, hyperlink=_LINK)

    CellCursor(sheet, "A1").write(data)

    assert sheet["A1"].value == value
    assert sheet["A1"].hyperlink.target == _LINK


@pytest.mark.parametrize("format_first", [True, False])
def test_explicit_number_format_wins_over_a_date(
    sheet: Worksheet,
    format_first: bool,
) -> None:
    """The order inside the data does not matter."""
    day = datetime.date(2025, 1, 15)
    if format_first:
        data = CellData(number_format="0.00", value=day)
    else:
        data = CellData(value=day, number_format="0.00")

    CellCursor(sheet, "A1").write(data)

    assert sheet["A1"].number_format == "0.00"


@pytest.mark.parametrize(
    ("template_format", "expected"),
    [("General", "yyyy-mm-dd"), ("yyyy/mm/dd", "yyyy/mm/dd")],
)
def test_date_keeps_a_date_format_of_the_template(
    sheet: Worksheet,
    template_format: str,
    expected: str,
) -> None:
    """Only a general format is replaced by openpyxl."""
    sheet["A1"].number_format = template_format

    CellCursor(sheet, "A1").write(datetime.date(2025, 1, 15))

    assert sheet["A1"].number_format == expected


# Unsupported attribute names


@pytest.mark.parametrize(
    "name",
    ["custom", "style", "data_type", "row", "parent", "Value", "fnot"],
)
def test_unknown_attribute_is_rejected(
    prepared: Worksheet,
    name: str,
) -> None:
    """Only the nine listed attributes can be written."""
    before = _snapshot(prepared, "A1")
    data = CellData(value="new", **{name: 1})

    with pytest.raises(AttributeError, match=f"does not support '{name}'"):
        CellCursor(prepared, "A1").write(data)

    assert _snapshot(prepared, "A1") == before


def test_every_unknown_name_is_listed(sheet: Worksheet) -> None:
    """The message names all of them and the way to skip them."""
    data = CellData(first=1, second=2)

    with pytest.raises(AttributeError) as error:
        CellCursor(sheet, "A1").write(data)

    assert str(error.value) == (
        "a cell does not support 'first', 'second'; "
        "pass ignore_unknown=True to skip them"
    )


def test_ignore_unknown_writes_the_rest(sheet: Worksheet) -> None:
    """Skipped attributes do not reach the cell."""
    data = CellData(value="v", custom=1, style="Good")

    CellCursor(sheet, "A1").write(data, ignore_unknown=True)

    assert sheet["A1"].value == "v"
    assert sheet["A1"].style == "Normal"


def test_ignore_unknown_does_not_skip_type_checks(sheet: Worksheet) -> None:
    """A bad supported attribute is still an error."""
    data = CellData(font="red", custom=1)

    with pytest.raises(TypeError, match="font must be"):
        CellCursor(sheet, "A1").write(data, ignore_unknown=True)


@pytest.mark.parametrize("flag", [0, 1, None, "True"], ids=repr)
def test_ignore_unknown_must_be_a_bool(
    sheet: Worksheet,
    flag: object,
) -> None:
    """Truthy values are not accepted."""
    with pytest.raises(TypeError, match="ignore_unknown must be a bool"):
        CellCursor(sheet, "A1").write("x", ignore_unknown=flag)

    assert _cell_count(sheet) == 0


def test_ignore_unknown_is_keyword_only(sheet: Worksheet) -> None:
    """The flag cannot be passed by position."""
    with pytest.raises(TypeError):
        CellCursor(sheet, "A1").write("x", True)


# Attribute types


@pytest.mark.parametrize(
    ("name", "setting"),
    [
        ("font", "red"),
        ("font", None),
        ("font", PatternFill()),
        ("fill", Font()),
        ("fill", None),
        ("border", Side()),
        ("border", None),
        ("alignment", "center"),
        ("alignment", None),
        ("protection", True),
        ("protection", None),
        ("number_format", None),
        ("number_format", 5),
        ("hyperlink", 5),
        ("hyperlink", [_LINK]),
        ("comment", "text"),
        ("comment", 1),
    ],
    ids=lambda item: item if isinstance(item, str) else type(item).__name__,
)
def test_wrong_attribute_type_changes_nothing(
    prepared: Worksheet,
    name: str,
    setting: object,
) -> None:
    """The check happens before the value is written."""
    before = _snapshot(prepared, "A1")
    attributes = {"value": "new", name: setting}

    with pytest.raises(TypeError, match=f"^{name} must be "):
        CellCursor(prepared, "A1").write(CellData(**attributes))

    assert _snapshot(prepared, "A1") == before


def test_type_error_lists_every_allowed_type(sheet: Worksheet) -> None:
    """The message is readable when several types are allowed."""
    with pytest.raises(TypeError) as error:
        CellCursor(sheet, "A1").write(CellData(hyperlink=5))

    assert str(error.value) == (
        "hyperlink must be str or Hyperlink or None, not int"
    )


def test_bad_value_with_good_styles_changes_nothing(
    prepared: Worksheet,
) -> None:
    """No style or link is written when the value is rejected."""
    before = _snapshot(prepared, "A1")
    data = CellData(value=[1], font=Font(italic=True), hyperlink=_LINK)

    with pytest.raises(TypeError):
        CellCursor(prepared, "A1").write(data)

    assert _snapshot(prepared, "A1") == before


@pytest.mark.parametrize(
    ("data", "error"),
    [
        (CellData(custom=1), AttributeError),
        (CellData(font="red"), TypeError),
        (CellData(value=[1]), TypeError),
        (CellData(value="bad\x01"), ValueError),
    ],
    ids=["unknown", "type", "value", "character"],
)
def test_failed_write_creates_no_cell(
    sheet: Worksheet,
    data: CellData,
    error: type[Exception],
) -> None:
    """A rejected write leaves the sheet untouched."""
    with pytest.raises(error):
        CellCursor(sheet, "Z99").write(data)

    assert _cell_count(sheet) == 0


# Nothing to write


@pytest.mark.parametrize(
    ("data", "ignore_unknown"),
    [(CellData(), False), (CellData(custom=1), True)],
    ids=["empty", "only-unknown"],
)
def test_nothing_to_write_creates_no_cell(
    sheet: Worksheet,
    data: CellData,
    ignore_unknown: bool,
) -> None:
    """The sheet is not even read."""
    CellCursor(sheet, "Z99").write(data, ignore_unknown=ignore_unknown)

    assert _cell_count(sheet) == 0


def test_empty_data_keeps_an_existing_cell(prepared: Worksheet) -> None:
    """Writing nothing changes nothing."""
    before = _snapshot(prepared, "A1")

    CellCursor(prepared, "A1").write(CellData())

    assert _snapshot(prepared, "A1") == before


# Checking without writing


# check_write and write raise only these errors.
_WRITE_ERRORS: Final[tuple[type[Exception], ...]] = (
    AttributeError,
    TypeError,
    ValueError,
)

_BAD_WRITES: Final[dict[str, tuple[object, dict[str, object]]]] = {
    "unknown": (CellData(value="v", custom=1), {}),
    "type": (CellData(value="v", font="red"), {}),
    "unsupported-value": ([1], {}),
    "nan": (float("nan"), {}),
    "character": ("bad\x01", {}),
    "time-zone": (datetime.time(1, tzinfo=datetime.UTC), {}),
    "flag": ("v", {"ignore_unknown": 1}),
}


@pytest.mark.parametrize(
    ("data", "options"),
    _BAD_WRITES.values(),
    ids=_BAD_WRITES,
)
def test_check_write_raises_exactly_like_write(
    prepared: Worksheet,
    data: object,
    options: dict[str, object],
) -> None:
    """Both methods raise the same error with the same message."""
    cursor = CellCursor(prepared, "A1")
    before = _snapshot(prepared, "A1")

    with pytest.raises(_WRITE_ERRORS) as checked:
        cursor.check_write(data, **options)
    with pytest.raises(_WRITE_ERRORS) as written:
        cursor.write(data, **options)

    assert type(checked.value) is type(written.value)
    assert str(checked.value) == str(written.value)
    assert _snapshot(prepared, "A1") == before


@pytest.mark.parametrize(
    ("data", "options"),
    _BAD_WRITES.values(),
    ids=_BAD_WRITES,
)
def test_failed_check_creates_no_cell(
    sheet: Worksheet,
    data: object,
    options: dict[str, object],
) -> None:
    """A rejected check leaves the sheet untouched."""
    with pytest.raises(_WRITE_ERRORS):
        CellCursor(sheet, "Z99").check_write(data, **options)

    assert _cell_count(sheet) == 0


@pytest.mark.parametrize(
    ("data", "options"),
    [
        ("v", {}),
        (None, {}),
        (CellData(), {}),
        (CellData(value="v", font=Font(bold=True), hyperlink=_LINK), {}),
        (CellData(value="v", custom=1), {"ignore_unknown": True}),
    ],
    ids=["plain", "none", "empty", "styled", "ignored"],
)
def test_successful_check_changes_nothing(
    prepared: Worksheet,
    data: object,
    options: dict[str, object],
) -> None:
    """A check that passes writes nothing and creates no cell."""
    before = _snapshot(prepared, "A1")
    count = _cell_count(prepared)

    result = CellCursor(prepared, "A1").check_write(data, **options)
    CellCursor(prepared, "Z99").check_write(data, **options)

    assert result is None
    assert _snapshot(prepared, "A1") == before
    assert _cell_count(prepared) == count


def test_check_write_does_not_change_the_data() -> None:
    """The data keeps its attributes and objects."""
    sheet = openpyxl.Workbook().active
    font = Font(bold=True)
    data = CellData(value="v", font=font, custom=1)
    stored = data.font

    CellCursor(sheet, "A1").check_write(data, ignore_unknown=True)

    assert [name for name, _ in data.items()] == ["value", "font", "custom"]
    assert data.font is stored


@pytest.mark.parametrize("data", ["x", CellData()], ids=["value", "empty"])
def test_check_write_rejects_merged_cells(
    sheet: Worksheet,
    data: object,
) -> None:
    """The merged state is part of the check."""
    sheet.merge_cells("A1:B1")

    CellCursor(sheet, "A1").check_write(data)
    with pytest.raises(ValueError, match="only its top-left cell"):
        CellCursor(sheet, "B1").check_write(data)


def test_check_write_follows_the_cursor(sheet: Worksheet) -> None:
    """The check uses the current position."""
    sheet.merge_cells("B1:C1")
    cursor = CellCursor(sheet, "A1")

    cursor.check_write("x")
    cursor.move(Offset(col=2))

    with pytest.raises(ValueError, match="merged range"):
        cursor.check_write("x")


def test_check_write_flag_is_keyword_only(sheet: Worksheet) -> None:
    """The flag cannot be passed by position."""
    with pytest.raises(TypeError):
        CellCursor(sheet, "A1").check_write("x", True)


def test_a_passing_check_means_the_write_succeeds(
    prepared: Worksheet,
) -> None:
    """Writing right after a successful check works."""
    cursor = CellCursor(prepared, "A1")
    data = CellData(value="new", font=Font(italic=True))

    cursor.check_write(data)
    cursor.write(data)

    assert prepared["A1"].value == "new"
    assert prepared["A1"].font.i is True


# Merged cells


@pytest.fixture
def merged(sheet: Worksheet) -> Worksheet:
    """Return a sheet with two merged ranges."""
    sheet.merge_cells("A3:C4")
    sheet.merge_cells("E1:E3")
    return sheet


@pytest.mark.parametrize("anchor", ["A3", "E1"])
def test_top_left_cell_of_a_range_can_be_written(
    merged: Worksheet,
    anchor: str,
) -> None:
    """The anchor accepts values and styles."""
    data = CellData(value="v", font=Font(bold=True))

    CellCursor(merged, anchor).write(data)

    assert merged[anchor].value == "v"
    assert merged[anchor].font.b is True


@pytest.mark.parametrize(
    "target",
    ["B3", "C3", "A4", "B4", "C4", "E2", "E3"],
)
@pytest.mark.parametrize(
    "data",
    ["x", None, CellData(), CellData(font=Font(bold=True))],
    ids=["value", "none", "empty", "style-only"],
)
def test_other_cells_of_a_range_cannot_be_written(
    merged: Worksheet,
    target: str,
    data: object,
) -> None:
    """Even a write with nothing to change is an error."""
    count = _cell_count(merged)

    with pytest.raises(ValueError, match="only its top-left cell"):
        CellCursor(merged, target).write(data)

    assert _cell_count(merged) == count
    assert merged[target].font.b is not True


def test_merged_error_names_the_cell_and_the_range(
    merged: Worksheet,
) -> None:
    """The message helps to locate the problem."""
    with pytest.raises(ValueError, match="^B4 is inside .* A3:C4;"):
        CellCursor(merged, "B4").write("x")


@pytest.mark.parametrize("target", ["D3", "A2", "A5", "D1", "F2", "E4"])
def test_neighbors_of_a_range_can_be_written(
    merged: Worksheet,
    target: str,
) -> None:
    """The borders of a range are exact."""
    CellCursor(merged, target).write("ok")

    assert merged[target].value == "ok"


def test_cursor_can_pass_through_a_merged_range(merged: Worksheet) -> None:
    """Moving into a range is allowed."""
    cursor = CellCursor(merged, "A3")

    for _ in range(3):
        cursor.move(Offset(col=1))
    cursor.write("after")

    assert merged["D3"].value == "after"


def test_unmerging_makes_a_cell_writable(merged: Worksheet) -> None:
    """The merged state is checked at the time of writing."""
    cursor = CellCursor(merged, "B3")

    merged.unmerge_cells("A3:C4")
    cursor.write("now")

    assert merged["B3"].value == "now"


def test_merging_later_blocks_the_cursor(sheet: Worksheet) -> None:
    """A range merged after the cursor was made is respected."""
    cursor = CellCursor(sheet, "B1")
    cursor.write("before")

    sheet.merge_cells("A1:B1")

    with pytest.raises(ValueError, match="merged range"):
        cursor.write("after")


# Saved files


def test_written_content_survives_saving(sheet: Worksheet) -> None:
    """Everything can be read back from the file."""
    data = CellData(
        value="v",
        font=Font(color=_RED),
        number_format="0.00",
        hyperlink=_LINK,
        comment=Comment("note", "author"),
    )
    CellCursor(sheet, "B2").write(data)

    cell = _reload(sheet.parent).active["B2"]

    assert cell.value == "v"
    assert cell.font.color.rgb == _RED
    assert cell.number_format == "0.00"
    assert cell.hyperlink.target == _LINK
    assert cell.comment.text == "note"


def test_data_can_be_copied_between_workbooks(prepared: Worksheet) -> None:
    """Data read from one workbook can be written into another."""
    other = openpyxl.Workbook().active
    data = CellData(prepared["A1"])

    CellCursor(other, "C3").write(data)

    assert _snapshot(other, "C3") == _snapshot(prepared, "A1")


def test_cursors_on_different_sheets_are_independent() -> None:
    """Each cursor writes into its own sheet."""
    workbook = openpyxl.Workbook()
    first = workbook.active
    second = workbook.create_sheet("Second")

    CellCursor(first, "A1").write("one")
    CellCursor(second, "A1").write("two")

    assert (first["A1"].value, second["A1"].value) == ("one", "two")


# Public API and documentation


def test_docstring_examples_are_correct() -> None:
    """Every example in the module docstrings runs as written."""
    result = doctest.testmod(cell_cursor_module)

    assert result.attempted > 0
    assert result.failed == 0


def test_package_exports_the_class() -> None:
    """The top-level package exposes CellCursor."""
    assert excelio.CellCursor is CellCursor
    assert "CellCursor" in excelio.__all__
