"""Unit tests for excelio.style_patch."""

from __future__ import annotations

import copy
import datetime
import doctest
import io
import pickle
from types import MappingProxyType
from typing import Final

import openpyxl
import pytest
from openpyxl.cell.rich_text import (
    CellRichText,
    TextBlock,
)
from openpyxl.cell.text import InlineFont
from openpyxl.styles import (
    Alignment,
    Border,
    Color,
    Font,
    GradientFill,
    PatternFill,
    Protection,
    Side,
)
from openpyxl.worksheet.worksheet import Worksheet

import excelio
from excelio import style_patch as style_patch_module
from excelio.cell_cursor import CellCursor
from excelio.cell_cursor_tree import CellCursorTree
from excelio.cell_data import CellData
from excelio.cell_data_tree import CellDataTree
from excelio.orm import Orm
from excelio.style_patch import (
    AlignmentPatch,
    BorderPatch,
    FillPatch,
    FontPatch,
    ProtectionPatch,
    StylePatch,
)


_RED: Final[str] = "00FF0000"
_GREEN: Final[str] = "0000FF00"
_BLUE: Final[str] = "000000FF"


@pytest.fixture
def sheet() -> Worksheet:
    """Return an empty worksheet in a new workbook."""
    return openpyxl.Workbook().active


def _font(name: str = "Arial", size: int = 14) -> Font:
    """Return a font that differs from the default one."""
    return Font(name=name, size=size)


@pytest.mark.parametrize(
    ("patch", "error"),
    [
        (lambda: FontPatch(blod=True), TypeError),
        (lambda: FontPatch(b=True, bold=False), TypeError),
        (lambda: FontPatch(size="large"), TypeError),
        (lambda: FontPatch(color="red"), ValueError),
        (lambda: FillPatch(fill_type="soild"), ValueError),
        (lambda: FillPatch(degree=90, fgColor=_RED), TypeError),
        (lambda: AlignmentPatch(horizontal="middle"), ValueError),
        (lambda: AlignmentPatch(mergeCell=True), TypeError),
        (lambda: BorderPatch(diagonal_direction="up"), TypeError),
        (lambda: BorderPatch(bottom="thin"), TypeError),
        (lambda: BorderPatch(bottom={"stlye": "thin"}), TypeError),
        (lambda: BorderPatch(bottom={"style": "wide"}), ValueError),
        (lambda: ProtectionPatch(lock=True), TypeError),
        (lambda: StylePatch(), TypeError),
    ],
)
def test_bad_patch_fails_when_created(
    patch: object,
    error: type[Exception],
) -> None:
    """Names and values are checked by the constructor."""
    with pytest.raises(error):
        patch()


def test_patch_takes_no_positional_argument() -> None:
    """Settings must be given by name."""
    with pytest.raises(TypeError):
        FontPatch(Font())


def test_repr_and_copy() -> None:
    """A patch shows its settings and is its own copy."""
    patch = FontPatch(bold=True)

    assert repr(patch) == "FontPatch(bold=True)"
    assert copy.copy(patch) is patch
    assert CellData(font=patch).font is patch


def test_patch_copies_its_arguments(sheet: Worksheet) -> None:
    """Changing an argument later does not affect the patch."""
    bottom = {"style": "thin"}
    side = Side("thin")
    patch = BorderPatch(bottom=bottom, top=side)
    bottom["style"] = "thick"
    side.style = "thick"

    CellCursor(sheet, "A1").write(CellData(border=patch))

    assert sheet["A1"].border.bottom.style == "thin"
    assert sheet["A1"].border.top.style == "thin"


def test_apply_does_not_modify_the_style() -> None:
    """The result is a new object."""
    font = Font(color=_RED)

    result = FontPatch(color=_BLUE).apply(font)

    assert (font.color.rgb, result.color.rgb) == (_RED, _BLUE)


def test_apply_to_another_kind() -> None:
    """A patch only changes its own kind of style."""
    with pytest.raises(TypeError, match="cannot change"):
        FontPatch(bold=True).apply(Alignment())


@pytest.mark.parametrize(
    ("name", "patch"),
    [("font", FillPatch()), ("fill", FontPatch()), ("value", FontPatch())],
)
def test_patch_under_the_wrong_attribute(
    sheet: Worksheet,
    name: str,
    patch: StylePatch,
) -> None:
    """A patch is only accepted as the style that it changes."""
    with pytest.raises(TypeError):
        CellCursor(sheet, "A1").write(CellData(**{name: patch}))

    assert not sheet._cells


def test_write_keeps_the_other_settings(sheet: Worksheet) -> None:
    """Only the settings of each patch change."""
    cell = sheet["A1"]
    cell.font = _font()
    cell.fill = PatternFill("solid", fgColor=_GREEN)
    cell.alignment = Alignment(horizontal="left")
    cell.protection = Protection(locked=False)
    cell.border = Border(
        left=Side("thick", color=_GREEN),
        bottom=Side("thick", color=_RED),
    )

    CellCursor(sheet, "A1").write(
        CellData(
            value=1,
            font=FontPatch(bold=True),
            fill=FillPatch(start_color=_BLUE),
            alignment=AlignmentPatch(wrap_text=True),
            protection=ProtectionPatch(hidden=True),
            border=BorderPatch(bottom={"style": "thin"}),
        )
    )

    assert cell.value == 1
    assert (cell.font.name, cell.font.sz, cell.font.b) == ("Arial", 14, True)
    assert cell.fill.fill_type == "solid"
    assert cell.fill.fgColor.rgb == _BLUE
    assert (cell.alignment.horizontal, cell.alignment.wrapText) == (
        "left",
        True,
    )
    assert (cell.protection.locked, cell.protection.hidden) == (False, True)
    assert cell.border.bottom.style == "thin"
    assert cell.border.bottom.color.rgb == _RED
    assert cell.border.left.style == "thick"


@pytest.mark.parametrize("side", [Side("thin"), None])
def test_border_patch_replaces_whole_side(
    sheet: Worksheet,
    side: Side | None,
) -> None:
    """A Side or None replaces every setting of the side."""
    sheet["A1"].border = Border(top=Side("thick", color=_RED))

    CellCursor(sheet, "A1").write(CellData(border=BorderPatch(top=side)))

    top = sheet["A1"].border.top
    assert top is None or top.color is None


def test_gradient_fill(sheet: Worksheet) -> None:
    """A gradient fill keeps its stops."""
    sheet["A1"].fill = GradientFill(stop=(_RED, _BLUE))

    CellCursor(sheet, "A1").write(CellData(fill=FillPatch(degree=90)))

    assert sheet["A1"].fill.degree == 90
    assert [stop.color.rgb for stop in sheet["A1"].fill.stop] == [_RED, _BLUE]


def test_patch_for_the_wrong_fill_writes_nothing(sheet: Worksheet) -> None:
    """A patch that does not fit the cell stops the whole write."""
    sheet["B1"].fill = GradientFill(stop=(_RED, _BLUE))
    tree = CellCursorTree({"a": "A1", "b": "B1"}, sheet=sheet)

    with pytest.raises(TypeError, match="no setting"):
        tree.write({"a": 1, "b": CellData(fill=FillPatch(fill_type="solid"))})

    assert sheet["A1"].value is None


def test_patches_on_a_shared_cell_add_up(sheet: Worksheet) -> None:
    """A later item starts from what an earlier one writes."""
    tree = CellCursorTree({"a": "A1", "b": {"c": "A1"}}, sheet=sheet)

    tree.write(
        {
            "a": CellData(font=_font()),
            "b": {"c": CellData(font=FontPatch(bold=True))},
        }
    )

    font = sheet["A1"].font
    assert (font.name, font.b) == ("Arial", True)


def test_shared_patch_object_on_two_cells(sheet: Worksheet) -> None:
    """Each cell keeps its own settings."""
    sheet["A1"].font = _font("Arial")
    sheet["B1"].font = _font("Times")
    patch = FontPatch(bold=True)
    tree = CellCursorTree({"a": "A1", "b": "B1"}, sheet=sheet)

    tree.write({"a": CellData(font=patch), "b": CellData(font=patch)})

    assert sheet["A1"].font.name == "Arial"
    assert sheet["B1"].font.name == "Times"


def test_check_write_changes_nothing(sheet: Worksheet) -> None:
    """Checking a patch creates no cell."""
    CellCursor(sheet, "A1").check_write(CellData(font=FontPatch(b=True)))

    assert not sheet._cells


def test_orm_uses_default_style_for_a_blank_cell(sheet: Worksheet) -> None:
    """After moving, a patch starts from the template style."""
    sheet["A1"].font = _font()
    orm = Orm({"group": {"a": "A1"}}, sheet=sheet, step="row=1")
    orm.next()

    orm.write({"group": {"a": CellData(value=1, font=FontPatch(b=True))}})

    font = sheet["A2"].font
    assert (font.name, font.sz, font.b) == ("Arial", 14, True)
    assert orm.default_styles["group"]["a"].font.b is False


def test_orm_prefers_the_style_of_the_cell(sheet: Worksheet) -> None:
    """A cell that has a style keeps its other settings."""
    sheet["A1"].font = _font("Arial")
    orm = Orm({"a": "A1"}, sheet=sheet, step="row=1")
    orm.next()
    sheet["A2"].font = _font("Times")

    orm.write({"a": CellData(font=FontPatch(b=True))})

    assert sheet["A2"].font.name == "Times"


def test_patched_style_survives_saving(sheet: Worksheet) -> None:
    """The changed styles are stored in the file."""
    CellCursor(sheet, "A1").write(CellData(value=1, font=FontPatch(i=True)))
    stream = io.BytesIO()
    sheet.parent.save(stream)

    assert openpyxl.load_workbook(stream).active["A1"].font.i is True


@pytest.mark.parametrize(
    "name",
    [
        "StylePatch",
        "FontPatch",
        "FillPatch",
        "BorderPatch",
        "AlignmentPatch",
        "ProtectionPatch",
    ],
)
def test_exported(name: str) -> None:
    """Every patch class is exported by the package."""
    assert name in excelio.__all__
    assert hasattr(excelio, name)


# Creating a patch


@pytest.mark.parametrize(
    "kind",
    [FontPatch, FillPatch, BorderPatch, AlignmentPatch, ProtectionPatch],
)
def test_empty_patch_keeps_the_style(
    sheet: Worksheet,
    kind: type[StylePatch],
) -> None:
    """A patch without settings is valid and changes nothing."""
    cell = sheet["A1"]
    cell.font = _font()
    cell.fill = PatternFill("solid", fgColor=_GREEN)
    cell.border = Border(top=Side("thin"))
    cell.alignment = Alignment(horizontal="right")
    cell.protection = Protection(locked=False)
    name = kind.__name__.removesuffix("Patch").lower()
    before = repr(getattr(cell, name))

    CellCursor(sheet, "A1").write(CellData(**{name: kind()}))

    assert repr(kind()) == f"{kind.__name__}()"
    assert repr(getattr(cell, name)) == before


@pytest.mark.parametrize(
    ("kind", "names"),
    [
        (FontPatch, ["b", "bold"]),
        (FontPatch, ["sz", "size"]),
        (FontPatch, ["u", "underline"]),
        (FontPatch, ["strike", "strikethrough"]),
        (FillPatch, ["fgColor", "start_color"]),
        (FillPatch, ["bgColor", "end_color"]),
        (FillPatch, ["patternType", "fill_type"]),
        (AlignmentPatch, ["wrapText", "wrap_text"]),
        (AlignmentPatch, ["textRotation", "text_rotation"]),
    ],
)
def test_two_names_of_one_setting(
    kind: type[StylePatch],
    names: list[str],
) -> None:
    """Aliases cannot be combined, even with equal values."""
    # A value that openpyxl accepts for the first of the two names.
    value: object = None
    if kind is FillPatch:
        value = "solid" if "fill_type" in names else _RED
    elif kind is AlignmentPatch:
        value = 0
    with pytest.raises(TypeError, match="same setting"):
        kind(**dict.fromkeys(names, value))


def test_two_names_inside_a_side() -> None:
    """Aliases are also detected in the dict of a side."""
    with pytest.raises(TypeError, match="same setting"):
        BorderPatch(top={"style": "thin", "border_style": "thick"})


@pytest.mark.parametrize("name", ["", "Bold", "bold ", "__class__", "copy"])
def test_names_that_are_not_settings(name: str) -> None:
    """Only exact setting names are accepted."""
    with pytest.raises(TypeError, match="no setting"):
        FontPatch(**{name: True})


@pytest.mark.parametrize(
    "changes",
    [
        {"size": 0},
        {"size": 10.5},
        {"size": "12"},
        {"family": 0},
        {"vertAlign": "superscript"},
        {"underline": "double"},
        {"color": "FF0000"},
        {"color": Color(theme=1, tint=0.5)},
        {"color": None},
        {"name": None},
        {"name": "標楷體"},
    ],
)
def test_accepted_font_values(changes: dict[str, object]) -> None:
    """Edge values that openpyxl allows are accepted."""
    FontPatch(**changes).apply(Font())


@pytest.mark.parametrize(
    "changes",
    [{"indent": -1}, {"textRotation": 181}, {"textRotation": -1}],
)
def test_alignment_values_out_of_range(changes: dict[str, object]) -> None:
    """The limits of openpyxl are checked."""
    with pytest.raises(ValueError):
        AlignmentPatch(**changes)


@pytest.mark.parametrize("rotation", [0, 180, 255])
def test_alignment_rotation_limits(rotation: int) -> None:
    """The limits of the text rotation are accepted."""
    patch = AlignmentPatch(textRotation=rotation)

    assert patch.apply(Alignment()).textRotation == rotation


def test_pin_none_becomes_false_for_a_flag() -> None:
    """Pin current behavior: openpyxl turns None into False."""
    assert FontPatch(bold=None).apply(Font(bold=True)).b is False


def test_none_removes_a_setting() -> None:
    """A setting can be cleared without touching the others."""
    font = FontPatch(color=None).apply(Font(name="Arial", color=_RED))

    assert (font.name, font.color) == ("Arial", None)


def test_error_notes_name_the_setting() -> None:
    """The note says which setting failed."""
    with pytest.raises(TypeError) as caught:
        BorderPatch(top={"color": 5})

    assert caught.value.__notes__ == [
        "while changing 'color' of Side",
        "while changing 'top' of Border",
    ]


@pytest.mark.parametrize("value", [{"rgb": _RED}, object(), 1.5])
def test_wrong_type_of_a_color(value: object) -> None:
    """Only a str, a Color, or None is a color."""
    with pytest.raises(TypeError):
        FontPatch(color=value)


def test_side_given_as_a_read_only_mapping() -> None:
    """Any mapping describes a side, and the patch keeps a copy."""
    source = {"style": "thin"}
    patch = BorderPatch(top=MappingProxyType(source))

    source["style"] = "thick"

    assert patch.apply(Border()).top.style == "thin"


# Kinds of fill


@pytest.mark.parametrize(
    "changes",
    [
        {"fill_type": None},
        {"patternType": "gray125"},
        {"type": "path"},
        {"left": 0.5, "right": 0.5, "top": 0.0, "bottom": 1.0},
        {"stop": (_RED, _GREEN)},
    ],
)
def test_accepted_fill_settings(changes: dict[str, object]) -> None:
    """Settings of either kind of fill can be given."""
    FillPatch(**changes)


@pytest.mark.parametrize(
    ("changes", "style"),
    [
        ({"degree": 90}, PatternFill()),
        ({"fgColor": _RED}, GradientFill()),
        ({"fill_type": "solid"}, GradientFill()),
    ],
)
def test_fill_patch_for_the_other_kind(
    changes: dict[str, object],
    style: PatternFill | GradientFill,
) -> None:
    """A setting of one kind cannot change the other."""
    with pytest.raises(TypeError, match="no setting"):
        FillPatch(**changes).apply(style)


def test_gradient_patch_on_a_blank_cell(sheet: Worksheet) -> None:
    """A blank cell has a pattern fill."""
    with pytest.raises(TypeError, match="PatternFill has no setting"):
        CellCursor(sheet, "A1").write(CellData(fill=FillPatch(degree=1)))

    assert not sheet._cells


def test_color_without_fill_type(sheet: Worksheet) -> None:
    """A color alone is stored but the fill stays empty."""
    CellCursor(sheet, "A1").write(CellData(fill=FillPatch(fgColor=_RED)))

    assert sheet["A1"].fill.fill_type is None
    assert sheet["A1"].fill.fgColor.rgb == _RED


# Borders


@pytest.mark.parametrize(
    "side",
    [
        "left",
        "right",
        "top",
        "bottom",
        "diagonal",
        "start",
        "end",
        "vertical",
        "horizontal",
    ],
)
@pytest.mark.parametrize("start", [None, Side("thick", color=_RED)])
def test_every_side_takes_a_dict(side: str, start: Side | None) -> None:
    """A dict works whether or not the side exists."""
    border = Border(**{side: start})

    result = BorderPatch(**{side: {"style": "thin"}}).apply(border)

    assert getattr(result, side).style == "thin"
    color = getattr(result, side).color
    assert (color is None) == (start is None)


@pytest.mark.parametrize("name", ["outline", "diagonalUp", "diagonalDown"])
def test_border_flags(name: str) -> None:
    """Settings that are not sides take plain values."""
    result = BorderPatch(**{name: True}).apply(Border(top=Side("thin")))

    assert getattr(result, name) is True
    assert result.top.style == "thin"


def test_empty_dict_for_a_side() -> None:
    """An empty dict keeps a side as it is."""
    border = Border(top=Side("thin", color=_RED))

    result = BorderPatch(top={}).apply(border)

    assert (result.top.style, result.top.color.rgb) == ("thin", _RED)


def test_side_dict_can_clear_a_setting() -> None:
    """None in a dict removes that setting only."""
    border = Border(top=Side("thin", color=_RED))

    result = BorderPatch(top={"color": None}).apply(border)

    assert (result.top.style, result.top.color) == ("thin", None)


# Independence, copying, and pickling


def test_apply_gives_independent_results() -> None:
    """Changing a result affects neither the patch nor the source."""
    source = Border(left=Side("thin", color=_GREEN))
    patch = BorderPatch(top=Side("thin", color=_RED))

    first = patch.apply(source)
    first.top.color.rgb = _BLUE
    first.left.color.rgb = _BLUE

    assert patch.apply(source).top.color.rgb == _RED
    assert source.left.color.rgb == _GREEN


def test_color_object_is_copied() -> None:
    """Changing a Color later does not affect the patch."""
    color = Color(rgb=_RED)
    patch = FontPatch(color=color)

    color.rgb = _BLUE

    assert patch.apply(Font()).color.rgb == _RED


def test_apply_accepts_the_style_of_a_cell(sheet: Worksheet) -> None:
    """The proxy that a cell returns can be patched."""
    sheet["A1"].font = _font()

    result = FontPatch(bold=True).apply(sheet["A1"].font)

    assert type(result) is Font
    assert sheet["A1"].font.b is False


@pytest.mark.parametrize("style", [None, "bold", Side()])
def test_apply_to_something_else(style: object) -> None:
    """Only the style objects of the patch can be changed."""
    with pytest.raises(TypeError, match="cannot change"):
        FontPatch(bold=True).apply(style)


@pytest.mark.parametrize(
    "duplicate",
    [
        copy.deepcopy,
        lambda patch: pickle.loads(pickle.dumps(patch)),
    ],
)
def test_deepcopy_and_pickle(duplicate: object) -> None:
    """A duplicate of a patch makes the same changes."""
    patch = BorderPatch(top={"style": "thin"})

    result = duplicate(patch)

    assert repr(result) == repr(patch)
    assert result.apply(Border()).top.style == "thin"


def test_patch_in_a_cell_data_tree(sheet: Worksheet) -> None:
    """A tree and its copy keep the patch."""
    data = CellDataTree({"a": {"b": CellData(font=FontPatch(b=True))}})

    CellCursorTree({"a": {"b": "A1"}}, sheet=sheet).write(data.copy())

    assert sheet["A1"].font.b is True


def test_patch_as_a_value_in_a_tree(sheet: Worksheet) -> None:
    """A patch on its own is not a cell value."""
    tree = CellCursorTree({"a": "A1"}, sheet=sheet)

    with pytest.raises(TypeError):
        tree.write({"a": FontPatch(b=True)})

    assert not sheet._cells


# Writing through cursors


def test_write_does_not_change_the_data(sheet: Worksheet) -> None:
    """The caller's CellData still holds the patch afterwards."""
    patch = FontPatch(bold=True)
    data = CellData(value=1, font=patch)

    CellCursor(sheet, "A1").write(data)

    assert data.font is patch
    assert type(sheet["A1"].font) is not FontPatch


def test_writing_twice_adds_up(sheet: Worksheet) -> None:
    """Each write starts from the result of the one before."""
    cursor = CellCursor(sheet, "A1")

    cursor.write(CellData(font=FontPatch(bold=True)))
    cursor.write(CellData(font=FontPatch(italic=True)))
    cursor.write("text")

    assert (sheet["A1"].font.b, sheet["A1"].font.i) == (True, True)


def test_full_style_replaces_a_patched_one(sheet: Worksheet) -> None:
    """A Font is written as it is."""
    cursor = CellCursor(sheet, "A1")
    cursor.write(CellData(font=FontPatch(bold=True)))

    cursor.write(CellData(font=_font()))

    assert sheet["A1"].font.b is False


def test_later_full_style_wins_on_a_shared_cell(sheet: Worksheet) -> None:
    """A later Font replaces the result of an earlier patch."""
    tree = CellCursorTree({"a": "A1", "b": "A1"}, sheet=sheet)

    tree.write(
        {"a": CellData(font=FontPatch(b=True)), "b": CellData(font=_font())}
    )

    assert sheet["A1"].font.b is False


def test_three_patches_on_a_shared_cell(sheet: Worksheet) -> None:
    """Every patch of one write is kept, and a plain value too."""
    sheet["A1"].font = _font()
    tree = CellCursorTree({"a": "A1", "b": "A1", "c": "A1"}, sheet=sheet)

    tree.write(
        {
            "a": CellData(font=FontPatch(b=True)),
            "b": "text",
            "c": CellData(font=FontPatch(i=True)),
        }
    )

    font = sheet["A1"].font
    assert (font.name, font.b, font.i) == ("Arial", True, True)


def test_write_leaves_other_cells_alone(sheet: Worksheet) -> None:
    """Cells that share a style are not changed together."""
    sheet["A1"].font = _font()
    sheet["A2"].font = _font()

    CellCursor(sheet, "A1").write(CellData(font=FontPatch(b=True)))

    assert sheet["A2"].font.b is False


def test_patch_on_merged_cells(sheet: Worksheet) -> None:
    """Only the top-left cell of a merged range can be patched."""
    sheet.merge_cells("A1:B2")
    data = CellData(font=FontPatch(b=True))

    CellCursor(sheet, "A1").write(data)

    with pytest.raises(ValueError, match="merged range"):
        CellCursor(sheet, "B2").write(data)


def test_patch_at_the_last_cell(sheet: Worksheet) -> None:
    """The far corner of a sheet works."""
    CellCursor(sheet, "XFD1048576").write(CellData(font=FontPatch(b=True)))

    assert sheet["XFD1048576"].font.b is True


def test_patch_with_unknown_attribute(sheet: Worksheet) -> None:
    """ignore_unknown does not skip the patch."""
    data = CellData(font=FontPatch(b=True), note="x")
    cursor = CellCursor(sheet, "A1")

    with pytest.raises(AttributeError):
        cursor.write(data)
    cursor.write(data, ignore_unknown=True)

    assert sheet["A1"].font.b is True


def test_patch_with_every_other_attribute(sheet: Worksheet) -> None:
    """The value and the number format are written as usual."""
    day = datetime.date(2026, 1, 31)

    CellCursor(sheet, "A1").write(
        CellData(value=day, number_format="yyyy", font=FontPatch(b=True))
    )

    assert sheet["A1"].number_format == "yyyy"
    assert sheet["A1"].font.b is True


def test_cell_font_does_not_change_rich_text(sheet: Worksheet) -> None:
    """The runs of rich text keep their own fonts."""
    text = CellRichText([TextBlock(InlineFont(i=True), "x")])

    CellCursor(sheet, "A1").write(CellData(value=text, font=FontPatch(b=True)))

    assert sheet["A1"].value[0].font.i is True
    assert sheet["A1"].value[0].font.b is False


def test_bad_value_writes_no_style(sheet: Worksheet) -> None:
    """A failed value check leaves the style alone."""
    with pytest.raises(ValueError):
        CellCursor(sheet, "A1").write(
            CellData(value=float("nan"), font=FontPatch(b=True))
        )

    assert not sheet._cells


# Writing through an Orm


def test_orm_check_write_changes_nothing(sheet: Worksheet) -> None:
    """Checking a patch after moving creates no cell."""
    sheet["A1"].font = _font()
    orm = Orm({"a": "A1"}, sheet=sheet, step="row=1")
    orm.next()

    orm.check_write({"a": CellData(font=FontPatch(b=True))})

    assert (2, 1) not in sheet._cells


def test_orm_fills_the_other_default_styles(sheet: Worksheet) -> None:
    """Styles without a patch still come from the template."""
    sheet["A1"].font = _font()
    sheet["A1"].fill = PatternFill("solid", fgColor=_GREEN)
    orm = Orm({"a": "A1"}, sheet=sheet, step="row=1")
    orm.next(5)

    orm.write({"a": CellData(font=FontPatch(color=_RED))})

    assert sheet["A6"].fill.fgColor.rgb == _GREEN
    assert (sheet["A6"].font.name, sheet["A6"].font.color.rgb) == (
        "Arial",
        _RED,
    )


def test_orm_patch_then_value(sheet: Worksheet) -> None:
    """A later plain value keeps the patched style."""
    sheet["A1"].font = _font()
    orm = Orm({"a": "A1"}, sheet=sheet, step="row=1")
    orm.next()

    orm.write({"a": CellData(font=FontPatch(b=True))})
    orm.write({"a": 2})

    assert (sheet["A2"].font.name, sheet["A2"].font.b) == ("Arial", True)


def test_orm_default_is_used_for_a_cell_with_other_styles(
    sheet: Worksheet,
) -> None:
    """Each style is looked at on its own."""
    sheet["A1"].font = _font()
    orm = Orm({"a": "A1"}, sheet=sheet, step="row=1")
    orm.next()
    sheet["A2"].fill = PatternFill("solid", fgColor=_BLUE)

    orm.write({"a": CellData(font=FontPatch(b=True))})

    assert sheet["A2"].font.name == "Arial"
    assert sheet["A2"].fill.fgColor.rgb == _BLUE


def test_orm_without_a_template_style(sheet: Worksheet) -> None:
    """A blank template cell gives a blank base."""
    orm = Orm({"a": "A1"}, sheet=sheet, step="row=1")

    orm.write({"a": CellData(font=FontPatch(b=True))})

    assert sheet["A1"].font.name == sheet["B9"].font.name
    assert sheet["A1"].font.b is True


def test_orm_shared_cell_after_moving(sheet: Worksheet) -> None:
    """Patches add up on top of the default style."""
    sheet["A1"].font = _font()
    orm = Orm({"a": "A1", "b": "A1"}, sheet=sheet, step="row=1")
    orm.next()

    orm.write(
        {
            "a": CellData(font=FontPatch(b=True)),
            "b": CellData(font=FontPatch(i=True)),
        }
    )

    font = sheet["A2"].font
    assert (font.name, font.b, font.i) == ("Arial", True, True)


def test_orm_failed_write_changes_nothing(sheet: Worksheet) -> None:
    """A patch that does not fit stops every cell."""
    orm = Orm({"a": "A1", "b": "B1"}, sheet=sheet)

    with pytest.raises(TypeError):
        orm.write({"a": 1, "b": CellData(fill=FillPatch(degree=1))})

    assert not sheet._cells


def test_orm_fill_patch_on_a_gradient_default(sheet: Worksheet) -> None:
    """The default decides the kind of fill of a blank cell."""
    sheet["A1"].fill = GradientFill(stop=(_RED, _BLUE))
    orm = Orm({"a": "A1"}, sheet=sheet, step="row=1")
    orm.next()

    orm.write({"a": CellData(fill=FillPatch(degree=45))})

    assert sheet["A2"].fill.degree == 45


# The module


def test_docstring_examples() -> None:
    """The examples in the docstrings are correct."""
    assert doctest.testmod(style_patch_module).failed == 0
