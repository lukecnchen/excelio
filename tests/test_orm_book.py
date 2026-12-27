"""Unit tests for excelio.orm_book."""

from __future__ import annotations

import copy
import datetime
import doctest
import io
import json
import os
import zipfile
from collections import (
    OrderedDict,
    UserDict,
)
from collections.abc import Callable
from pathlib import Path
from types import MappingProxyType
from typing import (
    Any,
    Final,
)
from xml.etree.ElementTree import ParseError

import openpyxl
import pytest
from openpyxl.cell.rich_text import (
    CellRichText,
    TextBlock,
)
from openpyxl.cell.text import InlineFont
from openpyxl.chart import (
    BarChart,
    Reference,
)
from openpyxl.comments import Comment
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import (
    Font,
    PatternFill,
)
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.worksheet import Worksheet

import excelio
from excelio import orm_book as orm_book_module
from excelio.cell_data import CellData
from excelio.offset import Offset
from excelio.orm import Orm
from excelio.orm_book import OrmBook


_ENTRY_KEYS: Final[list[str]] = ["name", "worksheet_name", "step", "tree"]
_RED: Final[str] = "00FF0000"


def _entry(**changes: object) -> dict[str, object]:
    """Return a valid entry with some keys replaced."""
    entry: dict[str, object] = {
        "name": "log",
        "worksheet_name": "Log",
        "step": "row=1",
        "tree": {"date": "A2", "cost": "col=1"},
    }
    entry.update(changes)
    return entry


def _mapping(*entries: object) -> dict[str, Any]:
    """Return a mapping with the given entries, or one valid entry."""
    return {"orms": list(entries) if entries else [_entry()]}


def _write_text(folder: Path, text: str) -> Path:
    """Write a mapping file and return its path."""
    path = folder / "mapping.json"
    path.write_text(text, encoding="utf-8")
    return path


def _load(path: Path) -> openpyxl.Workbook:
    """Load a saved workbook, keeping rich text."""
    return openpyxl.load_workbook(path, rich_text=True)


@pytest.fixture
def template(tmp_path: Path) -> Path:
    """Save a workbook with a styled row and return its path."""
    workbook = openpyxl.Workbook()
    sheet = workbook.active
    sheet.title = "Log"
    sheet["A1"] = CellRichText([TextBlock(InlineFont(b=True), "Da"), "te"])
    sheet["A2"].font = Font(bold=True)
    workbook.create_sheet("Other")["A1"] = "keep"
    path = tmp_path / "template.xlsx"
    workbook.save(path)
    return path


@pytest.fixture
def book(template: Path) -> OrmBook:
    """Return a book with one orm."""
    return OrmBook(template, _mapping())


@pytest.fixture
def output(tmp_path: Path) -> Path:
    """Return a path that does not exist yet."""
    return tmp_path / "output.xlsx"


# The path argument


@pytest.mark.parametrize("kind", [str, Path], ids=["str", "path"])
def test_path_can_be_str_or_path(
    template: Path,
    kind: Callable[[Path], object],
) -> None:
    """Both forms load the workbook."""
    result = OrmBook(kind(template), _mapping())

    assert result.orm("log").sheet.title == "Log"


def test_arguments_can_be_passed_by_keyword(template: Path) -> None:
    """The names are part of the interface."""
    result = OrmBook(path=template, mapping=_mapping())

    assert result.orm(name="log").step == Offset(row=1)


@pytest.mark.parametrize("name", ["UPPER.XLSX", "Mixed.Xlsx", "資料 表.xlsx"])
def test_unusual_file_names_are_accepted(
    tmp_path: Path,
    template: Path,
    name: str,
) -> None:
    """Case, spaces, and non-ASCII names do not matter."""
    path = tmp_path / name
    path.write_bytes(template.read_bytes())

    assert OrmBook(path, _mapping()).orm("log").sheet.title == "Log"


@pytest.mark.parametrize(
    "name",
    [
        "",
        "book",
        ".xlsx",
        "book.xls",
        "book.xlsm",
        "book.xltx",
        "book.xltm",
        "book.csv",
        "book.xlsx.bak",
        "mapping.json",
    ],
)
def test_path_must_name_an_xlsx_file(name: str) -> None:
    """The suffix is checked before any file is read."""
    with pytest.raises(ValueError, match="path must be an .xlsx file"):
        OrmBook(name, "no-such-mapping.json")


@pytest.mark.parametrize(
    "path",
    [None, 1, b"a.xlsx", ["a.xlsx"], io.BytesIO()],
    ids=lambda path: type(path).__name__,
)
def test_path_of_another_type_is_rejected(path: object) -> None:
    """Streams and bytes are not paths."""
    with pytest.raises(TypeError):
        OrmBook(path, _mapping())


def test_missing_workbook_is_reported_and_not_created(
    tmp_path: Path,
) -> None:
    """Loading never creates a file."""
    path = tmp_path / "none.xlsx"

    with pytest.raises(FileNotFoundError):
        OrmBook(path, _mapping())

    assert not path.exists()


def test_directory_is_not_a_workbook(tmp_path: Path) -> None:
    """The error of the operating system is raised."""
    path = tmp_path / "folder.xlsx"
    path.mkdir()

    with pytest.raises(OSError):
        OrmBook(path, _mapping())


def _zip(parts: dict[str, str]) -> bytes:
    """Return the bytes of a zip file with the given parts."""
    stream = io.BytesIO()
    with zipfile.ZipFile(stream, "w") as archive:
        for name, content in parts.items():
            archive.writestr(name, content)
    return stream.getvalue()


@pytest.mark.parametrize(
    ("content", "cause"),
    [
        (b"", zipfile.BadZipFile),
        (b"not a zip", zipfile.BadZipFile),
        (b"PK\x03\x04 cut off", zipfile.BadZipFile),
        (_zip({}), KeyError),
        (_zip({"a.txt": "a"}), KeyError),
        (_zip({"[Content_Types].xml": "<"}), ParseError),
    ],
    ids=["empty", "text", "truncated", "empty-zip", "other-zip", "bad-xml"],
)
def test_damaged_workbook_is_a_value_error(
    tmp_path: Path,
    content: bytes,
    cause: type[Exception],
) -> None:
    """The original error is kept as the cause."""
    path = tmp_path / "bad.xlsx"
    path.write_bytes(content)

    with pytest.raises(ValueError, match="cannot read the workbook") as caught:
        OrmBook(path, _mapping())

    assert isinstance(caught.value.__cause__, cause)


# The mapping file


@pytest.mark.parametrize("kind", [str, Path], ids=["str", "path"])
@pytest.mark.parametrize("encoding", ["utf-8", "utf-8-sig"])
def test_mapping_can_be_a_json_file(
    tmp_path: Path,
    template: Path,
    kind: Callable[[Path], object],
    encoding: str,
) -> None:
    """A JSON file may be given as str or Path, with or without BOM."""
    path = tmp_path / "mapping.json"
    text = json.dumps(_mapping(_entry(name="紀錄")), ensure_ascii=False)
    path.write_text(text, encoding=encoding)

    result = OrmBook(template, kind(path))

    assert result.orm("紀錄").step == Offset(row=1)


def test_mapping_file_needs_no_json_suffix(
    tmp_path: Path,
    template: Path,
) -> None:
    """Only the content of the mapping matters."""
    path = tmp_path / "mapping.txt"
    path.write_text(json.dumps(_mapping()), encoding="utf-8")

    assert OrmBook(template, path).orm("log").step == Offset(row=1)


def test_order_of_the_tree_is_kept(tmp_path: Path, template: Path) -> None:
    """Relative positions follow the order in the file."""
    text = (
        '{"orms": [{"name": "log", "worksheet_name": "Log", "step": null,'
        ' "tree": {"z": "A1", "s": {"m": "col=1"}, "a": "col=1"}}]}'
    )

    tree = OrmBook(template, _write_text(tmp_path, text)).orm("log").tree

    assert list(tree) == ["z", "s", "a"]
    assert tree["s"]["m"].coordinate == "B1"
    assert tree["a"].coordinate == "C1"


def test_missing_mapping_file_is_reported(
    tmp_path: Path,
    template: Path,
) -> None:
    """The mapping is not optional."""
    with pytest.raises(FileNotFoundError):
        OrmBook(template, tmp_path / "none.json")


@pytest.mark.parametrize(
    "text",
    ["", " ", "{", "{'orms': []}", '{"orms": [],}', '// x\n{"orms": []}'],
    ids=["empty", "space", "open", "quotes", "comma", "comment"],
)
def test_invalid_json_is_rejected(
    tmp_path: Path,
    template: Path,
    text: str,
) -> None:
    """The error of the json module is raised."""
    with pytest.raises(json.JSONDecodeError):
        OrmBook(template, _write_text(tmp_path, text))


def test_mapping_that_is_not_utf8_is_rejected(
    tmp_path: Path,
    template: Path,
) -> None:
    """Other encodings are not guessed."""
    path = tmp_path / "mapping.json"
    path.write_bytes('{"orms": "紀錄"}'.encode("big5"))

    with pytest.raises(UnicodeDecodeError):
        OrmBook(template, path)


@pytest.mark.parametrize(
    "text",
    ["[]", "null", "1", '"orms"'],
    ids=["list", "null", "number", "string"],
)
def test_json_must_hold_an_object(
    tmp_path: Path,
    template: Path,
    text: str,
) -> None:
    """Other JSON values are not mappings."""
    with pytest.raises(TypeError, match="the mapping must be a dict"):
        OrmBook(template, _write_text(tmp_path, text))


@pytest.mark.parametrize(
    ("text", "key"),
    [
        ('{"orms": [], "orms": []}', "orms"),
        ('{"orms": [{"name": "a", "name": "b"}]}', "name"),
        ('{"orms": [{"step": null, "step": null}]}', "step"),
        ('{"orms": [{"tree": {"a": "A1", "a": "A1"}}]}', "a"),
        ('{"orms": [{"tree": {"s": {"b": "A1", "b": "B1"}}}]}', "b"),
        ('{"orms": [], "note": {"x": 1, "x": 2}}', "x"),
        ('{"orms": [], "\\u0061": 1, "a": 2}', "a"),
    ],
    ids=[
        "top",
        "entry",
        "same-value",
        "tree",
        "nested-tree",
        "ignored-part",
        "escaped",
    ],
)
def test_repeated_json_key_is_rejected(
    tmp_path: Path,
    template: Path,
    text: str,
    key: str,
) -> None:
    """Without the check, the last value would silently win."""
    with pytest.raises(ValueError, match=f"the key '{key}' appears twice"):
        OrmBook(template, _write_text(tmp_path, text))


def test_same_key_in_different_objects_is_allowed(
    tmp_path: Path,
    template: Path,
) -> None:
    """Only one object at a time is checked."""
    tree = {"a": "A1", "s": {"a": "col=1"}}
    mapping = _mapping(_entry(tree=tree), _entry(name="other", tree=tree))
    path = _write_text(tmp_path, json.dumps(mapping))

    assert OrmBook(template, path).orm("other").tree["s"]["a"].coordinate


# The mapping as a dict


@pytest.mark.parametrize(
    "factory",
    [dict, OrderedDict, UserDict, MappingProxyType],
    ids=lambda factory: factory.__name__,
)
def test_any_mapping_is_accepted_at_every_level(
    template: Path,
    factory: Callable[[dict[str, object]], object],
) -> None:
    """The mapping, its entries, and trees may be any Mapping."""
    tree = factory({"date": "A2"})
    mapping = factory({"orms": [factory(_entry(tree=tree))]})

    result = OrmBook(template, mapping)

    assert result.orm("log").tree["date"].coordinate == "A2"


def test_later_changes_to_the_mapping_have_no_effect(template: Path) -> None:
    """The dict is not kept."""
    mapping = _mapping()
    result = OrmBook(template, mapping)

    mapping["orms"][0]["tree"]["date"] = "Z9"
    mapping["orms"][0]["step"] = "col=1"
    mapping["orms"].clear()

    assert result.orm("log").tree["date"].coordinate == "A2"
    assert result.orm("log").step == Offset(row=1)


def test_mapping_is_not_modified(template: Path) -> None:
    """The caller keeps the same content."""
    mapping = _mapping()
    before = copy.deepcopy(mapping)

    OrmBook(template, mapping).orm("log").next()

    assert mapping == before


@pytest.mark.parametrize(
    "mapping",
    [None, 1, [], (), b"mapping.json"],
    ids=lambda mapping: type(mapping).__name__,
)
def test_mapping_of_another_type_is_rejected(
    template: Path,
    mapping: object,
) -> None:
    """The message names the type."""
    expected = f"^the mapping must be a dict, not {type(mapping).__name__}$"

    with pytest.raises(TypeError, match=expected):
        OrmBook(template, mapping)


@pytest.mark.parametrize("mapping", [{}, {"Orms": []}, {"orm": []}])
def test_orms_key_is_required(
    template: Path,
    mapping: dict[str, object],
) -> None:
    """The key is matched exactly."""
    with pytest.raises(ValueError, match="no 'orms' key"):
        OrmBook(template, mapping)


@pytest.mark.parametrize(
    "entries",
    [None, {}, "log", (), 1],
    ids=lambda entries: type(entries).__name__,
)
def test_orms_must_be_a_list(template: Path, entries: object) -> None:
    """Other containers are not accepted."""
    with pytest.raises(TypeError, match="^'orms' must be a list, not "):
        OrmBook(template, {"orms": entries})


def test_empty_list_of_orms_is_accepted(
    template: Path,
    output: Path,
) -> None:
    """A mapping may define nothing, and the book can be saved."""
    result = OrmBook(template, {"orms": []})

    result.save(output)

    assert output.exists()
    with pytest.raises(KeyError):
        result.orm("log")


def test_extra_keys_are_ignored(template: Path) -> None:
    """Unknown keys outside the tree have no effect."""
    mapping = _mapping(_entry(comment="x", Step="col=1"))
    mapping["version"] = 2

    assert OrmBook(template, mapping).orm("log").step == Offset(row=1)


# Entries


@pytest.mark.parametrize(
    "entry",
    [None, 1, "log", [], ()],
    ids=lambda entry: type(entry).__name__,
)
def test_entry_must_be_a_dict(template: Path, entry: object) -> None:
    """The message gives the index of the entry."""
    with pytest.raises(TypeError, match=r"^orms\[1\] must be a dict, not "):
        OrmBook(template, {"orms": [_entry(), entry]})


@pytest.mark.parametrize("key", _ENTRY_KEYS)
def test_every_entry_key_is_required(template: Path, key: str) -> None:
    """Even step must be written, although it may be null."""
    entry = _entry()
    del entry[key]

    with pytest.raises(ValueError, match=rf"^orms\[0\] has no '{key}' key$"):
        OrmBook(template, _mapping(entry))


@pytest.mark.parametrize("key", ["name", "worksheet_name"])
@pytest.mark.parametrize(
    "value",
    [None, 0, True, b"log", ["log"]],
    ids=repr,
)
def test_names_must_be_str(template: Path, key: str, value: object) -> None:
    """Numbers are not converted."""
    expected = rf"^orms\[0\]: '{key}' must be a str, not "

    with pytest.raises(TypeError, match=expected):
        OrmBook(template, _mapping(_entry(**{key: value})))


@pytest.mark.parametrize("name", ["", " ", "a.b", "orms"])
def test_any_str_can_be_a_name(template: Path, name: str) -> None:
    """Names have no rules of their own."""
    result = OrmBook(template, _mapping(_entry(name=name)))

    assert result.orm(name).step == Offset(row=1)


def test_names_differ_by_case_and_spaces(template: Path) -> None:
    """Such names are different entries."""
    names = ["log", "Log", "log "]
    entries = [
        _entry(name=name, tree={"a": f"A{row}"})
        for row, name in enumerate(names, start=1)
    ]

    result = OrmBook(template, _mapping(*entries))

    assert [result.orm(n).tree["a"].coordinate.row for n in names] == [1, 2, 3]


def test_name_used_twice_is_rejected(template: Path) -> None:
    """The message gives the index of the second one."""
    mapping = _mapping(_entry(), _entry(name="b"), _entry())
    expected = r"^orms\[2\]: the name 'log' is used twice$"

    with pytest.raises(ValueError, match=expected):
        OrmBook(template, mapping)


@pytest.mark.parametrize("title", ["", "log", "LOG", "Log ", "None"])
def test_worksheet_must_exist(template: Path, title: str) -> None:
    """Titles are matched exactly."""
    expected = rf"^orms\[0\]: there is no worksheet '{title}'$"

    with pytest.raises(ValueError, match=expected):
        OrmBook(template, _mapping(_entry(worksheet_name=title)))


def test_chart_sheet_is_not_a_worksheet(tmp_path: Path) -> None:
    """The error of Orm is raised with a note."""
    workbook = openpyxl.Workbook()
    chart = BarChart()
    chart.add_data(Reference(workbook.active, min_col=1, min_row=1))
    # openpyxl cannot load a chart sheet that has no chart.
    workbook.create_chartsheet("Chart").add_chart(chart)
    path = tmp_path / "chart.xlsx"
    workbook.save(path)

    with pytest.raises(TypeError, match="openpyxl Worksheet") as caught:
        OrmBook(path, _mapping(_entry(worksheet_name="Chart")))

    assert caught.value.__notes__ == ["while creating the orm 'log'"]


@pytest.mark.parametrize(
    ("changes", "error"),
    [
        ({"tree": None}, TypeError),
        ({"tree": []}, TypeError),
        ({"tree": "A1"}, TypeError),
        ({"tree": {"a": 1}}, TypeError),
        ({"tree": {"a": "col=1"}}, ValueError),
        ({"tree": {"a": "A0"}}, ValueError),
        ({"tree": {"a": "A1", "b": "row=-1"}}, ValueError),
        ({"step": "bad"}, ValueError),
        ({"step": ""}, ValueError),
        ({"step": "A1"}, ValueError),
        ({"step": 1}, TypeError),
        ({"step": {"row": 1}}, TypeError),
    ],
    ids=repr,
)
def test_orm_errors_name_the_orm(
    template: Path,
    changes: dict[str, object],
    error: type[Exception],
) -> None:
    """A note tells which entry failed."""
    with pytest.raises(error) as caught:
        OrmBook(template, _mapping(_entry(**changes)))

    assert "while creating the orm 'log'" in caught.value.__notes__


def test_a_bad_later_entry_fails_the_whole_book(template: Path) -> None:
    """There is no partly built book."""
    bad = _entry(name="bad", tree={"a": "col=1"})

    with pytest.raises(ValueError, match="must be absolute"):
        OrmBook(template, _mapping(_entry(), bad))


@pytest.mark.parametrize("step", [None, "row=0"])
def test_step_may_mean_no_movement(template: Path, step: str | None) -> None:
    """A null step is the same as a zero step."""
    result = OrmBook(template, _mapping(_entry(step=step)))

    assert result.orm("log").step == Offset()


def test_offset_step_is_accepted_in_a_dict(template: Path) -> None:
    """A dict may hold what JSON cannot."""
    step = Offset(col=2)

    result = OrmBook(template, _mapping(_entry(step=step)))

    assert result.orm("log").step == step


def test_empty_tree_is_accepted(template: Path) -> None:
    """An orm without positions writes nothing."""
    result = OrmBook(template, _mapping(_entry(tree={})))

    result.orm("log").write({})

    assert len(result.orm("log").tree) == 0


# Getting an orm


def test_orm_returns_a_new_copy_at_the_start(book: OrmBook) -> None:
    """Moving or changing what was returned does not affect the book."""
    first = book.orm("log")
    first.next(3)
    first.step = None

    second = book.orm("log")

    assert type(second) is Orm
    assert second is not first
    assert second.tree["date"].coordinate == "A2"
    assert second.step == Offset(row=1)


def test_orms_share_one_worksheet(template: Path) -> None:
    """Every orm of a sheet writes into the same object."""
    other = _entry(name="other")
    result = OrmBook(template, _mapping(_entry(), other))

    assert result.orm("log").sheet is result.orm("other").sheet
    assert result.orm("log").sheet is result.orm("log").sheet


def test_orms_of_different_sheets_are_saved(
    template: Path,
    output: Path,
) -> None:
    """One save covers every worksheet."""
    other = _entry(name="other", worksheet_name="Other", tree={"a": "B2"})
    result = OrmBook(template, _mapping(_entry(), other))

    result.orm("log").write({"cost": 1})
    result.orm("other").write({"a": 2})
    result.save(output)

    loaded = _load(output)
    assert loaded["Log"]["B2"].value == 1
    assert loaded["Other"]["B2"].value == 2
    assert loaded["Other"]["A1"].value == "keep"


def test_creating_a_book_creates_no_cells(book: OrmBook) -> None:
    """Reading default styles does not touch the sheet."""
    sheet = book.orm("log").sheet

    # openpyxl has no public way to count cells without creating them.
    assert set(sheet._cells) == {(1, 1), (2, 1)}


def test_default_styles_are_read_before_writing(book: OrmBook) -> None:
    """An orm taken after a write still has the template styles."""
    book.orm("log").write({"date": CellData(font=Font(italic=True))})

    assert book.orm("log").default_styles["date"].font.b is True


@pytest.mark.parametrize("name", ["Log", "log ", "", "missing", "orms"])
def test_unknown_name_is_a_key_error(book: OrmBook, name: str) -> None:
    """Names are matched exactly."""
    with pytest.raises(KeyError, match="no orm named"):
        book.orm(name)


@pytest.mark.parametrize("name", [None, 0, True, b"log", ["log"]], ids=repr)
def test_name_must_be_a_str(book: OrmBook, name: object) -> None:
    """Other types are not looked up."""
    with pytest.raises(TypeError, match="^name must be a str, not "):
        book.orm(name)


@pytest.mark.parametrize("args", [(), ("log", "log")], ids=["none", "two"])
def test_exactly_one_name_is_needed(
    book: OrmBook,
    args: tuple[str, ...],
) -> None:
    """There is no default orm."""
    with pytest.raises(TypeError):
        book.orm(*args)


@pytest.mark.parametrize(
    "operation",
    [
        lambda book: book["log"],
        lambda book: book("log"),
        len,
        iter,
    ],
    ids=["getitem", "call", "len", "iter"],
)
def test_book_is_not_a_container(
    book: OrmBook,
    operation: Callable[[OrmBook], object],
) -> None:
    """The orm method is the only way to get an orm."""
    with pytest.raises(TypeError):
        operation(book)


# Saving


@pytest.mark.parametrize("kind", [str, Path], ids=["str", "path"])
def test_saved_file_holds_what_was_written(
    template: Path,
    book: OrmBook,
    output: Path,
    kind: Callable[[Path], object],
) -> None:
    """Values, styles, and rich text are saved; the template is kept."""
    before = template.read_bytes()
    orm = book.orm("log")
    orm.next()
    orm.write({"date": datetime.date(2025, 1, 15), "cost": 5})

    book.save(kind(output))

    sheet = _load(output)["Log"]
    assert sheet["A3"].value == datetime.datetime(2025, 1, 15)
    assert sheet["B3"].value == 5
    assert sheet["A3"].font.b is True
    assert type(sheet["A1"].value) is CellRichText
    assert template.read_bytes() == before


def test_saving_without_writing_keeps_the_content(
    book: OrmBook,
    output: Path,
) -> None:
    """Nothing is added by loading and saving."""
    book.save(output)

    sheet = _load(output)["Log"]
    assert str(sheet["A1"].value) == "Date"
    assert sheet["A2"].value is None
    assert sheet.max_row == 2


def test_sheet_features_are_kept(tmp_path: Path, output: Path) -> None:
    """Formulas, layout, and rules survive loading and saving."""
    workbook = openpyxl.Workbook()
    sheet: Worksheet = workbook.active
    sheet.title = "Log"
    sheet["D1"] = "=SUM(B2:B9)"
    sheet["E1"] = "note"
    sheet["E1"].comment = Comment("text", "author")
    sheet.merge_cells("F1:G1")
    sheet.freeze_panes = "A2"
    sheet.column_dimensions["A"].width = 33
    sheet.row_dimensions[1].height = 40
    validation = DataValidation(type="list", formula1='"a,b"')
    validation.add("C2")
    sheet.add_data_validation(validation)
    fill = PatternFill("solid", fgColor=_RED)
    rule = CellIsRule("equal", ["1"], fill=fill)
    sheet.conditional_formatting.add("B2", rule)
    path = tmp_path / "rich.xlsx"
    workbook.save(path)

    OrmBook(path, _mapping()).save(output)

    loaded = _load(output)["Log"]
    assert loaded["D1"].value == "=SUM(B2:B9)"
    assert loaded["E1"].comment.text == "text"
    assert [str(r) for r in loaded.merged_cells.ranges] == ["F1:G1"]
    assert loaded.freeze_panes == "A2"
    assert loaded.column_dimensions["A"].width == 33
    assert loaded.row_dimensions[1].height == 40
    assert len(loaded.data_validations.dataValidation) == 1
    assert len(loaded.conditional_formatting) == 1


def test_save_can_replace_another_file_and_repeat(
    book: OrmBook,
    output: Path,
) -> None:
    """Only the loaded file is protected."""
    output.write_bytes(b"old")

    book.save(output)
    book.orm("log").write({"cost": 7})
    book.save(output)

    assert _load(output)["Log"]["B2"].value == 7


def test_saved_file_can_be_loaded_again(
    book: OrmBook,
    output: Path,
    tmp_path: Path,
) -> None:
    """An output can serve as the next input."""
    book.orm("log").write({"cost": 1})
    book.save(output)
    second = tmp_path / "second.xlsx"

    again = OrmBook(output, _mapping())
    orm = again.orm("log")
    orm.next()
    orm.write({"cost": 2})
    again.save(second)

    sheet = _load(second)["Log"]
    assert [sheet["B2"].value, sheet["B3"].value] == [1, 2]


@pytest.mark.parametrize(
    "spell",
    [
        lambda path: path,
        str,
        lambda path: path.name,
        lambda path: f".{os.sep}{path.name}",
        lambda path: path.parent / "." / path.name,
        lambda path: path.parent / ".." / path.parent.name / path.name,
    ],
    ids=["path", "str", "name", "dot", "inner-dot", "parent"],
)
def test_loaded_file_cannot_be_overwritten(
    template: Path,
    book: OrmBook,
    monkeypatch: pytest.MonkeyPatch,
    spell: Callable[[Path], object],
) -> None:
    """Every spelling of the path is refused."""
    before = template.read_bytes()
    monkeypatch.chdir(template.parent)

    with pytest.raises(ValueError, match="cannot overwrite"):
        book.save(spell(template))

    assert template.read_bytes() == before


@pytest.mark.parametrize("link", [os.link, os.symlink], ids=["hard", "soft"])
def test_link_to_the_loaded_file_is_refused(
    tmp_path: Path,
    template: Path,
    book: OrmBook,
    link: Callable[[Path, Path], None],
) -> None:
    """The same file under another name is protected."""
    other = tmp_path / "link.xlsx"
    try:
        link(template, other)
    except OSError:
        pytest.skip("links are not supported here")

    with pytest.raises(ValueError, match="cannot overwrite"):
        book.save(other)


def test_relative_path_stays_protected_after_chdir(
    tmp_path: Path,
    template: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    """The path is resolved when the book is created."""
    monkeypatch.chdir(template.parent)
    result = OrmBook(template.name, _mapping())
    other = tmp_path / "other"
    other.mkdir()
    monkeypatch.chdir(other)

    with pytest.raises(ValueError, match="cannot overwrite"):
        result.save(template)
    result.save(template.name)

    assert (other / template.name).exists()


def test_removed_input_can_be_saved_again(
    template: Path,
    book: OrmBook,
) -> None:
    """Pin current behavior: the loaded path stays protected."""
    template.unlink()

    with pytest.raises(ValueError, match="cannot overwrite"):
        book.save(template)


def test_missing_folder_is_not_created(
    tmp_path: Path,
    book: OrmBook,
) -> None:
    """The caller makes folders."""
    with pytest.raises(FileNotFoundError):
        book.save(tmp_path / "none" / "out.xlsx")

    assert not (tmp_path / "none").exists()


def test_folder_cannot_be_the_target(tmp_path: Path, book: OrmBook) -> None:
    """The error of the operating system is raised."""
    path = tmp_path / "folder.xlsx"
    path.mkdir()

    with pytest.raises(OSError):
        book.save(path)


@pytest.mark.parametrize(
    "path",
    [None, 1, b"out.xlsx", io.BytesIO()],
    ids=lambda path: type(path).__name__,
)
def test_target_must_be_a_path(book: OrmBook, path: object) -> None:
    """Streams and bytes are not paths."""
    with pytest.raises(TypeError):
        book.save(path)


@pytest.mark.parametrize(
    "name",
    ["out", ".xlsx", "out.xls", "out.xlsm", "out.json", "out.xlsx.bak"],
)
def test_target_must_name_an_xlsx_file(
    tmp_path: Path,
    book: OrmBook,
    name: str,
) -> None:
    """Nothing is created for another suffix."""
    path = tmp_path / name

    with pytest.raises(ValueError, match="path must be an .xlsx file"):
        book.save(path)

    assert not path.exists()


def test_target_suffix_case_does_not_matter(
    tmp_path: Path,
    book: OrmBook,
) -> None:
    """An upper case extension is the same file type."""
    path = tmp_path / "OUT.XLSX"

    book.save(path)

    assert zipfile.is_zipfile(path)


def test_mapping_file_cannot_be_overwritten(
    tmp_path: Path,
    template: Path,
) -> None:
    """The suffix check protects a JSON mapping."""
    path = _write_text(tmp_path, json.dumps(_mapping()))
    before = path.read_bytes()
    result = OrmBook(template, path)

    with pytest.raises(ValueError, match="path must be an .xlsx file"):
        result.save(path)

    assert path.read_bytes() == before


# General


def test_instance_has_no_attribute_dictionary(book: OrmBook) -> None:
    """Slots keep the book free of extra state."""
    assert not hasattr(book, "__dict__")
    with pytest.raises(AttributeError):
        book.extra = 1


def test_books_are_independent(template: Path) -> None:
    """Each book loads its own workbook."""
    first = OrmBook(template, _mapping())
    second = OrmBook(template, _mapping())

    first.orm("log").write({"cost": 1})

    assert first != second
    assert second.orm("log").sheet["B2"].value is None


def test_class_docstring_example_runs(
    tmp_path: Path,
    template: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    """The skipped example works when its files exist."""
    (tmp_path / "in.xlsx").write_bytes(template.read_bytes())
    mapping = json.dumps(_mapping())
    (tmp_path / "map.json").write_text(mapping, encoding="utf-8")
    monkeypatch.chdir(tmp_path)

    test = doctest.DocTestParser().get_doctest(
        OrmBook.__doc__,
        {"OrmBook": OrmBook},
        "OrmBook",
        None,
        0,
    )
    for example in test.examples:
        example.options.pop(doctest.SKIP)
    result = doctest.DocTestRunner().run(test)

    assert result.attempted > 0
    assert result.failed == 0


def test_module_doctests_do_not_fail() -> None:
    """Running the module doctests needs no files."""
    assert doctest.testmod(orm_book_module).failed == 0


def test_package_exports_the_class() -> None:
    """The top-level package exposes OrmBook."""
    assert excelio.OrmBook is OrmBook
    assert "OrmBook" in excelio.__all__
