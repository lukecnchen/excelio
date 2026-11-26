"""Unit tests for excelio.coordinate."""

from __future__ import annotations

import copy
import doctest
import io
import json
import operator
import pickle
from collections.abc import Callable
from typing import Final

import openpyxl
import pytest
from openpyxl.utils.cell import get_column_letter

import excelio
from excelio import coordinate as coordinate_module
from excelio.coordinate import Coordinate
from excelio.offset import Offset


# The limits of an Excel worksheet, written out so that the tests do
# not depend on the constants used by the implementation.
_LAST_ROW: Final[int] = 1_048_576
_LAST_COL: Final[int] = 16_384

_ORDERINGS: Final[list[Callable[[object, object], object]]] = [
    operator.lt,
    operator.le,
    operator.gt,
    operator.ge,
]


class _Text(str):
    """A str subclass used to check that subclasses are accepted."""


class _Reflector:
    """A foreign type that implements only the reflected operators."""

    def __radd__(self, other: object) -> str:
        """Report that the reflected addition was called."""
        return "radd"

    def __rsub__(self, other: object) -> str:
        """Report that the reflected subtraction was called."""
        return "rsub"


def _assert_coordinate(actual: object, expected: str) -> None:
    """Assert the exact type and the address of a coordinate."""
    assert type(actual) is Coordinate
    assert str(actual) == expected


# Construction


@pytest.mark.parametrize(
    ("address", "row", "col"),
    [
        ("A1", 1, 1),
        ("B1", 1, 2),
        ("A2", 2, 1),
        ("A4", 4, 1),
        ("GA29", 29, 183),
        ("Z1", 1, 26),
        ("AA1", 1, 27),
        ("AZ1", 1, 52),
        ("BA1", 1, 53),
        ("ZZ1", 1, 702),
        ("AAA1", 1, 703),
        ("A10", 10, 1),
        ("A100", 100, 1),
        ("XFD1", 1, _LAST_COL),
        ("A1048576", _LAST_ROW, 1),
        ("XFD1048576", _LAST_ROW, _LAST_COL),
    ],
)
def test_valid_address_is_accepted(address: str, row: int, col: int) -> None:
    """A valid address keeps its text and exposes 1-based numbers."""
    result = Coordinate(address)

    _assert_coordinate(result, address)
    assert (result.row, result.col) == (row, col)


@pytest.mark.parametrize(
    ("address", "expected"),
    [
        ("a1", "A1"),
        ("ga29", "GA29"),
        ("Ga29", "GA29"),
        ("gA29", "GA29"),
        ("xfd1048576", "XFD1048576"),
        ("xFd1", "XFD1"),
    ],
)
def test_column_letters_are_upper_cased(address: str, expected: str) -> None:
    """Letter case in the input does not matter."""
    _assert_coordinate(Coordinate(address), expected)


def test_coordinate_source_creates_an_equal_coordinate() -> None:
    """A Coordinate can be created from another Coordinate."""
    original = Coordinate("GA29")

    result = Coordinate(original)

    _assert_coordinate(result, "GA29")
    assert result == original


def test_str_subclass_is_accepted() -> None:
    """A str subclass is treated like a str."""
    _assert_coordinate(Coordinate(_Text("b2")), "B2")


def test_value_can_be_passed_by_keyword() -> None:
    """The only parameter is named value."""
    _assert_coordinate(Coordinate(value="A4"), "A4")


def test_every_column_round_trips() -> None:
    """Every worksheet column converts to letters and back."""
    for col in range(1, _LAST_COL + 1):
        address = f"{get_column_letter(col)}1"

        assert Coordinate(address).col == col


@pytest.mark.parametrize(
    "text",
    [
        # Empty input and missing parts
        "",
        " ",
        "A",
        "XFD",
        "4",
        "1048576",
        # Wrong order or mixed parts
        "4A",
        "A4B",
        "A4A4",
        # Row zero, leading zeros, signs, and non-integers
        "A0",
        "A00",
        "A04",
        "A001",
        "A-1",
        "A+1",
        "A4.0",
        "A1e3",
        "A1_000",
        "A0x1",
        # Too many column letters
        "AAAA1",
        "ABCDE1",
        # Surrounding or inner whitespace
        " A4",
        "A4 ",
        "A 4",
        "\tA4",
        "A4\t",
        "A4\n",
        "\nA4",
        "A4\r\n",
        "A4　",
        # Absolute references, sheet names, and ranges
        "$A$4",
        "$A4",
        "A$4",
        "Sheet1!A4",
        "'Basic Info'!A4",
        "A1:B2",
        "A:A",
        "1:1",
        "A1,B2",
        "R1C1",
        # Non-ASCII look-alikes
        "A４",
        "A٤",
        "A²",
        "Ａ4",
        "K1",
        "ſ1",
        "É1",
        # Other trailing characters
        "A4\x00",
        "-A4",
        "A4!",
        # An offset string is not a coordinate
        "row=1",
    ],
    ids=ascii,
)
def test_malformed_address_is_rejected(text: str) -> None:
    """Malformed input raises ValueError that shows the whole string."""
    with pytest.raises(ValueError) as error:
        Coordinate(text)

    assert str(error.value) == f"invalid coordinate: {text!r}"


@pytest.mark.parametrize(
    "text",
    [
        "XFE1",
        "xfe1",
        "XFE1048576",
        "ZZZ1",
        "A1048577",
        "XFD1048577",
        "ZZZ1048577",
        "A99999999",
    ],
)
def test_address_beyond_the_worksheet_is_rejected(text: str) -> None:
    """Columns past XFD and rows past 1048576 are out of range."""
    with pytest.raises(ValueError) as error:
        Coordinate(text)

    assert str(error.value) == f"coordinate is out of range: {text!r}"


def test_extremely_long_row_number_is_rejected() -> None:
    """A row with thousands of digits still raises ValueError."""
    with pytest.raises(ValueError):
        Coordinate("A" + "9" * 10_000)


@pytest.mark.parametrize(
    "value",
    [
        None,
        True,
        0,
        4,
        1.5,
        b"A4",
        bytearray(b"A4"),
        ("A", 4),
        (4, 1),
        ["A4"],
        {"row": 4},
        Offset(),
        object(),
    ],
    ids=lambda value: type(value).__name__,
)
def test_non_string_value_is_rejected(value: object) -> None:
    """Only a str or a Coordinate can create a Coordinate."""
    expected = (
        f"^value must be a str or a Coordinate, not {type(value).__name__}$"
    )

    with pytest.raises(TypeError, match=expected):
        Coordinate(value)


@pytest.mark.parametrize(
    ("args", "kwargs"),
    [
        ((), {}),
        (("A", 4), {}),
        (("A4", "B5"), {}),
        ((), {"row": 4, "col": 1}),
        (("A4",), {"row": 4}),
    ],
    ids=repr,
)
def test_unsupported_signature_is_rejected(
    args: tuple[object, ...],
    kwargs: dict[str, object],
) -> None:
    """Exactly one value is required, and numbers are not accepted."""
    with pytest.raises(TypeError):
        Coordinate(*args, **kwargs)


# Addition


@pytest.mark.parametrize(
    ("start", "delta", "expected"),
    [
        ("C5", Offset(), "C5"),
        ("C5", Offset(row=1), "C6"),
        ("C5", Offset(row=-1), "C4"),
        ("C5", Offset(col=1), "D5"),
        ("C5", Offset(col=-1), "B5"),
        ("C5", Offset(row=1, col=2), "E6"),
        ("C5", Offset(row=-4, col=-2), "A1"),
        ("Z1", Offset(col=1), "AA1"),
        ("AZ1", Offset(col=1), "BA1"),
        ("ZZ1", Offset(col=1), "AAA1"),
        ("A9", Offset(row=1), "A10"),
        ("XFC1", Offset(col=1), "XFD1"),
        ("A1048575", Offset(row=1), "A1048576"),
        ("A1", Offset(row=_LAST_ROW - 1, col=_LAST_COL - 1), "XFD1048576"),
    ],
    ids=repr,
)
def test_adding_an_offset_works_on_both_sides(
    start: str,
    delta: Offset,
    expected: str,
) -> None:
    """An Offset can be added from either side."""
    origin = Coordinate(start)

    _assert_coordinate(origin + delta, expected)
    _assert_coordinate(delta + origin, expected)
    _assert_coordinate(origin, start)


@pytest.mark.parametrize(
    "other",
    [
        Coordinate("A1"),
        "A1",
        "row=1",
        "",
        _Text("x"),
        None,
        True,
        0,
        1,
        1.5,
        (1, 1),
        ["A1"],
        object(),
    ],
    ids=repr,
)
def test_adding_anything_but_an_offset_is_rejected(other: object) -> None:
    """Addition never falls back to string concatenation."""
    origin = Coordinate("C5")

    with pytest.raises(TypeError, match="only an Offset can be added"):
        operator.add(origin, other)
    # A plain left operand is the case where str would otherwise win.
    with pytest.raises(TypeError):
        operator.add(other, origin)


# Subtracting an offset


@pytest.mark.parametrize(
    ("start", "delta", "expected"),
    [
        ("C5", Offset(), "C5"),
        ("C5", Offset(row=1), "C4"),
        ("C5", Offset(row=-1), "C6"),
        ("C5", Offset(col=1), "B5"),
        ("C5", Offset(col=-1), "D5"),
        ("C5", Offset(row=4, col=2), "A1"),
        ("AA1", Offset(col=1), "Z1"),
        ("XFD1048576", Offset(row=_LAST_ROW - 1, col=_LAST_COL - 1), "A1"),
    ],
    ids=repr,
)
def test_subtracting_an_offset(
    start: str,
    delta: Offset,
    expected: str,
) -> None:
    """Subtracting an Offset moves backward."""
    origin = Coordinate(start)

    _assert_coordinate(origin - delta, expected)
    _assert_coordinate(origin, start)


# Subtracting a coordinate


@pytest.mark.parametrize(
    ("left", "right", "expected"),
    [
        ("A1", "A1", Offset()),
        ("C5", "A4", Offset(row=1, col=2)),
        ("A4", "C5", Offset(row=-1, col=-2)),
        ("AA1", "Z1", Offset(col=1)),
        ("A10", "A9", Offset(row=1)),
        ("B1", "A2", Offset(row=-1, col=1)),
        (
            "XFD1048576",
            "A1",
            Offset(row=_LAST_ROW - 1, col=_LAST_COL - 1),
        ),
        (
            "A1",
            "XFD1048576",
            Offset(row=1 - _LAST_ROW, col=1 - _LAST_COL),
        ),
    ],
    ids=repr,
)
def test_difference_between_coordinates_is_an_offset(
    left: str,
    right: str,
    expected: Offset,
) -> None:
    """The result is the movement from the right side to the left."""
    result = Coordinate(left) - Coordinate(right)

    assert type(result) is Offset
    assert result == expected


@pytest.mark.parametrize(
    "other",
    ["A1", "row=1", "", None, True, 0, 1, 1.5, (1, 1), object()],
    ids=repr,
)
def test_unsupported_subtraction_is_rejected(other: object) -> None:
    """Only a Coordinate or an Offset takes part in subtraction."""
    with pytest.raises(TypeError):
        operator.sub(Coordinate("C5"), other)
    with pytest.raises(TypeError):
        operator.sub(other, Coordinate("C5"))


def test_offset_minus_coordinate_is_rejected() -> None:
    """A position cannot be subtracted from a movement."""
    with pytest.raises(TypeError):
        operator.sub(Offset(row=1), Coordinate("C5"))


# Range limits of arithmetic


@pytest.mark.parametrize(
    ("start", "delta"),
    [
        ("A1", Offset(row=-1)),
        ("A1", Offset(col=-1)),
        ("A1", Offset(row=-1, col=-1)),
        ("C5", Offset(row=-5)),
        ("C5", Offset(col=-3)),
        ("C5", Offset(row=-100)),
        ("XFD1", Offset(col=1)),
        ("A1048576", Offset(row=1)),
        ("XFD1048576", Offset(row=1, col=1)),
        ("A1", Offset(row=_LAST_ROW)),
        ("A1", Offset(col=_LAST_COL)),
        ("A1", Offset(col=18_278)),
        ("A1", Offset(row=10**30)),
        ("A1", Offset(col=10**30)),
    ],
    ids=repr,
)
def test_result_outside_the_worksheet_is_rejected(
    start: str,
    delta: Offset,
) -> None:
    """Every operator checks both ends of the supported range."""
    origin = Coordinate(start)
    # Subtracting the opposite movement must fail in the same way.
    opposite = delta * -1

    with pytest.raises(ValueError, match="coordinate is out of range"):
        operator.add(origin, delta)
    with pytest.raises(ValueError, match="coordinate is out of range"):
        operator.add(delta, origin)
    with pytest.raises(ValueError, match="coordinate is out of range"):
        operator.sub(origin, opposite)
    _assert_coordinate(origin, start)


def test_range_error_reports_the_numbers() -> None:
    """The message shows the row and column that were out of range."""
    with pytest.raises(ValueError, match="row=0, col=1$"):
        operator.sub(Coordinate("A1"), Offset(row=1))


def test_each_step_of_a_chain_must_stay_in_range() -> None:
    """An invalid intermediate position is not allowed."""
    up = Offset(row=-1)
    down = Offset(row=1)

    # Combining the offsets first never leaves the worksheet.
    assert Coordinate("A1") + (up + down) == "A1"
    with pytest.raises(ValueError):
        operator.add(Coordinate("A1") + up, down)


# Arithmetic properties


@pytest.mark.parametrize(
    ("first", "second"),
    [("A1", "C5"), ("GA29", "B2"), ("XFD1", "A1048576")],
)
def test_arithmetic_is_consistent(first: str, second: str) -> None:
    """Differences and movements undo each other."""
    a = Coordinate(first)
    b = Coordinate(second)
    delta = a - b

    assert b + delta == a
    assert a - delta == b
    assert b - a == delta * -1


def test_augmented_assignment_rebinds_the_name() -> None:
    """An augmented operator creates a new Coordinate."""
    original = Coordinate("C5")
    current = original

    current += Offset(row=1)
    current -= Offset(col=1)

    _assert_coordinate(current, "B6")
    _assert_coordinate(original, "C5")


def test_augmented_subtraction_can_produce_an_offset() -> None:
    """Subtracting a Coordinate in place changes the result type."""
    current: Coordinate | Offset = Coordinate("C5")

    current -= Coordinate("A4")

    assert type(current) is Offset
    assert current == Offset(row=1, col=2)


# Operator protocol


def test_sub_returns_not_implemented_for_unknown_types() -> None:
    """Subtraction defers to Python for types it does not know."""
    method = Coordinate("A1").__sub__

    assert method(object()) is NotImplemented


def test_foreign_reflected_subtraction_is_used() -> None:
    """Another type can define how to subtract from a Coordinate."""
    assert operator.sub(Coordinate("A1"), _Reflector()) == "rsub"


def test_foreign_reflected_addition_is_not_used() -> None:
    """Addition raises at once so that str cannot take over."""
    with pytest.raises(TypeError):
        operator.add(Coordinate("A1"), _Reflector())


# Disabled string operations


@pytest.mark.parametrize(
    "other",
    [-1, 0, 1, 2, True, 1.5, "x", None, Offset(), Coordinate("A1")],
    ids=repr,
)
def test_multiplication_is_rejected_on_both_sides(other: object) -> None:
    """String repetition is disabled."""
    with pytest.raises(TypeError, match="cannot be multiplied"):
        operator.mul(Coordinate("A1"), other)
    with pytest.raises(TypeError, match="cannot be multiplied"):
        operator.mul(other, Coordinate("A1"))


@pytest.mark.parametrize("operation", _ORDERINGS)
@pytest.mark.parametrize(
    ("left", "right"),
    [
        (Coordinate("A1"), Coordinate("B2")),
        (Coordinate("A1"), Coordinate("A1")),
        (Coordinate("A1"), "B2"),
        ("B2", Coordinate("A1")),
        (Coordinate("A1"), 1),
        (1, Coordinate("A1")),
    ],
    ids=repr,
)
def test_ordering_is_rejected(
    operation: Callable[[object, object], object],
    left: object,
    right: object,
) -> None:
    """Ordering raises, even against a plain string."""
    with pytest.raises(TypeError, match="cannot be ordered"):
        operation(left, right)


@pytest.mark.parametrize("function", [sorted, min, max])
def test_default_sorting_is_rejected(
    function: Callable[[list[Coordinate]], object],
) -> None:
    """Built-ins that rely on ordering raise TypeError."""
    with pytest.raises(TypeError, match="cannot be ordered"):
        function([Coordinate("A10"), Coordinate("A9")])


def test_sorting_with_a_numeric_key_works() -> None:
    """A key of row and column gives a meaningful order."""
    items = [Coordinate("A10"), Coordinate("B9"), Coordinate("A9")]

    result = sorted(items, key=lambda item: (item.row, item.col))

    assert result == ["A9", "B9", "A10"]


# Behavior as a str


def test_coordinate_is_a_str() -> None:
    """A Coordinate can be used where a str is expected."""
    value = Coordinate("GA29")

    assert isinstance(value, str)
    assert len(value) == 4
    assert "A2" in value
    assert list(value) == ["G", "A", "2", "9"]


@pytest.mark.parametrize(
    ("operation", "expected"),
    [
        (str, "GA29"),
        (lambda value: f"{value}", "GA29"),
        (lambda value: f"{value:>6}", "  GA29"),
        # These two forms are what is under test, so keep them as is.
        (lambda value: "cell %s" % value, "cell GA29"),  # noqa: UP031
        (lambda value: "".join([value, "!"]), "GA29!"),  # noqa: FLY002
        (lambda value: value.lower(), "ga29"),
        (lambda value: value.upper(), "GA29"),
        (lambda value: value[:2], "GA"),
        (lambda value: value.replace("29", "30"), "GA30"),
    ],
    ids=[
        "str",
        "f-string",
        "format-spec",
        "percent",
        "join",
        "lower",
        "upper",
        "slice",
        "replace",
    ],
)
def test_other_string_operations_return_plain_str(
    operation: Callable[[Coordinate], str],
    expected: str,
) -> None:
    """Ordinary string operations yield a str, not a Coordinate."""
    result = operation(Coordinate("GA29"))

    assert type(result) is str
    assert result == expected


# Representation


def test_repr_shows_the_class_name() -> None:
    """The repr differs from that of a plain string."""
    value = Coordinate("a4")

    assert repr(value) == "Coordinate('A4')"
    assert repr([value]) == "[Coordinate('A4')]"


def test_print_shows_only_the_address(
    capsys: pytest.CaptureFixture[str],
) -> None:
    """Printing uses the plain string form."""
    print(Coordinate("a3"))

    assert capsys.readouterr().out == "A3\n"


def test_repr_can_recreate_the_value() -> None:
    """Evaluating the repr returns an equal Coordinate."""
    original = Coordinate("GA29")

    # The input is this test's own repr, so eval is safe here.
    rebuilt = eval(repr(original), {"Coordinate": Coordinate})

    _assert_coordinate(rebuilt, "GA29")


# Equality and hashing


def test_equality_and_hash_follow_str() -> None:
    """A Coordinate matches the same upper-case string."""
    value = Coordinate("a4")

    assert value == Coordinate("A4")
    assert value == "A4"
    assert hash(value) == hash("A4")


@pytest.mark.parametrize(
    "other",
    [Coordinate("A5"), Coordinate("B4"), "a4", "A4 ", (4, 1), None, 4],
    ids=repr,
)
def test_different_values_are_not_equal(other: object) -> None:
    """Comparison with a plain string is case-sensitive."""
    assert Coordinate("A4") != other


def test_coordinate_and_str_are_the_same_dict_key() -> None:
    """Coordinates and strings can be mixed in sets and dicts."""
    items = {Coordinate("a4"), Coordinate("A4"), "A4"}
    lookup = {Coordinate("A4"): 1}

    assert len(items) == 1
    assert lookup["A4"] == 1


# Immutability


@pytest.mark.parametrize("name", ["row", "col", "extra"])
def test_attribute_assignment_is_blocked(name: str) -> None:
    """Properties are read-only and new attributes are refused."""
    target = Coordinate("A4")

    with pytest.raises(AttributeError):
        setattr(target, name, 9)

    assert (target.row, target.col) == (4, 1)


def test_instance_has_no_attribute_dictionary() -> None:
    """Empty slots keep instances free of extra state."""
    assert not hasattr(Coordinate("A4"), "__dict__")


# Standard library integration


@pytest.mark.parametrize("duplicate", [copy.copy, copy.deepcopy])
def test_copying_preserves_the_value(
    duplicate: Callable[[Coordinate], Coordinate],
) -> None:
    """Shallow and deep copies keep the type and the address."""
    _assert_coordinate(duplicate(Coordinate("GA29")), "GA29")


@pytest.mark.parametrize("protocol", range(pickle.HIGHEST_PROTOCOL + 1))
def test_pickle_round_trip(protocol: int) -> None:
    """Every pickle protocol restores a Coordinate."""
    data = pickle.dumps(Coordinate("GA29"), protocol)

    _assert_coordinate(pickle.loads(data), "GA29")


def test_json_writes_a_plain_string() -> None:
    """JSON encoding treats a Coordinate as a string."""
    encoded = json.dumps({"cell": Coordinate("a4")})

    assert json.loads(encoded) == {"cell": "A4"}


def test_offset_does_not_accept_a_coordinate() -> None:
    """Although it is a str, an address is not an offset string."""
    with pytest.raises(ValueError, match="invalid offset string"):
        Offset(Coordinate("A4"))


# openpyxl integration


def test_openpyxl_accepts_a_coordinate_as_a_cell_address() -> None:
    """A Coordinate selects the matching openpyxl cell."""
    sheet = openpyxl.Workbook().active
    target = Coordinate("GA29")

    sheet[target] = "value"

    cell = sheet.cell(row=target.row, column=target.col)
    assert cell.value == "value"
    assert cell.coordinate == target


def test_workbook_round_trip() -> None:
    """Data written through Coordinates survives saving."""
    workbook = openpyxl.Workbook()
    sheet = workbook.active
    sheet[Coordinate("A1")] = Coordinate("B2")
    sheet[Coordinate("XFD1048576")] = "last"
    stream = io.BytesIO()

    workbook.save(stream)
    loaded = openpyxl.load_workbook(stream).active

    assert loaded["A1"].value == "B2"
    assert loaded["XFD1048576"].value == "last"


# Public API and documentation


def test_docstring_examples_are_correct() -> None:
    """Every example in the module docstrings runs as written."""
    result = doctest.testmod(coordinate_module)

    assert result.attempted > 0
    assert result.failed == 0


def test_package_exports_the_same_classes() -> None:
    """The top-level package exposes both public classes."""
    assert excelio.Coordinate is Coordinate
    assert excelio.Offset is Offset
    assert {"Coordinate", "Offset"} <= set(excelio.__all__)
