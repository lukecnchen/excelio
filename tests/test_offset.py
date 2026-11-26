"""Unit tests for excelio.offset."""

from __future__ import annotations

import copy
import dataclasses
import doctest
import operator
import pickle
import sys
from collections.abc import Callable
from decimal import Decimal
from enum import IntEnum
from fractions import Fraction
from typing import Final

import pytest

from excelio import offset as offset_module
from excelio.offset import Offset


# Larger than any 64-bit integer.
_HUGE: Final[int] = 10**100


class _Distance(IntEnum):
    """An int subclass used to check that subclasses are accepted."""

    THREE = 3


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

    def __rmul__(self, other: object) -> str:
        """Report that the reflected multiplication was called."""
        return "rmul"


def _assert_offset(actual: Offset, row: int, col: int) -> None:
    """Assert the exact type and both axes of an offset."""
    assert type(actual) is Offset
    assert (actual.row, actual.col) == (row, col)


# Construction from integers


def test_no_arguments_creates_zero_offset() -> None:
    """Both axes default to zero."""
    _assert_offset(Offset(), 0, 0)


@pytest.mark.parametrize(
    ("row", "col"),
    [
        (0, 0),
        (1, 0),
        (0, 1),
        (-1, 0),
        (0, -1),
        (5, -7),
        (-5, 7),
        (1_048_576, 16_384),
        (_HUGE, -_HUGE),
    ],
)
def test_keyword_integers_are_stored_unchanged(row: int, col: int) -> None:
    """Any integer is stored as given, with no worksheet limits."""
    _assert_offset(Offset(row=row, col=col), row, col)


def test_omitted_col_defaults_to_zero() -> None:
    """Passing only row leaves col at zero."""
    _assert_offset(Offset(row=4), 4, 0)


def test_omitted_row_defaults_to_zero() -> None:
    """Passing only col leaves row at zero."""
    _assert_offset(Offset(col=4), 0, 4)


def test_keyword_order_is_irrelevant() -> None:
    """Keyword arguments may appear in either order."""
    assert Offset(col=2, row=1) == Offset(row=1, col=2)


def test_int_subclass_is_accepted() -> None:
    """An int subclass other than bool is a valid distance."""
    result = Offset(row=_Distance.THREE, col=_Distance.THREE)

    assert result == Offset(row=3, col=3)


@pytest.mark.parametrize("name", ["row", "col"])
@pytest.mark.parametrize(
    "value",
    [
        None,
        True,
        False,
        0.0,
        1.5,
        float("nan"),
        float("inf"),
        "1",
        "",
        b"1",
        1j,
        Decimal(1),
        Fraction(1, 1),
        [],
        (1,),
        {},
        object(),
        Offset(),
    ],
    ids=repr,
)
def test_non_integer_keyword_is_rejected(name: str, value: object) -> None:
    """Each axis rejects non-integers and names the bad argument."""
    expected = f"^{name} must be an int, not {type(value).__name__}$"

    with pytest.raises(TypeError, match=expected):
        Offset(**{name: value})


@pytest.mark.parametrize("name", ["rows", "column", "source", "sources", "x"])
def test_unknown_keyword_is_rejected(name: str) -> None:
    """A misspelled or unsupported keyword raises TypeError."""
    with pytest.raises(TypeError, match="unexpected keyword argument"):
        Offset(**{name: 1})


# Positional arguments


@pytest.mark.parametrize(
    "value",
    [0, 1, -1, True, 1.0, None, b"row=1", ["row=1"], ("row=1",), {}],
    ids=repr,
)
def test_unsupported_positional_type_is_rejected(value: object) -> None:
    """The single positional argument must be a str or an Offset."""
    with pytest.raises(TypeError, match="must be a str or an Offset"):
        Offset(value)


@pytest.mark.parametrize(
    "args",
    [
        (1, 2),
        (0, 0),
        ("row=1", "col=1"),
        ("row=1", 1),
        (Offset(), Offset()),
        (1, 2, 3),
        (None, None),
    ],
    ids=repr,
)
def test_multiple_positional_arguments_are_rejected(
    args: tuple[object, ...],
) -> None:
    """At most one positional argument is allowed."""
    with pytest.raises(TypeError, match="at most one positional argument"):
        Offset(*args)


@pytest.mark.parametrize("source", ["row=1", Offset(row=1), 1], ids=repr)
@pytest.mark.parametrize(
    "kwargs",
    [
        {"row": 1},
        {"col": 1},
        {"row": 0},
        {"col": 0},
        {"row": None},
        {"col": None},
        {"row": 1, "col": 1},
    ],
    ids=repr,
)
def test_positional_cannot_be_combined_with_keywords(
    source: object,
    kwargs: dict[str, int | None],
) -> None:
    """A zero or None keyword still conflicts with a positional one."""
    with pytest.raises(TypeError, match="cannot be combined"):
        Offset(source, **kwargs)


# Construction from another Offset


@pytest.mark.parametrize(
    ("row", "col"),
    [(0, 0), (3, -4), (_HUGE, -_HUGE)],
)
def test_offset_source_copies_both_axes(row: int, col: int) -> None:
    """Copying creates an equal but distinct object."""
    original = Offset(row=row, col=col)

    result = Offset(original)

    _assert_offset(result, row, col)
    assert result is not original


# Construction from a string


@pytest.mark.parametrize(
    ("text", "row", "col"),
    [
        ("row=1", 1, 0),
        ("col=1", 0, 1),
        ("row=-1", -1, 0),
        ("col=-15", 0, -15),
        ("row=0", 0, 0),
        ("row=-0", 0, 0),
        ("row=007", 7, 0),
        ("col=-007", 0, -7),
        ("row=1,col=2", 1, 2),
        ("col=2,row=1", 1, 2),
        ("col=-15,row=1", 1, -15),
        ("row=-3,col=-4", -3, -4),
        ("row=0,col=0", 0, 0),
        (f"row={_HUGE},col=-{_HUGE}", _HUGE, -_HUGE),
    ],
)
def test_valid_string_is_parsed(text: str, row: int, col: int) -> None:
    """Well-formed strings produce the expected movement."""
    _assert_offset(Offset(text), row, col)


@pytest.mark.parametrize(
    "text",
    [
        " row=1,col=2",
        "row=1,col=2 ",
        "row =1,col=2",
        "row= 1,col=2",
        "row=1 ,col=2",
        "row=1, col=2",
        "   row   =   1   ,   col   =   2   ",
        "\trow\t=\t1\t,\tcol\t=\t2\t",
        "\nrow=1,\ncol=2\n",
        "\r\nrow=1,\r\ncol=2\r\n",
    ],
    ids=repr,
)
def test_whitespace_around_parts_is_ignored(text: str) -> None:
    """Spaces, tabs, and line breaks may surround every part."""
    _assert_offset(Offset(text), 1, 2)


@pytest.mark.parametrize(
    "space",
    [
        " ",
        "\t",
        "\n",
        "\r",
        "\f",
        "\v",
    ],
    ids=ascii,
)
def test_every_ascii_whitespace_is_ignored(space: str) -> None:
    """All six ASCII whitespace characters are accepted."""
    text = f"{space}row{space}={space}1{space}"

    _assert_offset(Offset(text), 1, 0)


@pytest.mark.parametrize(
    "space",
    [
        "\u0085",
        "\u00a0",
        "\u2003",
        "\u2028",
        "\u3000",
        "\u200b",
        "\x1c",
    ],
    ids=ascii,
)
@pytest.mark.parametrize(
    "template",
    ["{}row=1", "row{}=1", "row={}1", "row=1{}", "row=1,{}col=1"],
)
def test_non_ascii_space_is_rejected(template: str, space: str) -> None:
    """Unicode spaces and control separators are not whitespace."""
    text = template.format(space)

    with pytest.raises(ValueError, match="invalid offset string"):
        Offset(text)


def test_str_subclass_is_parsed() -> None:
    """A str subclass is treated like a str."""
    _assert_offset(Offset(_Text("row=2")), 2, 0)


@pytest.mark.parametrize(
    "text",
    [
        # Empty input and empty terms
        "",
        " ",
        ",",
        ",row=1",
        "row=1,",
        "row=1,,col=1",
        "row=1, ,col=1",
        # Missing parts
        "row",
        "col",
        "=1",
        "1",
        "row=",
        "row1",
        "row 1",
        "row=-",
        # Wrong axis names
        "rows=1",
        "column=1",
        "x=1",
        "Row=1",
        "ROW=1",
        "COL=1",
        "r ow=1",
        "xrow=1",
        # Wrong operators, including the retired += and -= syntax
        "row+=1",
        "row-=1",
        "row==1",
        "row:1",
        "row:=1",
        # Wrong signs
        "row=+1",
        "row=--1",
        "row=- 1",
        "row=1-",
        "-row=1",
        # Values that are not plain ASCII integers
        "row=1.0",
        "row=.5",
        "row=1e3",
        "row=0x10",
        "row=1_000",
        "row=1 000",
        "row=one",
        "row=True",
        "row=None",
        "row=nan",
        "row=１",
        "row=١",
        "row=²",
        # Wrong separators and trailing characters
        "row=1;col=1",
        "row=1 col=1",
        "row=1col=1",
        "row=1，col=1",
        "row=1abc",
        "row=1\x00",
        "(row=1)",
        "Offset(row=1)",
        # Absolute cell addresses are not offsets
        "A1",
        "B2",
        "XFD1048576",
    ],
    ids=ascii,
)
def test_malformed_string_is_rejected(text: str) -> None:
    """Malformed input raises ValueError that shows the whole string."""
    with pytest.raises(ValueError) as error:
        Offset(text)

    assert str(error.value) == f"invalid offset string: {text!r}"


@pytest.mark.parametrize(
    ("text", "axis"),
    [
        ("row=1,row=2", "row"),
        ("col=1,col=2", "col"),
        ("row=1,row=1", "row"),
        ("row=1,row=-1", "row"),
        ("row=0,row=0", "row"),
        ("row=1,col=1,row=1", "row"),
        ("row=1,col=1,col=1", "col"),
    ],
)
def test_repeated_axis_is_rejected(text: str, axis: str) -> None:
    """Each axis may appear only once, even with equal values."""
    with pytest.raises(ValueError, match=f"axis '{axis}' appears more than"):
        Offset(text)


def test_number_beyond_interpreter_limit_is_rejected() -> None:
    """Python's integer string limit surfaces as ValueError."""
    limit = sys.get_int_max_str_digits()
    if limit == 0:
        pytest.skip("the integer string conversion limit is disabled")

    with pytest.raises(ValueError):
        Offset("row=" + "1" * (limit + 1))


# Addition and subtraction


@pytest.mark.parametrize(
    ("left", "right", "expected"),
    [
        (Offset(), Offset(), Offset()),
        (Offset(row=1, col=2), Offset(), Offset(row=1, col=2)),
        (Offset(), Offset(row=1, col=2), Offset(row=1, col=2)),
        (Offset(row=1, col=2), Offset(row=3, col=4), Offset(row=4, col=6)),
        (Offset(row=5, col=-5), Offset(row=-5, col=5), Offset()),
        (Offset(row=_HUGE), Offset(row=_HUGE), Offset(row=2 * _HUGE)),
    ],
    ids=repr,
)
def test_addition(left: Offset, right: Offset, expected: Offset) -> None:
    """Addition combines each axis independently."""
    assert left + right == expected


@pytest.mark.parametrize(
    ("left", "right", "expected"),
    [
        (Offset(), Offset(), Offset()),
        (Offset(row=1, col=2), Offset(), Offset(row=1, col=2)),
        (Offset(), Offset(row=1, col=2), Offset(row=-1, col=-2)),
        (Offset(row=5, col=7), Offset(row=2, col=3), Offset(row=3, col=4)),
        (Offset(row=1, col=1), Offset(row=1, col=1), Offset()),
        (Offset(row=-1), Offset(row=-3), Offset(row=2)),
    ],
    ids=repr,
)
def test_subtraction(left: Offset, right: Offset, expected: Offset) -> None:
    """Subtraction removes each axis independently."""
    assert left - right == expected


def test_addition_is_commutative_and_associative() -> None:
    """Grouping and order do not change a sum."""
    a = Offset(row=1, col=-2)
    b = Offset(row=-3, col=4)
    c = Offset(row=5, col=6)

    assert a + b == b + a
    assert (a + b) + c == a + (b + c)


def test_subtraction_reverses_addition() -> None:
    """Adding and then subtracting returns the starting value."""
    start = Offset(row=7, col=-8)
    delta = Offset(row=-2, col=9)

    assert (start + delta) - delta == start


@pytest.mark.parametrize("operation", [operator.add, operator.sub])
def test_binary_operation_does_not_mutate_operands(
    operation: Callable[[Offset, Offset], Offset],
) -> None:
    """Operators return new objects and leave their inputs alone."""
    left = Offset(row=1, col=2)
    right = Offset(row=3, col=4)

    result = operation(left, right)

    assert left == Offset(row=1, col=2)
    assert right == Offset(row=3, col=4)
    assert result is not left
    assert result is not right


def test_augmented_assignment_rebinds_the_name() -> None:
    """An augmented operator creates a new object."""
    original = Offset(row=1)
    current = original

    current += Offset(col=1)
    current -= Offset(row=1)
    current *= 5

    assert current == Offset(col=5)
    assert original == Offset(row=1)


def test_sum_works_with_an_offset_start_value() -> None:
    """The built-in sum needs an Offset as its start value."""
    items = [Offset(row=1), Offset(col=2), Offset(row=3, col=4)]

    assert sum(items, start=Offset()) == Offset(row=4, col=6)


def test_sum_without_start_value_is_rejected() -> None:
    """The default start value 0 cannot be added to an Offset."""
    with pytest.raises(TypeError):
        sum([Offset(row=1)])


@pytest.mark.parametrize("operation", [operator.add, operator.sub])
@pytest.mark.parametrize(
    "other",
    [0, 1, 1.0, True, None, "row=1", (1, 1), [1, 1], {"row": 1}],
    ids=repr,
)
def test_add_and_sub_reject_other_types(
    operation: Callable[[object, object], object],
    other: object,
) -> None:
    """Only an Offset can be added or subtracted, on either side."""
    with pytest.raises(TypeError):
        operation(Offset(row=1), other)
    with pytest.raises(TypeError):
        operation(other, Offset(row=1))


# Multiplication


@pytest.mark.parametrize(
    ("factor", "expected"),
    [
        (0, Offset()),
        (1, Offset(row=2, col=-3)),
        (-1, Offset(row=-2, col=3)),
        (4, Offset(row=8, col=-12)),
        (-4, Offset(row=-8, col=12)),
        (_HUGE, Offset(row=2 * _HUGE, col=-3 * _HUGE)),
        (_Distance.THREE, Offset(row=6, col=-9)),
    ],
    ids=repr,
)
def test_multiplication_works_on_both_sides(
    factor: int,
    expected: Offset,
) -> None:
    """An integer factor scales both axes from either side."""
    base = Offset(row=2, col=-3)

    assert base * factor == expected
    assert factor * base == expected
    assert base == Offset(row=2, col=-3)


def test_multiplication_distributes_over_addition() -> None:
    """Scaling a sum equals summing the scaled values."""
    a = Offset(row=1, col=-2)
    b = Offset(row=-3, col=4)

    assert (a + b) * 3 == a * 3 + b * 3


@pytest.mark.parametrize(
    "factor",
    [
        True,
        False,
        0.0,
        0.5,
        2.0,
        float("nan"),
        float("inf"),
        Decimal(2),
        Fraction(2, 1),
        1j,
        "2",
        None,
        [2],
        Offset(row=1, col=1),
    ],
    ids=repr,
)
def test_multiplication_rejects_non_integers(factor: object) -> None:
    """Only integers can scale an Offset, on either side."""
    with pytest.raises(TypeError):
        operator.mul(Offset(row=1, col=1), factor)
    with pytest.raises(TypeError):
        operator.mul(factor, Offset(row=1, col=1))


# Operator protocol


@pytest.mark.parametrize(
    "method_name",
    ["__add__", "__sub__", "__mul__", "__rmul__"],
)
def test_unsupported_operand_returns_not_implemented(
    method_name: str,
) -> None:
    """Operator methods defer to Python instead of raising."""
    method = getattr(Offset(), method_name)

    assert method(object()) is NotImplemented


@pytest.mark.parametrize(
    ("operation", "expected"),
    [
        (operator.add, "radd"),
        (operator.sub, "rsub"),
        (operator.mul, "rmul"),
    ],
)
def test_foreign_reflected_operator_is_used(
    operation: Callable[[object, object], object],
    expected: str,
) -> None:
    """Another type can define how it combines with an Offset."""
    assert operation(Offset(), _Reflector()) == expected


@pytest.mark.parametrize(
    "operation",
    [operator.truediv, operator.floordiv, operator.mod, operator.pow],
)
def test_other_arithmetic_is_unsupported(
    operation: Callable[[object, object], object],
) -> None:
    """Division, modulo, and power are not defined."""
    with pytest.raises(TypeError):
        operation(Offset(row=4, col=4), 2)


@pytest.mark.parametrize(
    "operation",
    [operator.neg, operator.pos, operator.abs],
)
def test_unary_arithmetic_is_unsupported(
    operation: Callable[[Offset], object],
) -> None:
    """Unary operators are not defined."""
    with pytest.raises(TypeError):
        operation(Offset(row=1))


@pytest.mark.parametrize(
    "operation",
    [operator.lt, operator.le, operator.gt, operator.ge],
)
def test_ordering_is_unsupported(
    operation: Callable[[Offset, Offset], object],
) -> None:
    """Two-dimensional movements have no natural order."""
    with pytest.raises(TypeError):
        operation(Offset(row=1), Offset(row=2))


# Equality and hashing


@pytest.mark.parametrize(
    "other",
    [Offset(row=1, col=2), Offset("col=2,row=1")],
    ids=repr,
)
def test_equal_offsets_share_a_hash(other: Offset) -> None:
    """Equality and hashing do not depend on how a value was built."""
    base = Offset(row=1, col=2)

    assert base == other
    assert hash(base) == hash(other)


@pytest.mark.parametrize(
    "other",
    [
        Offset(row=2, col=1),
        Offset(row=1),
        Offset(col=2),
        Offset(row=-1, col=-2),
        (1, 2),
        [1, 2],
        {"row": 1, "col": 2},
        "row=1,col=2",
        None,
    ],
    ids=repr,
)
def test_different_values_are_not_equal(other: object) -> None:
    """Other offsets and other types compare as unequal."""
    assert Offset(row=1, col=2) != other


def test_offset_works_in_sets_and_as_a_dict_key() -> None:
    """Equal offsets collapse to one entry."""
    items = {Offset(row=1), Offset("row=1"), Offset(col=1)}
    lookup = {Offset(row=1): "down"}

    assert len(items) == 2
    assert lookup[Offset("row=1")] == "down"


# Immutability


@pytest.mark.parametrize("name", ["row", "col", "extra"])
def test_attribute_assignment_is_blocked(name: str) -> None:
    """Existing and new attributes cannot be assigned."""
    target = Offset(row=1, col=2)

    with pytest.raises(dataclasses.FrozenInstanceError):
        setattr(target, name, 9)

    assert target == Offset(row=1, col=2)


@pytest.mark.parametrize("name", ["row", "col"])
def test_attribute_deletion_is_blocked(name: str) -> None:
    """Attributes cannot be deleted."""
    target = Offset(row=1, col=2)

    with pytest.raises(dataclasses.FrozenInstanceError):
        delattr(target, name)

    assert target == Offset(row=1, col=2)


# Representation


@pytest.mark.parametrize(
    ("value", "expected"),
    [
        (Offset(), "Offset(row=0, col=0)"),
        (Offset(row=1, col=-2), "Offset(row=1, col=-2)"),
        (Offset("col=3,row=-4"), "Offset(row=-4, col=3)"),
    ],
)
def test_str_and_repr_use_the_same_format(
    value: Offset,
    expected: str,
) -> None:
    """Printing shows both axes, row first."""
    assert repr(value) == expected
    assert str(value) == expected
    assert f"{value}" == expected


def test_repr_can_recreate_the_value() -> None:
    """Evaluating the repr returns an equal Offset."""
    original = Offset(row=-12, col=34)

    # The input is this test's own repr, so eval is safe here.
    rebuilt = eval(repr(original), {"Offset": Offset})

    assert rebuilt == original


# Standard library integration


def test_dataclass_fields_are_row_then_col() -> None:
    """The field names and their order are part of the behavior."""
    names = [field.name for field in dataclasses.fields(Offset)]

    assert names == ["row", "col"]


def test_dataclass_conversion_helpers() -> None:
    """The asdict and astuple helpers expose both axes."""
    value = Offset(row=1, col=2)

    assert dataclasses.asdict(value) == {"row": 1, "col": 2}
    assert dataclasses.astuple(value) == (1, 2)


def test_dataclass_replace_creates_a_modified_copy() -> None:
    """The replace helper works with the custom constructor."""
    original = Offset(row=1, col=2)

    result = dataclasses.replace(original, row=9)

    assert result == Offset(row=9, col=2)
    assert original == Offset(row=1, col=2)


def test_dataclass_replace_still_validates_types() -> None:
    """The replace helper cannot bypass the type checks."""
    with pytest.raises(TypeError, match="row must be an int"):
        dataclasses.replace(Offset(), row=1.5)


@pytest.mark.parametrize("duplicate", [copy.copy, copy.deepcopy])
def test_copying_preserves_the_value(
    duplicate: Callable[[Offset], Offset],
) -> None:
    """Shallow and deep copies compare equal."""
    original = Offset(row=3, col=-4)

    _assert_offset(duplicate(original), 3, -4)


@pytest.mark.parametrize("protocol", range(pickle.HIGHEST_PROTOCOL + 1))
def test_pickle_round_trip(protocol: int) -> None:
    """Every pickle protocol restores an equal, frozen Offset."""
    original = Offset(row=3, col=-4)

    restored = pickle.loads(pickle.dumps(original, protocol))

    _assert_offset(restored, 3, -4)
    with pytest.raises(dataclasses.FrozenInstanceError):
        restored.row = 0


# Documentation


def test_docstring_examples_are_correct() -> None:
    """Every example in the module docstrings runs as written."""
    result = doctest.testmod(offset_module)

    assert result.attempted > 0
    assert result.failed == 0
