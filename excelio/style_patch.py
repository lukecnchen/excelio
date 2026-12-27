"""Changes to some settings of a cell style, keeping the others."""

from __future__ import annotations

import copy
import inspect
from collections.abc import Mapping
from typing import (
    Any,
    ClassVar,
    Final,
)

from openpyxl.descriptors import Alias
from openpyxl.styles import (
    Alignment,
    Border,
    Font,
    GradientFill,
    PatternFill,
    Protection,
    Side,
)


# The settings of a Border that each hold a Side.
_BORDER_SIDES: Final[frozenset[str]] = frozenset(
    {
        "left",
        "right",
        "top",
        "bottom",
        "diagonal",
        "start",
        "end",
        "vertical",
        "horizontal",
    }
)

# openpyxl constructors accept these names but ignore their values.
_IGNORED_SETTINGS: Final[frozenset[str]] = frozenset(
    {"diagonal_direction", "mergeCell"}
)


def _settings(kind: type) -> set[str]:
    """Return the names of the settings of a style class."""
    # The constructor lists every setting and every alias of one.
    names = set(inspect.signature(kind.__init__).parameters)
    return names - _IGNORED_SETTINGS - {"self"}


def _changed_style(
    style: Any,  # noqa: ANN401
    changes: Mapping[str, object],
) -> Any:  # noqa: ANN401
    """Return a copy of a style object with some settings replaced."""
    # A style read from a cell is a proxy, and copying it gives the
    # real object.
    result = copy.copy(style)
    kind = type(result)
    accepted = _settings(kind)
    used: dict[str, str] = {}

    for name, value in changes.items():
        # setattr would silently accept a misspelled name.
        if name not in accepted:
            raise TypeError(f"{kind.__name__} has no setting {name!r}")
        descriptor = inspect.getattr_static(kind, name, None)
        real = descriptor.alias if isinstance(descriptor, Alias) else name
        if real in used:
            raise TypeError(
                f"{used[real]!r} and {name!r} are the same setting"
            )
        used[real] = name

        try:
            if (
                isinstance(result, Border)
                and real in _BORDER_SIDES
                and isinstance(value, Mapping)
            ):
                side = getattr(result, real)
                value = _changed_style(Side() if side is None else side, value)
            setattr(result, name, copy.copy(value))
        except (TypeError, ValueError) as error:
            error.add_note(f"while changing {name!r} of {kind.__name__}")
            raise
    return result


class StylePatch:
    """
    Changes to some settings of one style of a cell.

    This is the base class of ``FontPatch``, ``FillPatch``,
    ``BorderPatch``, ``AlignmentPatch``, and ``ProtectionPatch``. Give
    one to a ``CellData`` in place of the style object, and ``write``
    changes only the settings of the patch::

        CellData(value=5, font=FontPatch(bold=True))

    The other settings come from the style that the cell already has.
    ``Orm.write`` uses its default style for a cell that has none.

    The names and values are checked when the patch is created. A patch
    cannot be changed afterwards.
    """

    __slots__ = ("_changes",)

    # The style classes that this kind of patch can change.
    _KINDS: ClassVar[tuple[type, ...]] = ()

    _changes: dict[str, object]

    def __init__(self, **changes: object) -> None:
        """
        Initialize a patch.

        Args:
            **changes: Settings of the openpyxl style class.

        Raises:
            TypeError: If the class is ``StylePatch`` itself, if a
                name is not a setting of the style, if two names mean
                the same setting, or if a value has an unsupported
                type.
            ValueError: If a value is not allowed.
        """
        if not self._KINDS:
            raise TypeError("use a subclass of StylePatch, such as FontPatch")
        # Some mappings, such as a mappingproxy, cannot be copied, so
        # the dict of a border side is made into a plain one first.
        self._changes = copy.deepcopy(
            {
                name: dict(value) if isinstance(value, Mapping) else value
                for name, value in changes.items()
            }
        )
        # Trying the changes on a blank style checks them now. A kind
        # that has every name is preferred, so that the error is about
        # the right one.
        kind = next(
            (k for k in self._KINDS if changes.keys() <= _settings(k)),
            self._KINDS[0],
        )
        _changed_style(kind(), self._changes)

    def __repr__(self) -> str:
        """Return a representation such as ``FontPatch(bold=True)``."""
        arguments = ", ".join(
            f"{name}={value!r}" for name, value in self._changes.items()
        )
        return f"{type(self).__name__}({arguments})"

    def __copy__(self) -> StylePatch:
        """Return itself, because a patch never changes."""
        return self

    def apply(self, style: object) -> Any:  # noqa: ANN401
        """
        Return a copy of a style with the changes of this patch.

        Args:
            style: The style to start from. It is not modified.

        Returns:
            The new style object.

        Raises:
            TypeError: If the patch cannot change this kind of style,
                such as a ``degree`` for a ``PatternFill``.
        """
        result = copy.copy(style)
        if not isinstance(result, self._KINDS):
            raise TypeError(
                f"{type(self).__name__} cannot change a "
                f"{type(result).__name__}"
            )
        return _changed_style(result, self._changes)


class FontPatch(StylePatch):
    """Changes to a ``Font``, such as ``FontPatch(bold=True)``."""

    __slots__ = ()
    _KINDS = (Font,)


class FillPatch(StylePatch):
    """
    Changes to a ``PatternFill`` or a ``GradientFill``.

    A color of a pattern fill is only visible if ``fill_type`` is set.
    To replace one kind of fill with the other, use the fill object.
    """

    __slots__ = ()
    _KINDS = (PatternFill, GradientFill)


class BorderPatch(StylePatch):
    """
    Changes to a ``Border``.

    A side, such as ``bottom``, can be given as a ``dict`` of ``Side``
    settings, which keeps the other settings of that side. A ``Side``
    or ``None`` replaces the whole side.
    """

    __slots__ = ()
    _KINDS = (Border,)


class AlignmentPatch(StylePatch):
    """Changes to an ``Alignment``."""

    __slots__ = ()
    _KINDS = (Alignment,)


class ProtectionPatch(StylePatch):
    """Changes to a ``Protection``."""

    __slots__ = ()
    _KINDS = (Protection,)
