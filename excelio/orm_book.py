"""A workbook together with the named Orms of a mapping."""

from __future__ import annotations

import json
import os
import zipfile
from collections.abc import Mapping
from pathlib import Path
from typing import Final
from xml.etree.ElementTree import ParseError

import openpyxl
from openpyxl.workbook import Workbook

from .orm import Orm


# The keys that every entry of "orms" must have.
_ENTRY_KEYS: Final[tuple[str, ...]] = (
    "name",
    "worksheet_name",
    "step",
    "tree",
)


def _reject_duplicates(
    pairs: list[tuple[str, object]],
) -> dict[str, object]:
    """Build a JSON object, refusing a key that appears twice."""
    result: dict[str, object] = {}
    for key, value in pairs:
        # json would silently keep only the last value.
        if key in result:
            raise ValueError(f"the key {key!r} appears twice in the JSON")
        result[key] = value
    return result


class OrmBook:
    """
    A workbook together with the named ``Orm`` objects of a mapping.

    The mapping is a JSON file, or the equivalent ``dict``, such as::

        {
            "orms": [
                {
                    "name": "log",
                    "worksheet_name": "Sheet",
                    "step": "row=1",
                    "tree": {"date": "A2", "cost": "col=1"}
                }
            ]
        }

    A JSON file must not repeat a key within one object.

    Every entry needs all four keys. ``tree`` and ``step`` are those of
    ``Orm``, and ``step`` may be ``null``. Other keys are ignored.

    Every ``Orm`` is created together with the ``OrmBook``, so mistakes
    in the mapping are reported at once, and default styles are read
    before anything is written.

    The workbook is read by openpyxl, so content that openpyxl does not
    support is lost when it is saved. Images are lost unless Pillow is
    installed.

    Examples:
        >>> book = OrmBook("in.xlsx", "map.json")  # doctest: +SKIP
        >>> orm = book.orm("log")  # doctest: +SKIP
        >>> orm.write({"cost": 5})  # doctest: +SKIP
        >>> book.save("output.xlsx")  # doctest: +SKIP
    """

    __slots__ = ("_orms", "_path", "_workbook")

    _path: Path
    _workbook: Workbook
    _orms: dict[str, Orm]

    def __init__(
        self,
        path: str | os.PathLike[str],
        mapping: str | os.PathLike[str] | Mapping[str, object],
    ) -> None:
        """
        Load a workbook and create the Orms of a mapping.

        Args:
            path: The ``.xlsx`` file to load. Other file types are
                not accepted.
            mapping: The path of a JSON file in UTF-8, or a ``dict``
                with the same content.

        Raises:
            OSError: If a file cannot be read.
            TypeError: If a part of the mapping has the wrong type.
            ValueError: If ``path`` does not end in ``.xlsx``, if the
                file is damaged, if the JSON is invalid or repeats a
                key, if a mapping key
                is missing, if a name is used twice, if a worksheet
                does not exist, or for the reasons given by ``Orm``.
        """
        # Resolved now, so a later change of directory has no effect.
        self._path = Path(path).resolve()
        # Checked first: swapped arguments would give an unclear error.
        self._require_xlsx(self._path)
        entries = self._read_entries(mapping)
        self._workbook = self._load(self._path)
        self._orms = {}
        for index, entry in enumerate(entries):
            self._add(index, entry)

    def orm(self, name: str) -> Orm:
        """
        Return the ``Orm`` of a name, at its starting position.

        Args:
            name: The ``name`` of an entry of the mapping.

        Returns:
            A new copy on every call. Moving it does not affect the
            ``OrmBook``, but writing into it changes the workbook.

        Raises:
            TypeError: If ``name`` is not a str.
            KeyError: If the mapping has no such name.
        """
        if not isinstance(name, str):
            raise TypeError(f"name must be a str, not {type(name).__name__}")
        if name not in self._orms:
            raise KeyError(f"the mapping has no orm named {name!r}")
        return self._orms[name].copy()

    def save(self, path: str | os.PathLike[str]) -> None:
        """
        Save the workbook, replacing any ``.xlsx`` file at the path.

        Args:
            path: Where to save.

        Raises:
            ValueError: If ``path`` does not end in ``.xlsx``, or if
                it is the file that was loaded.
            OSError: If the file cannot be written.
        """
        target = Path(path).resolve()
        # This also keeps a JSON mapping file from being replaced.
        self._require_xlsx(target)
        # samefile also catches links and other spellings of the path.
        if target == self._path or (
            target.exists()
            and self._path.exists()
            and target.samefile(self._path)
        ):
            raise ValueError(f"cannot overwrite the loaded file: {target}")
        self._workbook.save(target)

    @staticmethod
    def _require_xlsx(path: Path) -> None:
        """Raise ValueError unless the path ends in ``.xlsx``."""
        if path.suffix.lower() != ".xlsx":
            raise ValueError(f"path must be an .xlsx file: {path}")

    @staticmethod
    def _load(path: Path) -> Workbook:
        """Load a workbook, reporting a damaged file as ValueError."""
        try:
            return openpyxl.load_workbook(path, rich_text=True)
        # Not a zip file, a part is missing, or the XML is broken.
        except (zipfile.BadZipFile, KeyError, ParseError) as error:
            raise ValueError(f"cannot read the workbook: {path}") from error

    @staticmethod
    def _read_entries(mapping: object) -> list[object]:
        """Return the list under ``orms`` of a mapping or JSON file."""
        if isinstance(mapping, (str, os.PathLike)):
            # utf-8-sig also reads files that start with a BOM.
            with open(mapping, encoding="utf-8-sig") as file:
                mapping = json.load(file, object_pairs_hook=_reject_duplicates)
        if not isinstance(mapping, Mapping):
            raise TypeError(
                f"the mapping must be a dict, not {type(mapping).__name__}"
            )
        if "orms" not in mapping:
            raise ValueError("the mapping has no 'orms' key")
        entries = mapping["orms"]
        if not isinstance(entries, list):
            raise TypeError(
                f"'orms' must be a list, not {type(entries).__name__}"
            )
        return entries

    def _add(self, index: int, entry: object) -> None:
        """Check one entry and create its ``Orm``."""
        where = f"orms[{index}]"
        if not isinstance(entry, Mapping):
            raise TypeError(
                f"{where} must be a dict, not {type(entry).__name__}"
            )
        for key in _ENTRY_KEYS:
            if key not in entry:
                raise ValueError(f"{where} has no {key!r} key")

        for key in ("name", "worksheet_name"):
            if not isinstance(entry[key], str):
                raise TypeError(
                    f"{where}: {key!r} must be a str, "
                    f"not {type(entry[key]).__name__}"
                )
        name = entry["name"]
        title = entry["worksheet_name"]
        if name in self._orms:
            raise ValueError(f"{where}: the name {name!r} is used twice")
        if title not in self._workbook.sheetnames:
            raise ValueError(f"{where}: there is no worksheet {title!r}")

        try:
            self._orms[name] = Orm(
                entry["tree"],
                sheet=self._workbook[title],
                step=entry["step"],
            )
        except (TypeError, ValueError) as error:
            error.add_note(f"while creating the orm {name!r}")
            raise
