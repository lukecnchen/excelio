"""Write equipment-inspection data into an Excel workbook."""

from __future__ import annotations

import json
import pathlib
import sys
from typing import (
    Any,
    Final,
)

sys.path.append(str(pathlib.Path(__file__).resolve().parents[2]))
from excelio import (  # noqa: I001
    CellData,
    FontPatch,
    Orm,
    OrmBook,
)


HERE: Final[pathlib.Path] = pathlib.Path(__file__).resolve().parent


def load_json(path: pathlib.Path) -> Any:  # noqa: ANN401
    """Read a JSON file and return its content."""
    with open(path, encoding="utf-8") as file:
        return json.load(file)


def write_basic_info(orm: Orm, records: list[dict[str, Any]]) -> None:
    """Write the single basic-info record."""
    orm.write(records[0])


def write_maintenance_log(orm: Orm, records: list[dict[str, Any]]) -> None:
    """Write one maintenance record per row."""
    for record in records:
        orm.write(record)
        orm.next()


def highlight_out_of_range(
    record: dict[str, Any],
    limits: dict[str, dict[str, Any]],
) -> dict[str, Any]:
    """Return the record with out-of-range values in bold red."""
    result = dict(record)
    red_bold = FontPatch(color="00FF0000", bold=True)
    for name, limit in limits.items():
        value = record[name]
        if not limit["lower_limit"] <= value <= limit["upper_limit"]:
            result[name] = CellData(value=value, font=red_bold)
    return result


def write_periodic_measurements(
    header_orm: Orm,
    data_orm: Orm,
    header: dict[str, Any],
    records: list[dict[str, Any]],
) -> None:
    """
    Write one table per year: its header, then the monthly records.

    The records must be sorted by month. Each record goes into the
    column of its month, so a year may start late or skip months.
    """
    current_year = None
    for record in records:
        year, month = (int(part) for part in record["month"].split("-"))
        if year != current_year:
            if current_year is not None:
                header_orm.next()
                data_orm.move(header_orm.step)
            current_year = year
            header_orm.write({**header, "year": year})

        month_orm = data_orm.copy()
        month_orm.next(month - 1)
        month_orm.write(highlight_out_of_range(record, header["items"]))


def main() -> None:
    """Write every data file into the template."""
    book = OrmBook(
        HERE / "equipment_inspection_record.xlsx",
        HERE / "equipment_inspection_record.json",
    )
    data_dir = HERE / "data"

    write_basic_info(
        book.orm("basic_info"),
        load_json(data_dir / "basic_info.json"),
    )
    write_maintenance_log(
        book.orm("maintenance_log"),
        load_json(data_dir / "maintenance_log.json"),
    )
    write_periodic_measurements(
        book.orm("periodic_measurement_headers"),
        book.orm("periodic_measurement_data"),
        load_json(data_dir / "periodic_measurement_headers.json")[0],
        load_json(data_dir / "periodic_measurement_data.json"),
    )

    book.save(HERE / "equipment_inspection_record_output.xlsx")


if __name__ == "__main__":
    main()
