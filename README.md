# excelio

Write data into the cells of an Excel (`.xlsx`) template, at the positions given by a JSON mapping, while keeping the styles of the template.

## Requirements

- Python 3.13 or later
- openpyxl 3.1 or later, below 4 (installed automatically by pip)

## Installation

With pip and git:

```bash
python -m pip install "git+https://github.com/lukecnchen/excelio.git@v0.1.0"
```

For a machine without internet access, see [Offline installation](#offline-installation).

## Usage

`OrmBook` loads an `.xlsx` template and a mapping that tells where each value goes.

`mapping.json`:

```json
{
    "orms": [
        {
            "name": "maintenance_log",
            "worksheet_name": "Maintenance Log",
            "step": "row=1",
            "tree": {
                "date": "A2",
                "description": "col=1",
                "cost": "col=1"
            }
        }
    ]
}
```

Python:

```python
import excelio

book = excelio.OrmBook("template.xlsx", "mapping.json")
log = book.orm("maintenance_log")

records = [
    {"date": "2026-01-15", "description": "Replaced bearing", "cost": 2500},
    {"date": "2026-03-08", "description": "Replaced seal ring", "cost": 600},
]
for record in records:
    log.write(record)
    log.next()

book.save("output.xlsx")
```

### Mapping

Every entry of `orms` needs these keys:

| Key | Meaning |
|---|---|
| `name` | The name passed to `book.orm()`. It must be unique. |
| `worksheet_name` | The title of a worksheet in the template. |
| `step` | How far `next()` and `prev()` move, such as `"row=1"`. Use `null` for no movement. |
| `tree` | The position of every value. It may be nested. |

A position in `tree` is either a cell such as `"A2"`, or a movement from the position before it such as `"col=1"` or `"row=1,col=-2"`. The first position must be a cell. Positions are resolved in the order in which they are written.

A `dict` with the same content can be passed instead of a file path.

### Writing

- The data passed to `write()` has the same nesting as `tree`. Keys that are left out get no value, and `None` empties a cell.
- The styles of the cells where an `Orm` starts, such as fonts and borders, are also applied to the cells written after moving, unless those cells already have their own.
- Use `excelio.CellData` to set a style together with a value, for example `excelio.CellData(value=63, font=Font(bold=True))`, where `Font` comes from `openpyxl.styles`.
- Each call of `book.orm()` returns a new `Orm` at the starting position.

### Moving an `Orm`

| Method | What it does |
|---|---|
| `next(n=1)` | Move forward by `step`, `n` times. |
| `prev(n=1)` | Move back by `step`, `n` times. |
| `move(offset)` | Move by any `excelio.Offset`, such as `excelio.Offset(row=6)`. |
| `copy()` | Return an `Orm` at the same position that moves on its own. |
| `check_write(data)` | Raise the error that `write(data)` would raise, without writing. |

A move that would leave the worksheet raises `ValueError`, and nothing moves.

### Text that starts with `=`

A string that starts with `=` is stored as a formula, which Excel runs when the file is opened. Be careful with data that comes from other people. To keep such a string as text, change the type of the cell after writing it:

```python
import excelio

book = excelio.OrmBook("template.xlsx", "mapping.json")
log = book.orm("maintenance_log")

log.write({"description": "=1+1"})
cell = log.sheet[log.tree["description"].coordinate]
cell.data_type = "s"

book.save("output.xlsx")
```

### Changing part of a style

A style object such as `Font` replaces the whole style of a cell, so the settings it does not give are lost. A patch changes only the settings you name and keeps the others.

```python
import excelio

book = excelio.OrmBook("template.xlsx", "mapping.json")
log = book.orm("maintenance_log")

red_bold = excelio.FontPatch(color="00FF0000", bold=True)
log.write(
    {
        "date": "2026-05-20",
        "description": "Replaced motor",
        "cost": excelio.CellData(value=18000, font=red_bold),
    }
)

book.save("output.xlsx")
```

| Patch | `CellData` attribute | Settings of the openpyxl class |
|---|---|---|
| `FontPatch` | `font` | `Font` |
| `FillPatch` | `fill` | `PatternFill` or `GradientFill` |
| `BorderPatch` | `border` | `Border` |
| `AlignmentPatch` | `alignment` | `Alignment` |
| `ProtectionPatch` | `protection` | `Protection` |

- A patch starts from the style that the cell already has. `Orm.write()` uses the style of the starting cell for a cell that has none.
- A side of a border can be a `dict`, which keeps the other settings of that side: `excelio.BorderPatch(bottom={"style": "thin"})`.
- A color of a fill is only visible with a fill type: `excelio.FillPatch(fill_type="solid", fgColor="00FFFF00")`.
- A misspelled name or a value that is not allowed raises an error when the patch is created.
- A number format is a plain string, so there is no patch for it.

### Limitations

- Only `.xlsx` files are loaded and saved, and `save()` cannot overwrite the template.
- The workbook is processed by openpyxl, so content that openpyxl does not support is lost. Images are lost unless Pillow is installed.
- Reading values from a workbook is not supported yet.

## Examples

[examples/equipment_inspection_record](examples/equipment_inspection_record) fills an equipment inspection template from JSON data. Run it in the project root:

```bash
python examples/equipment_inspection_record/equipment_inspection_record.py
```

## Build the wheel

Run these commands in the project root. An internet connection may be required.

With uv:

```bash
uv build --wheel
```

Without uv:

```bash
python -m pip install build
python -m build --wheel
```

The wheel is created in `dist/`.

## Offline installation

On a machine with internet access, run this in the project root to collect excelio and its dependencies:

```bash
python -m pip wheel . -w dist/wheelhouse/
```

This requires pip. If you use uv, create the virtual environment with `uv venv --seed` to include it.
Delete `dist/wheelhouse/` first if it already exists, to avoid mixing in old versions.

Copy the `wheelhouse` folder to the offline machine. From the folder that contains it, run:

```bash
python -m pip install --no-index --find-links wheelhouse/ excelio
```

## Use without installing

The dependency must already be installed:

```bash
python -m pip install "openpyxl>=3.1,<4"
```

Then add the project root to the path:

```python
import sys

sys.path.append("/path/to/excelio")  # project root

import excelio
```

## License

MIT. See [LICENSE](LICENSE).
