# excelio
Excel IO

## Requirements

- Python 3.13 or later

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

The dependencies must already be installed.

```python
import sys
sys.path.append("/path/to/excelio")  # project root

import excelio
```
