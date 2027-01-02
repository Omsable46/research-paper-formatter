"""Central runtime paths for development and packaged desktop modes."""

import os
from pathlib import Path

PROJECT_ROOT = Path(__file__).resolve().parents[3]


def data_root() -> Path:
    configured = os.environ.get("RPF_DATA_DIR")
    root = Path(configured).expanduser().resolve() if configured else PROJECT_ROOT / "storage"
    root.mkdir(parents=True, exist_ok=True)
    return root


def data_path(*parts: str) -> Path:
    path = data_root().joinpath(*parts)
    path.parent.mkdir(parents=True, exist_ok=True)
    return path


def data_directory(*parts: str) -> Path:
    path = data_root().joinpath(*parts)
    path.mkdir(parents=True, exist_ok=True)
    return path

