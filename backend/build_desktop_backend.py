"""Build the Windows x64 PyInstaller backend sidecar for Tauri."""

from __future__ import annotations

import os
import shutil
import subprocess
import sys
from pathlib import Path


BACKEND_DIR = Path(__file__).resolve().parent
PROJECT_DIR = BACKEND_DIR.parent
BUILD_DIR = BACKEND_DIR / ".desktop-build"
TAURI_BINARIES = PROJECT_DIR / "frontend" / "src-tauri" / "binaries"
TARGET_TRIPLE = "x86_64-pc-windows-msvc"


def main() -> None:
    if os.name != "nt":
        raise SystemExit("The Windows sidecar must be built on a Windows runner.")

    pyinstaller = shutil.which("pyinstaller")
    if not pyinstaller:
        raise SystemExit("PyInstaller is missing; install backend/requirements-packaging.txt first.")

    BUILD_DIR.mkdir(parents=True, exist_ok=True)
    TAURI_BINARIES.mkdir(parents=True, exist_ok=True)
    target = TAURI_BINARIES / f"rpf-backend-{TARGET_TRIPLE}.exe"
    if target.exists():
        raise SystemExit(f"Refusing to overwrite an existing sidecar: {target}")

    command = [
        pyinstaller,
        "--noconfirm",
        "--onefile",
        "--noconsole",
        "--name",
        "rpf-backend",
        "--distpath",
        str(BUILD_DIR / "dist"),
        "--workpath",
        str(BUILD_DIR / "work"),
        "--specpath",
        str(BUILD_DIR),
        "--collect-all",
        "fastapi",
        "--collect-all",
        "uvicorn",
        "--collect-all",
        "docx",
        "--collect-all",
        "lxml",
        "--collect-all",
        "fitz",
        "--hidden-import",
        "multipart",
        str(BACKEND_DIR / "desktop_entry.py"),
    ]
    subprocess.run(command, cwd=BACKEND_DIR, check=True)
    built = BUILD_DIR / "dist" / "rpf-backend.exe"
    if not built.is_file():
        raise SystemExit(f"PyInstaller did not create the expected sidecar: {built}")
    shutil.copy2(built, target)
    print(f"Built Tauri sidecar: {target}")


if __name__ == "__main__":
    main()
