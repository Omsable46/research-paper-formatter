import os
import shutil
from pathlib import Path


def get_libreoffice_executable():
    """
    Locate LibreOffice on Windows or Linux.
    Returns the executable path.
    """

    configured = os.environ.get("RPF_LIBREOFFICE_PATH")
    if configured:
        candidate = Path(configured)
        if candidate.is_file():
            return str(candidate)

    # Check PATH first.
    for executable in ("soffice", "libreoffice", "soffice.exe"):
        found = shutil.which(executable)

        if found:
            return found

    # Check common Windows installation locations.
    if os.name == "nt":
        program_dirs = [
            os.environ.get("PROGRAMFILES"),
            os.environ.get("PROGRAMFILES(X86)"),
        ]

        for directory in program_dirs:
            if not directory:
                continue

            candidate = (
                Path(directory)
                / "LibreOffice"
                / "program"
                / "soffice.exe"
            )

            if candidate.is_file():
                return str(candidate)

    raise FileNotFoundError(
        "LibreOffice was not found. "
        "Please install LibreOffice before generating PDF previews."
    )
