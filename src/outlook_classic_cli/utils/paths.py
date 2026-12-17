"""Path validation for attachment / output-dir parameters."""

from __future__ import annotations

from pathlib import Path

from outlook_classic_cli.errors import OutlookError


def validate_attachment_path(raw_path: str) -> str:
    """Validate that ``raw_path`` points to an existing file.

    Accepts absolute or relative paths (relative paths are resolved
    against the current working directory). Returns the normalized
    absolute path. Raises :class:`OutlookError` on rejection.
    """
    if not raw_path:
        raise OutlookError("Attachment path is empty.")
    path = Path(raw_path).expanduser().resolve()
    if not path.is_file():
        raise OutlookError(
            f"Attachment not found: '{raw_path}'. Provide a path to a file that "
            "exists on this machine."
        )
    return str(path)


def validate_output_dir(raw_path: str) -> str:
    """Validate (and create) an output directory.

    Accepts absolute or relative paths (relative paths are resolved
    against the current working directory).
    """
    if not raw_path:
        raise OutlookError("Output directory path is empty.")
    path = Path(raw_path).expanduser().resolve()
    path.mkdir(parents=True, exist_ok=True)
    return str(path)
