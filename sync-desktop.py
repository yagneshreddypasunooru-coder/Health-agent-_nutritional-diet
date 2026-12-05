#!/usr/bin/env python3
"""Copy saved app and project material changes to the local Desktop bundle."""

from os import walk
from pathlib import Path
from shutil import copy2
from tempfile import NamedTemporaryFile


SOURCE = Path(__file__).resolve().parent
DESKTOP_PROJECT = Path.home() / "Health Agent Desktop Bundle"
SOURCE_EXTENSIONS = {".py", ".js", ".mjs", ".cjs", ".ts", ".tsx", ".jsx", ".css", ".html", ".mp4"}
PROJECT_FILES = {"requirements.txt", "requirements-ai.txt", "pyproject.toml", "package.json"}
EXCLUDED_DIRECTORIES = {"project-materials", "node_modules", "__pycache__", "venv"}
MATERIAL_EXTENSIONS = {".docx", ".html", ".md", ".txt", ".pdf", ".png", ".jpg", ".jpeg", ".webp"}


def copy_if_updated(source: Path, destination: Path) -> None:
    source_stat = source.stat()
    try:
        current = destination.stat()
    except FileNotFoundError:
        current = None
    if current and current.st_mtime_ns >= source_stat.st_mtime_ns:
        return
    destination.parent.mkdir(parents=True, exist_ok=True)
    with NamedTemporaryFile(dir=destination.parent, delete=False) as temporary:
        pending = Path(temporary.name)
    try:
        copy2(source, pending)
        pending.replace(destination)
        print(f"Updated {destination.relative_to(DESKTOP_PROJECT)}", flush=True)
    finally:
        pending.unlink(missing_ok=True)


def main() -> None:
    for directory, folders, files in walk(SOURCE):
        folders[:] = [
            name for name in folders
            if not name.startswith(".") and name not in EXCLUDED_DIRECTORIES
        ]
        for name in files:
            source = Path(directory) / name
            if name.startswith(".") or source.is_symlink() or source == Path(__file__).resolve():
                continue
            if source.suffix.lower() in SOURCE_EXTENSIONS or name in PROJECT_FILES:
                copy_if_updated(source, DESKTOP_PROJECT / "app" / source.relative_to(SOURCE))
    materials = SOURCE / "project-materials"
    for source in materials.rglob("*"):
        relative = source.relative_to(materials)
        if (
            source.is_file()
            and not source.is_symlink()
            and source.suffix.lower() in MATERIAL_EXTENSIONS
            and all(not part.startswith((".", "~$")) for part in relative.parts)
        ):
            copy_if_updated(source, DESKTOP_PROJECT / relative)


if __name__ == "__main__":
    main()
