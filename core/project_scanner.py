from __future__ import annotations

import os
from pathlib import Path

EXCEL_EXTENSIONS = {".xlsx", ".xlsm"}
WORD_EXTENSIONS = {".docx"}

SKIP_DIRS = {
    ".git",
    "__pycache__",
    ".pytest_cache",
    ".mypy_cache",
    ".venv",
    "venv",
    "env",
    "node_modules",
    "backup",
    "backups",
    "archive",
    "old",
    "temp",
    "tmp",
}

# Keep only the last project. Changes below an existing Sales/Suppliers directory
# do not update the root timestamp, so validate every directory we traversed.
_scan_cache = None


def _stamp(path: Path) -> int | None:
    try:
        return path.stat().st_mtime_ns
    except OSError:
        return None


def clear_scan_cache() -> None:
    global _scan_cache
    _scan_cache = None


def scan_project_files(project_dir: Path, *, use_cache: bool = True) -> dict[str, list[Path]]:
    project_dir = Path(project_dir)
    if not project_dir.exists():
        return {"excel": [], "word": [], "pdf_dirs": []}

    global _scan_cache
    root = project_dir.resolve()
    cached = _scan_cache
    if use_cache and cached and cached[0] == root:
        _, stamps, saved = cached
        if all(_stamp(folder) == stamp for folder, stamp in stamps.items()):
            return {key: list(value) for key, value in saved.items()}

    stamps = {}
    excel: list[Path] = []
    word: list[Path] = []
    pdf_dirs: set[Path] = set()

    for root, dirs, files in os.walk(project_dir):
        dirs[:] = [
            d for d in dirs
            if d not in SKIP_DIRS and not d.startswith(".")
        ]
        root_path = Path(root)
        stamps[root_path] = _stamp(root_path)
        for filename in files:
            if filename.startswith((".", "~$")):
                continue
            path = root_path / filename
            suffix = path.suffix.lower()
            if suffix in EXCEL_EXTENSIONS:
                excel.append(path)
            elif suffix in WORD_EXTENSIONS:
                word.append(path)
            elif suffix == ".pdf":
                pdf_dirs.add(path.parent)

    result = {
        "excel": sorted(excel, key=lambda p: p.name.lower()),
        "word": sorted(word, key=lambda p: p.name.lower()),
        "pdf_dirs": sorted(pdf_dirs, key=lambda p: str(p).lower()),
    }
    _scan_cache = (project_dir.resolve(), stamps, {key: list(value) for key, value in result.items()})
    return result
