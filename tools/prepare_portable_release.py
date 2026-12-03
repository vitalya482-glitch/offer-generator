from __future__ import annotations

import argparse
import datetime as dt
import json
import os
import tempfile
import os
import shutil
import sys
from pathlib import Path


ROOT_DIR = Path(__file__).resolve().parents[1]
if str(ROOT_DIR) not in sys.path:
    sys.path.insert(0, str(ROOT_DIR))

from tools.update_layout_policy import (  # noqa: E402
    APP_CONFIG_DIR,
    APP_OPTIONAL_ROOT_DIRS,
    APP_ROOT_FILES,
    APP_SOURCE_MODULE_DIRS,
    EXCLUDED_DIR_NAMES,
    EXCLUDED_SUFFIXES,
    RELEASE_LAYOUT_NAME,
    RELEASE_LAYOUT_NOTE,
    validate_update_layout_policy,
)


DEFAULT_DIST_DIR = ROOT_DIR / "dist" / "SAM-Offer-Generator"


def ignore_patterns(directory: str, names: list[str]) -> set[str]:
    ignored: set[str] = set()
    for name in names:
        path = Path(directory) / name
        if name in EXCLUDED_DIR_NAMES:
            ignored.add(name)
        elif path.is_file() and path.suffix.lower() in EXCLUDED_SUFFIXES:
            ignored.add(name)
    return ignored


def copy_file_if_exists(relative_path: str, target_dir: Path) -> None:
    source = ROOT_DIR / relative_path
    if source.exists() and source.is_file():
        shutil.copy2(source, target_dir / source.name)


def copy_tree_if_exists(relative_path: str, target: Path) -> None:
    source = ROOT_DIR / relative_path
    if source.exists() and source.is_dir():
        if target.exists():
            shutil.rmtree(target)
        shutil.copytree(source, target, ignore=ignore_patterns)


def seed_config(dist_dir: Path) -> None:
    target = dist_dir / APP_CONFIG_DIR
    target.mkdir(exist_ok=True)
    for source in (ROOT_DIR / APP_CONFIG_DIR).iterdir():
        if not source.is_file() or source.name == "stulz_missing_options.json":
            continue
        destination = target / source.name
        if source.suffix == ".json" and destination.exists():
            continue
        shutil.copy2(source, destination)


def install_local_portable(stage: Path) -> None:
    root = ROOT_DIR.resolve()
    live = root / "dist" / "SAM-Offer-Generator"
    backups = root / "build" / "portable-backups"
    expected = root / "build" / "portable-stage" / live.name
    if stage.resolve() != expected or live.resolve() != live or backups.resolve() != backups:
        raise ValueError("Некорректный каталог локальной сборки.")
    if not (stage / "SAM-Offer-Generator.exe").is_file():
        raise FileNotFoundError("В подготовленной сборке отсутствует EXE.")
    live.parent.mkdir(exist_ok=True)
    backup = None
    if live.exists():
        # The distributable ZIP has already been made from factory settings.
        for directory in ("config", "templates", "prices"):
            old = live / directory
            for source in old.rglob("*"):
                if not source.is_file() or not source.resolve().is_relative_to(live):
                    continue
                destination = stage / source.relative_to(live)
                preserve = directory == "config" and source.suffix.lower() == ".json"
                if preserve or (not destination.exists() and directory != "config"):
                    destination.parent.mkdir(parents=True, exist_ok=True)
                    shutil.copy2(source, destination)
        backups.mkdir(parents=True, exist_ok=True)
        backup = Path(tempfile.mkdtemp(prefix="previous-", dir=backups)) / live.name
        os.rename(live, backup)
    try:
        os.rename(stage, live)
    except OSError:
        if backup is not None:
            os.rename(backup, live)
        raise
    if backup is not None:
        print(f"Previous portable installation: {backup}")


def write_release_readme(dist_dir: Path) -> None:
    app_dirs = ", ".join((APP_CONFIG_DIR,) + APP_SOURCE_MODULE_DIRS + APP_OPTIONAL_ROOT_DIRS)
    text = f"""SAM Offer Generator - portable Windows release

Run / first install:
  1. Extract SAM-Offer-Generator-Runtime-Win64.zip.
  2. Extract SAM-Offer-Generator-App-No-Runtime.zip into the same folder with replacement.
  3. Start SAM-Offer-Generator.exe or run_gui.cmd.
  4. Keep _internal, config, brands, core, gui and other folders next to the EXE.

Folder layout:
  SAM-Offer-Generator.exe  - launcher
  CalcMaker.exe            - C++ calculation engine used by STULZ and Riello
  _internal/               - stable PyInstaller runtime and third-party dependencies
  brands/                  - editable brand logic, updated by the small app module
  core/                    - editable common application logic
  gui/                     - editable application pages and UI logic
  config/                  - editable JSON configuration files
  prices/                  - optional reference price files, when present
  templates/               - Excel/Word templates used by brand modules

App-No-Runtime package contains:
  {', '.join(APP_ROOT_FILES)}
  {app_dirs}

Important:
  Do not move only the EXE to another folder. This is a one-dir build, so the
  EXE depends on the files and folders shipped with it.

Release modules:
  GitHub Release publishes two ZIP files and the updater manifest:
  - SAM-Offer-Generator-Runtime-Win64.zip
  - SAM-Offer-Generator-App-No-Runtime.zip
  - offer-generator.json

Update model:
  Normal Python/UI fixes are delivered through App-No-Runtime.zip. Runtime is
  downloaded only when Python, dependencies, PyInstaller runtime layout or the
  manual runtime epoch changes.

Single source of truth:
  tools/update_layout_policy.py
"""
    (dist_dir / "README_RELEASE.txt").write_text(text, encoding="utf-8")


def write_run_cmd(dist_dir: Path) -> None:
    text = '@echo off\r\ncd /d "%~dp0"\r\nstart "" "%~dp0SAM-Offer-Generator.exe" --gui\r\n'
    (dist_dir / "run_gui.cmd").write_text(text, encoding="utf-8")


def write_release_info(dist_dir: Path) -> None:
    info = {
        "project": "SAM Offer Generator",
        "layout": RELEASE_LAYOUT_NAME,
        "generated_at_utc": dt.datetime.now(dt.timezone.utc).replace(microsecond=0).isoformat(),
        "github_ref": os.environ.get("GITHUB_REF_NAME", ""),
        "github_sha": os.environ.get("GITHUB_SHA", ""),
        "notes": RELEASE_LAYOUT_NOTE,
        "update_layout_policy": "tools/update_layout_policy.py",
    }
    (dist_dir / "release_info.json").write_text(json.dumps(info, ensure_ascii=False, indent=2), encoding="utf-8")


def main() -> int:
    parser = argparse.ArgumentParser(description="Add editable files and source modules to a PyInstaller one-dir build.")
    parser.add_argument("--dist", type=Path, default=DEFAULT_DIST_DIR)
    parser.add_argument("--install-local", action="store_true")
    args = parser.parse_args()
    if args.install_local:
        install_local_portable(args.dist)
        return 0

    validate_update_layout_policy()
    dist_dir = args.dist.resolve()
    if not dist_dir.exists():
        raise SystemExit(f"Build folder does not exist: {dist_dir}")

    for relative_path in APP_ROOT_FILES:
        copy_file_if_exists(relative_path, dist_dir)

    cpp_calc_maker = ROOT_DIR / "build" / "cpp-calc-maker" / "bin" / "CalcMaker.exe"
    if not cpp_calc_maker.is_file():
        raise SystemExit(
            "C++ CalcMaker was not built. Run scripts/build-cpp-calcmaker.ps1 first."
        )
    shutil.copy2(cpp_calc_maker, dist_dir / "CalcMaker.exe")

    seed_config(dist_dir)

    for source_dir in APP_SOURCE_MODULE_DIRS:
        copy_tree_if_exists(source_dir, dist_dir / source_dir)

    for optional_dir in APP_OPTIONAL_ROOT_DIRS:
        copy_tree_if_exists(optional_dir, dist_dir / optional_dir)

    write_release_readme(dist_dir)
    write_run_cmd(dist_dir)
    write_release_info(dist_dir)

    print(f"Prepared portable release folder: {dist_dir}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
