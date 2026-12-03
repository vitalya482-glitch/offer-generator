from __future__ import annotations

import json
from pathlib import Path

from openpyxl import load_workbook

from core.runtime_paths import app_root, ensure_editable_config

ROOT_DIR = app_root()
CONFIG_DIR = ensure_editable_config((
    "stulz_options.json",
    "stulz_winplan.json",
    "managers.json",
    "signers.json",
))
STULZ_OPTIONS_PATH = CONFIG_DIR / "stulz_options.json"
STULZ_WINPLAN_PATH = CONFIG_DIR / "stulz_winplan.json"
STULZ_MISSING_OPTIONS_PATH = CONFIG_DIR / "stulz_missing_options.json"

def load_json_table(path: Path, default: list[dict[str, str]] | None = None) -> list[dict[str, str]]:
    if not path.exists():
        return list(default or [])
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
    except Exception:
        return list(default or [])
    if not isinstance(data, list):
        return list(default or [])
    return [row for row in data if isinstance(row, dict)]


def save_json_table(path: Path, rows: list[dict[str, str]]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(rows, ensure_ascii=False, indent=2), encoding="utf-8")


def load_stulz_options() -> list[dict[str, str]]:
    return load_json_table(STULZ_OPTIONS_PATH)


def save_stulz_options(rows: list[dict[str, str]]) -> None:
    save_json_table(STULZ_OPTIONS_PATH, rows)


def load_stulz_winplan() -> list[dict[str, str]]:
    return load_json_table(STULZ_WINPLAN_PATH)


def save_stulz_winplan(rows: list[dict[str, str]]) -> None:
    save_json_table(STULZ_WINPLAN_PATH, rows)


def load_missing_options() -> list[dict[str, str]]:
    return load_json_table(STULZ_MISSING_OPTIONS_PATH)


def save_missing_options(rows: list[dict[str, str]]) -> None:
    save_json_table(STULZ_MISSING_OPTIONS_PATH, rows)


def read_xlsm_sheet(path: Path, sheet_name: str) -> list[list[str]]:
    book = load_workbook(path, read_only=True, data_only=True, keep_links=False)
    try:
        if sheet_name not in book.sheetnames:
            raise ValueError(f"В книге нет листа «{sheet_name}».")
        rows = []
        for cells in book[sheet_name].values:
            row = [str(value).strip() if value is not None else "" for value in cells]
            if any(row):
                rows.append(row)
        return rows
    finally:
        book.close()


def import_options_from_xlsm(path: Path) -> list[dict[str, str]]:
    rows: list[dict[str, str]] = []
    for row in read_xlsm_sheet(path, "Options"):
        if len(row) >= 3 and row[0].strip() and row[1].strip():
            rows.append({
                "code": row[0].strip(),
                "source_name": row[1].strip(),
                "ru_description": row[2].strip(),
            })
    return rows


def import_winplan_from_xlsm(path: Path) -> list[dict[str, str]]:
    rows: list[dict[str, str]] = []
    for row in read_xlsm_sheet(path, "WinPlan"):
        if len(row) >= 2 and (row[0].strip() or row[1].strip()):
            rows.append({
                "source_name": row[0].strip(),
                "ru_name": row[1].strip(),
                "section": row[2].strip() if len(row) > 2 else "",
                "unit": row[3].strip() if len(row) > 3 else "",
            })
    return rows
