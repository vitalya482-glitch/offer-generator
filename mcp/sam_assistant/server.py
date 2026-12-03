from __future__ import annotations

import os
import re
import subprocess
from dataclasses import dataclass
from pathlib import Path
from typing import Any

import fitz
from mcp.server.fastmcp import FastMCP

mcp = FastMCP("sam-assistant")

EXCLUDED_DIRS = {".git", ".venv", "build", "dist", "__pycache__", ".continue", "node_modules"}
TEXT_EXTENSIONS = {".py", ".md", ".json", ".txt", ".yaml", ".yml", ".spec"}


# Only the process owner configures roots, before serving any MCP requests.
_configured_roots = os.environ.get("SAM_MCP_ROOTS", "").split(os.pathsep)
ALLOWED_ROOTS = tuple(Path(value).expanduser().resolve() for value in _configured_roots if value.strip())
if not ALLOWED_ROOTS:
    ALLOWED_ROOTS = (Path(__file__).resolve().parents[2],)
MAX_ENTRIES = 5000
MAX_CHARS = 128_000
MAX_SEARCH_CHARS = 4_000_000


@dataclass
class ScanBudget:
    entries: int = MAX_ENTRIES
    truncated: bool = False


def _resolve_project_path(project_path: str) -> Path:
    root = (ALLOWED_ROOTS[0] / Path(project_path).expanduser()).resolve()
    if not any(root.is_relative_to(allowed) for allowed in ALLOWED_ROOTS):
        raise ValueError("Каталог отсутствует в списке разрешённых проектов.")
    if not root.exists() or not root.is_dir():
        raise ValueError(f"Project path does not exist or is not a directory: {root}")
    return root


def _resolve_inside_project(project_path: str, path: str) -> Path:
    root = _resolve_project_path(project_path)

    candidate = Path(path).expanduser()
    if not candidate.is_absolute():
        candidate = root / candidate

    candidate = candidate.resolve()

    if root != candidate and root not in candidate.parents:
        raise ValueError(f"Path is outside project: {candidate}")

    return candidate


def _iter_project_files(root: Path, budget: ScanBudget, extensions: set[str] | None = None):
    folders = [root]
    while folders:
        folder = folders.pop()
        if not folder.resolve().is_relative_to(root):
            continue
        with os.scandir(folder) as entries:
            for entry in entries:
                if budget.entries <= 0:
                    budget.truncated = True
                    return
                budget.entries -= 1
                path = Path(entry.path)
                if entry.is_symlink() or not path.resolve().is_relative_to(root):
                    continue
                if entry.is_dir(follow_symlinks=False):
                    if entry.name not in EXCLUDED_DIRS:
                        folders.append(path)
                elif entry.is_file(follow_symlinks=False) and (extensions is None or path.suffix.lower() in extensions):
                    yield path


def _read_text_file(path: Path, max_chars: int = MAX_CHARS) -> tuple[str, bool]:
    limit = min(MAX_CHARS, max(1, max_chars))
    with path.open(encoding="utf-8", errors="replace") as stream:
        text = stream.read(limit + 1)
    return text[:limit], len(text) > limit


@mcp.tool()
def scan_project(project_path: str = ".") -> dict[str, Any]:
    """Return a compact project tree excluding cache/build folders."""
    root = _resolve_project_path(project_path)

    items: list[str] = []
    budget = ScanBudget()
    for path in _iter_project_files(root, budget):
        items.append(str(path.relative_to(root)))

    return {
        "project_path": str(root),
        "file_count": len(items),
        "files": sorted(items),
        "truncated": budget.truncated,
    }


@mcp.tool()
def search_code(project_path: str = ".", query: str = "", max_results: int = 50) -> dict[str, Any]:
    """Search text inside project files."""
    root = _resolve_project_path(project_path)
    if not query:
        raise ValueError("query is required")

    pattern = re.compile(re.escape(query), re.IGNORECASE)
    results: list[dict[str, Any]] = []

    budget = ScanBudget()
    remaining = MAX_SEARCH_CHARS
    max_results = max(1, min(max_results, 100))
    for path in _iter_project_files(root, budget, TEXT_EXTENSIONS):
        if remaining <= 0:
            budget.truncated = True
            break
        text, shortened = _read_text_file(path, remaining)
        remaining -= len(text)
        budget.truncated |= shortened

        for line_number, line in enumerate(text.splitlines(), start=1):
            if pattern.search(line):
                results.append({
                    "file": str(path.relative_to(root)),
                    "line": line_number,
                    "text": line.strip(),
                })
                break

        if len(results) >= max_results:
            budget.truncated = True
            break

    return {
        "query": query,
        "count": len(results),
        "results": results,
        "truncated": budget.truncated,
    }


@mcp.tool()
def read_project_file(project_path: str = ".", path: str = "", max_chars: int = 20000) -> dict[str, Any]:
    """Read a text file inside the project."""
    if not path:
        raise ValueError("path is required")

    file_path = _resolve_inside_project(project_path, path)
    if not file_path.exists() or not file_path.is_file():
        raise FileNotFoundError(str(file_path))

    content, truncated = _read_text_file(file_path, max_chars)
    return {
        "path": str(file_path),
        "content": content,
        "truncated": truncated,
    }


@mcp.tool()
def list_new_files(project_path: str = ".") -> dict[str, Any]:
    """Return git status --short for the project."""
    root = _resolve_project_path(project_path)

    result = subprocess.run(
        ["git", "-C", str(root), "status", "--short", "--", "."],
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="ignore",
    )

    return {
        "project_path": str(root),
        "returncode": result.returncode,
        "stdout": result.stdout.strip(),
        "stderr": result.stderr.strip(),
    }


@mcp.tool()
def find_specification_logic(project_path: str = ".", max_results: int = 100) -> dict[str, Any]:
    """Find files and lines related to specification logic."""
    root = _resolve_project_path(project_path)

    terms = [
        "specification",
        "specifications",
        "spec",
        "спецификац",
        "spec_preview",
        "spec_block",
        "build_specification",
    ]

    results: list[dict[str, Any]] = []

    budget = ScanBudget()
    remaining = MAX_SEARCH_CHARS
    max_results = max(1, min(max_results, 100))
    for path in _iter_project_files(root, budget, TEXT_EXTENSIONS):
        if remaining <= 0:
            budget.truncated = True
            break
        text, shortened = _read_text_file(path, remaining)
        remaining -= len(text)
        budget.truncated |= shortened

        for line_number, line in enumerate(text.splitlines(), start=1):
            lower = line.lower()
            if any(term.lower() in lower for term in terms):
                results.append({
                    "file": str(path.relative_to(root)),
                    "line": line_number,
                    "text": line.strip(),
                })
                break

        if len(results) >= max_results:
            budget.truncated = True
            break

    return {
        "terms": terms,
        "count": len(results),
        "results": results,
        "truncated": budget.truncated,
    }


@mcp.tool()
def read_pdf_text(project_path: str = ".", path: str = "", max_chars: int = 20000) -> dict[str, Any]:
    """Extract text from a PDF inside the project."""
    if not path:
        raise ValueError("path is required")

    pdf_path = _resolve_inside_project(project_path, path)
    if not pdf_path.exists() or not pdf_path.is_file():
        raise FileNotFoundError(str(pdf_path))

    limit = max(1, min(MAX_CHARS, max_chars))
    if pdf_path.stat().st_size > 32 * 1024 * 1024:
        raise ValueError("PDF превышает лимит чтения 32 МиБ.")
    chunks = []
    remaining = limit
    truncated = False
    with fitz.open(pdf_path) as doc:
        page_count = len(doc)
        for index in range(min(page_count, 32)):
            chunk = f"\n--- Page {index + 1} ---\n{doc[index].get_text()}"
            chunks.append(chunk[:remaining])
            remaining -= len(chunk)
            if remaining <= 0:
                truncated = remaining < 0 or index + 1 < page_count
                break
        truncated |= page_count > 32
    return {"path": str(pdf_path), "pages": page_count, "text": "".join(chunks), "truncated": truncated}


@mcp.tool()
def analyze_price_pdf(project_path: str = ".", path: str = "") -> dict[str, Any]:
    """Analyze whether a PDF looks like a price list."""
    if not path:
        raise ValueError("path is required")

    pdf_path = _resolve_inside_project(project_path, path)
    if not pdf_path.exists() or not pdf_path.is_file():
        raise FileNotFoundError(str(pdf_path))

    sample = read_pdf_text(project_path, path, 20000)
    text = sample["text"]

    keywords = ["price", "model", "eur", "usd", "cooling", "capacity", "kw", "прайс", "цена", "модель"]
    found = [keyword for keyword in keywords if keyword in text.lower()]

    return {
        "path": str(pdf_path),
        "pages": sample["pages"],
        "truncated": sample["truncated"],
        "first_3000_chars": text[:3000],
        "found_keywords": found,
        "looks_like_price_list": any(k in found for k in ["price", "eur", "usd", "прайс", "цена"]),
    }


if __name__ == "__main__":
    mcp.run()