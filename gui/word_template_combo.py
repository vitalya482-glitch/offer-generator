from pathlib import Path

from PySide6.QtCore import QSignalBlocker
from PySide6.QtWidgets import QComboBox

from core.runtime_paths import resource_path


def load_word_templates(combo: QComboBox, brand: str, saved_path: str = "") -> None:
    root = resource_path("templates").resolve()
    directory = root / brand
    templates = sorted(
        (
            path for path in directory.glob("*")
            if path.suffix.lower() == ".docx"
            and not path.name.startswith("~$")
            and path.is_file()
            and path.resolve().is_relative_to(root)
        ),
        key=lambda path: path.name.casefold(),
    )

    with QSignalBlocker(combo):
        combo.clear()
        combo.setEditable(False)
        combo.setPlaceholderText("Нет Word-шаблонов в папке templates")
        for path in templates:
            combo.addItem(path.name, str(path))
        index = combo.findData(str(Path(saved_path))) if saved_path else -1
        combo.setCurrentIndex(index if index >= 0 else (0 if templates else -1))
