"""Keep the mature calculation tools accessible, without legacy offer routes."""
from __future__ import annotations

from importlib import import_module
from PySide6.QtCore import QTimer
from PySide6.QtWidgets import QFrame, QLabel, QScrollArea, QTabWidget, QVBoxLayout, QWidget


class CalcWorkspace(QWidget):
    def __init__(self, owner):
        super().__init__(owner)
        self.owner = owner
        self.pages = {}
        self._loading = set()
        self.tabs = QTabWidget()
        self.tabs.setDocumentMode(True)
        layout = QVBoxLayout(self)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.addWidget(self.tabs)
        for name in ("Stulz", "Riello"):
            placeholder = QWidget()
            box = QVBoxLayout(placeholder)
            box.addWidget(QLabel(f"Загрузка инструментов Calc {name}…"))
            self.tabs.addTab(placeholder, name)
        self.tabs.currentChanged.connect(self._load_active)
        QTimer.singleShot(0, self._load_active)

    def _load_active(self, *_args):
        name = self.tabs.tabText(self.tabs.currentIndex())
        if name in self.pages or name in self._loading:
            return
        self._loading.add(name)
        module_name, class_name = ("gui.pages.stulz_page", "StulzPage") if name == "Stulz" else ("gui.pages.riello_workspace", "RielloPage")
        def apply(page_class):
            self._loading.discard(name)
            try:
                page = page_class(self.owner, calc_only=True)
            except Exception as exc:
                failed(exc)
                return
            self.pages[name] = page
            index = 0 if name == "Stulz" else 1
            current = self.tabs.currentIndex()
            placeholder = self.tabs.widget(index)
            self.tabs.blockSignals(True)
            try:
                self.tabs.removeTab(index)
                scroll = QScrollArea()
                scroll.setWidgetResizable(True)
                scroll.setFrameShape(QFrame.NoFrame)
                scroll.setWidget(page)
                self.tabs.insertTab(index, scroll, name)
                self.tabs.setCurrentIndex(current)
            finally:
                self.tabs.blockSignals(False)
            placeholder.deleteLater()
        def failed(exc):
            self._loading.discard(name)
            widget = self.tabs.widget(0 if name == "Stulz" else 1)
            label = widget.findChild(QLabel)
            if label:
                label.setText(f"Не удалось загрузить {name}: {exc}")
        self.owner.run_background(lambda: getattr(import_module(module_name), class_name), apply, failed)

    def select_brand(self, name):
        if name in ("Stulz", "Riello"):
            self.tabs.setCurrentIndex(0 if name == "Stulz" else 1)
            self._load_active()

    def project_path_text(self):
        page = self.pages.get(self.tabs.tabText(self.tabs.currentIndex()))
        return page.project_path_text() if page else ""

    def _notify(self, method):
        for page in self.pages.values():
            callback = getattr(page, method, None)
            if callback:
                callback()

    def remember_values(self):
        self._notify("remember_values")

    def on_settings_changed(self):
        self._notify("on_settings_changed")

    def clear_cache(self):
        self._notify("clear_cache")
