"""One project, one reviewed source and one explicitly selected offer direction."""
from __future__ import annotations

from pathlib import Path
from copy import deepcopy
import json
import re

from PySide6.QtCore import QSignalBlocker, Qt, QTimer, QUrl
from PySide6.QtGui import QDesktopServices
from PySide6.QtWidgets import (
    QAbstractItemView, QButtonGroup, QCheckBox, QComboBox, QDoubleSpinBox,
    QFileDialog, QFrame, QGridLayout, QHBoxLayout, QHeaderView, QLabel, QLineEdit, QMessageBox,
    QPushButton, QScrollArea, QSizePolicy, QTableWidget, QTableWidgetItem, QVBoxLayout, QWidget,
)

from core.models import OfferContext
from core.offer_workflow import (
    SourceChanged, data_center_vat_hint, effective_review, generate_reviewed, match_specifications, read_review,
)
from core.template_bindings import DIRECTIONS, SUPPORTED, TemplateBindings, validate_template
from gui.offer_button import OfferButton
from gui.path_helpers import extract_client_from_project_dir, infer_specifications_dir


class DetailLabel(QLabel):
    def setText(self, text):
        super().setText(text)
        self.setVisible(bool(text))

    def clear(self):
        self.setText("")


class OfferPage(QWidget):
    def __init__(self, owner):
        super().__init__(owner)
        self.owner, self.settings = owner, owner.settings
        self.bindings = TemplateBindings(self.settings)
        self._requests = {}
        self.review = None
        self.selected_keys = set()
        self.spec_rows = []
        self._reading = self._spec_pending = self._template_pending = self._basis_pending = False
        self._spec_error = self._basis_error = ""
        self._template_valid = False
        self._effective_error = ""
        self._generating = False
        self.last_output = None
        self.direction = str(self.settings.value("offer/direction", "") or "")
        if self.direction not in DIRECTIONS:
            self.direction = ""
        self._read_timer = QTimer(self)
        self._read_timer.setSingleShot(True)
        self._read_timer.setInterval(160)
        self._read_timer.timeout.connect(self.refresh_preview)
        self._build_ui()
        self.on_settings_changed()
        QTimer.singleShot(0, self._restore)

    def _label(self, text=""):
        label = DetailLabel(text)
        label.setVisible(bool(text))
        label.setWordWrap(True)
        label.setTextFormat(Qt.PlainText)
        label.setTextInteractionFlags(Qt.TextSelectableByMouse)
        label.setSizePolicy(QSizePolicy.Ignored, QSizePolicy.Preferred)
        return label

    def _build_ui(self):
        outer = QGridLayout(self)
        outer.setContentsMargins(0, 4, 0, 0)
        outer.setHorizontalSpacing(12)
        outer.setRowStretch(0, 1)
        outer.setColumnStretch(0, 1)
        self.scroll = QScrollArea()
        self.scroll.setObjectName("OfferScroll")
        self.scroll.setFrameShape(QFrame.NoFrame)
        self.scroll.setWidgetResizable(True)
        body = QWidget()
        body.setObjectName("OfferBody")
        self.scroll.setWidget(body)
        outer.addWidget(self.scroll, 0, 0)
        root = QGridLayout(body)
        root.setContentsMargins(0, 0, 3, 0)
        root.setSpacing(10)
        self.cards_grid = root
        self.side_scroll = QScrollArea()
        self.side_scroll.setObjectName("OfferScroll")
        self.side_scroll.setFrameShape(QFrame.NoFrame)
        self.side_scroll.setWidgetResizable(True)
        side_body = QWidget()
        side_body.setObjectName("OfferBody")
        self.side_scroll.setWidget(side_body)
        self.side_layout = QVBoxLayout(side_body)
        self.side_layout.setContentsMargins(0, 0, 0, 0)
        self.side_layout.setAlignment(Qt.AlignTop)
        outer.addWidget(self.side_scroll, 0, 1)
        self.scan_button = QPushButton("Обновить файлы")
        self.scan_button.setToolTip("Обновить список файлов проекта")
        self.scan_button.clicked.connect(self.scan_project)
        self.project_card = self.owner._card("Проект", self.scan_button)
        self.fields_grid = QGridLayout()
        self.fields_grid.setVerticalSpacing(5)
        self.fields_grid.setHorizontalSpacing(8)
        self.project_card.layout().addLayout(self.fields_grid)
        self.project_edit = QLineEdit()
        self.project_edit.setPlaceholderText("Папка проекта")
        self.client_edit = QLineEdit()
        self.calc_combo = QComboBox()
        self.calc_combo.addItem("Выберите Excel Calc", "")
        self.sheet_combo = QComboBox()
        self.sheet_combo.addItem("Сначала выберите Excel Calc", "")
        self.currency_combo = QComboBox()
        self.currency_combo.addItem("Не определена", "")
        for code in ("KZT", "EUR", "USD", "CHF", "RUB"):
            self.currency_combo.addItem(code, code)
        self.currency_combo.setToolTip("Обозначение валюты КП. Суммы автоматически не конвертируются.")
        self.vat_spin = QDoubleSpinBox()
        self.vat_spin.setRange(-1, 100)
        self.vat_spin.setSpecialValueText("Не указана")
        self.vat_spin.setMinimumWidth(self.vat_spin.fontMetrics().horizontalAdvance("Не указана") + 46)
        self.vat_spin.setDecimals(2)
        self.vat_spin.setSuffix(" %")
        self.vat_spin.setValue(-1)
        self.vat_mode = QComboBox()
        self.vat_mode.addItem("Не определён", None)
        self.vat_mode.addItem("Включён в цены Calc", True)
        self.vat_mode.addItem("Не включён / без НДС", False)
        self.vat_mode.setMinimumContentsLength(1)
        self.vat_mode.setSizeAdjustPolicy(QComboBox.AdjustToMinimumContentsLengthWithIcon)
        vat_row = QWidget()
        vat_layout = QHBoxLayout(vat_row)
        vat_layout.setContentsMargins(0, 0, 0, 0)
        vat_layout.addWidget(self.vat_spin)
        vat_layout.addWidget(self.vat_mode, 1)
        self.delivery_edit = QLineEdit()
        self.payment_edit = QLineEdit()
        self.delivery_time_edit = QLineEdit()
        self.fields = []
        for caption, widget, button, callback in (
            ("Папка проекта", self.project_edit, "Выбрать", self.browse_project),
            ("Клиент", self.client_edit, None, None),
            ("Excel Calc", self.calc_combo, "Выбрать", self.browse_calc),
            ("Лист расчёта", self.sheet_combo, "Обновить", self.reload_sheets),
            ("Валюта КП", self.currency_combo, None, None),
            ("НДС", vat_row, None, None),
            ("Условия поставки", self.delivery_edit, None, None),
            ("Условия оплаты", self.payment_edit, None, None),
            ("Срок поставки", self.delivery_time_edit, None, None),
        ):
            label = QLabel(caption)
            label.setObjectName("FormLabel")
            label.setBuddy(widget)
            if isinstance(widget, QComboBox):
                widget.setMinimumContentsLength(1)
                widget.setSizeAdjustPolicy(QComboBox.AdjustToMinimumContentsLengthWithIcon)
            field = QWidget()
            row = QHBoxLayout(field)
            row.setContentsMargins(0, 0, 0, 0)
            row.setSpacing(5)
            row.addWidget(widget, 1)
            if button:
                browse = QPushButton(button)
                browse.clicked.connect(callback)
                row.addWidget(browse)
            self.fields.append((label, field))
        self.finance_hint = self._label("Валюта меняет обозначение без конвертации. НДС и цены проверяются по выбранному Calc.")
        self.project_card.layout().addWidget(self.finance_hint)

        self.hvac_controls = QWidget()
        hvac_grid = QGridLayout(self.hvac_controls)
        hvac_grid.setContentsMargins(0, 0, 0, 0)
        self.project_name_edit, self.version_edit = QLineEdit(), QLineEdit()
        self.version_edit.setPlaceholderText("Версия из Calc")
        hvac_grid.addWidget(QLabel("Наименование проекта"), 0, 0)
        hvac_grid.addWidget(self.project_name_edit, 0, 1)
        hvac_grid.addWidget(QLabel("Версия КП"), 1, 0)
        hvac_grid.addWidget(self.version_edit, 1, 1)
        self.service_checks = {}
        for col, (name, label) in enumerate((("engineering", "Инжиниринг"), ("installation", "Монтаж"), ("startup", "Пусконаладка"))):
            check = QCheckBox(label + " включён")
            self.service_checks[name] = check
            hvac_grid.addWidget(check, 2, col)
            check.toggled.connect(self._service_changed)
        self.basis_label = self._label()
        hvac_grid.addWidget(self.basis_label, 3, 0, 1, 3)
        self.project_card.layout().addWidget(self.hvac_controls)

        self.stulz_controls = QWidget()
        spec_grid = QGridLayout(self.stulz_controls)
        spec_grid.setContentsMargins(0, 0, 0, 0)
        self.specifications_check = QCheckBox("Включить спецификации Stulz")
        self.specifications_check.setChecked(str(self.settings.value("offer/stulz_specs", "true")).lower() not in {"false", "0"})
        spec_grid.addWidget(self.specifications_check, 0, 0, 1, 3)
        self.spec_dir_edit = QLineEdit()
        self.owner._add_row(spec_grid, 1, "Папка спецификаций", self.spec_dir_edit, "Выбрать", self.browse_spec_dir)
        self.description_checks = {}
        options = QWidget()
        self.options_grid = QGridLayout(options)
        self.options_grid.setContentsMargins(0, 0, 0, 0)
        spec_grid.addWidget(options, 2, 0, 1, 3)
        for key, caption in (
            ("legend", "Легенда"),
            ("stulz_unit", "Прецизионный кондиционер Stulz"), ("cooling_capacity", "Хладопроизводительность"),
            ("unit_dimensions", "Размеры внутреннего блока"), ("condenser", "Конденсор"),
        ):
            check = QCheckBox(caption)
            check.setChecked(str(self.settings.value("stulz_description_options/" + key, "true")).lower() not in {"false", "0"})
            check.toggled.connect(self._render_preview)
            self.description_checks[key] = check
        self.project_card.layout().addWidget(self.stulz_controls)

        self.refresh_button = QPushButton("Обновить данные")
        self.preview_card = self.owner._card("Проверка данных", self.refresh_button)
        self.refresh_button.clicked.connect(self.refresh_preview)
        self.refresh_button.clicked.connect(self._check_template)
        self.source_label = self._label("Выберите проект, Excel Calc и лист расчёта.")
        self.source_label.setObjectName("ReviewSource")
        self.preview_card.layout().addWidget(self.source_label)
        self.preview_table = QTableWidget(0, 7)
        self.preview_table.setObjectName("ReviewTable")
        self.preview_table.setHorizontalHeaderLabels(["В КП", "Позиция", "Кол-во", "Ед.", "Цена за ед.", "Сумма", "№ в Calc"])
        self.preview_table.verticalHeader().hide()
        self.preview_table.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.preview_table.setEditTriggers(QAbstractItemView.NoEditTriggers)
        header = self.preview_table.horizontalHeader()
        header.setSectionResizeMode(QHeaderView.ResizeToContents)
        header.setSectionResizeMode(1, QHeaderView.Stretch)
        self.preview_table.setAlternatingRowColors(True)
        self._size_table(self.preview_table, 0)
        self.preview_table.itemChanged.connect(self._selection_changed)
        self.preview_card.layout().addWidget(self.preview_table)
        self.totals_label = self._label()
        self.warnings_label = self._label()
        self.preview_card.layout().addWidget(self.totals_label)
        self.preview_card.layout().addWidget(self.warnings_label)
        self.spec_widget = QWidget()
        spec_layout = QVBoxLayout(self.spec_widget)
        spec_layout.setContentsMargins(0, 0, 0, 0)
        self.spec_status = self._label()
        spec_layout.addWidget(self.spec_status)
        self.spec_table = QTableWidget(0, 3)
        self.spec_table.setObjectName("ReviewTable")
        self.spec_table.setHorizontalHeaderLabels(["Позиция Calc", "Папка спецификации", "Статус"])
        self.spec_table.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.spec_table.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.spec_table.verticalHeader().hide()
        self.spec_table.horizontalHeader().setSectionResizeMode(QHeaderView.Stretch)
        self._size_table(self.spec_table, 0)
        spec_layout.addWidget(self.spec_table)
        spec_actions = QHBoxLayout()
        self.manual_spec_button = QPushButton("Назначить папку для позиции")
        self.auto_spec_button = QPushButton("Автопоиск спецификаций")
        self.manual_spec_button.clicked.connect(self.browse_manual_spec)
        self.auto_spec_button.clicked.connect(lambda: self.refresh_specifications(reset=True))
        spec_actions.addWidget(self.manual_spec_button)
        spec_actions.addWidget(self.auto_spec_button)
        spec_layout.addLayout(spec_actions)
        self.preview_card.layout().addWidget(self.spec_widget)

        self.direction_card = self.owner._card("Направление и шаблон КП")
        self.buttons_grid = QGridLayout()
        self.direction_group = QButtonGroup(self)
        self.direction_group.setExclusive(True)
        self.direction_buttons = {}
        for key, caption in DIRECTIONS.items():
            button = QPushButton(caption)
            button.setCheckable(True)
            button.setChecked(key == self.direction)
            self.direction_group.addButton(button)
            self.direction_buttons[key] = button
            button.clicked.connect(lambda checked=False, key=key: self.select_direction(key))
        self.direction_card.layout().addLayout(self.buttons_grid)
        self.template_label = self._label()
        self.direction_card.layout().addWidget(self.template_label)
        self.destination_label = self._label()
        self.direction_card.layout().addWidget(self.destination_label)
        footer = QFrame()
        self.footer = footer
        footer.setObjectName("Card")
        footer_layout = QVBoxLayout(footer)
        footer_layout.setContentsMargins(10, 6, 10, 6)
        footer_layout.setSpacing(4)
        self.status_label = self._label()
        footer_layout.addWidget(self.status_label)
        self.vat_hint_label = self._label()
        self.vat_hint_label.hide()
        footer_layout.addWidget(self.vat_hint_label)
        actions = QGridLayout()
        self.actions = actions
        footer_layout.addLayout(actions)
        self.language_combo = QComboBox()
        self.language_combo.addItem("Русский (RU)", "ru")
        self.language_combo.addItem("English (EN)", "en")
        self.language_combo.currentIndexChanged.connect(self._language_changed)
        self.generate_btn = OfferButton("Сформировать КП")
        self.generate_btn.setObjectName("PrimaryButton")
        self.generate_btn.setEnabled(False)
        self.generate_btn.clicked.connect(self.generate)
        self.open_file_button, self.open_folder_button = QPushButton("Открыть файл"), QPushButton("Открыть папку")
        self.open_file_button.clicked.connect(lambda: self._open_result(False))
        self.open_folder_button.clicked.connect(lambda: self._open_result(True))
        self.open_file_button.setEnabled(False)
        self.open_folder_button.setEnabled(False)
        self._layout_mode = None
        self._reflow()

        self.project_edit.textChanged.connect(self._project_changed)
        self.project_edit.editingFinished.connect(self.scan_project)
        self.calc_combo.currentIndexChanged.connect(self._calc_changed)
        self.sheet_combo.currentIndexChanged.connect(self._sheet_changed)
        self.client_edit.textChanged.connect(self._render_preview)
        for widget in (self.currency_combo, self.vat_mode):
            widget.currentIndexChanged.connect(self._render_preview)
        self.vat_spin.valueChanged.connect(self._render_preview)
        for edit in (self.delivery_edit, self.payment_edit, self.delivery_time_edit, self.project_name_edit, self.version_edit):
            edit.textChanged.connect(self._render_preview)
        self.specifications_check.toggled.connect(self.refresh_specifications)
        self.spec_dir_edit.textChanged.connect(self._spec_dir_changed)
        self._update_direction_controls()

    def resizeEvent(self, event):
        super().resizeEvent(event)
        if hasattr(self, "_layout_mode"):
            self._reflow()

    def _reflow(self):
        width = self.width()
        side_panel = width >= 1220
        parallel_review = width >= 1540
        side_width = min(440, max(308, width // 5))
        if side_panel:
            self.side_scroll.setFixedWidth(side_width)
        # The project and review share the main area on large displays.
        project_width = (width - side_width - 24) // 2 if parallel_review else width
        wide = project_width >= 820
        mode = (wide, side_panel, parallel_review)
        if self._layout_mode == mode:
            return
        self._layout_mode = mode
        self._wide = wide
        self._place_cards(side_panel, parallel_review)
        self.fields_grid.setVerticalSpacing(7 if parallel_review else 5)
        columns = 2 if wide else 1
        for i, (label, field) in enumerate(self.fields):
            row, pair = divmod(i, columns)
            label.setContentsMargins(8 if pair else 0, 0, 0, 0)
            self.fields_grid.addWidget(label, row, pair * 2)
            self.fields_grid.addWidget(field, row, pair * 2 + 1)
        self.fields_grid.setColumnStretch(1, 1)
        self.fields_grid.setColumnStretch(3, 1 if wide else 0)
        for grid, widgets, count in (
            (self.options_grid, self.description_checks.values(), 4 if wide else 2),
            (self.buttons_grid, self.direction_buttons.values(), 6 if wide and not side_panel else 3),
        ):
            for i, widget in enumerate(widgets):
                grid.addWidget(widget, *divmod(i, count))
        for table in (self.preview_table, self.spec_table):
            self._size_table(table, table.rowCount())

    def _place_cards(self, side_panel, parallel_review):
        grid = self.cards_grid
        grid.addWidget(self.project_card, 0, 0, Qt.AlignTop)
        grid.addWidget(self.preview_card, 0 if parallel_review else 1,
                       1 if parallel_review else 0, Qt.AlignTop)
        grid.setColumnStretch(0, 1)
        grid.setColumnStretch(1, int(parallel_review))
        occupied_rows = 3 - int(side_panel) - int(parallel_review)
        for row in range(4):
            grid.setRowStretch(row, int(row == occupied_rows))
        self.side_scroll.setVisible(side_panel)
        if side_panel:
            self.side_layout.addWidget(self.direction_card)
            self.direction_card.layout().addWidget(self.footer)
        else:
            grid.addWidget(self.direction_card, 2, 0, Qt.AlignTop)
            self.layout().addWidget(self.footer, 1, 0)
        self.direction_card.show()
        self.footer.show()
        self.footer.setObjectName("PanelActions" if side_panel else "Card")
        self.footer.style().unpolish(self.footer)
        self.footer.style().polish(self.footer)
        margins = (0, 8, 0, 0) if side_panel else (10, 6, 10, 6)
        self.footer.layout().setContentsMargins(*margins)
        if side_panel:
            self.actions.addWidget(self.language_combo, 0, 0, 1, 2)
            self.actions.addWidget(self.generate_btn, 1, 0, 1, 2)
            self.actions.addWidget(self.open_file_button, 2, 0)
            self.actions.addWidget(self.open_folder_button, 2, 1)
        else:
            self.actions.addWidget(self.language_combo, 0, 0)
            self.actions.addWidget(self.open_file_button, 0, 1)
            self.actions.addWidget(self.open_folder_button, 0, 2)
            self.actions.addWidget(self.generate_btn, 0, 4)
        self.actions.setColumnStretch(3, 0 if side_panel else 1)

    def _size_table(self, table, count):
        table.setRowCount(count)
        table.setVisible(count > 0)
        if count:
            table.verticalHeader().setDefaultSectionSize(26)
            height = table.horizontalHeader().sizeHint().height() + 2 * table.frameWidth()
            limit = 14 if self._layout_mode and self._layout_mode[2] else 6
            table.setFixedHeight(height + min(count, limit) * table.verticalHeader().defaultSectionSize()
                                 + table.horizontalScrollBar().sizeHint().height())

    def _request(self, name, work, apply, error=None):
        token = object()
        self._requests[name] = token
        def current(callback, value):
            if self._requests.get(name) is token:
                callback(value)
        self.owner.run_background(work, lambda result: current(apply, result),
                                  lambda exc: current(error or self._read_failed, exc))

    def project_path_text(self):
        return self.project_edit.text().strip()

    def calc_path_text(self):
        return str(self.calc_combo.currentData() or "")

    def _invalidate(self, *, clear_parameters=True):
        self._read_timer.stop()
        for name in ("review", "specs", "manual_spec", "basis"):
            self._requests[name] = None
        self.review = None
        self.selected_keys.clear()
        self.spec_rows.clear()
        self._reading = self._spec_pending = self._basis_pending = False
        self._spec_error = self._basis_error = ""
        self.basis_files = []
        self.basis_label.clear()
        self._effective_error = ""
        self._size_table(self.preview_table, 0)
        self._size_table(self.spec_table, 0)
        self.spec_widget.hide()
        self.source_label.setText("Выберите Excel Calc и лист расчёта для проверки позиций.")
        self.totals_label.clear()
        self.warnings_label.clear()
        self.spec_status.clear()
        self._clear_result()
        if clear_parameters:
            for widget in (self.currency_combo, self.vat_spin, self.vat_mode, self.delivery_edit,
                           self.payment_edit, self.delivery_time_edit, self.version_edit):
                with QSignalBlocker(widget):
                    if widget is self.currency_combo or widget is self.vat_mode:
                        widget.setCurrentIndex(0)
                    elif widget is self.vat_spin:
                        widget.setValue(-1)
                    else:
                        widget.clear()
        self.generate_btn.setEnabled(False)

    def _clear_result(self):
        self.last_output = None
        self.open_file_button.setEnabled(False)
        self.open_folder_button.setEnabled(False)

    def _project_changed(self):
        self._requests["scan"] = self._requests["sheets"] = None
        self._invalidate()
        with QSignalBlocker(self.calc_combo), QSignalBlocker(self.sheet_combo):
            self.calc_combo.clear()
            self.calc_combo.addItem("Выберите Excel Calc", "")
            self.sheet_combo.clear()
            self.sheet_combo.addItem("Сначала выберите Excel Calc", "")
        self.client_edit.setText(extract_client_from_project_dir(self.project_path_text()))
        with QSignalBlocker(self.spec_dir_edit):
            self.spec_dir_edit.clear()
            self.spec_dir_edit.setPlaceholderText("")
        self.project_name_edit.clear()
        self.language_combo.setCurrentIndex(0)
        for check in self.service_checks.values():
            with QSignalBlocker(check):
                check.setChecked(False)
        self.basis_files = []
        self.basis_label.clear()
        self.destination_label.clear()
        self.status_label.setText("Проект изменён. Выберите Calc из этого проекта.")
        self.remember_values()

    def browse_project(self):
        path = QFileDialog.getExistingDirectory(self, "Выберите папку проекта", self.project_path_text())
        if path:
            self.project_edit.setText(path)
            self.scan_project()

    def scan_project(self, *_args):
        from core.project_scanner import scan_project_files
        project = self.project_path_text()
        if not project:
            return
        def work():
            if not Path(project).is_dir():
                raise ValueError("Папка проекта недоступна")
            return scan_project_files(Path(project), use_cache=False)
        def apply(found):
            current = self.calc_path_text()
            paths = sorted({str(p) for p in found.get("excel", [])})
            if current and current not in paths:
                paths.append(current)
            with QSignalBlocker(self.calc_combo):
                self.calc_combo.clear()
                self.calc_combo.addItem("Выберите Excel Calc", "")
                for path in paths:
                    self.owner._add_path_item(self.calc_combo, path)
                self.calc_combo.setCurrentIndex(max(0, self.calc_combo.findData(current)))
            self.status_label.setText(f"Найдено Excel-файлов: {len(paths)}. Выберите нужный Calc.")
        self._request("scan", work, apply, lambda exc: self.status_label.setText(str(exc)))

    def set_calc_path(self, path):
        path = str(path)
        index = self.calc_combo.findData(path)
        if index < 0:
            self.owner._add_path_item(self.calc_combo, path)
            index = self.calc_combo.count() - 1
        if self.calc_combo.currentIndex() == index:
            self._calc_changed()
        else:
            self.calc_combo.setCurrentIndex(index)

    def browse_calc(self):
        path, _ = QFileDialog.getOpenFileName(self, "Выберите Excel Calc", self.project_path_text(), "Excel (*.xlsx *.xlsm)")
        if path:
            self.set_calc_path(path)

    def _calc_changed(self, *_args):
        self._invalidate()
        self.reload_sheets()

    def reload_sheets(self, *_args):
        from core.excel_calc_parser import read_sheet_names
        old_sheet = str(self.sheet_combo.currentData() or "")
        path = self.calc_path_text()
        project = self.project_path_text()
        self._requests["sheets"] = None
        self._invalidate()
        with QSignalBlocker(self.sheet_combo):
            self.sheet_combo.clear()
            self.sheet_combo.addItem("Выберите лист расчёта", "")
        if not path:
            self.destination_label.clear()
            return
        destination = Path(path).parent
        self.destination_label.setText(f"Папка КП рядом с Calc · {destination.name or destination}")
        self.destination_label.setToolTip(str(destination))
        def work():
            if not project or not Path(path).resolve().is_relative_to(Path(project).resolve()):
                raise ValueError("Calc должен находиться в выбранной папке проекта.")
            return read_sheet_names(path)
        def apply(sheets):
            with QSignalBlocker(self.sheet_combo):
                for sheet in sheets:
                    self.sheet_combo.addItem(sheet, sheet)
                preferred = old_sheet or getattr(self, "_restored_sheet", "")
                self._restored_sheet = ""
                index = self.sheet_combo.findData(preferred)
                self.sheet_combo.setCurrentIndex(index if index > 0 else (1 if sheets else 0))
            self._sheet_changed()
        self._request("sheets", work, apply)

    def _path_in_project(self, path):
        return bool(self.project_path_text()) and Path(path).resolve().is_relative_to(Path(self.project_path_text()).resolve())

    def _sheet_changed(self, *_args):
        self._invalidate()
        self._read_timer.start()
        self.remember_values()

    def select_direction(self, direction):
        if direction not in DIRECTIONS:
            return
        if self.direction == direction:
            return
        if self.review is not None:
            values = self.parameters()
            automatic = getattr(self, "_auto_parameters", {})
            self._pending_common = (
                self.review.source,
                {key: values[key] for key in ("currency", "delivery", "payment_terms", "delivery_time")
                 if values[key] != automatic.get(key)},
            )
        self.direction = direction
        self.direction_buttons[direction].setChecked(True)
        self._invalidate()
        self._update_direction_controls()
        self._check_template()
        self._read_timer.start()
        self.remember_values()

    def _update_direction_controls(self):
        self.hvac_controls.setVisible(self.direction == "hvac")
        self.stulz_controls.setVisible(self.direction == "stulz")
        self._show_spec_details()
        self.language_combo.setVisible(self.direction == "dc_eltek")
        self.language_combo.setCurrentIndex(0)
        self.vat_spin.setEnabled(self.direction == "riello")
        self.vat_mode.setEnabled(self.direction == "hvac")
        self.finance_hint.setText(
            "Валюта меняет обозначение без конвертации. Изменение ставки НДС пересчитывает цены Riello."
            if self.direction == "riello" else
            "Валюта меняет обозначение без конвертации. Цены из Calc не пересчитываются; НДС описывает исходные цены."
        )

    def refresh_preview(self, *_args):
        self._read_timer.stop()
        self._invalidate()
        path, sheet, direction = self.calc_path_text(), str(self.sheet_combo.currentData() or ""), self.direction
        if not path or not sheet:
            return
        if not self._path_in_project(path):
            self._read_failed(ValueError("Выбранный Calc не принадлежит текущему проекту."))
            return
        self._reading = True
        self.source_label.setText("Читаю выбранный лист Excel…")
        def apply(review):
            self._reading = False
            self.review = review
            self.selected_keys = {item.key for item in review.items}
            self._fill_parameters(review)
            self.status_label.setText("Лист прочитан. Проверьте позиции и параметры КП." if direction else
                                      "Данные прочитаны предварительно. Выберите направление ниже.")
            self._render_preview()
            if direction == "stulz":
                self.refresh_specifications()
            if direction == "hvac":
                self._load_basis()
        self._request("review", lambda: read_review(path, sheet, direction), apply)

    def _fill_parameters(self, review):
        values = ((self.currency_combo, review.currency), (self.vat_mode, review.vat_included))
        for combo, value in values:
            with QSignalBlocker(combo):
                index = combo.findData(value)
                if index < 0 and value:
                    combo.addItem(str(value), value)
                    index = combo.count() - 1
                combo.setCurrentIndex(max(0, index))
        with QSignalBlocker(self.vat_spin):
            self.vat_spin.setValue(review.vat if review.vat is not None else -1)
        payment = {
            "stulz": "70% предоплата, 30% после поставки оборудования",
            "riello": "70% предоплата",
            "dc_eltek": "70% предоплата, 30% после уведомления о готовности оборудования к отгрузке.",
            "hvac": "70% предоплата, 30% после поставки оборудования",
            "data_center": "70% предоплата, 30% после поставки оборудования",
        }.get(self.direction, "")
        version_match = re.search(r"(?:version|версия|rev|v)\s*(\d+)", str(review.metadata.get("version", "")), re.I)
        version = version_match[1] if version_match else "1"
        for edit, value in ((self.delivery_edit, review.delivery), (self.payment_edit, payment),
                            (self.delivery_time_edit, "Срок поставки уточняется после размещения заказа." if self.direction in SUPPORTED else ""),
                            (self.version_edit, version)):
            with QSignalBlocker(edit):
                edit.setText(str(value or ""))
        for key, check in self.service_checks.items():
            with QSignalBlocker(check):
                check.setChecked(review.metadata.get(key) is True)
        self.vat_spin.setEnabled(self.direction == "riello" or (self.direction in {"stulz", "dc_eltek", "data_center"} and review.vat is None))
        self.vat_mode.setEnabled(self.direction == "hvac" or (self.direction in {"stulz", "dc_eltek", "data_center"} and review.vat_included is None))
        self._auto_parameters = self.parameters()
        self._restore_parameters(review)
        pending = getattr(self, "_pending_common", None)
        if pending and pending[0] == review.source:
            for key, widget in (("currency", self.currency_combo), ("delivery", self.delivery_edit),
                                ("payment_terms", self.payment_edit), ("delivery_time", self.delivery_time_edit)):
                if key not in pending[1]:
                    continue
                with QSignalBlocker(widget):
                    if widget is self.currency_combo:
                        widget.setCurrentIndex(max(0, widget.findData(pending[1][key])))
                    else:
                        widget.setText(pending[1][key])
        self._pending_common = None
        self._language_changed()

    def _language_changed(self, *_args):
        if self.direction != "dc_eltek":
            return
        english = self.language_combo.currentData() == "en"
        for key, edit, russian, translated in (
            ("payment_terms", self.payment_edit,
             "70% предоплата, 30% после уведомления о готовности оборудования к отгрузке.",
             "70% advance payment, 30% after notification that the equipment is ready for shipment."),
            ("delivery_time", self.delivery_time_edit,
             "Срок поставки уточняется после размещения заказа.",
             "Delivery time shall be confirmed after order placement."),
        ):
            if edit.text() in (russian, translated):
                value = translated if english else russian
                with QSignalBlocker(edit):
                    edit.setText(value)
                getattr(self, "_auto_parameters", {})[key] = value
        self._render_preview()

    def parameters(self):
        return dict(currency=str(self.currency_combo.currentData() or ""),
                    vat=None if self.vat_spin.value() < 0 else self.vat_spin.value(),
                    vat_included=self.vat_mode.currentData(), delivery=self.delivery_edit.text().strip(),
                    payment_terms=self.payment_edit.text().strip(), delivery_time=self.delivery_time_edit.text().strip(),
                    project_name=self.project_name_edit.text().strip(), version=self.version_edit.text().strip(),
                    language=str(self.language_combo.currentData()),
                    basis_files=getattr(self, "basis_files", []),
                    **{key: check.isChecked() for key, check in self.service_checks.items()})

    def _render_preview(self, *_args):
        if self.review is None:
            self._update_generate()
            return
        review = self.review
        try:
            effective = effective_review(review, self.selected_keys, self.parameters())
            self._effective_error = ""
        except Exception as exc:
            self._effective_error = str(exc)
            self.totals_label.setText(str(exc))
            self._update_generate()
            return
        self.source_label.setText(
            f"Источник: {review.source.path}\nЛист: {review.source.sheet}\n"
            f"Из Calc: валюта {review.currency or 'не определена'}, НДС {str(review.vat) + '%' if review.vat is not None else 'не указан'}, "
            f"режим {'включён' if review.vat_included is True else ('не включён' if review.vat_included is False else 'не определён')}, "
            f"поставка: {review.delivery or 'не указана'}\n"
            f"Курс из Calc: {review.metadata.get('exchange_rate') or 'не указан'}"
        )
        effective_by_key = {item.key: item for item in effective.items}
        with QSignalBlocker(self.preview_table):
            self._size_table(self.preview_table, len(review.items))
            for row, source_item in enumerate(review.items):
                item = effective_by_key.get(source_item.key, source_item)
                enabled = QTableWidgetItem()
                enabled.setFlags(Qt.ItemIsEnabled | Qt.ItemIsSelectable | Qt.ItemIsUserCheckable)
                enabled.setData(Qt.UserRole, item.key)
                enabled.setCheckState(Qt.Checked if item.key in self.selected_keys else Qt.Unchecked)
                self.preview_table.setItem(row, 0, enabled)
                for col, text in enumerate((item.name, f"{item.qty:g}", item.unit or "—",
                                            f"{item.unit_price:,.2f}", f"{item.total:,.2f}", str(row + 1)), 1):
                    cell = QTableWidgetItem(text)
                    cell.setFlags(Qt.ItemIsEnabled | Qt.ItemIsSelectable)
                    self.preview_table.setItem(row, col, cell)
        currency_changed = effective.currency != review.currency
        vat_summary = f"НДС {effective.vat}%" if effective.vat is not None else "НДС не указан"
        if self.direction == "data_center" and effective.vat_included is False:
            vat_summary = "цены без НДС" if effective.vat is None else f"НДС {effective.vat:g}% не включён"
        self.totals_label.setText(
            f"В КП: {len(effective.items)} поз. Итого: {sum(item.total for item in effective.items):,.2f} {effective.currency or 'валюта не указана'}\n"
            f"Применяются: {vat_summary}, "
            f"поставка {effective.delivery or 'не указана'}; оплата: {self.payment_edit.text() or 'не указана'}; "
            f"срок: {self.delivery_time_edit.text() or 'не указан'}."
            + ("\nОбозначение валюты изменено вручную. Цены остаются в числах Calc, конвертация не выполняется." if currency_changed else "")
        )
        warnings = list(review.warnings)
        if not self.direction:
            warnings.append("Предварительное чтение. Выберите направление ниже для проверки и формирования КП.")
        if self.direction and self.direction not in SUPPORTED:
            warnings.append("Формирование пока не подключено для этого направления.")
        if review.metadata.get("options"):
            warnings.append("Опции из Calc: " + "; ".join(f"{name}: {qty}" for name, qty in review.metadata["options"]))
        if self.direction == "dc_eltek":
            meta = review.metadata.get("additional_terms", {})
            warnings.extend(f"{label}: {meta[key]}" for key, label in (
                ("installation_pnr_status", "Монтаж и ПНР"), ("inspection_status", "Инспекция")) if meta.get(key))
            special = meta.get("special_terms", {})
            if special.get("text"):
                warnings.append("Финансирование: " + special["text"])
        if self.direction == "hvac":
            warnings.append("НДС в КП: " + ("включён в исходные цены" if self.vat_mode.currentData() is True else
                                           "не включён" if self.vat_mode.currentData() is False else "выберите режим в блоке «Проект»"))
            warnings.append("Услуги: " + "; ".join(f"{check.text()}: {'да' if check.isChecked() else 'нет'}" for check in self.service_checks.values()))
        if self.direction == "data_center":
            warnings.append("Data Center: только ценовая таблица и условия, без приложенных спецификаций.")
        if self.direction in {"stulz", "riello", "dc_eltek", "data_center"}:
            warnings.append("Ревизия КП назначается автоматически по файлам в папке выбранного Calc.")
        if self.direction in {"stulz", "dc_eltek", "riello"} and effective.vat is None:
            warnings.append("В Calc нет ставки НДС. Заполните её в блоке «Проект».")
        if self.direction in {"stulz", "dc_eltek"} and effective.vat_included is None:
            warnings.append("Укажите режим НДС в блоке «Проект»: включён ли он в исходные цены.")
        self.warnings_label.setText("\n".join(warnings))
        self._update_generate()

    def _selection_changed(self, cell):
        if cell.column() != 0:
            return
        key = str(cell.data(Qt.UserRole))
        if cell.checkState() == Qt.Checked:
            self.selected_keys.add(key)
        else:
            self.selected_keys.discard(key)
        self._render_preview()

    def _service_changed(self, *_args):
        if self.sender() is self.service_checks["installation"] and self.service_checks["installation"].isChecked():
            self.service_checks["startup"].setChecked(True)
        self._render_preview()

    def _read_failed(self, error):
        self._invalidate()
        self.source_label.setText("Не удалось проверить данные:\n" + str(error))
        self.status_label.setText("Выберите поддерживаемый лист и направление, затем обновите проверку.")

    def _check_template(self):
        self._requests["template"] = None
        self._template_valid = False
        self._template_pending = False
        if not self.direction:
            self.template_label.setText("Выберите направление — шаблон будет назначен автоматически.")
            self._update_generate()
            return
        direction, path = self.direction, self.bindings.path(self.direction)
        self._template_pending = True
        self.template_label.setText(f"Шаблон: {Path(path).name if path else 'не назначен'}. Проверка…")
        self.template_label.setToolTip(path)
        def apply(status):
            self._template_pending = False
            self._template_valid = status.valid
            self.template_label.setText(f"Шаблон {DIRECTIONS[direction]}: {Path(path).name if path else 'не назначен'}\n{status.message}"
                                        + (". Измените привязку в настройках." if not status.valid else ""))
            self._update_generate()
        self._request("template", lambda: validate_template(direction, path), apply,
                      lambda exc: apply(type("Status", (), {"valid": False, "message": str(exc)})()))

    def on_settings_changed(self):
        self._check_template()

    def _update_generate(self):
        ready = (self.review is not None and self.review.direction == self.direction
                 and self.direction in SUPPORTED and self.selected_keys and self._template_valid
                 and not (self._reading or self._spec_pending or self._template_pending or self._basis_pending or self._generating)
                 and not (self._spec_error or self._basis_error)
                 and not self._effective_error and bool(self.client_edit.text().strip())
                 and bool(self.currency_combo.currentData()) and bool(self.project_path_text()))
        if self.direction == "hvac" and self.vat_mode.currentData() is None:
            ready = False
        if self.direction in {"stulz", "dc_eltek", "riello"} and self.vat_spin.value() < 0:
            ready = False
        hint = ""
        if self.direction == "data_center" and self.review is not None:
            rate = self.vat_spin.value()
            hint = data_center_vat_hint(self.vat_mode.currentData(), rate if rate >= 0 else None)
        self.vat_hint_label.setText(hint)
        self.vat_hint_label.setVisible(bool(hint))
        if hint:
            ready = False
        if self.direction in {"stulz", "dc_eltek"}:
            if self.vat_mode.currentData() is None or (self.vat_mode.currentData() is False and self.vat_spin.value() > 0):
                ready = False
        self.generate_btn.setEnabled(bool(ready))
        if self.direction and self.direction not in SUPPORTED:
            self.status_label.setText("Формирование пока не подключено для " + DIRECTIONS[self.direction])

    def browse_spec_dir(self):
        path = QFileDialog.getExistingDirectory(self, "Папка спецификаций Stulz", self.project_path_text())
        if path:
            self.spec_dir_edit.setText(path)

    def _spec_dir_changed(self):
        self.refresh_specifications(reset=True)

    def _show_spec_details(self):
        enabled = self.specifications_check.isChecked()
        layout = self.stulz_controls.layout()
        for index in range(layout.count()):
            row, *_ = layout.getItemPosition(index)
            widget = layout.itemAt(index).widget()
            if row > 0 and widget:
                widget.setVisible(enabled)
        self.spec_widget.setVisible(self.direction == "stulz" and enabled and self.review is not None)

    def refresh_specifications(self, *_args, reset=False):
        self._show_spec_details()
        self._requests["specs"] = self._requests["manual_spec"] = None
        self._spec_pending = False
        self._spec_error = ""
        if self.direction != "stulz" or self.review is None or not self.specifications_check.isChecked():
            self.spec_rows = []
            self._size_table(self.spec_table, 0)
            self.spec_status.setText("Спецификации выключены" if self.direction == "stulz" else "")
            self._update_generate()
            return
        self._spec_pending = True
        self._update_generate()
        review, project = self.review, self.project_path_text()
        previous = {} if reset else {row["calc_key"]: row for row in self.spec_rows}
        configured_dir = self.spec_dir_edit.text().strip()
        self.spec_status.setText("Сопоставляю позиции со спецификациями…")
        def work():
            spec_dir = configured_dir or infer_specifications_dir(project)
            return spec_dir, match_specifications(review, project, spec_dir, previous)
        def apply(result):
            spec_dir, rows = result
            self._spec_pending = False
            self.spec_dir_edit.setPlaceholderText(spec_dir if not configured_dir else "")
            self.spec_rows = rows
            self._spec_error = ""
            self._display_specs()
            self._update_generate()
        def failed(exc):
            self._spec_pending = False
            self.spec_rows = []
            self._size_table(self.spec_table, 0)
            self.spec_status.setText(f"Ошибка поиска спецификаций: {exc}")
            self._spec_error = str(exc)
            self._update_generate()
        self._request("specs", work, apply, failed)

    def _display_specs(self):
        self._size_table(self.spec_table, len(self.spec_rows))
        for row, meta in enumerate(self.spec_rows):
            source = meta.get("source_dir", "")
            for col, text in enumerate((meta["model"], Path(source).name if source else "Не найдена",
                                       "Вручную" if meta.get("mapping_mode") == "manual" else "Авто" if source else "Нет соответствия")):
                item = QTableWidgetItem(text)
                item.setToolTip(source)
                self.spec_table.setItem(row, col, item)
        count = sum(bool(meta.get("source_dir")) for meta in self.spec_rows)
        message = f"Спецификации: сопоставлено {count} из {len(self.spec_rows)}."
        if count < len(self.spec_rows):
            message += " Для остальных назначьте папку вручную или выключите спецификации."
        self.spec_status.setText(message)

    def browse_manual_spec(self):
        row = self.spec_table.currentRow()
        if row < 0 or self.review is None or self._spec_pending:
            return
        path = QFileDialog.getExistingDirectory(self, "Спецификация для выбранной позиции", self.project_path_text())
        if not path:
            return
        from core.stulz_spec_catalog import discover_stulz_spec_entries
        from gui.pages.stulz_calc_mapping_runtime import _entry_dict, matching_site
        key = self.spec_rows[row]["calc_key"]
        self._spec_pending = True
        self._update_generate()
        def apply(entries):
            self._spec_pending = False
            target = next((meta for meta in self.spec_rows if meta["calc_key"] == key), None)
            if target is None:
                return
            candidates = [entry for entry in entries if matching_site(target["model"], entry) is not None]
            if not entries:
                self.spec_status.setText("В папке не найдена спецификация этой модели.")
            else:
                # A legacy typo in Calc must not prevent an explicit physical mapping.
                candidates = candidates or entries
                if len(candidates) > 1:
                    from PySide6.QtWidgets import QInputDialog
                    labels = [str(entry["calc_pdf"]) for entry in candidates]
                    choice, ok = QInputDialog.getItem(self, "Спецификация", "Выберите физический Calc.pdf", labels, 0, False)
                    if not ok:
                        self._update_generate()
                        return
                    chosen = candidates[labels.index(choice)]
                else:
                    chosen = candidates[0]
                if matching_site(target["model"], chosen) is None:
                    answer = QMessageBox.question(self, "Проверьте модель и объект",
                        f"Позиция Calc: {target['model']}\nМодель в PDF: {chosen['model']}\nПапка: {chosen['source_dir']}\nНазначить эту спецификацию?",
                        QMessageBox.Yes | QMessageBox.No, QMessageBox.No)
                    if answer != QMessageBox.Yes:
                        self._update_generate()
                        return
                target.update(spec_key=chosen["key"], source_dir=chosen["source_dir"], source_label=chosen["source_label"],
                              calc_pdf=chosen["calc_pdf"], spec_model=chosen["spec_model"], mapping_mode="manual")
                self._display_specs()
            self._update_generate()
        def failed(exc):
            self._spec_pending = False
            self.spec_status.setText(str(exc))
            self._update_generate()
        self._request("manual_spec", lambda: [_entry_dict(entry) for entry in discover_stulz_spec_entries(path)], apply, failed)

    def _load_basis(self):
        from gui.pages.hvac_page import _find_from_client_dir, _list_basis_files
        project = self.project_path_text()
        self._basis_pending = True
        self._basis_error = ""
        self._update_generate()
        def apply(files):
            self._basis_pending = False
            self.basis_files = files
            self.basis_label.setText("Исходные документы клиента: " + (", ".join(files) if files else "не найдены"))
            self._update_generate()
        def failed(exc):
            self._basis_pending = False
            self._basis_error = str(exc)
            self.basis_label.setText("Исходные документы: " + str(exc))
            self._update_generate()
        self._request("basis", lambda: _list_basis_files(_find_from_client_dir(Path(project))), apply,
                      failed)

    def make_context(self):
        from gui.pages.stulz_calc_mapping_runtime import spec_selection
        signer, manager = self.owner._selected_signer(), self.owner._manager_profile()
        calc = Path(self.calc_path_text())
        return OfferContext(
            brand=DIRECTIONS.get(self.direction, ""), project_dir=Path(self.project_path_text()),
            template_path=Path(self.bindings.path(self.direction)), calc_path=calc,
            output_dir=calc.resolve().parent, client_name=self.client_edit.text().strip(),
            sheet_name=str(self.sheet_combo.currentData() or ""), pdf_dir=Path(self.spec_dir_edit.text().strip() or self.project_path_text()),
            signer_name=signer["name"], signer_position=signer["position"],
            manager_name=manager.name, manager_position=manager.position, manager_email=manager.email, manager_phone=manager.phone,
            spec_models=[spec_selection(row) for row in self.spec_rows],
            description_options={key: check.isChecked() for key, check in self.description_checks.items()},
            brand_options={"stulz_include_specifications": self.specifications_check.isChecked()},
        )

    def generate(self, *_args):
        if not self.generate_btn.isEnabled() or self.review is None:
            return
        review, selected = deepcopy(self.review), set(self.selected_keys)
        parameters, context = self.parameters(), self.make_context()
        current_source = (self.project_path_text(), self.calc_path_text(), context.sheet_name, self.direction)
        language = str(self.language_combo.currentData()) if self.direction == "dc_eltek" else "ru"
        self.remember_values()
        self._generating = True
        def saved(path):
            self._generating = False
            if current_source != (self.project_path_text(), self.calc_path_text(), str(self.sheet_combo.currentData() or ""), self.direction):
                self._update_generate()
                return
            self.last_output = Path(path)
            self.open_file_button.setEnabled(True)
            self.open_folder_button.setEnabled(True)
            self.status_label.setText("КП сформировано: " + str(path))
            self._update_generate()
        def failed(exc):
            self._generating = False
            if isinstance(exc, SourceChanged):
                self._invalidate()
                self.source_label.setText(str(exc))
            self.status_label.setText(str(exc))
            self._check_template()
            self._update_generate()
            QMessageBox.warning(self, "Не удалось сформировать КП", str(exc))
        self.generate_btn.run(self, lambda: generate_reviewed(review, selected, parameters, context, language=language), saved, failed)

    def _open_result(self, folder):
        if self.last_output:
            path = self.last_output.parent if folder else self.last_output
            QDesktopServices.openUrl(QUrl.fromLocalFile(str(path)))

    def remember_values(self):
        for key, value in dict(project=self.project_path_text(), client=self.client_edit.text().strip(),
                               calc=self.calc_path_text(), sheet=str(self.sheet_combo.currentData() or ""), direction=self.direction).items():
            self.settings.setValue("offer/" + key, value)
        if self.review is not None:
            state = dict(path=str(self.review.source.path), sheet=self.review.source.sheet,
                         digest=self.review.source.digest, direction=self.direction,
                         parameters=self.parameters(), selected=sorted(self.selected_keys), specs=self.spec_rows)
            self.settings.setValue("offer/reviewed_form", json.dumps(state, ensure_ascii=False))
        self.settings.setValue("offer/stulz_specs", self.specifications_check.isChecked())
        for key, check in self.description_checks.items():
            self.settings.setValue("stulz_description_options/" + key, check.isChecked())

    def _restore_parameters(self, review):
        try:
            state = json.loads(str(self.settings.value("offer/reviewed_form", "{}")))
        except (ValueError, TypeError):
            return
        if (state.get("path"), state.get("sheet"), state.get("digest"), state.get("direction")) != (
                str(review.source.path), review.source.sheet, review.source.digest, self.direction):
            return
        values = state.get("parameters", {})
        if self.direction == "dc_eltek":
            with QSignalBlocker(self.language_combo):
                self.language_combo.setCurrentIndex(max(0, self.language_combo.findData(values.get("language", "ru"))))
        for key, widget in (("currency", self.currency_combo), ("vat_included", self.vat_mode)):
            with QSignalBlocker(widget):
                index = widget.findData(values.get(key))
                if index >= 0:
                    widget.setCurrentIndex(index)
        if values.get("vat") is not None:
            with QSignalBlocker(self.vat_spin):
                self.vat_spin.setValue(values["vat"])
        for key, edit in (("delivery", self.delivery_edit), ("payment_terms", self.payment_edit),
                          ("delivery_time", self.delivery_time_edit), ("project_name", self.project_name_edit),
                          ("version", self.version_edit)):
            with QSignalBlocker(edit):
                edit.setText(str(values.get(key, "")))
        for key, check in self.service_checks.items():
            with QSignalBlocker(check):
                check.setChecked(bool(values.get(key)))
        self.selected_keys = set(state.get("selected", [])) & {item.key for item in review.items}
        self.spec_rows = list(state.get("specs", []))

    def _restore(self):
        project = str(self.settings.value("offer/project", "") or "")
        calc = str(self.settings.value("offer/calc", "") or "")
        client = str(self.settings.value("offer/client", "") or "")
        self._restored_sheet = str(self.settings.value("offer/sheet", "") or "")
        self.basis_files = []
        with QSignalBlocker(self.project_edit):
            self.project_edit.setText(project)
        self.client_edit.setText(client)
        if calc:
            self.set_calc_path(calc)

    def clear_cache(self):
        self._requests.clear()
        self.project_edit.setText("")
        self._project_changed()
        for key in ("project", "client", "calc", "sheet", "reviewed_form"):
            self.settings.remove("offer/" + key)
        self.settings.sync()
