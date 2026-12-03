from __future__ import annotations

from pathlib import Path

from gui.word_template_combo import load_word_templates
from gui.offer_button import OfferButton

from PySide6.QtCore import QSignalBlocker, Qt, QUrl
from PySide6.QtGui import QDesktopServices, QKeySequence, QShortcut
from PySide6.QtWidgets import (
    QComboBox,
    QDoubleSpinBox,
    QFileDialog,
    QGridLayout,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QMessageBox,
    QPushButton,
    QHeaderView,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

from core.manager_profile import find_manager_in_project
from core.riello_offer_word import (
    apply_riello_offer_terms,
    generate_riello_word_offer,
    read_riello_offer_calc,
    riello_sheet_names,
)
from gui.project_folder_selector import ProjectFolderSelector


def _calc_source(path: Path, sheet_name: str):
    stamp = path.stat()
    return path, sheet_name, stamp.st_mtime_ns, stamp.st_size


class _CalcChanged(ValueError):
    pass


class RielloOfferPage(QWidget):
    """Read one selected Excel sheet, review it, then create a Word offer."""

    def __init__(self, owner) -> None:
        super().__init__(owner)
        self.owner = owner
        self.settings = owner.settings
        self._updating_path_display = False

        self.project_dir_path = self._saved("riello_offer/project_dir", "")
        self.output_dir_path = self._saved("riello_offer/output_dir", "")

        self.project_selector = ProjectFolderSelector(
            owner,
            self.settings,
            settings_key="riello_offer/project_dir",
            available_brands=("Stulz", "Riello", "DC Eltek", "Generator", "HVAC", "Battery"),
            initial_path=self.project_dir_path,
            parent=self,
        )
        self.project_edit = self.project_selector.path_edit
        self._last_project_path = self.project_selector.project_path_text().strip()
        self.project_selector.projectSelected.connect(self._on_project_folder_selected)
        self.client_edit = QLineEdit(self._saved("riello_offer/client", self._saved("riello/client", "ТОО Example")))
        self.calc_combo = QComboBox()
        self.calc_combo.addItem("Выберите Excel-файл", "")
        self.sheet_combo = QComboBox()
        self.sheet_combo.addItem("Сначала выберите Excel-файл", "")
        self._parsed_source: tuple[Path, str, int, int] | None = None
        self._source_calc = None
        self.currency_combo = QComboBox()
        self.currency_combo.addItems(("EUR", "USD", "KZT", "CHF"))
        self.currency_combo.setCurrentIndex(-1)
        self.currency_combo.setEnabled(False)
        self.vat_spin = QDoubleSpinBox()
        self.vat_spin.setRange(0, 100)
        self.vat_spin.setDecimals(2)
        self.vat_spin.setSuffix(" %")
        self.vat_spin.setEnabled(False)
        self.template_combo = QComboBox()
        self.output_edit = QLineEdit(owner._display_dir(self.output_dir_path))
        self.output_edit.setToolTip(self.output_dir_path)
        self.status_label = QLabel("Выберите папку проекта, Excel-файл и лист.")
        self.status_label.setObjectName("Hint")
        self.status_label.setWordWrap(True)

        self._load_saved_paths()

        layout = QVBoxLayout(self)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(14)

        header = QHBoxLayout()
        titles = QVBoxLayout()
        title = QLabel("Riello: КП из выбранного Excel-листа")
        title.setObjectName("PageTitle")
        subtitle = QLabel(
            "Выберите папку проекта, Excel и лист. Нажмите «Разобрать лист», проверьте позиции, валюту и НДС, затем сформируйте КП."
        )
        subtitle.setObjectName("PageSubtitle")
        subtitle.setWordWrap(True)
        titles.addWidget(title)
        titles.addWidget(subtitle)
        self.generate_btn = OfferButton("Сформировать КП")
        self.generate_btn.setObjectName("PrimaryButton")
        self.generate_btn.setEnabled(False)
        self.generate_btn.clicked.connect(self.generate)
        header.addLayout(titles, stretch=1)
        header.addWidget(self.generate_btn, alignment=Qt.AlignTop)
        layout.addLayout(header)

        layout.addWidget(self.project_selector.widget)

        files_card = owner._card("Riello: файлы и параметры КП")
        files_grid = QGridLayout()
        files_card.layout().addLayout(files_grid)
        files_grid.setColumnStretch(1, 1)
        files_grid.setVerticalSpacing(12)
        files_grid.setHorizontalSpacing(10)
        owner._add_row(files_grid, 0, "Клиент", self.client_edit, None, None)
        owner._add_row(files_grid, 1, "Excel-файл", self.calc_combo, "Выбрать", self.browse_calc_file)
        owner._add_row(files_grid, 2, "Лист Excel", self.sheet_combo, None, None)
        owner._add_row(files_grid, 3, "Валюта КП", self.currency_combo, None, None)
        owner._add_row(files_grid, 4, "НДС КП", self.vat_spin, None, None)
        owner._add_row(files_grid, 5, "Word-шаблон", self.template_combo, None, None)
        owner._add_row(files_grid, 6, "Папка результата", self.output_edit, "Выбрать", self.browse_output_dir)
        layout.addWidget(files_card)

        preview_card = owner._card("Предварительный лист КП")
        preview_top = QHBoxLayout()
        preview_top.addStretch(1)
        self.updated_label = QLabel("")
        self.updated_label.setObjectName("Hint")
        self.refresh_btn = QPushButton("Разобрать лист")
        self.refresh_btn.setObjectName("GhostButton")
        self.refresh_btn.clicked.connect(self.refresh_preview)
        preview_top.addWidget(self.updated_label)
        preview_top.addWidget(self.refresh_btn)
        preview_card.layout().addLayout(preview_top)

        self.preview_label = QLabel("Данные появятся после разбора выбранного листа.")
        self.preview_label.setWordWrap(True)
        self.preview_label.setTextInteractionFlags(Qt.TextSelectableByMouse)
        self.preview_label.setAlignment(Qt.AlignLeft | Qt.AlignTop)
        self.preview_label.setSizePolicy(self.preview_label.sizePolicy().horizontalPolicy(), self.preview_label.sizePolicy().verticalPolicy())
        preview_card.layout().addWidget(self.preview_label)
        self.preview_table = QTableWidget(0, 6)
        self.preview_table.setHorizontalHeaderLabels(("№", "Модель", "Код", "Кол-во", "Цена за ед.", "Сумма"))
        self.preview_table.setEditTriggers(QTableWidget.NoEditTriggers)
        self.preview_table.setAlternatingRowColors(True)
        self.preview_table.horizontalHeader().setSectionResizeMode(1, QHeaderView.Stretch)
        for col in (0, 2, 3, 4, 5):
            self.preview_table.horizontalHeader().setSectionResizeMode(col, QHeaderView.ResizeToContents)
        preview_card.layout().addWidget(self.preview_table)
        preview_card.layout().addWidget(self.status_label)
        layout.addWidget(preview_card)
        layout.addStretch(1)

        self.project_selector.pathEdited.connect(self._on_project_text_changed)
        self.project_edit.editingFinished.connect(self._on_project_path_committed)
        self.client_edit.textChanged.connect(self._remember_and_refresh)
        self.calc_combo.currentIndexChanged.connect(self._on_calc_changed)
        self.sheet_combo.currentIndexChanged.connect(self._invalidate_preview)
        self.currency_combo.currentIndexChanged.connect(self._on_offer_terms_changed)
        self.vat_spin.valueChanged.connect(self._on_offer_terms_changed)
        self.template_combo.currentTextChanged.connect(self.remember_values)
        self.output_edit.textChanged.connect(self._on_output_text_changed)

        self.refresh_shortcut = QShortcut(QKeySequence("F5"), self)
        self.refresh_shortcut.activated.connect(self.refresh_preview)

        self.scan_project(force=False)

    def _saved(self, key: str, default: str) -> str:
        value = self.settings.value(key, default)
        return str(value) if value is not None else default

    @staticmethod
    def _money(value: float) -> str:
        return f"{value:,.2f}".replace(",", "\u00a0").replace(".", ",")

    def _set_saved(self, key: str, value: str) -> None:
        self.settings.setValue(key, value)

    def _path_from_combo(self, combo: QComboBox) -> str:
        if combo is self.calc_combo and not combo.currentData():
            return ""
        return self.owner._path_from_combo(combo)

    def _set_line_path(self, line_edit: QLineEdit, path_text: str) -> None:
        if line_edit is self.project_edit:
            self._updating_path_display = True
            try:
                self.project_selector.set_project_path(path_text)
            finally:
                self._updating_path_display = False
            return
        self._updating_path_display = True
        self.owner._set_line_path(line_edit, path_text, is_file=False)
        self._updating_path_display = False

    def project_path_text(self) -> str:
        return self.project_selector.project_path_text()

    def output_path_text(self) -> str:
        return self.output_dir_path or self.output_edit.toolTip() or self.output_edit.text().strip()

    def _load_saved_paths(self) -> None:
        calc = self._saved("riello_offer/calc_path", "")
        if calc and Path(calc).is_file():
            self.owner._add_path_item(self.calc_combo, calc, is_file=True)
            self.calc_combo.setCurrentIndex(1)
        self._load_sheets(self._saved("riello_offer/sheet_name", ""))
        load_word_templates(self.template_combo, "riello", self._saved("riello_offer/template_path", ""))

    def remember_values(self) -> None:
        self._set_saved("riello_offer/project_dir", self.project_path_text())
        self._set_saved("riello_offer/client", self.client_edit.text().strip())
        self._set_saved("riello_offer/calc_path", self._path_from_combo(self.calc_combo))
        self._set_saved("riello_offer/sheet_name", str(self.sheet_combo.currentData() or ""))
        self._set_saved("riello_offer/template_path", self._path_from_combo(self.template_combo))
        self._set_saved("riello_offer/output_dir", self.output_path_text())
        self.settings.sync()

    def _remember_and_refresh(self, *_args) -> None:
        self.remember_values()
        self._on_offer_terms_changed()

    def _on_project_text_changed(self) -> None:
        if not self._updating_path_display:
            self.project_dir_path = self.project_edit.text().strip()
            self.project_edit.setToolTip(self.project_dir_path)
        self._invalidate_preview()

    def _on_project_path_committed(self) -> None:
        path = self.project_path_text().strip()
        if path and path != self._last_project_path and Path(path).is_dir():
            self._on_project_folder_selected(self._last_project_path, path)

    def _on_output_text_changed(self) -> None:
        if not self._updating_path_display:
            self.output_dir_path = self.output_edit.text().strip()
            self.output_edit.setToolTip(self.output_dir_path)
        self.remember_values()

    def browse_project_dir(self) -> None:
        self.project_selector.browse()

    def _on_project_folder_selected(self, _old_project: str, path: str) -> None:
        self.project_dir_path = path
        self._last_project_path = path
        self.calc_combo.blockSignals(True)
        self.calc_combo.clear()
        self.calc_combo.addItem("Выберите Excel-файл", "")
        self.calc_combo.blockSignals(False)
        self._load_sheets()
        self._invalidate_preview()
        self.autofill_client(force=True)
        # A newly selected project must never inherit the previous project's
        # output folder from QSettings.  The Calc and the resulting КП belong
        # to the project selected in this action.
        self.output_dir_path = self.project_selector.project_info().output_dir
        self._set_line_path(self.output_edit, self.output_dir_path)
        self.autofill_manager(force=False)
        self.scan_project(force=True)

    def browse_calc_file(self) -> None:
        current = self._path_from_combo(self.calc_combo)
        start = str(Path(current).parent) if current else self.project_path_text()
        path, _ = QFileDialog.getOpenFileName(self, "Выберите Excel-файл Riello", start, "Excel (*.xlsx *.xlsm)")
        if not path:
            return
        with QSignalBlocker(self.calc_combo):
            self._select_combo_path(self.calc_combo, path)
        self._on_calc_changed()

    def _load_sheets(self, preferred: str = "") -> None:
        self.sheet_combo.blockSignals(True)
        self.sheet_combo.clear()
        path = self._path_from_combo(self.calc_combo)
        self.sheet_combo.addItem("Выберите лист Excel" if path else "Сначала выберите Excel-файл", "")
        if path:
            try:
                for name in riello_sheet_names(path):
                    self.sheet_combo.addItem(name, name)
                index = self.sheet_combo.findData(preferred)
                if index > 0:
                    self.sheet_combo.setCurrentIndex(index)
            except Exception as exc:
                self.status_label.setText(f"Не удалось открыть Excel: {exc}")
        self.sheet_combo.blockSignals(False)

    def _on_calc_changed(self, *_args) -> None:
        self._load_sheets()
        self._invalidate_preview()

    def _invalidate_preview(self, *_args) -> None:
        self._parsed_source = None
        self._source_calc = None
        self.generate_btn.setEnabled(False)
        self.currency_combo.blockSignals(True)
        self.currency_combo.setCurrentIndex(-1)
        self.currency_combo.setEnabled(False)
        self.currency_combo.blockSignals(False)
        self.vat_spin.blockSignals(True)
        self.vat_spin.setValue(0)
        self.vat_spin.setEnabled(False)
        self.vat_spin.blockSignals(False)
        self.preview_table.setRowCount(0)
        self.preview_label.setText("Данные появятся после разбора выбранного листа.")
        self.updated_label.clear()
        self.remember_values()

    def browse_output_dir(self) -> None:
        path = QFileDialog.getExistingDirectory(self, "Выберите папку результата", self.output_path_text() or self.project_path_text())
        if not path:
            return
        self.output_dir_path = path
        self._set_line_path(self.output_edit, path)
        self.remember_values()

    def _select_combo_path(self, combo: QComboBox, path: str) -> None:
        index = self.owner._find_combo_path(combo, path)
        if index < 0:
            self.owner._add_path_item(combo, path, is_file=True)
            index = combo.count() - 1
        combo.setCurrentIndex(index)

    def scan_project(self, force: bool = False) -> None:
        text = self.project_path_text().strip()
        root = Path(text) if text else None
        if root is None or not root.exists():
            return
        def apply_if_current(found: dict[str, list[Path]]) -> None:
            if self.project_path_text().strip() == text:
                self._apply_project_scan(found)
        self.project_selector.scan_async(apply_if_current, force=force)

    def _apply_project_scan(self, found: dict[str, list[Path]]) -> None:

        old_calc = self._path_from_combo(self.calc_combo)
        self.calc_combo.blockSignals(True)
        try:
            self.calc_combo.clear()
            self.calc_combo.addItem("Выберите Excel-файл", "")
            excel_files = list(found.get("excel", []))
            excel_files.sort(key=lambda p: ("riello" not in p.name.lower(), -p.stat().st_mtime))
            for path in excel_files:
                self.owner._add_path_item(self.calc_combo, str(path), is_file=True)
            old_index = self.owner._find_combo_path(self.calc_combo, old_calc) if old_calc else -1
            if old_index >= 0:
                self.calc_combo.setCurrentIndex(old_index)
            else:
                self.calc_combo.setCurrentIndex(0)
        finally:
            self.calc_combo.blockSignals(False)
        self._load_sheets()
        self._invalidate_preview()
        if not self.output_path_text():
            self.output_dir_path = self.project_selector.project_info().output_dir
            self._set_line_path(self.output_edit, self.output_dir_path)
        self.remember_values()

    def autofill_client(self, force: bool = False) -> None:
        client = self.project_selector.client_name()
        # Some UPS projects have geography folders between 02_Projects and
        # the customer. The nearest company-named folder is more reliable.
        for part in reversed(Path(self.project_path_text()).parts):
            if any(mark in part.upper() for mark in ("ООО ", "ТОО ", "АО ", "ИП ")):
                client = part.removeprefix("01_").removeprefix("02_")
                break
        if not client:
            return
        current = self.client_edit.text().strip()
        if force or not current or current == "ТОО Example":
            self.client_edit.setText(client)

    def autofill_manager(self, force: bool = False) -> None:
        if not force and self.owner._has_saved_manager_profile():
            return
        root = Path(self.project_path_text())
        if not root.exists():
            return
        profile = find_manager_in_project(root)
        if profile.is_empty():
            return
        self.owner._set_manager_profile(profile)

    def refresh_preview(self) -> None:
        from datetime import datetime

        project_text = self.project_path_text().strip()
        if not project_text or not Path(project_text).is_dir():
            self._invalidate_preview()
            self.status_label.setText("Сначала выберите доступную папку проекта.")
            return
        calc_text = self._path_from_combo(self.calc_combo).strip()
        if not calc_text:
            self._invalidate_preview()
            self.status_label.setText("Выберите Excel-файл.")
            return
        sheet_name = str(self.sheet_combo.currentData() or "")
        if not sheet_name:
            self._invalidate_preview()
            self.status_label.setText("Выберите лист Excel.")
            return
        try:
            if not Path(calc_text).resolve().is_relative_to(Path(project_text).resolve()):
                raise ValueError("Excel-файл должен находиться в выбранной папке проекта.")
            calc_path = Path(calc_text)
            source = _calc_source(calc_path, sheet_name)
            calc = read_riello_offer_calc(calc_path, sheet_name)
            if _calc_source(calc_path, sheet_name) != source:
                raise _CalcChanged("Excel изменился во время чтения. Разберите лист ещё раз.")
            self._source_calc = calc
            self.currency_combo.blockSignals(True)
            self.currency_combo.setCurrentText(calc.currency)
            self.currency_combo.setEnabled(True)
            self.currency_combo.blockSignals(False)
            self.vat_spin.blockSignals(True)
            self.vat_spin.setValue(calc.vat_rate or 0)
            self.vat_spin.setEnabled(True)
            self.vat_spin.blockSignals(False)
            self._render_preview(calc)
            self._parsed_source = source
            self.generate_btn.setEnabled(True)
            self.updated_label.setText(f"Обновлено: {datetime.now():%d.%m.%Y %H:%M:%S}")
        except Exception as exc:
            self._invalidate_preview()
            self.preview_label.setText(f"Не удалось разобрать выбранный лист:\n{exc}")
            self.status_label.setText("Исправьте файл или выберите другой лист.")

    def _on_offer_terms_changed(self, *_args) -> None:
        if self._source_calc is None or self.currency_combo.currentIndex() < 0:
            return
        try:
            calc = apply_riello_offer_terms(
                self._source_calc,
                currency=self.currency_combo.currentText(),
                vat_rate=self.vat_spin.value(),
            )
            self._render_preview(calc)
        except Exception as exc:
            self.generate_btn.setEnabled(False)
            self.status_label.setText(f"Ошибка параметров КП: {exc}")

    def _render_preview(self, calc) -> None:
        client = self.client_edit.text().strip() or "-"
        vat = "не указан"
        if calc.vat_rate is not None:
            vat = f"{calc.vat_rate:g}% (сумма {self._money(calc.vat_amount or 0)} {calc.currency})"
        lines = [
            f"Заказчик: {client}",
            f"Источник: {calc.path.name} / {calc.sheet_name}",
            f"Условия поставки: {calc.delivery_terms or calc.ddp_label or 'не указаны'}",
            f"НДС в валюте КП: {vat}",
            f"Валюта КП: {calc.currency}",
            f"Итого: {self._money(calc.ddp_total if calc.ddp_total is not None else calc.source_total)} {calc.currency}",
        ]
        if calc.exchange_rate is not None:
            lines.insert(3, f"Курс в расчёте: {calc.exchange_rate:g}")
        if calc.source_vat_rate:
            lines.insert(4, f"НДС на исходном этапе: {calc.source_vat_rate:g}% "
                         f"({self._money(calc.source_vat_amount or 0)} {calc.source_currency})")
        if calc.warnings:
            lines.extend(calc.warnings)
        self.preview_label.setText("\n".join(lines))
        self.preview_table.setRowCount(len(calc.items))
        for row_no, item in enumerate(calc.items):
            values = (str(row_no + 1), item.model, item.code,
                      f"{item.qty:g}", f"{self._money(item.unit_price)} {calc.currency}",
                      f"{self._money(item.total)} {calc.currency}")
            for col, value in enumerate(values):
                self.preview_table.setItem(row_no, col, QTableWidgetItem(value))
        self.status_label.setText(
            f"Лист разобран: {len(calc.items)} поз. Валюта меняет обозначение; при изменении НДС суммы пересчитываются."
        )

    def generate(self) -> None:
        if not self.generate_btn.isEnabled():
            return
        calc_path = Path(self._path_from_combo(self.calc_combo))
        sheet_name = str(self.sheet_combo.currentData() or "")
        template_path = Path(self._path_from_combo(self.template_combo))
        output_dir = Path(self.output_path_text())
        if not self.output_path_text().strip():
            QMessageBox.warning(self, "Riello", "Выберите папку результата.")
            return

        self.remember_values()
        signer = self.owner._selected_signer()
        manager = self.owner._manager_profile()
        reviewed = self._parsed_source
        source_calc = self._source_calc
        currency = self.currency_combo.currentText()
        vat_rate = self.vat_spin.value()
        client = self.client_edit.text().strip() or "Client"

        def write_offer():
            try:
                source = _calc_source(calc_path, sheet_name)
            except OSError as exc:
                raise _CalcChanged(f"Не удалось проверить выбранный файл Excel:\n{exc}") from exc
            if reviewed != source or source_calc is None:
                raise _CalcChanged("Расчёт изменился. Разберите лист ещё раз и проверьте предварительные данные.")
            return generate_riello_word_offer(
                calc_path=calc_path,
                sheet_name=sheet_name,
                source_calc=source_calc,
                currency_override=currency,
                vat_override=vat_rate,
                template_path=template_path,
                output_dir=output_dir,
                client_name=client,
                signer_name=signer.get("name", ""),
                signer_position=signer.get("position", ""),
                manager_name=manager.name,
                manager_position=manager.position,
                manager_email=manager.email,
                manager_phone=manager.phone,
            )

        def saved(output):
            self.status_label.setText(f"КП сформировано: {output.name}")
            answer = QMessageBox.question(
                self,
                "Riello",
                f"КП сформировано:\n{output}\n\nОткрыть файл?",
                QMessageBox.Yes | QMessageBox.No,
                QMessageBox.Yes,
            )
            if answer == QMessageBox.Yes:
                QDesktopServices.openUrl(QUrl.fromLocalFile(str(output)))

        def failed(exc):
            if isinstance(exc, _CalcChanged):
                self._invalidate_preview()
                self.status_label.setText(str(exc))
                QMessageBox.warning(self, "Riello", str(exc))
            else:
                QMessageBox.critical(self, "Ошибка формирования КП Riello", str(exc))

        self.generate_btn.run(self, write_offer, saved, failed)

    def clear_cache(self) -> None:
        for key in (
            "riello_offer/project_dir",
            "riello_offer/client",
            "riello_offer/calc_path",
            "riello_offer/sheet_name",
            "riello_offer/template_path",
            "riello_offer/output_dir",
        ):
            self.settings.remove(key)
        load_word_templates(self.template_combo, "riello")
        self.settings.sync()

    def on_settings_changed(self) -> None:
        self._invalidate_preview()
