from __future__ import annotations

import sys
from importlib import import_module
from pathlib import Path
from typing import TYPE_CHECKING

if TYPE_CHECKING:
    from core.manager_profile import ManagerProfile
from core.project_scanner import clear_scan_cache
from core.runtime_paths import app_icon_path
from gui.ui_style import fit_window, stylesheet, ui_scale

APP_FOOTER = """
Направления: Stulz · Riello · DC Eltek · Battery · HVAC · Genset · Data Center
Разработчик: Литвинов Виталий Константинович
"""

SIGNERS = {
    "saniya": {
        "name": "Сания Санаткызы",
        "position": "Коммерческий директор",
    },
    "alisher": {
        "name": "Анаркулов Алишер",
        "position": "Исполнительный директор",
    },
}


def run_gui() -> None:
    try:
        from PySide6.QtCore import QObject, QRunnable, Qt, QSettings, QThreadPool, QTimer, Signal
        from PySide6.QtGui import QFont, QIcon
        from PySide6.QtWidgets import (
            QApplication,
            QButtonGroup,
            QComboBox,
            QDialog,
            QFrame,
            QGridLayout,
            QHBoxLayout,
            QLabel,
            QLineEdit,
            QMainWindow,
            QMessageBox,
            QPushButton,
            QProgressBar,
            QRadioButton,
            QScrollArea,
            QSizePolicy,
            QSpacerItem,
            QTabWidget,
            QVBoxLayout,
            QWidget,
        )
    except Exception as exc:  # pragma: no cover
        raise RuntimeError("Для запуска GUI установите PySide6: pip install PySide6") from exc

    class _BackgroundSignals(QObject):
        completed = Signal(object, object, object, object, object)

    class _BackgroundTask(QRunnable):
        def __init__(self, task, success_callback, error_callback) -> None:
            super().__init__()
            self.task = task
            self.success_callback = success_callback
            self.error_callback = error_callback
            self.signals = _BackgroundSignals()

        def run(self) -> None:
            try:
                result = self.task()
                error = None
            except Exception as exc:
                result = None
                error = exc
            self.signals.completed.emit(
                self, result, error, self.success_callback, self.error_callback
            )

    class OfferGeneratorWindow(QMainWindow):
        """Главное окно: только каркас приложения и общие сервисы.

        Вся рабочая область справа принадлежит страницам КП и Calc. MainWindow не
        хранит поля проекта, расчета, шаблонов и не формирует КП — страницы сами
        собирают свои формы, контексты и кнопки действий.
        """

        def __init__(self) -> None:
            super().__init__()
            self.settings = QSettings("SAM Group", "SAM Offer Generator")
            self.setWindowTitle("SAM Offer Generator")
            available = self.screen().availableGeometry()
            self.setMinimumSize(min(740, available.width() - 32), min(460, available.height() - 64))

            icon_path = app_icon_path()
            if icon_path.exists():
                self.setWindowIcon(QIcon(str(icon_path)))

            self._updating_path_display = False
            self._base_font_size = 10
            self._last_scale = 0.0
            self._responsive_widgets: list[QWidget] = []
            self._background_jobs: set[_BackgroundTask] = set()
            self._page_imports: set[int] = set()
            self._loading_count = 0
            self._loading_frames = ("◐", "◓", "◑", "◒")
            self._loading_frame_index = 0
            self._loading_timer = QTimer(self)
            self._loading_timer.setInterval(120)
            self._loading_timer.timeout.connect(self._animate_loading)

            # Данные исполнителя — общие для всех страниц и редактируются в настройках.
            self.manager_name_edit = QLineEdit(self._saved("manager_name", ""))
            self.manager_position_edit = QLineEdit(self._saved("manager_position", ""))
            self.manager_email_edit = QLineEdit(self._saved("manager_email", ""))
            self.manager_phone_edit = QLineEdit(self._saved("manager_phone", ""))

            self.signer_group = QButtonGroup(self)
            self.signer_saniya_radio = QRadioButton("Сания Санаткызы\nКоммерческий директор")
            self.signer_alisher_radio = QRadioButton("Анаркулов Алишер\nИсполнительный директор")

            for radio in (self.signer_saniya_radio, self.signer_alisher_radio):
                radio.setObjectName("SidebarRadio")
                self.signer_group.addButton(radio)
                self._responsive_widgets.append(radio)

            if self._saved("signer_key", "saniya") == "alisher":
                self.signer_alisher_radio.setChecked(True)
            else:
                self.signer_saniya_radio.setChecked(True)

            self.signer_saniya_radio.toggled.connect(self._on_signer_changed)
            self.signer_alisher_radio.toggled.connect(self._on_signer_changed)

            self._build_ui()
            geometry = self.settings.value("window/geometry")
            if not geometry or not self.restoreGeometry(geometry):
                fit_window(self, 1260, 840)

        # ------------------------- общие настройки -------------------------
        def _saved(self, key: str, default: str) -> str:
            value = self.settings.value(key, default)
            return str(value) if value is not None else default

        def _clear_cache(self) -> None:
            # Главный экран не знает, какие поля хранит бренд. Он сбрасывает общий кэш
            # сканирования и просит каждую страницу очистить свои данные.
            clear_scan_cache()
            persistent = {key: self.settings.value(key) for key in self.settings.allKeys()
                          if key.startswith("offer_templates/") or key in
                          {"calc_template_path", "calc_template_dir", "calc_template_sheet"}}
            for key in (
                "project_dir",
                "output_dir",
                "calc_path",
                "template_path",
                "sheet_name",
                "spec_dir",
                "template_dir",
                "calc_template_path",
                "calc_template_dir",
            ):
                self.settings.remove(key)

            for page in self._all_brand_pages():
                if hasattr(page, "clear_cache"):
                    try:
                        page.clear_cache()
                    except Exception:
                        pass

            for key in self.settings.allKeys():
                if key.startswith(("dc_eltek_", "hvac/", "battery/", "genset/", "riello/",
                                   "riello_offer/", "riello_calc/", "stulz/offer_", "calc_")):
                    self.settings.remove(key)
            # Also clear project state on a page which has never been opened.
            for key in ("offer/project", "offer/client", "offer/calc", "offer/sheet", "offer/reviewed_form"):
                self.settings.remove(key)
            for key, value in persistent.items():
                self.settings.setValue(key, value)
            self.settings.sync()
            self._notify_pages_settings_changed()

        def _open_settings_dialog(self) -> None:
            from gui.settings_dialog import SettingsDialog

            dialog = SettingsDialog(self)
            if dialog.exec() == QDialog.Accepted:
                dialog.apply_to_owner()

        def _check_updates(self) -> None:
            try:
                from core.lvk_updater_launcher import LVKUpdaterError, start_lvk_update_check

                # Проверка выполняется в отдельном процессе. Главное окно не
                # закрывается. Если обновление найдено и пользователь согласен,
                # LVKUpdater сам штатно закроет приложение перед заменой файлов.
                start_lvk_update_check()
            except LVKUpdaterError as exc:
                QMessageBox.warning(self, "Обновления", str(exc))
            except Exception as exc:
                QMessageBox.critical(self, "Обновления", f"Ошибка запуска обновлятора: {exc}")

        # ------------------------- общие данные -------------------------
        def _manager_profile(self) -> ManagerProfile:
            from core.manager_profile import ManagerProfile

            return ManagerProfile(
                name=self.manager_name_edit.text().strip(),
                position=self.manager_position_edit.text().strip(),
                email=self.manager_email_edit.text().strip(),
                phone=self.manager_phone_edit.text().strip(),
            )

        def _set_manager_profile(self, profile: ManagerProfile) -> None:
            self.manager_name_edit.setText(profile.name)
            self.manager_position_edit.setText(profile.position)
            self.manager_email_edit.setText(profile.email)
            self.manager_phone_edit.setText(profile.phone)

        def _save_manager_profile(self) -> None:
            profile = self._manager_profile()
            self.settings.setValue("manager_name", profile.name)
            self.settings.setValue("manager_position", profile.position)
            self.settings.setValue("manager_email", profile.email)
            self.settings.setValue("manager_phone", profile.phone)
            self.settings.setValue("manager_profile_locked", "1")
            self.settings.sync()
            self._notify_pages_settings_changed()

        def _has_saved_manager_profile(self) -> bool:
            locked = self._saved("manager_profile_locked", "") == "1"
            saved = any(
                self._saved(key, "").strip()
                for key in ("manager_name", "manager_position", "manager_email", "manager_phone")
            )
            return locked or saved

        def _selected_signer_key(self) -> str:
            return "alisher" if self.signer_alisher_radio.isChecked() else "saniya"

        def _selected_signer(self) -> dict[str, str]:
            return SIGNERS[self._selected_signer_key()]

        def _on_signer_changed(self) -> None:
            self.settings.setValue("signer_key", self._selected_signer_key())
            self.settings.sync()
            self._notify_pages_settings_changed()

        # ------------------------- точки подключения страниц -------------------------
        def _all_brand_pages(self) -> list[QWidget]:
            return [
                page
                for page in (
                    getattr(self, "offer_page", None),
                    getattr(self, "calc_page", None),
                )
                if page is not None
            ]

        def _active_brand_page(self):
            if not hasattr(self, "brand_tabs"):
                return None
            return self.brand_tabs.currentWidget()

        def _notify_pages_settings_changed(self) -> None:
            for page in self._all_brand_pages():
                if hasattr(page, "on_settings_changed"):
                    try:
                        page.on_settings_changed()
                    except Exception:
                        pass

        def current_project_dir(self) -> str:
            page = self._active_brand_page()
            if page is not None and hasattr(page, "project_path_text"):
                try:
                    return str(page.project_path_text())
                except Exception:
                    pass
            return self._saved("project_dir", "")

        def _brand_for_tab_index(self, index: int) -> str:
            if hasattr(self, "brand_tabs") and 0 <= index < self.brand_tabs.count():
                return self.brand_tabs.tabText(index)
            return "Stulz"

        def _tab_index_for_brand(self, brand: str) -> int:
            return 1 if brand == "Собрать Calc" else 0

        def _select_tab_for_brand(self, brand: str) -> None:
            if self.brand_tabs.currentIndex() == 1 and getattr(self, "calc_page", None):
                self.calc_page.select_brand(brand)
            elif getattr(self, "offer_page", None):
                from core.template_bindings import direction_id
                self.offer_page.select_direction(direction_id(brand))

        def run_background(self, task, on_success, on_error=None) -> None:
            """Выполняет файловую подготовку вне GUI-потока и показывает индикатор."""
            worker = _BackgroundTask(task, on_success, on_error)
            worker.signals.completed.connect(self._on_background_completed)
            self._background_jobs.add(worker)
            self._loading_count += 1
            self._update_loading_indicator()
            QThreadPool.globalInstance().start(worker)

        def _on_background_completed(self, worker, result, error, on_success, on_error) -> None:
            self._background_jobs.discard(worker)
            try:
                if error is None:
                    on_success(result)
                elif on_error:
                    on_error(error)
                else:
                    QMessageBox.warning(self, "Ошибка загрузки", str(error))
            except Exception as exc:
                QMessageBox.warning(self, "Ошибка загрузки", str(exc))
            finally:
                self._loading_count = max(0, self._loading_count - 1)
                self._update_loading_indicator()

        def _animate_loading(self) -> None:
            self._loading_frame_index = (self._loading_frame_index + 1) % len(self._loading_frames)
            self.loading_spinner.setText(self._loading_frames[self._loading_frame_index])

        def _update_loading_indicator(self) -> None:
            if not hasattr(self, "loading_indicator"):
                return
            is_loading = self._loading_count > 0
            self.loading_indicator.setVisible(is_loading)
            if is_loading and not self._loading_timer.isActive():
                self._loading_timer.start()
            elif not is_loading:
                self._loading_timer.stop()

        def _on_brand_tab_changed(self, index: int) -> None:
            self.settings.setValue("workflow_tab", str(index))
            self.settings.sync()
            # Give Qt time to paint the selected placeholder before importing
            # Excel/PDF/Word dependencies and restoring the page's project.
            QTimer.singleShot(50, self._load_active_page)

        def _load_active_page(self) -> None:
            index = self.brand_tabs.currentIndex()
            module_name, class_name, attribute = self._page_specs[index]
            if getattr(self, attribute, None) is not None:
                return
            if index in self._page_imports:
                return
            self._page_imports.add(index)
            def load():
                from core.template_bindings import TemplateBindings
                TemplateBindings(self.settings).migrate()
                return getattr(import_module(module_name), class_name)
            self.run_background(
                load,
                lambda page_class: self._finish_page_load(index, attribute, page_class),
                lambda exc: self._show_page_load_error(index, exc),
            )

        def _show_page_load_error(self, index: int, error: Exception) -> None:
            if index < self.brand_tabs.count():
                label = self.brand_tabs.widget(index).findChild(QLabel)
                if label:
                    label.setText(f"Не удалось загрузить страницу: {error}")
            self._page_imports.discard(index)

        def _finish_page_load(self, index: int, attribute: str, page_class) -> None:
            self._page_imports.discard(index)
            if index >= self.brand_tabs.count():
                return
            placeholder = self.brand_tabs.widget(index)
            label = placeholder.findChild(QLabel)
            try:
                page = page_class(self)
            except Exception as exc:
                if label:
                    label.setText(f"Не удалось загрузить страницу: {exc}")
                return
            setattr(self, attribute, page)
            title = self.brand_tabs.tabText(index)
            selected_index = self.brand_tabs.currentIndex()
            self.brand_tabs.blockSignals(True)
            try:
                self.brand_tabs.removeTab(index)
                self.brand_tabs.insertTab(index, page, title)
                self.brand_tabs.setCurrentIndex(selected_index)
            finally:
                self.brand_tabs.blockSignals(False)
            placeholder.deleteLater()
            self._apply_responsive_metrics(force=True)

        # ------------------------- UI helpers for pages -------------------------
        def _display_file(self, path_text: str) -> str:
            return Path(path_text).name if path_text else ""

        def _display_dir(self, path_text: str) -> str:
            if not path_text:
                return ""
            p = Path(path_text)
            return p.name or path_text

        def _path_from_combo(self, combo: QComboBox) -> str:
            data = combo.currentData()
            return str(data) if data else combo.currentText().strip()

        def _add_path_item(self, combo: QComboBox, path_text: str, is_file: bool = True) -> None:
            full = str(path_text)
            display = self._display_file(full) if is_file else self._display_dir(full)
            combo.addItem(display, full)
            index = combo.count() - 1
            combo.setItemData(index, full, Qt.ToolTipRole)

        def _find_combo_path(self, combo: QComboBox, path_text: str) -> int:
            full = str(path_text)
            for i in range(combo.count()):
                if str(combo.itemData(i) or combo.itemText(i)) == full:
                    return i
            return -1

        def _set_line_path(self, line_edit: QLineEdit, path_text: str, is_file: bool = False) -> None:
            full = str(path_text)
            display = self._display_file(full) if is_file else self._display_dir(full)
            self._updating_path_display = True
            line_edit.setText(display)
            self._updating_path_display = False
            line_edit.setToolTip(full)

        def _add_row(self, grid: QGridLayout, row: int, label: str, widget, button_text: str | None, command) -> None:
            lab = QLabel(label)
            lab.setObjectName("FormLabel")
            lab.setMinimumWidth(110)
            lab.setSizePolicy(QSizePolicy.Minimum, QSizePolicy.Fixed)

            widget.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Fixed)
            widget.setMinimumWidth(0)
            if isinstance(widget, QComboBox):
                widget.setMinimumContentsLength(1)
                widget.setSizeAdjustPolicy(QComboBox.AdjustToMinimumContentsLengthWithIcon)
            self._responsive_widgets.append(widget)

            grid.addWidget(lab, row, 0)
            grid.addWidget(widget, row, 1)

            if button_text:
                btn = QPushButton(button_text)
                btn.setObjectName("GhostButton")
                btn.setMinimumWidth(92)
                btn.setSizePolicy(QSizePolicy.Fixed, QSizePolicy.Fixed)
                if command:
                    btn.clicked.connect(command)
                self._responsive_widgets.append(btn)
                grid.addWidget(btn, row, 2)
            else:
                grid.setColumnMinimumWidth(2, 92)

        def _card(self, title: str, action=None) -> QFrame:
            frame = QFrame()
            frame.setObjectName("Card")
            layout = QVBoxLayout(frame)
            layout.setContentsMargins(14, 10, 14, 12)
            layout.setSpacing(7)
            label = QLabel(title)
            label.setObjectName("CardTitle")
            if action is None:
                layout.addWidget(label)
            else:
                header = QHBoxLayout()
                header.addWidget(label, 1)
                header.addWidget(action)
                layout.addLayout(header)
            return frame

        # ------------------------- layout/styling -------------------------
        def _build_ui(self) -> None:
            central = QWidget()
            root = QHBoxLayout(central)
            root.setContentsMargins(0, 0, 0, 0)
            root.setSpacing(0)

            self.sidebar = QFrame()
            self.sidebar.setObjectName("Sidebar")
            side = QVBoxLayout(self.sidebar)
            side.setContentsMargins(12, 16, 12, 14)
            side.setSpacing(7)

            brand = QLabel("SAM GROUP")
            brand.setObjectName("Brand")
            title = QLabel("Offer Generator")
            title.setObjectName("SideTitle")
            subtitle = QLabel("Коммерческие предложения и расчёты из данных проекта")
            subtitle.setObjectName("SideSubtitle")
            subtitle.setWordWrap(True)

            self.settings_btn = QPushButton("Настройки")
            self.settings_btn.setObjectName("Badge")
            self.settings_btn.clicked.connect(self._open_settings_dialog)
            self._responsive_widgets.append(self.settings_btn)

            self.update_btn = QPushButton("Обновления")
            self.update_btn.setObjectName("Badge")
            self.update_btn.clicked.connect(self._check_updates)
            self._responsive_widgets.append(self.update_btn)

            side.addWidget(brand)
            side.addWidget(title)
            side.addWidget(subtitle)
            side.addSpacing(6)
            side.addWidget(self.settings_btn)
            side.addWidget(self.update_btn)
            side.addSpacing(6)

            signer_title = QLabel("Подписант")
            signer_title.setObjectName("SidebarSectionTitle")
            side.addWidget(signer_title)
            side.addWidget(self.signer_saniya_radio)
            side.addWidget(self.signer_alisher_radio)
            side.addSpacerItem(QSpacerItem(20, 12, QSizePolicy.Minimum, QSizePolicy.Expanding))

            footer = QLabel(APP_FOOTER)
            footer.setObjectName("SidebarFooter")
            footer.setWordWrap(True)
            side.addWidget(footer)

            self.content = QFrame()
            self.content.setObjectName("Content")
            content_layout = QVBoxLayout(self.content)
            content_layout.setContentsMargins(34, 28, 34, 28)
            content_layout.setSpacing(18)

            self.brand_tabs = QTabWidget()
            self.brand_tabs.setObjectName("BrandTabs")
            self.brand_tabs.tabBar().setObjectName("WorkflowBar")
            self.brand_tabs.setDocumentMode(True)

            self._page_specs = (
                ("gui.pages.offer_page", "OfferPage", "offer_page"),
                ("gui.pages.calc_workspace", "CalcWorkspace", "calc_page"),
            )
            for title in ("Собрать КП", "Собрать Calc"):
                placeholder = QWidget()
                layout = QVBoxLayout(placeholder)
                label = QLabel(f"Загрузка {title}…")
                label.setAlignment(Qt.AlignCenter)
                layout.addWidget(label)
                self.brand_tabs.addTab(placeholder, title)
            self.brand_tabs.setCurrentIndex(1 if self._saved("workflow_tab", "0") == "1" else 0)
            self.brand_tabs.currentChanged.connect(self._on_brand_tab_changed)

            self.loading_indicator = QWidget()
            loading_layout = QHBoxLayout(self.loading_indicator)
            loading_layout.setContentsMargins(12, 4, 12, 4)
            loading_layout.setSpacing(10)
            self.loading_spinner = QLabel(self._loading_frames[0])
            self.loading_spinner.setMinimumWidth(24)
            self.loading_spinner.setAlignment(Qt.AlignCenter)
            self.loading_spinner.setStyleSheet("font-size: 18px; color: #d71920; font-weight: 700;")
            loading_layout.addWidget(self.loading_spinner)
            loading_text = QLabel("Идёт загрузка")
            loading_text.setStyleSheet("color: #34445a; font-weight: 600;")
            loading_layout.addWidget(loading_text)
            self.loading_progress = QProgressBar()
            self.loading_progress.setRange(0, 0)
            self.loading_progress.setTextVisible(False)
            self.loading_progress.setFixedWidth(150)
            self.loading_progress.setMaximumHeight(10)
            loading_layout.addWidget(self.loading_progress)
            loading_layout.addStretch(1)
            self.loading_indicator.setVisible(False)
            content_layout.addWidget(self.loading_indicator)

            content_layout.addWidget(self.brand_tabs)

            self.sidebar_scroll = QScrollArea()
            self.sidebar_scroll.setObjectName("SidebarScroll")
            self.sidebar_scroll.setWidgetResizable(True)
            self.sidebar_scroll.setFrameShape(QFrame.NoFrame)
            self.sidebar_scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
            self.sidebar_scroll.setVerticalScrollBarPolicy(Qt.ScrollBarAsNeeded)
            self.sidebar_scroll.setWidget(self.sidebar)

            root.addWidget(self.sidebar_scroll)
            root.addWidget(self.content, stretch=1)
            self.setCentralWidget(central)
            self._apply_responsive_metrics(force=True)

        def _ui_scale(self) -> float:
            return ui_scale(self.width(), self.height())

        def _apply_responsive_metrics(self, force: bool = False) -> None:
            scale = self._ui_scale()
            if not force and abs(scale - self._last_scale) < 0.03:
                return
            self._last_scale = scale

            self.sidebar_scroll.setFixedWidth(168 if scale < 1 else 188)

            content_margin_x = int(16 * scale)
            content_margin_y = int(10 * scale)
            self.content.layout().setContentsMargins(
                content_margin_x,
                content_margin_y,
                content_margin_x,
                content_margin_y,
            )
            self.content.layout().setSpacing(6)

            widget_h = int(28 * scale)
            for widget in self._responsive_widgets:
                widget.setMinimumHeight(widget_h)

            self._apply_style(scale)
            for page in self._all_brand_pages():
                if hasattr(page, "apply_responsive_metrics"):
                    try:
                        page.apply_responsive_metrics(scale)
                    except Exception:
                        pass

        def resizeEvent(self, event) -> None:  # noqa: N802 - Qt API name
            super().resizeEvent(event)
            self._apply_responsive_metrics()

        def _apply_brand_tabs_style(self) -> None:
            if not hasattr(self, "brand_tabs"):
                return
            self.brand_tabs.setStyleSheet(
                """
                QTabBar#WorkflowBar::tab {
                    color: #344054;
                    background: transparent;
                    padding: 6px 14px;
                    border-bottom: 2px solid #D9DEE6;
                }
                QTabBar#WorkflowBar::tab:selected {
                    color: #D71920;
                    font-weight: 800;
                    border-bottom: 2px solid #D71920;
                }
                """
            )

        def _apply_style(self, scale: float | None = None) -> None:
            scale = scale if scale is not None else self._ui_scale()
            app = QApplication.instance()
            if app:
                app.setFont(QFont("Segoe UI", max(9, int(10 * scale))))
            self.setStyleSheet(stylesheet(scale))
            # Apply the brand-tab override last so the selected tab stays red
            # even after the global responsive stylesheet is refreshed.
            self._apply_brand_tabs_style()

        def closeEvent(self, event) -> None:  # noqa: N802 - Qt API name
            for page in self._all_brand_pages():
                if hasattr(page, "remember_values"):
                    try:
                        page.remember_values()
                    except Exception:
                        pass
            # Страницы сохраняют собственные поля, а выбранная вкладка
            # принадлежит главному окну и фиксируется последней.
            self.settings.setValue("workflow_tab", str(self.brand_tabs.currentIndex()))
            self.settings.setValue("window/geometry", self.saveGeometry())
            self.settings.setValue("signer_key", self._selected_signer_key())
            self.settings.sync()
            super().closeEvent(event)

    app = QApplication.instance() or QApplication(sys.argv)
    icon_path = app_icon_path()
    if icon_path.exists():
        app.setWindowIcon(QIcon(str(icon_path)))
    window = OfferGeneratorWindow()
    window.show()
    QTimer.singleShot(50, window._load_active_page)
    app.exec()
