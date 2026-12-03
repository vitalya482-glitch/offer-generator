"""Regression scenarios for the unified screen, using real Qt jobs and DOCX output."""
import os
os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

from contextlib import ExitStack
from pathlib import Path
from tempfile import TemporaryDirectory
from threading import Event
import sys
import time
import unittest
from unittest.mock import patch

from docx import Document
from PySide6.QtCore import QSettings
from PySide6.QtGui import QFontDatabase
from PySide6.QtWidgets import QApplication, QMainWindow, QMessageBox

from gui.main_window import run_gui
from test_offer_workflow import document_text, make_calc


class ProjectSwitchTest(unittest.TestCase):
    def test_documents_follow_visible_project(self):
        app = QApplication.instance() or QApplication([])
        if os.name == "nt" and app.platformName() == "offscreen":
            for font in ("segoeui.ttf", "segoeuib.ttf", "seguisb.ttf"):
                QFontDatabase.addApplicationFont(str(Path(os.environ["WINDIR"]) / "Fonts" / font))
        errors = []
        def wait_for(condition):
            deadline = time.monotonic() + 15
            app.processEvents()
            while not condition() and time.monotonic() < deadline:
                app.processEvents()
                time.sleep(0.005)
            self.assertTrue(condition(), "Qt job did not finish: " + str(errors))

        with TemporaryDirectory() as directory, ExitStack() as stack:
            root = Path(directory).resolve()
            project_a, project_b = [root / "02_Projects" / name for name in ("ClientA", "ClientB")]
            calc_a = make_calc(project_a / "Sales" / "A.xlsx", "ClientA-product")
            calc_b = make_calc(project_b / "Sales" / "B.xlsx", "ClientB-product")
            settings = QSettings(str(root / "settings.ini"), QSettings.IniFormat)
            settings.setValue("output_dir", str(project_a / "wrong"))
            stack.enter_context(patch("PySide6.QtCore.QSettings", return_value=settings))
            stack.enter_context(patch.object(sys, "excepthook", side_effect=lambda typ, exc, tb: errors.append(str(exc))))
            for method in ("warning", "information", "critical"):
                stack.enter_context(patch.object(QMessageBox, method, return_value=0))

            def exercise():
                window = next(w for w in app.topLevelWidgets() if isinstance(w, QMainWindow) and w.isVisible())
                window._load_active_page()
                wait_for(lambda: getattr(window, "offer_page", None) and not window._background_jobs)
                page = window.offer_page
                def settled():
                    return not window._background_jobs and not page._read_timer.isActive()
                def enable_vat():
                    if page.vat_spin.value() < 0:
                        page.vat_spin.setValue(0)
                    page.vat_mode.setCurrentIndex(2)
                self.assertEqual([window.brand_tabs.tabText(i) for i in range(2)], ["Собрать КП", "Собрать Calc"])
                self.assertEqual(window.brand_tabs.count(), 2)
                self.assertFalse(hasattr(page, "template_combo"))
                self.assertFalse(hasattr(page, "output_edit"))
                for width, height, wide, panel, parallel in (
                    (1920, 1000, False, True, True), (1600, 900, True, True, False),
                    (800, 540, False, False, False), (2560, 1080, True, True, True),
                    (1260, 760, True, False, False),
                ):
                    window.resize(width, height)
                    app.processEvents()
                    self.assertEqual(page._wide, wide)
                    self.assertEqual(page.side_scroll.isVisible(), panel)
                    self.assertEqual(page.direction_card.isAncestorOf(page.generate_btn), panel)
                    self.assertEqual(page.project_card.y() == page.preview_card.y(), parallel)
                    self.assertLess(page.project_card.mapTo(window, page.project_card.rect().topLeft()).x()
                                    - window.sidebar_scroll.width(), 40)
                    wait_for(lambda: page.scroll.horizontalScrollBar().maximum() == 0)
                    self.assertTrue(window.rect().contains(page.generate_btn.mapTo(window, page.generate_btn.rect().center())))
                    self.assertEqual(page.project_edit.mapTo(page, page.project_edit.rect().center()).y()
                                     == page.client_edit.mapTo(page, page.client_edit.rect().center()).y(), wide)
                self.assertTrue(page.preview_table.isHidden())
                page.project_edit.setText(str(project_b))
                page.set_calc_path(calc_b)
                wait_for(lambda: page.review is not None and settled())
                self.assertEqual(page.review.direction, "")
                self.assertIn("ClientB-product", page.source_label.text() + page.preview_table.item(0, 1).text())
                self.assertFalse(page.generate_btn.isEnabled())
                page.select_direction("stulz")
                wait_for(lambda: page.review is not None and settled())
                page.specifications_check.setChecked(False)
                enable_vat()
                self.assertTrue(page.generate_btn.isEnabled(), page.status_label.text())
                self.assertEqual(sum(button.isChecked() for button in page.direction_buttons.values()), 1)

                from gui.pages import offer_page
                write = offer_page.generate_reviewed
                release = Event()
                def blocked(*args, **kwargs):
                    if not release.wait(5):
                        raise TimeoutError("GUI did not animate during generation")
                    return write(*args, **kwargs)
                with patch.object(offer_page, "generate_reviewed", side_effect=blocked) as writer:
                    page.generate_btn.click()
                    try:
                        self.assertFalse(page.generate_btn.isEnabled())
                        self.assertFalse(page.generate_btn.icon().isNull())
                        frame = page.generate_btn.icon().cacheKey()
                        wait_for(lambda: page.generate_btn.icon().cacheKey() != frame)
                        page.generate_btn.click()
                    finally:
                        release.set()
                    wait_for(settled)
                    writer.assert_called_once()
                output = page.last_output
                self.assertEqual(output.parent, calc_b.parent)
                self.assertIn("ClientB-product", document_text(output))
                self.assertFalse(list(project_a.rglob("*.docx")))
                self.assertTrue(page.generate_btn.icon().isNull())
                stat = calc_b.stat()
                os.utime(calc_b, ns=(stat.st_atime_ns, stat.st_mtime_ns + 1_000_000_000))
                page.generate()
                wait_for(settled)
                self.assertIsNone(page.review)
                self.assertEqual(list(calc_b.parent.glob("*.docx")), [output])

                # Deliver a newer read first, then an old success and error.
                jobs = []
                with patch.object(window, "run_background", side_effect=lambda *args: jobs.append(args)):
                    page.project_edit.setText(str(project_a))
                    page.set_calc_path(calc_a)
                    sheets_a = jobs[-1]
                    sheets_a[1](sheets_a[0]())
                    page.refresh_preview()
                    read_a = jobs[-1]
                    page.project_edit.setText(str(project_b))
                    page.set_calc_path(calc_b)
                    sheets_b = jobs[-1]
                    sheets_b[1](sheets_b[0]())
                    page.refresh_preview()
                    read_b = jobs[-1]
                    read_b[1](read_b[0]())
                    current = page.review
                    read_a[1](read_a[0]())
                    read_a[2](OSError("old connection failed"))
                    sheets_a[1](["Old sheet"])
                self.assertIs(page.review, current)
                self.assertEqual(page.calc_path_text(), str(calc_b))
                self.assertNotIn("ClientA", page.source_label.text())
                self.assertEqual(page.sheet_combo.currentData(), "Calc")

                # Sheet and file changes must immediately block stale generation.
                page.sheet_combo.setCurrentIndex(page.sheet_combo.findData("Other"))
                self.assertFalse(page.generate_btn.isEnabled())
                wait_for(lambda: page.review is not None and settled())
                self.assertEqual(page.review.items[0].total, 600)
                self.assertIn("other", page.preview_table.item(0, 1).text())
                second_calc = make_calc(calc_b.parent / "B2.xlsx", "Second Calc product")
                page.set_calc_path(second_calc)
                self.assertFalse(page.generate_btn.isEnabled())
                wait_for(lambda: page.review is not None and settled())
                self.assertEqual(page.review.source.path, second_calc)
                self.assertIn("Second Calc product", page.preview_table.item(0, 1).text())

                page.set_calc_path(calc_b)
                page.select_direction("hvac")
                wait_for(lambda: page.review is not None and settled())
                enable_vat()
                page.generate_btn.click()
                wait_for(settled)
                self.assertIsNotNone(page.last_output, page.status_label.text())
                text = document_text(page.last_output)
                self.assertIn("ClientB-product", text)
                self.assertNotIn("ClientA-product", text)

                # Settings: cancel does not change binding; Save applies an external file.
                from gui.settings_dialog import SettingsDialog
                from core.template_bindings import TemplateBindings
                external = root / "external template.docx"
                document = Document(TemplateBindings(settings).path("dc_eltek"))
                document.add_paragraph("Custom template used")
                document.save(external)
                original = TemplateBindings(settings).path("dc_eltek")
                dialog = SettingsDialog(window)
                dialog.template_edits["dc_eltek"].setText(str(external))
                dialog.reject()
                wait_for(settled)
                self.assertEqual(TemplateBindings(settings).path("dc_eltek"), original)
                dialog = SettingsDialog(window)
                self.assertEqual(len(dialog.template_edits), 7)
                self.assertIn("data_center", dialog.template_edits)
                dialog.template_edits["dc_eltek"].setText(str(external))
                dialog.accept()
                dialog.apply_to_owner()
                page.select_direction("dc_eltek")
                wait_for(lambda: page.review is not None and settled())
                enable_vat()
                page.language_combo.setCurrentIndex(1)
                page.generate_btn.click()
                wait_for(settled)
                self.assertIn("_EN.docx", page.last_output.name)
                text = document_text(page.last_output)
                self.assertIn("Custom template used", text)
                self.assertIn("ClientB-product", text)
                self.assertIn("COMMERCIAL OFFER", text)
                self.assertIn("advance payment", text)

                page.payment_edit.setText("Manual payment 42%")
                page.remember_values()
                from gui.pages.offer_page import OfferPage
                restored = OfferPage(window)
                wait_for(lambda: restored.review is not None and not window._background_jobs and not restored._read_timer.isActive())
                self.assertEqual(restored.payment_edit.text(), "Manual payment 42%")
                self.assertEqual(restored.client_edit.text(), "ClientB")
                self.assertEqual(restored.direction, "dc_eltek")
                self.assertEqual(restored.language_combo.currentData(), "en")
                restored.set_calc_path(second_calc)
                wait_for(lambda: restored.review is not None and not window._background_jobs and not restored._read_timer.isActive())
                self.assertNotEqual(restored.payment_edit.text(), "Manual payment 42%")
                restored.close()

                # Compatible user-entered terms survive direction changes on this source.
                page.select_direction("hvac")
                wait_for(lambda: page.review is not None and settled())
                self.assertEqual(page.payment_edit.text(), "Manual payment 42%")

                page.select_direction("data_center")
                from test_data_center import row_calc
                net_calc = calc_b.parent / "Data Center.xlsx"
                row_calc(net_calc)
                page.set_calc_path(net_calc)
                wait_for(lambda: page.review is not None and settled())
                self.assertIn("data_center", page.direction_buttons)
                self.assertTrue(page.stulz_controls.isHidden())
                self.assertTrue(page.hvac_controls.isHidden())
                self.assertLess(page.vat_spin.value(), 0)
                page.vat_mode.setCurrentIndex(page.vat_mode.findData(True))
                self.assertFalse(page.generate_btn.isEnabled())
                self.assertIn("укажите ставку", page.vat_hint_label.text())
                page.vat_mode.setCurrentIndex(page.vat_mode.findData(False))
                self.assertTrue(page.vat_hint_label.isHidden())
                self.assertTrue(page.generate_btn.isEnabled(), page.warnings_label.text())
                page.generate_btn.click()
                wait_for(settled)
                self.assertEqual(page.last_output.parent, Path(page.calc_path_text()).parent)
                self.assertIn("эксклюзивный дистрибьютор STULZ в Республике Казахстан.", document_text(page.last_output))
                self.assertEqual(len(Document(page.last_output).tables), 2)
                window.grab().save(str(root / "data-center-window.png"))

                for direction in ("battery", "genset"):
                    page.select_direction(direction)
                    wait_for(settled)
                    self.assertFalse(page.generate_btn.isEnabled())
                    self.assertIn("не подключено", page.status_label.text())

                # Calc tools still load, but cannot expose the removed offer forms.
                window.brand_tabs.setCurrentIndex(1)
                window._load_active_page()
                wait_for(lambda: getattr(window, "calc_page", None) and not window._background_jobs)
                workspace = window.calc_page
                workspace._load_active()
                wait_for(lambda: "Stulz" in workspace.pages and not window._background_jobs)
                stulz = workspace.pages["Stulz"]
                self.assertTrue(stulz.tabs.isTabVisible(0))
                self.assertFalse(stulz.tabs.isTabVisible(1))
                self.assertGreaterEqual(stulz.calc_models_table.columnCount(), 5)
                workspace.select_brand("Riello")
                wait_for(lambda: "Riello" in workspace.pages and not window._background_jobs)
                self.assertEqual(workspace.pages["Riello"].tabs.count(), 2)
                self.assertIsNone(workspace.pages["Riello"].offer_page)

                window._clear_cache()
                wait_for(settled)
                self.assertEqual(TemplateBindings(settings).path("dc_eltek"), str(external))
                self.assertEqual(page.project_path_text(), "")
                self.assertIsNone(page.review)
                self.assertFalse(page.generate_btn.isEnabled())
                self.assertEqual(errors, [])
                window.close()

            stack.enter_context(patch.object(QApplication, "exec", side_effect=exercise))
            run_gui()
