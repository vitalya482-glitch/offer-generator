from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path

from core.pdf_parsers.stulz_calc_pdf import parse_stulz_calc_totals, spec_pdf_priority


@dataclass(frozen=True)
class StulzSpecEntry:
    """One physical STULZ specification set discovered from a Calc or OrderSpec PDF.

    Important: entries are intentionally NOT grouped by model. The same model can
    legitimately appear several times in one project (for example for different
    cities or different configurations). The parent directory of Calc.pdf is the
    boundary of one specification set.
    """

    key: str
    model: str
    quantity: float
    calc_pdf: Path
    source_dir: Path
    source_label: str
    unit_list_price: float | None = None
    total_list_price: float | None = None
    unit_purchase_price: float | None = None
    total_purchase_price: float | None = None
    currency: str = ""


def _format_model(value: str) -> str:
    return (value or "").replace(" ", "").strip()


def _source_label(root: Path, source_dir: Path) -> str:
    try:
        relative = source_dir.relative_to(root)
        text = str(relative)
        if text and text != ".":
            return text
    except Exception:
        pass
    return source_dir.name or str(source_dir)


def load_stulz_spec_entry(
    calc_pdf: str | Path | None,
    root: str | Path | None = None,
) -> StulzSpecEntry | None:
    """Parse one explicitly selected STULZ Calc PDF into a catalog entry.

    Unlike automatic discovery this function does not require "calc" in the
    filename. It is therefore suitable for the GUI's manual file picker.
    """

    if not calc_pdf:
        return None

    path = Path(calc_pdf)
    if not path.is_file() or path.suffix.lower() != ".pdf":
        return None

    try:
        totals = parse_stulz_calc_totals(path)
    except Exception:
        return None

    model = _format_model(getattr(totals, "model", ""))
    if not model:
        return None

    raw_qty = getattr(totals, "quantity", None)
    try:
        quantity = float(raw_qty) if raw_qty not in (None, "") else 1.0
    except Exception:
        quantity = 1.0
    if quantity <= 0:
        quantity = 1.0

    source_dir = path.parent
    label_root = Path(root) if root else source_dir.parent
    try:
        key = str(path.resolve()).lower()
    except Exception:
        key = str(path).lower()

    return StulzSpecEntry(
        key=key,
        model=model,
        quantity=quantity,
        calc_pdf=path,
        source_dir=source_dir,
        source_label=_source_label(label_root, source_dir),
        unit_list_price=getattr(totals, "unit_list_price", None),
        total_list_price=getattr(totals, "total_list_price", None),
        unit_purchase_price=getattr(totals, "unit_purchase_price", None),
        total_purchase_price=getattr(totals, "total_purchase_price", None),
        currency=str(getattr(totals, "currency", "") or "").upper(),
    )


def discover_stulz_spec_entries(
    spec_dir: str | Path | None, *, include_order_specs: bool = True,
) -> list[StulzSpecEntry]:
    """Discover STULZ specification sets below *spec_dir*.

    Each Calc PDF remains a separate entry. For offers, OrderSpec can supply
    the options when the same model has no Calc PDF in its physical folder.
    """

    if not spec_dir:
        return []

    root = Path(spec_dir)
    if not root.exists():
        return []

    entries: list[StulzSpecEntry] = []
    priced_models: set[tuple[Path, str]] = set()
    for calc_pdf in sorted(root.rglob("*.pdf"), key=lambda p: (spec_pdf_priority(p), p)):
        priority = spec_pdf_priority(calc_pdf)
        if not priority or (priority == 2 and not include_order_specs) or not calc_pdf.is_file():
            continue

        entry = load_stulz_spec_entry(calc_pdf, root=root)
        if entry is not None:
            identity = (entry.source_dir, entry.model.casefold())
            if priority == 1:
                priced_models.add(identity)
            elif identity in priced_models:
                continue
            entries.append(entry)

    return entries


def restored_spec_dir(saved: str, inferred: str) -> str:
    """Expand a legacy leaf selection when its inferred parent contains more models."""
    if not saved or not Path(saved).is_dir():
        return inferred
    current = Path(saved)
    parent = Path(inferred)
    if inferred and current != parent and current.resolve().is_relative_to(parent.resolve()):
        if len(discover_stulz_spec_entries(parent)) > len(discover_stulz_spec_entries(current)):
            return inferred
    return saved


def _install_data_refresh_controls(widget: object) -> None:
    """Add explicit disk refresh controls to the STULZ preview card.

    The refresh button and F5 intentionally re-read the already selected Excel
    workbook and specification PDFs without forcing the user to reselect the
    project. This is useful while the calculation is being edited in parallel.
    """

    if getattr(widget, "_stulz_data_refresh_installed", False):
        return

    try:
        from PySide6.QtCore import Qt
        from PySide6.QtGui import QKeySequence, QShortcut
        from PySide6.QtWidgets import QHBoxLayout, QLabel, QPushButton

        preview = getattr(widget, "preview", None)
        if preview is None:
            return

        card = preview.parentWidget()
        layout = card.layout() if card is not None else None
        if layout is None:
            return

        title_item = layout.takeAt(0)
        title_widget = title_item.widget() if title_item is not None else None

        title_row = QHBoxLayout()
        title_row.setContentsMargins(0, 0, 0, 0)
        title_row.setSpacing(10)
        if title_widget is not None:
            title_row.addWidget(title_widget)
        title_row.addStretch(1)

        refreshed_label = QLabel()
        refreshed_label.setObjectName("Hint")
        title_row.addWidget(refreshed_label)

        refresh_button = QPushButton("↻ Обновить")
        refresh_button.setObjectName("GhostButton")
        refresh_button.setToolTip("Перечитать Excel и спецификации с диска (F5)")
        refresh_button.setMinimumWidth(120)
        title_row.addWidget(refresh_button)

        layout.insertLayout(0, title_row)

        def refresh_from_disk() -> None:
            widget.load_offer_sheets()  # type: ignore[attr-defined]

        refresh_button.clicked.connect(refresh_from_disk)

        refresh_shortcut = QShortcut(QKeySequence("F5"), widget)
        refresh_shortcut.setContext(Qt.WidgetWithChildrenShortcut)
        refresh_shortcut.activated.connect(refresh_from_disk)

        # Keep Python/Qt references alive for the lifetime of the STULZ page.
        setattr(widget, "_stulz_data_refresh_button", refresh_button)
        setattr(widget, "_stulz_data_refresh_label", refreshed_label)
        setattr(widget, "_stulz_data_refresh_shortcut", refresh_shortcut)
        setattr(widget, "_stulz_data_refresh_callback", refresh_from_disk)
        setattr(widget, "_stulz_data_refresh_installed", True)

    except Exception:
        return


def install_page_methods(page_class) -> None:
    from gui.pages.stulz_page_runtime import StulzPage as RuntimeStulzPage

    for method_name in (
        "_row_metadata",
        "_row_key",
        "current_spec_model_state",
        "selected_spec_models",
        "_scan_calc_pdf_models",
        "_manual_spec_files",
        "_manual_spec_models",
        "_ensure_manual_spec_controls",
        "_ensure_description_options_controls",
        "_on_description_option_changed",
        "_update_manual_mode_label",
        "browse_manual_spec_files",
        "clear_manual_spec_files",
        "open_spec_preview",
        "_short_source_label",
        "refresh_spec_models",
    ):
        setattr(page_class, method_name, getattr(RuntimeStulzPage, method_name))
