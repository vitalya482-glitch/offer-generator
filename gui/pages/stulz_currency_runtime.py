from __future__ import annotations

from pathlib import Path
import re

from openpyxl import load_workbook
from PySide6.QtWidgets import QComboBox, QGridLayout

from core.excel_reader import parse_stulz_calc


_SUPPORTED_CURRENCIES = {"KZT", "EUR", "USD"}
_KZT_RATE_THRESHOLD = 10.0
_RATE_LABEL_MARKERS = (
    "rate of currency",
    "currency rate",
    "exchange rate",
    "курс валют",
    "курс",
)
_MONEY_TOTAL_LABEL_MARKERS = (
    "price + margin",
    "total per quantity",
    "total per unit",
    "total",
    "итого",
    "сумма",
    "ddp",
    "dap",
    "exw",
    "fca",
    "cpt",
    "cip",
)


def _plain(value: object) -> str:
    return str(value or "").replace("\xa0", " ").strip()


def _norm_text(value: object) -> str:
    text = _plain(value).lower().replace("ё", "е")
    text = re.sub(r"[\r\n\t]+", " ", text)
    return re.sub(r"\s+", " ", text).strip()


def _currency_from_text(value: object) -> str:
    raw = _plain(value)
    if not raw:
        return ""
    text = _norm_text(raw)

    if "₸" in raw or re.search(r"(?:^|[^a-zа-я0-9])(kzt|тенге|тг)(?:$|[^a-zа-я0-9])", text):
        return "KZT"
    if "€" in raw or re.search(r"(?:^|[^a-zа-я0-9])(eur|euro|евро)(?:$|[^a-zа-я0-9])", text):
        return "EUR"
    if "$" in raw or re.search(r"(?:^|[^a-zа-я0-9])(usd|доллар(?:ов|а|ы)?)(?:$|[^a-zа-я0-9])", text):
        return "USD"
    return ""


def _currency_from_number_format(value: object) -> str:
    """Detect currency from Excel number format text.

    Excel can store visible currency symbols in several ways:
      * # ##0,00 "€"
      * # ##0,00 [$€-409]
      * # ##0,00 [$₸-kk-KZ]
      * # ##0,00 [$KZT]
      * # ##0,00 [$?-kk-KZ]  (old Office/fonts may show tenge as '?')

    The function checks EUR/KZT before USD because Excel currency format tokens
    often contain a literal "$" as part of bracket syntax, e.g. [$€-409].
    """

    raw = _plain(value)
    if not raw:
        return ""
    text = _norm_text(raw)

    if (
        "₸" in raw
        or "₮" in raw
        or re.search(r"(?:^|[^a-zа-я0-9])(kzt|тенге|тг)(?:$|[^a-zа-я0-9])", text)
        or "kk-kz" in text
        or "kk_kz" in text
    ):
        return "KZT"
    if "€" in raw or re.search(r"(?:^|[^a-zа-я0-9])(eur|euro|евро)(?:$|[^a-zа-я0-9])", text):
        return "EUR"
    if re.search(r"(?:^|[^a-zа-я0-9])(usd|доллар(?:ов|а|ы)?)(?:$|[^a-zа-я0-9])", text):
        return "USD"

    # A plain dollar sign is USD only when no other currency marker was found.
    if "$" in raw:
        return "USD"
    return ""


def _number(value: object) -> float | None:
    if value is None or isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        return float(value)
    text = _plain(value)
    if not text:
        return None
    text = text.replace(" ", "").replace(",", ".").replace("%", "")
    text = re.sub(r"[^0-9.+\-]", "", text)
    if not text or text in {"+", "-", ".", "+.", "-."}:
        return None
    try:
        return float(text)
    except Exception:
        return None


def _is_rate_label(value: object) -> bool:
    text = _norm_text(value)
    return bool(text) and any(marker in text for marker in _RATE_LABEL_MARKERS)


def _is_money_total_label(value: object) -> bool:
    text = _norm_text(value)
    if not text:
        return False
    if "total exw for us" in text:
        return False
    return any(marker in text for marker in _MONEY_TOTAL_LABEL_MARKERS)


def _detect_exchange_rate_from_sheet(rows) -> float | None:
    for row in rows[:120]:
        for col, cell in enumerate(row[:60]):
            if _is_rate_label(cell.value):
                for value_cell in row[col + 1:60]:
                    rate = _number(value_cell.value)
                    if rate is not None and rate > 0:
                        return rate
                break
    return None


def _row_currencies(row) -> set[str]:
    found = set()
    for cell in row:
        for currency in (_currency_from_number_format(cell.number_format), _currency_from_text(cell.value)):
            if currency:
                found.add(currency)
    return found


def _detect_currency_from_money_rows(rows) -> str:
    found = set()
    for row in rows:
        if any(_is_money_total_label(cell.value) for cell in row[:12]):
            found.update(_row_currencies(row))
    return next(iter(found)) if len(found) == 1 else ""


def _detect_currency_from_sheet_scan(rows) -> str:
    found = set()
    for row in rows[:140]:
        found.update(_row_currencies(row))
    return next(iter(found)) if len(found) == 1 else ""


def _resolve_currency(rate: float | None, detected: str) -> str:
    if rate is not None and rate > _KZT_RATE_THRESHOLD:
        # A high exchange rate in SAM STULZ calculations means the customer price
        # is in tenge. If the total rows explicitly say another currency, do not
        # guess silently.
        return "KZT" if detected in {"", "KZT"} else ""

    if detected:
        return detected

    if rate is not None and abs(rate - 1.0) <= 0.01:
        return "EUR"

    return ""


def detect_stulz_currency(calc_path: str | Path, sheet_name: str | None) -> str:
    """Detect the customer currency of a STULZ Excel calculation.

    Priority:
      1) high Rate of currency (>10) => KZT, unless total rows conflict;
      2) Excel number formats / explicit currency in final money rows;
      3) explicit currency markers elsewhere on the selected sheet;
      4) Rate of currency = 1 with no currency markers => EUR.
    """

    path = Path(calc_path)
    if not path.exists() or path.suffix.lower() not in {".xlsx", ".xlsm"}:
        return ""

    parsed_rate: float | None = None
    try:
        calc = parse_stulz_calc(path, sheet_name or None)
        parsed_rate = float(getattr(calc, "exchange_rate", 1) or 1)
    except Exception:
        parsed_rate = None

    workbook = None
    try:
        workbook = load_workbook(path, read_only=True, data_only=True, keep_links=False)
        if sheet_name and sheet_name in workbook.sheetnames:
            ws = workbook[sheet_name]
        else:
            ws = workbook[workbook.sheetnames[0]]

        # Random cell access on a read-only worksheet reparses its XML from
        # the beginning. Read the bounded range once, retaining cell formats.
        rows = list(ws.iter_rows(max_row=min(ws.max_row or 180, 180),
                                 max_col=min(ws.max_column or 100, 100)))
        rate = parsed_rate
        if rate is None:
            rate = _detect_exchange_rate_from_sheet(rows)

        # Prefer an explicit marker in the selected sheet title when there is no
        # high-rate KZT signal.
        title_currency = _currency_from_text(ws.title)
        if title_currency:
            resolved = _resolve_currency(rate, title_currency)
            if resolved:
                return resolved

        money_rows_currency = _detect_currency_from_money_rows(rows)
        resolved = _resolve_currency(rate, money_rows_currency)
        if resolved:
            return resolved

        sheet_currency = _detect_currency_from_sheet_scan(rows)
        resolved = _resolve_currency(rate, sheet_currency)
        if resolved:
            return resolved

        return ""
    except Exception:
        return ""
    finally:
        if workbook is not None:
            try:
                workbook.close()
            except Exception:
                pass


def _find_files_grid(widget: object) -> QGridLayout | None:
    client_edit = getattr(widget, "client_edit", None)
    card = client_edit.parentWidget() if client_edit is not None else None
    layout = card.layout() if card is not None else None
    if layout is None:
        return None

    for index in range(layout.count()):
        child = layout.itemAt(index).layout()
        if isinstance(child, QGridLayout):
            return child
    return None


def _move_grid_row(grid: QGridLayout, old_row: int, new_row: int) -> None:
    for col in range(3):
        item = grid.itemAtPosition(old_row, col)
        if item is None:
            continue
        widget = item.widget()
        if widget is None:
            continue
        grid.removeWidget(widget)
        grid.addWidget(widget, new_row, col)


def _currency_source_key(self) -> str:
    try:
        calc_path = self._path_from_combo(self.offer_calc_combo).strip()
    except Exception:
        calc_path = ""
    sheet = self.offer_sheet_combo.currentText().strip()
    return f"{calc_path}|{sheet}"


def currency_value(self) -> str:
    combo = getattr(self, "currency_combo", None)
    if combo is None:
        return ""
    return str(combo.currentData() or "").upper().strip()


def _set_currency_value(self, value: str) -> None:
    combo = getattr(self, "currency_combo", None)
    if combo is None:
        return
    value = (value or "").upper().strip()
    setattr(self, "_stulz_setting_currency_programmatically", True)
    try:
        for index in range(combo.count()):
            if str(combo.itemData(index) or "").upper().strip() == value:
                combo.setCurrentIndex(index)
                return
        combo.setCurrentIndex(0)
    finally:
        setattr(self, "_stulz_setting_currency_programmatically", False)


def _save_detected_currency(self, source_key: str, value: str) -> None:
    _set_currency_value(self, value)
    self._stulz_currency_source_key = source_key
    self.settings.setValue("stulz_currency", value)
    self.settings.setValue("stulz_currency_source_key", source_key)


def _on_currency_changed(self, *_args) -> None:
    if getattr(self, "_stulz_setting_currency_programmatically", False):
        return
    source_key = _currency_source_key(self)
    self._stulz_currency_source_key = source_key
    try:
        self.settings.setValue("stulz_currency", currency_value(self))
        self.settings.setValue("stulz_currency_source_key", source_key)
        self.settings.sync()
    except Exception:
        pass
    try:
        self.refresh_preview()
    except Exception:
        pass


def _ensure_currency_control(self) -> None:
    if getattr(self, "_stulz_currency_control_installed", False):
        return

    grid = _find_files_grid(self)
    if grid is None:
        return

    # Existing rows are: 0 client, 1 Excel, 2 sheet, 3 Word, 4 specs, 5 output.
    # Move the lower rows down and insert Currency directly after the Excel sheet.
    for row in (5, 4, 3):
        _move_grid_row(grid, row, row + 1)

    combo = QComboBox()
    combo.addItem("Не указана", "")
    combo.addItem("KZT", "KZT")
    combo.addItem("EUR", "EUR")
    combo.addItem("USD", "USD")
    combo.setToolTip(
        "Валюта коммерческого предложения. Определяется автоматически из выбранного Calc; "
        "если определить нельзя — выберите вручную."
    )
    self.owner._add_row(grid, 3, "Валюта", combo, None, None)
    combo.currentIndexChanged.connect(self._on_stulz_currency_changed)

    self.currency_combo = combo
    self._stulz_currency_control_installed = True

    current_key = _currency_source_key(self)
    saved_key = str(self.settings.value("stulz_currency_source_key", "") or "")
    saved_currency = str(self.settings.value("stulz_currency", "") or "").upper().strip()
    if current_key and current_key == saved_key and saved_currency in _SUPPORTED_CURRENCIES:
        _set_currency_value(self, saved_currency)
        self._stulz_currency_source_key = current_key


def make_context(self):
    context = self._stulz_currency_original_make_context()
    options = dict(getattr(context, "brand_options", None) or {})
    options["stulz_currency"] = currency_value(self)
    context.brand_options = options
    return context


def validate_context(self, context) -> None:
    self._stulz_currency_original_validate_context(context)
    value = str((getattr(context, "brand_options", None) or {}).get("stulz_currency", "") or "").upper().strip()
    if value not in _SUPPORTED_CURRENCIES:
        raise ValueError(
            "Валюта не определена. Проверьте поле «Валюта» и выберите KZT, EUR или USD перед формированием КП."
        )


def remember_values(self) -> None:
    self._stulz_currency_original_remember_values()
    try:
        self.settings.setValue("stulz_currency", currency_value(self))
        self.settings.setValue("stulz_currency_source_key", getattr(self, "_stulz_currency_source_key", ""))
        self.settings.sync()
    except Exception:
        pass


def clear_cache(self) -> None:
    self._stulz_currency_original_clear_cache()
    try:
        self.settings.remove("stulz_currency")
        self.settings.remove("stulz_currency_source_key")
        self.settings.sync()
    except Exception:
        pass
    _set_currency_value(self, "")
    self._stulz_currency_source_key = ""


def install_page_methods(page_class) -> None:

    originals = {
        "make_context": "_stulz_currency_original_make_context",
        "validate_context": "_stulz_currency_original_validate_context",
        "remember_values": "_stulz_currency_original_remember_values",
        "clear_cache": "_stulz_currency_original_clear_cache",
    }
    for method_name, saved_name in originals.items():
        if not hasattr(page_class, saved_name):
            setattr(page_class, saved_name, getattr(page_class, method_name))

    for name, function in {
        "_currency_source_key": _currency_source_key,
        "currency_value": currency_value,
        "_set_currency_value": _set_currency_value,
        "_save_detected_currency": _save_detected_currency,
        "_on_stulz_currency_changed": _on_currency_changed,
        "_ensure_currency_control": _ensure_currency_control,
        "make_context": make_context,
        "validate_context": validate_context,
        "remember_values": remember_values,
        "clear_cache": clear_cache,
    }.items():
        setattr(page_class, name, function)
