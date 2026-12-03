from __future__ import annotations

from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Iterable
import re

from openpyxl import load_workbook


_QTY_ALIASES = ("quantity", "qty", "q-ty", "кол-во", "количество")
_MODEL_ALIASES = ("model", "модель", "equipment", "оборудование")
_TABLE_NAME_ALIASES = _MODEL_ALIASES + ("article", "артикул", "наименование", "description", "описание")
_UNIT_PRICE_ALIASES = (
    "total per unit",
    "price per unit",
    "unit price",
    "per unit",
    "цена за единицу",
)
_TABLE_TOTAL_ALIASES = ("total", "итого", "amount", "сумма")
_CLIENT_QTY_TOTAL_ALIASES = ("price per q-ty for client", "price per quantity for client")
_TOTAL_PER_QTY_ALIASES = (
    "total per quantity",
    "total by quantity",
    "сумма по количеству",
)
_GRAND_TOTAL_ALIASES = ("grand total", "total", "итого")
_RATE_ALIASES = ("rate of currency", "exchange rate", "курс")
_VAT_ALIASES = ("vat, %", "vat %", "vat", "ндс, %", "ндс %", "ндс")
_ENGINEERING_ALIASES = ("engineering", "инжиниринг")
_INSTALLATION_ALIASES = ("installation", "монтаж")
_STARTUP_ALIASES = ("start-up", "startup", "commissioning", "пусконалад", "пуско-налад")
_DELIVERY_TERMS = ("DDP", "DAP", "EXW", "FCA", "CPT", "CIP")
_CURRENCY_LABELS = {
    "KZT": ("kzt", "тенге", "тг"),
    "EUR": ("eur", "euro", "€", "евро"),
    "USD": ("usd", "$", "доллар"),
    "RUB": ("rub", "руб", "₽"),
}


@dataclass(frozen=True)
class CalcItem:
    key: str
    name: str
    qty: float | int | str | None
    unit_price: float | int | None
    total_price: float | int | None
    source_col: int
    code: str = ""

    @property
    def qty_text(self) -> str:
        return format_qty(self.qty)

    @property
    def unit_price_text(self) -> str:
        return format_money(self.unit_price)

    @property
    def total_price_text(self) -> str:
        return format_money(self.total_price)

    # Compatibility with the first HVAC module.
    @property
    def amount(self) -> float | int | None:
        return self.total_price

    @property
    def amount_text(self) -> str:
        return self.total_price_text

    @property
    def price_row_label(self) -> str:
        return "TOTAL"


@dataclass(frozen=True)
class CalcService:
    included: bool | None
    percent: float | None = None
    amount: float | None = None
    source_label: str = ""


@dataclass
class CalcParseResult:
    file_path: Path
    sheet_name: str
    version: str = "Version 1"
    items: list[CalcItem] = field(default_factory=list)
    options: list[tuple[str, float]] = field(default_factory=list)
    currency: str | None = None
    exchange_rate: float | None = None
    vat_percent: float | None = None
    vat_included: bool | None = None
    delivery_basis: str | None = None
    subtotal: float | None = None
    grand_total: float | None = None
    engineering: CalcService = field(default_factory=lambda: CalcService(None))
    installation: CalcService = field(default_factory=lambda: CalcService(None))
    startup: CalcService = field(default_factory=lambda: CalcService(None))
    warnings: list[str] = field(default_factory=list)


class SheetIndex:
    """Read a worksheet once and search it by normalized text markers."""

    def __init__(self, worksheet) -> None:
        self.title = worksheet.title
        value_rows: list[tuple[Any, ...]] = []
        format_rows: list[tuple[str, ...]] = []
        self.text_cells: list[tuple[int, int, str]] = []
        for row_no, cells in enumerate(worksheet.iter_rows(), start=1):
            values: list[Any] = []
            formats: list[str] = []
            for col_no, cell in enumerate(cells, start=1):
                value = cell.value
                values.append(value)
                formats.append(str(cell.number_format or ""))
                text = normalize_text(value)
                if text:
                    self.text_cells.append((row_no, col_no, text))
            value_rows.append(tuple(values))
            format_rows.append(tuple(formats))
        self.values = value_rows
        self.number_formats = format_rows
        self.max_row = len(self.values)
        self.max_column = max((len(row) for row in self.values), default=0)

    def value(self, row: int, col: int) -> Any:
        if row < 1 or col < 1 or row > self.max_row:
            return None
        values = self.values[row - 1]
        return values[col - 1] if col <= len(values) else None

    def number_format(self, row: int, col: int) -> str:
        if row < 1 or col < 1 or row > self.max_row:
            return ""
        formats = self.number_formats[row - 1]
        return formats[col - 1] if col <= len(formats) else ""

    def find(self, aliases: Iterable[str], *, exact: bool = False) -> list[tuple[int, int]]:
        normalized = [normalize_text(x) for x in aliases if normalize_text(x)]
        result: list[tuple[int, int]] = []
        for row, col, text in self.text_cells:
            matched = text in normalized if exact else any(alias in text for alias in normalized)
            if matched:
                result.append((row, col))
        return result


def normalize_text(value: Any) -> str:
    if value is None:
        return ""
    text = str(value).replace("\xa0", " ").replace("ё", "е").casefold()
    text = re.sub(r"[\r\n\t_]+", " ", text)
    text = re.sub(r"\s+", " ", text)
    return text.strip()


def read_sheet_names(file_path: str | Path) -> list[str]:
    path = Path(file_path)
    if not path.exists():
        raise FileNotFoundError(f"Excel файл не найден: {path}")
    workbook = load_workbook(path, read_only=True, data_only=True, keep_links=False)
    try:
        return _visible_sheet_names(workbook)
    finally:
        workbook.close()


def parse_calculation(
    file_path: str | Path,
    sheet_name: str | None = None,
    preferred_sheet: str | None = None,
) -> CalcParseResult:
    """Parse a SAM calculation by labels, without absolute row/column bindings."""

    path = Path(file_path)
    if not path.exists():
        raise FileNotFoundError(f"Excel файл не найден: {path}")

    workbook = load_workbook(path, read_only=True, data_only=True, keep_links=False)
    try:
        selected = _select_sheet(workbook, sheet_name or preferred_sheet)
        sheet = SheetIndex(workbook[selected])
        result = CalcParseResult(file_path=path, sheet_name=selected)
        result.version = _clean_display_text(sheet.value(1, 3) or sheet.value(1, 1) or "Version 1")

        table_layout = _find_vertical_table_layout(sheet)
        client_price_table = bool(table_layout and _is_client_price_table_header(sheet, table_layout[0]))
        qty_row = _find_quantity_row(sheet)
        model_row = _find_model_row(sheet, qty_row)
        unit_price_row = _find_last_row(sheet, _UNIT_PRICE_ALIASES)
        total_per_qty_row = _find_last_row(sheet, _TOTAL_PER_QTY_ALIASES)
        grand_total_row = _find_grand_total_row(sheet)

        if qty_row is None:
            result.warnings.append("Не найдена строка Quantity / Qty / Кол-во.")
        if model_row is None and table_layout is None:
            result.warnings.append("Не найдена строка с наименованиями оборудования.")
        if unit_price_row is None:
            result.warnings.append("Не найдена строка Total per unit / Цена за единицу.")
        if total_per_qty_row is None and grand_total_row is None:
            result.warnings.append("Не найдена итоговая строка TOTAL / Total per quantity.")

        if table_layout:
            result.items = _extract_vertical_table_items(sheet, table_layout)
        elif qty_row and model_row:
            result.items = _extract_items(
                sheet,
                model_row=model_row,
                qty_row=qty_row,
                unit_price_row=unit_price_row,
                total_row=grand_total_row or total_per_qty_row,
            )
        result.options = _extract_options(sheet, result.items, model_row, table_layout)

        result.exchange_rate = _find_numeric_near_label(sheet, _RATE_ALIASES)
        result.vat_percent = _find_numeric_near_label(sheet, _VAT_ALIASES)
        result.vat_included = _detect_vat_included(sheet, grand_total_row)
        result.currency = _detect_currency(sheet, result.exchange_rate, grand_total_row)
        result.delivery_basis = _detect_delivery_basis(sheet)
        result.grand_total = _find_row_total(sheet, grand_total_row)
        result.subtotal = _find_row_total(sheet, total_per_qty_row)
        if client_price_table:
            result.subtotal = sum(float(item.total_price or 0) for item in result.items)
            if result.grand_total is not None and abs(result.subtotal - result.grand_total) > 0.01:
                result.warnings.append(
                    f"Сумма клиентских строк {format_money(result.subtotal)} отличается "
                    f"от итоговой суммы расчёта {format_money(result.grand_total)} "
                    f"на {format_money(abs(result.subtotal - result.grand_total))} "
                    f"{result.currency or ''}. Проверьте распределение цены перед формированием КП."
                )
        result.engineering = _detect_service(sheet, _ENGINEERING_ALIASES, mode="engineering")
        result.installation = _detect_service(sheet, _INSTALLATION_ALIASES, mode="installation")
        result.startup = _detect_service(sheet, _STARTUP_ALIASES, mode="startup")

        if not result.items:
            result.warnings.append("Не найдено ни одной позиции с ненулевым количеством и суммой.")
        if result.currency is None:
            result.warnings.append("Не удалось определить валюту.")
        if result.delivery_basis is None:
            result.warnings.append("Не удалось определить условия поставки.")

        return result
    finally:
        workbook.close()


def _select_sheet(workbook, requested: str | None) -> str:
    sheet_names = _visible_sheet_names(workbook)
    if not sheet_names:
        raise ValueError("В Excel-файле не найдено листов для обработки.")

    # A saved sheet name must not override the visibility rule. This also
    # protects against old settings that still contain a now-hidden sheet.
    if requested and requested in sheet_names:
        return requested
    if requested:
        wanted = normalize_text(requested)
        for name in sheet_names:
            if normalize_text(name) == wanted:
                return name

    best_name = sheet_names[0]
    best_score = -1
    for name in sheet_names:
        ws = workbook[name]
        score = 0
        title = normalize_text(name)
        # DDP is a delivery term, not a reliable indicator of the active
        # calculation sheet. Workbooks often keep an older DDP offer sheet
        # alongside a newer dated calculation sheet.
        if re.search(r"\b\d{1,2}[\s._/-]+\d{1,2}[\s._/-]+\d{2,4}\b", name):
            score += 10
        if "almaty" in title or "алматы" in title:
            score += 3
        for row in ws.iter_rows(min_row=1, max_row=min(ws.max_row, 50), values_only=True):
            for value in row:
                text = normalize_text(value)
                if text in _QTY_ALIASES:
                    score += 5
                if text == "total":
                    score += 3
                if "total per unit" in text:
                    score += 2
        if score > best_score:
            best_name, best_score = name, score
    return best_name


def _visible_sheet_names(workbook) -> list[str]:
    """Return worksheet names that are visible to the user.

    Hidden and very-hidden worksheets commonly contain templates, archived
    calculations, or helper data. They must not participate in sheet listing
    or automatic selection. An empty result is intentional when every sheet
    is hidden; the caller must not silently parse a hidden worksheet.
    """
    visible = [
        worksheet.title
        for worksheet in workbook.worksheets
        if getattr(worksheet, "sheet_state", "visible") == "visible"
    ]
    return visible


def _find_vertical_table_layout(sheet: SheetIndex) -> tuple[int, int, int, int | None, int | None] | None:
    """Return a conventional row-oriented item table header, when present.

    SAM calculators support both repeated horizontal item columns and ordinary
    rows with Description / Quantity / Unit price / Total headers.  Both
    layouts are normalized into the same ``CalcItem`` result.
    """
    candidates: list[tuple[int, int, int, int, int | None, int | None]] = []
    for row in range(1, min(sheet.max_row, 100) + 1):
        name_col = qty_col = None
        unit_cols: list[int] = []
        total_cols: list[int] = []
        for col in range(1, sheet.max_column + 1):
            text = normalize_text(sheet.value(row, col))
            if not text:
                continue
            if name_col is None and text in _TABLE_NAME_ALIASES:
                name_col = col
            if qty_col is None and text in _QTY_ALIASES:
                qty_col = col
            if any(alias in text for alias in _UNIT_PRICE_ALIASES):
                unit_cols.append(col)
            if any(alias in text for alias in _TABLE_TOTAL_ALIASES + _CLIENT_QTY_TOTAL_ALIASES):
                total_cols.append(col)
        if name_col is None and _is_client_price_table_header(sheet, row):
            name_col = 1
        unit_col, total_col = _select_table_money_columns(sheet, row, unit_cols, total_cols)
        if name_col is None or qty_col is None or (unit_col is None and total_col is None):
            continue
        item_count = 0
        for data_row in range(row + 1, min(sheet.max_row, row + 80) + 1):
            name = _clean_display_text(sheet.value(data_row, name_col))
            qty = _to_number(sheet.value(data_row, qty_col))
            money = _to_number(sheet.value(data_row, total_col)) if total_col else _to_number(sheet.value(data_row, unit_col))
            if name and qty not in (None, 0) and money not in (None, 0):
                item_count += 1
        if item_count:
            score = item_count * 100 + (20 if unit_col else 0) + (20 if total_col else 0) + row
            candidates.append((score, row, name_col, qty_col, unit_col, total_col))
    if not candidates:
        return None
    _score, row, name_col, qty_col, unit_col, total_col = max(candidates)
    return row, name_col, qty_col, unit_col, total_col


def _is_client_price_table_header(sheet: SheetIndex, row: int) -> bool:
    """Identify a row-oriented calculation with source and customer prices."""
    return is_client_price_table_header_values(
        sheet.value(row, 2), sheet.value(row, 3),
        sheet.value(row, 6), sheet.value(row, 7),
    )


def is_client_price_table_header_values(part_number, quantity, customer_unit, customer_total) -> bool:
    """Check the header shared by supplier/client price calculations."""
    part_number = normalize_text(part_number)
    quantity = normalize_text(quantity)
    customer_unit = normalize_text(customer_unit)
    customer_total = normalize_text(customer_total)
    return (
        part_number in {"partno.", "partno", "part no.", "part no", "артикул"}
        and quantity in _QTY_ALIASES
        and "for client" in customer_unit
        and "per unit" in customer_unit
        and "for client" in customer_total
        and ("q-ty" in customer_total or "quantity" in customer_total)
    )


def _select_table_money_columns(
    sheet: SheetIndex,
    header_row: int,
    unit_cols: list[int],
    total_cols: list[int],
) -> tuple[int | None, int | None]:
    """Choose the price columns for a row-oriented HVAC calculation.

    HVAC calculators can expose the source price first and then append a
    second, final price block after margin, currency conversion and financing.
    In that layout the rightmost exact ``TOTAL`` column is the amount that
    belongs in the offer.  Prefer its matching ``Total per unit`` column and
    otherwise derive the unit price from the selected total.
    """
    normalized_headers = {
        col: normalize_text(sheet.value(header_row, col))
        for col in set(unit_cols + total_cols)
    }

    non_unit_total_cols = [
        col
        for col in total_cols
        if normalized_headers.get(col)
        not in {"total per unit", "price per unit", "unit price", "per unit", "цена за единицу"}
    ]
    exact_total_cols = [
        col for col in non_unit_total_cols if normalized_headers.get(col) in {"total", "итого"}
    ]
    quantity_total_cols = [
        col
        for col in non_unit_total_cols
        if normalized_headers.get(col) in {"total per quantity", "total by quantity", "сумма по количеству"}
    ]
    selected_total = (
        max(exact_total_cols)
        if exact_total_cols
        else max(quantity_total_cols or non_unit_total_cols, default=None)
    )

    exact_total_per_unit = [
        col
        for col in unit_cols
        if normalized_headers.get(col) in {"total per unit", "цена за единицу"}
    ]
    if exact_total_per_unit:
        # In a multi-block HVAC table the final unit-price column is the one
        # nearest to the selected final total column.
        selected_unit = min(
            exact_total_per_unit,
            key=lambda col: (abs(col - selected_total) if selected_total else 0, -col),
        )
    elif unit_cols:
        selected_unit = max(unit_cols)
    else:
        selected_unit = None
    return selected_unit, selected_total


def _extract_vertical_table_items(
    sheet: SheetIndex,
    layout: tuple[int, int, int, int | None, int | None],
) -> list[CalcItem]:
    header_row, name_col, qty_col, unit_col, total_col = layout
    code_col = 2 if _is_client_price_table_header(sheet, header_row) else None
    items: list[CalcItem] = []
    for row in range(header_row + 1, sheet.max_row + 1):
        name = _clean_display_text(sheet.value(row, name_col))
        if not name:
            continue
        normalized = normalize_text(name)
        if normalized in _TABLE_TOTAL_ALIASES or normalized.startswith("grand total"):
            break
        qty = _to_number(sheet.value(row, qty_col))
        unit_price = _to_number(sheet.value(row, unit_col)) if unit_col else None
        total_price = _to_number(sheet.value(row, total_col)) if total_col else None
        if qty in (None, 0) or (unit_price in (None, 0) and total_price in (None, 0)):
            continue
        if total_price in (None, 0) and unit_price not in (None, 0):
            total_price = float(unit_price) * float(qty)
        if unit_price in (None, 0) and total_price not in (None, 0):
            unit_price = float(total_price) / float(qty)
        items.append(
            CalcItem(
                key=_make_key(name, row),
                name=name,
                qty=qty,
                unit_price=unit_price,
                total_price=total_price,
                source_col=name_col,
                code=_clean_display_text(sheet.value(row, code_col)) if code_col else "",
            )
        )
    return items


def _extract_options(
    sheet: SheetIndex,
    items: list[CalcItem],
    model_row: int | None,
    table_layout: tuple[int, int, int, int | None, int | None] | None,
) -> list[tuple[str, float]]:
    """Read selected options using the same item quantity columns.

    Options are supplementary data for the Stulz description.  They are kept
    in the common parser so a brand adapter does not need a second sheet scan.
    """
    marker_row = next(
        (row for row, _col, text in sheet.text_cells if text.startswith("options") or text.startswith("опции")),
        None,
    )
    if marker_row is None:
        return []

    quantity_columns: list[int] = []
    if table_layout:
        quantity_columns.append(table_layout[2])
    else:
        for item in items:
            column = item.source_col
            if model_row and column > 1 and normalize_text(sheet.value(model_row, column - 1)) in _QTY_ALIASES:
                column -= 1
            if column not in quantity_columns:
                quantity_columns.append(column)

    options: list[tuple[str, float]] = []
    for row in range(marker_row + 1, min(sheet.max_row, marker_row + 120) + 1):
        name = _clean_display_text(sheet.value(row, 1))
        if not name:
            continue
        normalized = normalize_text(name)
        if any(alias in normalized for alias in ("total exw", "transport", "customs", "certificate", "storage", "price without", "margin", "price +", "vat", "ddp", "dap", "exw")):
            break
        quantity = sum(float(_to_number(sheet.value(row, col)) or 0) for col in quantity_columns)
        if quantity > 0:
            options.append((name, quantity))
    return options



def _find_quantity_row(sheet: SheetIndex) -> int | None:
    candidates = sheet.find(_QTY_ALIASES, exact=True)
    if not candidates:
        return None
    best_row = None
    best_score = -1
    for row, col in candidates:
        numeric_count = sum(
            1 for candidate_col in range(2, sheet.max_column + 1)
            if _to_number(sheet.value(row, candidate_col)) is not None
        )
        score = numeric_count * 10 + (5 if col == 1 else 0)
        if score > best_score:
            best_row, best_score = row, score
    return best_row

def _find_best_row(sheet: SheetIndex, aliases: Iterable[str], exact: bool = False) -> int | None:
    cells = sheet.find(aliases, exact=exact)
    return cells[0][0] if cells else None


def _find_last_row(sheet: SheetIndex, aliases: Iterable[str]) -> int | None:
    cells = sheet.find(aliases)
    return max((row for row, _ in cells), default=None)


def _find_model_row(sheet: SheetIndex, qty_row: int | None) -> int | None:
    cells = sheet.find(_MODEL_ALIASES, exact=True)
    if cells:
        return cells[0][0]
    if qty_row and qty_row > 1:
        return qty_row - 1
    return None


def _find_grand_total_row(sheet: SheetIndex) -> int | None:
    # Do not mistake a column header such as ``TOTAL`` for a result row.
    # A real total row must also contain at least one numeric value.
    exact_total = sheet.find(("grand total", "total", "итого"), exact=True)
    delivery_totals = [
        (row, col)
        for row, col, text in sheet.text_cells
        if re.match(r"^total\s+(?:ddp|dap|cip|cpt|fca)\b", text)
    ]
    valid_rows = {
        row
        for row, _ in exact_total + delivery_totals
        if any(_to_number(sheet.value(row, col)) is not None for col in range(2, sheet.max_column + 1))
    }
    return max(valid_rows) if valid_rows else None


def _extract_items(
    sheet: SheetIndex,
    *,
    model_row: int,
    qty_row: int,
    unit_price_row: int | None,
    total_row: int | None,
) -> list[CalcItem]:
    items: list[CalcItem] = []
    for col in range(2, sheet.max_column + 1):
        name = _clean_display_text(sheet.value(model_row, col))
        if not name or _is_helper_header(name):
            continue

        qty = _to_number(sheet.value(qty_row, col))
        unit_price = _to_number(sheet.value(unit_price_row, col)) if unit_price_row else None
        total_price = _to_number(sheet.value(total_row, col)) if total_row else None

        # Do not turn technical summary columns into equipment positions.
        if qty in (None, 0) and total_price in (None, 0):
            continue
        if total_price in (None, 0) and unit_price not in (None, 0) and qty not in (None, 0):
            total_price = float(unit_price) * float(qty)
        if unit_price in (None, 0) and total_price not in (None, 0) and qty not in (None, 0):
            unit_price = float(total_price) / float(qty)

        items.append(
            CalcItem(
                key=_make_key(name, col),
                name=name,
                qty=qty,
                unit_price=unit_price,
                total_price=total_price,
                source_col=col,
            )
        )
    return items


def _is_helper_header(value: str) -> bool:
    text = normalize_text(value)
    return text in {"%", "q-ty", "qty", "quantity", "model", "модель"}


def _find_numeric_near_label(sheet: SheetIndex, aliases: Iterable[str]) -> float | None:
    for row, col in reversed(sheet.find(aliases)):
        for candidate_col in range(col + 1, min(sheet.max_column, col + 5) + 1):
            number = _to_number(sheet.value(row, candidate_col))
            if number is not None:
                return float(number)
        for candidate_row in range(row + 1, min(sheet.max_row, row + 3) + 1):
            number = _to_number(sheet.value(candidate_row, col))
            if number is not None:
                return float(number)
    return None


def _detect_currency(
    sheet: SheetIndex,
    exchange_rate: float | None,
    grand_total_row: int | None = None,
) -> str | None:
    # 1. Explicit labels in the sheet are the strongest signal.
    for currency, aliases in _CURRENCY_LABELS.items():
        if sheet.find(aliases, exact=True):
            return currency

    # 2. Inspect Excel financial/accounting number formats. The symbol may be
    # stored only in the cell style and therefore absent from the cell value.
    rows = [grand_total_row] if grand_total_row else []
    rows.extend(range(1, sheet.max_row + 1))
    seen_rows: set[int] = set()
    format_markers = {
        "KZT": ("₸", "kzt", "тенге", "тг", "[$₸"),
        "EUR": ("€", "eur", "euro", "евро", "[$€"),
        "USD": ("$", "usd", "доллар", "[$$"),
        "RUB": ("₽", "rub", "руб", "[$₽"),
    }
    scores = {currency: 0 for currency in format_markers}
    for row in rows:
        if not row or row in seen_rows:
            continue
        seen_rows.add(row)
        for col in range(1, sheet.max_column + 1):
            if _to_number(sheet.value(row, col)) is None:
                continue
            fmt = normalize_text(sheet.number_format(row, col))
            for currency, markers in format_markers.items():
                if any(normalize_text(marker) in fmt for marker in markers):
                    scores[currency] += 10 if row == grand_total_row else 1
    best_currency, best_score = max(scores.items(), key=lambda item: item[1])
    if best_score > 0:
        return best_currency

    # 3. A non-trivial exchange rate in SAM calculations normally means the
    # monetary rows are in KZT. This is only a last fallback.
    if exchange_rate and exchange_rate > 1.01:
        return "KZT"
    return None


def _detect_delivery_basis(sheet: SheetIndex) -> str | None:
    candidates: list[str] = []
    for row, col, text in sheet.text_cells:
        original = _clean_display_text(sheet.value(row, col))
        if any(re.search(rf"\b{term}\b", original, re.IGNORECASE) for term in _DELIVERY_TERMS):
            candidates.append(original)
    candidates.append(sheet.title)

    for preferred in ("DDP", "DAP", "FCA", "CPT", "CIP", "EXW"):
        for candidate in candidates:
            cleaned = _clean_delivery_basis(candidate)
            if cleaned and cleaned.upper().startswith(preferred) and "FOR US" not in cleaned.upper():
                return cleaned
    return None


def _clean_delivery_basis(value: str) -> str:
    text = value.replace("_", " ")
    text = re.sub(r"\s+", " ", text).strip()
    match = re.search(r"\b(DDP|DAP|EXW|FCA|CPT|CIP)\b\s*([^,;\n\r]*)", text, re.IGNORECASE)
    if not match:
        return ""
    term = match.group(1).upper()
    tail = re.sub(r"\([^)]*\)", "", match.group(2)).strip()
    tail = re.sub(r"\b\d{1,2}[-./]\d{1,2}(?:[-./]\d{2,4})?\b.*$", "", tail).strip(" -_/.,;")
    city = {"almaty": "Алматы", "алматы": "Алматы"}.get(normalize_text(tail), tail)
    return f"{term} {city}".strip()


def _find_row_total(sheet: SheetIndex, row: int | None) -> float | None:
    if row is None:
        return None
    values = [_to_number(sheet.value(row, col)) for col in range(2, sheet.max_column + 1)]
    numbers = [float(value) for value in values if value is not None]
    return numbers[-1] if numbers else None


def _detect_vat_included(sheet: SheetIndex, grand_total_row: int | None) -> bool | None:
    vat_rows = [row for row, _ in sheet.find(_VAT_ALIASES)]
    if not vat_rows:
        return None
    if grand_total_row is None:
        return any(_row_has_positive_number(sheet, row) for row in vat_rows)
    return any(row < grand_total_row and _row_has_positive_number(sheet, row) for row in vat_rows)


def _detect_service(sheet: SheetIndex, aliases: Iterable[str], *, mode: str) -> CalcService:
    matches = sheet.find(aliases)
    if not matches:
        # Installation may be represented as an equipment column header.
        if mode == "installation":
            for row, col, text in sheet.text_cells:
                if "монтаж" in text and "демонтаж" not in text:
                    amount = _max_positive_in_column(sheet, col)
                    return CalcService(amount > 0, amount=amount, source_label=_clean_display_text(sheet.value(row, col)))
        return CalcService(None)

    for row, col in reversed(matches):
        label = _clean_display_text(sheet.value(row, col))
        normalized = normalize_text(label)
        if mode == "installation" and "демонтаж" in normalized:
            continue
        if mode == "startup" and not any(alias in normalized for alias in ("start-up", "startup", "commissioning", "пуск")):
            continue

        percent = None
        if mode == "engineering":
            percent = _first_number_right(sheet, row, col)
        amount = _max_positive_in_row(sheet, row, start_col=col + 1)
        included = (percent is not None and percent > 0) or (amount is not None and amount > 0)
        if included or mode != "installation":
            return CalcService(included, percent=percent, amount=amount, source_label=label)

    if mode == "installation":
        for row, col, text in sheet.text_cells:
            if "монтаж" in text and "демонтаж" not in text and "пуск" not in text:
                amount = _max_positive_in_column(sheet, col)
                if amount is not None and amount > 0:
                    return CalcService(True, amount=amount, source_label=_clean_display_text(sheet.value(row, col)))
        return CalcService(False)

    return CalcService(None)


def _first_number_right(sheet: SheetIndex, row: int, col: int) -> float | None:
    for candidate_col in range(col + 1, min(sheet.max_column, col + 5) + 1):
        number = _to_number(sheet.value(row, candidate_col))
        if number is not None:
            return float(number)
    return None


def _max_positive_in_row(sheet: SheetIndex, row: int, start_col: int = 1) -> float | None:
    values = [_to_number(sheet.value(row, col)) for col in range(start_col, sheet.max_column + 1)]
    positives = [float(value) for value in values if value is not None and float(value) > 0]
    return max(positives) if positives else None


def _max_positive_in_column(sheet: SheetIndex, col: int) -> float | None:
    values = [_to_number(sheet.value(row, col)) for row in range(1, sheet.max_row + 1)]
    positives = [float(value) for value in values if value is not None and float(value) > 0]
    return max(positives) if positives else None


def _row_has_positive_number(sheet: SheetIndex, row: int) -> bool:
    return _max_positive_in_row(sheet, row) is not None


def _to_number(value: Any) -> float | int | None:
    if value is None or value == "":
        return None
    if isinstance(value, bool):
        return int(value)
    if isinstance(value, (int, float)):
        return value
    text = str(value).replace("\xa0", " ").strip().replace(" ", "").replace(",", ".")
    try:
        return float(text)
    except ValueError:
        return None


def _clean_display_text(value: Any) -> str:
    if value is None:
        return ""
    return " ".join(str(value).replace("\xa0", " ").replace("\n", " ").split()).strip()


def _make_key(name: str, col: int) -> str:
    safe = re.sub(r"[^\w]+", "_", name.casefold(), flags=re.UNICODE).strip("_")
    return f"{safe or 'item'}_{col}"


def format_qty(value: Any) -> str:
    if value is None or value == "":
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).replace(".", ",")


def format_money(value: Any) -> str:
    if value is None or value == "":
        return ""
    try:
        number = float(value)
    except (TypeError, ValueError):
        return str(value)
    return f"{number:,.2f}".replace(",", " ").replace(".", ",")


# First-iteration compatibility aliases for the existing HVAC module.
HVACPosition = CalcItem


def read_hvac_positions(
    xlsx_path: str | Path,
    sheet_name: str | None = None,
    **_: Any,
) -> list[CalcItem]:
    return parse_calculation(xlsx_path, sheet_name=sheet_name).items
