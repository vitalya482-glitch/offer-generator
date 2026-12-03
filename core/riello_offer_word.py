from __future__ import annotations

from dataclasses import dataclass, field
from copy import deepcopy
from contextlib import closing
from pathlib import Path
import re
from typing import Any

from docx import Document
from openpyxl import load_workbook

from core.excel_calc_parser import is_client_price_table_header_values, parse_calculation
from core.excel_reader import CachedSheet
from core.offer_document import (
    build_currency_terms,
    build_total_price_block,
    create_commercial_offer,
    currency_name,
)


@dataclass
class RielloOfferItem:
    model: str
    code: str = ""
    qty: float = 1.0
    unit_price: float = 0.0
    total: float = 0.0
    currency: str = "EUR"
    dimensions: str = ""
    weight_kg: float = 0.0
    note: str = ""
    kind: str = "Позиция"


@dataclass
class RielloOfferCalc:
    path: Path
    sheet_name: str
    currency: str = "EUR"
    items: list[RielloOfferItem] = field(default_factory=list)
    ddp_total: float | None = None
    ddp_label: str = ""
    delivery_terms: str = ""
    vat_rate: float | None = None
    vat_amount: float | None = None
    source_vat_rate: float | None = None
    source_vat_amount: float | None = None
    source_currency: str = ""
    exchange_rate: float | None = None
    installation_included: bool = False
    price_includes_vat: bool | None = None
    warnings: list[str] = field(default_factory=list)

    @property
    def equipment(self) -> list[RielloOfferItem]:
        rows = [item for item in self.items if not item.kind.lower().startswith("опц")]
        return rows or list(self.items)

    @property
    def options(self) -> list[RielloOfferItem]:
        return [item for item in self.items if item.kind.lower().startswith("опц")]

    @property
    def source_total(self) -> float:
        return sum(float(item.total or 0.0) for item in self.items)


_REQUIRED_ITEM_TAGS = ("{{item_no}}", "{{item_name}}", "{{item_qty}}", "{{item_unit_price}}", "{{item_total}}")


def _number(value: Any, default: float = 0.0) -> float:
    if value is None or isinstance(value, bool):
        return default
    if isinstance(value, (int, float)):
        return float(value)
    text = str(value).replace("\u00a0", " ").replace(" ", "").replace(",", ".").strip()
    try:
        return float(text)
    except Exception:
        return default


def _fmt_qty(value: Any) -> str:
    number = _number(value, 0.0)
    return str(int(number)) if number.is_integer() else str(number).replace(".", ",")


def _fmt_money(value: Any) -> str:
    return f"{_number(value):,.2f}".replace(",", "TMP").replace(".", ",").replace("TMP", "\u00a0")


def _sheet_starting(workbook, prefix: str):
    prefix = prefix.lower()
    for sheet in workbook.worksheets:
        if sheet.title.lower().startswith(prefix):
            return sheet
    return None


def _kind_from_note(note: str) -> str:
    lowered = str(note or "").lower()
    if "опция" in lowered:
        return "Опция"
    if "ибп" in lowered:
        return "ИБП"
    return "Позиция"


def _currency_from_header(value: Any) -> str:
    text = str(value or "").upper()
    match = re.search(r"\b(KZT|EUR|USD)\b", text)
    return match.group(1) if match else "EUR"


def _find_ddp_total(values_wb) -> tuple[float | None, str]:
    sheet = _sheet_starting(values_wb, "DDP")
    if sheet is None:
        return None, ""

    strongest: list[tuple[int, int, float, str]] = []
    for row in range(1, sheet.max_row + 1):
        labels = []
        for col in range(1, min(sheet.max_column, 4) + 1):
            value = sheet.cell(row, col).value
            if isinstance(value, str) and value.strip():
                labels.append(value.strip())
        label = " ".join(labels)
        normalized = label.lower().replace("ё", "е")
        numeric = None
        numeric_col = 0
        for col in range(sheet.max_column, 0, -1):
            value = sheet.cell(row, col).value
            if isinstance(value, (int, float)) and not isinstance(value, bool):
                numeric = float(value)
                numeric_col = col
                break
        if numeric is None or abs(numeric) < 1e-12:
            continue

        score = 0
        if any(token in normalized for token in ("final", "итого с ндс", "total with vat", "price with vat", "final price")):
            score += 100
        if any(token in normalized for token in ("итого", "total", "стоимость", "price")):
            score += 40
        if normalized.strip().startswith("ddp ") or " ddp " in f" {normalized} ":
            score += 30
        if score:
            strongest.append((score, row, numeric, label or f"DDP row {row}, col {numeric_col}"))

    if not strongest:
        return None, ""
    strongest.sort(key=lambda item: (item[0], item[1]), reverse=True)
    _score, _row, value, label = strongest[0]
    return value, label


def _read_ddp_columns(values_wb, items: list[RielloOfferItem]) -> tuple[float | None, str]:
    """Apply final per-position DDP values from the generated Calc sheet.

    Riello Calc places each selected position in its own column (D, E, ...).
    The final customer total is row 37 and the final unit price is row 36.
    Older files may not have these columns, so the caller keeps its source
    values as a fallback.
    """
    sheet = _sheet_starting(values_wb, "DDP")
    if sheet is None:
        return None, ""
    matched = 0
    totals: list[float] = []
    labels: list[str] = []
    for col in range(4, sheet.max_column + 1):
        model = str(sheet.cell(2, col).value or "").strip()
        if not model:
            continue
        qty = _number(sheet.cell(4, col).value, 0.0)
        unit = _number(sheet.cell(36, col).value, 0.0)
        total = _number(sheet.cell(37, col).value, 0.0)
        if total <= 0:
            continue
        note = str(sheet.cell(9, col).value or "").strip()
        # Prefer the same order as UPS configuration.  The generated Calc
        # writes the columns in exactly that order; name matching handles
        # legacy files where a column was removed.
        target = None
        for item in items:
            if item.model == model or model in item.model or item.model in model:
                target = item
                break
        if target is None and matched < len(items):
            target = items[matched]
        if target is None:
            continue
        if qty > 0:
            target.qty = qty
        target.unit_price = unit if unit > 0 else (total / target.qty if target.qty else total)
        target.total = total
        if note:
            target.note = note
        target.kind = _kind_from_model(target.model, target.note)
        matched += 1
        totals.append(total)
        if note and note not in labels:
            labels.append(note)
    if not totals:
        return None, ""
    return sum(totals), "; ".join(labels)


def _kind_from_model(model: str, note: str = "") -> str:
    text = f"{model} {note}".lower().replace("ё", "е")
    if "опция" in text or "option" in text:
        return "Опция"
    if any(token in text for token in ("ибп", "ups", "riello")):
        return "ИБП"
    if any(token in text for token in ("акб", "battery", "batt", "батар")):
        return "АКБ"
    return "Позиция"


def riello_sheet_names(path: str | Path) -> list[str]:
    """Return the worksheets the user can choose as an offer source."""
    workbook = load_workbook(path, read_only=True, data_only=False)
    try:
        return list(workbook.sheetnames)
    finally:
        workbook.close()


def _read_offer_sheet(values_sheet: CachedSheet, path: Path) -> RielloOfferCalc:
    """Read a CIP/DDP calculation sheet without consulting other worksheets."""
    exchange_rate = _number(values_sheet["D29"].value, 0)
    currency_match = re.search(r"\b(KZT|USD|EUR|CHF)\b", str(values_sheet["A28"].value or "").upper())
    if abs(exchange_rate - 1.0) < 1e-9:
        currency = "EUR"
    elif currency_match is not None:
        currency = currency_match.group(1)
    elif exchange_rate > 1.01:
        currency = "KZT"
    else:
        raise ValueError("На выбранном листе не указана валюта итоговой цены (ячейка A28).")
    delivery = str(values_sheet["A32"].value or values_sheet["A27"].value or "").strip()
    result = RielloOfferCalc(path=path, sheet_name=values_sheet.title, currency=currency,
                             delivery_terms=delivery, ddp_label=delivery,
                             exchange_rate=exchange_rate or None)
    vat_rate = _number(values_sheet["B31"].value, -1)
    result.vat_rate = vat_rate if vat_rate >= 0 else None
    source_vat_rate = _number(values_sheet["B26"].value, -1)
    result.source_vat_rate = source_vat_rate if source_vat_rate >= 0 else None
    result.source_currency = str(values_sheet["A11"].value or "").strip().upper()
    vat_values: list[float] = []
    source_vat_values: list[float] = []
    installation_costs: list[float] = []
    for col in range(4, values_sheet.max_column + 1):
        model = str(values_sheet.cell(2, col).value or "").strip()
        if not model:
            continue
        qty = _number(values_sheet.cell(4, col).value, 0) or _number(values_sheet["C4"].value, 0)
        unit = _number(values_sheet.cell(36, col).value, 0)
        total = _number(values_sheet.cell(37, col).value, 0)
        if qty <= 0 or total <= 0:
            raise ValueError(
                f"Позиция «{model}»: не найдены количество или итоговая цена "
                "в сохранённых значениях Excel (строки 4 и 37). Откройте файл в Excel, пересчитайте и сохраните его."
            )
        code = str(values_sheet.cell(3, col).value or "").strip()
        item = RielloOfferItem(model=model, code=code, qty=qty,
                               unit_price=unit if unit > 0 else total / qty,
                               total=total, currency=currency,
                               weight_kg=_number(values_sheet.cell(5, col).value),
                               kind=_kind_from_model(model))
        result.items.append(item)
        vat_values.append(_number(values_sheet.cell(31, col).value))
        source_vat_values.append(_number(values_sheet.cell(26, col).value))
        installation_costs.append(_number(values_sheet.cell(21, col).value))
    if not result.items:
        raise ValueError("На выбранном листе не найдены позиции с моделью в строке 2 и итогом в строке 37.")
    result.ddp_total = sum(item.total for item in result.items)
    result.vat_amount = sum(vat_values)
    result.source_vat_amount = sum(source_vat_values)
    result.installation_included = any(cost > 0 for cost in installation_costs)
    result.price_includes_vat = True
    if not delivery:
        result.warnings.append("Базис поставки не найден в ячейках A32 и A27.")
    if result.vat_rate is None:
        result.warnings.append("Ставка НДС не указана в ячейке B31.")
    return result


def _read_client_price_sheet(path: Path, sheet_name: str) -> RielloOfferCalc:
    """Adapt a row-based customer-price calculation to the offer preview."""
    parsed = parse_calculation(path, sheet_name=sheet_name)
    if not parsed.items:
        raise ValueError("На выбранном листе не найдены позиции с ценами для клиента.")
    if not parsed.currency:
        raise ValueError("На выбранном листе не удалось определить валюту цен для клиента.")

    result = RielloOfferCalc(
        path=path,
        sheet_name=sheet_name,
        currency=parsed.currency,
        ddp_total=parsed.grand_total,
        ddp_label=parsed.delivery_basis or "",
        delivery_terms=parsed.delivery_basis or "",
        vat_rate=parsed.vat_percent,
        exchange_rate=parsed.exchange_rate,
        installation_included=bool(parsed.installation.included),
        price_includes_vat=parsed.vat_included,
        warnings=list(parsed.warnings),
    )
    result.items = [
        RielloOfferItem(
            model=item.name,
            code=item.code,
            qty=float(item.qty or 0),
            unit_price=float(item.unit_price or 0),
            total=float(item.total_price or 0),
            currency=parsed.currency,
            kind=_kind_from_model(item.name),
        )
        for item in parsed.items
    ]
    if parsed.vat_percent is not None and parsed.grand_total is not None:
        result.vat_amount = round(
            parsed.grand_total * parsed.vat_percent / (100 + parsed.vat_percent), 2
        )
    if parsed.grand_total is None:
        result.warnings.append("Итоговая сумма расчёта не найдена; проверьте сохранённые значения Excel.")
    return result


def apply_riello_offer_terms(
    calc: RielloOfferCalc, *, currency: str | None = None, vat_rate: float | None = None,
) -> RielloOfferCalc:
    """Apply reviewed offer currency and VAT without changing the source data."""
    selected_currency = str(currency or calc.currency).upper()
    if selected_currency not in {"EUR", "USD", "KZT", "CHF"}:
        raise ValueError(f"Валюта КП не поддерживается: {selected_currency}")
    selected_vat = calc.vat_rate if vat_rate is None else float(vat_rate)
    if selected_vat is not None and not 0 <= selected_vat <= 100:
        raise ValueError("НДС должен быть от 0 до 100%.")
    reviewed = deepcopy(calc)
    reviewed.currency = selected_currency
    for item in reviewed.items:
        item.currency = selected_currency
    if selected_vat is not None and selected_vat != calc.vat_rate:
        original_rate = float(calc.vat_rate or 0)
        vat_amount = 0.0
        for item in reviewed.items:
            base = item.total / (1 + original_rate / 100)
            item.total = round(base * (1 + selected_vat / 100), 2)
            item.unit_price = item.total / item.qty if item.qty else item.total
            vat_amount += item.total - base
        reviewed.ddp_total = sum(item.total for item in reviewed.items)
        reviewed.vat_rate = selected_vat
        reviewed.vat_amount = round(vat_amount, 2)
        reviewed.price_includes_vat = selected_vat > 0
    return reviewed


def read_riello_offer_calc(path: str | Path, sheet_name: str | None = None) -> RielloOfferCalc:
    path = Path(path)
    if not path.exists():
        raise FileNotFoundError(f"Calc Riello не найден: {path}")

    if sheet_name:
        with closing(load_workbook(path, data_only=True, read_only=True, keep_links=False)) as workbook:
            if sheet_name not in workbook.sheetnames:
                raise ValueError(f"Лист «{sheet_name}» не найден в файле «{path.name}».")
            if sheet_name.lower().startswith("ups configuration"):
                raise ValueError("Лист 'UPS configuration' не содержит итоговые условия КП. Выберите лист расчёта CIP или DDP.")
            # Random cell access on a streaming worksheet re-reads its XML for each cell.
            sheet = CachedSheet(workbook[sheet_name], max_row=37)
            has_client_prices = any(
                is_client_price_table_header_values(
                    sheet.cell(row, 2).value, sheet.cell(row, 3).value,
                    sheet.cell(row, 6).value, sheet.cell(row, 7).value,
                )
                for row in range(1, min(sheet.max_row, 20) + 1)
            )
            if not has_client_prices:
                return _read_offer_sheet(sheet, path)
        return _read_client_price_sheet(path, sheet_name)

    formulas_wb = load_workbook(path, data_only=False, read_only=True)
    values_wb = load_workbook(path, data_only=True, read_only=True)
    try:
        sheet = _sheet_starting(formulas_wb, "UPS configuration")
        values_sheet = _sheet_starting(values_wb, "UPS configuration")
        if sheet is None or values_sheet is None:
            raise ValueError("В Calc не найден лист 'UPS configuration'. Выберите Calc, сформированный вкладкой Riello.")

        currency = _currency_from_header(sheet.cell(3, 8).value)
        result = RielloOfferCalc(path=path, sheet_name=sheet.title, currency=currency)

        for row in range(4, sheet.max_row + 1):
            model = str(sheet.cell(row, 2).value or "").strip()
            if not model:
                continue
            gross_marker = str(sheet.cell(row, 6).value or "").strip().lower()
            if model.upper() == "TOTAL" or gross_marker.startswith("gross total"):
                break

            code = str(sheet.cell(row, 3).value or "").strip()
            dimensions = str(sheet.cell(row, 4).value or "").strip()
            weight = _number(values_sheet.cell(row, 5).value, _number(sheet.cell(row, 5).value))
            unit_price = _number(values_sheet.cell(row, 6).value, _number(sheet.cell(row, 6).value))
            qty = _number(values_sheet.cell(row, 7).value, _number(sheet.cell(row, 7).value, 1.0)) or 1.0
            total = _number(values_sheet.cell(row, 8).value, 0.0)
            if total <= 0 and unit_price:
                total = unit_price * qty
            note = str(sheet.cell(row, 9).value or "").strip()
            result.items.append(
                RielloOfferItem(
                    model=model,
                    code=code,
                    qty=qty,
                    unit_price=unit_price,
                    total=total,
                    currency=currency,
                    dimensions=dimensions,
                    weight_kg=weight,
                    note=note,
                    kind=_kind_from_model(model, note),
                )
            )

        if not result.items:
            raise ValueError("На листе 'UPS configuration' не найдены позиции оборудования.")

        per_column_total, per_column_label = _read_ddp_columns(values_wb, result.items)
        if per_column_total is not None:
            result.ddp_total = per_column_total
            result.ddp_label = per_column_label or "DDP по позициям"
        else:
            result.ddp_total, result.ddp_label = _find_ddp_total(values_wb)
        if result.ddp_total is None:
            result.warnings.append(
                "Итоговая DDP-стоимость не прочитана из кэша формул Excel. "
                "Если Calc только что создан, откройте его в Excel, сохраните и нажмите F5."
            )
        return result
    finally:
        try:
            formulas_wb.close()
            values_wb.close()
        except Exception:
            pass


def preview_riello_offer_calc(path: str | Path, sheet_name: str | None = None) -> str:
    calc = read_riello_offer_calc(path, sheet_name)
    lines = [
        f"Calc: {calc.path.name}",
        f"Лист: {calc.sheet_name}",
        f"Валюта: {calc.currency}",
        f"Позиций: {len(calc.items)}",
        f"ИБП: {len(calc.equipment)}",
        f"Опций: {len(calc.options)}",
        "",
        "Позиции Calc:",
    ]
    for index, item in enumerate(calc.items, start=1):
        lines.append(
            f"{index}. [{item.kind}] {item.model} | код {item.code or '-'} | "
            f"кол-во {_fmt_qty(item.qty)} | цена {_fmt_money(item.unit_price)} {calc.currency} | "
            f"сумма {_fmt_money(item.total)} {calc.currency}"
        )
    lines.extend(["", f"Сумма строк оборудования: {_fmt_money(calc.source_total)} {calc.currency}"])
    if calc.ddp_total is not None:
        lines.append(f"Итог расчёта: {_fmt_money(calc.ddp_total)} {calc.currency}")
        if calc.ddp_label:
            lines.append(f"Источник итога: {calc.ddp_label}")
    if calc.delivery_terms:
        lines.append(f"Условия поставки: {calc.delivery_terms}")
    if calc.vat_rate is not None:
        lines.append(f"НДС: {_fmt_qty(calc.vat_rate)}%; сумма НДС: {_fmt_money(calc.vat_amount)} {calc.currency}")
    if calc.source_vat_rate:
        lines.append(
            f"НДС на исходном этапе: {_fmt_qty(calc.source_vat_rate)}%; "
            f"сумма {_fmt_money(calc.source_vat_amount)} {calc.source_currency}"
        )
    if calc.warnings:
        lines.extend(["", "Предупреждения:"])
        lines.extend(f"- {warning}" for warning in calc.warnings)
    return "\n".join(lines)


def validate_riello_word_template(path: str | Path) -> None:
    path = Path(path)
    if not path.exists():
        raise FileNotFoundError("Word-шаблон Riello не выбран или не найден.")
    document = Document(path)
    text_parts = [paragraph.text for paragraph in document.paragraphs]
    for table in document.tables:
        for row in table.rows:
            text_parts.extend(cell.text for cell in row.cells)
    full_text = "\n".join(text_parts)
    required = _REQUIRED_ITEM_TAGS + (
        "{{options_title}}", "{{opt_no}}", "{{opt_name}}", "{{opt_qty}}",
        "{{technical_specs_title}}", "{{technical_specs_parameter}}", "{{technical_specs_value}}",
    )
    missing = [tag for tag in required if tag not in full_text]
    if missing:
        raise ValueError(
            "Word-шаблон пока не размечен как шаблон КП. Не найдены теги таблицы: " + ", ".join(missing)
        )


def _offer_rows(calc: RielloOfferCalc) -> tuple[list[dict[str, Any]], float]:
    equipment = calc.items
    items: list[dict[str, Any]] = []

    # The selected calculation sheet supplies the final customer total.
    grand_total = calc.ddp_total if calc.ddp_total is not None else sum(item.total for item in equipment)

    for index, item in enumerate(equipment, start=1):
        total = item.total
        unit_price = total / item.qty if item.qty else total
        name = item.model
        if item.code:
            name += f" ({item.code})"
        items.append(
            {
                "item_no": index,
                "item_name": name,
                "item_qty": _fmt_qty(item.qty),
                "item_unit_price": _fmt_money(unit_price),
                "item_total": _fmt_money(total),
            }
        )
    if round(sum(round(item.total, 2) for item in equipment), 2) != round(grand_total, 2):
        raise ValueError("Итог расчёта расходится с суммой ценовых строк. Проверьте выбранный лист.")
    return items, float(grand_total)


def _riello_spec_blocks(calc: RielloOfferCalc) -> list[dict[str, Any]]:
    blocks = []
    for item in calc.items:
        composition = [{"description": item.model, "qty": _fmt_qty(item.qty)}]
        specs = [
            {"name": "Модель", "value": item.model},
            {"name": "Количество", "value": f"{_fmt_qty(item.qty)} шт."},
        ]
        if item.code:
            specs.append({"name": "Артикул", "value": item.code})
        if item.dimensions:
            specs.append({"name": "Габариты", "value": item.dimensions})
        if item.weight_kg:
            specs.append({"name": "Вес", "value": f"{_fmt_qty(item.weight_kg)} кг"})
        if item.note:
            specs.append({"name": "Примечание", "value": item.note})
        blocks.append({
            "model": item.model,
            "options_title": f"Состав поставки Riello {item.model}:",
            "options": composition,
            "technical_specs_title": f"Данные оборудования Riello {item.model}:",
            "technical_specs": specs,
        })
    return blocks


def generate_riello_word_offer(
    *,
    calc_path: str | Path,
    sheet_name: str | None = None,
    currency_override: str | None = None,
    vat_override: float | None = None,
    template_path: str | Path,
    output_dir: str | Path,
    client_name: str,
    signer_name: str = "",
    signer_position: str = "",
    manager_name: str = "",
    manager_position: str = "",
    manager_email: str = "",
    manager_phone: str = "",
    source_calc: RielloOfferCalc | None = None,
    offer_terms: dict[str, str] | None = None,
) -> Path:
    validate_riello_word_template(template_path)
    if source_calc is None:
        source_calc = read_riello_offer_calc(calc_path, sheet_name)
    elif source_calc.path != Path(calc_path) or source_calc.sheet_name != sheet_name:
        raise ValueError("Предпросмотр относится к другому файлу или листу Excel.")
    calc = apply_riello_offer_terms(
        source_calc,
        currency=currency_override,
        vat_rate=vat_override,
    )
    items, grand_total = _offer_rows(calc)
    if not items:
        raise ValueError("В Calc не найдены строки ИБП для ценовой таблицы КП.")

    currency_text = currency_name(calc.currency)
    installation = "Монтажные работы включены" if calc.installation_included else "Монтажные работы не включены"
    startup = "Пусконаладочные работы включены" if calc.installation_included else "Пусконаладочные работы не включены"
    replacements = {
        "{{client_company_full}}": client_name,
        "{{intro_text}}": "В ответ на Ваш запрос направляем коммерческое предложение на поставку оборудования Riello UPS.",
        "{{unit_price_header}}": f"Цена за единицу, {currency_text}",
        "{{total_price_header}}": f"Сумма, {currency_text}",
        "{{total_label}}": "ИТОГО",
        "{{grand_total}}": _fmt_money(grand_total),
        "{{total_price_block}}": build_total_price_block(grand_total, calc.currency, calc.vat_rate or 0),
        "{{payment_terms}}": "70% предоплата",
        "{{delivery_time}}": "Срок поставки уточняется после размещения заказа.",
        "{{delivery_terms}}": calc.delivery_terms or "; ".join(dict.fromkeys(item.note for item in calc.items if item.note)) or "Не указаны в выбранном расчёте.",
        "{{installation_terms}}": installation,
        "{{startup_terms}}": startup,
        "{{offer_validity}}": "Коммерческое предложение действительно в течение 30 календарных дней.",
        "{{currency_terms}}": build_currency_terms(calc.currency, calc.exchange_rate, calc.source_currency),
        "{{signer_name}}": signer_name,
        "{{signer_position}}": signer_position,
        "{{manager_name}}": manager_name,
        "{{manager_position}}": manager_position,
        "{{manager_email}}": manager_email,
        "{{manager_phone}}": manager_phone,
    }

    if offer_terms:
        for key in ("payment_terms", "delivery_time", "delivery_terms"):
            if key in offer_terms:
                replacements["{{" + key + "}}"] = offer_terms[key]

    return create_commercial_offer(
        template_path=template_path,
        output_dir=Path(output_dir),
        client_name=client_name,
        sheet_name=calc.sheet_name,
        replacements_for_version=lambda _version: dict(replacements),
        items=items,
        spec_blocks=_riello_spec_blocks(calc),
    )
