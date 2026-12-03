"""Data Center offers from row-oriented and horizontal SAM calculations."""
from __future__ import annotations

from pathlib import Path

from openpyxl import load_workbook

from core import excel_calc_parser as parser
from core.models import OfferContext
from core.offer_document import (
    build_currency_terms, create_commercial_offer, currency_name, format_money,
    format_qty, money_in_words,
)


SUPPLIER_TEXT = (
    "Компания SAM — эксклюзивный дистрибьютор STULZ в Республике Казахстан. "
    "STULZ (Гамбург, Германия) производит прецизионные кондиционеры для центров "
    "обработки данных и серверных помещений."
)


def read_calculation(path: str | Path, sheet_name: str | None = None):
    result = parser.parse_calculation(path, sheet_name=sheet_name)
    workbook = load_workbook(path, read_only=True, data_only=True, keep_links=False)
    try:
        sheet = parser.SheetIndex(workbook[result.sheet_name])
    finally:
        workbook.close()
    layout = parser._find_vertical_table_layout(sheet)
    if layout:
        # This direction has no option/specification appendix. The generic
        # options marker in a vertical Calc must not turn row numbers into options.
        result.options = []
        header, name_col, qty_col, unit_col, total_col = layout
        # Read currency only from the prices actually offered. Procurement and
        # margin columns often have another currency (or an obsolete format).
        currencies = set()
        data_rows = []
        for row in range(header + 1, sheet.max_row + 1):
            name = parser.normalize_text(sheet.value(row, name_col))
            if name in parser._TABLE_TOTAL_ALIASES or name.startswith("grand total"):
                break
            if not name or not parser._to_number(sheet.value(row, qty_col)):
                continue
            if all(parser._to_number(sheet.value(row, col)) is None
                   for col in (unit_col, total_col) if col):
                raise ValueError(
                    f"Строка {row}: нет сохранённых итоговых цен Data Center. "
                    "Пересчитайте и сохраните книгу в Excel."
                )
            data_rows.append(row)
            for col in (unit_col, total_col):
                if col and parser._to_number(sheet.value(row, col)) is not None:
                    currency = parser._currency_from_number_format(sheet.number_format(row, col))
                    if currency:
                        currencies.add(currency)
        if len(currencies) > 1:
            raise ValueError("В итоговых ценах Data Center указаны разные валюты. Проверьте Calc.")
        if currencies:
            result.currency = currencies.pop()
        else:
            result.currency = parser._currency_from_exchange_rate(result.exchange_rate) or result.currency
        if result.grand_total is not None:
            total = sum(float(item.total_price or 0) for item in result.items)
            if abs(total - result.grand_total) > 0.01:
                raise ValueError(
                    f"Сумма позиций Data Center {format_money(total)} отличается от итога "
                    f"Calc {format_money(result.grand_total)}. Проверьте выбранный лист."
                )
        # Service headers in a row-oriented calculation describe columns,
        # whereas the common service reader primarily handles horizontal rows.
        for field, aliases in (("installation", parser._INSTALLATION_ALIASES),
                               ("startup", parser._STARTUP_ALIASES)):
            columns = [col for row, col in sheet.find(aliases) if row <= header]
            if columns:
                amount = sum(float(parser._to_number(sheet.value(row, col)) or 0)
                             for row in data_rows for col in columns)
                setattr(result, field, parser.CalcService(amount > 0, amount=amount))
    else:
        # Horizontal calculators may also contain helper amounts in another
        # currency. Follow only the selected models' final price rows.
        rows = (parser._find_last_row(sheet, parser._UNIT_PRICE_ALIASES),
                parser._find_grand_total_row(sheet) or parser._find_last_row(sheet, parser._TOTAL_PER_QTY_ALIASES))
        currencies = {
            currency for item in result.items for row in rows if row
            if (currency := parser._currency_from_number_format(sheet.number_format(row, item.source_col)))
        }
        if len(currencies) > 1:
            raise ValueError("В итоговых ценах Data Center указаны разные валюты. Проверьте Calc.")
        if currencies:
            result.currency = currencies.pop()
    return result


def write_offer(review, context: OfferContext, parameters: dict) -> Path:
    total = sum(item.total for item in review.items)
    vat = float(review.vat or 0)
    vat_text = (f"с учетом НДС {format_qty(vat)}%" if review.vat_included and vat
                else f"без учета НДС {format_qty(vat)}%" if vat else "без НДС")
    fields = {key: getattr(context, key) for key in (
        "signer_name", "signer_position", "manager_name", "manager_position", "manager_email", "manager_phone",
    )}
    fields.update(
        client_company_full=context.client_name, supplier_text=SUPPLIER_TEXT,
        intro_text="Направляем коммерческое предложение на поставку оборудования и выполнение работ для центра обработки данных согласно таблице ниже.",
        unit_price_header=f"Цена за единицу, {currency_name(review.currency)}",
        total_price_header=f"Сумма, {currency_name(review.currency)}",
        total_label="ИТОГО", grand_total=format_money(total),
        total_price_block=f"{format_money(total)} {currency_name(review.currency)} ({money_in_words(total, review.currency)}), {vat_text}.",
        currency_terms=build_currency_terms(review.currency, review.raw.exchange_rate),
        payment_terms=parameters.get("payment_terms", ""), delivery_terms=review.delivery,
        delivery_time=parameters.get("delivery_time", ""),
        offer_validity="Срок действия предложения — 14 календарных дней.",
        warranty_terms="Гарантийные условия определяются производителем для каждого вида оборудования и согласовываются в договоре поставки.",
    )
    for key, label in (("installation", "Монтажные работы"), ("startup", "Пусконаладочные работы")):
        included = review.metadata.get(key)
        fields[key + "_terms"] = (f"{label} включены." if included is True
                                  else f"{label} не включены." if included is False
                                  else f"{label} согласовываются отдельно.")
    items = [dict(item_no=str(i), item_name=item.name, item_qty=format_qty(item.qty),
                  item_unit_price=format_money(item.unit_price), item_total=format_money(item.total))
             for i, item in enumerate(review.items, 1)]
    return create_commercial_offer(
        template_path=context.template_path, output_dir=context.output_dir,
        client_name=context.client_name, sheet_name=review.source.sheet,
        replacements_for_version=lambda version: {"{{" + key + "}}": value for key, value in fields.items()},
        items=items,
    )
