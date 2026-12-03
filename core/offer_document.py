"""Shared commercial offer rules and Word output for Stulz and Riello."""

from __future__ import annotations

from datetime import datetime
import math
from pathlib import Path
import re
from typing import Any, Callable

from num2words import num2words
from core.final_offer_word_maker import _CURRENCY_WORDS, _plural_form

from core.docx_renderer import render_docx


MONTHS_RU = (
    "января", "февраля", "марта", "апреля", "мая", "июня",
    "июля", "августа", "сентября", "октября", "ноября", "декабря",
)


def format_offer_date(dt: datetime | None = None) -> str:
    dt = dt or datetime.now()
    return f"{dt.day} {MONTHS_RU[dt.month - 1]} {dt.year} г."


def sanitize_filename(value: str) -> str:
    for char in '<>:"/\\|?*':
        value = value.replace(char, "")
    return value.strip() or "Client"


def extract_revision_number(value: str) -> int | None:
    match = re.search(r"(?:^|[\s_\-\(])(?:v|rev)\s*(\d+)(?:\)|\b|$)", value or "", re.I)
    return int(match.group(1)) if match else None


def find_next_offer_version(output_dir: Path, client_name: str = "", sheet_name: str = "") -> int:
    max_version = 0
    output_dir = Path(output_dir)
    if output_dir.exists():
        for file_path in output_dir.glob("*.docx"):
            if file_path.name.startswith("~$"):
                continue
            match = re.search(r"(?:^|[\s_\-])rev\s*(\d+)(?:\.docx|[\s_\-]|$)", file_path.name, re.I)
            if match:
                max_version = max(max_version, int(match.group(1)))
    return max_version + 1 if max_version else (extract_revision_number(sheet_name) or 1)


def build_offer_filename(client_name: str, offer_version: int, dt: datetime | None = None) -> str:
    dt = dt or datetime.now()
    client = sanitize_filename(client_name).replace(" ", "_")
    return f"offer_{client}_{dt:%d-%m-%y}_rev{offer_version}.docx"


def format_money(value: float) -> str:
    try:
        return f"{float(value):,.2f}".replace(",", "TEMP").replace(".", ",").replace("TEMP", "\u00a0")
    except Exception:
        return str(value)


def format_qty(value: float) -> str:
    try:
        number = float(value)
        return str(int(number)) if number.is_integer() else str(number)
    except Exception:
        return str(value)


def currency_name(currency: str) -> str:
    return {"KZT": "тенге", "EUR": "евро", "USD": "долларов США"}.get((currency or "").upper(), currency or "")


def money_in_words(amount: float, currency: str) -> str:
    whole_text, fraction = f"{abs(amount):.2f}".split(".")
    whole = int(whole_text)
    major, minor = _CURRENCY_WORDS.get(currency.upper(), ((currency,) * 3, ("",) * 3))
    words = num2words(whole, lang="ru")
    if amount < 0:
        words = "минус " + words
    return f"{words} {_plural_form(whole, major)} {fraction} {_plural_form(int(fraction), minor)}".strip()


def build_total_price_block(total: float, currency: str, vat_percent: float) -> str:
    vat = float(vat_percent or 0)
    vat_text = "без учета НДС" if abs(vat) < 0.001 else f"с учетом НДС {format_qty(vat)}%"
    return (
        f"{format_money(total)} {currency_name(currency)} "
        f"({money_in_words(total, currency)}), {vat_text}."
    )


def build_currency_terms(
    currency: str, exchange_rate: float | None, source_currency: str = "", *, language: str = "ru",
) -> str:
    """Describe the Calc rate; legacy calculations without a source code use EUR."""
    currency = (currency or "").strip().upper()
    source_currency = (source_currency or "").strip().upper() or "EUR"
    english = language == "en"
    if currency == "KZT":
        if (source_currency != "KZT" and exchange_rate is not None
                and math.isfinite(exchange_rate) and exchange_rate > 1.01):
            rate = format_money(exchange_rate).removesuffix(",00")
            if english:
                return (
                    f"The calculation was made in tenge at an exchange rate of 1 {source_currency} = {rate} tenge; "
                    "if this exchange rate increases by more than 1%, the offer price will no longer be valid."
                )
            return (
                "Расчет был сделан в тенге согласно курса "
                f"1 {source_currency} = {rate} тенге, "
                "при увеличении данного курса более чем на 1 % стоимость предложения будет неактуальна."
            )
        return "Prices are stated in tenge." if english else "Стоимость указана в тенге."
    if currency == "EUR":
        return (
            "Payment shall be made in tenge at the Bank CenterCredit exchange rate on the payment date."
            if english else "Взаиморасчет осуществляется в тенге по курсу БанкаЦентрКредит РК на день оплаты."
        )
    if currency == "USD":
        return (
            "Payment shall be made in tenge at the bank exchange rate on the payment date."
            if english else "Взаиморасчет осуществляется в тенге по курсу банка на день оплаты."
        )
    return (
        "Prices are stated in the currency of this commercial offer."
        if english else "Стоимость указана в валюте коммерческого предложения."
    )


def create_commercial_offer(
    *,
    template_path: Path,
    output_dir: Path,
    client_name: str,
    sheet_name: str,
    replacements_for_version: Callable[[int], dict[str, Any]],
    items: list[dict[str, Any]],
    spec_blocks: list[dict[str, Any]] | None = None,
) -> Path:
    """Apply the same revision, filename and Word rendering path for both brands."""
    output_dir = Path(output_dir)
    while True:
        version = find_next_offer_version(output_dir, client_name, sheet_name)
        replacements = replacements_for_version(version)
        replacements["{{offer_date}}"] = format_offer_date()
        replacements["{{offer_version}}"] = str(version)
        try:
            return render_docx(
                template_path=template_path,
                output_path=output_dir / build_offer_filename(client_name, version),
                replacements=replacements,
                items=items,
                spec_blocks=spec_blocks,
                exact_name=True,
            )
        except FileExistsError:
            continue
