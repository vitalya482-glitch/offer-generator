from __future__ import annotations

import re
from dataclasses import dataclass
from functools import lru_cache
from pathlib import Path
from typing import Iterable

from pypdf import PdfReader

from core.stulz_reference import load_stulz_options, load_missing_options, save_missing_options


@dataclass
class StulzCalcTotals:
    model: str = ""
    quantity: float | None = None
    total_list_price: float | None = None
    total_purchase_price: float | None = None
    unit_list_price: float | None = None
    unit_purchase_price: float | None = None
    currency: str = ""


@dataclass
class StulzOptionRow:
    code: str
    source_name: str
    description: str
    qty: str
    translated: bool = True


# STULZ factories use several option-code families. German Calc files usually
# contain numeric codes, while the Italian factory uses codes such as
# ACTKPDC1010HM, PSC and WinterKit_05. Currency abbreviations are explicitly
# excluded so price/footer rows cannot be mistaken for options.
CODE_RE = r"(?!(?:EUR|USD|KZT)\b)(?:\d{6,8}|[A-ZА-Я][A-ZА-Я0-9_+\-]{1,30})"
ROW_START_RE = re.compile(
    rf"^\s*(?P<qty>\d+(?:[\.,]\d+)?)\s+(?P<code>{CODE_RE})\s+(?P<name>.+?)\s*$",
    re.IGNORECASE,
)
WEIRD_ROW_RE = re.compile(
    rf"(?ms)^\s*(?P<qty>\d+(?:[\.,]\d+)?)\s+[^\n]*?\b(?:EUR|USD|KZT)\s*(?P<code>{CODE_RE})\s+(?P<name>.*?)(?=\n\s*\d+(?:[\.,]\d+)?\s+[^\n]*?\b(?:EUR|USD|KZT)\s*{CODE_RE}\s+|\nTotal per device:|\nQuantity:|\Z)",
    re.IGNORECASE,
)


def extract_pdf_text(path: str | Path) -> str:
    pdf = Path(path).absolute()
    info = pdf.stat()
    return _read_pdf_text(pdf, info.st_mtime_ns, info.st_size)


@lru_cache(maxsize=64)
def _read_pdf_text(path: Path, mtime_ns: int, size: int) -> str:
    reader = PdfReader(str(path))
    text = "\n".join(page.extract_text() or "" for page in reader.pages)
    if _is_order_spec(text):
        # The plain text layer groups labels separately from their values.
        return "\n".join(page.extract_text(extraction_mode="layout", layout_mode_space_vertically=False)
                         for page in reader.pages)
    return text


def _is_order_spec(text: str) -> bool:
    return text.lstrip().lower().startswith("order specification")


def spec_pdf_priority(path: Path) -> int:
    """Prefer a priced Calc PDF over OrderSpec for the same model and folder."""
    stem = path.stem.lower()
    if "orderspec" in re.sub(r"[\s_-]+", "", stem):
        return 2
    return 1 if "calc" in stem else 0


def _clean_text(value: str) -> str:
    value = (value or "").replace("\r", "\n")
    value = re.sub(r"\s+", " ", value)
    return value.strip()


def _normalize(value: str) -> str:
    value = _clean_text(value).lower().replace("ё", "е")
    value = re.sub(r"[^a-zа-я0-9]+", " ", value)
    return re.sub(r"\s+", " ", value).strip()


def _strip_price_tail(value: str) -> str:
    value = _clean_text(value)
    value = re.sub(r"\s+\d[\d\s]*[\.,]\d{2}\s*(?:EUR|USD|KZT)?\s*$", "", value, flags=re.IGNORECASE)
    value = re.sub(r"\s+(?:EUR|USD|KZT)\s+\d[\d\s]*[\.,]\d{2}\s*(?:EUR|USD|KZT)?\s*$", "", value, flags=re.IGNORECASE)
    return _clean_text(value)


def _build_option_lookup() -> tuple[dict[str, dict[str, str]], list[dict[str, str]]]:
    rows = load_stulz_options()
    by_code = {str(row.get("code", "")).strip(): row for row in rows if str(row.get("code", "")).strip()}
    return by_code, rows


def _auto_translate_condenser_option(source_name: str) -> str | None:
    text = source_name or ""

    if "condenser" not in text.lower():
        return None

    match = re.search(r"\b(KSV[0-9A-Z]+p?)\b", text, re.IGNORECASE)
    if not match:
        return None

    condenser_model = match.group(1)

    return (
        f"Конденсатор воздушного охлаждения {condenser_model} (для одного контура хладагента).\n"
        "Предназначается для наружного монтажа. Может монтироваться как горизонтально, "
        "так и вертикально к плоскости монтажа. Каркас устойчив к коррозии, сделан из алюминия."
    )


def _lookup_description(
    code: str,
    source_name: str,
    by_code: dict[str, dict[str, str]],
    rows: list[dict[str, str]],
) -> tuple[str, bool]:
    row = by_code.get(code)
    if row:
        description = (row.get("ru_description") or "").strip()
        if description:
            return description, True

    source_norm = _normalize(source_name)
    for candidate in rows:
        candidate_name = candidate.get("source_name", "")
        candidate_norm = _normalize(candidate_name)
        if candidate_norm and (candidate_norm in source_norm or source_norm in candidate_norm):
            description = (candidate.get("ru_description") or "").strip()
            if description:
                return description, True

    condenser_description = _auto_translate_condenser_option(source_name)
    if condenser_description:
        return condenser_description, True

    return source_name, False


def _remember_missing_option(code: str, source_name: str) -> None:
    missing = load_missing_options()
    key = (code.strip(), _normalize(source_name))
    existing = {(row.get("code", "").strip(), _normalize(row.get("source_name", ""))) for row in missing}
    if key in existing:
        return
    missing.append({"code": code.strip(), "source_name": source_name.strip(), "ru_description": ""})
    save_missing_options(missing)


def _looks_like_option_code(code: str) -> bool:
    """Reject ordinary prose tokens while accepting factory-specific option codes."""

    raw = (code or "").strip()
    if not raw or raw.upper() in {"EUR", "USD", "KZT"}:
        return False
    # Numeric/alphanumeric/underscore codes are unambiguous:
    # 1401862, ACTKPDC1010HM, WinterKit_05.
    if re.search(r"[0-9_+\-]", raw):
        return True
    # A few Italian options use a short pure-uppercase code, e.g. PSC.
    return raw.isupper() and 2 <= len(raw) <= 12


def _parse_weird_price_before_code_rows(text: str) -> Iterable[tuple[str, str, str]]:
    for match in WEIRD_ROW_RE.finditer(text):
        qty = match.group("qty").replace(",", ".").strip()
        code = match.group("code").strip()
        if not _looks_like_option_code(code):
            continue
        name = _strip_price_tail(match.group("name"))
        name = re.sub(r"\b(?:EUR|USD|KZT)\b.*$", "", name, flags=re.IGNORECASE).strip()
        if code and name and "total per device" not in name.lower():
            yield qty, code, name


def _parse_normal_rows(text: str) -> Iterable[tuple[str, str, str]]:
    rows: list[tuple[str, str, list[str]]] = []
    current: tuple[str, str, list[str]] | None = None

    for raw_line in text.splitlines():
        line = raw_line.strip()
        if not line:
            continue

        low = line.lower()
        if low.startswith("total per device") or low.startswith("quantity:") or low.startswith("basic unit"):
            if current:
                rows.append(current)
                current = None
            break

        match = ROW_START_RE.match(line)
        if match:
            if current:
                rows.append(current)
            current = (
                match.group("qty").replace(",", ".").strip(),
                match.group("code").strip(),
                [match.group("name").strip()],
            )
            continue

        if current and not re.match(r"^(?:EUR|USD|KZT)\b", line, re.IGNORECASE):
            current[2].append(line)

    if current:
        rows.append(current)

    for qty, code, parts in rows:
        if not _looks_like_option_code(code):
            continue
        name = _strip_price_tail(" ".join(parts))
        name = re.sub(r"\b(?:EUR|USD|KZT)\b.*$", "", name, flags=re.IGNORECASE).strip()
        if code and name and "total per device" not in name.lower():
            yield qty, code, name


def _parse_raw_options(text: str) -> Iterable[tuple[str, str, str]]:
    if _is_order_spec(text):
        yield from _parse_order_options(text)
        return
    yielded: set[tuple[str, str, str]] = set()

    for parser in (_parse_normal_rows, _parse_weird_price_before_code_rows):
        for qty, code, name in parser(text):
            key = (qty, code, _normalize(name))
            if key in yielded:
                continue
            yielded.add(key)
            yield qty, code, name


def _parse_order_options(text: str) -> Iterable[tuple[str, str, str]]:
    """OrderSpec prints article, quantity, wrapped description and two prices."""
    row_start = re.compile(rf"^\s*({CODE_RE})[ \t]+(\d+(?:[.,]\d+)?)[ \t]+(.+)$")
    amount = r"\d+(?:[ \u00a0]\d{3})*[.,]\d{2}"
    prices = re.compile(rf"[ \t]{{2,}}{amount}[ \t]+{amount}\s*$")
    code = qty = ""
    description: list[str] = []
    in_table = False
    for line in text.splitlines():
        if re.search(r"Sales price\s+Purchase price", line, re.I):
            in_table = True
            continue
        if not in_table:
            continue
        if "Total per device:" in line:
            break
        if line.lstrip().startswith(("StulzSelect ", "Date :", "Partner / filial order no.:", "Project:")):
            in_table = False
            continue
        row_text = prices.sub("", line)
        # The unit itself precedes the options, e.g. "ASU 221 A(CA99487)".
        if re.fullmatch(r"\s*[A-Z]{2,6}\s+[A-Z0-9 -]+\([A-Z0-9_-]+\)\s*", row_text):
            continue
        match = row_start.match(row_text)
        if match:
            if description:
                yield qty, code, _clean_text(" ".join(description))
            code, qty, name = match.groups()
            description = [name]
        elif description and line.startswith(" ") and line.strip():
            description.append(row_text.strip())
    if description:
        yield qty, code, _clean_text(" ".join(description))


def _format_qty(option_qty: str, equipment_qty: float | int) -> str:
    try:
        oq = float(str(option_qty).replace(",", "."))
        oq_text = str(int(oq)) if oq.is_integer() else str(oq).replace(".", ",")
    except Exception:
        oq_text = str(option_qty)

    try:
        eq = float(equipment_qty)
        eq_text = str(int(eq)) if eq.is_integer() else str(eq).replace(".", ",")
    except Exception:
        eq_text = str(equipment_qty or 1)

    return f"{oq_text} * {eq_text} шт"


def parse_stulz_calc_options(path: str | Path, equipment_qty: float | int = 1) -> list[StulzOptionRow]:
    text = extract_pdf_text(path)
    by_code, rows = _build_option_lookup()
    result: list[StulzOptionRow] = []

    seen: set[str] = set()

    for raw_qty, code, source_name in _parse_raw_options(text):
        code = code.strip()

        if code in seen:
            continue

        seen.add(code)

        description, translated = _lookup_description(code, source_name, by_code, rows)

        if not translated:
            _remember_missing_option(code, source_name)

        result.append(
            StulzOptionRow(
                code=code,
                source_name=source_name,
                description=description,
                qty=_format_qty(raw_qty, equipment_qty),
                translated=translated,
            )
        )

    return result


MONEY_RE = re.compile(r"(?P<amount>\d[\d\s\u00a0]*[\.,]\d{2})\s*(?P<currency>EUR|USD|KZT)", re.IGNORECASE)


def _parse_money_value(value: str) -> float | None:
    try:
        cleaned = (value or "").replace("\u00a0", " ").replace(" ", "").replace(",", ".")
        return float(cleaned)
    except Exception:
        return None


def _fmt_model_from_code_row(text: str) -> str:
    """Extract the main equipment model from German and Italian STULZ Calc PDFs.

    Common German text layers look like:
        1401862 ASD 211 A 26 860,00 EUR
        ASD 211 A1401862 9 401,00 EUR

    Italian StulzSelect PDFs use an alphanumeric article code and may glue it
    directly to a numeric model variant:
        A02567 SXL 60 0 14 050,00 EUR
        SXL 60 0A02567 4 917,50 EUR
    """

    equipment_code_re = r"(?:\d{6,8}|[A-Z]\d{4,8})"
    money_re = r"\d[\d\s\u00a0]*[\.,]\d{2}\s*(?:EUR|USD|KZT)"
    # STULZ model families include both numeric variants (ASU 1152 A) and
    # letter-prefixed numeric variants (SXL A0 0). In newer PDFs the article
    # code is joined directly to the final model token, so allow both shapes
    # while keeping the article code outside the captured model.
    model_re = r"[A-Z]{2,6}\s*(?:[A-Z]\s*)?\d{1,4}(?:\s*(?:[A-Z]{1,3}|\d{1,2}))?"

    patterns = (
        # Code first: A02567 SXL 60 0 ... / 1401862 ASD 211 A ...
        re.compile(
            rf"(?m)^\s*(?:{equipment_code_re})\s+(?P<model>{model_re})\s+{money_re}",
            re.IGNORECASE,
        ),
        # Model first; code may be attached: SXL 60 0A02567 ... / ASD 211 A1401862 ...
        re.compile(
            rf"(?m)^\s*(?P<model>{model_re})\s*(?:{equipment_code_re})\s+{money_re}",
            re.IGNORECASE,
        ),
        # Compatibility fallback for text layers that separate the model/code
        # correctly but scramble the first price column.
        re.compile(
            rf"(?m)^\s*(?P<model>{model_re})\s*(?:{equipment_code_re})\s+",
            re.IGNORECASE,
        ),
    )

    for pattern in patterns:
        for match in pattern.finditer(text):
            model = _clean_text(match.group("model"))
            if not model:
                continue
            low = model.lower()
            if any(
                skip in low
                for skip in (
                    "controller",
                    "condenser",
                    "display",
                    "cable",
                    "power supply",
                    "shutdown",
                    "unit-base",
                )
            ):
                continue
            return model
    return ""


def _line_amounts_for_label(text: str, label: str) -> list[tuple[float, str]]:
    for line in text.splitlines():
        if label.lower() not in line.lower():
            continue
        result: list[tuple[float, str]] = []
        for match in MONEY_RE.finditer(line):
            value = _parse_money_value(match.group("amount"))
            if value is not None:
                result.append((value, match.group("currency").upper()))
        return result
    return []


def _final_star_amount(text: str) -> tuple[float, str] | None:
    matches = list(MONEY_RE.finditer(text))
    for match in reversed(matches):
        tail = text[match.end(): match.end() + 5]
        if "*" in tail:
            value = _parse_money_value(match.group("amount"))
            if value is not None:
                return value, match.group("currency").upper()
    return None


def parse_stulz_calc_totals(path: str | Path) -> StulzCalcTotals:
    """Parse final commercial totals from STULZ Calc.pdf.

    The important values for offer calculation are taken from the
    "Total per quantity" line, because it already includes the selected
    options, condensers and discounts.
    """
    text = extract_pdf_text(path)
    if _is_order_spec(text):
        selected = re.search(r"(?im)^[ \t]*Selected unit:[ \t]*(.+?)\s*$", text)
        totals = StulzCalcTotals(model=_clean_text(selected[1]) if selected else "")
    else:
        totals = StulzCalcTotals(model=_fmt_model_from_code_row(text))

    quantity_match = re.search(r"Quantity:\s*(\d+(?:[\.,]\d+)?)", text, re.IGNORECASE)
    if not quantity_match:
        # Some Calc PDFs are extracted as "79 960,002Quantity".
        quantity_match = re.search(r"(?:\d[\d\s\u00a0]*[\.,]\d{2})(\d+)Quantity", text, re.IGNORECASE)
    if quantity_match:
        try:
            totals.quantity = float(quantity_match.group(1).replace(",", "."))
            if float(totals.quantity).is_integer():
                totals.quantity = int(totals.quantity)
        except Exception:
            totals.quantity = None

    per_device_amounts = _line_amounts_for_label(text, "Total per device:")
    if per_device_amounts:
        totals.unit_list_price = per_device_amounts[0][0]
        totals.unit_purchase_price = per_device_amounts[-1][0]
        if not totals.currency:
            totals.currency = per_device_amounts[-1][1]

    per_quantity_amounts = _line_amounts_for_label(text, "Total per quantity:")
    if len(per_quantity_amounts) >= 2:
        totals.total_list_price = per_quantity_amounts[0][0]
        totals.total_purchase_price = per_quantity_amounts[-1][0]
        totals.currency = per_quantity_amounts[-1][1]
    elif len(per_quantity_amounts) == 1:
        totals.total_purchase_price = per_quantity_amounts[0][0]
        totals.currency = per_quantity_amounts[0][1]

    final_amount = _final_star_amount(text)
    if final_amount and totals.total_purchase_price is None:
        totals.total_purchase_price, totals.currency = final_amount

    if totals.quantity and totals.unit_list_price is not None and totals.total_list_price is None:
        totals.total_list_price = totals.unit_list_price * float(totals.quantity)
    if totals.quantity and totals.unit_purchase_price is not None and totals.total_purchase_price is None:
        totals.total_purchase_price = totals.unit_purchase_price * float(totals.quantity)
    if totals.quantity and totals.total_list_price is not None and totals.unit_list_price is None:
        totals.unit_list_price = totals.total_list_price / float(totals.quantity)
    if totals.quantity and totals.total_purchase_price is not None and totals.unit_purchase_price is None:
        totals.unit_purchase_price = totals.total_purchase_price / float(totals.quantity)

    return totals
