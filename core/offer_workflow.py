"""Adapters for the unified offer screen; financial rules stay in brand parsers."""
from __future__ import annotations

from copy import deepcopy
from dataclasses import dataclass, field
from hashlib import sha256
from pathlib import Path
from tempfile import TemporaryDirectory
import math
import shutil

from core.models import OfferContext
from core.template_bindings import SUPPORTED, validate_template


class SourceChanged(ValueError):
    pass


@dataclass(frozen=True)
class SourceStamp:
    path: Path
    sheet: str
    modified: int
    size: int
    digest: str


def source_stamp(path: str | Path, sheet: str) -> SourceStamp:
    path = Path(path).resolve(strict=True)
    before = path.stat()
    digest = sha256()
    with path.open("rb") as stream:
        for chunk in iter(lambda: stream.read(1024 * 1024), b""):
            digest.update(chunk)
    after = path.stat()
    if (before.st_mtime_ns, before.st_size) != (after.st_mtime_ns, after.st_size):
        raise SourceChanged("Excel изменился во время чтения. Обновите проверку данных.")
    return SourceStamp(path, sheet, after.st_mtime_ns, after.st_size, digest.hexdigest())


@dataclass(frozen=True)
class ReviewItem:
    key: str
    name: str
    qty: float
    unit_price: float
    total: float
    unit: str = ""


@dataclass
class OfferReview:
    source: SourceStamp
    direction: str
    raw: object
    items: list[ReviewItem]
    currency: str = ""
    vat: float | None = None
    vat_included: bool | None = None
    delivery: str = ""
    warnings: list[str] = field(default_factory=list)
    metadata: dict = field(default_factory=dict)


def _number(value, label: str) -> float:
    if value is None or value == "":
        raise ValueError(f"{label}: нет сохранённого значения. Пересчитайте и сохраните книгу в Excel.")
    try:
        result = float(value)
    except (TypeError, ValueError) as exc:
        raise ValueError(f"{label}: нечисловое значение {value!r}") from exc
    if not math.isfinite(result):
        raise ValueError(f"{label}: недопустимое число")
    return result


def read_review(path: str | Path, sheet: str, direction: str = "") -> OfferReview:
    from core.excel_calc_parser import parse_calculation, read_sheet_names
    stamp = source_stamp(path, sheet)
    if sheet not in read_sheet_names(stamp.path):
        raise ValueError(f"Выбранный лист «{sheet}» недоступен. Обновите список листов.")
    raw = None
    warnings = []
    metadata = {}
    if direction == "riello":
        from core.riello_offer_word import read_riello_offer_calc, _offer_rows
        raw = read_riello_offer_calc(stamp.path, sheet)
        if raw.sheet_name != sheet:
            raise ValueError("Парсер вернул другой лист. Выберите поддерживаемый лист расчёта.")
        _offer_rows(raw)  # reject an unexplained mismatch before the preview is approved
        items = [ReviewItem(str(i), item.model, _number(item.qty, item.model),
                            _number(item.unit_price, item.model), _number(item.total, item.model))
                 for i, item in enumerate(raw.items)]
        currency, vat, included, delivery = raw.currency, raw.vat_rate, raw.price_includes_vat, raw.delivery_terms
        warnings = list(raw.warnings)
        metadata["installation"] = raw.installation_included
        metadata["startup"] = raw.installation_included
        metadata["exchange_rate"] = raw.exchange_rate
    else:
        if direction == "data_center":
            from brands.data_center import read_calculation
            common = read_calculation(stamp.path, sheet_name=sheet)
        else:
            common = parse_calculation(stamp.path, sheet_name=sheet)
        if common.sheet_name != sheet:
            raise ValueError("Не удалось разобрать именно выбранный лист расчёта.")
        warnings = list(common.warnings)
        currency, vat, included, delivery = common.currency or "", common.vat_percent, common.vat_included, common.delivery_basis or ""
        metadata = {name: getattr(common, name).included for name in ("engineering", "installation", "startup")}
        metadata.update(version=common.version, exchange_rate=common.exchange_rate,
                        options=list(common.options))
        if direction == "stulz":
            # Preserve legends and original row identity used by physical specifications.
            from brands.stulz_legend_runtime import load_calc
            from gui.pages.stulz_currency_runtime import detect_stulz_currency
            context = OfferContext("Stulz", stamp.path.parent, Path(), stamp.path,
                                   stamp.path.parent, "", sheet_name=sheet)
            raw = load_calc(context)
            currency = detect_stulz_currency(stamp.path, sheet) or currency
            raw.currency = currency
            items = [ReviewItem(str(i), item.name, _number(item.qty, item.name),
                                _number(item.unit_price, item.name), _number(item.total_price, item.name))
                     for i, item in enumerate(raw.items)]
        elif direction == "dc_eltek":
            from brands.dc_eltek import read_dc_eltek_offer_items
            raw = read_dc_eltek_offer_items(stamp.path, sheet)
            items = [ReviewItem(str(i), item["name"], _number(item["quantity"], item["name"]),
                                _number(item["unit_price"], item["name"]), _number(item["total"], item["name"]))
                     for i, item in enumerate(raw["items"])]
            delivery = raw.get("meta", {}).get("delivery_terms") or delivery
            metadata["additional_terms"] = raw.get("meta", {})
        else:
            raw = common
            items = [ReviewItem(str(i), item.name, _number(item.qty, item.name),
                                _number(item.unit_price, item.name), _number(item.total_price, item.name))
                     for i, item in enumerate(raw.items)]
        # Existing parsers can recover one price from another. Neither may be absent.
        if common.items and any(item.total_price is None and item.unit_price is None for item in common.items):
            raise ValueError("Нет сохранённых цен. Пересчитайте и сохраните книгу в Excel.")
        # In paired horizontal calculators grand_total may denote the last model
        # column, not the sum of all models. Only promote a parser-confirmed
        # client-price conflict, never compare that scalar to the complete order.
        conflicts = [warning for warning in warnings
                     if "отличается" in warning and "итоговой суммы" in warning]
        if conflicts:
            raise ValueError("\n".join(conflicts))
    if not items:
        raise ValueError("Формат не распознан или позиции не найдены. Выберите направление ниже и обновите проверку.")
    if any(item.qty <= 0 for item in items):
        raise ValueError("В расчёте есть позиции без положительного количества.")
    if source_stamp(stamp.path, sheet) != stamp:
        raise SourceChanged("Excel изменился во время проверки. Прочитайте лист заново.")
    return OfferReview(stamp, direction, raw, items, currency, vat, included, delivery, warnings, metadata)


def effective_review(review: OfferReview, selected: set[str], parameters: dict) -> OfferReview:
    """Return exactly the rows/values to be shown and written, without mutating cache."""
    result = deepcopy(review)
    indices = [i for i, item in enumerate(review.items) if item.key in selected]
    result.items = [result.items[i] for i in indices]
    result.currency = parameters.get("currency") or review.currency
    allowed = {"stulz": {"EUR", "USD", "KZT"}, "riello": {"EUR", "USD", "KZT", "CHF"},
               "dc_eltek": {"EUR", "USD", "KZT"}, "hvac": {"EUR", "USD", "KZT", "RUB"},
               "data_center": {"EUR", "USD", "KZT", "RUB"}}
    if result.currency and review.direction in allowed and result.currency not in allowed[review.direction]:
        raise ValueError(f"Валюта {result.currency} не поддерживается этим направлением.")
    result.delivery = parameters.get("delivery", review.delivery)
    if review.vat is None and review.direction in {"stulz", "dc_eltek", "data_center"}:
        result.vat = parameters.get("vat")
    if review.vat_included is None:
        result.vat_included = parameters.get("vat_included")
    if review.direction == "riello":
        from core.riello_offer_word import apply_riello_offer_terms
        result.raw.items = [result.raw.items[i] for i in indices]
        if len(indices) != len(review.items):
            result.raw.ddp_total = sum(item.total for item in result.raw.items)
        result.raw = apply_riello_offer_terms(result.raw, currency=result.currency,
                                              vat_rate=parameters.get("vat"))
        result.raw.delivery_terms = result.delivery
        result.vat = result.raw.vat_rate
        result.vat_included = result.raw.price_includes_vat
        result.items = [ReviewItem(review.items[i].key, item.model, item.qty, item.unit_price, item.total)
                        for i, item in zip(indices, result.raw.items)]
    elif review.direction == "stulz":
        result.raw.items = [result.raw.items[i] for i in indices]
        for i, item in zip(indices, result.raw.items):
            item.source_index = i
            item.no = indices.index(i) + 1
        result.raw.currency = result.currency
        result.raw.delivery_basis = result.delivery
        if result.vat is not None:
            result.raw.vat_percent = result.vat
    elif review.direction == "dc_eltek":
        from brands.dc_eltek import summarize_items
        result.raw["items"] = [result.raw["items"][i] for i in indices]
        for i, item in enumerate(result.raw["items"], 1):
            item["number"], item["currency"] = i, result.currency
            if result.vat is not None:
                rate = result.vat if result.vat_included is not False else 0
                item["vat_percent"] = rate
                item["total_without_vat"] = item["total"] / (1 + rate / 100)
                item["vat_amount"] = item["total"] - item["total_without_vat"]
        result.raw["summary"].update(summarize_items(result.raw["items"], result.currency))
        result.raw["meta"]["delivery_terms"] = result.delivery
    else:
        result.raw.items = [result.raw.items[i] for i in indices]
    return result


def match_specifications(review: OfferReview, project: str, spec_dir: str, previous: dict) -> list[dict]:
    from gui.pages.stulz_calc_mapping_runtime import match_spec_rows
    context = OfferContext("Stulz", Path(project), Path(), review.source.path,
                           review.source.path.parent, "", sheet_name=review.source.sheet,
                           pdf_dir=Path(spec_dir or project))
    return match_spec_rows(context, review.raw.items, previous)


def data_center_vat_hint(included: bool | None, rate: float | None) -> str:
    if included is None:
        return "В поле «НДС» выберите, включён ли НДС в цены Calc."
    if included and rate is None:
        return "В поле «НДС» укажите ставку, включённую в цены Calc."
    return ""


def generate_reviewed(review: OfferReview, selected: set[str], parameters: dict,
                      context: OfferContext, *, language: str = "ru") -> Path:
    """Write from a reviewed immutable snapshot; destination always follows original Calc."""
    if review.direction not in SUPPORTED:
        raise ValueError("Формирование пока не подключено для выбранного направления.")
    if context.calc_path.resolve() != review.source.path or context.sheet_name != review.source.sheet:
        raise SourceChanged("Проверка относится к другому файлу или листу.")
    if not context.project_dir.is_dir() or not context.client_name.strip():
        raise ValueError("Выберите папку проекта и укажите клиента.")
    if not review.source.path.is_relative_to(context.project_dir.resolve()):
        raise ValueError("Выбранный Calc должен принадлежать текущему проекту.")
    status = validate_template(review.direction, context.template_path)
    if not status.valid:
        raise ValueError(f"Шаблон {context.brand}: {status.message}. Измените привязку в настройках.")
    if source_stamp(review.source.path, review.source.sheet) != review.source:
        raise SourceChanged("Расчёт изменился после просмотра. Обновите проверку данных.")
    effective = effective_review(review, selected, parameters)
    if not effective.items:
        raise ValueError("Выберите хотя бы одну позицию для КП.")
    if not effective.currency:
        raise ValueError("Валюта не определена. Укажите валюту КП.")
    if review.direction == "data_center":
        hint = data_center_vat_hint(effective.vat_included, effective.vat)
        if hint:
            raise ValueError(hint)
    if review.direction in {"stulz", "dc_eltek", "riello"} and effective.vat is None:
        raise ValueError("В Calc не указана ставка НДС. Укажите её в блоке «Проект».")
    if review.direction in {"stulz", "dc_eltek", "hvac"} and parameters.get("vat_included") is None and effective.vat_included is None:
        raise ValueError("Укажите, включён ли НДС в исходные цены Calc.")
    if review.direction in {"stulz", "dc_eltek"} and effective.vat_included is False and effective.vat:
        raise ValueError("Для КП этого направления нужны итоговые цены с НДС либо ставка 0% для цен без НДС. Выберите соответствующий лист Calc.")
    context = deepcopy(context)
    context.output_dir = review.source.path.parent
    terms = {key: parameters.get(key, "") for key in ("payment_terms", "delivery_time", "delivery_terms")}
    terms["delivery_terms"] = effective.delivery
    with TemporaryDirectory(prefix="sam-reviewed-") as directory:
        snapshot = Path(directory) / review.source.path.name
        shutil.copyfile(review.source.path, snapshot)
        if sha256(snapshot.read_bytes()).hexdigest() != review.source.digest or source_stamp(review.source.path, review.source.sheet) != review.source:
            raise SourceChanged("Calc изменился при подготовке КП. Обновите проверку данных.")
        context.calc_path = snapshot
        # Pin the validated template too: settings/file changes cannot replace it mid-job.
        template_snapshot = Path(directory) / "offer_template.docx"
        shutil.copyfile(context.template_path, template_snapshot)
        template_status = validate_template(review.direction, template_snapshot)
        if not template_status.valid:
            raise ValueError(f"Шаблон изменился: {template_status.message}")
        context.template_path = template_snapshot
        if review.direction == "stulz":
            from brands.registry import get_brand_module
            # The mature renderer consumes explicit PDF mappings separately from
            # Calc rows. Disable mappings of excluded original positions as well.
            for row in context.spec_models:
                key = str(row.get("calc_key", ""))
                if key.startswith("calc:"):
                    row["enabled"] = bool(row.get("enabled", True) and key.split(":", 2)[1] in selected)
            context.brand_options.update(stulz_currency=effective.currency,
                                         stulz_payment_terms=terms["payment_terms"], offer_terms=terms)
            return get_brand_module("Stulz").make_offer(context, calc=effective.raw)
        if review.direction == "riello":
            from core.riello_offer_word import generate_riello_word_offer
            effective.raw.path = snapshot
            return generate_riello_word_offer(
                calc_path=snapshot, sheet_name=review.source.sheet, source_calc=effective.raw,
                template_path=context.template_path, output_dir=context.output_dir,
                client_name=context.client_name, offer_terms=terms,
                **{key: getattr(context, key) for key in ("signer_name", "signer_position", "manager_name",
                                                         "manager_position", "manager_email", "manager_phone")})
        if review.direction == "dc_eltek":
            return _write_dc(effective.raw, context, terms, language)
        if review.direction == "data_center":
            from brands.data_center import write_offer
            return write_offer(effective, context, parameters)
        return _write_hvac(effective, context, parameters)


def _write_dc(parsed: dict, context: OfferContext, terms: dict, language: str) -> Path:
    from docx import Document
    from brands import dc_eltek as base, dc_eltek_en as english
    from core.output_files import staged_output
    values = (english if language == "en" else base)._context_values(context)
    while True:
        revision = base.find_next_offer_version(context.output_dir, context.client_name, context.sheet_name)
        builder = english._build_replacements if language == "en" else base.build_replacements
        replacements = builder(values, parsed, revision)
        replacements.update({"{{" + key + "}}": value for key, value in terms.items()})
        filename = base.build_offer_filename(context.client_name, revision)
        if language == "en":
            filename = filename.replace(".docx", "_EN.docx")
        output = context.output_dir / filename
        try:
            with staged_output(output) as temporary:
                document = Document(context.template_path)
                base._fill_equipment_table(document, base.build_offer_items(parsed),
                                           "TOTAL" if language == "en" else "ИТОГО",
                                           replacements["{{grand_total}}"])
                base._replace_tags(document, replacements)
                if language == "en":
                    english._replace_static_texts_for_english(document)
                document.save(temporary)
            return output
        except FileExistsError:
            continue


def _write_hvac(review: OfferReview, context: OfferContext, parameters: dict) -> Path:
    from datetime import datetime
    from core.final_offer_word_maker import make_final_offer, RepeatingTable
    from core.excel_calc_parser import format_money, format_qty
    from core.offer_document import build_currency_terms, format_offer_date, sanitize_filename
    from gui.pages.hvac_page import _format_total_price_block, _currency_name_ru
    from core.output_files import staged_output
    total = sum(item.total for item in review.items)
    fields = {key: getattr(context, key) for key in ("signer_name", "signer_position", "manager_name",
                                                   "manager_position", "manager_email", "manager_phone")}
    fields.update(offer_date=format_offer_date(), offer_version=parameters.get("version") or "1",
                  client_company_full=context.client_name, intro_text="", project_name=parameters.get("project_name", ""),
                  data_file_name=parameters.get("basis_files", []), delivery_terms=review.delivery,
                  payment_terms=parameters.get("payment_terms", ""), delivery_time=parameters.get("delivery_time", ""),
                  unit_price_header=f"Цена за ед., {review.currency}", total_price_header=f"Сумма, {review.currency}",
                  total_label="Итого", grand_total=format_money(total), currency_name=_currency_name_ru(review.currency),
                  currency_terms=build_currency_terms(review.currency, review.raw.exchange_rate),
                  total_price_block=_format_total_price_block(total, review.currency,
                      parameters.get("vat_included") is True, review.vat))
    fields.update(installation_terms="Монтажные работы включены." if parameters.get("installation") else "Монтажные работы не включены.",
                  startup_terms="Пуско-наладочные работы включены." if parameters.get("startup") else "Пуско-наладочные работы не включены.",
                  engineering_terms="Инжиниринг включен, срок выполнения от 7 недель." if parameters.get("engineering") else "Инжиниринг не включен.")
    rows = [dict(item_no=str(i), item_name=item.name, item_qty=format_qty(item.qty),
                 item_unit_price=format_money(item.unit_price), item_total=format_money(item.total))
            for i, item in enumerate(review.items, 1)]
    version = sanitize_filename(str(fields["offer_version"]))
    filename = f"Offer_{sanitize_filename(context.client_name)}_{datetime.now():%d-%m-%y}(v{version}) HVAC.docx"
    output = context.output_dir / filename
    # Preserve manual HVAC version, but never overwrite an existing result silently.
    suffix = 0
    while True:
        candidate = output if not suffix else output.with_stem(output.stem + f"_{suffix}")
        try:
            with staged_output(candidate) as temporary:
                make_final_offer(context.template_path, temporary, fields,
                                 [RepeatingTable("item_name", rows, required=True)],
                                 clear_unresolved=True, overwrite=True)
            return candidate
        except FileExistsError:
            suffix += 1
