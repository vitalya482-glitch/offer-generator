"""Persistent, per-direction Word templates shared by settings and offer UI."""
from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
import re

from core.runtime_paths import resource_path


DIRECTIONS = {
    "stulz": "Stulz", "riello": "Riello", "dc_eltek": "DC Eltek",
    "battery": "Battery", "hvac": "HVAC", "genset": "Genset",
    "data_center": "Data Center",
}
SUPPORTED = {"stulz", "riello", "dc_eltek", "hvac", "data_center"}
DEFAULT_TEMPLATES = {
    "stulz": "templates/Stulz/Offer_Company_22-05-26_TAGGED_stulz.docx",
    "riello": "templates/riello/Offer_Company_17-08-26_TAGGED_UPS.docx",
    "dc_eltek": "templates/dc_eltek/Offer_Company_02-07-26_TAGGED_Eltek.docx",
    "hvac": "templates/HVAC/Offer_Company_22-05-26_TAGGED_HVAC.docx",
    "data_center": "templates/DataCenter/Offer_Company_TAGGED_DataCenter.docx",
}
LEGACY_KEYS = {
    "stulz": ("template_path",), "riello": ("riello_offer/template_path",),
    "dc_eltek": ("dc_eltek_template_path",), "hvac": ("hvac/template_path",),
}
COMMON_TAGS = {
    "offer_date", "offer_version", "client_company_full", "item_no", "item_name",
    "item_qty", "item_unit_price", "item_total", "grand_total", "total_price_block",
    "unit_price_header", "total_price_header", "total_label", "payment_terms",
    "delivery_terms", "delivery_time", "signer_name", "signer_position",
    "manager_name", "manager_position", "manager_email", "manager_phone",
    "installation_terms", "startup_terms",
}
SPEC_TAGS = {
    "options_title", "opt_no", "opt_name", "opt_qty", "technical_specs_title",
    "technical_specs_parameter", "technical_specs_value",
}


def direction_id(value: str) -> str:
    text = str(value).strip().lower().replace(" ", "_")
    return "genset" if text == "generator" else text


def binding_key(direction: str) -> str:
    return f"offer_templates/{direction_id(direction)}"


@dataclass(frozen=True)
class TemplateStatus:
    valid: bool
    message: str
    supported: bool = True


def validate_template(direction: str, path_text: str | Path) -> TemplateStatus:
    """Check actual tags and repeating rows, including tags split across runs."""
    direction = direction_id(direction)
    supported = direction in SUPPORTED
    if not str(path_text).strip():
        return TemplateStatus(False, "Не назначен", supported)
    path = Path(path_text)
    if path.suffix.lower() != ".docx":
        return TemplateStatus(False, "Ожидается файл Word .docx", supported)
    try:
        from docx import Document
        document = Document(path)
        def text(element):
            return "".join(node.text or "" for node in element.iter()
                           if node.tag.endswith("}t"))
        parts = [text(p) for p in document.element.iter() if p.tag.endswith("}p")]
        # Header/footer tags may supply common fields, but price rows must be in body.
        for section in document.sections:
            for part in (section.header, section.footer):
                parts.extend(text(p) for p in part._element.iter() if p.tag.endswith("}p"))
        tags = set(re.findall(r"\{\{(\w+)\}\}", "\n".join(parts)))
        if not supported:
            return TemplateStatus(True, "Файл доступен; формирование пока не подключено", False)
        required = COMMON_TAGS | (SPEC_TAGS if direction in {"stulz", "riello"} else set())
        if direction == "hvac":
            required |= {"engineering_terms", "project_name", "data_file_name", "currency_name"}
        else:
            required |= {"currency_terms", "offer_validity", "intro_text"}
        missing = sorted(required - tags)
        if missing:
            return TemplateStatus(False, "Не найдены теги: " + ", ".join(missing))
        row_tags = {"item_no", "item_name", "item_qty", "item_unit_price", "item_total"}
        rows = [set(re.findall(r"\{\{(\w+)\}\}", text(row)))
                for row in document.element.iter() if row.tag.endswith("}tr")]
        if not any(row_tags <= row for row in rows):
            return TemplateStatus(False, "Теги позиций должны находиться в одной строке таблицы")
        if direction in {"stulz", "riello"}:
            for marker in ({"opt_no", "opt_name", "opt_qty"},
                           {"technical_specs_parameter", "technical_specs_value"}):
                if not any(marker <= row for row in rows):
                    return TemplateStatus(False, "Нет строки спецификации: " + ", ".join(sorted(marker)))
        return TemplateStatus(True, "Шаблон проверен")
    except Exception as exc:
        return TemplateStatus(False, f"Не удалось прочитать Word: {exc}", supported)


class TemplateBindings:
    def __init__(self, settings):
        self.settings = settings

    def path(self, direction: str) -> str:
        direction = direction_id(direction)
        key = binding_key(direction)
        # An explicit broken path must remain visible, never silently fall back.
        if self.settings.contains(key):
            return str(self.settings.value(key, "") or "")
        default = DEFAULT_TEMPLATES.get(direction)
        return str(resource_path(default)) if default else ""

    def migrate(self) -> None:
        if str(self.settings.value("offer_templates/migrated_v2", "")) == "1":
            return
        for direction, keys in LEGACY_KEYS.items():
            if self.settings.contains(binding_key(direction)):
                continue
            for key in keys:
                candidate = str(self.settings.value(key, "") or "")
                if candidate and validate_template(direction, candidate).valid:
                    self.settings.setValue(binding_key(direction), candidate)
                    break
        self.settings.setValue("offer_templates/migrated_v2", "1")
        self.settings.sync()

    def save(self, paths: dict[str, str]) -> None:
        for direction, path in paths.items():
            self.settings.setValue(binding_key(direction), str(path).strip())
        self.settings.sync()
