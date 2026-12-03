from __future__ import annotations

from importlib import import_module
from types import ModuleType


BRANDS = {
    "Stulz": "brands.stulz_full_content_runtime",
    "Riello": "brands.riello",
    "DC Eltek": "brands.dc_eltek",
    "Data Center": "brands.data_center",
    "Generator": "brands.generator",
    "HVAC": "brands.hvac",
}


def get_brand_module(name: str) -> ModuleType:
    module_path = BRANDS.get(name)
    if not module_path:
        raise ValueError(f"Неизвестное направление: {name}")
    return import_module(module_path)
