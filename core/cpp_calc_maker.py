from __future__ import annotations

import os
from pathlib import Path
import subprocess
import tempfile
from typing import Any, Iterable, Mapping

from core.runtime_paths import app_root
from core.utils import check_supplier_total


class CppCalcMaker:
    """Запускает C++ CalcMaker для проверки и расчёта выбранных позиций."""

    def calculate(
        self,
        positions: Iterable[Mapping[str, Any]],
        *,
        brand: str,
        scenario: str,
        currency: str,
        exchange_rate: str | float = 1.0,
        margin_percent: str | float = 0.0,
        vat_percent: str | float = 0.0,
    ) -> dict[str, Any]:
        """Передаёт выбранные позиции движку и возвращает нормализованный расчёт."""
        normalized = self._normalize_positions(positions, currency)
        if not normalized:
            raise ValueError("Выберите хотя бы одну позицию для расчёта.")

        executable = self._find_executable()
        lines = [
            f"brand={self._escape(brand)}",
            f"scenario={self._escape(scenario)}",
            f"currency={self._escape(currency)}",
            f"exchange_rate={self._number(exchange_rate, 'Курс')}",
            f"margin_percent={self._number(margin_percent, 'Маржа')}",
            f"vat_percent={self._number(vat_percent, 'НДС')}",
        ]
        for position in normalized:
            fields = (
                position["code"],
                position["name"],
                position["brand"],
                self._number(position["quantity"], "Количество"),
                self._number(position["unit_price"], "Цена за единицу"),
                "0",
                position["currency"],
                position["source"],
                position["description"],
            )
            lines.append("position=" + "|".join(self._escape(item) for item in fields))

        with tempfile.TemporaryDirectory(prefix="sam-calc-") as temp_dir:
            request_path = Path(temp_dir) / "request.txt"
            result_path = Path(temp_dir) / "result.txt"
            request_path.write_text("\n".join(lines) + "\n", encoding="utf-8")

            startup = None
            if os.name == "nt":
                startup = subprocess.STARTUPINFO()
                startup.dwFlags |= subprocess.STARTF_USESHOWWINDOW

            completed = subprocess.run(
                [str(executable), "--request", str(request_path), "--result", str(result_path)],
                capture_output=True,
                text=True,
                encoding="utf-8",
                errors="replace",
                timeout=120,
                startupinfo=startup,
                creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
                check=False,
            )
            if completed.returncode != 0:
                details = (completed.stderr or completed.stdout).strip()
                raise RuntimeError(details or f"CalcMaker.exe завершился с кодом {completed.returncode}.")
            if not result_path.is_file():
                raise RuntimeError("CalcMaker.exe завершился без файла результата.")

            result = self._read_result(result_path)

        if len(result["positions"]) != len(normalized):
            raise RuntimeError("C++ CalcMaker вернул неполный список рассчитанных позиций.")
        return result

    @staticmethod
    def _find_executable() -> Path:
        root = app_root()
        candidates = (
            root / "CalcMaker.exe",
            root / "build" / "cpp-calc-maker" / "bin" / "CalcMaker.exe",
            root / "CPP core" / "build-ninja" / "CalcMaker.exe",
        )
        for candidate in candidates:
            if candidate.is_file():
                return candidate
        searched = "\n".join(str(path) for path in candidates)
        raise FileNotFoundError(
            "Не найден CalcMaker.exe. Соберите C++-ядро и повторите операцию.\n" + searched
        )

    @classmethod
    def _normalize_positions(
        cls,
        positions: Iterable[Mapping[str, Any]],
        currency: str,
    ) -> list[dict[str, Any]]:
        normalized = []
        target_currency = str(currency or "").strip().upper()
        if not target_currency:
            raise ValueError("Не указана валюта расчёта.")

        for index, source in enumerate(positions, start=1):
            name = str(source.get("name") or source.get("model") or "").strip()
            if not name:
                raise ValueError(f"У позиции {index} не указано наименование.")
            quantity = cls._number(source.get("quantity", source.get("qty_value")), f"Количество «{name}»")
            unit_price = cls._number(
                source.get("unit_price", source.get("unit_purchase_price")),
                f"Цена покупки «{name}»",
            )
            check_supplier_total(name, quantity, unit_price, source.get("total"))
            source_currency = str(source.get("currency") or "").strip().upper()
            if not source_currency:
                raise ValueError(f"Для позиции «{name}» не указана валюта.")
            normalized.append({
                "code": str(source.get("code") or source.get("model") or "").strip(),
                "name": name,
                "brand": str(source.get("brand") or "").strip(),
                "quantity": quantity,
                "unit_price": unit_price,
                "currency": source_currency,
                "source": str(source.get("source") or source.get("calc_pdf") or "").strip(),
                "description": str(source.get("description") or "").strip(),
            })
        return normalized

    @staticmethod
    def _number(value: Any, field_name: str) -> str:
        try:
            number = float(str(value).strip().replace(" ", "").replace(",", "."))
        except (TypeError, ValueError) as exc:
            raise ValueError(f"Поле «{field_name}» должно содержать число.") from exc
        if not (number == number and abs(number) != float("inf")):
            raise ValueError(f"Поле «{field_name}» должно содержать конечное число.")
        return format(number, ".15g")

    @staticmethod
    def _escape(value: Any) -> str:
        return (
            str(value)
            .replace("\\", "\\\\")
            .replace("|", "\\|")
            .replace("\r", "\\r")
            .replace("\n", "\\n")
        )

    @classmethod
    def _read_result(cls, path: Path) -> dict[str, Any]:
        values: dict[str, str] = {}
        for line in path.read_text(encoding="utf-8").splitlines():
            key, separator, value = line.partition("=")
            if separator:
                values[key] = value

        count = int(values.get("position_count", "0"))
        positions = []
        for index in range(1, count + 1):
            prefix = f"position_{index}_"
            positions.append({
                "code": cls._unescape(values.get(prefix + "code", "")),
                "name": cls._unescape(values.get(prefix + "name", "")),
                "brand": cls._unescape(values.get(prefix + "brand", "")),
                "quantity": float(values[prefix + "quantity"]),
                "unit_price": float(values[prefix + "unit_price"]),
                "total": float(values[prefix + "total"]),
                "currency": cls._unescape(values.get(prefix + "currency", "")),
            })

        numeric_keys = (
            "positions_total",
            "expenses_total",
            "price_without_margin",
            "margin_amount",
            "price_with_margin",
            "vat_amount",
            "grand_total",
        )
        result: dict[str, Any] = {
            "currency": cls._unescape(values.get("currency", "")),
            "positions": positions,
        }
        result.update({key: float(values[key]) for key in numeric_keys})
        return result

    @staticmethod
    def _unescape(value: str) -> str:
        output = []
        index = 0
        while index < len(value):
            if value[index] == "\\" and index + 1 < len(value):
                index += 1
                escaped = value[index]
                output.append("\n" if escaped == "n" else "\r" if escaped == "r" else escaped)
            else:
                output.append(value[index])
            index += 1
        return "".join(output)
