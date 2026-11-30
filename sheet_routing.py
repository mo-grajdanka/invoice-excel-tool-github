"""Conservative routing of invoice buyers to worksheets.

Never guess a worksheet from the supplier or the purchased items.
Private buyer-to-sheet aliases can be configured in Streamlit Secrets.
"""
from __future__ import annotations

from collections.abc import Mapping
from dataclasses import dataclass
import re
from typing import Any

# These worksheet titles describe purchase categories, not legal entities.
# Do not infer a buyer from them without explicit private rules.
GENERIC_SHEET_NAMES = {"услуги", "материалы_наличн"}


def _words(value: Any) -> str:
    return " ".join(re.findall(r"[^\W_]+", str(value or "").casefold(), re.UNICODE))


def _inn(value: Any) -> str:
    text = str(value or "").strip()
    if re.fullmatch(r"(?:\d{10}|\d{12})", text):
        return text
    return ""


def _legal_name(value: str) -> str:
    """Normalize a buyer name conservatively: omit only legal/role prefixes."""
    tokens = _words(value).split()
    if "инн" in tokens:
        tokens = tokens[:tokens.index("инн")]
    prefixes = {"покупатель", "плательщик", "заказчик", "ооо", "ао", "пао", "зао", "оао", "ип"}
    while tokens and tokens[0] in prefixes:
        tokens.pop(0)
    return " ".join(tokens)


def _same_name(buyer: str, alias: str) -> bool:
    """Require the whole name; substrings risk routing to the wrong company."""
    target = _legal_name(alias)
    return len(target.replace(" ", "")) >= 4 and _legal_name(buyer) == target


@dataclass(frozen=True)
class SheetSuggestion:
    sheet: str | None
    explanation: str
    candidates: tuple[str, ...] = ()


def suggest_sheet(
    sheets: list[str] | tuple[str, ...],
    buyer: str = "",
    buyer_inn: str = "",
    rules: Mapping[str, Any] | None = None,
) -> SheetSuggestion:
    """Only return a worksheet for a unique, evidence-backed buyer match.

    rules: sheet title -> aliases, for example 'ИНН:1234567890' or 'ООО Пример'.
    Names and INNs should live in Streamlit Secrets, never in a public repository.
    """
    available = list(dict.fromkeys(sheets))
    if not available:
        return SheetSuggestion(None, "В книге нет подходящих листов")
    if len(available) == 1:
        return SheetSuggestion(available[0], "В Excel доступен только один подходящий лист")

    buyer_value = _words(buyer)
    inn_value = _inn(buyer_inn)
    reasons: dict[str, set[str]] = {}
    config = rules if isinstance(rules, Mapping) else {}
    for sheet in available:
        labels = config.get(sheet, [])
        if isinstance(labels, str):
            labels = [labels]
        if not isinstance(labels, (tuple, list)):
            labels = []
        for raw_label in labels:
            label = str(raw_label or "").strip()
            if not label:
                continue
            inn_alias = re.fullmatch(r"\s*ИНН\s*[:№-]?\s*(\d{10}|\d{12})\s*", label, re.IGNORECASE)
            if inn_alias:
                if inn_value and inn_alias.group(1) == inn_value:
                    reasons.setdefault(sheet, set()).add("ИНН покупателя")
            elif buyer_value and _same_name(buyer, label):
                reasons.setdefault(sheet, set()).add("названию покупателя из настроек")

        # Sheet-title matching is a convenience only for distinctive titles.
        if sheet.casefold() not in GENERIC_SHEET_NAMES and buyer_value and _same_name(buyer, sheet):
            reasons.setdefault(sheet, set()).add("названию покупателя")

    matches = tuple(sheet for sheet in available if sheet in reasons)
    if len(matches) == 1:
        sheet = matches[0]
        method = ", ".join(sorted(reasons[sheet]))
        return SheetSuggestion(sheet, f"Лист определён по {method}", matches)
    if len(matches) > 1:
        return SheetSuggestion(None, "Несколько листов подходят покупателю — нужен ручной выбор", matches)
    if not buyer_value and not inn_value:
        return SheetSuggestion(None, "Покупатель не распознан — выберите лист вручную")
    return SheetSuggestion(None, "Для покупателя не найдено однозначное соответствие — выберите лист вручную")
