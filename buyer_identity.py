"""Extract the buyer's INN locally from textual Russian invoice PDFs.

No network or OCR calls. An unknown/ambiguous buyer always stays unknown.
"""
from __future__ import annotations

import re

import fitz

_ROLE = re.compile(r"^\s*(?:Покупатель|Плательщик|Заказчик)\b", re.IGNORECASE)
_SECTION_END = re.compile(
    r"^\s*(?:Поставщик|Продавец|Получатель|Банк\s+получателя|Основание|Итого|"
    r"Всего\s+к\s+оплате|Всего\s+наименований|Грузополучатель|Грузоотправитель|"
    r"Товары\s*\(|Товары\s+|Сумма\s+НДС|Сч[её]т\s+на\s+оплату|Номер\s+сч[её]та)\b",
    re.IGNORECASE,
)
_INN = re.compile(r"(?<!\w)ИНН\s*[:№]?\s*(\d{10}|\d{12})(?!\d)", re.IGNORECASE)


def extract_buyer_inn_from_text(text: str) -> str:
    """Find one explicit buyer INN, not the supplier's or bank's INN."""
    lines = (text or "").splitlines()
    matches: set[str] = set()
    for index, line in enumerate(lines):
        if not _ROLE.match(line):
            continue
        parts = [line]
        for next_line in lines[index + 1:index + 8]:
            if _SECTION_END.match(next_line):
                break
            parts.append(next_line)
            if sum(map(len, parts)) > 600:
                break
        section = " ".join(parts)
        matches.update(_INN.findall(section))
    return next(iter(matches)) if len(matches) == 1 else ""


def extract_buyer_inn_from_pdf(pdf_bytes: bytes) -> str:
    """Use built-in PDF text from the first two pages, with no extra API use."""
    try:
        with fitz.open(stream=pdf_bytes, filetype="pdf") as document:
            # Look at the beginning of the invoice where buyer details normally live.
            texts = [document[i].get_text("text") for i in range(min(2, len(document)))]
    except Exception:
        return ""
    return extract_buyer_inn_from_text("\n".join(texts))


def complete_buyer_inn(parsed: dict, pdf_bytes: bytes) -> dict:
    """Fill missing AI buyer INN from the local buyer block; fail closed on conflict."""
    local = extract_buyer_inn_from_pdf(pdf_bytes)
    ai_inn = str(parsed.get("buyer_inn") or "").strip()
    if local and not ai_inn:
        parsed["buyer_inn"] = local
    elif local and ai_inn != local:
        parsed["buyer_inn"] = ""
        parsed.setdefault("warnings", []).append(
            "ИНН покупателя из PDF не совпадает с распознанным AI. "
            "Лист необходимо проверить вручную."
        )
    return parsed
