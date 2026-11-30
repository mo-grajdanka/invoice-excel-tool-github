"""Surgical XLSX append that preserves all original archive members and formula caches.

Instead of reserializing the entire workbook, only the target sheet's XML is
modified. This keeps printer settings, cached formula values, existing comments,
shared strings, and other ancillary Excel components unchanged.
"""
from __future__ import annotations

from io import BytesIO
import re
from posixpath import normpath
from xml.sax.saxutils import escape
from xml.etree import ElementTree as ET
from zipfile import ZipFile

from openpyxl.utils.datetime import to_excel

_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def target_sheet_xml(archive: ZipFile, name: str) -> str:
    workbook = ET.fromstring(archive.read("xl/workbook.xml"))
    sheets = workbook.find(f"{{{_NS}}}sheets")
    sheet = next((s for s in sheets if s.get("name") == name), None)
    if sheet is None:
        raise ValueError("Лист не найден в XLSX")
    relationship_id = sheet.get(f"{{{_REL}}}id")
    relationships = ET.fromstring(archive.read("xl/_rels/workbook.xml.rels"))
    relationship = next((r for r in relationships if r.get("Id") == relationship_id), None)
    if relationship is None:
        raise ValueError("Не найдена связь с листом Excel")
    target = relationship.get("Target", "")
    if target.startswith("/"):
        path = normpath(target.lstrip("/"))
    else:
        path = normpath("xl/" + target)
    if path not in archive.namelist() or not path.startswith("xl/worksheets/"):
        raise ValueError("Некорректный путь листа в XLSX")
    return path


def last_physical_row(raw: bytes, sheet_name: str) -> int:
    """Unlike openpyxl.max_row, also count explicitly formatted empty <row/> tags."""
    with ZipFile(BytesIO(raw), 'r') as archive:
        xml = archive.read(target_sheet_xml(archive, sheet_name)).decode('utf-8')
    match = re.search(r'<sheetData>(.*?)</sheetData>', xml, re.DOTALL)
    row_nums = [int(v) for v in re.findall(r'<row\b[^>]*\br="(\d+)"', match.group(1))] if match else []
    dimension = re.search(r'<dimension\s+ref="([^"]+)"', xml)
    if dimension:
        row_nums.extend(int(x) for x in re.findall(r'\d+', dimension.group(1)))
    return max(row_nums, default=1)


def extract_template(xml: str, template_row: int) -> tuple[str, dict[str, str]]:
    match = re.search(
        rf'<row\b(?P<attrs>[^>]*\br="{template_row}"[^>]*)>(?P<body>.*?)</row>',
        xml, re.DOTALL,
    )
    if match is None:
        raise ValueError(f"Нет исходной строки {template_row} для копирования оформления")
    style_map = {}
    for match_cell in re.finditer(r'<c\b[^>]*(?:/>|>.*?</c>)', match.group("body"), re.DOTALL):
        open_tag = match_cell.group(0).split(">", 1)[0]
        address = re.search(r'\br="([A-Z]+)\d+"', open_tag)
        style = re.search(r'\bs="(\d+)"', open_tag)
        if address and style:
            style_map[address.group(1)] = style.group(1)
    row_attrs = re.sub(r'\br="\d+"', 'r="{ROW}"', match.group("attrs"), count=1)
    return row_attrs, style_map


def xml_text(value: str) -> str:
    # XML 1.0 rejects these control characters even if properly escaped.
    return escape(re.sub(r'[\x00-\x08\x0b\x0c\x0e-\x1f]', '', value))


def num_xml(value: int | float) -> str:
    return format(float(value), ".15g")


def cell_xml(col: str, row: int, value, styles: dict[str, str]) -> str:
    s = f' s="{styles[col]}"' if col in styles else ""
    if value is None:
        return f'<c r="{col}{row}"{s}/>'
    if isinstance(value, (int, float)):
        return f'<c r="{col}{row}"{s}><v>{num_xml(value)}</v></c>'
    return f'<c r="{col}{row}"{s} t="inlineStr"><is><t xml:space="preserve">{xml_text(str(value))}</t></is></c>'


def _column_sort(name: str) -> int:
    n = 0
    for ch in name:
        n = n * 26 + ord(ch) - ord('A') + 1
    return n


def _build_row(row: int, data: dict[str, object], row_attrs: str,
               style_map: dict[str, str]) -> str:
    all_cols = sorted(set(style_map) | set(data), key=_column_sort)
    cells = "".join(cell_xml(col, row, data.get(col), style_map) for col in all_cols)
    return f"<row{row_attrs.replace('{ROW}', str(row))}>{cells}</row>"


def _update_dimension(xml: str, last_row: int) -> str:
    def replace(match):
        address = match.group(2)
        if ':' in address:
            left, right = address.split(':', 1)
            new_right = re.sub(r'\d+$', str(last_row), right)
            return match.group(1) + left + ':' + new_right + match.group(3)
        return match.group(1) + address + ':' + re.sub(r'\d+$', str(last_row), address) + match.group(3)
    return re.sub(r'(<dimension\s+ref=")([A-Z]+\d+(?::[A-Z]+\d+)?)(")', replace, xml, count=1)


def _update_autofilter(xml: str, last_row: int) -> str:
    # Include all newly appended rows if the sheet already has a filter.
    def replace(match):
        address = match.group(2)
        if ':' not in address:
            return match.group(0)
        left, right = address.split(':', 1)
        return match.group(1) + left + ':' + re.sub(r'\d+$', str(last_row), right) + match.group(3)
    return re.sub(r'(<autoFilter\b[^>]*\bref=")([A-Z]+\d+:[A-Z]+\d+)(")', replace, xml, count=1)


def _extend_payment_validation(xml: str, start: int, end: int) -> str:
    # Preserve existing complex validation expressions; simply add a new range.
    def replace(match):
        old = match.group(2)
        if 'B314:B348' in old or 'B' in old:
            return match.group(1) + old + f' B{start}:B{end}' + match.group(3)
        return match.group(0)
    return re.sub(r'(<dataValidation\b[^>]*\bsqref=")([^"]+)(")', replace, xml, count=1)


def _update_rows_in_place(xml: str, template_row: int, start: int,
                          rows: list[dict[str, object]]) -> str:
    """Insert or fill consecutive worksheet rows in numeric order, never overwrite data.

    XML outside the selected worksheet's sheetData is retained byte-for-byte.
    Styled, genuinely empty rows may be reused instead of skipping to the
    worksheet's artificially large formatted dimension.
    """
    _, default_styles = extract_template(xml, template_row)
    template_attrs, _ = extract_template(xml, template_row)
    area = re.search(r'<sheetData(?P<attrs>\s[^>]*)?>(?P<body>.*?)</sheetData>', xml, re.DOTALL)
    if area is None:
        raise ValueError("Некорректный XML: отсутствует sheetData")
    body = area.group("body")
    row_pattern = re.compile(r'<row\b(?P<attrs>[^>]*?)(?:\s*/>|>(?P<body>.*?)</row>)', re.DOTALL)
    matches = list(row_pattern.finditer(body))
    end = start + len(rows) - 1
    row_ids = []
    replacements = {}
    for match in matches:
        attr = match.group("attrs")
        ref = re.search(r'\br="(\d+)"', attr)
        if ref is None:
            raise ValueError("Найдена строка без номера в XML")
        index = int(ref.group(1))
        row_ids.append(index)
        if not start <= index <= end:
            continue
        # Excel may use namespace-prefixed attributes such as x14ac:dyDescent
        # on <row>. Parse cells without detaching the row from its namespaces.
        cell_pattern = re.compile(r'<c\b(?P<attrs>[^>]*?)(?:\s*/>|>(?P<body>.*?)</c>)', re.DOTALL)
        row_body = match.group('body') or ''
        cells = list(cell_pattern.finditer(row_body))
        remainder = cell_pattern.sub('', row_body).strip()
        if remainder:
            raise ValueError(f"Строка {index} содержит служебные данные")
        existing_styles = {}
        for cell in cells:
            if cell.group('body') and cell.group('body').strip():
                raise ValueError(f"Строка {index} уже содержит значения или формулы")
            attrs_cell = cell.group('attrs')
            addr = re.search(r'\br="([A-Z]+)\d+"', attrs_cell)
            sty = re.search(r'\bs="(\d+)"', attrs_cell)
            if addr and sty:
                existing_styles[addr.group(1)] = sty.group(1)
        local_attrs = re.sub(r'\br="\d+"', 'r="{ROW}"', attr, count=1)
        replacements[index] = (local_attrs, {**default_styles, **existing_styles})
    if row_ids != sorted(row_ids) or len(row_ids) != len(set(row_ids)):
        raise ValueError("Нарушен порядок строк в исходном Excel")

    output, cursor, next_row = [], 0, start
    for match, row_num in zip(matches, row_ids):
        output.append(body[cursor:match.start()])
        while next_row <= end and next_row < row_num:
            output.append(_build_row(next_row, rows[next_row - start],
                                     template_attrs, default_styles))
            next_row += 1
        if start <= row_num <= end:
            attrs, styles = replacements[row_num]
            output.append(_build_row(row_num, rows[row_num - start], attrs, styles))
            next_row = row_num + 1
        else:
            output.append(match.group(0))
        cursor = match.end()
    while next_row <= end:
        output.append(_build_row(next_row, rows[next_row - start],
                                 template_attrs, default_styles))
        next_row += 1
    output.append(body[cursor:])
    new_body = ''.join(output)
    return xml[:area.start('body')] + new_body + xml[area.end('body'):]


def append_rows_preserving_original(raw: bytes, sheet_name: str, template_row: int,
                                    start: int, rows: list[dict[str, object]],
                                    *, extend_status_validation: bool = False) -> bytes:
    if not rows:
        raise ValueError("Нет строк для вставки")
    inbuf, outbuf = BytesIO(raw), BytesIO()
    with ZipFile(inbuf, 'r') as original:
        target_path = target_sheet_xml(original, sheet_name)
        target_xml = original.read(target_path).decode('utf-8')
        final_row = start + len(rows) - 1
        target_xml = _update_rows_in_place(target_xml, template_row, start, rows)
        # Never shrink the dimension/filter when filling preformatted empty rows.
        original_end = last_physical_row(raw, sheet_name)
        if final_row > original_end:
            target_xml = _update_dimension(target_xml, final_row)
            target_xml = _update_autofilter(target_xml, final_row)
        if extend_status_validation:
            target_xml = _extend_payment_validation(target_xml, start, final_row)
        # Validate the only part being changed before returning the updated ZIP.
        ET.fromstring(target_xml)
        with ZipFile(outbuf, 'w') as updated:
            for part in original.infolist():
                data = (target_xml.encode('utf-8') if part.filename == target_path
                        else original.read(part.filename))
                updated.writestr(part, data)
    return outbuf.getvalue()
