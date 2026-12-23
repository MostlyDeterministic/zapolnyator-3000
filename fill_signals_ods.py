#!/usr/bin/env python3
# -*- coding: utf-8 -*-

from __future__ import annotations

import argparse
import json
import re
import shutil
import sys
from collections import defaultdict
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Callable, Dict, List, Optional, Set, Tuple

from odf import teletype
from odf.opendocument import load
from odf.table import Table, TableRow, TableCell
from odf.text import P
from openpyxl import load_workbook


SHEET_NAME_ODS = "Сигналы"
SHEET_NAME_XLSX = "Печать"
START_ROW = 5

# Имена маркеров третьей логической строки листа "Сигналы".
# Позиции ODS определяются по содержимому маркеров, а не по буквам столбцов.
ODS_HEADER_ROW = 3
ODS_REQUIRED_MARKERS = (
    "%mobPos%",       # Позиция модуля
    "%rack%",         # Корзина
    "%uso%",          # Шкаф
    "%chanel%",       # Канал (написание маркера сохранено как в шаблоне)
    "%!LinkType?%",   # Тип сигнала: idAI, idDI, idDO, idDiag...
    "%XT%",           # Клеммник <- XLSX M
    "%ID%",           # Идентификатор <- XLSX C
    "%caption%",      # Наименование <- XLSX D
)


def eprint(*args: object) -> None:
    print(*args, file=sys.stderr)


def col_to_index(col: str) -> int:
    col = col.strip().upper()
    result = 0
    for ch in col:
        result = result * 26 + (ord(ch) - ord("A") + 1)
    return result


def normalize_text(value: object) -> str:
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def normalize_cell_text_for_ods(value: object) -> str:
    text = normalize_text(value)
    if not text:
        return ""

    text = re.sub(r"[\r\n\t]+", " ", text)
    text = re.sub(r"\s{2,}", " ", text)
    return text.strip()


def extract_cabinet_name(value: str) -> str:
    """
    Приводит имя шкафа к единому виду.

    Поддерживает оба формата:
    - РП-НБ2.УСО.2.3(2).xlsx -> РП-НБ2.УСО.2.3(2)
    - 8. Шкаф РП-НБ2.УСО.2.3(2) - ТБ.xlsx -> РП-НБ2.УСО.2.3(2)
    """
    value = normalize_text(value)
    if not value:
        return ""

    # Если пришло имя файла с расширением — убираем расширение.
    if value.lower().endswith((".xlsx", ".xlsm", ".xls")):
        value = Path(value).stem

    value = re.sub(r"\s+", " ", value).strip()

    # Формат вида: "8. Шкаф РП-НБ2.УСО.2.3(2) - ТБ"
    match = re.search(r"шкаф\s+(.+)$", value, re.IGNORECASE)
    if match:
        value = match.group(1).strip()
    else:
        # Резерв: убираем ведущий номер вида "8. "
        value = re.sub(r"^\d+\s*[.)-]\s*", "", value).strip()

    # Убираем хвост вида " - ТБ" / " – ТБ" / " — ТБ"
    value = re.split(r"\s+[-–—]\s+", value, maxsplit=1)[0].strip()

    # Резерв: если хвост записан без дефиса, например "... ТБ"
    value = re.sub(r"\s+ТБ$", "", value, flags=re.IGNORECASE).strip()

    return value


def normalize_file_key(value: str) -> str:
    cabinet_name = extract_cabinet_name(value)
    return cabinet_name.casefold()


def display_cabinet_name(value: str) -> str:
    cabinet_name = extract_cabinet_name(value)
    return cabinet_name if cabinet_name else normalize_text(value)


def normalize_similar_letters(value: str) -> str:
    value = normalize_text(value).upper()
    table = str.maketrans({
        "А": "A",
        "В": "B",
        "Е": "E",
        "К": "K",
        "М": "M",
        "Н": "H",
        "О": "O",
        "Р": "P",
        "С": "C",
        "Т": "T",
        "У": "Y",
        "Х": "X",
    })
    return value.translate(table)


def normalize_tag_value_for_r(value: str) -> str:
    return normalize_similar_letters(value)


def extract_digits(value: str) -> str:
    value = normalize_text(value)
    m = re.search(r"(\d+)", value)
    return m.group(1) if m else ""


def format_module_name(basket: str, module_slot: str) -> str:
    basket = normalize_text(basket)
    module_slot = normalize_text(module_slot)
    if basket and module_slot:
        return f"{basket}.{module_slot}"
    if basket:
        return basket
    return module_slot


def extract_signal_kind_from_ods(value: str) -> str:
    value = normalize_text(value)
    if not value:
        return ""
    if value.lower() == "iddiag":
        return "DIAG"
    m = re.search(r"id\s*([A-Za-z]+)", value, re.IGNORECASE)
    if m:
        return m.group(1).upper()
    return value.upper()


def extract_signal_kind_from_xlsx(type_value: str, channel_value: str) -> str:
    type_value = normalize_similar_letters(type_value)
    channel_value = normalize_similar_letters(channel_value)

    if not type_value:
        return ""

    m = re.match(r"([A-Z]+)", type_value)
    base_kind = m.group(1) if m else ""

    if base_kind != "DM":
        return base_kind

    if "OUT" in channel_value:
        return "DO"
    if "IN" in channel_value:
        return "DI"
    if re.fullmatch(r"\d+", channel_value):
        return "DI"
    if re.search(r"\d+", channel_value):
        return "DI"

    return ""


def get_cell_text(cell, *, nested: bool = False) -> str:
    if nested:
        return "".join(teletype.extractText(p) for p in cell.getElementsByType(P)).strip()
    parts: List[str] = []
    for p in cell.getElementsByType(P):
        for node in p.childNodes:
            if hasattr(node, "data"):
                parts.append(node.data)
    return "".join(parts).strip()


def get_row_values(row: TableRow, max_col: int, *, nested: bool = False) -> List[str]:
    values: List[str] = []

    for node in row.childNodes:
        qname = getattr(node, "qname", None)
        if qname is None:
            continue
        local_name = qname[1]
        if local_name not in ("table-cell", "covered-table-cell"):
            continue

        repeat = int(node.getAttribute("numbercolumnsrepeated") or 1)
        text = get_cell_text(node, nested=nested) if local_name == "table-cell" else ""

        for _ in range(repeat):
            values.append(text)
            if len(values) >= max_col:
                return values

    while len(values) < max_col:
        values.append("")
    return values


def find_ods_columns_by_markers(rows: List[TableRow]) -> Dict[str, int]:
    """Ищет необходимые поля ODS по маркерам третьей *логической* строки.

    Возвращает номер столбца (1-based) для каждого обязательного маркера.
    При отсутствии или повторе маркера прерывает обработку до сохранения ODS.
    """
    required = set(ODS_REQUIRED_MARKERS)
    logical_row = 0

    for row in rows:
        row_repeat = int(row.getAttribute("numberrowsrepeated") or 1)
        if logical_row < ODS_HEADER_ROW <= logical_row + row_repeat:
            if row_repeat != 1:
                raise RuntimeError(
                    f"Строка маркеров ODS ({ODS_HEADER_ROW}) повторяется "
                    f"{row_repeat} раз: невозможно однозначно определить столбцы."
                )

            positions: Dict[str, int] = {}
            logical_col = 1
            for node in row.childNodes:
                qname = getattr(node, "qname", None)
                if qname is None or qname[1] not in ("table-cell", "covered-table-cell"):
                    continue

                repeat = int(node.getAttribute("numbercolumnsrepeated") or 1)
                marker = get_cell_text(node) if qname[1] == "table-cell" else ""
                marker = marker.strip()

                if marker in required:
                    if repeat != 1 or marker in positions:
                        raise RuntimeError(
                            f"Маркер {marker!r} в строке {ODS_HEADER_ROW} "
                            "ODS встречается неоднозначно (повтор или объединение)."
                        )
                    positions[marker] = logical_col
                logical_col += repeat

            missing = [marker for marker in ODS_REQUIRED_MARKERS if marker not in positions]
            if missing:
                raise RuntimeError(
                    f"В строке {ODS_HEADER_ROW} листа {SHEET_NAME_ODS!r} "
                    "отсутствуют обязательные маркеры: " + ", ".join(missing)
                )
            return positions

        logical_row += row_repeat

    raise RuntimeError(
        f"В листе {SHEET_NAME_ODS!r} не найдена строка маркеров "
        f"(логическая строка {ODS_HEADER_ROW})."
    )


def append_empty_cells_until(row: TableRow, target_col: int) -> None:
    current = 0
    for node in row.childNodes:
        qname = getattr(node, "qname", None)
        if qname is None:
            continue
        if qname[1] not in ("table-cell", "covered-table-cell"):
            continue
        current += int(node.getAttribute("numbercolumnsrepeated") or 1)

    while current < target_col:
        row.addElement(TableCell())
        current += 1


def safe_get_attr(node, attr: str):
    try:
        return node.getAttribute(attr)
    except Exception:
        return None


def make_plain_cell_from_node(node):
    new_cell = TableCell()

    for attr in [
        "stylename",
        "valuetype",
        "value",
        "stringvalue",
        "formula",
        "currency",
        "datevalue",
        "timevalue",
        "booleanvalue",
    ]:
        val = safe_get_attr(node, attr)
        if val is not None:
            try:
                new_cell.setAttribute(attr, val)
            except Exception:
                pass

    text = get_cell_text(node)
    if text and safe_get_attr(new_cell, "stringvalue") is None:
        try:
            new_cell.setAttribute("valuetype", "string")
            new_cell.setAttribute("stringvalue", text)
        except Exception:
            pass
        new_cell.addElement(P(text=text))

    return new_cell


def replace_node_with_nodes(row: TableRow, old_node, new_nodes: List):
    ref = old_node.nextSibling
    row.removeChild(old_node)
    for new_node in new_nodes:
        if ref is not None:
            row.insertBefore(new_node, ref)
        else:
            row.addElement(new_node)


def expand_repeated_cell_for_target(row: TableRow, target_col: int):
    logical = 1

    for node in list(row.childNodes):
        qname = getattr(node, "qname", None)
        if qname is None:
            continue
        local_name = qname[1]
        if local_name not in ("table-cell", "covered-table-cell"):
            continue

        repeat = int(node.getAttribute("numbercolumnsrepeated") or 1)
        start = logical
        end = logical + repeat - 1

        if start <= target_col <= end:
            if repeat == 1:
                return

            if local_name == "table-cell":
                new_nodes = [make_plain_cell_from_node(node) for _ in range(repeat)]
            else:
                new_nodes = [TableCell() for _ in range(repeat)]

            replace_node_with_nodes(row, node, new_nodes)
            return

        logical = end + 1


def get_cell_for_write(row: TableRow, target_col: int) -> TableCell:
    append_empty_cells_until(row, target_col)
    expand_repeated_cell_for_target(row, target_col)

    logical = 1
    for node in row.childNodes:
        qname = getattr(node, "qname", None)
        if qname is None:
            continue

        local_name = qname[1]
        if local_name not in ("table-cell", "covered-table-cell"):
            continue

        repeat = int(node.getAttribute("numbercolumnsrepeated") or 1)
        start = logical
        end = logical + repeat - 1

        if start <= target_col <= end:
            if local_name == "covered-table-cell":
                plain = TableCell()
                replace_node_with_nodes(row, node, [plain])
                return plain

            if repeat != 1:
                raise RuntimeError(f"Не удалось развернуть repeated-ячейку для колонки {target_col}.")
            return node

        logical = end + 1

    raise RuntimeError(f"Не удалось получить ячейку для записи в колонку {target_col}")


def clear_children(cell: TableCell) -> None:
    for child in list(cell.childNodes):
        cell.removeChild(child)


def set_cell_text(cell: TableCell, value: str) -> None:
    value = normalize_text(value)

    for attr in [
        "formula", "valuetype", "value", "datevalue", "timevalue",
        "booleanvalue", "stringvalue", "currency",
    ]:
        try:
            if cell.getAttribute(attr) is not None:
                cell.removeAttribute(attr)
        except Exception:
            pass

    clear_children(cell)

    if value:
        cell.setAttribute("valuetype", "string")
        cell.setAttribute("stringvalue", value)
        cell.addElement(P(text=value))


# Диагностика отделена от первоначальной индексации: все строки (включая
# дубликаты) проверяются, но ошибочный first-wins ключ не заменяется вторым.
PHYSICAL_KINDS = frozenset(("DI", "DO", "AI", "AO", "RS"))
CHANNEL_CATEGORIES = {
    "out_of_range": "Канал вне диапазона",
    "invalid_format": "Некорректный формат канала",
    "incompatible_kind": "Несовместимый тип сигнала",
    "missing_signal": "Допустимый канал не найден в ИО",
    "unconfirmed": "Диапазон не подтверждён",
}

ModuleKey = Tuple[str, str, str]
SignalKey = Tuple[str, str, str, str, str]


@dataclass(frozen=True)
class XlsxChannel:
    path: str
    file_key: str
    cabinet: str
    basket: str
    slot: str
    row: int
    raw_type: str
    raw_channel: str
    kind: str
    key: Optional[SignalKey]
    first: bool
    identifier: str
    caption: str
    terminal: str
    raw_slot: str = ""


@dataclass
class ModuleInfo:
    name: str
    template: str
    ambiguous: bool = False


def canonical_number(digits: str) -> str:
    # Не преобразуем пользовательскую строку в int (в том числе очень длинную).
    return digits.lstrip("0") or "0"


def parse_channel(raw: str, kind: str) -> Tuple[str, str]:
    """(номер, категория ошибки). Полное совпадение, не поиск подстроки."""
    match = re.fullmatch(r"(IN|OUT)?\s*([0-9]+)", normalize_similar_letters(raw))
    if not match:
        return "", "invalid_format"
    prefix, digits = match.groups()
    if prefix and (
        (prefix == "IN" and kind not in ("DI", "AI"))
        or (prefix == "OUT" and kind not in ("DO", "AO"))
    ):
        return digits, "incompatible_kind"
    return digits, ""


def logical_table_rows(table, max_col, stop=None):
    """Чтение логических координат с учётом ODF repeated-строк без их разворачивания."""
    first = 1
    for row in table.getElementsByType(TableRow):
        count = int(row.getAttribute("numberrowsrepeated") or 1)
        if stop is not None and first > stop:
            break
        yield first, first + count - 1, get_row_values(row, max_col, nested=True)
        first += count


def optional_marker_columns(table, names):
    """Необязательные листы: отсутствующий/неоднозначный маркер не угадываем."""
    if table is None:
        return {}
    # Заголовок в третьей логической строке. Ограничиваем чтение только
    # существующими ячейками; повторяемые пустые хвосты ODS не разворачиваем.
    logical = 0
    for row in table.getElementsByType(TableRow):
        count = int(row.getAttribute("numberrowsrepeated") or 1)
        if logical < ODS_HEADER_ROW <= logical + count:
            if count != 1:
                return {}
            columns = defaultdict(list)
            pos = 1
            for cell in row.childNodes:
                if getattr(cell, "qname", (None, None))[1] not in (
                    "table-cell", "covered-table-cell"
                ):
                    continue
                count_col = int(cell.getAttribute("numbercolumnsrepeated") or 1)
                marker = get_cell_text(cell, nested=True)
                if marker in names:
                    if count_col != 1:
                        return {}
                    columns[marker].append(pos)
                pos += count_col
            return dict(columns)
        logical += count
    return {}


def collect_module_inventory(table):
    """Физическая позиция %mobPos%, НЕ сквозное %modN%.

    %modName% встречается дважды в реальном ИО. Непустые значения
    должны совпадать, иначе доказательство диапазона невозможно.
    None означает, что лист/схема старого ИО не распознаны.
    """
    required = ("%uso%", "%rack%", "%mobPos%", "%modName%")
    cols = optional_marker_columns(table, set(required) | {"%!Template?%"})
    if not all(len(cols.get(m, [])) == 1 for m in required[:3]) or not cols.get("%modName%"):
        return None
    if len(cols.get("%!Template?%", [])) > 1:
        return None
    result = {}
    width = max(max(v) for v in cols.values())
    cabinet = basket = ""
    for first, last, values in logical_table_rows(table, width):
        if first < START_ROW:
            continue
        def value(marker):
            position = cols.get(marker)
            return values[position[0] - 1] if position else ""
        raw_cabinet = value("%uso%")
        raw_basket = value("%rack%")
        if raw_cabinet:
            new_cabinet = normalize_file_key(raw_cabinet)
            if new_cabinet != cabinet:
                basket = ""
            cabinet = new_cabinet
        if raw_basket:
            basket = normalize_similar_letters(raw_basket)
        slot = extract_digits(value("%mobPos%"))
        names = {values[i - 1] for i in cols["%modName%"] if values[i - 1]}
        if not names:
            continue
        if not (cabinet and basket and slot):
            return None  # невозможно доказать полноту перечня
        key = (cabinet, basket, slot)
        name = sorted(names)[0]
        entry = ModuleInfo(name, value("%!Template?%"), len(names) != 1 or first != last)
        if key in result:
            # Два описания одной физической позиции считаем неоднозначными.
            result[key].ambiguous = True
        else:
            result[key] = entry
    return result


def collect_catalog(table):
    """Справочник «Модули-шэ»: на строке 4 именованные колонки.

    Кол-во DI/DO здесь НЕ равно количеству физических портов (например,
    у DIO-34A значение 2). Используем ссылку на шаблон генерации.
    """
    if table is None:
        return {}
    required = ("Модуль", "Тип", "Шаблон генерации")
    # Реальный справочник содержит параллельные таблицы справа; заголовки
    # строки 4 принадлежат именно справочнику моделей слева.
    cols = None
    result = defaultdict(list)
    for first, last, values in logical_table_rows(table, 128):
        if first <= 4 <= last:
            if first != last or any(values.count(m) != 1 for m in required):
                return {}
            cols = [values.index(m) for m in required]
        if first < 7 or cols is None:
            continue
        model, kind, ref = (values[i] for i in cols)
        if model and kind:
            result[normalize_similar_letters(model)].append((kind.upper(), ref))
            if first != last:
                result[normalize_similar_letters(model)].append((kind.upper(), ref))
    return dict(result)


def template_rows(tables, reference, sheet_name, markers):
    """Разрешаем только явную локальную ссылку на прямоугольник шаблона.

    Возвращаем строки ВНУТРИ указанного диапазона, не всё содержимое листа.
    Неподдерживаемые ссылки, неполное покрытие, повторные маркеры -> None.
    """
    match = re.fullmatch(r"\$?(?:'([^']+)'|([^.$]+))\.\$([A-Z]+)\$(\d+):\$([A-Z]+)\$(\d+)", reference)
    if not match or (match[1] or match[2]) != sheet_name:
        return None
    table = tables.get(sheet_name)
    cols = optional_marker_columns(table, set(markers))
    if any(len(cols.get(m, [])) != 1 for m in markers):
        return None
    left, right = col_to_index(match[3]), col_to_index(match[5])
    try:
        start, end = int(match[4]), int(match[6])
    except ValueError:
        return None
    if not (START_ROW <= start <= end and left <= right):
        return None
    positions = [cols[m][0] for m in markers]
    if not all(left <= i <= right for i in positions):
        return None
    result = []
    covered = 0
    for first, last, values in logical_table_rows(table, max(positions), stop=end):
        n = min(last, end) - max(first, start) + 1
        if n <= 0:
            continue
        row = tuple(values[i - 1] for i in positions)
        if n > 1 and any(row):
            return None
        covered += n
        if any(row):
            result.append(row)
    if covered != end - start + 1:
        return None
    return result


def resolve_allowed_channels(tables, catalog, module):
    """Доказанный набор по модели и связанным шаблонам. None = не доказан.

    Для RS следуем ссылке на «Сети-шэ», а не отсутствию idRS в «Сигналы».
    Поля количества и максимальный наблюдаемый номер не используются.
    """
    if module is None or module.ambiguous:
        return None, "нет однозначного описания физического модуля в «Модули»"
    entries = catalog.get(normalize_similar_letters(module.name), [])
    if len(entries) != 1:
        return None, "нет однозначной модели в справочнике «Модули-шэ»"
    module_kind, reference = entries[0]
    if not reference or (module.template and module.template != reference):
        return None, "нет согласованной ссылки на шаблон генерации"
    rows = template_rows(tables, reference, "Сигналы-шэ",
                         ("%chanel%", "%!LinkType?%", "%!Template?%"))
    if rows is None:
        return None, "не удалось прочитать указанный диапазон «Сигналы-шэ»"
    allowed = defaultdict(set)
    network_refs = set()
    for channel, raw_kind, network_ref in rows:
        kind = extract_signal_kind_from_ods(raw_kind)
        if network_ref:
            network_refs.add(network_ref)
        if not channel and kind not in PHYSICAL_KINDS:
            continue
        if kind == "DIAG":
            continue
        if kind not in PHYSICAL_KINDS:
            return None, "неоднозначный тип канала внутри шаблона"
        digits, error = parse_channel(channel, kind)
        if error:
            return None, "некорректный канал внутри шаблона"
        number = canonical_number(digits)
        if number in allowed[kind]:
            return None, "повтор канала одного типа внутри шаблона"
        allowed[kind].add(number)

    if module_kind == "RS" and (network_refs or not allowed.get("RS")):
        if len(network_refs) != 1:
            return None, "RS: отсутствует однозначная ссылка на «Сети-шэ»"
        network = template_rows(tables, next(iter(network_refs)), "Сети-шэ",
                                ("%chanel%", "%!LinkType?%"))
        if network is None:
            return None, "RS: не удалось прочитать указанный диапазон «Сети-шэ»"
        for channel, raw_kind in network:
            if not channel and not raw_kind:
                continue
            if extract_signal_kind_from_ods(raw_kind) not in ("DIAGNET", "RS"):
                return None, "RS: неоднозначный тип строки сетевого шаблона"
            digits, error = parse_channel(channel, "RS")
            if error or canonical_number(digits) in allowed["RS"]:
                return None, "RS: неоднозначная нумерация сетевого шаблона"
            allowed["RS"].add(canonical_number(digits))
    if not allowed:
        return None, "в шаблоне нет подтверждённых физических каналов"
    expected_kinds = {
        "DI": {"DI"}, "DO": {"DO"}, "AI": {"AI"}, "AO": {"AO"},
        "DIO": {"DI", "DO"}, "AIO": {"AI", "AO"}, "RS": {"RS"},
    }.get(module_kind)
    if expected_kinds is not None and set(allowed) != expected_kinds:
        return None, "типы каналов шаблона противоречат типу модуля в справочнике"
    return dict(allowed), ""


def collect_signal_keys(rows, cols):
    """Фактические ключи «Сигналы» по той же логике наследования, что и fill_ods."""
    keys = set()
    current = ["", "", ""]
    marker_names = ("%uso%", "%rack%", "%mobPos%")
    transforms = (normalize_file_key, normalize_similar_letters, extract_digits)
    width = max(cols.values())
    logical = 0
    for row in rows:
        repeat = int(row.getAttribute("numberrowsrepeated") or 1)
        values = get_row_values(row, width)
        if repeat != 1:
            if not any(values):
                break
            raise RuntimeError(f"Непустая повторяющаяся строка «Сигналы»: {logical + 1}")
        logical += 1
        if logical < START_ROW:
            continue
        for i, marker in enumerate(marker_names):
            raw = values[cols[marker] - 1]
            if raw:
                current[i] = transforms[i](raw)
        kind = extract_signal_kind_from_ods(values[cols["%!LinkType?%"] - 1])
        channel = values[cols["%chanel%"] - 1]
        digits, error = parse_channel(channel, kind)
        if all(current) and kind in PHYSICAL_KINDS and not error:
            keys.add((*current, digits, kind))
    return keys


def channel_set_text(channels, kind, raw):
    if channels is None:
        return "не подтверждено"
    if kind not in channels:
        kinds = ", ".join(sorted(channels))
        return f"нет ({kind}); предусмотрены {kinds}"
    nums = sorted(channels[kind], key=lambda s: (len(s), s))
    prefix = ""
    if normalize_similar_letters(raw).startswith(("IN", "OUT")):
        prefix = "IN" if kind in ("DI", "AI") else "OUT" if kind in ("DO", "AO") else ""
    if len(nums) > 1 and len(nums[-1]) <= 12 and len(nums[0]) <= 12 and int(nums[-1])-int(nums[0])+1 == len(nums):
        return f"{prefix}{nums[0]}–{prefix}{nums[-1]}"
    return ", ".join(prefix + n for n in nums)


def diagnose_channels(records, tables, inventory, ods_modules, signal_keys, index):
    catalog = collect_catalog(tables.get("Модули-шэ"))
    proof = {}
    issues = []
    blocked = set()
    rs_valid = 0
    for rec in records:
        # idDiag и строки без канала не попадают в records; другие типы
        # с физическими координатами получают явную пометку о непроверенном scope.
        module_key = (rec.file_key, rec.basket, rec.slot)
        module = inventory.get(module_key) if inventory is not None else None
        if module_key not in ods_modules:
            if rec.first and rec.key is not None:
                blocked.add(rec.key)
            continue  # отдельный существующий блок отсутствующих модулей
        if module_key not in proof:
            proof[module_key] = resolve_allowed_channels(tables, catalog, module)
        allowed, reason = proof[module_key]
        digits, format_error = parse_channel(rec.raw_channel, rec.kind)
        category = ""
        if rec.kind not in PHYSICAL_KINDS:
            category, reason = "unconfirmed", "тип не относится к проверяемым DI/DO/AI/AO/RS"
            # DM без распознанного направления/числа — именно формат, не неизвестный scope.
            if rec.kind == "DM":
                category, reason = "invalid_format", "DM: ожидается IN/OUT с целым номером или целый номер"
        elif format_error:
            category = format_error
            reason = ("ожидается целый номер, IN<номер> или OUT<номер>"
                      if category == "invalid_format"
                      else "префикс канала противоречит направлению типа сигнала")
        elif allowed is None:
            category = "unconfirmed"
        elif rec.kind not in allowed:
            category, reason = "incompatible_kind", "в шаблоне этого модуля нет каналов указанного типа"
        elif canonical_number(digits) not in allowed[rec.kind]:
            category, reason = "out_of_range", "номер отсутствует в подтверждённом наборе шаблона"
        elif rec.kind != "RS" and rec.key not in signal_keys:
            category, reason = "missing_signal", "канал допустим по шаблону, но полного ключа нет в «Сигналы»"

        if not category:
            if rec.kind == "RS":
                rs_valid += 1
            continue
        if category != "unconfirmed" and rec.first and rec.key is not None:
            blocked.add(rec.key)
        issues.append({
            "category": category, "file": rec.path, "sheet": SHEET_NAME_XLSX,
            "row": rec.row, "cabinet": rec.cabinet, "basket": rec.basket,
            "module_slot": rec.slot, "module_type": module.name if module else "не определён",
            "signal_kind": rec.kind, "raw_type": rec.raw_type, "raw_channel": rec.raw_channel,
            "allowed": channel_set_text(allowed, rec.kind, rec.raw_channel),
            "reason": reason, "identifier": rec.identifier, "caption": rec.caption,
            "terminal": rec.terminal,
        })
    # Удаляем только первый ошибочный ключ, не продвигаем дубликат.
    for key in blocked:
        index.pop(key, None)
    issues.sort(key=lambda i: (i["file"], i["sheet"], i["cabinet"], i["basket"],
                               len(i["module_slot"]), i["module_slot"], i["signal_kind"], i["row"]))
    return issues, len(blocked), rs_valid


def build_xlsx_index(base_dir: Path, channel_records: Optional[List[XlsxChannel]] = None, *, include_incomplete_rs=False) -> Tuple[
    Dict[Tuple[str, str, str, str, str], Tuple[str, str, str]],
    Dict[str, int],
    Set[Tuple[str, str, str]],
    Dict[str, str],
    Dict[Tuple[str, str, str, str, str], Dict[str, object]],
]:
    index: Dict[Tuple[str, str, str, str, str], Tuple[str, str, str]] = {}
    stats = defaultdict(int)
    xlsx_modules: Set[Tuple[str, str, str]] = set()
    cabinet_display_names: Dict[str, str] = {}
    duplicate_details: Dict[Tuple[str, str, str, str, str], Dict[str, object]] = {}
    key_first_rows: Dict[Tuple[str, str, str, str, str], int] = {}

    xlsx_files = sorted(p for p in base_dir.rglob("*.xlsx") if not p.name.startswith("~$"))
    if not xlsx_files:
        raise FileNotFoundError("В папке не найдено ни одного .xlsx файла")

    for xlsx_path in xlsx_files:
        stats["xlsx_files_total"] += 1
        file_key = normalize_file_key(xlsx_path.name)
        cabinet_display_names[file_key] = display_cabinet_name(xlsx_path.name)

        try:
            wb = load_workbook(xlsx_path, read_only=True, data_only=True)
        except Exception as exc:
            eprint(f"[ПРЕДУПРЕЖДЕНИЕ] Не удалось открыть {xlsx_path.name}: {exc}")
            stats["xlsx_open_errors"] += 1
            continue

        if SHEET_NAME_XLSX not in wb.sheetnames:
            stats["xlsx_without_print_sheet"] += 1
            wb.close()
            continue

        ws = wb[SHEET_NAME_XLSX]
        stats["xlsx_with_print_sheet"] += 1

        for row_number, row in enumerate(ws.iter_rows(values_only=True), start=1):
            val_c = normalize_text(row[2] if len(row) > 2 else "")
            val_d = normalize_text(row[3] if len(row) > 3 else "")
            val_e = normalize_text(row[4] if len(row) > 4 else "")
            val_f = normalize_text(row[5] if len(row) > 5 else "")
            val_g = normalize_text(row[6] if len(row) > 6 else "")
            val_h = normalize_text(row[7] if len(row) > 7 else "")
            val_m = normalize_text(row[12] if len(row) > 12 else "")

            basket = normalize_similar_letters(val_f)
            module_slot = extract_digits(val_g)
            channel_num = extract_digits(val_h)
            signal_kind = extract_signal_kind_from_xlsx(val_e, val_h)

            if basket and module_slot:
                xlsx_modules.add((file_key, basket, module_slot))

            key = ((file_key, basket, module_slot, channel_num, signal_kind)
                   if basket and module_slot and channel_num and signal_kind else None)
            if channel_records is not None and ((basket and module_slot and val_h and val_e and signal_kind != "DIAG") or (include_incomplete_rs and signal_kind == "RS")):
                channel_records.append(XlsxChannel(
                    xlsx_path.relative_to(base_dir).as_posix(), file_key, display_cabinet_name(xlsx_path.name),
                    basket, module_slot, row_number, val_e,
                    row[7] if isinstance(row[7], str) else val_h, signal_kind or
                    ("DM" if normalize_similar_letters(val_e).startswith("DM") else "не определён"),
                    key, key is not None and key not in index, val_c, val_d, val_m, val_g,
                ))
            if key is None:
                continue

            if key in index:
                stats["duplicate_keys"] += 1

                if key not in duplicate_details:
                    first_row = key_first_rows.get(key)
                    rows = []
                    if first_row is not None:
                        rows.append(first_row)
                    rows.append(row_number)

                    duplicate_details[key] = {
                        "file_key": file_key,
                        "cabinet_name": xlsx_path.stem,
                        "basket": basket,
                        "module_slot": module_slot,
                        "channel": channel_num,
                        "signal_kind": signal_kind,
                        "rows": rows,
                    }
                else:
                    duplicate_details[key]["rows"].append(row_number)

                continue

            index[key] = (val_m, val_c, val_d)
            key_first_rows[key] = row_number
            stats["index_rows"] += 1

        wb.close()

    return index, stats, xlsx_modules, cabinet_display_names, duplicate_details


def collect_ods_modules(
    rows: List[TableRow],
    idx_c: int,
    idx_e: int,
    idx_j: int,
    max_read_col: int,
) -> Set[Tuple[str, str, str]]:
    ods_modules: Set[Tuple[str, str, str]] = set()

    current_file_key = ""
    current_basket = ""
    current_module_slot = ""

    logical_row = 0

    for row in rows:
        row_repeat = int(row.getAttribute("numberrowsrepeated") or 1)
        values = get_row_values(row, max_read_col)

        if row_repeat != 1:
            if not any(values):
                break
            raise RuntimeError(
                f"Начиная с {START_ROW}-й строки встретилась непустая повторяющаяся строка "
                f"(логическая строка {logical_row + 1}, repeat={row_repeat})."
            )

        logical_row += 1
        if logical_row < START_ROW:
            continue

        raw_c = values[idx_c - 1] if idx_c <= len(values) else ""
        raw_e = values[idx_e - 1] if idx_e <= len(values) else ""
        raw_j = values[idx_j - 1] if idx_j <= len(values) else ""

        if raw_j:
            current_file_key = normalize_file_key(raw_j)
        if raw_e:
            current_basket = normalize_similar_letters(raw_e)
        if raw_c:
            current_module_slot = extract_digits(raw_c)

        if current_file_key and current_basket and current_module_slot:
            ods_modules.add((current_file_key, current_basket, current_module_slot))

    return ods_modules


def create_timestamped_backup(ods_path: Path) -> Path:
    """Сохранить уникальную копию ODS, не перезаписывая прошлые запуски.

    Суффикс _001, _002 и далее используется, когда несколько запусков
    начались в одну секунду. Режим xb защищает от коллизий имён.
    """
    timestamp = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")

    for number in range(10000):
        collision_suffix = f"_{number:03d}" if number else ""
        backup_path = ods_path.with_name(
            f"{ods_path.stem}.backup_before_fill_{timestamp}"
            f"{collision_suffix}{ods_path.suffix}"
        )
        # Эксклюзивное создание: существующие файлы никогда не затираются.
        try:
            destination = backup_path.open("xb")
        except FileExistsError:
            continue

        try:
            with destination:
                with ods_path.open("rb") as source:
                    shutil.copyfileobj(source, destination)
            shutil.copystat(ods_path, backup_path)
            return backup_path
        except Exception:
            # Сначала закрываем файл, затем удаляем неполную копию (Windows).
            backup_path.unlink(missing_ok=True)
            raise

    raise RuntimeError("Не удалось подобрать уникальное имя резервной копии ODS")


def _fill_legacy(ods_path: Path, create_backup: bool = True, *,
             on_backup_created: Optional[Callable[[Path], None]] = None) -> Dict[str, object]:
    if not ods_path.exists():
        raise FileNotFoundError(f"ODS файл не найден: {ods_path}")

    base_dir = ods_path.parent
    channel_records: List[XlsxChannel] = []
    xlsx_index, build_stats, xlsx_modules, cabinet_display_names, duplicate_details = build_xlsx_index(base_dir, channel_records)

    doc = load(str(ods_path))
    all_tables = {t.getAttribute("name"): t for t in doc.spreadsheet.getElementsByType(Table)}
    if SHEET_NAME_ODS not in all_tables:
        raise RuntimeError(f"В ODS не найден лист {SHEET_NAME_ODS!r}")
    sheet = all_tables[SHEET_NAME_ODS]

    rows = sheet.getElementsByType(TableRow)

    ods_columns = find_ods_columns_by_markers(rows)
    idx_c = ods_columns["%mobPos%"]
    idx_e = ods_columns["%rack%"]
    idx_j = ods_columns["%uso%"]
    idx_q = ods_columns["%chanel%"]
    idx_t = ods_columns["%!LinkType?%"]

    idx_p = ods_columns["%XT%"]
    idx_r = ods_columns["%ID%"]
    idx_s = ods_columns["%caption%"]

    max_read_col = max(idx_c, idx_e, idx_j, idx_q, idx_t, idx_p, idx_r, idx_s)

    ods_modules = collect_ods_modules(rows, idx_c, idx_e, idx_j, max_read_col)
    inventory = collect_module_inventory(all_tables.get("Модули"))
    physical_modules = set(inventory) if inventory is not None else ods_modules
    signal_keys = collect_signal_keys(rows, ods_columns)
    channel_issues, blocked_count, rs_valid = diagnose_channels(
        channel_records, all_tables, inventory, physical_modules, signal_keys, xlsx_index
    )
    missing_modules = sorted(
        xlsx_modules - physical_modules,
        key=lambda x: (x[0], x[1], int(x[2]) if x[2].isdigit() else x[2]),
    )

    stats: Dict[str, object] = defaultdict(int)
    stats.update(build_stats)
    stats["xlsx_modules_total"] = len(xlsx_modules)
    stats["ods_modules_total"] = len(ods_modules)
    stats["physical_modules_total"] = len(inventory) if inventory is not None else None
    stats["missing_modules"] = missing_modules
    stats["cabinet_display_names"] = cabinet_display_names
    stats["duplicate_details"] = duplicate_details
    stats["channel_issues"] = channel_issues
    stats["channel_counts"] = {
        category: sum(issue["category"] == category for issue in channel_issues)
        for category in CHANNEL_CATEGORIES
    }
    stats["channel_blocked_keys"] = blocked_count
    stats["usable_index_rows"] = len(xlsx_index)
    stats["rs_channels_total"] = sum(rec.kind == "RS" for rec in channel_records)
    stats["rs_channels_valid"] = rs_valid

    current_file_key = ""
    current_basket = ""
    current_module_slot = ""

    logical_row = 0

    for row in rows:
        row_repeat = int(row.getAttribute("numberrowsrepeated") or 1)
        values = get_row_values(row, max_read_col)

        if row_repeat != 1:
            if not any(values):
                break
            raise RuntimeError(
                f"Начиная с {START_ROW}-й строки встретилась непустая повторяющаяся строка "
                f"(логическая строка {logical_row + 1}, repeat={row_repeat})."
            )

        logical_row += 1
        if logical_row < START_ROW:
            continue

        raw_c = values[idx_c - 1] if idx_c <= len(values) else ""
        raw_e = values[idx_e - 1] if idx_e <= len(values) else ""
        raw_j = values[idx_j - 1] if idx_j <= len(values) else ""
        raw_q = values[idx_q - 1] if idx_q <= len(values) else ""
        raw_t = values[idx_t - 1] if idx_t <= len(values) else ""

        if raw_j:
            current_file_key = normalize_file_key(raw_j)
        if raw_e:
            current_basket = normalize_similar_letters(raw_e)
        if raw_c:
            current_module_slot = extract_digits(raw_c)

        signal_kind = extract_signal_kind_from_ods(raw_t)
        if signal_kind == "DIAG":
            stats["rows_skipped_diag"] += 1
            continue

        channel_num = extract_digits(raw_q)

        if not signal_kind:
            stats["rows_skipped_no_type"] += 1
            continue
        if not current_file_key:
            stats["rows_skipped_no_file"] += 1
            continue
        if not current_basket or not current_module_slot:
            stats["rows_skipped_no_module"] += 1
            continue
        if not channel_num:
            stats["rows_skipped_no_channel"] += 1
            continue

        key = (current_file_key, current_basket, current_module_slot, channel_num, signal_kind)
        found = xlsx_index.get(key)

        if not found:
            stats["rows_not_found"] += 1
            continue

        value_p, value_r, value_s = found

        value_p = normalize_cell_text_for_ods(value_p)
        value_r = normalize_tag_value_for_r(normalize_cell_text_for_ods(value_r))
        value_s = normalize_cell_text_for_ods(value_s)

        set_cell_text(get_cell_for_write(row, idx_p), value_p)
        set_cell_text(get_cell_for_write(row, idx_r), value_r)
        set_cell_text(get_cell_for_write(row, idx_s), value_s)
        stats["rows_filled"] += 1

    if create_backup:
        backup_path = create_timestamped_backup(ods_path)
        stats["backup_created"] = 1
        stats["backup_path"] = str(backup_path)
        if on_backup_created is not None:
            on_backup_created(backup_path)

    doc.save(str(ods_path))
    stats["saved"] = 1
    return stats


def fill_ods(ods_path: Path, create_backup: bool = True, *,
             on_backup_created=None, dry_run=False, overwrite_matched=False,
             legacy=False, on_preview=None):
    """По умолчанию оба листа проходят единый read-only gate."""
    if legacy:
        if dry_run or overwrite_matched:
            raise RuntimeError("Legacy несовместим с dry-run и overwrite-matched")
        return _fill_legacy(ods_path, create_backup, on_backup_created=on_backup_created)
    if not create_backup and not dry_run:
        raise RuntimeError("Строгий режим требует резервную копию; --no-backup только для legacy")
    import sys
    from io_fill import fill_strict
    return fill_strict(sys.modules[__name__], ods_path, dry_run=dry_run,
                       overwrite_matched=overwrite_matched,
                       on_backup_created=on_backup_created, on_preview=on_preview)


def print_missing_modules(stats: Dict[str, object], structured_output: bool = False) -> None:
    missing_modules = stats.get("missing_modules", [])
    cabinet_display_names = stats.get("cabinet_display_names", {})

    if structured_output:
        print(f"NEW_MODULES_COUNT: {len(missing_modules)}")
        if missing_modules:
            print("Список новых модулей:")
            for file_key, basket, module_slot in missing_modules:
                cabinet_name = cabinet_display_names.get(file_key, file_key)
                module_name = format_module_name(basket, module_slot)
                print(f"NEW_MODULE: {cabinet_name} | {module_name}")
        return

    if not missing_modules:
        print("Новых модулей в XLSX, отсутствующих в ODS: нет")
        return

    print(f"Новых модулей в XLSX, отсутствующих в ODS: {len(missing_modules)}")
    print("Список новых модулей:")
    for file_key, basket, module_slot in missing_modules:
        cabinet_name = cabinet_display_names.get(file_key, file_key)
        module_name = format_module_name(basket, module_slot)
        print(f"  - {cabinet_name}: {module_name}")


def print_duplicate_details(stats: Dict[str, object], structured_output: bool = False) -> None:
    duplicate_details = stats.get("duplicate_details", {})

    if structured_output:
        print(f"DUPLICATE_KEYS_COUNT: {len(duplicate_details)}")
        if duplicate_details:
            print("Список дубликатов:")
            for detail in duplicate_details.values():
                cabinet_name = detail.get("cabinet_name", detail.get("file_key", ""))
                basket = str(detail.get("basket", ""))
                module_slot = str(detail.get("module_slot", ""))
                module_name = format_module_name(basket, module_slot)
                channel = detail.get("channel", "")
                signal_kind = detail.get("signal_kind", "")
                rows = detail.get("rows", [])
                rows_text = ", ".join(str(x) for x in rows)
                print(
                    f"DUPLICATE_KEY: {cabinet_name} | {module_name} | "
                    f"{channel} | {signal_kind} | {rows_text}"
                )
        return

    if not duplicate_details:
        print("Дубликатов ключей в XLSX: нет")
        return

    print(f"Дубликатов ключей в XLSX: {len(duplicate_details)}")
    print("Список дубликатов:")
    for detail in duplicate_details.values():
        cabinet_name = detail.get("cabinet_name", detail.get("file_key", ""))
        basket = str(detail.get("basket", ""))
        module_slot = str(detail.get("module_slot", ""))
        module_name = format_module_name(basket, module_slot)
        channel = detail.get("channel", "")
        signal_kind = detail.get("signal_kind", "")
        rows = detail.get("rows", [])
        rows_text = ", ".join(str(x) for x in rows)
        print(
            f"  - {cabinet_name}: {module_name}, канал {channel}, "
            f"тип {signal_kind}, строки XLSX: {rows_text}"
        )


def format_channel_issue(issue):
    def clean(value):
        return normalize_cell_text_for_ods(value)

    module_name = format_module_name(issue["basket"], issue["module_slot"])
    text = (
        f"{clean(issue['file'])} — лист «{issue['sheet']}», шкаф {clean(issue['cabinet'])}, "
        f"{module_name}, {clean(issue['module_type'])}, "
        f"{issue['signal_kind']} ({clean(issue['raw_type'])}), "
        f"канал {issue['raw_channel']!r}, допустимо {issue['allowed']}, "
        f"строка XLSX: {issue['row']}. "
        f"{CHANNEL_CATEGORIES[issue['category']]}: {issue['reason']}."
    )
    extra = [f"{label}: {clean(issue[field])}" for field, label in
             (("identifier", "ID"), ("caption", "Наименование"), ("terminal", "XT"))
             if issue[field]]
    return text + (" " + "; ".join(extra) if extra else "")


def channel_issue_display(issue):
    """Краткие поля консоли; полный message и исходные поля JSON сохраняются."""
    return {
        "display_file": Path(issue["file"]).with_suffix("").as_posix(),
        "display_module": format_module_name(issue["basket"], issue["module_slot"]),
        "display_channel": normalize_cell_text_for_ods(issue["raw_channel"]),
        "label": CHANNEL_CATEGORIES[issue["category"]],
    }


def print_channel_details(stats, structured_output=False):
    # Нулевые категории выше ненулевых: замечания сразу после счётчиков ошибок.
    categories = sorted(CHANNEL_CATEGORIES.items(),
                        key=lambda item: bool(stats["channel_counts"].get(item[0], 0)))
    for category, label in categories:
        count = stats["channel_counts"].get(category, 0)
        if structured_output:
            print("CHANNEL_COUNT: " + json.dumps(
                {"category": category, "label": label, "count": count}, ensure_ascii=False))
        else:
            print(f"{label} (XLSX): {count}")
    issues = stats["channel_issues"]
    if issues:
        print("Список замечаний по каналам XLSX:")
        for issue in issues:
            display = channel_issue_display(issue)
            if structured_output:
                print("CHANNEL_ISSUE: " + json.dumps(
                    dict(issue, message=format_channel_issue(issue), **display),
                    ensure_ascii=False))
            else:
                print(f"  - {display['display_file']}: {display['display_module']}, "
                      f"канал {display['display_channel']}, {issue['module_type']}, "
                      f"строка XLSX: {issue['row']}, {display['label']}")
    print(f"RS: допустимых по шаблону портов строк XLSX: "
          f"{stats['rs_channels_valid']} из {stats['rs_channels_total']}")


def main() -> int:
    parser = argparse.ArgumentParser(description="Проверка структуры и заполнение листов «Сигналы» и «Сети» в ODS по XLSX ТБ.")
    parser.add_argument("ods_path", help="Путь к ODS-файлу")
    parser.add_argument("--no-backup", action="store_true", help="Не создавать резервную копию (только legacy)")
    parser.add_argument(
        "--structured-output",
        action="store_true",
        help="Выводить служебные маркеры для PowerShell-оболочки",
    )
    parser.add_argument("--dry-run", action="store_true", help="Проверка и preview без записи")
    parser.add_argument("--overwrite-matched", action="store_true", help="Разрешить замену явно совпавших непустых полей")
    parser.add_argument("--legacy-signals", action="store_true", help="Прежний режим только «Сигналы», БЕЗ gate и «Сети»")
    args = parser.parse_args()

    ods_path = Path(args.ods_path).resolve()

    from io_fill import print_preview
    if args.legacy_signals:
        print("[ПРЕДУПРЕЖДЕНИЕ] LEGACY: без проверки структуры; только «Сигналы», старый контракт.")
    try:
        stats = fill_ods(
            ods_path, create_backup=not args.no_backup,
            on_backup_created=lambda path: print(f"Резервная копия: {path}", flush=True),
            dry_run=args.dry_run, overwrite_matched=args.overwrite_matched,
            legacy=args.legacy_signals,
            on_preview=None if args.legacy_signals else lambda stats: print_preview(stats,args.structured_output),
        )
    except Exception as exc:
        eprint(f"[ОШИБКА] HOLD: {exc}")
        if not args.legacy_signals:
            eprint("Запись не выполнена. Проверьте Шкафы → Корзины → Модули → Сигналы → Сети и комплект ТБ; перегенерируйте только нужные листы в Calc после резервирования.")
        return 1

    if args.dry_run:
        print("DRY-RUN: запись и резервирование не выполнялись.")
    elif not args.legacy_signals and not stats["saved"]:
        print("Изменений нет: ODS оставлен без записи и новой резервной копии.")
    else:
        print("Готово.")
    print(f"ODS: {ods_path}")
    print_missing_modules(stats, structured_output=args.structured_output)
    print_duplicate_details(stats, structured_output=args.structured_output)
    print_channel_details(stats, structured_output=args.structured_output)
    print(f"Модулей в XLSX: {stats.get('xlsx_modules_total', 0)}")
    print(f"Модулей в ODS: {stats.get('ods_modules_total', 0)}")
    if stats['physical_modules_total'] is not None:
        print(f"Физических модулей по листу «Модули»: {stats['physical_modules_total']}")
    print(f"Заполнено строк: {stats.get('rows_filled', 0)}" if args.legacy_signals else
          f"Сигналы, совпало строк: {stats.get('rows_filled', 0)}; изменено: {stats.get('rows_changed', 0) if stats.get('saved') else 0}")
    if not args.legacy_signals:
        print(f"Сети, совпало портов: {stats['net_rows_matched']}; заполнено/изменено: {stats.get('net_rows_filled', 0)}")
    print(f"Не найдено совпадений: {stats.get('rows_not_found', 0)}")
    print(f"Пропущено: idDiag — {stats.get('rows_skipped_diag', 0)}, "
          f"без типа — {stats.get('rows_skipped_no_type', 0)}, "
          f"без файла — {stats.get('rows_skipped_no_file', 0)}, "
          f"без модуля — {stats.get('rows_skipped_no_module', 0)}, "
          f"без канала — {stats.get('rows_skipped_no_channel', 0)}")
    print(f"XLSX найдено: {stats.get('xlsx_files_total', 0)}")
    print(f"XLSX с листом 'Печать': {stats.get('xlsx_with_print_sheet', 0)}")
    print(f"Строк в индексе: {stats.get('index_rows', 0)}")
    print(f"Ключей исключено из заполнения: {stats['channel_blocked_keys']}")
    print(f"Строк в индексе для заполнения: {stats['usable_index_rows']}")
    if stats.get('duplicate_keys', 0):
        print(f"Дубликатов ключей в XLSX пропущено: {stats.get('duplicate_keys', 0)}")

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
