"""Ограниченное чтение ODS и хирургическое сохранение двух листов.

Не пересериализуем документ odfpy: исходные XML-байты вне изменённых
ячеек, макросы, стили, именованные области и остальные ZIP-записи сохраняются.
"""
from __future__ import annotations

import hashlib
import io
import os
import re
import shutil
import tempfile
from collections import defaultdict
from pathlib import Path
from xml.parsers import expat
from xml.sax.saxutils import escape, quoteattr
from zipfile import ZipFile

from odf.opendocument import load

TABLE = "urn:oasis:names:tc:opendocument:xmlns:table:1.0"
OFFICE = "urn:oasis:names:tc:opendocument:xmlns:office:1.0"
TEXT = "urn:oasis:names:tc:opendocument:xmlns:text:1.0"
NS = lambda uri, name: uri + "|" + name
SHEETS = {"Шкафы", "Корзины", "Модули", "Корзины-шэ", "Модули-шэ",
          "Сигналы", "Сигналы-шэ", "Сети", "Сети-шэ", "Заявки-шэ"}


class Hold(RuntimeError):
    """Структуру или безопасную запись невозможно доказать."""


def sha(path):
    with open(path, "rb") as f:
        return hashlib.file_digest(f, "sha256").hexdigest() if hasattr(hashlib, "file_digest") else hashlib.sha256(f.read()).hexdigest()


def tag_end(data, offset):
    # '>' внутри атрибутов допускается XML; учитываем кавычки.
    quote = None
    for i in range(offset, len(data)):
        b = data[i]
        if quote is not None:
            if b == quote:
                quote = None
        elif b in (34, 39):
            quote = b
        elif b == 62:
            return i + 1
    raise Hold("Незавершённый тег XML")


def scan(data, wanted_cells=None):
    """Позиции полных листов и ячеек; повторения не разворачиваем."""
    p = expat.ParserCreate(namespace_separator="|")
    stack = []
    sheets = {}
    locations = []
    root = None
    sheet = None
    row_num = 0
    row_repeat = 1
    col = 0
    row_depth = None
    cell_info = None
    positions = wanted_cells or {}
    requested_rows = defaultdict(set)
    by_row = defaultdict(list)
    for (name, row, column), val in sorted(positions.items()):
        requested_rows[name].add(row)
        by_row[name,row].append((column,val))

    def start(name, attrs):
        nonlocal root, sheet, row_num, row_repeat, col, row_depth, cell_info
        offset = p.CurrentByteIndex
        stack.append(name)
        if len(stack) == 1:
            root = data[offset:tag_end(data, offset)]
        if name == NS(TABLE, "table") and len(stack) >= 2 and stack[-2] == NS(OFFICE, "spreadsheet"):
            sheet = attrs.get(NS(TABLE, "name"))
            if not sheet or sheet in sheets:
                raise Hold("Повтор/пустое имя листа ODS")
            sheets[sheet] = [offset, None]
            row_num = 0
        elif sheet in requested_rows and name == NS(TABLE, "table-row") and row_depth is None:
            row_depth = len(stack)
            row_repeat = int(attrs.get(NS(TABLE, "number-rows-repeated"), "1"))
            row_num += 1
            col = 1
        elif row_depth is not None and len(stack) == row_depth + 1 and name in (NS(TABLE, "table-cell"), NS(TABLE, "covered-table-cell")):
            repeat = int(attrs.get(NS(TABLE, "number-columns-repeated"), "1"))
            if row_num in requested_rows[sheet]:
                updates = [(c, val) for c,val in by_row[sheet,row_num] if col <= c < col+repeat]
                if updates:
                    if row_repeat != 1 or name != NS(TABLE, "table-cell"):
                        raise Hold(f"{sheet}, строка {row_num}: повтор/covered целевой ячейки")
                    cell_info = (offset, tag_end(data, offset), col, repeat, attrs, updates, name, len(stack))
            col += repeat

    def end(name):
        nonlocal sheet, row_num, row_depth, cell_info
        if cell_info is not None and len(stack) == cell_info[-1]:
            offset, start_end, col0, repeat, attrs, updates, _, _ = cell_info
            stop = start_end if data[start_end-2:start_end] == b"/>" else tag_end(data, p.CurrentByteIndex)
            locations.append((offset, stop, start_end, col0, repeat, attrs, updates))
            cell_info = None
        if row_depth is not None and len(stack) == row_depth:
            row_num += row_repeat - 1
            row_depth = None
        if sheet is not None and name == NS(TABLE, "table") and stack[-2] == NS(OFFICE, "spreadsheet"):
            offset = sheets[sheet][0]
            start_end = tag_end(data, offset)
            sheets[sheet][1] = start_end if data[start_end-2:start_end] == b"/>" else tag_end(data, p.CurrentByteIndex)
            sheet = None
        stack.pop()
    p.StartElementHandler = start
    p.EndElementHandler = end
    p.ExternalEntityRefHandler = lambda *a: 0
    p.StartDoctypeDeclHandler = lambda *a: (_ for _ in ()).throw(Hold("DTD в ODS не поддерживается"))
    p.Parse(data, True)
    if not root or any(end is None for _, end in sheets.values()):
        raise Hold("Неполная структура content.xml")
    return root, sheets, locations


class Package:
    def __init__(self, path: Path):
        self.path = path
        self.original_hash = sha(path)
        with ZipFile(path) as z:
            names = z.namelist()
            if len(names) != len(set(names)) or z.testzip() is not None:
                raise Hold("Нарушена ZIP-целостность или неоднозначные записи")
            if z.read("mimetype") != b"application/vnd.oasis.opendocument.spreadsheet":
                raise Hold("Файл не является ODS")
            if any("signature" in n.lower() for n in names):
                raise Hold("Подписанный ODS: изменение аннулирует подпись")
            self.content = z.read("content.xml")
        self.root, self.sheets, _ = scan(self.content)

    def load_tables(self):
        # odfpy читает только нужные таблицы; исходник не перепаковывается.
        prefix = self.root
        if b"xmlns:office=" not in prefix or not prefix.startswith(b"<office:document-content"):
            raise Hold("Неподдерживаемые пространства имён ODS")
        content = prefix + b"<office:body><office:spreadsheet>" + b"".join(
            self.content[a:b] for name, (a, b) in self.sheets.items() if name in SHEETS
        ) + b"</office:spreadsheet></office:body></office:document-content>"
        buf = io.BytesIO()
        with ZipFile(self.path) as source, ZipFile(buf, "w") as dest:
            for info in source.infolist():
                dest.writestr(info, content if info.filename == "content.xml" else source.read(info.filename))
        buf.seek(0)
        doc = load(buf)
        from odf.table import Table
        return {t.getAttribute("name"): t for t in doc.spreadsheet.getElementsByType(Table)}

    def modified_content(self, updates):
        if not updates:
            return self.content
        _, _, locations = scan(self.content, updates)
        changes = []
        covered = 0
        for start, stop, start_end, col, repeat, attrs, values in locations:
            raw = self.content[start:stop]
            start_tag = self.content[start:start_end]
            # Не заменяем формулы, объединения, аннотации или сложные ячейки.
            if any(k in attrs for k in (NS(TABLE, "formula"), NS(TABLE, "number-columns-spanned"), NS(TABLE, "number-rows-spanned"),
                                       NS(TABLE, "number-matrix-columns-spanned"), NS(TABLE, "number-matrix-rows-spanned"))):
                raise Hold("Целевая ячейка содержит формулу/объединение")
            if not start_tag.startswith(b"<table:table-cell"):
                raise Hold("Неподдерживаемый префикс целевой ячейки")
            # Для непустых ячеек допускаем только обычные текстовые абзацы.
            body = b"" if start_tag.endswith(b"/>") else raw[len(start_tag):-len(b"</table:table-cell>")]
            if re.search(rb"<(?!/?text:p(?:[\s/>]))", body) or re.search(rb"<text:p\s+[^>]*[^\s/]>?", body):
                raise Hold("Целевая ячейка содержит сложное форматирование или нетекстовые элементы")
            repeat_re = rb'\s+table:number-columns-repeated=(?:"[^"]*"|\x27[^\x27]*\x27)'
            def untouched(n):
                if not n:
                    return b""
                if n == repeat:
                    return raw
                base = re.sub(repeat_re, b"", start_tag)
                if n != 1:
                    base = base[:-2] + f' table:number-columns-repeated="{n}"/>'.encode() if base.endswith(b"/>") else base[:-1] + f' table:number-columns-repeated="{n}">'.encode()
                return base + raw[len(start_tag):]
            base = re.sub(repeat_re, b"", start_tag)
            base = re.sub(rb'\s+(?:office:(?:value-type|value|string-value|date-value|time-value|boolean-value|currency)|calcext:value-type)=(?:"[^"]*"|\x27[^\x27]*\x27)', b"", base)
            base = base[:-2] if base.endswith(b"/>") else base[:-1]
            parts = []
            cursor = col
            for c, value in values:
                parts.append(untouched(c - cursor))
                if value:
                    # Обычный текст, а не формула; экранирование XML обязательно.
                    parts.append(base + b' office:value-type="string" office:string-value=' + quoteattr(value).encode("utf-8") +
                                 b"><text:p>" + escape(value).encode("utf-8") + b"</text:p></table:table-cell>")
                else:
                    parts.append(base + b"/>")
                cursor = c + 1
                covered += 1
            parts.append(untouched(col + repeat - cursor))
            changes.append((start, stop, b"".join(parts)))
        if covered != len(updates):
            raise Hold(f"Неполный план записи: найдено {covered}/{len(updates)} ячеек")
        parts = []
        cursor = 0
        for start, stop, new in changes:
            if start < cursor:
                raise Hold("Пересечение изменений")
            parts.extend((self.content[cursor:start], new))
            cursor = stop
        parts.append(self.content[cursor:])
        result = b"".join(parts)
        scan(result)  # проверяем синтаксис всего XML
        return result

    def save(self, updates, backup, verify):
        """Подготовка, QC, резервирование, замена в том же каталоге."""
        if not updates:
            if sha(self.path) != self.original_hash:
                raise Hold("ODS изменился с начала чтения")
            return False
        if self.path.with_name(".~lock."+self.path.name+"#").exists():
            raise Hold("ODS открыт в Calc: закройте документ перед записью")
        new_content = self.modified_content(updates)
        fd, tmp_name = tempfile.mkstemp(prefix=".zapolnyator_", suffix=".ods", dir=self.path.parent)
        os.close(fd)
        tmp = Path(tmp_name)
        try:
            with ZipFile(self.path) as src, ZipFile(tmp, "w") as dst:
                dst.comment = src.comment
                for info in src.infolist():
                    dst.writestr(info, new_content if info.filename == "content.xml" else src.read(info.filename))
            with ZipFile(self.path) as src, ZipFile(tmp) as dst:
                if dst.testzip() is not None or src.namelist() != dst.namelist():
                    raise Hold("Ошибка QC временной ZIP-копии")
                for name in src.namelist():
                    if name != "content.xml" and src.read(name) != dst.read(name):
                        raise Hold(f"Нецелевая ZIP-запись изменилась: {name}")
                if dst.read("content.xml") != new_content:
                    raise Hold("Ошибка проверки content.xml")
            verify(tmp)
            shutil.copymode(self.path, tmp)
            with tmp.open("r+b") as file:
                os.fsync(file.fileno())
            if sha(self.path) != self.original_hash:
                raise Hold("ODS изменился с начала чтения; закройте Calc и повторите")
            backup()
            if sha(self.path) != self.original_hash:
                raise Hold("ODS изменился после резервирования")
            os.replace(tmp, self.path)
            return True
        finally:
            tmp.unlink(missing_ok=True)
