"""Read-only проверка сохранённых структур ИО (не вычислитель Calc).

Поддерживаются проверяемые локальные прямоугольные шаблоны с первой
служебной строкой/колонкой. Неизвестный формат — HOLD, не эвристический PASS.
"""
from __future__ import annotations

import re
from collections import defaultdict
from dataclasses import dataclass

from odf.table import TableRow
from odf import teletype
from odf.text import P

from io_package import Hold

TEMPLATE = "%!Template?%"
EXPORT = "%!ExpTemplate?%"
LINK = "%!Link?%"
KIND = "%!LinkType?%"
CHANNEL = "%chanel%"
MOD = "%mod%"
NAME = "%modName%"
TYPE = "%modTip%"
CAB = "%uso%"
CABN = "%usoN%"
RACK = "%rack%"
RACKN = "%rackN%"
RACKPOS = "%rackPos%"
SLOT = "%mobPos%"
MODN = "%modN%"
ALIAS = "%alias%"
LUSON = "%lusoN%"
LUSO = "%luso%"
BASE = (CABN, CAB, RACKPOS, RACKN, RACK)
MODID = BASE + (SLOT, MOD, MODN, NAME, TYPE, ALIAS)
NETID = (CABN, CAB, RACKPOS, RACKN, SLOT, MOD, MODN, ALIAS)
ERROR = re.compile(r"^(?:#(?:ССЫЛ!|REF!|NAME\?|ИМЯ\?|ЗНАЧ!|VALUE!|Н/Д|N/A|ДЕЛ/0!|DIV/0!|NUM!|ЧИСЛО!|NULL!|ПУСТО!)|Err:\d+)", re.I)
REF = re.compile(r"\$?(?:'([^']+)'|([^.$]+))\.\$([A-Z]+)\$(\d+)(?::\$([A-Z]+)\$(\d+))?\Z")
VAR = re.compile(r"%[^%]+%")


def require(ok, message):
    if not ok:
        raise Hold(message)


def colnum(s):
    out = 0
    for ch in s:
        out = 26*out + ord(ch)-64
    return out


def colname(i):
    out = ""
    while i:
        i, n = divmod(i-1, 26)
        out = chr(65+n) + out
    return out


def attr(cell, name):
    if cell is None:
        return None
    try:
        return cell.getAttribute(name)
    except (AttributeError, ValueError):
        return None


def value(cell):
    if cell is None or cell.qname[1] == "covered-table-cell":
        return ""
    text = "\n".join(teletype.extractText(p) for p in cell.getElementsByType(P)).strip()
    if text:
        return text
    # Формульный кэш может храниться без text:p.
    return str(attr(cell, "stringvalue") or attr(cell, "value") or "").strip()


def clean(text, loc):
    require(not ERROR.search(text), f"{loc}: ошибка вычисления {text!r}")
    return text


def intvalue(text, loc, *, allow_zero=False):
    require(bool(re.fullmatch(r"[0-9]+", text)), f"{loc}: ожидается целое число, получено {text!r}")
    n = int(text)
    require(allow_zero or n > 0, f"{loc}: недопустимый номер {text}")
    return n


@dataclass
class LogicalRow:
    number: int
    count: int
    spans: list

    def cell(self, col):
        for start, end, node in self.spans:
            if start <= col <= end:
                return node
        return None

    def text(self, col):
        return value(self.cell(col))

    def active(self):
        return any(value(c) or attr(c, "formula") for _, _, c in self.spans)


class Sheet:
    def __init__(self, name, table):
        self.name = name
        self.rows = []
        self.table = table
        number = 1
        for row in table.getElementsByType(TableRow):
            repeat = int(attr(row, "numberrowsrepeated") or 1)
            require(repeat>0, f"{name}: неверное повторение строки")
            spans = []
            col = 1
            for cell in row.childNodes:
                if getattr(cell, "qname", ("",""))[1] not in ("table-cell", "covered-table-cell"):
                    continue
                count = int(attr(cell, "numbercolumnsrepeated") or 1)
                require(count > 0, f"{name}: неверное повторение столбца")
                spans.append((col, col + count - 1, cell))
                col += count
            self.rows.append(LogicalRow(number, repeat, spans))
            number += repeat
        self.markers = defaultdict(list)
        row = self.row(3)
        require(row.count == 1, f"{name}: повтор строки маркеров")
        for a,b,c in row.spans:
            v = value(c)
            if VAR.fullmatch(v):
                require(a == b and not attr(c, "numbercolumnsspanned") and not attr(c, "numberrowsspanned"),
                        f"{name} строка 3: неоднозначный маркер {v}")
                self.markers[v].append(a)
        for marker, cols in self.markers.items():
            require(len(cols) == 1 or (name in ("Модули", "Модули-шэ") and marker == NAME and len(cols) == 2),
                    f"{name}: повтор маркера {marker}")

    def row(self, n):
        for r in self.rows:
            if r.number <= n < r.number+r.count:
                return r
        raise Hold(f"{self.name}: отсутствует строка {n}")

    def col(self, marker):
        cols = self.markers.get(marker, [])
        require(len(cols) == 1, f"{self.name}: отсутствует/неоднозначен маркер {marker}")
        return cols[0]

    def read(self, row, marker):
        cols = self.markers.get(marker, [])
        require(bool(cols), f"{self.name}: нет маркера {marker}")
        for c in cols:
            node=row.cell(c)
            if node is not None:
                require(not any(k[1]=="value-type" and v=="error" for k,v in node.attributes.items()),
                        f"{self.name}.{colname(c)}{row.number}: ошибочный кэш")
        vv = [clean(row.text(c), f"{self.name}.{colname(c)}{row.number}") for c in cols]
        require(len(set(vv)) == 1, f"{self.name}, строка {row.number}: конфликт {marker}: {vv}")
        return vv[0]

    def data(self):
        # Не прекращаем проверку на первом пустом блоке: далее может быть лишняя строка.
        active = [r for r in self.rows if r.number >= 5 and r.active()]
        if not active:
            return []
        end = active[-1].number + active[-1].count - 1
        result = []
        for r in self.rows:
            if 5 <= r.number <= end:
                require(r.count == 1 and r.active(), f"{self.name}, строка {r.number}: пропуск или повтор строк")
                result.append(r)
        require(len(result) == end-4, f"{self.name}: неполное покрытие строк")
        return result

    def at(self, n, c):
        return clean(self.row(n).text(c), f"{self.name}.{colname(c)}{n}")


def equal(got, expected, loc):
    require(got == expected, f"{loc}: получено {got!r}, ожидается {expected!r}")


def parse_ref(sheets, ref, expected=None, *, single=False):
    m = REF.fullmatch(ref)
    require(bool(m), f"Неподдерживаемая/неразрешимая ссылка {ref!r}")
    name = m[1] or m[2]
    require(name in sheets and (expected is None or name == expected), f"Неподходящий лист ссылки {ref!r}")
    a, r = colnum(m[3]), int(m[4])
    b, end = colnum(m[5] or m[3]), int(m[6] or m[4])
    require(0 < a <= b <= 16384 and 0 < r <= end <= 1048576, f"Неверные границы {ref!r}")
    require(not single or (a == b and r == end), f"Не одиночная ссылка {ref!r}")
    sheet = sheets[name]
    sheet.row(end)
    return sheet,a,r,b,end


def select(sheets, ref, name, fields=()):
    sheet,a,r,b,end = parse_ref(sheets, ref, name)
    require(r >= 5 and end > r and end-r <= 10000 and b > a, f"{name}: неполный шаблон {ref}")
    equal(sheet.at(r,a), ref, f"{name}, заголовок диапазона {ref}")
    for field in fields:
        cols = sheet.markers.get(field, [])
        require(cols and all(a < c <= b for c in cols), f"{ref}: маркер {field} не входит в шаблон")
    rows = []
    for n in range(r+1,end+1):
        row = sheet.row(n)
        require(row.count == 1 or not any(row.text(c) for c in range(a+1,b+1)),
                f"{ref}, строка {n}: непустая повторная строка шаблона")
        rows.append(row)
    return sheet, a, rows


def resolve_single(sheets, ref):
    s,a,r,_,_ = parse_ref(sheets,ref,single=True)
    return s.at(r,a)


def check_direct_cache(sheets, cell, text, loc):
    # Прямые абсолютные ссылки — независимо сверяем их сохранённый результат.
    f = attr(cell,"formula") or ""
    if f.startswith("of:=[") and f.endswith("]"):
        ref = f[5:-1]
        if REF.fullmatch(ref) and (REF.fullmatch(ref)[1] or REF.fullmatch(ref)[2]) in sheets:
            equal(text, resolve_single(sheets,ref), loc+" (кэш прямой ссылки)")


def substitute(sheets, row, sheet, field, parent):
    col = sheet.col(field)
    cell = row.cell(col)
    raw = value(cell)
    f = attr(cell,"formula") or ""
    # Две штатные косвенные ссылки в начале шаблона, до подстановки #ССЫЛ!.
    m = re.fullmatch(r'of:=INDIRECT\("(%[^%]+%)"\)', f)
    if m:
        require(m[1] in parent, f"{sheet.name}.{colname(col)}{row.number}: неизвестная переменная {m[1]}")
        return resolve_single(sheets,parent[m[1]])
    loc=f"{sheet.name}.{colname(col)}{row.number}"
    clean(raw,loc)
    if f:
        # В выбранных структурных полях не принимаем неизвестную формулу
        # только на основании сохранённого результата.
        indirect=REF.fullmatch(f[5:-1]) if f.startswith("of:=[") and f.endswith("]") else None
        if indirect:
            equal(raw,resolve_single(sheets,f[5:-1]),loc+" (кэш прямой ссылки)")
        elif re.fullmatch(r'of:="[^"]*"',f):
            equal(raw,f[5:-1],loc+" (строковый кэш)")
        elif f.startswith('of:=""&['):
            ref=f[len('of:=""&['):-1]
            allowed=(f"'{sheet.name}'.{colname(col)}{row.number-1}",
                     f"{sheet.name}.{colname(col)}{row.number-1}",f".{colname(col)}{row.number-1}")
            require(f.endswith("]") and ref in allowed,loc+": неизвестное наследование")
            # Calc хранит пустые результаты для covered/разреженных строк.
            if raw:
                equal(raw,sheet.at(row.number-1,col),loc+" (наследованный кэш)")
        elif field==TEMPLATE and sheet.name=="Сети-шэ":
            # Доказанный XLOOKUP: ключ из текущей строки, две локальные
            # области из указателей справочника. Не вычисляем произвольный Excel.
            lookup=re.fullmatch(r'of:=COM\.MICROSOFT\.XLOOKUP\(\[\.([A-Z]+)(\d+)\];INDIRECT\(\[([^\]]+)\]\);INDIRECT\(\[([^\]]+)\]\);""\)',re.sub(r"\s+","",f))
            require(bool(lookup) and int(lookup[2])==row.number,loc+": неподдерживаемая формула шаблона сети")
            key=sheet.at(row.number,colnum(lookup[1]))
            ks,ka,kr,kb,ke=parse_ref(sheets,resolve_single(sheets,lookup[3]),sheet.name)
            vs,va,vr,vb,ve=parse_ref(sheets,resolve_single(sheets,lookup[4]),sheet.name)
            require(ka==kb and va==vb and ke-kr==ve-vr,loc+": неоднозначные диапазоны XLOOKUP")
            found=[vs.at(vr+i,va) for i in range(ke-kr+1) if ks.at(kr+i,ka)==key]
            require(len(found)==1 and bool(found[0]),loc+": неразрешимая строка XLOOKUP")
            equal(raw,found[0],loc+" (кэш XLOOKUP)")
        else:
            raise Hold(loc+": неподдерживаемая структурная формула "+f)
    def repl(m):
        require(m[0] in parent, f"{sheet.name}.{colname(col)}{row.number}: неизвестная переменная {m[0]}")
        return parent[m[0]]
    return VAR.sub(repl,raw)


def inherited(sheet,row,fields,previous,*,first=False):
    result = {}
    for key in fields:
        raw = sheet.read(row,key)
        if not raw:
            require(not first and key in previous, f"{sheet.name}, строка {row.number}: отсутствует {key}")
            raw = previous[key]
        result[key] = raw
    return result


def compare_data(actual, expected, loc):
    require(len(actual)==len(expected), f"{loc}: строк {len(actual)}, ожидается {len(expected)}; неполная/лишняя генерация")
    return zip(actual,expected)


def check_values(sheet,row,expected):
    for marker,wanted in expected.items():
        got = sheet.read(row,marker)
        equal(got,wanted,f"{sheet.name}, строка {row.number}, {marker}")


def check_reference(sheets,sheet,row,marker,expected):
    value_ = sheet.read(row,marker)
    equal(value_,expected,f"{sheet.name}, строка {row.number}, {marker}")
    check_direct_cache(sheets,row.cell(sheet.col(marker)),value_,f"{sheet.name}, строка {row.number}, {marker}")
    if marker in (EXPORT,TEMPLATE) and value_:
        for ref in value_.split(";"):
            parse_ref(sheets,ref)


def service(sheets,parent,target,source_name,fields):
    ref = parent.read(parent.row(4),TEMPLATE)
    src,_,rr = select(sheets,ref,source_name,fields)
    require(len(rr)==1, f"{source_name}: неподдерживаемый служебный шаблон")
    for field in fields:
        check_reference(sheets,target,target.row(4),field,substitute(sheets,rr[0],src,field,{}))


def rack_catalog(sheet):
    row=sheet.row(4)
    cols={}
    for title in ("Корзина","Шаблон"):
        found=[a for a,b,c in row.spans if a==b and value(c)==title]
        require(len(found)==1,f"{sheet.name}: нет однозначного заголовка {title}")
        cols[title]=found[0]
    catalog=defaultdict(list)
    for r in sheet.rows:
        if r.number>=6:
            model=r.text(cols["Корзина"])
            if model:
                catalog[model].append(r.text(cols["Шаблон"]))
    return catalog


@dataclass
class Gate:
    signals: list
    networks: list
    signal_columns: dict
    network_columns: dict
    modules: int
    physical_slots: int
    racks: int
    cabinets: int


def verify_structure(tables,z):
    required={"Шкафы","Корзины","Модули","Сигналы","Сети","Корзины-шэ","Модули-шэ","Сигналы-шэ","Сети-шэ"}
    require(required <= tables.keys(),"Нет листов: "+", ".join(sorted(required-tables.keys())))
    sheets={n:Sheet(n,t) for n,t in tables.items()}
    cab,rack,mods,sig,net=(sheets[n] for n in ("Шкафы","Корзины","Модули","Сигналы","Сети"))
    for s,fields in ((cab,(CAB,CABN,LUSON,LUSO,TEMPLATE)),(rack,BASE+(LUSON,LUSO,TEMPLATE,"%rackCaption%")),
                     (mods,MODID+(TEMPLATE,LUSON,LUSO,"%daigModN%")),
                     (sig,MODID+(TEMPLATE,EXPORT,CHANNEL,KIND,LINK,LUSON,LUSO,"%XT%","%ID%","%caption%")),
                     (net,NETID+(CHANNEL,KIND,LINK,TEMPLATE,EXPORT,"%XT%","%caption%","%numCI%","%diagNet%","%cell%"))):
        for m in fields:
            if m==NAME and s is mods:
                require(len(s.markers.get(m,[]))==2, "Модули: ожидаются два согласованных %modName%")
            else:s.col(m)
    # Кабинеты: служебные/диагностические строки без шаблона не являются шкафами.
    cabinets=[]
    cabinet_names=set()
    cabinet_nums=set()
    expected_racks=[]
    for r in cab.data():
        ref=cab.read(r,TEMPLATE)
        name=cab.read(r,CAB)
        if not ref:
            require(not name,f"Шкафы, строка {r.number}: шкаф без шаблона")
            continue
        p={m:cab.read(r,m) for m in (CAB,CABN,LUSON,LUSO)}
        require(name and z.normalize_file_key(name) not in cabinet_names and p[CABN] not in cabinet_nums,f"Шкафы, строка {r.number}: дубль/пустой шкаф")
        intvalue(p[CABN],"Шкафы, %usoN%")
        equal(resolve_single(sheets,p[LUSON]),p[CABN],f"Шкафы {r.number} %lusoN%")
        equal(resolve_single(sheets,p[LUSO]),name,f"Шкафы {r.number} %luso%")
        # Ссылки должны вести именно к текущему шкафу, не к другому листу.
        for marker in (LUSON,LUSO):
            parse_ref(sheets,p[marker],"Шкафы",single=True)
        cabinet_names.add(z.normalize_file_key(name));cabinet_nums.add(p[CABN]);cabinets.append(p)
        src,_,rows=select(sheets,ref,"Корзины-шэ",(RACK,RACKPOS))
        for i,tr in enumerate(rows):
            expected_racks.append((p | {m:substitute(sheets,tr,src,m,p) for m in (RACK,RACKPOS)},i==0))
    require(cabinets,"Шкафы: нет активных шкафов")
    rcat=rack_catalog(sheets["Корзины-шэ"])
    expected_modules=[]
    previous={}
    rack_keys=set();rack_numbers=set()
    for r,(p,first) in compare_data(rack.data(),expected_racks,"Корзины"):
        actual=inherited(rack,r,(CABN,CAB),previous,first=first)
        previous=actual
        for m in actual:equal(actual[m],p[m],f"Корзины {r.number} {m}")
        check_values(rack,r,{m:p[m] for m in (RACK,RACKPOS,LUSON,LUSO)})
        intvalue(p[RACKPOS],f"Корзины {r.number} %rackPos%")
        key=(z.normalize_file_key(p[CAB]),z.normalize_similar_letters(p[RACK]))
        require(key not in rack_keys,f"Корзины {r.number}: повтор физической корзины");rack_keys.add(key)
        model=rack.read(r,"%rackCaption%")
        ref=rack.read(r,TEMPLATE)
        if not model:
            require(not ref,f"Корзины {r.number}: незанятая корзина с шаблоном")
            continue
        rn=rack.read(r,RACKN);intvalue(rn,f"Корзины {r.number} %rackN%")
        require(rn not in rack_numbers,f"Корзины {r.number}: повтор %rackN%");rack_numbers.add(rn)
        require(len(rcat.get(model,[]))==1 and rcat[model][0]==ref and ref,
                f"Корзины {r.number}: несогласованный шаблон модели {model!r}: {ref!r}")
        p=p|{RACKN:rn}
        src,_,rows=select(sheets,ref,"Модули-шэ",(SLOT,MOD))
        for i,tr in enumerate(rows):
            expected_modules.append((p|{m:substitute(sheets,tr,src,m,p) for m in (SLOT,MOD)},i==0))
    require(expected_modules,"Корзины: нет выбранных модулей")
    catalog=z.collect_catalog(tables["Модули-шэ"])
    expected_signals=[]
    actual_modules={}
    previous={};aliases=set();module_numbers=set()
    for r,(p,first) in compare_data(mods.data(),expected_modules,"Модули"):
        actual=inherited(mods,r,BASE,previous,first=first);previous=actual
        for m in actual:equal(actual[m],p[m],f"Модули {r.number} {m}")
        check_values(mods,r,{m:p[m] for m in (SLOT,MOD,LUSON,LUSO)})
        intvalue(p[SLOT],f"Модули {r.number} %mobPos%")
        key=(z.normalize_file_key(p[CAB]),z.normalize_similar_letters(p[RACK]),p[SLOT])
        require(key not in actual_modules,f"Модули {r.number}: повтор физического ключа")
        model=mods.read(r,NAME)
        ref=mods.read(r,TEMPLATE)
        kind=mods.read(r,TYPE)
        actual_modules[key]=model
        if not model:
            require(not ref and not kind,f"Модули {r.number}: заглушка с типом/шаблоном")
            continue
        entries=catalog.get(z.normalize_similar_letters(model),[])
        require(len(entries)==1,f"Модули {r.number}: неизвестная/неоднозначная модель {model!r}")
        equal(kind,entries[0][0],f"Модули {r.number} тип")
        equal(ref,entries[0][1],f"Модули {r.number} шаблон")
        p=p|{NAME:model,TYPE:kind,MODN:mods.read(r,MODN),ALIAS:mods.read(r,ALIAS)}
        intvalue(p[MODN],f"Модули {r.number} %modN%")
        alias=intvalue(p[ALIAS],f"Модули {r.number} %alias%",allow_zero=True)
        diag=intvalue(mods.read(r,"%daigModN%"),f"Модули {r.number} %daigModN%",allow_zero=True)
        require(alias==diag,f"Модули {r.number}: alias не соответствует диагностическому ID")
        if kind!="PWR":
            require(alias>0 and alias not in aliases,f"Модули {r.number}: повтор/нуль диагностического ID");aliases.add(alias)
            require(p[MODN] not in module_numbers,f"Модули {r.number}: повтор номера непитающего модуля");module_numbers.add(p[MODN])
        if not ref:
            require(kind in ("CPU","DPM","ETH","BUS","PWR"),f"Модули {r.number}: нет шаблона для {kind}")
            continue
        src,_,rows=select(sheets,ref,"Сигналы-шэ",MODID+(CHANNEL,KIND,LINK,TEMPLATE,EXPORT,LUSON,LUSO))
        for i,tr in enumerate(rows):
            expected_signals.append((p,src,tr,i==0))
    require(expected_signals,"Модули: нет структурных строк сигналов")
    # Строка 4 — служебный результат генерации, за пределами физических ключей.
    service(sheets,mods,sig,"Сигналы-шэ",(TEMPLATE,EXPORT))
    service(sheets,sig,net,"Сети-шэ",(TEMPLATE,EXPORT))
    sig_rows=[];expected_networks=[];seen=set();previous={}
    for r,(p,src,tr,first) in compare_data(sig.data(),expected_signals,"Сигналы"):
        actual=inherited(sig,r,MODID,previous,first=first);previous=actual
        for m in MODID:
            want=substitute(sheets,tr,src,m,p)
            if first:equal(want,p[m],f"{src.name}, строка {tr.number}, {m} родителя")
            equal(actual[m],p[m],f"Сигналы {r.number} {m}")
            if want:equal(want,p[m],f"{src.name}, строка {tr.number}, {m} шаблона")
        fields=(CHANNEL,KIND,LINK,TEMPLATE,EXPORT,LUSON,LUSO)
        exp={m:substitute(sheets,tr,src,m,p) for m in fields}
        # Параметры, если присутствуют в обоих шаблонах.
        for m in ("%param1%","%param2%"):
            if m in src.markers and m in sig.markers:
                exp[m]=substitute(sheets,tr,src,m,p)
        for m,want in exp.items(): check_reference(sheets,sig,r,m,want)
        kind=z.extract_signal_kind_from_ods(exp[KIND])
        key=None
        if kind in ("DI","DO","AI","AO"):
            digits,error=z.parse_channel(exp[CHANNEL],kind)
            require(not error,f"Сигналы {r.number}: неизвестный канал")
            key=(z.normalize_file_key(p[CAB]),z.normalize_similar_letters(p[RACK]),p[SLOT],digits,kind)
            require(key not in seen,f"Сигналы {r.number}: дубль {key}");seen.add(key)
        elif exp[TEMPLATE]:
            require(p[TYPE]=="RS" and not exp[CHANNEL] and not kind,
                    f"Сигналы {r.number}: неоднозначный контейнер сети")
            nsrc,left,rr=select(sheets,exp[TEMPLATE],"Сети-шэ",NETID+(CHANNEL,KIND,LINK,EXPORT,TEMPLATE,LUSON,LUSO,"%numCI%","%diagNet%","%cell%"))
            for i,nr in enumerate(rr):
                expected_networks.append((p,nsrc,left,nr,i==0))
        else:
            require(kind=="DIAG",f"Сигналы {r.number}: неподдерживаемая служебная строка {kind!r}")
        sig_rows.append((r,key,kind))
    # Сети: ключ строится от проверенного контейнера, а не из цифр %mod%.
    net_rows=[];seen=set();previous={};ci=0;diag=None
    for r,(p,src,left,tr,first) in compare_data(net.data(),expected_networks,"Сети"):
        actual=inherited(net,r,NETID,previous,first=first);previous=actual
        for m in NETID:
            want=substitute(sheets,tr,src,m,p)
            if first:equal(want,p[m],f"{src.name} {tr.number} {m}")
            equal(actual[m],p[m],f"Сети {r.number} {m}")
            if want:equal(want,p[m],f"{src.name} {tr.number} {m}")
        for m in (CHANNEL,KIND,LINK,EXPORT,TEMPLATE):
            want=substitute(sheets,tr,src,m,p)
            check_reference(sheets,net,r,m,want)
        # В исследованном профиле заголовок ссылок Сети смещён/неполон:
        # определяем обе колонки по геометрии копирования (макрос GenerationTable).
        offset=net.col(CABN)-src.col(CABN)
        for m in (LUSON,LUSO):
            col=src.col(m)+offset
            equal(clean(r.text(col),f"Сети {r.number} {m}"),substitute(sheets,tr,src,m,p),f"Сети {r.number} {m}")
        kind=z.extract_signal_kind_from_ods(net.read(r,KIND))
        require(kind in ("RS","DIAGNET"),f"Сети {r.number}: неподдерживаемый тип {kind}")
        digits,error=z.parse_channel(net.read(r,CHANNEL),"RS")
        require(not error,f"Сети {r.number}: неизвестный порт")
        key=(z.normalize_file_key(p[CAB]),z.normalize_similar_letters(p[RACK]),p[SLOT],digits,"RS")
        require(key not in seen,f"Сети {r.number}: повтор порта {key}");seen.add(key)
        if first:
            # Поддерживаем подтверждённый счётчик контейнеров +1, старт из формулы.
            ci+=1
            f=attr(tr.cell(src.col("%numCI%")),"formula") or ""
            require(re.fullmatch(r'of:=IF\(ISNUMBER\(OFFSET\(\[\.[A-Z]+\d+\];-1;0\)\+1\)\s*;\s*OFFSET\(\[\.[A-Z]+\d+\];-1;0\)\s*\+1\s*;\s*1\)',f),
                    f"Сети {r.number}: неподдерживаемая формула numCI")
            equal(net.read(r,"%numCI%"),str(ci),f"Сети {r.number} numCI")
        elif net.read(r,"%numCI%"):
            equal(net.read(r,"%numCI%"),str(ci),f"Сети {r.number} numCI")
        f=attr(tr.cell(src.col("%diagNet%")),"formula") or ""
        if first:
            m=re.fullmatch(r'of:=IF\(ISNUMBER\(OFFSET\(\[\.[A-Z]+\d+\];-1;0\)\+0\)\s*;\s*OFFSET\(\[\.[A-Z]+\d+\];-1;0\)\+1\s*;\s*(\d+)\)',f)
            require(bool(m),f"Сети {r.number}: неподдерживаемая формула diagNet")
            diag=int(m[1]) if diag is None else diag+1
        else:
            require(re.fullmatch(r'of:=\[\.[A-Z]+\d+\]\+1',f),f"Сети {r.number}: неподдерживаемый счётчик порта")
            diag+=1
        equal(net.read(r,"%diagNet%"),str(diag),f"Сети {r.number} diagNet")
        cellref=net.read(r,"%cell%")
        target,c,n,_,_=parse_ref(sheets,cellref,"Сети",single=True)
        require(c==net.col("%caption%") and n==r.number,f"Сети {r.number}: неправильная ссылка на caption")
        net_rows.append((r,key,kind))
    return Gate(sig_rows,net_rows,{m:sig.col(m) for m in ("%XT%","%ID%","%caption%")},
                {m:net.col(m) for m in ("%XT%","%caption%")},
                sum(bool(name) for name in actual_modules.values()),len(actual_modules),len(rack_numbers),len(cabinets))
