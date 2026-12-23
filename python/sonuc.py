"""Rapor formüllerinin sonucunu dosyaya yazar.

openpyxl formülü yazar, sonucunu yazmaz: Excel açarken hesaplar (fullCalcOnLoad) ama Korumalı Görünüm, posta ve
dosya önizlemesi ya da dosyayı okuyan başka bir program Pano ve Gider Seçim Paneli'ni boş gösterir. Burada, raporun
kullandığı formül dili (aşağıdaki işlevler) gerçekten hesaplanır ve sonuç <v> olarak formülün yanına konur. Tahmin
yapılmaz: tanınmayan bir formül ve ona bağlı hücreler önceki gibi sonuçsuz kalır. Doğrulama: LibreOffice'in aynı dosyayı
yeniden hesaplaması (tools/sonuc_dogrula.py, CI) ve tests/test_sonuc.py.
"""

import re
import shutil
import zipfile
from html import escape, unescape
from pathlib import Path

from openpyxl.utils import column_index_from_string

_TOKEN = re.compile(
    r"""\s*(?:
    (?P<text>"(?:[^"]|"")*")
  | (?P<ref>(?:(?:'(?P<quoted>(?:[^']|'')+)'|(?P<bare>[^\W\d][\w.]*))!)?
      \$?(?P<c1>[A-Z]{1,3})\$?(?P<r1>\d+)(?::\$?(?P<c2>[A-Z]{1,3})\$?(?P<r2>\d+))?)(?![\w(])
  | (?P<number>\d+(?:\.\d+)?)
  | (?P<name>[A-Z]+)(?=\()
  | (?P<op><>|<=|>=|[-+*/=<>(),])
)""",
    re.X,
)


_OWN = re.compile(r"(?<![\w!$':])([A-Z]{1,3})(\d+)(?![\w(:])")
_TEXT = re.compile(r'("(?:[^"]|"")*")')


def _own_row(text, row):
    def swap(m):
        return m[1] + "0" if m[2] == row else m[0]

    if '"' not in text:
        return _OWN.sub(swap, text)
    return "".join(p if i % 2 else _OWN.sub(swap, p) for i, p in enumerate(_TEXT.split(text)))


class Unsupported(Exception):
    """Bu hücrenin sonucu hesaplanamadı (tanınmayan formül ya da hata değeri); hücre sonuçsuz bırakılır."""


def _number(value):
    if value is None or value == "":
        if value == "":
            raise Unsupported("metin aritmetiği")
        return 0.0
    if isinstance(value, str):
        raise Unsupported("metin aritmetiği")
    return float(value)


def _same(value):
    """Excel eşitliği: metinde büyük/küçük harf ayrımı yok."""
    return value.upper() if isinstance(value, str) else value


def _compare(op, a, b):
    if a is None:
        a = "" if isinstance(b, str) else 0
    if b is None:
        b = "" if isinstance(a, str) else 0
    a, b = _same(a), _same(b)
    if isinstance(a, str) != isinstance(b, str):
        if op in ("=", "<>"):
            return op == "<>"
        raise Unsupported("metin ile sayı karşılaştırması")
    return {"=": a == b, "<>": a != b, "<": a < b, ">": a > b, "<=": a <= b, ">=": a >= b}[op]


class Area:
    """Tek sütunlu ya da çok sütunlu hücre alanı; değerler ve eşitlik dizini bir kez kurulur."""

    def __init__(self, engine, sheet, c1, r1, c2, r2):
        self.values = [engine.value(sheet, r, c) for r in range(r1, r2 + 1) for c in range(c1, c2 + 1)]
        self._index = None
        self.found = {}

    def positions(self, value):
        if self._index is None:
            self._index = {}
            for i, v in enumerate(self.values):
                self._index.setdefault(_same(v), []).append(i)
        if value is None:
            value = 0
        # Excel'de boş hücre hem "" hem 0'a eşittir
        extra = self._index.get(None, []) if value in ("", 0) else []
        found = self._index.get(_same(value), [])
        return sorted(found + extra) if extra else found


class Engine:
    def __init__(self, book):
        self.sheets = {ws.title: ws._cells for ws in book.worksheets}
        self.done, self.areas, self.compiled = {}, {}, {}

    # --- hücre değeri
    def value(self, sheet, row, col):
        cell = self.sheets[sheet].get((row, col))
        if cell is None:
            return None
        v = cell.value
        if isinstance(v, str):
            return self.formula(sheet, row, col, v) if cell.data_type == "f" else v
        return v if v is None or isinstance(v, (bool, str)) else float(v) if hasattr(v, "__float__") else v

    def formula(self, sheet, row, col, text):
        key = (sheet, row, col)
        if key in self.done:
            found = self.done[key]
            if isinstance(found, Unsupported):
                raise found
            return found
        self.done[key] = Unsupported("döngü")
        try:
            # Kendi satırına bakan formüller ("=IF(ISNUMBER(C9),F9,0)") tek kalıba iner; on binlerce satır bir kez çözülür.
            pattern = _own_row(text, str(row))
            run = self.compiled.get((sheet, pattern))
            if run is None:
                run = self.compiled[sheet, pattern] = Parser(self, sheet, pattern).parse()
            result = run(row)
            if isinstance(result, Area):
                raise Unsupported("dizi sonucu")
            if isinstance(result, float) and result != result:
                raise Unsupported("sayı değil")
        except Unsupported as error:
            self.done[key] = error
            raise
        except (KeyError, ValueError, TypeError, ZeroDivisionError, RecursionError) as error:
            self.done[key] = Unsupported(str(error))
            raise self.done[key] from error
        self.done[key] = result
        return result

    def area(self, sheet, c1, r1, c2, r2):
        key = (sheet, c1, r1, c2, r2)
        if key not in self.areas:
            self.areas[key] = Area(self, *key)
        return self.areas[key]


class Parser:
    """Formülü satır numarası alan bir işleve çevirir. Satırı 0 olan başvuru "kendi satırı" demektir."""

    def __init__(self, engine, sheet, text):
        self.engine, self.sheet = engine, sheet
        self.tokens, at = [], 1
        while at < len(text):
            m = _TOKEN.match(text, at)
            if not m:
                raise Unsupported(text[at:])
            self.tokens.append(m)
            at = m.end()
        self.at = 0

    def op(self, *wanted):
        if self.at < len(self.tokens) and self.tokens[self.at]["op"] in wanted:
            self.at += 1
            return self.tokens[self.at - 1]["op"]
        return None

    def need(self, wanted):
        if not self.op(wanted):
            raise Unsupported(f"{wanted} bekleniyordu")

    def parse(self):
        run = self.comparison()
        if self.at != len(self.tokens):
            raise Unsupported("formül sonu")
        return run

    def comparison(self):
        left = self.sum()
        while op := self.op("=", "<>", "<=", ">=", "<", ">"):
            left = self.compare(op, left, self.sum())
        return left

    def compare(self, op, a, b):
        def run(row):
            return _compare(op, a(row), b(row))

        if op == "=":
            run.equality = (a, b)  # SUMPRODUCT içindeki --(alan=ölçüt)
        return run

    def sum(self):
        left = self.product()
        while op := self.op("+", "-"):
            right = self.product()
            left = (
                (lambda row, a=left, b=right: _number(a(row)) + _number(b(row)))
                if op == "+"
                else (lambda row, a=left, b=right: _number(a(row)) - _number(b(row)))
            )
        return left

    def product(self):
        left = self.unary()
        while op := self.op("*", "/"):
            right = self.unary()
            left = (
                (lambda row, a=left, b=right: _number(a(row)) * _number(b(row)))
                if op == "*"
                else (lambda row, a=left, b=right: _number(a(row)) / _number(b(row)))
            )
        return left

    def unary(self):
        if self.op("-"):
            inner = self.unary()

            def run(row):
                return -_number(inner(row))

            run.equality = getattr(inner, "equality", None)
            return run
        return self.atom()

    def atom(self):
        if self.op("("):
            inner = self.comparison()
            self.need(")")
            return inner
        if self.at >= len(self.tokens):
            raise Unsupported("eksik formül")
        m = self.tokens[self.at]
        self.at += 1
        if m["text"] is not None:
            text = m["text"][1:-1].replace('""', '"')
            return lambda row: text
        if m["number"] is not None:
            number = float(m["number"])
            return lambda row: number
        if m["ref"] is not None:
            return self.reference(m)
        if m["name"] is not None:
            self.need("(")
            args = []
            if not self.op(")"):
                args.append(self.comparison())
                while self.op(","):
                    args.append(self.comparison())
                self.need(")")
            function = FUNCTIONS.get(m["name"])
            if function is None:
                raise Unsupported(m["name"])
            return function(*args)
        raise Unsupported(m.group())

    def reference(self, m):
        sheet = (m["quoted"] or "").replace("''", "'") or m["bare"] or self.sheet
        engine, c1, r1 = self.engine, column_index_from_string(m["c1"]), int(m["r1"])
        if sheet not in engine.sheets:
            raise Unsupported(sheet)
        if m["c2"] is None:
            return lambda row: engine.value(sheet, r1 or row, c1)
        c2, r2 = column_index_from_string(m["c2"]), int(m["r2"])
        return lambda row: engine.area(sheet, c1, r1, c2, r2)


def _numbers(args, row):
    """SUM/COUNT: alandaki sayılar; metin ve mantıksal değer sayılmaz."""
    for arg in args:
        v = arg(row)
        for x in v.values if isinstance(v, Area) else (v,):
            if isinstance(x, (int, float)) and not isinstance(x, bool):
                yield x


def _found(area, criterion, search):
    """(sıralar, küme) ikilisi; aynı alan ve ölçüt binlerce formülde geçer, bir kez hesaplanır."""
    key = (search, type(criterion), criterion)
    if key not in area.found:
        rows = search(area, criterion)
        area.found[key] = (rows, frozenset(rows))
    return area.found[key]


def _common(found):
    """Bütün ölçütlere uyan sıralar, küçükten büyüğe. En dar ölçütten başlanır: süre alanın değil sonucun büyüklüğüne bağlı kalır."""
    first, *rest = sorted(found, key=lambda f: len(f[0]))
    return [i for i in first[0] if all(i in f[1] for f in rest)]


def _matches(area, criterion):
    """COUNTIF/SUMIFS ölçütüne uyan sıralar."""
    values = area.values
    if criterion == "=":
        return [i for i, v in enumerate(values) if v is None]
    if isinstance(criterion, str):
        m = re.fullmatch(r"(<>|<=|>=|=|<|>)(-?\d+(?:\.\d+)?)", criterion)
        if m:
            op, limit = m[1], float(m[2])
            return [
                i
                for i, v in enumerate(values)
                if isinstance(v, (int, float)) and not isinstance(v, bool) and _compare(op, v, limit)
            ]
        if re.match(r"[<>=]", criterion) or criterion == "" or re.fullmatch(r"[-+\d.,%\s]+", criterion):
            raise Unsupported("ölçüt " + criterion)
        if re.search(r"[*?~]", criterion):
            pattern = re.compile(
                "".join(
                    {"*": ".*", "?": "."}.get(p) or re.escape(p[1:] if p[0] == "~" and len(p) > 1 else p)
                    for p in re.findall(r"~[*?~]|.", _same(criterion), re.S)
                ),
                re.S,
            )
            return [i for i, v in enumerate(values) if isinstance(v, str) and pattern.fullmatch(_same(v))]
    if criterion is None or isinstance(criterion, bool):
        raise Unsupported("boş ölçüt")
    return [i for i in area.positions(criterion) if values[i] is not None]


def _filter(pairs, row):
    return _common([_found(area(row), criterion(row), _matches) for area, criterion in pairs])


def _sumproduct(*args):
    filters = [a.equality for a in args if getattr(a, "equality", None)]
    arrays = [a for a in args if not getattr(a, "equality", None)]

    def run(row):
        columns = [a(row) for a in arrays]
        if not columns or any(not isinstance(c, Area) for c in columns):
            raise Unsupported("SUMPRODUCT")
        chosen = _common([_found(area(row), criterion(row), Area.positions) for area, criterion in filters]) if filters else None
        # Satır sırasıyla toplanır: kayan nokta sonucu toplama sırasına bağlıdır.
        result = 0.0
        for i in range(len(columns[0].values)) if chosen is None else chosen:
            part = 1.0
            for c in columns:
                v = c.values[i]
                part *= v if isinstance(v, (int, float)) and not isinstance(v, bool) else 0.0
            result += part
        return result

    return run


def _ifs(*args):
    return list(zip(args[::2], args[1::2]))


def _sumifs(target, *criteria):
    pairs = _ifs(*criteria)

    def run(row):
        values = target(row).values
        return float(sum(v for i in _filter(pairs, row) if isinstance(v := values[i], (int, float))))

    return run


def _countifs(*criteria):
    pairs = _ifs(*criteria)
    return lambda row: float(len(_filter(pairs, row)))


def _text(value):
    if value is None:
        return ""
    if not isinstance(value, str):
        raise Unsupported("sayıdan metin")
    return value


FUNCTIONS = {
    "IF": lambda test, yes, no: lambda row: yes(row) if test(row) else no(row),
    "OR": lambda *args: lambda row: any([bool(a(row)) for a in args]),
    "AND": lambda *args: lambda row: all([bool(a(row)) for a in args]),
    "ISNUMBER": lambda a: lambda row: isinstance(v := a(row), (int, float)) and not isinstance(v, bool),
    "LEN": lambda a: lambda row: float(len(_text(a(row)))),
    "TRIM": lambda a: lambda row: re.sub(" +", " ", _text(a(row))).strip(" "),
    "LEFT": lambda a, n: lambda row: _text(a(row))[: int(n(row))],
    "SUM": lambda *args: lambda row: float(sum(_numbers(args, row))),
    "COUNT": lambda *args: lambda row: float(sum(1 for _ in _numbers(args, row))),
    "COUNTIF": _countifs,
    "COUNTIFS": _countifs,
    "SUMIFS": _sumifs,
    "SUMPRODUCT": _sumproduct,
}


def results(book):
    """{sayfa adı: {hücre adresi: sonuç}} ve sonucu hesaplanamayan hücrelerin listesi."""
    engine = Engine(book)
    found, skipped = {}, []
    for ws in book.worksheets:
        for (row, col), cell in ws._cells.items():
            if cell.data_type != "f" or not isinstance(cell.value, str):
                continue
            try:
                found.setdefault(ws.title, {})[cell.coordinate] = engine.formula(ws.title, row, col, cell.value)
            except Unsupported as error:
                skipped.append((ws.title, cell.coordinate, str(error)))
    return found, skipped


_CELL = re.compile(rb'<c r="([A-Z]+\d+)"([^>]*)><f>([^<]*)</f><v\s*/?>(?:</v>)?</c>')  # yalnız sonucu boş hücreler


def _xml(value):
    """(t niteliği, <v> içeriği)"""
    if value is None:
        return b"", b"0"  # boş hücreye bakan formül Excel'de 0 gösterir
    if isinstance(value, bool):
        return b' t="b"', b"1" if value else b"0"
    if isinstance(value, str):
        return b' t="str"', escape(value, quote=False).encode()
    return b"", repr(int(value) if value == int(value) and abs(value) < 1e15 else float(value)).encode()


def store(book, path):
    """Kaydedilmiş rapora formül sonuçlarını ekler; hesaplanamayan hücreye dokunmaz."""
    found, skipped = results(book)
    if not found:
        return skipped
    path = Path(path)
    temp = path.with_name(path.name + ".sonuc")
    try:
        with zipfile.ZipFile(path) as source, zipfile.ZipFile(temp, "w", zipfile.ZIP_DEFLATED) as target:
            links = {}
            for tag in re.findall(rb"<Relationship [^>]*>", source.read("xl/_rels/workbook.xml.rels")):
                part = re.search(rb' Target="([^"]+)"', tag)[1]
                links[re.search(rb' Id="([^"]+)"', tag)[1]] = part if part.startswith(b"/") else b"/xl/" + part
            parts = {}
            for tag in re.findall(rb"<sheet [^>]*>", source.read("xl/workbook.xml")):
                name = unescape(re.search(rb' name="([^"]*)"', tag)[1].decode())
                parts[links[re.search(rb' r:id="([^"]+)"', tag)[1]].decode().lstrip("/")] = name
            for item in source.infolist():
                values = found.get(parts.get(item.filename))
                data = source.read(item)
                if values:

                    def fill(m, values=values):
                        address = m[1].decode()
                        if address not in values:
                            return m[0]
                        kind, text = _xml(values[address])
                        style = re.sub(rb' t="[^"]*"', b"", m[2])
                        return b'<c r="%s"%s%s><f>%s</f><v>%s</v></c>' % (m[1], style, kind, m[3], text)

                    data = _CELL.sub(fill, data)
                target.writestr(item, data)
        shutil.move(str(temp), str(path))
    finally:
        temp.unlink(missing_ok=True)
    return skipped
