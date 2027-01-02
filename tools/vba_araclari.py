"""VBA kaynak araçları: vba_elle kopyalarını üretir ve VBA modüllerini statik olarak denetler.

Kullanım (depo kökünden):
    python tools/vba_araclari.py uret      # makro/vba (UTF-8) -> makro/vba_elle (Windows-1254, CRLF)
    python tools/vba_araclari.py kontrol   # kopyalar güncel mi + statik denetim (CI bu komutu çalıştırır)
    python tools/vba_araclari.py surum     # MAKRO_SURUM artırıldıktan sonra modül özetini kaydeder

Tek kaynak makro/vba klasörüdür; vba_elle elle düzenlenmez.
"""

import hashlib
import json
import re
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
SOURCE = ROOT / "makro" / "vba"
TARGET = ROOT / "makro" / "vba_elle"
INSTALLER = ROOT / "makro" / "Kurulum.vbs"
VERSION_FILE = ROOT / "makro" / "vba_surum.json"
VERSION_CONST = re.compile(r'^Public Const MAKRO_SURUM As String = "(\d+)\.(\d+)\.(\d+)"', re.MULTILINE)

# VBA'da prosedür/değişken adı olamayan deyimler (ör. eski "Sub Put" derleme hatası).
RESERVED = {
    "put", "get", "open", "close", "print", "input", "line", "seek", "lock", "unlock", "write", "name",
    "kill", "reset", "width", "let", "set", "dim", "redim", "call", "goto", "gosub", "return", "resume",
    "stop", "end", "exit", "with", "select", "case", "loop", "next", "wend", "erase", "error", "event",
    "friend", "implements", "new", "nothing", "type", "enum", "property", "date", "mid", "load", "unload",
    "local",
}
# Değişken adı olarak kullanılınca derlemeyi durduran sözcükler (Excel'de "local" ile yaşandı).
RESERVED_VARIABLES = {
    "local", "dim", "set", "let", "call", "goto", "gosub", "return", "exit", "end", "next", "loop", "wend",
    "with", "select", "case", "new", "nothing", "type", "enum", "property", "option", "public", "private",
    "global", "static", "const", "redim", "erase", "resume", "stop",
}
VARIABLE = re.compile(r"(?:^|,)\s*(?:ByVal\s+|ByRef\s+|Optional\s+|ParamArray\s+)?(\w+)(?:\(\))?\s+As\b", re.IGNORECASE)
# Satır başında "Ad:" VBA'da etiket sayılır; "Prosedur: Diger" yazılınca ilk çağrı hiç çalışmaz.
LABEL_LINE = re.compile(r"^\s*(\w+):(?!=)")
# Grafik ekseni ve etiketi biçimi yerel ayraçla okunur: "#,##0" Türkçe bölge ayarında 450000000,0 görünür (22 Aralık 2026).
AXIS_LITERAL = re.compile(r'(?:TickLabels|DataLabels?)\.NumberFormat\s*=\s*"[^"]*,')
DECLARATION = re.compile(
    r"^\s*(?:Public\s+|Private\s+|Friend\s+)?(?:Static\s+)?(Sub|Function|Property\s+(?:Get|Let|Set))\s+(\w+)",
    re.IGNORECASE,
)


def encoded(text):
    return text.replace("\r\n", "\n").replace("\n", "\r\n").encode("cp1254")


def lint(path, text, procedures=frozenset()):
    problems = []
    lines = text.splitlines()
    if not lines or lines[0] != f'Attribute VB_Name = "{path.stem}"':
        problems.append(f"{path.name}: ilk satır Attribute VB_Name = \"{path.stem}\" olmalı")
    if "Option Explicit" not in lines[:3]:
        problems.append(f"{path.name}: Option Explicit eksik")
    for number, line in enumerate(lines, 1):
        match = DECLARATION.match(line)
        if match and match.group(2).lower() in RESERVED:
            problems.append(f"{path.name}:{number}: '{match.group(2)}' VBA'da ayrılmış sözcük; prosedür adı olamaz")
        code = line.split("'", 1)[0]
        stripped = code.strip()
        if re.match(r"(?i)(dim|private|public|static|const)\s", stripped) or match:
            names = VARIABLE.findall(stripped.split("(", 1)[1] if match and "(" in stripped else re.sub(r"(?i)^(dim|private|public|static|const)\s+", "", stripped))
            for name in names:
                if name.lower() in RESERVED_VARIABLES:
                    problems.append(f"{path.name}:{number}: '{name}' değişken adı olamaz (derleme hatası)")
        if AXIS_LITERAL.search(line):
            problems.append(f"{path.name}:{number}: grafik biçiminde sabit binlik ayraç Türkçe Excel'de ondalık okunur; AxisFmt() kullanın")
        label = LABEL_LINE.match(code)
        if label and label.group(1).lower() in procedures:
            problems.append(
                f"{path.name}:{number}: '{label.group(1)}:' etiket sanılır, çağrı atlanır; 'Call {label.group(1)}:' yazın"
            )
        try:
            line.encode("cp1254")
        except UnicodeEncodeError as error:
            problems.append(
                f"{path.name}:{number}: Windows-1254'te olmayan karakter {line[error.start]!r}; ChrW() kullanın"
            )
    return problems


def procedure_names():
    names = set()
    for path in modules():
        for line in path.read_text(encoding="utf-8").splitlines():
            match = DECLARATION.match(line)
            if match:
                names.add(match.group(2).lower())
    return frozenset(names)


def project_checks():
    """Modüller arası denetim: aynı adlı genel prosedür (derleme belirsizliği) ve düğmelerin çağırdığı makrolar."""
    problems, public, everything = [], {}, set()
    texts = {path.name: path.read_text(encoding="utf-8") for path in modules()}
    for name, text in texts.items():
        for line in text.splitlines():
            match = DECLARATION.match(line)
            if not match:
                continue
            everything.add(match.group(2).lower())
            if not line.lstrip().lower().startswith("private"):
                key = match.group(2).lower()
                if key in public and public[key] != name:
                    problems.append(f"{match.group(2)}: hem {public[key]} hem {name} içinde genel prosedür")
                public.setdefault(key, name)
    actions = set()
    for text in texts.values():
        actions |= set(re.findall(r'AddWorkButton\s+\w+,\s*"[^"]*",\s*"(\w+)"', text))
        for group in re.findall(r"actions\s*=\s*Array\(([^)]*)\)", text):
            actions |= set(re.findall(r'"(\w+)"', group))
    for action in sorted(actions):
        if action.lower() not in public:
            problems.append(f"Düğme makrosu bulunamadı veya Private: {action}")
    # İngilizce arayüz: düğme yazısı ve ileti kutusu metni T() ile çevrilmeli. Windows denemesinde (7 Aralık 2026)
    # düğme yazıları bu yüzden Türkçe kalmıştı. İki dilli sabit yazılar (English / Türkçe) bilerek muaf.
    for name, text in texts.items():
        if name.startswith("MakroDil"):
            continue
        for number, line in enumerate(text.splitlines(), 1):
            code = line.split("'", 1)[0] if not line.lstrip().startswith("'") else ""
            caption = re.search(r"\.Caption\s*=\s*(.+)", code)
            if caption and not caption.group(1).lstrip().startswith("T(") and "English / Türkçe" not in caption.group(1):
                problems.append(f"{name}:{number}: düğme yazısı T() ile çevrilmiyor: {line.strip()}")
            msg = re.search(r"\bMsgBox\s*\(?\s*\"", code)
            if msg:
                problems.append(f"{name}:{number}: MsgBox sabit metni T() ile çevrilmiyor: {line.strip()}")
    problems += status_template_checks(texts)
    problems += parity_checks(texts)
    problems += button_place_checks(texts)
    return problems


def parity_checks(texts):
    """Gerçek Excel'de bulunan iki sessiz fark (23 Aralık 2026): çevrilen "January 2026" metni tarihe dönüyordu;
    makro, bilgi satırlarını da uyarı sayıp 96 yazıyordu (Python ve Power Query aynı veride 0)."""
    problems = []
    for name, text in texts.items():
        for number, line in enumerate(text.splitlines(), 1):
            if name.startswith("MakroDil") and re.search(r"\.Value2 = yeni\b", line):
                problems.append(f"{name}:{number}: çevrilen metin MetinOlarak() ile yazılmalı; Excel ay adını tarihe çevirir")
            if "Warnings.Count" in line.split("'", 1)[0]:
                problems.append(f"{name}:{number}: uyarı sayısı UyariSayisi() ile alınmalı; Warnings.Count bilgi satırlarını da sayar")
    return problems


def _concat_parts(expr):
    """VBA birleştirme ifadesini (a & "b" & c) üst düzey parçalara ayırır: ("lit", metin) ya da ("expr", kod)."""
    parts, buf, in_str, depth, i = [], "", False, 0, 0
    while i < len(expr):
        ch = expr[i]
        if in_str:
            if ch == '"' and expr[i + 1:i + 2] == '"':
                buf += '"'; i += 2; continue
            if ch == '"':
                in_str = False; parts.append(("lit", buf)); buf = ""
            else:
                buf += ch
        elif ch == '"':
            if buf.strip():
                parts.append(("expr", buf.strip()))
            buf, in_str = "", True
        elif ch in "(":
            depth += 1; buf += ch
        elif ch == ")":
            depth -= 1; buf += ch
        elif ch == "&" and depth == 0:
            if buf.strip():
                parts.append(("expr", buf.strip()))
            buf = ""
        else:
            buf += ch
        i += 1
    if buf.strip():
        parts.append(("expr", buf.strip()))
    return parts


def status_template_checks(texts):
    """Panel durum iletisi sayılarla birleştirilerek yazılıyorsa (PanelDurum "Tamamlandı. " & n & " dosya; " ...)
    T() ancak sözlükte {n}'li şablon varsa çevirir. Windows denemesinde (7 Aralık 2026) "Tamamlandı. 5 dosya; 96 uyarı."
    bu yüzden İngilizce arayüzde Türkçe kaldı. "a: b" biçimi (a sözlükte) ayrıca çevrildiği için muaf."""
    entries, _ = dictionary_entries()
    problems = []
    for name, text in texts.items():
        if name.startswith("MakroDil"):
            continue
        for number, line in enumerate(text.splitlines(), 1):
            code = line.split("'", 1)[0] if not line.lstrip().startswith("'") else ""
            call = re.match(r"\s*PanelDurum\s+(.+)$", code)
            if not call:
                continue
            parts = _concat_parts(call.group(1))
            if not any(kind == "expr" for kind, _ in parts) or not any(kind == "lit" for kind, _ in parts):
                continue
            if parts[0][0] == "lit" and parts[0][1].rstrip().endswith(":"):
                continue
            template = "".join(value if kind == "lit" else "{n}" for kind, value in parts)
            if template not in entries:
                problems.append(f"{name}:{number}: durum iletisinin şablonu sözlükte yok ({template!r}): {line.strip()}")
    return problems


_AYLAR = "Ocak|Şubat|Mart|Nisan|Mayıs|Haziran|Temmuz|Ağustos|Eylül|Ekim|Kasım|Aralık|Oca|Şub|Mar|Nis|May|Haz|Tem|Ağu|Eyl|Eki|Kas|Ara"
_ING = "January|February|March|April|May|June|July|August|September|October|November|December|Jan|Feb|Mar|Apr|Jun|Jul|Aug|Sep|Oct|Nov|Dec"
_DESEN = re.compile(
    r"((?:%s|%s)(?:, (?:%s|%s))*)|(\d{4}-\d{2}(?:-\d{2})?|[-+]?\d(?:[\d.,]*\d)?)" % (_AYLAR, _ING, _AYLAR, _ING)
)
_TURKCE = set("çğıöşüÇĞİÖŞÜ")


def _sablon(s, d):
    """MakroDil.Sablon: sayılar {n}, ay ve ay listeleri {m} olur; şablon sözlükteyse değerler geri yazılır."""
    found = list(_DESEN.finditer(s))
    if not found:
        return ""
    key, last, months, numbers = "", 0, [], []
    for m in found:
        key += s[last:m.start()]
        if m.group(1):
            months.append(", ".join(d.get(p, p) for p in m.group(1).split(", ")))
            key += "{m}"
        else:
            numbers.append(m.group(0))
            key += "{n}"
        last = m.end()
    key += s[last:]
    if key not in d:
        return ""
    out = d[key]
    for value in months:
        out = out.replace("{m}", value, 1)
    for value in numbers:
        out = out.replace("{n}", value, 1)
    return out


def cevir(s, d, depth=0, back=False, panel=False):
    """makro/vba/MakroDil.bas › Cevir'in birebir Python karşılığı (ileri yön). Kontrol ve testler kullanır;
    VBA tarafı değişince burası da aynı sırayla değişmeli."""
    if not s.strip() or depth > 4:
        return s
    if s in d:
        return d[s]
    if "\n" in s:
        return "\n".join(cevir(p, d, depth + 1, back, panel) for p in s.replace("\r", "").split("\n"))
    found = _sablon(s, d)
    if found:
        return found
    if not back and not panel and len(s) > 8 and s.endswith(" toplamı"):
        return cevir(s[:-8], d, depth + 1) + " total"
    if back and not panel and len(s) > 6 and s.endswith(" total"):
        return cevir(s[:-6], d, depth + 1, True) + " toplamı"
    prefix, suffix = "Ayardaki konum bu sayfada tutmadı; konum otomatik bulundu (", "Kaynak düzeni değiştiyse Ayarlar'ı güncelleyin veya konum satırlarını silin."
    if not back and s.startswith(prefix):
        return d[prefix] + s[len(prefix):].replace(suffix, d[suffix])
    p = s.find(": ")
    if p > 0 and s[:p] in d:
        return d[s[:p]] + ": " + cevir(s[p + 2:], d, depth + 1, back, panel)
    if s[-1:] in ".:":
        inner = cevir(s[:-1], d, depth + 1, back, panel)
        if inner != s[:-1]:
            return inner + s[-1]
    for sep in (" · ", " | ", " / "):
        if sep in s:
            return sep.join(cevir(p, d, depth + 1, back, panel) for p in s.split(sep))
    if ". " in s:
        parts = s.split(". ")
        parts = [cevir(p + ".", d, depth + 1, back, panel) for p in parts[:-1]] + [cevir(parts[-1], d, depth + 1, back, panel)]
        out = parts[0]
        for part in parts[1:]:
            out += (" " if out.endswith(".") else ". ") + part
        return out
    if p > 0:
        return cevir(s[:p], d, depth + 1, back, panel) + ": " + cevir(s[p + 2:], d, depth + 1, back, panel)
    return s


# Bilerek Türkçe kalan ya da veri taşıyan iletiler: modül:ileti başı -> neden.
FAIL_ALLOW = {
    ("MakroAciklama", "Mükerrer gider kodu "): "dosya adı ve sayfa konumu veridir",
    ("MakroAciklama", "Bölüm başlığı boş: "): "dosya adı ve hücre adresi veridir",
    ("MakroPanel", " tam sayı olmalı."): "etiketler (Kapanış yılı, ayı, Rapor yılı) tam cümle olarak sözlükte",
    ("MakroPanel", " sınır dışında."): "etiketler tam cümle olarak sözlükte",
    ("MakroVeri", "Rapor|karsilastirma_butcesi: "): "yazılacak değerler Türkçe anahtar kelimedir",
}


def fail_message_checks(texts):
    """İngilizce modda Fail iletileri çevrilebiliyor mu? İletiyi, koddaki T("…: " & errText) sarmalayıcılarıyla
    birlikte cevir() ile çevirir; Türkçe harf kalırsa bildirir. Değişken parçalar örnek sayı (7) olur.
    Windows denemesinde (7 Aralık 2026) 148 iletinin 78'i İngilizce arayüzde Türkçe kalıyordu."""
    entries, _ = dictionary_entries()

    def sample(parts, message=None):
        out = ""
        for kind, value in parts:
            if kind == "lit":
                out += value
            elif value in ("vbCrLf", "vbLf", "vbNewLine"):
                out += "\n"
            elif message is not None and value in ("errText", "Err.Description"):
                out += message
            else:
                out += "7"
        return out

    messages, wrappers = [], {"{MSG}"}
    for name, text in texts.items():
        if name.startswith("MakroDil"):
            continue
        for number, line in enumerate(text.splitlines(), 1):
            code = line.split("'", 1)[0] if not line.lstrip().startswith("'") else ""
            call = re.search(r"\bFail\s+(.+)$", code)
            if call and '"' in call.group(1):
                parts = _concat_parts(call.group(1))
                literal = "".join(v for k, v in parts if k == "lit")
                if not any(name == m and key in literal for (m, key) in FAIL_ALLOW):
                    messages.append((f"{name}:{number}", sample(parts), line.strip()))
            for wrap in re.finditer(r'T\(("[^)]*?(?:errText|Err\.Description)[^)]*)\)', code):
                wrappers.add(sample(_concat_parts(wrap.group(1)), "{MSG}"))
    problems = []
    for where, message, line in messages:
        for wrapper in sorted(wrappers):
            out = cevir(wrapper.replace("{MSG}", message), entries)
            if set(out) & _TURKCE:
                problems.append(f"{where}: hata iletisi İngilizce modda Türkçe kalıyor ({out[:90]!r}): {line}")
                break
    return problems


# Panel sayfalarına yazılan metinlerin çevrilmeyen (veri ya da iki dilde aynı) olanları.
SCREEN_ALLOW = {"TL", "BM", ""}
SCREEN_MODULES = ("MakroMerkez", "MakroAyarlar", "MakroPanel", "MakroYorum", "MakroKonum", "MakroVeri", "MakroHesap")


def _arguments(text):
    """Üst düzey virgüllerle ayrılmış VBA bağımsız değişkenleri."""
    out, buf, depth, quoted = [], "", 0, False
    for ch in text:
        if ch == '"':
            quoted = not quoted
        if not quoted and ch in "()":
            depth += 1 if ch == "(" else -1
            if depth < 0:
                break
        if ch == "," and depth == 0 and not quoted:
            out.append(buf)
            buf = ""
        else:
            buf += ch
    return out + [buf]


def screen_texts(texts):
    """Panel sayfalarına ve uyarılara yazılan metinler: RowValues dizileri, .Value2 = "…", Warn iletileri. Değişken yerine 7."""
    found = []
    for name in SCREEN_MODULES:
        for number, line in enumerate(texts[name].splitlines(), 1):
            code = line if not line.lstrip().startswith("'") else ""
            expressions = []
            for m in re.finditer(r"RowValues \w+, [\w +]+, Array\(", code):
                expressions += _arguments(code[m.end():])
            for m in re.finditer(r'(?:\.Value2 =|Warn [^,]*,[^,]*,|\bstate =|changedText =)\s*(.+)', code):
                before = code[:m.start()]
                if m[0].startswith(".Value2") and re.search(r"\b(?:If|And|Or|While)\b(?!.*\bThen\b)", before):
                    continue  # karşılaştırma, yazma değil
                expressions.append(re.split(r'(?<=[")])\s*(?::(?!=)| Else )(?=(?:[^"]*"[^"]*")*[^"]*$)', m[1])[0])
            for e in expressions:
                e = e.strip()
                inner = re.fullmatch(r"(?:T|IIf)\((.*)\)", e)
                parts = _arguments(inner[1]) if inner and e.startswith("IIf") else [inner[1] if inner else e]
                for part in parts:
                    part = re.sub(r"ChrW\((\d+)\)", lambda m: '"' + chr(int(m[1])) + '"', part)
                    if re.search(r'Opt\(|Format\$\(|\("file"\)|\.xlsx"|^"maliyet"', part.strip()):
                        continue  # ayar değeri, zaman ya da dosya adı
                    if " Or Changed(" in part:
                        continue  # koşul
                    part = part.replace('CStr(IIf(IsNull(row(6)), "Eksik", row(6)))', "fark")
                    pieces = _concat_parts(part.strip())
                    if not any(kind == "lit" and re.search(r"[^\W\d_]{2}", v) for kind, v in pieces) or re.search(r'[<>=]\s*"', part):
                        continue
                    if any(kind == "expr" and "(" in v and '"' in v for kind, v in pieces) and len(pieces) == 1:
                        continue
                    found.append((f"{name}:{number}", "".join(v if kind == "lit" else "\n" if v in ("vbLf", "vbCrLf") else "7" for kind, v in pieces)))
    return found


def template_text_checks():
    """Kontrol_Sablonu.xlsx'teki sabit etiketlerin İngilizcesi de sözlükte olmalı (panel sayfaları bu dosyadan gelir)."""
    sys.path.insert(0, str(ROOT / "python"))
    from bootstrap import dependencies

    dependencies()
    from openpyxl import load_workbook

    entries, _ = dictionary_entries()
    problems = []
    for ws in load_workbook(ROOT / "makro" / "Kontrol_Sablonu.xlsx").worksheets:
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and not re.search(r"\.xlsx$|^[.]$|^maliyet$", c.value):
                    english = cevir(c.value, entries)
                    if english == c.value or set(english) & _TURKCE:
                        problems.append(f"Kontrol_Sablonu.xlsx {ws.title}!{c.coordinate}: İngilizcesi yok: {c.value!r} → {english!r}")
    return problems


def screen_text_checks(texts):
    """Panel sayfaları dil düğmesiyle çevrilir: her metnin İngilizcesi sözlükte olmalı ve Türkçesine geri dönmeli."""
    entries, _ = dictionary_entries()
    back = {}
    for tr, en in entries.items():
        back.setdefault(en, tr)
    problems = []
    for where, text in screen_texts(texts):
        english = cevir(text, entries, panel=True)
        if text in SCREEN_ALLOW:
            continue
        if english == text or set(english) & _TURKCE:
            problems.append(f"{where}: panel metninin İngilizcesi yok: {text!r} → {english!r}")
        elif cevir(cevir(english, back, back=True, panel=True), entries, panel=True) != english:
            problems.append(f"{where}: İngilizcesinden Türkçeye dönmüyor: {text!r} → {english!r} → {cevir(english, back, back=True)!r}")
    return problems


def modules():
    return sorted(SOURCE.glob("*.bas"))


DICTIONARY_TSV = ROOT / "makro" / "dil" / "arayuz_en.tsv"
DICTIONARY_MODULE = SOURCE / "MakroDilSozluk.bas"


def vba_literal(text):
    """VBA dize ifadesi: Windows-1254'te olmayan karakterler (−, ≥, →) ChrW ile yazılır."""
    parts, run = [], ""
    for ch in text:
        try:
            ch.encode("cp1254")
            run += '""' if ch == '"' else ch
        except UnicodeEncodeError:
            if run:
                parts.append(f'"{run}"')
                run = ""
            parts.append(f"ChrW({ord(ch)})")
    if run or not parts:
        parts.append(f'"{run}"')
    return " & ".join(parts)


def dictionary_entries():
    """İngilizce sözlük: Python rapor etiketleri (python/rapor_dili.py) + makro iletileri (makro/dil/arayuz_en.tsv)."""
    sys.path.insert(0, str(ROOT / "python"))
    import rapor_dili

    entries = dict(rapor_dili.MONTHS)
    entries.update(rapor_dili.LABELS)
    for line in DICTIONARY_TSV.read_text(encoding="utf-8").splitlines():
        if not line.strip() or line.startswith("#"):
            continue
        tr, en = line.split("\t")
        entries[tr] = en
    return entries, {**rapor_dili.SHEETS, **PANEL_SHEETS}


# Makronun kendi sayfaları (gizli kayıt sayfaları hariç): dil düğmesi adlarını da çevirir.
PANEL_SHEETS = {
    "Kontrol Paneli": "Control Panel", "Kaynak Önizleme": "Source Preview", "Test Sonuçları": "Test Results",
    "Çalışma Merkezi": "Work Center", "Kayıtlı Görünümler": "Saved Views", "Çalıştırma Geçmişi": "Run History",
    "Eşleştirme Kaydı": "Mapping Record", "Eşleştirme İncelemesi": "Mapping Review", "Hesap İzleme": "Calculation Trace",
    "Tablo Düzeni": "Table Layout", "Kaynak Değişiklikleri": "Source Changes", "Yorum İnceleme": "Comment Review",
}


def settings_entries():
    """Ayar dosyası ve kaynakların İngilizce adları (python/ayar_dili.py): anahtar "tur|K(İngilizce)" → Türkçesi."""
    sys.path.insert(0, str(ROOT / "python"))
    import ayar_dili

    out = {}
    for kind, table in (("sayfa", ayar_dili.SHEETS), ("alan", ayar_dili.AREAS), ("kod", ayar_dili.CODES), ("secenek", ayar_dili.VALUES)):
        out.update({f"{kind}|{k_key(en)}": tr for tr, en in table.items()})
    out.update({f"etiket|{k_key(en)}": k_key(tr) for en, tr in ayar_dili.LABELS.items()})
    back = {tr: en for table in (ayar_dili.AREAS, ayar_dili.CODES) for tr, en in table.items()}
    return out, back


def k_key(text):
    """MakroOrtak.K: Türkçe harfler sadeleşir, küçük harf."""
    text = text.strip().replace("İ", "i").replace("I", "ı").lower()
    return text.translate(str.maketrans("ışğüöç", "isguoc"))


def dictionary_module():
    entries, sheets = dictionary_entries()
    items = list(entries.items())
    lines = [
        'Attribute VB_Name = "MakroDilSozluk"',
        "Option Explicit",
        "",
        "' ÜRETİLDİ, elle düzenlemeyin: python tools/vba_araclari.py uret",
        "' Kaynak: makro/dil/arayuz_en.tsv (iletiler) ve python/rapor_dili.py (rapor etiketleri, sayfa adları).",
        "' Bir yordamda en çok 80 girdi: VBA'da yordam boyutu sınırlıdır.",
        "",
        "Public Sub SozlukDoldur(ByVal d As Object, ByVal sayfalar As Object)",
    ]
    chunks = [items[i:i + 80] for i in range(0, len(items), 80)]
    lines += [f"    Parca{n + 1} d" for n in range(len(chunks))]
    for tr, en in sheets.items():
        lines.append(f"    sayfalar({vba_literal(tr)}) = {vba_literal(en)}")
    lines.append("End Sub")
    for n, chunk in enumerate(chunks):
        lines += ["", f"Private Sub Parca{n + 1}(ByVal d As Object)"]
        lines += [f"    d({vba_literal(tr)}) = {vba_literal(en)}" for tr, en in chunk]
        lines.append("End Sub")
    settings, back = settings_entries()
    lines += ["", "' İngilizce ayar dosyası ve kaynak başlıkları (python/ayar_dili.py): MakroDil.AyarTr, Etiket, AyarYaz.",
              "Public Sub AyarSozlugu(ByVal d As Object, ByVal geri As Object)"]
    lines += [f"    d({vba_literal(k)}) = {vba_literal(v)}" for k, v in settings.items()]
    lines += [f"    geri({vba_literal(k)}) = {vba_literal(v)}" for k, v in back.items()]
    lines.append("End Sub")
    return "\n".join(lines) + "\n"


def package_version(texts=None):
    """MakroOrtak'taki MAKRO_SURUM (ör. (5, 9, 1)); yoksa None."""
    text = texts["MakroOrtak"] if texts else (SOURCE / "MakroOrtak.bas").read_text(encoding="utf-8")
    m = VERSION_CONST.search(text)
    return tuple(int(x) for x in m.groups()) if m else None


def modules_digest(texts=None):
    """Modüllerin özeti; sürüm satırı dışarıda tutulur (yalnız sürümü artırmak özeti değiştirmez)."""
    texts = texts or {p.stem: p.read_text(encoding="utf-8") for p in modules()}
    h = hashlib.sha256()
    for name in sorted(texts):
        body = VERSION_CONST.sub("", texts[name].replace("\r\n", "\n"))
        h.update(name.encode() + b"\0" + body.encode("utf-8") + b"\0")
    return h.hexdigest()


def button_place_checks(texts):
    """Sayfa düğmesi soldan sıraya konur (sira 0-3). Sütuna bağlı düğme, sütunlar genişleyince 1366 piksellik ekranın dışında
    kalıyordu (gerçek Excel denemesi, 2 Ocak 2027). MakroYorum düğmelerini ekledikten sonra kendisi dizer."""
    problems = []
    for name, text in texts.items():
        for number, line in enumerate(text.splitlines(), 1):
            call = re.match(r'\s*AddWorkButton\s+\w+,\s*"[^"]*",\s*"(\w+)",\s*"([A-Z]+)\d+"(?:,\s*(\d+))?\s*$', line)
            if not call:
                if re.match(r"\s*AddWorkButton\b", line):
                    problems.append(f"{name}:{number}: düğmenin yeri okunamıyor: {line.strip()}")
                continue
            action, column, order = call.groups()
            if order is not None and int(order) > 3:
                problems.append(f"{name}:{number}: {action} ekranın dışında (sıra {order}; en çok 3)")
            if order is None and f'"{action}"' not in re.sub(r"(?m)^\s*AddWorkButton.*$", "", text) and f'"MC_{action}"' not in text:
                problems.append(f"{name}:{number}: {action} {column} sütununa bağlı; sira (0-3) verin")
    return problems


def version_checks(texts=None, record=None):
    """Modül değiştiyse MAKRO_SURUM da artmış olmalı; yoksa Kurulum.vbs eski/yeni paketi ayırt edemez."""
    version = package_version(texts)
    if version is None:
        return ["MakroOrtak.bas: Public Const MAKRO_SURUM As String = \"x.y.z\" satırı yok (Kurulum.vbs sürüm karşılaştırması bunu okur)"]
    if record is None:
        try:
            record = json.loads(VERSION_FILE.read_text(encoding="utf-8"))
        except FileNotFoundError:
            return ["makro/vba_surum.json yok: python tools/vba_araclari.py surum"]
    kayitli = tuple(int(x) for x in record["surum"].split("."))
    if version < kayitli:
        return [f"MAKRO_SURUM {'.'.join(map(str, version))} kayıtlı sürümden ({record['surum']}) küçük"]
    if modules_digest(texts) != record["ozet"]:
        if version == kayitli:
            return [f"makro/vba modülleri değişti ama MAKRO_SURUM hâlâ {record['surum']}: MakroOrtak.bas'ta artırın, "
                    "sonra python tools/vba_araclari.py surum"]
        return ["MAKRO_SURUM artırıldı ama özet kaydedilmedi: python tools/vba_araclari.py surum"]
    if version != kayitli:
        return ["MAKRO_SURUM değişti ama makro/vba_surum.json eski: python tools/vba_araclari.py surum"]
    return []


def record_version():
    version = package_version()
    if version is None:
        sys.exit("MakroOrtak.bas'ta MAKRO_SURUM yok")
    try:
        old = json.loads(VERSION_FILE.read_text(encoding="utf-8"))
    except FileNotFoundError:
        old = None
    digest = modules_digest()
    if old and old["ozet"] != digest and tuple(int(x) for x in old["surum"].split(".")) >= version:
        sys.exit(f"Modüller değişti; önce MakroOrtak.bas'ta MAKRO_SURUM'u {old['surum']} değerinden büyük yapın.")
    VERSION_FILE.write_text(json.dumps({"surum": ".".join(map(str, version)), "ozet": digest}, indent=2) + "\n",
                            encoding="utf-8")
    print(f"Sürüm {'.'.join(map(str, version))} kaydedildi.")


def generate():
    DICTIONARY_MODULE.write_text(dictionary_module(), encoding="utf-8")
    TARGET.mkdir(exist_ok=True)
    for path in modules():
        (TARGET / path.name).write_bytes(encoded(path.read_text(encoding="utf-8")))
    for stale in set(p.name for p in TARGET.glob("*.bas")) - set(p.name for p in modules()):
        (TARGET / stale).unlink()
    print(f"{len(modules())} modül vba_elle klasörüne yazıldı.")


def check():
    problems = []
    names = {p.stem for p in modules()}
    procedures = procedure_names()
    for path in modules():
        text = path.read_text(encoding="utf-8")
        problems += lint(path, text, procedures)
        copy = TARGET / path.name
        try:
            if copy.read_bytes() != encoded(text):
                problems.append(f"vba_elle/{path.name} güncel değil: python tools/vba_araclari.py uret")
        except FileNotFoundError:
            problems.append(f"vba_elle/{path.name} yok: python tools/vba_araclari.py uret")
        except UnicodeEncodeError:
            pass  # lint zaten bildirdi
    if not DICTIONARY_MODULE.exists() or DICTIONARY_MODULE.read_text(encoding="utf-8") != dictionary_module():
        problems.append("makro/vba/MakroDilSozluk.bas güncel değil: python tools/vba_araclari.py uret")
    problems += project_checks()
    problems += fail_message_checks({p.stem: p.read_text(encoding="utf-8") for p in modules()})
    problems += screen_text_checks({p.stem: p.read_text(encoding="utf-8") for p in modules()})
    problems += template_text_checks()
    problems += version_checks()
    installer = INSTALLER.read_text(encoding="utf-8")
    if "MAKRO_SURUM" not in installer or "SurumOku" not in installer:
        problems.append("Kurulum.vbs sürüm karşılaştırması (SurumOku, MAKRO_SURUM) kaldırılmış")
    extra = {p.stem for p in TARGET.glob("*.bas")} - names
    problems += [f"vba_elle/{n}.bas kaynakta yok" for n in sorted(extra)]
    listed = set(re.findall(r'"(Makro\w+)"', INSTALLER.read_text(encoding="utf-8")))
    if listed != names:
        problems.append(f"Kurulum.vbs modül listesi farklı: eksik {sorted(names - listed)}, fazla {sorted(listed - names)}")
    for problem in problems:
        print("HATA:", problem)
    print(f"{len(modules())} modül denetlendi; {len(problems)} sorun.")
    return 1 if problems else 0


if __name__ == "__main__":
    command = sys.argv[1] if len(sys.argv) > 1 else "kontrol"
    if command == "uret":
        generate()
    elif command == "surum":
        record_version()
    elif command == "kontrol":
        sys.exit(check())
    else:
        sys.exit(__doc__)
