"""VBA kaynak araçları: vba_elle kopyalarını üretir ve VBA modüllerini statik olarak denetler.

Kullanım (depo kökünden):
    python tools/vba_araclari.py uret      # makro/vba (UTF-8) -> makro/vba_elle (Windows-1254, CRLF)
    python tools/vba_araclari.py kontrol   # kopyalar güncel mi + statik denetim (CI bu komutu çalıştırır)

Tek kaynak makro/vba klasörüdür; vba_elle elle düzenlenmez.
"""

import re
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
SOURCE = ROOT / "makro" / "vba"
TARGET = ROOT / "makro" / "vba_elle"
INSTALLER = ROOT / "makro" / "Kurulum.vbs"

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
    return entries, dict(rapor_dili.SHEETS)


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
    return "\n".join(lines) + "\n"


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
    elif command == "kontrol":
        sys.exit(check())
    else:
        sys.exit(__doc__)
