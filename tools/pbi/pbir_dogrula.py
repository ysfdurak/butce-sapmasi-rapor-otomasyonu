"""Power BI rapor (PBIR) ve proje JSON dosyalarını Microsoft'un yayımladığı JSON şemalarıyla doğrular.

Kullanım:
  git clone --depth 1 https://github.com/microsoft/json-schemas <şema klasörü>
  python tools/pbi/pbir_dogrula.py <şema klasörü>

Her dosyanın "$schema" adresi şema deposundaki dosyaya çevrilir; şemalar arası göreli başvurular (../../…)
aynı depodan çözülür. Ayrıca görsellerin kullandığı her tablo, sütun ve ölçünün modelde var olduğu denetlenir.
"""

import json
import sys
from pathlib import Path

from jsonschema import Draft7Validator
from referencing import Registry, Resource

ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT / "tools"))

import model_tanim as T  # noqa: E402

ONEK = "https://developer.microsoft.com/json-schemas/"


def main(sema_kok):
    sema_kok = Path(sema_kok)

    def getir(uri):
        if not uri.startswith(ONEK):
            raise LookupError(uri)
        yol = sema_kok / uri[len(ONEK):]
        return Resource.from_contents(json.loads(yol.read_text(encoding="utf-8")))

    kayit = Registry(retrieve=getir)
    hatalar = 0
    dosyalar = sorted((ROOT / "powerbi").rglob("*.json")) + sorted((ROOT / "powerbi").rglob("*.pbir")) + sorted(
        (ROOT / "powerbi").rglob("*.pbism")) + sorted((ROOT / "powerbi").rglob("*.pbip"))
    for dosya in dosyalar:
        veri = json.loads(dosya.read_text(encoding="utf-8"))
        uri = veri.get("$schema") if isinstance(veri, dict) else None
        if not uri:
            continue  # tema dosyası: şeması yok
        sema = getir(uri).contents
        dogrulayici = Draft7Validator({"$ref": uri}, registry=kayit)
        hata = sorted(dogrulayici.iter_errors(veri), key=lambda e: list(e.path))
        for e in hata[:5]:
            print(f"HATA {dosya.relative_to(ROOT)}: {'/'.join(map(str, e.path))}: {e.message[:300]}")
        hatalar += len(hata)
        del sema

    # Görsellerin başvurduğu alanlar modelde var mı?
    sutunlar = {(t, c) for t, d in T.TABLOLAR.items() for c, _, _ in d["sutunlar"]}
    olculer = {(o[1], o[0]) for o in T.OLCULER}
    for dosya in sorted((ROOT / "powerbi").rglob("visual.json")) + sorted((ROOT / "powerbi").rglob("page.json")):
        metin = dosya.read_text(encoding="utf-8")

        def gez(d):
            if isinstance(d, dict):
                for tur, kume in (("Column", sutunlar), ("Measure", olculer)):
                    if tur in d and "Entity" in d[tur].get("Expression", {}).get("SourceRef", {}):
                        anahtar = (d[tur]["Expression"]["SourceRef"]["Entity"], d[tur]["Property"])
                        if anahtar not in kume:
                            yield f"{tur} {anahtar[0]}.{anahtar[1]} modelde yok"
                for v in d.values():
                    yield from gez(v)
            elif isinstance(d, list):
                for v in d:
                    yield from gez(v)

        for h in gez(json.loads(metin)):
            print(f"HATA {dosya.relative_to(ROOT)}: {h}")
            hatalar += 1

    print(f"{len(dosyalar)} dosya denetlendi, {hatalar} hata")
    return 1 if hatalar else 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv[1]))
