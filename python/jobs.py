"""Existing report engine exposed without Excel automation or PowerShell."""

from pathlib import Path
from tempfile import TemporaryDirectory
from types import SimpleNamespace
from datetime import datetime
import shutil
import butce
import rapor_dili
import tanimlar
from note_review import report_text, PENDING, literal

STATUS = {"Açıklandı": "Onaylı / bu dönem"}  # diğer durumlar butce.note_state adıyla yazılır


def report(data, year, months, output, notes=None, checkpoint=None, lang="tr"):
    checkpoint = checkpoint or (lambda *a: None)
    if not months:
        raise ValueError("En az bir ay seçin.")
    if year not in data.years:
        raise ValueError("Rapor yılı kaynakta yok.")
    if year == data.budget_year and max(months) > data.closing_month:
        raise ValueError("Kapanıştan sonraki ay raporlanamaz.")
    output = Path(output).expanduser().resolve()
    cost = (data.root / data.config["maliyet_klasoru"]).resolve()
    if output == cost or cost in output.parents:
        raise ValueError("Çıktıyı maliyet kaynak klasörünün dışında seçin.")
    output.mkdir(parents=True, exist_ok=True)
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
    final = output / (("Reports_" if lang == "en" else "Raporlar_") + stamp)
    with TemporaryDirectory(prefix=".butce_hazirlaniyor_", dir=output) as folder:
        stage = Path(folder) / "raporlar"
        stage.mkdir()
        checkpoint("Raporlar yazılıyor; bu adım sonunda durdurulabilir")
        with_notes = bool(notes) and year == data.budget_year
        # Ardından seviye adları değişecekse formül sonuçları yalnız son kayıtta hesaplanır (büyük raporda dakikalar tutar).
        renaming = tanimlar.renames_report(data.config, lang)
        actual = butce.run(
            SimpleNamespace(
                ayar=data.settings,
                donem=f"{year}-{max(months):02}",
                kapanis=butce.label(data.closing),
                aylar=",".join(str(m) for m in months),
                bulgular=data.finding_warnings(),
                taslak=with_notes or lang == "en" or renaming,
                cikti=stage / f'Direktorluk_Genel_{year}_Aylar_{"-".join(f"{m:02}" for m in months)}.xlsx',
            )
        )
        checkpoint("Rapor dosyaları doğrulandı")
        if with_notes:
            write_notes(actual, notes, draft=lang == "en" or renaming)
        if lang == "en":
            # Uygulamanın kontrolleri Türkçe adlarla bitti; yayından hemen önce rapor İngilizceye çevrilir.
            butce.translate_reports(actual, lang, draft=renaming)
        for path in actual:
            tanimlar.rename_report(path, data.config, lang)
        actual = tanimlar.rename_files(actual, data.config, lang)
        checkpoint("Tamamlanan raporlar yayımlanıyor")
        shutil.move(str(stage), str(final))
    return {"folder": str(final), "files": [str(final / p.name) for p in actual]}


def write_notes(paths, notes, draft=False):
    from openpyxl import load_workbook

    for path in paths:
        book = load_workbook(path)
        try:
            kind = book["_Rapor Kimliği"]["B1"].value
            _, members, columns, items = butce.explanation_layout(book, kind)
            texts = {(n, code): report_text(notes.get((n, code), {})) for n in members for code, _, _ in items}
            if not any(texts.values()):
                butce.save_report(book, Path(path), draft)
                continue

            def flagged(text):
                return butce.note_state(text) not in (None, "Açıklandı")

            if kind == "Müdürlük":
                for name in members:
                    for (code, group, label), row in items.items():
                        record = notes.get((name, code), {})
                        value = report_text(record)
                        if value:
                            cell = book["Giderler"].cell(row, columns[name] + 4)
                            literal(cell, value)
                            if flagged(value):
                                from copy import copy

                                font = copy(cell.font)
                                font.color = "C63842"
                                cell.font = font
            else:
                if "Alt Gider Açıklamaları" in book:
                    del book["Alt Gider Açıklamaları"]
                sheet = book.create_sheet("Alt Gider Açıklamaları")
                sheet.append(["Ana gider", "Alt gider kodu", "Alt gider", "Bölüm açıklamaları"])
                for code, group, label in items:
                    text = "\n".join(
                        f"{n}: {texts[n, code]}"
                        for n in members
                        if texts[n, code]
                    )
                    if len(text) > 32767:
                        raise ValueError("Birleşik açıklama hücre sınırını aşıyor: " + label)
                    if text:
                        sheet.append([group, code, label, text])
                        literal(sheet.cell(sheet.max_row, 4), text)
                        if any(flagged(texts[n, code]) for n in members):
                            from openpyxl.styles import Font

                            sheet.cell(sheet.max_row, 4).font = Font(color="C63842")
                butce.mark_explained(book, texts, "Müdürlük dosyalarında açıklanır")
                sheet.column_dimensions["A"].width = 25
                sheet.column_dimensions["C"].width = 35
                sheet.column_dimensions["D"].width = 100
                from openpyxl.styles import Alignment

                for row in sheet:
                    for cell in row:
                        cell.alignment = Alignment(wrap_text=True, vertical="top")
            if "Açıklama Durumu" in book:
                del book["Açıklama Durumu"]
            audit = book.create_sheet("Açıklama Durumu")
            audit.append(
                [
                    "Bölüm",
                    "Gider kodu",
                    "Gider",
                    "Durum",
                    "Önceki kapanış",
                    "Önceki ay seçimi",
                    "Kaynak",
                    "Açıklama",
                    "Son işlem",
                    "İşlemi yapan",
                    "İşlem zamanı",
                ]
            )
            for name in members:
                for code, group, label in items:
                    record = notes.get((name, code), {})
                    if texts[name, code]:
                        audit.append(
                            [
                                name,
                                code,
                                label,
                                STATUS.get(butce.note_state(texts[name, code]), butce.note_state(texts[name, code])),
                                record.get("previousClosing", ""),
                                record.get("previousMonths", ""),
                                record.get("source", ""),
                                record.get("note") or record.get("staleNote"),
                                record.get("lastAction", ""),
                                record.get("actor", ""),
                                record.get("actedAt", ""),
                            ]
                        )
                        for c in (1, 3, 4, 5, 6, 7, 8, 9, 10, 11):
                            literal(audit.cell(audit.max_row, c), audit.cell(audit.max_row, c).value or "")
                        if flagged(texts[name, code]):
                            from openpyxl.styles import Font

                            for cell in audit[audit.max_row]:
                                cell.font = Font(color="C63842")
            audit.column_dimensions["H"].width = 90
            audit.column_dimensions["G"].width = 45
            for column in ("I", "J", "K"):
                audit.column_dimensions[column].width = 24
            from openpyxl.styles import Alignment

            for row in audit:
                for cell in row:
                    cell.alignment = Alignment(wrap_text=True, vertical="top")
            butce.save_report(book, Path(path), draft)
        finally:
            book.close()


def merge(general, managers, output):
    output = Path(output).expanduser().resolve()
    output.mkdir(parents=True, exist_ok=True)
    path = output / ("Direktorluk_Aciklamali_" + datetime.now().strftime("%Y%m%d_%H%M%S_%f") + ".xlsx")
    summary = {}
    lang = butce.merge_explanations(Path(general), [Path(p) for p in managers], path, summary)
    from openpyxl import load_workbook
    from openpyxl.styles import Font

    b = load_workbook(path)
    try:
        if "Açıklama Durumu" in b:
            del b["Açıklama Durumu"]
        if "Alt Gider Açıklamaları" in b:
            for row in b["Alt Gider Açıklamaları"].iter_rows(min_row=2):
                if any(tag in str(row[3].value or "") for tag in (butce.TAG_PENDING, butce.TAG_STALE)):
                    row[3].font = Font(color="C63842")
        if lang == "en":
            rapor_dili.to_english(b)
        butce.save_report(b, path)
    finally:
        b.close()
    if lang == "en":
        path = path.rename(path.with_name(path.name.replace("Direktorluk_Aciklamali_", "Directorate_Explained_")))
    message = f"{summary['lines']} alt gider açıklaması birleştirildi."
    if summary["groups"]:
        message += f" {summary['groups']} grup/toplam satırı açıklaması da eklendi."
    return {"folder": str(output), "files": [str(path)], "message": message}
