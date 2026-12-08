"""Offline launcher: bundled pure-Python wheels, no pip or TLS required."""

from pathlib import Path
import sys

BASE = Path(__file__).resolve().parent


def dependencies():
    if sys.version_info < (3, 9):
        raise RuntimeError("Python 3.9 veya üzeri gerekli. 3.13 / 3.14 kullanılabilir.")
    try:
        import sqlite3  # noqa: F401  açıklama kaydı için gerekli
    except ImportError as exc:
        raise RuntimeError(
            "Bu Python'da sqlite3 yüklenemedi (" + str(exc) + ").\n"
            "Çoğunlukla Anaconda Python, Anaconda Prompt dışında açılınca olur.\n"
            "Çözüm: Anaconda Prompt'ta bu klasörde 'python bootstrap.py' çalıştırın "
            "ya da python.org'dan Python 3.13 kurup Baslat.bat'ı yeniden açın."
        ) from exc
    # Prefer bundled tested versions, independent of globally installed packages.
    for wheel in sorted((BASE / "wheels").glob("*.whl")):
        sys.path.insert(0, str(wheel))
    import openpyxl

    if openpyxl.__version__ != "3.1.5":
        raise RuntimeError("Paketin wheels klasörü eksik veya değişmiş.")


if __name__ == "__main__":
    try:
        dependencies()
        from app import main

        main()
    except Exception as exc:
        import traceback

        detail = traceback.format_exc()
        (BASE / "Baslatma_Hatasi.txt").write_text(detail, encoding="utf-8")
        # Bilinen kurulum sorunlarında ham hata yerine ne yapılacağını söyleyen ileti gösterilir.
        error = str(exc) + "\n\nAyrıntı: Baslatma_Hatasi.txt" if isinstance(exc, RuntimeError) else detail
        print(error)
        try:
            import tkinter as tk
            from tkinter import messagebox

            root = tk.Tk()
            root.withdraw()
            messagebox.showerror("Bütçe Analiz", error)
            root.destroy()
        except Exception:
            pass
        sys.exit(1)
