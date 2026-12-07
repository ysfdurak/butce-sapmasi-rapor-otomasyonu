"""Native file/folder dialogs, run in their own interpreter UI thread."""

import sys, json
import tkinter as tk
from tkinter import filedialog

root = tk.Tk()
root.withdraw()
root.attributes("-topmost", True)
try:
    mode = sys.argv[1]
    # Başlık seçilen alanın adıdır (ör. "Maliyet dosyaları klasörü seçin"). Önceden her klasör
    # penceresi "Çıktı klasörünü seçin" diyordu; maliyet klasörü seçilirken yanıltıyordu.
    label = sys.argv[2].strip() if len(sys.argv) > 2 else ""
    if mode == "folder":
        value = filedialog.askdirectory(title=(label + " seçin") if label else "Klasör seçin")
    elif mode == "files":
        value = list(
            filedialog.askopenfilenames(
                title=(label + " seçin") if label else "Açıklamalı raporları seçin",
                filetypes=[("Excel", "*.xlsx")],
            )
        )
    else:
        value = filedialog.askopenfilename(
            title=(label + " seçin") if label else "Excel dosyasını seçin", filetypes=[("Excel", "*.xlsx")]
        )
    print(json.dumps(value, ensure_ascii=True))
finally:
    root.destroy()
