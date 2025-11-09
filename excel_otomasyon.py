import tkinter as tk
from tkinter import filedialog, messagebox
import pandas as pd
import os

def select_file(label):
    file_path = filedialog.askopenfilename(
        filetypes=[("Excel Files", "*.xlsx *.xls")]
    )
    label.config(text=file_path)
    return file_path

def process_files():
    egitim_detay_path = egitim_detay_label.cget("text")
    ogretmen_detay_path = egitmen_detay_label.cget("text")

    if not egitim_detay_path or not ogretmen_detay_path:
        messagebox.showerror("Hata", "Lütfen iki dosya da seçili olmalı!")
        return

    try:
        # Excel dosyalarını oku
        ed_df = pd.read_excel(egitim_detay_path)
        eg_df = pd.read_excel(ogretmen_detay_path)

        # Anahtar sütunlar (ör: 'Eğitim Adı' ve 'Eğitim Başlangıç Tarihi' gibi eşleşebilecek sütunlar belirlenmeli)
        anahtarlar = ['eğitim adı', 'kategori adı', 'eğitim başlangiç tarihi']

        # Merge işlemi — inner/outer/join türü gereksinime göre seçilebilir
        birlesik = pd.merge(ed_df, eg_df, on=anahtarlar, how="left", suffixes=('', '_egitmen'))

        # Sonuç dosyasını kaydet
        output_path = os.path.join(
            os.path.dirname(egitim_detay_path),
            "birlesik_egitim_detay.xlsx"
        )
        birlesik.to_excel(output_path, index=False)

        messagebox.showinfo("Başarılı", f"Bitiş! Birleşik dosya: {output_path}")

    except Exception as e:
        messagebox.showerror("Hata", f"Hata oluştu: {e}")

# --- GUI Başlangıcı ---
root = tk.Tk()
root.title("Excel Otomasyon Sistemi - Eğitim & Eğitmen")

# Dosya Seçim Butonları ve Etiketler
tk.Label(root, text="Eğitim Detay Raporu Dosyanızı Seçin:").pack()
egitim_detay_label = tk.Label(root, text="", bg="white", width=60, anchor="w")
egitim_detay_label.pack()
tk.Button(
    root, text="Dosya Seç", command=lambda: select_file(egitim_detay_label)
).pack(pady=5)

tk.Label(root, text="Eğitmen Detay Raporu Dosyanızı Seçin:").pack()
egitmen_detay_label = tk.Label(root, text="", bg="white", width=60, anchor="w")
egitmen_detay_label.pack()
tk.Button(
    root, text="Dosya Seç", command=lambda: select_file(egitmen_detay_label)
).pack(pady=5)

# Aktarım Başlat
tk.Button(
    root, text="Eksik Verileri Aktar ve Birleştir", command=process_files, bg="green", fg="white"
).pack(pady=15)

# Yardım ve talimatlar
info_text = (
    "1. Dosyaları sırayla seçiniz.\n"
    "2. 'Eksik Verileri Aktar ve Birleştir' tuşuna basın.\n"
    "3. Birleşik dosyanız, ilk dosyanın olduğu klasöre 'birlesik_egitim_detay.xlsx' adıyla kaydedilir.\n"
)
tk.Label(root, text=info_text, fg="blue").pack()

root.mainloop()