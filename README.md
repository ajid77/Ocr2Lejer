# Sistem Automasi Dokumen PDF Ke Lejer (`Ocr2Lejer` v3.4.0-Lejer)

Aplikasi desktop Python berasaskan Tkinter, PyMuPDF (`fitz`), Tesseract OCR (300 DPI), Pillow (`PIL`), dan `openpyxl` untuk mengekstrak maklumat potongan gaji bulanan majikan daripada fail PDF (e-mel/memo, jadual subsidiari pekerja, dan penyata bank) ke fail lejer Excel (`.xlsx`) berformat standard.

**Unit Kutipan Balik**  
Seksyen Kewangan dan Penguatkuasaan  
Bahagian Biasiswa, Kementerian Pendidikan Tinggi (KPT)

---

## Ciri-Ciri Utama

* **Ekstraksi Subsidiari Individu & Penapisan Amaun Ketat:** Mengekstrak baris potongan pekerja individu ke lajur `KREDIT` sambil menolak ralat terjemahan huruf nama pekerja kepada nombor palsu serta mengasingkan jumlah keseluruhan (`TOTAL SUM`) di bawah jadual agar tidak tersalah masuk sebagai baris pekerja.
* **Pembersihan Kad Pengenalan (`NOKP` 12 Digit):** Menyokong pelbagai label pengenalan (`KAD PENGENALAN`, `KP`, `NO. KP`, `K/P`, `IC`, `NO. IC`, `I/C`, `NRIC`, `NIRC`), membuang tanda sengkang `-` atau ruang kosong, dan mengekalkan angka sifar di hadapan (`0...`).
* **Format Output `.xlsx` Seragam:**
  * Penamaan fail automatik: `<NAMA MAJIKAN> <BULAN><TAHUN>.xlsx` (contoh: `GROUND TEAM RED SEPT2026.xlsx`).
  * 6 lajur tetap dengan header kuning (`#FFFF00`): `NOKP`, `CARABAYAR`, `PERIHAL`, `DEBIT`, `KREDIT`, `TKHBAYAR`.
  * Format tarikh `TKHBAYAR` sebagai `dd-mmm-yy` (contoh: `28-Sep-26`).
  * Tiada baris `SUM` ditulis ke dalam jadual Excel.
* **Semak Silang & Penandaan Semakan Manual (Tanpa Menyekat Output):**
  * Menyemak silang jumlah janaan subsidiari dengan jumlah sumber input dan penyata bank.
  * Memaparkan notifikasi **ALERT** (sepanduk amaran merah, kotak log, dan ringkasan akhir) serta mewarnakan **teks merah (`#FF0000`)** pada sel Excel yang memerlukan semakan manual sementara fail `.xlsx` tetap dijana.

---

## Struktur Direktori Repo Tempatan (`D:\GitHub\Ocr2Lejer`)

* `ocr2lejer_app_v3_4_0.py` — Kod utama aplikasi `Ocr2LejerApp` versi mutakhir (`3.4.0-Lejer`).
* `buildexe.bat` — Skrip binaan fail boleh laku (`.exe`) menggunakan PyInstaller.
* `Ocr2Xlsr_Installer.iss` — Skrip Inno Setup untuk membina fail pemasangan (*installer*).
* `README.md` — Dokumentasi projek.

---

## Keperluan Sistem & Pustaka Python

1. **Python 3.x** (64-bit) dengan pustaka:
   ```bash
   pip install pymupdf pytesseract pillow openpyxl