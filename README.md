# Sistem Automasi Dokumen PDF Ke Lejer (`Ocr2Lejer` v3.5.0-Lejer)

Aplikasi desktop Python berasaskan Tkinter, PyMuPDF (`fitz`), Tesseract OCR (300 DPI), Pillow (`PIL`), dan `openpyxl` untuk mengekstrak maklumat potongan gaji bulanan majikan daripada fail PDF (e-mel/memo, baucar EFT, jadual subsidiari pekerja / Laporan G028, dan penyata bank) ke fail lejer Excel (`.xlsx`) berformat standard.

**Unit Kutipan Balik**  
Seksyen Kewangan dan Penguatkuasaan  
Bahagian Biasiswa, Kementerian Pendidikan Tinggi (KPT)

---

## Ciri-Ciri Utama (`v3.5.0-Lejer`)

* **Auto-Orientasi 90°/270° & Langkau Halaman Kosong:**
  * Mengesan halaman melintang (*landscape*) yang diimbas secara menegak tanpa tag putaran PDF (seperti Laporan G028 dan Penyata Bank Islam) lalu memutarkan imej secara automatik ke orientasi terbaik sebelum bacaan OCR.
  * Mengesan dan melangkau halaman kosong imbasan dupleks secara automatik bagi menjimatkan masa pemprosesan.
* **Sokongan Jadual Majikan Swasta, Laporan G028 & Baucar EFT:**
  * Mengasingkan halaman `Makluman Pembayaran Cek / EFT` daripada senarai pekerja supaya nombor baucar (contoh: `26BGBB0401668`) tidak tersalah masuk sebagai `NOKP`, sambil mengekstrak `Amaun`, `No. Cek / EFT`, dan `Tarikh Bank Proses` untuk semak silang.
  * Menyokong format Laporan `G028` Kerajaan Negeri (menggabungkan cetakan kembar `NO GAJI / NO KP` serta mengabaikan baris jumlah kecil PTJ/Jabatan).
  * Menolak ralat terjemahan huruf nama pekerja kepada nombor palsu dan mengasingkan baris `TOTAL SUM` pada kaki jadual.
* **Penamaan Majikan Pintar:**
  * Menentukan nama majikan dan tempoh potongan daripada nama fail PDF, atau mengekstraknya secara automatik daripada tajuk e-mel/pengepala dokumen apabila fail dinamakan oleh mesin pengimbas (contoh: `sharp_20261207_085659.pdf` -> `KERAJAAN NEGERI MELAKA SEPT2026.xlsx`).
* **Pembersihan Kad Pengenalan (`NOKP` 12 Digit):**
  * Menyokong pelbagai label pengenalan (`KAD PENGENALAN`, `KP`, `NO. KP`, `K/P`, `IC`, `NO. IC`, `I/C`, `NRIC`, `NIRC`), membuang tanda sengkang `-` atau ruang kosong, dan mengekalkan angka sifar di hadapan (`0...`).
* **Format Output `.xlsx` Seragam (Tanpa Baris `SUM`):**
  * Penamaan fail automatik: `<NAMA MAJIKAN> <BULAN><TAHUN>.xlsx` (contoh: `GROUND TEAM RED SEPT2026.xlsx`, `KERAJAAN NEGERI MELAKA SEPT2026.xlsx`).
  * 6 lajur tetap dengan header kuning (`#FFFF00`): `NOKP`, `CARABAYAR`, `PERIHAL`, `DEBIT`, `KREDIT`, `TKHBAYAR`.
  * Format tarikh `TKHBAYAR` sebagai `dd-mmm-yy` (contoh: `24-Sep-26`, `28-Sep-26`).
  * Tiada baris `SUM` ditulis ke dalam jadual Excel.
* **Semak Silang 3 Hala & Penandaan Semakan Manual (`#FF0000`):**
  * Menyemak silang jumlah janaan subsidiari dengan jumlah sumber input (jadual/EFT) dan penyata bank tanpa menyekat penjanaan fail `.xlsx`.
  * Memaparkan sepanduk **ALERT MERAH** pada Menu UI, log merah, serta mewarnakan **teks merah (`#FF0000`)** khusus pada sel Excel yang memerlukan semakan manual sahaja (tanpa mewarnakan merah variasi potongan individu yang sah apabila jumlah keseluruhan sudah padan).

---

## Struktur Direktori Repo Tempatan (`D:\GitHub\Ocr2Lejer`)

* `ocr2lejer_app_v3_5_0.py` — Kod sumber utama aplikasi `Ocr2LejerApp` (`3.5.0-Lejer`).
* `buildexe.bat` — Skrip binaan fail boleh laku (`Ocr2Lejer_v3.5.0.exe`) menggunakan PyInstaller (dengan pengecualian modul berat untuk saiz lebih kecil).
* `Ocr2Lejer_Installer.iss` — Skrip Inno Setup untuk menjana fail pemasangan (`Ocr2Lejer_Setup_v3.5.0.exe`).
* `CatRunning.gif` / `BlueBearRunning.gif` — Fail animasi status pemprosesan pada antaramuka pengguna (pilihan).
* `README.md` — Dokumentasi rujukan projek.

---

## Keperluan Sistem & Pustaka Python

1. **Python 3.10+** (64-bit) dengan pustaka berikut:
   ```bash
   pip install pymupdf pytesseract pillow openpyxl