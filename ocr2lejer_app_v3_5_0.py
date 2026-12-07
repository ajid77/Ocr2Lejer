# -*- coding: utf-8 -*-
import configparser
import hashlib
import io
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import threading
import tkinter as tk
import webbrowser
from datetime import datetime
from tkinter import filedialog, messagebox, scrolledtext, ttk

import pymupdf as fitz
import pytesseract
from PIL import Image, ImageFilter, ImageOps
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

# --- TETAPAN ASAS PROJEK Ocr2Lejer (v3.5.0 - AUTO-ORIENTASI 90°/270°, G028/EFT & SEMAK SILANG PINTAR) ---
APP_VERSION = "3.5.0-Lejer"
CACHE_SCHEMA = "v3_5_0_autorotate_g028_eft"
PROJECT_CODE = "Ocr2Lejer"
DEFAULT_WORK_DIR = r"C:\Ocr2Lejer"
LEJER_COLUMNS = ["NOKP", "CARABAYAR", "PERIHAL", "DEBIT", "KREDIT", "TKHBAYAR"]

BULAN_MELAYU = [
    "JANUARI", "FEBRUARI", "MAC", "APRIL", "MEI", "JUN",
    "JULAI", "OGOS", "SEPTEMBER", "OKTOBER", "NOVEMBER", "DISEMBER"
]

PETA_BULAN_KOD = {
    "JAN": ("01", "JAN", "JANUARI"),
    "JANUARI": ("01", "JAN", "JANUARI"),
    "FEB": ("02", "FEB", "FEBRUARI"),
    "FEBRUARI": ("02", "FEB", "FEBRUARI"),
    "MAC": ("03", "MAC", "MAC"),
    "MAR": ("03", "MAC", "MAC"),
    "APR": ("04", "APR", "APRIL"),
    "APRIL": ("04", "APR", "APRIL"),
    "MEI": ("05", "MEI", "MEI"),
    "MAY": ("05", "MEI", "MEI"),
    "JUN": ("06", "JUN", "JUN"),
    "JUNE": ("06", "JUN", "JUN"),
    "JUL": ("07", "JUL", "JULAI"),
    "JULAI": ("07", "JUL", "JULAI"),
    "OGOS": ("08", "OGOS", "OGOS"),
    "AUG": ("08", "OGOS", "OGOS"),
    "SEPT": ("09", "SEPT", "SEPTEMBER"),
    "SEP": ("09", "SEPT", "SEPTEMBER"),
    "SEPTEMBER": ("09", "SEPT", "SEPTEMBER"),
    "OKT": ("10", "OKT", "OKTOBER"),
    "OCT": ("10", "OKT", "OKTOBER"),
    "OKTOBER": ("10", "OKT", "OKTOBER"),
    "NOV": ("11", "NOV", "NOVEMBER"),
    "NOVEMBER": ("11", "NOV", "NOVEMBER"),
    "DIS": ("12", "DIS", "DISEMBER"),
    "DEC": ("12", "DIS", "DISEMBER"),
    "DISEMBER": ("12", "DIS", "DISEMBER"),
}

LABEL_KP_REGEX = re.compile(
    r"\b(?:KAD\s+PENGENALAN|NO\.?\s*K/?P|K/?P|NO\.?\s*I/?C|I/?C|NRIC|NIRC)\b",
    re.IGNORECASE,
)


def dapatkan_folder_appdata():
    base_appdata = os.environ.get("LOCALAPPDATA", os.path.expanduser("~"))
    config_dir = os.path.join(base_appdata, PROJECT_CODE)
    os.makedirs(config_dir, exist_ok=True)
    return config_dir


APPDATA_DIR = dapatkan_folder_appdata()
CONFIG_FILE = os.path.join(APPDATA_DIR, "tetapan_lejer.ini")
HISTORY_FILE = os.path.join(APPDATA_DIR, "rekod_pdf_lejer.json")
LOG_DIR = os.path.join(APPDATA_DIR, "logs")
LAPORAN_DIR = os.path.join(APPDATA_DIR, "laporan_pdf")
OCR_CACHE_DIR = os.path.join(APPDATA_DIR, "ocr_cache")


def pastikan_folder_lalai():
    try:
        os.makedirs(DEFAULT_WORK_DIR, exist_ok=True)
    except Exception:
        pass


def cari_tesseract():
    if getattr(sys, "frozen", False) and hasattr(sys, "_MEIPASS"):
        bundled = os.path.join(sys._MEIPASS, "Tesseract-OCR", "tesseract.exe")
        if os.path.exists(bundled):
            return bundled

    in_path = shutil.which("tesseract")
    if in_path and os.path.exists(in_path):
        return in_path

    calon_lokasi = [
        r"C:\Program Files\Tesseract-OCR\tesseract.exe",
        r"C:\Program Files (x86)\Tesseract-OCR\tesseract.exe",
        os.path.join(os.environ.get("LOCALAPPDATA", ""), r"Programs\Tesseract-OCR\tesseract.exe"),
        os.path.join(os.environ.get("LOCALAPPDATA", ""), r"Tesseract-OCR\tesseract.exe"),
    ]
    for path in calon_lokasi:
        if path and os.path.exists(path):
            return path
    return ""


def muat_tetapan_lokasi():
    pastikan_folder_lalai()
    config = configparser.ConfigParser()
    folder_pdf = DEFAULT_WORK_DIR
    folder_output = DEFAULT_WORK_DIR
    tesseract_saved = ""

    if os.path.exists(CONFIG_FILE):
        try:
            config.read(CONFIG_FILE, encoding="utf-8-sig")
            saved_pdf = config.get("TETAPAN", "FOLDER_PDF", fallback="").strip()
            saved_out = config.get("TETAPAN", "FOLDER_OUTPUT", fallback="").strip()
            tesseract_saved = config.get("TETAPAN", "TESSERACT_PATH", fallback="").strip()
            if saved_pdf and os.path.exists(saved_pdf):
                folder_pdf = saved_pdf
            if saved_out and os.path.exists(saved_out):
                folder_output = saved_out
        except configparser.Error:
            pass

    return folder_pdf, folder_output, tesseract_saved


def simpan_tetapan_ke_fail(folder_pdf, folder_output, tesseract_path=""):
    config = configparser.ConfigParser()
    config["TETAPAN"] = {
        "FOLDER_PDF": folder_pdf,
        "FOLDER_OUTPUT": folder_output,
        "TESSERACT_PATH": tesseract_path,
    }
    with open(CONFIG_FILE, "w", encoding="utf-8") as f:
        config.write(f)


def muat_rekod_fail():
    if os.path.exists(HISTORY_FILE):
        try:
            with open(HISTORY_FILE, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            return {}
    return {}


def simpan_rekod_fail(rekod):
    try:
        with open(HISTORY_FILE, "w", encoding="utf-8") as f:
            json.dump(rekod, f, indent=2)
    except Exception:
        pass


def _kunci_cache_pdf(full_path, st):
    norm_p = os.path.normcase(os.path.abspath(full_path))
    raw_key = f"{CACHE_SCHEMA}|{norm_p}|{st.st_size}|{int(st.st_mtime)}"
    digest = hashlib.sha256(raw_key.encode("utf-8")).hexdigest()[:16]
    base_name = os.path.splitext(os.path.basename(full_path))[0]
    safe_base = re.sub(r"[^A-Za-z0-9_-]+", "_", base_name)[:40]
    return os.path.join(OCR_CACHE_DIR, f"{safe_base}_{CACHE_SCHEMA}_{digest}.json")


def muat_cache_pdf(full_path, st):
    cache_path = _kunci_cache_pdf(full_path, st)
    if not os.path.exists(cache_path):
        return None
    try:
        with open(cache_path, "r", encoding="utf-8") as f:
            data = json.load(f)
        if (
            data.get("schema") == CACHE_SCHEMA
            and data.get("size") == st.st_size
            and abs(float(data.get("mtime", 0.0)) - float(st.st_mtime)) <= 1.0
        ):
            pages = data.get("pages")
            if isinstance(pages, list) and pages:
                return pages
    except Exception:
        pass
    return None


def simpan_cache_pdf(full_path, st, pages_data):
    try:
        os.makedirs(OCR_CACHE_DIR, exist_ok=True)
        cache_path = _kunci_cache_pdf(full_path, st)
        payload = {
            "schema": CACHE_SCHEMA,
            "path": os.path.normcase(os.path.abspath(full_path)),
            "size": st.st_size,
            "mtime": st.st_mtime,
            "saved_at": datetime.now().isoformat(),
            "pages": [{"page_num": p.get("page_num"), "text": p.get("text") or ""} for p in pages_data],
        }
        with open(cache_path, "w", encoding="utf-8") as f:
            json.dump(payload, f, ensure_ascii=False)
    except Exception:
        pass


def normalize_ocr_digits(teks):
    return (
        teks.upper()
        .replace("O", "0")
        .replace("Q", "0")
        .replace("D", "0")
        .replace("I", "1")
        .replace("L", "1")
        .replace("|", "1")
        .replace("!", "1")
        .replace("]", "1")
        .replace("[", "1")
        .replace("Z", "2")
        .replace("S", "5")
        .replace("G", "6")
        .replace("B", "8")
    )


def bersihkan_nokp_12_digit(teks_kp):
    """
    Buang tanda sengkang '-' atau ruang kosong pada No. Kad Pengenalan (contoh:
    871022-12-5271 -> 871022125271) sambil mengekalkan sifar di hadapan ('0').
    """
    s = re.sub(r"[\s\-]+", "", str(teks_kp or "").strip())
    return re.sub(r"\D", "", normalize_ocr_digits(s))


def parse_amaun_str(s):
    s = str(s or "").strip()
    s = re.sub(r"[()\[\]{}|]", "", s).strip()
    s = re.sub(r"^RM\s*", "", s, flags=re.IGNORECASE).strip()
    m_dec = re.match(r"^(\d{1,3}(?:,\d{3})*|\d+)[.,](\d{2})$", s)
    if m_dec:
        kiri = m_dec.group(1).replace(",", "")
        kanan = m_dec.group(2)
        return float(f"{kiri}.{kanan}")
    return float(s.replace(",", ""))


def _buang_garisan_jadual_untuk_ocr(page_img):
    """
    Padam garisan kotak jadual melintang & menegak yang panjang supaya Tesseract OCR
    membaca setiap sel No. K/P dan amaun potongan dengan bersih tanpa gangguan sempadan kotak.
    """
    if page_img is None:
        return None
    gray = ImageOps.grayscale(page_img)
    bw = gray.point(lambda p: 0 if p < 165 else 255, mode="L")
    w, h = bw.size
    px = bw.load()

    min_run_h = max(120, int(w * 0.28))
    horiz_y = []
    for y in range(h):
        run = 0
        max_r = 0
        for x in range(0, w, 2):
            if px[x, y] == 0:
                run += 2
                if run > max_r:
                    max_r = run
            else:
                run = 0
        if max_r >= min_run_h:
            horiz_y.append(y)

    for y in horiz_y:
        for x in range(w):
            atas_hitam = (y >= 3 and px[x, y - 3] == 0)
            bawah_hitam = (y + 3 < h and px[x, y + 3] == 0)
            if not (atas_hitam and bawah_hitam):
                px[x, y] = 255

    min_run_v = max(140, int(h * 0.12))
    vert_x = []
    for x in range(w):
        run = 0
        max_r = 0
        for y in range(0, h, 2):
            if px[x, y] == 0:
                run += 2
                if run > max_r:
                    max_r = run
            else:
                run = 0
        if max_r >= min_run_v:
            vert_x.append(x)

    for x in vert_x:
        for y in range(h):
            kiri_hitam = (x >= 3 and px[x - 3, y] == 0)
            kanan_hitam = (x + 3 < w and px[x + 3, y] == 0)
            if not (kiri_hitam and kanan_hitam):
                px[x, y] = 255

    return bw


def _simpan_imej_diagnostik_ocr(img_obj, pdf_name, page_num, label_tag="clean"):
    """Simpan imej 300 DPI hasil pra-pemprosesan ke folder diagnostik untuk semakan visual."""
    if img_obj is None:
        return ""
    try:
        dbg_dir = os.path.join(APPDATA_DIR, "debug_ocr_images")
        os.makedirs(dbg_dir, exist_ok=True)
        safe_stem = re.sub(r"[^A-Za-z0-9_-]+", "_", os.path.splitext(pdf_name)[0])[:40]
        out_p = os.path.join(dbg_dir, f"{safe_stem}_p{page_num}_300dpi_{label_tag}.png")
        img_obj.save(out_p)
        return out_p
    except Exception:
        return ""


def _ocr_denoise_image(page_img):
    if page_img is None:
        return None
    gray = ImageOps.grayscale(page_img)
    up = gray.resize((gray.width * 2, gray.height * 2), Image.Resampling.LANCZOS)
    den = up.filter(ImageFilter.MedianFilter(size=3))
    con = ImageOps.autocontrast(den, cutoff=2)
    return con.point(lambda p: 255 if p > 155 else 0)


def _analisis_orientasi_dan_dakwat(page_img):
    """
    Kesan sama ada halaman imbasan adalah:
      - Halaman kosong ('is_blank' == True) supaya tidak membazir masa OCR.
      - Halaman melintang yang diimbas menegak 90° ('is_rotated' == True) tanpa tag /Rotate PDF
        (contohnya Laporan G028 & Penyata Bank Islam dalam imbasan mesin Sharp).
    Menggunakan sampel pantas (~600px) dalam PIL tulen tanpa kebergantungan numpy.
    """
    if page_img is None:
        return True, False, 0.0, 1.0

    gray = ImageOps.grayscale(page_img)
    w0, h0 = gray.size
    scale = min(1.0, 600.0 / max(1, max(w0, h0)))
    sw = max(20, int(round(w0 * scale)))
    sh = max(20, int(round(h0 * scale)))
    small = gray.resize((sw, sh), Image.Resampling.BILINEAR)
    px = small.load()

    mx = max(2, int(sw * 0.03))
    my = max(2, int(sh * 0.03))
    inner_w = max(1, sw - 2 * mx)
    inner_h = max(1, sh - 2 * my)

    row_sums = [0.0] * inner_h
    col_sums = [0.0] * inner_w
    total_dark = 0

    for iy, y in enumerate(range(my, sh - my)):
        r_cnt = 0
        for ix, x in enumerate(range(mx, sw - mx)):
            if px[x, y] < 180:
                r_cnt += 1
                col_sums[ix] += 1.0
        row_sums[iy] = r_cnt / inner_w
        total_dark += r_cnt

    total_px = inner_w * inner_h
    ink_ratio = total_dark / max(1, total_px)

    # Halaman kosong seperti muka surat belakang dupleks (ink_ratio < 0.0005)
    if ink_ratio < 0.0005:
        return True, False, ink_ratio, 1.0

    col_means = [c / inner_h for c in col_sums]
    mean_r = sum(row_sums) / len(row_sums)
    mean_c = sum(col_means) / len(col_means)
    var_r = sum((v - mean_r) ** 2 for v in row_sums) / len(row_sums)
    var_c = sum((v - mean_c) ** 2 for v in col_means) / len(col_means)
    std_r = var_r ** 0.5
    std_c = var_c ** 0.5
    nisbah_col_row = std_c / max(1e-6, std_r)

    # Jika variasi ketumpatan lajur melebihi variasi baris (> 1.22) pada halaman potret,
    # baris teks sebenarnya berlari secara menegak (berpusing 90° atau 270°)!
    is_rotated = (h0 >= w0 and nisbah_col_row > 1.22) or (w0 > h0 and nisbah_col_row > 1.65)
    return False, is_rotated, ink_ratio, nisbah_col_row


def _skor_kualiti_teks_ocr(teks):
    """Kira skor kualiti teks hasil OCR untuk memilih orientasi 0° / 90° / 270° terbaik."""
    if not teks or not teks.strip():
        return 0
    u = teks.upper()
    kata_kunci = (
        "BANK ISLAM", "ACCOUNT STATEMENT", "CURRENT/SAVING", "IBG TRANSFER",
        "TRANSACTION", "CREDIT AMOUNT", "DEBIT AMOUNT", "BALANCE",
        "KERAJAAN", "NEGERI", "JABATAN", "PEKERJA", "POTONGAN", "AMAUN",
        "JUMLAH", "TARIKH", "GAJI", "LAPORAN", "G028", "KEMENTERIAN",
        "ASSALAMUALAIKUM", "MAKLUMAN", "PERBENDAHARAAN", "PEJABAT", "BINTI", "BIN",
    )
    skor = sum(25 for k in kata_kunci if k in u)
    teks_tanpa_sengkang = re.sub(
        r"(?<![A-Z0-9])([0-9OQDIL!ZSGB]{6})\s*-\s*([0-9OQDIL!ZSGB]{2})\s*-\s*([0-9OQDIL!ZSGB]{4})(?![A-Z0-9])",
        r"\1\2\3",
        u,
    )
    bil_kp12 = len(re.findall(r"(?<!\d)\d{12}(?!\d)", normalize_ocr_digits(teks_tanpa_sengkang)))
    bil_amaun = len(re.findall(r"\b\d{1,3}(?:,\d{3})*[.,]\d{2}\b", u))
    bil_perkataan = len(re.findall(r"\b[A-Z]{4,}\b", u))
    return skor + (bil_kp12 * 45) + (bil_amaun * 15) + min(80, bil_perkataan * 2)


def _jalankan_ocr_satu_orientasi(pil_img):
    """Jalankan OCR (buang garis jadual + imej asal + denoise jika perlu) pada satu orientasi imej."""
    img_clean = _buang_garisan_jadual_untuk_ocr(pil_img)
    txt_clean = pytesseract.image_to_string(img_clean, lang="eng", config="--psm 6") if img_clean else ""
    txt_raw = pytesseract.image_to_string(pil_img, lang="eng", config="--psm 6") or ""

    skor_clean = _skor_kualiti_teks_ocr(txt_clean)
    skor_raw = _skor_kualiti_teks_ocr(txt_raw)
    terbaik = txt_clean if (skor_clean >= skor_raw and len(txt_clean.strip()) >= 15) else txt_raw

    if len(terbaik.strip()) < 20:
        dn = _ocr_denoise_image(pil_img)
        if dn is not None:
            txt_dn = pytesseract.image_to_string(dn, lang="eng", config="--psm 6") or ""
            if _skor_kualiti_teks_ocr(txt_dn) > _skor_kualiti_teks_ocr(terbaik):
                terbaik = txt_dn
    return terbaik


def _ocr_pintar_auto_orientasi(page_img, log_fn=None, page_num=1):
    """
    Kesan halaman kosong & halaman melintang (90°/270°) secara automatik sebelum OCR supaya:
      - Halaman kosong dilangkau serta-merta (pantas!).
      - Halaman Laporan G028 & Penyata Bank yang berpusing 90°/270° ditegakkan dahulu.
    """
    is_blank, is_rotated, ink_ratio, nisbah_cr = _analisis_orientasi_dan_dakwat(page_img)
    if is_blank:
        if log_fn:
            log_fn(f"    -> Halaman {page_num} dikesan kosong (dakwat={ink_ratio:.5f}), dilangkau.")
        return "", page_img, "KOSONG"

    # Cuba orientasi menegak biasa jika tidak dikesan berpusing
    if not is_rotated:
        txt_0 = _jalankan_ocr_satu_orientasi(page_img)
        skor_0 = _skor_kualiti_teks_ocr(txt_0)
        if skor_0 >= 45:
            return txt_0, page_img, "0°"
        # Fallback keselamatan jika teks terlalu lemah pada 0°
        calon_orientasi = [("0°", txt_0, skor_0, page_img)]
    else:
        if log_fn:
            log_fn(f"    -> Halaman {page_num} dikesan melintang/berpusing (nisbah lajur/baris={nisbah_cr:.2f}), menguji putaran 90° & 270°...")
        calon_orientasi = []

    # Cuba kedua-dua arah putaran 90° CCW dan 270° CCW (90° CW) kerana pengimbas boleh memasukkan kertas dari kiri atau kanan
    for sudut, label_s in ((90, "90°-CCW"), (270, "270°-CW")):
        img_rot = page_img.rotate(sudut, expand=True)
        txt_rot = _jalankan_ocr_satu_orientasi(img_rot)
        skor_rot = _skor_kualiti_teks_ocr(txt_rot)
        calon_orientasi.append((label_s, txt_rot, skor_rot, img_rot))

    # Jika tadi belum uji 0° dan kedua-dua putaran masih rendah, uji 0° sebagai perbandingan akhir
    if is_rotated and max(c[2] for c in calon_orientasi) < 35:
        txt_0 = _jalankan_ocr_satu_orientasi(page_img)
        calon_orientasi.append(("0°", txt_0, _skor_kualiti_teks_ocr(txt_0), page_img))

    label_best, txt_best, skor_best, img_best = max(calon_orientasi, key=lambda x: x[2])
    if log_fn and label_best != "0°":
        log_fn(f"    -> Orientasi terbaik Halaman {page_num}: {label_best} (skor OCR={skor_best})")
    return txt_best, img_best, label_best


CORAK_FAIL_PENGIMBAS = re.compile(
    r"^(?:SHARP|SCAN|SCANNED|DOC|DOCUMENT|IMG|IMAGE|SKM|CANON|RICOH|EPSON|BROTHER|XEROX|KONICA|KYOCERA|HP|FX|CCF|FILE)"
    r"(?:[\s_-]*\d+)+$"
    r"|^\d{6,}(?:[\s_-]+\d+)*$",
    re.IGNORECASE,
)


def _bersihkan_nama_majikan(raw_nama):
    s = re.sub(r"[_|]+", " ", str(raw_nama or "").upper())
    s = re.sub(r"\s+(?:SDN\.?\s*BHD\.?|BERHAD|PLT)$", "", s, flags=re.IGNORECASE).strip()
    s = re.sub(r"\s+(?:BAGI|UNTUK|BULAN|PADA|TAHUN)\b.*$", "", s).strip()
    s = re.sub(r"^[:\-\s]+|[:\-\s]+$", "", s)
    return " ".join(s.split())


def ekstrak_nama_majikan_dari_kandungan(full_upper):
    """
    Ekstrak nama majikan sebenar daripada teks PDF apabila nama fail sumber ialah kod mesin
    pengimbas generik (contoh: sharp_20261207_085659.pdf -> KERAJAAN NEGERI MELAKA).
    """
    if not full_upper:
        return ""

    # 1. Tajuk E-mel / Memo Rasmi: 'POTONGAN GAJI <MAJIKAN> BAGI BULAN ...'
    m_emel = re.search(
        r"POTONGAN\s+GAJI\s+(?:PEKERJA\s+DI\s+BAWAH\s+)?([A-Z0-9&.,'()/\-\s]{4,80}?)\s+BAGI\s+BULAN",
        full_upper,
    )
    if m_emel:
        calon = _bersihkan_nama_majikan(m_emel.group(1))
        if len(calon) >= 4 and "KEMENTERIAN PENGAJIAN TINGGI" not in calon and "PINJ PELJRN" not in calon:
            return calon

    # 2. Pengepala Laporan G028 / Penyata Gaji Kerajaan Negeri / Badan Berkanun:
    #    Contoh: 'KERAJAAN NEGERI MELAKA' diikuti 'SISTEM GAJI' atau 'MAKLUMAN PEMBAYARAN CEK / EFT'
    m_kerajaan = re.search(r"\b(KERAJAAN\s+NEGERI\s+[A-Z\s]{3,35}?)(?:\n|\r|\s+SISTEM\s+GAJI|\s+TUAN/PUAN)", full_upper)
    if m_kerajaan:
        calon = _bersihkan_nama_majikan(m_kerajaan.group(1))
        if len(calon) >= 6:
            return calon

    # 3. Nama Syarikat dalam E-mel / Tandatangan / Kepala Surat (<NAMA> SDN BHD / BERHAD)
    for m_sykt in re.finditer(r"\b([A-Z][A-Z0-9&.,'()\- ]{2,60}?)\s+(?:SDN\.?\s*BHD\.?|BERHAD)\b", full_upper):
        calon = _bersihkan_nama_majikan(m_sykt.group(1))
        if len(calon) >= 3 and not any(k in calon for k in ("BANK ISLAM", "BIMB", "MAYBANK", "CIMB", "PUBLIC BANK", "RHB")):
            return calon

    # 4. Jabatan / Majikan pada Baucar EFT jika tiada yang lain
    m_ptj = re.search(r"JABATAN\s+KEWANGAN\s+DAN\s+PERBENDAHARAAN\s+(NEGERI\s+[A-Z ]{3,25})", full_upper)
    if m_ptj:
        return _bersihkan_nama_majikan("KERAJAAN " + m_ptj.group(1))

    return ""


def parse_nama_dan_bulan_fail_pdf(pdf_filename, full_upper="", tahun_lalai="2026"):
    stem = os.path.splitext(os.path.basename(pdf_filename))[0].strip()
    stem_clean = re.sub(r"[_-]+", " ", stem).strip()
    stem_clean_no_copy = re.sub(r"\s+\d{1,2}$", "", stem_clean).strip()

    bulan_kod = ""
    label_fail_bulan = ""
    bulan_melayu = ""
    tahun_fail = ""
    nama_majikan = stem_clean_no_copy.upper()

    # Semak sama ada nama fail adalah nama pengimbas generik (cth. sharp_20261207_085659)
    adalah_fail_pengimbas = bool(CORAK_FAIL_PENGIMBAS.match(stem_clean))

    if not adalah_fail_pengimbas:
        tokens = stem_clean_no_copy.split()
        for i in range(len(tokens) - 1, -1, -1):
            tok_raw = tokens[i].upper()
            m_gabung = re.match(r"^([A-Z]+)(20\d{2})$", re.sub(r"[^A-Z0-9]", "", tok_raw))
            if m_gabung and m_gabung.group(1) in PETA_BULAN_KOD:
                bulan_kod, label_fail_bulan, bulan_melayu = PETA_BULAN_KOD[m_gabung.group(1)]
                tahun_fail = m_gabung.group(2)
                nama_majikan = " ".join(tokens[:i]).strip().upper() or nama_majikan
                break

            tok_up = re.sub(r"[^A-Z]", "", tok_raw)
            if tok_up in PETA_BULAN_KOD:
                bulan_kod, label_fail_bulan, bulan_melayu = PETA_BULAN_KOD[tok_up]
                if i + 1 < len(tokens) and re.match(r"^20\d{2}$", tokens[i + 1]):
                    tahun_fail = tokens[i + 1]
                nama_majikan = " ".join(tokens[:i]).strip().upper() or nama_majikan
                break

    # Jika nama fail ialah kod pengimbas (seperti sharp_20261207_085659), ambil nama majikan daripada kandungan PDF!
    if adalah_fail_pengimbas or not nama_majikan or re.match(r"^SHARP\s+\d+", nama_majikan):
        nama_dari_teks = ekstrak_nama_majikan_dari_kandungan(full_upper)
        if nama_dari_teks:
            nama_majikan = nama_dari_teks

    nama_majikan = _bersihkan_nama_majikan(nama_majikan)
    if not nama_majikan:
        nama_majikan = "MAJIKAN APG"

    # Kesan bulan & tahun daripada kandungan dokumen jika tidak ditemui pada nama fail
    if not bulan_kod:
        m_bln_teks = re.search(
            r"\b(?:BAGI\s+BULAN|GAJI\s+BULAN|BULAN)\s+"
            r"(JAN(?:UARI)?|FEB(?:RUARI)?|MAC|MAR|APR(?:IL)?|MEI|MAY|JUN(?:E)?|JUL(?:AI)?|OGOS|AUG|SEPT?(?:EMBER)?|OKT(?:OBER)?|OCT|NOV(?:EMBER)?|DIS(?:EMBER)?|DEC)"
            r"(?:\s+(20\d{2}))?\b",
            full_upper,
        )
        if m_bln_teks:
            k_bln = m_bln_teks.group(1).upper()
            if k_bln in PETA_BULAN_KOD:
                bulan_kod, label_fail_bulan, bulan_melayu = PETA_BULAN_KOD[k_bln]
            if m_bln_teks.group(2):
                tahun_fail = m_bln_teks.group(2)
        else:
            m_bln_angka = re.search(r"\bBAGI\s+BULAN\s*(0?[1-9]|1[0-2])\s*[/\-_]\s*(20\d{2})\b", full_upper)
            if m_bln_angka:
                b_int = int(m_bln_angka.group(1))
                nama_b_my = BULAN_MELAYU[b_int - 1]
                bulan_kod, label_fail_bulan, bulan_melayu = PETA_BULAN_KOD[nama_b_my]
                tahun_fail = m_bln_angka.group(2)

    if not bulan_kod:
        bulan_kod, label_fail_bulan, bulan_melayu = ("09", "SEPT", "SEPTEMBER")

    tahun_dikesan = tahun_fail or str(tahun_lalai)
    if not tahun_fail:
        m_yr_bln = re.search(
            r"\b(?:JAN(?:UARI)?|FEB(?:RUARI)?|MAC|MAR|APR(?:IL)?|MEI|MAY|JUN(?:E)?|JUL(?:AI)?|OGOS|AUG|SEPT?(?:EMBER)?|OKT|OCT|NOV(?:EMBER)?|DIS|DEC|DISEMBER)\s+(20\d{2})\b",
            full_upper,
        )
        if m_yr_bln:
            tahun_dikesan = m_yr_bln.group(1)
        else:
            m_dt = re.search(rf"\b\d{{2}}[./-]{bulan_kod}[./-](20\d{{2}})\b", full_upper)
            if m_dt:
                tahun_dikesan = m_dt.group(1)
            else:
                # Elakkan mengambil tarikh imbasan pada nama fail; cari 20xx dalam teks dokumen
                m_any_20 = re.findall(r"\b(20\d{2})\b", full_upper)
                if m_any_20:
                    tahun_dikesan = m_any_20[0]

    return {
        "nama_majikan": nama_majikan,
        "bulan_kod": bulan_kod,
        "label_fail_bulan": label_fail_bulan,
        "bulan_melayu": bulan_melayu,
        "tahun": tahun_dikesan,
    }


def klasifikasi_halaman_lejer(upper_text):
    """
    Klasifikasi komponen dokumen sokongan PDF:
      - KOSONG          : Halaman kosong imbasan dupleks
      - PENYATA_BANK    : Penyata / rujukan transaksi akaun bank (semak silang)
      - EMEL_MEMO       : E-mel pemakluman majikan ATAU Baucar Makluman Pembayaran Cek/EFT
      - JADUAL_PEMINJAM : Jadual senarai peminjam / subsidiary pekerja / Laporan G028
    """
    if not upper_text or len(upper_text.strip()) < 15:
        return "KOSONG"

    ada_penyata_bank = (
        "ACCOUNT STATEMENT" in upper_text
        or "CURRENT/SAVING ACCOUNT STATEMENT" in upper_text
        or "IBG TRANSFER" in upper_text
        or "TRANSACTION DESCRIPTION" in upper_text
        or ("DEBIT AMOUNT" in upper_text and "CREDIT AMOUNT" in upper_text)
        or ("OPENING BALANCE" in upper_text and "CLOSING" in upper_text)
    )
    if ada_penyata_bank:
        return "PENYATA_BANK"

    # PENTING: Baucar Makluman Pembayaran Cek / EFT (cth. Halaman 3 Kerajaan Negeri Melaka)
    # mengandungi 'No. K/P/Daftar Sykt' & 'No. Baucar Bayaran : 26BGBB0401668' tetapi BUKAN senarai pekerja!
    adalah_baucar_eft = (
        "MAKLUMAN PEMBAYARAN CEK" in upper_text
        or "NO. BAUCAR BAYARAN" in upper_text
        or "NO BAUCAR BAYARAN" in upper_text
        or "TARIKH BANK PROSES" in upper_text
        or ("NAMA PENERIMA" in upper_text and "EPYMTBIASISWAKPT" in upper_text)
    )
    if adalah_baucar_eft:
        return "EMEL_MEMO"

    teks_tanpa_sengkang = re.sub(
        r"(?<![A-Z0-9])([0-9OQDIL!ZSGB]{6})\s*-\s*([0-9OQDIL!ZSGB]{2})\s*-\s*([0-9OQDIL!ZSGB]{4})(?![A-Z0-9])",
        r"\1\2\3",
        upper_text,
    )
    teks_norm = normalize_ocr_digits(teks_tanpa_sengkang)
    ada_label_kp = bool(LABEL_KP_REGEX.search(upper_text))
    # Pastikan halaman e-mel yang hanya menyebut nama lampiran 'Laporan G028' kekal sebagai EMEL_MEMO!
    adalah_emel = any(
        k in upper_text
        for k in ("ASSALAMUALAIKUM", "SALAM SEJAHTERA", "MYGOV UC", "ATTACHMENTS", "TERIMA KASIH", "SAYA YANG MENJALANKAN AMANAH")
    )
    ada_g028 = (
        not adalah_emel
        and ("SISTEM GAJI" in upper_text or "JUMLAH BILANGAN ANGGOTA" in upper_text or "MUKA SURAT" in upper_text)
    )
    ada_kata_potongan = any(
        k in upper_text for k in ("POTONGAN", "AMAUN", "AMOUNT", "PEKERJA", "NAMA", "DEDUCTION", "RM")
    )

    ada_jadual_peminjam = (
        ada_g028
        or (ada_label_kp and ada_kata_potongan and "ASSALAMUALAIKUM" not in upper_text)
        or (
            len(re.findall(r"(?<!\d)\d{12}(?!\d)", teks_norm)) >= 2
            and ("ASSALAMUALAIKUM" not in upper_text and "TRANSFERRED THE FUNDS" not in upper_text)
        )
    )
    if ada_jadual_peminjam:
        return "JADUAL_PEMINJAM"

    return "EMEL_MEMO"


def _sah_calon_nokp_pekerja(raw_token):
    """
    Sahkan token mentah OCR benar-benar No. Kad Pengenalan pekerja (dan BUKAN No. Baucar
    seperti '26BGBB0401668', No. Akaun Bank '16018010011836', atau Kod PTJ '01200107').
    """
    raw_s = re.sub(r"[\s\-]+", "", str(raw_token or "").strip().upper())
    if not raw_s:
        return ""

    # Tolak serta-merta jika terdapat >= 2 huruf berturut-turut (contoh: '26BGBB0401668', 'GTR0983', 'M01573179')
    if re.search(r"[A-Z]{2,}", raw_s):
        return ""

    bil_digit_tulen = sum(ch.isdigit() for ch in raw_s)
    bil_bukan_digit = len(raw_s) - bil_digit_tulen
    # Benarkan maksimum 2 aksara keliru OCR (seperti 'O'/'I'/'S') dan sekurang-kurangnya 9 digit sebenar
    if bil_digit_tulen < 9 or bil_bukan_digit > 2:
        return ""

    kp_norm = bersihkan_nokp_12_digit(raw_s)
    if not (10 <= len(kp_norm) <= 14):
        return ""

    # Abaikan No. Akaun Bank Islam KPT
    if kp_norm in ("16018010011836", "16018010011858"):
        return ""

    # Jika panjang 12 digit, wajib patuhi tarikh lahir YYMMDD (bulan 01..12, hari 01..31)
    if len(kp_norm) == 12:
        mm_ic = int(kp_norm[2:4])
        dd_ic = int(kp_norm[4:6])
        if not (1 <= mm_ic <= 12 and 1 <= dd_ic <= 31):
            return ""

    return kp_norm


def _ekstrak_calon_amaun_rm_ketat(teks_potongan):
    """
    Mengekstrak nilai amaun potongan RM sebenar secara KETAT tanpa menukar huruf nama
    pekerja (seperti '...OZI BIN', '...SLI BIN', '...I BINTI') atau kod jabatan '[01200107]'
    kepada angka palsu.
    """
    bersih = teks_potongan.upper()
    # 0. Buang baris jumlah kecil / jumlah jabatan / jumlah besar supaya tidak masuk sebagai amaun pekerja!
    bersih_baris = []
    for ln in bersih.splitlines():
        ln_u = ln.strip()
        if any(
            k in ln_u
            for k in (
                "JUMLAH BAGI KOD",
                "JUMLAH BESAR POTONGAN",
                "JUMLAH KESELURUHAN",
                "JUMLAH BILANGAN ANGGOTA",
                "JUMLAH BESAR ANGGOTA",
                "KOD AMANAH",
                "MUKA SURAT",
            )
        ):
            continue
        bersih_baris.append(ln_u)
    bersih = "\n".join(bersih_baris)

    # 1. Buang kod kurungan siku seperti [01100105], [012000], [1020]
    bersih = re.sub(r"\[[A-Z0-9\s\-./]+\]", " ", bersih)
    # 2. Buang label mata wang 'RM' / 'MYR'
    bersih = re.sub(r"\b(?:RM|MYR)\s*(?=[0-9OQDIL!ZSGB(\[])", " ", bersih)
    bersih = re.sub(r"\b(?:RM|MYR)\b", " ", bersih)
    # 3. Buang ID / No. Gaji Pekerja seperti GTR0983, EMP0012, L1311909
    bersih = re.sub(r"\b[A-Z]{1,6}\s*\d{2,8}(?![.,]\d{2})\b", " ", bersih)
    # 4. Buang tarikh & masa seperti 28/09/2026 atau 10:56:53
    bersih = re.sub(r"\b\d{1,2}[./-]\d{1,2}[./-]\d{2,4}\b", " ", bersih)
    bersih = re.sub(r"\b\d{1,2}:\d{2}(?::\d{2})?\b", " ", bersih)

    hasil = []
    corak_ketat = re.compile(
        r"(?<![A-Z0-9])"
        r"[\(\[\|]?\s*"
        r"([0-9OQDIL|!ZSGB]{1,3}(?:,[0-9OQDIL|!ZSGB]{3})*[.,][0-9OQDIL|!ZSGB]{2})"
        r"\s*[\)\]\|\(\)]*"
        r"(?![A-Z0-9])"
    )

    for m in corak_ketat.finditer(bersih):
        raw_num = m.group(1).strip()
        aksara_angka = re.sub(r"[.,]", "", raw_num)
        bil_digit_sebenar = sum(ch.isdigit() for ch in aksara_angka)

        if bil_digit_sebenar < 2 or (bil_digit_sebenar / max(1, len(aksara_angka))) < 0.60:
            continue

        norm_num = normalize_ocr_digits(raw_num)
        if re.match(r"^(\d{1,3}(?:,\d{3})*|\d{1,6})[.,]\d{2}$", norm_num):
            try:
                val = round(parse_amaun_str(norm_num), 2)
                if 0 < val < 500000:
                    hasil.append(val)
            except ValueError:
                pass

    return hasil


def _ekstrak_total_tersurat_halaman_jadual(teks_upper):
    """
    Kesan nilai TOTAL SUM tersurat pada halaman jadual (contoh:
      - 'JUMLAH BESAR POTONGAN 1,025.00' atau 'JUMLAH BAGI KOD POTONGAN [1020] 1,025.00' pada G028
      - Baris 'JUMLAH' / 'TOTAL' pada jadual majikan swasta
      - Nilai kurungan tunggal '(1,375.00)' pada kaki jadual seperti Ground Team Red).
    """
    # 1.utamakan JUMLAH BESAR POTONGAN / JUMLAH BAGI KOD POTONGAN / JUMLAH KESELURUHAN / TOTAL
    corak_baris_jumlah = [
        r"JUMLAH\s+BESAR\s+POTONGAN[^\n\r0-9]*([0-9]{1,3}(?:[.,][0-9]{3})*[.,][0-9]{2})",
        r"JUMLAH\s+BAGI\s+KOD\s+POTONGAN[^\n\r]*?([0-9]{1,3}(?:[.,][0-9]{3})*[.,][0-9]{2})",
        r"\b(?:JUMLAH\s+KESELURUHAN|GRAND\s+TOTAL|TOTAL\s+AMOUNT|JUMLAH\s+POTONGAN)\b[^\n\r0-9]*([0-9]{1,3}(?:[.,][0-9]{3})*[.,][0-9]{2})",
    ]
    for pat in corak_baris_jumlah:
        matches = re.findall(pat, teks_upper)
        if matches:
            raw_v = matches[-1]
            # Betulkan jika pemisah ribuan tersalah baca sebagai koma dan sen juga koma (cth: 1,025,00 -> 1,025.00)
            raw_v = re.sub(r"[.,](\d{2})$", r".\1", raw_v)
            try:
                return round(parse_amaun_str(raw_v), 2)
            except ValueError:
                pass

    # 2. Semak baris kaki berdiri sendiri di bawah jadual (contoh: '(1,375.00)')
    baris_bawah = [b.strip() for b in teks_upper.splitlines() if b.strip()][-6:]
    for b in reversed(baris_bawah):
        if any(k in b for k in ("JUMLAH BAGI KOD PTJ", "JUMLAH BAGI KOD JABATAN")):
            continue
        m_solo = re.match(r"^[\(\[\s]*(?:RM\s*)?([0-9]{1,3}(?:,[0-9]{3})+[.,][0-9]{2}|[0-9]{3,6}[.,][0-9]{2})[\)\]\s]*$", b)
        if m_solo:
            raw_v = re.sub(r"[.,](\d{2})$", r".\1", m_solo.group(1))
            try:
                return round(parse_amaun_str(raw_v), 2)
            except ValueError:
                pass

    return None


def ekstrak_subsidiari_dan_total_majikan(teks, perihal_default, tarikh_bayar_default, cara_bayar_default="PG"):
    """
    Mengekstrak:
      1) Senarai rekod peminjam individu (subsidiari: NOKP 12 digit tanpa '-', KREDIT individu)
      2) Nilai TOTAL SUM Potongan Majikan pada halaman tersebut (jika dinyatakan pada jadual)
    Menyokong:
      - Jadual Majikan Swasta (sebaris atau blok kolum menegak OCR)
      - Laporan G028 Kerajaan Negeri (NO GAJI dan NO KP sama pada satu baris atau 2 baris berturutan)
      - Jadual dengan lajur AMAUN di kiri NO KP
    """
    if not teks or not teks.strip():
        return [], None

    teks_upper = teks.upper()
    total_tersurat_awal = _ekstrak_total_tersurat_halaman_jadual(teks_upper)

    teks_gabung = re.sub(
        r"(?<![A-Z0-9])([0-9OQDIL!ZSGB]{6})\s*-\s*([0-9OQDIL!ZSGB]{2})\s*-\s*([0-9OQDIL!ZSGB]{4})(?![A-Z0-9])",
        r"\1\2\3",
        teks_upper,
    )

    pat_kp_baris = re.compile(r"(?<![A-Z0-9])([0-9A-Z!|]{10,14})(?![A-Z0-9])")

    baris_tidak_kosong = [b.strip() for b in teks_gabung.splitlines() if b.strip()]
    baris_ada_kp_dan_amaun_kiri = 0
    baris_ada_kp_dan_amaun_kanan = 0

    for b in baris_tidak_kosong:
        for mk in pat_kp_baris.finditer(b):
            kp_n = _sah_calon_nokp_pekerja(mk.group(1))
            if not kp_n:
                continue
            kiri_amts = _ekstrak_calon_amaun_rm_ketat(b[:mk.start()])
            kanan_amts = _ekstrak_calon_amaun_rm_ketat(b[mk.end():])
            if kanan_amts:
                baris_ada_kp_dan_amaun_kanan += 1
            elif kiri_amts:
                baris_ada_kp_dan_amaun_kiri += 1
            break

    # KES B: Jadual sebaris dengan lajur AMAUN di sebelah KIRI lajur NO. KP
    if baris_ada_kp_dan_amaun_kiri > baris_ada_kp_dan_amaun_kanan and baris_ada_kp_dan_amaun_kiri >= 1:
        rekod_kiri = []
        seen_kp = set()
        for b in baris_tidak_kosong:
            jumpa_kp = None
            for mk in pat_kp_baris.finditer(b):
                kp_n = _sah_calon_nokp_pekerja(mk.group(1))
                if kp_n:
                    jumpa_kp = (mk.start(), mk.end(), kp_n)
                    break
            if jumpa_kp:
                amts_b = _ekstrak_calon_amaun_rm_ketat(b[:jumpa_kp[0]]) or _ekstrak_calon_amaun_rm_ketat(b[jumpa_kp[1]:])
                if amts_b and jumpa_kp[2] not in seen_kp:
                    seen_kp.add(jumpa_kp[2])
                    rekod_kiri.append({
                        "NOKP": jumpa_kp[2],
                        "CARABAYAR": cara_bayar_default,
                        "PERIHAL": perihal_default,
                        "DEBIT": None,
                        "KREDIT": amts_b[-1],
                        "TKHBAYAR": tarikh_bayar_default,
                        "NAMA_RUJUKAN": "",
                    })
        return rekod_kiri, total_tersurat_awal

    # KES A & C (termasuk Laporan G028 di mana NO GAJI == NO KP muncul 2 kali berturut-turut untuk orang yang sama!)
    senarai_kp_mentah = []
    seen_span = set()
    for m in pat_kp_baris.finditer(teks_gabung):
        kp_norm = _sah_calon_nokp_pekerja(m.group(1))
        if not kp_norm:
            continue
        span_key = (m.start(), m.end())
        if span_key not in seen_span:
            seen_span.add(span_key)
            senarai_kp_mentah.append((m.start(), m.end(), kp_norm))

    if not senarai_kp_mentah:
        return [], total_tersurat_awal

    # PENTING UNTUK G028: Dalam Laporan G028 Kerajaan Negeri, lajur 'NO GAJI / NO KP' mencetak
    # nombor 12 digit yang SAMA (atau beza 1 digit OCR seperti 840926045096 & 840928045096) dua kali berturut-turut
    # tanpa sebarang nama/amaun di antaranya! Gabungkan pasangan kembar rapat ini supaya tidak menggandakan pekerja.
    senarai_kp_jumpa = [senarai_kp_mentah[0]]
    for cur_s, cur_e, cur_kp in senarai_kp_mentah[1:]:
        prev_s, prev_e, prev_kp = senarai_kp_jumpa[-1]
        teks_celah = teks_gabung[prev_e:cur_s].strip()
        perbezaan_digit = sum(1 for a, b in zip(prev_kp, cur_kp) if a != b) if len(prev_kp) == len(cur_kp) else 99
        tiada_huruf_nama = len(re.findall(r"[A-Z]{3,}", teks_celah)) == 0
        tiada_amaun_celah = len(_ekstrak_calon_amaun_rm_ketat(teks_celah)) == 0

        if tiada_huruf_nama and tiada_amaun_celah and len(teks_celah) <= 12 and perbezaan_digit <= 1:
            # Kemas kini hujung span kepada token kedua supaya teks selepasnya dibaca dengan bersih; kekalkan KP pertama yang sah
            senarai_kp_jumpa[-1] = (prev_s, cur_e, prev_kp)
        else:
            senarai_kp_jumpa.append((cur_s, cur_e, cur_kp))

    clusters = []
    cur_kps = [senarai_kp_jumpa[0]]
    for nxt in senarai_kp_jumpa[1:]:
        antara = teks_gabung[cur_kps[-1][1]:nxt[0]]
        amts_antara = _ekstrak_calon_amaun_rm_ketat(antara)
        if amts_antara:
            clusters.append((cur_kps, amts_antara, antara))
            cur_kps = [nxt]
        else:
            cur_kps.append(nxt)

    ekor_teks = teks_gabung[cur_kps[-1][1]:]
    amts_ekor = _ekstrak_calon_amaun_rm_ketat(ekor_teks)
    clusters.append((cur_kps, amts_ekor, ekor_teks))

    semua_amaun = [a for _, amts, _ in clusters for a in amts]
    total_kp_count = len(senarai_kp_jumpa)
    total_sum_majikan = total_tersurat_awal

    if total_sum_majikan is None:
        if len(semua_amaun) > total_kp_count and len(semua_amaun) >= 2:
            calon_total_akhir = semua_amaun[-1]
            hasil_tambah_individu = round(sum(semua_amaun[:total_kp_count]), 2)
            if abs(calon_total_akhir - hasil_tambah_individu) <= 0.05 or calon_total_akhir > max(semua_amaun[:total_kp_count]):
                total_sum_majikan = calon_total_akhir
        elif len(semua_amaun) >= 3:
            calon_total_akhir = semua_amaun[-1]
            hasil_tambah_sebelum = round(sum(semua_amaun[:-1]), 2)
            if abs(calon_total_akhir - hasil_tambah_sebelum) <= 0.05:
                total_sum_majikan = calon_total_akhir

    calon_rekod = []
    for idx_c, (kps, amts, seg_txt) in enumerate(clusters):
        amts_individu = list(amts)

        # Buang nilai TOTAL SUM kaki jadual daripada senarai amaun kluster terakhir
        if idx_c == len(clusters) - 1 and total_sum_majikan is not None and amts_individu:
            if len(amts_individu) > len(kps) and abs(amts_individu[-1] - total_sum_majikan) <= 0.05:
                amts_individu = amts_individu[:-1]
            elif total_kp_count >= 2 and abs(amts_individu[-1] - total_sum_majikan) <= 0.05 and len(semua_amaun) > total_kp_count:
                amts_individu = amts_individu[:-1]

        if len(amts_individu) > len(kps):
            amts_individu = amts_individu[:len(kps)]

        baris_nama = []
        for b in seg_txt.splitlines():
            b_u = b.upper()
            if any(k in b_u for k in ("JUMLAH", "KOD PTJ", "KOD JABATAN", "KOD POTONGAN", "BILANGAN ANGGOTA", "MUKA SURAT")):
                continue
            b_clean = re.sub(r"\b[A-Z]{2,6}\s*\d{2,8}\b", " ", b_u)
            b_clean = re.sub(r"[\(\)\[\]0-9.,|:\-/]+", " ", b_clean)
            b_clean = re.sub(r"\b(?:RM|TOTAL|SUBSIDIARY)\b", " ", b_clean)
            b_clean = " ".join(b_clean.split())
            if len(b_clean) >= 3 and not any(h in b_clean for h in ("NO K P", "AMAUN", "POTONGAN", "PEKERJA", "KAD PENGENALAN")):
                baris_nama.append(b_clean)
        nama_gabung = " / ".join(baris_nama)[:70]

        for i_k, (_, _, kp_val) in enumerate(kps):
            amt_val = amts_individu[i_k] if i_k < len(amts_individu) else None
            calon_rekod.append({
                "NOKP": kp_val,
                "CARABAYAR": cara_bayar_default,
                "PERIHAL": perihal_default,
                "DEBIT": None,
                "KREDIT": amt_val,
                "TKHBAYAR": tarikh_bayar_default,
                "NAMA_RUJUKAN": nama_gabung,
                "ANGGARAN_OCR": False,
            })

    # Pemulihan amaun tercicir yang SELAMAT (ELAK ralat '425' apabila kesemua baris lain bernilai seragam '125'!)
    missing_indices = [i for i, r in enumerate(calon_rekod) if r["KREDIT"] is None]
    present_vals = [r["KREDIT"] for r in calon_rekod if r["KREDIT"] is not None and r["KREDIT"] > 0]

    if missing_indices and present_vals:
        unik_vals = sorted(set(round(v, 2) for v in present_vals))
        if len(unik_vals) == 1:
            # Semua baris lain yang terbaca mempunyai nilai potongan seragam (contoh: 125.00 pada Ground Team Red).
            # Gunakan nilai seragam tersebut (125.00), JANGAN sesekali sumbat baki pukal seperti 425.00!
            nilai_seragam = unik_vals[0]
            for idx_m in missing_indices:
                calon_rekod[idx_m]["KREDIT"] = nilai_seragam
                # Tandakan anggaran hanya jika jumlah keseluruhan tidak sepadan dengan total_sum_majikan
                if total_sum_majikan is not None and abs((sum(present_vals) + nilai_seragam * len(missing_indices)) - total_sum_majikan) > 0.05:
                    calon_rekod[idx_m]["ANGGARAN_OCR"] = True
        elif total_sum_majikan is not None and len(missing_indices) == 1:
            baki = round(total_sum_majikan - sum(present_vals), 2)
            if 0 < baki <= max(present_vals) * 2.5:
                calon_rekod[missing_indices[0]]["KREDIT"] = baki
                calon_rekod[missing_indices[0]]["ANGGARAN_OCR"] = True

    rekod_akhir = []
    seen_kp = set()
    for r in calon_rekod:
        if r["KREDIT"] is None or r["KREDIT"] <= 0:
            continue
        if r["NOKP"] in seen_kp:
            continue
        seen_kp.add(r["NOKP"])
        rekod_akhir.append(r)

    return rekod_akhir, total_sum_majikan


def ekstrak_rekod_peminjam_dari_teks(teks, perihal_default, tarikh_bayar_default, cara_bayar_default="PG"):
    """Fungsi pembalut serasi untuk mendapatkan senarai rekod subsidiari."""
    rekod, _ = ekstrak_subsidiari_dan_total_majikan(
        teks,
        perihal_default=perihal_default,
        tarikh_bayar_default=tarikh_bayar_default,
        cara_bayar_default=cara_bayar_default,
    )
    return rekod


def ekstrak_info_baucar_eft_dan_emel(teks_emel):
    """
    Mengekstrak maklumat rujukan tambahan daripada E-mel & Baucar Makluman EFT (jika disertakan,
    seperti Halaman 3 Kerajaan Negeri Melaka):
      - tarikh_proses_eft_iso (contoh: 'Tarikh Bank Proses : 24/09/2026' -> '2026-09-24')
      - no_eft_atau_cek       (contoh: 'M01573179' atau 'M0157317')
      - amaun_eft             (contoh: 'Amaun : RM 1,025.00' -> 1025.00)
    """
    if not teks_emel:
        return "", [], None

    u = teks_emel.upper()
    tarikh_eft_iso = ""
    no_rujukan_eft = []
    amaun_eft = None

    m_tkh = re.search(r"TARIKH\s+BANK\s+PROSES[\s:|]*(\d{2})[./-](\d{2})[./-](20\d{2})", u)
    if m_tkh:
        try:
            dd, mm, yy = m_tkh.group(1), m_tkh.group(2), m_tkh.group(3)
            datetime(int(yy), int(mm), int(dd))
            tarikh_eft_iso = f"{yy}-{mm}-{dd}"
        except ValueError:
            pass

    for m_cek in re.finditer(r"NO\.?\s*CEK\s*/?\s*EFT[^\n\r:]*[:\s]+([A-Z0-9]{6,15})", u):
        kod_eft = m_cek.group(1).strip()
        if kod_eft and kod_eft not in no_rujukan_eft:
            no_rujukan_eft.append(kod_eft)
            if len(kod_eft) >= 8:
                no_rujukan_eft.append(kod_eft[:8])  # Padanan awalan jika penyata bank memotong aksara terakhir (M01573179 -> M0157317)

    m_amt = re.search(r"\bAMAUN[\s:|]*(?:RM|MYR)?\s*([0-9]{1,3}(?:,[0-9]{3})*[.,][0-9]{2})\b", u)
    if m_amt:
        raw_a = re.sub(r"[.,](\d{2})$", r".\1", m_amt.group(1))
        try:
            amaun_eft = round(parse_amaun_str(raw_a), 2)
        except ValueError:
            pass

    return tarikh_eft_iso, no_rujukan_eft, amaun_eft


def ekstrak_amaun_majikan_dari_emel_dan_jadual(teks_emel, teks_jadual, total_jadual_tersurat=None, amaun_eft=None):
    """
    Mengesan & mengesahkan jumlah terkumpul pembayaran oleh Majikan daripada:
      1) Baucar Makluman EFT / E-mel majikan (cth. Amaun: RM 1,025.00), DAN
      2) Jumlah Besar Potongan / TOTAL SUM kaki jadual majikan (cth. 1,025.00 atau 1,375.00).
    """
    calon_amaun = []
    if amaun_eft is not None and float(amaun_eft) > 0:
        calon_amaun.append(round(float(amaun_eft), 2))
    if total_jadual_tersurat is not None and float(total_jadual_tersurat) > 0:
        v_tot = round(float(total_jadual_tersurat), 2)
        if v_tot not in calon_amaun:
            calon_amaun.append(v_tot)

    # Utamakan nilai TOTAL SUM jadual akhir atau Amaun Baucar EFT yang sahih
    if total_jadual_tersurat is not None and float(total_jadual_tersurat) > 0:
        # Jika ada berbilang halaman G028 (m/s 1=125.00, m/s 2=1,025.00), ambil nilai terbesar / terakhir
        if amaun_eft is not None and float(amaun_eft) > float(total_jadual_tersurat):
            return round(float(amaun_eft), 2), calon_amaun
        return round(float(total_jadual_tersurat), 2), calon_amaun
    if amaun_eft is not None and float(amaun_eft) > 0:
        return round(float(amaun_eft), 2), calon_amaun

    gabungan_teks = f"{teks_emel or ''}\n{teks_jadual or ''}".upper()
    for m in re.finditer(
        r"\b(?:JUMLAH\s+BESAR|JUMLAH|TOTAL|SUM|AMAUN|TRANSFERRED|AMOUNT)\b[^\n\r0-9]{0,45}?"
        r"(?:\bRM\b|\bMYR\b|\()?\s*([0-9]{1,3}(?:,[0-9]{3})*\.[0-9]{2})\s*\)?",
        gabungan_teks,
    ):
        try:
            val = round(parse_amaun_str(m.group(1)), 2)
            if val > 0 and val not in calon_amaun:
                calon_amaun.append(val)
        except ValueError:
            pass

    return (max(calon_amaun) if calon_amaun else None), calon_amaun


def ekstrak_semak_silang_penyata_bank(
    teks_penyata,
    nama_majikan,
    bulan_kod,
    tahun_sasaran,
    no_eft_list=None,
    amaun_sasaran=None,
):
    """
    Semak silang penyata bank dengan memadankan:
      1) Kata kunci nama majikan (cth. GROUND TEAM RED, PERBENDAHARAAN NEGERI / MELAKA), ATAU
      2) No. Cek / EFT daripada Baucar EFT (cth. M01573179 / M0157317), ATAU
      3) Baris transaksi kredit yang mengandungi amaun sasaran tepat (cth. 1,025.00 atau 1,375.00).
    """
    tarikh_bayar_iso = ""
    amaun_bank_list = []
    upper_p = (teks_penyata or "").upper()
    if not upper_p.strip():
        return "", []

    kata_tolak = {"SDN", "BHD", "BERHAD", "KERAJAAN", "JABATAN", "MALAYSIA", "DAN", "BAGI"}
    kata_kunci_majikan = [w for w in nama_majikan.upper().split() if len(w) >= 3 and w not in kata_tolak]
    if "MELAKA" in nama_majikan.upper() or "NEGERI" in nama_majikan.upper():
        kata_kunci_majikan.extend(["PERBENDAHARAAN", "BENDAHARI"])
    if no_eft_list:
        kata_kunci_majikan.extend([k.upper() for k in no_eft_list if len(k) >= 6])

    baris_p = [" ".join(b.split()) for b in upper_p.splitlines() if b.strip()]

    for i, b in enumerate(baris_p):
        konteks_sekitar = " ".join(baris_p[max(0, i - 3): min(len(baris_p), i + 4)])
        padan_teks = any(k in konteks_sekitar for k in kata_kunci_majikan) if kata_kunci_majikan else False

        # Semak juga jika amaun sasaran muncul pada baris transaksi IBG / EFT / FPX
        amts_konteks = []
        for a_str in re.findall(r"\b([0-9]{1,3}(?:,[0-9]{3})*\.[0-9]{2})\b", konteks_sekitar):
            try:
                val_a = round(parse_amaun_str(a_str), 2)
                if 0 < val_a < 500000:
                    amts_konteks.append(val_a)
            except ValueError:
                pass

        padan_amaun_sasaran = (
            amaun_sasaran is not None
            and any(abs(v - float(amaun_sasaran)) <= 0.05 for v in amts_konteks)
            and any(t in konteks_sekitar for t in ("IBG", "TRANSFER", "POTONGA", "TRSF", "FPX", "CDB", "EFT", "2026"))
        )

        if padan_teks or padan_amaun_sasaran:
            for m_dt in re.finditer(r"\b(\d{2})/(\d{2})/(20\d{2})\b", konteks_sekitar):
                dd, mm, yy = m_dt.group(1), m_dt.group(2), m_dt.group(3)
                # Abaikan tarikh kepala penyata 'From 14/07/2026 To 11/10/2026' atau 'Date 12/10/2026' jika bulan sasaran wujud
                if mm == bulan_kod or not tarikh_bayar_iso:
                    try:
                        datetime(int(yy), int(mm), int(dd))
                        calon_iso = f"{yy}-{mm}-{dd}"
                        if mm == bulan_kod:
                            tarikh_bayar_iso = calon_iso
                            break
                        elif not tarikh_bayar_iso:
                            tarikh_bayar_iso = calon_iso
                    except ValueError:
                        pass

            for val_a in amts_konteks:
                if val_a not in amaun_bank_list:
                    amaun_bank_list.append(val_a)

    if not tarikh_bayar_iso:
        m_any = re.search(rf"\b(\d{{2}})/({bulan_kod})/({tahun_sasaran})\b", upper_p)
        if m_any:
            tarikh_bayar_iso = f"{m_any.group(3)}-{m_any.group(2)}-{m_any.group(1)}"

    return tarikh_bayar_iso, amaun_bank_list


def _semak_medan_perlu_semakan_manual(rec, amaun_rujukan_individu=None, paksa_semak_kredit=False):
    """
    Kenal pasti medan dalam satu baris rekod lejer yang memerlukan semakan manual (teks merah #FF0000):
      - 'NOKP'     : Bukan 12 digit angka sah.
      - 'KREDIT'   : <= 0, dianggarkan oleh pemulihan OCR, tidak sepadan dengan amaun seragam rujukan,
                     ATAU jumlah keseluruhan fail tidak sepadan dengan jumlah sumber/bank (paksa_semak_kredit=True).
      - 'TKHBAYAR' : Kosong atau tarikh tidak sah.
    PENTING: Apabila jumlah keseluruhan subsidiari SUDAH PADAN 100% dengan jumlah majikan/bank
    (seperti Kerajaan Negeri Melaka: 125 + 500 + 200 + 200 = 1,025.00), variasi potongan sah antara
    pekerja TIDAK diwarnakan merah secara palsu!
    """
    medan_merah = set()
    kp_s = str(rec.get("NOKP") or "").strip()
    if len(kp_s) != 12 or not kp_s.isdigit():
        medan_merah.add("NOKP")

    try:
        kr_v = float(rec.get("KREDIT") or 0.0)
    except (TypeError, ValueError):
        kr_v = 0.0

    if kr_v <= 0 or rec.get("ANGGARAN_OCR"):
        medan_merah.add("KREDIT")
    elif paksa_semak_kredit:
        if amaun_rujukan_individu is not None and amaun_rujukan_individu > 0:
            if abs(kr_v - float(amaun_rujukan_individu)) > 0.05:
                medan_merah.add("KREDIT")
        else:
            medan_merah.add("KREDIT")
    elif amaun_rujukan_individu is not None and amaun_rujukan_individu > 0:
        if abs(kr_v - float(amaun_rujukan_individu)) > 0.05:
            medan_merah.add("KREDIT")

    tkh_s = str(rec.get("TKHBAYAR") or "").strip()
    if not tkh_s:
        medan_merah.add("TKHBAYAR")
    elif len(tkh_s) == 10 and tkh_s[4] == "-" and tkh_s[7] == "-":
        try:
            datetime.strptime(tkh_s, "%Y-%m-%d")
        except ValueError:
            medan_merah.add("TKHBAYAR")

    return medan_merah


def tulis_fail_lejer_xlsx(
    laluan_output,
    records,
    header_names=LEJER_COLUMNS,
    amaun_rujukan_individu=None,
    jumlah_keseluruhan_padan=True,
):
    """
    Tulis fail lejer format .xlsx sahaja mengikut 6 lajur:
    NOKP, CARABAYAR, PERIHAL, DEBIT, KREDIT, TKHBAYAR.
    Header baris 1 berwarna kuning (#FFFF00), KREDIT subsidiari individu,
    TKHBAYAR berformat 'dd-mmm-yy' (cth. 24-Sep-26 / 28-Sep-26), dan mewarnakan
    teks merah (#FF0000) HANYA pada sel yang benar-benar memerlukan semakan manual.
    Tiada baris SUM ditulis ke dalam jadual Excel.
    """
    os.makedirs(os.path.dirname(os.path.abspath(laluan_output)), exist_ok=True)
    root_name, _ = os.path.splitext(laluan_output)
    laluan_xlsx = root_name + ".xlsx"

    ref_indiv = amaun_rujukan_individu
    paksa_kredit = not jumlah_keseluruhan_padan

    # Hanya anggap ada nilai seragam automatik daripada median jika jumlah keseluruhan TIDAK padan
    if ref_indiv is None and not jumlah_keseluruhan_padan and records:
        vals = sorted(float(r.get("KREDIT") or 0.0) for r in records if float(r.get("KREDIT") or 0.0) > 0)
        if vals:
            med_val = vals[len(vals) // 2]
            if sum(1 for v in vals if abs(v - med_val) <= 0.05) >= max(2, (len(vals) + 1) // 2):
                ref_indiv = med_val

    wb = Workbook()
    ws = wb.active
    ws.title = "Sheet1"

    hdr_fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
    hdr_font = Font(name="Calibri", size=11, bold=True, color="000000")
    body_font = Font(name="Calibri", size=11, bold=False, color="000000")
    manual_font = Font(name="Calibri", size=11, bold=True, color="FF0000")
    thin_side = Side(style="thin", color="BFBFBF")
    dark_side = Side(style="thin", color="000000")
    hdr_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
    date_border = Border(left=dark_side, right=dark_side, top=dark_side, bottom=dark_side)

    for col_idx, h_name in enumerate(header_names, start=1):
        c = ws.cell(row=1, column=col_idx, value=h_name)
        c.fill = hdr_fill
        c.font = hdr_font
        c.border = date_border if col_idx == 6 else hdr_border
        c.alignment = Alignment(horizontal="center", vertical="center")

    for r_i, rec in enumerate(records, start=2):
        medan_merah = _semak_medan_perlu_semakan_manual(
            rec,
            amaun_rujukan_individu=ref_indiv,
            paksa_semak_kredit=paksa_kredit,
        )

        kp_s = str(rec.get("NOKP") or "").strip()
        if kp_s.isdigit() and not kp_s.startswith("0"):
            c_kp = ws.cell(row=r_i, column=1, value=int(kp_s))
            c_kp.number_format = "0"
        else:
            c_kp = ws.cell(row=r_i, column=1, value=kp_s)
            c_kp.number_format = "@"
        c_kp.font = manual_font if "NOKP" in medan_merah else body_font
        c_kp.alignment = Alignment(horizontal="center", vertical="center")

        c_cb = ws.cell(row=r_i, column=2, value=rec.get("CARABAYAR") or "PG")
        c_cb.font = body_font
        c_cb.alignment = Alignment(horizontal="center", vertical="center")

        c_pr = ws.cell(row=r_i, column=3, value=rec.get("PERIHAL") or "")
        c_pr.font = body_font
        c_pr.alignment = Alignment(horizontal="center", vertical="center")

        deb_v = rec.get("DEBIT")
        c_db = ws.cell(row=r_i, column=4, value=None if (deb_v is None or deb_v == "") else float(deb_v))
        c_db.font = body_font
        c_db.alignment = Alignment(horizontal="center", vertical="center")

        kr_v = float(rec.get("KREDIT") or 0.0)
        if abs(kr_v - round(kr_v)) < 1e-9:
            c_kr = ws.cell(row=r_i, column=5, value=int(round(kr_v)))
            c_kr.number_format = "#,##0"
        else:
            c_kr = ws.cell(row=r_i, column=5, value=round(kr_v, 2))
            c_kr.number_format = "#,##0.00"
        c_kr.font = manual_font if "KREDIT" in medan_merah else body_font
        c_kr.alignment = Alignment(horizontal="center", vertical="center")

        tkh_s = str(rec.get("TKHBAYAR") or "").strip()
        if len(tkh_s) == 10 and tkh_s[4] == "-" and tkh_s[7] == "-":
            try:
                c_tk = ws.cell(row=r_i, column=6, value=datetime.strptime(tkh_s, "%Y-%m-%d").date())
                c_tk.number_format = "dd-mmm-yy"
            except ValueError:
                c_tk = ws.cell(row=r_i, column=6, value=tkh_s)
        else:
            c_tk = ws.cell(row=r_i, column=6, value=tkh_s)
        c_tk.font = manual_font if "TKHBAYAR" in medan_merah else body_font
        c_tk.border = date_border
        c_tk.alignment = Alignment(horizontal="center", vertical="center")

    widths = {"A": 18, "B": 15, "C": 36, "D": 12, "E": 14, "F": 15}
    for col_l, w_val in widths.items():
        ws.column_dimensions[col_l].width = w_val

    wb.save(laluan_xlsx)
    return laluan_xlsx, ""


class Ocr2LejerApp:
    _JENAKA_KUCING = [
        "🐱💨 Meow! Sabar yeop... kucing tengah tenung senarai subsidiari sampai juling!",
        "🐱☕ Kopi dah sejuk, kucing OCR tengah eja No. K/P 12 digit & potongan RM...",
        "🐱👓 Mata kucing dah macam kanta pembesar 300 DPI!",
        "🐱🏋️ Kucing tengah semak silang TOTAL SUM majikan & penyata bank!",
        "🐱💤 Jangan tidur yeop, kucing je boleh mengantuk sikit...",
    ]

    def __init__(self, root):
        self.root = root
        self.root.title(f"Sistem Automasi Dokumen PDF Ke Lejer Excel ({PROJECT_CODE}) — {APP_VERSION}")
        self.root.geometry("895x845")
        self.root.resizable(False, False)

        green_bg = "#ECFDF5"
        green_panel = "#D1FAE5"
        green_accent = "#6EE7B7"
        green_btn = "#A7F3D0"
        green_text = "#065F46"

        self.green_bg = green_bg
        self.green_panel = green_panel
        self.green_accent = green_accent
        self.green_btn = green_btn
        self.green_text = green_text

        self.root.configure(bg=green_bg)

        style = ttk.Style()
        style.theme_use("clam")
        style.configure("TFrame", background=green_bg)
        style.configure("TLabelframe", background=green_bg, bordercolor="#34D399")
        style.configure("TLabelframe.Label", background=green_bg, foreground=green_text, font=("Segoe UI", 9, "bold"))
        style.configure("TLabel", background=green_bg, foreground="#064E3B")
        style.configure("Header.TLabel", font=("Segoe UI", 14, "bold"), foreground=green_text, background=green_bg)
        style.configure("SubHeader.TLabel", font=("Segoe UI", 9), foreground="#047857", background=green_bg)
        style.configure("Bold.TLabel", font=("Segoe UI", 10, "bold"), foreground="#065F46", background=green_bg)
        style.configure("TButton", font=("Segoe UI", 9), background=green_btn, foreground="#064E3B", bordercolor="#34D399")
        style.map("TButton", background=[("active", green_accent)])
        style.configure("Primary.TButton", font=("Segoe UI", 10, "bold"), padding=8, background="#34D399", foreground="#022C22")
        style.map("Primary.TButton", background=[("active", "#10B981"), ("disabled", "#A7F3D0")])
        style.configure("Save.TButton", font=("Segoe UI", 9, "bold"), padding=5, background="#6EE7B7", foreground="#022C22")
        style.map("Save.TButton", background=[("active", "#34D399")])
        style.configure("Green.Horizontal.TProgressbar", troughcolor=green_panel, background="#10B981", bordercolor="#34D399")
        style.configure("FooterTitle.TLabel", font=("Segoe UI", 8, "bold"), foreground=green_text, background=green_bg)
        style.configure("FooterText.TLabel", font=("Segoe UI", 8), foreground="#047857", background=green_bg)

        sekarang = datetime.now()
        folder_pdf_awal, folder_out_awal, tesseract_saved = muat_tetapan_lokasi()
        self.folder_pdf_var = tk.StringVar(value=folder_pdf_awal)
        self.folder_output_var = tk.StringVar(value=folder_out_awal)
        self.tahun_var = tk.StringVar(value=str(sekarang.year))
        self.bulan_var = tk.StringVar(value=BULAN_MELAYU[sekarang.month - 1])
        self.format_out_var = tk.StringVar(value=".xlsx")
        self.status_sasaran_var = tk.StringVar()
        self.notis_alert_var = tk.StringVar(value="")
        self._laporan_terakhir = None

        self.tesseract_path = tesseract_saved if (tesseract_saved and os.path.exists(tesseract_saved)) else cari_tesseract()

        self._anim_aktif = False
        self._anim_idx = 0
        self._anim_after_id = None
        self._anim_label_var = tk.StringVar(value="Sedia 🐱")
        self._gif_display_img = None
        self._gif_path = self._cari_fail_gif_kucing()
        self._gif_frames, self._gif_delays = self._muat_bingkai_gif(self._gif_path, target_h=72) if self._gif_path else ([], [])

        self._bina_antaramuka()
        self._kemaskini_label_sasaran()

        if not self.tesseract_path:
            self.log("[PERHATIAN] Tesseract OCR tidak dijumpai secara automatik. Sila klik 'Tetapan OCR' jika imbasan gagal.")

    def _bina_antaramuka(self):
        main_frame = ttk.Frame(self.root, padding=(20, 16, 20, 12))
        main_frame.pack(fill="both", expand=True)

        ttk.Label(main_frame, text=f"AUTOMASI PENGESANAN OCR DOKUMEN PDF KE LEJER ({PROJECT_CODE})", style="Header.TLabel").pack(anchor="w")
        ttk.Label(
            main_frame,
            text=f"Versi {APP_VERSION} — Auto-Orientasi 90°/270°, sokongan G028/EFT & semak silang 3 hala ke .xlsx.",
            style="SubHeader.TLabel",
        ).pack(anchor="w", pady=(0, 12))

        lokasi_box = ttk.LabelFrame(main_frame, text=" 1. Tetapan Lokasi Input (PDF Majikan) & Output (Lejer .xlsx) ", padding=10)
        lokasi_box.pack(fill="x", pady=(0, 10))

        ttk.Label(lokasi_box, text="Folder Fail PDF Sumber Majikan (cth. ground team red sept.pdf):", style="Bold.TLabel").pack(anchor="w")
        pdf_row = ttk.Frame(lokasi_box)
        pdf_row.pack(fill="x", pady=(2, 8))
        ttk.Entry(pdf_row, textvariable=self.folder_pdf_var, state="readonly", font=("Segoe UI", 9)).pack(
            side="left", fill="x", expand=True, padx=(0, 8)
        )
        ttk.Button(pdf_row, text="Pilih Folder PDF...", width=18, command=self.pilih_folder_pdf).pack(side="right")

        ttk.Label(lokasi_box, text="Folder Fail Lejer Output (<MAJIKAN> <BULAN><TAHUN>.xlsx):", style="Bold.TLabel").pack(anchor="w")
        out_row = ttk.Frame(lokasi_box)
        out_row.pack(fill="x", pady=(2, 10))
        ttk.Entry(out_row, textvariable=self.folder_output_var, state="readonly", font=("Segoe UI", 9)).pack(
            side="left", fill="x", expand=True, padx=(0, 8)
        )
        ttk.Button(out_row, text="Pilih Folder Output...", width=18, command=self.pilih_folder_output).pack(side="right")

        opt_row = ttk.Frame(lokasi_box)
        opt_row.pack(fill="x")
        ttk.Button(opt_row, text="💾 Simpan Tetapan Lokasi", style="Save.TButton", command=self.simpan_lokasi_manual).pack(side="left", padx=(0, 8))
        ttk.Button(opt_row, text=r"↺ Reset Lalai (C:\Ocr2Lejer)", command=self.reset_lokasi_lalai).pack(side="left", ipady=3)
        ttk.Button(opt_row, text="🔄 Reset Sejarah Imbasan PDF", command=self.reset_sejarah_pdf).pack(side="left", padx=(8, 0), ipady=3)
        ttk.Button(opt_row, text="📄 Folder Log", command=self.buka_folder_log).pack(side="right", ipady=3)

        tarikh_box = ttk.LabelFrame(main_frame, text=" 2. Tetapan Tempoh Potongan Gaji & Format Fail Output (.xlsx) ", padding=10)
        tarikh_box.pack(fill="x", pady=(0, 12))

        grid_frame = ttk.Frame(tarikh_box)
        grid_frame.pack(fill="x")

        ttk.Label(grid_frame, text="Tahun:", style="Bold.TLabel").grid(row=0, column=0, sticky="w", padx=(0, 6))
        tahun_list = [str(y) for y in range(2000, datetime.now().year + 6)]
        self.tahun_combo = ttk.Combobox(grid_frame, textvariable=self.tahun_var, values=tahun_list, width=8, state="readonly", font=("Segoe UI", 10))
        self.tahun_combo.grid(row=0, column=1, sticky="w", padx=(0, 18))
        self.tahun_combo.bind("<<ComboboxSelected>>", lambda e: self._kemaskini_label_sasaran())

        ttk.Label(grid_frame, text="Bulan Potongan:", style="Bold.TLabel").grid(row=0, column=2, sticky="w", padx=(0, 6))
        self.bulan_combo = ttk.Combobox(grid_frame, textvariable=self.bulan_var, values=BULAN_MELAYU, width=14, state="readonly", font=("Segoe UI", 10))
        self.bulan_combo.grid(row=0, column=3, sticky="w", padx=(0, 18))
        self.bulan_combo.bind("<<ComboboxSelected>>", lambda e: self._kemaskini_label_sasaran())

        ttk.Label(grid_frame, text="Format Output:", style="Bold.TLabel").grid(row=0, column=4, sticky="w", padx=(0, 6))
        ttk.Label(grid_frame, text=".xlsx (Tetap)", foreground="#065F46", font=("Segoe UI", 10, "bold")).grid(row=0, column=5, sticky="w")

        ttk.Label(tarikh_box, textvariable=self.status_sasaran_var, foreground="#065F46", font=("Segoe UI", 9, "bold")).pack(anchor="w", pady=(8, 0))

        btn_frame = ttk.Frame(main_frame)
        btn_frame.pack(fill="x", pady=(0, 10))

        self.btn_mula = ttk.Button(
            btn_frame,
            text="▶  MULA PROSES OCR KE LEJER",
            style="Primary.TButton",
            command=self.mula_proses_thread,
        )
        self.btn_mula.pack(side="left", fill="x", expand=True, padx=(0, 8))

        self.btn_buka_out = ttk.Button(btn_frame, text="📂 Buka Folder Output", command=self.buka_folder_output)
        self.btn_buka_out.pack(side="left", padx=(0, 8), ipady=6)

        self.btn_laporan_akhir = ttk.Button(
            btn_frame,
            text="🖨 Cetak / PDF Ringkasan",
            command=self.buka_semula_laporan_terakhir,
            state="disabled",
        )
        self.btn_laporan_akhir.pack(side="left", padx=(0, 8), ipady=6)

        ttk.Button(btn_frame, text="⚙ Tetapan OCR", command=self.tetapkan_tesseract_manual).pack(side="right", ipady=6)

        anim_row = ttk.Frame(main_frame)
        anim_row.pack(fill="x", pady=(0, 10))

        self.progress = ttk.Progressbar(anim_row, mode="determinate", style="Green.Horizontal.TProgressbar")
        self.progress.pack(side="left", fill="x", expand=True, padx=(0, 10), pady=8)

        cat_box = ttk.Frame(anim_row)
        cat_box.pack(side="right")

        self.lbl_kucing_anim = tk.Label(
            cat_box,
            text="🐱" if not self._gif_frames else "",
            image=self._gif_frames[0] if self._gif_frames else None,
            font=("Segoe UI Emoji", 30),
            bg=self.green_panel,
            padx=10,
            pady=4,
            relief="groove",
            bd=2,
        )
        if self._gif_frames:
            self._gif_display_img = self._gif_frames[0]
        self.lbl_kucing_anim.pack(side="left")

        tk.Label(
            cat_box,
            textvariable=self._anim_label_var,
            font=("Segoe UI", 9, "bold italic"),
            bg=self.green_bg,
            fg=self.green_text,
            justify="left",
            wraplength=260,
        ).pack(side="left", padx=(8, 0))

        self.frame_notis_alert = tk.Frame(
            main_frame,
            bg="#FEE2E2",
            highlightbackground="#DC2626",
            highlightthickness=2,
            padx=10,
            pady=7,
        )
        tk.Frame(self.frame_notis_alert, bg="#DC2626", height=3).pack(fill="x", pady=(0, 5))
        banner_row = tk.Frame(self.frame_notis_alert, bg="#FEE2E2")
        banner_row.pack(fill="x")
        tk.Label(
            banner_row,
            textvariable=self.notis_alert_var,
            font=("Segoe UI", 9, "bold"),
            bg="#FEE2E2",
            fg="#991B1B",
            justify="left",
            anchor="w",
            wraplength=705,
        ).pack(side="left", fill="x", expand=True)
        tk.Button(
            banner_row,
            text="Buka Folder Output",
            font=("Segoe UI", 8, "bold"),
            bg="#DC2626",
            fg="#FFFFFF",
            activebackground="#B91C1C",
            padx=8,
            pady=2,
            command=self.buka_folder_output,
        ).pack(side="right", padx=(8, 0))
        self.frame_notis_alert.pack_forget()

        log_box = ttk.LabelFrame(main_frame, text=" Status, Semak Silang 3 Hala & Log Pemprosesan ", padding=8)
        log_box.pack(fill="both", expand=True)

        self.log_text = scrolledtext.ScrolledText(
            log_box, height=9, font=("Consolas", 9), state="disabled", bg="#F8FFFC", fg="#052E16"
        )
        self.log_text.pack(fill="both", expand=True)
        self.log_text.tag_configure("amaran_merah", foreground="#C00000", font=("Consolas", 9, "bold"))
        self.log_text.tag_configure("amaran_kuning", background="#FFF200", foreground="#1B1B1B", font=("Consolas", 9, "bold"))
        self.log_text.tag_configure("info_lejer", background="#D1FAE5", foreground="#065F46", font=("Consolas", 9, "bold"))

        ttk.Separator(main_frame, orient="horizontal").pack(fill="x", pady=(10, 6))

        footer_frame = ttk.Frame(main_frame)
        footer_frame.pack(fill="x")
        ttk.Label(footer_frame, text="Unit Kutipan Balik", style="FooterTitle.TLabel").pack(anchor="center")
        ttk.Label(footer_frame, text="Seksyen Kewangan dan Penguatkuasaan", style="FooterText.TLabel").pack(anchor="center")
        ttk.Label(footer_frame, text="Bahagian Biasiswa", style="FooterText.TLabel").pack(anchor="center")
        ttk.Label(footer_frame, text="Kementerian Pendidikan Tinggi", style="FooterTitle.TLabel").pack(anchor="center")

    def _kemaskini_label_sasaran(self):
        thn = self.tahun_var.get()
        bln = self.bulan_var.get()
        self.status_sasaran_var.set(
            f"Tempoh Rujukan: {bln} {thn}  |  Output: <NAMA MAJIKAN> <BULAN>{thn}.xlsx  |  Lajur: {', '.join(LEJER_COLUMNS)}"
        )

    def _set_banner_alert(self, mesej):
        def _upd():
            if mesej:
                self.notis_alert_var.set(mesej)
                if not self.frame_notis_alert.winfo_ismapped():
                    self.frame_notis_alert.pack(fill="x", pady=(0, 8), before=self.log_text.master)
            else:
                self.notis_alert_var.set("")
                if self.frame_notis_alert.winfo_ismapped():
                    self.frame_notis_alert.pack_forget()
        self.root.after(0, _upd)

    def log(self, mesej, tag=None):
        def _append():
            self.log_text.configure(state="normal")
            if tag:
                self.log_text.insert(tk.END, mesej + "\n", tag)
            else:
                self.log_text.insert(tk.END, mesej + "\n")
            self.log_text.see(tk.END)
            self.log_text.configure(state="disabled")
        self.root.after(0, _append)

    def _cari_fail_gif_kucing(self):
        nama_calon = ["CatRunning.gif", "cat.gif", "kucing.gif", "loading.gif", "BlueBearRunning.gif"]
        folder_calon = []
        if getattr(sys, "frozen", False) and hasattr(sys, "_MEIPASS"):
            folder_calon.append(sys._MEIPASS)
        folder_calon.extend([os.path.dirname(os.path.abspath(__file__)), os.getcwd(), DEFAULT_WORK_DIR, APPDATA_DIR])
        for fld in folder_calon:
            if not fld or not os.path.isdir(fld):
                continue
            for nc in nama_calon:
                p = os.path.join(fld, nc)
                if os.path.exists(p):
                    return os.path.normpath(p)
            try:
                for fname in os.listdir(fld):
                    if fname.lower().endswith(".gif"):
                        return os.path.normpath(os.path.join(fld, fname))
            except Exception:
                pass
        return ""

    def _muat_bingkai_gif(self, gif_path, target_h=72):
        frames, delays = [], []
        try:
            with Image.open(gif_path) as im:
                n_frames = getattr(im, "n_frames", 1)
                for i in range(n_frames):
                    im.seek(i)
                    rgba = im.convert("RGBA")
                    bbox = rgba.getbbox()
                    if bbox:
                        rgba = rgba.crop(bbox)
                    ratio = target_h / max(1, rgba.height)
                    new_w = max(1, int(round(rgba.width * ratio)))
                    resized = rgba.resize((new_w, target_h), Image.Resampling.LANCZOS)
                    bg = Image.new("RGBA", resized.size, (209, 250, 229, 255))
                    composed = Image.alpha_composite(bg, resized).convert("RGB")
                    buf = io.BytesIO()
                    composed.save(buf, format="PPM")
                    frames.append(tk.PhotoImage(data=buf.getvalue()))
                    delays.append(max(30, min(250, int(im.info.get("duration", 80)))))
        except Exception:
            frames, delays = [], []
        return frames, delays

    def _mula_animasi_kucing(self):
        def _start():
            self._anim_aktif = True
            self._anim_idx = 0
            self._anim_label_var.set(self._JENAKA_KUCING[0])
            if self._gif_frames:
                self._putarkan_bingkai_gif()
            else:
                self._putarkan_emoji_kucing()
        self.root.after(0, _start)

    def _putarkan_bingkai_gif(self):
        if not self._anim_aktif or not self._gif_frames:
            return
        frame = self._gif_frames[self._anim_idx % len(self._gif_frames)]
        self._gif_display_img = frame
        self.lbl_kucing_anim.configure(image=frame, text="")
        if self._anim_idx % 18 == 0:
            self._anim_label_var.set(self._JENAKA_KUCING[(self._anim_idx // 18) % len(self._JENAKA_KUCING)])
        delay = self._gif_delays[self._anim_idx % len(self._gif_delays)] if self._gif_delays else 80
        self._anim_idx += 1
        self._anim_after_id = self.root.after(delay, self._putarkan_bingkai_gif)

    def _putarkan_emoji_kucing(self):
        if not self._anim_aktif:
            return
        emo = ["🐱💨", "🐱👓", "🐱☕", "🐱🏋️"][self._anim_idx % 4]
        ayat = self._JENAKA_KUCING[self._anim_idx % len(self._JENAKA_KUCING)]
        self.lbl_kucing_anim.configure(image="", text=f"{emo} {'.' * ((self._anim_idx % 3) + 1)}")
        self._anim_label_var.set(ayat)
        self._anim_idx += 1
        self._anim_after_id = self.root.after(550, self._putarkan_emoji_kucing)

    def _henti_animasi_kucing(self, status_akhir="Selesai"):
        def _stop():
            self._anim_aktif = False
            if self._anim_after_id is not None:
                try:
                    self.root.after_cancel(self._anim_after_id)
                except Exception:
                    pass
                self._anim_after_id = None
            self._anim_label_var.set(f"{status_akhir} — Kucing dah boleh rehat 🐱")
            if self._gif_frames:
                self._gif_display_img = self._gif_frames[0]
                self.lbl_kucing_anim.configure(image=self._gif_display_img, text="")
            else:
                self.lbl_kucing_anim.configure(image="", text="🐱")
        self.root.after(0, _stop)

    def pilih_folder_pdf(self):
        dipilih = filedialog.askdirectory(title="Pilih Folder Fail PDF Sumber Majikan", initialdir=self.folder_pdf_var.get())
        if dipilih:
            self.folder_pdf_var.set(os.path.normpath(dipilih))
            self.log(f"[INFO] Folder Input PDF dipilih: {self.folder_pdf_var.get()}")

    def pilih_folder_output(self):
        dipilih = filedialog.askdirectory(title="Pilih Folder Output Lejer (.xlsx)", initialdir=self.folder_output_var.get())
        if dipilih:
            self.folder_output_var.set(os.path.normpath(dipilih))
            self.log(f"[INFO] Folder Output Lejer dipilih: {self.folder_output_var.get()}")

    def simpan_lokasi_manual(self):
        simpan_tetapan_ke_fail(self.folder_pdf_var.get(), self.folder_output_var.get(), self.tesseract_path)
        messagebox.showinfo("Tetapan Disimpan", f"Tetapan disimpan:\nInput PDF: {self.folder_pdf_var.get()}\nOutput: {self.folder_output_var.get()}")

    def reset_lokasi_lalai(self):
        pastikan_folder_lalai()
        self.folder_pdf_var.set(DEFAULT_WORK_DIR)
        self.folder_output_var.set(DEFAULT_WORK_DIR)
        simpan_tetapan_ke_fail(DEFAULT_WORK_DIR, DEFAULT_WORK_DIR, self.tesseract_path)
        self.log(f"[RESET] Lokasi ditetapkan semula ke {DEFAULT_WORK_DIR}")

    def reset_sejarah_pdf(self):
        if os.path.exists(HISTORY_FILE):
            os.remove(HISTORY_FILE)
        if os.path.exists(OCR_CACHE_DIR):
            shutil.rmtree(OCR_CACHE_DIR, ignore_errors=True)
        self.log("[RESET] Sejarah imbasan PDF & cache OCR dikosongkan.")
        messagebox.showinfo("Sejarah Dikosongkan", "Rekod sejarah imbasan PDF telah dikosongkan.")

    def tetapkan_tesseract_manual(self):
        exe_path = filedialog.askopenfilename(title="Pilih tesseract.exe", filetypes=[("Executable", "tesseract.exe"), ("All files", "*.*")])
        if exe_path:
            self.tesseract_path = os.path.normpath(exe_path)
            simpan_tetapan_ke_fail(self.folder_pdf_var.get(), self.folder_output_var.get(), self.tesseract_path)
            self.log(f"[INFO] Laluan Tesseract dikemas kini: {self.tesseract_path}")

    def buka_folder_output(self):
        os.makedirs(self.folder_output_var.get(), exist_ok=True)
        os.startfile(self.folder_output_var.get())

    def buka_folder_log(self):
        os.makedirs(LOG_DIR, exist_ok=True)
        os.startfile(LOG_DIR)

    def simpan_log_ke_fail(self, label_sesi):
        try:
            os.makedirs(LOG_DIR, exist_ok=True)
            cap = datetime.now().strftime("%Y%m%d_%H%M%S")
            bersih = re.sub(r"[^A-Za-z0-9_-]+", "_", label_sesi)[:45]
            laluan = os.path.join(LOG_DIR, f"lejer_log_{cap}_{bersih}.txt")
            ev = threading.Event()

            def _tulis():
                try:
                    self.log_text.configure(state="normal")
                    isi = self.log_text.get("1.0", tk.END)
                    self.log_text.configure(state="disabled")
                    with open(laluan, "w", encoding="utf-8") as f:
                        f.write(isi)
                finally:
                    ev.set()

            self.root.after(0, _tulis)
            ev.wait(timeout=3.0)
            self.log(f"\n[LOG DISIMPAN] {laluan}")
            return laluan
        except Exception:
            return ""

    def _bersihkan_teks_untuk_pdf(self, teks):
        if not teks:
            return ""
        peta_simbol = {
            "✔": "[OK]", "⚠": "[!]", "•": "-", "↻": "[KEMAS KINI]", "↺": "[RESET]",
            "🗑": "[PADAM]", "▶": ">", "📂": "", "📄": "", "💾": "", "🔄": "",
            "⚙": "", "🖨": "", "🐱": "", "🐻": "", "💨": "", "👓": "", "☕": "",
            "🏋️": "", "💤": "", "—": "-", "–": "-",
        }
        hasil = teks
        for asal, ganti in peta_simbol.items():
            hasil = hasil.replace(asal, ganti)
        return hasil.encode("latin-1", errors="replace").decode("latin-1")

    def _jana_pdf_ringkasan(self, laluan_pdf, tajuk_ringkasan, teks_ringkasan, sertakan_log=False, teks_log=""):
        doc = fitz.open()
        page_w, page_h = 842, 595
        margin_x, margin_top, margin_bottom = 36, 36, 38
        baris = self._bersihkan_teks_untuk_pdf(teks_ringkasan).splitlines()
        if sertakan_log and teks_log.strip():
            baris.extend(["", "=" * 96, "LAMPIRAN: LOG PEMPROSESAN PENUH", "=" * 96])
            baris.extend(self._bersihkan_teks_untuk_pdf(teks_log).splitlines())

        idx = 0
        muka = 1
        while idx < max(1, len(baris)):
            page = doc.new_page(width=page_w, height=page_h)
            hdr = fitz.Rect(margin_x, margin_top, page_w - margin_x, margin_top + 42)
            page.draw_rect(hdr, color=(0.20, 0.72, 0.50), fill=(0.90, 0.99, 0.95), width=1.0)
            page.insert_text(
                fitz.Point(margin_x + 12, margin_top + 18),
                self._bersihkan_teks_untuk_pdf(tajuk_ringkasan),
                fontname="helv",
                fontsize=11.5,
                color=(0.02, 0.35, 0.25),
            )
            page.insert_text(
                fitz.Point(margin_x + 12, margin_top + 33),
                f"Projek: {PROJECT_CODE} ({APP_VERSION}) | Dijana: {datetime.now().strftime('%d/%m/%Y %I:%M %p')}",
                fontname="helv",
                fontsize=8.2,
                color=(0.04, 0.42, 0.30),
            )

            y = margin_top + 60
            while idx < len(baris) and (y + 11.2) <= (page_h - margin_bottom):
                b = baris[idx]
                if len(b) > 130:
                    baris.insert(idx + 1, "    " + b[130:])
                    b = b[:130]
                if any(k in b for k in ("ALERT", "AMARAN", "TIDAK SEPADAN", "TIDAK DIKESAN")):
                    page.draw_rect(fitz.Rect(margin_x + 2, y - 8.5, page_w - margin_x - 2, y + 2.8), color=None, fill=(1.0, 0.96, 0.80))
                page.insert_text(fitz.Point(margin_x + 6, y), b, fontname="cour", fontsize=8.3, color=(0.05, 0.15, 0.10))
                y += 11.2
                idx += 1

            page.insert_text(fitz.Point(margin_x, page_h - 14), "Unit Kutipan Balik | Bahagian Biasiswa, KPT", fontname="helv", fontsize=7.8, color=(0.06, 0.37, 0.27))
            page.insert_text(fitz.Point(page_w - margin_x - 75, page_h - 14), f"Muka Surat {muka}", fontname="helv", fontsize=7.8, color=(0.06, 0.37, 0.27))
            muka += 1
            if not baris:
                break

        os.makedirs(os.path.dirname(os.path.abspath(laluan_pdf)), exist_ok=True)
        doc.save(laluan_pdf)
        doc.close()
        return laluan_pdf

    def _simpan_pdf_dari_popup(self, parent_win, tajuk_ringkasan, teks_ringkasan, sertakan_log, teks_log):
        os.makedirs(LAPORAN_DIR, exist_ok=True)
        laluan = filedialog.asksaveasfilename(
            parent=parent_win,
            title="Simpan Laporan Ringkasan Lejer Sebagai PDF",
            initialdir=self.folder_output_var.get(),
            initialfile=f"Laporan_{PROJECT_CODE}.pdf",
            defaultextension=".pdf",
            filetypes=[("Fail PDF", "*.pdf"), ("Semua Fail", "*.*")],
        )
        if not laluan:
            return
        self._jana_pdf_ringkasan(laluan, tajuk_ringkasan, teks_ringkasan, sertakan_log, teks_log)
        if messagebox.askyesno("PDF Disimpan", f"Fail PDF berjaya dijana:\n{laluan}\n\nBuka fail PDF sekarang?", parent=parent_win):
            os.startfile(laluan)

    def _cetak_dari_popup(self, parent_win, tajuk_ringkasan, teks_ringkasan, sertakan_log, teks_log):
        os.makedirs(LAPORAN_DIR, exist_ok=True)
        cap = datetime.now().strftime("%Y%m%d_%H%M%S")
        laluan_pdf = os.path.join(LAPORAN_DIR, f"Cetak_{PROJECT_CODE}_{cap}.pdf")
        self._jana_pdf_ringkasan(laluan_pdf, tajuk_ringkasan, teks_ringkasan, sertakan_log, teks_log)
        try:
            os.startfile(laluan_pdf, "print")
            messagebox.showinfo("Arahan Cetak Dihantar", f"Laporan dihantar ke pencetak lalai.\nPDF: {laluan_pdf}", parent=parent_win)
        except OSError:
            pil = messagebox.askyesnocancel(
                "Kaedah Cetakan Pencetak",
                "Pembaca PDF lalai memerlukan pratonton untuk memilih pencetak.\n\n"
                "• [Yes] Buka Pratonton PDF (tekan Ctrl+P untuk pilih Printer)\n"
                "• [No] Cetak terus teks ke pencetak lalai melalui Notepad\n"
                "• [Cancel] Batal",
                parent=parent_win,
            )
            if pil is None:
                return
            if pil:
                try:
                    os.startfile(laluan_pdf)
                except Exception:
                    webbrowser.open(f"file:///{laluan_pdf.replace(os.sep, '/')}")
            else:
                txt_p = os.path.join(tempfile.gettempdir(), f"Cetak_{PROJECT_CODE}_{cap}.txt")
                gabung = teks_ringkasan + ("\n\n" + teks_log if (sertakan_log and teks_log) else "")
                with open(txt_p, "w", encoding="utf-8-sig") as f:
                    f.write(gabung)
                subprocess.Popen(["notepad.exe", "/p", txt_p])

    def buka_semula_laporan_terakhir(self):
        if not self._laporan_terakhir:
            messagebox.showinfo("Tiada Laporan", "Belum ada laporan dijana dalam sesi ini.")
            return
        d = self._laporan_terakhir
        self._tunjuk_ringkasan_akhir(d["tajuk"], d["teks"], d["log_teks"])

    def _tunjuk_ringkasan_akhir(self, tajuk, teks_ringkasan, teks_log=""):
        self._laporan_terakhir = {"tajuk": tajuk, "teks": teks_ringkasan, "log_teks": teks_log}

        def _open():
            self.btn_laporan_akhir.configure(state="normal")
            win = tk.Toplevel(self.root)
            win.title(tajuk)
            win.geometry("940x610")
            win.configure(bg=self.green_bg)
            win.transient(self.root)
            win.grab_set()

            hdr = tk.Frame(win, bg="#A7F3D0", padx=14, pady=8)
            hdr.pack(fill="x")
            tk.Label(hdr, text=f"✔  {tajuk}", font=("Segoe UI", 11, "bold"), bg="#A7F3D0", fg="#064E3B").pack(side="left")
            tk.Label(hdr, text="Boleh Simpan PDF atau Cetak Terus di bawah", font=("Segoe UI", 8, "italic"), bg="#A7F3D0", fg="#065F46").pack(side="right")

            body = tk.Frame(win, bg=self.green_bg, padx=14, pady=10)
            body.pack(fill="both", expand=True)
            txt = scrolledtext.ScrolledText(body, font=("Consolas", 9), bg="#F8FFFC", fg="#052E16", wrap="none", relief="solid", bd=1)
            txt.pack(fill="both", expand=True)
            txt.insert(tk.END, teks_ringkasan)
            txt.configure(state="disabled")

            bar = tk.Frame(win, bg=self.green_bg, padx=14, pady=10)
            bar.pack(fill="x")
            sertakan_var = tk.BooleanVar(value=False)
            tk.Checkbutton(
                bar, text="Sertakan lampiran Log Penuh dalam PDF / Cetakan",
                variable=sertakan_var, bg=self.green_bg, fg="#064E3B",
                activebackground=self.green_bg, font=("Segoe UI", 9),
            ).pack(side="left")
            tk.Button(bar, text="OK", width=12, font=("Segoe UI", 9, "bold"), bg="#34D399", fg="#022C22", activebackground="#10B981", command=win.destroy).pack(side="right")
            tk.Button(bar, text="🖨 Cetak (Printer)", width=18, font=("Segoe UI", 9, "bold"), bg="#FFE082", fg="#3E2723", activebackground="#FFD54F", command=lambda: self._cetak_dari_popup(win, tajuk, teks_ringkasan, sertakan_var.get(), teks_log)).pack(side="right", padx=(0, 8))
            tk.Button(bar, text="📄 Simpan PDF...", width=18, font=("Segoe UI", 9, "bold"), bg="#6EE7B7", fg="#022C22", activebackground="#34D399", command=lambda: self._simpan_pdf_dari_popup(win, tajuk, teks_ringkasan, sertakan_var.get(), teks_log)).pack(side="right", padx=(0, 8))

            win.update_idletasks()
            x = self.root.winfo_x() + max(0, (self.root.winfo_width() - win.winfo_width()) // 2)
            y = self.root.winfo_y() + max(0, (self.root.winfo_height() - win.winfo_height()) // 2)
            win.geometry(f"+{x}+{y}")
            win.wait_window()

        self.root.after(0, _open)

    def mula_proses_thread(self):
        folder_pdf = self.folder_pdf_var.get()
        folder_out = self.folder_output_var.get()
        tahun_ui = self.tahun_var.get()
        bulan_ui = self.bulan_var.get()
        ext_out = ".xlsx"

        if not os.path.exists(folder_pdf):
            messagebox.showerror("Ralat Folder PDF", f"Folder PDF tidak dijumpai:\n{folder_pdf}")
            return

        if not self.tesseract_path or not os.path.exists(self.tesseract_path):
            messagebox.showerror("Tesseract OCR Diperlukan", "tesseract.exe tidak dijumpai. Sila klik 'Tetapan OCR'.")
            return

        pytesseract.pytesseract.tesseract_cmd = self.tesseract_path
        self.btn_mula.configure(state="disabled")
        self.progress["value"] = 0
        self._set_banner_alert("")
        self.log_text.configure(state="normal")
        self.log_text.delete(1.0, tk.END)
        self.log_text.configure(state="disabled")

        self._mula_animasi_kucing()
        threading.Thread(
            target=self.jalankan_proses_lejer,
            args=(folder_pdf, folder_out, tahun_ui, bulan_ui, ext_out),
            daemon=True,
        ).start()

    def jalankan_proses_lejer(self, folder_pdf, folder_out, tahun_ui, bulan_ui, ext_out):
        semua_alerts_banner = []
        fail_dijana_senarai = []
        ringkasan_jadual_senarai = []
        try:
            pdf_files = sorted([f for f in os.listdir(folder_pdf) if f.lower().endswith(".pdf")])
            if not pdf_files:
                self.log("[INFO] Tiada fail PDF dijumpai dalam folder input.")
                self.simpan_log_ke_fail(f"{bulan_ui}_{tahun_ui}")
                self.root.after(0, lambda: messagebox.showinfo("Tiada PDF", "Tiada fail PDF dijumpai dalam folder input."))
                return

            os.makedirs(folder_out, exist_ok=True)
            rekod_sejarah = muat_rekod_fail()
            total = len(pdf_files)

            for idx, pdf_name in enumerate(pdf_files, start=1):
                full_pdf = os.path.join(folder_pdf, pdf_name)
                st_pdf = os.stat(full_pdf)
                cached = muat_cache_pdf(full_pdf, st_pdf)

                if cached is not None:
                    self.log(f"[{idx}/{total}] Cache OCR pantas ({CACHE_SCHEMA}): {pdf_name} ({len(cached)} hlm.)")
                    pages_data = [{"page_num": c.get("page_num", i + 1), "text": c.get("text") or "", "img": None} for i, c in enumerate(cached)]
                else:
                    self.log(f"[{idx}/{total}] Membaca PDF sumber: {pdf_name}")
                    doc = fitz.open(full_pdf)
                    pages_data = []
                    for p_num, page in enumerate(doc, start=1):
                        txt = page.get_text() or ""
                        img = None
                        if len(txt.strip()) < 30:
                            self.log(f"    -> Menjalankan OCR pintar (300 DPI + auto-orientasi) pada Halaman {p_num}...")
                            pix = page.get_pixmap(dpi=300)
                            img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
                            txt, img, _ = _ocr_pintar_auto_orientasi(img, log_fn=self.log, page_num=p_num)
                        pages_data.append({"page_num": p_num, "text": txt, "img": img})
                    doc.close()
                    simpan_cache_pdf(full_pdf, st_pdf, pages_data)

                full_upper = "\n".join((p.get("text") or "").upper() for p in pages_data if (p.get("text") or "").strip())
                meta = parse_nama_dan_bulan_fail_pdf(pdf_name, full_upper, tahun_lalai=tahun_ui)
                nama_majikan = meta["nama_majikan"]
                bulan_kod = meta["bulan_kod"]
                label_fail_bulan = meta["label_fail_bulan"]
                tahun_sah = meta["tahun"]

                perihal_rasmi = f"APG {nama_majikan} {bulan_kod}/{tahun_sah}"
                nama_fail_out = f"{nama_majikan} {label_fail_bulan}{tahun_sah}.xlsx"
                laluan_out_calon = os.path.join(folder_out, nama_fail_out)

                komponen_dikesan = set()
                teks_penyata_semua = []
                teks_emel_semua = []
                teks_jadual_semua = []
                records = []
                senarai_total_majikan = []

                for p in pages_data:
                    u_txt = (p.get("text") or "").upper()
                    jenis = klasifikasi_halaman_lejer(u_txt)
                    if jenis == "KOSONG":
                        continue
                    komponen_dikesan.add(jenis)
                    if jenis == "PENYATA_BANK":
                        teks_penyata_semua.append(u_txt)
                    elif jenis == "EMEL_MEMO":
                        teks_emel_semua.append(u_txt)
                    elif jenis == "JADUAL_PEMINJAM":
                        teks_jadual_semua.append(u_txt)

                # Ekstrak maklumat Baucar EFT / E-mel terlebih dahulu (No. EFT, Amaun EFT, Tarikh Bank Proses)
                tarikh_eft_iso, no_eft_list, amaun_eft = ekstrak_info_baucar_eft_dan_emel("\n".join(teks_emel_semua))

                # Ekstrak rekod subsidiari sementara untuk mengetahui jumlah sasaran sebelum semak penyata bank
                rekod_sementara = []
                for p in pages_data:
                    u_txt = (p.get("text") or "").upper()
                    if klasifikasi_halaman_lejer(u_txt) == "JADUAL_PEMINJAM":
                        recs_hlm, tot_majikan_hlm = ekstrak_subsidiari_dan_total_majikan(
                            u_txt,
                            perihal_default=perihal_rasmi,
                            tarikh_bayar_default="",
                            cara_bayar_default="PG",
                        )
                        rekod_sementara.extend(recs_hlm)
                        if tot_majikan_hlm is not None and tot_majikan_hlm > 0:
                            senarai_total_majikan.append(tot_majikan_hlm)

                # Nyah-pendua mengikut NOKP
                kp_unik_set = set()
                for r in rekod_sementara:
                    if r["NOKP"] not in kp_unik_set:
                        kp_unik_set.add(r["NOKP"])
                        records.append(r)

                jum_kredit_awal = round(sum(float(r.get("KREDIT", 0.0) or 0.0) for r in records), 2)
                total_jadual_tersurat = max(senarai_total_majikan) if senarai_total_majikan else None
                total_majikan_jadual, _ = ekstrak_amaun_majikan_dari_emel_dan_jadual(
                    "\n".join(teks_emel_semua),
                    "\n".join(teks_jadual_semua),
                    total_jadual_tersurat=total_jadual_tersurat,
                    amaun_eft=amaun_eft,
                )

                sasaran_semak_bank = total_majikan_jadual if total_majikan_jadual is not None else (jum_kredit_awal if jum_kredit_awal > 0 else None)
                tarikh_bank_iso, amaun_bank_list = ekstrak_semak_silang_penyata_bank(
                    "\n".join(teks_penyata_semua),
                    nama_majikan,
                    bulan_kod,
                    tahun_sah,
                    no_eft_list=no_eft_list,
                    amaun_sasaran=sasaran_semak_bank,
                )

                tkh_bayar_default = tarikh_bank_iso or tarikh_eft_iso or f"{tahun_sah}-{bulan_kod}-28"
                for r in records:
                    r["TKHBAYAR"] = tkh_bayar_default

                # 1) Semakan 3 komponen wajib dalam PDF sumber (tetap jana output)
                komponen_wajib = {"EMEL_MEMO", "JADUAL_PEMINJAM", "PENYATA_BANK"}
                komponen_hilang = sorted(komponen_wajib - komponen_dikesan)
                if komponen_hilang:
                    msg_komp = (
                        f"[ALERT KOMPONEN PDF] {pdf_name}: Komponen belum dikesan: {', '.join(komponen_hilang)} "
                        f"(Dikesan: {', '.join(sorted(komponen_dikesan)) or 'Tiada'}). Sila semak manual (output tetap dijana)."
                    )
                    self.log(msg_komp, "amaran_merah")
                    semua_alerts_banner.append(msg_komp)

                # 2) Semakan No. K/P 12 digit (tetap jana output)
                kp_invalid = []
                for idx_r, r in enumerate(records, start=2):
                    s_kp = str(r.get("NOKP") or "").strip()
                    if len(s_kp) != 12 or not s_kp.isdigit():
                        status_len = "KURANG" if len(s_kp) < 12 else "TERLEBIH"
                        kp_invalid.append((idx_r, s_kp, r.get("NAMA_RUJUKAN", "")))
                        self.log(
                            f"    [ALERT NO. KP] Baris Excel {idx_r}: NOKP '{s_kp}' ({len(s_kp)} digit — {status_len} 12 digit) | {r.get('NAMA_RUJUKAN', '')}",
                            "amaran_merah",
                        )

                # 3) Semak Silang Tiga Hala: Hasil Tambah Individu vs Jumlah Sumber Input (Jadual/EFT) vs Penyata Bank
                jum_kredit_lejer = round(sum(float(r.get("KREDIT", 0.0) or 0.0) for r in records), 2)

                if not records:
                    msg_kosong = f"[ALERT TIADA REKOD] {pdf_name}: Tiada baris peminjam berjaya diekstrak. Sila semak manual (output tetap dijana)."
                    self.log(msg_kosong, "amaran_merah")
                    semua_alerts_banner.append(msg_kosong)

                padan_sumber = True
                if total_majikan_jadual is not None:
                    if abs(jum_kredit_lejer - total_majikan_jadual) > 0.05:
                        padan_sumber = False
                        msg_tot_jad = (
                            f"[ALERT JUMLAH TIDAK SEPADAN] {pdf_name}: Jumlah janaan RM {jum_kredit_lejer:,.2f} "
                            f"tidak sepadan dengan jumlah sumber input RM {total_majikan_jadual:,.2f}. "
                            f"Sila semak & laraskan secara manual di Excel (output tetap dijana)."
                        )
                        self.log(msg_tot_jad, "amaran_merah")
                        semua_alerts_banner.append(msg_tot_jad)
                    else:
                        self.log(
                            f"    [SEMAK JUMLAH PADAN] Jumlah janaan {len(records)} pekerja (RM {jum_kredit_lejer:,.2f}) == Jumlah sumber input (RM {total_majikan_jadual:,.2f})",
                            "info_lejer",
                        )

                sepadan_bank = any(abs(jum_kredit_lejer - a_b) <= 0.05 for a_b in amaun_bank_list) if amaun_bank_list else False
                padan_bank_atau_tiada_ralat = True
                if amaun_bank_list and not sepadan_bank:
                    padan_bank_atau_tiada_ralat = False
                    msg_bank = (
                        f"[ALERT SEMAK SILANG BANK] {pdf_name}: Jumlah janaan RM {jum_kredit_lejer:,.2f} "
                        f"tidak sepadan dengan amaun penyata bank {amaun_bank_list} (Tkh Bayar: {tkh_bayar_default}). "
                        f"Sila semak & laraskan secara manual di Excel (output tetap dijana)."
                    )
                    self.log(msg_bank, "amaran_merah")
                    semua_alerts_banner.append(msg_bank)
                    status_bank_str = f"TIDAK SEPADAN BANK ({amaun_bank_list})"
                elif not amaun_bank_list:
                    self.log(
                        f"    [INFO SEMAK SILANG] Tiada amaun padanan langsung pada penyata bank; TKHBAYAR='{tkh_bayar_default}' | Jumlah janaan=RM {jum_kredit_lejer:,.2f}",
                        "info_lejer",
                    )
                    status_bank_str = "SEMAK MANUAL PENYATA"
                else:
                    self.log(
                        f"    [SEMAK SILANG BANK PADAN] Jumlah janaan RM {jum_kredit_lejer:,.2f} == Penyata Bank | TKHBAYAR={tkh_bayar_default}",
                        "info_lejer",
                    )
                    status_bank_str = f"PADAN (RM {jum_kredit_lejer:,.2f})"

                if kp_invalid:
                    semua_alerts_banner.append(
                        f"[ALERT NOKP] {pdf_name}: {len(kp_invalid)} rekod mempunyai NOKP bukan 12 digit. Sila semak manual di Excel (output tetap dijana)."
                    )

                jumlah_keseluruhan_padan = padan_sumber and padan_bank_atau_tiada_ralat
                ref_indiv_arg = None
                # Hanya tetapkan amaun rujukan seragam jika kesemua rekod memang dijangka seragam DAN jumlah keseluruhan tidak padan
                if not jumlah_keseluruhan_padan and total_majikan_jadual is not None and len(records) > 0:
                    bahagi = round(float(total_majikan_jadual) / len(records), 2)
                    if abs(bahagi * len(records) - float(total_majikan_jadual)) <= 0.05:
                        ref_indiv_arg = bahagi

                laluan_tersimpan, nota_fmt = tulis_fail_lejer_xlsx(
                    laluan_out_calon,
                    records,
                    LEJER_COLUMNS,
                    amaun_rujukan_individu=ref_indiv_arg,
                    jumlah_keseluruhan_padan=jumlah_keseluruhan_padan,
                )
                fail_dijana_senarai.append(laluan_tersimpan)

                rekod_sejarah[os.path.normcase(full_pdf)] = {
                    "size": st_pdf.st_size,
                    "mtime": st_pdf.st_mtime,
                    "output": os.path.basename(laluan_tersimpan),
                    "last_processed": datetime.now().isoformat(),
                }

                str_tot_maj = f"RM {total_majikan_jadual:,.2f}" if total_majikan_jadual is not None else "Tiada dinyatakan"
                ringkasan_jadual_senarai.append(
                    f"  • Fail Output      : {os.path.basename(laluan_tersimpan)}\n"
                    f"    Majikan          : {nama_majikan} | Tempoh: {bulan_kod}/{tahun_sah} | PERIHAL: {perihal_rasmi}\n"
                    f"    Subsidiari       : {len(records)} pekerja | Jumlah Janaan: RM {jum_kredit_lejer:,.2f} | Jumlah Sumber Input: {str_tot_maj}\n"
                    f"    Semak Silang Bank: {status_bank_str} | TKHBAYAR: {tkh_bayar_default} | Komponen PDF: {len(komponen_dikesan)}/3 | Alert NOKP: {len(kp_invalid)}"
                )

                self.log(
                    f"  ✔ OUTPUT DIJANA: {os.path.basename(laluan_tersimpan)} | {len(records)} rekod | "
                    f"PERIHAL='{perihal_rasmi}' | Jumlah Janaan=RM {jum_kredit_lejer:,.2f}",
                    "info_lejer",
                )
                if nota_fmt:
                    self.log(f"    [NOTA FORMAT] {nota_fmt}", "amaran_kuning")

                self.root.after(0, lambda v=(idx / total) * 100: self.progress.configure(value=v))

            simpan_rekod_fail(rekod_sejarah)

            if semua_alerts_banner:
                self._set_banner_alert("🚨 ALERT MERAH — CROSS-CHECK / DATA PERLU SEMAK MANUAL (OUTPUT TETAP DIJANA): " + " | ".join(semua_alerts_banner[:2]))
            else:
                self._set_banner_alert("")

            laluan_log = self.simpan_log_ke_fail(f"{bulan_ui}_{tahun_ui}")
            teks_log_penuh = ""
            if laluan_log and os.path.exists(laluan_log):
                with open(laluan_log, "r", encoding="utf-8") as f_l:
                    teks_log_penuh = f_l.read()

            teks_ringkasan = (
                f"PROJEK        : {PROJECT_CODE} ({APP_VERSION})\n"
                f"FOLDER INPUT  : {folder_pdf}\n"
                f"FOLDER OUTPUT : {folder_out}\n"
                f"FAIL DIJANA   : {len(fail_dijana_senarai)} fail lejer (.xlsx)\n"
                + ("=" * 92) + "\n"
                + "\n\n".join(ringkasan_jadual_senarai)
                + "\n" + ("=" * 92)
                + (
                    "\n\nSENARAI ALERT UNTUK TINDAKAN MANUAL (OUTPUT TETAP DIJANA):\n"
                    + "\n".join(f"• {al}" for al in semua_alerts_banner)
                    if semua_alerts_banner
                    else "\n\n✔ STATUS SEMAK SILANG 3 HALA: Komponen lengkap (3/3), semua NOKP 12 digit, hasil tambah subsidiari == jumlah sumber input == penyata bank."
                )
            )
            self._tunjuk_ringkasan_akhir(f"Eksport Lejer Berjaya — {PROJECT_CODE}", teks_ringkasan, teks_log_penuh)

        except Exception as exc:
            self.log(f"\n[RALAT SISTEM] {exc}", "amaran_merah")
            self.simpan_log_ke_fail(f"{bulan_ui}_{tahun_ui}")
            self.root.after(0, lambda: messagebox.showerror("Ralat", str(exc)))
        finally:
            self._henti_animasi_kucing("Selesai")
            self.root.after(0, lambda: self.btn_mula.configure(state="normal"))


if __name__ == "__main__":
    root = tk.Tk()
    app = Ocr2LejerApp(root)
    root.mainloop()
