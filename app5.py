"""
SI-KINERJA – Dashboard Kinerja Dosen Prodi Sistem Informasi, Universitas Trisakti
Menjawab 6 pertanyaan analitik (pola akreditasi TS-2 / TS-1 / TS):
  1. PkM & penelitian yang mendapat HKI per TS (jumlah & persen) + PkM yang diadopsi
  2. Publikasi DTPR per TS menurut 7 kategori jurnal (IB, I, Sinta 1–4, T) + persen terakreditasi
  3. Jumlah sitasi menurut tingkat + publikasi / dosen yang paling banyak disitasi
  4. Dana penelitian per TS (internal vs eksternal) + usulan biaya PkM
  5. Jumlah & nama DTPR yang memiliki penelitian, PkM, publikasi, dan HKI
  6. Kegiatan penelitian, PkM, publikasi, dan HKI setiap dosen (portofolio)
  7. Berapa kali setiap DTPR menjadi ketua penelitian dan PkM per TS (tambahan)

DATA TIDAK DISIMPAN DI KODE INI. Data dimasukkan sendiri lewat sidebar:
  • Excel (.xlsx) – satu file berisi beberapa sheet, atau
  • CSV (.csv)   – satu tabel per file (boleh upload beberapa file sekaligus).
Setiap tabel dicari dari judul kolomnya, jadi urutan sheet/file, posisi tabel, dan sel yang digabung tidak masalah:
  • PKM1 (rekap DTPR)              : kolom "Nama DTPR" + "Nomer PKM yang mendapat HKI / Diadopsi"
  • PKM2 (data PkM)                : kolom "Judul Pengabdian" (kolom "Ketua" sebelum "Nama" tim bila ada)
  • Jumlah PKM (ringkasan)         : sel "TS-2 / TS-1 / TS" + tahun, "Jumlah PKM yang mendapatkan HKI", dst.
  • Jumlah penelitian per dosen    : kolom "Nama Dosen" + "Total Penelitian"
  • Data Laporan Penelitian        : kolom "Judul Penelitian" (kolom "Ketua" sebelum "Dosen" bila ada)
  • Tabel 3.C.2 Publikasi Penelitian: kolom "Judul Publikasi"
Isi yang salah format dirapikan otomatis bila aman, dan semuanya dicatat di halaman "Cek Data".
Kolom NIDN/NIM/NIK dihiraukan. Baris "Jumlah"/"TOTAL" di bawah tabel tidak dihitung sebagai data.

Jalankan:  streamlit run app.py
"""

import csv
import html as html_lib
import io
import re
from collections import Counter
from datetime import date, datetime
from difflib import SequenceMatcher

import openpyxl
import pandas as pd
import plotly.express as px
import streamlit as st
import streamlit.components.v1 as components
from openpyxl.utils import get_column_letter

URUT_TS = ["TS-2", "TS-1", "TS"]
LABEL_TS = {"ts2": "TS-2", "ts1": "TS-1", "ts": "TS"}
WARNA_TS = {"TS-2": "#9DB7DA", "TS-1": "#4C78A8", "TS": "#1F3B66"}
OTOMATIS, PERLU_CEK = "Diperbaiki otomatis", "Perlu dicek"


# ---------------------------------------------------------------------------
# Alat bantu umum
# ---------------------------------------------------------------------------
def norm(v) -> str:
    """Teks dinormalkan: huruf kecil, spasi/enter dirapikan."""
    return re.sub(r"\s+", " ", str(v)).strip().lower() if v is not None else ""


def ts_kunci(v) -> str:
    """'TS-2', 'TS 2', 'ts–2' -> 'ts2' (untuk mencocokkan judul kolom TS)."""
    return re.sub(r"[\s\-–_.]", "", norm(v))


def angka_bulat(v):
    """Angka bulat dari sel (int/float/teks angka); selain itu None."""
    if isinstance(v, bool) or v is None or isinstance(v, (datetime, date)):
        return None
    try:
        f = float(str(v).strip().replace(",", ".")) if isinstance(v, str) else float(v)
    except ValueError:
        return None
    return int(f) if f == int(f) else None


def adalah_angka(v) -> bool:
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def kosong(v) -> bool:
    return v is None or (isinstance(v, str) and v.strip() in ("", "-"))


def tampil_asli(v) -> str:
    if v is None:
        return "(kosong)"
    if isinstance(v, (datetime, date)):
        return f"{v:%d-%m-%Y} (tanggal)"
    if isinstance(v, float) and v == int(v):
        return str(int(v))  # 3.17e+15 ditampilkan utuh: 3170000000000000
    return str(v)


def jenis_nilai(v) -> str:
    """Jenis isi sel untuk tabel 'Tipe data per kolom'."""
    if v is None or (isinstance(v, str) and not v.strip()):
        return "Kosong"
    if isinstance(v, (datetime, date)):
        return "Tanggal"
    if adalah_angka(v):
        return "Angka"
    s = str(v).strip()
    if re.search(r"\d", s) and "rp" in s.lower():
        return "Teks nominal (Rp)"
    if re.fullmatch(r"[\d\s.,\-/+eE]+", s):
        return "Teks berisi angka"
    huruf = re.sub(r"[^A-Za-z]", "", s)
    if not huruf:
        return "Teks simbol (mis. - / ✓)"
    if huruf.isupper():
        return "Teks HURUF BESAR"
    if huruf.islower():
        return "teks huruf kecil"
    return "Teks Campuran"


class Konteks:
    """Mencatat temuan (sel bermasalah) dan profil tipe data untuk satu sheet."""

    def __init__(self, nama_file, sheet):
        self.nama_file, self.sheet = nama_file, sheet
        self.catatan, self.profil, self.pesan = [], Counter(), []

    def sel(self, r, c):
        return f"{self.sheet}!{get_column_letter(c)}{r}" if c else f"{self.sheet}!baris {r}"

    def catat(self, r, c, tabel, kolom, asli, dibaca, masalah, otomatis):
        self.catatan.append({"File": self.nama_file, "Sel": self.sel(r, c), "Tabel": tabel, "Kolom": kolom,
                             "Isi asli": tampil_asli(asli), "Dibaca sebagai": str(dibaca), "Masalah": masalah,
                             "Tindakan": OTOMATIS if otomatis else PERLU_CEK})

    def lihat(self, tabel, kolom, v):
        self.profil[(self.nama_file, self.sheet, tabel, kolom, jenis_nilai(v))] += 1


# ---------------------------------------------------------------------------
# Pembaca nilai per jenis data (angka, teks, nama, ID, tanggal/tahun, nomor, uang)
# ---------------------------------------------------------------------------
def teks(ctx, tabel, kolom, v, kosong_jadi="-"):
    ctx.lihat(tabel, kolom, v)
    return re.sub(r"\s+", " ", str(v)).strip() if not kosong(v) else kosong_jadi


def bendera(v) -> bool:
    """1 / v / ✓ / ya / huruf -> True; kosong, '-', 0, 'tidak' -> False."""
    if v is None or isinstance(v, (datetime, date)):
        return False
    if adalah_angka(v):
        return v != 0
    return norm(v) not in ("", "-", "0", "tidak", "no", "x")


def rapikan_nama(ctx, r, c, tabel, kolom, v) -> str:
    """Spasi dirapikan; nama yang HURUF BESAR semua / huruf kecil semua dijadikan Huruf Kapital Di Awal Kata.
    Gelar di belakang koma dibiarkan, kecuali ditulis huruf kecil semua."""
    ctx.lihat(tabel, kolom, v)
    if kosong(v):
        return ""
    s = re.sub(r"\s+", " ", str(v)).strip()
    if adalah_angka(v) or re.fullmatch(r"[\d\s.,\-/]+", s):
        ctx.catat(r, c, tabel, kolom, v, s, "Kolom nama berisi angka", False)
        return s
    depan, koma, gelar = s.partition(",")
    huruf = re.sub(r"[^A-Za-z]", "", depan)
    if len(huruf) > 1 and (huruf.isupper() or huruf.islower()):
        depan = depan.title()
    if koma:
        huruf_gelar = re.sub(r"[^A-Za-z]", "", gelar)
        if huruf_gelar and huruf_gelar.islower():
            gelar = gelar.title()
        elif huruf_gelar and huruf_gelar.isupper():
            # 'S.KOM., M.KOM.' -> 'S.Kom., M.Kom.'; singkatan tanpa titik (MBA, MT) dibiarkan
            gelar = " ".join(g.title() if "." in g else g for g in gelar.split(" "))
    hasil = depan + koma + gelar
    if hasil != s:
        ctx.catat(r, c, tabel, kolom, v, hasil, "Nama ditulis HURUF BESAR / huruf kecil semua; dirapikan", True)
    return hasil


def daftar_nama(ctx, r, c, tabel, kolom, v) -> list:
    """Sel berisi beberapa nama (dipisah ; atau baris baru). Koma tidak dipakai pemisah karena dipakai gelar."""
    if kosong(v):
        ctx.lihat(tabel, kolom, v)
        return []
    if adalah_angka(v):
        return [rapikan_nama(ctx, r, c, tabel, kolom, v)]
    return [n for n in (rapikan_nama(ctx, r, c, tabel, kolom, x) for x in re.split(r"[;\n]", str(v))) if n]


def baca_tahun(ctx, r, c, tabel, v):
    ctx.lihat(tabel, "Tahun", v)
    if kosong(v):
        ctx.catat(r, c, tabel, "Tahun", v, "-", "Tahun kosong: kegiatan tidak bisa dimasukkan ke TS", False)
        return None
    if isinstance(v, (datetime, date)):
        ctx.catat(r, c, tabel, "Tahun", v, v.year, "Tahun terbaca sebagai tanggal; diambil tahunnya", True)
        return v.year
    t = angka_bulat(v)
    if t is not None and 2000 <= t <= 2100:
        return t
    if isinstance(v, str):
        ketemu = re.findall(r"(?:19|20)\d{2}", v)
        if ketemu:
            ctx.catat(r, c, tabel, "Tahun", v, ketemu[0], "Tahun ditulis bersama teks lain; diambil tahun pertama", True)
            return int(ketemu[0])
    ctx.catat(r, c, tabel, "Tahun", v, "-", "Tahun tidak valid (harus 4 digit, mis. 2023)", False)
    return None


def baca_uang(ctx, r, c, tabel, kolom, v) -> float:
    """Angka, 'Rp13.500.000', 'Rp 15.000.000,00', '15 juta', '1,5 jt' -> angka rupiah."""
    ctx.lihat(tabel, kolom, v)
    if kosong(v):
        return 0.0
    if adalah_angka(v):
        if v < 0:
            ctx.catat(r, c, tabel, kolom, v, v, "Nominal negatif", False)
        return float(v)
    if isinstance(v, (datetime, date)):
        ctx.catat(r, c, tabel, kolom, v, 0, "Nominal terbaca sebagai tanggal; ketik ulang angkanya", False)
        return 0.0
    s = str(v).lower().strip()
    kali = 1e6 if re.search(r"\b(juta|jt)\b", s) else 1e3 if re.search(r"\b(ribu|rb)\b", s) else 1
    t = re.sub(r"[^\d,.]", "", s)
    if not re.search(r"\d", t):
        ctx.catat(r, c, tabel, kolom, v, 0, "Nominal tidak berisi angka", False)
        return 0.0
    if kali > 1:
        t = t.replace(".", "").replace(",", ".") if t.count(",") == 1 else t.replace(",", "")
        try:
            hasil = float(t) * kali
        except ValueError:
            ctx.catat(r, c, tabel, kolom, v, 0, "Nominal tidak bisa dibaca", False)
            return 0.0
        ctx.catat(r, c, tabel, kolom, v, rp(hasil), "Nominal ditulis dengan kata (juta/ribu); diubah jadi angka", True)
        return hasil
    sen = re.search(r"[,.](\d{1,2})$", t)
    if sen:  # ',00' / '.00' di belakang = sen, dibuang
        t = t[:sen.start()]
        ctx.catat(r, c, tabel, kolom, v, rp(float(re.sub(r"\D", "", t) or 0)), "Nominal memakai angka di belakang koma "
                  "(sen); sen diabaikan", True)
    return float(re.sub(r"\D", "", t) or 0)


def daftar_nomor(ctx, r, c, tabel, kolom, v, fmt=None):
    """'5, 8, 12' -> [5, 8, 12]. Sel yang diubah Excel menjadi tanggal dipulihkan dari format tampilannya
    (mis. format 'm, d' untuk 11 Feb -> '2, 11'). None kalau tidak bisa dibaca."""
    ctx.lihat(tabel, kolom, v)
    if kosong(v):
        return []
    if isinstance(v, (datetime, date)):
        f = (fmt or "").lower()
        token = re.findall(r"y+|m+|d+", f)
        if "," in f and token:
            angka = []
            for t in token:
                if t.startswith("y"):
                    angka.append(v.year if len(t) >= 4 else v.year % 100)
                elif t.startswith("m"):
                    angka.append(v.month)
                else:
                    angka.append(v.day)
            ctx.catat(r, c, tabel, kolom, v, ", ".join(map(str, angka)), "Nomor berubah jadi tanggal oleh Excel; "
                      "dipulihkan dari format tampilannya. Sebaiknya kolom diformat Text", True)
            return angka
        ctx.catat(r, c, tabel, kolom, v, "?", "Nomor berubah jadi tanggal oleh Excel dan tidak bisa dipulihkan; "
                  "ketik ulang dengan format Text", False)
        return None
    if adalah_angka(v):
        if float(v) == int(v):
            return [int(v)]
        angka = [int(x) for x in re.findall(r"\d+", str(v))]
        ctx.catat(r, c, tabel, kolom, v, ", ".join(map(str, angka)), "Nomor terbaca sebagai angka desimal "
                  "(mis. '4, 33' jadi 4,33); dipisah jadi beberapa nomor, mohon dicek", True)
        return angka
    s = str(v)
    # Dari CSV: nomor yang sudah berubah jadi tanggal tertulis seperti '11-Feb', '2/11/2026', '17 Sep'
    if re.search(r"[a-z]{3}", s.lower()) and re.search(BULAN, s.lower()) or re.fullmatch(r"\s*\d{1,2}/\d{1,2}/\d{2,4}\s*", s):
        ctx.catat(r, c, tabel, kolom, v, "?", "Nomor tertulis seperti tanggal (berubah oleh Excel sebelum disimpan "
                  "jadi CSV); ketik ulang dengan format Text", False)
        return None
    return [int(x) for x in re.findall(r"\d+", s)]


BULAN = r"\b(jan|feb|mar|apr|mei|may|jun|jul|agu|aug|sep|okt|oct|nov|des|dec)[a-z]*\b"


# ---------------------------------------------------------------------------
# Membaca sheet "bebas" (banyak tabel, sel digabung)
# ---------------------------------------------------------------------------
class Grid(dict):
    """{(baris, kolom): nilai}. `lanjutan` = sel lanjutan dari sel gabungan; `format` = format sel bertipe tanggal."""
    lanjutan: set
    format: dict


def isi_sel_gabungan(ws) -> Grid:
    """Setiap sel dalam sel gabungan diisi nilai sel kiri-atasnya."""
    grid = Grid()
    grid.lanjutan, grid.format = set(), {}
    for row in ws.iter_rows():
        for cell in row:
            if cell.value is not None:
                grid[(cell.row, cell.column)] = cell.value
                if isinstance(cell.value, (datetime, date)):
                    grid.format[(cell.row, cell.column)] = cell.number_format
    for rng in ws.merged_cells.ranges:
        v = ws.cell(rng.min_row, rng.min_col).value
        for r in range(rng.min_row, rng.max_row + 1):
            for c in range(rng.min_col, rng.max_col + 1):
                if v is not None:
                    grid[(r, c)] = v
                if r > rng.min_row:
                    grid.lanjutan.add((r, c))
    return grid


def nilai_csv(s: str):
    """Isi sel CSV (selalu teks) -> angka bila jelas angka biasa ('2021', '4000000', '0.85'); selain itu teks."""
    s = s.strip()
    if not s:
        return None
    if re.fullmatch(r"-?\d+", s) and not (len(s) > 1 and s.startswith("0")):
        return int(s) if len(s) < 16 else s  # angka sangat panjang (NIK) dibiarkan teks
    if re.fullmatch(r"-?\d+\.\d+", s):
        return float(s)
    return s


def grid_dari_csv(isi: bytes) -> Grid:
    """CSV -> Grid seperti sheet Excel. Pemisah (, ; tab |) dan encoding dikenali otomatis.
    Baris yang kosong seluruhnya dibuang (di CSV, sisa sel gabungan dari Excel menjadi baris kosong)."""
    for enc in ("utf-8-sig", "cp1252", "latin-1"):
        try:
            teks_csv = isi.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    contoh = teks_csv[:20000]
    try:
        dialek = csv.Sniffer().sniff(contoh, delimiters=",;\t|")
    except csv.Error:
        dialek = csv.excel
    grid = Grid()
    grid.lanjutan, grid.format = set(), {}
    r = 0
    for baris in csv.reader(io.StringIO(teks_csv), dialek):
        nilai = [nilai_csv(x) for x in baris]
        if all(v is None for v in nilai):
            continue
        r += 1
        for c, v in enumerate(nilai, start=1):
            if v is not None:
                grid[(r, c)] = v
    return grid


def cari_header(grid, kata: str):
    """Posisi (baris, kolom) sel header yang memuat kata kunci (sel gabungan hanya diambil sel kiri-atasnya)."""
    return sorted((r, c) for (r, c), v in grid.items()
                  if isinstance(v, str) and kata in norm(v) and grid.get((r - 1, c)) != v and grid.get((r, c - 1)) != v)


def kolom_header(grid, baris: int, kol_awal: int, kol_akhir: int) -> dict:
    return {c: norm(grid.get((baris, c))) for c in range(kol_awal, kol_akhir + 1) if grid.get((baris, c)) is not None}


def isi_ke_kanan(grid, baris: int, kol_awal: int, kol_akhir: int) -> dict:
    """Judul kelompok kolom ('Jumlah HKI', 'SITASI') berlaku ke kolom kanannya yang kosong.
    Di Excel ini sel gabungan; di CSV judulnya hanya ada di kolom pertama."""
    hasil, akhir = {}, ""
    for c in range(kol_awal, kol_akhir + 1):
        if grid.get((baris, c)) is not None:
            akhir = norm(grid.get((baris, c)))
        hasil[c] = akhir
    return hasil


def rentang_tabel(grid, baris_header: int, kol_judul: int):
    """Kolom kiri & kanan tabel: header berurutan tanpa celah di baris header (atau sub-header di bawahnya)."""
    kiri = kol_judul
    while kiri > 1 and grid.get((baris_header, kiri - 1)) is not None:
        kiri -= 1
    kanan = kol_judul
    while grid.get((baris_header, kanan + 1)) is not None or grid.get((baris_header + 1, kanan + 1)) is not None:
        kanan += 1
    return kiri, kanan


def ambil_kolom(header: dict, *kata, kecuali=()):
    for c, h in header.items():
        if all(k in h for k in kata) and not any(x in h for x in kecuali):
            return c
    return None


def kolom_ts(header: dict, syarat=lambda c: True) -> dict:
    """{'TS-2': kolom, 'TS-1': kolom, 'TS': kolom} dari judul kolom 'TS-2' / 'TS 2' / dst."""
    hasil = {}
    for c, h in header.items():
        label = LABEL_TS.get(ts_kunci(h))
        if label and label not in hasil and syarat(c):
            hasil[label] = c
    return hasil


def baris_kosong(grid, r, kiri, kanan):
    return all(grid.get((r, c)) is None for c in range(kiri, kanan + 1))


def teks_jumlah(v) -> bool:
    """Sel label baris jumlah: 'TOTAL', 'Total', 'Jumlah', 'Jml', 'Grand total', dst."""
    t = norm(v).rstrip(":").strip()
    return isinstance(v, str) and ("total" in t or t in ("jumlah", "jml", "jumlah total", "keterangan")
                                   or (t.startswith(("jumlah ", "jml ")) and len(t.split()) <= 3))


def ada_teks_total(grid, r, kiri, kanan):
    """Baris jumlah manual (mis. 'Jumlah | 48 | 64' atau 'TOTAL') = akhir tabel, tidak ikut dihitung."""
    return any(teks_jumlah(grid.get((r, c))) for c in range(kiri, kanan + 1))


def blok_baris(grid, mulai: int, kol_no: int, kiri: int, kanan: int, kol_anggota=()):
    """Kelompokkan baris menjadi kegiatan. Kegiatan baru dimulai di baris yang kolom No-nya berisi nomor baru
    (sel No yang digabung = satu kegiatan). Baris lanjutan hanya diterima bila bagian sel No yang digabung atau
    berisi data anggota tim. Berhenti di baris kosong, baris TOTAL, atau baris jumlah tanpa nomor."""
    blok, r = [], mulai
    while not baris_kosong(grid, r, kiri, kanan) and not ada_teks_total(grid, r, kiri, kanan):
        nomor = angka_bulat(grid.get((r, kol_no)))
        sel_gabung = (r, kol_no) in grid.lanjutan
        if nomor is not None and not sel_gabung:
            blok.append({"no": nomor, "baris": [r]})
        elif blok and (sel_gabung or any(grid.get((r, c)) is not None for c in kol_anggota)):
            blok[-1]["baris"].append(r)
        elif nomor is None:
            break
        r += 1
    return blok


def ambil(grid, baris, kol):
    """(baris, nilai) pertama yang terisi di kolom itu pada baris-baris satu kegiatan."""
    if not kol:
        return baris[0], None
    for r in baris:
        if grid.get((r, kol)) is not None:
            return r, grid.get((r, kol))
    return baris[0], None


def ada_bendera(grid, baris, kol):
    return bool(kol) and any(bendera(grid.get((r, kol))) for r in baris)


# ---------------------------------------------------------------------------
# Tabel PKM2 – data PkM
# ---------------------------------------------------------------------------
def baca_pkm(grid, ctx):
    T, hasil = "PkM (PKM2)", []
    for r0, c0 in cari_header(grid, "judul pengabdian"):
        kiri, kanan = rentang_tabel(grid, r0, c0)
        h = kolom_header(grid, r0, kiri, kanan)
        sub = kolom_header(grid, r0 + 1, kiri, kanan)
        punya_sub = any(k in " ".join(sub.values()) for k in ("nama", "nidn", "nim", "nik", "prodi", "jurusan"))
        mulai = r0 + 2 if punya_sub else r0 + 1
        k = {
            "no": kiri, "tahun": ambil_kolom(h, "tahun"), "kategori": ambil_kolom(h, "kategori"),
            "skema": ambil_kolom(h, "skema"), "lokasi": ambil_kolom(h, "lokasi"), "mitra": ambil_kolom(h, "mitra"),
            "biaya": ambil_kolom(h, "biaya"), "hki": next((c for c, t in h.items() if t == "hki"), None),
            "adopsi": ambil_kolom(h, "adopsi"), "mhs": ambil_kolom(h, "mahasiswa"), "alumni": ambil_kolom(h, "alumni"),
            "multi": ambil_kolom(h, "multi"), "ttg": ambil_kolom(h, "tepat guna") or ambil_kolom(h, "ttg"),
            "ipteks": ambil_kolom(h, "ipteks"), "jml_hki": ambil_kolom(h, "mendapatkan hki"),
            "nama": ambil_kolom(sub, "nama") if punya_sub else None,
            "nid": (ambil_kolom(sub, "nidn") or ambil_kolom(sub, "nim") or ambil_kolom(sub, "nik")) if punya_sub else None,
            "prodi": (ambil_kolom(sub, "prodi") or ambil_kolom(sub, "jurusan")) if punya_sub else None,
            # TAMBAHAN: kolom Ketua (di sub-header sebelum "Nama", atau di header utama)
            "ketua": (ambil_kolom(sub, "ketua") if punya_sub else None) or ambil_kolom(h, "ketua"),
        }
        ts_kol = kolom_ts(h)
        kol_tim = [k[x] for x in ("nama", "nid", "prodi") if k[x]]
        awal = len(hasil)
        for b in blok_baris(grid, mulai, k["no"], kiri, kanan, kol_tim):
            br = b["baris"]
            sel = {}

            def isi_teks(kunci, label):
                r_, v_ = ambil(grid, br, k[kunci])
                sel[label] = ctx.sel(r_, k[kunci])
                return teks(ctx, T, label, v_)

            def tanda(kunci, label):
                ctx.lihat(T, label, ambil(grid, br, k[kunci])[1])
                return ada_bendera(grid, br, k[kunci])

            rt, vt = ambil(grid, br, k["tahun"])
            th = baca_tahun(ctx, rt, k["tahun"], T, vt)
            rb, vb = ambil(grid, br, k["biaya"])
            tim = []
            for r in br:
                # Satu anggota = satu baris; baris lanjutan dari sel anggota yang digabung tidak dihitung lagi.
                # Kolom NIDN/NIM/NIK hanya dipakai untuk mengenali baris anggota; isinya dihiraukan.
                if not [c for c in kol_tim if grid.get((r, c)) is not None and (r, c) not in grid.lanjutan]:
                    continue
                nama = rapikan_nama(ctx, r, k["nama"], T, "Nama tim", grid.get((r, k["nama"]))) if k["nama"] else ""
                prodi = ""
                if k["prodi"]:
                    ctx.lihat(T, "Jurusan/Prodi", grid.get((r, k["prodi"])))
                    prodi = re.sub(r"\s+", " ", str(grid.get((r, k["prodi"])) or "")).strip().upper()
                tim.append({"Nama": nama, "Prodi": prodi, "No_PkM": b["no"],
                            "Sel": ctx.sel(r, k["prodi"] or k["nama"] or k["nid"])})
            prodi_unik = sorted({t["Prodi"] for t in tim if t["Prodi"]})
            # TAMBAHAN: ketua PkM (sel Ketua biasanya digabung untuk semua baris satu kegiatan)
            ketua = ""
            if k["ketua"]:
                rk_, vk_ = ambil(grid, br, k["ketua"])
                ctx.lihat(T, "Ketua", vk_)
                ketua = rapikan_nama(ctx, rk_, k["ketua"], T, "Ketua", vk_) if vk_ is not None else ""
            ts_flag = [t for t, c in ts_kol.items() if ada_bendera(grid, br, c)]
            hasil.append({
                "No": b["no"], "Tahun": th, "Judul": teks(ctx, T, "Judul", grid.get((br[0], c0)), "(judul kosong)"),
                "Kategori": isi_teks("kategori", "Kategori"), "Skema": isi_teks("skema", "Skema"),
                "Lokasi": isi_teks("lokasi", "Lokasi"), "Mitra": isi_teks("mitra", "Mitra"),
                "Usulan_Biaya": baca_uang(ctx, rb, k["biaya"], T, "Usulan Biaya", vb),
                "HKI": tanda("hki", "HKI") or tanda("jml_hki", "Jml PkM mendapat HKI"), "Adopsi": tanda("adopsi", "Adopsi"),
                "Melibatkan_Mahasiswa": tanda("mhs", "Melibatkan mahasiswa"),
                "Melibatkan_Alumni_Tendik": tanda("alumni", "Melibatkan alumni/tendik"),
                "Multi_Prodi": tanda("multi", "Multi program studi") if k["multi"] else len(prodi_unik) > 1,
                "TTG": tanda("ttg", "TTG"), "IPTEKS": tanda("ipteks", "Pengembangan IPTEKS"),
                "TS_Flag": ts_flag[0] if ts_flag else None,
                "Jumlah_Tim": len(tim), "Prodi_Tim": ", ".join(prodi_unik) or "-",
                "Tim": "; ".join(t["Nama"] or "(nama kosong)" for t in tim) or "-",
                "Ketua": ketua or "-",
                "_tim": tim, "_sel": sel,
            })
        ctx.pesan.append(f"Tabel PkM ditemukan di baris {r0}: {len(hasil) - awal} kegiatan.")
    return hasil


# ---------------------------------------------------------------------------
# Tabel Data Laporan Penelitian
# ---------------------------------------------------------------------------
def baca_penelitian(grid, ctx):
    T, hasil = "Penelitian", []
    for r0, c0 in cari_header(grid, "judul penelitian"):
        kiri, kanan = rentang_tabel(grid, r0, c0)
        h = kolom_header(grid, r0, kiri, kanan)
        grup = isi_ke_kanan(grid, r0 - 1, kiri, kanan)  # baris di atas header: "Jumlah Penelitian" / "Jumlah HKI"
        k = {"no": kiri, "tahun": ambil_kolom(h, "tahun"), "dosen": ambil_kolom(h, "dosen"),
             "hki": next((c for c, t in h.items() if t == "hki"), None), "internal": ambil_kolom(h, "internal"),
             "eksternal": ambil_kolom(h, "eksternal"), "mhs": ambil_kolom(h, "mahasiswa"),
             "kategori": ambil_kolom(h, "kategori"), "infokom": ambil_kolom(h, "infokom"),
             "ketua": ambil_kolom(h, "ketua")}  # TAMBAHAN: kolom Ketua sebelum Dosen
        ts_pen = kolom_ts(h, lambda c: "hki" not in grup.get(c, ""))
        ts_hki = kolom_ts(h, lambda c: "hki" in grup.get(c, ""))
        awal = len(hasil)
        for b in blok_baris(grid, r0 + 1, k["no"], kiri, kanan):
            br = b["baris"]
            rt, vt = ambil(grid, br, k["tahun"])
            ri, vi = ambil(grid, br, k["internal"])
            re_, ve = ambil(grid, br, k["eksternal"])
            rk, vk = ambil(grid, br, k["kategori"])
            dosen = []
            for r in br:
                if k["dosen"] and grid.get((r, k["dosen"])) is not None and (r, k["dosen"]) not in grid.lanjutan:
                    dosen += daftar_nama(ctx, r, k["dosen"], T, "Dosen", grid.get((r, k["dosen"])))
            if not dosen:
                ctx.lihat(T, "Dosen", None)
            # TAMBAHAN: ketua penelitian
            ketua = ""
            if k["ketua"]:
                rk_, vk_ = ambil(grid, br, k["ketua"])
                ctx.lihat(T, "Ketua", vk_)
                ketua = rapikan_nama(ctx, rk_, k["ketua"], T, "Ketua", vk_) if vk_ is not None else ""
            for kol, label in [(k["mhs"], "Melibatkan mahasiswa SI"), (k["infokom"], "Bertema Infokom"), (k["hki"], "HKI")]:
                ctx.lihat(T, label, ambil(grid, br, kol)[1])
            ts_flag = [t for t, c in ts_pen.items() if ada_bendera(grid, br, c)]
            hasil.append({
                "No": b["no"], "Tahun": baca_tahun(ctx, rt, k["tahun"], T, vt),
                "Judul": teks(ctx, T, "Judul", grid.get((br[0], c0)), "(judul kosong)"),
                "Dosen": "; ".join(dict.fromkeys(dosen)) or "-",
                "Ketua": ketua or "-",
                "HKI": any(ada_bendera(grid, br, c) for c in ts_hki.values()) or ada_bendera(grid, br, k["hki"]),
                "Dana_Internal": baca_uang(ctx, ri, k["internal"], T, "Dana Internal", vi),
                "Dana_Eksternal": baca_uang(ctx, re_, k["eksternal"], T, "Dana Eksternal", ve),
                "Melibatkan_Mahasiswa": ada_bendera(grid, br, k["mhs"]),
                "Kategori": teks(ctx, T, "Kategori", vk),
                "Bertema_Infokom": ada_bendera(grid, br, k["infokom"]),
                "TS_Flag": ts_flag[0] if ts_flag else None,
                "_sel": {"Kategori": ctx.sel(rk, k["kategori"])},
            })
        ctx.pesan.append(f"Tabel Penelitian ditemukan di baris {r0}: {len(hasil) - awal} penelitian.")
    return hasil


# ---------------------------------------------------------------------------
# Tabel PKM1 – rekap per DTPR
# ---------------------------------------------------------------------------
def buang_baris_total(baris, nilai_jumlah):
    """Baris terakhir tanpa label yang angkanya = jumlah baris di atasnya dianggap baris TOTAL."""
    if len(baris) > 2:
        akhir, sisa = nilai_jumlah[-1], nilai_jumlah[:-1]
        if akhir and akhir > 0 and akhir == sum(x or 0 for x in sisa):
            return baris[:-1], baris[-1]
    return baris, None


def baca_rekap_pkm(grid, ctx):
    T, hasil = "Rekap PkM per DTPR (PKM1)", []
    for r0, c0 in cari_header(grid, "nama dtpr"):
        kiri, kanan = rentang_tabel(grid, r0, c0)
        h = kolom_header(grid, r0, kiri, kanan)
        k_hki = ambil_kolom(h, "hki", kecuali=("jumlah",))
        k_jhki = ambil_kolom(h, "jumlah", "hki")
        k_ado = ambil_kolom(h, "diadopsi", kecuali=("jumlah",))
        k_jado = ambil_kolom(h, "jumlah", "diadopsi")
        if not any((k_hki, k_jhki, k_ado, k_jado)) or any("judul" in t for t in h.values()):
            continue  # "Nama DTPR" milik tabel lain (mis. Tabel 3.C.2 Publikasi), bukan rekap PKM1
        baris, r = [], r0 + 1
        while not baris_kosong(grid, r, kiri, kanan) and not ada_teks_total(grid, r, kiri, kanan):
            baris.append(r)
            r += 1
        if ada_teks_total(grid, r, kiri, kanan):
            angka = [str(int(grid[(r, c)])) for c in range(kiri, kanan + 1) if adalah_angka(grid.get((r, c)))]
            ctx.pesan.append(f"Baris {r} rekap DTPR adalah baris jumlah manual ({' | '.join(angka)}); dihiraukan.")
        tanpa_nama = [r for r in baris if kosong(grid.get((r, c0)))]
        baris, total = buang_baris_total(baris, [angka_bulat(grid.get((r, k_jhki))) for r in baris]) \
            if baris and baris[-1] in tanpa_nama else (baris, None)
        if total:
            ctx.pesan.append(f"Baris {total} rekap DTPR dianggap baris TOTAL (angkanya = jumlah baris di atasnya).")
        for r in baris:
            nama = rapikan_nama(ctx, r, c0, T, "Nama DTPR", grid.get((r, c0)))
            cek = []
            no_hki = daftar_nomor(ctx, r, k_hki, T, "Nomor PkM HKI", grid.get((r, k_hki)), grid.format.get((r, k_hki)))
            no_ado = daftar_nomor(ctx, r, k_ado, T, "Nomor PkM diadopsi", grid.get((r, k_ado)), grid.format.get((r, k_ado)))
            jumlah = {}
            for kol, label, nomor in [(k_jhki, "Jumlah PkM HKI", no_hki), (k_jado, "Jumlah PkM diadopsi", no_ado)]:
                v = grid.get((r, kol)) if kol else None
                ctx.lihat(T, label, v)
                n = angka_bulat(v)
                if not kosong(v) and n is None:
                    ctx.catat(r, kol, T, label, v, 0, "Jumlah bukan angka bulat", False)
                    cek.append(f"{label} bukan angka")
                jumlah[label] = n or 0
                if nomor is None:
                    cek.append(f"Nomor untuk {label.lower()} tidak terbaca")
                elif kol and n is not None and len(nomor) != n:
                    ctx.catat(r, kol, T, label, v, f"{len(nomor)} nomor", f"{label} = {n}, tetapi nomor PkM yang "
                              f"ditulis ada {len(nomor)}", False)
                    cek.append(f"{label} ({n}) ≠ banyaknya nomor ({len(nomor)})")
            hasil.append({"Baris_Excel": r, "Nama_DTPR": nama or f"(nama kosong – baris {r})",
                          "Nomor_PKM_HKI": ", ".join(map(str, no_hki or [])) or "-",
                          "Jumlah_PKM_Infokom_HKI": jumlah["Jumlah PkM HKI"],
                          "Nomor_PKM_Diadopsi": ", ".join(map(str, no_ado or [])) or "-",
                          "Jumlah_PKM_Infokom_Diadopsi": jumlah["Jumlah PkM diadopsi"],
                          "_cek": cek, "_nomor": [(n, ctx.sel(r, k_hki)) for n in no_hki or []]
                          + [(n, ctx.sel(r, k_ado)) for n in no_ado or []]})
        ctx.pesan.append(f"Rekap PkM per DTPR ditemukan di baris {r0}: {len(baris)} dosen.")
    return hasil


# ---------------------------------------------------------------------------
# Tabel Jumlah Penelitian bertema Infokom per dosen
# ---------------------------------------------------------------------------
def baca_rekap_penelitian(grid, ctx):
    T, hasil = "Penelitian Infokom per dosen", []
    for r0, c0 in cari_header(grid, "nama dosen"):
        kiri, kanan = rentang_tabel(grid, r0, c0)
        h = kolom_header(grid, r0, kiri, kanan)
        k_total = ambil_kolom(h, "total")
        if not k_total:
            continue
        k_nomor = ambil_kolom(h, "nomer") or ambil_kolom(h, "nomor")
        baris, r = [], r0 + 1
        while any(grid.get((r, c)) is not None for c in (c0, k_nomor, k_total) if c) \
                and not ada_teks_total(grid, r, kiri, kanan):
            baris.append(r)
            r += 1
        if baris and kosong(grid.get((baris[-1], c0))) and kosong(grid.get((baris[-1], k_nomor))):
            baris, total = buang_baris_total(baris, [angka_bulat(grid.get((r, k_total))) for r in baris])
            if total:
                ctx.pesan.append(f"Baris {total} penelitian per dosen dianggap baris TOTAL.")
        for r in baris:
            nama = rapikan_nama(ctx, r, c0, T, "Nama Dosen", grid.get((r, c0)))
            nomor = daftar_nomor(ctx, r, k_nomor, T, "Penelitian nomor ke-", grid.get((r, k_nomor)),
                                 grid.format.get((r, k_nomor))) if k_nomor else []
            v_total = grid.get((r, k_total))
            ctx.lihat(T, "Total Penelitian", v_total)
            total = angka_bulat(v_total)
            cek = []
            if not kosong(v_total) and total is None:
                ctx.catat(r, k_total, T, "Total Penelitian", v_total, 0, "Total bukan angka bulat", False)
                cek.append("Total bukan angka")
            if nomor is None:
                cek.append("Nomor tidak terbaca")
            elif total is not None and k_nomor and len(nomor) != total:
                ctx.catat(r, k_total, T, "Total Penelitian", v_total, f"{len(nomor)} nomor",
                          f"Total = {total}, tetapi nomor penelitian yang ditulis ada {len(nomor)}", False)
                cek.append(f"Total ({total}) ≠ banyaknya nomor ({len(nomor)})")
            hasil.append({"Baris_Excel": r, "Nama_Dosen": nama or f"(nama kosong – baris {r})",
                          "Nomor_Penelitian": ", ".join(map(str, nomor)) if nomor else ("-" if nomor == [] else "?"),
                          "Total_Penelitian_Infokom": total or 0, "_cek": cek,
                          "_nomor": [(n, ctx.sel(r, k_nomor)) for n in nomor or []]})
        ctx.pesan.append(f"Penelitian Infokom per dosen ditemukan di baris {r0}: {len(baris)} baris.")
    return hasil


# ---------------------------------------------------------------------------
# Nama dosen: memisah daftar penulis & mencocokkan nama antartabel
# ---------------------------------------------------------------------------
GELAR_DEPAN = {"dr", "drs", "dra", "ir", "prof", "h", "hj", "kh"}


def adalah_gelar(t: str) -> bool:
    """'M.Kom', 'S.Si.', 'MMSI', 'MTI', 'Ph.D', 'M.M.S.I.' -> True; 'Rina Sari' -> False."""
    t = t.strip()
    return bool(t) and len(t.split()) <= 2 and bool(re.fullmatch(r"(?:[A-Za-z]{1,5}\.?\s?){1,5}", t)) \
        and ("." in t or t.isupper() or len(t) <= 4)


def pisah_penulis(v) -> list:
    """'1. Dr. A, M.Kom\\n2. B, S.T.' / 'A, B, C' / 'A; B' -> daftar nama (gelar tetap menempel di namanya)."""
    if kosong(v):
        return []
    hasil = []
    for bagian in re.split(r"[;\n]|\s(?=\d+[.)]\s)|\s+(?:dan|&)\s+", str(v)):
        bagian = re.sub(r"^\s*\d+[.)]\s*", "", bagian).strip(" ,")
        sekarang = None
        for t in (x.strip() for x in bagian.split(",")):
            if not t:
                continue
            if sekarang and adalah_gelar(t):
                sekarang += ", " + t
            else:
                if sekarang:
                    hasil.append(sekarang)
                sekarang = t
        if sekarang:
            hasil.append(sekarang)
    return [re.sub(r"\s+", " ", h) for h in hasil if re.search(r"[A-Za-z]{2}", h)]


def kunci_nama(nama):
    """Nama inti tanpa gelar: 'Dr. Ir. Budi Santoso, MMSI' -> ('budi', 'santoso').
    Dipakai untuk mencocokkan 'Andi B. Wijaya, M.Kom' dengan 'Andi Bagus Wijaya, S.Kom, M.Kom'."""
    if kosong(nama):
        return None
    s = re.sub(r"\(.*?\)", " ", str(nama).split(",")[0])
    token = s.split()
    besar = [t for t in token if re.sub(r"[^A-Za-z]", "", t).isupper()]
    if len(besar) < len(token):  # nama biasa: buang singkatan HURUF BESAR di belakang (SE, MMSI, ST)
        token = [t for t in token if t not in besar or len(re.sub(r"[^A-Za-z]", "", t)) == 1]
    kata = [k for t in token for k in re.findall(r"[a-z]+", t.lower())]
    while kata and kata[0] in GELAR_DEPAN:
        kata.pop(0)
    if not kata:
        return None
    return (kata[0], kata[-1])


def huruf_saja(s) -> str:
    return " " + re.sub(r"[^a-z]+", " ", str(s).lower()) + " "


def pola_nama(kunci):
    depan, belakang = kunci
    if depan == belakang:
        return re.compile(rf" {depan} ")
    return re.compile(rf" {depan}(?: [a-z]+){{0,2}} {belakang} ")


# ---------------------------------------------------------------------------
# Tabel 3.C.2 – Publikasi Penelitian
# ---------------------------------------------------------------------------
KATEGORI_PUB = ["IB", "I", "S1", "S2", "S3", "S4", "T"]
NAMA_KATEGORI = {"IB": "IB – Internasional bereputasi", "I": "I – Internasional", "S1": "S1 – Sinta 1",
                 "S2": "S2 – Sinta 2", "S3": "S3 – Sinta 3", "S4": "S4 – Sinta 4", "T": "T – Tidak terakreditasi",
                 "S5": "S5 – Sinta 5", "S6": "S6 – Sinta 6", "Belum diisi": "Belum diisi"}
WARNA_KATEGORI = {"IB – Internasional bereputasi": "#0B2E59", "I – Internasional": "#2F6DB5",
                  "S1 – Sinta 1": "#6B3E1F", "S2 – Sinta 2": "#8B5E3C", "S3 – Sinta 3": "#B8875E",
                  "S4 – Sinta 4": "#D9B48F", "T – Tidak terakreditasi": "#9AA3AE", "S5 – Sinta 5": "#C9CED6",
                  "S6 – Sinta 6": "#DDE1E6", "Belum diisi": "#EEEEEE"}
KELOMPOK_PUB = {"IB": "Internasional (IB, I)", "I": "Internasional (IB, I)", "S1": "Nasional terakreditasi (Sinta 1–4)",
                "S2": "Nasional terakreditasi (Sinta 1–4)", "S3": "Nasional terakreditasi (Sinta 1–4)",
                "S4": "Nasional terakreditasi (Sinta 1–4)", "T": "Tidak terakreditasi (T)",
                "S5": "Tidak terakreditasi (T)", "S6": "Tidak terakreditasi (T)", "Belum diisi": "Belum diisi"}
TINGKAT_SITASI = ["Nasional tidak terakreditasi", "Nasional terakreditasi", "Internasional"]
KOLOM_SITASI = {t: "Sitasi_" + t.replace(" ", "_") for t in TINGKAT_SITASI}


def jenis_publikasi(v):
    """'IB', 'I', 'S1'/'S 1'/'Sinta 1', 'T' -> kode baku; selain itu None."""
    t = re.sub(r"[\s\-_.()]", "", norm(v))
    if t in ("ib", "internasionalbereputasi"):
        return "IB"
    if t in ("i", "int", "internasional", "internasionaltidakbereputasi"):
        return "I"
    if t in ("t", "tidakterakreditasi", "nasionaltidakterakreditasi", "nasional"):
        return "T"
    m = re.fullmatch(r"(?:s|sinta)([1-6])", t)
    return f"S{m.group(1)}" if m else None


def tingkat_sitasi(teks_):
    t = norm(teks_)
    if "internasional" in t:
        return "Internasional"
    if "tidak" in t:
        return "Nasional tidak terakreditasi"
    if "terakreditasi" in t or "nasional" in t:
        return "Nasional terakreditasi"
    return None


def baca_publikasi(grid, ctx):
    T, hasil = "Publikasi (3.C.2)", []
    for r0, c0 in cari_header(grid, "judul publikasi"):
        kiri, kanan = rentang_tabel(grid, r0, c0)
        h = kolom_header(grid, r0, kiri, kanan)
        grup = isi_ke_kanan(grid, r0, kiri, kanan)
        sub = kolom_header(grid, r0 + 1, kiri, kanan)
        punya_sub = bool(kolom_ts(sub)) or any("nasional" in t or "internasional" in t for t in sub.values())
        mulai = r0 + 2 if punya_sub else r0 + 1
        k_no = kiri if norm(grid.get((r0, kiri))) in ("no", "no.") else None
        k_nama = ambil_kolom(h, "nama") or ambil_kolom(h, "penulis") or ambil_kolom(h, "dosen")
        k_jenis = ambil_kolom(h, "jenis")
        k_link = ambil_kolom(h, "link") or ambil_kolom(h, "bukti")
        ts_kol = kolom_ts(sub, lambda c: "tahun" in grup.get(c, "") or "terbit" in grup.get(c, "")) or kolom_ts(sub) \
            or kolom_ts(h)
        k_jumlah, k_tanda = {}, {}
        for c, t in sub.items():
            tingkat = tingkat_sitasi(t)
            if not tingkat or "sitasi" not in grup.get(c, ""):
                continue
            (k_jumlah if "jumlah" in grup.get(c, "") else k_tanda).setdefault(tingkat, c)
        awal, kosong_beruntun, r, urut = len(hasil), 0, mulai, 0
        baris_akhir = max((rr for rr, _ in grid), default=0)
        while r <= baris_akhir:
            if ada_teks_total(grid, r, kiri, kanan):
                break
            v_judul, v_nama = grid.get((r, c0)), grid.get((r, k_nama)) if k_nama else None
            if (r, c0) in grid.lanjutan:  # baris lanjutan dari sel judul yang digabung
                r += 1
                continue
            if kosong(v_judul) and kosong(v_nama):
                kosong_beruntun += 1
                if kosong_beruntun >= 3:
                    break
                r += 1
                continue
            kosong_beruntun = 0
            urut += 1
            judul = teks(ctx, T, "Judul Publikasi", v_judul, "(judul kosong)")
            if kosong(v_judul):
                ctx.catat(r, c0, T, "Judul Publikasi", v_judul, "(judul kosong)", "Judul publikasi kosong", False)
            ctx.lihat(T, "Nama DTPR", v_nama)
            penulis = [rapikan_nama(ctx, r, k_nama, T, "Nama DTPR", n) for n in pisah_penulis(v_nama)]
            if not penulis:
                ctx.catat(r, k_nama, T, "Nama DTPR", v_nama, "-", "Nama penulis kosong", False)
            v_jenis = grid.get((r, k_jenis)) if k_jenis else None
            ctx.lihat(T, "Jenis Publikasi", v_jenis)
            jenis = jenis_publikasi(v_jenis)
            if kosong(v_jenis):
                ctx.catat(r, k_jenis, T, "Jenis Publikasi", v_jenis, "Belum diisi", "Jenis publikasi kosong "
                          "(isi IB / I / S1–S4 / T)", False)
                jenis = "Belum diisi"
            elif jenis is None:
                ctx.catat(r, k_jenis, T, "Jenis Publikasi", v_jenis, "Belum diisi", "Jenis publikasi tidak dikenali "
                          "(harus IB / I / S1–S4 / T)", False)
                jenis = "Belum diisi"
            elif jenis in ("S5", "S6"):
                ctx.catat(r, k_jenis, T, "Jenis Publikasi", v_jenis, jenis, "Sinta 5/6 tidak termasuk 7 kategori; "
                          "dihitung sebagai tidak terakreditasi", False)
            elif str(v_jenis).strip() != jenis:
                ctx.catat(r, k_jenis, T, "Jenis Publikasi", v_jenis, jenis, "Penulisan jenis publikasi diseragamkan", True)
            ts_ada = []
            for lab, c in ts_kol.items():
                ctx.lihat(T, f"Tahun terbit {lab}", grid.get((r, c)))
                if bendera(grid.get((r, c))):
                    ts_ada.append(lab)
            if not ts_ada:
                ctx.catat(r, None, T, "Tahun Terbit", "-", "-", "Tahun terbit (TS-2 / TS-1 / TS) belum diberi tanda", False)
            elif len(ts_ada) > 1:
                ctx.catat(r, None, T, "Tahun Terbit", ", ".join(ts_ada), ts_ada[-1], "Lebih dari satu TS diberi tanda; "
                          "dipakai yang paling baru", False)
            sitasi = {}
            for tingkat in TINGKAT_SITASI:
                c_j, c_t = k_jumlah.get(tingkat), k_tanda.get(tingkat)
                v_j = grid.get((r, c_j)) if c_j else None
                ctx.lihat(T, f"Jumlah sitasi {tingkat}", v_j)
                n = angka_bulat(v_j)
                if not kosong(v_j) and n is None:
                    ctx.catat(r, c_j, T, f"Jumlah sitasi {tingkat}", v_j, 0, "Jumlah sitasi bukan angka bulat", False)
                ditandai = bool(c_t) and bendera(grid.get((r, c_t)))
                if ditandai and not n:
                    ctx.catat(r, c_t, T, f"Sitasi {tingkat}", grid.get((r, c_t)), 0, "Ditandai ada sitasi, tetapi "
                              "jumlah sitasinya kosong", False)
                sitasi[KOLOM_SITASI[tingkat]] = n or 0
            link = teks(ctx, T, "Link bukti", grid.get((r, k_link)) if k_link else None, "")
            no = angka_bulat(grid.get((r, k_no))) if k_no else None
            hasil.append({"No": no or urut, "Tahun": None, "TS_Flag": ts_ada[-1] if ts_ada else None, "Judul": judul,
                          "Dosen": "; ".join(penulis) or "-", "Penulis_Asli": str(v_nama or ""), "Kode": jenis,
                          "Jenis": NAMA_KATEGORI.get(jenis, jenis), "Kelompok": KELOMPOK_PUB.get(jenis, "Belum diisi"),
                          "Link": link, **sitasi, "Total_Sitasi": sum(sitasi.values()), "_sel": {"Jenis": ctx.sel(r, k_jenis)}})
            r += 1
        ctx.pesan.append(f"Tabel Publikasi (3.C.2) ditemukan di baris {r0}: {len(hasil) - awal} publikasi.")
    return hasil


# ---------------------------------------------------------------------------
# Tabel ringkasan (Jumlah PKM, HKI per tahun, mahasiswa, alumni/tendik, multi prodi) & tabel kecil kategori
# ---------------------------------------------------------------------------
def baca_ringkasan(grid, ctx):
    """Angka ringkasan yang tertulis di file, untuk dibandingkan dengan hitungan dashboard."""
    out = {"tahun_ts": {}, "jumlah_pkm": {}, "hki_tahun": {}, "persen_hki": {}, "per_ts": {}, "kategori_pen": {}}
    # Baris milik tabel data (dari header "Judul ..." sampai baris kosong pertama) tidak ikut dibaca sebagai ringkasan
    kolom_maks = max((c for _, c in grid), default=0)
    baris_tabel = set()
    for r0 in sorted({r for (r, c), v in grid.items() if isinstance(v, str) and "judul" in norm(v)}):
        r = r0
        while r not in baris_tabel and any(grid.get((r, cc)) is not None for cc in range(1, kolom_maks + 1)):
            baris_tabel.add(r)
            r += 1
    for (r, c), v in sorted(grid.items()):
        if not isinstance(v, str) or r in baris_tabel or (r, c) in grid.lanjutan or grid.get((r, c - 1)) == v:
            continue
        n = norm(v)
        # 1) "TS-2 | 2021 | 16" -> tahun TS dan jumlah PkM
        label = LABEL_TS.get(ts_kunci(v))
        if label:
            t = angka_bulat(grid.get((r, c + 1)))
            if t and 2000 <= t <= 2100:
                out["tahun_ts"][label] = t
                if adalah_angka(grid.get((r, c + 2))):
                    out["jumlah_pkm"][label] = int(grid.get((r, c + 2)))
            continue
        # 2) "Jumlah PkM yang mendapatkan HKI" per tahun + presentase
        if "mendapatkan hki" in n and "presentase" not in n and "persentase" not in n:
            k_pct = next((cc for cc in range(c + 1, c + 8) if isinstance(grid.get((r, cc)), str)
                          and ("presentase" in norm(grid.get((r, cc))) or "persentase" in norm(grid.get((r, cc))))), None)
            for rr in range(r + 1, r + 8):
                t = angka_bulat(grid.get((rr, c)))
                if not (t and 2000 <= t <= 2100):
                    continue
                nilai = next((grid.get((rr, cc)) for cc in range(c + 1, k_pct or c + 4) if adalah_angka(grid.get((rr, cc)))), None)
                if nilai is not None:
                    out["hki_tahun"][t] = int(nilai)
                if k_pct and adalah_angka(grid.get((rr, k_pct))):
                    out["persen_hki"][t] = float(grid.get((rr, k_pct)))
            continue
        # 3) Tabel per TS: melibatkan mahasiswa / alumni-tendik / multi program
        for kunci, kata in [("Melibatkan mahasiswa", "mahasiswa"), ("Melibatkan alumni/tendik", "alumni"),
                            ("Multi program studi", "multi program")]:
            if kata not in n:
                continue
            kol = {}
            for cc in range(c + 1, c + 6):
                lab = LABEL_TS.get(ts_kunci(grid.get((r, cc)))) if isinstance(grid.get((r, cc)), str) else None
                if lab and lab not in kol:
                    kol[lab] = cc
            if len(kol) == 3:
                for rr in range(r + 1, r + 4):
                    if all(adalah_angka(grid.get((rr, cc))) for cc in kol.values()):
                        out["per_ts"][kunci] = {lab: int(grid.get((rr, cc))) for lab, cc in kol.items()}
                        break
        # 4) Tabel kecil: Model Pemecahan Masalah – IPTEKS – Teknologi Tepat Guna (satu baris jumlah)
        if "pemecahan masalah" in n:
            def cocok(t):
                t = norm(t)
                return ("Model Pemecahan Masalah" if "pemecahan masalah" in t else "IPTEKS" if "ipteks" in t
                        else "Teknologi Tepat Guna" if ("tepat guna" in t or t == "ttg") else None)
            mendatar = {cocok(grid.get((r, cc))): cc for cc in range(c, c + 6) if isinstance(grid.get((r, cc)), str)
                        and cocok(grid.get((r, cc)))}
            menurun = {cocok(grid.get((rr, c))): rr for rr in range(r, r + 6) if isinstance(grid.get((rr, c)), str)
                       and cocok(grid.get((rr, c)))}
            nilai = {}
            if len(mendatar) == 3:
                for lab, cc in mendatar.items():
                    nilai[lab] = next((grid.get((rr, cc)) for rr in range(r + 1, r + 4) if adalah_angka(grid.get((rr, cc)))), None)
            elif len(menurun) == 3:
                for lab, rr in menurun.items():
                    nilai[lab] = next((grid.get((rr, cc)) for cc in range(c + 1, c + 4) if adalah_angka(grid.get((rr, cc)))), None)
            if len(nilai) == 3 and all(x is not None for x in nilai.values()):
                out["kategori_pen"] = {lab: int(x) for lab, x in nilai.items()}
                ctx.pesan.append(f"Tabel kecil kategori penelitian ditemukan di baris {r}.")
    if out["jumlah_pkm"]:
        ctx.pesan.append("Tabel Jumlah PKM (ringkasan) ditemukan.")
    return out


# ---------------------------------------------------------------------------
# Membaca semua file + pemeriksaan silang
# ---------------------------------------------------------------------------
def seragamkan_teks(baris, kolom, tabel, catatan):
    """Nilai yang sama tapi beda huruf besar/kecil diseragamkan; nilai yang mirip (salah ketik?) dicatat."""
    kelompok = {}
    for b in baris:
        v = b.get(kolom)
        if v and v != "-":
            kelompok.setdefault(v.lower(), Counter())[v] += 1
    baku = {kunci: c.most_common(1)[0][0] for kunci, c in kelompok.items()}
    for b in baris:
        v = b.get(kolom)
        if v and v != "-" and v != baku[v.lower()]:
            catatan.append({"File": "-", "Sel": b["_sel"].get(kolom, "-"), "Tabel": tabel, "Kolom": kolom, "Isi asli": v,
                            "Dibaca sebagai": baku[v.lower()], "Masalah": "Huruf besar/kecil beda dengan penulisan lain; "
                            "diseragamkan", "Tindakan": OTOMATIS})
            b[kolom] = baku[v.lower()]
    jumlah = Counter(b.get(kolom) for b in baris if b.get(kolom) and b.get(kolom) != "-")
    nilai = sorted(jumlah)
    for i, a in enumerate(nilai):
        for b_ in nilai[i + 1:]:
            if SequenceMatcher(None, a.lower(), b_.lower()).ratio() >= 0.85:
                jarang = a if jumlah[a] <= jumlah[b_] else b_
                sel = [b["_sel"].get(kolom, "-") for b in baris if b.get(kolom) == jarang][:5]
                catatan.append({"File": "-", "Sel": ", ".join(sel), "Tabel": tabel, "Kolom": kolom,
                                "Isi asli": f"'{a}' ({jumlah[a]}×) dan '{b_}' ({jumlah[b_]}×)", "Dibaca sebagai": "dibiarkan",
                                "Masalah": "Dua nilai sangat mirip; mungkin salah ketik", "Tindakan": PERLU_CEK})


def gabung_ringkasan(semua):
    hasil = {"tahun_ts": {}, "jumlah_pkm": {}, "hki_tahun": {}, "persen_hki": {}, "per_ts": {}, "kategori_pen": {}}
    for r in semua:
        for k, v in r.items():
            hasil[k].update(v)
    return hasil


@st.cache_data(show_spinner="Membaca data...")
def baca_semua(files: tuple):
    pkm, pen, pub, rpkm, rpen, pesan, catatan, profil, ringkas = [], [], [], [], [], [], [], Counter(), []
    for nama_file, isi in files:
        lembar = []  # (nama sheet, fungsi pembuat grid)
        if nama_file.lower().endswith(".csv"):
            lembar.append((nama_file.rsplit(".", 1)[0], lambda isi=isi: grid_dari_csv(isi)))
        else:
            try:
                wb = openpyxl.load_workbook(io.BytesIO(isi), data_only=True)
            except Exception as e:  # file rusak / bukan Excel
                pesan.append(f"⚠️ {nama_file} gagal dibaca: {e}")
                continue
            lembar += [(ws.title, lambda ws=ws: isi_sel_gabungan(ws)) for ws in wb.worksheets]
        for nama_sheet, buat_grid in lembar:
            ctx = Konteks(nama_file, nama_sheet)
            try:
                grid = buat_grid()
                pkm += baca_pkm(grid, ctx)
                pen += baca_penelitian(grid, ctx)
                pub += baca_publikasi(grid, ctx)
                rpkm += baca_rekap_pkm(grid, ctx)
                rpen += baca_rekap_penelitian(grid, ctx)
                ringkas.append(baca_ringkasan(grid, ctx))
            except Exception as e:  # sheet dengan bentuk tak terduga tidak menghentikan dashboard
                ctx.pesan.append(f"⚠️ sheet ini dilewati karena error: {e}")
            pesan += [f"{nama_file} › {nama_sheet}: {x}" for x in (ctx.pesan or ["tidak ada tabel yang dikenali."])]
            catatan += ctx.catatan
            profil += ctx.profil

    # Seragamkan penulisan kategori/skema/prodi + cari nilai mirip
    seragamkan_teks(pkm, "Kategori", "PkM (PKM2)", catatan)
    seragamkan_teks(pkm, "Skema", "PkM (PKM2)", catatan)
    seragamkan_teks(pen, "Kategori", "Penelitian", catatan)
    tim = [t | {"_sel": {"Prodi": t["Sel"]}} for p in pkm for t in p["_tim"]]
    seragamkan_teks(tim, "Prodi", "PkM (PKM2)", catatan)

    # Nomor di rekap harus ada di tabel PkM / Penelitian
    for rekap, data, label, tabel in [(rpkm, pkm, "PkM", "Rekap PkM per DTPR (PKM1)"),
                                      (rpen, pen, "penelitian", "Penelitian Infokom per dosen")]:
        ada = {d["No"] for d in data}
        for r in rekap:
            hilang = sorted({(n, s) for n, s in r["_nomor"] if ada and n not in ada})
            for n, s in hilang:
                catatan.append({"File": "-", "Sel": s, "Tabel": tabel, "Kolom": "Nomor", "Isi asli": str(n), "Dibaca sebagai": str(n),
                                "Masalah": f"Nomor {label} {n} tidak ada di tabel {label}", "Tindakan": PERLU_CEK})
            if hilang:
                r["_cek"].append(f"Nomor {label} {', '.join(str(n) for n, _ in hilang)} tidak ada di tabel {label}")
    for r in rpkm + rpen:
        r["Cek"] = "; ".join(r.pop("_cek")) or "OK"
        r.pop("_nomor")

    df_pkm, df_pen = pd.DataFrame(pkm), pd.DataFrame(pen)
    # Kegiatan yang sama dari beberapa file (tahun + nomor + judul sama) dihitung sekali; data file terakhir dipakai
    if not df_pkm.empty:
        df_pkm = df_pkm.drop_duplicates(subset=["Tahun", "No", "Judul"], keep="last").reset_index(drop=True)
    if not df_pen.empty:
        df_pen = df_pen.drop_duplicates(subset=["Tahun", "No", "Judul"], keep="last").reset_index(drop=True)
    df_pub = pd.DataFrame(pub)
    if not df_pub.empty:
        df_pub = df_pub.drop_duplicates(subset=["Judul", "Penulis_Asli", "TS_Flag"], keep="last").reset_index(drop=True)
    df_profil = pd.DataFrame([{"File": k[0], "Sheet": k[1], "Tabel": k[2], "Kolom": k[3], "Jenis isi": k[4], "Jumlah": n}
                              for k, n in profil.items()])
    kolom_catatan = ["File", "Sel", "Tabel", "Kolom", "Isi asli", "Dibaca sebagai", "Masalah", "Tindakan"]
    return (df_pkm, df_pen, df_pub, pd.DataFrame(rpkm), pd.DataFrame(rpen), pesan,
            pd.DataFrame(catatan, columns=kolom_catatan).astype(str), df_profil, gabung_ringkasan(ringkas))


# ---------------------------------------------------------------------------
# Relasi dosen ↔ penelitian, PkM, publikasi, HKI (dipakai pertanyaan 5 & 6)
# ---------------------------------------------------------------------------
def daftar_dtpr(rpkm, rpen, pen, pub):
    """DTPR = nama di rekap PKM1 + rekap penelitian per dosen. Kalau kedua rekap tidak ada,
    dipakai semua nama dosen di tabel penelitian & publikasi. Nama yang sama (beda gelar) digabung."""
    calon = list(rpkm.get("Nama_DTPR", [])) + list(rpen.get("Nama_Dosen", []))
    sumber = "rekap"
    if not calon:
        sumber = "penulis"
        calon = [n for d in list(pen.get("Dosen", [])) + list(pub.get("Dosen", [])) for n in str(d).split(";")]
    dtpr = {}
    for n in calon:
        n = str(n).strip()
        k = kunci_nama(n) if n and not n.startswith("(nama kosong") and n != "-" else None
        if k and (k not in dtpr or len(n) > len(dtpr[k])):
            dtpr[k] = n
    return dtpr, sumber


def bangun_relasi(pkm, pen, pub, rpkm, rpen):
    """Untuk setiap DTPR: nomor penelitian, nomor PkM, dan indeks publikasi miliknya."""
    dtpr, sumber = daftar_dtpr(rpkm, rpen, pen, pub)
    teks_pen = [huruf_saja(d) for d in pen.get("Dosen", [])]
    # TAMBAHAN: nama ketua ikut dicocokkan (bila ketua tidak tertulis lagi di kolom Dosen / Nama tim)
    if "Ketua" in pen:
        teks_pen = [t + " " + huruf_saja(kt if kt != "-" else "") for t, kt in zip(teks_pen, pen["Ketua"])]
    teks_pub = [huruf_saja(d) for d in pub.get("Penulis_Asli", [])]
    kunci_tim = [{kunci_nama(t["Nama"]) for t in tim} for tim in pkm.get("_tim", [])]
    if "Ketua" in pkm:  # TAMBAHAN
        kunci_tim = [kt_ | ({kunci_nama(kt)} if kt and kt != "-" else set()) for kt_, kt in zip(kunci_tim, pkm["Ketua"])]
    nomor_rpen = {}
    for _, r in rpen.iterrows():
        k = kunci_nama(r["Nama_Dosen"])
        if k:
            nomor_rpen.setdefault(k, set()).update(nomor_dari_teks(r["Nomor_Penelitian"]) if r["Nomor_Penelitian"] != "?" else [])
    nomor_rpkm = {}
    for _, r in rpkm.iterrows():
        k = kunci_nama(r["Nama_DTPR"])
        if k:
            nomor_rpkm.setdefault(k, set()).update(nomor_dari_teks(r["Nomor_PKM_HKI"]) + nomor_dari_teks(r["Nomor_PKM_Diadopsi"]))
    no_pen, no_pkm = set(pen.get("No", [])), set(pkm.get("No", []))
    hasil = []
    for k, nama in sorted(dtpr.items(), key=lambda x: x[1].lower()):
        pola = pola_nama(k)
        p_pen = {no for no, t in zip(pen.get("No", []), teks_pen) if pola.search(t)} | (nomor_rpen.get(k, set()) & no_pen)
        p_pkm = {no for no, tim in zip(pkm.get("No", []), kunci_tim) if k in tim} | (nomor_rpkm.get(k, set()) & no_pkm)
        p_pub = [i for i, t in enumerate(teks_pub) if pola.search(t)]
        hasil.append({"Nama": nama, "_kunci": k, "_pen": sorted(p_pen), "_pkm": sorted(p_pkm), "_pub": p_pub})
    # Penulis DTPR di setiap publikasi (untuk sitasi per dosen)
    penulis_dtpr = [[] for _ in range(len(pub))]
    for d in hasil:
        for i in d["_pub"]:
            penulis_dtpr[i].append(d["Nama"])
    return hasil, sumber, penulis_dtpr


# ---------------------------------------------------------------------------
# TS (tahun akreditasi) & komponen tampilan
# ---------------------------------------------------------------------------
def label_ts(tahun_kegiatan, flag):
    ts = st.session_state.get("tahun_ts")
    if tahun_kegiatan and ts:
        selisih = ts - tahun_kegiatan
        if selisih in (0, 1, 2):
            return ["TS", "TS-1", "TS-2"][selisih]
        return "Di luar TS"
    return flag or "Tanpa tahun"


def tambah_ts(df):
    if df.empty:
        return df
    df = df.copy()
    df["TS"] = [label_ts(t, f) for t, f in zip(df["Tahun"], df["TS_Flag"])]
    return df


def nama_ts(t):
    ts = st.session_state.get("tahun_ts")
    return f"{t} ({ts - URUT_TS[::-1].index(t)})" if ts and t in URUT_TS else t


def saring_ts(df):
    pilih = st.session_state.get("pilih_ts", URUT_TS)
    return df[df["TS"].isin(pilih)] if pilih and not df.empty else df


def kartu(kolom, label, nilai, bantuan=None, teks_=None):
    kolom.metric(label, teks_ if teks_ is not None else f"{int(nilai):,}".replace(",", "."), help=bantuan, border=True)


def rp(x):
    return "Rp" + f"{x:,.0f}".replace(",", ".")


def rp_singkat(x):
    """Rp653.086.330 -> 'Rp653,1 jt' (untuk kartu angka yang sempit)."""
    for batas, akhiran in [(1e12, " T"), (1e9, " M"), (1e6, " jt")]:
        if abs(x) >= batas:
            return "Rp" + f"{x / batas:,.1f}".replace(",", "_").replace(".", ",").replace("_", ".") + akhiran
    return rp(x)


def tata(fig, judul, tinggi=340, legend=True):
    fig.update_layout(title=judul, height=tinggi, margin=dict(l=10, r=10, t=50, b=10), showlegend=legend,
                      legend=dict(orientation="h", yanchor="bottom", y=-0.3, title=None))
    return fig


def per_ts(df, kolom_bool: dict) -> pd.DataFrame:
    """Tabel ringkasan per TS: jumlah kegiatan + jumlah tiap kolom bendera."""
    baris = []
    for t in URUT_TS:
        d = df[df["TS"] == t] if not df.empty else df
        r = {"TS": nama_ts(t), "Jumlah": len(d)}
        for label, kol in kolom_bool.items():
            r[label] = int(d[kol].sum()) if len(d) else 0
        baris.append(r)
    return pd.DataFrame(baris)


# ---------------------------------------------------------------------------
# Nama di tooltip + pop-up daftar nama lengkap
# ---------------------------------------------------------------------------
MAKS_NAMA = 15  # nama yang ditampilkan di tooltip; sisanya diringkas "… dan N lainnya"


def nama_dari(df) -> list:
    """Nama unik. PkM: tim pelaksana; Penelitian: kolom Dosen; tabel anggota tim: kolom Nama."""
    hasil = {}
    if df is None or df.empty:
        return []
    if "_tim" in df.columns:
        for tim in df["_tim"]:
            for t in tim:
                if t["Nama"]:
                    hasil[t["Nama"]] = True
    elif "Dosen" in df.columns:
        for d in df["Dosen"]:
            for n in str(d).split(";"):
                n = n.strip()
                if n and n != "-":
                    hasil[n] = True
    elif "Nama" in df.columns:
        for n in df["Nama"]:
            if n:
                hasil[n] = True
    return sorted(hasil, key=str.lower)


def judul_nama(df) -> str:
    return "Tim pelaksana" if "_tim" in df.columns or "Prodi" in df.columns else "Dosen"


def teks_nama(df) -> str:
    nama = nama_dari(df)
    if not nama:
        return "<i>(nama belum diisi / disensor di file)</i>"
    s = "<br>".join(f"• {n}" for n in nama[:MAKS_NAMA])
    if len(nama) > MAKS_NAMA:
        s += f"<br>… dan {len(nama) - MAKS_NAMA} lainnya"
    return s


def daftar_lengkap(judul_grafik, judul_item, df, detail=None) -> str:
    """Simpan daftar nama lengkap (dan bila ada, daftar kegiatannya) untuk pop-up; kembalikan kuncinya
    (dipasang di customdata grafik). `detail` = daftar kolom yang ditampilkan dari df."""
    kunci = f"{judul_grafik}|{judul_item}"
    st.session_state.setdefault("_nama_lengkap", {})[kunci] = {
        "judul": f"{judul_grafik} — {judul_item}", "label": judul_nama(df), "nama": nama_dari(df),
        "detail": siapkan_tampil(df)[[k for k in detail if k in df.columns]] if detail and not df.empty else None}
    return kunci


@st.dialog("Daftar nama", width="large")
def popup_nama(kunci):
    info = st.session_state.get("_nama_lengkap", {}).get(kunci)
    if not info:
        st.info("Data tidak ditemukan. Klik ulang batangnya.")
        return
    st.markdown(f"**{info['judul']}**")
    if not info["nama"]:
        st.info("Nama belum diisi / disensor di file.")
    else:
        st.caption(f"{info['label']}: {len(info['nama'])} orang")
        st.dataframe(pd.DataFrame({"No": range(1, len(info["nama"]) + 1), "Nama": info["nama"]}),
                     hide_index=True, width="stretch", height=min(35 * len(info["nama"]) + 38, 420),
                     column_config={"No": st.column_config.NumberColumn(width="small")})
    if info.get("detail") is not None and not info["detail"].empty:
        st.markdown(f"**Daftar kegiatan ({len(info['detail'])})**")
        st.dataframe(info["detail"], hide_index=True, width="stretch", height=min(35 * len(info["detail"]) + 38, 420),
                     column_config=KONFIG_KOLOM)


def tampil(wadah, fig, buka=None):
    """Tampilkan grafik batang; klik satu batang -> pop-up (bawaan: semua nama di balik batang itu)."""
    judul = fig.layout.title.text
    nomor = st.session_state.setdefault("_versi_grafik", {}).get(judul, 0)
    lama = st.session_state.get(f"grafik_{judul}_{nomor}")  # hasil klik dari putaran sebelumnya
    titik = lama["selection"]["points"] if lama and lama.get("selection") else []
    kunci = titik[0]["customdata"][-1] if titik and titik[0].get("customdata") else None
    if kunci:
        # Grafik digambar ulang dengan key baru supaya pilihan batang terhapus; klik berikutnya membuka pop-up lagi
        nomor += 1
        st.session_state["_versi_grafik"][judul] = nomor
    wadah.plotly_chart(fig, width="stretch", on_select="rerun", selection_mode="points", key=f"grafik_{judul}_{nomor}")
    if kunci:
        (buka or popup_nama)(kunci)


def tabel_klik(wadah, df, key, buka):
    """Tabel yang barisnya bisa dipilih (klik kotak di kiri baris) -> pop-up detail baris itu."""
    nomor = st.session_state.setdefault("_versi_tabel", {}).get(key, 0)
    lama = st.session_state.get(f"{key}_{nomor}")
    pilih = lama["selection"]["rows"] if lama and lama.get("selection") else []
    if pilih:
        nomor += 1  # tabel digambar ulang tanpa pilihan, supaya baris yang sama bisa diklik lagi
        st.session_state["_versi_tabel"][key] = nomor
    wadah.dataframe(df, hide_index=True, width="stretch", on_select="rerun", selection_mode="single-row",
                    key=f"{key}_{nomor}")
    if pilih:
        buka(int(pilih[0]))


def pasang_hover(fig, label_nama, baris_nilai):
    """Tooltip: kategori, nilai, lalu daftar nama (custom_data kolom ke-0)."""
    fig.update_traces(hovertemplate=baris_nilai + f"<br><br><b>{label_nama}:</b><br>%{{customdata[0]}}"
                                                  "<br><br><i>Klik batang untuk melihat semua nama</i><extra></extra>",
                      unselected=dict(marker=dict(opacity=1)))
    fig.update_layout(hoverlabel=dict(align="left", bgcolor="white", font_size=12))
    return fig


def grafik_per_ts(df, ukuran: dict, judul, satuan="Banyaknya", detail=None):
    """Batang per TS. `ukuran` = {label: kolom bendera} (None = semua kegiatan)."""
    baris = []
    for t in ts_aktif():
        d = df[df["TS"] == t] if not df.empty else df
        for label, kol in ukuran.items():
            sub = d if kol is None or d.empty else d[d[kol].astype(bool)]
            baris.append({"TS": nama_ts(t), "Ukuran": label, satuan: len(sub), "Nama": teks_nama(sub),
                          "Kunci": daftar_lengkap(judul, f"{label} · {nama_ts(t)}", sub, detail)})
    m = pd.DataFrame(baris)
    fig = px.bar(m, x="Ukuran", y=satuan, color="TS", barmode="group", text=satuan, custom_data=["Nama", "Kunci"],
                 color_discrete_map=warna_ts())
    fig.update_traces(textposition="outside", cliponaxis=False)
    fig.update_xaxes(title=None)
    pasang_hover(fig, judul_nama(df), f"<b>%{{x}}</b> · %{{fullData.name}}<br>{satuan}: %{{y}}")
    return tata(fig, judul)


def batang_hitung(df, kolom, judul):
    t = pd.DataFrame([{kolom: k, "Jumlah": len(sub), "Nama": teks_nama(sub), "Kunci": daftar_lengkap(judul, k, sub)}
                      for k, sub in df.groupby(kolom)])
    fig = px.bar(t, y=kolom, x="Jumlah", orientation="h", text="Jumlah", custom_data=["Nama", "Kunci"],
                 color_discrete_sequence=["#1F4E8C"])
    fig.update_yaxes(categoryorder="total ascending", title=None)
    pasang_hover(fig, judul_nama(df), "<b>%{y}</b><br>Jumlah: %{x}")
    fig.update_traces(textposition="outside", cliponaxis=False)
    return tata(fig, judul, tinggi=max(300, 40 * len(t) + 120), legend=False)


def donat(df, bagian: dict, judul, warna):
    """Donat. `bagian` = {label: Series bendera}. Tooltip memuat nama."""
    d = pd.DataFrame([{"Bagian": label, "Jumlah": int(b.sum()), "Nama": teks_nama(df[b])} for label, b in bagian.items()])
    d = d[d["Jumlah"] > 0]
    fig = px.pie(d, names="Bagian", values="Jumlah", hole=0.55, color="Bagian", color_discrete_map=warna)
    fig.update_traces(textinfo="value+percent", customdata=d["Nama"].tolist(),
                      hovertemplate="<b>%{label}</b><br>Jumlah: %{value} (%{percent})"
                                    f"<br><br><b>{judul_nama(df)}:</b><br>%{{customdata}}<extra></extra>")
    fig.update_layout(hoverlabel=dict(align="left", bgcolor="white", font_size=12))
    return tata(fig, judul)


def pct(a, b):
    return 100 * a / b if b else 0


KOLOM_BENDERA = ["HKI", "Adopsi", "Melibatkan_Mahasiswa", "Melibatkan_Alumni_Tendik", "Multi_Prodi", "TTG", "IPTEKS",
                 "Bertema_Infokom"]
KOLOM_UANG = ["Usulan_Biaya", "Dana_Internal", "Dana_Eksternal"]
KONFIG_KOLOM = {"Link": st.column_config.LinkColumn("Link bukti", display_text="Buka"),
                "No": st.column_config.NumberColumn(width="small")}


def siapkan_tampil(df):
    """Salinan tabel untuk ditampilkan: bendera jadi ✓, uang jadi Rp, kolom internal (_...) dibuang."""
    d = df[[k for k in df.columns if not str(k).startswith("_")]].copy()
    for k in KOLOM_BENDERA:
        if k in d.columns:
            d[k] = d[k].map({True: "✓", False: ""})
    for k in KOLOM_UANG:
        if k in d.columns:
            d[k] = d[k].map(lambda v: rp(v) if v else "-")
    return d


def butuh(df, nama):
    if df is None or df.empty:
        st.warning(f"Tabel {nama} belum ditemukan di file. Pastikan judul kolomnya sesuai format data asli.")
        return False
    return True


def jenis_kategori(s) -> str:
    t = norm(s)
    return ("Model Pemecahan Masalah" if "pemecahan masalah" in t else "IPTEKS" if "ipteks" in t
            else "Teknologi Tepat Guna" if ("tepat guna" in t or t == "ttg") else s)


# ---------------------------------------------------------------------------
# Bantuan halaman
# ---------------------------------------------------------------------------
DETAIL_PKM = ["No", "Tahun", "TS", "Judul", "Ketua", "Tim", "Kategori", "Skema", "Usulan_Biaya", "HKI", "Adopsi"]
DETAIL_PEN = ["No", "Tahun", "TS", "Judul", "Ketua", "Dosen", "Kategori", "Dana_Internal", "Dana_Eksternal", "HKI"]
DETAIL_PUB = ["No", "TS", "Judul", "Dosen", "Jenis", "Total_Sitasi", "Link"]


def ts_aktif() -> list:
    pilih = st.session_state.get("pilih_ts") or URUT_TS
    return [t for t in URUT_TS if t in pilih]


def data_ts(nama):
    """Tabel dengan kolom TS, sudah disaring sesuai pilihan TS di sidebar."""
    df = st.session_state.get(nama, pd.DataFrame())
    return saring_ts(tambah_ts(df)) if not df.empty else df


JUDUL = {1: "HKI & Adopsi", 2: "Publikasi per Kategori Jurnal", 3: "Sitasi Publikasi", 4: "Dana Penelitian & PkM",
         5: "DTPR & Luarannya", 6: "Portofolio Dosen", 7: "Ketua Penelitian & PkM"}


def pertanyaan(no, teks_):
    st.title(f"{no} · {JUDUL[no]}")
    st.info(f"**Pertanyaan {no}:** {teks_}", icon=":material/help:")
    st.caption("Rentang: " + ", ".join(nama_ts(t) for t in ts_aktif()) + " · klik titik/batang grafik untuk melihat nama & daftar kegiatan.")


def warna_ts():
    return {nama_ts(t): WARNA_TS[t] for t in URUT_TS}


def nomor_dari_teks(t) -> list:
    """'1, 5, 11' -> [1, 5, 11]; '-' -> []."""
    return [int(x) for x in re.findall(r"\d+", str(t))]


def persen_teks(a, b):
    return f"{a} ({pct(a, b):.0f}%)" if b else str(a)


# ---------------------------------------------------------------------------
# Tren naik / turun antar TS (line chart + persen perubahan berwarna) dan scorecard insight
# ---------------------------------------------------------------------------
WARNA_SERI = {
    **WARNA_KATEGORI,
    "Jumlah PkM": "#8B5E3C", "PkM ber-HKI": "#C9A27E", "PkM diadopsi": "#E4A11B",
    "Jumlah penelitian": "#1F4E8C", "Penelitian ber-HKI": "#6FA8DC",
    "% PkM ber-HKI": "#8B5E3C", "% penelitian ber-HKI": "#1F4E8C", "% PkM diadopsi": "#E4A11B",
    "Total publikasi": "#7F7F7F", "Internasional (IB, I)": "#0B2E59", "Nasional terakreditasi (Sinta 1–4)": "#8B5E3C",
    "Tidak terakreditasi (T)": "#9AA3AE", "Belum diisi": "#C8C8C8",
    "Total sitasi": "#7F7F7F", "Nasional tidak terakreditasi": "#9AA3AE", "Nasional terakreditasi": "#8B5E3C",
    "Internasional": "#2F6DB5",
    "Dana internal": "#4C78A8", "Dana eksternal": "#E4A11B", "Total dana penelitian": "#7F7F7F",
    "Usulan biaya PkM": "#8B5E3C",
    "Penelitian": "#1F4E8C", "PkM": "#8B5E3C", "Publikasi": "#4C78A8", "HKI": "#E4A11B", "Keempatnya": "#2F7D4F",
}
HIJAU, MERAH, ABU = "#1E8E3E", "#D93025", "#80868B"
KETERANGAN_PERSEN = ("Persen = perubahan dibanding TS sebelumnya. **Hijau = naik (positif)**, **merah = turun (negatif)**, "
                     "abu-abu = tetap. **N/A** = Not Available (tidak tersedia): datanya kosong atau bernilai 0, "
                     "sehingga persennya tidak dihitung.")


def persen_ubah(a, b) -> str:
    """Perubahan dari a ke b dalam persen: '+33%', '-44%', '0%', atau 'N/A' bila salah satu kosong/0."""
    if not a or not b or pd.isna(a) or pd.isna(b):
        return "N/A"
    if abs(b - a) < 1e-9:
        return "0%"
    return f"{(b - a) / a * 100:+.0f}%"


def tabel_perubahan(m, ts) -> pd.DataFrame:
    """Satu baris per seri, hanya berisi persen perubahan antar-TS (tanpa angka asli)."""
    hasil = []
    for seri in m["Seri"].drop_duplicates():
        d = m[m["Seri"] == seri].set_index("TS")["Nilai"]
        nilai = [float(d.get(t, 0)) for t in ts]
        r = {"Seri": seri}
        for (t1, v1), (t2, v2) in zip(zip(ts, nilai), zip(ts[1:], nilai[1:])):
            r[f"{t1} → {t2}"] = persen_ubah(v1, v2)
        if len(ts) > 2:
            r[f"Keseluruhan {ts[0]} → {ts[-1]}"] = persen_ubah(nilai[0], nilai[-1])
        hasil.append(r)
    return pd.DataFrame(hasil)


def _gaya_persen(v) -> str:
    v = str(v)
    if v.startswith("+"):
        return "background-color: #E6F4EA; color: #137333; font-weight: 600"
    if v == "N/A":
        return "background-color: #F1F3F4; color: #5F6368; font-style: italic"
    if v.startswith("-"):
        return "background-color: #FCE8E6; color: #A50E0E; font-weight: 600"
    if v == "0%":
        return "background-color: #F1F3F4; color: #5F6368"
    return ""


def warnai_perubahan(df):
    kolom = [k for k in df.columns if k != "Seri"]
    gaya = df.style
    return gaya.map(_gaya_persen, subset=kolom) if hasattr(gaya, "map") else gaya.applymap(_gaya_persen, subset=kolom)


def tampil_tren(wadah, baris, judul, satuan="Jumlah", uang=False, persen=False, tabel=True, tinggi=400):
    """Line chart per TS + tabel persen perubahan (hijau naik, merah turun).
    `baris`: list dict berisi TS (kode 'TS-2'/'TS-1'/'TS'), Seri, Nilai; boleh ada Nama + Kunci (klik titik -> pop-up)."""
    ts = ts_aktif()
    m = pd.DataFrame(baris)
    if m.empty:
        wadah.info("Belum ada data untuk grafik ini.")
        return
    m = m[m["TS"].isin(ts)].copy()
    fmt = rp_singkat if uang else ((lambda v: f"{v:.0f}%") if persen else (lambda v: f"{int(round(v))}"))
    m["Label TS"] = m["TS"].map(nama_ts)
    m["Teks"] = [fmt(v) if v else "N/A" for v in m["Nilai"]]
    if "Nama" not in m.columns:
        m["Nama"] = ""
    if "Kunci" not in m.columns:
        m["Kunci"] = None
    m["Nama"] = m["Nama"].fillna("")
    m["Kunci"] = m["Kunci"].astype(object).where(m["Kunci"].notna(), None)
    m["Info"] = ["" if not n else f"<br><br><b>Dosen / tim:</b><br>{n}<br><br><i>Klik titik untuk melihat semua nama</i>"
                 for n in m["Nama"]]
    fig = px.line(m, x="Label TS", y="Nilai", color="Seri", markers=True, text="Teks",
                  custom_data=["Info", "Teks", "Kunci"], color_discrete_map=WARNA_SERI,
                  category_orders={"Label TS": [nama_ts(t) for t in ts], "Seri": list(m["Seri"].drop_duplicates())})
    fig.update_traces(textposition="top center", line=dict(width=3), marker=dict(size=11), cliponaxis=False,
                      unselected=dict(marker=dict(opacity=1)),
                      hovertemplate="<b>%{x}</b> · %{fullData.name}<br>" + satuan + ": %{customdata[1]}%{customdata[0]}"
                                    "<extra></extra>")
    fig.update_layout(hoverlabel=dict(align="left", bgcolor="white", font_size=12))
    fig.update_xaxes(title=None)
    if persen:
        fig.update_yaxes(title=satuan, range=[0, 115], ticksuffix="%")
    else:
        atas = float(m["Nilai"].max() or 0)
        fig.update_yaxes(title=satuan, range=[0, atas * 1.2 + (1 if not uang else 0)])
    tampil(wadah, tata(fig, judul, tinggi=tinggi))
    if tabel and len(ts) >= 2:
        wadah.dataframe(warnai_perubahan(tabel_perubahan(m, ts)), hide_index=True, width="stretch")
        wadah.caption(KETERANGAN_PERSEN)


def judul_tren():
    st.subheader("Tren naik / turun per TS")
    st.caption("Garis menunjukkan perubahan dari TS-2 ke TS. Tabel di bawah grafik berisi persen perubahan: hijau = naik "
               "(positif), merah = turun (negatif). Klik titik untuk melihat nama di baliknya.")


# ---------------------------------------------------------------------------
# Scorecard insight: kartu ringkas (status positif/negatif) -> klik -> pop-up perhitungan, insight, rekomendasi
# ---------------------------------------------------------------------------
STD_PEN_25 = "Standar Mutu Penelitian Universitas Trisakti 2025"
STD_PEN_21 = "Standar Mutu Penelitian Universitas Trisakti 2021"
STD_PKM_25 = "Standar Mutu PkM Universitas Trisakti 2025"


def nilai_per_ts(df, fungsi) -> list:
    """[fungsi(baris TS itu) untuk tiap TS yang dipilih]."""
    return [fungsi(df[df["TS"] == t]) if not df.empty else 0 for t in ts_aktif()]


def kalimat_tren(nilai, fmt=lambda v: str(int(round(v))), ubah=True) -> str:
    """'TS-2 (2021): 16 → TS (2023): 12 (-25%).' — ubah=False untuk nilai yang sudah berupa persen."""
    ts = ts_aktif()
    if len(ts) < 2:
        return ""
    akhir = f" ({persen_ubah(nilai[0], nilai[-1])})." if ubah else "."
    f = lambda v: fmt(v) if v else "N/A"
    return f"{nama_ts(ts[0])}: {f(nilai[0])} → {nama_ts(ts[-1])}: {f(nilai[-1])}{akhir}"


def positif_tren(nilai):
    """Naik dari TS pertama ke TS terakhir yang dipilih = positif, turun = negatif.
    None (abu-abu, N/A) bila hanya 1 TS, nilai awal/akhirnya kosong atau 0, atau nilainya tetap (0%)."""
    if len(nilai) < 2 or not nilai[0] or not nilai[-1]:
        return None
    if abs(nilai[-1] - nilai[0]) < 1e-9:
        return None
    return nilai[-1] > nilai[0]


def _status(positif):
    if positif is None:
        return ABU, "N/A"
    return (HIJAU, "Positif") if positif else (MERAH, "Negatif")


def _gaya_status(v) -> str:
    v = str(v)
    if v.startswith("Memenuhi"):
        return "background-color: #E6F4EA; color: #137333; font-weight: 600"
    if v.startswith("Belum"):
        return "background-color: #FCE8E6; color: #A50E0E; font-weight: 600"
    return _gaya_persen(v)


def warnai_rincian(df):
    kolom = [k for k in df.columns if k in ("Status", "Perubahan")]
    gaya = df.style
    if not kolom:
        return gaya
    return gaya.map(_gaya_status, subset=kolom) if hasattr(gaya, "map") else gaya.applymap(_gaya_status, subset=kolom)


@st.dialog("Scorecard insight", width="large")
def popup_insight(k: dict):
    warna, label = _status(k["positif"])
    e = html_lib.escape
    st.markdown(f'<div style="font-size:1.25rem;font-weight:700">{e(k["judul"])}</div>'
                f'<div style="font-size:2rem;font-weight:700;color:{warna};line-height:1.4">{e(str(k["nilai"]))} '
                + ("" if str(k["nilai"]) == label else
                   f'<span style="background:{warna};color:#fff;border-radius:10px;padding:2px 10px;font-size:0.85rem;'
                   f'vertical-align:middle">{label}</span>') + '</div>', unsafe_allow_html=True)
    if k.get("acuan"):
        st.markdown(f"**Acuan:** {k['acuan']}")
    else:
        st.markdown("**Acuan:** tidak ada target angka di Standar Mutu Universitas Trisakti, jadi dinilai dari perubahan "
                    "TS pertama ke TS terakhir yang dipilih (naik = positif, turun = negatif, tetap/0% = abu-abu N/A).")
    if k.get("hitung"):
        st.markdown("**Perhitungan**")
        st.info(k["hitung"], icon=":material/calculate:")
    if isinstance(k.get("rincian"), pd.DataFrame) and not k["rincian"].empty:
        st.markdown("**Rincian per TS**")
        st.dataframe(warnai_rincian(k["rincian"]), hide_index=True, width="stretch")
    st.markdown(f"**Insight:** {k['insight']}")
    st.markdown(f"**Rekomendasi:** {k['rekomendasi']}")


def kartu_insight(wadah, k: dict, kunci: str):
    """Kartu kecil: judul, nilai, label Positif/Negatif. Tombol 'Lihat insight' membuka pop-up."""
    warna, label = _status(k["positif"])
    e = html_lib.escape
    with wadah.container(border=True):
        st.markdown(
            f'<div style="font-size:0.8rem;opacity:0.8;min-height:2.5em;line-height:1.25">{e(k["judul"])}</div>'
            f'<div style="font-size:1.15rem;font-weight:700;color:{warna};margin-top:2px">{e(str(k["nilai"]))} '
            + ("" if str(k["nilai"]) == label else
               f'<span style="background:{warna};color:#fff;border-radius:8px;padding:1px 7px;font-size:0.68rem;'
               f'font-weight:600;vertical-align:middle">{label}</span>') + '</div>'
            f'<div style="font-size:0.7rem;opacity:0.7;min-height:1.9em;line-height:1.3">{e(k["dasar"])}</div>',
            unsafe_allow_html=True)
        if st.button("Lihat insight", key=kunci, type="tertiary", icon=":material/insights:"):
            popup_insight(k)


def scorecard(daftar: list, per_baris=4, judul="Scorecard insight"):
    st.subheader(judul)
    st.caption("Hijau = positif, merah = negatif, abu-abu = N/A atau tidak ada perubahan (0%). Klik **Lihat insight** untuk melihat perhitungan, insight, dan rekomendasi.")
    trisakti = [k for k in daftar if k.get("acuan")]
    lain = [k for k in daftar if not k.get("acuan")]
    awalan = re.sub(r"\W+", "_", judul)
    for nama_grup, isi in [("Acuan Standar Mutu Universitas Trisakti", trisakti),
                           ("Tanpa target Trisakti (dinilai dari tren / kelengkapan data)", lain)]:
        if not isi:
            continue
        if trisakti and lain:
            st.markdown(f"**{nama_grup}**")
        for i in range(0, len(isi), per_baris):
            kolom = st.columns(per_baris)
            for j, (wadah, k) in enumerate(zip(kolom, isi[i:i + per_baris])):
                kartu_insight(wadah, k, f"ins_{awalan}_{nama_grup[:5]}_{i + j}")


def rincian_tren(nilai, fmt) -> pd.DataFrame:
    ts = ts_aktif()
    return pd.DataFrame([{"TS": nama_ts(t), "Nilai": fmt(v) if v else "N/A",
                          "Perubahan": "—" if i == 0 else persen_ubah(nilai[i - 1], v)} for i, (t, v) in enumerate(zip(ts, nilai))])


def kartu_tren(judul, nilai, satuan_teks, rek_naik, rek_turun, fmt=lambda v: str(int(round(v)))):
    """Kartu yang dinilai dari tren (tidak ada target Trisakti), lengkap dengan perhitungan persen perubahan."""
    pos = positif_tren(nilai)
    ts = ts_aktif()
    if len(nilai) > 1:
        a, b = nilai[0], nilai[-1]
        hitung = (f"Persen perubahan = (nilai {ts[-1]} − nilai {ts[0]}) ÷ nilai {ts[0]} × 100% = "
                  f"({fmt(b)} − {fmt(a)}) ÷ {fmt(a)} × 100% = {persen_ubah(a, b)}." if a and b else
                  f"Nilai {ts[0]} = {fmt(a)} dan nilai {ts[-1]} = {fmt(b)}. Salah satunya kosong atau 0, jadi persen "
                  "perubahan tidak dihitung dan ditulis N/A (Not Available).")
    else:
        hitung = "Pilih minimal 2 TS di sidebar untuk menghitung perubahan."
    return {"judul": judul, "nilai": persen_ubah(nilai[0], nilai[-1]) if len(nilai) > 1 else fmt(nilai[0] if nilai else 0),
            "positif": pos, "dasar": "Dibanding TS sebelumnya", "hitung": hitung,
            "rincian": rincian_tren(nilai, fmt) if len(nilai) > 1 else None,
            "insight": (f"{satuan_teks} {kalimat_tren(nilai, fmt)}" if len(ts) > 1 else
                        "Pilih minimal 2 TS di sidebar untuk melihat naik/turunnya."),
            "rekomendasi": rek_naik if pos or pos is None else rek_turun}


def kartu_target(judul, a, b, label_a, label_b, target, acuan, kode, insight, rek_ok, rek_tidak, per_ts=None,
                 fmt=str):
    """Kartu persen dengan target Trisakti: a ÷ b × 100% dibanding target (≥ target% = positif).
    per_ts = [(a_ts, b_ts) untuk tiap TS yang dipilih] untuk rincian."""
    p = pct(a, b)
    ada = bool(a) and bool(b)
    ok = p >= target if ada else None
    hitung = (f"{label_a} ÷ {label_b} × 100% = {fmt(a)} ÷ {fmt(b)} × 100% = {p:.0f}%. Target ≥{target}% → " +
              ("memenuhi." if ok else f"belum memenuhi (kurang {target - p:.0f} poin persen).")) if ada else \
        (f"{label_a} = {fmt(a)}, {label_b} = {fmt(b)}. Datanya kosong atau 0, jadi persen tidak dihitung (N/A).")
    rincian = None
    if per_ts:
        rincian = pd.DataFrame([{"TS": nama_ts(t), label_a: fmt(x), label_b: fmt(y),
                                 "Persen": f"{pct(x, y):.0f}%" if x and y else "N/A",
                                 "Status": ("Memenuhi" if pct(x, y) >= target else "Belum memenuhi") if x and y else "N/A"}
                                for t, (x, y) in zip(ts_aktif(), per_ts)])
    return {"judul": judul, "nilai": f"{p:.0f}%" if ada else "N/A", "positif": ok, "dasar": f"{kode} · target ≥{target}%",
            "acuan": f"{acuan}, no. {kode.split(' ')[-1]}: target ≥{target}%.", "hitung": hitung, "rincian": rincian,
            "insight": insight, "rekomendasi": rek_ok if ok or ok is None else rek_tidak}


def kartu_per_tahun(judul, nilai, minimal, satuan, acuan, kode, insight_awal, rek_ok, rek_tidak, fmt=str):
    """Kartu dengan target 'minimal X per tahun': positif bila SETIAP TS yang datanya ada memenuhi.
    Tahun yang datanya kosong atau 0 ditulis N/A dan tidak ikut dinilai."""
    ts = ts_aktif()
    status = [None if not v else v >= minimal for v in nilai]  # None = N/A
    dinilai = [s_ for s_ in status if s_ is not None]
    ok = all(dinilai) if dinilai else None
    kurang = [nama_ts(t) for t, s_ in zip(ts, status) if s_ is False]
    kosong = [nama_ts(t) for t, s_ in zip(ts, status) if s_ is None]
    hitung = (f"{satuan} per tahun: " + ", ".join(f"{nama_ts(t)} = {fmt(v) if v else 'N/A'}" for t, v in zip(ts, nilai)) +
              f". Target ≥{fmt(minimal)} setiap tahun → " +
              ("tidak bisa dinilai (semua N/A)." if ok is None else
               "semua tahun yang datanya ada memenuhi." if ok else f"belum memenuhi pada {', '.join(kurang)}.") +
              (f" N/A = data kosong atau 0 pada {', '.join(kosong)}." if kosong else ""))
    rincian = pd.DataFrame([{"TS": nama_ts(t), satuan: fmt(v) if v else "N/A", "Target": f"≥{fmt(minimal)}",
                             "Status": "N/A" if s_ is None else ("Memenuhi" if s_ else "Belum memenuhi")}
                            for t, v, s_ in zip(ts, nilai, status)])
    return {"judul": judul, "nilai": f"{sum(dinilai)}/{len(dinilai)} tahun" if dinilai else "N/A", "positif": ok,
            "dasar": f"{kode} · target ≥{fmt(minimal)} per tahun",
            "acuan": f"{acuan}, no. {kode.split(' ')[-1]}: minimal {fmt(minimal)} per tahun.", "hitung": hitung,
            "rincian": rincian,
            "insight": insight_awal + (f" Di bawah target pada {', '.join(kurang)}." if kurang else
                                       " Semua tahun yang datanya ada memenuhi target." if dinilai else "")
                       + (f" Data {', '.join(kosong)} kosong/0 (N/A)." if kosong else ""),
            "rekomendasi": rek_ok if ok or ok is None else rek_tidak}


# ---------------------------------------------------------------------------
# TAMBAHAN: cetak (print) biodata dosen
# ---------------------------------------------------------------------------
def tren_dosen(p) -> dict:
    """Jumlah kegiatan satu dosen per TS: {seri: {TS: n}}."""
    ts = ts_aktif()
    hasil = {}
    for seri, df in [("Penelitian", p["_pen"]), ("PkM", p["_pkm"]), ("Publikasi", p["_pub"])]:
        hasil[seri] = {t: int((df["TS"] == t).sum()) if not df.empty else 0 for t in ts}
    hasil["HKI"] = {t: sum(int((d["TS"] == t).sum()) for d in (p["_hki_pen"], p["_hki_pkm"]) if not d.empty) for t in ts}
    return hasil


def _e(v) -> str:
    """Teks aman untuk HTML."""
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return "-"
    return html_lib.escape(str(v))


def _tabel_html(df, kolom: dict) -> str:
    """kolom = {nama kolom di df: judul kolom di cetakan}."""
    if df is None or df.empty:
        return '<p class="kosong">Tidak ada.</p>'
    d = siapkan_tampil(df)
    ada = {k: v for k, v in kolom.items() if k in d.columns}
    kepala = "".join(f"<th>{_e(v)}</th>" for v in ada.values())
    isi = "".join("<tr>" + "".join(f'<td{" class=\"pendek\"" if len(str(r[k])) <= 6 else ""}>{_e(r[k])}</td>' for k in ada)
                  + "</tr>" for _, r in d.iterrows())
    return f"<table><thead><tr>{kepala}</tr></thead><tbody>{isi}</tbody></table>"


GAYA_CETAK = """
<style>
  @page { size: A4; margin: 16mm 14mm; }
  body { font-family: Calibri, Arial, sans-serif; color: #2E2A26; font-size: 12px; margin: 0; padding: 12px; background: #fff; }
  .lembar { page-break-after: always; }
  .lembar:last-child { page-break-after: auto; }
  .kop { border-bottom: 3px solid #4A3426; padding-bottom: 8px; margin-bottom: 12px; }
  .kop h1 { font-family: Cambria, Georgia, serif; font-size: 22px; margin: 0; color: #4A3426; }
  .kop p { margin: 2px 0 0; color: #6B5640; }
  table.info td { padding: 3px 10px 3px 0; border: none; }
  .ringkas { display: flex; gap: 8px; margin: 12px 0; }
  .ringkas div { flex: 1; border: 1px solid #D8C9B0; border-radius: 6px; padding: 8px; text-align: center; }
  .ringkas b { display: block; font-size: 20px; color: #1F4E8C; }
  h2 { font-size: 14px; color: #4A3426; margin: 16px 0 6px; border-left: 4px solid #A67C52; padding-left: 6px; }
  table { width: 100%; border-collapse: collapse; margin-bottom: 6px; }
  th, td { border: 1px solid #D8C9B0; padding: 4px 6px; text-align: left; vertical-align: top; }
  th { background: #F4EBDD; }
  td { overflow-wrap: anywhere; }
  td.pendek { white-space: nowrap; overflow-wrap: normal; }
  .kosong { color: #8A7A66; font-style: italic; }
  .kaki { margin-top: 18px; color: #8A7A66; font-size: 10px; }
  .tombol { margin: 0 0 12px; padding: 10px 18px; font-size: 14px; border: 0; border-radius: 6px;
            background: #1F4E8C; color: #fff; cursor: pointer; }
  @media print { .tombol { display: none; } body { padding: 0; } }
</style>
"""


def html_biodata(daftar: list) -> str:
    """Halaman HTML siap print (A4) berisi biodata + kegiatan untuk satu atau beberapa dosen."""
    ts = ts_aktif()
    rentang = ", ".join(nama_ts(t) for t in ts)
    dicetak = datetime.now().strftime("%d-%m-%Y %H:%M")
    lembar = []
    for p in daftar:
        tren = tren_dosen(p)
        baris_tren = ""
        for seri, nilai in tren.items():
            v = [nilai[t] for t in ts]
            arah = persen_ubah(v[0], v[-1]) if len(v) > 1 else "-"
            warna = "#137333" if arah.startswith("+") else "#A50E0E" if arah.startswith("-") else "#5F6368"
            baris_tren += (f"<tr><td>{_e(seri)}</td>" + "".join(f"<td>{n}</td>" for n in v)
                           + f'<td style="color:{warna};font-weight:600">{_e(arah)}</td></tr>')
        kepala_tren = "<th>Kegiatan</th>" + "".join(f"<th>{_e(nama_ts(t))}</th>" for t in ts) + \
                      f"<th>Perubahan {ts[0]} → {ts[-1]}</th>"
        hki = pd.concat([p["_hki_pen"].assign(Asal="Penelitian") if not p["_hki_pen"].empty else pd.DataFrame(),
                         p["_hki_pkm"].assign(Asal="PkM") if not p["_hki_pkm"].empty else pd.DataFrame()])
        lembar.append(f"""
<div class="lembar">
  <div class="kop"><h1>Biodata Dosen</h1><p>Program Studi Sistem Informasi · Dashboard SI-KINERJA</p></div>
  <table class="info">
    <tr><td>Nama</td><td>: <b>{_e(p["Nama"])}</b></td></tr>
    <tr><td>Status</td><td>: Dosen Tetap Program Studi (DTPR)</td></tr>
    <tr><td>Rentang data</td><td>: {_e(rentang)}</td></tr>
  </table>
  <div class="ringkas">
    <div><b>{p["Penelitian"]}</b>Penelitian</div><div><b>{p["PkM"]}</b>PkM</div>
    <div><b>{p["Publikasi"]}</b>Publikasi</div><div><b>{p["HKI"]}</b>HKI</div><div><b>{p["Sitasi"]}</b>Sitasi</div>
  </div>
  <h2>Perkembangan per TS</h2>
  <table><thead><tr>{kepala_tren}</tr></thead><tbody>{baris_tren}</tbody></table>
  <h2>Penelitian ({p["Penelitian"]})</h2>
  {_tabel_html(p["_pen"], {"No": "No", "Tahun": "Tahun", "TS": "TS", "Judul": "Judul", "Kategori": "Kategori",
                           "Dana_Internal": "Dana internal", "Dana_Eksternal": "Dana eksternal", "HKI": "HKI"})}
  <h2>Pengabdian kepada Masyarakat ({p["PkM"]})</h2>
  {_tabel_html(p["_pkm"], {"No": "No", "Tahun": "Tahun", "TS": "TS", "Judul": "Judul", "Skema": "Skema",
                           "Usulan_Biaya": "Usulan biaya", "HKI": "HKI", "Adopsi": "Diadopsi"})}
  <h2>Publikasi ({p["Publikasi"]})</h2>
  {_tabel_html(p["_pub"], {"No": "No", "TS": "TS", "Judul": "Judul", "Jenis": "Jenis jurnal", "Total_Sitasi": "Sitasi",
                           "Link": "Link bukti"})}
  <h2>HKI ({p["HKI"]})</h2>
  {_tabel_html(hki, {"Asal": "Asal", "No": "No", "Tahun": "Tahun", "TS": "TS", "Judul": "Judul kegiatan"})}
  <p class="kaki">Dicetak dari dashboard SI-KINERJA pada {dicetak}. Data sesuai file yang di-upload.</p>
</div>""")
    judul = "Biodata " + (daftar[0]["Nama"] if len(daftar) == 1 else "DTPR")
    return (f'<!doctype html><html lang="id"><head><meta charset="utf-8"><title>{_e(judul)}</title>{GAYA_CETAK}</head>'
            f'<body><button class="tombol" onclick="window.print()">Print / Simpan sebagai PDF</button>'
            f'{"".join(lembar)}</body></html>')


def nama_file(s) -> str:
    return re.sub(r"[^A-Za-z0-9]+", "_", str(s)).strip("_")[:60] or "dosen"


def bagian_cetak(porto, key):
    """Pilih dosen -> pratinjau biodata + tombol Print + unduh (satu dosen / semua dosen)."""
    st.subheader("Cetak biodata dosen")
    st.caption("Pilih dosen, lalu klik **Print / Simpan sebagai PDF** di pratinjau. Bisa juga diunduh sebagai file HTML "
               "lalu dibuka di browser dan di-print.")
    i = st.selectbox("Pilih dosen", range(len(porto)), format_func=lambda k: porto[k]["Nama"], key=f"cetak_{key}")
    satu = html_biodata([porto[i]])
    c1, c2 = st.columns(2)
    c1.download_button("Unduh biodata dosen ini (.html)", satu, f"Biodata_{nama_file(porto[i]['Nama'])}.html",
                       "text/html", width="stretch", key=f"unduh_satu_{key}")
    c2.download_button(f"Unduh biodata semua DTPR ({len(porto)} dosen, .html)", html_biodata(porto),
                       "Biodata_semua_DTPR.html", "text/html", width="stretch", key=f"unduh_semua_{key}")
    with st.expander("Pratinjau biodata", expanded=True):
        components.html(satu, height=900, scrolling=True)


# ---------------------------------------------------------------------------
# Pertanyaan 1 – HKI & adopsi
# ---------------------------------------------------------------------------
def scorecard_hki(pkm, pen):
    n_pkm, n_pen = len(pkm), len(pen)
    k = []
    if n_pkm:
        h = int(pkm["HKI"].sum())
        k.append(kartu_target(
            "PkM yang menghasilkan HKI", h, n_pkm, "PkM ber-HKI", "Jumlah PkM", 10, STD_PKM_25, "PkM 3.1.2",
            f"{h} dari {n_pkm} PkM punya HKI.",
            "Pertahankan: jadikan HKI (modul, video, aplikasi) luaran wajib di setiap proposal PkM.",
            "Wajibkan minimal satu luaran HKI di proposal PkM dan bantu dosen mendaftarkannya ke DJKI.",
            nilai_per_ts(pkm, lambda d: (int(d["HKI"].sum()), len(d)))))
    if n_pen:
        h = int(pen["HKI"].sum())
        k.append(kartu_target(
            "Penelitian yang menghasilkan hak cipta", h, n_pen, "Penelitian ber-HKI", "Jumlah penelitian", 100,
            STD_PEN_25 + " (minimal 1 hak cipta per penelitian)", "Penelitian 1.1.2",
            f"{h} dari {n_pen} penelitian punya HKI; {n_pen - h} belum.",
            "Pertahankan; catat jenis dan nomor HKI agar siap diisi ke LKPS Tabel 3.C.3.",
            f"Daftarkan hak cipta untuk {n_pen - h} penelitian yang belum punya HKI, misalnya modul, poster, atau "
            "program komputer hasil penelitian.",
            nilai_per_ts(pen, lambda d: (int(d["HKI"].sum()), len(d)))))
        m = int(pen["Melibatkan_Mahasiswa"].sum())
        k.append(kartu_target(
            "Penelitian yang melibatkan mahasiswa", m, n_pen, "Penelitian dengan mahasiswa", "Jumlah penelitian", 25,
            STD_PEN_21, "Penelitian 2.2.5", f"{m} dari {n_pen} penelitian melibatkan mahasiswa.",
            "Pertahankan dan arahkan keterlibatan mahasiswa menjadi bahan skripsi.",
            "Libatkan minimal satu mahasiswa di setiap penelitian, misalnya sebagai asisten atau dari topik skripsi.",
            nilai_per_ts(pen, lambda d: (int(d["Melibatkan_Mahasiswa"].sum()), len(d)))))
    if n_pkm:
        k.append(kartu_per_tahun(
            "PkM Teknologi Tepat Guna (TTG)", nilai_per_ts(pkm, lambda d: int(d["TTG"].sum())), 1, "PkM TTG",
            STD_PKM_25, "PkM 3.1.4", f"Total {int(pkm['TTG'].sum())} PkM TTG.",
            "Pertahankan; dokumentasikan alat/teknologi yang diserahkan ke mitra.",
            "Rencanakan minimal satu PkM TTG setiap tahun, misalnya aplikasi sederhana untuk UMKM atau sekolah."))
        k.append(kartu_per_tahun(
            "PkM pengembangan IPTEKS", nilai_per_ts(pkm, lambda d: int(d["IPTEKS"].sum())), 1, "PkM IPTEKS",
            STD_PKM_25, "PkM 3.1.5", f"Total {int(pkm['IPTEKS'].sum())} PkM pengembangan IPTEKS.",
            "Pertahankan.", "Rencanakan minimal satu PkM pengembangan IPTEKS setiap tahun."))
        a = int(pkm["Melibatkan_Alumni_Tendik"].sum())
        k.append(kartu_target(
            "PkM yang melibatkan alumni & tendik", a, n_pkm, "PkM dengan alumni/tendik", "Jumlah PkM", 10, STD_PKM_25,
            "PkM 3.5.4", f"{a} dari {n_pkm} PkM melibatkan alumni atau tenaga kependidikan.",
            "Pertahankan.", "Ajak alumni dan tendik sebagai anggota tim PkM.",
            nilai_per_ts(pkm, lambda d: (int(d["Melibatkan_Alumni_Tendik"].sum()), len(d)))))
        mp = int(pkm["Multi_Prodi"].sum())
        k.append(kartu_target(
            "PkM multi program studi", mp, n_pkm, "PkM multi prodi", "Jumlah PkM", 80, STD_PKM_25, "PkM 3.5.4",
            f"{mp} dari {n_pkm} PkM melibatkan lebih dari satu program studi.",
            "Pertahankan kolaborasi lintas prodi.", "Libatkan dosen dari prodi lain di setiap tim PkM.",
            nilai_per_ts(pkm, lambda d: (int(d["Multi_Prodi"].sum()), len(d)))))
        ado = nilai_per_ts(pkm, lambda d: pct(int(d["Adopsi"].sum()), len(d)))
        kt = kartu_tren("PkM yang diadopsi masyarakat (%)", ado, "Persen PkM diadopsi",
                        "Kumpulkan surat keterangan adopsi dari mitra sebagai bukti fisik untuk asesor.",
                        "Rancang PkM bersama mitra sejak awal agar hasilnya dipakai berkelanjutan, lalu minta surat "
                        "keterangan adopsi.", fmt=lambda v: f"{v:.0f}%")
        if len(ado) > 1 and ado[0] and ado[-1]:
            kt["nilai"] = f"{ado[0]:.0f}% → {ado[-1]:.0f}%"  # lebih mudah dibaca daripada persen dari persen
        kt["insight"] = (f"{int(pkm['Adopsi'].sum())} dari {n_pkm} PkM diadopsi mitra/masyarakat. "
                         + kalimat_tren(ado, lambda v: f"{v:.0f}%", ubah=False))
        k.append(kt)
        k.append(kartu_tren("Jumlah PkM", nilai_per_ts(pkm, len), "Jumlah PkM",
                            "Pertahankan jumlah PkM tiap tahun dan ajak dosen yang belum aktif ikut serta.",
                            "Tetapkan target minimal PkM per dosen per tahun dan buka skema PkM internal pada tahun "
                            "yang kegiatannya sedikit."))
    if n_pen:
        k.append(kartu_tren("Jumlah penelitian", nilai_per_ts(pen, len), "Jumlah penelitian",
                            "Pertahankan dan arahkan sebagian penelitian ke hibah eksternal.",
                            "Dorong setiap dosen mengajukan minimal satu proposal penelitian per tahun (hibah internal "
                            "atau eksternal) dan adakan klinik proposal sebelum batas pengajuan."))
    scorecard(k)


def halaman_hki():
    pertanyaan(1, "Berapa PkM dan penelitian yang mendapat HKI per TS (jumlah & persen), dan berapa PkM yang diadopsi?")
    pkm, pen = data_ts("pkm"), data_ts("pen")
    if pkm.empty and pen.empty:
        butuh(pkm, "PkM (kolom 'Judul Pengabdian') dan Penelitian (kolom 'Judul Penelitian')")
        return
    n_pkm, n_pen = len(pkm), len(pen)
    h_pkm = int(pkm["HKI"].sum()) if n_pkm else 0
    h_pen = int(pen["HKI"].sum()) if n_pen else 0
    a_pkm = int(pkm["Adopsi"].sum()) if n_pkm else 0
    c = st.columns(4)
    kartu(c[0], "PkM mendapat HKI", h_pkm, teks_=persen_teks(h_pkm, n_pkm), bantuan=f"dari {n_pkm} PkM")
    kartu(c[1], "Penelitian mendapat HKI", h_pen, teks_=persen_teks(h_pen, n_pen), bantuan=f"dari {n_pen} penelitian")
    kartu(c[2], "Total kegiatan ber-HKI", h_pkm + h_pen)
    kartu(c[3], "PkM diadopsi", a_pkm, teks_=persen_teks(a_pkm, n_pkm), bantuan=f"dari {n_pkm} PkM")

    scorecard_hki(pkm, pen)

    st.subheader("Grafik per TS")
    tren_pkm, tren_pen, tren_persen, tabel = [], [], [], []
    for t in ts_aktif():
        dp = pkm[pkm["TS"] == t] if n_pkm else pkm
        dn = pen[pen["TS"] == t] if n_pen else pen
        hp = dp[dp["HKI"]] if n_pkm else dp
        hn = dn[dn["HKI"]] if n_pen else dn
        ap = dp[dp["Adopsi"]] if n_pkm else dp
        for seri, d, det, wadah in [("Jumlah PkM", dp, DETAIL_PKM, tren_pkm), ("PkM ber-HKI", hp, DETAIL_PKM, tren_pkm),
                                    ("PkM diadopsi", ap, DETAIL_PKM, tren_pkm),
                                    ("Jumlah penelitian", dn, DETAIL_PEN, tren_pen),
                                    ("Penelitian ber-HKI", hn, DETAIL_PEN, tren_pen)]:
            wadah.append({"TS": t, "Seri": seri, "Nilai": len(d), "Nama": teks_nama(d),
                          "Kunci": daftar_lengkap("HKI & adopsi per TS", f"{seri} · {nama_ts(t)}", d, det)})
        for seri, h, d, det in [("% PkM ber-HKI", hp, dp, DETAIL_PKM), ("% penelitian ber-HKI", hn, dn, DETAIL_PEN),
                                ("% PkM diadopsi", ap, dp, DETAIL_PKM)]:
            tren_persen.append({"TS": t, "Seri": seri, "Nilai": round(pct(len(h), len(d)), 1), "Nama": teks_nama(h),
                                "Kunci": daftar_lengkap("Persen per TS", f"{seri} · {nama_ts(t)}", h, det)})
        tabel.append({"TS": nama_ts(t), "PkM": len(dp), "PkM ber-HKI": len(hp), "% PkM ber-HKI": f"{pct(len(hp), len(dp)):.1f}%",
                      "PkM diadopsi": len(ap), "% PkM diadopsi": f"{pct(len(ap), len(dp)):.1f}%", "Penelitian": len(dn),
                      "Penelitian ber-HKI": len(hn), "% penelitian ber-HKI": f"{pct(len(hn), len(dn)):.1f}%"})
    g1, g2 = st.columns(2)
    if n_pkm:
        tampil_tren(g1, tren_pkm, "PkM: jumlah, HKI, dan adopsi per TS", satuan="Jumlah")
    else:
        g1.info("Tabel PkM belum ada.")
    if n_pen:
        tampil_tren(g2, tren_pen, "Penelitian: jumlah dan HKI per TS", satuan="Jumlah")
    else:
        g2.info("Tabel penelitian belum ada.")
    tampil_tren(st, [b for b in tren_persen if (n_pkm or "PkM" not in b["Seri"]) and (n_pen or "penelitian" not in b["Seri"])],
                "Persen kegiatan ber-HKI dan diadopsi per TS", satuan="Persen", persen=True, tabel=False)
    st.dataframe(pd.DataFrame(tabel), hide_index=True, width="stretch")
    st.caption("Persen = kegiatan yang mendapat HKI ÷ jumlah kegiatan pada TS itu. PkM dihitung diadopsi bila kolom "
               "Adopsi di PKM2 terisi, atau nomornya tercantum di kolom 'Nomer PKM yang Diadopsi' (PKM1).")


# ---------------------------------------------------------------------------
# Pertanyaan 2 – Publikasi per kategori jurnal
# ---------------------------------------------------------------------------
def _dosen_per_ts(porto, syarat):
    """[(jumlah dosen yang memenuhi syarat pada TS itu, jumlah DTPR) untuk tiap TS]."""
    n = len(porto)
    return [(sum(1 for p in porto if not p["_pub"].empty and syarat(p["_pub"][p["_pub"]["TS"] == t])), n)
            for t in ts_aktif()]


def scorecard_publikasi(pub):
    porto = hitung_portofolio()
    n = len(porto)
    k = []
    if n:
        sinta_ok = lambda d: bool(d["Kode"].isin(["S1", "S2", "S3", "S4"]).any())
        ib_ok = lambda d: bool((d["Kode"] == "IB").any())
        sinta = sum(1 for p in porto if not p["_pub"].empty and sinta_ok(p["_pub"]))
        ib = sum(1 for p in porto if not p["_pub"].empty and ib_ok(p["_pub"]))
        k.append(kartu_target(
            "Dosen publikasi di jurnal SINTA (Sinta 1–4)", sinta, n, "DTPR dengan publikasi Sinta 1–4", "Jumlah DTPR", 75,
            STD_PEN_25, "Penelitian 1.1.2", f"{sinta} dari {n} DTPR punya publikasi di jurnal Sinta 1–4.",
            "Pertahankan dan arahkan artikel berikutnya ke Sinta 1–2.",
            "Bentuk kelompok menulis dan targetkan setiap DTPR minimal 1 artikel di jurnal Sinta 1–4 per tahun.",
            _dosen_per_ts(porto, sinta_ok)))
        k.append(kartu_target(
            "Dosen publikasi di jurnal internasional bereputasi", ib, n, "DTPR dengan publikasi IB", "Jumlah DTPR", 30,
            STD_PEN_25, "Penelitian 1.1.2", f"{ib} dari {n} DTPR punya publikasi di jurnal internasional bereputasi (IB).",
            "Pertahankan dan perluas kolaborasi internasional.",
            "Bangun kolaborasi dengan peneliti luar negeri dan manfaatkan bantuan biaya publikasi serta proofreading "
            "dari universitas.", _dosen_per_ts(porto, ib_ok)))
    jumlah = nilai_per_ts(pub, len)
    kt = kartu_tren("Jumlah publikasi", jumlah, "Jumlah publikasi",
                    "Pertahankan; targetkan minimal satu publikasi per DTPR per tahun.",
                    "Jadwalkan target terbit tiap semester dan pantau naskah yang sedang direview.")
    if len(jumlah) > 1 and jumlah[0] == 0:
        kt["insight"] += " Catatan: bila TS awal 0, kemungkinan data publikasi tahun itu belum diisi."
    k.append(kt)
    kosong = int((pub["Kode"] == "Belum diisi").sum())
    k.append({
        "judul": "Publikasi yang jenis jurnalnya belum diisi", "nilai": kosong, "positif": kosong == 0,
        "dasar": "Kelengkapan data LKPS 3.C.2",
        "hitung": f"Jumlah baris di Tabel 3.C.2 yang kolom Jenis Publikasi-nya kosong = {kosong} dari {len(pub)} publikasi.",
        "insight": ("Semua publikasi sudah punya jenis jurnal." if kosong == 0 else
                    f"{kosong} publikasi belum punya jenis jurnal, jadi tidak masuk hitungan 7 kategori."),
        "rekomendasi": ("Pertahankan kelengkapan data." if kosong == 0 else
                        "Lengkapi kolom Jenis Publikasi (IB / I / S1–S4 / T) di file Excel.")})
    scorecard(k)


def halaman_publikasi():
    pertanyaan(2, "Berapa publikasi DTPR per TS menurut 7 kategori jurnal (IB, I, Sinta 1–4, T), dan berapa persen "
                  "yang terbit di jurnal terakreditasi?")
    pub = data_ts("pub")
    if not butuh(pub, "Publikasi 3.C.2 (kolom 'Judul Publikasi')"):
        return
    semua_pub = pub
    ada = KATEGORI_PUB + [k for k in ["S5", "S6", "Belum diisi"] if (pub["Kode"] == k).any()]
    pilih = st.multiselect("Filter kategori jurnal", [NAMA_KATEGORI[k] for k in ada],
                           default=[NAMA_KATEGORI[k] for k in ada], key="filter_kategori")
    pub = pub[pub["Jenis"].isin(pilih)]
    n = len(pub)
    n_int = int(pub["Kode"].isin(["IB", "I"]).sum())
    n_sinta = int(pub["Kode"].isin(["S1", "S2", "S3", "S4"]).sum())
    n_t = int(pub["Kode"].isin(["T", "S5", "S6"]).sum())
    c = st.columns(5)
    kartu(c[0], "Jumlah publikasi", n)
    kartu(c[1], "Internasional (IB + I)", n_int, teks_=persen_teks(n_int, n))
    kartu(c[2], "Sinta 1–4", n_sinta, teks_=persen_teks(n_sinta, n), bantuan="Jurnal nasional terakreditasi")
    kartu(c[3], "Tidak terakreditasi (T)", n_t, teks_=persen_teks(n_t, n))
    kartu(c[4], "Terakreditasi + internasional", n_int + n_sinta, teks_=f"{pct(n_int + n_sinta, n):.0f}%",
          bantuan="(IB + I + Sinta 1–4) ÷ jumlah publikasi")

    scorecard_publikasi(semua_pub)
    if pub.empty:
        st.info("Tidak ada publikasi untuk filter ini.")
        return

    st.subheader("Grafik per TS")
    g1, g2 = st.columns([3, 2])
    judul = "Publikasi per TS menurut kategori jurnal"
    tampak = [k for k in ada if (pub["Kode"] == k).any()]
    tren = []
    for t in ts_aktif():
        d = pub[pub["TS"] == t]
        tren.append({"TS": t, "Seri": "Total publikasi", "Nilai": len(d), "Nama": teks_nama(d),
                     "Kunci": daftar_lengkap(judul, f"Total publikasi · {nama_ts(t)}", d, DETAIL_PUB)})
        for k in tampak:
            sub = d[d["Kode"] == k]
            tren.append({"TS": t, "Seri": NAMA_KATEGORI[k], "Nilai": len(sub), "Nama": teks_nama(sub),
                         "Kunci": daftar_lengkap(judul, f"{NAMA_KATEGORI[k]} · {nama_ts(t)}", sub, DETAIL_PUB)})
    tampil_tren(g1, tren, judul, satuan="Publikasi", tinggi=420)
    kel = pub.groupby("Kelompok").size().reset_index(name="Jumlah")
    fig = px.pie(kel, names="Kelompok", values="Jumlah", hole=0.55, color="Kelompok",
                 color_discrete_map={"Internasional (IB, I)": "#0B2E59", "Nasional terakreditasi (Sinta 1–4)": "#8B5E3C",
                                     "Tidak terakreditasi (T)": "#9AA3AE", "Belum diisi": "#EEEEEE"})
    fig.update_traces(textinfo="value+percent", hovertemplate="<b>%{label}</b><br>%{value} publikasi (%{percent})<extra></extra>")
    g2.plotly_chart(tata(fig, "Komposisi: internasional / terakreditasi / tidak", tinggi=420), width="stretch")

    st.subheader("Rekap format LKPS Tabel 3.C.2")
    rekap = []
    for k in ada:
        r = {"Jenis publikasi": NAMA_KATEGORI[k]}
        for t in URUT_TS:
            r[t] = int(((pub["Kode"] == k) & (pub["TS"] == t)).sum())
        r["Jumlah"] = sum(r[t] for t in URUT_TS)
        rekap.append(r)
    rekap = pd.DataFrame(rekap)
    rekap.loc[len(rekap)] = ["Jumlah", *rekap[URUT_TS + ["Jumlah"]].sum().tolist()]
    st.dataframe(rekap, hide_index=True, width="stretch")
    with st.expander("Lihat daftar publikasi"):
        st.dataframe(siapkan_tampil(pub)[DETAIL_PUB], hide_index=True, width="stretch", column_config=KONFIG_KOLOM)
    st.caption("Terakreditasi nasional = Sinta 1–4; tidak ber-Sinta = tidak terakreditasi (T). "
               "Publikasi dengan beberapa penulis dosen dihitung satu kali di sini.")


# ---------------------------------------------------------------------------
# Pertanyaan 3 – Sitasi
# ---------------------------------------------------------------------------
def pendek(s, n=55):
    s = str(s)
    return s if len(s) <= n else s[:n - 1].rstrip() + "…"


def scorecard_sitasi(pub):
    porto = hitung_portofolio()
    n = len(porto)
    k = []
    if n:
        disitasi = sum(1 for p in porto if p["Sitasi"] > 0)
        k.append(kartu_target(
            "Dosen yang artikelnya disitasi", disitasi, n, "DTPR yang disitasi", "Jumlah DTPR", 50,
            STD_PEN_25 + " (artikel disitasi dalam 3 tahun, program sarjana)", "Penelitian 1.1.3",
            f"{disitasi} dari {n} DTPR punya artikel yang sudah disitasi.",
            "Pertahankan; pantau sitasi tiap semester di Google Scholar / SINTA.",
            "Unggah artikel ke Google Scholar, SINTA, dan repositori kampus, lalu sebarkan ke komunitas bidangnya "
            "supaya lebih banyak dibaca dan dikutip.",
            _dosen_per_ts(porto, lambda d: bool((d["Total_Sitasi"] > 0).any()))))
    k.append(kartu_tren("Total sitasi", nilai_per_ts(pub, lambda d: int(d["Total_Sitasi"].sum())), "Total sitasi",
                        "Pertahankan; perbanyak publikasi di jurnal yang mudah diakses (open access).",
                        "Perbanyak publikasi open access dan perbarui profil Google Scholar/SINTA setiap dosen."))
    k.append(kartu_tren("Sitasi dari tingkat internasional",
                        nilai_per_ts(pub, lambda d: int(d[KOLOM_SITASI["Internasional"]].sum())), "Sitasi internasional",
                        "Pertahankan dan perluas jejaring penelitian internasional.",
                        "Terbitkan di jurnal atau prosiding internasional berindeks agar dibaca peneliti luar negeri."))
    scorecard(k)


def halaman_sitasi():
    pertanyaan(3, "Berapa jumlah sitasi publikasi DTPR menurut tingkatnya (nasional tidak terakreditasi, nasional "
                  "terakreditasi, internasional), dan publikasi atau dosen mana yang paling banyak disitasi?")
    pub = data_ts("pub")
    if not butuh(pub, "Publikasi 3.C.2 (kolom 'Judul Publikasi')"):
        return
    total = int(pub["Total_Sitasi"].sum())
    disitasi = int((pub["Total_Sitasi"] > 0).sum())
    c = st.columns(4)
    kartu(c[0], "Total sitasi", total)
    kartu(c[1], "Publikasi yang disitasi", disitasi, teks_=persen_teks(disitasi, len(pub)), bantuan=f"dari {len(pub)} publikasi")
    kartu(c[2], "Rata-rata sitasi per publikasi", 0, teks_=f"{total / len(pub):.1f}" if len(pub) else "0")
    kartu(c[3], "Sitasi internasional", int(pub[KOLOM_SITASI["Internasional"]].sum()))

    scorecard_sitasi(pub)

    st.subheader("Grafik per TS")
    g1, g2 = st.columns(2)
    judul = "Jumlah sitasi menurut tingkat per TS"
    tren = []
    for t in ts_aktif():
        d = pub[pub["TS"] == t]
        punya = d[d["Total_Sitasi"] > 0]
        tren.append({"TS": t, "Seri": "Total sitasi", "Nilai": int(d["Total_Sitasi"].sum()), "Nama": teks_nama(punya),
                     "Kunci": daftar_lengkap(judul, f"Total sitasi · {nama_ts(t)}", punya, DETAIL_PUB)})
        for tingkat in TINGKAT_SITASI:
            kol = KOLOM_SITASI[tingkat]
            sub = d[d[kol] > 0]
            tren.append({"TS": t, "Seri": tingkat, "Nilai": int(d[kol].sum()), "Nama": teks_nama(sub),
                         "Kunci": daftar_lengkap(judul, f"{tingkat} · {nama_ts(t)}", sub, DETAIL_PUB)})
    tampil_tren(g1, tren, judul, satuan="Sitasi")

    judul = "10 publikasi dengan sitasi terbanyak"
    top = pub[pub["Total_Sitasi"] > 0].sort_values("Total_Sitasi", ascending=False).head(10)
    if top.empty:
        g2.info("Belum ada publikasi yang jumlah sitasinya terisi.")
    else:
        top = top.assign(Label=[f"{i + 1}. {pendek(j, 45)}" for i, j in enumerate(top["Judul"])])
        top["Nama"] = [teks_nama(top.loc[[i]]) for i in top.index]
        top["Kunci"] = [daftar_lengkap(judul, pendek(top.loc[i, "Judul"], 80), top.loc[[i]], DETAIL_PUB) for i in top.index]
        top["Rincian"] = [" · ".join(f"{t}: {int(r[KOLOM_SITASI[t]])}" for t in TINGKAT_SITASI) for _, r in top.iterrows()]
        fig = px.bar(top, y="Label", x="Total_Sitasi", orientation="h", text="Total_Sitasi",
                     custom_data=["Nama", "Rincian", "Kunci"], color_discrete_sequence=["#1F4E8C"])
        fig.update_yaxes(categoryorder="array", categoryarray=list(top["Label"])[::-1], title=None)
        fig.update_xaxes(title="Sitasi")
        fig.update_traces(textposition="outside", cliponaxis=False)
        pasang_hover(fig, "Penulis", "<b>%{y}</b><br>Total sitasi: %{x}<br>%{customdata[1]}")
        tampil(g2, tata(fig, judul, tinggi=400, legend=False))

    st.subheader("Dosen yang paling banyak disitasi")
    porto = hitung_portofolio()
    d = pd.DataFrame([{"Nama": p["Nama"], "Sitasi": p["Sitasi"], "Publikasi": p["Publikasi"], "Kunci": f"dosen|{i}"}
                      for i, p in enumerate(porto) if p["Publikasi"]])
    if d.empty:
        st.info("Belum ada publikasi yang penulisnya cocok dengan nama DTPR.")
    else:
        d = d.sort_values(["Sitasi", "Publikasi"])
        fig = px.bar(d, y="Nama", x="Sitasi", orientation="h", text="Sitasi", custom_data=["Publikasi", "Kunci"],
                     color_discrete_sequence=["#8B5E3C"], labels={"Nama": ""})
        fig.update_yaxes(categoryorder="array", categoryarray=list(d["Nama"]))
        fig.update_traces(textposition="outside", cliponaxis=False, unselected=dict(marker=dict(opacity=1)),
                          hovertemplate="<b>%{y}</b><br>Total sitasi: %{x}<br>Publikasi: %{customdata[0]}"
                                        "<br><br><i>Klik batang untuk melihat portofolio dosen</i><extra></extra>")
        tampil(st, tata(fig, "Total sitasi per DTPR", tinggi=max(300, 32 * len(d) + 120), legend=False), popup_portofolio)
    st.caption("Sitasi satu publikasi dihitung untuk setiap DTPR penulisnya (sesuai konfirmasi: publikasi dihitung "
               "ke semua dosen). Sitasi diambil dari kolom 'jumlah sitasi'.")


# ---------------------------------------------------------------------------
# Pertanyaan 4 – Dana
# ---------------------------------------------------------------------------
def scorecard_dana(pen, pkm):
    n = len(st.session_state.get("relasi", []))
    k = []
    if not pen.empty:
        di, de = pen["Dana_Internal"].sum(), pen["Dana_Eksternal"].sum()
        if n:
            per_tahun = nilai_per_ts(pen, lambda d: (d["Dana_Internal"].sum() + d["Dana_Eksternal"].sum()) / n)
            kd = kartu_per_tahun(
                "Dana penelitian per dosen per tahun", per_tahun, 10e6, "Dana per DTPR", STD_PEN_25, "Penelitian 3.2.4",
                f"Rata-rata {rp_singkat(sum(per_tahun) / len(per_tahun))} per DTPR per tahun.",
                "Pertahankan dan ratakan pendanaan tiap tahun.",
                "Tambah pengajuan hibah dan alokasi dana internal sampai minimal Rp10 juta per dosen setiap tahun.",
                fmt=rp_singkat)
            kd["hitung"] = f"Dana per DTPR = (dana internal + eksternal pada TS itu) ÷ {n} DTPR. " + kd["hitung"]
            k.append(kd)
        total = di + de
        tot_ts = lambda d: d["Dana_Internal"].sum() + d["Dana_Eksternal"].sum()
        k.append(kartu_target(
            "Porsi dana penelitian dari Universitas (internal)", di, total, "Dana internal", "Total dana", 60,
            STD_PEN_25, "Penelitian 3.2.4", f"Dana internal {rp_singkat(di)} dari total {rp_singkat(total)}.",
            "Dukungan universitas sudah cukup; gunakan sebagai modal awal untuk mengejar hibah eksternal.",
            "Ajukan tambahan dana penelitian internal ke LPPM.",
            nilai_per_ts(pen, lambda d: (d["Dana_Internal"].sum(), tot_ts(d))), fmt=rp_singkat))
        k.append(kartu_target(
            "Porsi dana penelitian dari luar (eksternal)", de, total, "Dana eksternal", "Total dana", 30,
            STD_PEN_25 + " (komposisi: 30% dalam negeri, 10% luar negeri)", "Penelitian 3.2.4",
            f"Dana eksternal {rp_singkat(de)} dari total {rp_singkat(total)}.",
            "Pertahankan dan coba sumber dana luar negeri.",
            "Perbanyak pengajuan hibah kementerian, kerja sama industri, dan hibah luar negeri.",
            nilai_per_ts(pen, lambda d: (d["Dana_Eksternal"].sum(), tot_ts(d))), fmt=rp_singkat))
    if not pkm.empty and n:
        per_tahun = nilai_per_ts(pkm, lambda d: d["Usulan_Biaya"].sum() / n)
        kosong = int((pkm["Usulan_Biaya"] == 0).sum())
        kd = kartu_per_tahun(
            "Dana PkM per dosen per tahun", per_tahun, 5e6, "Dana PkM per DTPR", STD_PKM_25, "PkM 3.8.2",
            f"Rata-rata {rp_singkat(sum(per_tahun) / len(per_tahun))} per DTPR per tahun."
            + (f" {kosong} PkM belum diisi usulan biayanya, jadi angka sebenarnya bisa lebih tinggi." if kosong else ""),
            "Pertahankan dan lengkapi data usulan biaya yang masih kosong.",
            "Tambah pendanaan PkM, termasuk dari mitra, sampai minimal Rp5 juta per dosen setiap tahun.", fmt=rp_singkat)
        kd["hitung"] = f"Dana PkM per DTPR = usulan biaya PkM pada TS itu ÷ {n} DTPR. " + kd["hitung"]
        k.append(kd)
    if not pen.empty:
        k.append(kartu_tren("Total dana penelitian",
                            nilai_per_ts(pen, lambda d: d["Dana_Internal"].sum() + d["Dana_Eksternal"].sum()),
                            "Total dana penelitian", "Pertahankan tingkat pendanaan.",
                            "Siapkan proposal hibah lebih awal agar dana tidak turun di tahun berikutnya.", fmt=rp_singkat))
    scorecard(k)


def halaman_dana():
    pertanyaan(4, "Berapa dana penelitian per TS (internal vs eksternal) dan usulan biaya PkM?")
    pen, pkm = data_ts("pen"), data_ts("pkm")
    if pen.empty and pkm.empty:
        butuh(pen, "Penelitian (kolom 'Judul Penelitian') dan PkM (kolom 'Judul Pengabdian')")
        return
    di = pen["Dana_Internal"].sum() if not pen.empty else 0
    de = pen["Dana_Eksternal"].sum() if not pen.empty else 0
    ub = pkm["Usulan_Biaya"].sum() if not pkm.empty else 0
    c = st.columns(4)
    kartu(c[0], "Dana penelitian internal", 0, teks_=rp_singkat(di), bantuan=rp(di))
    kartu(c[1], "Dana penelitian eksternal", 0, teks_=rp_singkat(de), bantuan=rp(de))
    kartu(c[2], "Total dana penelitian", 0, teks_=rp_singkat(di + de),
          bantuan=f"{rp(di + de)} · eksternal {pct(de, di + de):.0f}% dari total")
    kartu(c[3], "Total usulan biaya PkM", 0, teks_=rp_singkat(ub), bantuan=rp(ub))

    scorecard_dana(pen, pkm)

    st.subheader("Grafik per TS")
    judul = "Dana penelitian dan usulan biaya PkM per TS"
    tren = []
    for x in ts_aktif():
        if not pen.empty:
            dp = pen[pen["TS"] == x]
            for seri, kol in [("Dana internal", "Dana_Internal"), ("Dana eksternal", "Dana_Eksternal")]:
                sub = dp[dp[kol] > 0]
                tren.append({"TS": x, "Seri": seri, "Nilai": float(dp[kol].sum()), "Nama": teks_nama(sub),
                             "Kunci": daftar_lengkap(judul, f"{seri} · {nama_ts(x)}", sub, DETAIL_PEN)})
            tren.append({"TS": x, "Seri": "Total dana penelitian",
                         "Nilai": float(dp["Dana_Internal"].sum() + dp["Dana_Eksternal"].sum())})
        if not pkm.empty:
            dk = pkm[pkm["TS"] == x]
            sub = dk[dk["Usulan_Biaya"] > 0]
            tren.append({"TS": x, "Seri": "Usulan biaya PkM", "Nilai": float(dk["Usulan_Biaya"].sum()), "Nama": teks_nama(sub),
                         "Kunci": daftar_lengkap(judul, f"Usulan biaya PkM · {nama_ts(x)}", sub, DETAIL_PKM)})
    tampil_tren(st, tren, judul, satuan="Rupiah", uang=True)

    tabel = []
    for x in ts_aktif():
        dp = pen[pen["TS"] == x] if not pen.empty else pen
        dk = pkm[pkm["TS"] == x] if not pkm.empty else pkm
        i_ = dp["Dana_Internal"].sum() if len(dp) else 0
        e_ = dp["Dana_Eksternal"].sum() if len(dp) else 0
        tabel.append({"TS": nama_ts(x), "Penelitian": len(dp), "Dana internal": rp(i_), "Dana eksternal": rp(e_),
                      "Total dana penelitian": rp(i_ + e_), "% eksternal": f"{pct(e_, i_ + e_):.0f}%", "PkM": len(dk),
                      "Usulan biaya PkM": rp(dk["Usulan_Biaya"].sum() if len(dk) else 0)})
    st.dataframe(pd.DataFrame(tabel), hide_index=True, width="stretch")

# ---------------------------------------------------------------------------
# Portofolio dosen (dipakai pertanyaan 3, 5, 6)
# ---------------------------------------------------------------------------
def hitung_portofolio() -> list:
    """Kegiatan setiap DTPR pada rentang TS yang dipilih. Disimpan di session untuk pop-up."""
    pen, pkm, pub = data_ts("pen"), data_ts("pkm"), data_ts("pub")
    hasil = []
    for d in st.session_state.get("relasi", []):
        p_pen = pen[pen["No"].isin(d["_pen"])] if not pen.empty else pen
        p_pkm = pkm[pkm["No"].isin(d["_pkm"])] if not pkm.empty else pkm
        p_pub = pub[pub.index.isin(d["_pub"])] if not pub.empty else pub
        h_pen = p_pen[p_pen["HKI"]] if not p_pen.empty else p_pen
        h_pkm = p_pkm[p_pkm["HKI"]] if not p_pkm.empty else p_pkm
        hasil.append({"Nama": d["Nama"], "Penelitian": len(p_pen), "PkM": len(p_pkm), "Publikasi": len(p_pub),
                      "HKI": len(h_pen) + len(h_pkm), "Sitasi": int(p_pub["Total_Sitasi"].sum()) if not p_pub.empty else 0,
                      "_pen": p_pen, "_pkm": p_pkm, "_pub": p_pub, "_hki_pen": h_pen, "_hki_pkm": h_pkm})
    st.session_state["_porto"] = hasil
    return hasil


@st.dialog("Portofolio dosen", width="large")
def popup_portofolio(kunci):
    porto = st.session_state.get("_porto", [])
    i = int(str(kunci).split("|")[1])
    if i >= len(porto):
        st.info("Data tidak ditemukan. Klik ulang.")
        return
    p = porto[i]
    st.subheader(p["Nama"])
    st.caption("Rentang: " + ", ".join(nama_ts(t) for t in ts_aktif()))
    c = st.columns(5)
    for kol, label in zip(c, ["Penelitian", "PkM", "Publikasi", "HKI", "Sitasi"]):
        kartu(kol, label, p[label])
    tab = st.tabs([f"Penelitian ({p['Penelitian']})", f"PkM ({p['PkM']})", f"Publikasi ({p['Publikasi']})", f"HKI ({p['HKI']})"])
    for wadah, df, kolom in [(tab[0], p["_pen"], DETAIL_PEN), (tab[1], p["_pkm"], DETAIL_PKM), (tab[2], p["_pub"], DETAIL_PUB)]:
        with wadah:
            if df.empty:
                st.caption("Tidak ada.")
            else:
                st.dataframe(siapkan_tampil(df)[[k for k in kolom if k in df.columns]], hide_index=True, width="stretch",
                             column_config=KONFIG_KOLOM, height=min(35 * len(df) + 38, 420))
    with tab[3]:
        hki = pd.concat([siapkan_tampil(p["_hki_pen"]).assign(Asal="Penelitian") if not p["_hki_pen"].empty else pd.DataFrame(),
                         siapkan_tampil(p["_hki_pkm"]).assign(Asal="PkM") if not p["_hki_pkm"].empty else pd.DataFrame()])
        if hki.empty:
            st.caption("Tidak ada.")
        else:
            st.dataframe(hki[["Asal", "No", "Tahun", "TS", "Judul"]], hide_index=True, width="stretch")
    # TAMBAHAN: tren dosen ini + unduh biodata untuk di-print
    ts = ts_aktif()
    if len(ts) > 1:
        tren = pd.DataFrame([{"TS": nama_ts(t), "Kegiatan": seri, "Jumlah": n}
                             for seri, nilai in tren_dosen(p).items() for t, n in nilai.items()])
        fig = px.line(tren, x="TS", y="Jumlah", color="Kegiatan", markers=True, text="Jumlah",
                      color_discrete_map=WARNA_SERI, category_orders={"TS": [nama_ts(t) for t in ts]})
        fig.update_traces(textposition="top center", cliponaxis=False)
        fig.update_xaxes(title=None)
        fig.update_yaxes(rangemode="tozero")
        st.plotly_chart(tata(fig, "Tren kegiatan per TS", tinggi=300), width="stretch", key=f"tren_popup_{i}")
    st.download_button("Unduh biodata untuk di-print (.html)", html_biodata([p]), f"Biodata_{nama_file(p['Nama'])}.html",
                       "text/html", width="stretch", key=f"unduh_popup_{i}")


# ---------------------------------------------------------------------------
# Pertanyaan 5 – DTPR yang memiliki penelitian, PkM, publikasi, HKI
# ---------------------------------------------------------------------------
def halaman_dtpr():
    pertanyaan(5, "Berapa dan siapa saja DTPR yang memiliki penelitian, PkM, publikasi, dan HKI?")
    porto = hitung_portofolio()
    if not porto:
        st.warning("Daftar DTPR belum ada. Upload tabel PKM1 (kolom 'Nama DTPR') atau tabel penelitian per dosen "
                   "(kolom 'Nama Dosen').")
        return
    n = len(porto)
    jenis = ["Penelitian", "PkM", "Publikasi", "HKI"]
    punya = {j: [p for p in porto if p[j] > 0] for j in jenis}
    punya["Keempatnya"] = [p for p in porto if all(p[j] > 0 for j in jenis)]
    c = st.columns(6)
    kartu(c[0], "Jumlah DTPR", n)
    for kol, j in zip(c[1:], jenis + ["Keempatnya"]):
        kartu(kol, f"Punya {j}" if j != "Keempatnya" else "Punya keempatnya", len(punya[j]),
              teks_=f"{len(punya[j])}/{n}", bantuan=f"{pct(len(punya[j]), n):.0f}% dari {n} DTPR")

    # Scorecard (1) acuan Trisakti yang diukur per dosen, (2) jumlah DTPR aktif per tahun (tren).
    # Angka dan status setiap kartu berasal dari perhitungan yang SAMA.
    kartu_ = []
    sinta_ok = lambda d: bool(d["Kode"].isin(["S1", "S2", "S3", "S4"]).any())
    ib_ok = lambda d: bool((d["Kode"] == "IB").any())
    sitasi_ok = lambda d: bool((d["Total_Sitasi"] > 0).any())
    for judul_k, syarat, target, kode, label_a, rek_ok, rek_tidak in [
        ("Dosen publikasi di jurnal SINTA (Sinta 1–4)", sinta_ok, 75, "Penelitian 1.1.2", "DTPR dengan publikasi Sinta 1–4",
         "Pertahankan dan arahkan artikel berikutnya ke Sinta 1–2.",
         "Bentuk kelompok menulis dan targetkan setiap DTPR minimal 1 artikel di jurnal Sinta 1–4 per tahun."),
        ("Dosen publikasi di jurnal internasional bereputasi", ib_ok, 30, "Penelitian 1.1.2", "DTPR dengan publikasi IB",
         "Pertahankan dan perluas kolaborasi internasional.",
         "Bangun kolaborasi dengan peneliti luar negeri dan manfaatkan bantuan biaya publikasi dari universitas."),
        ("Dosen yang artikelnya disitasi", sitasi_ok, 50, "Penelitian 1.1.3", "DTPR yang disitasi",
         "Pertahankan; pantau sitasi tiap semester di Google Scholar / SINTA.",
         "Unggah artikel ke Google Scholar, SINTA, dan repositori kampus agar lebih banyak dibaca dan dikutip.")]:
        jml = sum(1 for p in porto if not p["_pub"].empty and syarat(p["_pub"]))
        kartu_.append(kartu_target(judul_k, jml, n, label_a, "Jumlah DTPR", target, STD_PEN_25, kode,
                                   f"{jml} dari {n} DTPR memenuhi indikator ini.", rek_ok, rek_tidak,
                                   _dosen_per_ts(porto, syarat)))
    nama_aktif = {"Penelitian": "aktif meneliti", "PkM": "aktif PkM", "Publikasi": "punya publikasi", "HKI": "punya HKI"}
    for j in jenis:
        nilai = [sum(1 for p in porto if tren_dosen(p)[j].get(t, 0) > 0) for t in ts_aktif()]
        kt = kartu_tren(f"DTPR yang {nama_aktif[j]} per tahun", nilai, f"Jumlah DTPR yang {nama_aktif[j]}",
                        f"Pertahankan; jumlah dosen yang {nama_aktif[j]} tidak berkurang.",
                        f"Jumlah dosen yang {nama_aktif[j]} berkurang. Ajak dosen yang tidak aktif di TS terakhir "
                        "bergabung ke tim dosen lain (lihat tabel Daftar DTPR dan portofolio).")
        ts = ts_aktif()
        tidak_aktif = [p["Nama"] for p in porto if tren_dosen(p)[j].get(ts[-1], 0) == 0]
        kt["hitung"] = (f"Dihitung jumlah DTPR yang punya {j.lower() if j != 'HKI' else 'HKI'} di setiap tahun, "
                        f"lalu {ts[0]} dibandingkan dengan {ts[-1]}. " + kt["hitung"]) if len(ts) > 1 else kt["hitung"]
        kt["insight"] += (f" Dalam gabungan semua TS, {len(punya[j])} dari {n} DTPR pernah punya {j.lower() if j != 'HKI' else 'HKI'}."
                          + (f" Tidak aktif di {nama_ts(ts[-1])}: {len(tidak_aktif)} DTPR." if tidak_aktif else ""))
        kartu_.append(kt)
    scorecard(kartu_, per_baris=4)
    st.caption("Kartu tren membandingkan jumlah DTPR yang aktif di TS pertama dan TS terakhir. Angka 'Punya …' di atas "
               "adalah gabungan semua TS (pernah aktif minimal sekali), jadi bisa 100% walaupun jumlah dosen yang aktif "
               "per tahun menurun.")

    judul = "Jumlah DTPR yang memiliki tiap luaran"
    m = pd.DataFrame([{"Luaran": j, "DTPR": len(punya[j]), "Teks": persen_teks(len(punya[j]), n),
                       "Nama": teks_nama(pd.DataFrame({"Nama": [p["Nama"] for p in punya[j]]})),
                       "Kunci": daftar_lengkap(judul, j, pd.DataFrame({"Nama": [p["Nama"] for p in punya[j]]}))}
                      for j in jenis + ["Keempatnya"]])
    fig = px.bar(m, x="Luaran", y="DTPR", text="Teks", custom_data=["Nama", "Kunci"], color="Luaran",
                 color_discrete_map={"Penelitian": "#1F4E8C", "PkM": "#8B5E3C", "Publikasi": "#4C78A8", "HKI": "#E4A11B",
                                     "Keempatnya": "#2F7D4F"})
    fig.update_traces(textposition="outside", cliponaxis=False)
    fig.update_yaxes(title="Jumlah DTPR", range=[0, n * 1.15 + 1])
    fig.update_xaxes(title=None)
    pasang_hover(fig, "DTPR", "<b>%{x}</b><br>%{y} DTPR")
    tampil(st, tata(fig, f"{judul} (dari {n} DTPR)", legend=False))

    st.subheader("Daftar DTPR")
    st.caption("Klik kotak di kiri baris untuk membuka portofolio dosen.")
    t = pd.DataFrame([{"Nama": p["Nama"], **{j: "✓" if p[j] else "" for j in jenis},
                       "Keempatnya": "✓" if all(p[j] for j in jenis) else ""} for p in porto])
    tabel_klik(st, t, "tabel_dtpr", lambda i: popup_portofolio(f"dosen|{i}"))
    sumber = st.session_state.get("sumber_dtpr")
    st.caption("Daftar DTPR diambil dari tabel PKM1 dan tabel penelitian per dosen." if sumber == "rekap" else
               "Tabel PKM1 / penelitian per dosen tidak ada, jadi DTPR diambil dari semua nama dosen di tabel penelitian dan publikasi.")

    # TAMBAHAN: tren jumlah DTPR yang punya luaran per TS
    judul_tren()
    tren = []
    for t in ts_aktif():
        for j in jenis:
            nama = [p["Nama"] for p in porto if tren_dosen(p)[j].get(t, 0) > 0]
            df_nama = pd.DataFrame({"Nama": nama})
            tren.append({"TS": t, "Seri": j, "Nilai": len(nama), "Nama": teks_nama(df_nama),
                         "Kunci": daftar_lengkap("Tren DTPR", f"Punya {j} · {nama_ts(t)}", df_nama)})
        nama = [p["Nama"] for p in porto if all(tren_dosen(p)[j].get(t, 0) > 0 for j in jenis)]
        df_nama = pd.DataFrame({"Nama": nama})
        tren.append({"TS": t, "Seri": "Keempatnya", "Nilai": len(nama), "Nama": teks_nama(df_nama),
                     "Kunci": daftar_lengkap("Tren DTPR", f"Punya keempatnya · {nama_ts(t)}", df_nama)})
    tampil_tren(st, tren, f"Tren jumlah DTPR yang memiliki tiap luaran (dari {n} DTPR)", satuan="DTPR")


# ---------------------------------------------------------------------------
# Pertanyaan 6 – Kegiatan setiap dosen
# ---------------------------------------------------------------------------
def halaman_portofolio():
    pertanyaan(6, "Apa saja kegiatan penelitian, PkM, publikasi, dan HKI yang dimiliki setiap dosen?")
    porto = hitung_portofolio()
    if not porto:
        st.warning("Daftar DTPR belum ada. Upload tabel PKM1 (kolom 'Nama DTPR') atau tabel penelitian per dosen.")
        return
    jenis = ["Penelitian", "PkM", "Publikasi", "HKI"]

    # Scorecard: berapa dosen yang total kegiatannya naik / turun dari TS pertama ke TS terakhir
    ts = ts_aktif()
    if len(ts) > 1:
        total_ts = [[sum(tren_dosen(p)[j].get(t, 0) for j in jenis) for t in ts] for p in porto]
        naik = [p["Nama"] for p, v in zip(porto, total_ts) if v[-1] > v[0]]
        turun = [p["Nama"] for p, v in zip(porto, total_ts) if v[-1] < v[0]]
        kosong = [p["Nama"] for p, v in zip(porto, total_ts) if v[-1] == 0]
        singkat = lambda xs: ", ".join(xs[:3]) + (f", dan {len(xs) - 3} lainnya" if len(xs) > 3 else "")
        scorecard([
            {"judul": "Dosen yang kegiatannya naik", "nilai": f"{len(naik)} dari {len(porto)}",
             "positif": len(naik) >= len(turun), "dasar": f"Total kegiatan {ts[0]} → {ts[-1]}",
             "insight": (f"Naik: {singkat(naik)}." if naik else "Belum ada dosen yang kegiatannya naik.")
                        + f" Dosen yang turun: {len(turun)}.",
             "rekomendasi": "Jadikan dosen yang naik sebagai mentor atau ketua klaster bagi dosen lain."
                            if len(naik) >= len(turun) else
                            "Lebih banyak dosen yang turun daripada naik: evaluasi beban kerja dan buka skema hibah internal."},
            {"judul": "Dosen yang kegiatannya turun", "nilai": f"{len(turun)} dari {len(porto)}", "positif": not turun,
             "dasar": f"Total kegiatan {ts[0]} → {ts[-1]}",
             "insight": f"Turun: {singkat(turun)}." if turun else "Tidak ada dosen yang kegiatannya turun.",
             "rekomendasi": "Ajak dosen tersebut bergabung di penelitian/PkM tim lain pada TS berikutnya." if turun else
                            "Pertahankan."},
            {"judul": f"Dosen tanpa kegiatan di {nama_ts(ts[-1])}", "nilai": f"{len(kosong)} dari {len(porto)}", "positif": not kosong,
             "dasar": "Setiap DTPR diharapkan aktif tiap tahun",
             "insight": f"Tanpa kegiatan: {singkat(kosong)}." if kosong else f"Semua DTPR punya kegiatan di {nama_ts(ts[-1])}.",
             "rekomendasi": "Pastikan setiap DTPR minimal terlibat dalam satu penelitian atau PkM per tahun." if kosong else
                            "Pertahankan."}])

    d = pd.DataFrame([{"Nama": p["Nama"], **{j: p[j] for j in jenis}, "Total": sum(p[j] for j in jenis), "Kunci": f"dosen|{i}"}
                      for i, p in enumerate(porto)]).sort_values("Total")
    m = d.melt(id_vars=["Nama", "Kunci", "Total"], value_vars=jenis, var_name="Kegiatan", value_name="Jumlah")
    fig = px.bar(m, y="Nama", x="Jumlah", color="Kegiatan", orientation="h", text="Jumlah", custom_data=["Kunci"],
                 color_discrete_map={"Penelitian": "#1F4E8C", "PkM": "#8B5E3C", "Publikasi": "#4C78A8", "HKI": "#E4A11B"},
                 labels={"Nama": ""})
    fig.update_yaxes(categoryorder="array", categoryarray=list(d["Nama"]))
    fig.update_traces(textposition="inside", unselected=dict(marker=dict(opacity=1)),
                      hovertemplate="<b>%{y}</b><br>%{fullData.name}: %{x}"
                                    "<br><br><i>Klik batang untuk melihat portofolio dosen</i><extra></extra>")
    tampil(st, tata(fig, "Kegiatan per dosen", tinggi=max(320, 34 * len(d) + 140)), popup_portofolio)

    st.subheader("Tabel portofolio")
    st.caption("Klik kotak di kiri baris untuk membuka portofolio dosen (daftar penelitian, PkM, publikasi, dan HKI).")
    t = pd.DataFrame([{"Nama": p["Nama"], **{j: p[j] for j in jenis}, "Sitasi": p["Sitasi"]} for p in porto])
    tabel_klik(st, t, "tabel_porto", lambda i: popup_portofolio(f"dosen|{i}"))
    st.caption("Kegiatan dosen dikenali dari namanya di kolom Tim Pelaksana (PkM), Dosen (penelitian), dan Nama DTPR "
               "(publikasi), ditambah nomor kegiatan di tabel PKM1 dan tabel penelitian per dosen. Gelar dan penulisan "
               "nama tengah boleh berbeda. Cek hasil pencocokan di halaman Cek Data › Nama dosen.")

    # TAMBAHAN: tren kegiatan per dosen
    judul_tren()
    i = st.selectbox("Pilih dosen untuk melihat trennya", range(len(porto)), format_func=lambda k: porto[k]["Nama"],
                     key="tren_dosen")
    p = porto[i]
    tren = []
    for seri, df, det in [("Penelitian", p["_pen"], DETAIL_PEN), ("PkM", p["_pkm"], DETAIL_PKM),
                          ("Publikasi", p["_pub"], DETAIL_PUB)]:
        for t in ts_aktif():
            sub = df[df["TS"] == t] if not df.empty else df
            tren.append({"TS": t, "Seri": seri, "Nilai": len(sub), "Nama": teks_nama(sub) if len(sub) else "",
                         "Kunci": daftar_lengkap(f"Tren {p['Nama']}", f"{seri} · {nama_ts(t)}", sub, det) if len(sub) else None})
    for t, n_hki in tren_dosen(p)["HKI"].items():
        tren.append({"TS": t, "Seri": "HKI", "Nilai": n_hki})
    if len(ts_aktif()) > 1:
        td = tren_dosen(p)
        kartu_ = []
        for j in jenis:
            nilai = [td[j][t] for t in ts_aktif()]
            pos = positif_tren(nilai)
            kartu_.append({"judul": f"{j}: {p['Nama']}", "nilai": persen_ubah(nilai[0], nilai[-1]), "positif": pos,
                           "dasar": "Dibanding TS sebelumnya",
                           "insight": f"{j} {kalimat_tren(nilai)}",
                           "rekomendasi": f"Pertahankan {j.lower() if j != 'HKI' else 'HKI'} di TS berikutnya." if pos or pos is None else
                                          f"Dorong untuk menambah {j if j in ('PkM', 'HKI') else j.lower()} di TS berikutnya, "
                                          "misalnya dengan bergabung di tim dosen lain."})
        for kk, j in zip(kartu_, jenis):
            bantu = kartu_tren(kk["judul"], [td[j][t] for t in ts_aktif()], "", "", "")
            kk.update(hitung=bantu["hitung"], rincian=bantu["rincian"])
        scorecard(kartu_, per_baris=4, judul=f"Scorecard insight: {p['Nama']}")
    tampil_tren(st, tren, f"Tren kegiatan per TS: {p['Nama']}", satuan="Kegiatan")

    # TAMBAHAN: cetak biodata
    bagian_cetak(porto, "porto")


# ---------------------------------------------------------------------------
# TAMBAHAN: Pertanyaan 7 – DTPR yang menjadi ketua penelitian & PkM
# ---------------------------------------------------------------------------
def kegiatan_ketua_dtpr():
    """Gabungan PkM + penelitian (sesuai TS di sidebar) yang ketuanya DTPR. Ketua non-DTPR tidak diambil."""
    dtpr = {d["_kunci"]: d["Nama"] for d in st.session_state.get("relasi", [])}
    baris = []
    for jenis_, df in [("PkM", data_ts("pkm")), ("Penelitian", data_ts("pen"))]:
        if df.empty or "Ketua" not in df.columns:
            continue
        for _, r in df.iterrows():
            k = kunci_nama(r["Ketua"]) if r["Ketua"] and r["Ketua"] != "-" else None
            if k in dtpr:
                baris.append({"No": r["No"], "Tahun": r["Tahun"], "TS": r["TS"], "Judul": r["Judul"],
                              "Ketua": dtpr[k], "PkM": jenis_ == "PkM", "Penelitian": jenis_ == "Penelitian",
                              "Tim": r["Tim"] if jenis_ == "PkM" else r["Dosen"],
                              "Kategori": r.get("Kategori", "-"), "Skema": r.get("Skema", "-") if jenis_ == "PkM" else "-",
                              "HKI": bool(r["HKI"]), "Adopsi": bool(r.get("Adopsi", False)) if jenis_ == "PkM" else False})
    return pd.DataFrame(baris)


def halaman_ketua():
    pertanyaan(7, "Berapa kali setiap DTPR menjadi ketua penelitian dan PkM per TS, dan apakah jumlahnya naik?")
    relasi = st.session_state.get("relasi", [])
    if not relasi:
        st.warning("Daftar DTPR belum ada. Upload tabel PKM1 (kolom 'Nama DTPR') atau tabel penelitian per dosen.")
        return
    keg = kegiatan_ketua_dtpr()
    ts = ts_aktif()
    st.caption("Hanya ketua yang termasuk DTPR yang dihitung; ketua dari luar DTPR tidak ditampilkan.")
    if keg.empty:
        st.info("Belum ada DTPR yang tercatat sebagai ketua. Isi kolom Ketua di tabel PKM2 (sebelum Nama tim) dan "
                "tabel laporan penelitian (sebelum Dosen), lalu upload ulang file.")

    # Insight: apakah jumlah DTPR yang menjadi ketua dan kegiatan yang diketuai DTPR naik?
    if len(ts) > 1:
        kartu_ = []
        for jenis_ in ["PkM", "Penelitian"]:
            sub = keg[keg[jenis_]] if not keg.empty else keg
            n_keg = [int((sub["TS"] == t).sum()) if not sub.empty else 0 for t in ts]
            kata = "PkM" if jenis_ == "PkM" else "penelitian"
            kartu_.append(kartu_tren(f"{jenis_} yang diketuai DTPR", n_keg, f"Jumlah {kata} yang diketuai DTPR",
                                     f"Pertahankan jumlah {kata} yang diketuai DTPR.",
                                     f"{jenis_} yang diketuai DTPR berkurang. Buka skema hibah internal dan "
                                     "dampingi DTPR menyusun usulan sebagai ketua."))
        scorecard(kartu_, per_baris=4)

    # Tren per dosen: berapa kali dosen menjadi ketua PkM dan penelitian per TS
    judul_tren()
    nama = sorted({d["Nama"] for d in relasi}, key=str.lower)
    pilih = st.selectbox("Pilih dosen", nama, key="ketua_dosen")
    milik = keg[keg["Ketua"] == pilih] if not keg.empty else keg
    tren, nilai = [], {}
    for jenis_ in ["PkM", "Penelitian"]:
        nilai[jenis_] = []
        for t in ts:
            sub = milik[(milik[jenis_]) & (milik["TS"] == t)] if not milik.empty else milik
            nilai[jenis_].append(len(sub))
            tren.append({"TS": t, "Seri": jenis_, "Nilai": len(sub)})
    if len(ts) > 1:
        scorecard([kartu_tren(f"Ketua {j}: {pilih}", nilai[j], f"Jumlah {j if j == 'PkM' else 'penelitian'} yang diketuai",
                              "Pertahankan.", "Dorong untuk kembali mengusulkan sebagai ketua di TS berikutnya.")
                   for j in ["PkM", "Penelitian"]], per_baris=4, judul=f"Scorecard insight: {pilih}")
    tampil_tren(st, tren, f"Jumlah menjadi ketua per TS: {pilih}", satuan="Kali menjadi ketua")

    # Tabel kegiatan yang diketuai dosen terpilih
    st.subheader(f"Kegiatan yang diketuai: {pilih}")
    if milik.empty:
        st.caption("Tidak ada kegiatan yang diketuai dosen ini pada rentang TS yang dipilih.")
    else:
        d = siapkan_tampil(milik.sort_values(["Tahun", "No"])).drop(columns=["HKI", "Adopsi"], errors="ignore")
        for j in ["PkM", "Penelitian"]:  # tanda ✓ sama seperti kolom HKI/Adopsi di tabel lain
            d[j] = d[j].map({True: "✓", False: ""})
        st.dataframe(d, hide_index=True, width="stretch", column_config=KONFIG_KOLOM)


# ---------------------------------------------------------------------------
# Halaman 5 – Cek Data
# ---------------------------------------------------------------------------
def bandingkan_ringkasan(ringkas, pkm, pen) -> pd.DataFrame:
    """Angka yang tertulis di tabel ringkasan file vs angka yang dihitung dashboard dari tabel data."""
    baris = []

    def tambah(ukuran, bagian, di_file, dihitung, persen=False):
        if persen:
            sama = abs(di_file - dihitung) < 0.05
            baris.append({"Ukuran": ukuran, "TS / tahun": str(bagian), "Di file": f"{di_file:.1f}%",
                          "Dihitung dashboard": f"{dihitung:.1f}%", "Status": "Sama" if sama else "Beda"})
        else:
            baris.append({"Ukuran": ukuran, "TS / tahun": str(bagian), "Di file": str(int(di_file)), "Dihitung dashboard": str(int(dihitung)),
                          "Status": "Sama" if int(di_file) == int(dihitung) else "Beda"})

    if not pkm.empty:
        for ts, n in ringkas["jumlah_pkm"].items():
            tambah("Jumlah PkM", nama_ts(ts), n, (pkm["TS"] == ts).sum())
        for th, n in sorted(ringkas["hki_tahun"].items()):
            tambah("PkM mendapat HKI", th, n, (pkm["HKI"] & (pkm["Tahun"] == th)).sum())
        for th, p in sorted(ringkas["persen_hki"].items()):
            jumlah = (pkm["Tahun"] == th).sum()
            tambah("% PkM mendapat HKI (HKI ÷ jumlah PkM)", th, p * 100 if p <= 1 else p,
                   pct((pkm["HKI"] & (pkm["Tahun"] == th)).sum(), jumlah), persen=True)
        kolom = {"Melibatkan mahasiswa": "Melibatkan_Mahasiswa", "Melibatkan alumni/tendik": "Melibatkan_Alumni_Tendik",
                 "Multi program studi": "Multi_Prodi"}
        for ukuran, nilai in ringkas["per_ts"].items():
            for ts in URUT_TS:
                if ts in nilai:
                    tambah(f"PkM {ukuran.lower()}", nama_ts(ts), nilai[ts], (pkm[kolom[ukuran]] & (pkm["TS"] == ts)).sum())
    if not pen.empty and ringkas["kategori_pen"]:
        jenis = pen["Kategori"].map(jenis_kategori)
        for lab, n in ringkas["kategori_pen"].items():
            tambah("Penelitian per kategori (tabel kecil)", lab, n, (jenis == lab).sum())
    return pd.DataFrame(baris, columns=["Ukuran", "TS / tahun", "Di file", "Dihitung dashboard", "Status"])


def halaman_cek():
    st.title("Cek Data")
    st.caption("Isi file yang salah format dirapikan otomatis bila aman, dan semuanya dicatat di sini. "
               "Yang bertanda **Perlu dicek** sebaiknya diperbaiki langsung di Excel.")
    catatan, profil = st.session_state["catatan"], st.session_state["profil"]
    pkm, pen = tambah_ts(st.session_state["pkm"]), tambah_ts(st.session_state["pen"])
    n_oto = int((catatan["Tindakan"] == OTOMATIS).sum()) if not catatan.empty else 0
    n_cek = int((catatan["Tindakan"] == PERLU_CEK).sum()) if not catatan.empty else 0
    c = st.columns(3)
    kartu(c[0], "Total temuan", len(catatan))
    kartu(c[1], "Diperbaiki otomatis", n_oto)
    kartu(c[2], "Perlu dicek", n_cek)

    tab1, tab2, tab4, tab5 = st.tabs(["Daftar temuan", "Tipe data per kolom", "Ringkasan file vs dashboard", "Nama dosen"])
    with tab5:
        st.caption("Hasil pencocokan nama DTPR dengan kegiatan di setiap tabel (semua TS). Nama dicocokkan tanpa gelar; "
                   "nama tengah boleh disingkat (mis. 'Andi B. Wijaya' = 'Andi Bagus Wijaya').")
        rel = st.session_state.get("relasi", [])
        if not rel:
            st.info("Daftar DTPR belum ada.")
        else:
            st.dataframe(pd.DataFrame([{"Nama DTPR": d["Nama"], "Nomor penelitian": ", ".join(map(str, d["_pen"])) or "-",
                                        "Nomor PkM": ", ".join(map(str, d["_pkm"])) or "-", "Jumlah publikasi": len(d["_pub"])}
                                       for d in rel]), hide_index=True, width="stretch")
            pub = st.session_state.get("pub", pd.DataFrame())
            if not pub.empty:
                tanpa = pub[[not x for x in st.session_state.get("penulis_dtpr", [])]]
                if not tanpa.empty:
                    st.warning(f"{len(tanpa)} publikasi tidak punya penulis yang cocok dengan nama DTPR "
                               "(tidak masuk hitungan per dosen). Cek penulisan namanya.")
                    st.dataframe(tanpa[["No", "Judul", "Penulis_Asli"]], hide_index=True, width="stretch")
    with tab1:
        if catatan.empty:
            st.success("Tidak ada temuan. Semua sel terbaca sesuai format.")
        else:
            f1, f2 = st.columns(2)
            pilih_t = f1.multiselect("Tindakan", [PERLU_CEK, OTOMATIS], default=[PERLU_CEK, OTOMATIS], key="cek_tindakan")
            pilih_tabel = f2.multiselect("Tabel", sorted(catatan["Tabel"].unique()), key="cek_tabel")
            d = catatan[catatan["Tindakan"].isin(pilih_t)]
            if pilih_tabel:
                d = d[d["Tabel"].isin(pilih_tabel)]
            st.dataframe(d.sort_values(["Tindakan", "Tabel"], ascending=[False, True]), hide_index=True, width="stretch")
            st.download_button("Unduh daftar temuan (CSV)", d.to_csv(index=False).encode("utf-8-sig"),
                               "temuan_cek_data.csv", "text/csv")
    with tab2:
        st.caption("Jenis isi tiap kolom: angka, teks berisi angka, tanggal, teks HURUF BESAR / huruf kecil / campuran, "
                   "nominal Rp, simbol, atau kosong. Kolom angka yang berisi tanggal atau teks biasanya tanda ada salah format.")
        if profil.empty:
            st.info("Belum ada data.")
        else:
            pv = profil.pivot_table(index=["Tabel", "Kolom"], columns="Jenis isi", values="Jumlah", aggfunc="sum",
                                    fill_value=0).reset_index()
            st.dataframe(pv, hide_index=True, width="stretch")
    with tab4:
        ringkas = st.session_state["ringkas"]
        b = bandingkan_ringkasan(ringkas, pkm, pen)
        if b.empty:
            st.info("Tabel ringkasan (Jumlah PKM / tabel kecil kategori penelitian) tidak ditemukan di file.")
        else:
            st.caption("Angka yang diketik di tabel ringkasan file dibandingkan dengan hitungan dashboard dari tabel data. "
                       "Kalau berbeda, cek mana yang benar.")
            if (b["Status"] == "Beda").any():
                st.warning(f"{(b['Status'] == 'Beda').sum()} angka berbeda.")
            st.dataframe(b, hide_index=True, width="stretch")


# ---------------------------------------------------------------------------
# Template kosong (hanya judul kolom, tanpa data)
# ---------------------------------------------------------------------------
def buat_template() -> bytes:
    """Excel 6 sheet berisi judul kolom saja, sesuai bentuk tabel yang dibaca dashboard."""
    from openpyxl.styles import Alignment, Font, PatternFill
    wb = openpyxl.Workbook()
    tebal, isi = Font(bold=True), PatternFill("solid", fgColor="D9D9D9")

    def sheet(nama, judul, baris_header, gabung=(), teks_kolom=()):
        ws = wb.create_sheet(nama)
        ws["A1"] = judul
        ws["A1"].font = Font(bold=True, size=12)
        for r, kolom in baris_header.items():
            for c, v in enumerate(kolom, start=1):
                if v is None:
                    continue
                sel = ws.cell(r, c, v)
                sel.font, sel.fill = tebal, isi
                sel.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
        for g in gabung:
            ws.merge_cells(g)
        for c in teks_kolom:  # kolom nomor diformat Text supaya '5, 8' tidak berubah jadi tanggal
            for r in range(max(baris_header) + 1, max(baris_header) + 201):
                ws[f"{c}{r}"].number_format = "@"
        for c in range(1, 25):
            ws.column_dimensions[get_column_letter(c)].width = 16
        return ws

    sheet("data pkm1", "PKM1", {2: ["No.", "Nama DTPR", "Nomer PKM yang mendapat HKI",
                                     "Jumlah PKM bertema INFOKOM yang mendapat HKI", "Nomer PKM yang Diadopsi",
                                     "Jumlah PKM bertema INFOKOM yang diadopsi"]}, teks_kolom=("C", "E"))
    sheet("data pkm2", "PKM2", {
        2: ["No", "TAHUN", "Judul Pengabdian", "Kategori Pengabdian", "Skema Pengabdian", "Lokasi Pengabdian",
            None, "Tim Pelaksana", None, None, "Mitra", "Usulan Biaya", "HKI", "Adopsi", "PkM yang melibatkan Mahasiswa",
            "PkM yang melibatkan Alumni dan Tendik", "Multi Program Studi", "Teknologi Tepat Guna (TTG)",
            "pengembangan IPTEKS", "Jml PkM yang Mendapatkan HKI", "TS 2", "TS 1", "TS"],
        3: [None] * 6 + ["Ketua", "Nama", "NIDN/NIM/NIK", "Jurusan/Prodi"]},
        gabung=["H2:J2"] + [f"{c}2:{c}3" for c in "ABCDEFKLMNOPQRSTUVW"])
    ws = sheet("jumlah pkm", "Jumlah PKM", {2: ["TS", "Tahun", "Jumlah PKM"]})
    for r, t in enumerate(URUT_TS, start=3):
        ws.cell(r, 1, t)
    ws["G1"], ws["J1"] = "Jumlah PkM yang mendapatkan HKI", "Presentase jumlah PKM yang mendapatkan HKI"
    ws["A10"], ws["B10"], ws["C10"], ws["D10"] = "PkM yang melibatkan mahasiswa", "TS-2", "TS-1", "TS"
    ws["A11"] = "Total"
    sheet("jumlah penelitian", "Jumlah Penelitian bertema INFOKOM",
          {2: ["Nama Dosen", "Penelitian Nomer ke-", "Total Penelitian"]}, teks_kolom=("B",))
    sheet("laporan penelitian", "Tabel Data Laporan Penelitian Dosen", {
        2: [None] * 11 + ["Jumlah Penelitian", None, None, "Jumlah HKI", None, None],
        3: ["No", "Tahun Penelitian", "Judul Penelitian", "Ketua", "Dosen", "HKI", "Dana Internal", "Dana Eksternal",
            "Penelitian yang melibatkan mahasiswa Sistem Informasi", "Kategori", "Bertema Infokom",
            "TS-2", "TS-1", "TS", "TS-2", "TS-1", "TS"]}, gabung=["L2:N2", "O2:Q2"])
    sheet("Publikasi Penelitian", "Tabel 3.C.2 Publikasi Penelitian", {
        3: ["No", "Nama DTPR", "Judul Publikasi", "Jenis Publikasi (IB/I/S1,S2,S3,S4,T)", "Tahun Terbit (beri tanda √)",
            None, None, "Link bukti", "SITASI (beri tanda √)", None, None, "jumlah sitasi", None, None],
        4: [None] * 4 + ["TS-2", "TS-1", "TS", None, "Nasional Tidak Terakreditasi", "Terakreditasi Nasional",
                         "Internasional", "Tidak Terakreditasi", "Terakreditasi Nasional", "Internasional"]},
        gabung=["E3:G3", "I3:K3", "L3:N3"] + [f"{c}3:{c}4" for c in "ABCDH"])
    del wb["Sheet"]
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


# ---------------------------------------------------------------------------
# Sidebar & navigasi
# ---------------------------------------------------------------------------
def kosongkan():
    k = pd.DataFrame()
    st.session_state.update(pkm=k, pen=k, pub=k, rpkm=k, rpen=k, catatan=pd.DataFrame(columns=["Tindakan", "Tabel"]),
                            profil=k, ringkas=gabung_ringkasan([]), relasi=[], penulis_dtpr=[], sumber_dtpr=None)


def sidebar():
    with st.sidebar:
        st.header("Data")
        files = st.file_uploader("Upload data (.xlsx atau .csv)", type=["xlsx", "xlsm", "csv"], accept_multiple_files=True,
                                 help="Excel: satu file berisi beberapa sheet. CSV: satu tabel per file, boleh upload "
                                      "beberapa file sekaligus. Data hanya dibaca selama aplikasi dibuka, tidak disimpan.")
        st.download_button("Unduh template kosong (.xlsx)", buat_template(), "template_SI-KINERJA.xlsx",
                           "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", width="stretch",
                           help="Berisi judul kolom ke-6 tabel tanpa data. Untuk CSV, simpan tiap sheet sebagai file CSV.")
        sumber = [(f.name, f.getvalue()) for f in (files or [])]
        if not sumber:
            kosongkan()
            st.info("Upload file data untuk mulai.")
            return
        pkm, pen, pub, rpkm, rpen, pesan, catatan, profil, ringkas = baca_semua(tuple(sumber))
        if not pkm.empty:
            # PkM diadopsi: kolom Adopsi di PKM2, atau nomornya tercantum di PKM1 "Nomer PKM yang Diadopsi"
            no_adopsi = {n for t in rpkm.get("Nomor_PKM_Diadopsi", []) for n in nomor_dari_teks(t)}
            pkm = pkm.assign(Adopsi=pkm["Adopsi"] | pkm["No"].isin(no_adopsi))
        relasi, sumber_dtpr, penulis_dtpr = bangun_relasi(pkm, pen, pub, rpkm, rpen)
        if not pub.empty:
            pub = pub.assign(Penulis_DTPR=["; ".join(x) or "-" for x in penulis_dtpr])
        st.session_state.update(pkm=pkm, pen=pen, pub=pub, rpkm=rpkm, rpen=rpen, catatan=catatan, profil=profil,
                                ringkas=ringkas, relasi=relasi, sumber_dtpr=sumber_dtpr, penulis_dtpr=penulis_dtpr)
        st.caption(f"{len(sumber)} file · {len(pkm)} PkM · {len(pen)} penelitian · {len(pub)} publikasi · {len(relasi)} DTPR")
        n_cek = int((catatan["Tindakan"] == PERLU_CEK).sum()) if not catatan.empty else 0
        if n_cek:
            st.warning(f"{n_cek} sel perlu dicek – buka halaman **Cek Data**.")
        with st.expander("Detail pembacaan file"):
            for p in pesan:
                st.caption(p)

        st.header("Tahun akreditasi")
        tahun_data = [t for t in list(pkm.get("Tahun", [])) + list(pen.get("Tahun", [])) if pd.notna(t)]
        ts_file = ringkas["tahun_ts"].get("TS")
        bawaan = int(ts_file or (max(tahun_data) if tahun_data else datetime.now().year))
        st.number_input("Tahun TS", min_value=2000, max_value=2100, value=bawaan, step=1, key="tahun_ts",
                        help="TS = tahun terakhir; TS-1 dan TS-2 = dua tahun sebelumnya. Bawaan diambil dari tabel "
                             "Jumlah PKM di file (baris 'TS'). Publikasi memakai tanda TS-2 / TS-1 / TS di tabel 3.C.2.")
        st.multiselect("Tampilkan", URUT_TS, default=URUT_TS, key="pilih_ts", format_func=nama_ts)


def main():
    st.set_page_config(page_title="SI-KINERJA", page_icon=":material/school:", layout="wide")
    sidebar()
    st.navigation({
        "Pertanyaan analitik": [
            st.Page(halaman_hki, title="1 · HKI & Adopsi", icon=":material/verified:", url_path="hki", default=True),
            st.Page(halaman_publikasi, title="2 · Publikasi", icon=":material/article:", url_path="publikasi"),
            st.Page(halaman_sitasi, title="3 · Sitasi", icon=":material/format_quote:", url_path="sitasi"),
            st.Page(halaman_dana, title="4 · Dana", icon=":material/payments:", url_path="dana"),
            st.Page(halaman_dtpr, title="5 · DTPR & Luaran", icon=":material/groups:", url_path="dtpr"),
            st.Page(halaman_portofolio, title="6 · Portofolio Dosen", icon=":material/person_search:", url_path="portofolio"),
            st.Page(halaman_ketua, title="7 · Ketua Penelitian & PkM", icon=":material/military_tech:", url_path="ketua"),
        ],
        "Data": [st.Page(halaman_cek, title="Cek Data", icon=":material/fact_check:", url_path="cek-data")],
    }).run()


if __name__ == "__main__":
    main()
