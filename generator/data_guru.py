# -*- coding: utf-8 -*-
"""Satu sumber data guru & sekolah untuk semua perangkat pembelajaran.

Pengisian dilakukan SATU KALI melalui input_data_guru.py (interaktif atau
impor JSON). Hasilnya disimpan di data_sekolah.json (file lokal — sengaja
di-gitignore karena memuat data pribadi, NIP, dan jalur gambar
tanda tangan/cap). Builder (docx_builder) dan script
terapkan_data_sekolah.py membaca file ini untuk mengisi cover, identitas,
header, serta halaman pengesahan dengan tanda tangan dan cap sekolah
pada SEMUA dokumen.

Jika file tidak ada / semua kolom kosong, perilaku builder sama seperti
sebelumnya: placeholder [ISI DATA: ...] tetap tampil dan tidak ada
halaman pengesahan tambahan.
"""
import json
import os
import re

DIR = os.path.dirname(os.path.abspath(__file__))
CONFIG_PATH = os.path.join(DIR, "data_sekolah.json")

KOLOM = [
    "nama_sekolah", "alamat_sekolah", "nama_guru", "nip_guru",
    "nama_kepala_sekolah", "nip_kepala_sekolah",
    "ttd_guru", "ttd_kepala", "cap_sekolah",
    "kota_tanda_tangan", "tanggal_tanda_tangan",
]
KOLOM_GAMBAR = ("ttd_guru", "ttd_kepala", "cap_sekolah")

DEFAULTS = {k: "" for k in KOLOM}


def muat_konfigurasi(path=None):
    """Muat konfigurasi; kembalikan dict lengkap (kolom kosong = default).

    Bila argumen path kosong, variabel lingkungan SEKOLAH_CONFIG_PATH
    dipakai bila ada (dipakai web_app.py untuk konfigurasi sementara
    per permintaan unduhan, tanpa menyentuh data_sekolah.json).
    """
    cfg = dict(DEFAULTS)
    p = path or os.environ.get("SEKOLAH_CONFIG_PATH") or CONFIG_PATH
    if os.path.exists(p):
        try:
            with open(p, encoding="utf-8") as f:
                mentah = json.load(f)
            if isinstance(mentah, dict):
                for k in KOLOM:
                    v = mentah.get(k, "")
                    cfg[k] = str(v).strip() if v is not None else ""
        except Exception:
            pass  # konfigurasi rusak -> perlakukan sebagai kosong (placeholder)
    return cfg


def simpan_konfigurasi(cfg, path=None):
    p = path or CONFIG_PATH
    bersih = {k: str(cfg.get(k, "") or "").strip() for k in KOLOM}
    with open(p, "w", encoding="utf-8") as f:
        json.dump(bersih, f, ensure_ascii=False, indent=2)
        f.write("\n")
    return p


def konfigurasi_terisi(cfg):
    return any(str(cfg.get(k, "")).strip() for k in KOLOM)


def resolve_gambar(nilai):
    """Ubah nilai path konfigurasi menjadi path absolut bila file ditemukan."""
    if not nilai:
        return None
    nilai = str(nilai).strip()
    if os.path.isabs(nilai):
        return nilai if os.path.exists(nilai) else None
    kandidat = os.path.join(DIR, nilai)
    if os.path.exists(kandidat):
        return kandidat
    kandidat2 = os.path.abspath(nilai)
    return kandidat2 if os.path.exists(kandidat2) else None


# --- Penggantian placeholder [ISI DATA: ...] -------------------------------
_POLA = [
    (re.compile(r"\[ISI DATA: Nama Lengkap Guru[^\]]*\]"), "nama_guru"),
    (re.compile(r"\[ISI DATA: Nama Lengkap\]"), "nama_guru"),
    (re.compile(r"\[ISI DATA: Nama Sekolah / SD Negeri \.\.\.\]"), "nama_sekolah"),
    (re.compile(r"SD \[ISI DATA: Nama Sekolah\]"), "nama_sekolah"),
    (re.compile(r"\[ISI DATA: Nama Sekolah\]"), "nama_sekolah"),
    (re.compile(r"\[ISI DATA: Alamat Lengkap Sekolah\]"), "alamat_sekolah"),
    (re.compile(r"\[ISI DATA: NIP Guru\]"), "nip_guru"),
    (re.compile(r"\[ISI DATA: NIP\]"), "nip_guru"),
]


def isi_teks(teks, cfg):
    """Ganti placeholder yang tersedia di cfg; sisanya dibiarkan apa adanya."""
    if teks is None:
        return teks
    hasil = str(teks)
    for pola, kunci in _POLA:
        nilai = str(cfg.get(kunci, "") or "").strip()
        if nilai:
            hasil = pola.sub(nilai.replace("\\", "\\\\"), hasil)
    return hasil
