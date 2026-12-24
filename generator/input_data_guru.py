# -*- coding: utf-8 -*-
"""Input data guru/sekolah SATU KALI untuk semua perangkat pembelajaran.

Jalankan dari folder generator/:
  python3 input_data_guru.py                  # tanya interaktif per kolom
  python3 input_data_guru.py --json file.json # impor dari JSON (mis. salinan data_sekolah.example.json)
  python3 input_data_guru.py --nama-sekolah "SD Negeri ..." --nama-guru "Nama ..."
  python3 input_data_guru.py --tampil         # lihat konfigurasi saat ini

Untuk tanda tangan dan cap sekolah, berikan jalur berkas gambarnya
(PNG/JPG); berkas akan disalin ke folder assets/ dengan nama baku
(ttd_guru, ttd_kepala, cap_sekolah) agar rapi. Hasil akhir disimpan ke
data_sekolah.json (lokal, di-gitignore). Setelah itu rebuild semua
perangkat (build_guru.py + build_all.py) ATAU isi dokumen yang sudah ada
dengan: python3 terapkan_data_sekolah.py
"""
import argparse
import json
import os
import shutil
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from data_guru import (CONFIG_PATH, DIR, KOLOM, muat_konfigurasi,
                       simpan_konfigurasi)

ASSETS = os.path.join(DIR, "assets")
EKSTENSI_GAMBAR = (".png", ".jpg", ".jpeg")

LABEL = {
    "nama_sekolah": "Nama sekolah lengkap (mis. SD Negeri Klumprit)",
    "alamat_sekolah": "Alamat sekolah lengkap",
    "nama_guru": "Nama lengkap guru",
    "nip_guru": "NIP guru",
    "nama_kepala_sekolah": "Nama lengkap kepala sekolah (boleh kosong)",
    "nip_kepala_sekolah": "NIP kepala sekolah (boleh kosong)",
    "ttd_guru": "Jalur gambar tanda tangan guru (PNG/JPG)",
    "ttd_kepala": "Jalur gambar tanda tangan kepala sekolah (PNG/JPG, boleh kosong)",
    "cap_sekolah": "Jalur gambar cap sekolah (PNG/JPG)",
    "kota_tanda_tangan": "Kota tempat tanda tangan (mis. Cilacap)",
    "tanggal_tanda_tangan": "Tanggal tanda tangan (boleh kosong, mis. 15 Juli 2026)",
}


def impor_gambar(sumber, nama_baru):
    """Salin gambar sumber ke assets/ dengan nama baku; kembalikan path relatif."""
    sumber = os.path.expanduser(str(sumber).strip().strip('"'))
    if not sumber:
        return ""
    if not os.path.exists(sumber):
        print(f"  ! Berkas tidak ditemukan, kolom gambar dikosongkan: {sumber}")
        return ""
    ext = os.path.splitext(sumber)[1].lower()
    if ext not in EKSTENSI_GAMBAR:
        print(f"  ! Format gambar harus PNG/JPG, kolom dikosongkan: {sumber}")
        return ""
    # Sudah berada di assets/ dengan nama yang sama -> pakai apa adanya.
    if os.path.abspath(sumber).startswith(os.path.abspath(ASSETS) + os.sep) \
            and os.path.basename(sumber).lower().startswith(nama_baru):
        return f"assets/{os.path.basename(sumber)}"
    os.makedirs(ASSETS, exist_ok=True)
    tujuan_nama = f"{nama_baru}{ext}"
    tujuan = os.path.join(ASSETS, tujuan_nama)
    if os.path.abspath(sumber) != os.path.abspath(tujuan):
        shutil.copyfile(sumber, tujuan)
    print(f"  -> gambar disalin ke assets/{tujuan_nama}")
    return f"assets/{tujuan_nama}"


def proses_gambar(cfg):
    for kunci in ("ttd_guru", "ttd_kepala", "cap_sekolah"):
        nilai = cfg.get(kunci, "")
        if nilai:
            cfg[kunci] = impor_gambar(nilai, kunci)


def ringkasan(cfg):
    baris = ["Konfigurasi tersimpan:"]
    for k in KOLOM:
        baris.append(f"  {k:<24} : {cfg.get(k, '') or '(kosong)'}")
    return "\n".join(baris)


def tanya(label, nilai_lama):
    petunjuk = f" [{nilai_lama}]" if nilai_lama else ""
    try:
        jawab = input(f"{label}{petunjuk}: ").strip()
    except EOFError:
        jawab = ""
    return jawab if jawab else nilai_lama


def main():
    ap = argparse.ArgumentParser(description="Input data guru/sekolah untuk semua perangkat pembelajaran.")
    ap.add_argument("--json", help="Impor konfigurasi dari berkas JSON")
    ap.add_argument("--config", default=CONFIG_PATH, help="Berkas tujuan (default: data_sekolah.json)")
    ap.add_argument("--tampil", action="store_true", help="Tampilkan konfigurasi lalu keluar")
    for k in KOLOM:
        ap.add_argument(f"--{k.replace('_', '-')}", dest=k, default=None,
                        help=f"Isi kolom {k}")
    args = ap.parse_args()

    cfg = muat_konfigurasi(args.config)

    if args.tampil:
        print(ringkasan(cfg))
        return

    if args.json:
        with open(os.path.expanduser(args.json), encoding="utf-8") as f:
            mentah = json.load(f)
        for k in KOLOM:
            if k in mentah and mentah[k] is not None:
                cfg[k] = str(mentah[k]).strip()
    elif any(getattr(args, k) is not None for k in KOLOM):
        for k in KOLOM:
            if getattr(args, k) is not None:
                cfg[k] = getattr(args, k).strip()
    else:
        print("Input data guru & sekolah (Enter = pakai nilai dalam [kurung]).\n")
        for k in KOLOM:
            cfg[k] = tanya(LABEL[k], cfg.get(k, ""))

    proses_gambar(cfg)
    simpan_konfigurasi(cfg, args.config)
    print("\n" + ringkasan(muat_konfigurasi(args.config)))
    print("\nLangkah berikut:")
    print("  1) Bangun ulang semua perangkat:  python3 build_guru.py && python3 build_all.py")
    print("     (atau isi dokumen yang sudah ada tanpa rebuild: python3 terapkan_data_sekolah.py)")


if __name__ == "__main__":
    main()
