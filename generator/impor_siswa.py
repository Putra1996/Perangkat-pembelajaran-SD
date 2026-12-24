# -*- coding: utf-8 -*-
"""Impor daftar siswa CSV/teks menjadi data_siswa.json (dipakai semua build).

Format berkas yang diterima (kolom nama,nis,jk — nis dan jk opsional;
baris header boleh ada atau tidak; satu nama per baris juga diterima):

    nama,nis,jk
    Budi Santoso,12345,L
    Siti Rahayu,12346,P

Jalankan dari folder generator/:
  python3 impor_siswa.py daftar_siswa.csv
"""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from data_siswa import simpan_siswa, urai_csv  # noqa: E402


def main(argv):
    if len(argv) < 2:
        print("Pakai: python3 impor_siswa.py berkas.csv")
        return 2
    path = argv[1]
    if not os.path.exists(path):
        print(f"Berkas tidak ditemukan: {path}")
        return 1
    with open(path, encoding="utf-8-sig") as f:
        daftar = urai_csv(f.read())
    if not daftar:
        print("Tidak ada baris siswa yang terbaca dari berkas tersebut.")
        return 1
    out = simpan_siswa(daftar)
    print(f"Terbaca {len(daftar)} siswa -> {out}")
    print(f"Pertama: {daftar[0]['nama']} | Terakhir: {daftar[-1]['nama']}")
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))
