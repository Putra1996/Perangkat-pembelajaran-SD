# -*- coding: utf-8 -*-
"""Terapkan data guru/sekolah (data_sekolah.json) ke dokumen .docx yang SUDAH ada.

Tanpa perlu membangun ulang: mengganti placeholder [ISI DATA: ...] pada
cover, identitas, isi tabel, header, dan footer, lalu menambahkan
halaman pengesahan berisi tanda tangan guru/kepala sekolah dan cap
sekolah (bila gambarnya tersedia di assets/ atau jalur pada JSON).

Jalankan dari folder generator/:
  python3 terapkan_data_sekolah.py                 # semua output/*.docx
  python3 terapkan_data_sekolah.py --kering        # pratinjau saja (tanpa menyimpan)
  python3 terapkan_data_sekolah.py --folder PATH   # folder lain

Script bersifat idempotent untuk halaman pengesahan: bila halaman itu
sudah ada, halaman tidak ditambahkan dua kali.
"""
import argparse
import glob
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from data_guru import (isi_teks, konfigurasi_terisi, muat_konfigurasi,
                       resolve_gambar)

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Cm, Pt

from docx_builder import kunci_layout_fixed

JUDUL_TTD = "HALAMAN PENGESAHAN DAN TANDA TANGAN"


def _ganti_paragraf(p, cfg, nama_sekolah_upper=None):
    teks = p.text
    if not teks:
        return False
    baru = isi_teks(teks, cfg)
    if nama_sekolah_upper and teks.strip() == "SATUAN PENDIDIKAN DASAR":
        baru = nama_sekolah_upper
    if baru == teks:
        return False
    if p.runs:
        p.runs[0].text = baru
        for r in p.runs[1:]:
            r.text = ""
    else:
        p.add_run(baru)
    return True


def _paragraf_semua(doc):
    for p in doc.paragraphs:
        yield p
    for tabel in doc.tables:
        for baris in tabel.rows:
            for sel in baris.cells:
                for p in sel.paragraphs:
                    yield p
                for sub in sel.tables:
                    for baris2 in sub.rows:
                        for sel2 in baris2.cells:
                            for p in sel2.paragraphs:
                                yield p
    for sec in doc.sections:
        for bagian in (sec.header, sec.footer):
            for p in bagian.paragraphs:
                yield p
            for tabel in bagian.tables:
                for baris in tabel.rows:
                    for sel in baris.cells:
                        for p in sel.paragraphs:
                            yield p


def _sel_teks(cell, teks, bold=False, size=10):
    p = cell.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run(str(teks))
    r.bold = bold
    r.font.size = Pt(size)
    r.font.name = 'Times New Roman'


def _sel_gambar(cell, path, lebar_cm, teks_kosong):
    p = cell.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    if path:
        try:
            p.add_run().add_picture(path, width=Cm(lebar_cm))
            return
        except Exception:
            pass
    r = p.add_run(teks_kosong)
    r.italic = True
    r.font.size = Pt(9)
    r.font.name = 'Times New Roman'


def tambah_halaman_ttd(doc, cfg):
    if any(JUDUL_TTD in p.text for p in doc.paragraphs):
        return False
    doc.add_page_break()
    h = doc.add_heading(JUDUL_TTD, level=1)
    kota = str(cfg.get('kota_tanda_tangan', '') or '').strip()
    tanggal = str(cfg.get('tanggal_tanda_tangan', '') or '').strip()
    if kota or tanggal:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        r = p.add_run(", ".join([x for x in [kota, tanggal] if x]))
        r.font.size = Pt(10)
        r.font.name = 'Times New Roman'
    p = doc.add_paragraph()
    r = p.add_run("Perangkat pembelajaran ini disahkan dan ditandatangani oleh kepala sekolah dan guru "
                  "pengampu. Gambar tanda tangan dan cap sekolah diimpor melalui input_data_guru.py "
                  "(data_sekolah.json) dan dapat diganti sewaktu-waktu.")
    r.italic = True
    r.font.size = Pt(9)
    r.font.name = 'Times New Roman'
    tabel = doc.add_table(rows=1, cols=2)
    tabel.style = 'Table Grid'
    tabel.autofit = False
    kunci_layout_fixed(tabel)
    for idx in (0, 1):
        tabel.columns[idx].width = Cm(7.75)
    sel0, sel1 = tabel.rows[0].cells
    _sel_teks(sel0, "Mengetahui,\nKepala Sekolah", bold=True)
    _sel_teks(sel1, "Guru Pengampu", bold=True)
    sel0, sel1 = tabel.add_row().cells
    _sel_gambar(sel0, resolve_gambar(cfg.get('ttd_kepala')), 3.2,
                "[gambar tanda tangan kepala sekolah]")
    _sel_gambar(sel0, resolve_gambar(cfg.get('cap_sekolah')), 3.4,
                "[gambar cap sekolah]")
    _sel_gambar(sel1, resolve_gambar(cfg.get('ttd_guru')), 3.2,
                "[gambar tanda tangan guru]")
    sel0, sel1 = tabel.add_row().cells
    nama_kepala = str(cfg.get('nama_kepala_sekolah', '') or '').strip() or "[ISI DATA: Nama Kepala Sekolah]"
    _sel_teks(sel0, nama_kepala, bold=True)
    if str(cfg.get('nip_kepala_sekolah', '')).strip():
        p = sel0.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run(f"NIP. {cfg['nip_kepala_sekolah'].strip()}")
        r.font.size = Pt(10)
        r.font.name = 'Times New Roman'
    nama_guru = str(cfg.get('nama_guru', '') or '').strip() or "[ISI DATA: Nama Guru]"
    _sel_teks(sel1, nama_guru, bold=True)
    if str(cfg.get('nip_guru', '')).strip():
        p = sel1.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run(f"NIP. {cfg['nip_guru'].strip()}")
        r.font.size = Pt(10)
        r.font.name = 'Times New Roman'
    return True


def terapkan(path, cfg, kering=False):
    doc = Document(path)
    upper = str(cfg.get('nama_sekolah', '') or '').strip().upper() or None
    berubah = 0
    for p in _paragraf_semua(doc):
        if _ganti_paragraf(p, cfg, upper):
            berubah += 1
    tambah = tambah_halaman_ttd(doc, cfg)
    if berubah or tambah:
        if kering:
            print(f"  [kering] {os.path.basename(path)}: {berubah} paragraf diganti, halaman TTD {'ditambah' if tambah else 'sudah ada'}")
        else:
            doc.save(path)
            print(f"  OK {os.path.basename(path)}: {berubah} paragraf diganti, halaman TTD {'ditambah' if tambah else 'sudah ada'}")
        return True
    print(f"  -- {os.path.basename(path)}: tidak berubah")
    return False


def main():
    ap = argparse.ArgumentParser(description="Terapkan data guru/sekolah ke dokumen .docx yang sudah ada.")
    ap.add_argument("--folder", default=None, help="Folder dokumen (default: ../output)")
    ap.add_argument("--config", default=None, help="Berkas JSON konfigurasi")
    ap.add_argument("--kering", action="store_true", help="Pratinjau tanpa menyimpan")
    args = ap.parse_args()

    cfg = muat_konfigurasi(args.config)
    if not konfigurasi_terisi(cfg):
        print("data_sekolah.json belum terisi. Jalankan dulu: python3 input_data_guru.py")
        return 1
    folder = args.folder or os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "output")
    berkas = sorted(glob.glob(os.path.join(folder, "*.docx")))
    if not berkas:
        print(f"Tidak ada .docx di: {folder}")
        return 1
    print(f"Menerapkan data sekolah ke {len(berkas)} dokumen di {os.path.abspath(folder)}"
          f"{' (mode kering)' if args.kering else ''} ...")
    n = 0
    for path in berkas:
        try:
            if terapkan(path, cfg, args.kering):
                n += 1
        except Exception as e:
            print(f"  ! Gagal {os.path.basename(path)}: {e}")
    print(f"Selesai. {n} dokumen berubah.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
