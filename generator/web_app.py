# -*- coding: utf-8 -*-
"""Aplikasi web lokal: isi data guru/sekolah SEKALI, pilih perangkat, unduh .docx terisi.

Jalankan (folder generator/):
    python3 web_app.py                    # http://127.0.0.1:8765
    python3 web_app.py --port 8000 --host 0.0.0.0

Halaman berisi formulir data sekolah/guru (nama sekolah lengkap, alamat,
nama & NIP guru dan kepala sekolah) + unggah gambar tanda tangan guru,
tanda tangan kepala sekolah, dan cap sekolah, lalu daftar centang semua
perangkat (PJOK, PAI, Guru Kelas I-VI per mata pelajaran, Bahasa Inggris,
Bahasa Jawa, Kokurikuler, KKA). Pilihan dibuatkan dokumen .docx yang
terisi lengkap (termasuk halaman pengesahan) dan diunduh sebagai ZIP.
Opsional: format PDF (butuh LibreOffice terpasang) lewat pilihan format di formulir.

Data yang dikirim hanya diproses sementara di folder temp dan dihapus
setelah unduhan selesai; tidak ditulis ke data_sekolah.json.
"""
import argparse
import base64
import io
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import threading
import traceback
import zipfile
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from data_guru import KOLOM
from data_siswa import validasi_siswa, urai_xlsx
from docx_builder import generate_grade, generate_prota_prosem, generate_jurnal, generate_bahan_lkpd

import build_all as _build_all
import build_guru as _build_guru

GEN_LOCK = threading.Lock()
MAKS_BODY = 40 * 1024 * 1024  # 40 MB (termasuk gambar base64)
EKSTENSI_OK = {".png", ".jpg", ".jpeg"}

PESAN_TANPA_LO = ("Konversi PDF membutuhkan LibreOffice, tetapi programnya tidak ditemukan "
                 "di komputer ini. Pasang LibreOffice (https://www.libreoffice.org) lalu "
                 "jalankan ulang web_app.py — atau gunakan versi situs GitHub Pages "
                 "(tombol Cetak/Simpan sebagai PDF) yang tidak butuh instalasi.")
FORMAT_OK = {"docx", "pdf", "both"}


def _cari_soffice():
    ditemukan = shutil.which("soffice") or shutil.which("libreoffice")
    if ditemukan:
        return ditemukan
    if sys.platform.startswith("win"):
        # Instalasi standar Windows tidak selalu menambahkan LibreOffice ke PATH.
        for kand in (r"C:\Program Files\LibreOffice\program\soffice.exe",
                     r"C:\Program Files (x86)\LibreOffice\program\soffice.exe"):
            if os.path.isfile(kand):
                return kand
    return None


def _konversi_pdf(docx_path, outdir, soffice, profil_dir):
    """Konversi satu .docx menjadi .pdf lewat LibreOffice headless; kembalikan path PDF."""
    perintah = [soffice, "--headless",
                "-env:UserInstallation=file://" + profil_dir,
                "--convert-to", "pdf", "--outdir", outdir, docx_path]
    hasil = subprocess.run(perintah, capture_output=True, text=True, timeout=600)
    pdf = os.path.join(outdir,
                       os.path.splitext(os.path.basename(docx_path))[0] + ".pdf")
    if hasil.returncode != 0 or not os.path.exists(pdf):
        rincian = (hasil.stderr or hasil.stdout or "").strip().replace("\n", " ")[:300]
        raise RuntimeError(f"konversi PDF gagal untuk {os.path.basename(docx_path)}: {rincian}")
    return pdf

# ---------------------------------------------------------------- katalog ---
_ROMAN = {"I": 1, "II": 2, "III": 3, "IV": 4, "V": 5, "VI": 6}
_LABEL_GURU = {
    "BahasaIndonesia": "Bahasa Indonesia",
    "Matematika": "Matematika",
    "PendidikanPancasila": "Pendidikan Pancasila",
    "IPAS": "IPAS",
    "SeniBudaya": "Seni dan Budaya",
}


def _kelas_dari_nama(nama):
    m = re.search(r"Kelas([IV]+)(?:_|-)", nama)
    return m.group(1) if m else ""


def bangun_katalog():
    """Kembalikan (groups, generators). groups: daftar kelompok berisi item."""
    generators = {}
    kelompok = {}

    def tambah_grup(gid, judul):
        return kelompok.setdefault(gid, {"id": gid, "judul": judul, "items": []})

    # PJOK dari build_all.GRADES
    grup_pjok = tambah_grup("pjok", "PJOK — Kelas I–VI")
    for _kls, g in sorted(_build_all.GRADES.items()):
        nama = f"PJOK_Kelas{g['kelas']}_TA2026-2027.docx"
        generators[nama] = (g, _build_all.CP)
        grup_pjok["items"].append({"file": nama, "label": f"PJOK Kelas {g['kelas']}",
                                    "kelas": g['kelas']})

    for g, cp, nama in _build_guru.JOBS:
        generators[nama] = (g, cp)
        roman = _kelas_dari_nama(nama)
        if "_PAI_" in nama:
            grup = tambah_grup("pai", "PAI dan Budi Pekerti — Kelas I–VI")
            label = f"PAI Kelas {roman}"
        elif "BahasaInggris" in nama:
            grup = tambah_grup("inggris", "Bahasa Inggris — Kelas III–VI")
            label = f"Bahasa Inggris Kelas {roman}"
        elif "BahasaJawa" in nama:
            grup = tambah_grup("jawa", "Muatan Lokal Bahasa Jawa — Kelas I–VI")
            label = f"Bahasa Jawa Kelas {roman}"
        elif "Kokurikuler" in nama:
            grup = tambah_grup("kokurikuler", "Kokurikuler — Kelas I–VI")
            label = f"Kokurikuler Kelas {roman}"
        elif "KodingKA" in nama:
            grup = tambah_grup("kka", "Koding dan Kecerdasan Artifisial (KKA) — Kelas V–VI")
            label = f"KKA Kelas {roman}"
        else:
            m = re.search(r"GuruKelas[IV]+_([A-Za-z]+)_TA", nama)
            token = m.group(1) if m else "GuruKelas"
            judul_mapel = _LABEL_GURU.get(token, token)
            grup = tambah_grup(f"guru-{token}", f"Guru Kelas — {judul_mapel}")
            label = f"{judul_mapel} Kelas {roman}"
        grup["items"].append({"file": nama, "label": label, "kelas": roman})

    # Dokumen terpisah PROTA & PROSEM untuk setiap perangkat
    generators_pp = {}
    grup_pp = tambah_grup("protaposem", "PROTA & PROSEM (dokumen terpisah) — Semua Mapel/Kelas")
    for gid0, grup0 in list(kelompok.items()):
        if gid0 == "protaposem":
            continue
        for it in grup0["items"]:
            nama_pp = "PROTA-PROSEM_" + it["file"]
            generators_pp[nama_pp] = generators[it["file"]]
            grup_pp["items"].append({"file": nama_pp,
                                     "label": "PROTA-PROSEM " + it["label"],
                                     "kelas": it.get("kelas", "")})

    # Dokumen terpisah Jurnal Mengajar Harian & Bahan Ajar/LKPD setiap perangkat
    generators_jurnal = {}
    grup_jurnal = tambah_grup("jurnal", "Jurnal Mengajar Harian (dokumen terpisah) — Semua Mapel/Kelas")
    generators_bahan = {}
    grup_bahan = tambah_grup("bahanlkpd", "Bahan Ajar & LKPD (dokumen terpisah) — Semua Mapel/Kelas")
    for gid0, grup0 in list(kelompok.items()):
        if gid0 in ("protaposem", "jurnal", "bahanlkpd"):
            continue
        for it in grup0["items"]:
            nama_j = "JURNAL-MENGAJAR_" + it["file"]
            generators_jurnal[nama_j] = generators[it["file"]]
            grup_jurnal["items"].append({"file": nama_j,
                                         "label": "Jurnal Mengajar " + it["label"],
                                         "kelas": it.get("kelas", "")})
            nama_b = "BAHAN-AJAR-LKPD_" + it["file"]
            generators_bahan[nama_b] = generators[it["file"]]
            grup_bahan["items"].append({"file": nama_b,
                                        "label": "Bahan Ajar & LKPD " + it["label"],
                                        "kelas": it.get("kelas", "")})

    urutan = ["pjok", "guru-BahasaIndonesia", "guru-Matematika", "guru-PendidikanPancasila",
              "guru-IPAS", "guru-SeniBudaya", "pai", "inggris", "jawa", "kokurikuler", "kka", "protaposem",
              "jurnal", "bahanlkpd"]
    groups = []
    for gid in urutan:
        if gid in kelompok:
            kelompok[gid]["items"].sort(key=lambda it: _ROMAN.get(it["kelas"], 99))
            groups.append(kelompok[gid])
    for gid, grup in kelompok.items():  # kelompok tak terduga (just in case)
        if grup not in groups:
            groups.append(grup)
    return groups, generators, generators_pp, generators_jurnal, generators_bahan


GROUPS, GENERATORS, GENERATORS_PP, GENERATORS_JURNAL, GENERATORS_BAHAN = bangun_katalog()
SEMUA_GENERATOR = {**GENERATORS, **GENERATORS_PP, **GENERATORS_JURNAL, **GENERATORS_BAHAN}

# ------------------------------------------------------------------- HTML ---
HTML = r"""<!DOCTYPE html>
<html lang="id"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Perangkat Pembelajaran Terisi — SD</title>
<style>
  *{box-sizing:border-box} body{margin:0;font-family:system-ui,Segoe UI,Roboto,Arial,sans-serif;background:#eef2f7;color:#17324f}
  header{background:linear-gradient(135deg,#1F4E79,#2E75B6);color:#fff;padding:26px 16px 20px;text-align:center}
  header h1{margin:0 0 6px;font-size:26px} header p{margin:0;opacity:.92}
  main{max-width:920px;margin:18px auto 40px;padding:0 14px}
  .card{background:#fff;border-radius:12px;box-shadow:0 2px 10px rgba(23,50,79,.10);padding:18px 20px;margin-bottom:16px}
  .card h2{margin:2px 0 4px;font-size:19px;color:#1F4E79} .card .sub{margin:0 0 14px;color:#5b7186;font-size:13.5px}
  .grid{display:grid;grid-template-columns:1fr 1fr;gap:12px 16px}
  @media(max-width:640px){.grid{grid-template-columns:1fr}}
  label{display:block;font-size:13px;font-weight:600;margin-bottom:5px;color:#2a475f}
  input[type=text],input[type=file],select{width:100%;padding:10px 11px;border:1.5px solid #bfd0dd;border-radius:8px;font-size:14.5px;background:#fbfdff}
  textarea{width:100%;padding:10px 11px;border:1.5px solid #bfd0dd;border-radius:8px;font-size:14.5px;background:#fbfdff;font-family:inherit}
  input:focus{outline:2px solid #2E75B6;border-color:#2E75B6}
  .hint{font-size:12px;color:#71879b;margin-top:4px}
  .thumbs{display:flex;gap:14px;flex-wrap:wrap;margin-top:8px}
  .thumb{text-align:center;font-size:12px;color:#5b7186}
  .thumb img{max-height:74px;max-width:170px;border:1px dashed #b9c9d8;border-radius:8px;background:#fff;padding:4px;display:none}
  .quick{display:flex;flex-wrap:wrap;gap:8px;margin:4px 0 12px}
  button{cursor:pointer;border:0;border-radius:8px;padding:9px 14px;font-size:14px;background:#e3edf7;color:#1F4E79;font-weight:600}
  button:hover{background:#cfdff1}
  .btnlink{display:inline-block;cursor:pointer;border:0;border-radius:8px;padding:9px 14px;font-size:14px;background:#e3edf7;color:#1F4E79;font-weight:600;text-decoration:none}
  .btnlink:hover{background:#cfdff1}
  details{border:1px solid #d7e3ee;border-radius:10px;margin-bottom:10px;background:#fbfdff}
  summary{cursor:pointer;padding:11px 14px;font-weight:700;color:#1F4E79;font-size:15px}
  .items{display:grid;grid-template-columns:repeat(auto-fill,minmax(240px,1fr));gap:6px 14px;padding:4px 16px 14px}
  .items label{font-weight:500;display:flex;align-items:center;gap:8px;margin:0;font-size:14px}
  .items input{width:17px;height:17px;accent-color:#2E75B6}
  .aksi{text-align:center} #btnBuat{background:#2E75B6;color:#fff;font-size:17px;padding:14px 30px;border-radius:10px;width:100%}
  #btnBuat:disabled{background:#9db8cf;cursor:wait}
  #status{margin-top:12px;font-size:14.5px;min-height:22px}
  .err{color:#b3261e} .ok{color:#137333}
  footer{text-align:center;color:#71879b;font-size:12.5px;padding:0 16px 26px}
</style></head><body>
<header><h1>Perangkat Pembelajaran Terisi (.docx)</h1>
<p>Isi data guru &amp; sekolah sekali — lalu pilih perangkatnya (PJOK, PAI, Guru Kelas 1–6, dan lainnya) dan unduh.</p></header>
<main>
<form id="form">
  <section class="card"><h2>1 · Data Sekolah &amp; Guru</h2>
    <p class="sub">Nama sekolah lengkap di sini yang akan tercetak di cover, identitas, dan kop/header setiap dokumen.</p>
    <div class="grid">
      <div><label>Nama sekolah lengkap *</label><input type="text" id="nama_sekolah" placeholder="mis. SD Negeri Klumprit" required></div>
      <div><label>Alamat sekolah lengkap</label><input type="text" id="alamat_sekolah" placeholder="mis. Jl. Raya Klumprit, Nusawungu, Cilacap"></div>
      <div><label>Nama lengkap guru *</label><input type="text" id="nama_guru" placeholder="mis. Budi Santoso, S.Pd." required></div>
      <div><label>NIP guru</label><input type="text" id="nip_guru"></div>
      <div><label>Nama kepala sekolah</label><input type="text" id="nama_kepala_sekolah"></div>
      <div><label>NIP kepala sekolah</label><input type="text" id="nip_kepala_sekolah"></div>
      <div><label>Kota tanda tangan</label><input type="text" id="kota_tanda_tangan" placeholder="mis. Cilacap"></div>
      <div><label>Tanggal tanda tangan</label><input type="text" id="tanggal_tanda_tangan" placeholder="mis. 15 Juli 2026"></div>
    </div>
    <label style="margin-top:16px">Data Siswa — impor sekali, terisi otomatis di semua dokumen</label>
    <input type="file" id="siswa_file" accept=".csv,.txt,.xlsx,text/csv,text/plain,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet">
    <textarea id="siswa_teks" rows="4" placeholder="Tempel daftar siswa: satu nama per baris, atau CSV nama,nis,jk — contoh: Budi Santoso,12345,L. Atau unggah template .xlsx yang sudah diisi."></textarea>
    <div class="quick" style="margin-top:8px">
      <button type="button" id="btnSiswa">Muat Data Siswa dari Teks</button>
      <button type="button" id="btnSiswaKosong">Kosongkan Data Siswa</button>
      <a class="btnlink" id="btnTemplateSiswa" href="template_siswa.xlsx" download="template_siswa.xlsx">Unduh Template Siswa (.xlsx)</a>
    </div>
    <div class="hint" id="siswaInfo">Belum ada data siswa.</div>
  </section>

  <section class="card"><h2>2 · Tanda Tangan &amp; Cap Sekolah</h2>
    <p class="sub">Unggah gambar PNG/JPG (hasil scan/foto di kertas putih paling baik). Gambar tampil di halaman pengesahan dokumen.</p>
    <div class="grid">
      <div><label>Tanda tangan guru</label><input type="file" id="ttd_guru" accept=".png,.jpg,.jpeg,image/png,image/jpeg"></div>
      <div><label>Cap sekolah</label><input type="file" id="cap_sekolah" accept=".png,.jpg,.jpeg,image/png,image/jpeg"></div>
      <div><label>Tanda tangan kepala sekolah</label><input type="file" id="ttd_kepala" accept=".png,.jpg,.jpeg,image/png,image/jpeg"></div>
    </div>
    <div class="thumbs">
      <div class="thumb"><span>TTD Guru</span><br><img id="pv_ttd_guru"></div>
      <div class="thumb"><span>Cap Sekolah</span><br><img id="pv_cap_sekolah"></div>
      <div class="thumb"><span>TTD Kepala</span><br><img id="pv_ttd_kepala"></div>
    </div>
  </section>

  <section class="card"><h2>3 · Pilih Perangkat</h2>
    <p class="sub">Centang dokumen yang ingin dibuat. <span id="hitung"></span></p>
    <div class="quick">
      <button type="button" data-pilih="pjok">Semua PJOK</button>
      <button type="button" data-pilih="pai">Semua PAI</button>
      <button type="button" data-pilih="gurukelas">Semua Guru Kelas 1–6</button>
      <button type="button" data-pilih="protaposem">Semua PROTA-PROSEM</button>
      <button type="button" data-pilih="jurnal">Semua Jurnal Mengajar</button>
      <button type="button" data-pilih="bahanlkpd">Semua Bahan Ajar &amp; LKPD</button>
      <button type="button" data-pilih="semua">Centang Semua (<span id="total"></span>)</button>
      <button type="button" data-pilih="bersih">Bersihkan</button>
    </div>
    <div id="katalog"></div>
  </section>

  <section class="card aksi">
    <div style="text-align:left;max-width:520px;margin:0 auto 12px">
      <label for="format">Format unduhan</label>
      <select id="format" name="format">
        <option value="docx">DOCX (.zip)</option>
        <option value="pdf">PDF (.zip) — butuh LibreOffice</option>
        <option value="both">DOCX + PDF (.zip) — butuh LibreOffice</option>
      </select>
      <p class="hint" id="hintPdf">PDF dibuat di komputer ini dengan LibreOffice. Bila LibreOffice belum terpasang, pilihan PDF dinonaktifkan otomatis — gunakan DOCX, atau tombol PDF di versi situs GitHub Pages.</p>
    </div>
    <button id="btnBuat" type="submit">Buat &amp; Unduh Perangkat (.zip)</button>
    <div id="status"></div>
    <div class="hint">Pembuatan bisa memakan waktu beberapa detik s.d. ±1 menit untuk banyak dokumen — mohon tunggu dan jangan tutup halaman.</div>
  </section>
</form>
</main>
<footer>Data yang dikirim hanya diproses sementara untuk membuat dokumen Anda, lalu dihapus. Tidak ada data yang disimpan permanen di server ini.</footer>
<script>
const GROUPS = __CATALOG_JSON__;
const kat = document.getElementById('katalog');
let totalSemua = 0;
GROUPS.forEach((g, gi) => {
  const d = document.createElement('details'); if (gi < 3) d.open = true;
  const s = document.createElement('summary'); s.textContent = g.judul + ' (' + g.items.length + ')';
  d.appendChild(s);
  const box = document.createElement('div'); box.className = 'items';
  const precentang = ['pjok','pai'].includes(g.id) || g.id.startsWith('guru-');
  g.items.forEach(it => {
    totalSemua++;
    const lab = document.createElement('label');
    const cb = document.createElement('input');
    cb.type = 'checkbox'; cb.className = 'dev'; cb.value = it.file; cb.dataset.grup = g.id; cb.checked = precentang;
    cb.addEventListener('change', hitung);
    lab.appendChild(cb); lab.appendChild(document.createTextNode(it.label));
    box.appendChild(lab);
  });
  d.appendChild(box); kat.appendChild(d);
});
document.getElementById('total').textContent = totalSemua;
fetch('/api/status').then(r => r.json()).then(st => {
  if (!st.pdf) {
    const f = document.getElementById('format');
    [...f.options].forEach(o => { if (o.value !== 'docx') o.disabled = true; });
    document.getElementById('hintPdf').textContent = 'PDF tidak tersedia: LibreOffice tidak ditemukan di komputer ini. Unduh DOCX, atau gunakan tombol “Cetak/Simpan sebagai PDF” di versi situs GitHub Pages.';
  }
}).catch(() => {});
function hitung(){ document.getElementById('hitung').textContent = document.querySelectorAll('.dev:checked').length + ' dokumen dipilih.'; }
hitung();
document.querySelectorAll('[data-pilih]').forEach(btn => btn.addEventListener('click', () => {
  const mode = btn.dataset.pilih;
  document.querySelectorAll('.dev').forEach(cb => {
    if (mode === 'semua') cb.checked = true;
    else if (mode === 'bersih') cb.checked = false;
    else if (mode === 'gurukelas') cb.checked = cb.dataset.grup.startsWith('guru-');
    else cb.checked = cb.dataset.grup === mode;
  }); hitung();
}));
['ttd_guru','cap_sekolah','ttd_kepala'].forEach(k => {
  document.getElementById(k).addEventListener('change', e => {
    const f = e.target.files[0]; const img = document.getElementById('pv_' + k);
    if (f) { img.src = URL.createObjectURL(f); img.style.display = 'inline-block'; }
  });
});
function bacaBerkas(id){
  return new Promise(res => {
    const f = document.getElementById(id).files[0];
    if (!f) return res(null);
    const r = new FileReader();
    r.onload = () => res({name: f.name, data: String(r.result).split(',')[1]});
    r.readAsDataURL(f);
  });
}
function uraiBarisCsv(teks) {
  const baris = []; let sekarang = [], sel = '', diDalamKutip = false;
  const s = String(teks == null ? '' : teks).replace(/^\ufeff/, '');
  for (let i = 0; i < s.length; i++) {
    const c = s[i];
    if (diDalamKutip) {
      if (c === '"') {
        if (s[i + 1] === '"') { sel += '"'; i++; }
        else diDalamKutip = false;
      } else sel += c;
    } else if (c === '"' && sel === '') diDalamKutip = true;
    else if (c === ',') { sekarang.push(sel); sel = ''; }
    else if (c === '\n' || c === '\r') {
      if (c === '\r' && s[i + 1] === '\n') i++;
      sekarang.push(sel); sel = ''; baris.push(sekarang); sekarang = [];
    } else sel += c;
  }
  if (sel !== '' || sekarang.length) { sekarang.push(sel); baris.push(sekarang); }
  return baris;
}
function validasiSiswa(lst) {
  const out = [];
  (lst || []).forEach(it => {
    if (typeof it === 'string') it = {nama: it};
    if (!it || typeof it !== 'object') return;
    const nama = String(it.nama || '').trim().slice(0, 200);
    if (!nama) return;
    let jk = String(it.jk || '').trim().toUpperCase();
    jk = jk.startsWith('L') ? 'L' : (jk.startsWith('P') ? 'P' : '');
    out.push({nama, nis: String(it.nis || '').trim().slice(0, 50), jk});
  });
  return out.slice(0, 1000);
}
function uraiSiswa(teks) {
  const rows = uraiBarisCsv(teks);
  const peta = {nama: 0, nis: 1, jk: 2};
  let idxHeader = -1;
  const daftarKunci = {
    nama: ['nama','name','namapesertadidik','namasiswa','siswa','pesertadidik'],
    nis: ['nis','nisn','nomorinduk','noinduk','nomor'],
    jk: ['jk','jeniskelamin','gender','sex','kelamin','lp']
  };
  for (let i = 0; i < rows.length; i++) {
    const cells = rows[i].map(c => String(c || '').trim());
    if (!cells.some(c => c)) continue;
    const kunci = cells.map(c => c.toLowerCase().replace(/[^a-z0-9]/g, ''));
    let cocokNama = false;
    Object.keys(daftarKunci).forEach(target => {
      for (let j = 0; j < kunci.length; j++) {
        if (daftarKunci[target].includes(kunci[j])) {
          peta[target] = j;
          if (target === 'nama') cocokNama = true;
          break;
        }
      }
    });
    if (cocokNama) idxHeader = i;
    break;
  }
  const hasil = [];
  rows.forEach((r, i) => {
    if (i === idxHeader) return;
    const ambil = k => (peta[k] != null && peta[k] < r.length) ? String(r[peta[k]] || '').trim() : '';
    const nama = ambil('nama');
    if (!nama) return;
    hasil.push({nama, nis: ambil('nis'), jk: ambil('jk')});
  });
  return validasiSiswa(hasil);
}
let siswaXlsxB64 = null, siswaXlsxNama = '';
function perbaruiInfoSiswa(lst) {
  const el = document.getElementById('siswaInfo');
  if (!el) return;
  el.textContent = (lst && lst.length)
    ? 'Terbaca ' + lst.length + ' siswa (pertama: ' + lst[0].nama + '). Nama akan mengisi baris Rekapitulasi (B15) dan jumlah peserta didik pada kehadiran jurnal di semua dokumen yang dibuat.'
    : 'Belum ada data siswa. Klik Unduh Template untuk berkas XLSX-nya, isi kolom Nama/NIS/JK di Excel/Sheets, lalu unggah kembali di sini (CSV juga diterima). Nama hasil impor akan mengisi baris Rekapitulasi (B15, dengan NIS bila ada) dan jumlah peserta didik pada kehadiran jurnal; data hanya tersimpan di browser ini.';
}
function bacaSiswa() {
  const ta = document.getElementById('siswa_teks');
  const lst = uraiSiswa(ta ? ta.value : '');
  try { localStorage.setItem('dataSiswaWeb', JSON.stringify(lst)); } catch(e) {}
  perbaruiInfoSiswa(lst);
  return lst;
}
(function initSiswa() {
  const ta = document.getElementById('siswa_teks');
  if (!ta) return;
  try {
    const simp = validasiSiswa(JSON.parse(localStorage.getItem('dataSiswaWeb') || '[]'));
    if (simp.length) ta.value = simp.map(s2 => s2.nis ? (s2.nama + ',' + s2.nis + (s2.jk ? ',' + s2.jk : '')) : s2.nama).join('\n');
    perbaruiInfoSiswa(simp);
  } catch(e) { perbaruiInfoSiswa([]); }
  const btn = document.getElementById('btnSiswa');
  if (btn) btn.addEventListener('click', () => { siswaXlsxB64 = null; siswaXlsxNama = ''; bacaSiswa(); });
  const btnK = document.getElementById('btnSiswaKosong');
  if (btnK) btnK.addEventListener('click', () => { ta.value = ''; siswaXlsxB64 = null; siswaXlsxNama = ''; bacaSiswa(); });
  const berkas = document.getElementById('siswa_file');
  if (berkas) berkas.addEventListener('change', () => {
    const f = berkas.files && berkas.files[0];
    if (!f) return;
    const reader = new FileReader();
    if (/\.xlsx$/i.test(f.name)) {
      reader.onload = () => {
        try {
          const bytes = new Uint8Array(reader.result);
          let bin = '';
          for (let i = 0; i < bytes.length; i += 0x8000) bin += String.fromCharCode.apply(null, bytes.subarray(i, i + 0x8000));
          siswaXlsxB64 = btoa(bin);
          siswaXlsxNama = f.name;
          ta.value = '';
          const el = document.getElementById('siswaInfo');
          if (el) el.textContent = 'Berkas ' + f.name + ' dipilih \u2014 data siswa akan dibaca dari berkas ini saat dokumen dibuat. Klik Kosongkan Data Siswa untuk membatalkan.';
        } catch(e) { siswaXlsxB64 = null; siswaXlsxNama = ''; }
      };
      reader.readAsArrayBuffer(f);
    } else {
      reader.onload = () => { siswaXlsxB64 = null; siswaXlsxNama = ''; ta.value = String(reader.result || ''); bacaSiswa(); };
      reader.readAsText(f);
    }
  });
})();
document.getElementById('form').addEventListener('submit', async ev => {
  ev.preventDefault();
  const status = document.getElementById('status');
  const btn = document.getElementById('btnBuat');
  const dipilih = [...document.querySelectorAll('.dev:checked')].map(c => c.value);
  if (!dipilih.length) { status.innerHTML = '<span class="err">Centang dulu minimal 1 perangkat.</span>'; return; }
  const data = {};
  ['nama_sekolah','alamat_sekolah','nama_guru','nip_guru','nama_kepala_sekolah','nip_kepala_sekolah','kota_tanda_tangan','tanggal_tanda_tangan']
    .forEach(k => data[k] = document.getElementById(k).value.trim());
  if (!data.nama_sekolah || !data.nama_guru) { status.innerHTML = '<span class="err">Nama sekolah dan nama guru wajib diisi.</span>'; return; }
  btn.disabled = true;
  status.textContent = 'Menyiapkan ' + dipilih.length + ' dokumen… (mengunggah gambar, membuat .docx' + (document.getElementById('format').value !== 'docx' ? ' & mengonversi PDF (bisa agak lama)' : '') + ')';
  try {
    const images = {};
    for (const k of ['ttd_guru','ttd_kepala','cap_sekolah']) { const v = await bacaBerkas(k); if (v) images[k] = v; }
    const resp = await fetch('/generate', {method:'POST', headers:{'Content-Type':'application/json'},
      body: JSON.stringify({data, images, selected: dipilih, ...(siswaXlsxB64 ? {siswa: [], siswaXlsx: siswaXlsxB64} : {siswa: bacaSiswa()}), format: document.getElementById('format').value})});
    if (!resp.ok) {
      let pesan = 'Gagal membuat dokumen (HTTP ' + resp.status + ')';
      try { pesan = (await resp.json()).error || pesan; } catch(e) {}
      throw new Error(pesan);
    }
    const blob = await resp.blob();
    const a = document.createElement('a');
    a.href = URL.createObjectURL(blob); a.download = 'perangkat-pembelajaran-terisi.zip';
    document.body.appendChild(a); a.click(); a.remove();
    status.innerHTML = '<span class="ok">Selesai — ZIP berisi dokumen terunduh. Selamat memakai!</span>';
  } catch (e) {
    status.innerHTML = '<span class="err">Gagal: ' + e.message + '</span>';
  } finally { btn.disabled = false; }
});
</script></body></html>"""


# ----------------------------------------------------------------- handler --
class Handler(BaseHTTPRequestHandler):
    protocol_version = "HTTP/1.0"
    server_version = "PerangkatWeb/1.0"

    def log_message(self, fmt, *args):
        sys.stderr.write("[web] " + (fmt % args) + "\n")

    def _kirim(self, kode, isi, ctype, extra=None):
        self.send_response(kode)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(isi)))
        for k, v in (extra or {}).items():
            self.send_header(k, v)
        self.end_headers()
        self.wfile.write(isi)

    def _json(self, kode, obj):
        self._kirim(kode, json.dumps(obj, ensure_ascii=False).encode("utf-8"),
                    "application/json; charset=utf-8")

    def do_GET(self):
        if self.path in ("/", "/index.html"):
            html = HTML.replace("__CATALOG_JSON__",
                                json.dumps(GROUPS, ensure_ascii=False))
            self._kirim(200, html.encode("utf-8"), "text/html; charset=utf-8")
        elif self.path == "/api/devices":
            self._json(200, {"groups": GROUPS, "total": len(SEMUA_GENERATOR)})
        elif self.path == "/template_siswa.xlsx":
            path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "template_siswa.xlsx")
            try:
                with open(path, "rb") as f:
                    isi_template = f.read()
                self._kirim(200, isi_template,
                            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                            {"Content-Disposition": 'attachment; filename="template_siswa.xlsx"'})
            except OSError:
                self._json(404, {"error": "template tidak ditemukan"})
        elif self.path == "/api/status":
            self._json(200, {"ok": True, "total": len(SEMUA_GENERATOR), "pdf": bool(_cari_soffice())})
        else:
            self._json(404, {"error": "tidak ditemukan"})

    def do_POST(self):
        if self.path != "/generate":
            self._json(404, {"error": "tidak ditemukan"})
            return
        panjang = int(self.headers.get("Content-Length") or 0)
        if panjang <= 0 or panjang > MAKS_BODY:
            self._json(400, {"error": "Ukuran kiriman tidak valid/terlalu besar."})
            return
        try:
            payload = json.loads(self.rfile.read(panjang).decode("utf-8"))
        except Exception:
            self._json(400, {"error": "Format data tidak valid."})
            return
        data = payload.get("data") or {}
        images = payload.get("images") or {}
        siswa = validasi_siswa(payload.get("siswa") or [])
        siswa_xlsx = payload.get("siswaXlsx") or ""
        if siswa_xlsx:
            try:
                siswa = validasi_siswa(urai_xlsx(base64.b64decode(siswa_xlsx)))
            except Exception:
                siswa = []
        selected = [s for s in (payload.get("selected") or []) if s in SEMUA_GENERATOR]
        nama_sekolah = str(data.get("nama_sekolah", "")).strip()
        nama_guru = str(data.get("nama_guru", "")).strip()
        if not nama_sekolah or not nama_guru:
            self._json(400, {"error": "Nama sekolah dan nama guru wajib diisi."})
            return
        if not selected:
            self._json(400, {"error": "Belum ada perangkat yang dipilih."})
            return
        fmt = str(payload.get("format") or "docx").strip().lower()
        if fmt not in FORMAT_OK:
            self._json(400, {"error": "Format tidak dikenal (pilih docx/pdf/both)."})
            return
        if fmt != "docx" and not _cari_soffice():
            self._json(400, {"error": PESAN_TANPA_LO})
            return
        try:
            isi_zip, nama_zip = self._buat_zip(data, images, selected, fmt, siswa)
        except Exception as e:
            traceback.print_exc()
            self._json(500, {"error": f"Gagal membuat dokumen: {e}"})
            return
        self._kirim(200, isi_zip, "application/zip", {
            "Content-Disposition": f'attachment; filename="{nama_zip}"',
        })

    def _buat_zip(self, data, images, selected, fmt="docx", siswa=None):
        with GEN_LOCK:
            with tempfile.TemporaryDirectory(prefix="perangkat-web-") as td:
                cfg = {k: str(data.get(k, "") or "").strip() for k in KOLOM}
                for kunci in ("ttd_guru", "ttd_kepala", "cap_sekolah"):
                    item = images.get(kunci)
                    if not item:
                        continue
                    nama_asal = str(item.get("name") or "gambar.png")
                    ext = os.path.splitext(nama_asal)[1].lower()
                    if ext not in EKSTENSI_OK:
                        ext = ".png"
                    mentah = str(item.get("data") or "")
                    if mentah.startswith("data:"):
                        mentah = mentah.split(",", 1)[1] if "," in mentah else ""
                    berkas = os.path.join(td, f"{kunci}{ext}")
                    with open(berkas, "wb") as f:
                        f.write(base64.b64decode(mentah, validate=False))
                    cfg[kunci] = berkas
                cfg_path = os.path.join(td, "data_sekolah.json")
                with open(cfg_path, "w", encoding="utf-8") as f:
                    json.dump(cfg, f, ensure_ascii=False)
                siswa_path = os.path.join(td, "data_siswa.json")
                with open(siswa_path, "w", encoding="utf-8") as f:
                    json.dump({"siswa": siswa}, f, ensure_ascii=False)
                sebelumnya = os.environ.get("SEKOLAH_CONFIG_PATH")
                os.environ["SEKOLAH_CONFIG_PATH"] = cfg_path
                sebelumnya_siswa = os.environ.get("SISWA_CONFIG_PATH")
                os.environ["SISWA_CONFIG_PATH"] = siswa_path
                try:
                    for nama in selected:
                        if nama in GENERATORS_PP:
                            grade, cp = GENERATORS_PP[nama]
                            generate_prota_prosem(grade, cp, os.path.join(td, nama))
                        elif nama in GENERATORS_JURNAL:
                            grade, cp = GENERATORS_JURNAL[nama]
                            generate_jurnal(grade, cp, os.path.join(td, nama))
                        elif nama in GENERATORS_BAHAN:
                            grade, cp = GENERATORS_BAHAN[nama]
                            generate_bahan_lkpd(grade, cp, os.path.join(td, nama))
                        else:
                            grade, cp = GENERATORS[nama]
                            generate_grade(grade, cp, os.path.join(td, nama))
                finally:
                    if sebelumnya is None:
                        os.environ.pop("SEKOLAH_CONFIG_PATH", None)
                    else:
                        os.environ["SEKOLAH_CONFIG_PATH"] = sebelumnya
                    if sebelumnya_siswa is None:
                        os.environ.pop("SISWA_CONFIG_PATH", None)
                    else:
                        os.environ["SISWA_CONFIG_PATH"] = sebelumnya_siswa
                entri = []  # (path di disk, nama di zip)
                if fmt in ("docx", "both"):
                    entri += [(os.path.join(td, n), n) for n in selected]
                if fmt in ("pdf", "both"):
                    soffice = _cari_soffice()
                    if not soffice:
                        raise RuntimeError(PESAN_TANPA_LO)
                    profil = os.path.join(td, "lo_profil")
                    pdfdir = os.path.join(td, "pdf")
                    os.makedirs(profil, exist_ok=True)
                    os.makedirs(pdfdir, exist_ok=True)
                    for nama in selected:
                        pdf = _konversi_pdf(os.path.join(td, nama), pdfdir, soffice, profil)
                        entri.append((pdf, os.path.splitext(nama)[0] + ".pdf"))
                nama_zip = {"docx": "perangkat-pembelajaran-terisi.zip",
                            "pdf": "perangkat-pembelajaran-terisi-pdf.zip",
                            "both": "perangkat-pembelajaran-terisi-docx-pdf.zip"}[fmt]
                buffer = io.BytesIO()
                with zipfile.ZipFile(buffer, "w", zipfile.ZIP_DEFLATED) as zf:
                    for path_disk, arc in entri:
                        zf.write(path_disk, arcname=arc)
                return buffer.getvalue(), nama_zip


def main():
    ap = argparse.ArgumentParser(description="Web pengisian data guru & pembuatan perangkat pembelajaran.")
    ap.add_argument("--host", default="127.0.0.1")
    ap.add_argument("--port", type=int, default=8765)
    args = ap.parse_args()
    server = ThreadingHTTPServer((args.host, args.port), Handler)
    print(f"Web perangkat berjalan di http://{args.host}:{args.port}  (total {len(SEMUA_GENERATOR)} perangkat)", flush=True)
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        pass


if __name__ == "__main__":
    main()
