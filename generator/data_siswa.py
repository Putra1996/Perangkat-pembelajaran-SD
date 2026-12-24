# -*- coding: utf-8 -*-
"""Satu sumber daftar siswa per kelas untuk semua perangkat pembelajaran.

Daftar siswa diimpor SEKALI (berkas .xlsx dari template_siswa.xlsx,
CSV/teks melalui impor_siswa.py, atau melalui kolom Data Siswa pada web
lokal/situs), disimpan di data_siswa.json
(file lokal — sengaja di-gitignore karena memuat data pribadi peserta
didik), lalu builder mengisinya ke dokumen secara otomatis:

- B15 Rekapitulasi: satu baris per siswa (No + Nama; kolom TP dikosongkan
  untuk diisi nilai).
- Jurnal Mengajar Harian: jumlah peserta didik pada baris kehadiran
  terisi dari jumlah daftar (kehadiran harian tetap diisi guru per hari).

Bila file tidak ada/kosong/rusak, perilaku builder sama seperti
sebelumnya: B15 memakai baris contoh [ISI DATA] dan kehadiran jurnal
tanpa total. Impor dari web (web_app.py / situs) memakai variabel
lingkungan SISWA_CONFIG_PATH untuk konfigurasi sementara per unduhan,
tanpa menyentuh data_siswa.json — pola yang sama dengan data guru.
"""
import csv
import io
import json
import os
import re
import zipfile
import xml.etree.ElementTree as ET

DIR = os.path.dirname(os.path.abspath(__file__))
CONFIG_PATH = os.path.join(DIR, "data_siswa.json")

MAKS_SISWA = 1000
MAKS_NAMA = 200



def label_siswa(s):
    """Teks nama untuk ditampilkan pada sel B15: nama + NIS bila ada,
    agar peserta didik bernama sama dapat dibedakan. Tanpa NIS, nama
    polos apa adanya."""
    nama = str((s or {}).get("nama", "") or "")
    nis = str((s or {}).get("nis", "") or "").strip()
    return f"{nama} (NIS {nis})" if nis else nama

_HEADER_NAMA = ("nama", "name", "namapesertadidik", "namasiswa", "siswa", "pesertadidik")
_HEADER_NIS = ("nis", "nisn", "nomorinduk", "noinduk", "nomor")
_HEADER_JK = ("jk", "jeniskelamin", "gender", "sex", "kelamin", "lp")


def _kunci_kolom(teks):
    return re.sub(r"[^a-z0-9]", "", str(teks or "").lower())


def validasi_siswa(mentah):
    """Normalisasi daftar siswa mentah menjadi [{nama, nis, jk}] yang bersih.

    Item boleh berupa dict {nama, nis, jk} atau string nama. Entri tanpa
    nama dilewati; jk dinormalkan menjadi 'L'/'P'/''; nama identik TIDAK
    digabung (nama sama bisa milik siswa berbeda)."""
    items = mentah
    if isinstance(mentah, dict):
        items = mentah.get("siswa")
    hasil = []
    for it in items or []:
        if isinstance(it, str):
            it = {"nama": it}
        if not isinstance(it, dict):
            continue
        nama = str(it.get("nama", "") or "").strip()[:MAKS_NAMA]
        if not nama:
            continue
        jk = str(it.get("jk", "") or "").strip().upper()
        jk = "L" if jk.startswith("L") else ("P" if jk.startswith("P") else "")
        hasil.append({
            "nama": nama,
            "nis": str(it.get("nis", "") or "").strip()[:50],
            "jk": jk,
        })
        if len(hasil) >= MAKS_SISWA:
            break
    return hasil


def muat_siswa(path=None):
    """Muat daftar siswa; kembalikan list (kosong bila tidak ada/rusak)."""
    p = path or os.environ.get("SISWA_CONFIG_PATH") or CONFIG_PATH
    if os.path.exists(p):
        try:
            with open(p, encoding="utf-8") as f:
                return validasi_siswa(json.load(f))
        except Exception:
            pass  # data rusak -> perlakukan sebagai kosong (placeholder)
    return []


def simpan_siswa(daftar, path=None):
    p = path or CONFIG_PATH
    bersih = {"siswa": validasi_siswa(daftar)}
    with open(p, "w", encoding="utf-8") as f:
        json.dump(bersih, f, ensure_ascii=False, indent=2)
        f.write("\n")
    return p


def _siswa_dari_baris(rows):
    """Ubah baris-baris sel (dari CSV atau XLSX) menjadi daftar siswa.

    Baris pertama berisi sel dipakai untuk mengenali header secara
    case-insensitive (nama/nis/jk dan variasinya); bila tak ada header,
    kolom dibaca sebagai nama,nis,jk berurutan."""
    kolom = {"nama": 0, "nis": 1, "jk": 2}
    idx_header = None
    for i, r in enumerate(rows):
        cells = [str(c or "").strip() for c in r]
        if not any(cells):
            continue
        kunci = [_kunci_kolom(c) for c in cells]
        peta = {}
        for target, daftar in (("nama", _HEADER_NAMA), ("nis", _HEADER_NIS), ("jk", _HEADER_JK)):
            for j, k in enumerate(kunci):
                if k in daftar and target not in peta:
                    peta[target] = j
                    break
        if "nama" in peta:
            kolom.update(peta)
            idx_header = i
        break
    hasil = []
    for i, r in enumerate(rows):
        if i == idx_header:
            continue

        def ambil(kunci_kolom, _r=r):
            j = kolom.get(kunci_kolom)
            return str(_r[j]).strip() if j is not None and j < len(_r) else ""

        nama = ambil("nama")
        if not nama:
            continue
        hasil.append({"nama": nama, "nis": ambil("nis"), "jk": ambil("jk")})
    return validasi_siswa(hasil)


def urai_csv(teks):
    """Uraikan teks CSV/daftar nama menjadi daftar siswa ternormalkan.

    Format yang diterima:
    - Satu nama per baris (baris tanpa koma), atau
    - CSV dengan kolom nama[,nis[,jk]] (dengan atau tanpa baris header;
      nama header dikenali case-insensitive: nama/nis/jk dan variasinya).
    BOM, CRLF, tanda kutip CSV, baris kosong, dan spasi berlebih ditangani.
    """
    if teks is None:
        return []
    teks = str(teks).lstrip("\ufeff")
    if not teks.strip():
        return []
    rows = list(csv.reader(io.StringIO(teks)))
    return _siswa_dari_baris(rows)


_NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
_NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def _indeks_kolom(ref):
    """Referensi sel 'B12' -> indeks kolom 0-based (B=1)."""
    huruf = re.match(r"[A-Z]+", ref or "")
    if not huruf:
        return 0
    n = 0
    for ch in huruf.group(0):
        n = n * 26 + (ord(ch) - 64)
    return n - 1


def _angka_normal(teks):
    """'12345.0' dari sel numerik Excel -> '12345'; teks lain utuh."""
    s = str(teks or "").strip()
    try:
        f = float(s)
    except ValueError:
        return s
    return str(int(f)) if f == int(f) else s


def urai_xlsx(data):
    """Uraikan berkas .xlsx (bytes) menjadi daftar siswa ternormalkan.

    Membaca lembar pertama: header dikenali sama seperti CSV (kolom
    ekstra seperti 'No' di template diabaikan), sel shared-string,
    inline-string, dan numerik didukung. Data kosong/rusak -> []."""
    try:
        if not data:
            return []
        z = zipfile.ZipFile(io.BytesIO(data))
        nama_berkas = set(z.namelist())
        ns = {"m": _NS_MAIN, "r": _NS_REL}
        teks_bersama = []
        if "xl/sharedStrings.xml" in nama_berkas:
            root_ss = ET.fromstring(z.read("xl/sharedStrings.xml"))
            for si in root_ss.findall("m:si", ns):
                teks_bersama.append("".join(t.text or "" for t in si.iter(f"{{{_NS_MAIN}}}t")))
        wb = ET.fromstring(z.read("xl/workbook.xml"))
        sheet = wb.find(".//m:sheet", ns)
        if sheet is None:
            return []
        rid = sheet.get(f"{{{_NS_REL}}}id")
        rels = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
        target = None
        for rel in rels:
            if rel.get("Id") == rid:
                target = rel.get("Target", "")
                break
        if not target:
            return []
        t_norm = target.lstrip("/")
        path_sheet = t_norm if t_norm.startswith("xl/") else "xl/" + t_norm
        root = ET.fromstring(z.read(path_sheet))
        per_baris = {}
        for row in root.iter(f"{{{_NS_MAIN}}}row"):
            cells = {}
            for c in row.findall(f"{{{_NS_MAIN}}}c"):
                j = _indeks_kolom(c.get("r", ""))
                t = c.get("t", "")
                if t == "s":
                    v = c.find(f"{{{_NS_MAIN}}}v")
                    try:
                        val = teks_bersama[int(v.text)] if v is not None else ""
                    except (ValueError, IndexError):
                        val = ""
                elif t == "inlineStr":
                    val = "".join(tt.text or "" for tt in c.iter(f"{{{_NS_MAIN}}}t"))
                else:
                    v = c.find(f"{{{_NS_MAIN}}}v")
                    val = _angka_normal(v.text if v is not None else "")
                cells[j] = val
            if cells:
                per_baris[len(per_baris)] = [cells.get(k, "") for k in range(max(cells) + 1)]
        return _siswa_dari_baris(list(per_baris.values()))
    except Exception:
        return []
