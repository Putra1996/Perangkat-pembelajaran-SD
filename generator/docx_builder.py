# -*- coding: utf-8 -*-
"""
Mesin pembuat dokumen Perangkat Pembelajaran PJOK (Kurikulum Merdeka)
Tapel 2026/2027. Mengubah struktur data menjadi .docx rapi, siap cetak/edit.
"""
import re

from docx import Document
from docx.shared import Pt, RGBColor, Cm, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.enum.section import WD_SECTION, WD_ORIENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

try:
    from data_guru import (muat_konfigurasi, isi_teks, konfigurasi_terisi,
                           resolve_gambar)
except Exception:  # data_guru.py selalu tersedia di folder yang sama
    def muat_konfigurasi(path=None):
        return {}

    def isi_teks(teks, cfg):
        return teks

    def konfigurasi_terisi(cfg):
        return False

    def resolve_gambar(nilai):
        return None

from data_siswa import muat_siswa, label_siswa

# ---------- Konstanta warna ----------
NAVY = RGBColor(0x1F, 0x4E, 0x79)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
HEADER_FILL = "1F4E79"
SUB_FILL = "D9E1F2"
ALT_FILL = "F2F6FC"
BLACK = RGBColor(0x00, 0x00, 0x00)


# ===================== Utilitas dasar =====================
def set_cell_shading(cell, fill):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'), fill)
    tcPr.append(shd)


def set_cell_margins(cell, top=40, bottom=40, left=80, right=80):
    tcPr = cell._tc.get_or_add_tcPr()
    m = OxmlElement('w:tcMar')
    for tag, val in (('top', top), ('bottom', bottom), ('start', left), ('end', right)):
        e = OxmlElement('w:' + tag)
        e.set(qn('w:w'), str(val))
        e.set(qn('w:type'), 'dxa')
        m.append(e)
    tcPr.append(m)


def style_document(doc):
    # Kertas A4 untuk seluruh dokumen
    _sec0 = doc.sections[0]
    _sec0.page_width = Cm(21.0)
    _sec0.page_height = Cm(29.7)
    # Font default Times New Roman 11
    style = doc.styles['Normal']
    style.font.name = 'Times New Roman'
    style.font.size = Pt(11)
    style.element.rPr.rFonts.set(qn('w:eastAsia'), 'Times New Roman')
    style.paragraph_format.space_after = Pt(4)
    style.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
    # Judul 1
    h1 = doc.styles['Heading 1']
    h1.font.name = 'Times New Roman'
    h1.font.size = Pt(14)
    h1.font.bold = True
    h1.font.color.rgb = NAVY
    h1.element.rPr.rFonts.set(qn('w:eastAsia'), 'Times New Roman')
    h2 = doc.styles['Heading 2']
    h2.font.name = 'Times New Roman'
    h2.font.size = Pt(12)
    h2.font.bold = True
    h2.font.color.rgb = NAVY
    h2.element.rPr.rFonts.set(qn('w:eastAsia'), 'Times New Roman')
    h3 = doc.styles['Heading 3']
    h3.font.name = 'Times New Roman'
    h3.font.size = Pt(11)
    h3.font.bold = True
    h3.font.color.rgb = BLACK
    h3.element.rPr.rFonts.set(qn('w:eastAsia'), 'Times New Roman')


def add_page_number_footer(section, left_text="", mapel="PJOK"):
    footer = section.footer
    footer.is_linked_to_previous = False
    p = footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run()
    run.font.name = 'Times New Roman'
    run.font.size = Pt(9)
    # PAGE field
    f1 = OxmlElement('w:fldChar'); f1.set(qn('w:fldCharType'), 'begin')
    it = OxmlElement('w:instrText'); it.set(qn('xml:space'), 'preserve'); it.text = 'PAGE'
    f2 = OxmlElement('w:fldChar'); f2.set(qn('w:fldCharType'), 'end')
    run._r.append(f1); run._r.append(it); run._r.append(f2)
    rt = p.add_run('  |  ' + mapel + ' ' + left_text + '  |  Kurikulum Merdeka TA 2026/2027')
    rt.font.name = 'Times New Roman'; rt.font.size = Pt(9)


def add_header(section, text):
    header = section.header
    header.is_linked_to_previous = False
    p = header.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    r = p.add_run(text)
    r.font.name = 'Times New Roman'; r.font.size = Pt(8); r.font.italic = True
    r.font.color.rgb = RGBColor(0x70, 0x70, 0x70)


def P(doc, text="", bold=False, size=11, align=None, italic=False, color=None, space_after=4):
    p = doc.add_paragraph()
    if align is not None:
        p.alignment = align
    p.paragraph_format.space_after = Pt(space_after)
    r = p.add_run(text)
    r.bold = bold; r.italic = italic; r.font.size = Pt(size)
    if color is not None:
        r.font.color.rgb = color
    return p


def bullet(doc, text, level=0):
    p = doc.add_paragraph(style='List Bullet')
    p.paragraph_format.left_indent = Cm(0.75 + 0.5 * level)
    p.paragraph_format.space_after = Pt(2)
    r = p.add_run(text)
    r.font.size = Pt(11)
    return p


def numbered(doc, text, num=1):
    # Penomoran manual per daftar: setiap daftar/sub-bagian mulai dari 1
    # (sesuai kaidah rincian PUEBI), tidak menyambung ke daftar sebelumnya.
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Cm(1.27)
    p.paragraph_format.first_line_indent = Cm(-0.64)
    p.paragraph_format.space_after = Pt(2)
    r = p.add_run(f"{num}. {text}")
    r.font.size = Pt(11)
    return p


def h1(doc, text):
    return doc.add_heading(text, level=1)


def h2(doc, text):
    return doc.add_heading(text, level=2)


def h3(doc, text):
    return doc.add_heading(text, level=3)


def kunci_layout_fixed(table):
    """Kunci tblLayout=fixed agar Word dan docx-preview menghormati lebar
    kolom tblGrid apa adanya. Tanpa ini, perender ber-layout 'auto'
    (mis. Chrome via docx-preview) melebarkan kolom tabel lebar sampai
    melampaui tepi halaman — terlihat pada tabel B15 (28 kolom) yang
    kolom-kolomnya melebar melewati halaman saat dicetak ke PDF."""
    tbl = table._tbl
    tblPr = tbl.find(qn('w:tblPr'))
    if tblPr is None:
        tblPr = OxmlElement('w:tblPr')
        tbl.insert(0, tblPr)
    layout = tblPr.find(qn('w:tblLayout'))
    if layout is None:
        layout = OxmlElement('w:tblLayout')
        # Urutan skema CT_TblPr: tblLayout sebelum tblCellMar/tblLook.
        sesudah = tblPr.find(qn('w:tblLook'))
        if sesudah is not None:
            sesudah.addprevious(layout)
        else:
            tblPr.append(layout)
    # OOXML memakai atribut type; docx-preview membaca atribut val —
    # setel keduanya agar kedua perender menerapkan layout fixed.
    layout.set(qn('w:type'), 'fixed')
    layout.set(qn('w:val'), 'fixed')


def make_table(doc, headers, rows, widths=None, header_fill=HEADER_FILL,
               font_size=9, align_center_cols=None, zebra=True, lebar_cm=None):
    """Buat tabel dengan header ter-shading dan border grid."""
    align_center_cols = align_center_cols or []
    ncol = len(headers)
    table = doc.add_table(rows=1, cols=ncol)
    table.style = 'Table Grid'
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    # Header
    hdr = table.rows[0].cells
    for i, htext in enumerate(headers):
        set_cell_shading(hdr[i], header_fill)
        set_cell_margins(hdr[i])
        hdr[i].vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        cp = hdr[i].paragraphs[0]
        cp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = cp.add_run(str(htext))
        run.bold = True
        run.font.size = Pt(font_size)
        run.font.color.rgb = WHITE
        run.font.name = 'Times New Roman'
        run._element.rPr.rFonts.set(qn('w:eastAsia'), 'Times New Roman')
    # Rows
    for ridx, row in enumerate(rows):
        cells = table.add_row().cells
        fill = ALT_FILL if (zebra and ridx % 2 == 1) else "FFFFFF"
        for i, val in enumerate(row):
            set_cell_shading(cells[i], fill)
            set_cell_margins(cells[i])
            cells[i].vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            # allow multiline / list
            if isinstance(val, (list, tuple)):
                for j, item in enumerate(val):
                    para = cells[i].paragraphs[0] if j == 0 else cells[i].add_paragraph()
                    para.paragraph_format.space_after = Pt(1)
                    if i in align_center_cols:
                        para.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    rr = para.add_run(str(item))
                    rr.font.size = Pt(font_size)
                    rr.font.name = 'Times New Roman'
                    rr._element.rPr.rFonts.set(qn('w:eastAsia'), 'Times New Roman')
            else:
                para = cells[i].paragraphs[0]
                if i in align_center_cols:
                    para.alignment = WD_ALIGN_PARAGRAPH.CENTER
                run = para.add_run(str(val))
                run.font.size = Pt(font_size)
                run.font.name = 'Times New Roman'
                run._element.rPr.rFonts.set(qn('w:eastAsia'), 'Times New Roman')
    # Widths: proporsi yang diminta dinormalisasi ke lebar konten halaman,
    # lalu DITULISKAN ke tblGrid dan tblW tabel. Penting: python-docx tidak
    # memperbarui tblGrid dari lebar sel yang disetel setelah tabel dibuat —
    # tanpa langkah ini semua kolom dirender selebar rata (Word/docx-preview
    # mengikuti tblGrid), sehingga tabel lebar seperti Analisis CP dan
    # PROTA tampil sempit dan tidak rapi walau proporsinya sudah didesain.
    if widths and len(widths) == ncol:
        if lebar_cm:
            avail_cm = float(lebar_cm)
        else:
            sec = doc.sections[0]
            avail_cm = sec.page_width.cm - sec.left_margin.cm - sec.right_margin.cm
        total_w = float(sum(widths)) or avail_cm
        dxa = [int(round(w / total_w * avail_cm * 567)) for w in widths]
        dxa[-1] += int(round(avail_cm * 567)) - sum(dxa)
        tbl = table._tbl
        tblPr = tbl.find(qn('w:tblPr'))
        if tblPr is None:
            tblPr = OxmlElement('w:tblPr')
            tbl.insert(0, tblPr)
        tblW = tblPr.find(qn('w:tblW'))
        if tblW is None:
            tblW = OxmlElement('w:tblW')
            gaya = tblPr.find(qn('w:tblStyle'))
            if gaya is not None:
                gaya.addnext(tblW)
            else:
                tblPr.append(tblW)
        tblW.set(qn('w:w'), str(int(round(avail_cm * 567))))
        tblW.set(qn('w:type'), 'dxa')
        grid = tbl.find(qn('w:tblGrid'))
        if grid is not None:
            for gc, dval in zip(grid.findall(qn('w:gridCol')), dxa):
                gc.set(qn('w:w'), str(dval))
        for i, dval in enumerate(dxa):
            for row in table.rows:
                row.cells[i].width = Cm(dval / 567)
    kunci_layout_fixed(table)
    return table


def spacer(doc, pts=4):
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(pts)
    return p


def page_break(doc):
    doc.add_page_break()


# ===================== Penomoran otomatis section =====================
class SectionCounter:
    def __init__(self):
        self.n = 0
    def next(self, title):
        self.n += 1
        return self.n, f"{self.n}. {title}"


# ===================== Komponen A: Identitas =====================
def build_cover(doc, g):
    section = doc.sections[0]
    section.top_margin = Cm(3); section.bottom_margin = Cm(3)
    section.left_margin = Cm(3); section.right_margin = Cm(3)
    spacer(doc, 40)
    _cfg_cover = g.get('_cfg_sekolah') or {}
    _nama_sekolah_cover = str(_cfg_cover.get('nama_sekolah', '') or '').strip()
    P(doc, "KEMENTERIAN PENDIDIKAN DAN KEBUDAYAAN", bold=True, size=12,
      align=WD_ALIGN_PARAGRAPH.CENTER)
    P(doc, _nama_sekolah_cover.upper() if _nama_sekolah_cover else "SATUAN PENDIDIKAN DASAR",
      bold=True, size=12, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=30)
    P(doc, "PERANGKAT PEMBELAJARAN", bold=True, size=20, align=WD_ALIGN_PARAGRAPH.CENTER, color=NAVY)
    P(doc, g.get('mapel_full', "PENDIDIKAN JASMANI, OLAHRAGA, DAN KESEHATAN (PJOK)"),
      bold=True, size=16, align=WD_ALIGN_PARAGRAPH.CENTER, color=NAVY, space_after=20)
    P(doc, f"KELAS {g['kelas']} (FASE {g['fase']})", bold=True, size=14,
      align=WD_ALIGN_PARAGRAPH.CENTER)
    P(doc, "KURIKULUM MERDEKA", bold=True, size=13, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=30)
    # kotak identitas ringkas
    info = [
        ("Satuan Pendidikan", isi_teks("[ISI DATA: Nama Sekolah]", _cfg_cover)),
        ("Nama Guru", isi_teks(g.get('guru_label', "[ISI DATA: Nama Lengkap Guru PJOK]"), _cfg_cover)),
        ("Mata Pelajaran", g.get('mapel_nama', "Pendidikan Jasmani, Olahraga, dan Kesehatan (PJOK)")),
        ("Kelas / Fase", f"Kelas {g['kelas']} / Fase {g['fase']}"),
        ("Tahun Ajaran", "2026/2027"),
        ("Semester", "Ganjil dan Genap"),
    ]
    t = make_table(doc, ["Unsur", "Keterangan"], info, widths=[5, 11], font_size=11,
                   align_center_cols=[], zebra=True)
    spacer(doc, 30)
    if g.get('dasar_cover'):
        for baris in g['dasar_cover']:
            P(doc, baris, italic=True, size=10,
              align=WD_ALIGN_PARAGRAPH.CENTER)
    else:
        P(doc, "Dokumen ini disusun berdasarkan Capaian Pembelajaran " +
          g.get('mapel_nama', "PJOK"), italic=True, size=10,
          align=WD_ALIGN_PARAGRAPH.CENTER)
        P(doc, "Keputusan Kepala BSKAP Nomor 046/H/KR/2025 dan Permendikdasmen Nomor 13 Tahun 2025.",
          italic=True, size=10, align=WD_ALIGN_PARAGRAPH.CENTER)
    page_break(doc)


def build_identitas(doc, g):
    _cfg_id = g.get('_cfg_sekolah') or {}
    h1(doc, "A. IDENTITAS PERANGKAT PEMBELAJARAN")
    rows = [
        ["1", "Satuan Pendidikan", isi_teks("[ISI DATA: Nama Sekolah / SD Negeri ...]", _cfg_id)],
        ["2", "Alamat Sekolah", isi_teks("[ISI DATA: Alamat Lengkap Sekolah]", _cfg_id)],
        ["3", "Nama Guru / Pengembang", isi_teks("[ISI DATA: Nama Lengkap]", _cfg_id)],
        ["4", "NIP Guru", isi_teks("[ISI DATA: NIP]", _cfg_id)],
        ["5", "Mata Pelajaran", g.get('mapel_nama', "Pendidikan Jasmani, Olahraga, dan Kesehatan (PJOK)")],
        ["6", "Kelas / Fase", f"Kelas {g['kelas']} / Fase {g['fase']}"],
        ["7", "Kurikulum", "Kurikulum Merdeka"],
        ["8", "Tahun Ajaran", "2026/2027"],
        ["9", "Semester", "Ganjil (I) dan Genap (II)"],
        ["10", "Alokasi Waktu", f"{g['jp_per_minggu']} JP/minggu  (~{g['jp_tahun']} JP/tahun, 1 JP = 35 menit)"],
        ["11", "Jumlah Minggu Efektif", f"Ganjil {g['ganjil']} mgg, Genap {g['genap']} mgg (total {g['minggu']} mgg)"],
        ["12", "Jabatan", str(_cfg_id.get('jabatan_guru', '') or '').strip() or "[ISI DATA: Jabatan guru]"],
        ["13", "Pendekatan", "Pembelajaran Mendalam (Deep Learning)"],
    ]
    make_table(doc, ["No", "Unsur", "Keterangan"], rows, widths=[1, 5, 13],
               font_size=10, align_center_cols=[0])


# ===================== B1. Capaian Pembelajaran =====================
def build_cp(doc, g, CP):
    mapel = g.get('mapel_nama', "PJOK")
    h1(doc, f"B1. CAPAIAN PEMBELAJARAN (CP) {g.get('mapel', 'PJOK')}")
    if g.get('cp_sumber'):
        P(doc, f"Fase {g['fase']} (Kelas {g['kelas']}). {g['cp_sumber']} "
               f"{mapel} memiliki {len(CP[g['fase']])} elemen.", italic=True, size=9)
    else:
        P(doc, f"Fase {g['fase']} (Kelas {g['kelas']}). Sumber: Keputusan Kepala BSKAP Nomor 046/H/KR/2025 "
               f"tentang Capaian Pembelajaran pada Pendidikan Anak Usia Dini, Jenjang Pendidikan Dasar, "
               f"dan Menengah. {mapel} memiliki {len(CP[g['fase']])} elemen.", italic=True, size=9)
    spacer(doc, 4)
    rows = []
    for e, teks in CP[g['fase']].items():
        rows.append([e, teks])
    make_table(doc, ["Elemen CP", "Capaian Pembelajaran Akhir Fase"], rows,
               widths=[5, 15], font_size=10)


# ===================== Derivasi TP, ATP, KKTP, PROTA, PROSEM =====================
def make_tp(elemen, skill, fase):
    """Hasilkan Tujuan Pembelajaran (TP) yang menyesuaikan kedalaman fase A/B/C."""
    if elemen == 'Terampil Bergerak':
        if fase == 'A':
            return [
                f"Peserta didik dapat mempraktikkan {skill} dengan koordinasi yang benar, aman, dan percaya diri.",
                f"Peserta didik dapat meniru dan mencoba variasi {skill} dalam permainan sederhana.",
                f"Peserta didik dapat menjelaskan manfaat {skill} bagi kebugaran dan kesehatan tubuh.",
            ]
        if fase == 'B':
            return [
                f"Peserta didik dapat menghaluskan dan mengombinasikan {skill} dalam situasi gerak yang baru secara mandiri.",
                f"Peserta didik dapat menyesuaikan strategi gerak pada {skill} untuk meningkatkan hasil.",
                f"Peserta didik dapat memperagakan konsep gerak dari {skill} dalam rangkaian gerak.",
            ]
        return [
            f"Peserta didik dapat menyesuaikan {skill} di berbagai situasi gerak dengan konsisten.",
            f"Peserta didik dapat mentransfer strategi gerak dari {skill} ke situasi permainan lain.",
            f"Peserta didik dapat menyelidiki konsep gerak pada {skill} untuk meningkatkan keterampilan.",
        ]
    if elemen == 'Belajar melalui Gerak':
        if fase == 'A':
            return [
                "Peserta didik dapat mematuhi peraturan yang disepakati dalam aktivitas jasmani (fair play).",
                "Peserta didik dapat bekerja sama dalam kelompok untuk mencapai tujuan bersama.",
                "Peserta didik dapat menunjukkan sikap sportivitas dan menghargai perbedaan serta teman bermain.",
            ]
        if fase == 'B':
            return [
                "Peserta didik dapat menerapkan strategi gerak sederhana dan memecahkan masalah gerak.",
                "Peserta didik dapat menerapkan peraturan untuk menumbuhkan fair play saat beraktivitas jasmani.",
                "Peserta didik dapat berpartisipasi secara positif dalam kelompok atau tim.",
            ]
        return [
            "Peserta didik dapat menguji efektivitas strategi gerak dalam berbagai situasi permainan.",
            "Peserta didik dapat merancang peraturan alternatif dan modifikasi permainan untuk fair play & inklusif.",
            "Peserta didik dapat menjalankan berbagai peran untuk keberhasilan kelompok/tim.",
        ]
    if elemen == 'Bergaya Hidup Aktif':
        if fase == 'A':
            return [
                "Peserta didik dapat berpartisipasi aktif dan gembira dalam berbagai aktivitas jasmani.",
                "Peserta didik dapat menyebutkan manfaat aktivitas jasmani secara teratur bagi tubuh.",
                "Peserta didik dapat memilih aktivitas jasmani yang menyenangkan dan aman untuk dilakukan.",
            ]
        if fase == 'B':
            return [
                "Peserta didik dapat berpartisipasi aktif dalam aktivitas jasmani dan mengenali hal yang membuatnya menyenangkan.",
                "Peserta didik dapat menjelaskan pengaruh aktivitas jasmani terhadap perasaan dan tubuh.",
                "Peserta didik dapat memilih aktivitas yang aman dan sesuai kemampuannya.",
            ]
        return [
            "Peserta didik dapat menjelaskan pengaruh aktivitas jasmani teratur terhadap kesehatan.",
            "Peserta didik dapat mengenali rekomendasi aktivitas jasmani dan mencegah perilaku sedenter.",
            "Peserta didik dapat merencanakan rutinitas gerak yang sehat dan seimbang.",
        ]
    if elemen == 'Memilih Hidup yang Menyehatkan':
        if fase == 'A':
            return [
                "Peserta didik dapat mengenali pola hidup aktif dan makanan bergizi seimbang.",
                "Peserta didik dapat mempraktikkan kebersihan diri, lingkungan, serta pertolongan pertama yang aman.",
                "Peserta didik dapat mengenali situasi berisiko dan mencari bantuan orang dewasa terpercaya.",
            ]
        if fase == 'B':
            return [
                "Peserta didik dapat mengenali risiko kesehatan akibat gaya hidup dan cara pencegahannya.",
                "Peserta didik dapat mengidentifikasi pola makan sehat dan bergizi seimbang sesuai rekomendasi kesehatan.",
                "Peserta didik dapat mempraktikkan penanganan cedera ringan sesuai prinsip pertolongan pertama.",
            ]
        return [
            "Peserta didik dapat menghubungkan gaya hidup, risiko kesehatan, dan upaya pencegahannya.",
            "Peserta didik dapat menjelaskan pola makan sehat berdasarkan informasi kandungan gizi pada makanan.",
            "Peserta didik dapat mempraktikkan penanganan cedera sedang sesuai prinsip pertolongan pertama.",
        ]
    return [f"Peserta didik dapat memahami {skill}.", f"Peserta didik dapat mempraktikkan {skill}."]


def make_indicators(tp):
    """Hasilkan 1-2 indikator yang dapat diobservasi dari sebuah TP."""
    ind = []
    base = tp.replace("Peserta didik dapat ", "").strip()
    base = base[0].lower() + base[1:] if base else tp
    ind.append(f"Mampu {base} dengan benar dan aman.")
    if "jelaskan" in tp.lower() or "menyebutkan" in tp.lower() or "mengenali" in tp.lower():
        ind.append("Mampu memberi contoh/penjelasan lisan maupun tulisan yang relevan.")
    else:
        ind.append("Mampu melakukannya tanpa bantuan setelah demonstrasi guru.")
    return ind


_KATA_KERJA_UMUM = [
    "memahami", "menganalisis", "menerapkan", "mengevaluasi", "menciptakan",
    "menunjukkan", "melakukan", "menggunakan", "mengidentifikasi", "menyebutkan",
    "menjelaskan", "mendeskripsikan", "membandingkan", "mengelompokkan", "menyajikan",
    "membuat", "memainkan", "memperagakan", "mendemontrasikan", "membaca", "menulis",
    "menyimak", "berbicara", "mempresentasikan", "mengamati", "menanya", "menalar",
    "mengomunikasikan", "bermain", "berlatih", "berolahraga", "menghargai",
    "memelihara", "menjaga", "menghayati", "mengamalkan", "memecahkan",
    "merancang", "menilai", "menyimpulkan", "menafsirkan", "menjelajahi",
    "memanfaatkan", "mengolah", "mengembangkan", "mengkreasikan",
    "mempraktikkan", "mengeksplorasi", "menggerakkan", "menaati", "mengenali",
    "menyesuaikan", "menghaluskan", "mentransfer", "menyelidiki", "menguji",
    "menjalankan", "mencegah", "menghubungkan", "berpartisipasi", "menghitung",
    "mengukur", "memperkirakan", "mengurutkan", "mengumpulkan", "menyortir",
    "mengklasifikasikan",
]


def _kata_kerja_operasional(teks):
    rendah = teks.lower()
    posisi = []
    for k in _KATA_KERJA_UMUM:
        p = rendah.find(k)
        if p >= 0:
            posisi.append((p, k))
    posisi.sort()
    return ", ".join(k for _, k in posisi) if posisi else "—"


def _kompetensi_dari_cp(teks):
    m = re.search(r"(?:mampu|sanggup|dapat)\s+(.+)", teks, re.S)
    if m:
        hasil = m.group(1).strip().rstrip(".")
        return "Mampu " + hasil[:1].lower() + hasil[1:] + "." if hasil else teks
    kalimat = teks.split(".")[0].strip()
    return kalimat + ("." if kalimat else teks)


def build_b2_analisis_cp(doc, g, CP=None):
    h1(doc, "B2. ANALISIS CAPAIAN PEMBELAJARAN (CP) DAN PERUMUSAN TUJUAN PEMBELAJARAN (TP)")
    if g.get('cp_sumber'):
        P(doc, g['cp_sumber'] + " Analisis berikut memetakan setiap elemen CP ke kompetensi yang diharapkan, "
               "materi esensial, kata kerja operasional, dan rekomendasi TP untuk Kelas " + g['kelas'] + ".", italic=True, size=9)
    else:
        P(doc, "Sumber CP: Keputusan Kepala BSKAP Nomor 046/H/KR/2025. Analisis berikut memetakan setiap elemen CP ke "
               "kompetensi yang diharapkan, materi esensial, kata kerja operasional, dan rekomendasi TP untuk Kelas " + g['kelas'] +
               ". Rumusan CP asli tidak diubah; kolom kompetensi/materi/KKO/rekomendasi TP adalah hasil analisis "
               "sebagai dasar penyusunan ATP (B3).", italic=True, size=9)
    spacer(doc, 4)
    cp_fase = (CP or {}).get(g['fase'], {}) if isinstance(CP, dict) else {}
    rows = []
    for elemen, teks_cp in cp_fase.items():
        units_e = [u for u in g['units'] if u['elemen'] == elemen]
        materi = "; ".join(u['nama'] for u in units_e) if units_e else "—"
        rek = "; ".join(f"TP {u['kode']}.1 s.d. {u['kode']}.{len(u['tp'])}" for u in units_e) if units_e else "—"
        rows.append([elemen, teks_cp, _kompetensi_dari_cp(teks_cp), materi,
                     _kata_kerja_operasional(teks_cp), rek])
    if not rows:  # jaga-jaga bila CP tidak tersedia
        for u in g['units']:
            rows.append([u['elemen'], "—", "—", u['nama'], "—",
                         f"TP {u['kode']}.1 s.d. {u['kode']}.{len(u['tp'])}"])
    make_table(doc, ["Elemen", "Capaian Pembelajaran", "Kompetensi yang Diharapkan", "Materi Esensial",
                     "Kata Kerja Operasional", "Rekomendasi Tujuan Pembelajaran"],
               rows, widths=[2.1, 4.8, 3.3, 2.5, 1.9, 2.0], font_size=8.5)


def build_b3_atp(doc, g):
    h1(doc, "B3. ALUR TUJUAN PEMBELAJARAN (ATP) SEMESTER GANJIL & GENAP")
    P(doc, "Urutan tujuan pembelajaran sepanjang satu tahun ajaran (deret penguasaan kompetensi).",
      italic=True, size=9)
    spacer(doc, 4)
    rows = []
    no = 0
    for u in g['units']:
        no += 1
        rows.append([str(no), u['semester'], f"Minggu {u['wk'][0]}–{u['wk'][1]}",
                     u['nama'], u['elemen'], str(len(u['tp'])), str(u['jp'])])
    make_table(doc, ["No", "Semester", "Minggu Ke-", "Unit/Materi", "Elemen", "Jml TP", "JP"],
               rows, widths=[1, 2.5, 2.5, 5.5, 3, 1.5, 1], font_size=9,
               align_center_cols=[0, 1, 2, 5, 6])


def build_b4_kktp(doc, g):
    h1(doc, "B4. KRITERIA KETERCAPAIAN TUJUAN PEMBELAJARAN (KKTP)")
    P(doc, "Setiap TP dilengkapi indikator, Kriteria Ketercapaian Minimum (KKM), dan rubrik penilaian "
           "berbasis deskripsi (skala 1–4).", italic=True, size=9)
    spacer(doc, 4)
    rows = []
    for u in g['units']:
        for i_tp, tp in enumerate(u['tp'], start=1):
            inds = make_indicators(tp)
            rows.append([
                f"TP {u['kode']}.{i_tp}",
                tp,
                "  • " + "\n  • ".join(inds),
                "70",
                "4 = Mandiri & tepat\n3 = Terbimbing\n2 = Mulai berkembang\n1 = Perlu bimbingan",
            ])
    make_table(doc, ["Kode TP", "Tujuan Pembelajaran", "Indikator", "KKM", "Rubrik (Skala 1–4)"],
               rows, widths=[2, 5, 5, 1.2, 3.5], font_size=8.5)


def build_b5_prota(doc, g, judul="B5. PROGRAM TAHUNAN (PROTA)"):
    h1(doc, judul)
    rows = []
    total = 0
    nomor = 0
    jp_semester = {}
    for sem in ["Ganjil", "Genap"]:
        units_sem = [u for u in g['units'] if u['semester'] == sem]
        jp_sem = sum(u['jp'] for u in units_sem)
        jp_semester[sem] = jp_sem
        total += jp_sem
        for u in units_sem:
            nomor += 1
            rows.append([str(nomor), sem, u['elemen'], u['nama'],
                         f"TP {u['kode']}.1 s.d. {u['kode']}.{len(u['tp'])}",
                         str(u['jp']), "Pembelajaran, LKPD, Asesmen"])
    make_table(doc, ["No", "Semester", "Elemen", "Materi Pokok", "Tujuan Pembelajaran", "Alokasi (JP)", "Keterangan"],
               rows, widths=[0.8, 1.8, 2.8, 4.2, 2.4, 1.3, 3.2], font_size=9,
               align_center_cols=[0, 1, 5])
    spacer(doc, 6)
    P(doc, "Rekapitulasi Alokasi Waktu:", bold=True, size=11, space_after=2)
    P(doc, f"Jumlah JP Semester Ganjil: {jp_semester['Ganjil']} JP", size=11, space_after=2)
    P(doc, f"Jumlah JP Semester Genap: {jp_semester['Genap']} JP", size=11, space_after=2)
    P(doc, f"Total JP Satu Tahun: {total} JP", bold=True, size=11, space_after=2)


def build_b6_prosem(doc, g, judul="B6. PROGRAM SEMESTER (PROSEM)"):
    h1(doc, judul)
    bulan_map = {
        'Ganjil': ['Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember'],
        'Genap': ['Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni'],
    }
    for sem in ["Ganjil", "Genap"]:
        h2(doc, f"Semester {sem}")
        rows = []
        units_sem = [x for x in g['units'] if x['semester'] == sem]
        for i, u in enumerate(units_sem, start=1):
            bulan = bulan_map[sem][min(5, (u['wk'][0] - 1) // 3)]
            ket = ("MPLS & asesmen diagnostik di awal semester" if (sem == "Ganjil" and i == 1)
                   else "Pembelajaran, LKPD, Asesmen")
            rows.append([str(i), f"TP {u['kode']}.1 s.d. {u['kode']}.{len(u['tp'])}", u['nama'],
                         bulan, f"Minggu {u['wk'][0]}–{u['wk'][1]}", str(u['jp']), ket])
        make_table(doc, ["No", "Tujuan Pembelajaran", "Materi Pokok", "Bulan", "Minggu Ke-", "JP", "Keterangan"],
                   rows, widths=[0.8, 2.5, 4.0, 1.9, 2.2, 1.1, 3.4], font_size=9,
                   align_center_cols=[0, 3, 4, 5])


def build_b7_pemetaan(doc, g):
    h1(doc, "B7. PEMETAAN MATERI & ALOKASI WAKTU (KALENDER PENDIDIKAN)")
    P(doc, "Minggu efektif disesuaikan dengan kalender pendidikan satuan pendidikan Tapel 2026/2027. "
           "[ISI DATA] bila terdapat libur/kegiatan sekolah tertentu.", italic=True, size=9)
    spacer(doc, 4)
    bulan_map = {
        'Ganjil': ['Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember'],
        'Genap': ['Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni'],
    }
    rows = []
    for sem in ["Ganjil", "Genap"]:
        units_sem = [u for u in g['units'] if u['semester'] == sem]
        n = len(units_sem)
        per = max(1, n // 6)
        idx = 0
        for bi, bln in enumerate(bulan_map[sem]):
            # tentukan unit yang jatuh di bulan ini (distribusi merata)
            seg = units_sem[bi * per:(bi + 1) * per] if per else []
            nama = ", ".join(x['nama'] for x in seg) if seg else "–"
            jp = sum(x['jp'] for x in seg)
            cat = ""
            if bi == 0:
                cat = "Minggu Perkenalan (MPLS) & diagnostik"
            elif bln in ('Desember', 'Juni'):
                cat = "Asesmen Sumatif Akhir Semester"
            elif bln in ('September', 'Maret'):
                cat = "Asesmen Tengah Semester"
            rows.append([sem if bi == 0 else "", bln, nama or "–", str(jp), cat])
    make_table(doc, ["Semester", "Bulan", "Unit/Materi", "JP", "Keterangan"],
               rows, widths=[2.5, 3, 6, 1.5, 4], font_size=8.5)


# ===================== B8. Modul Ajar (lengkap per unit) =====================
_KARAKTERISTIK_FASE = {
    "A": ("Peserta didik senang bergerak dan bermain, belajar melalui pengalaman konkret dan gambar, "
          "memiliki rentang perhatian yang pendek, serta membutuhkan arahan dan tempo kegiatan yang jelas. "
          "Kegiatan yang singkat, berulang, dan menyenangkan paling sesuai."),
    "B": ("Peserta didik mulai berpikir lebih abstrak secara bertahap, tetapi tetap membutuhkan benda konkret, "
          "contoh, dan kerja berpasangan/kelompok. Mereka senang bercerita, berdialog, dan memecahkan masalah "
          "sederhana dari kehidupan sehari-hari."),
    "C": ("Peserta didik mulai berpikir kritis dan terhubung dengan isu nyata di sekitarnya, senang berdiskusi, "
          "berkolaborasi, dan menghasilkan karya. Mereka siap menghadapi tugas yang menantang dengan pendampingan "
          "guru yang semakin berkurang."),
}


def _pertanyaan_pemantik(u):
    for langkah in u.get('kegiatan', {}).get('pendahuluan', []):
        if "?" in langkah:
            return langkah
    return 'Apa hubungan materi “' + u['nama'] + '” dengan kehidupanmu sehari-hari?'


def build_b8_modul(doc, g, CP=None):
    h1(doc, "B8. MODUL AJAR LENGKAP PER UNIT PEMBELAJARAN")
    cp_fase = (CP or {}).get(g['fase'], {}) if isinstance(CP, dict) else {}
    units = g['units']
    # Dasar dan ketentuan penyusunan modul (sekali untuk seluruh unit)
    P(doc, "Dasar dan Ketentuan Penyusunan Modul:", bold=True, size=11, space_after=2)
    bullet(doc, "Modul disusun berdasarkan kurikulum yang berlaku dan Capaian Pembelajaran (CP) resmi "
                "pada B1 — CP tidak diubah atau dikarang; ATP pada B3 dan TP pada B4 diturunkan darinya.")
    bullet(doc, "Tujuan pembelajaran dirumuskan jelas dan terukur (kata kerja operasional teramati) dan "
                "menjadi acuan materi, kegiatan, asesmen, serta KKTP.")
    bullet(doc, "Materi dan kegiatan disesuaikan dengan tingkat perkembangan peserta didik sekolah dasar; "
                "Pembelajaran Mendalam diterapkan: memahami (berkesadaran), mengaplikasikan (bermakna), "
                "dan merefleksikan (menggembirakan).")
    bullet(doc, "Pembelajaran aktif, bermakna, menyenangkan, dan berpusat pada peserta didik; seluruh "
                "kegiatan selaras dengan tujuan pembelajaran dan dapat dilaksanakan dengan sarana yang tersedia.")
    bullet(doc, "Data sekolah/buku yang belum tersedia ditulis [ISI DATA] untuk diisi guru; modul berfungsi "
                "sebagai panduan pelaksanaan pembelajaran, bukan sekadar dokumen administratif.")
    spacer(doc, 4)
    for idx_u, u in enumerate(units):
        h2(doc, f"MODUL {u['kode']} — {u['nama']} (Semester {u['semester']})")
        # identitas modul (sesuai master prompt: satuan, jenjang, kelas/fase,
        # mapel, materi/topik, semester, tahun ajaran, alokasi, kurikulum)
        _cfg_mod = g.get('_cfg_sekolah') or {}
        meta = [
            ["Satuan Pendidikan", _cfg_mod.get('nama_sekolah') or "[ISI DATA]", "Jenjang", g.get('jenjang', "SD")],
            ["Mata Pelajaran", g.get('mapel', "PJOK"), "Kelas / Fase", f"Kelas {g['kelas']} / Fase {g['fase']}"],
            ["Materi / Topik", f"{u['kode']} — {u['nama']}", "Semester", u['semester']],
            ["Tahun Ajaran", "2026/2027", "Alokasi Waktu", f"{u['jp']} JP ({u['pert']})"],
            ["Kurikulum", "Kurikulum Merdeka", "Elemen CP", u['elemen']],
            ["Minggu Ke-", f"{u['wk'][0]}–{u['wk'][1]}", "Nama Guru", _cfg_mod.get('nama_guru') or "[ISI DATA]"],
        ]
        make_table(doc, ["", "", "", ""], meta, widths=[3, 5, 3, 5], font_size=9, zebra=True)
        spacer(doc, 3)
        P(doc, "Informasi Umum:", bold=True, size=11, space_after=2)
        # kompetensi awal
        P(doc, "Kompetensi Awal Peserta Didik:", bold=True, size=10, space_after=2)
        if idx_u > 0:
            prev = units[idx_u - 1]
            P(doc, f"Peserta didik telah mempelajari unit sebelumnya, “{prev['nama']}”, sehingga memiliki bekal "
                   "pengetahuan dan pengalaman yang relevan untuk unit ini. Guru mengeceknya kembali melalui "
                   "pertanyaan pemantik dan asesmen diagnostik singkat.", size=10)
        else:
            P(doc, "Kompetensi awal dikumpulkan melalui asesmen diagnostik pada awal pembelajaran (lihat B11) dan "
                   "pertanyaan pemantik, terutama pengenalan dasar elemen " + u['elemen'] +
                   " dari pengalaman sehari-hari peserta didik.", size=10)
        bullet(doc, f"Mengenali hal-hal sederhana terkait {u['elemen']} dalam kehidupan sehari-hari.")
        bullet(doc, "Mengikuti arahan dan contoh guru dalam aktivitas awal unit ini.")
        spacer(doc, 2)
        # karakteristik peserta didik
        P(doc, "Karakteristik Peserta Didik:", bold=True, size=10, space_after=2)
        P(doc, _KARAKTERISTIK_FASE.get(g['fase'],
            "Sesuaikan aktivitas dengan perkembangan peserta didik sekolah dasar."), size=10)
        P(doc, "Guru menyesuaikan pelaksanaan dengan hasil asesmen diagnostik dan profil belajar kelasnya "
               "(dicatat pada jurnal B14).", size=9, italic=True)
        spacer(doc, 2)
        # profil & pendekatan (tetap)
        P(doc, "Profil Pelajar Pancasila yang diharapkan: " + ", ".join(g['profil']), size=9, italic=True)
        P(doc, "Pendekatan: Pembelajaran Mendalam (Mindful, Meaningful, Joyful) — bermain, "
               "kontekstual, aktif, dan menyenangkan.", size=9, italic=True)
        spacer(doc, 2)
        # target peserta didik
        P(doc, "Target Peserta Didik:", bold=True, size=10, space_after=2)
        P(doc, f"Seluruh peserta didik Kelas {g['kelas']} (Fase {g['fase']}), termasuk peserta didik yang "
               "memerlukan bimbingan tambahan maupun tantangan lanjutan melalui diferensiasi pada modul ini.", size=10)
        spacer(doc, 2)
        # model & metode
        P(doc, "Model dan Metode Pembelajaran:", bold=True, size=10, space_after=2)
        P(doc, "Model: Pembelajaran Mendalam (Deep Learning) berbasis pengalaman nyata — peserta didik mengalami, "
               "menerapkan, dan merefleksikan, dengan guru sebagai fasilitator.", size=10)
        P(doc, f"Metode yang digunakan pada unit ini antara lain demonstrasi, permainan/aktivitas terstruktur, "
               f"diskusi, tanya jawab pemantik, unjuk kerja, dan penugasan LKPD, disesuaikan dengan elemen {u['elemen']}.", size=10)
        spacer(doc, 2)
        P(doc, "Komponen Inti:", bold=True, size=11, space_after=2)
        # CP elemen unit ini
        P(doc, f"Capaian Pembelajaran Elemen {u['elemen']}:", bold=True, size=10, space_after=2)
        P(doc, cp_fase.get(u['elemen'], "Rumusan CP elemen ini tercantum pada B1."), size=10)
        spacer(doc, 2)
        # TP
        P(doc, "Tujuan Pembelajaran:", bold=True, size=10, space_after=2)
        for tp in u['tp']:
            bullet(doc, tp)
        P(doc, "Indikator ketercapaian untuk setiap tujuan pembelajaran tercantum pada B4 (KKTP) "
               "dan kisi-kisi asesmen modul di bawah.", italic=True, size=9)
        spacer(doc, 2)
        # ATP yang relevan
        P(doc, "Alur Tujuan Pembelajaran (ATP) yang Relevan:", bold=True, size=10, space_after=2)
        alur = (f"Unit {u['kode']} ({u['semester']}, Minggu {u['wk'][0]}–{u['wk'][1]}) memuat "
                f"TP {u['kode']}.1 s.d. {u['kode']}.{len(u['tp'])} dalam urutan B3.")
        if idx_u > 0:
            alur += f" Berurutan setelah unit {units[idx_u - 1]['kode']} ({units[idx_u - 1]['nama']})."
        if idx_u < len(units) - 1:
            alur += f" Dilanjutkan unit {units[idx_u + 1]['kode']} ({units[idx_u + 1]['nama']})."
        P(doc, alur, size=10)
        spacer(doc, 2)
        # pemahaman bermakna
        P(doc, "Pemahaman Bermakna:", bold=True, size=10, space_after=2)
        P(doc, f"Peserta didik memahami bahwa materi “{u['nama']}” bermanfaat nyata dalam kehidupan sehari-hari "
               f"melalui elemen {u['elemen']} — bukan sekadar menghafal, melainkan mampu menghubungkan, "
               "menerapkan, dan menceritakan kembali maknanya.", size=10)
        spacer(doc, 2)
        # pertanyaan pemantik
        P(doc, "Pertanyaan Pemantik:", bold=True, size=10, space_after=2)
        P(doc, _pertanyaan_pemantik(u), size=10)
        spacer(doc, 2)
        # persiapan pembelajaran
        P(doc, "Persiapan Pembelajaran:", bold=True, size=10, space_after=2)
        bullet(doc, "Menyiapkan media, alat, bahan, dan sumber belajar sesuai daftar pada bagian Media di bawah.")
        bullet(doc, f"Menyiapkan LKPD unit {u['kode']} ({u['nama']}) dan instrumen observasi/asesmen formatif.")
        bullet(doc, "Menata ruang/lapangan belajar yang aman, bersih, dan mendukung kerja berpasangan/kelompok.")
        bullet(doc, "Menyiapkan pertanyaan pemantik dan penguatan konsep yang akan disampaikan dalam diskusi kelas.")
        spacer(doc, 2)
        # materi pembelajaran
        P(doc, "Materi Pembelajaran:", bold=True, size=10, space_after=2)
        bullet(doc, f"Materi pokok: {u['nama']} — elemen {u['elemen']} (Semester {u['semester']}, {u['jp']} JP).")
        bullet(doc, "Uraian materi secara lengkap mengacu pada Bahan Ajar dan Media pada B9 serta buku ajar yang "
                    "dipakai sekolah [ISI DATA: judul buku ajar/bahan ajar yang dipakai sekolah].")
        bullet(doc, "Konsep kunci dibahas melalui aktivitas inti unit ini, dirangkum bersama dalam diskusi kelas, "
                    "dan dicatat peserta didik pada LKPD.")
        spacer(doc, 2)
        # media, sarana & prasarana
        P(doc, "Media, Alat, Sumber Belajar, Sarana, dan Prasarana:", bold=True, size=10, space_after=2)
        for m in u['media']:
            bullet(doc, m)
        bullet(doc, "Ruang kelas/lapangan dan lingkungan sekolah yang aman dan bersih [sesuaikan dengan kondisi satuan pendidikan].")
        bullet(doc, "Buku ajar/bahan ajar dan LKPD unit ini [ISI DATA: judul yang dipakai sekolah].")
        spacer(doc, 3)
        # Langkah pembelajaran (tabel pendahuluan, inti, penutup)
        P(doc, "Langkah Pembelajaran:", bold=True, size=10, space_after=2)
        P(doc, "Kegiatan dirancang dengan pengalaman belajar mendalam: memahami (berkesadaran/mindful), "
               "mengaplikasikan (bermakna/meaningful), dan merefleksikan (menggembirakan/joyful). "
               "Alokasi waktu pendahuluan dan penutup indikatif 15 menit; kegiatan inti menyesuaikan JP unit.", size=9, italic=True)
        menit_inti = max(u['jp'] * 35 - 30, 35)
        langkah = [
            ["a. Pendahuluan\n(±15 menit)",
             [f"{i}. {k}" for i, k in enumerate(u['kegiatan']['pendahuluan'], start=1)],
             "Memahami — berkesadaran (Mindful): peserta didik siap belajar dan mengaitkan pengalaman awal."],
            ["b. Kegiatan Inti\n(±" + str(menit_inti) + " menit)",
             [f"{i}. {k}" for i, k in enumerate(u['kegiatan']['inti'], start=1)],
             "Mengaplikasikan — bermakna (Meaningful): peserta didik mengalami, mencoba, dan menerapkan konsep dalam aktivitas nyata."],
            ["c. Penutup\n(±15 menit)",
             [f"{i}. {k}" for i, k in enumerate(u['kegiatan']['penutup'], start=1)],
             "Merefleksikan — menggembirakan (Joyful): peserta didik menyimpulkan, merefleksikan, dan menutup dengan semangat."],
        ]
        make_table(doc, ["Tahap & Alokasi Waktu", "Kegiatan Pembelajaran", "Pengalaman Belajar Mendalam"],
                   langkah, widths=[3.5, 9, 4], font_size=9)
        spacer(doc, 3)
        P(doc, "Asesmen Pembelajaran:", bold=True, size=11, space_after=2)
        # Asesmen modul (diagnostik, formatif, sumatif + kisi-kisi + pedoman)
        P(doc, "Asesmen Modul:", bold=True, size=10, space_after=2)
        P(doc, "• Diagnostik: di awal unit, guru mengecek kompetensi awal melalui pertanyaan pemantik dan observasi singkat "
               "(instrumen diagnostik pada B11.1); hasilnya menjadi dasar penyesuaian diferensiasi pembelajaran.", size=9)
        P(doc, "• Formatif (dilaksanakan selama/akhir unit):", size=9, space_after=1)
        P(doc, "• Sikap: " + u['asesmen']['sikap'], size=9)
        P(doc, "• Keterampilan: " + u['asesmen']['keterampilan'], size=9)
        P(doc, "• Pengetahuan: " + u['asesmen']['pengetahuan'], size=9)
        P(doc, "• Sumatif: soal akhir semester beserta kunci jawaban dan pedoman penskoran tercantum pada B11.3; "
               "rubrik penilaian pada B12.", size=9)
        spacer(doc, 2)
        P(doc, "Kisi-Kisi Asesmen Modul:", bold=True, size=10, space_after=2)
        kisi = []
        for i_tp, tp in enumerate(u['tp'], start=1):
            kisi.append([f"TP{u['kode']}.{i_tp}", tp, "Observasi, tes lisan/tertulis, unjuk kerja", "B11 & B12"])
        make_table(doc, ["Kode TP", "Indikator Ketercapaian (TP)", "Teknik Penilaian", "Instrumen / Rujukan"],
                   kisi, widths=[2, 7, 4, 3], font_size=9)
        spacer(doc, 2)
        if g.get('kokurikuler'):
            P(doc, "Pedoman Pengolahan: hasil asesmen dilaporkan secara deskriptif dengan skala BB–MB–BSH–SB "
                   "sesuai rubrik B12 dan tidak dikonversi ke KKM intrakurikuler.", size=9)
        else:
            P(doc, "Pedoman Pengolahan Nilai: nilai akhir = (skor perolehan ÷ skor maksimal) × 100. "
                   "Ketuntasan belajar mengacu pada KKM satuan pendidikan dan kriteria pada KKTP (B4); "
                   "capaian dilaporkan juga dalam skala 1–4 sesuai rubrik B12.", size=9)
        spacer(doc, 2)
        # diferensiasi
        P(doc, "Diferensiasi Pembelajaran:", bold=True, size=10, space_after=2)
        bullet(doc, "Berdasarkan kesiapan — bimbingan: pendampingan guru/teman tutor, LKPD bertahap dengan contoh dan gambar, serta capaian indikator awal.")
        bullet(doc, "Berdasarkan kesiapan — sedang: LKPD standar unit ini dengan dukungan seperlunya dan diskusi berpasangan.")
        bullet(doc, "Berdasarkan kesiapan — tantangan: variasi aktivitas yang lebih terbuka, peran pemimpin kelompok, dan produk/refleksi lanjutan.")
        bullet(doc, "Berdasarkan minat: peserta didik memilih bentuk produk (gerak, gambar, tulisan, atau proyek mini) sesuai minatnya.")
        bullet(doc, "Berdasarkan profil belajar: setiap pertemuan memadukan aktivitas gerak, visual, lisan, dan tulisan sehingga semua gaya belajar terlayani.")
        spacer(doc, 2)
        P(doc, "Tindak Lanjut:", bold=True, size=11, space_after=2)
        # remedial, pengayaan, dan pendampingan tindak lanjut asesmen
        P(doc, "Remedial, Pengayaan, dan Pendampingan:", bold=True, size=10, space_after=2)
        bullet(doc, "Remedial: peserta didik yang belum tuntas mengulang aktivitas inti dengan pendampingan bertahap (contoh, gambar, tutor sebaya), kemudian mengikuti asesmen formatif ulang. Program rinci pada B13.")
        bullet(doc, "Pengayaan: peserta didik yang sudah tuntas mendapat tantangan/proyek mini aplikasi konsep dan kesempatan menjadi tutor sebaya. Program rinci pada B13.")
        bullet(doc, "Pendampingan: peserta didik yang memerlukan dukungan khusus didampingi guru dan/atau tutor sebaya sesuai hasil asesmen diagnostik; perkembangan pendampingan dicatat guru pada B14/B15; orang tua/wali dilibatkan bila diperlukan.")
        spacer(doc, 2)
        # refleksi peserta didik
        P(doc, "Refleksi Peserta Didik:", bold=True, size=10, space_after=2)
        bullet(doc, f"Hal apa yang paling kamu pahami hari ini tentang {u['nama'].lower()}?")
        bullet(doc, "Apa yang masih sulit dan ingin kamu tanyakan kepada guru/temanmu?")
        bullet(doc, "Bagaimana perasaanmu mengikuti pembelajaran hari ini?")
        spacer(doc, 2)
        # refleksi guru
        P(doc, "Refleksi Guru:", bold=True, size=10, space_after=2)
        numbered(doc, "Hal apa yang berjalan baik pada unit ini dan bukti apa yang mendukungnya?", 1)
        numbered(doc, "Kesulitan apa yang dialami peserta didik dan bagaimana cara guru mengatasinya?", 2)
        numbered(doc, "Penyesuaian apa pada diferensiasi dan asesmen untuk pertemuan/unit berikutnya?", 3)
        numbered(doc, "Apa tindak lanjut remedial/pengayaan yang direncanakan berdasarkan hasil asesmen unit ini?", 4)
        spacer(doc, 2)
        P(doc, "Lampiran:", bold=True, size=11, space_after=2)
        # lampiran modul
        P(doc, "Lampiran Modul:", bold=True, size=10, space_after=2)
        bullet(doc, "Bahan ajar unit ini tercantum pada B9; LKPD siap pakai pada B10.")
        bullet(doc, "Media pembelajaran unit ini: daftar media, alat, dan sumber belajar pada bagian Media di atas, dilengkapi B9.")
        bullet(doc, "Instrumen evaluasi (asesmen diagnostik, formatif, dan sumatif), soal, dan kunci jawaban pada B11; rubrik penilaian pada B12.")
        bullet(doc, "Glosarium dan daftar pustaka/referensi pada B16.")
        spacer(doc, 6)
        page_break(doc)

# ===================== B9. Bahan Ajar per Unit =====================
def build_b9_bahan(doc, g, judul="B9. BAHAN AJAR DAN MEDIA PEMBELAJARAN"):
    """Bahan ajar per unit: tujuan, uraian materi sederhana, poin penting & contoh
    kontekstual, ilustrasi/visual, rangkuman, dan latihan pemahaman singkat.
    Isi disusun dari data unit (nama, elemen, TP, media, kegiatan, LKPD) agar
    sesuai materi dan tujuan pembelajaran."""
    h1(doc, judul)
    P(doc, "Bahan ajar berikut disusun per unit pembelajaran agar peserta didik dapat memahami materi "
           "dengan bahasa sederhana sebelum dan selama pembelajaran. Guru dapat memperkaya uraian "
           "dengan contoh, gambar, dan media dari buku ajar yang dipakai sekolah.", italic=True, size=9)
    spacer(doc, 3)
    for idx_u, u in enumerate(g['units']):
        h2(doc, f"Bahan Ajar {u['kode']} — {u['nama']}")
        P(doc, f"{g.get('mapel', 'Mata pelajaran')} Kelas {g['kelas']} (Fase {g['fase']}) • Semester {u['semester']} • "
               f"Alokasi {u['jp']} JP ({u['pert']}) • Elemen {u['elemen']}", italic=True, size=9)
        P(doc, "Tujuan Pembelajaran:", bold=True, size=10, space_after=2)
        for tp in u['tp']:
            bullet(doc, tp)
        spacer(doc, 2)
        P(doc, "Uraian Materi:", bold=True, size=10, space_after=2)
        P(doc, f"Materi \u201c{u['nama']}\u201d merupakan bagian dari elemen {u['elemen']} pada fase {g['fase']}. "
               f"Materi ini dipelajari pada semester {u['semester']} dengan alokasi {u['jp']} JP ({u['pert']}). "
               "Melalui materi ini peserta didik diarahkan mencapai capaian pembelajaran pada B1 "
               "melalui tujuan pembelajaran di atas, dengan bahasa yang sederhana dan contoh yang dekat "
               "dengan kehidupan sehari-hari.", size=10)
        skill = str(u.get('skill', '') or '').strip()
        if skill:
            P(doc, f"Secara sederhana, materi ini membahas {skill}. Pemahaman dibangun bertahap: "
                   "peserta didik mengamati contoh, mencoba langsung, lalu menyimpulkan bersama guru.", size=10)
        P(doc, "Poin-Poin Penting dan Contoh Kontekstual:", bold=True, size=10, space_after=2)
        bullet(doc, f"Pengertian dan contoh {u['nama']} dalam kehidupan sehari-hari (elemen {u['elemen']}).")
        bullet(doc, "Alat, media, dan contoh yang digunakan dalam pembelajaran: " + ", ".join(u['media']) + ".")
        bullet(doc, "Konsep kunci dirangkum bersama di akhir pembelajaran dan dicatat peserta didik pada LKPD (B10).")
        spacer(doc, 2)
        P(doc, "Ilustrasi / Gambaran Visual:", bold=True, size=10, space_after=2)
        P(doc, "Guru menunjukkan ilustrasi, gambar, kartu, atau media nyata yang relevan "
               f"({', '.join(u['media'])}) agar konsep mudah dipahami peserta didik. "
               "[ISI DATA: tambahkan ilustrasi/gambar dari buku ajar atau buatan guru yang dipakai sekolah].", size=10)
        spacer(doc, 2)
        P(doc, "Rangkuman Materi:", bold=True, size=10, space_after=2)
        P(doc, f"Rangkuman: melalui materi \u201c{u['nama']}\u201d, peserta didik mempelajari {len(u['tp'])} tujuan pembelajaran "
               f"pada elemen {u['elemen']}. Poin utama dibahas kembali dalam diskusi kelas dan menjadi bekal untuk "
               "unit berikutnya.", size=10)
        spacer(doc, 2)
        P(doc, "Latihan Pemahaman Singkat:", bold=True, size=10, space_after=2)
        for t in u['lkpd']['tugas'][:2]:
            bullet(doc, t)
        bullet(doc, "Diskusikan jawabanmu dengan pasangan/kelompokmu, lalu sampaikan hasilnya kepada guru.")
        if idx_u < len(g['units']) - 1:
            spacer(doc, 6)
            page_break(doc)


# ===================== B10. LKPD per unit =====================
def _bersihkan_pemantik(item):
    """Item pendahuluan -> pertanyaan pemantik bersih untuk LKPD."""
    t = str(item or "").strip()
    t = re.sub(r"^Tanya jawab[^:]*:\s*", "", t)
    t = re.sub(r"\s*\((Mindful|Meaningful|Joyful)\)\.?\s*$", "", t)
    return t.strip()


def _pertanyaan_pemantik(u):
    """Pertanyaan pemantik dari kegiatan pendahuluan unit (tanya jawab);
    cadangan generik dari nama materi bila tidak ada butir tanya jawab."""
    k = u.get('kegiatan', {}) or {}
    hasil = []
    for item in k.get('pendahuluan', []) or []:
        if "tanya jawab" in str(item).lower():
            bersih = _bersihkan_pemantik(item)
            if bersih:
                hasil.append(bersih)
    if not hasil:
        hasil = [
            f"Apa yang sudah kamu ketahui tentang {u['nama']}?",
            "Di mana kamu pernah melihat atau mengalami materi ini dalam kehidupan sehari-hari di rumah atau di sekolah?",
        ]
    return hasil[:3]


def _baris_pengamatan(u):
    """Normalisasi lembar pengamatan menjadi baris [No, Aspek, Keterangan].

    Data sumber tidak seragam: sebagian perangkat memakai tupel
    (aspek, kriteria), sebagian sudah [nomor, aspek, deskripsi]."""
    rows = []
    mentah = (u.get('lkpd', {}) or {}).get('pengamatan', []) or []
    for i, x in enumerate(mentah, start=1):
        if isinstance(x, (list, tuple)):
            if len(x) >= 3:
                rows.append([str(x[0]).strip() or str(i), str(x[1]), str(x[2])])
            elif len(x) == 2:
                rows.append([str(i), f"{x[0]}: {x[1]}", ""])
            elif len(x) == 1:
                rows.append([str(i), str(x[0]), ""])
        else:
            rows.append([str(i), str(x), ""])
    return rows or [["1", "[ISI DATA: aspek yang diamati]", ""]]


def _teks_materi_unit(g, u):
    """Materi singkat LKPD: uraian, poin penting, dan catatan ilustrasi
    disusun dari data unit yang sama dengan bahan ajar B9."""
    skill = str(u.get('skill', '') or '').strip()
    media_teks = ", ".join(u.get('media') or []) or "[ISI DATA: media/alat yang dipakai]"
    para = [f"Materi \u201c{u['nama']}\u201d merupakan bagian dari elemen {u['elemen']} pada fase {g['fase']}. "
            f"Materi ini dipelajari pada semester {u['semester']} dengan alokasi {u['jp']} JP ({u['pert']}). "
            "Melalui materi ini peserta didik diarahkan mencapai capaian pembelajaran pada B1 "
            "melalui tujuan pembelajaran di atas, dengan bahasa yang sederhana dan contoh yang dekat "
            "dengan kehidupan sehari-hari."]
    if skill:
        para.append(f"Secara sederhana, materi ini membahas {skill}. Pemahaman dibangun bertahap: "
                    "peserta didik mengamati contoh, mencoba langsung, lalu menyimpulkan bersama guru.")
    poin = [f"Pengertian dan contoh {u['nama']} dalam kehidupan sehari-hari (elemen {u['elemen']}).",
            "Alat, media, dan contoh yang digunakan dalam pembelajaran: " + media_teks + ".",
            "Konsep kunci dirangkum bersama di akhir pembelajaran dan dicatat peserta didik pada LKPD."]
    ilustrasi = ("Guru menunjukkan ilustrasi, gambar, kartu, atau media nyata yang relevan "
                 f"({media_teks}) agar konsep mudah dipahami peserta didik. "
                 "[ISI DATA: tambahkan ilustrasi/gambar dari buku ajar atau buatan guru yang dipakai sekolah].")
    return para, poin, ilustrasi


def build_b10_lkpd(doc, g, judul="B10. LEMBAR KERJA PESERTA DIDIK (LKPD) PER UNIT"):
    """LKPD per unit berbasis Pembelajaran Mendalam (Deep Learning):
    sampul/judul, identitas lengkap, petunjuk, tujuan, materi singkat +
    ilustrasi, pertanyaan pemantik, kegiatan Memahami (Mindful) --
    Mengaplikasikan (Meaningful) -- Merefleksikan (Joyful) dengan
    aktivitas individu/kelompok, permasalahan kontekstual, latihan
    bertingkat dan tantangan HOTS, kolom jawaban, lembar pengamatan,
    refleksi + kesimpulan, serta lampiran penilaian/rubrik/kunci
    untuk guru. Identitas peserta didik dan tanggal sengaja dikosongkan
    untuk diisi saat dibagikan; materi tidak keluar dari TP unit."""
    cfg = g.get('_cfg_sekolah') or {}
    h1(doc, judul)
    P(doc, "LKPD berikut disusun per unit berdasarkan Capaian Pembelajaran dan Tujuan Pembelajaran "
           "dengan pengalaman belajar Pembelajaran Mendalam: Memahami (berkesadaran), Mengaplikasikan "
           "(bermakna), dan Merefleksikan (menggembirakan). Bagian F di akhir setiap LKPD berisi "
           "penilaian, rubrik, dan pedoman jawaban untuk guru dan tidak ikut dibagikan kepada "
           "peserta didik.", italic=True, size=9)
    spacer(doc, 3)
    nama_sekolah = str(cfg.get('nama_sekolah', '') or '').strip() or "[ISI DATA: nama satuan pendidikan]"
    nama_guru_cfg = str(cfg.get('nama_guru', '') or '').strip() or "[ISI DATA: nama guru]"
    for u in g['units']:
        h2(doc, f"LKPD {u['kode']} — {u['nama']}")
        # sampul/judul LKPD
        P(doc, "LEMBAR KERJA PESERTA DIDIK (LKPD)", bold=True, size=15,
          align=WD_ALIGN_PARAGRAPH.CENTER, color=NAVY, space_after=2)
        P(doc, f"{g.get('mapel', 'Mata pelajaran')} — {u['nama']}", bold=True, size=12,
          align=WD_ALIGN_PARAGRAPH.CENTER, color=NAVY, space_after=2)
        P(doc, f"Kelas {g['kelas']} (Fase {g['fase']}) • Semester {u['semester']} • Alokasi {u['jp']} JP ({u['pert']})",
          italic=True, size=10, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=4)
        # identitas LKPD lengkap (diisi peserta didik/guru saat dibagikan)
        ident = [
            ["1", "Satuan Pendidikan", nama_sekolah],
            ["2", "Jenjang Pendidikan", "Sekolah Dasar (SD)"],
            ["3", "Kelas / Fase", f"Kelas {g['kelas']} / Fase {g['fase']}"],
            ["4", "Semester", str(u['semester'])],
            ["5", "Mata Pelajaran", g.get('mapel', "PJOK")],
            ["6", "Materi Pembelajaran", f"{u['nama']} (elemen {u['elemen']})"],
            ["7", "Alokasi Waktu", f"{u['jp']} JP ({u['pert']})"],
            ["8", "Nama Guru", nama_guru_cfg],
            ["9", "Nama Peserta Didik", "[ISI DATA: nama peserta didik]"],
            ["10", "Hari / Tanggal", "[ISI DATA: hari/tanggal pelaksanaan]"],
        ]
        make_table(doc, ["No", "Komponen", "Keterangan"], ident,
                   widths=[1, 5, 10], font_size=10, align_center_cols=[0])
        if g.get('profil'):
            P(doc, "Profil Pelajar Pancasila yang dikembangkan: " + ", ".join(g['profil']),
              italic=True, size=9, space_after=2)
        spacer(doc, 3)
        # petunjuk penggunaan
        P(doc, "Petunjuk Penggunaan LKPD:", bold=True, size=10, space_after=2)
        petunjuk_unit = str((u.get('lkpd', {}) or {}).get('petunjuk', '') or '').strip()
        if petunjuk_unit:
            bullet(doc, petunjuk_unit)
        bullet(doc, "Kerjakan setiap bagian secara individu atau berkelompok sesuai instruksi pada bagian tersebut.")
        bullet(doc, "Siapkan alat tulis dan media yang disebutkan. Baca setiap instruksi dengan saksama sebelum mulai bekerja.")
        bullet(doc, "Bila menemui kesulitan, tanyakan kepada guru atau diskusikan dengan teman sekelompokmu.")
        bullet(doc, "Kumpulkan LKPD kepada guru sesuai batas waktu yang disampaikan.")
        spacer(doc, 2)
        # tujuan pembelajaran
        P(doc, "Tujuan Pembelajaran:", bold=True, size=10, space_after=2)
        for tp in u['tp']:
            bullet(doc, tp)
        spacer(doc, 2)
        # materi singkat + ilustrasi
        P(doc, "Materi Singkat:", bold=True, size=10, space_after=2)
        para_materi, poin_materi, ilustrasi = _teks_materi_unit(g, u)
        for par in para_materi:
            P(doc, par, size=10)
        P(doc, "Poin-Poin Penting:", bold=True, size=10, space_after=2)
        for poin in poin_materi:
            bullet(doc, poin)
        P(doc, ilustrasi, size=10)
        spacer(doc, 2)
        # pertanyaan pemantik
        P(doc, "Pertanyaan Pemantik:", bold=True, size=10, space_after=2)
        P(doc, "Pikirkan dan diskusikan dengan teman sebangkumu sebelum menjawab.", italic=True, size=9)
        for i, q in enumerate(_pertanyaan_pemantik(u), start=1):
            numbered(doc, q, i)
        spacer(doc, 2)
        # A. Memahami (Mindful)
        P(doc, "A. Memahami — Berkesadaran (Mindful):", bold=True, size=11, space_after=2)
        h3(doc, "A1. Kompetensi Awal:")
        P(doc, f"Sebelum pembelajaran, tuliskan hal-hal yang sudah kamu ketahui tentang {u['nama']}.", size=10)
        P(doc, "_" * 72, size=10, space_after=1)
        P(doc, "_" * 72, size=10, space_after=3)
        h3(doc, "A2. Pemahaman:")
        for i, t in enumerate([
            "Pemahaman: Tuliskan dengan bahasamu sendiri materi yang kamu pelajari hari ini.",
            "Pemahaman: Sebutkan hal penting yang kamu ingat dari kegiatan hari ini.",
        ], start=1):
            numbered(doc, t, i)
        spacer(doc, 3)
        # B. Mengaplikasikan (Meaningful)
        P(doc, "B. Mengaplikasikan — Bermakna (Meaningful):", bold=True, size=11, space_after=2)
        h3(doc, "B1. Aktivitas Individu:")
        tugas = list((u.get('lkpd', {}) or {}).get('tugas', []) or [])
        for i, t in enumerate(tugas, start=1):
            numbered(doc, t, i)
        if not tugas:
            bullet(doc, "Kerjakan kegiatan inti pada modul ajar unit ini bersama guru, lalu catat hasilnya pada kolom jawaban.")
        spacer(doc, 2)
        h3(doc, "B2. Aktivitas Kelompok:")
        seed = tugas[0] if tugas else "tugas utama unit ini"
        bullet(doc, f"Dalam kelompok, diskusikan dan selesaikan bersama: {seed}")
        bullet(doc, "Bagi peran dalam kelompok (misalnya pencatat dan pelapor), lalu sampaikan hasil diskusi di depan kelas.")
        bullet(doc, "Gunakan media dan alat yang tersedia di kelas serta lingkungan sekitarmu sebagai sumber belajar.")
        spacer(doc, 2)
        h3(doc, "B3. Permasalahan Kontekstual:")
        for i, t in enumerate([
            "Penerapan: Berikan satu contoh penerapan materi ini dalam kehidupan sehari-hari di rumah atau di sekolahmu.",
            "Penerapan: Tuliskan satu pertanyaan yang masih ingin kamu tanyakan kepada guru tentang materi ini.",
        ], start=1):
            numbered(doc, t, i)
        spacer(doc, 2)
        h3(doc, "B4. Latihan Bertingkat:")
        bullet(doc, "Tingkat 1 (Dasar): Tuliskan pengertian materi ini dengan bahasamu sendiri, lalu sebutkan dua contohnya dari Materi Singkat.")
        bullet(doc, "Tingkat 2 (Pemahaman): Terapkan materi ini pada satu situasi sederhana di kelas atau di rumah, lalu ceritakan hasilnya.")
        bullet(doc, "Tingkat 3 (Penerapan): Rancang satu contoh penerapan baru materi ini yang berbeda dari contoh pada Materi Singkat, dan jelaskan cara melakukannya.")
        spacer(doc, 2)
        h3(doc, "B5. Tantangan HOTS:")
        bullet(doc, f"Tantangan kreatif: buatlah satu karya, cara, atau penyelesaian masalah baru menggunakan materi "
                    f"{u['nama']} untuk membantu orang-orang di sekitarmu. Jelaskan ide dan alasanmu.")
        bullet(doc, "Tantangan ini dapat dikerjakan secara individu atau berkelompok sesuai arahan guru.")
        spacer(doc, 3)
        # C. Merefleksikan (Joyful)
        P(doc, "C. Merefleksikan — Menggembirakan (Joyful):", bold=True, size=11, space_after=2)
        h3(doc, "C1. Refleksi Pembelajaran:")
        bullet(doc, "Hari ini aku belajar tentang ....")
        bullet(doc, "Bagian yang paling menyenangkan bagiku adalah ....")
        bullet(doc, "Hal yang masih sulit bagiku adalah ....")
        bullet(doc, "Aku akan berlatih lagi di rumah dengan cara ....")
        spacer(doc, 2)
        h3(doc, "C2. Kesimpulan Pembelajaran:")
        bullet(doc, "Kesimpulan: materi ini penting karena ....")
        bullet(doc, "Satu hal yang masih ingin kulajari lebih lanjut tentang materi ini adalah ....")
        spacer(doc, 3)
        # D. Kolom jawaban
        P(doc, "D. Kolom Jawaban / Ruang Pengerjaan:", bold=True, size=10, space_after=2)
        garis = ["_" * 50] * 4
        rows_jawaban = [[str(i), list(garis)] for i in range(1, 7)]
        make_table(doc, ["No", "Jawaban / Ruang Pengerjaan"], rows_jawaban,
                   widths=[1.5, 14.5], font_size=10, align_center_cols=[0])
        spacer(doc, 3)
        # E. Lembar pengamatan
        P(doc, "E. Lembar Pengamatan (diisi guru/mitra belajar):", bold=True, size=10, space_after=2)
        make_table(doc, ["No", "Aspek yang Diamati", "Ya / Tidak / Deskripsi"], _baris_pengamatan(u),
                   widths=[1, 9, 6], font_size=9, align_center_cols=[0])
        spacer(doc, 3)
        # F. Penilaian untuk guru (tidak dibagikan ke peserta didik)
        P(doc, "F. Penilaian, Rubrik, dan Kunci untuk Guru:", bold=True, size=11, space_after=2)
        P(doc, "Bagian ini untuk guru dan tidak ikut dibagikan kepada peserta didik.", italic=True, size=9)
        a = u.get('asesmen', {}) or {}
        make_table(doc, ["Aspek Penilaian", "Indikator Penilaian pada Unit Ini", "Acuan"],
                   [["Pengetahuan", str(a.get('pengetahuan', '') or "[ISI DATA: indikator pengetahuan]"), "B11.2 & B12"],
                    ["Keterampilan", str(a.get('keterampilan', '') or "[ISI DATA: indikator keterampilan]"), "B11.2 & B12"],
                    ["Sikap / Proses Belajar", str(a.get('sikap', '') or "[ISI DATA: indikator sikap]"), "B12.1 (observasi)"]],
                   widths=[3.6, 9.4, 3], font_size=9)
        spacer(doc, 2)
        P(doc, "Pedoman Penskoran dan Kunci:", bold=True, size=10, space_after=2)
        if g.get('kokurikuler'):
            bullet(doc, "Hasil dinilai secara deskriptif dengan skala BB–MB–BSH–SB sesuai rubrik B12 dan tidak dikonversi ke KKM intrakurikuler.")
        else:
            bullet(doc, "Nilai akhir = (skor perolehan ÷ skor maksimal) × 100. Ketuntasan mengacu pada KKM 70 dan kriteria pada KKTP di bawah (B4).")
            bullet(doc, "Capaian juga dilaporkan dalam skala 1–4: 4 = Mandiri & tepat, 3 = Terbimbing, 2 = Mulai berkembang, 1 = Perlu bimbingan (rubrik B12).")
        bullet(doc, "Kunci/pedoman jawaban: jawaban atas tugas, latihan bertingkat, dan tantangan bersifat terbuka sepanjang "
                    "memenuhi indikator Tujuan Pembelajaran terkait; nilai dari ketercapaian indikator tersebut, "
                    "bukan dari satu jawaban tunggal. Acuan butir pengetahuan unit ini: " + str(a.get('pengetahuan', '') or "[ISI DATA: acuan jawaban]"))
        spacer(doc, 2)
        P(doc, "Kriteria Ketercapaian Tujuan Pembelajaran (KKTP) Unit Ini:", bold=True, size=10, space_after=2)
        kktp_rows = []
        for i_tp, tp in enumerate(u['tp'], start=1):
            kktp_rows.append([f"TP{u['kode']}.{i_tp}", tp,
                              ["• " + ind for ind in make_indicators(tp)],
                              "Deskriptif (BB–SB)" if g.get('kokurikuler') else "70"])
        make_table(doc, ["Kode TP", "Tujuan Pembelajaran", "Indikator", "KKTP"],
                   kktp_rows, widths=[1.8, 6.2, 5.5, 2.5], font_size=9)
        spacer(doc, 6)
        page_break(doc)


# ===================== B11. Asesmen =====================
def build_b11_asesmen(doc, g):
    h1(doc, "B11. ASESMEN DIAGNOSTIK, FORMATIF, DAN SUMATIF")
    # Diagnostik
    h2(doc, "11.1 Asesmen Diagnostik (Awal Tahun)")
    P(doc, "Digunakan untuk memetakan karakteristik, kesiapan, minat, dan gaya belajar peserta didik "
           "sebelum pembelajaran dimulai.", italic=True, size=9)
    diag = g.get('diagnostik') or [
        ["1", "Kesiapan fisik & minat", "Lembar observasi gerak dasar & wawancara singkat", "September (Minggu 1–2)"],
        ["2", "Pemahaman hidup sehat", "Tes lisan: apa itu makanan bergizi & cuci tangan", "September"],
        ["3", "Gaya belajar", "Kuesioner sederhana (visual/audio/kinestetik)", "September"],
    ]
    make_table(doc, ["No", "Aspek", "Instrumen", "Waktu"], diag,
               widths=[1, 4, 8, 4], font_size=9, align_center_cols=[0])
    spacer(doc, 6)

    # Formatif ringkas per unit
    h2(doc, "11.2 Asesmen Formatif (per Unit)")
    fr = [[u['kode'], u['nama'], u['asesmen']['pengetahuan'], u['asesmen']['keterampilan'], u['asesmen']['sikap']]
          for u in g['units']]
    make_table(doc, ["Kode", "Unit", "Pengetahuan", "Keterampilan", "Sikap"], fr,
               widths=[1.5, 4, 4, 4, 4], font_size=8.5)
    spacer(doc, 6)

    # Sumatif per semester
    for sem in ["Ganjil", "Genap"]:
        h2(doc, f"11.3 Asesmen Sumatif Akhir Semester {sem}")
        items = [it for it in g['sumatif'] if it['sem'] == sem]
        # Kisi-kisi
        P(doc, "a) Kisi-kisi Soal", bold=True, size=10, space_after=2)
        kisi = []
        for i, it in enumerate(items, start=1):
            kisi.append([str(i), it['elemen'], it['indikator'], it['bentuk'], "1", str(i)])
        make_table(doc, ["No", "Elemen", "Indikator", "Bentuk Soal", "Jml", "No Soal"],
                   kisi, widths=[1, 3.5, 6, 2.5, 1.5, 2], font_size=9, align_center_cols=[0, 4, 5])
        spacer(doc, 4)
        # Soal
        P(doc, "b) Soal, Kunci, dan Pedoman Penilaian", bold=True, size=10, space_after=2)
        for i, it in enumerate(items, start=1):
            P(doc, f"{i}. {it['soal']}", size=10, space_after=2)
            if it['bentuk'] == 'Pilihan Ganda':
                for opt in it['opsi']:
                    P(doc, "    " + opt, size=10, space_after=1)
                P(doc, "Kunci: " + it['kunci'], bold=True, size=10, space_after=1)
            else:
                P(doc, "Kunci/Indikator: " + it['kunci'], bold=True, size=10, space_after=1)
            P(doc, "Pedoman: " + it['pedoman'], italic=True, size=9, space_after=4)
        spacer(doc, 4)
        # skor
        total_pg = sum(1 for it in items if it['bentuk'] == 'Pilihan Ganda')
        if g.get('kokurikuler'):
            P(doc, "Penilaian sumatif kokurikuler berbentuk penilaian proyek, unjuk kerja, observasi, "
                   "dan portofolio dengan rubrik BB (Belum Berkembang), MB (Mulai Berkembang), BSH "
                   "(Berkembang Sesuai Harapan), dan SB (Sangat Berkembang). Hasil dilaporkan secara "
                   "deskriptif pada kolom kokurikuler rapor dan tidak dikonversi ke KKM intrakurikuler.", size=9)
        else:
            P(doc, f"Skor maksimal: {len(items)} soal (masing-masing 1–10 skala guru; konversi ke 100). "
                   f"Nilai akhir = (skor diperoleh / skor maksimal) × 100. KKM = 70.", size=9)
        spacer(doc, 6)


# ===================== B12. Rubrik =====================
def build_b12_rubrik(doc, g):
    h1(doc, "B12. RUBRIK PENILAIAN (SIKAP, PENGETAHUAN, KETERAMPILAN)")
    if g.get('kokurikuler'):
        P(doc, "Rubrik kokurikuler menilai proses dan hasil proyek terhadap 8 Dimensi Profil Lulusan "
               "dengan skala BB–MB–BSH–SB (Belum Berkembang, Mulai Berkembang, Berkembang Sesuai "
               "Harapan, Sangat Berkembang), sesuai Panduan Kokurikuler Kemendikdasmen Tahun 2025.", italic=True, size=9)
        spacer(doc, 3)
        h2(doc, "12.1 Rubrik Capaian Dimensi Profil Lulusan (Sikap & Karakter)")
        skala = [
            ["SB — Sangat Berkembang", "4", "Melakukan kebiasaan/proyek mandiri & konsisten, membantu teman, memberi teladan tanpa diingatkan."],
            ["BSH — Berkembang Sesuai Harapan", "3", "Melakukan dengan konsisten sesuai tahap fase, kadang masih perlu pengingat ringan."],
            ["MB — Mulai Berkembang", "2", "Melakukan dengan bantuan/pengingat guru atau teman; belum konsisten."],
            ["BB — Belum Berkembang", "1", "Belum melakukan; perlu pendampingan penuh dan contoh berulang."],
        ]
        make_table(doc, ["Kategori", "Skor", "Deskripsi"], skala,
                   widths=[5, 1.5, 10], font_size=9, align_center_cols=[1])
        spacer(doc, 6)
        h2(doc, "12.2 Rubrik Pemahaman Isu (Pengetahuan)")
        pk = [
            ["SB — Sangat Berkembang", "4", "Menjelaskan isu/proyek & kaitan lintas disiplin dengan tepat dan runtut."],
            ["BSH — Berkembang Sesuai Harapan", "3", "Menjelaskan isu utama proyek dengan tepat; kaitan lintas disiplin cukup jelas."],
            ["MB — Mulai Berkembang", "2", "Menjelaskan sebagian isu dengan bantuan; masih bingung kaitan antarunsur."],
            ["BB — Belum Berkembang", "1", "Belum dapat menjelaskan isu proyek meski dibantu."],
        ]
        make_table(doc, ["Kategori", "Skor", "Kriteria"], pk,
                   widths=[5, 1.5, 10], font_size=9, align_center_cols=[1])
        spacer(doc, 6)
        h2(doc, "12.3 Rubrik Keterampilan Proyek (Unjuk Kerja / Kinerja Kelompok)")
        kt = [
            ["SB — Sangat Berkembang", "4", "Produk/aksi selesai tepat guna, rapi, aman; proses kolaboratif mandiri; refleksi mendalam."],
            ["BSH — Berkembang Sesuai Harapan", "3", "Produk/aksi selesai sesuai rencana dengan bantuan sewajarnya; refleksi cukup."],
            ["MB — Mulai Berkembang", "2", "Produk/aksi selesai sebagian atau dengan bantuan besar; refleksi sederhana."],
            ["BB — Belum Berkembang", "1", "Produk/aksi belum selesai atau tidak aman; perlu pendampingan penuh."],
        ]
        make_table(doc, ["Kategori", "Skor", "Kriteria"], kt,
                   widths=[5, 1.5, 10], font_size=9, align_center_cols=[1])
        spacer(doc, 4)
        return
    # Sikap
    h2(doc, "12.1 Rubrik Penilaian Sikap (Observasi)")
    sikap = [
        ["1", "Disiplin", "Selalu datang tepat waktu, mengikuti arahan, dan menjaga kebersihan", "4"],
        ["", "", "Sering disiplin, kadang perlu pengingat", "3"],
        ["", "", "Kadang disiplin, sering perlu pengingat", "2"],
        ["", "", "Jarang disiplin", "1"],
        ["2", "Kerja Sama", "Aktif membantu teman & menjaga komunikasi dalam kelompok", "4"],
        ["", "", "Cukup kooperatif dalam kelompok", "3"],
        ["", "", "Masih egois, perlu arahan", "2"],
        ["", "", "Sulit bekerja sama", "1"],
        ["3", "Sportivitas", "Menghargai teman/lawan, menerima hasil dengan lapang dada", "4"],
        ["", "", "Cukup sportif", "3"],
        ["", "", "Kadang protes/marah bila kalah", "2"],
        ["", "", "Sering tidak sportif", "1"],
        ["4", "Jujur & Aman", "Jujur dalam kegiatan & menjaga keselamatan diri/teman", "4"],
        ["", "", "Cukup jujur & menjaga keamanan", "3"],
        ["", "", "Perlu pengawasan", "2"],
        ["", "", "Sering melanggar keamanan", "1"],
    ]
    make_table(doc, ["No", "Aspek", "Deskripsi", "Skor"], sikap,
               widths=[1, 3, 10, 2], font_size=9, align_center_cols=[0, 3])
    spacer(doc, 6)
    # Pengetahuan
    h2(doc, "12.2 Rubrik Penilaian Pengetahuan (Tes Tertulis/Lisan)")
    pk = [
        ["4", "Sangat Baik", "Menjawab benar ≥ 85%, penjelasan runtut & tepat"],
        ["3", "Baik", "Menjawab benar 70–84%, cukup runtut"],
        ["2", "Cukup", "Menjawab benar 55–69%, masih perlu bimbingan"],
        ["1", "Perlu Bimbingan", "Menjawab benar < 55%"],
    ]
    make_table(doc, ["Skor", "Kategori", "Kriteria"], pk, widths=[2, 4, 10], font_size=9,
               align_center_cols=[0])
    spacer(doc, 6)
    # Keterampilan
    h2(doc, "12.3 Rubrik Penilaian Keterampilan (Unjuk Kerja / Penilaian Kinerja)")
    kt = [
        ["4", "Mandiri", "Gerak/kinerja tepat, lancar, aman, tanpa bantuan"],
        ["3", "Terbimbing", "Gerak/kinerja tepat setelah demonstrasi, cukup lancar"],
        ["2", "Mulai Berkembang", "Gerak/kinerja masih kaku/coba-coba, perlu arahan"],
        ["1", "Perlu Bimbingan", "Belum mampu melakukan dengan benar"],
    ]
    make_table(doc, ["Skor", "Kategori", "Kriteria"], kt, widths=[2, 4, 10], font_size=9,
               align_center_cols=[0])
    spacer(doc, 4)


# ===================== B13. Remedial & Pengayaan =====================
def build_b13_remedial(doc, g):
    h1(doc, "B13. PROGRAM REMEDIAL DAN PENGAYAAN")
    P(doc, "Berdasarkan hasil asesmen, peserta didik yang belum mencapai KKM (≤70) mengikuti remedial; "
           "yang telah melampaui KKM (>85) diberi pengayaan.", italic=True, size=9)
    spacer(doc, 3)
    if g.get('remedial'):
        rem = g['remedial']
    elif g.get('mapel', "PJOK") == "PJOK":
        rem = [
            ["Remedial", "Latihan gerak dasar bertahap & permainan modifikasi kecepatan rendah",
             "Pekan pengayaan/perbaikan (setelah asesmen)"],
            ["Remedial", "Pendampingan LKPD & penjelasan ulang konsep (kelompok kecil)", "Jam layanan/istirahat"],
            ["Pengayaan", "Permainan dengan aturan tambahan / variasi tantangan", "Kegiatan ekstrakurikuler/UKS"],
            ["Pengayaan", "Menjadi instruktur kecil (peer tutor) & demonstrasi", "Saat pembelajaran berkelompok"],
            ["Pengayaan", "Proyek kecil: poster pola makan sehat / demo pertolongan pertama", "Tugas rumah terstruktur"],
        ]
    else:
        rem = [
            ["Remedial", "Penjelasan ulang konsep prasyarat dengan benda/media konkret (kelompok kecil)",
             "Pekan perbaikan (setelah asesmen)"],
            ["Remedial", "Pendampingan LKPD bertahap & tutor sebaya", "Jam layanan/pembelajaran tambahan"],
            ["Pengayaan", "Tantangan/masalah terbuka & proyek mini aplikasi konsep", "Pembelajaran berkelompok"],
            ["Pengayaan", "Menjadi tutor sebaya & mempresentasikan hasil karya", "Saat diskusi/presentasi kelas"],
            ["Pengayaan", "Proyek kecil terstruktur di rumah bersama orang tua", "Tugas rumah terstruktur"],
        ]
    make_table(doc, ["Jenis", "Kegiatan", "Waktu Pelaksanaan"], rem,
               widths=[2.5, 9, 4.5], font_size=9)


# ===================== B14. Jurnal & Refleksi =====================
def build_b14_jurnal(doc, g):
    h1(doc, "B14. JURNAL DAN REFLEKSI PEMBELAJARAN GURU")
    P(doc, "Diisi oleh guru setiap pertemuan/unit sebagai bukti pembimbingan dan perbaikan pembelajaran.",
      italic=True, size=9)
    spacer(doc, 3)
    rows = []
    for u in g['units']:
        rows.append([u['kode'], u['nama'], f"Minggu {u['wk'][0]}–{u['wk'][1]}",
                     "[ISI: berjalan lancar / kendala]", "[ISI: tindak lanjut]", "[ISI: tanda tangan]"])
    make_table(doc, ["Kode", "Unit", "Waktu", "Catatan Proses", "Refleksi & Tindak Lanjut", "Guru"],
               rows, widths=[1.5, 4, 3, 4, 4, 2], font_size=8.5)
    spacer(doc, 4)
    P(doc, "Refleksi Guru (akhir semester):", bold=True, size=10)
    bullet(doc, "[ISI DATA] Hal yang berhasil: ....")
    bullet(doc, "[ISI DATA] Hal yang perlu diperbaiki: ....")
    bullet(doc, "[ISI DATA] Rencana perbaikan pembelajaran ke depan: ....")


# ===================== B15. Rekapitulasi =====================
def build_b15_rekap(doc, g):
    h1(doc, "B15. REKAPITULASI KETERCAPAIAN TUJUAN PEMBELAJARAN")
    P(doc, "Rekap ketercapaian TP per peserta didik (contoh; dilanjutkan sesuai daftar nilai). "
           "Skala 1–4 atau nilai akhir 0–100.", italic=True, size=9)
    spacer(doc, 3)
    tp_codes = []
    for u in g['units']:
        for i_tp, _ in enumerate(u['tp'], start=1):
            tp_codes.append(f"TP{u['kode']}.{i_tp}")
    header = ["No", "Nama Peserta Didik"] + tp_codes + ["Rata-rata", "Ket."]
    siswa = g.get('_cfg_siswa') or []
    if siswa:
        # Daftar siswa hasil impor: satu baris per siswa (kolom TP kosong
        # untuk diisi nilai), menggantikan baris contoh.
        sampel = [[str(i + 1), label_siswa(s)] + [""] * (len(tp_codes)) + ["", ""]
                  for i, s in enumerate(siswa)]
    else:
        sampel = [
            ["1", "[ISI DATA: Nama Siswa 1]"] + [""] * (len(tp_codes)) + ["", ""],
            ["2", "[ISI DATA: Nama Siswa 2]"] + [""] * (len(tp_codes)) + ["", ""],
            ["3", "[ISI DATA: Nama Siswa 3]"] + [""] * (len(tp_codes)) + ["", ""],
            ["...", "dst. (sesuai jumlah peserta didik)"] + [""] * (len(tp_codes)) + ["", ""],
        ]
    w = [1, 4] + [1.1] * len(tp_codes) + [1.8, 1.5]
    make_table(doc, header, sampel, widths=w, font_size=7.5, align_center_cols=list(range(2, 2 + len(tp_codes) + 2)))


# ===================== B16. Lampiran =====================
_GLOSARIUM = [
    ("Capaian Pembelajaran (CP)", "Kompetensi yang harus dikuasai peserta didik pada akhir fase pembelajaran."),
    ("Tujuan Pembelajaran (TP)", "Kompetensi spesifik yang diturunkan dari CP untuk satu unit pembelajaran."),
    ("Alur Tujuan Pembelajaran (ATP)", "Urutan penurunan CP menjadi TP yang sistematis sepanjang satu tahun ajaran."),
    ("KKTP", "Kriteria Ketercapaian Tujuan Pembelajaran; batas minimal penguasaan setiap TP (skala deskripsi 1–4 pada dokumen ini)."),
    ("Asesmen diagnostik", "Penilaian di awal pembelajaran untuk memetakan kesiapan dan kebutuhan belajar peserta didik."),
    ("Asesmen formatif", "Penilaian selama proses pembelajaran untuk memberi umpan balik dan perbaikan segera."),
    ("Asesmen sumatif", "Penilaian di akhir topik/semester untuk menentukan capaian keseluruhan peserta didik."),
    ("Pembelajaran Mendalam", "Pendekatan pembelajaran yang mengutamakan pengalaman belajar berkesadaran (Mindful), bermakna (Meaningful), dan menggembirakan (Joyful)."),
    ("Diferensiasi", "Penyesuaian pembelajaran berdasarkan kesiapan belajar, minat, dan profil belajar peserta didik."),
    ("LKPD", "Lembar Kerja Peserta Didik; lembar aktivitas yang dikerjakan peserta didik selama pembelajaran."),
    ("Rubrik", "Pedoman penilaian berjenjang dengan deskripsi capaian pada setiap tingkat."),
    ("Remedial", "Program pembelajaran ulang bagi peserta didik yang belum mencapai tujuan pembelajaran."),
    ("Pengayaan", "Program pendalaman bagi peserta didik yang telah mencapai/melampaui tujuan pembelajaran."),
    ("Profil Pelajar Pancasila", "Nilai-nilai karakter yang dikembangkan melalui pembelajaran; pada kurikulum terkini dirumuskan sebagai dimensi profil lulusan."),
]


def build_b16_lampiran(doc, g):
    h1(doc, "B16. LAMPIRAN — BAHAN BACAAN, PEDOMAN LKPD, GLOSARIUM, DAN DAFTAR PUSTAKA")
    P(doc, "Bahan Bacaan Guru:", bold=True, size=11, space_after=2)
    bullet(doc, "Dokumen Capaian Pembelajaran resmi mata pelajaran ini (dirujuk pada B1).")
    bullet(doc, "Permendikdasmen Nomor 13 Tahun 2025 tentang Struktur Kurikulum pada Pendidikan Dasar dan Menengah.")
    bullet(doc, "Panduan Pembelajaran Mendalam Kemendikdasmen Tahun 2025 (prinsip berkesadaran, bermakna, menggembirakan).")
    bullet(doc, "[ISI DATA: Buku guru / referensi utama mata pelajaran yang dipakai sekolah]")
    spacer(doc, 4)
    P(doc, "Bahan Bacaan Peserta Didik:", bold=True, size=11, space_after=2)
    rows = []
    for u in g['units']:
        bahan = "; ".join(u['media'][:2]) if u.get('media') else "[ISI DATA: bahan bacaan unit ini]"
        rows.append([u['kode'], u['nama'], bahan])
    make_table(doc, ["Unit", "Materi Pokok", "Bahan/Media Bacaan Pendukung"], rows,
               widths=[1.8, 6, 9.2], font_size=9, align_center_cols=[0])
    spacer(doc, 4)
    P(doc, "Pedoman Penskoran / Kunci Jawaban LKPD:", bold=True, size=11, space_after=2)
    P(doc, "LKPD pada perangkat ini bersifat aktivitas dan unjuk kerja. Acuan penilaian setiap tugas adalah "
           "rubrik pada B12 (sikap, pengetahuan, keterampilan) beserta indikator KKTP pada B4; guru menilai "
           "proses, kerja sama, dan ketepatan konsep — bukan satu jawaban tunggal.", italic=True, size=9)
    rows = []
    for u in g['units']:
        for i, t in enumerate(u['lkpd']['tugas'], start=1):
            rows.append([u['kode'], f"{i}. {t}", "Lihat rubrik B12 & indikator B4 unit ini"])
    make_table(doc, ["Unit", "Tugas LKPD", "Pedoman"], rows,
               widths=[1.5, 10, 5.5], font_size=8.5, align_center_cols=[0])
    spacer(doc, 4)
    h2(doc, "Glosarium")
    make_table(doc, ["Istilah", "Arti"], [list(x) for x in _GLOSARIUM],
               widths=[5, 12], font_size=9.5)
    spacer(doc, 4)
    h2(doc, "Daftar Pustaka")
    refs = [
        "Keputusan Kepala Badan Standar, Kurikulum, dan Asesmen Pendidikan Nomor 046/H/KR/2025 tentang Capaian "
        "Pembelajaran pada Pendidikan Anak Usia Dini, Jenjang Pendidikan Dasar, dan Jenjang Pendidikan Menengah.",
        "Peraturan Menteri Pendidikan Dasar dan Menengah Nomor 13 Tahun 2025 tentang Struktur Kurikulum pada "
        "Pendidikan Dasar dan Menengah.",
        "Peraturan Menteri Pendidikan Dasar dan Menengah Nomor 10 Tahun 2025 tentang Dimensi Profil Lulusan.",
        "Kementerian Pendidikan Dasar dan Menengah. Panduan Pembelajaran Mendalam. Jakarta: Kemendikdasmen, 2025.",
    ]
    if g.get('mapel') == "PAI":
        refs.append("Keputusan Kepala BKPDM Nomor 020 Tahun 2026 tentang Capaian Pembelajaran Pendidikan Agama Islam.")
    if g.get('mapel_nama', "").startswith("Bahasa Jawa"):
        refs.append("Pedoman Kurikulum Muatan Lokal Bahasa Jawa Provinsi Jawa Tengah (SK 423.5/04678/2022).")
        refs.append("Peraturan Gubernur Jawa Tengah Nomor 57 Tahun 2013 tentang Muatan Lokal Bahasa Jawa.")
    refs.append("[ISI DATA: Buku teks dan buku guru mata pelajaran yang dipakai sekolah]")
    refs.append("[ISI DATA: Sumber belajar lain (artikel, media daring) yang digunakan guru]")
    for r in refs:
        bullet(doc, r)


# ===================== Fungsi utama =====================
def _sel_teks(cell, teks, bold=False, size=10, align=None, italic=False, space_after=4):
    p = cell.paragraphs[0]
    if align is not None:
        p.alignment = align
    p.paragraph_format.space_after = Pt(space_after)
    r = p.add_run(str(teks))
    r.bold = bold
    r.italic = italic
    r.font.size = Pt(size)
    r.font.name = 'Times New Roman'
    return p


def _sel_gambar(cell, path, lebar_cm, teks_kosong):
    """Tambahkan paragraf gambar terpusat; bila berkas tidak ada, tampilkan petunjuk."""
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


def build_tanda_tangan(doc, g):
    """Halaman pengesahan dengan tanda tangan guru/kepala sekolah dan cap sekolah.

    Hanya ditambahkan bila data_sekolah.json terisi (input_data_guru.py).
    Gambar diambil dari berkas yang diimpor ke assets/ (atau jalur pada JSON).
    """
    cfg = g.get('_cfg_sekolah') or {}
    page_break(doc)
    h1(doc, "HALAMAN PENGESAHAN DAN TANDA TANGAN")
    kota = str(cfg.get('kota_tanda_tangan', '') or '').strip()
    tanggal = str(cfg.get('tanggal_tanda_tangan', '') or '').strip()
    if kota or tanggal:
        baris_tgl = ", ".join([x for x in [kota, tanggal] if x])
        P(doc, baris_tgl, size=10, align=WD_ALIGN_PARAGRAPH.RIGHT, space_after=10)
    P(doc, "Perangkat pembelajaran ini disahkan dan ditandatangani oleh kepala sekolah dan guru "
           "pengampu. Gambar tanda tangan dan cap sekolah diimpor melalui input_data_guru.py "
           "(data_sekolah.json) dan dapat diganti sewaktu-waktu.", italic=True, size=9)
    spacer(doc, 6)
    tabel = doc.add_table(rows=1, cols=2)
    tabel.style = 'Table Grid'
    tabel.alignment = WD_TABLE_ALIGNMENT.CENTER
    tabel.autofit = False
    kunci_layout_fixed(tabel)
    for idx in (0, 1):
        tabel.columns[idx].width = Cm(7.75)
    kepala = tabel.rows[0].cells
    for cell, judul in ((kepala[0], "Mengetahui,\nKepala Sekolah"),
                        (kepala[1], "Guru Pengampu")):
        set_cell_shading(cell, SUB_FILL)
        set_cell_margins(cell)
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        for i, bagian in enumerate(judul.split("\n")):
            r = p.add_run(bagian)
            r.bold = True
            r.font.size = Pt(10)
            r.font.name = 'Times New Roman'
            if i == 0 and "\n" in judul:
                r.add_break()
    baris_gambar = tabel.add_row().cells
    _sel_gambar(baris_gambar[0], resolve_gambar(cfg.get('ttd_kepala')),
                3.2, "[gambar tanda tangan kepala sekolah]")
    _sel_gambar(baris_gambar[0], resolve_gambar(cfg.get('cap_sekolah')),
                3.4, "[gambar cap sekolah]")
    _sel_gambar(baris_gambar[1], resolve_gambar(cfg.get('ttd_guru')),
                3.2, "[gambar tanda tangan guru]")
    baris_nama = tabel.add_row().cells
    nama_kepala = str(cfg.get('nama_kepala_sekolah', '') or '').strip() or "[ISI DATA: Nama Kepala Sekolah]"
    nip_kepala = str(cfg.get('nip_kepala_sekolah', '') or '').strip()
    _sel_teks(baris_nama[0], nama_kepala, bold=True, size=10,
              align=WD_ALIGN_PARAGRAPH.CENTER)
    if nip_kepala:
        p = baris_nama[0].add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run(f"NIP. {nip_kepala}")
        r.font.size = Pt(10)
        r.font.name = 'Times New Roman'
    nama_guru = str(cfg.get('nama_guru', '') or '').strip() or "[ISI DATA: Nama Guru]"
    nip_guru = str(cfg.get('nip_guru', '') or '').strip()
    _sel_teks(baris_nama[1], nama_guru, bold=True, size=10,
              align=WD_ALIGN_PARAGRAPH.CENTER)
    if nip_guru:
        p = baris_nama[1].add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run(f"NIP. {nip_guru}")
        r.font.size = Pt(10)
        r.font.name = 'Times New Roman'
    spacer(doc, 6)
    P(doc, "Catatan: halaman ini dibuat otomatis dari data_sekolah.json. Untuk mengubah nama, NIP, "
           "tanda tangan, atau cap, jalankan kembali input_data_guru.py lalu bangun ulang perangkat.", size=9, italic=True)


def generate_grade(g, CP, out_path):
    cfg_sekolah = muat_konfigurasi()
    g['_cfg_sekolah'] = cfg_sekolah
    g['_cfg_siswa'] = muat_siswa()
    doc = Document()
    style_document(doc)
    sec = doc.sections[0]
    add_header(sec, isi_teks("[ISI DATA: Nama Sekolah]", cfg_sekolah) + " — " + g.get('mapel', "PJOK") + " Kelas " + g['kelas'])
    add_page_number_footer(sec, "Kelas " + g['kelas'], g.get('mapel', "PJOK"))
    build_cover(doc, g)
    # reset footer numbering style on content (already set)
    build_identitas(doc, g)
    spacer(doc, 6); page_break(doc)
    build_cp(doc, g, CP)
    spacer(doc, 6); page_break(doc)
    build_b2_analisis_cp(doc, g, CP)
    spacer(doc, 6); page_break(doc)
    build_b3_atp(doc, g)
    spacer(doc, 6); page_break(doc)
    build_b4_kktp(doc, g)
    spacer(doc, 6); page_break(doc)
    build_b5_prota(doc, g)
    spacer(doc, 6); page_break(doc)
    build_b6_prosem(doc, g)
    spacer(doc, 6); page_break(doc)
    build_b7_pemetaan(doc, g)
    spacer(doc, 6); page_break(doc)
    build_b8_modul(doc, g, CP)
    build_b9_bahan(doc, g)
    spacer(doc, 6); page_break(doc)
    build_b10_lkpd(doc, g)
    build_b11_asesmen(doc, g)
    spacer(doc, 6); page_break(doc)
    build_b12_rubrik(doc, g)
    spacer(doc, 6); page_break(doc)
    build_b13_remedial(doc, g)
    spacer(doc, 6); page_break(doc)
    build_b14_jurnal(doc, g)
    spacer(doc, 6); page_break(doc)
    build_b15_rekap(doc, g)
    spacer(doc, 6); page_break(doc)
    build_b16_lampiran(doc, g)
    if konfigurasi_terisi(cfg_sekolah):
        build_tanda_tangan(doc, g)
    doc.save(out_path)
    return out_path


def generate_prota_prosem(g, CP, out_path):
    """Dokumen terpisah PROGRAM TAHUNAN (PROTA) & PROGRAM SEMESTER (PROSEM) per kelas/mapel."""
    cfg_sekolah = muat_konfigurasi()
    g['_cfg_sekolah'] = cfg_sekolah
    g['_cfg_siswa'] = muat_siswa()
    doc = Document()
    style_document(doc)
    sec = doc.sections[0]
    add_header(sec, isi_teks("[ISI DATA: Nama Sekolah]", cfg_sekolah) + " — PROTA & PROSEM " +
               g.get('mapel', "PJOK") + " Kelas " + g['kelas'])
    add_page_number_footer(sec, "Kelas " + g['kelas'], g.get('mapel', "PJOK"))
    # sampul khusus PROTA–PROSEM
    section = doc.sections[0]
    section.top_margin = Cm(3); section.bottom_margin = Cm(3)
    section.left_margin = Cm(3); section.right_margin = Cm(3)
    spacer(doc, 40)
    nama_sekolah_cover = str(cfg_sekolah.get('nama_sekolah', '') or '').strip()
    P(doc, "KEMENTERIAN PENDIDIKAN DAN KEBUDAYAAN", bold=True, size=12,
      align=WD_ALIGN_PARAGRAPH.CENTER)
    P(doc, nama_sekolah_cover.upper() if nama_sekolah_cover else "SATUAN PENDIDIKAN DASAR",
      bold=True, size=12, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=30)
    P(doc, "PROGRAM TAHUNAN (PROTA)", bold=True, size=20, align=WD_ALIGN_PARAGRAPH.CENTER, color=NAVY)
    P(doc, "DAN PROGRAM SEMESTER (PROSEM)", bold=True, size=16, align=WD_ALIGN_PARAGRAPH.CENTER,
      color=NAVY, space_after=20)
    P(doc, g.get('mapel_full', "PENDIDIKAN JASMANI, OLAHRAGA, DAN KESEHATAN (PJOK)"),
      bold=True, size=14, align=WD_ALIGN_PARAGRAPH.CENTER, color=NAVY)
    P(doc, f"KELAS {g['kelas']} (FASE {g['fase']})", bold=True, size=14,
      align=WD_ALIGN_PARAGRAPH.CENTER)
    P(doc, "KURIKULUM MERDEKA — TAHUN AJARAN 2026/2027", bold=True, size=13,
      align=WD_ALIGN_PARAGRAPH.CENTER, space_after=30)
    info = [
        ("Satuan Pendidikan", isi_teks("[ISI DATA: Nama Sekolah]", cfg_sekolah)),
        ("Nama Guru", isi_teks(g.get('guru_label', "[ISI DATA: Nama Lengkap Guru PJOK]"), cfg_sekolah)),
        ("Mata Pelajaran", g.get('mapel_nama', "Pendidikan Jasmani, Olahraga, dan Kesehatan (PJOK)")),
        ("Kelas / Fase", f"Kelas {g['kelas']} / Fase {g['fase']}"),
        ("Tahun Ajaran", "2026/2027"),
        ("Semester", "Ganjil dan Genap"),
    ]
    make_table(doc, ["Unsur", "Keterangan"], info, widths=[5, 11], font_size=11, zebra=True)
    spacer(doc, 30)
    if g.get('dasar_cover'):
        for baris in g['dasar_cover']:
            P(doc, baris, italic=True, size=10, align=WD_ALIGN_PARAGRAPH.CENTER)
    else:
        P(doc, "Dokumen ini disusun berdasarkan Capaian Pembelajaran " +
          g.get('mapel_nama', "PJOK"), italic=True, size=10,
          align=WD_ALIGN_PARAGRAPH.CENTER)
        P(doc, "Keputusan Kepala BSKAP Nomor 046/H/KR/2025 dan Permendikdasmen Nomor 13 Tahun 2025.",
          italic=True, size=10, align=WD_ALIGN_PARAGRAPH.CENTER)
    page_break(doc)
    build_identitas(doc, g)
    spacer(doc, 6); page_break(doc)
    build_b5_prota(doc, g, "B1. PROGRAM TAHUNAN (PROTA)")
    spacer(doc, 6); page_break(doc)
    build_b6_prosem(doc, g, "B2. PROGRAM SEMESTER (PROSEM)")
    if konfigurasi_terisi(cfg_sekolah):
        build_tanda_tangan(doc, g)
    doc.save(out_path)
    return out_path


# ===================== Sampul dokumen terpisah (Jurnal / Bahan Ajar & LKPD) =====================
def _sampul_dokumen_terpisah(doc, g, cfg_sekolah, judul_besar):
    """Sampul dokumen terpisah mengikuti pola sampul PROTA–PROSEM."""
    spacer(doc, 40)
    nama_sekolah_cover = str(cfg_sekolah.get('nama_sekolah', '') or '').strip()
    P(doc, "KEMENTERIAN PENDIDIKAN DAN KEBUDAYAAN", bold=True, size=12,
      align=WD_ALIGN_PARAGRAPH.CENTER)
    P(doc, nama_sekolah_cover.upper() if nama_sekolah_cover else "SATUAN PENDIDIKAN DASAR",
      bold=True, size=12, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=30)
    P(doc, judul_besar, bold=True, size=20, align=WD_ALIGN_PARAGRAPH.CENTER, color=NAVY, space_after=20)
    P(doc, g.get('mapel_full', "PENDIDIKAN JASMANI, OLAHRAGA, DAN KESEHATAN (PJOK)"),
      bold=True, size=14, align=WD_ALIGN_PARAGRAPH.CENTER, color=NAVY)
    P(doc, f"KELAS {g['kelas']} (FASE {g['fase']})", bold=True, size=14,
      align=WD_ALIGN_PARAGRAPH.CENTER)
    P(doc, "KURIKULUM MERDEKA — TAHUN AJARAN 2026/2027", bold=True, size=13,
      align=WD_ALIGN_PARAGRAPH.CENTER, space_after=30)
    info = [
        ("Satuan Pendidikan", isi_teks("[ISI DATA: Nama Sekolah]", cfg_sekolah)),
        ("Nama Guru", isi_teks(g.get('guru_label', "[ISI DATA: Nama Lengkap Guru PJOK]"), cfg_sekolah)),
        ("Mata Pelajaran", g.get('mapel_nama', "Pendidikan Jasmani, Olahraga, dan Kesehatan (PJOK)")),
        ("Kelas / Fase", f"Kelas {g['kelas']} / Fase {g['fase']}"),
        ("Tahun Ajaran", "2026/2027"),
        ("Semester", "Ganjil dan Genap"),
    ]
    make_table(doc, ["Unsur", "Keterangan"], info, widths=[5, 11], font_size=11, zebra=True)
    spacer(doc, 30)
    if g.get('dasar_cover'):
        for baris in g['dasar_cover']:
            P(doc, baris, italic=True, size=10, align=WD_ALIGN_PARAGRAPH.CENTER)
    else:
        P(doc, "Dokumen ini disusun berdasarkan Capaian Pembelajaran " +
          g.get('mapel_nama', "PJOK"), italic=True, size=10,
          align=WD_ALIGN_PARAGRAPH.CENTER)
        P(doc, "Keputusan Kepala BSKAP Nomor 046/H/KR/2025 dan Permendikdasmen Nomor 13 Tahun 2025.",
          italic=True, size=10, align=WD_ALIGN_PARAGRAPH.CENTER)
    page_break(doc)


# ===================== Jurnal Mengajar Harian (dokumen terpisah) =====================
def _jumlah_pertemuan(u):
    m = re.search(r"(\d+)", str(u.get('pert', '') or ''))
    return int(m.group(1)) if m else 1


def _semester_unit(u):
    return "Genap" if "genap" in str(u.get('semester', '')).lower() else "Ganjil"


def _ulangi_header_tabel(table):
    """Tandai baris pertama tabel sebagai header berulang antarhalaman."""
    trPr = table.rows[0]._tr.get_or_add_trPr()
    th = OxmlElement('w:tblHeader')
    th.set(qn('w:val'), 'true')
    trPr.append(th)


def _gabung_sel(items):
    return "; ".join(str(x).strip() for x in (items or []) if str(x or "").strip())


def _teks_kegiatan_jurnal(u):
    """Kegiatan 3 tahap dari modul ajar (B8) berlabel Pembelajaran Mendalam."""
    k = u.get('kegiatan', {}) or {}
    bagian = []
    for label, kunci in (("Pendahuluan (Mindful)", 'pendahuluan'),
                         ("Inti (Meaningful)", 'inti'),
                         ("Penutup (Joyful)", 'penutup')):
        teks = _gabung_sel(k.get(kunci))
        if teks:
            bagian.append(f"{label}: {teks}")
    return "\n".join(bagian) or "[ISI DATA: kegiatan pembelajaran]"


def _teks_model_jurnal(u):
    """Model/metode sama dengan modul ajar unit ini pada B8."""
    return ("Model: Pembelajaran Mendalam (Deep Learning) berbasis pengalaman nyata — peserta didik "
            "mengalami, menerapkan, dan merefleksikan, dengan guru sebagai fasilitator. "
            "Metode: demonstrasi, permainan/aktivitas terstruktur, diskusi, tanya jawab pemantik, "
            f"unjuk kerja, dan penugasan LKPD (elemen {u.get('elemen', '')}).")


def _teks_asesmen_jurnal(u, ke, jml, unit_terakhir_semester):
    """Asesmen per pertemuan mengikuti pola modul ajar B8: diagnostik di
    pertemuan pertama unit, formatif selama unit, sumatif pada pertemuan
    terakhir unit penutup semester."""
    a = u.get('asesmen', {}) or {}
    isi = ("Formatif — Sikap: " + str(a.get('sikap', '') or '') +
           " Keterampilan: " + str(a.get('keterampilan', '') or '') +
           " Pengetahuan: " + str(a.get('pengetahuan', '') or '')).strip()
    if ke == 1:
        isi = "Diagnostik awal unit (tanya jawab pemantik & observasi awal; B11.1). " + isi
    if ke == jml and unit_terakhir_semester:
        isi += (" Pada pertemuan terakhir semester ini dilanjutkan sumatif akhir "
                "semester (B11.3; rubrik B12).")
    return isi


def _pengesahan_jurnal_titik(doc, g):
    """Halaman pengesahan format titik-titik (bila data sekolah belum
    terisi): nama pejabat tidak dikarang dan tidak diisi otomatis."""
    page_break(doc)
    h1(doc, "HALAMAN PENGESAHAN")
    P(doc, "Mengetahui,", size=11, space_after=2)
    P(doc, "Kepala Sekolah", size=11, space_after=36)
    P(doc, "(........................................)", size=11, space_after=2)
    P(doc, "NIP. ....................................", size=11, space_after=16)
    P(doc, "...................., .................... 20....", size=11,
      align=WD_ALIGN_PARAGRAPH.RIGHT, space_after=10)
    label_guru = "Guru Kelas" if g.get('mapel') else f"Guru {g.get('mapel', 'PJOK')}"
    P(doc, label_guru, size=11, space_after=36)
    P(doc, "(........................................)", size=11, space_after=2)
    P(doc, "NIP. ....................................", size=11)


def build_jurnal_harian(doc, g):
    """Jurnal mengajar harian guru: tabel landscape 12 kolom, terpisah
    per semester, disusun kronologis dari ATP/TP dan modul ajar (B8--B12).

    Materi pokok, tujuan pembelajaran, kegiatan (pendahuluan--inti--
    penutup berprinsip Pembelajaran Mendalam), model/metode, media dan
    sumber belajar, serta asesmen telah disiapkan dari dokumen
    pendukung. Hari/tanggal, kehadiran, refleksi, dan tindak lanjut
    adalah isian nyata guru setelah mengajar — tidak ada data yang
    dikarang. Diakhiri halaman refleksi & rekapitulasi semester serta
    halaman pengesahan."""
    cfg = g.get('_cfg_sekolah') or {}
    h1(doc, "B. JURNAL MENGAJAR HARIAN GURU")
    P(doc, "Jurnal disusun kronologis per semester berdasarkan Capaian Pembelajaran, ATP, TP, "
           "PROTA–PROSEM, kalender pendidikan, dan jadwal pelajaran. Satu baris = satu pertemuan. "
           "Hari/tanggal, kehadiran, refleksi, dan tindak lanjut diisi guru sesuai pelaksanaan "
           "nyata setelah pembelajaran — tidak ada tanggal atau refleksi yang dikarang.",
      italic=True, size=9)
    spacer(doc, 3)
    P(doc, "Petunjuk Pengisian:", bold=True, size=10, space_after=2)
    bullet(doc, "Isi kolom Nomor, Hari/Tanggal, dan kehadiran (kolom Keterangan) sesuai hari efektif "
                "pembelajaran pada jadwal kelas; jangan mencatat pertemuan pada hari libur atau "
                "hari tanpa kegiatan pembelajaran.")
    bullet(doc, "Materi pokok, tujuan pembelajaran, kegiatan, model/metode, media dan sumber "
                "belajar, serta asesmen telah disiapkan dari dokumen ATP/modul ajar (B8–B12); "
                "sesuaikan dengan pelaksanaan nyata sebelum ditandatangani.")
    bullet(doc, "Kegiatan pembelajaran dirancang dengan Pembelajaran Mendalam: Pendahuluan "
                "berkesadaran (Mindful), Kegiatan Inti bermakna (Meaningful), dan Penutup "
                "menggembirakan (Joyful).")
    bullet(doc, "Setelah mengajar, tulis Refleksi Guru (ketercapaian tujuan, keaktifan peserta "
                "didik, hambatan, dan perbaikan) dan Tindak Lanjut (remedial, pengayaan, "
                "pendampingan, atau rencana pembelajaran berikutnya).")
    bullet(doc, "Di akhir semester, lengkapi Rekapitulasi (pertemuan terlaksana) dan Refleksi "
                "Semester pada bagian C, lalu tanda tangani halaman pengesahan.")
    # ---- Bagian tabel: section landscape A4 ----
    sec = doc.add_section(WD_SECTION.NEW_PAGE)
    sec.orientation = WD_ORIENT.LANDSCAPE
    sec.page_width = Cm(29.7)
    sec.page_height = Cm(21.0)
    sec.left_margin = sec.right_margin = Cm(1.2)
    sec.top_margin = sec.bottom_margin = Cm(1.8)
    h2(doc, "Tabel Jurnal Mengajar Harian — Semester 1 (Ganjil) dan Semester 2 (Genap)")
    n_siswa = len(g.get('_cfg_siswa') or [])
    units = list(g['units'])
    per_semester = {"Ganjil": [u for u in units if _semester_unit(u) == "Ganjil"],
                    "Genap": [u for u in units if _semester_unit(u) == "Genap"]}
    judul_kolom = ["No", "Hari/Tanggal", "Mata Pelajaran", "Materi Pokok", "Tujuan Pembelajaran",
                   "Kegiatan Pembelajaran", "Model/Metode Pembelajaran", "Media dan Sumber Belajar",
                   "Asesmen/Penilaian", "Refleksi Guru", "Tindak Lanjut", "Keterangan"]
    lebar_kolom = [0.7, 2.0, 2.0, 2.6, 3.3, 5.2, 2.3, 2.1, 2.1, 2.4, 2.1, 1.8]
    baris = []
    nomor = 0
    for sem in ("Ganjil", "Genap"):
        daftar = per_semester[sem]
        if not daftar:
            continue
        label_sem = "Semester 1 (Ganjil)" if sem == "Ganjil" else "Semester 2 (Genap)"
        baris.append([label_sem] + [""] * 11)
        for ui, u in enumerate(daftar):
            jml = _jumlah_pertemuan(u)
            terakhir = (ui == len(daftar) - 1)
            for ke in range(1, jml + 1):
                nomor += 1
                tp_items = [f"{i}. {tp}" for i, tp in enumerate(u.get('tp', []), start=1)]
                baris.append([
                    str(nomor),
                    "[ISI DATA: hari/tanggal]",
                    g.get('mapel', 'PJOK'),
                    f"{u['nama']} (unit {u.get('kode', '')}, pertemuan ke-{ke} dari {jml})",
                    tp_items or "[ISI DATA: tujuan pembelajaran]",
                    _teks_kegiatan_jurnal(u),
                    _teks_model_jurnal(u),
                    _gabung_sel(u.get('media')) or "[ISI DATA: media/sumber belajar]",
                    _teks_asesmen_jurnal(u, ke, jml, terakhir),
                    "[ISI DATA] Ketercapaian TP: ..... | Keaktifan peserta didik: ..... | "
                    "Hambatan: ..... | Perbaikan: .....",
                    "[ISI DATA] Remedial: ..... | Pengayaan: ..... | "
                    "Pendampingan/rencana berikutnya: .....",
                    "Hadir: ..... dari " + (f"{n_siswa} peserta didik" if n_siswa else "..... peserta didik"),
                ])
    tbl = make_table(doc, judul_kolom, baris, widths=lebar_kolom, font_size=9,
                     lebar_cm=29.7 - 2 * 1.2, align_center_cols=[0, 1])
    _ulangi_header_tabel(tbl)
    for row in tbl.rows[1:]:
        if row.cells[0].text.strip().startswith("Semester"):
            for cell in row.cells:
                set_cell_shading(cell, HEADER_FILL)
            for p in row.cells[0].paragraphs:
                for r in p.runs:
                    r.bold = True
                    r.font.color.rgb = WHITE
    # ---- Kembali portrait: refleksi & rekapitulasi + pengesahan ----
    sec2 = doc.add_section(WD_SECTION.NEW_PAGE)
    sec2.orientation = WD_ORIENT.PORTRAIT
    sec2.page_width = Cm(21.0)
    sec2.page_height = Cm(29.7)
    s0 = doc.sections[0]
    sec2.left_margin, sec2.right_margin = s0.left_margin, s0.right_margin
    sec2.top_margin, sec2.bottom_margin = s0.top_margin, s0.bottom_margin
    h1(doc, "C. REFLEKSI DAN REKAPITULASI PEMBELAJARAN")
    P(doc, "Bagian ini dilengkapi guru di akhir setiap semester berdasarkan catatan harian pada tabel "
           "jurnal (kolom Refleksi Guru dan Tindak Lanjut).", italic=True, size=9)
    spacer(doc, 4)
    h2(doc, "Rekapitulasi Pelaksanaan Pembelajaran")
    rekap = []
    for sem, label_sem in (("Ganjil", "Semester 1 (Ganjil)"), ("Genap", "Semester 2 (Genap)")):
        jml_sem = sum(_jumlah_pertemuan(u) for u in per_semester[sem])
        rekap.append([label_sem, g.get('mapel', 'PJOK'), str(jml_sem), ".....",
                      "[ISI DATA: keterangan]"])
    make_table(doc, ["Semester", "Mata Pelajaran", "Pertemuan Direncanakan",
                     "Pertemuan Terlaksana", "Keterangan"],
               rekap, widths=[3.4, 3.8, 3.6, 3.4, 3.4], font_size=10,
               align_center_cols=[2, 3])
    for sem, label_sem in (("Ganjil", "Semester 1 (Ganjil)"), ("Genap", "Semester 2 (Genap)")):
        if not per_semester[sem]:
            continue
        h2(doc, f"Refleksi {label_sem}")
        for label in ("Ketercapaian tujuan pembelajaran semester ini",
                      "Keaktifan dan partisipasi peserta didik",
                      "Hambatan yang dihadapi selama pembelajaran",
                      "Perbaikan dan tindak lanjut semester berikutnya"):
            P(doc, f"{label}:", bold=True, size=10, space_after=1)
            P(doc, "." * 95, size=10, space_after=8)
    if konfigurasi_terisi(cfg):
        build_tanda_tangan(doc, g)
    else:
        _pengesahan_jurnal_titik(doc, g)


def generate_jurnal(g, CP, out_path):
    """Dokumen terpisah JURNAL MENGAJAR HARIAN GURU per kelas/mata pelajaran:
    sampul, identitas, tabel jurnal landscape 12 kolom per semester,
    refleksi & rekapitulasi, dan halaman pengesahan di akhir dokumen."""
    cfg_sekolah = muat_konfigurasi()
    g['_cfg_sekolah'] = cfg_sekolah
    g['_cfg_siswa'] = muat_siswa()
    doc = Document()
    style_document(doc)
    sec = doc.sections[0]
    sec.page_width = Cm(21.0)
    sec.page_height = Cm(29.7)
    add_header(sec, isi_teks("[ISI DATA: Nama Sekolah]", cfg_sekolah) + " — JURNAL MENGAJAR " +
               g.get('mapel', "PJOK") + " Kelas " + g['kelas'])
    add_page_number_footer(sec, "Kelas " + g['kelas'], g.get('mapel', "PJOK"))
    _sampul_dokumen_terpisah(doc, g, cfg_sekolah, "JURNAL MENGAJAR HARIAN GURU")
    build_identitas(doc, g)
    spacer(doc, 6); page_break(doc)
    build_jurnal_harian(doc, g)
    doc.save(out_path)
    return out_path


def generate_bahan_lkpd(g, CP, out_path):
    """Dokumen terpisah BAHAN AJAR & LKPD per kelas/mata pelajaran:
    Bagian A Bahan Ajar per unit dan Bagian B LKPD per unit."""
    cfg_sekolah = muat_konfigurasi()
    g['_cfg_sekolah'] = cfg_sekolah
    g['_cfg_siswa'] = muat_siswa()
    doc = Document()
    style_document(doc)
    sec = doc.sections[0]
    add_header(sec, isi_teks("[ISI DATA: Nama Sekolah]", cfg_sekolah) + " — BAHAN AJAR & LKPD " +
               g.get('mapel', "PJOK") + " Kelas " + g['kelas'])
    add_page_number_footer(sec, "Kelas " + g['kelas'], g.get('mapel', "PJOK"))
    _sampul_dokumen_terpisah(doc, g, cfg_sekolah, "BAHAN AJAR DAN LKPD")
    build_identitas(doc, g)
    spacer(doc, 6); page_break(doc)
    build_b9_bahan(doc, g, "A. BAHAN AJAR")
    spacer(doc, 6); page_break(doc)
    build_b10_lkpd(doc, g, "B. LKPD (LEMBAR KERJA PESERTA DIDIK)")
    if konfigurasi_terisi(cfg_sekolah):
        build_tanda_tangan(doc, g)
    doc.save(out_path)
    return out_path
