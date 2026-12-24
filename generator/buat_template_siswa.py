# -*- coding: utf-8 -*-
"""Bangun template_siswa.xlsx — template daftar siswa siap isi.

Template berisi header (No | Nama | NIS | JK) dan 50 baris kosong
terformat (garis tepi, nomor urut, kolom NIS format teks, dropdown
L/P pada kolom JK, header beku). TANPA baris contoh/dummy: pengguna
mengisi langsung, lalu mengimpor berkas yang sama (impor_siswa.py,
web lokal, atau situs menerima .xlsx maupun CSV).

Berkas hasil ditulis ke generator/template_siswa.xlsx dan
docs/template_siswa.xlsx (isi identik) agar situs dapat menawarkannya
sebagai unduhan statis. Jalankan ulang skrip ini bila struktur
template berubah:  python3 buat_template_siswa.py
"""
import io
import os
import zipfile

DIR = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(DIR)
JUMLAH_BARIS = 50

NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"

CONTENT_TYPES = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>"""

ROOT_RELS = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>"""

WORKBOOK = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Data Siswa" sheetId="1" r:id="rId1"/></sheets></workbook>"""

WORKBOOK_RELS = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>"""

# Indeks gaya sel (cellXfs): 0 default, 1 header, 2 isi (rangka),
# 3 isi format teks (kolom NIS), 4 isi rata tengah (No & JK).
STYLES = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font></fonts><fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF1F4E79"/><bgColor indexed="64"/></patternFill></fill></fills><borders count="2"><border><left/><right/><top/><bottom/><diagonal/></border><border><left style="thin"/><right style="thin"/><top style="thin"/><bottom style="thin"/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="5"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1"><alignment horizontal="center" vertical="center"/></xf><xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1"/><xf numFmtId="49" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1"/><xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1"><alignment horizontal="center"/></xf></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>"""


def _sel_teks(ref, teks, gaya):
    return (f'<c r="{ref}" s="{gaya}" t="inlineStr"><is><t>{teks}</t></is></c>')


def buat_sheet(jumlah=JUMLAH_BARIS):
    baris = []
    baris.append(
        '<row r="1" ht="18" customHeight="1">'
        + _sel_teks("A1", "No", 1)
        + _sel_teks("B1", "Nama", 1)
        + _sel_teks("C1", "NIS", 1)
        + _sel_teks("D1", "JK", 1)
        + "</row>"
    )
    for i in range(1, jumlah + 1):
        r = i + 1
        baris.append(
            f'<row r="{r}">'
            f'<c r="A{r}" s="4"><v>{i}</v></c>'
            f'<c r="B{r}" s="2"/>'
            f'<c r="C{r}" s="3"/>'
            f'<c r="D{r}" s="4"/>'
            "</row>"
        )
    terakhir = jumlah + 1
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<worksheet xmlns="{NS_MAIN}">'
        f'<dimension ref="A1:D{terakhir}"/>'
        '<sheetViews><sheetView workbookViewId="0">'
        '<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>'
        '<selection pane="bottomLeft" activeCell="A2" sqref="A2"/>'
        "</sheetView></sheetViews>"
        '<sheetFormatPr defaultRowHeight="15"/>'
        "<cols>"
        '<col min="1" max="1" width="6" customWidth="1"/>'
        '<col min="2" max="2" width="34" customWidth="1"/>'
        '<col min="3" max="3" width="16" customWidth="1"/>'
        '<col min="4" max="4" width="16" customWidth="1"/>'
        "</cols>"
        "<sheetData>" + "".join(baris) + "</sheetData>"
        f'<autoFilter ref="A1:D{terakhir}"/>'
        '<dataValidations count="1"><dataValidation type="list" allowBlank="1" '
        'showDropDown="false" showErrorMessage="1" errorTitle="Jenis Kelamin" '
        'error="Pilih L atau P" promptTitle="JK" '
        'prompt="L = laki-laki, P = perempuan" '
        f'sqref="D2:D{terakhir}"><formula1>"L,P"</formula1></dataValidation>'
        "</dataValidations>"
        "</worksheet>"
    )


def bangun_bytes():
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", CONTENT_TYPES)
        z.writestr("_rels/.rels", ROOT_RELS)
        z.writestr("xl/workbook.xml", WORKBOOK)
        z.writestr("xl/_rels/workbook.xml.rels", WORKBOOK_RELS)
        z.writestr("xl/styles.xml", STYLES)
        z.writestr("xl/worksheets/sheet1.xml", buat_sheet())
    return buf.getvalue()


def main():
    data = bangun_bytes()
    tujuan = [
        os.path.join(DIR, "template_siswa.xlsx"),
        os.path.join(ROOT, "docs", "template_siswa.xlsx"),
    ]
    for path in tujuan:
        with open(path, "wb") as f:
            f.write(data)
        print(f"Tertulis {path} ({len(data)} byte)")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
