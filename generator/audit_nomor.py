#!/usr/bin/env python3
"""Audit penomoran (PUEBI) untuk semua .docx pada folder target.
Memeriksa:
  1. Blok Langkah Pembelajaran (bentuk paragraf a/b/c ATAU bentuk tabel
     dengan kepala kolom "Tahap & Alokasi Waktu"): sub-bagian a/b/c
     berurutan, penomoran di setiap sub-bagian mulai dari 1 dan berurutan
     tanpa lompatan; jumlah tabel langkah harus sama dengan jumlah blok
     langkah berbentuk tabel.
  2. Semua daftar bernomor manual di badan dokumen: setiap kelompok
     (dibatasi heading / judul huruf a./b./c.) mulai dari 1 dan berurutan.
  3. Tidak ada paragraf bergaya 'List Number' (penomoran Word otomatis yang
     menyambung antar-daftar).
  4. Urutan Heading 1: 'A.' lalu 'B1.' s.d. 'B15.' berurutan di setiap dokumen.
  5. Kolom 'No' pada tabel yang berjudul 'No': mulai 1 dan berurutan.
  6. Pola nomor ganda ('1. 1. ...') di paragraf/sel mana pun.
Jalankan dari root repo: python3 generator/audit_nomor.py [folder_output]"""
import re, sys, glob, os
from collections import Counter
from docx import Document

TARGET = sys.argv[1] if len(sys.argv) > 1 else "output"
NUM = re.compile(r"^(\d+)[.)]\s+\S")
GAND = re.compile(r"^\d+[.)]\s*\d+[.)]\s")
LETTER_HEAD = re.compile(r"^([a-zA-Z])\.\s+\S")      # tanpa spasi di awal (bukan opsi soal)
LETTER_PAREN = re.compile(r"^([a-zA-Z])\)\s+\S")
LANGKAH_HEAD = re.compile(r"^([abc])[.)]\s+(Pendahuluan|Kegiatan Inti|Penutup)\b")

def sel_teks(cell):
    return "\n".join(p.text for p in cell.paragraphs)

def periksa(path, stats, viol):
    nama = os.path.basename(path)
    doc = Document(path)
    pars = list(doc.paragraphs)
    # ---- Heading 1 sequence
    h1 = [p.text.strip() for p in pars if p.style and p.style.name == "Heading 1"]
    # Halaman pengesahan (hanya muncul bila data sekolah terisi) bukan
    # bagian dari urutan A/B1..B16 -- abaikan agar audit atas dokumen
    # terisi tidak melaporkan pelanggaran semu.
    h1 = [t for t in h1 if not t.upper().startswith("HALAMAN PENGESAHAN")]
    pref = []
    for h in h1:
        m = re.match(r"^([A-Z]\d*)\.\s", h)
        pref.append(m.group(1) if m else "?")
    harap = ["A"] + [f"B{i}" for i in range(1, 17)]
    stats["dokumen"] += 1
    if nama.startswith("PROTA-PROSEM_"):
        if pref not in (["A", "B1", "B2"], ["A", "B1", "B2", "?"]):
            viol.append((nama, "H1-PP", f"urutan heading dokumen terpisah {pref}"))
    elif nama.startswith("JURNAL-MENGAJAR_"):
        if pref != ["A", "?"] or len(h1) < 2 or not h1[1].startswith("JURNAL MENGAJAR HARIAN"):
            viol.append((nama, "H1-JURNAL", f"heading jurnal {pref}"))
    elif nama.startswith("BAHAN-AJAR-LKPD_"):
        if (pref != ["A", "A", "B"] or len(h1) < 3
                or not h1[1].startswith("A. BAHAN AJAR") or not h1[2].startswith("B. LKPD")):
            viol.append((nama, "H1-BAHAN", f"urutan heading bahan/lkpd {pref}"))
    elif pref != harap:
        viol.append((nama, "H1", f"urutan {pref} != {harap}"))
    # ---- body loop: langkah blocks + general groups
    expected = 1
    grup = "(awal)"
    blok = None
    urutan_huruf = []
    blok_tabel_doc = 0

    def tutup_blok():
        nonlocal blok, blok_tabel_doc
        if blok is not None:
            stats["blok_langkah"] += 1
            if urutan_huruf:
                if urutan_huruf != ["a", "b", "c"][:len(urutan_huruf)]:
                    viol.append((nama, "LANGKAH-HURUF", f"urutan sub-bagian {urutan_huruf}"))
                for huruf, nums in blok.items():
                    stats[f"item_langkah_{huruf}"] += len(nums)
                    if nums and nums != list(range(1, len(nums) + 1)):
                        viol.append((nama, "LANGKAH-NOMOR",
                                     f"sub-bagian {huruf}: {nums[:12]}{'...' if len(nums) > 12 else ''}"))
            else:
                # Bentuk tabel: divalidasi pada pemeriksaan tabel di bawah.
                blok_tabel_doc += 1
                stats["blok_langkah_tabel"] += 1
            blok = None

    for p in pars:
        txt = p.text
        s = txt.strip()
        gaya = p.style.name if p.style else ""
        if s == "Langkah Pembelajaran:":
            tutup_blok()
            blok = {"a": [], "b": [], "c": []}
            urutan_huruf = []
            continue
        if gaya.startswith("Heading"):
            tutup_blok()
            expected = 1
            grup = s[:45]
            continue
        m_letter = LETTER_HEAD.match(txt) or LETTER_PAREN.match(txt)
        if m_letter and gaya == "Normal":
            ml = LANGKAH_HEAD.match(txt)
            if blok is not None and ml:
                urutan_huruf.append(ml.group(1))
            expected = 1
            grup = s[:45]
            continue
        if gaya == "List Number":
            stats["listnumber"] += 1
            if blok is not None:
                cur = urutan_huruf[-1] if urutan_huruf else "?"
                blok.setdefault(cur, []).append(-1)
            continue
        m_num = NUM.match(txt)
        if m_num:
            n = int(m_num.group(1))
            stats["item_nomor_manual"] += 1
            if n != expected:
                viol.append((nama, "NOMOR-GRUP", f"grup '{grup}': ketemu {n}, harapan {expected} :: {s[:70]!r}"))
            expected += 1
            if blok is not None:
                cur = urutan_huruf[-1] if urutan_huruf else "?"
                blok.setdefault(cur, []).append(n)
            continue
        if GAND.match(txt):
            viol.append((nama, "NOMOR-GANDA", s[:80]))
    tutup_blok()
    # ---- tabel Langkah Pembelajaran berbentuk tabel: kolom pertama harus
    # a/b/c berurutan dan item kolom Kegiatan bernomor 1..n di tiap baris;
    # jumlah tabel langkah harus sama dengan blok langkah berbentuk tabel.
    jml_tabel_langkah = 0
    for ti, t in enumerate(doc.tables):
        if not t.rows:
            continue
        if "Tahap & Alokasi" not in sel_teks(t.rows[0].cells[0]):
            continue
        jml_tabel_langkah += 1
        huruf_seq = []
        for r in t.rows[1:]:
            m = re.search(r"^([abc])[.)]\s+(Pendahuluan|Kegiatan Inti|Penutup)\b",
                          sel_teks(r.cells[0]).strip(), re.M)
            huruf_seq.append(m.group(1) if m else "?")
            nums = []
            for p in r.cells[1].paragraphs:
                teks_p = p.text.strip()
                if not teks_p:
                    continue
                mn = NUM.match(teks_p)
                if mn:
                    nums.append(int(mn.group(1)))
                else:
                    viol.append((nama, "LANGKAH-TABEL-ISI",
                                 f"tabel #{ti}: paragraf tak bernomor {teks_p[:60]!r}"))
            stats["item_langkah_tabel"] += len(nums)
            if nums != list(range(1, len(nums) + 1)):
                viol.append((nama, "LANGKAH-TABEL-NOMOR",
                             f"tabel #{ti} sub-bagian {huruf_seq[-1]}: {nums[:12]}"))
        if huruf_seq != ["a", "b", "c"]:
            viol.append((nama, "LANGKAH-TABEL-HURUF", f"tabel #{ti}: {huruf_seq}"))
    if jml_tabel_langkah != blok_tabel_doc:
        viol.append((nama, "LANGKAH-TABEL-JUMLAH",
                     f"tabel langkah {jml_tabel_langkah} != blok tabel {blok_tabel_doc}"))
    # ---- table No columns + double numbers in cells
    for ti, t in enumerate(doc.tables):
        if not t.rows:
            continue
        kepala = sel_teks(t.rows[0].cells[0]).strip().lower()
        if kepala in ("no", "no.", "nomor"):
            seq = []
            for r in t.rows[1:]:
                c0 = sel_teks(r.cells[0]).strip()
                m = re.match(r"^(\d+)\s*\.?$", c0)
                if m:
                    seq.append(int(m.group(1)))
            stats["tabel_no"] += 1
            if seq and seq != list(range(1, len(seq) + 1)):
                viol.append((nama, "TABEL-NO", f"tabel #{ti}: {seq[:14]}"))
        for r in t.rows:
            for c in r.cells:
                for p in c.paragraphs:
                    if GAND.match(p.text.strip()):
                        viol.append((nama, "NOMOR-GANDA-SEL", p.text.strip()[:80]))

def main():
    stats = Counter()
    viol = []
    files = sorted(glob.glob(os.path.join(TARGET, "*.docx")))
    for path in files:
        periksa(path, stats, viol)
    print("=" * 72)
    print("DOKUMEN DIPERIKSA:", stats["dokumen"])
    print("Blok Langkah Pembelajaran diperiksa:", stats["blok_langkah"],
          "| item a/b/c:", stats["item_langkah_a"], "/", stats["item_langkah_b"], "/", stats["item_langkah_c"],
          "| blok tabel:", stats["blok_langkah_tabel"], "| item tabel:", stats["item_langkah_tabel"])
    print("Item bernomor manual terdeteksi:", stats["item_nomor_manual"])
    print("Paragraf List Number (otomatis menyambung):", stats["listnumber"])
    print("Tabel berkolom 'No' diperiksa:", stats["tabel_no"])
    print("=" * 72)
    print("\nPELANGGARAN:", len(viol))
    for dok, jenis, detail in viol[:120]:
        print(f"  [{jenis}] {dok} :: {detail}")
    if len(viol) > 120:
        print(f"  ... dan {len(viol) - 120} pelanggaran lain")
    print("\nRingkasan jenis:", dict(Counter(k for _, k, _ in viol)))

if __name__ == "__main__":
    main()
