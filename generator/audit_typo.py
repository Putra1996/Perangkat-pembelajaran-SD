#!/usr/bin/env python3
"""Audit typo mendalam untuk semua .docx pada folder target.
Memeriksa: token huruf campuran-anomali (mis. KETERTcapAIAN), kata berulang
bersebelahan, artefak (undefined/None/{{...}}), placeholder unik, dan
konsistensi Heading 1 antar-dokumen."""
import re, sys, glob, os
from collections import Counter, defaultdict
from docx import Document

TARGET = sys.argv[1] if len(sys.argv) > 1 else "output"
WHITELIST = {"youtube", "whatsapp", "iphone"}

TOKEN = re.compile(r"[A-Za-zÀ-ÿ]+(?:['’][A-Za-zÀ-ÿ]+)?")
ULANG = re.compile(r"\b([A-Za-zÀ-ÿ']+)\s+\1\b", re.IGNORECASE)
PLACH = re.compile(r"\[[^\]]*\]")
ARTEFAK = ["undefined", "None", "[object", "{{", "}}", "NaN", "True", "False"]

def teks_pars(pars):
    return [p.text for p in pars if p.text.strip()]

def teks_tabel(tbl, acc):
    for row in tbl.rows:
        for cell in row.cells:
            acc.extend(teks_pars(cell.paragraphs))
            for t2 in cell.tables:
                teks_tabel(t2, acc)

def semua_teks(doc):
    out, h1 = [], []
    for p in doc.paragraphs:
        if p.text.strip():
            out.append(p.text)
            if p.style and p.style.name == "Heading 1":
                h1.append(p.text.strip())
    for t in doc.tables:
        tmp = []
        teks_tabel(t, tmp)
        out.extend(tmp)
    for s in doc.sections:
        for bag in (s.header, s.footer):
            out.extend(teks_pars(bag.paragraphs))
            tmp = []
            for t in bag.tables:
                teks_tabel(t, tmp)
            out.extend(tmp)
    return out, h1

def token_anomali(tok):
    if tok.lower() in WHITELIST:
        return False
    ada_upper = any(c.isupper() for c in tok)
    ada_lower = any(c.islower() for c in tok)
    if not (ada_upper and ada_lower):
        return False
    if re.fullmatch(r"[A-ZÀ-Þ][a-zà-ÿ]+(?:['’][a-zà-ÿ]+)?", tok):
        return False
    return True

token_counter = Counter()
token_contoh = {}
ulang_counter = Counter()
artefak_counter = Counter()
placeholder_counter = Counter()
h1_counter = Counter()
h1_dok = defaultdict(list)
masalah_per_dok = {}

files = sorted(glob.glob(os.path.join(TARGET, "*.docx")))
for path in files:
    nama = os.path.basename(path)
    doc = Document(path)
    teks_list, h1s = semua_teks(doc)
    gabung = "\n".join(teks_list)
    masalah = 0
    for m in TOKEN.finditer(gabung):
        tok = m.group(0)
        if token_anomali(tok):
            token_counter[tok] += 1
            token_contoh.setdefault(tok, nama)
            masalah += 1
    for m in ULANG.finditer(gabung):
        ulang_counter[m.group(0).lower()] += 1
        masalah += 1
    for a in ARTEFAK:
        c = gabung.count(a)
        if c:
            artefak_counter[a] += c
            masalah += c
    for m in PLACH.finditer(gabung):
        placeholder_counter[m.group(0)] += 1
    for h in h1s:
        h1_counter[h] += 1
        h1_dok[h].append(nama)
    masalah_per_dok[nama] = masalah

print("=" * 70)
print("DOKUMEN DIPERIKSA:", len(files))
print("=" * 70)
print("\n[1] TOKEN HURUF-CAMPURAN ANOMALI (unik):", len(token_counter))
for tok, n in token_counter.most_common(60):
    print(f"   {n:5d}x  {tok!r}   contoh: {token_contoh[tok]}")
print("\n[2] KATA BERULANG BERSEBELAHAN:")
for k, n in ulang_counter.most_common(30):
    print(f"   {n:5d}x  {k!r}")
if not ulang_counter:
    print("   (tidak ada)")
print("\n[3] ARTEFAK:")
for k, n in artefak_counter.most_common():
    print(f"   {n:5d}x  {k!r}")
if not artefak_counter:
    print("   (tidak ada)")
print("\n[4] PLACEHOLDER UNIK [..]:")
for k, n in placeholder_counter.most_common():
    print(f"   {n:5d}x  {k}")
print("\n[5] HEADING 1 — varian dengan jumlah dokumen != total (calon typo):")
for h, n in sorted(h1_counter.items(), key=lambda kv: kv[1]):
    if n != len(files):
        print(f"   {n:3d} dok  {h!r}  -> {h1_dok[h][:3]}{' ...' if n > 3 else ''}")
print("\n[6] RINGKASAN PER DOKUMEN (hanya yang bermasalah >0):")
for nama, n in sorted(masalah_per_dok.items()):
    if n > 0:
        print(f"   {n:4d} masalah  {nama}")
print("\nTotal dokumen bermasalah:", sum(1 for v in masalah_per_dok.values() if v > 0))
