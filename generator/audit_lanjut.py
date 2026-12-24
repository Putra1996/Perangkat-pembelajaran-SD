#!/usr/bin/env python3
"""Audit tahap 2: (a) kata berulang di DALAM satu paragraf/sel, (b) spasi sebelum
tanda baca, (c) huruf berulang 3x, (d) kandidat typo huruf via kata langka yang
jarak-editnya 1-2 dari kata yang sangat sering, (e) string literal di semua
kode sumber generator diperiksa dengan pola yang sama."""
import re, sys, glob, os, ast
from collections import Counter, defaultdict
from docx import Document

TARGET = sys.argv[1] if len(sys.argv) > 1 else "output"
TOKEN = re.compile(r"[A-Za-zÀ-ÿ]+(?:['’][A-Za-zÀ-ÿ]+)?")
ULANG = re.compile(r"\b([A-Za-zÀ-ÿ']+)\s+\1\b", re.IGNORECASE)
SPASI_TITIK = re.compile(r"\s+[.,;:!?]")
TANPA_SPASI = re.compile(r"[a-zà-ÿ],[a-zà-ÿ]")
TRIPLE = re.compile(r"([A-Za-zÀ-ÿ])\1\1")

def unit_teks(doc):
    """Hasilkan daftar unit teks (paragraf/sel/header/footer terpisah)."""
    units = []
    def add(pars):
        for p in pars:
            if p.text.strip():
                units.append(p.text)
    def tab(tbl):
        for row in tbl.rows:
            for cell in row.cells:
                add(cell.paragraphs)
                for t2 in cell.tables:
                    tab(t2)
    add(doc.paragraphs)
    for t in doc.tables:
        tab(t)
    for s in doc.sections:
        for bag in (s.header, s.footer):
            add(bag.paragraphs)
            for t in bag.tables:
                tab(t)
    return units

ulang, spasi, triple = Counter(), Counter(), Counter()
spasi_contoh, triple_contoh = {}, {}
vocab = Counter()
vocab_dok = defaultdict(set)

files = sorted(glob.glob(os.path.join(TARGET, "*.docx")))
for path in files:
    nama = os.path.basename(path)
    doc = Document(path)
    for u in unit_teks(doc):
        for m in ULANG.finditer(u):
            ulang[(m.group(0).lower(), nama)] += 1
        for m in SPASI_TITIK.finditer(u):
            spasi[m.group(0)] += 1
            spasi_contoh.setdefault(m.group(0), (nama, u[:110]))
        for m in TANPA_SPASI.finditer(u):
            spasi["KOMMA_TANPA_SPASI:" + m.group(0)] += 1
            spasi_contoh.setdefault("KOMMA_TANPA_SPASI:" + m.group(0), (nama, u[:110]))
        for m in TRIPLE.finditer(u):
            triple[m.group(0)] += 1
            triple_contoh.setdefault(m.group(0), (nama, u[:110]))
        for m in TOKEN.finditer(u):
            w = m.group(0).lower()
            if len(w) >= 4:
                vocab[w] += 1
                vocab_dok[w].add(nama)

print("=" * 70)
print("[A] KATA BERULANG DI DALAM PARAGRAF/SELYANG SAMA:")
if ulang:
    for (k, dok), n in ulang.most_common(40):
        print(f"   {n}x {k!r}  di {dok}")
else:
    print("   (tidak ada — bersih)")
print("\n[B] SPASI SEBELUM TANDA BACA / KOMMA TANPA SPASI:")
for k, n in spasi.most_common(20):
    dok, ctx = spasi_contoh[k]
    print(f"   {n:4d}x {k!r}  contoh {dok}: {ctx!r}")
if not spasi:
    print("   (tidak ada)")
print("\n[C] HURUF BERULANG 3x BERTURUTAN:")
for k, n in triple.most_common(20):
    dok, ctx = triple_contoh[k]
    print(f"   {n:4d}x {k!r}  contoh {dok}: {ctx!r}")
if not triple:
    print("   (tidak ada)")

# (d) kandidat typo: kata langka (1x di korpus) dekat dengan kata sangat sering
def lev(a, b, maks):
    if abs(len(a) - len(b)) > maks:
        return maks + 1
    prev = list(range(len(b) + 1))
    for i, ca in enumerate(a, 1):
        cur = [i]
        best = i
        for j, cb in enumerate(b, 1):
            v = min(prev[j] + 1, cur[j - 1] + 1, prev[j - 1] + (ca != cb))
            cur.append(v)
            best = min(best, v)
        if best > maks:
            return maks + 1
        prev = cur
    return prev[-1]

sering = [w for w, c in vocab.items() if c >= 30 and len(w) >= 5]
per_huruf = defaultdict(list)
for w in sering:
    per_huruf[w[0]].append(w)
kandidat = []
for w, c in vocab.items():
    if c == 1 and len(w) >= 5:
        maks = 2 if len(w) >= 8 else 1
        for cand in per_huruf.get(w[0], []):
            if cand != w and abs(len(cand) - len(w)) <= maks and lev(w, cand, maks) <= maks:
                kandidat.append((w, cand, sorted(vocab_dok[w])[0]))
                break
print("\n[D] KANDIDAT TYPO HURUF (kata 1x di korpus, jarak edit <=1-2 dari kata >=30x):", len(kandidat))
for w, cand, dok in sorted(kandidat)[:400]:
    print(f"   {w!r:24s} ~ {cand!r:22s} di {dok}")

# (e) string literal di kode sumber generator
def token_anomali(tok):
    if tok.lower() in {"youtube", "whatsapp", "iphone", "ppkn"}:
        return False
    a = any(c.isupper() for c in tok)
    b = any(c.islower() for c in tok)
    if not (a and b):
        return False
    if re.fullmatch(r"[A-ZÀ-Þ][a-zà-ÿ]+(?:['’][a-zà-ÿ]+)?", tok):
        return False
    return True

print("\n[E] ANOMALI DI STRING LITERAL KODE SUMBER generator/*.py + docs/*.js:")
n_sumber = 0
for path in sorted(glob.glob("generator/*.py")):
    try:
        tree = ast.parse(open(path, encoding="utf-8").read())
    except SyntaxError:
        continue
    strings = [n.value for n in ast.walk(tree)
               if isinstance(n, ast.Constant) and isinstance(n.value, str)]
    for s in strings:
        for m in TOKEN.finditer(s):
            if token_anomali(m.group(0)):
                print(f"   {path}: {m.group(0)!r}  konteks: {s[:90]!r}")
                n_sumber += 1
        for m in ULANG.finditer(s):
            print(f"   {path}: KATA-ULANG {m.group(0).lower()!r}  konteks: {s[:90]!r}")
            n_sumber += 1
        for m in TRIPLE.finditer(s):
            print(f"   {path}: TRIPLE {m.group(0)!r}  konteks: {s[:90]!r}")
            n_sumber += 1
for path in sorted(glob.glob("docs/*.js")):
    isi = open(path, encoding="utf-8").read()
    for m in TOKEN.finditer(isi):
        if token_anomali(m.group(0)) and m.group(0) not in {"PizZip"}:
            print(f"   {path}: {m.group(0)!r}")
            n_sumber += 1
if n_sumber == 0:
    print("   (tidak ada anomali)")
print("\nSelesai.")
