# -*- coding: utf-8 -*-
"""Runner Guru Kelas & KKA. Saat ini: Kelas I, Kelas II, Kelas III (Fase B,
termasuk IPAS dan Seni dan Budaya), dan Koding/KA Kelas V (Fase C).
Jalankan: python3 build_guru.py"""
import os
from docx_builder import generate_grade
from guru_kelas1_bi import GRADE1_BI, CP_BI
from guru_kelas1_mat import GRADE1_MAT, CP_MAT
from guru_kelas1_ppkn import GRADE1_PPKN, CP_PPKN
from guru_kelas2_bi import GRADE2_BI, CP_BI2
from guru_kelas2_mat import GRADE2_MAT, CP_MAT2
from guru_kelas2_ppkn import GRADE2_PPKN, CP_PPKN2
from guru_kelas2_seni import GRADE2_SENI, CP_SENI2
from guru_kelas3_bi import GRADE3_BI, CP_BI3
from guru_kelas3_mat import GRADE3_MAT, CP_MAT3
from guru_kelas3_ppkn import GRADE3_PPKN, CP_PPKN3
from guru_kelas3_ipas import GRADE3_IPAS, CP_IPAS3
from guru_kelas3_seni import GRADE3_SENI, CP_SENI3
from guru_kelas5_kka import GRADE5_KKA, CP_KKA5

OUT = os.path.join(os.path.dirname(__file__), "..", "output")
os.makedirs(OUT, exist_ok=True)

JOBS = [
    (GRADE1_BI, CP_BI, "GuruKelasI_BahasaIndonesia_TA2026-2027.docx"),
    (GRADE1_MAT, CP_MAT, "GuruKelasI_Matematika_TA2026-2027.docx"),
    (GRADE1_PPKN, CP_PPKN, "GuruKelasI_PendidikanPancasila_TA2026-2027.docx"),
    (GRADE2_BI, CP_BI2, "GuruKelasII_BahasaIndonesia_TA2026-2027.docx"),
    (GRADE2_MAT, CP_MAT2, "GuruKelasII_Matematika_TA2026-2027.docx"),
    (GRADE2_PPKN, CP_PPKN2, "GuruKelasII_PendidikanPancasila_TA2026-2027.docx"),
    (GRADE2_SENI, CP_SENI2, "GuruKelasII_SeniBudaya_TA2026-2027.docx"),
    (GRADE3_BI, CP_BI3, "GuruKelasIII_BahasaIndonesia_TA2026-2027.docx"),
    (GRADE3_MAT, CP_MAT3, "GuruKelasIII_Matematika_TA2026-2027.docx"),
    (GRADE3_PPKN, CP_PPKN3, "GuruKelasIII_PendidikanPancasila_TA2026-2027.docx"),
    (GRADE3_IPAS, CP_IPAS3, "GuruKelasIII_IPAS_TA2026-2027.docx"),
    (GRADE3_SENI, CP_SENI3, "GuruKelasIII_SeniBudaya_TA2026-2027.docx"),
    (GRADE5_KKA, CP_KKA5, "KelasV_KodingKA_TA2026-2027.docx"),
]

if __name__ == "__main__":
    for g, cp, name in JOBS:
        # validasi konsistensi JP
        total = sum(u["jp"] for u in g["units"])
        ganjil = sum(u["jp"] for u in g["units"] if u["semester"] == "Ganjil")
        genap = sum(u["jp"] for u in g["units"] if u["semester"] == "Genap")
        assert total == g["jp_tahun"], (name, total, g["jp_tahun"])
        assert ganjil == g["jp_tahun"] // 2 == genap, (name, ganjil, genap)
        assert len(g["sumatif"]) == 16, (name, len(g["sumatif"]))
        out = os.path.join(OUT, name)
        generate_grade(g, cp, out)
        print("OK:", out, f"(JP ganjil {ganjil} + genap {genap} = {total})")
