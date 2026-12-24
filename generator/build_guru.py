# -*- coding: utf-8 -*-
"""Runner Guru Kelas, PAI, Bahasa Inggris, Muatan Lokal Bahasa Jawa, Kokurikuler & KKA.
Saat ini: Guru Kelas I-IV (Fase A/B), Guru Kelas V-VI (Fase C), PAI Kelas I-VI,
Bahasa Inggris Kelas III-VI, Muatan Lokal Bahasa Jawa Kelas I-VI, Kokurikuler
Kelas I-VI, dan Koding/KA Kelas V-VI.
Jalankan: python3 build_guru.py"""
import os
from docx_builder import generate_grade, generate_prota_prosem, generate_jurnal, generate_bahan_lkpd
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
from guru_kelas4_bi import GRADE4_BI, CP_BI4
from guru_kelas4_mat import GRADE4_MAT, CP_MAT4
from guru_kelas4_ppkn import GRADE4_PPKN, CP_PPKN4
from guru_kelas4_ipas import GRADE4_IPAS, CP_IPAS4
from guru_kelas4_seni import GRADE4_SENI, CP_SENI4
from guru_kelas6_kka import GRADE6_KKA, CP_KKA6
from guru_kelas5_bi import GRADE5_BI, CP_BI5
from guru_kelas5_mat import GRADE5_MAT, CP_MAT5
from guru_kelas5_ppkn import GRADE5_PPKN, CP_PPKN5
from guru_kelas5_ipas import GRADE5_IPAS, CP_IPAS5
from guru_kelas5_seni import GRADE5_SENI, CP_SENI5
from guru_kelas6_bi import GRADE6_BI, CP_BI6
from guru_kelas6_mat import GRADE6_MAT, CP_MAT6
from guru_kelas6_ppkn import GRADE6_PPKN, CP_PPKN6
from guru_kelas6_ipas import GRADE6_IPAS, CP_IPAS6
from guru_kelas6_seni import GRADE6_SENI, CP_SENI6
from guru_kelas1_seni import GRADE1_SENI, CP_SENI1
from guru_kelas1_pai import GRADE1_PAI, CP_PAI1
from guru_kelas2_pai import GRADE2_PAI, CP_PAI2
from guru_kelas3_pai import GRADE3_PAI, CP_PAI3
from guru_kelas4_pai import GRADE4_PAI, CP_PAI4
from guru_kelas5_pai import GRADE5_PAI, CP_PAI5
from guru_kelas6_pai import GRADE6_PAI, CP_PAI6
from bahasa_inggris_kelas3 import GRADE3_ING, CP_ING3
from bahasa_inggris_kelas4 import GRADE4_ING, CP_ING4
from bahasa_inggris_kelas5 import GRADE5_ING, CP_ING5
from bahasa_inggris_kelas6 import GRADE6_ING, CP_ING6
from bahasa_jawa_kelas1 import GRADE1_JAWA, CP_JAWA1
from bahasa_jawa_kelas2 import GRADE2_JAWA, CP_JAWA2
from bahasa_jawa_kelas3 import GRADE3_JAWA, CP_JAWA3
from bahasa_jawa_kelas4 import GRADE4_JAWA, CP_JAWA4
from bahasa_jawa_kelas5 import GRADE5_JAWA, CP_JAWA5
from bahasa_jawa_kelas6 import GRADE6_JAWA, CP_JAWA6
from kokurikuler_kelas1 import GRADE1_KOKU, CP_KOKU1
from kokurikuler_kelas2 import GRADE2_KOKU, CP_KOKU2
from kokurikuler_kelas3 import GRADE3_KOKU, CP_KOKU3
from kokurikuler_kelas4 import GRADE4_KOKU, CP_KOKU4
from kokurikuler_kelas5 import GRADE5_KOKU, CP_KOKU5
from kokurikuler_kelas6 import GRADE6_KOKU, CP_KOKU6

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
    (GRADE4_BI, CP_BI4, "GuruKelasIV_BahasaIndonesia_TA2026-2027.docx"),
    (GRADE4_MAT, CP_MAT4, "GuruKelasIV_Matematika_TA2026-2027.docx"),
    (GRADE4_PPKN, CP_PPKN4, "GuruKelasIV_PendidikanPancasila_TA2026-2027.docx"),
    (GRADE4_IPAS, CP_IPAS4, "GuruKelasIV_IPAS_TA2026-2027.docx"),
    (GRADE4_SENI, CP_SENI4, "GuruKelasIV_SeniBudaya_TA2026-2027.docx"),
    (GRADE6_KKA, CP_KKA6, "KelasVI_KodingKA_TA2026-2027.docx"),
    (GRADE5_BI, CP_BI5, "GuruKelasV_BahasaIndonesia_TA2026-2027.docx"),
    (GRADE5_MAT, CP_MAT5, "GuruKelasV_Matematika_TA2026-2027.docx"),
    (GRADE5_PPKN, CP_PPKN5, "GuruKelasV_PendidikanPancasila_TA2026-2027.docx"),
    (GRADE5_IPAS, CP_IPAS5, "GuruKelasV_IPAS_TA2026-2027.docx"),
    (GRADE5_SENI, CP_SENI5, "GuruKelasV_SeniBudaya_TA2026-2027.docx"),
    (GRADE6_BI, CP_BI6, "GuruKelasVI_BahasaIndonesia_TA2026-2027.docx"),
    (GRADE6_MAT, CP_MAT6, "GuruKelasVI_Matematika_TA2026-2027.docx"),
    (GRADE6_PPKN, CP_PPKN6, "GuruKelasVI_PendidikanPancasila_TA2026-2027.docx"),
    (GRADE6_IPAS, CP_IPAS6, "GuruKelasVI_IPAS_TA2026-2027.docx"),
    (GRADE6_SENI, CP_SENI6, "GuruKelasVI_SeniBudaya_TA2026-2027.docx"),
    (GRADE1_SENI, CP_SENI1, "GuruKelasI_SeniBudaya_TA2026-2027.docx"),
    (GRADE1_PAI, CP_PAI1, "GuruKelasI_PAI_TA2026-2027.docx"),
    (GRADE2_PAI, CP_PAI2, "GuruKelasII_PAI_TA2026-2027.docx"),
    (GRADE3_PAI, CP_PAI3, "GuruKelasIII_PAI_TA2026-2027.docx"),
    (GRADE4_PAI, CP_PAI4, "GuruKelasIV_PAI_TA2026-2027.docx"),
    (GRADE5_PAI, CP_PAI5, "GuruKelasV_PAI_TA2026-2027.docx"),
    (GRADE6_PAI, CP_PAI6, "GuruKelasVI_PAI_TA2026-2027.docx"),
    (GRADE3_ING, CP_ING3, "GuruKelasIII_BahasaInggris_TA2026-2027.docx"),
    (GRADE4_ING, CP_ING4, "GuruKelasIV_BahasaInggris_TA2026-2027.docx"),
    (GRADE5_ING, CP_ING5, "GuruKelasV_BahasaInggris_TA2026-2027.docx"),
    (GRADE6_ING, CP_ING6, "GuruKelasVI_BahasaInggris_TA2026-2027.docx"),
    (GRADE1_JAWA, CP_JAWA1, "GuruKelasI_BahasaJawa_TA2026-2027.docx"),
    (GRADE2_JAWA, CP_JAWA2, "GuruKelasII_BahasaJawa_TA2026-2027.docx"),
    (GRADE3_JAWA, CP_JAWA3, "GuruKelasIII_BahasaJawa_TA2026-2027.docx"),
    (GRADE4_JAWA, CP_JAWA4, "GuruKelasIV_BahasaJawa_TA2026-2027.docx"),
    (GRADE5_JAWA, CP_JAWA5, "GuruKelasV_BahasaJawa_TA2026-2027.docx"),
    (GRADE6_JAWA, CP_JAWA6, "GuruKelasVI_BahasaJawa_TA2026-2027.docx"),
    (GRADE1_KOKU, CP_KOKU1, "GuruKelasI_Kokurikuler_TA2026-2027.docx"),
    (GRADE2_KOKU, CP_KOKU2, "GuruKelasII_Kokurikuler_TA2026-2027.docx"),
    (GRADE3_KOKU, CP_KOKU3, "GuruKelasIII_Kokurikuler_TA2026-2027.docx"),
    (GRADE4_KOKU, CP_KOKU4, "GuruKelasIV_Kokurikuler_TA2026-2027.docx"),
    (GRADE5_KOKU, CP_KOKU5, "GuruKelasV_Kokurikuler_TA2026-2027.docx"),
    (GRADE6_KOKU, CP_KOKU6, "GuruKelasVI_Kokurikuler_TA2026-2027.docx"),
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
        out_pp = os.path.join(OUT, "PROTA-PROSEM_" + name)
        generate_prota_prosem(g, cp, out_pp)
        print("OK:", out_pp)
        out_j = os.path.join(OUT, "JURNAL-MENGAJAR_" + name)
        generate_jurnal(g, cp, out_j)
        print("OK:", out_j)
        out_b = os.path.join(OUT, "BAHAN-AJAR-LKPD_" + name)
        generate_bahan_lkpd(g, cp, out_b)
        print("OK:", out_b)
