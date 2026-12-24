# -*- coding: utf-8 -*-
"""Build semua dokumen perangkat PJOK Kelas 1-6 (Kurikulum Merdeka, TA 2026/2027)."""
import os
from docx_builder import generate_grade, generate_prota_prosem, generate_jurnal, generate_bahan_lkpd
from pjok_common import CP
from grade1 import GRADE1
from grade2 import GRADE2
from grade3 import GRADE3
from grade4 import GRADE4
from grade5 import GRADE5
from grade6 import GRADE6

GRADES = {
    1: GRADE1,
    2: GRADE2,
    3: GRADE3,
    4: GRADE4,
    5: GRADE5,
    6: GRADE6,
}

OUT = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "output")

def main():
    os.makedirs(OUT, exist_ok=True)
    for kls, g in GRADES.items():
        path = os.path.join(OUT, f"PJOK_Kelas{g['kelas']}_TA2026-2027.docx")
        generate_grade(g, CP, path)
        print("OK:", path)
        path_pp = os.path.join(OUT, "PROTA-PROSEM_" + os.path.basename(path))
        generate_prota_prosem(g, CP, path_pp)
        print("OK:", path_pp)
        path_j = os.path.join(OUT, "JURNAL-MENGAJAR_" + os.path.basename(path))
        generate_jurnal(g, CP, path_j)
        print("OK:", path_j)
        path_b = os.path.join(OUT, "BAHAN-AJAR-LKPD_" + os.path.basename(path))
        generate_bahan_lkpd(g, CP, path_b)
        print("OK:", path_b)

if __name__ == "__main__":
    main()
