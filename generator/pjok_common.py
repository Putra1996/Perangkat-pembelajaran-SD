# -*- coding: utf-8 -*-
"""Data Capaian Pembelajaran (CP) PJOK resmi & helper penyusunan unit.
Sumber CP: Keputusan Kepala BSKAP Nomor 046/H/KR/2025.
"""
from docx_builder import make_tp

CP = {
    "A": {
        "Terampil Bergerak":
            "Mempraktikkan gerak fundamental dalam berbagai situasi; mengeksplorasi cara "
            "menggerakkan tubuh; memainkan benda dengan bagian tubuh dan dalam ruang yang berbeda.",
        "Belajar melalui Gerak":
            "Menaati peraturan untuk mengembangkan fair play; menerapkan strategi kerja sama "
            "dalam aktivitas jasmani.",
        "Bergaya Hidup Aktif":
            "Berpartisipasi dalam berbagai aktivitas jasmani dan mengeksplorasi manfaatnya.",
        "Memilih Hidup yang Menyehatkan":
            "Mengenali gaya hidup aktif dan sehat; mengenali manfaat komponen makanan bergizi "
            "seimbang; serta mengenali situasi dan potensi yang berisiko terhadap kesehatan dan "
            "keselamatan serta strategi mencari bantuan kepada orang dewasa terpercaya.",
    },
    "B": {
        "Terampil Bergerak":
            "Menghaluskan gerak fundamental dan menerapkannya dalam situasi gerak yang baru; "
            "menyesuaikan strategi gerak untuk mendapatkan capaian keterampilan gerak; dan "
            "memperagakan berbagai konsep gerak yang dapat diterapkan dalam rangkaian gerak.",
        "Belajar melalui Gerak":
            "Menerapkan strategi gerak sederhana dan memecahkan masalah gerak; menerapkan peraturan "
            "untuk menumbuhkan fair play di dalam berbagai aktivitas jasmani; dan berpartisipasi "
            "secara positif dalam kelompok atau tim di dalam berbagai aktivitas jasmani.",
        "Bergaya Hidup Aktif":
            "Berpartisipasi dalam berbagai aktivitas jasmani dan mengenali hal yang membuatnya menyenangkan.",
        "Memilih Hidup yang Menyehatkan":
            "Mengenali risiko kesehatan akibat gaya hidup dan berbagai aktivitas jasmani untuk "
            "pencegahannya; mengidentifikasi pola makan sehat dan bergizi seimbang sesuai rekomendasi "
            "kesehatan untuk menunjang aktivitas sehari-hari; dan mempraktikkan penanganan cedera "
            "ringan sesuai pemahaman tentang prinsip pertolongan pertama.",
    },
    "C": {
        "Terampil Bergerak":
            "Menyesuaikan keterampilan gerak di berbagai situasi; mentransfer strategi gerak yang "
            "sudah dikuasai ke dalam berbagai situasi gerak yang berbeda; dan menyelidiki konsep "
            "gerak untuk meningkatkan keterampilan.",
        "Belajar melalui Gerak":
            "Menguji efektivitas strategi gerak dalam berbagai situasi gerak; merancang peraturan "
            "alternatif dan modifikasi permainan untuk mendukung fair play dan partisipasi inklusif; "
            "dan menjalankan berbagai peran untuk mencapai keberhasilan kelompok atau tim di dalam "
            "berbagai aktivitas jasmani.",
        "Bergaya Hidup Aktif":
            "Menjelaskan pengaruh aktivitas jasmani teratur terhadap kesehatan; mengenali rekomendasi "
            "aktivitas jasmani dan mencegah perilaku sedenter (terlalu banyak duduk).",
        "Memilih Hidup yang Menyehatkan":
            "Menghubungkan gaya hidup, risiko kesehatan, dan pencegahannya; menjelaskan pola makan "
            "sehat berdasarkan informasi gizi; dan mempraktikkan penanganan cedera sedang sesuai "
            "prinsip pertolongan pertama.",
    },
}

PROFIL = ["Beriman & Bertakwa kepada Tuhan YME", "Berkebinekaan Global",
          "Gotong Royong", "Mandiri", "Bernalar Kritis", "Kreatif"]


def U(kode, nama, elemen, semester, wk, jp, pert, fase, skill, media,
      kegiatan, lkpd, asesmen):
    """Buat satu unit pembelajaran lengkap (TP dihasilkan otomatis dari elemen & materi)."""
    return {
        "kode": kode, "nama": nama, "elemen": elemen, "semester": semester,
        "wk": wk, "jp": jp, "pert": pert, "skill": skill, "media": media,
        "kegiatan": kegiatan, "lkpd": lkpd, "asesmen": asesmen,
        "tp": make_tp(elemen, skill, fase),
    }
