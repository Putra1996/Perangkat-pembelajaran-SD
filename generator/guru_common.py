# -*- coding: utf-8 -*-
"""Data CP resmi Guru Kelas (Fase A) & helper penyusunan unit.
Sumber CP: Keputusan Kepala BSKAP Nomor 046/H/KR/2025 (transkripsi dari
salinan resmi yang beredar; guru tetap wajib mencocokkan dengan dokumen
resmi satuan pendidikan/sekolah masing-masing).
JP intrakurikuler Kelas I (36 minggu, 1 JP = 35 menit):
Bahasa Indonesia 216 (6/mgg), Matematika 144 (4/mgg),
Pendidikan Pancasila 144 (4/mgg), Seni dan Budaya 108 (3/mgg).
IPAS baru dimulai kelas III. Alokasi P5 tidak termasuk JP di sini.
"""

PROFIL = ["Beriman & Bertakwa kepada Tuhan YME", "Berkebinekaan Global",
          "Gotong Royong", "Mandiri", "Bernalar Kritis", "Kreatif"]

CP_BI_A = {
    "Menyimak":
        "Memahami informasi dari teks nonsastra berbentuk teks aural (teks yang dibacakan "
        "dan/atau didengarkan) berupa percakapan yang berkaitan dengan diri, keluarga, "
        "dan/atau lingkungan sekitar; dan memahami pesan teks sastra berbentuk teks aural.",
    "Membaca dan Memirsa":
        "Membaca kata-kata sederhana dengan fasih dari bacaan dan/atau tayangan yang dipirsa "
        "tentang diri, keluarga, kesehatan, dan/atau lingkungan sekitar; dan memahami isi "
        "bacaan dan/atau tayangan yang dipirsa tentang diri, keluarga, kesehatan, dan/atau "
        "lingkungan sekitar.",
    "Berbicara dan Mempresentasikan":
        "Merespons dengan bertanya tentang sesuatu, menjawab, dan menanggapi komentar orang "
        "lain (teman, pendidik, dan/atau orang dewasa) dengan baik dan santun dalam suatu "
        "percakapan tentang diri, keluarga, kesehatan, dan/atau lingkungan sekitar; "
        "mengungkapkan perasaan dan gagasan secara lisan dengan atau tanpa bantuan gambar; "
        "dan menceritakan kembali isi berbagai tipe teks yang dibaca, dipirsa, atau didengar "
        "tentang diri, keluarga, kesehatan, dan/atau lingkungan sekitar.",
    "Menulis":
        "Menulis permulaan dengan benar di atas kertas dan/atau melalui media digital; "
        "mengembangkan tulisan tangan yang semakin baik; dan menulis berbagai tipe teks "
        "sederhana tentang diri, keluarga, dan/atau lingkungan sekitar dengan beberapa "
        "kalimat sederhana.",
}

CP_MAT_A = {
    "Bilangan":
        "Murid menunjukkan pemahaman dan memiliki intuisi bilangan (number sense) pada "
        "bilangan cacah sampai 100; membaca, menulis, menentukan nilai tempat, "
        "membandingkan, mengurutkan, serta melakukan komposisi (menyusun) dan dekomposisi "
        "(mengurai) bilangan; melakukan operasi penjumlahan dan pengurangan menggunakan "
        "benda-benda konkret yang banyaknya sampai 20; dan menunjukkan pemahaman pecahan "
        "sebagai bagian dari keseluruhan melalui konteks membagi sebuah benda atau kumpulan "
        "benda sama banyak (pecahan yang diperkenalkan adalah setengah dan seperempat).",
    "Aljabar":
        "Murid menunjukkan pemahaman makna simbol matematika “=” dalam suatu kalimat "
        "matematika yang terkait dengan penjumlahan dan pengurangan bilangan cacah sampai "
        "20 menggunakan gambar. Murid dapat mengenali, meniru, dan melanjutkan pola bukan "
        "bilangan (misalnya, gambar, warna, bunyi/suara).",
    "Pengukuran":
        "Murid membandingkan panjang dan berat benda secara langsung, dan membandingkan "
        "durasi waktu; mengukur dan mengestimasi panjang dan berat benda menggunakan "
        "satuan tidak baku.",
    "Geometri":
        "Murid mengenal berbagai bangun datar (segitiga, segiempat, segi banyak, lingkaran) "
        "dan bangun ruang (balok, kubus, kerucut, dan bola); melakukan komposisi "
        "(penyusunan) dan dekomposisi (penguraian) suatu bangun datar (segitiga, segiempat, "
        "dan segi banyak); dan menentukan posisi benda terhadap benda lain (kanan, kiri, "
        "depan, belakang, atas, bawah).",
    "Analisis Data dan Peluang":
        "Murid mengurutkan, menyortir, mengelompokkan, membandingkan, dan menyajikan data "
        "dari banyak benda dengan menggunakan turus dan piktogram paling banyak 4 kategori.",
}

CP_PPKN_A = {
    "Pancasila":
        "Mengenal bendera negara, lagu kebangsaan, simbol dan sila-sila Pancasila dalam "
        "lambang negara Garuda Pancasila dan simbol Pancasila beserta sila-sila Pancasila; "
        "menerapkan nilai-nilai Pancasila di lingkungan keluarga.",
    "UUD Negara Republik Indonesia Tahun 1945":
        "Mengenal aturan di lingkungan keluarga; menunjukkan dan menceritakan sikap "
        "mematuhi aturan di lingkungan keluarga.",
    "Bhinneka Tunggal Ika":
        "Mengenal semboyan Bhinneka Tunggal Ika; mengidentifikasi dan menghargai identitas "
        "dirinya sesuai dengan jenis kelamin, hobi, bahasa, serta agama dan kepercayaan di "
        "lingkungan sekitar.",
    "Negara Kesatuan Republik Indonesia":
        "Mengenal karakteristik lingkungan tempat tinggal dan sekolah, sebagai bagian dari "
        "wilayah Negara Kesatuan Republik Indonesia; menceritakan dan mempraktikkan bekerja "
        "sama menjaga lingkungan sekitar dalam keberagaman.",
}


def UU(kode, nama, elemen, semester, wk, jp, pert, media, tp, inti, tugas,
       amati, ase, pemantik):
    """Buat satu unit Guru Kelas. TP ditulis eksplisit (3 TP).
    inti: langkah inti spesifik. amati: daftar (aspek, deskripsi) -> dinomor otomatis.
    ase: (sikap, keterampilan, pengetahuan)."""
    keg = {
        "pendahuluan": [
            "Berbaris/berduduk rapi, salam, doa, dan cek kehadiran; guru menanamkan fokus "
            "belajar (Mindful).",
            f"Tanya jawab pemantik: \"{pemantik}\"",
            "Guru menyampaikan tujuan pembelajaran dan kegiatan yang akan dilakukan.",
        ],
        "inti": list(inti),
        "penutup": [
            "Siswa bersama guru menyimpulkan materi hari ini dengan bahasa sendiri.",
            "Guru memberi umpan balik, penguatan positif, dan pengingat tugas rumah bila ada.",
            "Doa penutup dan salam; siswa merapikan alat/buku dengan tertib.",
        ],
    }
    lkpd = {
        "petunjuk": "Kerjakan bersama guru/teman sebangku. Centang (✔) yang sudah dilakukan.",
        "tugas": list(tugas),
        "pengamatan": [[str(i + 1), a, d] for i, (a, d) in enumerate(amati)],
    }
    return {
        "kode": kode, "nama": nama, "elemen": elemen, "semester": semester,
        "wk": wk, "jp": jp, "pert": pert, "media": media, "tp": list(tp),
        "kegiatan": keg, "lkpd": lkpd,
        "asesmen": {"sikap": ase[0], "keterampilan": ase[1], "pengetahuan": ase[2]},
    }


def pg(sem, elemen, indikator, soal, opsi, kunci, pedoman):
    return {"sem": sem, "elemen": elemen, "indikator": indikator,
            "bentuk": "Pilihan Ganda", "soal": soal, "opsi": opsi,
            "kunci": kunci, "pedoman": pedoman}


def kn(sem, elemen, indikator, soal, kunci, pedoman, bentuk="Uraian/Kinerja"):
    return {"sem": sem, "elemen": elemen, "indikator": indikator,
            "bentuk": bentuk, "soal": soal, "kunci": kunci, "pedoman": pedoman}
