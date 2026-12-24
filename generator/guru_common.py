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


CP_SENI_A = {
    "Seni Musik":
        "Mengalami (Experiencing): Mengenali unsur-unsur musik (nada dan irama) menggunakan "
        "anggota tubuh maupun alat musik. "
        "Merefleksikan (Reflecting): Melakukan umpan balik mengenai praktik bermain musik "
        "diri sendiri atau orang lain menggunakan bahasa sehari-hari. "
        "Berpikir dan Bekerja Artistik (Thinking and Working Artistically): Menirukan pola "
        "irama dan nada menggunakan alat musik ritmis atau melodis; mengenali ragam alat "
        "musik dan bunyi yang dihasilkan; mengenali cara memainkan dan membersihkan "
        "instrumen/alat musik. "
        "Menciptakan (Creating): Membuat pola irama menggunakan anggota tubuh atau alat "
        "musik ritmis yang tersedia di lingkungan sekitar.",
    "Seni Rupa":
        "Mengalami (Experiencing): Mengenali dan menyebutkan unsur-unsur rupa dalam "
        "benda-benda di sekitar/karya seni rupa. "
        "Merefleksikan (Reflecting): Merefleksikan dan mengapresiasi karya diri sendiri. "
        "Berpikir dan Bekerja Artistik (Thinking and Working Artistically): Mengenali dan "
        "menguji coba alat dan/atau bahan yang dimiliki. "
        "Menciptakan (Making/Creating): Membuat karya seni rupa berdasarkan pengalaman "
        "dan hasil pengamatan terhadap lingkungan sekitar. "
        "Berdampak (Impacting): Menghasilkan karya seni rupa yang berdampak pada perasaan "
        "dirinya.",
    "Seni Tari":
        "Mengalami (Experiencing): Mengenal bentuk tari sebagai media komunikasi serta "
        "mengembangkan kesadaran diri dalam bereksplorasi unsur utama tari meliputi gerak, "
        "ruang, tenaga, waktu, gerak di tempat dan gerak berpindah. "
        "Merefleksikan (Reflecting): Mengidentifikasi unsur utama tari meliputi gerak, "
        "ruang, tenaga, waktu, gerak di tempat dan gerak berpindah, serta mengemukakan "
        "pencapaian diri secara lisan, tulisan, dan kinestetik. "
        "Berpikir dan Bekerja Artistik (Thinking and Working Artistically): Meragakan "
        "hasil gerak berdasarkan etika sebagai penampil dan penonton dengan keyakinan dan "
        "percaya diri saat mengekspresikan ide, perasaan kepada penonton atau lingkungan "
        "sekitar. "
        "Menciptakan (Creating): Mengembangkan unsur utama tari (gerak, ruang, waktu, dan "
        "tenaga), gerak di tempat, dan gerak berpindah untuk membuat gerak sederhana yang "
        "memiliki kesatuan gerak yang indah. "
        "Berdampak (Impacting): Menerima proses pembelajaran sehingga tumbuh rasa ingin "
        "tahu dan dapat menunjukkan antusiasme yang berdampak pada kemampuan diri dalam "
        "menyelesaikan aktivitas pembelajaran tari.",
    "Seni Teater":
        "Mengalami (Experiencing): Mengamati, merespons, meniru gerak tubuh dan suara "
        "sebagai media untuk mengomunikasikan emosi. "
        "Merefleksikan (Reflecting): Mengenali pengalaman dan emosi selama proses "
        "berseni teater serta menceritakan sebuah karya dengan kosakata sehari-hari. "
        "Berpikir dan Bekerja Artistik (Thinking and Working Artistically): Mengenal "
        "jenis-jenis properti/alat bantu yang dapat mendukung cerita/permainan peran. "
        "Menciptakan (Creating): Mengeksplorasi beragam peran mengenai tokoh di sekitar "
        "atau rekaan, dan memainkan sebuah lakon pertunjukan. "
        "Berdampak (Impacting): Memainkan gerak dan lagu sesuai arahan dari pendidik.",
}


CP_BI_B = {
    "Menyimak":
        "Memahami ide pokok suatu informasi dari teks nonsastra berbentuk teks aural "
        "(teks yang dibacakan dan/atau didengarkan); dan memahami isi teks sastra "
        "berbentuk teks aural.",
    "Membaca dan Memirsa":
        "Membaca kata-kata baru dengan fasih dari bacaan dan/atau tayangan yang dipirsa; "
        "dan memahami ide pokok, ide pendukung, pesan, dan informasi dalam teks sastra "
        "dan nonsastra berbentuk cetak dan/atau elektronik.",
    "Berbicara dan Mempresentasikan":
        "Menyajikan pendapat dengan pilihan kata dan sikap tubuh/gestur yang sesuai, "
        "menggunakan volume dan intonasi yang tepat sesuai konteks; menanggapi diskusi "
        "sesuai tata cara; dan menceritakan kembali isi dan/atau informasi dari berbagai "
        "tipe teks yang dibaca, dipirsa, atau didengar.",
    "Menulis":
        "Menulis berbagai tipe teks sederhana dengan rangkaian kalimat yang beragam; "
        "dan menggunakan kaidah kebahasaan dan kosakata baru yang memiliki makna "
        "denotatif untuk menulis teks sesuai dengan konteks.",
}

CP_MAT_B = {
    "Bilangan":
        "Memiliki pemahaman dan intuisi bilangan (number sense) pada bilangan cacah "
        "sampai 10.000; membaca, menulis, membandingkan, dan mengurutkan bilangan; "
        "menentukan dan menggunakan nilai tempat; melakukan komposisi dan dekomposisi "
        "bilangan cacah sampai 10.000. Murid dapat melakukan dan menyelesaikan masalah "
        "operasi bilangan penjumlahan dan pengurangan bilangan cacah sampai 1.000; "
        "melakukan dan menyelesaikan masalah operasi perkalian dan pembagian bilangan "
        "cacah sampai 100 dengan bantuan benda konkret, gambar dan simbol; mengenal "
        "kelipatan dan faktor. Murid dapat melakukan perbandingan dan pengurutan pecahan "
        "dengan pembilang satu dan antar pecahan dengan penyebut yang sama; mengenal dan "
        "dapat menerapkan pecahan senilai, memiliki intuisi pecahan dan desimal, serta "
        "dapat menentukan pecahan sebagai desimal dan persen.",
    "Aljabar":
        "Menemukan nilai yang tidak diketahui dalam kalimat matematika penjumlahan dan "
        "pengurangan sampai 100; mengenali dan mengembangkan pola gambar dan pola "
        "bilangan.",
    "Pengukuran":
        "Mengukur panjang dan berat benda menggunakan satuan baku; menentukan hubungan "
        "antar-satuan baku panjang (cm, m) dan antar-satuan berat (g, kg); serta "
        "mengukur dan mengestimasi luas dan volume menggunakan satuan tidak baku dan "
        "satuan baku berupa bilangan cacah.",
    "Geometri":
        "Mendeskripsikan ciri berbagai bentuk bangun datar (segiempat, segitiga, segi "
        "banyak); menyusun (komposisi) dan mengurai (dekomposisi) berbagai bangun datar "
        "dengan lebih dari satu cara jika memungkinkan.",
    "Analisis Data dan Peluang":
        "Mengurutkan, membandingkan, menyajikan, menganalisis dan menginterpretasi data "
        "dalam bentuk tabel, diagram gambar, piktogram, dan diagram batang (skala satu "
        "satuan).",
}

CP_PPKN_B = {
    "Pancasila":
        "Mengidentifikasi makna sila-sila Pancasila, dan penerapannya dalam kehidupan "
        "sehari-hari; mengenal karakter para perumus Pancasila; menunjukkan sikap "
        "bangga menjadi anak Indonesia yang memiliki bahasa Indonesia sebagai bahasa "
        "persatuan di lingkungan sekitar.",
    "UUD Negara Republik Indonesia Tahun 1945":
        "Mengidentifikasi dan melaksanakan aturan di sekolah dan lingkungan tempat "
        "tinggal; mengidentifikasi dan menerapkan hak yang didapat dan kewajiban "
        "sebagai anggota keluarga dan sebagai warga sekolah.",
    "Bhinneka Tunggal Ika":
        "Membedakan dan menghargai identitas, keluarga, dan teman-temannya sesuai "
        "budaya, suku bangsa, bahasa, agama dan kepercayaannya di lingkungan sekitar.",
    "Negara Kesatuan Republik Indonesia":
        "Mengidentifikasi lingkungan tempat tinggal (RT, RW, desa atau kelurahan, dan "
        "kecamatan) sebagai bagian dari wilayah Negara Kesatuan Republik Indonesia; "
        "menunjukkan perilaku bekerjasama dalam berbagai bentuk keberagaman suku "
        "bangsa, sosial, dan budaya di Indonesia yang terikat persatuan dan kesatuan "
        "di lingkungan sekitar.",
}

CP_IPAS_B = {
    "Pemahaman IPAS":
        "Di akhir Fase B, murid memahami karakteristik makhluk hidup, wujud zat dan "
        "perubahannya, energi dan perubahannya, listrik dan magnet, gaya, pergantian "
        "waktu, cuaca dan musim, interaksi sosial, letak geografis, serta keragaman "
        "bentang alam, sosial, budaya, dan ekonomi. Di kelas III fokus diarahkan pada: "
        "bentuk dan fungsi pancaindra; siklus hidup makhluk hidup dan upaya "
        "pelestariannya; perubahan wujud zat serta sumber dan bentuk energi dalam "
        "kehidupan sehari-hari (tingkat pengenalan); peran, tugas, dan tanggung jawab "
        "serta interaksi sosial di sekitar rumah dan sekolah; letak kota/kabupaten dan "
        "provinsi tempat tinggal melalui peta konvensional atau digital.",
    "Keterampilan Proses":
        "Keterampilan ilmiah yang digunakan untuk membelajarkan Pemahaman IPAS, "
        "mencakup: mengamati; mempertanyakan dan memprediksi; merencanakan dan "
        "melakukan penyelidikan; memproses, menganalisis data dan informasi; "
        "mengevaluasi dan refleksi; serta mengomunikasikan hasil. Keterampilan proses "
        "bukan urutan langkah yang kaku, melainkan siklus dinamis yang disesuaikan "
        "dengan perkembangan murid, dan disampaikan terintegrasi dengan Pemahaman IPAS.",
}

CP_SENI_B = {
    "Seni Musik":
        "Mengalami (Experiencing): Mengenali nada dan pola irama menggunakan anggota "
        "tubuh maupun alat musik. "
        "Merefleksikan (Reflecting): Melakukan umpan balik mengenai praktik bermusik "
        "diri sendiri atau orang lain menggunakan istilah musik. "
        "Berpikir dan Bekerja Artistik (Thinking and Working Artistically): Menirukan "
        "pola irama dan melodi menggunakan alat musik ritmis atau melodis; menyebutkan "
        "karakteristik ragam alat musik dan bunyi yang dihasilkan; mengetahui cara "
        "memainkan dan merawat alat musik. "
        "Menciptakan (Creating): Membuat bunyi menggunakan anggota tubuh atau alat "
        "musik ritmis dan melodis yang tersedia di lingkungan sekitar. "
        "Berdampak (Impacting): Menunjukkan minat dalam kegiatan bermusik.",
    "Seni Rupa":
        "Mengalami (Experiencing): Mengidentifikasi unsur rupa dan prinsip desain "
        "dalam benda-benda di sekitar/karya seni rupa. "
        "Merefleksikan (Reflecting): Merefleksikan dan mengapresiasi karya diri sendiri "
        "dan teman sekelas menggunakan kosa kata seni rupa yang sesuai. "
        "Berpikir dan Bekerja Artistik (Thinking and Working Artistically): Mengenali "
        "dan menguji coba alat dan/atau bahan yang dimiliki serta prosedur "
        "penggunaannya. "
        "Menciptakan (Making/Creating): Membuat karya seni rupa berdasarkan pengalaman "
        "dan hasil pengamatan terhadap lingkungan sekitar. "
        "Berdampak (Impacting): Menghasilkan karya seni rupa yang berdampak pada "
        "perasaan atau mewakili harapannya.",
    "Seni Tari":
        "Mengalami (Experiencing): Mengamati bentuk penyajian tari berdasarkan latar "
        "belakang serta mengeksplorasi unsur utama tari sesuai level gerak, dan "
        "perubahan arah hadap. "
        "Merefleksikan (Reflecting): Mengidentifikasi unsur utama tari sesuai level "
        "gerak, dan perubahan arah hadap, serta menilai pencapaian diri saat melakukan "
        "aktivitas pembelajaran tari. "
        "Menciptakan (Creating): Mengembangkan gerak dengan unsur utama tari, level, "
        "dan perubahan arah hadap; mengembangkan gerak tari yang memiliki kesatuan "
        "gerak yang indah sesuai level dan perubahan arah hadap yang harmonis.",
    "Seni Teater":
        "Mengalami (Experiencing): Mengenal teknik dasar akting (pemeranan) melalui "
        "proses meniru (mimesis), mengenal gerak tubuh, suara/vokal sesuai tokoh/peran "
        "atau perilaku objek sekitar. "
        "Merefleksikan (Reflecting): Mengenali lingkungan sekitarnya dan pengalaman "
        "dalam bermain teater. "
        "Menciptakan (Creating): Mengamati berbagai peran, mengenal tokoh di sekitar, "
        "dan memainkan sebuah lakon dalam cerita. "
        "Berdampak (Impacting): Mengenal bentuk lakon dalam bermain teater.",
}

CP_KKA_C = {
    "Berpikir Komputasional":
        "Pada akhir Fase C, murid memahami permasalahan sederhana dalam kehidupan "
        "sehari-hari, menerapkan pemecahan masalah secara sistematis, serta menuliskan "
        "instruksi logis dan terstruktur menggunakan sekumpulan kosakata atau simbol. "
        "Berpikir komputasional mencakup dekomposisi, abstraksi, identifikasi pola, "
        "dan perancangan algoritma untuk merumuskan solusi yang dapat dijalankan "
        "manusia atau mesin.",
    "Algoritma Pemrograman":
        "Membaca dan menulis instruksi yang logis, sistematis, bertahap, dan linier "
        "berdasarkan paradigma pemrograman yang meningkat secara berjenjang; pada "
        "jenjang SD dilaksanakan antara lain melalui unplugged (tanpa perangkat), "
        "plugged dengan blok kode, dan/atau internet-based sesuai kesiapan sekolah.",
    "Literasi Digital":
        "Kecakapan bermedia digital yang berfokus pada produksi dan diseminasi konten "
        "dengan memahami etika dan keamanan digital.",
    "Analisis Data":
        "Menstrukturkan, menginput, memproses (menganalisis, menyimpulkan, memutuskan, "
        "memprediksi), dan menyajikan data secara bermakna.",
    "Literasi dan Etika Kecerdasan Artifisial":
        "Pada akhir Fase C, murid memahami konsep dasar KA sederhana, mengetahui "
        "perbedaan antara mesin cerdas dan mesin non-cerdas, serta etika dasar "
        "penggunaan KA seperti empati dan tidak menyakiti orang lain.",
    "Pemanfaatan dan Pengembangan Kecerdasan Artifisial":
        "Kemampuan memanfaatkan KA untuk penyelesaian masalah dan peningkatan "
        "efisiensi dalam kehidupan nyata, serta menciptakan dan memperbaiki sistem KA "
        "sederhana sesuai usia jenjang SD.",
}


CP_BI_C = {
    "Menyimak":
        "Menganalisis informasi dari teks nonsastra berbentuk teks aural (teks yang "
        "dibacakan dan/atau didengarkan); dan menganalisis isi teks sastra berbentuk "
        "teks aural.",
    "Membaca dan Memirsa":
        "Membaca kata-kata dengan berbagai pola kombinasi huruf dengan fasih dari "
        "bacaan dan/atau tayangan yang dipirsa; dan menganalisis informasi serta "
        "nilai-nilai dalam teks sastra dan nonsastra berwujud teks visual dan/atau "
        "audiovisual.",
    "Berbicara dan Mempresentasikan":
        "Mempresentasikan gagasan dari berbagai tipe teks dengan efektif dan santun; "
        "dan menyampaikan perasaan berdasarkan fakta, imajinasi (dari diri sendiri dan "
        "orang lain) secara indah dan menarik dalam bentuk teks sastra dengan "
        "penggunaan kosakata secara kreatif.",
    "Menulis":
        "Menulis berbagai tipe teks sederhana berdasarkan gagasan, hasil pengamatan, "
        "pengalaman, dan/atau imajinasi dengan rangkaian kalimat kompleks secara "
        "kreatif, menarik, dan/atau indah; dan menggunakan kaidah kebahasaan dan "
        "kosakata baru yang memiliki makna denotatif dan konotatif.",
}

CP_MAT_C = {
    "Bilangan":
        "Menunjukkan pemahaman dan intuisi bilangan (number sense) pada bilangan cacah "
        "sampai 1.000.000; membaca, menulis, menentukan nilai tempat, membandingkan, "
        "mengurutkan, melakukan komposisi dan dekomposisi bilangan; menyelesaikan "
        "masalah yang berkaitan dengan uang; melakukan penjumlahan, pengurangan, "
        "perkalian, dan pembagian bilangan cacah; serta menyelesaikan masalah yang "
        "berkaitan dengan KPK dan FPB. Murid dapat membandingkan dan mengurutkan "
        "berbagai pecahan termasuk pecahan campuran, melakukan operasi penjumlahan dan "
        "pengurangan pecahan, serta melakukan operasi perkalian dan pembagian pecahan "
        "dengan bilangan asli; mengubah pecahan menjadi berbagai bentuk pecahan lain, "
        "serta membandingkan dan mengurutkan bilangan desimal (satu angka di belakang "
        "koma).",
    "Aljabar":
        "Menemukan nilai yang belum diketahui dalam kalimat matematika yang melibatkan "
        "penjumlahan, pengurangan, perkalian, dan pembagian pada bilangan cacah dengan "
        "menggunakan sifat-sifat bilangan dan operasinya.",
    "Pengukuran":
        "Menentukan keliling dan luas berbagai bentuk bangun datar (segitiga, segiempat, "
        "dan segi banyak) serta gabungannya; menghitung durasi waktu dan mengukur besar "
        "sudut pada bangun datar atau yang dibentuk dari dua garis berpotongan; "
        "menentukan volume bangun ruang dan luas permukaan bangun ruang.",
    "Geometri":
        "Mengklasifikasi berbagai bangun datar sesuai dengan ciri-cirinya dan "
        "membandingkan berbagai bentuk bangun ruang; menghubungkan bangun ruang "
        "sederhana (kubus dan balok) dengan jaring-jaringnya; mengonstruksi dan mengurai "
        "bangun ruang dan gabungannya serta mengenali visualisasi spasial; menentukan "
        "lokasi pada peta yang menggunakan sistem berpetak.",
    "Analisis Data dan Peluang":
        "Mengurutkan, membandingkan, menyajikan, dan menganalisis data banyak benda dan "
        "data hasil pengukuran dalam bentuk gambar, piktogram, diagram batang, dan "
        "tabel frekuensi untuk mendapatkan informasi; menentukan kejadian dengan "
        "kemungkinan yang lebih besar atau lebih kecil dalam suatu percobaan acak.",
}

CP_PPKN_C = {
    "Pancasila":
        "Memahami kronologi sejarah kelahiran Pancasila; meneladani sikap para perumus "
        "Pancasila dan menerapkan di lingkungan masyarakat; menghubungkan sila-sila "
        "dalam Pancasila sebagai suatu kesatuan yang utuh; menguraikan makna "
        "nilai-nilai Pancasila sebagai dasar negara, dan pandangan hidup bangsa.",
    "UUD Negara Republik Indonesia Tahun 1945":
        "Mengimplementasikan bentuk-bentuk norma, hak, dan kewajiban dalam "
        "kedudukannya sebagai warga negara; mengenal Pembukaan Undang-Undang Dasar "
        "Negara Republik Indonesia tahun 1945; mempraktikkan musyawarah untuk membuat "
        "kesepakatan dan aturan bersama, serta menerapkannya dalam lingkungan keluarga "
        "dan sekolah.",
    "Bhinneka Tunggal Ika":
        "Menyajikan hasil identifikasi sikap menghormati, menjaga, dan melestarikan "
        "keberagaman budaya sesuai semboyan Bhinneka Tunggal Ika di lingkungan sekitar; "
        "menghargai keberagaman suku bangsa, agama dan kepercayaan, ras, dan "
        "antargolongan (tindak lanjut Fase B).",
    "Negara Kesatuan Republik Indonesia":
        "Mengenal wilayahnya dalam konteks kabupaten/kota, dan provinsi sebagai bagian "
        "dari wilayah Negara Kesatuan Republik Indonesia; menunjukkan perilaku gotong "
        "royong untuk menjaga persatuan di lingkungan sekolah dan sekitar sebagai "
        "wujud bela negara.",
}

CP_IPAS_C = {
    "Pemahaman IPAS":
        "Merefleksikan sistem organ tubuh manusia yang dikaitkan dengan cara menjaga "
        "kesehatan tubuhnya; menganalisis hubungan antar komponen biotik dan abiotik, "
        "serta pengaruhnya terhadap ekosistem; menjelaskan fenomena gelombang bunyi "
        "dan cahaya dalam kehidupan sehari-hari; menghasilkan upaya penghematan "
        "energi, serta pemanfaatan sumber energi alternatif dari sumber daya yang ada "
        "di sekitarnya sebagai upaya mitigasi perubahan iklim; menjelaskan sistem tata "
        "surya, serta kaitannya dengan rotasi dan revolusi bumi; menjelaskan letak dan "
        "kondisi geografis negara Indonesia dengan menggunakan peta konvensional/"
        "digital. Fokus Kelas V: sistem organ tubuh (pernapasan, pencernaan, peredaran "
        "darah pengenalan), cahaya dan bunyi, ekosistem dan jejak air, peta Indonesia, "
        "sejarah tempat tinggal.",
    "Keterampilan Proses":
        "Mampu menerapkan keterampilan proses secara lebih mandiri: mengamati fenomena "
        "dan mencatat persamaan-perbedaannya; mempertanyakan dan memprediksi dengan "
        "panduan pendidik; merencanakan dan melakukan penyelidikan, termasuk observasi "
        "dengan alat bantu pengukuran sederhana; memproses serta menganalisis data "
        "dalam tabel dan grafik serta membandingkan dengan prediksi berdasarkan bukti; "
        "mengevaluasi dan merefleksi penyelidikan serta memberikan saran perbaikan; "
        "mengomunikasikan hasil penyelidikan secara utuh yang ditunjang argumen dalam "
        "berbagai media.",
}

CP_SENI_C = {
    "Seni Musik":
        "Mengalami (Experiencing): Mengenali dan menerapkan unsur-unsur musik (nada, "
        "irama dan unsur alternatif untuk menghasilkan bunyi instrumen/alat musik). "
        "Merefleksikan (Reflecting): Melakukan umpan balik mengenai praktik bermusik "
        "diri sendiri atau orang lain menggunakan istilah musik yang tepat. "
        "Berpikir dan Bekerja Artistik (Thinking and Working Artistically): Mengeksplorasi "
        "material yang tersedia di lingkungan untuk menghasilkan bunyi instrumen/alat "
        "musik sederhana, serta menerapkan cara memainkan dan merawat alat musik dengan "
        "teknik yang tepat sesuai bahan. "
        "Menciptakan (Creating): Membuat dan mengembangkan pola irama menggunakan "
        "anggota tubuh dan/atau alat musik ritmis dan melodis yang tersedia di lingkungan "
        "sekitar.",
    "Seni Rupa":
        "Mengalami (Experiencing): Menjelaskan unsur rupa dan prinsip desain dalam "
        "benda-benda di sekitar/karya seni rupa. "
        "Merefleksikan (Reflecting): Merefleksikan dan mengapresiasi karya diri sendiri "
        "dan teman sekelas menggunakan kosakata seni yang sesuai. "
        "Menciptakan (Making/Creating): Membuat karya seni rupa berdasarkan pengalaman "
        "dan/atau hasil pengamatan terhadap lingkungan sekitar melalui pengembangan "
        "imajinasi.",
    "Seni Tari":
        "Mengalami (Experiencing): Mengamati berbagai bentuk tari tradisi yang dapat "
        "digunakan untuk mengekspresikan diri melalui unsur pendukung tari. "
        "Merefleksikan (Reflecting): Mengidentifikasi unsur pendukung tari dalam tari "
        "tradisi serta menghargai hasil pencapaian diri dengan mempertimbangkan pendapat "
        "orang lain. "
        "Menciptakan (Creating): Merangkai gerak tari yang berpijak pada tradisi/kreasi "
        "dengan gerak di tempat dan gerak berpindah menerapkan desain kelompok.",
    "Seni Teater":
        "Mengalami (Experiencing): Melakukan permainan peran berkelompok seperti "
        "improvisasi untuk melatih aksi dan reaksi sesuai peran. "
        "Merefleksikan (Reflecting): Menceritakan pendapatnya tentang sebuah cerita "
        "sederhana (penokohan, perwatakan). "
        "Menciptakan (Creating): Mengenal dan memainkan ragam peran dari cerita "
        "sederhana berdasarkan hasil pengamatan. "
        "Berdampak (Impacting): Memerankan lakon secara individu maupun berkelompok "
        "sesuai arahan pendidik.",
}


# CP Pendidikan Agama Islam dan Budi Pekerti (PAI) SD diperbarui oleh
# Keputusan Kepala BKPDM Nomor 020 Tahun 2026 (perubahan terbatas atas
# Kep. BSKAP 046/H/KR/2025; CP mapel lain tidak berubah).
CP_PAI_A = {
    "Al-Qur'an Hadis":
        "Membaca dan membedakan huruf hijaiah berharakat, huruf hijaiah bersambung; "
        "menghafal Surah al-Fātiḥah, beberapa surah pendek Al-Qur'an, dan hadis tentang kebersihan.",
    "Akidah":
        "Menjelaskan dan meyakini rukun iman, iman kepada Allah Swt., beberapa "
        "asmaulhusna, dan iman kepada malaikat.",
    "Akhlak":
        "Menerapkan akhlak terhadap Allah Swt. dengan menyucikan dan memuji-Nya, "
        "dan akhlak terhadap diri sendiri.",
    "Fikih":
        "Menerapkan rukun Islam, syahadatain, tata cara bersuci, salat fardu, "
        "zikir dan berdoa setelah salat.",
    "Sejarah Peradaban Islam":
        "Menceritakan kisah keteladanan beberapa nabi dan rasul.",
}

CP_PAI_B = {
    "Al-Qur'an Hadis":
        "Membaca, menulis, dan membedakan huruf hijaiah bersambung; menghafal dan "
        "menjelaskan beberapa surah pendek, hadis tentang kewajiban salat dan "
        "menjaga hubungan baik dengan sesama.",
    "Akidah":
        "Menjelaskan dan meyakini sifat-sifat Allah Swt., iman kepada kitab-kitab "
        "Allah Swt., beberapa asmaulhusna, dan iman kepada rasul-rasul Allah Swt.",
    "Akhlak":
        "Menerapkan akhlak terhadap Allah Swt. dengan berbaik sangka kepada-Nya, "
        "akhlak terhadap orang tua, keluarga, dan guru.",
    "Fikih":
        "Menerapkan azan dan ikamah, salat jumat dan salat sunah; menjelaskan "
        "balig dan tanggung jawab yang menyertainya (taklif).",
    "Sejarah Peradaban Islam":
        "Menceritakan dan menjelaskan kisah Nabi Muhammad saw. sebelum dan sesudah "
        "menjadi rasul periode Makkah.",
}

CP_PAI_C = {
    "Al-Qur'an Hadis":
        "Membaca, menulis, dan membedakan huruf hijaiah bersambung; menjelaskan "
        "beberapa surah pendek dan hadis tentang berbuat baik kepada orang tua, "
        "guru, dan teman.",
    "Akidah":
        "Menjelaskan dan meyakini beberapa asmaulhusna, iman kepada hari akhir, "
        "iman kepada qadā' dan qadar.",
    "Akhlak":
        "Menerapkan akhlak terhadap Allah Swt. dengan berdoa dan bertawakal "
        "kepada-Nya, akhlak terhadap teman, tetangga, non-muslim, hewan, dan tumbuhan.",
    "Fikih":
        "Menerapkan puasa wajib dan sunah, makanan dan minuman yang halal dan "
        "haram, zakat, infak, sedekah, dan wakaf.",
    "Sejarah Peradaban Islam":
        "Menceritakan dan menjelaskan kisah Nabi Muhammad saw. periode Madinah "
        "dan khulafaurasyidin.",
}


# CP Bahasa Inggris SD (Kep. BSKAP 046/H/KR/2025). Bahasa Inggris dimulai
# Fase B (Kelas III) dengan alokasi 2 JP/minggu; pada masa transisi dapat
# diselenggarakan sebagai pilihan sampai TA 2026/2027 sesuai ketentuan.
CP_ING_B = {
    "Menyimak-Berbicara (Listening-Speaking)":
        "Memahami dan merespon teks lisan atau teks multimodal sederhana tentang "
        "kehidupan sehari-hari baik secara verbal atau non-verbal sesuai konteks.",
    "Membaca-Memirsa (Reading-Viewing)":
        "Memahami teks tulis pendek sederhana atau teks multimodal tentang kehidupan "
        "sehari-hari dan meresponsnya secara verbal atau non-verbal sesuai konteks.",
    "Menulis-Mempresentasikan (Writing-Presenting)":
        "Mengomunikasikan gagasan tentang topik sehari-hari dalam teks tulis pendek "
        "atau teks multimodal sesuai konteks.",
}

CP_ING_C = {
    "Menyimak-Berbicara (Listening-Speaking)":
        "Memahami alur informasi teks secara keseluruhan dan merespon teks lisan atau "
        "teks multimodal sederhana tentang topik sehari-hari secara lisan dengan "
        "kalimat pendek dan sederhana sesuai konteks.",
    "Membaca-Memirsa (Reading-Viewing)":
        "Memahami alur informasi secara keseluruhan, gagasan utama dan informasi "
        "rinci dari berbagai jenis teks pendek atau teks multimodal tentang topik "
        "sehari-hari dan merespon sesuai konteks.",
    "Menulis-Mempresentasikan (Writing-Presenting)":
        "Mengomunikasikan ide dan pengalamannya melalui berbagai jenis teks tulis "
        "sederhana atau teks multimodal tentang topik sehari-hari sesuai konteks.",
}


# CP Muatan Lokal Bahasa Jawa Jenjang SD Provinsi Jawa Tengah
# (Pedoman Kurikulum Mulok Bahasa Jawa, SK Disdikbud Prov. Jateng
# No. 423.5/04678 Tahun 2022; disadur per elemen — guru wajib mencocokkan
# dengan dokumen resmi provinsi/satuan pendidikan). Untuk wilayah
# Banyumasan (termasuk Cilacap) ragam ngoko lugu dialek setempat dipakai
# sebagai pijakan, dilanjutkan pengenalan krama andhap/lugu sesuai lawan bicara.
CP_JAWA_A = {
    "Menyimak":
        "Peserta didik mampu memahami pesan lisan berupa tembang dolanan, dongeng "
        "(fabel), dan instruksi lisan berbahasa Jawa tentang diri dan lingkungan "
        "sekitarnya; mampu menyimak bunyi huruf, suku kata, dan kata tentang "
        "nama-nama benda, anggota tubuh, dan kata kerja dalam ragam ngoko dan krama.",
    "Membaca dan Memirsa":
        "Peserta didik mampu mengeja huruf, suku kata, dan kata tentang nama-nama "
        "benda dan anggota tubuh dalam ragam ngoko dan krama, serta memahami "
        "teks sederhana tentang diri dan lingkungan sekitarnya.",
    "Berbicara dan Mempresentasikan":
        "Peserta didik mampu melafalkan huruf, suku kata, dan kata dalam ragam "
        "ngoko dan krama dengan tepat; berbicara dengan santun menggunakan volume "
        "dan intonasi yang tepat; bertanya, menjawab, dan menanggapi komentar "
        "orang lain dengan baik dan santun sesuai unggah-ungguh basa.",
    "Menulis":
        "Peserta didik mampu menulis kata dan kalimat sederhana berbahasa Jawa "
        "tentang diri, benda, dan anggota tubuh dalam ragam ngoko (pengenalan "
        "krama) sesuai kaidah unggah-ungguh basa.",
}

CP_JAWA_B = {
    "Menyimak":
        "Peserta didik mampu memahami dan menyampaikan gagasan dari teks "
        "informasional serta pesan teks narasi sastra (cerita rakyat, geguritan, "
        "tembang macapat Pocung dan Gambuh) dan nonsastra tentang tradisi/budaya "
        "di lingkungan sekitarnya.",
    "Membaca dan Memirsa":
        "Peserta didik mampu membaca teks berbahasa Jawa dengan fasih; mampu "
        "membaca dan menulis 20 huruf Jawa legena, pasangan, sandhangan swara, "
        "sandhangan panyigeg wanda; memahami penokohan dan pesan cerita rakyat, "
        "geguritan, dan tembang Pocung-Gambuh.",
    "Berbicara dan Mempresentasikan":
        "Peserta didik mampu berbicara dengan pilihan kata (ngoko/krama) sesuai "
        "kaidah unggah-ungguh basa dalam kegiatan sehari-hari (misalnya sapa aruh "
        "dan bertamu), menggunakan volume dan intonasi yang tepat, serta "
        "menyampaikan informasi dalam dialog dengan sikap tubuh/gestur yang santun.",
    "Menulis":
        "Peserta didik mampu menulis teks narasi dan deskripsi berbahasa Jawa "
        "sesuai kaidah unggah-ungguh basa dengan rangkaian kalimat yang beragam, "
        "informasi yang lebih rinci dan akurat dengan topik yang beragam; mampu "
        "menulis 20 aksara Jawa (legena), pasangan, sandhangan swara, sandhangan "
        "panyigeg wanda; semakin terampil menulis tegak bersambung.",
}

CP_JAWA_C = {
    "Menyimak":
        "Peserta didik mampu memahami, mengolah, dan menginterpretasi informasi "
        "dan pesan berbahasa Jawa ngoko dan krama dari paparan lisan dan tulis "
        "tentang teks informasional dan teks sastra (geguritan, cerita legenda, "
        "cerita wayang Pandawa dan Punakawan, tembang Macapat Maskumambang dan "
        "Mijil), berupa fakta, prosedur, dan nilai-nilai.",
    "Membaca dan Memirsa":
        "Peserta didik mampu membaca dengan lancar dan indah; mengidentifikasi ide "
        "pokok dari teks deskripsi/narasi dan nilai-nilai yang terkandung dalam "
        "teks sastra (Macapat, geguritan, legenda, wayang Pandawa/Punakawan).",
    "Berbicara dan Mempresentasikan":
        "Peserta didik mampu berbicara dengan pilihan kata (ngoko/krama) sesuai "
        "kaidah unggah-ungguh basa dan sikap tubuh/gestur yang santun; menanggapi "
        "dan mempresentasikan informasi; berpartisipasi aktif dalam diskusi, "
        "mengajukan dan menanggapi pertanyaan dengan tata caranya.",
    "Menulis":
        "Peserta didik mampu menulis teks berbahasa Jawa ngoko dan krama (narasi "
        "dan deskripsi) dari gagasan, pengamatan, pengalaman, dan imajinasi; "
        "menulis kalimat sederhana (tunggal) berhuruf Jawa sesuai kaidah; "
        "menyampaikan perasaan secara indah dalam prosa dan geguritan dengan "
        "kosakata secara kreatif.",
}


# --- Kokurikuler (Pembelajaran Mendalam) -------------------------------------
# Sumber: Permendikdasmen No. 13 Tahun 2025 Pasal 16-19 (kompetensi, muatan
# tema, beban belajar tahunan), Permendikdasmen No. 10 Tahun 2025 (Standar
# Kompetensi Lulusan: 8 Dimensi Profil Lulusan), dan Panduan Kokurikuler
# Kemendikdasmen Tahun 2025. Rumusan di bawah disadur dari definisi delapan
# dimensi dalam panduan dan disesuaikan per fase; guru wajib mencocokkan
# dengan panduan resmi dan kebijakan satuan pendidikan.
PROFIL_LULUSAN8 = ["Keimanan & Ketakwaan", "Kewargaan", "Penalaran Kritis",
                   "Kreativitas", "Kolaborasi", "Kemandirian", "Kesehatan",
                   "Komunikasi"]

CP_KOKU_A = {
    "Keimanan & Ketakwaan":
        "Peserta didik berdoa dan bersyukur atas nikmat Tuhan dalam kegiatan sehari-hari, "
        "berbuat baik kepada sesama, serta menunjukkan kepedulian sederhana terhadap "
        "lingkungan sebagai ciptaan Tuhan dengan pendampingan guru.",
    "Kewargaan":
        "Peserta didik mengenal aturan kelas dan sekolah, menaatinya dengan bantuan guru, "
        "menghargai perbedaan teman, serta menjaga kebersihan dan ketertiban lingkungan sekolah.",
    "Penalaran Kritis":
        "Peserta didik mengajukan pertanyaan sederhana, mengamati benda/peristiwa di sekitar, "
        "dan menyebutkan sebab-akibat yang paling dekat dengan pengalamannya sehari-hari.",
    "Kreativitas":
        "Peserta didik membuat karya sederhana dari bahan di sekitar dan mengemukakan gagasan "
        "baru dalam bentuk gambar, gerak, atau benda dengan bimbingan guru.",
    "Kolaborasi":
        "Peserta didik bekerja bersama teman dalam kelompok kecil, bergiliran menggunakan alat, "
        "saling membantu, dan menyelesaikan tugas bersama dengan arahan guru.",
    "Kemandirian":
        "Peserta didik melakukan kebiasaan harian (bangun pagi, beribadah, tidur cepat, belajar) "
        "dengan pengingat dan contoh, serta berani mencoba tugas sederhana secara mandiri.",
    "Kesehatan":
        "Peserta didik mempraktikkan cuci tangan, sarapan sehat, olahraga/bermain aman, dan "
        "menjaga kebersihan diri serta lingkungan kelas untuk tubuh yang bugar.",
    "Komunikasi":
        "Peserta didik menyimak, bertanya, bercerita, dan menanggapi dengan kalimat sederhana "
        "yang santun dalam kegiatan kelompok dan presentasi karya sederhana.",
}

CP_KOKU_B = {
    "Keimanan & Ketakwaan":
        "Peserta didik membiasakan doa dan rasa syukur, mengaitkannya dengan kepedulian nyata "
        "terhadap sesama dan lingkungan (tanaman, air, kebersihan) melalui aksi proyek sederhana.",
    "Kewargaan":
        "Peserta didik menghargai keberagaman dan kearifan lokal di lingkungannya, menaati aturan "
        "bersama yang disepakati, dan ikut menjaga keberlanjutan lingkungan sekolah dan sekitarnya.",
    "Penalaran Kritis":
        "Peserta didik mengamati dan mencatat data sederhana (jumlah sampah, penggunaan air), "
        "mengelompokkan informasi, serta mengusulkan solusi berdasarkan pengamatan kelompoknya.",
    "Kreativitas":
        "Peserta didik merancang dan membuat produk/aksi sederhana (kompos, tempat sampah pilah, "
        "poster kampanye) dari bahan bekas/lokal untuk menjawab masalah di sekitarnya.",
    "Kolaborasi":
        "Peserta didik membagi peran dalam proyek lintas disiplin, bekerja sama menyelesaikan "
        "tahapan proyek, dan saling menghargai kontribusi anggota kelompoknya.",
    "Kemandirian":
        "Peserta didik merencanakan target kebiasaan 7KAIH pribadi, mencatatnya dalam jurnal, "
        "serta bertanggung jawab menyelesaikan bagian tugas kelompok dan mengevaluasi diri.",
    "Kesehatan":
        "Peserta didik menerapkan pola hidup bersih dan sehat (makan bergizi, olahraga, tidur cukup), "
        "menolak perundungan, dan mengampanyekan kebiasaan sehat di kelas.",
    "Komunikasi":
        "Peserta didik menyusun laporan/jurnal proyek bergambar, mempresentasikan hasil kerja "
        "kelompoknya dengan runtut dan santun, serta menanggapi pertanyaan sederhana.",
}

CP_KOKU_C = {
    "Keimanan & Ketakwaan":
        "Peserta didik merefleksikan rasa syukur dan tanggung jawab moral terhadap lingkungan dan "
        "sesama, mewujudkannya dalam aksi nyata yang terencana dan berkelanjutan di sekolah/masyarakat.",
    "Kewargaan":
        "Peserta didik menganalisis isu lingkungan dan sosial di sekitarnya, menghargai kearifan "
        "lokal dan keberagaman, serta mengusulkan dan melaksanakan solusi melalui musyawarah kelas.",
    "Penalaran Kritis":
        "Peserta didik melakukan investigasi sederhana (mengumpulkan, mengolah, dan menyajikan data), "
        "menilai bukti, mengevaluasi alternatif solusi, dan menarik kesimpulan untuk pengambilan keputusan.",
    "Kreativitas":
        "Peserta didik merancang inovasi/produk tepat guna (produk lingkungan, karya kampanye, rekayasa "
        "sederhana) secara mandiri/berkelompok, mengujinya, dan memperbaikinya berdasarkan umpan balik.",
    "Kolaborasi":
        "Peserta didik memimpin dan berkolaborasi dalam proyek lintas disiplin dan lintas kelas, "
        "berbagi peran, mengelola konflik secara santun, dan menyelesaikan proyek tepat waktu.",
    "Kemandirian":
        "Peserta didik menetapkan tujuan pribadi dan kelompok, mengelola waktu dan sumber daya proyek, "
        "mengevaluasi kemajuan diri (termasuk jurnal 7KAIH), dan menyiapkan keberlanjutan kebiasaan di jenjang berikutnya.",
    "Kesehatan":
        "Peserta didik menganalisis kebiasaan hidup sehat fisik dan mental, menerapkan rencana hidup sehat, "
        "serta menjadi teladan dan juru kampanye anti-perundungan dan kesehatan lingkungan.",
    "Komunikasi":
        "Peserta didik menyusun dan mempublikasikan laporan/hasil proyek (laporan tertulis, buletin, pameran) "
        "dengan bukti yang jelas, mempresentasikan secara persuasif dan santun, serta menanggapi audiens.",
}


def kn(sem, elemen, indikator, soal, kunci, pedoman, bentuk="Uraian/Kinerja"):
    return {"sem": sem, "elemen": elemen, "indikator": indikator,
            "bentuk": bentuk, "soal": soal, "kunci": kunci, "pedoman": pedoman}
