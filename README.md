# Perangkat-pembelajaran-SD

Perangkat pembelajaran Kurikulum Merdeka Tahun Ajaran 2026/2027 jenjang SD
dalam format Microsoft Word (.docx) yang dapat diedit, disusun per kelas/mata
pelajaran dengan 15 komponen lengkap (CP, analisis CP & TP, ATP, KKTP, PROTA,
PROSEM, pemetaan materi, modul ajar, bahan ajar & media, LKPD, asesmen
diagnostik/formatif/sumatif, rubrik, remedial & pengayaan, jurnal guru, dan
rekapitulasi ketercapaian TP).

CP disadur dari Keputusan Kepala BSKAP Nomor 046/H/KR/2025. Guru wajib
mencocokkan kembali dengan dokumen resmi satuan pendidikannya. Data yang
belum tersedia (nama sekolah/guru, dsb.) ditulis sebagai `[ISI DATA]`.
JP yang dipakai adalah alokasi intrakurikuler (1 JP = 35 menit); alokasi
Projek Penguatan Profil Pelajar Pancasila (P5) dikelola terpisah oleh sekolah.

## Status

| Perangkat | Kelas | File | JP/tahun |
|---|---|---|---|
| PJOK (Fase A-C) | I-VI | `output/PJOK_Kelas*_TA2026-2027.docx` | 108 (VI: 96) |
| Guru Kelas - Bahasa Indonesia (Fase A) | I | `output/GuruKelasI_BahasaIndonesia_TA2026-2027.docx` | 216 |
| Guru Kelas - Matematika (Fase A) | I | `output/GuruKelasI_Matematika_TA2026-2027.docx` | 144 |
| Guru Kelas - Pendidikan Pancasila (Fase A) | I | `output/GuruKelasI_PendidikanPancasila_TA2026-2027.docx` | 144 |

Setiap dokumen: 8 unit, 24 TP, 16 butir sumatif (8 ganjil + 8 genap).

## Roadmap lanjutan

1. Guru Kelas Kelas II (BI 252 JP, Matematika 180 JP, Pancasila, Seni dan Budaya).
2. Guru Kelas Kelas III-VI (ditambah IPAS mulai kelas III).
3. Seni dan Budaya Kelas I (jenis seni dipilih satuan pendidikan: musik/rupa/tari/teater).
4. PAI dan Budi Pekerti Kelas I-VI.

## Membangun ulang

```bash
cd generator
python3 build_all.py    # PJOK Kelas I-VI
python3 build_guru.py   # Guru Kelas I (BI, Matematika, Pendidikan Pancasila)
```

Hasil .docx ditulis ke folder `output/`.
