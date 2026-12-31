---
name: lamdepilar-suplemen
description: >-
  Menyusun, memeriksa, dan mengkritisi Dokumen Suplemen Unggul LAMDEPILAR (Buku 3: Elemen E.4
  Penilaian & Evaluasi serta E.5 Kompetensi Lulusan, CPL, dan Portofolio Karya Mahasiswa).
  Gunakan saat prodi menargetkan Status Terakreditasi Unggul, menyusun pemetaan Norma Bersama
  dan Norma Bidang Keilmuan, atau menyiapkan portofolio asesmen lapangan.
---

# LAMDEPILAR — Suplemen Unggul (Buku 3: E.4 & E.5)

Baca `../../references/panduan-suplemen.md`, `../../references/norma-bidang-depilar.md` (Norma Bidang Keilmuan lengkap 4 rumpun Desain, Perencanaan, Lingkungan, & Arsitektur), dan `../../references/gaya-bahasa-led.md` sebelum menyusun atau mengkritisi dokumen Suplemen.

## 0. Jalankan Audit Otomatis Suplemen
Bila `python-docx` belum terpasang pada `python3` aktif, pasang lebih dulu dengan `python3 -m pip install python-docx openpyxl`.
Jika pengguna memberikan berkas `.docx` (atau tautan Google Docs yang diekspor ke `.docx`), jalankan terlebih dahulu (ganti `<PLUGIN_DIR>` dengan direktori induk plugin ini, dua tingkat di atas `SKILL.md` ini, atau `${CLAUDE_SKILL_DIR}/../..` di Claude):
```bash
python3 "<PLUGIN_DIR>/scripts/cek_suplemen.py" "<path_suplemen.docx>"
python3 "<PLUGIN_DIR>/scripts/cek_bahasa.py" "<path_suplemen.docx>"

# Opsional: buat salinan .docx bersih siap unggah DAISY (konversi Markdown -> italic/bold Word, buang lembar internal)
python3 "<PLUGIN_DIR>/scripts/rapikan_dokumen.py" "<path_suplemen.docx>" --keluar "<path_suplemen-bersih.docx>"
```
Periksa juga secara manual apakah setiap jalur peminatan/pilihan pada Matriks Kontribusi CPL tepat berjumlah **100%**.

## 1. Periksa Kelengkapan Substansi Suplemen
Pastikan dokumen Suplemen mencakup **5 komponen inti** (Buku 3 Bab 4.1), **7 komponen wajib Rencana Asesmen / Assessment Plan** (Bab 4.3, termasuk *Learning Analytics* & *Feedback Loop*), serta **tambahan wajib spesifik jenjang** (D1–D3, D4/STr, S1, Profesi, S2, MTr, S3, DTr):
1. **CPL + Metode & Rasionalitas Penyusunan** (selaras Permendiktisaintek No. 39/2025, KKNI, Organisasi Profesi, AUPPS, pengguna, dan penciri PT).
2. **Struktur Kurikulum** (beban belajar, masa tempuh, seluruh peminatan/konsentrasi/gelar ganda).
3. **Susunan Materi & Model Penyampaian** (MK/modul/blok; luring/daring/campuran).
4. **Rencana Pembelajaran (RPS) & Pemastian Beban Belajar** (termasuk studio, praktikum, magang DUDIKA, PBL/PjBL, tugas akhir).
5. **Rencana Penilaian & Evaluasi** (formatif & sumatif, mekanisme banding nilai, evaluasi ketercapaian CPL beserta bukti pengukuran nyata).

## 2. Dua Matriks Wajib & Portofolio
1. **Tabel 3 (Penyelarasan CPL):** Deskripsi CPL | Kode CPL | Indikator Capaian | Rujukan Kesetaraan & Rasionalitas (sertakan narasi bahwa CPL sedikit melampaui harapan masyarakat namun realistis dicapai).
2. **Tabel 4 (Matriks Relasi MK dengan Norma):** Memetakan setiap MK (termasuk Tugas Akhir) ke **Norma Bersama DEPILAR (NB)** dan **Norma Bidang Keilmuan (NK)** sesuai rumpun (Desain, Perencanaan, Lingkungan, atau Arsitektur).
3. **Portofolio Karya Mahasiswa (untuk Asesmen Lapangan):** Verifikasi pemenuhan **8 kriteria wajib Buku 3 hal. 36** (per MK, identitas/NIM/tanggal, seluruh bidang studi TS tanpa rekayasa ulang, memuat RPS/tugas/rubrik, nilai tercetak, daftar kelas, karya akhir, dan cetak matriks Tabel 4 ukuran besar).

## 3. Integrasi dengan Plugin `perangkat-obe` / `evaluasi-cpl`
Jika prodi sudah memakai plugin `perangkat-obe`, gunakan langsung berkas `01-RPS.pdf`, `04-Rubrik.pdf`, `08-Portofolio.pdf`, `hasil.json`, dan `Rekap-CPL-Prodi.xlsx` sebagai bukti objektif pengukuran CPL pada Suplemen E.4 dan E.5.

## 4. Audit Pelampauan Standar (Syarat Kunci Unggul)
Periksa apakah prodi sudah menyiapkan bukti:
- **E.4:** Pelibatan **organisasi profesi** secara sistemik dalam penilaian/evaluasi (juri eksternal, validasi rubrik/asesmen) atau akreditasi internasional berbasis hasil.
- **E.5:** Penyajian portofolio karya mahasiswa ke publik & organisasi profesi disertai **bukti respons baik** (berita acara, testimoni resmi, liputan/katalog pameran).
