---
name: lamdepilar-led
description: >-
  Menyusun, memperbaiki, dan mengkritisi Laporan Evaluasi Diri (LED) akreditasi LAMDEPILAR
  sesuai IAPS DEPILAR 1.0 (Buku 2 dan Buku 6). Gunakan saat pengguna meminta membuat draf LED,
  menelaah Bab 1-5 LED, menyelaraskan narasi 7 kriteria D-E-P-I-L-A-R dengan LKPS, atau
  memperbaiki kualitas analitis dan batas kata LED.
---

# LAMDEPILAR — Penyusunan & Telaah LED

Gunakan referensi resmi di `../../references/panduan-led-dan-lkps.md`, `../../references/kriteria-dan-bobot.md`, `../../references/norma-bidang-depilar.md` (untuk Bab 4.1), dan `../../references/gaya-bahasa-led.md` sebelum menyusun atau mengkritisi LED (maupun Proposal Pembukaan Prodi Baru `PPS` dan LED Ringkas Perpanjangan `EST`).

## 1. Periksa Struktur, Isi & Tata Bahasa Draf Awal
Bila `python-docx` atau `openpyxl` belum terpasang pada `python3` aktif, pasang lebih dulu dengan `python3 -m pip install python-docx openpyxl`.
Jika pengguna sudah memiliki berkas `.docx` LED, jalankan pemeriksaan otomatis terlebih dahulu (ganti `<PLUGIN_DIR>` dengan direktori induk plugin ini, dua tingkat di atas `SKILL.md` ini, atau `${CLAUDE_SKILL_DIR}/../..` di Claude):
```bash
python3 "<PLUGIN_DIR>/scripts/cek_led.py" "<path_led.docx>"
python3 "<PLUGIN_DIR>/scripts/cek_bahasa.py" "<path_led.docx>"

# Opsional: buat salinan .docx bersih sebelum unggah DAISY (format Markdown -> Word, hapus sisa petunjuk templat)
python3 "<PLUGIN_DIR>/scripts/rapikan_dokumen.py" "<path_led.docx>" --keluar "<path_led-bersih.docx>"
```
Laporkan temuan `SALAH` (bagian kosong/hilang, sisa *Lorem ipsum*, sitasi APA hilang di referensi) dan `PERHATIAN` (kelebihan batas kata, elemen tanpa PPEPP/rujukan LKPS, kata tidak baku EYD V, frasa promotif/klise AI, kalimat > 38 kata).

## 2. Standar Penyusunan Narasi LED (Buku 6)
1. **Patuhi struktur baku & batas kata:**
   - Bab 1 (`1.1`–`1.3`), Bab 2 (`2.1`–`2.3`), dan Bab 5 (`Penutup`): maksimal **500 kata** per subbagian.
   - Bab 3 (`D.1`–`R.6`): maksimal **1.000 kata** per elemen (Templat LED mencatat `D.1` ≤ 500 kata).
   - Bab 4 (`4.1` Bidang Keilmuan & `4.2` Analisis Pengembangan Unit): maksimal **2.500 kata**.
   - Referensi wajib bergaya **APA (author-date)** dan konsisten antara sitasi teks dan daftar pustaka.
2. **Tulis secara analitis, bukan promosi:** Setiap elemen Bab 3 wajib memuat alur **Penetapan → Pelaksanaan → Evaluasi → Pengendalian → Peningkatan (PPEPP)**, menafsirkan angka LKPS (bukan menyalin tabel), mengungkap akar masalah (*root cause*), dan mencantumkan bukti pelampauan standar jika menargetkan status Unggul.
3. **Kaitkan eksplisit dengan tabel LKPS:** Waspadai perbedaan kode antara LED dan LKPS (lihat tabel pemetaan di `../../references/kriteria-dan-bobot.md`).
4. **Jangan mengarang data:** Untuk angka, nomor SK, atau bukti yang belum diberikan pengguna, tulis `[PERLU DATA PRODI: ...]`.

## 3. Format Kritik & Saran Perbaikan LED
Saat diminta mengkritisi draf LED, sajikan per bagian:
- **Status kelengkapan & batas kata**
- **Kelemahan substansi** (deskriptif/promotif, tanpa akar masalah, tanpa rujukan LKPS, atau tidak menjawab indikator Buku 2)
- **Saran revisi konkret** (poin yang harus ditambahkan + contoh perbaikan paragraf bila diminta).
