---
name: lamdepilar-lkps
description: >-
  Memvalidasi, mengaudit, dan membantu pengisian Laporan Kinerja Program Studi (LKPS)
  LAMDEPILAR 1.0 (.xlsx). Gunakan saat pengguna mengunggah file LKPS Excel, meminta cek rumus,
  cek keseimbangan data mahasiswa, bobot CPL, rasio DTPS, neraca keuangan, atau deteksi
  sisa placeholder templat LKPS.
---

# LAMDEPILAR — Validasi & Pengolahan LKPS

Baca `../../references/panduan-led-dan-lkps.md` dan `../../references/syarat-unggul-dan-status.md` saat menelaah indikator kuantitatif LKPS.

## 1. Jalankan Audit Otomatis LKPS
Bila `openpyxl` belum terpasang pada `python3` aktif, pasang lebih dulu dengan `python3 -m pip install python-docx openpyxl`.
Setiap kali pengguna memberikan berkas `.xlsx` LKPS, jalankan (ganti `<PLUGIN_DIR>` dengan direktori induk plugin ini, dua tingkat di atas `SKILL.md` ini, atau `${CLAUDE_SKILL_DIR}/../..` di Claude):
```bash
python3 "<PLUGIN_DIR>/scripts/cek_lkps.py" "<path_lkps.xlsx>" --jenjang <S1|S2|S3|Vokasi|MTr_DTr|Profesi> --bidang <arsitektur|desain|perencanaan|lingkungan>
```

## 2. Daftar Pemeriksaan Wajib LKPS 1.0
1. **Kebersihan Teknis:** Bebas galat rumus (`#REF!`, `#DIV/0!`, `#VALUE!`, `#NAME?`) dan bebas sisa data contoh templat (`Prof.Dr. Rakaka`, `Dana dana`, `Satrep 2026`, `tautan`, `tulis angka`, `dst`).
2. **Validitas Matematis Inti:**
   - **Tabel E.1.1 (Mahasiswa Penuh Waktu):** Kolom periksa (`Lulus Seleksi + Afirmasi + Transfer + Asing - Aktif - Tidak Aktif - Lulus - Gagal`) wajib bernilai **0** untuk setiap angkatan `TS-4` s.d. `TS`.
   - **Tabel E.4.2 (Matriks CPL):** Jumlah bobot gabungan mata kuliah pendukung setiap CPL wajib **1,0 (100%)**.
   - **Tabel A.5.1–A.5.6 (Keuangan & Neraca):** Pastikan memilih sheet yang tepat sesuai jenjang (Akademik/Profesi vs Diploma/Terapan) dan rumus neraca terhubung ke baris total yang benar.
3. **Konsistensi Internal Antar-Sheet:**
   - Kode & daftar mata kuliah di `E.2.1` (RPS), `E.3.1` (Kinerja Perkuliahan), dan `E.4.2` (Matriks CPL) harus selaras.
   - Daftar DTPS di `P.1.1` harus selaras dengan `P.1.2` (Pembimbing TA) dan `P.1.3` (EWMP).
   - Jumlah lulusan `TS-2`..`TS` di `E.1.1` harus konsisten dengan `L.4.1`/`L.4.2` (Waktu Tunggu).
4. **Cek Ambang Syarat Kunci Unggul (Buku 4 Tabel 6):**
   - Rasio DTPS : Mahasiswa aktif ≤ `1:30` (Desain, Perencanaan, Arsitektur) atau ≤ `1:40` (Lingkungan).
   - Sebaran jabatan fungsional DTPS (S1/Diploma ≥ 50% Lektor; S2 ≥ 50% LK; S3 ≥ 50% LK & GB; Profesi ≥ 50% bersertifikat profesi).
   - Kemitraan internasional terimplementasi di `A.1` dan persentase luaran mahasiswa/lulusan di `R.3.1`/`R.3.2`.

## 3. Keluaran ke Pengguna
Sajikan temuan dalam 3 bagian: **Temuan Kritis (`SALAH`)**, **Peringatan (`PERHATIAN`)**, dan **Ringkasan Indikator Kunci untuk Dikutip di LED**.
