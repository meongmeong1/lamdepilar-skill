---
name: lamdepilar-audit
description: >-
  Melakukan audit menyeluruh kesiapan akreditasi LAMDEPILAR, pengecekan silang (cross-check)
  antara LED, LKPS, Suplemen Unggul, dan bukti OBE, simulasi skor Buku 4, serta memberikan
  kritik tajam bergaya asesor dan rencana perbaikan prioritas. Gunakan saat pengguna meminta
  audit kesiapan akreditasi, cek silang dokumen, simulasi nilai/status Unggul, atau kritik dokumen.
---

# LAMDEPILAR — Audit Kesiapan, Cek Silang & Kritik Asesor

Baca `../../references/kriteria-dan-bobot.md`, `../../references/syarat-unggul-dan-status.md`, `../../references/rubrik-elemen.md`, `../../references/prosedur-akreditasi.md`, dan `../../references/gaya-bahasa-led.md` sebelum memulai audit.

## 1. Jalankan Pengecekan Silang Otomatis
Bila `python-docx` atau `openpyxl` belum terpasang pada `python3` aktif, pasang lebih dulu dengan `python3 -m pip install python-docx openpyxl`.
Jika berkas LED (`.docx`), LKPS (`.xlsx`), Suplemen (`.docx`), atau `hasil.json` (dari `evaluasi-cpl`) tersedia, jalankan (ganti `<PLUGIN_DIR>` dengan direktori induk plugin ini, dua tingkat di atas `SKILL.md` ini, atau `${CLAUDE_SKILL_DIR}/../..` di Claude):
```bash
python3 "<PLUGIN_DIR>/scripts/cek_silang.py" \
  --led "<path_led.docx>" \
  --lkps "<path_lkps.xlsx>" \
  --suplemen "<path_suplemen.docx>" \
  --jenjang <S1|S2|S3|Vokasi|MTr_DTr|Profesi> \
  --bidang <arsitektur|desain|perencanaan|lingkungan> \
  --cek-http --keluar-json audit.json

# Opsional: ekspor laporan Word siap Rapat Tinjauan Manajemen (RTM)
python3 "<PLUGIN_DIR>/scripts/ekspor_laporan_audit.py" audit.json --prodi "<Nama Prodi>" --keluar Laporan-Audit-LAMDEPILAR.docx
```
Gunakan `<PLUGIN_DIR>/scripts/cek_tautan.py "<berkas...>" --cek-http` bila hanya ingin menguji akses publik seluruh tautan bukti (Google Drive / URL).
Tambahkan `--obe-hasil mk1/hasil.json ...` bila ada data ketercapaian CPL, dan `--skor skor.json` bila ingin menghitung simulasi Nilai Akreditasi (`NA = ∑ skor × bobot`).

## 2. Empat Lapisan Audit & Kritik Tajam
Evaluasi dokumen secara objektif dan kritis layaknya tim asesor LAMDEPILAR:

1. **Lapisan 1 — Konsistensi Silang (LED ↔ LKPS ↔ Suplemen):**
   - Apakah semua angka kunci di LED (jumlah DTPS, rasio dosen:mhs, daya tampung, mahasiswa aktif, lulusan, waktu tunggu, kemitraan internasional, neraca keuangan, luaran riset/PkM) cocok 100% dengan LKPS?
   - Apakah daftar MK dan CPL di LKPS (`E.2.1`, `E.3.1`, `E.4.1`, `E.4.2`), LED Bab 4.1, dan Suplemen Buku 3 identik?
   - Apakah seluruh tabel kunci LKPS benar-benar ditafsirkan di narasi LED (bukan hanya ditempel)?
2. **Lapisan 2 — Kualitas Analitis & Siklus PPEPP:**
   - Tandai paragraf yang hanya bersifat **deskriptif/promotif** ("sudah berjalan sangat baik") tanpa data, tanpa analisis akar masalah (*root cause*), dan tanpa bukti tindak lanjut.
   - Cek porsi dimensi **Luaran & Dampak (44,5% bobot)** — pastikan tidak kalah tebal dibanding cerita kebijakan/masukan.
3. **Lapisan 3 — Kesiapan Syarat Perlu & Syarat Kunci Unggul (Buku 4 Tabel 5 & 6):**
   - Cek pemenuhan pelampauan standar di minimal **4–5 kriteria** (Unggul 3 Tahun) atau **6–7 kriteria** (Unggul 5 Tahun).
   - Cek 4 **Syarat Kunci Unggul 5 Tahun**: (1) Suplemen E.4 + bukti pelibatan OP/akreditasi internasional, (2) Suplemen Portofolio E.5 + bukti respons publik/OP, (3) Rasio DTPS & ≥ 50% jafung sesuai jenjang di P.1, dan (4) Ambang luaran mahasiswa/lulusan di R.3 (10% / 5% sesuai jenjang).
4. **Lapisan 4 — Simulasi Skor & Prioritas Perbaikan:**
   - Berikan estimasi skor per elemen (0–4 bilangan bulat) beserta alasan singkat berbasis rubrik Buku 4.
   - Susun **Matriks Tindak Lanjut Prioritas**: urutkan dari *blocker* (gagal syarat perlu/kunci atau `SALAH` matematis), *high impact* (elemen berbobot besar sesuai jenjang — mis. E.3, E.5, L.1, P.1, R.3), hingga perbaikan editorial.

## 3. Format Laporan Audit
1. **Ringkasan Eksekutif Kesiapan:** Estimasi status (Tidak Terakreditasi / Terakreditasi / Kandidat Unggul 3 Tahun / Kandidat Unggul 5 Tahun) + status 4 Syarat Kunci Unggul.
2. **Temuan Kritis & Kontradiksi Silang** (dengan lokasi spesifik bagian/sheet).
3. **Kritik Substansi Bergaya Asesor** (apa yang pasti akan ditanyakan/dicecar saat Asesmen Lapangan).
4. **Rencana Perbaikan Prioritas** (tindakan konkret, bukti yang perlu disiapkan, dan estimasi dampak skor).

Tegaskan secara formal di akhir laporan bahwa perangkat ini merupakan **instrumen bantu audit internal dan supervisi mandiri (*self-supervision*)** yang tidak menggantikan peran, pertimbangan akademik, verifikasi faktual, serta tanggung jawab profesional sumber daya manusia dalam menyusun dan mengesahkan dokumen akreditasi, serta bukan penetapan resmi LAMDEPILAR.
