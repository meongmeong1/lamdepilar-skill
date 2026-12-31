# Plugin Akreditasi LAMDEPILAR (IAPS DEPILAR 1.0) — v1.6.0

Plugin & kumpulan skill AI lintas platform (**Google Antigravity, Claude, OpenAI Codex, dan ChatGPT**) untuk menyusun, memeriksa silang, mengkritisi, dan mengaudit kesiapan dokumen akreditasi Program Studi rumpun **Desain, Perencanaan, Lingkungan, dan Arsitektur** berdasarkan **Peraturan LAMDEPILAR No. 10 Tahun 2026 (Buku 1–6)** serta templat resmi LED 1.0 dan LKPS 1.0.

---

## Cakupan 4 Skill Utama

| Skill | Fokus Utama |
| :--- | :--- |
| **`lamdepilar-led`** | Menyusun, memperbaiki, dan mengkritisi **Laporan Evaluasi Diri (LED)** Bab 1–5 (7 kriteria **D-E-P-I-L-A-R**, batas kata 500/1000/2500, alur analitis PPEPP, dan sitasi APA). |
| **`lamdepilar-lkps`** | Memvalidasi **LKPS Excel (`.xlsx`)**: galat rumus, sisa placeholder templat, keseimbangan `E.1.1 = 0`, bobot CPL `E.4.2 = 100%`, rasio & jafung DTPS `P.1.1`, dan kemitraan internasional `A.1`. |
| **`lamdepilar-suplemen`** | Menyusun & mengaudit **Suplemen Unggul (Buku 3: E.4 & E.5)**: 5 komponen wajib, 7 komponen *Assessment Plan*, 8 kriteria Portofolio AL, Norma Bersama (`NB1`/`NB2`), Norma Bidang Keilmuan, cek total 100% Matriks CPL, serta deteksi tautan Drive tanpa hyperlink & sisa draf. |
| **`lamdepilar-audit`** | Audit kesiapan menyeluruh, **cek silang 3-arah (LED ↔ LKPS ↔ Suplemen)** + angka internal LKPS + verifikasi tautan bukti + integrasi `hasil.json` (*Perangkat OBE*), simulasi skor 30 elemen Buku 4 (6 jenjang), kritik tajam bergaya asesor, dan ekspor laporan Word siap RTM. |

---

## 8 Skrip Audit & Otomasi (`scripts/`)

| Skrip | Fungsi |
| :--- | :--- |
| `scripts/cek_led.py` | Memeriksa 37 bagian wajib LED (`.docx`), batas kata, sisa *Lorem ipsum* / petunjuk templat, dan audit per-elemen PPEPP & rujukan LKPS. |
| `scripts/cek_lkps.py` | Memeriksa 21 sheet LKPS (`.xlsx`), galat rumus Excel, sisa contoh templat, keseimbangan mahasiswa `E.1.1`, bobot CPL `E.4.2`, metrik `E.1.3`/`L.4`, dan ambang Syarat Kunci Unggul `P.1` per jenjang & `A.1`. |
| `scripts/cek_suplemen.py` | Memeriksa Suplemen Unggul (`.docx`), sisa draf/lembar kerja internal, sintaks Markdown mentah, tautan tanpa hyperlink, regulasi 39/2025 vs 53/2023, dan total 100% Matriks CPL. |
| `scripts/cek_bahasa.py` | Memeriksa isi & tata bahasa akademik (EYD V, salah spasi `di-`, frasa promotif/klise AI, kalimat > 38 kata, kontekstualisasi rumpun DEPILAR, dan konsistensi sitasi APA teks vs Daftar Referensi). |
| `scripts/cek_tautan.py` | Mengekstrak seluruh URL/hyperlink dari `.docx` & `.xlsx`, menangkap placeholder tanpa link, dan (dengan `--cek-http`) menguji akses publik (`OK`, `PERLU_IZIN_AKSES` / Drive *private*, `MATI_404`). |
| `scripts/cek_silang.py` | Pengecekan silang 3-arah **LED ↔ LKPS ↔ Suplemen** + bahasa EYD/APA + angka internal LKPS + tautan + `hasil.json` OBE + simulasi skor Buku 4 (`S1`, `S2`, `S3`, `Vokasi`, `MTr_DTr`, `Profesi`). |
| `scripts/ekspor_laporan_audit.py` | Mengubah keluaran JSON `cek_silang.py` menjadi laporan **Word (`.docx`)** 9 bab siap bawa ke Rapat Tinjauan Manajemen (RTM) & Task Force. |
| `scripts/rapikan_dokumen.py` | Membersihkan draf Word (`.docx`) sebelum unggah DAISY secara non-destruktif: konversi Markdown (`*miring*`, `**tebal**`, `` `kode` ``) ke format Word asli, hapus petunjuk templat & lembar kerja internal, dan cek urutan nomor Tabel/Gambar. |

---

## Cara Pasang Lintas Platform

### 1. Google Antigravity
Kirimkan tautan repositori ini di chat Antigravity:
> *"Instal skill ini: https://github.com/meongmeong1/lamdepilar-skill"*

Atau salin folder repositori ini ke `~/.gemini/config/plugins/lamdepilar/`.

### 2. Claude (Claude.ai / Claude Desktop / Claude Code)
- **Claude.ai / Claude Desktop:**
  1. Klik **Code → Download ZIP** di GitHub.
  2. Aktifkan *Create and edit files* di *Settings > Capabilities*.
  3. Buka *Customize > Plugins > Add > Upload plugin* dan pilih file `.zip` tersebut.
- **Claude Code:**
  ```bash
  git clone https://github.com/meongmeong1/lamdepilar-skill.git ~/.claude/plugins/lamdepilar
  ```

### 3. OpenAI ChatGPT (Custom GPT / Projects)
1. Unduh repositori ini (**Code → Download ZIP**).
2. Buat **Custom GPT** (*Explore GPTs > Create*) atau buka **ChatGPT Projects**.
3. Salin isi [`chatgpt/CUSTOM_GPT_INSTRUCTIONS.md`](chatgpt/CUSTOM_GPT_INSTRUCTIONS.md) ke kolom **Instructions**.
4. Unggah seluruh file di folder `references/` dan `scripts/` ke bagian **Knowledge**, lalu aktifkan **Code Interpreter & Data Analysis**.

### 4. OpenAI Codex CLI
Salin folder `skills/*` ke `~/.agents/skills/` atau `~/.codex/skills/`.

---

## Contoh Prompt Cepat di Chat
- *"Audit dan kritisi draf LED ini, cek batas kata, sisa placeholder, dan kualitas analisis PPEPP-nya."*
- *"Cek file LKPS.xlsx prodi Arsitektur S1 ini: periksa rumus, keseimbangan E.1.1, bobot CPL, dan rasio DTPS."*
- *"Cek dokumen Suplemen ini terhadap Buku 3 LAMDEPILAR, termasuk tautan bukti dan bobot Matriks CPL."*
- *"Lakukan audit kesiapan Unggul 5 Tahun: cek silang LED.docx, LKPS.xlsx, dan Suplemen.docx, lalu buatkan laporan Word siap RTM."*

---

## Menjalankan Skrip di Komputer Lokal
Memerlukan Python 3.9+ (kompatibel penuh dengan Python 3.9, 3.10, 3.11, 3.12, dan 3.13) dengan `python-docx` dan `openpyxl` (`python3 -m pip install -r requirements.txt`):

```bash
# Audit per dokumen & tata bahasa EYD V / sitasi APA
python3 scripts/cek_lkps.py LKPS.xlsx --jenjang S1 --bidang arsitektur
python3 scripts/cek_led.py LED.docx
python3 scripts/cek_suplemen.py Suplemen.docx
python3 scripts/cek_bahasa.py LED.docx

# Audit seluruh tautan bukti (deteksi placeholder & cek HTTP / akses Drive)
python3 scripts/cek_tautan.py LED.docx LKPS.xlsx Suplemen.docx --cek-http

# Cek silang 3-arah + simulasi skor Buku 4 + ekspor laporan Word siap RTM
python3 scripts/cek_silang.py --led LED.docx --lkps LKPS.xlsx --suplemen Suplemen.docx \
  --skor contoh/skor-contoh.json --jenjang S1 --bidang arsitektur --keluar-json audit.json
python3 scripts/ekspor_laporan_audit.py audit.json --prodi "Sarjana Arsitektur" --keluar Laporan-Audit-LAMDEPILAR.docx

# Rapikan draf Word menjadi salinan bersih siap unggah DAISY
python3 scripts/rapikan_dokumen.py Suplemen.docx --keluar Suplemen-Siap-DAISY.docx
```

---

## Struktur Repositori & Referensi Resmi (`references/`)
```text
.
├── plugin.json                         # Manifest Google Antigravity
├── .claude-plugin/plugin.json          # Manifest Claude
├── chatgpt/CUSTOM_GPT_INSTRUCTIONS.md  # Instruksi siap tempel ChatGPT
├── rules/AGENTS.md                     # Aturan integritas data & standar LAMDEPILAR
├── contoh/skor-contoh.json             # Contoh peta skor 30 elemen untuk uji simulasi
├── references/
│   ├── kriteria-dan-bobot.md           # Buku 2 & 4: 7 kriteria, 30 elemen, bobot 6 jenjang, pemetaan LED↔LKPS
│   ├── syarat-unggul-dan-status.md     # Buku 4: skala 0–4, Tabel 5 & 6 Syarat Perlu/Kunci Unggul, Tabel 7 Status
│   ├── rubrik-elemen.md                # Lampiran 1 Buku 4: 4 aspek penilaian & aturan skor 0–4 per 30 elemen
│   ├── panduan-led-dan-lkps.md         # Buku 6 & Templat 1.0: Bab 1–5 LED, batas kata, 21 sheet / 33 tabel LKPS
│   ├── panduan-suplemen.md             # Buku 3: 5 komponen Suplemen, 7 Assessment Plan, 8 Portofolio AL, Norma Bersama
│   ├── norma-bidang-depilar.md         # Buku 3 Bab 3.3–3.6: Norma Bidang Keilmuan lengkap 4 rumpun (Desain, PWK, Lingkungan, Arsitektur)
│   ├── prosedur-akreditasi.md          # Buku 5 & Buku 2 Tabel 2: 4 tahap DAISY, penamaan berkas PPS/PST/EST/STU/ETU, banding 14 hari
│   └── gaya-bahasa-led.md              # Buku 6 & EYD V: anti-promosi, alur 4-langkah PPEPP, contoh Sebelum vs Sesudah, sitasi APA
├── scripts/                            # 8 skrip Python pemeriksa, perapi Word, & pengekspor laporan
└── skills/                             # 4 skill: lamdepilar-led, lamdepilar-lkps, lamdepilar-suplemen, lamdepilar-audit
```

## Integrasi dengan Perangkat OBE
Plugin ini dapat menerima langsung luaran `hasil.json` dari plugin [Perangkat OBE](https://github.com/bsnegara/perangkat-OBE) (`evaluasi-cpl`) melalui opsi `--obe-hasil` pada `cek_silang.py` untuk menyuplai bukti pengukuran CPL pada **LED Bab 4.1**, **LKPS `E.4`**, dan **Suplemen E.4–E.5**.

## Riwayat Versi
- **v1.6.0:** Penyelarasan tuntas 100% terhadap seluruh **Peraturan LAMDEPILAR No. 10/2026 & Buku 1–6**: penambahan `references/norma-bidang-depilar.md` (Norma Bidang Keilmuan lengkap 4 rumpun Desain, Perencanaan/PWK, Lingkungan, dan Arsitektur lintas jenjang), penambahan konvensi resmi penamaan berkas DAISY (`PPS_`, `PST_`, `EST_`, `STU_`, `ETU_`), jalur Proposal Pembukaan PS Baru (`PPS` — RPS ≥ 20% MK kunci) & LED Ringkas Perpanjangan (`EST` — PDDikti & SINTA), serta batas 500 kata Bab 5 Penutup di `cek_led.py`.
- **v1.5.0:** Penghapusan seluruh batas baris/kolom statis (seperti batas 11 baris `range(8, 19)` pada `P.1.1` & `E.4.2`, serta batas 100/150/300 baris pada `A.1`, `E.2`, `E.3`, dan pemindai rumus/tautan) menjadi **pembacaan dinamis 100% penuh (`max_row × max_column`)**, serta penghapusan pemotongan daftar temuan (`[:6]`, `[:8]`, `[:10]`, `[:12]`, `[:20]`) agar seluruh temuan di LED, LKPS, Suplemen, Bahasa, Tautan, dan Laporan Word RTM ditampilkan utuh dan rinci.
- **v1.4.2:** Pengamanan batas penghapusan pada `rapikan_dokumen.py` (otomatis berhenti menghapus setelah blok *Lembar Kerja Task Force* begitu bertemu judul `LAMPIRAN`, `BAB`, `REFERENSI`, atau *Heading* utama berikutnya, serta proteksi anti-timpa berkas asli tanpa `--timpa`).
- **v1.4.1:** Perbaikan kompatibilitas sintaks f-string PEP 701 pada `cek_bahasa.py` untuk **Python 3.9–3.11** (agar berjalan mulus di lingkungan Claude Code / macOS Python bawaan), penambahan pesan panduan instalasi otomatis saat `python-docx` / `openpyxl` belum terpasang, serta berkas `requirements.txt`.
- **v1.4.0:** Penambahan `scripts/rapikan_dokumen.py` untuk pembersihan otomatis draf Word (`.docx`) sebelum unggah DAISY (konversi Markdown mentah ke format *italic*/*bold* Word asli, pemangkasan kalimat petunjuk templat & lembar kerja internal tanpa merusak gambar/hyperlink, serta audit urutan penomoran Tabel & Gambar).
- **v1.3.0:** Penambahan audit isi & tata bahasa (`cek_bahasa.py` + `references/gaya-bahasa-led.md`): deteksi kata tidak baku EYD V & salah spasi `di-`, frasa promotif/klise AI tanpa data, kalimat > 38 kata, kontekstualisasi rumpun DEPILAR, dan cek silang sitasi APA teks vs Daftar Referensi, terintegrasi otomatis ke `cek_silang.py` dan laporan RTM.
- **v1.2.0:** Audit jauh lebih detail sesuai Buku 2–6: `cek_lkps.py` kini mengecek ambang Syarat Kunci Unggul P.1 per jenjang (Diploma/S1/S2/S3/Profesi), metrik E.1.3 (keketatan, afirmasi, keberhasilan TS-4), dan waktu tunggu L.4; `cek_led.py` kini mengaudit per elemen (PPEPP & rujukan tabel LKPS pasangan per elemen + sub-topik wajib Bab 4.1/4.2); `ekspor_laporan_audit.py` diperluas menjadi 9 bab lengkap (Matriks 4 Syarat Kunci Unggul, tabel audit 37 bagian LED, tabel tautan, dan Matriks RTL Prioritas P0/P1/P2 siap RTM).
- **v1.1.0:** Penambahan `cek_tautan.py` (cek hyperlink & HTTP/akses Google Drive), `references/rubrik-elemen.md` (rubrik 30 elemen Lampiran 1 Buku 4), `cek_silang.py` v2 (validasi angka lintas dokumen & internal LKPS), `ekspor_laporan_audit.py` (ekspor laporan Word siap RTM), dan `contoh/skor-contoh.json`.
- **v1.0.0:** Rilis awal 4 skill (`lamdepilar-led`, `lamdepilar-lkps`, `lamdepilar-suplemen`, `lamdepilar-audit`), 5 referensi Buku 1–6, dan dukungan lintas platform Antigravity, Claude, Codex, serta ChatGPT.

## Batas Kewenangan & Pernyataan Penyangkalan (*Disclaimer*)

> [!IMPORTANT]
> Perangkat lunak dan kumpulan *skill* ini dirancang semata-mata sebagai **instrumen bantu audit internal dan supervisi mandiri (*self-supervision*)** bagi Unit Pengelola Program Studi (UPPS) serta Tim Penyusun Akreditasi. Seluruh hasil pemeriksaan, telaah kritis, rekomendasi perbaikan, maupun simulasi skor yang dihasilkan bersifat indikatif dan **tidak menggantikan peran, pertimbangan akademik, verifikasi faktual, serta tanggung jawab profesional sumber daya manusia** (pimpinan UPPS, pengelola program studi, dosen, tenaga kependidikan, dan unit penjaminan mutu) dalam menyusun, memvalidasi, serta mengesahkan dokumen akreditasi. Penilaian akhir dan penetapan status akreditasi sepenuhnya merupakan kewenangan resmi **Lembaga Akreditasi Mandiri Desain Perencanaan Lingkungan Arsitektur (LAMDEPILAR)**.

## Lisensi
Dirilis di bawah lisensi [MIT](LICENSE).
