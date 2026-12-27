# Plugin Akreditasi LAMDEPILAR (IAPS DEPILAR 1.0)

Plugin & kumpulan skill AI lintas platform (**Antigravity, Claude, Codex, dan ChatGPT**) untuk menyusun, memeriksa silang, mengkritisi, dan mengaudit kesiapan dokumen akreditasi Program Studi rumpun **Desain, Perencanaan, Lingkungan, dan Arsitektur** berdasarkan **Peraturan LAMDEPILAR No. 10 Tahun 2026 (Buku 1–6)** serta templat resmi LED 1.0 dan LKPS 1.0.

## Cakupan 4 Skill Utama
| Skill | Fungsi |
| :--- | :--- |
| **`lamdepilar-led`** | Menyusun, memperbaiki, dan mengkritisi **Laporan Evaluasi Diri (LED)** Bab 1–5 (7 kriteria D-E-P-I-L-A-R, batas kata 500/1000/2500, alur analitis PPEPP, gaya APA). |
| **`lamdepilar-lkps`** | Memvalidasi **LKPS Excel (`.xlsx`)**: galat rumus, sisa placeholder templat, keseimbangan `E.1.1 = 0`, bobot CPL `E.4.2 = 100%`, rasio & jafung DTPS `P.1.1`, dan kemitraan internasional `A.1`. |
| **`lamdepilar-suplemen`** | Menyusun & mengaudit **Suplemen Unggul (Buku 3: E.4 & E.5)**: 5 komponen wajib, 7 komponen *Assessment Plan*, 8 kriteria Portofolio AL, Norma Bersama (`NB1`/`NB2`), Norma Bidang Keilmuan, serta deteksi tautan Drive tanpa hyperlink & sisa draf. |
| **`lamdepilar-audit`** | Audit kesiapan menyeluruh, **cek silang 3-arah (LED ↔ LKPS ↔ Suplemen)** + integrasi `hasil.json` (Perangkat OBE), simulasi skor Buku 4 (30 elemen, 6 jenjang), kritik bergaya asesor, dan rencana perbaikan prioritas. |

---

## Cara Pasang Lintas Platform

### 1. Google Antigravity
Cukup kirimkan tautan repositori GitHub ini di chat Antigravity:
> *"Instal skill ini: https://github.com/meongmeong1/lamdepilar-skill"*

Atau salin langsung ke `~/.gemini/config/plugins/lamdepilar/`.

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

## Menjalankan Skrip Audit di Komputer Lokal
Memerlukan Python 3.9+ dengan `python-docx` dan `openpyxl` (`pip install python-docx openpyxl`):

```bash
# Audit LKPS Excel
python3 scripts/cek_lkps.py LKPS.xlsx --bidang arsitektur

# Audit LED Word
python3 scripts/cek_led.py LED.docx

# Audit Suplemen Unggul Word
python3 scripts/cek_suplemen.py Suplemen.docx

# Audit seluruh tautan bukti (deteksi placeholder & cek HTTP / akses Drive)
python3 scripts/cek_tautan.py LED.docx LKPS.xlsx Suplemen.docx --cek-http

# Pengecekan silang 3-arah + simulasi skor Buku 4 + ekspor laporan Word siap RTM
python3 scripts/cek_silang.py --led LED.docx --lkps LKPS.xlsx --suplemen Suplemen.docx \
  --skor contoh/skor-contoh.json --jenjang S1 --bidang arsitektur --keluar-json audit.json
python3 scripts/ekspor_laporan_audit.py audit.json --prodi "Sarjana Arsitektur" --keluar Laporan-Audit-LAMDEPILAR.docx
```

## Referensi Resmi yang Dirangkum (`references/`)
- `kriteria-dan-bobot.md` — 7 Kriteria, 30 Elemen, Bobot 6 Jenjang, Dimensi Penilaian, & Pemetaan Kode LED ↔ LKPS ↔ Buku 4
- `syarat-unggul-dan-status.md` — Skala 0–4, Tabel 5 & 6 Syarat Perlu/Kunci Unggul (3 & 5 Tahun), dan Tabel 7 Status Akreditasi
- `rubrik-elemen.md` — Rincian 4 aspek penilaian & aturan skor 0–4 untuk seluruh 30 elemen dari Lampiran 1 Buku 4
- `panduan-led-dan-lkps.md` — Struktur Bab 1–5 LED, batas kata, inventaris 21 sheet / 33 tabel LKPS 1.0, dan titik kritis konsistensi silang
- `panduan-suplemen.md` — Buku 3: 5 komponen Suplemen, tambahan per jenjang, 7 komponen *Assessment Plan*, 8 kriteria Portofolio AL, & Norma DEPILAR
- `prosedur-akreditasi.md` — Buku 5: 4 tahapan DAISY (Kesiapan → AK → AL → Penetapan), 2 Validator, periode Maret/Juni/September, & banding 14 hari

## Batas Kewenangan & Lisensi
Hasil simulasi skor dan audit merupakan *self-assessment* internal untuk persiapan akreditasi, bukan penetapan resmi LAMDEPILAR. Dirilis di bawah lisensi [MIT](LICENSE).
