#!/usr/bin/env python3
"""Audit otomatis file LED LAMDEPILAR (IAPS DEPILAR 1.0, .docx).

Memeriksa:
- Kelengkapan struktur Bab 1 s.d. Bab 5 dan seluruh elemen D-E-P-I-L-A-R
- Batas kata per subbagian (500 / 1000 / 2500 kata sesuai Buku 6 & Templat LED 1.0)
- Sisa teks contoh / placeholder ('Lorem ipsum', 'Uraian diupayakan...', 'Lengkapi')
- Rujukan tabel LKPS di dalam narasi LED
- Indikator kualitas analitis (PPEPP, akar masalah / SWOT, evaluasi & tindak lanjut)
"""
import argparse
import json
import re
import docx

REQUIRED_SECTIONS = [
    ("1.1", "Dasar Penyusunan", 500),
    ("1.2", "Tim Penyusun", 500),
    ("1.3", "Mekanisme Kerja", 500),
    ("2.1", "Profil UPPS", 500),
    ("2.2", "Kondisi Eksternal dan Internal", 500),
    ("2.3", "Pendekatan dan Metode Analisis", 500),
    ("D.1", "Legalitas program", 1000),
    ("D.2", "Visi, Misi, Tujuan, dan Strategi", 1000),
    ("D.3", "Visi Keilmuan", 1000),
    ("E.1", "Kurikulum", 1000),
    ("E.2", "Admisi Mahasiswa", 1000),
    ("E.3", "Proses dan Siklus Pembelajaran", 1000),
    ("E.4", "Penilaian dan Evaluasi", 1000),
    ("E.5", "Kompetensi Lulusan", 1000),
    ("P.1", "Dosen, Tendik, dan Profesi", 1000),
    ("P.2", "Sarana dan Prasarana Kerja", 1000),
    ("P.3", "Pengembangan Kapasitas", 1000),
    ("P.4", "Kesejahteraan Kerja", 1000),
    ("I.1", "Sistem Penjaminan Mutu Internal", 1000),
    ("I.2", "Implementasi Perbaikan Berkelanjutan", 1000),
    ("I.3", "Pemangku Kepentingan dan PME", 1000),
    ("L.1", "Sarana dan Prasarana Belajar", 1000),
    ("L.2", "Sumber Pengetahuan", 1000),
    ("L.3", "Kepuasan Mahasiswa dan Alumni", 1000),
    ("L.4", "Kepuasan Pengguna Lulusan", 1000),
    ("A.1", "Organisasi, Tata Kelola, dan Kerjasama", 1000),
    ("A.2", "Sistem dan Manajemen Informasi", 1000),
    ("A.3", "Pengelolaan Keamanan dan Keselamatan", 1000),
    ("A.4", "Pembiayaan dan Keberlanjutan", 1000),
    ("R.1", "Kebijakan Penelitian", 1000),
    ("R.2", "Proses Penelitian", 1000),
    ("R.3", "Luaran dan Dampak Penelitian", 1000),
    ("R.4", "Kebijakan PkM", 1000),
    ("R.5", "Proses PkM", 1000),
    ("R.6", "Luaran dan Dampak PkM", 1000),
    ("4.1", "Bidang Keilmuan", 2500),
    ("4.2", "Analisis Pengembangan Unit", 2500),
]

CODE_RE = re.compile(r"^([1-5]\.\d|[DEPILAR]\.?\d)\b\.?")
LKPS_REF_RE = re.compile(r"\b(?:Tabel\s+)?([DEPILAR]\.\d(?:\.\d)?)\b")
ANALYTICAL_MARKERS = re.compile(r"\b(ppepp|akar masalah|root cause|swot|tindak lanjut|evaluasi|perbaikan berkelanjutan|pelampauan|kelemahan|kendala|hambatan)\b", re.I)


def normalize_code(raw):
    c = raw.strip().rstrip(".")
    # Templat resmi menulis L2. dan L3. tanpa titik tengah -> normalkan ke L.2 dan L.3
    m = re.match(r"^([DEPILAR])(\d)$", c)
    if m:
        return f"{m.group(1)}.{m.group(2)}"
    return c


def analyze_led(path):
    doc = docx.Document(path)
    salah = []
    perhatian = []

    sections = {}
    current = "_HEADER"
    sections[current] = []

    lorem_count = 0
    instruction_leftovers = 0
    full_text = []

    for p in doc.paragraphs:
        txt = p.text.strip()
        if not txt:
            continue
        full_text.append(txt)
        low = txt.lower()
        if "lorem ipsum" in low or "duis aute irure" in low or "consectetur adipiscing" in low:
            lorem_count += 1
        if "uraian diupayakan tidak lebih" in low or "kaitkan dengan tabel-tabel sesuai pedoman" in low:
            instruction_leftovers += 1

        style = (p.style.name if p.style else "").lower()
        m = CODE_RE.match(txt)
        if m and ("heading" in style or len(txt) < 120):
            code = normalize_code(m.group(1))
            current = code
            sections.setdefault(current, [])
        else:
            sections.setdefault(current, []).append(txt)

    if lorem_count > 0:
        salah.append(f"Ditemukan {lorem_count} paragraf berisi teks placeholder 'Lorem ipsum'.")
    if instruction_leftovers > 0:
        perhatian.append(f"Ditemukan {instruction_leftovers} paragraf sisa petunjuk templat ('Uraian diupayakan tidak lebih...'). Hapus sebelum unggah ke DAISY.")

    sec_stats = {}
    for code, title, max_words in REQUIRED_SECTIONS:
        if code not in sections:
            salah.append(f"Bagian wajib '{code} {title}' tidak ditemukan pada dokumen LED.")
            continue
        body = " ".join(sections[code])
        words = len(body.split())
        sec_stats[code] = words
        if words < 40:
            salah.append(f"Bagian '{code} {title}' terlalu singkat ({words} kata) atau masih kosong.")
        elif words > int(max_words * 1.15):
            perhatian.append(f"Bagian '{code} {title}' melebihi anjuran batas kata ({words} kata; panduan ≤ {max_words} kata).")

    joined = "\n".join(full_text)
    refs_found = sorted(set(LKPS_REF_RE.findall(joined)))
    analytical_hits = len(ANALYTICAL_MARKERS.findall(joined))

    if "referensi" not in joined.lower() and "daftar pustaka" not in joined.lower():
        perhatian.append("Bagian Referensi (gaya APA author-date) tidak terdeteksi.")
    if analytical_hits < 15:
        perhatian.append(f"Indikator analisis reflektif (PPEPP/SWOT/akar masalah/tindak lanjut) rendah ({analytical_hits} kemunculan); pastikan LED analitis, bukan sekadar deskriptif.")

    return {
        "salah": salah,
        "perhatian": perhatian,
        "ringkasan": {
            "total_kata": len(joined.split()),
            "bagian_terdeteksi": len(sec_stats),
            "bagian_wajib": len(REQUIRED_SECTIONS),
            "kata_per_bagian": sec_stats,
            "rujukan_kode_tabel": refs_found,
            "indikator_analitis": analytical_hits,
        },
    }


def main():
    ap = argparse.ArgumentParser(description="Audit otomatis LED LAMDEPILAR 1.0 (.docx)")
    ap.add_argument("led", help="Path berkas LED (.docx)")
    ap.add_argument("--json", action="store_true", help="Keluarkan hasil dalam format JSON")
    args = ap.parse_args()

    res = analyze_led(args.led)
    if args.json:
        print(json.dumps(res, ensure_ascii=False, indent=2))
        return

    print(f"=== AUDIT LED: {args.led} ===")
    for s in res["salah"]:
        print(f"SALAH      {s}")
    for p in res["perhatian"]:
        print(f"PERHATIAN  {p}")
    r = res["ringkasan"]
    print(f"\nRingkasan: {len(res['salah'])} SALAH, {len(res['perhatian'])} PERHATIAN")
    print(f"  - Total kata          : {r['total_kata']}")
    print(f"  - Bagian terdeteksi   : {r['bagian_terdeteksi']}/{r['bagian_wajib']}")
    print(f"  - Indikator analitis  : {r['indikator_analitis']}")


if __name__ == "__main__":
    main()
