#!/usr/bin/env python3
"""Audit otomatis mendalam file LED LAMDEPILAR (IAPS DEPILAR 1.0, .docx) — v1.2.0.

Memeriksa sesuai Buku 2, Buku 6, dan Templat LED 1.0:
- Kelengkapan struktur 37 bagian wajib Bab 1 s.d. Bab 5 + sub-topik inti Bab 4.1 & Bab 4.2
- Batas kata per subbagian (500 / 1000 / 2500 kata)
- Sisa teks contoh / placeholder ('Lorem ipsum', 'Uraian diupayakan...', 'Lengkapi')
- Audit PER-ELEMEN (Bab 3): cek apakah tiap elemen memiliki penanda analitis PPEPP/akar masalah/tindak lanjut DAN merujuk tabel LKPS wajibnya sesuai pemetaan Buku 2 <-> LKPS
"""
import argparse
import json
import re
import sys

try:
    import docx
except ModuleNotFoundError:
    sys.exit(f"Pustaka 'python-docx' belum terpasang pada Python aktif. Jalankan:\n  {sys.executable} -m pip install python-docx openpyxl")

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
    ("5", "Penutup", 500),
]

# Pemetaan rujukan tabel LKPS wajib per elemen LED (sesuai Buku 6 & pemetaan kode LED <-> LKPS)
EXPECTED_LKPS_REFS = {
    "D.1": ["D.1"],
    "E.1": ["E.2.1", "E.4.1", "E.4.2"],
    "E.2": ["E.1.1", "E.1.3"],
    "E.3": ["E.2.1", "E.3.1"],
    "E.5": ["E.4.1", "E.4.2", "E.4.3"],
    "P.1": ["P.1.1", "P.1.2", "P.1.3"],
    "L.1": ["L.1.1", "L.1.2"],
    "L.4": ["L.4.1", "L.4.2"],
    "A.1": ["A.1"],
    "A.4": ["A.5.1", "A.5.2", "A.5.3", "A.5.4", "A.5.5", "A.5.6"],
    "R.3": ["R.3.1", "R.3.2"],
    "R.6": ["R.6.1", "R.6.2"],
}

BAB4_SUBTOPICS = [
    ("4.1 — Standar Kinerja Mahasiswa", r"standar kinerja mahasiswa"),
    ("4.1 — Sistem Penilaian & Evaluasi", r"sistem penilaian dan evaluasi"),
    ("4.1 — Matriks Penyelarasan MK & Teknik Penilaian", r"matrik[s]? penyelarasan mata kuliah"),
    ("4.1 — Evaluasi CPL (Tujuan & Mekanisme)", r"evaluasi capaian pembelajaran lulusan"),
    ("4.1 — Matriks Relasi MK & Standar Kinerja", r"matrik[s]? relasi mata kuliah"),
    ("4.2 — Tujuan & Metode Analisis Komprehensif", r"tujuan analisis komprehensif|metode analisis"),
    ("4.2 — Hasil Analisis Komprehensif", r"hasil analisis komprehensif"),
]

CODE_RE = re.compile(r"^([1-5]\.\d|[DEPILAR]\.?\d|5(?=\s+Penutup))\b\.?", re.I)
LKPS_REF_RE = re.compile(r"\b(?:Tabel\s+)?([DEPILAR]\.\d(?:\.\d)?)\b")
ANALYTICAL_MARKERS = re.compile(
    r"\b(ppepp|akar masalah|root cause|swot|tindak lanjut|evaluasi|perbaikan berkelanjutan|pelampauan|kelemahan|kendala|hambatan|mitigasi|analisis)\b",
    re.I,
)


def normalize_code(raw):
    c = raw.strip().rstrip(".")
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
        if current == "5" and re.match(r"^(referensi|daftar pustaka|daftar lampiran)\b", low):
            current = "_FOOTER"
            sections.setdefault(current, [])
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

    sec_detail = []
    weak_ppepp = []
    missing_lkps_in_elem = []

    for code, title, max_words in REQUIRED_SECTIONS:
        if code not in sections:
            salah.append(f"Bagian wajib '{code} {title}' tidak ditemukan pada dokumen LED.")
            sec_detail.append({"kode": code, "judul": title, "kata": 0, "batas": max_words, "status": "HILANG", "ppepp": 0, "rujukan_lkps": []})
            continue
        body = " ".join(sections[code])
        words = len(body.split())
        ppepp_hits = len(ANALYTICAL_MARKERS.findall(body))
        refs_sec = sorted(set(LKPS_REF_RE.findall(body)))

        status = "OK"
        if words < 40:
            status = "TERLALU_SINGKAT"
            salah.append(f"Bagian '{code} {title}' terlalu singkat ({words} kata) atau masih kosong.")
        elif words > int(max_words * 1.15):
            status = "LEBIH_BATAS_KATA"
            perhatian.append(f"Bagian '{code} {title}' melebihi anjuran batas kata ({words} kata; panduan ≤ {max_words} kata).")

        if re.match(r"^[DEPILAR]\.\d$", code):
            if ppepp_hits == 0 and words >= 40:
                weak_ppepp.append(code)
            req_refs = EXPECTED_LKPS_REFS.get(code, [])
            if req_refs and not any(r in refs_sec for r in req_refs):
                missing_lkps_in_elem.append(f"{code} (harus merujuk {'/'.join(req_refs)})")

        sec_detail.append({
            "kode": code, "judul": title, "kata": words, "batas": max_words,
            "status": status, "ppepp": ppepp_hits, "rujukan_lkps": refs_sec,
        })

    if weak_ppepp:
        perhatian.append(f"Elemen Bab 3 tanpa penanda analisis PPEPP/evaluasi/akar masalah ({len(weak_ppepp)} elemen): {', '.join(weak_ppepp)}.")
    if missing_lkps_in_elem:
        perhatian.append(f"Elemen Bab 3 belum mengutip tabel LKPS pasangannya ({len(missing_lkps_in_elem)} elemen): " + "; ".join(missing_lkps_in_elem) + ".")

    joined = "\n".join(full_text)
    low_all = joined.lower()
    refs_found = sorted(set(LKPS_REF_RE.findall(joined)))
    analytical_hits = len(ANALYTICAL_MARKERS.findall(joined))

    missing_bab4 = [lbl for lbl, pat in BAB4_SUBTOPICS if not re.search(pat, low_all)]
    if missing_bab4:
        perhatian.append("Sub-topik wajib Bab 4 belum terdeteksi: " + "; ".join(missing_bab4) + ".")

    if "referensi" not in low_all and "daftar pustaka" not in low_all:
        perhatian.append("Bagian Referensi (gaya APA author-date) tidak terdeteksi.")

    return {
        "salah": salah,
        "perhatian": perhatian,
        "ringkasan": {
            "total_kata": len(joined.split()),
            "bagian_terdeteksi": sum(1 for d in sec_detail if d["status"] != "HILANG"),
            "bagian_wajib": len(REQUIRED_SECTIONS),
            "detail_per_bagian": sec_detail,
            "rujukan_kode_tabel": refs_found,
            "indikator_analitis": analytical_hits,
        },
    }


def main():
    ap = argparse.ArgumentParser(description="Audit otomatis mendalam LED LAMDEPILAR 1.0 (.docx)")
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
