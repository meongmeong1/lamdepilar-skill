#!/usr/bin/env python3
"""Audit isi, tata bahasa baku (EYD V), anti-klise promosi, gaya AI, kontekstualisasi DEPILAR,
dan konsistensi sitasi APA pada dokumen LED / Suplemen LAMDEPILAR (.docx) — v1.3.0.
"""
import argparse
import json
import re
import sys

try:
    import docx
except ModuleNotFoundError:
    sys.exit(f"Pustaka 'python-docx' belum terpasang pada Python aktif. Jalankan:\n  {sys.executable} -m pip install python-docx openpyxl")

# Kata tidak baku umum di dokumen akreditasi Indonesia -> bentuk baku
NONSTANDARD_WORDS = {
    r"\banalisa\b": "analisis",
    r"\bpraktek\b": "praktik",
    r"\bsistim\b": "sistem",
    r"\bmetoda\b": "metode",
    r"\baktifitas\b": "aktivitas",
    r"\bkwalitas\b": "kualitas",
    r"\bkwantitas\b": "kuantitas",
    r"\bprosentase\b": "persentase",
    r"\bprosentasi\b": "persentase",
    r"\bresiko\b": "risiko",
    r"\bstandart\b": "standar",
    r"\bijasah\b": "ijazah",
    r"\bjadual\b": "jadwal",
    r"\bterimakasih\b": "terima kasih",
    r"\bdi\s+(lakukan|susun|evaluasi|tetapkan|laksanakan|kelola|kembangkan|peroleh|gunakan|capai|ukur|nilai|audit)\b": "awalan 'di-' harus dirangkai (tanpa spasi)",
}

# Frasa promotif / klise tanpa data yang dilarang Buku 6 Bab 2.5
PROMO_PHRASES = [
    r"\bsangat baik\b",
    r"\bsangat optimal\b",
    r"\bsangat unggul\b",
    r"\bberkomitmen penuh\b",
    r"\bterus berkomitmen\b",
    r"\bberjalan dengan lancar\b",
    r"\bberjalan dengan baik\b",
    r"\bmeningkat secara signifikan\b",
    r"\bdi era globalisasi\b",
    r"\btidak hanya itu\b",
    r"\bhal ini menunjukkan bahwa\b",
]

# Penanda kontekstualisasi rumpun DEPILAR (Buku 6 Bab 2.5)
DEPILAR_CONTEXT_TERMS = [
    ("Ekologi / Lingkungan / Keberlanjutan", r"ekologi|berkelanjutan|lingkungan|energi|hijau|iklim"),
    ("Budaya / Nusantara / Spasial", r"nusantara|budaya|kearifan lokal|spasial|cagar budaya|urbanisasi|permukiman"),
    ("Transformasi Digital (BIM / AI / Komputasi / Fabrikasi)", r"\bbim\b|building information|komputasi|kecerdasan|artificial intelligence|fabrikasi digital|arsitektur digital|\bgis\b"),
    ("Pembelajaran Khas Studio / Praktik / Profesi", r"studio|praktikum|organisasi profesi|\biai\b|\baspi\b|dudika|magang|kerja praktik"),
]

# Pola sitasi APA dalam teks: (Nama, 2024) atau (Nama & Nama, 2023) atau (Nama dkk., 2022)
APA_CITE_RE = re.compile(r"\(([A-Z][A-Za-z\-]+(?:\s+(?:&|dan|et al\.|dkk\.))?(?:\s+[A-Z][A-Za-z\-]+)?),\s*((?:19|20)\d{2}[a-z]?)\)")


def analyze_language(path):
    doc = docx.Document(path)
    salah = []
    perhatian = []

    nonstandard_hits = {}
    promo_hits = {}
    long_sentences = 0
    total_sentences = 0

    body_paras = []
    ref_paras = []
    in_ref = False

    for p in doc.paragraphs:
        t = p.text.strip()
        if not t:
            continue
        low = t.lower()
        if re.match(r"^(referensi|daftar pustaka)\b", low) and len(t) < 40:
            in_ref = True
            continue
        if in_ref and re.match(r"^(daftar lampiran|lampiran\b)", low):
            in_ref = False
        if in_ref:
            ref_paras.append(t)
        else:
            body_paras.append(t)

        # Cek kata tidak baku
        for pat, fix in NONSTANDARD_WORDS.items():
            cnt = len(re.findall(pat, low))
            if cnt:
                key = pat.replace(r"\b", "") + f" -> {fix}"
                nonstandard_hits[key] = nonstandard_hits.get(key, 0) + cnt

        # Cek frasa promotif / klise AI
        for pat in PROMO_PHRASES:
            cnt = len(re.findall(pat, low))
            if cnt:
                lbl = pat.replace(r"\b", "")
                promo_hits[lbl] = promo_hits.get(lbl, 0) + cnt

        # Cek panjang kalimat (> 38 kata -> sulit dibaca asesor)
        if not in_ref and len(t.split()) >= 15:
            for sent in re.split(r"(?<=[.!?])\s+", t):
                w = len(sent.split())
                if w >= 6:
                    total_sentences += 1
                    if w > 38:
                        long_sentences += 1

    # Laporkan seluruh temuan bahasa secara penuh (tanpa pemotongan daftar)
    if nonstandard_hits:
        top = [f"{k} ({v}x)" for k, v in sorted(nonstandard_hits.items(), key=lambda x: -x[1])]
        perhatian.append(f"Kata tidak baku / kesalahan EYD V ({sum(nonstandard_hits.values())} temuan): " + "; ".join(top) + ".")

    total_promo = sum(promo_hits.values())
    if total_promo >= 3:
        top = [f"'{k}' ({v}x)" for k, v in sorted(promo_hits.items(), key=lambda x: -x[1])]
        perhatian.append(f"Terdeteksi {total_promo} frasa promotif/klise AI (Buku 6 melarang narasi promosi tanpa data): " + ", ".join(top) + ".")

    pct_long = round(100.0 * long_sentences / total_sentences, 1) if total_sentences else 0.0
    if pct_long > 25.0:
        perhatian.append(f"{pct_long}% kalimat ({long_sentences}/{total_sentences}) terlalu panjang (> 38 kata); pecah agar lebih lugas dan mudah dibaca asesor.")

    # Cek kontekstualisasi rumpun DEPILAR
    full_body = "\n".join(body_paras)
    low_body = full_body.lower()
    missing_ctx = [lbl for lbl, pat in DEPILAR_CONTEXT_TERMS if not re.search(pat, low_body)]
    if missing_ctx:
        perhatian.append("Kontekstualisasi keilmuan DEPILAR (Buku 6 Bab 2.5) belum tampak pada aspek: " + "; ".join(missing_ctx) + ".")

    # Cek konsistensi sitasi APA (teks vs daftar referensi)
    cites = set(APA_CITE_RE.findall(full_body))
    ref_text = "\n".join(ref_paras).lower()
    missing_in_refs = []
    if cites and ref_paras:
        for author, year in sorted(cites):
            surname = author.split()[0].lower()
            if surname not in ref_text or year not in ref_text:
                missing_in_refs.append(f"({author}, {year})")
        if missing_in_refs:
            salah.append(f"Sitasi APA di teks tidak ditemukan di Daftar Referensi ({len(missing_in_refs)} sitasi): {', '.join(missing_in_refs)}.")
    elif cites and not ref_paras:
        perhatian.append(f"Terdapat {len(cites)} sitasi gaya APA di teks, tetapi bagian 'Referensi' / 'Daftar Pustaka' tidak terdeteksi.")

    return {
        "salah": salah,
        "perhatian": perhatian,
        "ringkasan": {
            "total_kata_tidak_baku": sum(nonstandard_hits.values()),
            "total_frasa_promotif_ai": total_promo,
            "kalimat_terlalu_panjang": long_sentences,
            "persen_kalimat_panjang": pct_long,
            "konteks_depilar_terpenuhi": len(DEPILAR_CONTEXT_TERMS) - len(missing_ctx),
            "konteks_depilar_total": len(DEPILAR_CONTEXT_TERMS),
            "sitasi_apa_terdeteksi": len(cites),
            "entri_referensi_terdeteksi": len(ref_paras),
        },
    }


def main():
    ap = argparse.ArgumentParser(description="Audit tata bahasa EYD V, anti-promosi, gaya AI, & sitasi APA (.docx)")
    ap.add_argument("docx_path", help="Path berkas LED atau Suplemen (.docx)")
    ap.add_argument("--json", action="store_true", help="Keluarkan hasil dalam format JSON")
    args = ap.parse_args()

    res = analyze_language(args.docx_path)
    if args.json:
        print(json.dumps(res, ensure_ascii=False, indent=2))
        return

    print(f"=== AUDIT ISI & TATA BAHASA: {args.docx_path} ===")
    for s in res["salah"]:
        print(f"SALAH      {s}")
    for p in res["perhatian"]:
        print(f"PERHATIAN  {p}")
    print(f"\nRingkasan: {len(res['salah'])} SALAH, {len(res['perhatian'])} PERHATIAN")
    for k, v in res["ringkasan"].items():
        print(f"  - {k}: {v}")


if __name__ == "__main__":
    main()
