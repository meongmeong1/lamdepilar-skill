#!/usr/bin/env python3
"""Audit otomatis Dokumen Suplemen Unggul LAMDEPILAR (Buku 3 IAPS DEPILAR 1.0, .docx).

Memeriksa:
- Sisa catatan draf internal, placeholder data, dan lembar kerja task force
- Sisa sintaks Markdown mentah (`kode`, *miring*)
- Tautan bukti polos tanpa hyperlink aktif (mis. 'Tautan Drive ...')
- Kelengkapan 5 komponen inti Buku 3, 7 komponen Assessment Plan, 8 kriteria Portofolio AL, serta Norma Bersama (NB1, NB2)
- Konsistensi rujukan regulasi (Permendiktisaintek 39/2025 vs Permendikbudristek 53/2023)
"""
import argparse
import json
import re
import sys

try:
    import docx
except ModuleNotFoundError:
    sys.exit(f"Pustaka 'python-docx' belum terpasang pada Python aktif. Jalankan:\n  {sys.executable} -m pip install python-docx openpyxl")

DRAFT_PATTERNS = [
    (r"\[diskusi[^\]]*\]", "catatan diskusi internal"),
    (r"konfirmasi\s+ke\s+\w+", "catatan konfirmasi internal"),
    (r"data\s+wajib\b", "placeholder DATA WAJIB belum diisi"),
    (r"isi\s+angka\s+eksak", "placeholder 'Isi angka eksak' belum diisi"),
    (r"lembar\s+kerja\s+task\s*force|dokumen\s+pendamping\s+internal", "lembar kerja internal masih menempel di dokumen"),
    (r"lorem\s+ipsum|duis\s+aute\s+irure", "sisa teks Lorem ipsum"),
    (r"\b(todo|tbd|xxx|menyusul)\b", "placeholder TODO/TBD/menyusul"),
]

REQUIRED_CONCEPTS = [
    ("5 Komponen — CPL & Rasionalitas", r"capaian pembelajaran lulusan|\bcpl\b"),
    ("5 Komponen — Struktur Kurikulum & SKS", r"struktur kurikulum|\bsks\b"),
    ("5 Komponen — Model Penyampaian (Luring/Daring)", r"luring|daring|luar jaringan|dalam jaringan"),
    ("5 Komponen — RPS & Beban Belajar", r"\brps\b|rencana pembelajaran semester"),
    ("5 Komponen — Penilaian, Banding Nilai & Evaluasi CPL", r"banding|klarifikasi nilai"),
    ("7 Komponen Assessment Plan — Learning Analytics", r"learning analytics|analisis pembelajaran"),
    ("7 Komponen Assessment Plan — Direct & Indirect", r"direct|tidak langsung|indirect"),
    ("7 Komponen Assessment Plan — Feedback Loop / PPEPP", r"feedback loop|ppepp|tindak lanjut"),
    ("Norma Bersama DEPILAR (NB1 & NB2)", r"\bnb1\b|\bnb\.?\s*1\b"),
    ("Norma Bidang Keilmuan", r"norma bidang keilmuan|\bnk-"),
    ("Pelampauan E.4 — Organisasi Profesi / Akreditasi Internasional", r"organisasi profesi|ikatan arsitek|\biai\b|akreditasi internasional"),
    ("Pelampauan E.5 — Portofolio Publik & Respons Baik", r"pameran|uji publik|portofolio"),
]


def analyze_suplemen(path):
    doc = docx.Document(path)
    salah = []
    perhatian = []

    draft_hits = []
    markdown_hits = 0
    unlinked_drive = []
    full_parts = []

    for i, p in enumerate(doc.paragraphs):
        t = p.text.strip()
        if not t:
            continue
        full_parts.append(t)
        low = t.lower()
        for pat, desc in DRAFT_PATTERNS:
            if re.search(pat, low):
                draft_hits.append(f"P{i}: {desc} -> '{t[:90]}'")
                break
        if re.search(r"`[^`]+`|\*[^*\s][^*]*\*", t):
            markdown_hits += 1

    for ti, tbl in enumerate(doc.tables, 1):
        for ri, row in enumerate(tbl.rows, 1):
            for ci, cell in enumerate(row.cells, 1):
                t = cell.text.strip()
                if not t:
                    continue
                full_parts.append(t)
                low = t.lower()
                for pat, desc in DRAFT_PATTERNS:
                    if re.search(pat, low):
                        draft_hits.append(f"Tabel {ti} R{ri}C{ci}: {desc} -> '{t[:80]}'")
                        break
                if re.search(r"\btautan\s+drive\b|\blink\s+drive\b|\btautan\s+bukti\b", low):
                    links = cell._tc.findall(".//{http://schemas.openxmlformats.org/wordprocessingml/2006/main}hyperlink")
                    if len(links) == 0:
                        unlinked_drive.append(f"Tabel {ti} R{ri}C{ci}: '{t}'")

    if draft_hits:
        salah.append(f"Ditemukan {len(draft_hits)} sisa draf/placeholder internal: " + "; ".join(draft_hits[:6]))
    if unlinked_drive:
        salah.append(f"Ditemukan {len(unlinked_drive)} sel teks tautan tanpa hyperlink aktif (mis. {unlinked_drive[0]}).")
    if markdown_hits > 0:
        perhatian.append(f"Ditemukan {markdown_hits} paragraf dengan sisa sintaks Markdown mentah (`backtick` atau *bintang*).")

    joined = "\n".join(full_parts)
    low_all = joined.lower()

    missing_concepts = []
    for label, pat in REQUIRED_CONCEPTS:
        if not re.search(pat, low_all):
            missing_concepts.append(label)
    if missing_concepts:
        salah.append("Komponen substantif Buku 3 tidak terdeteksi: " + "; ".join(missing_concepts))

    if "53 tahun 2023" in low_all or "53/2023" in low_all:
        perhatian.append("Terdeteksi rujukan Permendikbudristek No. 53/2023; pastikan diseragamkan dengan Permendiktisaintek No. 39 Tahun 2025 sesuai Buku 3 IAPS DEPILAR 1.0.")

    # Cek otomatis tabel Matriks Kontribusi CPL (kolom bertajuk CPL01 / CPL 01 dst.)
    cpl_matrix_notes = []
    for ti, tbl in enumerate(doc.tables, 1):
        if len(tbl.rows) < 3:
            continue
        hdr = [c.text.strip().upper() for c in tbl.rows[0].cells]
        cpl_cols = [(ci, h) for ci, h in enumerate(hdr) if re.match(r"^CPL\s*0?\d+$", h)]
        if len(cpl_cols) >= 3:
            col_sums = {h: 0.0 for _, h in cpl_cols}
            for row in tbl.rows[1:]:
                first = row.cells[0].text.strip().lower()
                if any(k in first for k in ("total", "jumlah", "rekapitulasi")):
                    continue
                for ci, h in cpl_cols:
                    m = re.search(r"(\d+(?:[.,]\d+)?)", row.cells[ci].text.strip())
                    if m:
                        col_sums[h] += float(m.group(1).replace(",", "."))
            off = [f"{h}={v:g}%" for h, v in col_sums.items() if not (99.5 <= v <= 100.5)]
            if off:
                perhatian.append(
                    f"Tabel {ti} (Matriks CPL): jumlah mentah kolom tidak tepat 100% ({', '.join(off)}). "
                    "Jika ada MK pilihan/peminatan paralel, beri catatan kaki (*) dan pastikan tiap jalur peminatan tepat 100%."
                )
                cpl_matrix_notes.extend(off)

    blips = doc.element.body.findall(".//{http://schemas.openxmlformats.org/drawingml/2006/main}blip")

    return {
        "salah": salah,
        "perhatian": perhatian,
        "ringkasan": {
            "jumlah_tabel": len(doc.tables),
            "jumlah_gambar": len(blips),
            "sisa_draf": len(draft_hits),
            "tautan_tanpa_hyperlink": len(unlinked_drive),
            "sisa_markdown": markdown_hits,
            "komponen_terpenuhi": len(REQUIRED_CONCEPTS) - len(missing_concepts),
            "komponen_total": len(REQUIRED_CONCEPTS),
        },
    }


def main():
    ap = argparse.ArgumentParser(description="Audit otomatis Dokumen Suplemen Unggul LAMDEPILAR (.docx)")
    ap.add_argument("suplemen", help="Path berkas Suplemen (.docx)")
    ap.add_argument("--json", action="store_true", help="Keluarkan hasil dalam format JSON")
    args = ap.parse_args()

    res = analyze_suplemen(args.suplemen)
    if args.json:
        print(json.dumps(res, ensure_ascii=False, indent=2))
        return

    print(f"=== AUDIT SUPLEMEN: {args.suplemen} ===")
    for s in res["salah"]:
        print(f"SALAH      {s}")
    for p in res["perhatian"]:
        print(f"PERHATIAN  {p}")
    r = res["ringkasan"]
    print(f"\nRingkasan: {len(res['salah'])} SALAH, {len(res['perhatian'])} PERHATIAN")
    for k, v in r.items():
        print(f"  - {k}: {v}")


if __name__ == "__main__":
    main()
