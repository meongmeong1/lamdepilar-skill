#!/usr/bin/env python3
"""Ekspor hasil audit kesiapan akreditasi LAMDEPILAR (JSON dari cek_silang.py) menjadi laporan Word (.docx) mendalam siap RTM — v1.2.0."""
import argparse
import datetime
import json
import sys

try:
    import docx
    from docx.shared import Pt, RGBColor
except ModuleNotFoundError:
    sys.exit(f"Pustaka 'python-docx' belum terpasang pada Python aktif. Jalankan:\n  {sys.executable} -m pip install python-docx openpyxl")


def add_heading(doc, text, level=1):
    h = doc.add_heading(text, level=level)
    for run in h.runs:
        run.font.color.rgb = RGBColor(0x14, 0x2B, 0x3A)
    return h


def add_table(doc, headers, rows):
    tbl = doc.add_table(rows=1, cols=len(headers))
    tbl.style = "Table Grid"
    for i, h in enumerate(headers):
        p = tbl.rows[0].cells[i].paragraphs[0]
        r = p.add_run(str(h))
        r.bold = True
    for row in rows:
        c = tbl.add_row().cells
        for i, val in enumerate(row):
            c[i].text = str(val)
    return tbl


def export_docx(data, out_path, prodi="Program Studi"):
    doc = docx.Document()
    doc.styles["Normal"].font.name = "Calibri"
    doc.styles["Normal"].font.size = Pt(10)

    title = doc.add_heading("LAPORAN AUDIT KESIAPAN AKREDITASI LAMDEPILAR (IAPS DEPILAR 1.0)", level=0)
    for r in title.runs:
        r.font.color.rgb = RGBColor(0x14, 0x2B, 0x3A)
    doc.add_paragraph(
        f"Program Studi: {prodi} | Jenjang: {data.get('jenjang', '-')} | "
        f"Rumpun: {data.get('bidang', '-').title()} | Tanggal Audit: {datetime.date.today().isoformat()}"
    )
    doc.add_paragraph(
        "Pernyataan Penyangkalan (Disclaimer): Perangkat ini merupakan instrumen bantu audit internal dan "
        "supervisi mandiri (self-supervision) bagi UPPS serta Tim Penyusun Akreditasi, dan tidak menggantikan "
        "peran, pertimbangan akademik, verifikasi faktual, maupun tanggung jawab profesional sumber daya manusia "
        "dalam menyusun serta mengesahkan dokumen akreditasi. Seluruh hasil simulasi bersifat indikatif berbasis "
        "Peraturan LAMDEPILAR No. 10 Tahun 2026 (IAPS DEPILAR 1.0), sedangkan penetapan status akreditasi "
        "sepenuhnya merupakan kewenangan resmi LAMDEPILAR."
    )

    # 1. Ringkasan Eksekutif
    add_heading(doc, "1. Ringkasan Eksekutif Kesiapan", level=1)
    summary_rows = []
    if "simulasi_buku4" in data:
        sim = data["simulasi_buku4"]
        summary_rows.extend([
            ("Simulasi Nilai Akreditasi (NA)", f"{sim['nilai_akreditasi']} / 400 ({sim['persentase']}%)"),
            ("Elemen Memenuhi Standar (Skor ≥ 2)", f"{sim['elemen_memenuhi_persen']}% (syarat minimal ≥ 80%)"),
            ("Kriteria dengan Pelampauan (Skor 4)", f"{len(sim['kriteria_pelampauan'])}/7: {', '.join(sim['kriteria_pelampauan']) or 'Belum ada'}"),
            ("Estimasi Status Akreditasi", sim["estimasi_status"]),
        ])
    for bagian, label in [
        ("led", "LED (.docx)"),
        ("lkps", "LKPS (.xlsx)"),
        ("suplemen", "Suplemen Unggul (.docx)"),
        ("bahasa_led", "Isi & Tata Bahasa LED (EYD V / APA)"),
        ("bahasa_suplemen", "Isi & Tata Bahasa Suplemen (EYD V / APA)"),
    ]:
        if bagian in data:
            summary_rows.append((f"Audit {label}", f"{len(data[bagian]['salah'])} SALAH (Blocker), {len(data[bagian]['perhatian'])} PERHATIAN"))
    if "tautan" in data:
        t = data["tautan"]
        summary_rows.append((
            "Audit Tautan Bukti",
            f"{t['total_url_unik']} URL unik | {t['total_placeholder_tanpa_link']} placeholder tanpa hyperlink",
        ))
    add_table(doc, ["Parameter", "Nilai / Status"], summary_rows or [("Status", "Tidak ada modul dokumen yang diaudit")])

    # 2. Matriks Status 4 Syarat Kunci Unggul 5 Tahun (Tabel 6 Buku 4)
    add_heading(doc, "2. Status Syarat Kunci Terakreditasi Unggul 5 Tahun (Buku 4 Tabel 6)", level=1)
    jenjang = data.get("jenjang", "S1")
    sk_auto = data.get("lkps", {}).get("ringkasan", {}).get("syarat_kunci_otomatis", {})
    sup_ok = "ADA (PERLU VERIFIKASI SUBSTANSI & OP)" if "suplemen" in data else "BELUM DIAUDIT"
    if "suplemen" in data and len(data["suplemen"]["salah"]) > 0:
        sup_ok = f"BELUM SIAP ({len(data['suplemen']['salah'])} Blocker pada Suplemen)"
    syarat_rows = [
        ("E.4 Penilaian & Evaluasi", "Menyajikan Suplemen E.4 + bukti pelibatan OP sistemik / akreditasi internasional", sup_ok),
        ("E.5 Kompetensi & CPL", "Menyajikan Suplemen Portofolio E.5 + bukti respons baik publik & OP", sup_ok),
        ("P.1 Dosen & Tendik", f"Rasio DTPS ≤ 1:30 (1:40 Lingkungan) & ≥ 50% jafung sesuai jenjang ({jenjang})", sk_auto.get("P.1_rasio_dan_jafung", "PERLU_DATA_LKPS")),
        ("R.3 Luaran Mhs/Lulusan", "≥ 10% (Diploma/S1/S2/Profesi) atau ≥ 5% (S3) punya karya inovasi/publikasi", "VERIFIKASI_MANUAL_R3"),
        ("A.2 Mitra Internasional (Tabel 5)", "Kerja sama terimplementasi dengan mitra internasional", sk_auto.get("A_mitra_internasional", "PERLU_DATA_LKPS")),
    ]
    add_table(doc, ["Elemen Syarat Kunci", "Ketentuan Resmi Buku 4", "Status Audit"], syarat_rows)

    # 3. Temuan Kritis & Peringatan per Dokumen
    add_heading(doc, "3. Temuan Kritis (Blocker) & Peringatan per Dokumen", level=1)
    for bagian, label in [
        ("led", "3.1 Laporan Evaluasi Diri (LED)"),
        ("lkps", "3.2 Laporan Kinerja Program Studi (LKPS)"),
        ("suplemen", "3.3 Dokumen Suplemen Unggul (Buku 3)"),
        ("bahasa_led", "3.4 Audit Isi, Tata Bahasa EYD V & Sitasi APA (LED)"),
        ("bahasa_suplemen", "3.5 Audit Isi, Tata Bahasa EYD V & Sitasi APA (Suplemen)"),
    ]:
        if bagian not in data:
            continue
        add_heading(doc, label, level=2)
        for s in data[bagian]["salah"]:
            doc.add_paragraph(f"[SALAH] {s}", style="List Bullet")
        for p in data[bagian]["perhatian"]:
            doc.add_paragraph(f"[PERHATIAN] {p}", style="List Bullet")
        if not data[bagian]["salah"] and not data[bagian]["perhatian"]:
            doc.add_paragraph("Tidak ditemukan galat teknis atau peringatan otomatis.")

    # 4. Pengecekan Silang Lintas Dokumen
    add_heading(doc, "4. Pengecekan Silang Lintas Dokumen (LED ↔ LKPS ↔ Suplemen)", level=1)
    for item in data.get("silang", []):
        doc.add_paragraph(item, style="List Bullet")
    if not data.get("silang"):
        doc.add_paragraph("Tidak ada temuan kontradiksi silang yang terdeteksi secara otomatis.")

    # 5. Audit Per-Bagian LED (jika tersedia)
    led_detail = data.get("led", {}).get("ringkasan", {}).get("detail_per_bagian", [])
    if led_detail:
        add_heading(doc, "5. Rincian Audit Per-Bagian LED (Buku 6)", level=1)
        rows = [
            (d["kode"], d["judul"], f"{d['kata']} / {d['batas']}", d["status"], d["ppepp"], ", ".join(d["rujukan_lkps"]) or "-")
            for d in led_detail
        ]
        add_table(doc, ["Kode", "Subbagian", "Kata / Batas", "Status", "Penanda PPEPP", "Rujukan LKPS"], rows)

    # 6. Audit Tautan Bukti
    if "tautan" in data:
        add_heading(doc, "6. Audit Tautan Bukti & Aksesibilitas", level=1)
        t = data["tautan"]
        if t.get("contoh_placeholder"):
            add_table(
                doc,
                ["Berkas", "Lokasi", "Teks Placeholder Tanpa Hyperlink"],
                [(x["berkas"], x["sumber"], x["teks"]) for x in t["contoh_placeholder"]],
            )
        if t.get("hasil_http"):
            add_table(
                doc,
                ["Status HTTP", "URL", "Catatan"],
                [(h["status"], h["url"], h["catatan"] or "-") for h in t["hasil_http"]],
            )
        if not t.get("contoh_placeholder") and not t.get("hasil_http"):
            doc.add_paragraph(f"Ditemukan {t['total_url_unik']} URL unik dan 0 placeholder tanpa hyperlink. Jalankan dengan --cek-http untuk verifikasi akses daring.")

    # 7. Indikator Kunci LKPS
    if "lkps" in data and data["lkps"]["ringkasan"].get("indikator"):
        add_heading(doc, "7. Ringkasan Indikator Kuantitatif LKPS", level=1)
        add_table(doc, ["Indikator", "Nilai"], [(k, v) for k, v in data["lkps"]["ringkasan"]["indikator"].items()])

    # 8. Simulasi Skor Buku 4
    if "simulasi_buku4" in data:
        add_heading(doc, "8. Rincian Simulasi Skor 30 Elemen (Buku 4 Tabel 3)", level=1)
        add_table(
            doc,
            ["Elemen", "Bobot", "Skor (0–4)", "Nilai (Skor × Bobot)"],
            [(r["elemen"], r["bobot"], r["skor"], r["nilai"]) for r in data["simulasi_buku4"]["rincian"]],
        )

    # 9. Matriks Rencana Tindak Lanjut (RTL) Prioritas untuk RTM (memuat SELURUH temuan tanpa pemotongan)
    add_heading(doc, "9. Matriks Rencana Tindak Lanjut (RTL) Prioritas — Siap RTM", level=1)
    rtl_rows = []
    for bagian, lbl in [("led", "LED"), ("lkps", "LKPS"), ("suplemen", "Suplemen"), ("bahasa_led", "Bahasa LED"), ("bahasa_suplemen", "Bahasa Suplemen")]:
        if bagian in data:
            for s in data[bagian]["salah"]:
                rtl_rows.append(("P0 — Blocker DAISY", lbl, s, "[Isi PJ]", "[Isi Target]"))
    for item in data.get("silang", []):
        rtl_rows.append(("P1 — Cek Silang", "LED↔LKPS", item, "[Isi PJ]", "[Isi Target]"))
    for bagian, lbl in [("led", "LED"), ("lkps", "LKPS"), ("suplemen", "Suplemen"), ("bahasa_led", "Bahasa LED"), ("bahasa_suplemen", "Bahasa Suplemen")]:
        if bagian in data:
            for p in data[bagian]["perhatian"]:
                rtl_rows.append(("P2 — Penguatan", lbl, p, "[Isi PJ]", "[Isi Target]"))
    add_table(
        doc,
        ["Prioritas", "Dokumen", "Temuan / Tindakan Perbaikan", "Penanggung Jawab", "Target Selesai"],
        rtl_rows or [("OK", "-", "Tidak ada temuan prioritas otomatis.", "-", "-")],
    )

    doc.save(out_path)
    print("Laporan audit Word (v1.2.0) dibuat:", out_path)


def main():
    ap = argparse.ArgumentParser(description="Ekspor hasil JSON cek_silang.py menjadi laporan Word (.docx) mendalam siap RTM")
    ap.add_argument("audit_json", help="Berkas JSON hasil keluaran cek_silang.py --keluar-json")
    ap.add_argument("--keluar", default="Laporan-Audit-LAMDEPILAR.docx", help="Path berkas .docx keluaran")
    ap.add_argument("--prodi", default="Program Studi Pengusul", help="Nama Program Studi untuk judul laporan")
    args = ap.parse_args()

    with open(args.audit_json, encoding="utf-8") as f:
        data = json.load(f)
    export_docx(data, args.keluar, prodi=args.prodi)


if __name__ == "__main__":
    main()
