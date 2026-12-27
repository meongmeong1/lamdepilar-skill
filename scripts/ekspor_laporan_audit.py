#!/usr/bin/env python3
"""Ekspor hasil audit kesiapan akreditasi LAMDEPILAR (JSON dari cek_silang.py) menjadi laporan Word (.docx) siap RTM."""
import argparse
import datetime
import json
import docx
from docx.shared import Pt, RGBColor


def add_heading(doc, text, level=1):
    h = doc.add_heading(text, level=level)
    for run in h.runs:
        run.font.color.rgb = RGBColor(0x14, 0x2B, 0x3A)
    return h


def add_kv_table(doc, rows):
    tbl = doc.add_table(rows=1, cols=2)
    tbl.style = "Table Grid"
    hdr = tbl.rows[0].cells
    hdr[0].text, hdr[1].text = "Parameter", "Nilai / Status"
    for k, v in rows:
        c = tbl.add_row().cells
        c[0].text = str(k)
        c[1].text = str(v)


def export_docx(data, out_path, prodi="Program Studi"):
    doc = docx.Document()
    doc.styles["Normal"].font.name = "Calibri"
    doc.styles["Normal"].font.size = Pt(10.5)

    title = doc.add_heading("LAPORAN AUDIT KESIAPAN AKREDITASI LAMDEPILAR", level=0)
    for r in title.runs:
        r.font.color.rgb = RGBColor(0x14, 0x2B, 0x3A)
    doc.add_paragraph(
        f"Program Studi: {prodi} | Jenjang: {data.get('jenjang', '-')} | "
        f"Rumpun: {data.get('bidang', '-').title()} | Tanggal Audit: {datetime.date.today().isoformat()}"
    )
    doc.add_paragraph(
        "Catatan: Laporan ini merupakan hasil evaluasi internal (self-assessment) berbasis "
        "Peraturan LAMDEPILAR No. 10 Tahun 2026 (IAPS DEPILAR 1.0), bukan penetapan resmi LAMDEPILAR."
    )

    # 1. Ringkasan Eksekutif
    add_heading(doc, "1. Ringkasan Eksekutif Kesiapan", level=1)
    summary_rows = []
    if "simulasi_buku4" in data:
        sim = data["simulasi_buku4"]
        summary_rows.extend([
            ("Simulasi Nilai Akreditasi (NA)", f"{sim['nilai_akreditasi']} / 400 ({sim['persentase']}%)"),
            ("Elemen Memenuhi Standar (Skor ≥ 2)", f"{sim['elemen_memenuhi_persen']}%"),
            ("Kriteria dengan Pelampauan (Skor 4)", ", ".join(sim["kriteria_pelampauan"]) or "Belum ada"),
            ("Estimasi Status Akreditasi", sim["estimasi_status"]),
        ])
    for bagian, label in [("led", "LED (.docx)"), ("lkps", "LKPS (.xlsx)"), ("suplemen", "Suplemen (.docx)")]:
        if bagian in data:
            s_cnt = len(data[bagian]["salah"])
            p_cnt = len(data[bagian]["perhatian"])
            summary_rows.append((f"Audit {label}", f"{s_cnt} SALAH (Blocker), {p_cnt} PERHATIAN"))
    if "tautan" in data:
        t = data["tautan"]
        summary_rows.append((
            "Audit Tautan Bukti",
            f"{t['total_url_unik']} URL unik, {t['total_placeholder_tanpa_link']} placeholder tanpa hyperlink",
        ))
    add_kv_table(doc, summary_rows or [("Status", "Tidak ada modul dokumen yang diaudit")])

    # 2. Temuan Kritis & Peringatan per Dokumen
    add_heading(doc, "2. Temuan Kritis (Blocker) & Peringatan", level=1)
    for bagian, label in [("led", "Laporan Evaluasi Diri (LED)"), ("lkps", "Laporan Kinerja Program Studi (LKPS)"), ("suplemen", "Dokumen Suplemen Unggul (Buku 3)")]:
        if bagian not in data:
            continue
        add_heading(doc, label, level=2)
        for s in data[bagian]["salah"]:
            doc.add_paragraph(f"[SALAH] {s}", style="List Bullet")
        for p in data[bagian]["perhatian"]:
            doc.add_paragraph(f"[PERHATIAN] {p}", style="List Bullet")
        if not data[bagian]["salah"] and not data[bagian]["perhatian"]:
            doc.add_paragraph("Tidak ditemukan galat teknis atau peringatan otomatis.")

    # 3. Pengecekan Silang Lintas Dokumen
    add_heading(doc, "3. Pengecekan Silang Lintas Dokumen (LED ↔ LKPS ↔ Suplemen)", level=1)
    for item in data.get("silang", []):
        doc.add_paragraph(item, style="List Bullet")
    if not data.get("silang"):
        doc.add_paragraph("Tidak ada temuan kontradiksi silang yang terdeteksi secara otomatis.")

    # 4. Indikator Kunci LKPS
    if "lkps" in data and data["lkps"]["ringkasan"].get("indikator"):
        add_heading(doc, "4. Ringkasan Indikator Kunci LKPS", level=1)
        ind_rows = [(k, v) for k, v in data["lkps"]["ringkasan"]["indikator"].items()]
        add_kv_table(doc, ind_rows)

    # 5. Simulasi Skor Buku 4
    if "simulasi_buku4" in data:
        add_heading(doc, "5. Rincian Simulasi Skor 30 Elemen (Buku 4 Tabel 3)", level=1)
        tbl = doc.add_table(rows=1, cols=4)
        tbl.style = "Table Grid"
        for i, h in enumerate(("Elemen", "Bobot", "Skor (0–4)", "Nilai (Skor × Bobot)")):
            tbl.rows[0].cells[i].text = h
        for r in data["simulasi_buku4"]["rincian"]:
            c = tbl.add_row().cells
            c[0].text = r["elemen"]
            c[1].text = str(r["bobot"])
            c[2].text = str(r["skor"])
            c[3].text = str(r["nilai"])

    doc.save(out_path)
    print("Laporan audit Word dibuat:", out_path)


def main():
    ap = argparse.ArgumentParser(description="Ekspor hasil JSON cek_silang.py menjadi laporan Word (.docx) siap RTM")
    ap.add_argument("audit_json", help="Berkas JSON hasil keluaran cek_silang.py --keluar-json")
    ap.add_argument("--keluar", default="Laporan-Audit-LAMDEPILAR.docx", help="Path berkas .docx keluaran")
    ap.add_argument("--prodi", default="Program Studi Pengusul", help="Nama Program Studi untuk judul laporan")
    args = ap.parse_args()

    with open(args.audit_json, encoding="utf-8") as f:
        data = json.load(f)
    export_docx(data, args.keluar, prodi=args.prodi)


if __name__ == "__main__":
    main()
