#!/usr/bin/env python3
"""Pengecekan silang 3-arah v2: LED (.docx) <-> LKPS (.xlsx) <-> Suplemen (.docx)
+ validasi angka lintas dokumen + integrasi hasil.json OBE + cek tautan + simulasi skor Buku 4.
"""
import argparse
import json
import os
import re
import sys

try:
    import docx
    import openpyxl
except ModuleNotFoundError:
    sys.exit(f"Pustaka 'python-docx' / 'openpyxl' belum terpasang pada Python aktif. Jalankan:\n  {sys.executable} -m pip install python-docx openpyxl")

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import cek_bahasa
import cek_led
import cek_lkps
import cek_suplemen
import cek_tautan

# Bobot resmi Buku 4 Tabel 3 (30 elemen, jumlah = 100 per jenjang)
BOBOT = {
    "S1": {
        "D.1": 1, "D.2": 4, "D.3": 5,
        "E.1": 3, "E.2": 2, "E.3": 10, "E.4": 5, "E.5": 10,
        "P.1": 5, "P.2": 3, "P.3": 5, "P.4": 2,
        "I.1": 2, "I.2": 3, "I.3": 5,
        "L.1": 5, "L.2": 4, "L.3": 3, "L.4": 3,
        "A.1": 2, "A.2": 2, "A.3": 2, "A.4": 2, "A.5": 2,
        "R.1": 1, "R.2": 1, "R.3": 3, "R.4": 1, "R.5": 1, "R.6": 3,
    },
    "S2": {
        "D.1": 1, "D.2": 4, "D.3": 5,
        "E.1": 2, "E.2": 2, "E.3": 2, "E.4": 2, "E.5": 2,
        "P.1": 5, "P.2": 3, "P.3": 5, "P.4": 2,
        "I.1": 2, "I.2": 3, "I.3": 5,
        "L.1": 5, "L.2": 4, "L.3": 3, "L.4": 3,
        "A.1": 2, "A.2": 2, "A.3": 2, "A.4": 2, "A.5": 2,
        "R.1": 3, "R.2": 6, "R.3": 10, "R.4": 2, "R.5": 3, "R.6": 6,
    },
    "S3": {
        "D.1": 1, "D.2": 4, "D.3": 5,
        "E.1": 2, "E.2": 2, "E.3": 2, "E.4": 2, "E.5": 2,
        "P.1": 5, "P.2": 3, "P.3": 4, "P.4": 2,
        "I.1": 2, "I.2": 3, "I.3": 5,
        "L.1": 5, "L.2": 4, "L.3": 2, "L.4": 2,
        "A.1": 2, "A.2": 2, "A.3": 2, "A.4": 2, "A.5": 2,
        "R.1": 3, "R.2": 5, "R.3": 15, "R.4": 2, "R.5": 3, "R.6": 5,
    },
    "Vokasi": {
        "D.1": 1, "D.2": 4, "D.3": 5,
        "E.1": 2, "E.2": 2, "E.3": 2, "E.4": 2, "E.5": 2,
        "P.1": 5, "P.2": 3, "P.3": 5, "P.4": 2,
        "I.1": 2, "I.2": 3, "I.3": 5,
        "L.1": 10, "L.2": 3, "L.3": 3, "L.4": 5,
        "A.1": 2, "A.2": 5, "A.3": 2, "A.4": 2, "A.5": 2,
        "R.1": 2, "R.2": 2, "R.3": 5, "R.4": 2, "R.5": 3, "R.6": 7,
    },
    "MTr_DTr": {
        "D.1": 1, "D.2": 4, "D.3": 5,
        "E.1": 2, "E.2": 2, "E.3": 2, "E.4": 2, "E.5": 2,
        "P.1": 5, "P.2": 3, "P.3": 5, "P.4": 2,
        "I.1": 2, "I.2": 3, "I.3": 5,
        "L.1": 10, "L.2": 3, "L.3": 3, "L.4": 5,
        "A.1": 2, "A.2": 5, "A.3": 2, "A.4": 2, "A.5": 2,
        "R.1": 2, "R.2": 2, "R.3": 7, "R.4": 2, "R.5": 3, "R.6": 5,
    },
    "Profesi": {
        "D.1": 1, "D.2": 4, "D.3": 5,
        "E.1": 2, "E.2": 2, "E.3": 2, "E.4": 2, "E.5": 2,
        "P.1": 5, "P.2": 3, "P.3": 5, "P.4": 2,
        "I.1": 2, "I.2": 3, "I.3": 5,
        "L.1": 10, "L.2": 3, "L.3": 3, "L.4": 5,
        "A.1": 2, "A.2": 5, "A.3": 2, "A.4": 2, "A.5": 2,
        "R.1": 2, "R.2": 2, "R.3": 5, "R.4": 2, "R.5": 3, "R.6": 7,
    },
}

KEY_TABLES = ["D.1", "E.1.1", "E.2.1", "E.3.1", "E.4.1", "E.4.2", "P.1.1", "L.1.1", "L.4.1", "A.1", "A.5.1", "R.3.1", "R.6.1"]


def read_docx_text(path):
    doc = docx.Document(path)
    parts = [p.text for p in doc.paragraphs if p.text.strip()]
    for tbl in doc.tables:
        for row in tbl.rows:
            parts.append(" ".join(c.text.strip() for c in row.cells))
    return "\n".join(parts)


def check_lkps_internal_cross(lkps_path, jenjang="S1"):
    """Pengecekan silang angka internal antar-sheet LKPS secara dinamis (E.1.1 vs L.4, dan A.5.3 neraca)."""
    notes = []
    wb = openpyxl.load_workbook(lkps_path, data_only=True)
    present = {s.strip(): s for s in wb.sheetnames}

    # Cek total lulusan TS-2..TS di E.1.1 vs L.4.1 / L.4.2 secara dinamis tanpa batas baris
    lulus_e1 = 0
    if "E.1" in present:
        ws = wb[present["E.1"]]
        r_e13 = cek_lkps.find_table_row(ws, "Tabel E.1.3") or (ws.max_row + 1)
        for r in range(5, r_e13):
            lbl = str(ws.cell(r, 2).value or ws.cell(r, 3).value or "").strip()
            if lbl in ("TS-2", "TS-1", "TS"):
                v = cek_lkps.to_num(ws.cell(r, 11).value)
                if v is not None:
                    lulus_e1 += v
    if "L.4" in present:
        ws = wb[present["L.4"]]
        r_l42 = cek_lkps.find_table_row(ws, "Tabel L.4.2") or (ws.max_row + 1)
        rng = range(r_l42, ws.max_row + 1) if jenjang in ("Vokasi", "MTr_DTr") and r_l42 <= ws.max_row else range(4, r_l42)
        lulus_l4 = 0
        for r in rng:
            lbl = str(ws.cell(r, 2).value or "").strip()
            if lbl in ("TS-2", "TS-1", "TS"):
                v = cek_lkps.to_num(ws.cell(r, 3).value)
                if v is not None:
                    lulus_l4 += v
        if lulus_l4 > 0 and abs(lulus_e1 - lulus_l4) > 0:
            notes.append(
                f"Kontradiksi internal LKPS: total lulusan TS-2..TS di Tabel E.1.1 ({int(lulus_e1)}) "
                f"berbeda dengan Tabel L.4 ({int(lulus_l4)})."
            )

    # Cek neraca A.5.3 / A.5.3 Terapan secara dinamis
    neraca_sh = "A.5.3 Terapan" if jenjang in ("Vokasi", "MTr_DTr") and "A.5.3 Terapan" in present else ("A.5.3" if "A.5.3" in present else None)
    if neraca_sh:
        ws = wb[present[neraca_sh]]
        for r in range(1, ws.max_row + 1):
            uraian = str(ws.cell(r, 3).value or "").strip().lower()
            if "pemasukan" in uraian and "pembiayaan" in uraian and "ratio" not in uraian and "rasio" not in uraian:
                selisih_ps = cek_lkps.to_num(ws.cell(r, 11).value)
                if selisih_ps is not None and selisih_ps < 0:
                    notes.append(f"Neraca Keuangan {neraca_sh} baris {r} (PS): rata-rata pemasukan dikurangi pembiayaan negatif ({selisih_ps:.2f} juta IDR); jelaskan mitigasi risiko di LED A.4.")
                break

    return notes


def simulate_score(skor_map, jenjang="S1"):
    bobot = BOBOT[jenjang]
    total = 0.0
    memenuhi = 0
    pelampauan_kriteria = set()
    kriteria_memenuhi = set()
    rincian = []

    for kode, w in bobot.items():
        s = skor_map.get(kode, 0)
        if s not in (0, 1, 2, 3, 4):
            raise ValueError(f"Skor elemen {kode} harus bilangan bulat 0..4, ditemukan: {s}")
        contrib = s * w
        total += contrib
        k = kode.split(".")[0]
        if s >= 2:
            memenuhi += 1
            kriteria_memenuhi.add(k)
        if s == 4:
            pelampauan_kriteria.add(k)
        rincian.append({"elemen": kode, "bobot": w, "skor": s, "nilai": contrib})

    pct_memenuhi = 100.0 * memenuhi / len(bobot)
    if total <= 200 or len(kriteria_memenuhi) < 7 or pct_memenuhi < 80.0:
        status = "Tidak Terakreditasi (atau belum memenuhi syarat minimal 80% elemen)"
    elif total <= 280 or len(pelampauan_kriteria) < 4:
        status = "Terakreditasi (5 Tahun)"
    elif total <= 320 or len(pelampauan_kriteria) < 6:
        status = "Kandidat Terakreditasi Unggul (3 Tahun) — verifikasi Syarat Perlu Tabel 5"
    else:
        status = "Kandidat Terakreditasi Unggul (5 Tahun) — verifikasi Syarat Kunci Tabel 6"

    return {
        "jenjang": jenjang,
        "nilai_akreditasi": round(total, 2),
        "persentase": round(total / 4.0, 1),
        "elemen_memenuhi_persen": round(pct_memenuhi, 1),
        "kriteria_pelampauan": sorted(pelampauan_kriteria),
        "estimasi_status": status,
        "rincian": rincian,
    }


def run_cross_audit(led=None, lkps=None, suplemen=None, bidang="arsitektur", jenjang="S1", obe_hasil=None, skor_path=None, cek_http=False):
    out = {"jenjang": jenjang, "bidang": bidang, "silang": []}
    if led:
        out["led"] = cek_led.analyze_led(led)
        out["bahasa_led"] = cek_bahasa.analyze_language(led)
    if lkps:
        out["lkps"] = cek_lkps.analyze_lkps(lkps, bidang=bidang, jenjang=jenjang)
        out["silang"].extend(check_lkps_internal_cross(lkps, jenjang=jenjang))
    if suplemen:
        out["suplemen"] = cek_suplemen.analyze_suplemen(suplemen)
        out["bahasa_suplemen"] = cek_bahasa.analyze_language(suplemen)

    # Pengecekan silang LED <-> LKPS (rujukan tabel + angka kunci)
    if led and lkps:
        refs = set(out["led"]["ringkasan"]["rujukan_kode_tabel"])
        missing_refs = [t for t in KEY_TABLES if t not in refs]
        if missing_refs:
            out["silang"].append(f"Tabel kunci LKPS belum dikutip eksplisit di narasi LED: {', '.join(missing_refs)}")
        led_txt = read_docx_text(led)
        ind = out["lkps"]["ringkasan"]["indikator"]
        for key, label in [
            ("jumlah_dtps", "Jumlah DTPS (Tabel P.1.1)"),
            ("mahasiswa_aktif_total", "Total mahasiswa aktif (Tabel E.1.1)"),
        ]:
            val = ind.get(key)
            if val and not re.search(rf"\b{val}\b", led_txt):
                out["silang"].append(f"Angka kunci LKPS {label} = {val} tidak terdeteksi secara eksplisit di teks LED.")

    # Pengecekan tautan lintas dokumen
    doc_files = [p for p in (led, lkps, suplemen) if p]
    if doc_files:
        out["tautan"] = cek_tautan.analyze_links(doc_files, cek_http=cek_http)

    # Integrasi hasil.json dari perangkat-obe
    if obe_hasil:
        cpl_rekap = {}
        for p in obe_hasil:
            with open(p, encoding="utf-8") as f:
                d = json.load(f)
            for item in d.get("cpl", []):
                kode = item.get("kode", "?")
                cpl_rekap.setdefault(kode, []).append(item.get("rata", 0))
        out["obe_cpl"] = {k: round(sum(v) / len(v), 2) for k, v in sorted(cpl_rekap.items())}

    if skor_path:
        with open(skor_path, encoding="utf-8") as f:
            skor_map = json.load(f)
        out["simulasi_buku4"] = simulate_score(skor_map, jenjang=jenjang)

    return out


def main():
    ap = argparse.ArgumentParser(description="Pengecekan silang 3-arah LED, LKPS, Suplemen, OBE hasil.json, tautan, & simulasi Buku 4")
    ap.add_argument("--led", help="Path berkas LED (.docx)")
    ap.add_argument("--lkps", help="Path berkas LKPS (.xlsx)")
    ap.add_argument("--suplemen", help="Path berkas Suplemen Unggul (.docx)")
    ap.add_argument("--bidang", default="arsitektur", choices=["arsitektur", "desain", "perencanaan", "lingkungan"])
    ap.add_argument("--jenjang", default="S1", choices=list(BOBOT.keys()))
    ap.add_argument("--obe-hasil", nargs="*", default=[], help="Berkas hasil.json dari perangkat-obe (evaluasi-cpl)")
    ap.add_argument("--skor", help="Berkas JSON peta skor {kode_elemen: 0..4} untuk simulasi NA Buku 4")
    ap.add_argument("--cek-http", action="store_true", help="Uji akses HTTP langsung ke seluruh URL bukti")
    ap.add_argument("--keluar-json", help="Simpan hasil audit JSON ke berkas")
    args = ap.parse_args()

    out = run_cross_audit(
        led=args.led,
        lkps=args.lkps,
        suplemen=args.suplemen,
        bidang=args.bidang,
        jenjang=args.jenjang,
        obe_hasil=args.obe_hasil,
        skor_path=args.skor,
        cek_http=args.cek_http,
    )
    txt = json.dumps(out, ensure_ascii=False, indent=2)
    if args.keluar_json:
        with open(args.keluar_json, "w", encoding="utf-8") as f:
            f.write(txt)
        print("Disimpan:", args.keluar_json)
    else:
        print(txt)


if __name__ == "__main__":
    main()
