#!/usr/bin/env python3
"""Pengecekan silang LED (.docx) vs LKPS (.xlsx) + integrasi hasil.json (perangkat-obe) + simulasi skor Buku 4."""
import argparse
import json
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import cek_led
import cek_lkps
import cek_suplemen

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


def simulate_score(skor_map, jenjang="S1"):
    bobot = BOBOT[jenjang]
    total = 0.0
    memenuhi = 0
    pelampauan_kriteria = set()
    kriteria_memenuhi = set()

    for kode, w in bobot.items():
        s = skor_map.get(kode, 0)
        if s not in (0, 1, 2, 3, 4):
            raise ValueError(f"Skor elemen {kode} harus bilangan bulat 0..4, ditemukan: {s}")
        total += s * w
        k = kode.split(".")[0]
        if s >= 2:
            memenuhi += 1
            kriteria_memenuhi.add(k)
        if s == 4:
            pelampauan_kriteria.add(k)

    pct_memenuhi = 100.0 * memenuhi / len(bobot)
    if total <= 200 or len(kriteria_memenuhi) < 7 or pct_memenuhi < 80.0:
        status = "Tidak Terakreditasi (atau belum memenuhi syarat minimal 80% elemen)"
    elif total <= 280 or len(pelampauan_kriteria) < 4:
        status = "Terakreditasi (5 Tahun)"
    elif total <= 320 or len(pelampauan_kriteria) < 6:
        status = "Kandidat Terakreditasi Unggul (3 Tahun) — cek Syarat Perlu Tabel 5"
    else:
        status = "Kandidat Terakreditasi Unggul (5 Tahun) — cek Syarat Kunci Tabel 6"

    return {
        "jenjang": jenjang,
        "nilai_akreditasi": round(total, 2),
        "persentase": round(total / 4.0, 1),
        "elemen_memenuhi_persen": round(pct_memenuhi, 1),
        "kriteria_pelampauan": sorted(pelampauan_kriteria),
        "estimasi_status": status,
    }


def main():
    ap = argparse.ArgumentParser(description="Pengecekan silang LED, LKPS, OBE hasil.json, dan simulasi skor Buku 4")
    ap.add_argument("--led", help="Path berkas LED (.docx)")
    ap.add_argument("--lkps", help="Path berkas LKPS (.xlsx)")
    ap.add_argument("--suplemen", help="Path berkas Suplemen Unggul (.docx)")
    ap.add_argument("--bidang", default="arsitektur", choices=["arsitektur", "desain", "perencanaan", "lingkungan"])
    ap.add_argument("--jenjang", default="S1", choices=list(BOBOT.keys()))
    ap.add_argument("--obe-hasil", nargs="*", default=[], help="Berkas hasil.json dari perangkat-obe (evaluasi-cpl)")
    ap.add_argument("--skor", help="Berkas JSON peta skor {kode_elemen: 0..4} untuk simulasi NA Buku 4")
    args = ap.parse_args()

    out = {"silang": []}
    if args.led:
        out["led"] = cek_led.analyze_led(args.led)
    if args.lkps:
        out["lkps"] = cek_lkps.analyze_lkps(args.lkps, bidang=args.bidang)
    if args.suplemen:
        out["suplemen"] = cek_suplemen.analyze_suplemen(args.suplemen)

    # Pengecekan silang LED <-> LKPS
    if args.led and args.lkps:
        refs = set(out["led"]["ringkasan"]["rujukan_kode_tabel"])
        missing_refs = [t for t in KEY_TABLES if t not in refs]
        if missing_refs:
            out["silang"].append(f"Tabel kunci LKPS belum dikutip eksplisit di narasi LED: {', '.join(missing_refs)}")
        else:
            out["silang"].append("Seluruh tabel kunci LKPS telah dirujuk di dalam narasi LED.")

    # Integrasi hasil.json dari perangkat-obe
    if args.obe_hasil:
        cpl_rekap = {}
        for p in args.obe_hasil:
            with open(p, encoding="utf-8") as f:
                d = json.load(f)
            for item in d.get("cpl", []):
                kode = item.get("kode", "?")
                cpl_rekap.setdefault(kode, []).append(item.get("rata", 0))
        out["obe_cpl"] = {k: round(sum(v) / len(v), 2) for k, v in sorted(cpl_rekap.items())}

    if args.skor:
        with open(args.skor, encoding="utf-8") as f:
            skor_map = json.load(f)
        out["simulasi_buku4"] = simulate_score(skor_map, jenjang=args.jenjang)

    print(json.dumps(out, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
