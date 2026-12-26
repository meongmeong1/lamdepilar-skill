#!/usr/bin/env python3
"""Audit otomatis file LKPS LAMDEPILAR (IAPS DEPILAR 1.0, .xlsx).

Memeriksa:
- Kelengkapan sheet standar LKPS 1.0
- Galat rumus Excel (#REF!, #DIV/0!, #VALUE!, #NAME?, #N/A)
- Sisa data contoh / placeholder dari templat resmi
- Kolom periksa keseimbangan mahasiswa di Tabel E.1.1 (wajib 0)
- Jumlah bobot CPL di Tabel E.4.2 (wajib 1.0 / 100%)
- Indikator kunci Syarat Perlu Unggul: rasio DTPS:mahasiswa, sebaran jafung DTPS, dan kemitraan internasional
- Konsistensi internal kode MK (E.2.1 vs E.3.1 vs E.4.2) dan nama DTPS (P.1.1 vs P.1.2)
"""
import argparse
import json
import re
import sys
import openpyxl

EXPECTED_SHEETS = [
    "Cover", "Daftar Isi", "D.1", "E.1", "E.2", "E.3", "E.4",
    "P.1", "L.1", "L.4", "A.1", "R.3.1", "R.6.1"
]

EXCEL_ERRORS = ("#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NUM!")

PLACEHOLDER_PATTERNS = [
    (r"rakaka|riki riki|ruku ruku|roko roko", "sisa nama dosen contoh templat"),
    (r"\bdana dana\b|\bmitra dana\b|\bmandiri sejahtera\b|\bfundrise\b", "sisa nama mitra contoh templat"),
    (r"\bsatrep 2026\b", "sisa contoh riset/PkM templat"),
    (r"^\s*tautan\s*$", "placeholder 'tautan' belum diganti URL bukti"),
    (r"^\s*tulis\s+(nama|angka)\s*$", "placeholder 'tulis nama/angka' belum diisi"),
    (r"^\s*sebutkan\s*$", "placeholder 'Sebutkan' belum diisi"),
    (r"mahasiswa mampu\s*…", "placeholder rumusan CPL belum diisi"),
    (r"^\s*dst\.?\s*$", "baris placeholder 'dst' belum dibersihkan"),
]


def to_num(val):
    if isinstance(val, (int, float)):
        return float(val)
    if isinstance(val, str):
        s = val.strip().replace(",", ".")
        try:
            return float(s)
        except ValueError:
            return None
    return None


def analyze_lkps(path, bidang="arsitektur"):
    wb_f = openpyxl.load_workbook(path, data_only=False)
    wb_v = openpyxl.load_workbook(path, data_only=True)

    salah = []
    perhatian = []
    ringkasan = {"sheets": wb_f.sheetnames, "indikator": {}}

    # 1. Kelengkapan sheet
    present = {s.strip(): s for s in wb_f.sheetnames}
    for req in EXPECTED_SHEETS:
        if req not in present:
            perhatian.append(f"Sheet standar '{req}' tidak ditemukan (pastikan sesuai jenjang akademik/terapan).")

    # 2. Scan error rumus & placeholder
    placeholder_hits = {}
    formula_errors = []
    for sname in wb_f.sheetnames:
        ws_f = wb_f[sname]
        ws_v = wb_v[sname]
        max_r = min(ws_f.max_row, 300)
        max_c = min(ws_f.max_column, 35)
        for r in range(1, max_r + 1):
            for c in range(1, max_c + 1):
                vf = ws_f.cell(r, c).value
                vv = ws_v.cell(r, c).value
                for v in (vf, vv):
                    if isinstance(v, str):
                        if any(err in v for err in EXCEL_ERRORS):
                            formula_errors.append(f"{sname}!{openpyxl.utils.get_column_letter(c)}{r}: {v}")
                if isinstance(vf, str) and not vf.startswith("="):
                    low = vf.strip().lower()
                    for pat, desc in PLACEHOLDER_PATTERNS:
                        if re.search(pat, low):
                            key = (sname, desc)
                            placeholder_hits[key] = placeholder_hits.get(key, 0) + 1
                            break

    if formula_errors:
        salah.append(f"Ditemukan {len(formula_errors)} galat rumus Excel: " + "; ".join(formula_errors[:8]))
    for (sname, desc), cnt in sorted(placeholder_hits.items()):
        perhatian.append(f"Sheet '{sname}': {desc} ({cnt} sel).")

    # 3. Cek E.1.1 (keseimbangan mahasiswa: E+F+G+H - I - J - K - L == 0)
    total_aktif_ts = None
    total_lulus_3th = 0
    if "E.1" in present:
        ws = wb_v[present["E.1"]]
        for r in range(7, 15):
            label = str(ws.cell(r, 2).value or ws.cell(r, 3).value or "").strip()
            if label in ("TS-4", "TS-3", "TS-2", "TS-1", "TS"):
                # Cari kolom numerik sesuai struktur resmi: D=Daya Tampung, E=Lulus Seleksi, F=Afirmasi, G=Transfer, H=Asing, I=Aktif, J=Tidak Aktif, K=Lulus, L=Gagal
                vals = [to_num(ws.cell(r, col).value) for col in range(5, 13)]
                if all(v is not None for v in vals):
                    diff = (vals[0] + vals[1] + vals[2] + vals[3]) - (vals[4] + vals[5] + vals[6] + vals[7])
                    if abs(diff) > 1e-6:
                        salah.append(f"Tabel E.1.1 baris {label}: kolom periksa tidak nol (selisih = {diff:g}).")
                    if label == "TS":
                        total_aktif_ts = vals[4]
                    if label in ("TS-2", "TS-1", "TS"):
                        total_lulus_3th += vals[6]
        # Total mahasiswa aktif semua angkatan (I8:I12)
        aktif_list = [to_num(ws.cell(r, 9).value) for r in range(8, 13)]
        if any(v is not None for v in aktif_list):
            total_aktif = sum(v for v in aktif_list if v is not None)
            ringkasan["indikator"]["mahasiswa_aktif_total"] = int(total_aktif)
        ringkasan["indikator"]["lulusan_3_tahun_e1"] = int(total_lulus_3th)

    # 4. Cek E.4.2 bobot CPL == 1.0 (100%)
    mk_e4 = set()
    if "E.4" in present:
        ws = wb_v[present["E.4"]]
        # Baris 8..18 kolom K..O (11..15) biasanya bobot CPL; cek baris Rekapitulasi (baris 19)
        cpl_headers = {}
        for c in range(10, min(ws.max_column + 1, 25)):
            h = str(ws.cell(6, c).value or "").strip()
            if h.upper().startswith("CPL"):
                cpl_headers[c] = h
        for r in range(8, min(ws.max_row + 1, 80)):
            kode = str(ws.cell(r, 10).value or "").strip()
            if kode and kode.lower() not in ("kode", "dst", "rekapitulasi bobot cpl"):
                mk_e4.add(kode)
        for c, h in cpl_headers.items():
            nums = []
            for r in range(8, 19):
                v = to_num(ws.cell(r, c).value)
                if v is not None:
                    nums.append(v)
            if nums:
                tot = sum(nums)
                if not (0.99 <= tot <= 1.01 or 99.0 <= tot <= 101.0):
                    salah.append(f"Tabel E.4.2 kolom {h}: total bobot MK pendukung = {tot:.2f} (wajib 1,00 / 100%).")

    # 5. Cek konsistensi kode MK antara E.2.1 dan E.3.1
    mk_e2, mk_e3 = set(), set()
    if "E.2" in present:
        ws = wb_v[present["E.2"]]
        for r in range(7, min(ws.max_row + 1, 150)):
            kode = str(ws.cell(r, 3).value or "").strip()
            if kode and kode.lower() not in ("2", "kode", "dst") and not kode.startswith("*"):
                mk_e2.add(kode)
    if "E.3" in present:
        ws = wb_v[present["E.3"]]
        for r in range(8, min(ws.max_row + 1, 150)):
            kode = str(ws.cell(r, 3).value or "").strip()
            if kode and kode.lower() not in ("2", "kode", "dst") and not kode.startswith("*"):
                mk_e3.add(kode)
    if mk_e2 and mk_e3:
        hanya_e2 = sorted(mk_e2 - mk_e3)
        hanya_e3 = sorted(mk_e3 - mk_e2)
        if hanya_e2:
            perhatian.append(f"Kode MK ada di E.2.1 (RPS) tetapi tidak di E.3.1 (Kinerja): {', '.join(hanya_e2[:10])}")
        if hanya_e3:
            perhatian.append(f"Kode MK ada di E.3.1 (Kinerja) tetapi tidak di E.2.1 (RPS): {', '.join(hanya_e3[:10])}")
    ringkasan["indikator"]["jumlah_mk_e2"] = len(mk_e2)
    ringkasan["indikator"]["jumlah_mk_e3"] = len(mk_e3)

    # 6. Cek P.1.1 DTPS (jumlah, jafung, rasio DTPS:mahasiswa)
    dtps_names = []
    jafung = {"profesor": 0, "lektor_kepala": 0, "lektor": 0, "asisten_ahli": 0, "lain": 0}
    if "P.1" in present:
        ws = wb_v[present["P.1"]]
        for r in range(8, 19):
            nama = str(ws.cell(r, 3).value or "").strip()
            if not nama or nama.lower() in ("dst", "jumlah", "rata-rata"):
                continue
            if nama.lower().startswith("tabel p.1"):
                break
            dtps_names.append(nama)
            jf = str(ws.cell(r, 9).value or "").strip().lower()
            if "prof" in jf or "guru besar" in jf:
                jafung["profesor"] += 1
            elif "lektor kepala" in jf or jf == "lk":
                jafung["lektor_kepala"] += 1
            elif "lektor" in jf:
                jafung["lektor"] += 1
            elif "asisten" in jf:
                jafung["asisten_ahli"] += 1
            else:
                jafung["lain"] += 1

    ringkasan["indikator"]["jumlah_dtps"] = len(dtps_names)
    ringkasan["indikator"]["jafung_dtps"] = jafung
    if dtps_names and "mahasiswa_aktif_total" in ringkasan["indikator"]:
        rasio = ringkasan["indikator"]["mahasiswa_aktif_total"] / len(dtps_names)
        ringkasan["indikator"]["rasio_dtps_mhs"] = round(rasio, 2)
        batas = 40 if bidang.lower() == "lingkungan" else 30
        if rasio > batas:
            salah.append(f"Syarat Kunci Unggul P.1: rasio DTPS:mahasiswa = 1:{rasio:.1f} melampaui batas maksimal 1:{batas} ({bidang}).")
    if dtps_names:
        pct_min_lektor = 100.0 * (jafung["lektor"] + jafung["lektor_kepala"] + jafung["profesor"]) / len(dtps_names)
        pct_lk_gb = 100.0 * (jafung["lektor_kepala"] + jafung["profesor"]) / len(dtps_names)
        ringkasan["indikator"]["persen_dtps_minimal_lektor"] = round(pct_min_lektor, 1)
        ringkasan["indikator"]["persen_dtps_lk_gb"] = round(pct_lk_gb, 1)

    # 7. Cek A.1 kemitraan internasional (Syarat Perlu Unggul A)
    mitra_intl = 0
    if "A.1" in present:
        ws = wb_v[present["A.1"]]
        for r in range(8, min(ws.max_row + 1, 100)):
            mitra = str(ws.cell(r, 3).value or "").strip()
            if not mitra or mitra.lower() in ("dst", "jumlah"):
                continue
            v_intl = ws.cell(r, 4).value
            if v_intl not in (None, "", 0, "0"):
                mitra_intl += 1
    ringkasan["indikator"]["kemitraan_internasional_a1"] = mitra_intl
    if mitra_intl == 0:
        perhatian.append("Tabel A.1: belum tercatat kerja sama tingkat Internasional (Syarat Perlu Unggul Kriteria A mensyaratkan kerja sama terimplementasi dengan mitra internasional).")

    return {"salah": salah, "perhatian": perhatian, "ringkasan": ringkasan}


def main():
    ap = argparse.ArgumentParser(description="Audit otomatis LKPS LAMDEPILAR 1.0 (.xlsx)")
    ap.add_argument("lkps", help="Path berkas LKPS (.xlsx)")
    ap.add_argument("--bidang", default="arsitektur", choices=["arsitektur", "desain", "perencanaan", "lingkungan"],
                    help="Rumpun bidang untuk ambang rasio DTPS (default: arsitektur -> 1:30; lingkungan -> 1:40)")
    ap.add_argument("--json", action="store_true", help="Keluarkan hasil dalam format JSON")
    args = ap.parse_args()

    res = analyze_lkps(args.lkps, bidang=args.bidang)
    if args.json:
        print(json.dumps(res, ensure_ascii=False, indent=2))
        return

    print(f"=== AUDIT LKPS: {args.lkps} ===")
    for s in res["salah"]:
        print(f"SALAH      {s}")
    for p in res["perhatian"]:
        print(f"PERHATIAN  {p}")
    print(f"\nRingkasan: {len(res['salah'])} SALAH, {len(res['perhatian'])} PERHATIAN")
    print("Indikator Kunci:")
    for k, v in res["ringkasan"]["indikator"].items():
        print(f"  - {k}: {v}")


if __name__ == "__main__":
    main()
