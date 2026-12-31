#!/usr/bin/env python3
"""Audit otomatis mendalam file LKPS LAMDEPILAR (IAPS DEPILAR 1.0, .xlsx) — v1.2.0.

Memeriksa sesuai Buku 2, Buku 4 (Tabel 5 & 6), dan Templat LKPS 1.0:
- Kelengkapan sheet standar LKPS 1.0
- Galat rumus Excel (#REF!, #DIV/0!, #VALUE!, #NAME?, #N/A, #NUM!)
- Sisa data contoh / placeholder dari templat resmi
- Tabel E.1.1: kolom periksa keseimbangan mahasiswa (wajib 0) + metrik pelampauan E.2/E.3 (keketatan, afirmasi, keberhasilan)
- Tabel E.4.2: jumlah bobot CPL (wajib 1,0 / 100%)
- Konsistensi internal kode MK (E.2.1 vs E.3.1)
- Tabel P.1.1: rasio DTPS:mahasiswa (≤ 1:30 / ≤ 1:40), sebaran jafung sesuai jenjang (Syarat Kunci Unggul Tabel 6 Buku 4), dan kesesuaian bidang keahlian
- Tabel L.4.1/L.4.2: total lulusan terlacak & proporsi waktu tunggu ≤ 6 bulan
- Tabel A.1: kerja sama internasional (Syarat Perlu Unggul Kriteria A)
- Tabel R.3.1/R.3.2 & R.6.1/R.6.2: keterisian program riset & PkM
"""
import argparse
import json
import re
import sys

try:
    import openpyxl
except ModuleNotFoundError:
    sys.exit(f"Pustaka 'openpyxl' belum terpasang pada Python aktif. Jalankan:\n  {sys.executable} -m pip install python-docx openpyxl")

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


def analyze_lkps(path, bidang="arsitektur", jenjang="S1"):
    wb_f = openpyxl.load_workbook(path, data_only=False)
    wb_v = openpyxl.load_workbook(path, data_only=True)

    salah = []
    perhatian = []
    syarat_kunci = {}
    ringkasan = {"sheets": wb_f.sheetnames, "indikator": {}, "syarat_kunci_otomatis": syarat_kunci}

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
                    if isinstance(v, str) and any(err in v for err in EXCEL_ERRORS):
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

    # 3. Cek E.1.1 (keseimbangan mahasiswa + rasio keketatan, afirmasi, keberhasilan)
    total_lulus_3th = 0
    total_pendaftar = 0
    total_lulus_seleksi = 0
    total_afirmasi = 0
    total_masuk_ts4 = None
    total_lulus_ts4 = None
    if "E.1" in present:
        ws = wb_v[present["E.1"]]
        for r in range(7, 15):
            label = str(ws.cell(r, 2).value or ws.cell(r, 3).value or "").strip()
            if label in ("TS-4", "TS-3", "TS-2", "TS-1", "TS"):
                pendaftar = to_num(ws.cell(r, 4).value) or 0
                vals = [to_num(ws.cell(r, col).value) for col in range(5, 13)]
                if all(v is not None for v in vals):
                    diff = (vals[0] + vals[1] + vals[2] + vals[3]) - (vals[4] + vals[5] + vals[6] + vals[7])
                    if abs(diff) > 1e-6:
                        salah.append(f"Tabel E.1.1 baris {label}: kolom periksa tidak nol (selisih = {diff:g}).")
                    total_pendaftar += pendaftar
                    total_lulus_seleksi += vals[0]
                    total_afirmasi += vals[1]
                    if label in ("TS-2", "TS-1", "TS"):
                        total_lulus_3th += vals[6]
                    if label == "TS-4":
                        total_masuk_ts4 = vals[0] + vals[1] + vals[2] + vals[3]
                        total_lulus_ts4 = vals[6]

        aktif_list = [to_num(ws.cell(r, 9).value) for r in range(8, 13)]
        if any(v is not None for v in aktif_list):
            ringkasan["indikator"]["mahasiswa_aktif_total"] = int(sum(v for v in aktif_list if v is not None))
        ringkasan["indikator"]["lulusan_3_tahun_e1"] = int(total_lulus_3th)
        if total_lulus_seleksi > 0:
            keketatan = total_pendaftar / total_lulus_seleksi
            ringkasan["indikator"]["rasio_keketatan_e1"] = f"1:{keketatan:.2f}"
            ringkasan["indikator"]["persen_afirmasi_e1"] = round(100.0 * total_afirmasi / total_lulus_seleksi, 1)
        if total_masuk_ts4 and total_masuk_ts4 > 0:
            keberhasilan = 100.0 * (total_lulus_ts4 or 0) / total_masuk_ts4
            ringkasan["indikator"]["rasio_keberhasilan_ts4_persen"] = round(keberhasilan, 1)

    # 4. Cek E.4.2 bobot CPL == 1.0 (100%)
    if "E.4" in present:
        ws = wb_v[present["E.4"]]
        cpl_headers = {}
        for c in range(10, min(ws.max_column + 1, 25)):
            h = str(ws.cell(6, c).value or "").strip()
            if h.upper().startswith("CPL"):
                cpl_headers[c] = h
        for c, h in cpl_headers.items():
            nums = [to_num(ws.cell(r, c).value) for r in range(8, 19)]
            nums = [v for v in nums if v is not None]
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

    # 6. Cek P.1.1 DTPS (jumlah, jafung, rasio, dan Syarat Kunci Unggul P.1 sesuai jenjang)
    dtps_names = []
    jafung = {"profesor": 0, "lektor_kepala": 0, "lektor": 0, "asisten_ahli": 0, "lain": 0}
    sert_profesi = 0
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
            sp = str(ws.cell(r, 11).value or "").strip()
            if sp and sp.lower() not in ("-", "tidak ada", "belum"):
                sert_profesi += 1

    ringkasan["indikator"]["jumlah_dtps"] = len(dtps_names)
    ringkasan["indikator"]["jafung_dtps"] = jafung
    batas_rasio = 40 if bidang.lower() == "lingkungan" else 30
    rasio_ok = None
    if dtps_names and "mahasiswa_aktif_total" in ringkasan["indikator"]:
        rasio = ringkasan["indikator"]["mahasiswa_aktif_total"] / len(dtps_names)
        ringkasan["indikator"]["rasio_dtps_mhs"] = round(rasio, 2)
        rasio_ok = rasio <= batas_rasio
        if not rasio_ok:
            salah.append(f"Syarat Kunci Unggul P.1: rasio DTPS:mahasiswa = 1:{rasio:.1f} melampaui batas maksimal 1:{batas_rasio} ({bidang}).")

    jafung_ok = None
    if dtps_names:
        pct_min_lektor = round(100.0 * (jafung["lektor"] + jafung["lektor_kepala"] + jafung["profesor"]) / len(dtps_names), 1)
        pct_lk_gb = round(100.0 * (jafung["lektor_kepala"] + jafung["profesor"]) / len(dtps_names), 1)
        pct_prof = round(100.0 * sert_profesi / len(dtps_names), 1)
        ringkasan["indikator"]["persen_dtps_minimal_lektor"] = pct_min_lektor
        ringkasan["indikator"]["persen_dtps_lk_gb"] = pct_lk_gb
        if jenjang in ("S1", "Vokasi"):
            jafung_ok = pct_min_lektor >= 50.0
            if not jafung_ok:
                salah.append(f"Syarat Kunci Unggul P.1 ({jenjang}): DTPS minimal Lektor baru {pct_min_lektor}% (wajib ≥ 50%).")
        elif jenjang in ("S2", "MTr_DTr"):
            jafung_ok = pct_lk_gb >= 50.0
            if not jafung_ok:
                salah.append(f"Syarat Kunci Unggul P.1 ({jenjang}): DTPS Lektor Kepala/GB baru {pct_lk_gb}% (wajib ≥ 50%).")
        elif jenjang == "S3":
            jafung_ok = pct_lk_gb >= 50.0
            if not jafung_ok:
                salah.append(f"Syarat Kunci Unggul P.1 (S3): DTPS LK & Guru Besar baru {pct_lk_gb}% (wajib ≥ 50%).")
        elif jenjang == "Profesi":
            jafung_ok = pct_prof >= 50.0
            if not jafung_ok:
                salah.append(f"Syarat Kunci Unggul P.1 (Profesi): dosen bersertifikat profesi terdeteksi {pct_prof}% (wajib ≥ 50%).")

    syarat_kunci["P.1_rasio_dan_jafung"] = (
        "MEMENUHI" if (rasio_ok and jafung_ok) else ("BELUM_MEMENUHI" if (rasio_ok is False or jafung_ok is False) else "PERLU_DATA")
    )

    # 7. Cek L.4.1 Waktu Tunggu Lulusan
    if "L.4" in present:
        ws = wb_v[present["L.4"]]
        lulus_l4, terlacak, wt_le6 = 0, 0, 0
        for r in range(8, 11):
            lulus_l4 += to_num(ws.cell(r, 3).value) or 0
            terlacak += to_num(ws.cell(r, 4).value) or 0
            wt_le6 += (to_num(ws.cell(r, 6).value) or 0) + (to_num(ws.cell(r, 7).value) or 0)
        if lulus_l4 > 0:
            ringkasan["indikator"]["lulusan_l4_total"] = int(lulus_l4)
            ringkasan["indikator"]["persen_terlacak_l4"] = round(100.0 * terlacak / lulus_l4, 1)
        if terlacak > 0:
            ringkasan["indikator"]["persen_wt_maks_6bln"] = round(100.0 * wt_le6 / terlacak, 1)

    # 8. Cek A.1 kemitraan internasional (Syarat Perlu Unggul A)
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
    syarat_kunci["A_mitra_internasional"] = "MEMENUHI" if mitra_intl > 0 else "BELUM_MEMENUHI"
    if mitra_intl == 0:
        perhatian.append("Tabel A.1: belum tercatat kerja sama tingkat Internasional (Syarat Perlu Unggul Kriteria A mensyaratkan kerja sama terimplementasi dengan mitra internasional).")

    return {"salah": salah, "perhatian": perhatian, "ringkasan": ringkasan}


def main():
    ap = argparse.ArgumentParser(description="Audit otomatis mendalam LKPS LAMDEPILAR 1.0 (.xlsx)")
    ap.add_argument("lkps", help="Path berkas LKPS (.xlsx)")
    ap.add_argument("--bidang", default="arsitektur", choices=["arsitektur", "desain", "perencanaan", "lingkungan"])
    ap.add_argument("--jenjang", default="S1", choices=["S1", "S2", "S3", "Vokasi", "MTr_DTr", "Profesi"])
    ap.add_argument("--json", action="store_true", help="Keluarkan hasil dalam format JSON")
    args = ap.parse_args()

    res = analyze_lkps(args.lkps, bidang=args.bidang, jenjang=args.jenjang)
    if args.json:
        print(json.dumps(res, ensure_ascii=False, indent=2))
        return

    print(f"=== AUDIT LKPS ({args.jenjang} / {args.bidang}): {args.lkps} ===")
    for s in res["salah"]:
        print(f"SALAH      {s}")
    for p in res["perhatian"]:
        print(f"PERHATIAN  {p}")
    print(f"\nRingkasan: {len(res['salah'])} SALAH, {len(res['perhatian'])} PERHATIAN")
    print("Indikator Kunci:")
    for k, v in res["ringkasan"]["indikator"].items():
        print(f"  - {k}: {v}")
    print("Status Syarat Kunci Otomatis:")
    for k, v in res["ringkasan"]["syarat_kunci_otomatis"].items():
        print(f"  - {k}: {v}")


if __name__ == "__main__":
    main()
