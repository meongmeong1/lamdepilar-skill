#!/usr/bin/env python3
"""Audit otomatis mendalam & pembacaan penuh (tanpa batas baris/kolom) file LKPS LAMDEPILAR 1.0 (.xlsx) — v1.5.0.

Seluruh tabel dipindai secara dinamis hingga baris dan kolom terakhir (ws.max_row x ws.max_column),
mendukung penambahan baris tak terbatas pada daftar DTPS (P.1), Mata Kuliah (E.2, E.3, E.4),
Kemitraan (A.1), maupun Luaran Riset/PkM (R.3, R.6).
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

TS_LABELS = ("TS-4", "TS-3", "TS-2", "TS-1", "TS")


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


def find_table_row(ws, prefix):
    """Cari baris judul tabel (mis. 'Tabel P.1.1', 'Tabel P.1.2', 'Tabel L.4.1') secara dinamis di seluruh sheet."""
    pref = prefix.lower()
    for r in range(1, ws.max_row + 1):
        for c in range(1, min(ws.max_column + 1, 15)):
            v = ws.cell(r, c).value
            if isinstance(v, str) and v.strip().lower().startswith(pref):
                return r
    return None


def is_stop_row(texts):
    """Deteksi baris penutup tabel ('Jumlah', 'Rata-rata', 'Rerata', 'Total', 'Rekapitulasi', atau judul 'Tabel ...' berikutnya)."""
    for t in texts:
        low = t.lower().strip()
        if not low:
            continue
        if low.startswith("tabel ") and re.match(r"^tabel\s+[depilar]\.\d", low):
            return True
        if low in ("jumlah", "total", "rata-rata", "rerata") or low.startswith("rekapitulasi") or low.startswith("rekaputulasi"):
            return True
    return False


def analyze_lkps(path, bidang="arsitektur", jenjang="S1"):
    wb_f = openpyxl.load_workbook(path, data_only=False)
    wb_v = openpyxl.load_workbook(path, data_only=True)

    salah = []
    perhatian = []
    syarat_kunci = {}
    ringkasan = {
        "sheets": wb_f.sheetnames,
        "indikator": {},
        "syarat_kunci_otomatis": syarat_kunci,
        "rincian_galat_rumus": {},
    }

    # 1. Kelengkapan sheet
    present = {s.strip(): s for s in wb_f.sheetnames}
    for req in EXPECTED_SHEETS:
        if req not in present:
            perhatian.append(f"Sheet standar '{req}' tidak ditemukan (pastikan sesuai jenjang akademik/terapan).")

    # 2. Pindai PENUH seluruh baris & kolom (1..max_row, 1..max_column) untuk galat rumus & placeholder
    placeholder_hits = {}
    formula_errors_by_sheet = {}
    total_cells_scanned = 0
    for sname in wb_f.sheetnames:
        ws_f = wb_f[sname]
        ws_v = wb_v[sname]
        for r in range(1, ws_f.max_row + 1):
            for c in range(1, ws_f.max_column + 1):
                total_cells_scanned += 1
                vf = ws_f.cell(r, c).value
                vv = ws_v.cell(r, c).value
                err_val = None
                for v in (vf, vv):
                    if isinstance(v, str) and any(err in v for err in EXCEL_ERRORS):
                        err_val = v
                        break
                if err_val:
                    coord = f"{openpyxl.utils.get_column_letter(c)}{r} ({err_val})"
                    formula_errors_by_sheet.setdefault(sname, []).append(coord)
                if isinstance(vf, str) and not vf.startswith("="):
                    low = vf.strip().lower()
                    for pat, desc in PLACEHOLDER_PATTERNS:
                        if re.search(pat, low):
                            key = (sname, desc)
                            placeholder_hits[key] = placeholder_hits.get(key, 0) + 1
                            break

    ringkasan["total_sel_dipindai"] = total_cells_scanned
    ringkasan["rincian_galat_rumus"] = formula_errors_by_sheet
    if formula_errors_by_sheet:
        total_err = sum(len(v) for v in formula_errors_by_sheet.values())
        per_sheet_msg = [
            f"Sheet '{sn}' ({len(coords)} sel: {', '.join(coords[:10])}{'...' if len(coords) > 10 else ''})"
            for sn, coords in formula_errors_by_sheet.items()
        ]
        salah.append(f"Ditemukan {total_err} galat rumus Excel di {len(formula_errors_by_sheet)} sheet: " + "; ".join(per_sheet_msg))
    for (sname, desc), cnt in sorted(placeholder_hits.items()):
        perhatian.append(f"Sheet '{sname}': {desc} ({cnt} sel).")

    # 3. Cek E.1.1 secara dinamis di seluruh baris Tabel E.1.1
    total_lulus_3th = 0
    total_pendaftar = 0
    total_lulus_seleksi = 0
    total_afirmasi = 0
    total_aktif = 0
    ada_aktif = False
    total_masuk_ts4 = None
    total_lulus_ts4 = None
    if "E.1" in present:
        ws = wb_v[present["E.1"]]
        r_e13 = find_table_row(ws, "Tabel E.1.3") or ws.max_row + 1
        for r in range(5, r_e13):
            label = str(ws.cell(r, 2).value or ws.cell(r, 3).value or "").strip()
            if label in TS_LABELS:
                pendaftar = to_num(ws.cell(r, 4).value) or 0
                vals = [to_num(ws.cell(r, col).value) for col in range(5, 13)]
                if vals[4] is not None:
                    total_aktif += vals[4]
                    ada_aktif = True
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

        if ada_aktif:
            ringkasan["indikator"]["mahasiswa_aktif_total"] = int(total_aktif)
        ringkasan["indikator"]["lulusan_3_tahun_e1"] = int(total_lulus_3th)
        if total_lulus_seleksi > 0:
            keketatan = total_pendaftar / total_lulus_seleksi
            ringkasan["indikator"]["rasio_keketatan_e1"] = f"1:{keketatan:.2f}"
            ringkasan["indikator"]["persen_afirmasi_e1"] = round(100.0 * total_afirmasi / total_lulus_seleksi, 1)
        if total_masuk_ts4 and total_masuk_ts4 > 0:
            keberhasilan = 100.0 * (total_lulus_ts4 or 0) / total_masuk_ts4
            ringkasan["indikator"]["rasio_keberhasilan_ts4_persen"] = round(keberhasilan, 1)

    # 4. Cek E.4.2 secara PENUH (seluruh kolom CPL & seluruh baris MK hingga baris Rekapitulasi)
    mk_e4 = []
    if "E.4" in present:
        ws = wb_v[present["E.4"]]
        cpl_headers = {}
        header_row = 6
        for hr in range(4, min(ws.max_row + 1, 12)):
            found_cols = {}
            for c in range(8, ws.max_column + 1):
                h = str(ws.cell(hr, c).value or "").strip()
                if h.upper().startswith("CPL"):
                    found_cols[c] = h
            if found_cols:
                cpl_headers = found_cols
                header_row = hr
                break

        start_r = header_row + 2
        end_r = ws.max_row
        for r in range(start_r, ws.max_row + 1):
            row_texts = [str(ws.cell(r, col).value or "").strip() for col in range(8, min(ws.max_column + 1, 14))]
            if is_stop_row(row_texts):
                end_r = r - 1
                break
            kode = str(ws.cell(r, 10).value or "").strip()
            if kode and kode.lower() not in ("2", "kode", "dst"):
                mk_e4.append(kode)

        ringkasan["indikator"]["jumlah_baris_mk_e4_2"] = len(mk_e4)
        for c, h in cpl_headers.items():
            nums = [to_num(ws.cell(r, c).value) for r in range(start_r, end_r + 1)]
            nums = [v for v in nums if v is not None]
            if nums:
                tot = sum(nums)
                if not (0.99 <= tot <= 1.01 or 99.0 <= tot <= 101.0):
                    salah.append(f"Tabel E.4.2 kolom {h} ({len(nums)} baris MK): total bobot = {tot:.2f} (wajib 1,00 / 100%).")

    # 5. Cek E.2.1 & E.3.1 secara PENUH hingga baris terakhir sheet
    mk_e2, mk_e3 = set(), set()
    if "E.2" in present:
        ws = wb_v[present["E.2"]]
        for r in range(7, ws.max_row + 1):
            t2 = str(ws.cell(r, 2).value or "").strip()
            kode = str(ws.cell(r, 3).value or "").strip()
            if is_stop_row([t2, kode]):
                break
            if kode and kode.lower() not in ("2", "kode", "dst") and not kode.startswith("*"):
                mk_e2.add(kode)
    if "E.3" in present:
        ws = wb_v[present["E.3"]]
        for r in range(8, ws.max_row + 1):
            t2 = str(ws.cell(r, 2).value or "").strip()
            kode = str(ws.cell(r, 3).value or "").strip()
            if is_stop_row([t2, kode]):
                break
            if kode and kode.lower() not in ("2", "kode", "dst") and not kode.startswith("*"):
                mk_e3.add(kode)
    if mk_e2 and mk_e3:
        hanya_e2 = sorted(mk_e2 - mk_e3)
        hanya_e3 = sorted(mk_e3 - mk_e2)
        if hanya_e2:
            perhatian.append(f"Kode MK ada di E.2.1 (RPS) tetapi tidak di E.3.1 (Kinerja) ({len(hanya_e2)} MK): {', '.join(hanya_e2)}")
        if hanya_e3:
            perhatian.append(f"Kode MK ada di E.3.1 (Kinerja) tetapi tidak di E.2.1 (RPS) ({len(hanya_e3)} MK): {', '.join(hanya_e3)}")
    ringkasan["indikator"]["jumlah_mk_e2"] = len(mk_e2)
    ringkasan["indikator"]["jumlah_mk_e3"] = len(mk_e3)

    # 6. Cek Sheet P.1 secara DINAMIS & PENUH (P.1.1 DTPS, P.1.2 Pembimbing TA, P.1.3 EWMP, P.1.4 DTT, P.1.5 Praktisi, P.1.7 Tendik)
    dtps_names = []
    jafung = {"profesor": 0, "lektor_kepala": 0, "lektor": 0, "asisten_ahli": 0, "lain": 0}
    sert_profesi = 0
    if "P.1" in present:
        ws = wb_v[present["P.1"]]
        r_p11 = find_table_row(ws, "Tabel P.1.1") or 4
        r_p12 = find_table_row(ws, "Tabel P.1.2") or (ws.max_row + 1)
        r_p13 = find_table_row(ws, "Tabel P.1.3")
        r_p15 = find_table_row(ws, "Tabel P.1.5")
        r_p16 = find_table_row(ws, "Tabel P.1.6")
        r_p17 = find_table_row(ws, "Tabel P.1.7")

        # Baca SELURUH baris DTPS pada Tabel P.1.1 sampai tepat sebelum Tabel P.1.2
        for r in range(r_p11 + 4, r_p12):
            no_str = str(ws.cell(r, 2).value or "").strip()
            nama = str(ws.cell(r, 3).value or "").strip()
            if is_stop_row([no_str, nama]):
                break
            if not nama or nama.lower() in ("dst", "2", "nama dosen"):
                continue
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
            if sp and sp.lower() not in ("-", "tidak ada", "belum", "9"):
                sert_profesi += 1

        # Hitung jumlah Dosen Praktisi/Industri (Tabel P.1.5) & Tenaga Kependidikan (Tabel P.1.7) secara penuh
        if r_p15:
            end_p15 = r_p16 or r_p17 or (ws.max_row + 1)
            praktisi_cnt = 0
            for r in range(r_p15 + 3, end_p15):
                nm = str(ws.cell(r, 3).value or "").strip()
                if is_stop_row([str(ws.cell(r, 2).value or ""), nm]):
                    break
                if nm and nm.lower() not in ("dst", "2", "nama dosen industri/praktisi"):
                    praktisi_cnt += 1
            ringkasan["indikator"]["jumlah_dosen_praktisi_p1_5"] = praktisi_cnt

        if r_p17:
            tendik_cnt = 0
            for r in range(r_p17 + 3, ws.max_row + 1):
                nm = str(ws.cell(r, 3).value or "").strip()
                if is_stop_row([str(ws.cell(r, 2).value or ""), nm]):
                    break
                if nm and nm.lower() not in ("dst", "2", "nama tenaga kependidikan", "jenis tenaga kependidikan"):
                    tendik_cnt += 1
            ringkasan["indikator"]["jumlah_tendik_p1_7"] = tendik_cnt

    ringkasan["indikator"]["jumlah_dtps"] = len(dtps_names)
    ringkasan["indikator"]["daftar_dtps"] = dtps_names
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

    # 7. Cek L.4 secara dinamis (mendukung Tabel L.4.1 Akademik maupun Tabel L.4.2 Vokasi/Terapan)
    if "L.4" in present:
        ws = wb_v[present["L.4"]]
        r_l42 = find_table_row(ws, "Tabel L.4.2") or (ws.max_row + 1)
        target_range = range(r_l42, ws.max_row + 1) if jenjang in ("Vokasi", "MTr_DTr") and r_l42 <= ws.max_row else range(4, r_l42)
        lulus_l4, terlacak, wt_le6 = 0, 0, 0
        for r in target_range:
            lbl = str(ws.cell(r, 2).value or "").strip()
            if lbl in ("TS-2", "TS-1", "TS"):
                lulus_l4 += to_num(ws.cell(r, 3).value) or 0
                terlacak += to_num(ws.cell(r, 4).value) or 0
                wt_le6 += (to_num(ws.cell(r, 6).value) or 0) + (to_num(ws.cell(r, 7).value) or 0)
        if lulus_l4 > 0:
            ringkasan["indikator"]["lulusan_l4_total"] = int(lulus_l4)
            ringkasan["indikator"]["persen_terlacak_l4"] = round(100.0 * terlacak / lulus_l4, 1)
        if terlacak > 0:
            ringkasan["indikator"]["persen_wt_maks_6bln"] = round(100.0 * wt_le6 / terlacak, 1)

    # 8. Cek A.1 Kemitraan secara PENUH (seluruh baris hingga akhir sheet, tanpa batas 100 baris)
    mitra_total, mitra_intl, mitra_nas, mitra_lokal = 0, 0, 0, 0
    if "A.1" in present:
        ws = wb_v[present["A.1"]]
        for r in range(8, ws.max_row + 1):
            no_s = str(ws.cell(r, 2).value or "").strip()
            mitra = str(ws.cell(r, 3).value or "").strip()
            if is_stop_row([no_s, mitra]):
                break
            if not mitra or mitra.lower() in ("dst", "2", "lembaga mitra"):
                continue
            mitra_total += 1
            if ws.cell(r, 4).value not in (None, "", 0, "0"):
                mitra_intl += 1
            if ws.cell(r, 5).value not in (None, "", 0, "0"):
                mitra_nas += 1
            if ws.cell(r, 6).value not in (None, "", 0, "0"):
                mitra_lokal += 1
    ringkasan["indikator"]["kemitraan_total_a1"] = mitra_total
    ringkasan["indikator"]["kemitraan_internasional_a1"] = mitra_intl
    ringkasan["indikator"]["kemitraan_nasional_a1"] = mitra_nas
    ringkasan["indikator"]["kemitraan_lokal_a1"] = mitra_lokal
    syarat_kunci["A_mitra_internasional"] = "MEMENUHI" if mitra_intl > 0 else "BELUM_MEMENUHI"
    if mitra_intl == 0:
        perhatian.append("Tabel A.1: belum tercatat kerja sama tingkat Internasional (Syarat Perlu Unggul Kriteria A mensyaratkan kerja sama terimplementasi dengan mitra internasional).")

    # 9. Cek R.3.1/R.3.2 (Penelitian) dan R.6.1/R.6.2 (PkM) secara penuh hingga akhir sheet
    r3_sheet = "R.3.2" if jenjang in ("Vokasi", "MTr_DTr") and "R.3.2" in present else ("R.3.1" if "R.3.1" in present else None)
    r6_sheet = "R.6.2" if jenjang in ("Vokasi", "MTr_DTr") and "R.6.2" in present else ("R.6.1" if "R.6.1" in present else None)
    for key_lbl, sh in [("program_riset_tercatat", r3_sheet), ("program_pkm_tercatat", r6_sheet)]:
        if sh:
            ws = wb_v[present[sh]]
            cnt = 0
            for r in range(9, ws.max_row + 1):
                no_s = str(ws.cell(r, 2).value or "").strip()
                prog = str(ws.cell(r, 3).value or "").strip()
                if not prog or prog.lower().startswith("rekap") or "tambahkan baris" in prog.lower() or no_s in ("A", "B", "C", "1"):
                    if no_s in ("A", "B", "C") or prog.lower().startswith("rekap") or "tambahkan baris" in prog.lower():
                        continue
                if prog and not prog.lower().startswith("program penelitian/pengembangan") and not prog.lower().startswith("program pengabdian"):
                    cnt += 1
            ringkasan["indikator"][f"{key_lbl}_{sh}"] = cnt

    return {"salah": salah, "perhatian": perhatian, "ringkasan": ringkasan}


def main():
    ap = argparse.ArgumentParser(description="Audit otomatis mendalam & pembacaan penuh LKPS LAMDEPILAR 1.0 (.xlsx)")
    ap.add_argument("lkps", help="Path berkas LKPS (.xlsx)")
    ap.add_argument("--bidang", default="arsitektur", choices=["arsitektur", "desain", "perencanaan", "lingkungan"])
    ap.add_argument("--jenjang", default="S1", choices=["S1", "S2", "S3", "Vokasi", "MTr_DTr", "Profesi"])
    ap.add_argument("--json", action="store_true", help="Keluarkan hasil dalam format JSON")
    args = ap.parse_args()

    res = analyze_lkps(args.lkps, bidang=args.bidang, jenjang=args.jenjang)
    if args.json:
        print(json.dumps(res, ensure_ascii=False, indent=2))
        return

    print(f"=== AUDIT PENUH LKPS ({args.jenjang} / {args.bidang}): {args.lkps} ===")
    print(f"Total sel dipindai: {res['ringkasan'].get('total_sel_dipindai', 0):,} sel (tanpa batas baris/kolom)\n")
    for s in res["salah"]:
        print(f"SALAH      {s}")
    for p in res["perhatian"]:
        print(f"PERHATIAN  {p}")
    print(f"\nRingkasan: {len(res['salah'])} SALAH, {len(res['perhatian'])} PERHATIAN")
    print("Indikator Kunci:")
    for k, v in res["ringkasan"]["indikator"].items():
        if k == "daftar_dtps":
            print(f"  - {k} ({len(v)}): {', '.join(v)}")
        else:
            print(f"  - {k}: {v}")
    print("Status Syarat Kunci Otomatis:")
    for k, v in res["ringkasan"]["syarat_kunci_otomatis"].items():
        print(f"  - {k}: {v}")


if __name__ == "__main__":
    main()
