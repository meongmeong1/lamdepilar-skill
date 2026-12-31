#!/usr/bin/env python3
"""Pemeriksa tautan bukti otomatis untuk dokumen akreditasi LAMDEPILAR (.docx & .xlsx).

Mengekstrak:
- Hyperlink XML aktif dan URL teks di LED/Suplemen (.docx) serta LKPS (.xlsx)
- Sel/teks placeholder 'Tautan Drive' / 'tautan' yang tidak memiliki hyperlink aktif
- (Opsional --cek-http) Verifikasi status HTTP langsung: OK, 403/Perlu Izin Akses (termasuk redirect login Google Drive), 404/Mati, atau Timeout.
"""
import argparse
import concurrent.futures
import json
import os
import re
import sys
import urllib.error
import urllib.request

try:
    import docx
    import openpyxl
except ModuleNotFoundError:
    sys.exit(f"Pustaka 'python-docx' / 'openpyxl' belum terpasang pada Python aktif. Jalankan:\n  {sys.executable} -m pip install python-docx openpyxl")

URL_RE = re.compile(r"https?://[^\s<>\"')\]}]+")
PLACEHOLDER_LINK_RE = re.compile(r"(^\s*tautan\s*$|\btautan\s+drive\b|\blink\s+drive\b|\blink\s+menyusul\b)", re.I)


def extract_docx_links(path):
    doc = docx.Document(path)
    rels = doc.part.rels
    found = []
    placeholders = []

    def scan_element(elem, loc):
        for hl in elem.findall(".//{http://schemas.openxmlformats.org/wordprocessingml/2006/main}hyperlink"):
            rid = hl.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id")
            if rid and rid in rels:
                found.append({"sumber": loc, "url": rels[rid].target_ref, "jenis": "hyperlink"})
        txt = "".join(t.text or "" for t in elem.findall(".//{http://schemas.openxmlformats.org/wordprocessingml/2006/main}t")).strip()
        for m in URL_RE.finditer(txt):
            found.append({"sumber": loc, "url": m.group(0).rstrip(".,;"), "jenis": "teks_url"})
        if PLACEHOLDER_LINK_RE.search(txt):
            hls = elem.findall(".//{http://schemas.openxmlformats.org/wordprocessingml/2006/main}hyperlink")
            if not hls and not URL_RE.search(txt):
                placeholders.append({"sumber": loc, "teks": txt})

    for i, p in enumerate(doc.paragraphs, 1):
        scan_element(p._p, f"Paragraf {i}")
    for ti, tbl in enumerate(doc.tables, 1):
        for ri, row in enumerate(tbl.rows, 1):
            for ci, cell in enumerate(row.cells, 1):
                scan_element(cell._tc, f"Tabel {ti} R{ri}C{ci}")

    return found, placeholders


def extract_xlsx_links(path):
    wb = openpyxl.load_workbook(path, data_only=False)
    found = []
    placeholders = []
    for sname in wb.sheetnames:
        ws = wb[sname]
        for r in range(1, ws.max_row + 1):
            for c in range(1, ws.max_column + 1):
                cell = ws.cell(r, c)
                loc = f"{sname}!{openpyxl.utils.get_column_letter(c)}{r}"
                if cell.hyperlink and cell.hyperlink.target:
                    found.append({"sumber": loc, "url": cell.hyperlink.target, "jenis": "hyperlink"})
                if isinstance(cell.value, str):
                    txt = cell.value.strip()
                    for m in URL_RE.finditer(txt):
                        found.append({"sumber": loc, "url": m.group(0).rstrip(".,;"), "jenis": "teks_url"})
                    if PLACEHOLDER_LINK_RE.search(txt) and not (cell.hyperlink and cell.hyperlink.target) and not URL_RE.search(txt):
                        placeholders.append({"sumber": loc, "teks": txt})
    return found, placeholders


def check_url(url, timeout=8):
    req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0 LAMDEPILAR-Audit/1.1"})
    try:
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            final_url = resp.geturl()
            code = resp.getcode()
            if "accounts.google.com" in final_url or "ServiceLogin" in final_url:
                return {"url": url, "status": "PERLU_IZIN_AKSES", "kode_http": code, "catatan": "Redirect ke login Google (Drive masih private)"}
            return {"url": url, "status": "OK", "kode_http": code, "catatan": ""}
    except urllib.error.HTTPError as e:
        st = "PERLU_IZIN_AKSES" if e.code in (401, 403) else ("MATI_404" if e.code == 404 else f"HTTP_{e.code}")
        return {"url": url, "status": st, "kode_http": e.code, "catatan": str(e.reason)}
    except Exception as e:
        return {"url": url, "status": "GALAT_KONEKSI", "kode_http": None, "catatan": str(e)[:80]}


def analyze_links(paths, cek_http=False):
    all_links = []
    all_placeholders = []
    for p in paths:
        ext = os.path.splitext(p)[1].lower()
        if ext == ".docx":
            f, ph = extract_docx_links(p)
        elif ext == ".xlsx":
            f, ph = extract_xlsx_links(p)
        else:
            continue
        for item in f:
            item["berkas"] = os.path.basename(p)
        for item in ph:
            item["berkas"] = os.path.basename(p)
        all_links.extend(f)
        all_placeholders.extend(ph)

    unique_urls = sorted({x["url"] for x in all_links if x["url"].startswith(("http://", "https://"))})
    http_results = []
    if cek_http and unique_urls:
        with concurrent.futures.ThreadPoolExecutor(max_workers=8) as ex:
            http_results = list(ex.map(check_url, unique_urls))

    return {
        "total_tautan_ditemukan": len(all_links),
        "total_url_unik": len(unique_urls),
        "total_placeholder_tanpa_link": len(all_placeholders),
        "contoh_placeholder": all_placeholders,
        "url_unik": unique_urls,
        "hasil_http": http_results,
    }


def main():
    ap = argparse.ArgumentParser(description="Audit tautan bukti pada LED/Suplemen (.docx) dan LKPS (.xlsx)")
    ap.add_argument("files", nargs="+", help="Satu atau lebih berkas .docx / .xlsx")
    ap.add_argument("--cek-http", action="store_true", help="Uji akses HTTP langsung ke setiap URL unik")
    ap.add_argument("--json", action="store_true", help="Keluarkan hasil dalam format JSON")
    args = ap.parse_args()

    res = analyze_links(args.files, cek_http=args.cek_http)
    if args.json:
        print(json.dumps(res, ensure_ascii=False, indent=2))
        return

    print("=== AUDIT TAUTAN BUKTI LAMDEPILAR ===")
    print(f"  - Total tautan ditemukan       : {res['total_tautan_ditemukan']}")
    print(f"  - URL unik                     : {res['total_url_unik']}")
    print(f"  - Teks placeholder tanpa link  : {res['total_placeholder_tanpa_link']}")
    if res["contoh_placeholder"]:
        print(f"\nDaftar seluruh placeholder tanpa hyperlink ({len(res['contoh_placeholder'])} titik):")
        for ph in res["contoh_placeholder"]:
            print(f"  [SALAH] {ph['berkas']} ({ph['sumber']}): '{ph['teks']}'")
    if res["hasil_http"]:
        print("\nHasil verifikasi HTTP:")
        for h in res["hasil_http"]:
            tag = "OK   " if h["status"] == "OK" else "SALAH"
            note = f" ({h['catatan']})" if h["catatan"] else ""
            print(f"  [{tag}] {h['status']:17s} {h['url']}{note}")


if __name__ == "__main__":
    main()
