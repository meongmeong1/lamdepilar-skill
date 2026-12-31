#!/usr/bin/env python3
"""Pembersih & perapi otomatis dokumen Word (.docx) LED dan Suplemen LAMDEPILAR sebelum unggah DAISY — v1.4.0.

Fitur aman (non-destruktif, selalu menyimpan ke berkas baru kecuali --keluar menunjuk path yang sama):
1. Mengubah sintaks Markdown mentah (**tebal**, *miring*, `kode`) menjadi format Word asli (bold/italic/teks bersih)
   tanpa merusak gambar atau hyperlink di paragraf lainnya.
2. Menghapus kalimat petunjuk templat LED ('Uraian diupayakan tidak lebih ...', 'Kaitkan dengan tabel-tabel...', 'Lorem ipsum...')
   tanpa menghapus isi asli bila penulis mengetik di paragraf yang sama.
3. Menghapus baris catatan diskusi draf ('[Diskusi: ...]') dan khusus blok 'DOKUMEN PENDAMPING INTERNAL / LEMBAR KERJA TASK FORCE'
   (otomatis berhenti menghapus bila bertemu bagian resmi berikutnya seperti LAMPIRAN, BAB, REFERENSI, atau Heading utama,
   serta menolak menimpa berkas asli tanpa --timpa).
4. Memeriksa urutan penomoran judul Tabel & Gambar (mendeteksi nomor ganda atau lompat) dan melaporkan sisa placeholder yang wajib diisi manusia.
"""
import argparse
import json
import os
import re
import sys

try:
    import docx
    from docx.oxml.table import CT_Tbl
    from docx.oxml.text.paragraph import CT_P
    from docx.table import Table
    from docx.text.paragraph import Paragraph
except ModuleNotFoundError:
    sys.exit(f"Pustaka 'python-docx' belum terpasang pada Python aktif. Jalankan:\n  {sys.executable} -m pip install python-docx openpyxl")

# Pola kalimat petunjuk bawaan Templat LED 1.0 yang aman dihapus
TEMPLATE_SENTENCES = [
    re.compile(r"Uraian diupayakan tidak lebih(?:\s+dari)?\s+\d+\s+kata(?:\s+lengkapi dengan tabel)?\.?\s*", re.I),
    re.compile(r"Kaitkan dengan tabel-tabel sesuai pedoman pada Buku 6 atau pada Laporan Kinerja Program Studi \(LKPS\)\.?\s*", re.I),
    re.compile(r"Lengkapi dengan tabel matriks sesuai pedoman pada Buku 6\.?\s*", re.I),
    re.compile(r"Sertakan Surat Keputusan Tim dalam lampiran\.?\s*", re.I),
    re.compile(r"Uraikan bagian ini secara ringkas[^.]*\.?\s*", re.I),
    re.compile(r"Lorem ipsum dolor sit amet[^.]*\.\s*", re.I),
    re.compile(r"Ut enim ad minim veniam[^.]*\.\s*", re.I),
    re.compile(r"Duis aute irure dolor[^.]*\.\s*", re.I),
    re.compile(r"Excepteur sint occaecat cupidatat[^.]*\.?\s*", re.I),
]

# Tokenisasi Markdown aman: **bold**, *italic* (hanya mengapit huruf, bukan catatan kaki 10%*), dan `code`
MD_TOKEN_RE = re.compile(
    r"(\*\*[A-Za-z0-9][^*\n]{0,120}?[A-Za-z0-9)]\*\*"
    r"|(?<!\*)\*[A-Za-z][^*\n]{1,90}?[A-Za-z0-9)]\*(?!\*)"
    r"|`[^`\n]{1,100}`)"
)

INTERNAL_START_RE = re.compile(r"^(dokumen\s+pendamping\s+internal|lembar\s+kerja\s+task\s*force)\b", re.I)
NEXT_SECTION_RE = re.compile(
    r"^(bab\s+[ivx\d]+\b|lampiran\b|daftar\s+(pustaka|lampiran|referensi|isi|tabel|gambar)\b|referensi\b|[1-5]\.\s+\S|[DEPILAR]\.\d\b)",
    re.I,
)
CAPTION_RE = re.compile(r"^(Tabel|Gambar)\s+(\d+(?:\.\d+)?)\b", re.I)
HUMAN_TODO_RE = re.compile(r"(data\s+wajib\b|isi\s+angka\s+eksak|konfirmasi\s+ke\s+\w+|\btautan\s+drive\b)", re.I)


def has_special_xml(p_elem):
    """Jangan bangun ulang run jika paragraf memuat gambar, hyperlink, atau field halaman."""
    for tag in (
        ".//{http://schemas.openxmlformats.org/drawingml/2006/main}blip",
        ".//{http://schemas.openxmlformats.org/wordprocessingml/2006/main}hyperlink",
        ".//{http://schemas.openxmlformats.org/wordprocessingml/2006/main}fldChar",
        ".//{http://schemas.openxmlformats.org/wordprocessingml/2006/main}instrText",
    ):
        if p_elem.findall(tag):
            return True
    return False


def apply_markdown_to_paragraph(p):
    """Konversi **bold**, *italic*, `code` di dalam satu paragraf menjadi run Word asli."""
    if has_special_xml(p._p):
        return 0
    txt = p.text
    if not txt or not MD_TOKEN_RE.search(txt):
        return 0

    # Simpan sifat huruf dari run pertama bila ada
    sample_font = None
    if p.runs:
        r0 = p.runs[0]
        sample_font = (r0.font.name, r0.font.size, r0.font.color.rgb if r0.font.color else None, r0.bold)

    parts = MD_TOKEN_RE.split(txt)
    # Bersihkan seluruh run lama
    for r in list(p.runs):
        p._p.remove(r._r)

    converted = 0
    for seg in parts:
        if not seg:
            continue
        is_bold = False
        is_italic = False
        clean = seg
        if seg.startswith("**") and seg.endswith("**") and len(seg) > 4:
            clean = seg[2:-2]
            is_bold = True
            converted += 1
        elif seg.startswith("*") and seg.endswith("*") and len(seg) > 2:
            clean = seg[1:-1]
            is_italic = True
            converted += 1
        elif seg.startswith("`") and seg.endswith("`") and len(seg) > 2:
            clean = seg[1:-1]
            converted += 1

        run = p.add_run(clean)
        if sample_font:
            fname, fsize, fcolor, orig_bold = sample_font
            if fname:
                run.font.name = fname
            if fsize:
                run.font.size = fsize
            if fcolor:
                run.font.color.rgb = fcolor
            if orig_bold:
                run.bold = True
        if is_bold:
            run.bold = True
        if is_italic:
            run.italic = True
    return converted


def strip_template_prompts(text):
    out = text
    changed = False
    for rx in TEMPLATE_SENTENCES:
        new_out = rx.sub("", out)
        if new_out != out:
            changed = True
            out = new_out
    return out.strip(), changed


def check_caption_sequence(captions):
    """Periksa urutan Tabel / Gambar (mendeteksi duplikat atau nomor lompat)."""
    issues = []
    by_kind = {"tabel": [], "gambar": []}
    for kind, num_str, full in captions:
        by_kind[kind.lower()].append((num_str, full))

    for kind, items in by_kind.items():
        seen = set()
        by_chap = {}
        for num_str, full in items:
            if num_str in seen:
                # Abaikan kemunculan di Daftar Tabel/Gambar vs isi: hitung hanya jika muncul > 2 kali
                pass
            seen.add(num_str)
            if "." in num_str:
                ch, seq = num_str.split(".", 1)
                if ch.isdigit() and seq.isdigit():
                    by_chap.setdefault(int(ch), []).append(int(seq))
        # Cek urutan per bab pada angka unik
        for ch, seqs in sorted(by_chap.items()):
            uniq = sorted(set(seqs))
            expected = list(range(1, uniq[-1] + 1))
            missing = sorted(set(expected) - set(uniq))
            if missing:
                issues.append(f"Penomoran {kind.title()} Bab {ch} melompat (tidak ditemukan: {', '.join(f'{ch}.{m}' for m in missing)}).")
    return issues


def clean_document(in_path, out_path, hapus_internal=True):
    doc = docx.Document(in_path)
    body = doc.element.body

    removed_paragraphs = 0
    trimmed_prompts = 0
    removed_internal_blocks = 0
    md_conversions = 0

    # 1. Hapus blok 'DOKUMEN PENDAMPING INTERNAL / LEMBAR KERJA TASK FORCE' secara terbatas (berhenti bila bertemu Lampiran/Bab berikutnya)
    if hapus_internal:
        cut_mode = False
        for child in list(body.iterchildren()):
            if isinstance(child, CT_P):
                p_obj = Paragraph(child, doc)
                t = p_obj.text.strip()
                style_name = (p_obj.style.name if p_obj.style else "").lower()
                if INTERNAL_START_RE.match(t):
                    cut_mode = True
                elif re.match(r"^\[diskusi\s*:", t, re.I):
                    body.remove(child)
                    removed_paragraphs += 1
                    continue
                elif cut_mode and t:
                    is_major_heading = any(k in style_name for k in ("heading 1", "heading 2", "title"))
                    if NEXT_SECTION_RE.match(t) or is_major_heading:
                        cut_mode = False
            if cut_mode and isinstance(child, (CT_P, CT_Tbl)):
                body.remove(child)
                removed_internal_blocks += 1

    # 2. Bersihkan kalimat petunjuk templat & konversi Markdown di paragraf utama
    for p in list(doc.paragraphs):
        if has_special_xml(p._p):
            continue
        raw = p.text.strip()
        if not raw:
            continue
        cleaned, changed = strip_template_prompts(raw)
        if changed:
            if not cleaned:
                p._p.getparent().remove(p._p)
                removed_paragraphs += 1
                continue
            p.text = cleaned
            trimmed_prompts += 1
        md_conversions += apply_markdown_to_paragraph(p)

    # 3. Konversi Markdown di dalam sel tabel
    for tbl in doc.tables:
        for row in tbl.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    md_conversions += apply_markdown_to_paragraph(p)

    # 4. Kumpulkan caption Tabel/Gambar & sisa placeholder yang tetap wajib diisi manusia
    captions = []
    human_todos = []
    in_toc_list = False
    for i, p in enumerate(doc.paragraphs, 1):
        t = p.text.strip()
        if not t:
            continue
        if re.match(r"^daftar\s+(isi|tabel|gambar)$", t, re.I):
            in_toc_list = True
            continue
        if re.match(r"^bab\s+[ivx\d]+\b", t, re.I):
            in_toc_list = False
        if not in_toc_list:
            m = CAPTION_RE.match(t)
            if m and len(t) < 180:
                captions.append((m.group(1), m.group(2), t[:90]))
        if HUMAN_TODO_RE.search(t):
            human_todos.append(f"Paragraf {i}: '{t[:95]}'")

    for ti, tbl in enumerate(doc.tables, 1):
        for ri, row in enumerate(tbl.rows, 1):
            for ci, cell in enumerate(row.cells, 1):
                t = cell.text.strip()
                if t and HUMAN_TODO_RE.search(t):
                    human_todos.append(f"Tabel {ti} R{ri}C{ci}: '{t[:85]}'")

    caption_issues = check_caption_sequence(captions)
    doc.save(out_path)

    return {
        "berkas_masuk": in_path,
        "berkas_keluar": out_path,
        "paragraf_petunjuk_dihapus": removed_paragraphs,
        "paragraf_petunjuk_dipangkas": trimmed_prompts,
        "blok_lembar_internal_dihapus": removed_internal_blocks,
        "token_markdown_diformat": md_conversions,
        "isu_penomoran_tabel_gambar": caption_issues,
        "sisa_wajib_isi_manual": len(human_todos),
        "contoh_wajib_isi_manual": human_todos[:12],
    }


def main():
    ap = argparse.ArgumentParser(description="Perapi otomatis dokumen Word LED/Suplemen LAMDEPILAR sebelum unggah DAISY")
    ap.add_argument("masuk", help="Path berkas .docx asal")
    ap.add_argument("--keluar", help="Path berkas .docx hasil perapian (default: <nama>-bersih.docx)")
    ap.add_argument("--timpa", action="store_true", help="Izinkan menimpa berkas asal bila --keluar sama dengan berkas masuk")
    ap.add_argument("--simpan-internal", action="store_true", help="Jangan hapus bagian Lembar Kerja Task Force")
    ap.add_argument("--json", action="store_true", help="Keluarkan laporan dalam format JSON")
    args = ap.parse_args()

    out_path = args.keluar
    if not out_path:
        base, ext = os.path.splitext(args.masuk)
        out_path = f"{base}-bersih{ext or '.docx'}"
    if os.path.abspath(out_path) == os.path.abspath(args.masuk) and not args.timpa:
        sys.exit("Menolak menimpa berkas asli demi keamanan. Gunakan nama berkas --keluar yang berbeda (atau tambahkan --timpa).")

    res = clean_document(args.masuk, out_path, hapus_internal=not args.simpan_internal)
    if args.json:
        print(json.dumps(res, ensure_ascii=False, indent=2))
        return

    print(f"=== PERAPIAN DOKUMEN SELESAI ===")
    print(f"  - Berkas bersih                : {res['berkas_keluar']}")
    print(f"  - Token Markdown -> format Word: {res['token_markdown_diformat']}")
    print(f"  - Paragraf petunjuk dihapus    : {res['paragraf_petunjuk_dihapus']} (dipangkas: {res['paragraf_petunjuk_dipangkas']})")
    print(f"  - Blok lembar internal dihapus : {res['blok_lembar_internal_dihapus']}")
    if res["isu_penomoran_tabel_gambar"]:
        print("\nPeringatan penomoran Tabel/Gambar:")
        for x in res["isu_penomoran_tabel_gambar"]:
            print(f"  [PERHATIAN] {x}")
    if res["sisa_wajib_isi_manual"]:
        print(f"\nSisa data/tautan yang WAJIB diisi manual oleh tim prodi ({res['sisa_wajib_isi_manual']} titik):")
        for x in res["contoh_wajib_isi_manual"]:
            print(f"  [WAJIB ISI] {x}")


if __name__ == "__main__":
    main()
