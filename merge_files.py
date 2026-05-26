"""
Merge files of the same format into batches.
Conditions per merged file:
  - Max 1000 pages
  - Max 30 MB file size
Outputs go to: <source_dir>\Merged\<FORMAT>\
"""

import os
import sys
import io
import math
import shutil
import traceback
from pathlib import Path
from collections import defaultdict

# Force UTF-8 output on Windows to avoid cp1252 encoding errors
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8', errors='replace')
sys.stderr = io.TextIOWrapper(sys.stderr.buffer, encoding='utf-8', errors='replace')

# ── Configuration ────────────────────────────────────────────────────────────
SOURCE_DIR   = Path(r"D:\CIRCULARS - Copy")
OUTPUT_DIR   = SOURCE_DIR / "Merged"
MAX_PAGES    = 1000
MAX_SIZE_MB  = 30
MAX_SIZE_B   = MAX_SIZE_MB * 1024 * 1024

SUPPORTED = {
    ".pdf":  "PDF",
    ".docx": "DOCX",
    ".xlsx": "XLSX",
    ".csv":  "CSV",
    ".jpg":  "IMAGE",
    ".jpeg": "IMAGE",
    ".png":  "IMAGE",
    ".bmp":  "IMAGE",
    ".tif":  "IMAGE",
    ".tiff": "IMAGE",
}

# ── Helpers ───────────────────────────────────────────────────────────────────

def human(b):
    return f"{b/1024/1024:.2f} MB"

def ensure_dir(p: Path):
    p.mkdir(parents=True, exist_ok=True)

def collect_files(ext_list):
    """Return list of Path objects matching extensions, excluding Merged dir."""
    files = []
    for path in SOURCE_DIR.rglob("*"):
        if OUTPUT_DIR in path.parents or path.parent == OUTPUT_DIR:
            continue
        if path.suffix.lower() in ext_list and path.is_file():
            files.append(path)
    return sorted(files)

# ── PDF ───────────────────────────────────────────────────────────────────────

def pdf_page_count(path):
    try:
        import fitz  # PyMuPDF
        doc = fitz.open(str(path))
        n = doc.page_count
        doc.close()
        return n
    except Exception:
        return 1  # fallback: treat as 1 page

def merge_pdfs(files, out_path):
    import fitz
    merged = fitz.open()
    for f in files:
        try:
            doc = fitz.open(str(f))
            merged.insert_pdf(doc)
            doc.close()
        except Exception as e:
            print(f"  [WARN] skipping {f.name}: {e}")
    merged.save(str(out_path))
    merged.close()

def process_pdfs():
    print("\n=== PDF ===")
    files = collect_files({".pdf"})
    print(f"  Found {len(files)} PDF files")
    if not files:
        return

    out_dir = OUTPUT_DIR / "PDF"
    ensure_dir(out_dir)

    batch, batch_pages, batch_size = [], 0, 0
    batch_num = 1
    skipped = 0

    for f in files:
        size = f.stat().st_size
        if size >= MAX_SIZE_B:
            print(f"  [SKIP] {f.name} alone exceeds 30 MB ({human(size)})")
            skipped += 1
            continue
        pages = pdf_page_count(f)
        if pages >= MAX_PAGES:
            print(f"  [SKIP] {f.name} alone exceeds 1000 pages ({pages})")
            skipped += 1
            continue

        # Would adding this file bust a limit?
        if batch and (batch_pages + pages > MAX_PAGES or batch_size + size > MAX_SIZE_B):
            out = out_dir / f"merged_pdf_{batch_num:04d}.pdf"
            print(f"  Batch {batch_num}: {len(batch)} files, ~{batch_pages} pages, {human(batch_size)} → {out.name}")
            merge_pdfs(batch, out)
            batch_num += 1
            batch, batch_pages, batch_size = [], 0, 0

        batch.append(f)
        batch_pages += pages
        batch_size  += size

    if batch:
        out = out_dir / f"merged_pdf_{batch_num:04d}.pdf"
        print(f"  Batch {batch_num}: {len(batch)} files, ~{batch_pages} pages, {human(batch_size)} → {out.name}")
        merge_pdfs(batch, out)

    print(f"  Done. {batch_num} merged file(s), {skipped} skipped.")

# ── DOCX ──────────────────────────────────────────────────────────────────────

def merge_docx(files, out_path):
    from docx import Document
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement
    import copy

    base = Document()
    # Remove default empty paragraph
    for p in base.paragraphs:
        p._element.getparent().remove(p._element)

    first = True
    for f in files:
        try:
            src = Document(str(f))
            if not first:
                # Insert a page break between documents
                pb = OxmlElement('w:p')
                r  = OxmlElement('w:r')
                br = OxmlElement('w:br')
                br.set(qn('w:type'), 'page')
                r.append(br)
                pb.append(r)
                base.element.body.append(pb)
            first = False
            for elem in src.element.body:
                base.element.body.append(copy.deepcopy(elem))
        except Exception as e:
            print(f"  [WARN] skipping {f.name}: {e}")

    base.save(str(out_path))

def process_docx():
    print("\n=== DOCX ===")
    files = collect_files({".docx"})
    print(f"  Found {len(files)} DOCX files")
    if not files:
        return

    out_dir = OUTPUT_DIR / "DOCX"
    ensure_dir(out_dir)

    # DOCX: no reliable page count without rendering; use size only
    batch, batch_size = [], 0
    batch_num = 1
    skipped = 0

    for f in files:
        size = f.stat().st_size
        if size >= MAX_SIZE_B:
            print(f"  [SKIP] {f.name} alone exceeds 30 MB ({human(size)})")
            skipped += 1
            continue

        if batch and batch_size + size > MAX_SIZE_B:
            out = out_dir / f"merged_docx_{batch_num:04d}.docx"
            print(f"  Batch {batch_num}: {len(batch)} files, {human(batch_size)} → {out.name}")
            merge_docx(batch, out)
            batch_num += 1
            batch, batch_size = [], 0

        batch.append(f)
        batch_size += size

    if batch:
        out = out_dir / f"merged_docx_{batch_num:04d}.docx"
        print(f"  Batch {batch_num}: {len(batch)} files, {human(batch_size)} → {out.name}")
        merge_docx(batch, out)

    print(f"  Done. {batch_num} merged file(s), {skipped} skipped.")

# ── XLSX ──────────────────────────────────────────────────────────────────────

def process_xlsx():
    print("\n=== XLSX ===")
    files = collect_files({".xlsx"})
    print(f"  Found {len(files)} XLSX files")
    if not files:
        return

    import openpyxl

    out_dir = OUTPUT_DIR / "XLSX"
    ensure_dir(out_dir)

    batch, batch_size = [], 0
    batch_num = 1
    skipped = 0

    def flush_xlsx(batch, batch_num, batch_size):
        out = out_dir / f"merged_xlsx_{batch_num:04d}.xlsx"
        print(f"  Batch {batch_num}: {len(batch)} files, {human(batch_size)} → {out.name}")
        wb_out = openpyxl.Workbook()
        wb_out.remove(wb_out.active)  # remove default sheet
        sheet_names_used = set()
        for f in batch:
            try:
                wb = openpyxl.load_workbook(str(f), read_only=True, data_only=True)
                for sh_name in wb.sheetnames:
                    unique = sh_name
                    counter = 1
                    while unique in sheet_names_used:
                        unique = f"{sh_name[:25]}_{counter}"
                        counter += 1
                    sheet_names_used.add(unique)
                    ws_in  = wb[sh_name]
                    ws_out = wb_out.create_sheet(title=unique[:31])
                    for row in ws_in.iter_rows(values_only=True):
                        ws_out.append(list(row))
                wb.close()
            except Exception as e:
                print(f"  [WARN] skipping {f.name}: {e}")
        wb_out.save(str(out))

    for f in files:
        size = f.stat().st_size
        if size >= MAX_SIZE_B:
            print(f"  [SKIP] {f.name} alone exceeds 30 MB ({human(size)})")
            skipped += 1
            continue

        if batch and batch_size + size > MAX_SIZE_B:
            flush_xlsx(batch, batch_num, batch_size)
            batch_num += 1
            batch, batch_size = [], 0

        batch.append(f)
        batch_size += size

    if batch:
        flush_xlsx(batch, batch_num, batch_size)

    print(f"  Done. {batch_num} merged file(s), {skipped} skipped.")

# ── CSV ───────────────────────────────────────────────────────────────────────

def process_csv():
    print("\n=== CSV ===")
    files = collect_files({".csv"})
    print(f"  Found {len(files)} CSV files")
    if not files:
        return

    out_dir = OUTPUT_DIR / "CSV"
    ensure_dir(out_dir)

    batch, batch_size = [], 0
    batch_num = 1
    skipped = 0

    def flush_csv(batch, batch_num, batch_size):
        out = out_dir / f"merged_csv_{batch_num:04d}.csv"
        print(f"  Batch {batch_num}: {len(batch)} files, {human(batch_size)} → {out.name}")
        header_written = False
        with open(out, "w", encoding="utf-8", errors="replace") as fout:
            for f in batch:
                try:
                    with open(f, "r", encoding="utf-8", errors="replace") as fin:
                        lines = fin.readlines()
                    if not lines:
                        continue
                    if not header_written:
                        fout.writelines(lines)
                        header_written = True
                    else:
                        # Skip header row of subsequent files
                        fout.writelines(lines[1:] if len(lines) > 1 else [])
                except Exception as e:
                    print(f"  [WARN] skipping {f.name}: {e}")

    for f in files:
        size = f.stat().st_size
        if size >= MAX_SIZE_B:
            print(f"  [SKIP] {f.name} alone exceeds 30 MB ({human(size)})")
            skipped += 1
            continue

        if batch and batch_size + size > MAX_SIZE_B:
            flush_csv(batch, batch_num, batch_size)
            batch_num += 1
            batch, batch_size = [], 0

        batch.append(f)
        batch_size += size

    if batch:
        flush_csv(batch, batch_num, batch_size)

    print(f"  Done. {batch_num} merged file(s), {skipped} skipped.")

# ── IMAGES ────────────────────────────────────────────────────────────────────

def process_images():
    print("\n=== IMAGES (JPG/PNG/BMP/TIF → multi-page PDF) ===")
    exts = {".jpg", ".jpeg", ".png", ".bmp", ".tif", ".tiff"}
    files = collect_files(exts)
    print(f"  Found {len(files)} image files")
    if not files:
        return

    from PIL import Image

    out_dir = OUTPUT_DIR / "IMAGES"
    ensure_dir(out_dir)

    # Each image = 1 page
    batch, batch_pages, batch_size = [], 0, 0
    batch_num = 1
    skipped = 0

    def flush_images(batch, batch_num, batch_size):
        out = out_dir / f"merged_images_{batch_num:04d}.pdf"
        print(f"  Batch {batch_num}: {len(batch)} images, {human(batch_size)} → {out.name}")
        images = []
        first_img = None
        for f in batch:
            try:
                img = Image.open(str(f)).convert("RGB")
                if first_img is None:
                    first_img = img
                else:
                    images.append(img)
            except Exception as e:
                print(f"  [WARN] skipping {f.name}: {e}")
        if first_img:
            first_img.save(str(out), save_all=True, append_images=images)

    for f in files:
        size = f.stat().st_size
        if size >= MAX_SIZE_B:
            print(f"  [SKIP] {f.name} alone exceeds 30 MB ({human(size)})")
            skipped += 1
            continue

        if batch and (batch_pages + 1 > MAX_PAGES or batch_size + size > MAX_SIZE_B):
            flush_images(batch, batch_num, batch_size)
            batch_num += 1
            batch, batch_pages, batch_size = [], 0, 0

        batch.append(f)
        batch_pages += 1
        batch_size  += size

    if batch:
        flush_images(batch, batch_num, batch_size)

    print(f"  Done. {batch_num} merged file(s), {skipped} skipped.")

# ── Main ──────────────────────────────────────────────────────────────────────

def check_deps():
    missing = []
    try:
        import fitz
    except ImportError:
        missing.append("PyMuPDF")
    try:
        import docx
    except ImportError:
        missing.append("python-docx")
    try:
        import openpyxl
    except ImportError:
        missing.append("openpyxl")
    try:
        from PIL import Image
    except ImportError:
        missing.append("Pillow")
    return missing

if __name__ == "__main__":
    print("File Merger — Max 1000 pages / 30 MB per output file")
    print(f"Source : {SOURCE_DIR}")
    print(f"Output : {OUTPUT_DIR}")

    missing = check_deps()
    if missing:
        print(f"\n[ERROR] Missing libraries: {', '.join(missing)}")
        print("Install with:")
        print(f"  pip install PyMuPDF python-docx openpyxl Pillow")
        sys.exit(1)

    ensure_dir(OUTPUT_DIR)

    try:
        process_pdfs()
    except Exception:
        print("[ERROR] PDF processing failed:"); traceback.print_exc()

    try:
        process_docx()
    except Exception:
        print("[ERROR] DOCX processing failed:"); traceback.print_exc()

    try:
        process_xlsx()
    except Exception:
        print("[ERROR] XLSX processing failed:"); traceback.print_exc()

    try:
        process_csv()
    except Exception:
        print("[ERROR] CSV processing failed:"); traceback.print_exc()

    try:
        process_images()
    except Exception:
        print("[ERROR] Image processing failed:"); traceback.print_exc()

    print("\n=== All done! ===")
    print(f"Merged files are in: {OUTPUT_DIR}")
