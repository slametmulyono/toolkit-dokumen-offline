"""Fungsi konversi offline: foto -> Word/Excel/PowerPoint, dan kompres PDF/gambar."""
import io
import re
import shutil
import subprocess
from pathlib import Path

import pytesseract
from PIL import Image, ImageOps
from docx import Document
from docx.shared import Pt
from openpyxl import Workbook
from pptx import Presentation
from pptx.util import Emu

BAHASA_OCR = "ind+eng"
EKSTENSI_GAMBAR = {".jpg", ".jpeg", ".png", ".bmp", ".tif", ".tiff", ".webp"}


# ---------- OCR dasar ----------

def buka_gambar(path: Path) -> Image.Image:
    """Buka gambar, perbaiki rotasi EXIF, dan ubah ke RGB."""
    img = Image.open(path)
    img = ImageOps.exif_transpose(img)
    if img.mode not in ("RGB", "L"):
        img = img.convert("RGB")
    return img


def persiapkan_ocr(img: Image.Image) -> Image.Image:
    """Grayscale + kontras otomatis agar OCR lebih akurat untuk foto."""
    g = ImageOps.grayscale(img)
    return ImageOps.autocontrast(g, cutoff=1)


def ocr_teks(img: Image.Image) -> str:
    return pytesseract.image_to_string(persiapkan_ocr(img), lang=BAHASA_OCR, config="--psm 3")


# ---------- Foto -> Word (.docx) ----------

_AKHIR_KALIMAT = re.compile(r"[.!?:;)\]\"”]$")


def teks_ke_paragraf(teks: str) -> list[str]:
    """Gabungkan baris OCR menjadi paragraf.

    Baris kosong, baris yang berakhir tanda baca, atau baris yang jauh lebih pendek
    dari baris terpanjang (judul, akhir paragraf) menandai paragraf baru.
    """
    baris_list = [b.strip() for b in teks.splitlines()]
    panjang_maks = max((len(b) for b in baris_list if b), default=0)
    paragraf, buffer = [], []

    def tutup():
        if buffer:
            paragraf.append(" ".join(buffer))
            buffer.clear()

    for baris in baris_list:
        if not baris:
            tutup()
            continue
        if buffer and _AKHIR_KALIMAT.search(buffer[-1]):
            tutup()
        buffer.append(baris)
        if len(baris) < 0.6 * panjang_maks:
            tutup()
    tutup()
    return paragraf


def foto_ke_docx(sumber: list[Path], tujuan: Path) -> dict:
    doc = Document()
    style = doc.styles["Normal"]
    style.font.name = "Calibri"
    style.font.size = Pt(11)
    for i, path in enumerate(sumber):
        if i > 0:
            doc.add_page_break()
        teks = ocr_teks(buka_gambar(path))
        for p in teks_ke_paragraf(teks):
            doc.add_paragraph(p)
    doc.save(tujuan)
    return {"halaman": len(sumber)}


# ---------- Foto tabel -> Excel (.xlsx) ----------

def _kelompokkan_garis(indeks: list[int], jarak_maks: int = 4) -> list[int]:
    """Gabungkan indeks piksel berurutan menjadi satu posisi garis (nilai tengah)."""
    if not indeks:
        return []
    grup, awal, akhir = [], indeks[0], indeks[0]
    for i in indeks[1:]:
        if i - akhir <= jarak_maks:
            akhir = i
        else:
            grup.append((awal + akhir) // 2)
            awal = akhir = i
    grup.append((awal + akhir) // 2)
    return grup


def deteksi_grid(img: Image.Image) -> tuple[list[int], list[int]]:
    """Cari posisi garis horizontal dan vertikal yang panjang (kisi tabel)."""
    import numpy as np

    g = np.asarray(ImageOps.grayscale(img))
    gelap = g < 150
    h, w = gelap.shape
    # garis horizontal: baris dengan >= 50% piksel gelap, tersebar panjang
    baris_gelap = gelap.sum(axis=1) >= 0.5 * w
    kolom_gelap = gelap.sum(axis=0) >= 0.5 * h
    hy = _kelompokkan_garis(list(np.where(baris_gelap)[0]))
    vx = _kelompokkan_garis(list(np.where(kolom_gelap)[0]))
    return hy, vx


def _ocr_sel(img: Image.Image, mode_psm: int = 7) -> str:
    """OCR satu sel: perbesar agar huruf terbaca, lalu ambil teks sebaris."""
    g = ImageOps.autocontrast(ImageOps.grayscale(img), cutoff=1)
    g = g.resize((max(1, g.width * 3), max(1, g.height * 3)), resample=3)
    g = ImageOps.expand(g, border=30, fill=255)  # margin putih agar Tesseract tidak salah batas
    teks = pytesseract.image_to_string(g, lang=BAHASA_OCR, config=f"--psm {mode_psm}")
    return " ".join(teks.split())


def foto_ke_xlsx(sumber: Path, tujuan: Path) -> dict:
    """Tabel bergaris: deteksi kisi, OCR tiap sel. Jika tidak ada kisi, pecah teks per kolom."""
    img = buka_gambar(sumber)
    hy, vx = deteksi_grid(img)
    wb = Workbook()
    wb.remove(wb.active)
    jumlah = 0

    if len(hy) >= 2 and len(vx) >= 2:
        ws = wb.create_sheet("Tabel 1")
        pad = 4
        for j in range(len(hy) - 1):
            baris = []
            for i in range(len(vx) - 1):
                kotak = (vx[i] + pad, hy[j] + pad, vx[i + 1] - pad, hy[j + 1] - pad)
                kotak = (max(0, kotak[0]), max(0, kotak[1]), min(img.width, kotak[2]), min(img.height, kotak[3]))
                if kotak[2] <= kotak[0] or kotak[3] <= kotak[1]:
                    baris.append("")
                    continue
                baris.append(_ocr_sel(img.crop(kotak)))
            ws.append(baris)
        jumlah = 1
    else:
        ws = wb.create_sheet("Teks")
        teks = ocr_teks(img)
        for baris in teks.splitlines():
            if baris.strip():
                ws.append(re.split(r"\s{2,}|\t", baris.strip()))
        if ws.max_row == 1 and ws["A1"].value is None:
            ws.append(["(tidak ada teks terdeteksi)"])
    wb.save(tujuan)
    return {"tabel": jumlah}


# ---------- Foto/gambar slide -> PowerPoint (.pptx) ----------

def foto_ke_pptx(sumber: list[Path], tujuan: Path, dengan_catatan_ocr: bool = True) -> dict:
    prs = Presentation()
    prs.slide_width = Emu(12192000)   # 16:9 (13.333 x 7.5 inci)
    prs.slide_height = Emu(6858000)
    lebar, tinggi = prs.slide_width, prs.slide_height
    kosong = prs.slide_layouts[6]

    for path in sumber:
        img = buka_gambar(path)
        slide = prs.slides.add_slide(kosong)
        rasio = min(lebar / img.width, tinggi / img.height)
        w, h = int(img.width * rasio), int(img.height * rasio)
        x, y = int((lebar - w) / 2), int((tinggi - h) / 2)
        buf = io.BytesIO()
        img.save(buf, format="PNG")
        buf.seek(0)
        slide.shapes.add_picture(buf, Emu(x), Emu(y), Emu(w), Emu(h))
        if dengan_catatan_ocr:
            teks = ocr_teks(img).strip()
            if teks:
                slide.notes_slide.notes_text_frame.text = teks
    prs.save(tujuan)
    return {"slide": len(sumber)}


# ---------- Kompres gambar ----------

PRESET_GAMBAR = {
    # (sisi terpanjang maksimum px, kualitas JPEG)
    "seimbang": (2000, 80),
    "kualitas": (3000, 90),
    "kecil": (1200, 68),
}


def _simpan_ke_bytes(img: Image.Image, fmt: str, kualitas: int | None) -> bytes:
    buf = io.BytesIO()
    if fmt == "JPEG":
        img.save(buf, format="JPEG", quality=kualitas, optimize=True, progressive=True)
    elif fmt == "WEBP":
        img.save(buf, format="WEBP", quality=kualitas, method=6)
    else:
        img.save(buf, format="PNG", optimize=True)
    return buf.getvalue()


def _cari_ukuran_target(img: Image.Image, fmt: str, target: int) -> tuple[bytes | None, int | None]:
    """Cari kualitas terbesar yang hasilnya <= target byte. Kecilkan ukuran jika perlu."""
    skala = 1.0
    while True:
        cur = img if skala == 1.0 else img.resize(
            (max(1, int(img.width * skala)), max(1, int(img.height * skala))), resample=Image.LANCZOS)
        if fmt == "PNG":
            data = _simpan_ke_bytes(cur, "PNG", None)
            if len(data) <= target:
                return data, None
        else:
            lo, hi, terbaik = 5, 95, None
            while lo <= hi:  # pencarian biner kualitas
                mid = (lo + hi) // 2
                data = _simpan_ke_bytes(cur, fmt, mid)
                if len(data) <= target:
                    terbaik, lo = (data, mid), mid + 1
                else:
                    hi = mid - 1
            if terbaik:
                return terbaik[0], terbaik[1]
        skala *= 0.85
        if min(cur.width, cur.height) < 64:
            return None, None  # tidak tercapai


def kompres_gambar(sumber: Path, tujuan: Path, preset: str = "seimbang", target_kb: int | None = None) -> dict:
    """Kompres gambar. Jika target_kb diisi, hasil dibuat sedekat mungkin di bawah ukuran itu."""
    img = buka_gambar(sumber)
    ekst = sumber.suffix.lower()
    awal = sumber.stat().st_size
    info = {"ukuran_awal": awal}

    if target_kb:
        target = int(target_kb) * 1024
        # PNG tidak bisa diatur kualitasnya; untuk target ukuran, simpan sebagai JPEG.
        fmt = "WEBP" if ekst == ".webp" else "JPEG"
        if img.mode != "RGB":
            img = img.convert("RGB")
        data, q = _cari_ukuran_target(img, fmt, target)
        if data is None:
            info.update({"tercapai": False, "catatan": "Target terlalu kecil untuk gambar ini."})
            data = _simpan_ke_bytes(img.resize((200, int(200 * img.height / img.width))), fmt, 40)
        else:
            info["tercapai"] = True
        if fmt == "JPEG" and ekst == ".png":
            tujuan = tujuan.with_suffix(".jpg")
            info["catatan"] = info.get("catatan", "PNG disimpan sebagai JPG agar bisa diatur ke target ukuran.")
        tujuan.write_bytes(data)
        info.update({"ukuran_akhir": len(data), "kualitas": q, "file": tujuan.name})
        return info

    max_sisi, kualitas = PRESET_GAMBAR.get(preset, PRESET_GAMBAR["seimbang"])
    img.thumbnail((max_sisi, max_sisi))
    if ekst == ".png":
        img.save(tujuan, format="PNG", optimize=True)
    elif ekst == ".webp":
        img.save(tujuan, format="WEBP", quality=kualitas, method=6)
    else:
        if img.mode != "RGB":
            img = img.convert("RGB")
        img.save(tujuan, format="JPEG", quality=kualitas, optimize=True, progressive=True)
    info.update({"ukuran_akhir": tujuan.stat().st_size, "tercapai": True, "file": tujuan.name})
    return info


# ---------- Kompres PDF (Ghostscript) ----------

PRESET_PDF = {
    "seimbang": "/ebook",    # ~150 dpi, tampilan tetap bagus
    "kualitas": "/printer",  # ~300 dpi
    "kecil": "/screen",      # ~72 dpi, paling kecil
}


def kompres_pdf(sumber: Path, tujuan: Path, preset: str = "seimbang") -> dict:
    gs = shutil.which("gs") or "/opt/homebrew/bin/gs"
    setelan = PRESET_PDF.get(preset, PRESET_PDF["seimbang"])
    cmd = [
        gs, "-sDEVICE=pdfwrite", "-dCompatibilityLevel=1.6", f"-dPDFSETTINGS={setelan}",
        "-dNOPAUSE", "-dQUIET", "-dBATCH", f"-sOutputFile={tujuan}", str(sumber),
    ]
    subprocess.run(cmd, check=True, capture_output=True)
    awal = sumber.stat().st_size
    akhir = tujuan.stat().st_size
    if akhir >= awal:
        # Jika hasil justru lebih besar, pakai file asli.
        shutil.copyfile(sumber, tujuan)
        akhir = awal
    return {"ukuran_awal": awal, "ukuran_akhir": akhir}


# ---------- PDF -> Word (.docx) dan PDF -> Excel (.xlsx) ----------

def _render_halaman(page) -> Image.Image:
    """Render halaman PDF ke gambar (untuk halaman hasil scan)."""
    return page.to_image(resolution=250).original.convert("RGB")


def pdf_ke_docx(sumber: Path, tujuan: Path) -> dict:
    """Teks PDF menjadi paragraf Word; tabel dikenali dan dibuat sebagai tabel Word.
    Halaman tanpa teks (hasil scan) dibaca dengan OCR."""
    import pdfplumber

    doc = Document()
    doc.styles["Normal"].font.name = "Calibri"
    doc.styles["Normal"].font.size = Pt(11)
    halaman_ocr = 0
    with pdfplumber.open(str(sumber)) as pdf:
        for i, page in enumerate(pdf.pages):
            if i > 0:
                doc.add_page_break()
            tabel = page.extract_tables() or []
            # Teks di dalam area tabel tidak diulang sebagai paragraf.
            luas_halaman = page.width * page.height
            # Abaikan kotak yang hampir seluas halaman (deteksi keliru); hanya tabel kecil yang dikecualikan.
            kotak = [t.bbox for t in page.find_tables()
                     if (t.bbox[2] - t.bbox[0]) * (t.bbox[3] - t.bbox[1]) < 0.6 * luas_halaman]

            def di_luar_tabel(o, kotak=kotak):
                cx, cy = (o["x0"] + o["x1"]) / 2, (o["top"] + o["bottom"]) / 2
                return not any(x0 <= cx <= x1 and y0 <= cy <= y1 for x0, y0, x1, y1 in kotak)

            teks = (page.filter(di_luar_tabel) if kotak else page).extract_text() or ""
            if not teks.strip() and not tabel:
                halaman_ocr += 1
                teks = ocr_teks(_render_halaman(page))
                tabel = []
            for p in teks_ke_paragraf(teks):
                doc.add_paragraph(p)
            for t in tabel:
                baris = [[("" if c is None else " ".join(str(c).split())) for c in r] for r in t if r]
                if not baris:
                    continue
                kolom = max(len(r) for r in baris)
                wtbl = doc.add_table(rows=0, cols=kolom)
                wtbl.style = "Table Grid"
                for r in baris:
                    cells = wtbl.add_row().cells
                    for k in range(kolom):
                        cells[k].text = r[k] if k < len(r) else ""
                doc.add_paragraph("")
    doc.save(tujuan)
    return {"halaman_ocr": halaman_ocr}


def pdf_ke_xlsx(sumber: Path, tujuan: Path) -> dict:
    """Tabel PDF menjadi sheet Excel (satu sheet per tabel). Halaman tanpa tabel
    dipecah per kolom dari teksnya; halaman scan dibaca dengan OCR."""
    import pdfplumber

    wb = Workbook()
    wb.remove(wb.active)
    jumlah_tabel = 0
    halaman_ocr = 0
    with pdfplumber.open(str(sumber)) as pdf:
        for i, page in enumerate(pdf.pages, start=1):
            tabel = page.extract_tables() or []
            for t in tabel:
                baris = [[("" if c is None else " ".join(str(c).split())) for c in r] for r in t if r]
                if not baris:
                    continue
                jumlah_tabel += 1
                ws = wb.create_sheet(f"Hal{i}_T{jumlah_tabel}"[:31])
                for r in baris:
                    ws.append(r)
            if not tabel:
                teks = page.extract_text() or ""
                if not teks.strip():
                    halaman_ocr += 1
                    teks = ocr_teks(_render_halaman(page))
                if teks.strip():
                    ws = wb.create_sheet(f"Teks_Hal{i}"[:31])
                    for baris in teks.splitlines():
                        if baris.strip():
                            ws.append(re.split(r"\s{2,}|\t", baris.strip()))
    if not wb.sheetnames:
        wb.create_sheet("Kosong").append(["(tidak ada teks atau tabel terdeteksi)"])
    wb.save(tujuan)
    return {"tabel": jumlah_tabel, "halaman_ocr": halaman_ocr}
