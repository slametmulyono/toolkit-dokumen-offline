"""Konversi PDF, Word, Excel, PowerPoint ke Markdown. Semua diproses lokal (offline)."""
import io, os, re, shutil, subprocess, sys, zipfile
from pathlib import Path
from urllib.parse import quote

DIDUKUNG = {".pdf", ".docx", ".doc", ".xlsx", ".xls", ".pptx"}


class Gambar:
    """Menyimpan gambar ke folder <nama>_gambar dan memberi tautan Markdown."""
    def __init__(self, folder: Path):
        self.folder, self.n = folder, 0

    def simpan(self, data: bytes, ext: str) -> str:
        self.folder.mkdir(parents=True, exist_ok=True)
        self.n += 1
        nama = f"gambar_{self.n:03d}.{ext.lower().lstrip('.') or 'png'}"
        (self.folder / nama).write_bytes(data)
        return f"{quote(self.folder.name)}/{nama}"

    def md(self, data: bytes, ext: str) -> str:
        return f"![gambar {self.n + 1}]({self.simpan(data, ext)})"


def sel(v) -> str:
    return "" if v is None else str(v).replace("|", "\\|").replace("\n", "<br>").strip()


def tabel_md(baris) -> str:
    baris = [[sel(c) for c in r] for r in baris]
    baris = [r for r in baris if any(r)]
    if not baris:
        return ""
    lebar = max(len(r) for r in baris)
    baris = [r + [""] * (lebar - len(r)) for r in baris]
    pakai = [i for i in range(lebar) if any(r[i] for r in baris)]
    baris = [[r[i] for i in pakai] for r in baris]
    garis = ["| " + " | ".join(r) + " |" for r in baris]
    garis.insert(1, "|" + " --- |" * len(pakai))
    return "\n".join(garis)


# ---------- PDF ----------
def ocr(halaman) -> str:
    import pytesseract
    exe = shutil.which("tesseract") or next(
        (p for p in ("/opt/homebrew/bin/tesseract", "/usr/local/bin/tesseract") if os.path.exists(p)), None)
    if not exe:
        raise RuntimeError("Tesseract belum terpasang (diperlukan untuk PDF hasil scan).")
    pytesseract.pytesseract.tesseract_cmd = exe
    img = halaman.to_image(resolution=300).original
    return pytesseract.image_to_string(img, lang="ind+eng").strip()


def dari_pdf(path: Path, gbr: Gambar) -> str:
    import pdfplumber
    from collections import Counter
    hasil = []
    with pdfplumber.open(path) as pdf:
        ukuran = Counter()
        for h in pdf.pages:
            ukuran.update(round(c["size"]) for c in h.chars if c["text"].strip())
        badan = ukuran.most_common(1)[0][0] if ukuran else 11

        for no, h in enumerate(pdf.pages, 1):
            luas = h.width * h.height
            besar = any((i["x1"] - i["x0"]) * (i["bottom"] - i["top"]) > 0.7 * luas for i in h.images)
            jml = len((h.extract_text() or "").strip())
            if jml < 20 or (besar and jml < 100):
                teks = ocr(h)
                if teks:
                    hasil.append(teks)
                    continue

            tabel = h.find_tables()
            kotak = [t.bbox for t in tabel]

            def luar_tabel(o):
                if o.get("object_type") != "char":
                    return True
                x, y = (o["x0"] + o["x1"]) / 2, (o["top"] + o["bottom"]) / 2
                return not any(a <= x <= c and b <= y <= d for a, b, c, d in kotak)

            item = [(t.bbox[1], "blok", tabel_md(t.extract())) for t in tabel]
            for im in h.images:
                bb = (max(im["x0"], 0), max(im["top"], 0), min(im["x1"], h.width), min(im["bottom"], h.height))
                if bb[2] - bb[0] < 30 or bb[3] - bb[1] < 30:
                    continue  # ikon/garis kecil
                buf = io.BytesIO()
                h.crop(bb).to_image(resolution=150).original.save(buf, "PNG")
                item.append((bb[1], "blok", gbr.md(buf.getvalue(), "png")))
            for ln in h.filter(luar_tabel).extract_text_lines(return_chars=True):
                uk = round(max(c["size"] for c in ln["chars"]))
                item.append((ln["top"], "teks", (ln["text"].strip(), uk, ln["bottom"])))

            paragraf, akhir, uk_akhir = [], None, None

            def tutup():
                if paragraf:
                    hasil.append(" ".join(paragraf))
                    paragraf.clear()

            for top, jenis, isi in sorted(item, key=lambda x: x[0]):
                if jenis == "blok":
                    tutup()
                    hasil.append(isi)
                    continue
                teks, uk, bawah = isi
                if not teks:
                    continue
                butir = re.match(r"^[•●▪◦‣\uf0b7]\s*", teks)
                if uk >= badan + 2 and len(teks) < 120:
                    tutup()
                    level = "#" if uk >= badan * 1.6 else "##"
                    hasil.append(f"{level} {teks}")
                elif butir or re.match(r"^(\d+[.)]|[-*])\s", teks):
                    tutup()
                    paragraf.append("- " + teks[butir.end():] if butir else teks)
                else:
                    if akhir is not None and (top - akhir > uk * 0.8 or uk != uk_akhir):
                        tutup()
                    paragraf.append(teks)
                akhir, uk_akhir = bawah, uk
            tutup()
    return "\n\n".join(x for x in hasil if x)


# ---------- Word ----------
def html_md(html: str) -> str:
    from markdownify import markdownify
    return markdownify(html, heading_style="ATX", bullets="-", table_infer_header=True)


def dari_docx(path: Path, gbr: Gambar) -> str:
    import mammoth

    def gambar(image):
        with image.open() as f:
            ext = image.content_type.split("/")[-1].replace("x-", "").replace("jpeg", "jpg")
            return {"src": gbr.simpan(f.read(), ext)}

    with open(path, "rb") as f:
        return html_md(mammoth.convert_to_html(f, convert_image=mammoth.images.img_element(gambar)).value)


def dari_doc(path: Path, gbr: Gambar) -> str:
    if zipfile.is_zipfile(path):  # sebenarnya .docx yang salah ekstensi
        return dari_docx(path, gbr)
    if sys.platform != "darwin":
        raise RuntimeError("File .doc hanya bisa dibaca di macOS (memakai textutil).")
    from bs4 import BeautifulSoup
    r = subprocess.run(["/usr/bin/textutil", "-convert", "html", "-stdout", str(path.resolve())],
                       capture_output=True, check=True)
    sup = BeautifulSoup(r.stdout, "html.parser")
    for t in sup(["style", "title", "meta", "img"]):
        t.decompose()
    return html_md(str(sup.body or sup))


# ---------- Excel ----------
def angka(v):
    return int(v) if isinstance(v, float) and v.is_integer() else v


def dari_xlsx(path: Path, gbr: Gambar) -> str:
    from openpyxl import load_workbook
    wb = load_workbook(path, data_only=True)
    hasil = []
    for ws in wb.worksheets:
        hasil.append(f"## {ws.title}")
        hasil.append(tabel_md([[angka(c) for c in r] for r in ws.iter_rows(values_only=True)]))
        for im in getattr(ws, "_images", []):
            hasil.append(gbr.md(im._data(), getattr(im, "format", "png")))
    return "\n\n".join(x for x in hasil if x)


def dari_xls(path: Path, gbr: Gambar) -> str:
    if zipfile.is_zipfile(path):
        return dari_xlsx(path, gbr)
    import xlrd
    wb = xlrd.open_workbook(path)

    def nilai(c):
        if c.ctype == xlrd.XL_CELL_DATE:
            return xlrd.xldate_as_datetime(c.value, wb.datemode)
        if c.ctype == xlrd.XL_CELL_BOOLEAN:
            return bool(c.value)
        if c.ctype == xlrd.XL_CELL_ERROR:
            return "#ERROR"
        return angka(c.value)

    hasil = []
    for ws in wb.sheets():
        hasil.append(f"## {ws.name}")
        hasil.append(tabel_md([[nilai(c) for c in ws.row(i)] for i in range(ws.nrows)]))
    return "\n\n".join(x for x in hasil if x)


# ---------- PowerPoint ----------
def dari_pptx(path: Path, gbr: Gambar) -> str:
    from pptx import Presentation
    from pptx.enum.shapes import MSO_SHAPE_TYPE
    hasil = []

    def urut(shapes):
        return sorted(shapes, key=lambda s: (s.top or 0, s.left or 0))

    def proses(sh):
        if sh.shape_type == MSO_SHAPE_TYPE.GROUP:
            for s in urut(sh.shapes):
                proses(s)
        elif getattr(sh, "has_table", False) and sh.has_table:
            hasil.append(tabel_md([[c.text for c in r.cells] for r in sh.table.rows]))
        elif sh.has_text_frame:
            baris = ["  " * p.level + "- " + p.text.replace("\v", " ").strip()
                     for p in sh.text_frame.paragraphs if p.text.strip()]
            hasil.append("\n".join(baris))
        else:
            try:
                im = sh.image
            except (AttributeError, ValueError):
                return
            hasil.append(gbr.md(im.blob, im.ext))

    for no, slide in enumerate(Presentation(path).slides, 1):
        judul = slide.shapes.title
        teks = " ".join(judul.text.split()) if judul is not None else ""
        hasil.append(f"## Slide {no}" + (f": {teks}" if teks else ""))
        for sh in urut(slide.shapes):
            if judul is None or sh.shape_id != judul.shape_id:
                proses(sh)
        if slide.has_notes_slide and slide.notes_slide.notes_text_frame is not None:
            catatan = slide.notes_slide.notes_text_frame.text.strip()
            if catatan:
                hasil.append("> **Catatan:** " + catatan.replace("\n", "\n> "))
    return "\n\n".join(x for x in hasil if x)


PEMBACA = {".pdf": dari_pdf, ".docx": dari_docx, ".doc": dari_doc,
           ".xlsx": dari_xlsx, ".xls": dari_xls, ".pptx": dari_pptx}


def konversi(sumber, folder_hasil) -> Path:
    sumber, folder_hasil = Path(sumber), Path(folder_hasil)
    ext = sumber.suffix.lower()
    if ext not in PEMBACA:
        saran = " Simpan dulu sebagai .pptx." if ext == ".ppt" else ""
        raise ValueError(f"Format {ext} tidak didukung.{saran}")
    folder_hasil.mkdir(parents=True, exist_ok=True)
    nama, i = sumber.stem, 2
    while (folder_hasil / f"{nama}.md").exists() or (folder_hasil / f"{nama}_gambar").exists():
        nama, i = f"{sumber.stem}_{i}", i + 1
    teks = PEMBACA[ext](sumber, Gambar(folder_hasil / f"{nama}_gambar"))
    tujuan = folder_hasil / f"{nama}.md"
    tujuan.write_text(teks.strip() + "\n", encoding="utf-8")
    return tujuan
