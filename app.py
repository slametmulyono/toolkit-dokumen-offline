"""Toolkit dokumen offline (gaya pdf24): server lokal di 127.0.0.1, dibuka di browser."""
import io
import tempfile
from pathlib import Path

from flask import Flask, jsonify, request, send_file, send_from_directory

import converters as c

BASE = Path(__file__).parent
app = Flask(__name__, static_folder=str(BASE / "static"))
app.config["MAX_CONTENT_LENGTH"] = None  # tanpa batas ukuran/jumlah halaman file
PORT = 5057


def _simpan_upload(folder: Path, files) -> list[Path]:
    hasil = []
    for i, f in enumerate(files):
        nama = f"{i:03d}_{Path(f.filename or 'file').name}"
        p = folder / nama
        f.save(p)
        hasil.append(p)
    return hasil


def _kirim(path: Path, nama_unduh: str, mimetype: str | None = None, extra: dict | None = None):
    data = io.BytesIO(path.read_bytes())
    resp = send_file(data, as_attachment=True, download_name=nama_unduh, mimetype=mimetype)
    for k, v in (extra or {}).items():
        resp.headers[k] = str(v)
    resp.headers["Access-Control-Expose-Headers"] = "X-Ukuran-Awal, X-Ukuran-Akhir"
    return resp


def _galat(e: Exception):
    return jsonify({"galat": str(e)}), 400


@app.route("/")
def index():
    return send_from_directory(app.static_folder, "index.html")


@app.route("/api/foto-docx", methods=["POST"])
def foto_docx():
    files = request.files.getlist("berkas")
    if not files:
        return _galat(ValueError("Pilih minimal satu gambar."))
    try:
        with tempfile.TemporaryDirectory() as tmp:
            src = _simpan_upload(Path(tmp), files)
            out = Path(tmp) / "hasil.docx"
            info = c.foto_ke_docx(src, out)
            return _kirim(out, "hasil_ocr.docx", extra={"X-Info": info})
    except Exception as e:  # noqa: BLE001
        return _galat(e)


@app.route("/api/foto-xlsx", methods=["POST"])
def foto_xlsx():
    files = request.files.getlist("berkas")
    if not files:
        return _galat(ValueError("Pilih minimal satu gambar."))
    try:
        with tempfile.TemporaryDirectory() as tmp:
            src = _simpan_upload(Path(tmp), files[:1])[0]
            out = Path(tmp) / "hasil.xlsx"
            info = c.foto_ke_xlsx(src, out)
            return _kirim(out, "hasil_tabel.xlsx", extra={"X-Info": info})
    except Exception as e:  # noqa: BLE001
        return _galat(e)


@app.route("/api/foto-pptx", methods=["POST"])
def foto_pptx():
    files = request.files.getlist("berkas")
    if not files:
        return _galat(ValueError("Pilih minimal satu gambar."))
    catatan = request.form.get("catatan_ocr", "1") == "1"
    try:
        with tempfile.TemporaryDirectory() as tmp:
            src = _simpan_upload(Path(tmp), files)
            out = Path(tmp) / "hasil.pptx"
            info = c.foto_ke_pptx(src, out, dengan_catatan_ocr=catatan)
            return _kirim(out, "hasil_slide.pptx", extra={"X-Info": info})
    except Exception as e:  # noqa: BLE001
        return _galat(e)


@app.route("/api/kompres-pdf", methods=["POST"])
def kompres_pdf():
    files = request.files.getlist("berkas")
    preset = request.form.get("preset", "seimbang")
    if not files:
        return _galat(ValueError("Pilih file PDF."))
    try:
        with tempfile.TemporaryDirectory() as tmp:
            src = _simpan_upload(Path(tmp), files[:1])[0]
            out = Path(tmp) / "kompres.pdf"
            info = c.kompres_pdf(src, out, preset)
            nama = Path(files[0].filename or "file.pdf").stem + "_kompres.pdf"
            return _kirim(out, nama, "application/pdf",
                          {"X-Ukuran-Awal": info["ukuran_awal"], "X-Ukuran-Akhir": info["ukuran_akhir"]})
    except Exception as e:  # noqa: BLE001
        return _galat(e)


@app.route("/api/kompres-gambar", methods=["POST"])
def kompres_gambar():
    files = request.files.getlist("berkas")
    preset = request.form.get("preset", "seimbang")
    target_raw = (request.form.get("target_kb") or "").strip()
    if not files:
        return _galat(ValueError("Pilih file gambar."))
    try:
        try:
            target_kb = int(target_raw) if target_raw else None
        except ValueError:
            raise ValueError("Target ukuran harus berupa angka dalam KB.") from None
        if target_kb is not None and target_kb < 1:
            raise ValueError("Target ukuran harus minimal 1 KB.")
        with tempfile.TemporaryDirectory() as tmp:
            src = _simpan_upload(Path(tmp), files[:1])[0]
            ekst = src.suffix.lower()
            out = Path(tmp) / f"kompres{ekst}"
            info = c.kompres_gambar(src, out, preset, target_kb)
            out = out.with_name(info["file"])
            nama = Path(files[0].filename or "gambar").stem + "_kompres" + out.suffix
            extra = {"X-Ukuran-Awal": info["ukuran_awal"], "X-Ukuran-Akhir": info["ukuran_akhir"],
                     "X-Tercapai": "1" if info.get("tercapai") else "0",
                     "X-Catatan": info.get("catatan", "")}
            return _kirim(out, nama, None, extra)
    except Exception as e:  # noqa: BLE001
        return _galat(e)


@app.route("/api/pdf-docx", methods=["POST"])
def pdf_docx():
    files = request.files.getlist("berkas")
    if not files:
        return _galat(ValueError("Pilih file PDF."))
    try:
        with tempfile.TemporaryDirectory() as tmp:
            src = _simpan_upload(Path(tmp), files[:1])[0]
            out = Path(tmp) / "hasil.docx"
            info = c.pdf_ke_docx(src, out)
            nama = Path(files[0].filename or "dokumen").stem + ".docx"
            return _kirim(out, nama, extra={"X-Info-OCR": info["halaman_ocr"]})
    except Exception as e:  # noqa: BLE001
        return _galat(e)


@app.route("/api/pdf-xlsx", methods=["POST"])
def pdf_xlsx():
    files = request.files.getlist("berkas")
    if not files:
        return _galat(ValueError("Pilih file PDF."))
    try:
        with tempfile.TemporaryDirectory() as tmp:
            src = _simpan_upload(Path(tmp), files[:1])[0]
            out = Path(tmp) / "hasil.xlsx"
            info = c.pdf_ke_xlsx(src, out)
            nama = Path(files[0].filename or "dokumen").stem + ".xlsx"
            return _kirim(out, nama, extra={"X-Info-Tabel": info["tabel"], "X-Info-OCR": info["halaman_ocr"]})
    except Exception as e:  # noqa: BLE001
        return _galat(e)


@app.route("/api/ke-markdown", methods=["POST"])
def ke_markdown():
    import md_converter as md
    import zipfile

    files = request.files.getlist("berkas")
    if not files:
        return _galat(ValueError("Pilih minimal satu file (PDF, Word, Excel, PowerPoint)."))
    try:
        with tempfile.TemporaryDirectory() as tmp:
            src = []
            for i, f in enumerate(files):
                folder = Path(tmp) / f"in{i}"
                folder.mkdir()
                p = folder / Path(f.filename or "file").name  # pertahankan nama asli
                f.save(p)
                src.append(p)
            out_dir = Path(tmp) / "hasil"
            hasil_md = []
            for s in src:
                if s.suffix.lower() not in md.DIDUKUNG:
                    raise ValueError(f"Format {s.suffix} tidak didukung: {s.name}")
                hasil_md.append(md.konversi(s, out_dir))
            if len(hasil_md) == 1 and not any(out_dir.glob("*_gambar")):
                return _kirim(hasil_md[0], hasil_md[0].name, "text/markdown")
            zip_path = Path(tmp) / "markdown.zip"
            with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED) as z:
                for p in sorted(out_dir.rglob("*")):
                    if p.is_file():
                        z.write(p, p.relative_to(out_dir).as_posix())
            return _kirim(zip_path, "hasil_markdown.zip", "application/zip")
    except Exception as e:  # noqa: BLE001
        return _galat(e)


@app.route("/api/status")
def status():
    import shutil
    return jsonify({
        "tesseract": shutil.which("tesseract") is not None,
        "ghostscript": (shutil.which("gs") or Path("/opt/homebrew/bin/gs").exists()),
    })


if __name__ == "__main__":
    app.run(host="127.0.0.1", port=PORT, debug=False)
