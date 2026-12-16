TOOLKIT DOKUMEN OFFLINE - CARA PASANG

1. Seret "Toolkit Dokumen Offline" ke folder Applications (pintasan Applications ada di jendela ini).
2. Buka aplikasi dari Launchpad atau folder Applications.
   - Jika macOS memblokir karena aplikasi dari luar App Store: klik kanan aplikasi, pilih Open, lalu klik Open lagi.
3. Saat pertama dibuka, aplikasi menyiapkan Python dan paketnya. Butuh internet dan sekitar beberapa menit. Setelah itu bisa dipakai offline.

Prasyarat (sekali saja, lewat Terminal, butuh Homebrew dari https://brew.sh):

    brew install python@3.13 tesseract tesseract-lang ghostscript

- tesseract + tesseract-lang: OCR foto ke Word, Excel, PowerPoint.
- ghostscript: kompres PDF.
- python@3.13: menjalankan aplikasi.

Menghentikan aplikasi: tutup jendela browser, lalu di Terminal jalankan:
    lsof -ti TCP:5057 | xargs kill

Log kesalahan: ~/Library/Application Support/Toolkit Dokumen Offline/server.log
