#!/bin/bash
# Launcher Toolkit Dokumen Offline. Saat pertama dibuka, lingkungan Python disiapkan otomatis.
export PATH="/opt/homebrew/bin:/usr/local/bin:/usr/bin:/bin:$PATH"
APP_DIR="$(cd "$(dirname "$0")/../Resources/app" && pwd)"
SUP="$HOME/Library/Application Support/Toolkit Dokumen Offline"
VENV="$SUP/venv"
LOG="$SUP/server.log"
URL="http://127.0.0.1:5057"
mkdir -p "$SUP"

alert() {
  osascript -e "display dialog \"$1\" with title \"Toolkit Dokumen Offline\" buttons {\"OK\"} default button \"OK\" with icon caution" >/dev/null 2>&1
}

# Server sudah berjalan: cukup buka browser.
if curl -s --max-time 2 "$URL/api/status" >/dev/null 2>&1; then
  open "$URL"; exit 0
fi

# Siapkan lingkungan Python (sekali saja, atau jika daftar paket berubah).
if [ ! -x "$VENV/bin/python" ] || ! cmp -s "$APP_DIR/requirements.txt" "$SUP/requirements.installed" 2>/dev/null; then
  PY=""
  for p in /opt/homebrew/opt/python@3.13/bin/python3.13 /usr/local/opt/python@3.13/bin/python3.13; do
    [ -x "$p" ] && PY="$p" && break
  done
  if [ -z "$PY" ]; then
    alert "Python 3.13 belum terpasang. Buka Terminal lalu jalankan: brew install python@3.13 (Homebrew: brew.sh). Setelah itu buka aplikasi ini lagi."
    exit 1
  fi
  osascript -e 'display notification "Menyiapkan aplikasi, mohon tunggu. Hanya sekali." with title "Toolkit Dokumen Offline"' >/dev/null 2>&1
  rm -rf "$VENV"
  "$PY" -m venv "$VENV" >> "$LOG" 2>&1 || { alert "Gagal membuat lingkungan Python. Lihat log di $LOG"; exit 1; }
  "$VENV/bin/pip" install -q -r "$APP_DIR/requirements.txt" >> "$LOG" 2>&1 || { alert "Gagal memasang paket Python. Pastikan internet aktif saat pertama kali dibuka. Log: $LOG"; exit 1; }
  cp "$APP_DIR/requirements.txt" "$SUP/requirements.installed"
fi

# Alat tambahan untuk OCR dan kompres PDF.
FALTA=""
command -v tesseract >/dev/null 2>&1 || FALTA="tesseract tesseract-lang "
command -v gs >/dev/null 2>&1 || FALTA="${FALTA}ghostscript"
if [ -n "$FALTA" ]; then
  alert "Belum terpasang: $FALTA. Jalankan di Terminal: brew install tesseract tesseract-lang ghostscript. Fitur OCR dan kompres PDF membutuhkannya."
fi

cd "$APP_DIR" || exit 1
"$VENV/bin/python" app.py >> "$LOG" 2>&1 < /dev/null &
SRV=$!
for i in $(seq 1 60); do
  sleep 0.5
  curl -s --max-time 1 "$URL/api/status" >/dev/null 2>&1 && break
done
open "$URL"
wait $SRV
