#!/bin/sh
# Gabungkan src/*.gs menjadi pasang/Kode.gs dan salin file HTML (jalankan dari folder repo)
set -e
{ echo "/**"; echo " * KODE LENGKAP APLIKASI IURAN – gabungan semua file src/*.gs"; echo " * Salin SELURUH isi file ini ke file Kode.gs / Code.gs di Apps Script."; echo " * (Dibuat otomatis dari folder src/ oleh pasang/buat.sh, jangan diedit di sini.)"; echo " */"
  for f in $(ls src/*.gs | sort); do echo; echo "/* ======================= $(basename "$f") ======================= */"; cat "$f"; done; } > pasang/Kode.gs
cp src/Lapor.html src/Dashboard.html src/appsscript.json pasang/
node pasang/buat-web.js
