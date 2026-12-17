# Buku asesmen CPMK KIPP

Buku lokal berbasis silabus, rubrik operasional dan workbook empat sheet terbaru.

1. Jalankan Python dengan paket `openpyxl` dan `reportlab`, serta Poppler `pdftoppm` pada PATH: `python scripts/build_data.py` dari folder ini.
2. Jalankan `quarto render --to html` untuk buku HTML.
3. Jalankan `quarto render --to pdf --no-clean` untuk buku PDF; konfigurasi menggunakan XeLaTeX. `--no-clean` mempertahankan hasil HTML.
4. Jalankan `python scripts/verify_book.py` setelah render untuk memeriksa struktur, data dan tautan lokal.

`data/manifest.json` menyimpan versi sumber dan hasil rekonsiliasi. `data/snapshot.json` menyimpan nilai, alasan, URL dan hash. `data/formulas.json` menyimpan formula sumber. Workbook sumber dibaca tanpa ditulis ulang. Bila input berubah, ulangi pembentukan data sebelum render.

Output: `docs/index.html` dan `docs/asesmen-cpmk-kipp-2026.pdf`, mengikuti `output-dir` pada `_quarto.yml`. Proses ini tidak mengunggah nilai. Halaman usulan serta halaman contoh lama dipertahankan sebagai arsip sumber dan tidak dimasukkan ke navigasi buku.
