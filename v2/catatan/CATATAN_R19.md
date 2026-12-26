# PE Checker v2 r19 (dari r18): kunci Step

## Fitur
Setiap Step scan (Operator ID atau Barcode produk) punya opsi **"Kunci Step ini (ingat scan pertama sampai Stop)"** di Edit Program > Step.

Untuk Step terkunci:
- Scan pertama yang LOLOS diingat di memori. Siklus berikutnya Step itu terisi sendiri dari scan yang diingat lewat jalur scan yang sama (validasi, tabel, CSV, .dat identik). Nama operator tampil terus dan tidak perlu scan barcode operator lagi.
- **Stop** melepas semua kunci. **Tutup program** juga (kunci tidak disimpan ke file). Start sesudah Stop: Step terkunci kosong lagi dan minta scan.
- Pesan di bawah tabel menampilkan "Terkunci - Scan operator: NAMA (tekan Stop untuk mengganti)".
- Mengganti operator saat shift berganti: tekan Stop lalu Start, scan operator baru.
- Scan yang diingat tidak lolos lagi (mis. operator dihapus dari file operator): kunci dilepas, baris operator NG, Step minta scan manual.
- Langsung NG: scan produk berikutnya langsung masuk Step produk; Step terkunci dilewati.
- Edit Program disimpan: semua kunci dilepas (urutan Step bisa berubah).
- **Syarat:** minimal satu Step scan TANPA kunci harus ada (mis. barcode produk). Bila semua Step scan terkunci, kunci tidak berlaku (kalau berlaku, siklus berputar sendiri dan menyimpan baris tanpa henti). Editor menampilkan peringatan merah.
- Step Instrumen tidak bisa dikunci.

## Config
Kunci baru `"lock": true` pada Step; hanya ditulis bila aktif, jadi config lama tidak berubah dan config r19 tanpa kunci identik dengan r18. Contoh: `config_contoh/config_kunci_operator_r19.json`.

## Kode yang berubah
`step_model.py` (normalize `lock`), `ui_editor.py` (checkbox, ekspor, ringkasan "Terkunci"), `ui_main.py` (`_locks`, `_process_code` dipisah dari `process_scan`, helper `_lock_*`, hook di `_schedule_auto`, `_end_ng_cycle`, Start/Stop/Edit Program). Modul lain tidak berubah.

## Bukti (Wine, Python 3.12, PySide6 6.7.3, mode simulasi)
- `test_r19/r19_test.py` + `r19_ui.py`: 31 PASS, 0 FAIL (alur dasar, Stop/Start, tanpa kunci = perilaku lama, operator dihapus, semua scan terkunci, Langsung NG, editor, ekspor/muat).
- Suite lama r11-r18 dijalankan ulang dengan kode r19: jumlah PASS tiap bagian sama dengan hasil r18, 0 FAIL (`TEST_RESULTS_r19_suite.txt`).
- exe dibangun dengan perintah di BUILD_EXE.md, `--selftest` lulus (SELFTEST OK).
- Screenshot di `screens_r19/`.

## Batas jujur
Belum diuji di Windows asli atau dengan perangkat nyata. Kunci hanya diuji dengan simulator; jalur "PSU ON lalu NG dan siklus diulang dari awal" tidak diuji dengan Step terkunci (pengaman: scan manusia berikutnya tetap mengisi Step terkunci dulu). Bila IP Link putus saat kunci diputar ulang, kunci dilepas dan operator perlu scan lagi.
