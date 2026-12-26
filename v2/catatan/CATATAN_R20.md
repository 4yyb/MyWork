# PE Checker v2 r20: filter simpan .dat (OK / NG / Semua)

## Yang baru
Edit Program > **File .dat** > **Data yang disimpan**:
- **OK saja**: hanya siklus yang selesai tanpa NG yang ditulis ke .dat.
- **NG saja**: hanya siklus yang selesai tetapi pernah NG.
- **Semua (OK dan NG)**: perilaku lama, dan bawaan bila config tidak punya pilihan ini.

Di config.json: `"dat_saving": {..., "filter": "ok"}`. Kunci `filter` hanya ditulis bila bukan "Semua", jadi config lama tidak berubah.
Nilai tak dikenal dianggap "Semua".

## Batasan (disengaja, sama seperti r16-r19)
- Hanya siklus yang SAMPAI SELESAI yang pernah ditulis ke .dat. Dengan opsi NG "Langsung NG", siklus yang diakhiri NG
  tidak ditulis, apa pun pilihan filter. Karena itu "NG saja" hanya berguna bila Step memakai opsi NG "Ulangi".
- Filter hanya memengaruhi .dat. CSV tidak berubah (tetap mencatat OK dan NG sesuai pengaturan Penyimpanan CSV).
- Penghitung Total/OK/NG di layar tidak terpengaruh filter.
- Fitur Kunci Step (r19) tetap ada dan tidak berubah.

## Bukti
- `TEST_RESULTS_r20_fitur.txt`: 3 siklus nyata (OK, NG yang diulang sampai selesai, OK) untuk filter ok, ng, all, dan tanpa kunci filter.
  Hasil: ok = L,P1,P3; ng = L,P2; all/tanpa = L,P1,P2,P3. Langsung NG: siklus NG tidak ditulis. Editor: simpan/muat/ekspor. 0 FAIL.
- `TEST_RESULTS_r20_suite.txt`: suite lama (r11-r18 dan r19) dijalankan ulang di kode r20: 878 PASS, 0 FAIL, sama dengan r19.
- exe dibangun dengan PyInstaller di Wine dan `--selftest` memberi SELFTEST OK (selftest.txt).
- Screenshot: `screens_r20/80_editor_file_dat_filter.png`.

## Belum diuji
Windows asli dan perangkat nyata. Hanya simulasi (Wine).
