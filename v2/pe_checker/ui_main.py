"""PE Checker v2 - modul ui_main (kode dipindah apa adanya dari PE_Checker_v2.py r16)."""
import os
import json
import csv
import re
import time
from contextlib import contextmanager
from datetime import datetime
from pathlib import Path
from openpyxl import load_workbook
from openpyxl.utils.cell import column_index_from_string
from PySide6.QtCore import Qt, QTimer
from PySide6.QtWidgets import QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout, QLabel, QLineEdit, QPushButton, QTableWidget, QTableWidgetItem, QMessageBox, QHeaderView, QDialog, QInputDialog, QFrame, QSizePolicy
from .config import APP_DIR, COLOR_NG, COLOR_OK, COLOR_WAITING, CONFIG_FILE, DEFAULT_OPERATORS_FILE, DEVICE_LABELS, EMPTY_CONFIG, ILLEGAL_NAME_CHARS, INSTRUMENT_MODES, MAX_UNATTENDED_RETRY_MS, PASSWORD_EDIT_PROGRAM, PASSWORD_TAMBAH_OPERATOR, SESSION_FILE, check_ip_connection, int_or, load_json, normalize_auto, normalize_inst, read_operators_file, resolve_operators_path, safe_file_stem, save_json, write_operators_file
from .instruments import format_visa_reset, InstResult, InstrumentHub, NAMA_BAWAAN, _NILAI_INDIKATOR, _dot, step_io_view
from .step_model import MSG_STYLE_NG, MSG_STYLE_NORMAL, create_items, group_hidden, norm_cells, step_hidden, table_layout
from .ui_editor import EditProgramDialog
from .ui_operator import OperatorDialog

class BarcodeApp(QMainWindow):
    def __init__(self):
        super().__init__()

        self.setWindowTitle(f"Barcode Data Input  -  {APP_DIR}")
        self.resize(1200, 760)

        self.config = load_json(CONFIG_FILE, EMPTY_CONFIG)
        if not isinstance(self.config, dict):
            self.config = json.loads(json.dumps(EMPTY_CONFIG))
        if not isinstance(self.config.get("steps"), list):
            self.config["steps"] = []
        # Step yang bukan objek (config diedit manual) diabaikan supaya tidak crash.
        self.config["steps"] = [s for s in self.config["steps"] if isinstance(s, dict)]
        if not isinstance(self.config.get("saving", {}), dict):
            self.config["saving"] = json.loads(json.dumps(EMPTY_CONFIG["saving"]))
        if not CONFIG_FILE.exists():
            save_json(CONFIG_FILE, self.config)

        old_session = load_json(SESSION_FILE, {"total": 0})
        if not isinstance(old_session, dict):
            old_session = {}

        def _count(key):  # kunci lama/rusak/hilang = 0 (session.json versi lama hanya punya "total")
            try:
                return max(0, int(old_session.get(key, 0)))
            except (TypeError, ValueError):
                return 0
        self.total = _count("total")      # siklus yang SELESAI (semua step terlewati)
        self.ok_count = _count("ok")      # siklus selesai tanpa satu pun NG
        self.ng_count = _count("ng")      # siklus yang mengalami NG (dihitung sekali per siklus)
        self._cycle_ng = False            # siklus berjalan sudah mengalami NG (sudah dihitung)
        self.cycle_inst_values = {}       # {(indeks step, indeks data): teks nilai instrumen terakhir} untuk CSV/.dat
        self._ng_hold = False             # mode "Langsung NG": siklus NG sudah berakhir, tabel NG tetap tampil sampai scan berikutnya
        self._ng_hold_wait = False        # Step pertama berjenis Instrumen (tanpa scan): lanjut dengan Enter
        self._cycle_ng_text = "NG"        # teks Judge NG dari Data yang pertama NG pada siklus ini (kolom Hasil Tes mode Judge)
        self._has_cells = False           # ada Step dengan isi kolom custom (tata letak Excel)
        self._bulk = False                # True saat banyak sel ditulis sekaligus (sel custom digambar ulang sesudahnya)
        self._cell_true = {}              # teks asli sel tabel (sel Data tersembunyi tampil kosong)
        self._revealed_rows, self._revealed_cells = set(), set()  # baris/sel tersembunyi yang dimunculkan karena NG
        if not SESSION_FILE.exists():
            save_json(SESSION_FILE, self._session_data())

        self.current_step = 0
        self.current_operator = ""
        self._locks = {}                  # r19: {indeks Step terkunci: scan yang diingat}; hanya di memori, hilang saat Stop/tutup
        self._lock_labels = {}            # r19: teks tampilan kunci per Step (nama operator / barcode)
        self._lock_scheduled = False
        self._lock_hit = False
        self.running = False
        self.last_barcode = ""
        self.cycle_started_at = None
        self.cycle_operator_code = ""
        self.cycle_operator_name = ""
        self.cycle_product_codes = {}
        self._cycle_seen_values = set()
        # Cache isi database Excel supaya file tidak dibaca ulang pada setiap scan.
        self._xlsx_validation_cache = {}
        # Indeks awalan per (daftar nilai, jumlah karakter) supaya scan tidak memindai seluruh kolom.
        self._xlsx_prefix_index = {}
        # Cache file operator; dibaca ulang otomatis jika file berubah (mis. diedit clone lain).
        self._operators_cache = {}
        self._operators_path = None
        self._operators_mtime = None
        self.row_status = {}  # {indeks step: "ok" / "ng"} untuk warna hijau / merah
        self.indikator = {}  # registri lampu instrumen tambahan: {nama: {"label": ..., "input": nilai, "output": nilai}}
        self._ip_ok_until = 0.0  # cache hasil cek IP yang berhasil (detik, time.monotonic)
        # Perangkat opsional (multimeter, power supply, digital IO). Config lama tanpa "devices" = semua nonaktif.
        self.hub = InstrumentHub(self)
        self.hub.configure(self.config.get("devices"))
        self.hub.psu_state_changed.connect(self._update_device_indicators)
        self.hub.psu_state_changed.connect(self._on_psu_state)
        self.hub.psu_alert.connect(self._on_psu_alert)
        self._measuring = False         # True selama Data instrumen sedang dijalankan
        self._auto_scheduled = False    # pengukuran otomatis sudah dijadwalkan
        self._auto_ng = False           # step instrumen otomatis berhenti NG; Enter di kotak kosong = ulangi
        self._auto_wait_ok = False      # step instrumen OK tetapi "maju otomatis" mati: menunggu Enter
        self._auto_attempt = 0          # nomor percobaan (1 = pertama) untuk ulang otomatis
        self._auto_unattended_ms = 0    # total jeda ulang selagi output dinyalakan step LAIN (dibatasi)
        self._auto_gen = 0              # token: penjadwalan lama (sebelum Stop/Start) diabaikan
        self._psu_session_step = None   # step yang PERTAMA menyalakan output pada sesi ON ini (titik ulang saat NG)
        self._off_alert_shown = False   # satu dialog kritis per episode peringatan "OFF gagal"
        self._alert_lines, self._alert_defer = [], 0
        app_instance = QApplication.instance()
        if app_instance is not None:
            app_instance.aboutToQuit.connect(lambda: self.hub.shutdown("keluar program"))

        self.setup_ui()
        self.refresh_table()
        self.show_step_message()
        self.update_controls()
        self._update_device_indicators()

    def _session_data(self):
        return {"total": self.total, "ok": self.ok_count, "ng": self.ng_count}

    def _save_session(self):
        save_json(SESSION_FILE, self._session_data())

    def _counts_text(self):
        done = self.ok_count + self.ng_count

        def pct(n):
            return f"{n / done * 100:.1f}%" if done else "-"
        return (f"Total: {self.total}   OK: {self.ok_count} ({pct(self.ok_count)})   "
                f"NG: {self.ng_count} ({pct(self.ng_count)})")

    def _update_counts(self):
        self.total_label.setText(self._counts_text())

    def _ng_end(self, step_index=None):
        """True bila Step itu diatur 'Langsung NG' (step.on_ng = "end"). Step tanpa setelan sendiri mengikuti ng_mode global config
        r15 ("end"); tanpa keduanya = Ulangi (Enter mengulang), seperti r14."""
        steps = self.config.get("steps", [])
        idx = self.current_step if step_index is None else step_index
        st = steps[idx] if isinstance(idx, int) and 0 <= idx < len(steps) and isinstance(steps[idx], dict) else {}
        own = st.get("on_ng")
        if own == "end":
            return True
        if own == "retry":
            return False
        return self.config.get("ng_mode") == "end"

    def _set_message_style(self, ng):
        self.message.setStyleSheet(MSG_STYLE_NG if ng else MSG_STYLE_NORMAL)

    def _mark_cycle_ng(self, ng_text=None):
        """NG pertama pada siklus berjalan dihitung SEKALI (ulang/Enter sesudahnya tidak menambah lagi)."""
        if not self._cycle_ng:
            self._cycle_ng_text = (ng_text or "NG")
            self._cycle_ng = True
            self.ng_count += 1
            self._save_session()
            self._update_counts()

    def setup_ui(self):
        central = QWidget()
        root = QVBoxLayout(central)

        title = QLabel(self.config.get("display_title", "BARCODE DATA INPUT"))
        self.title_label = title
        title.setAlignment(Qt.AlignCenter)
        title.setStyleSheet("""
            background: #54D7DC;
            color: black;
            font-size: 24px;
            font-weight: bold;
            padding: 16px;
            border: 2px solid black;
        """)
        root.addWidget(title)

        self.table = QTableWidget()
        self.table.setEditTriggers(
            QTableWidget.NoEditTriggers
        )
        self.table.verticalHeader().setVisible(False)
        self.table.horizontalHeader().setSectionResizeMode(
            QHeaderView.Stretch
        )
        root.addWidget(self.table, 5)

        self.message = QLabel()
        self.message.setAlignment(Qt.AlignCenter)
        self.message.setMinimumHeight(80)
        self.message.setStyleSheet(MSG_STYLE_NORMAL)
        root.addWidget(self.message)

        self.scan_input = QLineEdit()
        self.scan_input.setPlaceholderText("Scan barcode di sini...")
        self.scan_input.setMinimumHeight(42)
        self.scan_input.returnPressed.connect(self.process_scan)
        root.addWidget(self.scan_input)

        controls = QHBoxLayout()

        self.start_button = QPushButton("Start")
        self.stop_button = QPushButton("Stop")
        self.reset_button = QPushButton("Reset Total")
        self.edit_button = QPushButton("Edit Program")
        self.operator_button = QPushButton("Tambah Operator")
        self.visa_reset_button = QPushButton("Reset VISA")
        self.visa_reset_button.setToolTip("Tutup semua sesi VISA program, device clear + *CLS per instrumen, lalu hubungkan ulang. "
                                          "Dipakai bila VISA 'sibuk' setelah program ditutup mendadak. Tidak mengirim *RST.")
        self.total_label = QLabel()
        self.psu_label = QLabel("OUTPUT POWER SUPPLY: ON")
        self.psu_label.setStyleSheet("background:#D92D20;color:white;font-weight:bold;padding:4px 10px;border-radius:4px;")
        self.psu_label.hide()
        self.sim_label = QLabel("MODE SIMULASI")
        self.sim_label.setStyleSheet("background:#F59E0B;color:#111827;font-weight:bold;padding:4px 10px;border-radius:4px;")
        self.sim_label.hide()

        self.start_button.clicked.connect(self.start_program)
        self.stop_button.clicked.connect(self.stop_program)
        self.reset_button.clicked.connect(self.reset_total)
        self.edit_button.clicked.connect(self.edit_program)
        self.operator_button.clicked.connect(self.manage_operators)
        self.visa_reset_button.clicked.connect(self.reset_visa_connections)

        controls.addWidget(self.start_button)
        controls.addWidget(self.stop_button)
        controls.addWidget(self.reset_button)
        controls.addWidget(self.edit_button)
        controls.addWidget(self.operator_button)
        controls.addWidget(self.visa_reset_button)
        # Blok IO PER STEP (Step yang sedang aktif / berikutnya): baris atas INPUT, baris bawah OUTPUT. Hanya status terakhir
        # yang DIKETAHUI program; tidak ada polling ke perangkat.
        self.io_block = QFrame()
        self.io_block.setStyleSheet("QFrame{background:#F8FAFC;border:1px solid #CBD5E1;border-radius:4px;}"
                                    "QLabel{border:none;font-size:12px;color:#1F2937;}")
        self.io_block.setToolTip("● hijau = ON / 1 / terhubung   ● abu-abu = OFF / 0   ○ = belum diketahui (belum ada perintah)\n"
                                 "● merah = gagal / tidak terhubung   ● biru = sedang mengukur\n"
                                 "Keluaran DIO = PERINTAH terakhir (perangkat tidak bisa dibaca balik); masukan DIO = nilai terbaca terakhir.\n"
                                 "PSU ON/OFF = hasil perintah terakhir + jawaban PSU (OUTP?). Ini bukan pengukuran: bukti PSU benar-benar mati = Step ukur DMM.\n"
                                 "Isi blok mengikuti Step yang sedang aktif. Tidak ada pembacaan berkala ke perangkat.")
        io_row = QHBoxLayout(self.io_block)
        io_row.setContentsMargins(8, 2, 8, 2)
        io_row.setSpacing(8)
        self.io_in, self.io_out = QLabel(), QLabel()
        rows = QVBoxLayout()
        rows.setSpacing(0)
        for label in (self.io_in, self.io_out):
            label.setTextFormat(Qt.RichText)
            label.setSizePolicy(QSizePolicy.Ignored, QSizePolicy.Preferred)  # teks panjang dipotong, bukan melebarkan jendela
            label.setMinimumWidth(1)
            rows.addWidget(label)
        self.status_sim = QLabel("SIMULASI")
        self.status_sim.setStyleSheet("background:#F59E0B;color:#111827;font-weight:bold;font-size:10px;padding:0 4px;border-radius:3px;")
        io_row.addLayout(rows, 1)
        io_row.addWidget(self.status_sim)
        controls.addWidget(self.io_block, 1)
        self.total_label.setSizePolicy(QSizePolicy.Fixed, QSizePolicy.Preferred)  # selalu satu baris; blok IO yang mengalah
        self.total_label.setStyleSheet("font-size:12px;")
        self.total_label.setAlignment(Qt.AlignRight | Qt.AlignVCenter)
        controls.addWidget(self.total_label)

        # Penanda PSU ON / MODE SIMULASI di baris sendiri di atas bar bawah (kosong = tidak makan tempat berarti),
        # supaya bar bawah (tombol + blok IO + hitungan) muat di lebar jendela.
        flags = QHBoxLayout()
        flags.addWidget(self.psu_label)
        flags.addWidget(self.sim_label)
        flags.addStretch()
        root.addLayout(flags)
        root.addLayout(controls)
        self.setCentralWidget(central)
        self.hub.status_changed.connect(self._refresh_status_bar)

    def get_operators(self):
        """Daftar operator dari file JSON bersama. Config lama (key "operators") diabaikan."""
        path = resolve_operators_path(self.config.get("operators_file", ""))
        try:
            mtime = path.stat().st_mtime_ns
        except (OSError, ValueError):
            mtime = None
        if path != self._operators_path or mtime != self._operators_mtime:
            operators, error = read_operators_file(path)
            if error is None:
                self._operators_cache = operators
                self._operators_path = path
                self._operators_mtime = mtime
            elif path != self._operators_path:
                self._operators_cache = {}
            # Jika error tetapi path sama: pakai cache lama, coba lagi pada scan berikutnya.
        return self._operators_cache

    def refresh_table(self):
        steps = self.config["steps"]
        self.row_status = {}
        self._has_cells = any(isinstance(st, dict) and norm_cells(st.get("cells")) for st in steps)

        # Jumlah kolom data mengikuti step dengan kelompok terbanyak
        max_groups = max(
            len(step.get("groups", []))
            for step in steps
        ) if steps else 0

        layout = table_layout(self.config)
        max_groups = max(max_groups, layout["cols"])  # kolom tambahan dari tata letak Excel
        titles = layout["titles"]
        headers = [titles.get("no", "No"), titles.get("step", "Process Step")]
        headers += [titles.get(f"d{i + 1}", f"Data {i + 1}") for i in range(max_groups)]
        headers.append(titles.get("judge", "Judge"))

        self.table.clear()
        self._cell_true, self._revealed_rows, self._revealed_cells = {}, set(), set()
        self.table.setColumnCount(len(headers))
        self.table.setHorizontalHeaderLabels(headers)
        self.table.setRowCount(len(steps))

        self._bulk = True
        for i, step in enumerate(steps):
            self.put(i, 0, str(i + 1))
            self.put(i, 1, step.get("name_before", ""))

            # Siapkan semua kolom agar tidak menyisakan data lama
            for col in range(2, len(headers) - 1):
                self.put(i, col, "")

            self.put(i, len(headers) - 1, "")
        self._bulk = False

        self._update_counts()
        self._refresh_mapped()
        self._apply_hidden()
        self.highlight_step()

    def _source_text(self, key):
        """Teks sumber sebuah kolom custom: data Create (nilai tetap) atau Data sebuah Step (barcode / nilai instrumen)."""
        if not isinstance(key, str):
            return ""
        if key.startswith("create_"):
            for it in create_items(self.config):
                if "create_" + it["id"] == key:
                    return it["value"]
            return ""
        found = re.fullmatch(r"(?:data|nilai)_step_(\d+)_group_(\d+)", key)
        if found:
            return self._cell_true.get((int(found.group(1)) - 1, int(found.group(2)) + 1), "")
        return ""

    def _mapped_text(self, row, col):
        """Teks sel sesuai tata letak Excel, atau None bila sel memakai isi bawaan (Data ke-n Step itu sendiri)."""
        if not self._has_cells or col < 2 or col >= self.table.columnCount() - 1:
            return None
        steps = self.config.get("steps", [])
        if not 0 <= row < len(steps) or not isinstance(steps[row], dict):
            return None
        cells = norm_cells(steps[row].get("cells"))
        src = cells.get(str(col - 1))
        if src is None:
            return None
        return "" if src == "" else self._source_text(src)

    def _refresh_mapped(self):
        """Gambar ulang semua sel custom (sumbernya bisa berubah kapan saja)."""
        if not self._has_cells:
            return
        for row, step in enumerate(self.config.get("steps", [])):
            for key in norm_cells(step.get("cells") if isinstance(step, dict) else None):
                col = int(key) + 1
                if 2 <= col < self.table.columnCount() - 1 and row < self.table.rowCount():
                    item = self.table.item(row, col)
                    if item is not None:
                        item.setText(self._mapped_text(row, col) or "")

    def _cell_masked(self, row, col):
        if self._mapped_text(row, col) is not None:  # sel custom: yang dipilih user ditampilkan apa adanya
            return False
        steps = self.config.get("steps", [])
        if col < 2 or col >= self.table.columnCount() - 1 or not 0 <= row < len(steps):
            return False
        groups = steps[row].get("groups", [])
        gi = col - 2
        return (gi < len(groups) and group_hidden(steps[row], groups[gi]) and (row, col) not in self._revealed_cells)

    def _text_at(self, row, col):
        item = self.table.item(row, col)
        return self._cell_true.get((row, col), item.text() if item else "")

    def _apply_hidden(self):
        """Baris Step tersembunyi disembunyikan; kolom Data hanya bila TIDAK ada baris tampil yang memakainya."""
        steps = self.config.get("steps", [])
        rows = self.table.rowCount()
        visible = [not (step_hidden(steps[r]) and r not in self._revealed_rows) for r in range(min(rows, len(steps)))]
        for r, vis in enumerate(visible):
            self.table.setRowHidden(r, not vis)
        number = 0  # kolom "No" = urutan baris yang TAMPIL (1, 2, 3, ...); editor tetap memakai nomor Step asli
        for r, vis in enumerate(visible):
            if vis:
                number += 1
                item = self.table.item(r, 0)
                if item is not None:
                    item.setText(str(number))
        for col in range(2, self.table.columnCount() - 1):
            gi = col - 2
            show = False
            for r, vis in enumerate(visible):
                if not vis:
                    continue
                groups = steps[r].get("groups", [])
                mapped = norm_cells(steps[r].get("cells")).get(str(col - 1)) if self._has_cells else None
                if mapped is not None:  # sel custom: kolom tampil bila ada isinya (sumber dipilih user)
                    if mapped != "":
                        show = True
                        break
                elif gi < len(groups) and (not group_hidden(steps[r], groups[gi]) or (r, col) in self._revealed_cells):
                    show = True
                    break
            self.table.setColumnHidden(col, not show)

    def _record_inst(self, step_index, group_index, result):
        """Nilai terakhir sebuah Data instrumen (teks seperti di tabel) untuk kolom CSV/.dat; ulang = nilai terakhir."""
        self.cycle_inst_values[(step_index, group_index)] = result.text

    def _forget_inst_values(self, step_index):
        for key in [k for k in self.cycle_inst_values if k[0] == step_index]:
            del self.cycle_inst_values[key]

    def _step_ref(self, row):
        """Rujukan Step untuk pesan: nomor TAMPIL + nama (nomor di editor bisa berbeda bila ada Step tersembunyi)."""
        steps = self.config.get("steps", [])
        name = (steps[row].get("name_before", "") if 0 <= row < len(steps) else "").strip() or "(tanpa nama)"
        if 0 <= row < self.table.rowCount() and not self.table.isRowHidden(row):
            shown = sum(1 for r in range(row + 1) if not self.table.isRowHidden(r))
            return f'Step {shown} "{name}"'
        return f'Step "{name}" (tersembunyi)'

    def _reveal_ng(self, row):
        """Step/Data tersembunyi yang NG atau ERR: tampilkan baris dan semua Data barisnya (isi asli) sampai siklus berikut."""
        steps = self.config.get("steps", [])
        if not 0 <= row < len(steps):
            return
        changed = False
        if step_hidden(steps[row]) and row not in self._revealed_rows:
            self._revealed_rows.add(row)
            changed = True
        for gi, group in enumerate(steps[row].get("groups", [])):
            col = gi + 2
            if col < self.table.columnCount() - 1 and group_hidden(steps[row], group) and (row, col) not in self._revealed_cells:
                self._revealed_cells.add((row, col))
                self.put(row, col, self._cell_true.get((row, col), ""))
                changed = True
        if changed:
            self._apply_hidden()

    def _unreveal_row(self, row):
        self._revealed_rows.discard(row)
        for cell in [c for c in self._revealed_cells if c[0] == row]:
            self._revealed_cells.discard(cell)
            self.put(cell[0], cell[1], self._cell_true.get(cell, ""))
        self._apply_hidden()

    def put(self, row, col, value):
        value = str(value)
        self._cell_true[(row, col)] = value
        mapped = self._mapped_text(row, col)
        if mapped is not None:
            value = mapped
        elif self._cell_masked(row, col):
            value = ""
        item = QTableWidgetItem(value)
        item.setTextAlignment(Qt.AlignCenter)
        self.table.setItem(row, col, item)
        if self._has_cells and not self._bulk and 2 <= col < self.table.columnCount() - 1:
            self._refresh_mapped()  # sumber sel custom bisa berubah

    def highlight_step(self):
        self._refresh_status_bar()
        for row in range(self.table.rowCount()):
            for col in range(self.table.columnCount()):
                item = self.table.item(row, col)
                if item is None:
                    item = QTableWidgetItem("")
                    item.setTextAlignment(Qt.AlignCenter)
                    self.table.setItem(row, col, item)

                status = self.row_status.get(row)
                if status == "ng":
                    item.setBackground(COLOR_NG)
                elif status == "ok":
                    item.setBackground(COLOR_OK)
                elif row == self.current_step:
                    item.setBackground(COLOR_WAITING)
                else:
                    item.setBackground(Qt.white)

    def show_step_message(self):
        if not self._ng_hold:
            self._set_message_style(False)
        if not self.config["steps"]:
            self.message.setText("Belum ada step. Buka Edit Program.")
            return

        step = self.config["steps"][self.current_step]
        if step.get("input_type") == "operator":
            default_msg = "Silakan scan ID operator barcode"
        elif step.get("input_type") == "instrument":
            default_msg = "Mengukur otomatis…"
        else:
            default_msg = "Silakan scan barcode produk"
        msg = step.get("message_before") or default_msg

        if not self.running:
            msg = "STOP — Tekan Start untuk melanjutkan. " + msg
        note = self._lock_note()
        if note:
            msg += "\n" + note

        self.message.setText(msg)
        self.highlight_step()

    def update_controls(self):
        self.start_button.setEnabled(not self.running)
        self.stop_button.setEnabled(self.running)
        self.edit_button.setEnabled(not self.running and not self._measuring)
        # Dialog modal (Tambah Operator / Reset Total) tidak boleh terbuka saat mengukur: ia memblokir timeout/Stop.
        self.operator_button.setEnabled(not self._measuring)
        self.visa_reset_button.setEnabled(not self.running and not self._measuring)  # r18: hanya saat program berhenti
        self.reset_button.setEnabled(not self._measuring)
        self.scan_input.setEnabled(self.running and not self._measuring)

    def ensure_ip_link(self):
        """True jika Link IP nonaktif atau IP tersambung. Jika gagal, tampilkan error pop up."""
        ip_cfg = self.config.get("ip_link")
        if not isinstance(ip_cfg, dict) or not ip_cfg.get("enabled"):
            return True
        now = time.monotonic()
        if now < self._ip_ok_until:
            return True
        host = str(ip_cfg.get("host", "")).strip()
        try:
            port = int(ip_cfg.get("port", 0))
        except (TypeError, ValueError):
            port = 0
        ok, reason = check_ip_connection(host, port)
        if ok:
            self._ip_ok_until = now + 5.0  # hindari cek berulang pada setiap scan
            return True
        self._ip_ok_until = 0.0
        target = f"{host}:{port}" if port else host
        QMessageBox.critical(
            self, "Tidak tersambung ke IP",
            f"Program tidak tersambung ke {target or '-'}.\n\n{reason}\n\n"
            "Program tidak dapat bekerja sampai koneksi tersedia. "
            "Periksa kabel/jaringan, lalu coba lagi."
        )
        return False

    def _preflight_devices(self):
        """Pesan bila perangkat yang DIPAKAI Step belum punya alamat VISA (config salinan tanpa alamat). "" = siap."""
        d = self.hub.devices
        if d["simulate"]:
            return ""
        missing = []
        for kind in ("psu", "dmm"):
            used = any(g.get("mode") == kind for st in self.config.get("steps", []) if isinstance(st, dict)
                       for g in st.get("groups", []) if isinstance(g, dict))
            if used and d[kind]["enabled"] and not d[kind]["resource"]:
                missing.append(DEVICE_LABELS[kind])
        if not missing:
            return ""
        return (" dan ".join(missing) + " dipakai di Step tetapi alamat VISA (resource) masih KOSONG, jadi perintah tidak akan terkirim. "
                "Buka Edit Program > Umum > Perangkat, klik 'Cari perangkat' untuk tiap perangkat itu, pilih alamatnya, lalu Simpan Konfigurasi.")

    def start_program(self):
        if not self.ensure_ip_link():
            return
        problem = self._preflight_devices()
        if problem:
            QMessageBox.warning(self, "Perangkat belum siap", problem)
            return
        # Start always begins a fresh cycle from the first configured step.
        self._lock_clear()
        self.current_step = 0
        self.clear_cycle_data()
        self.current_operator = ""
        self.cycle_started_at = None
        self.cycle_operator_code = ""
        self.cycle_operator_name = ""
        self.cycle_product_codes = {}
        self._cycle_seen_values = set()
        self.running = True
        self._cycle_ng = False
        self._ng_hold = self._ng_hold_wait = False
        self._auto_ng = False
        self._auto_wait_ok = False
        self._psu_session_step = None
        self._off_alert_shown = False
        self._auto_gen += 1
        self.update_controls()
        self.show_step_message()
        self.scan_input.setFocus()
        self._schedule_auto()

    def stop_program(self):
        if self._measuring:
            # Batalkan pengukuran yang berjalan; Stop sungguhan dijalankan setelah pengukuran berhenti.
            self.hub.abort_wait()
            QTimer.singleShot(0, self.stop_program)
            return
        # Stop discards any incomplete cycle; the next Start begins again at step 1.
        self._lock_clear()  # r19: Stop melepas semua kunci (operator kosong lagi)
        self.running = False
        self._auto_ng = False
        self._auto_wait_ok = False
        self._auto_scheduled = False
        self._psu_session_step = None
        self._off_alert_shown = False
        self._auto_gen += 1
        self.current_step = 0
        self.clear_cycle_data()
        self.current_operator = ""
        self.cycle_started_at = None
        self.cycle_operator_code = ""
        self.cycle_operator_name = ""
        self.cycle_product_codes = {}
        self._cycle_seen_values = set()
        self._cycle_ng = False  # siklus yang terputus oleh Stop sudah dihitung NG bila memang NG; selain itu tidak dihitung
        self._ng_hold = self._ng_hold_wait = False
        self._save_session()
        self.update_controls()
        self.show_step_message()
        self._shutdown_devices("Stop")

    def _shutdown_devices(self, reason):
        """Matikan output power supply / reset output digital IO sesuai opsi; laporkan jika gagal."""
        problems = self.hub.shutdown(reason)
        self._update_device_indicators()
        if problems:
            QMessageBox.warning(self, "Perangkat", "\n".join(problems))

    def _refresh_status_bar(self, *_):
        """Gambar ulang blok IO untuk Step aktif (current_step). Dipanggil saat Step berganti dan tiap perintah selesai."""
        if not hasattr(self, "io_block"):
            return
        steps = self.config.get("steps", [])
        row = min(self.current_step, len(steps) - 1) if steps else -1
        step = steps[row] if row >= 0 else {}
        view = self.io_view = step_io_view(self.hub, step)
        d = self.hub.devices
        self.io_block.setVisible(bool(d["simulate"] or any(d[k]["enabled"] for k in INSTRUMENT_MODES)))

        def short(item):  # "bit 3 = 1" -> "3", "port 0 = 0x05" -> "P0": nilainya sudah terbaca dari warna lampu
            return item["label"].split(" = ")[0].replace("bit ", "").replace("port ", "P")

        def dio_lamps(entries):
            return "DIO " + " ".join(f"{_dot(i['state'])}{i['label'] if i['state'] == 'error' else short(i)}" for i in entries)
        lamps_in, lamps_out, detail_in, detail_out = [], [], [], []
        if view["in"]:
            lamps_in.append(dio_lamps(view["in"]))
            detail_in.append("DIO masukan (terbaca terakhir): " + ", ".join(i["label"] for i in view["in"]))
        if view["dmm"]:
            lamps_in.append(f"DMM {_dot(view['dmm']['state'])}")
            detail_in.append("DMM: " + view["dmm"]["text"])
        if view["out"]:
            lamps_out.append(dio_lamps(view["out"]))
            detail_out.append("DIO keluaran (perintah terakhir): " + ", ".join(i["label"] for i in view["out"]))
        if view["psu"]:
            lamps_out.append(f"PSU {_dot(view['psu']['state'])}")
            detail_out.append("PSU: " + view["psu"]["text"])
        for nama, entry in self.indikator.items():  # instrumen tambahan dari registri
            for direction, lamps, detail in (("input", lamps_in, detail_in), ("output", lamps_out, detail_out)):
                if direction in entry:
                    lamps.append(f"{entry['label']} {_dot(_NILAI_INDIKATOR[entry[direction]])}")
                    detail.append(f"{entry['label']} ({direction}): {_NILAI_INDIKATOR[entry[direction]]}")
        sep = "&nbsp;&nbsp;&nbsp;&nbsp;"
        self.io_in.setText("<b>INPUT</b> &nbsp;" + (sep.join(lamps_in) if lamps_in else "-"))
        self.io_out.setText("<b>OUTPUT</b> &nbsp;" + (sep.join(lamps_out) if lamps_out else "-"))
        self.io_in.setToolTip("\n".join(detail_in) or "Step ini tidak memakai input.")
        self.io_out.setToolTip("\n".join(detail_out) or "Step ini tidak memakai output.")
        self.status_sim.setVisible(view["sim"])

    def set_indikator(self, nama, arah, nilai, label=None):
        """Titik tunggal untuk lampu instrumen TAMBAHAN di blok IO. nama = kunci instrumen (mis. "keyence"); arah = "input"
        atau "output"; nilai: True = ON, False = OFF, None = belum diketahui, "gagal" = merah. Panggilan pertama untuk sebuah
        nama otomatis mendaftarkannya (label tampil = label atau nama). PSU/DIO/DMM sudah ditangani hub, bukan lewat sini."""
        if (not isinstance(nama, str) or not nama or nama in NAMA_BAWAAN or arah not in ("input", "output")
                or nilai not in _NILAI_INDIKATOR):
            raise ValueError(f"set_indikator: tidak dikenal ({nama!r}, {arah!r}, {nilai!r})")
        entry = self.indikator.setdefault(nama, {"label": label or nama})
        if label:
            entry["label"] = label
        entry[arah] = nilai
        self._refresh_status_bar()

    def _update_device_indicators(self, *_):
        self._refresh_status_bar()
        alert = bool(self.hub.psu_alert_text)
        self.psu_label.setText("OUTPUT POWER SUPPLY MUNGKIN ON - MATIKAN MANUAL!" if alert else "OUTPUT POWER SUPPLY: ON")
        self.psu_label.setVisible(bool(self.hub.psu_on) or alert)
        self.sim_label.setVisible(bool(self.hub.devices["simulate"]))

    def _on_psu_state(self, on):
        """Catat step yang menyalakan output (awal sesi ON); bersihkan saat output mati."""
        if on:
            if self._psu_session_step is None:
                self._psu_session_step = self.current_step
        else:
            self._psu_session_step = None

    def _on_psu_alert(self, text):
        self._update_device_indicators()
        if text:
            self._raise_alert(text)
        else:
            self._off_alert_shown = False

    def _raise_alert(self, text):
        """Satu dialog kritis per episode 'OFF gagal'; teks dari beberapa sumber digabung (tidak berurutan 3 dialog)."""
        if text and text not in self._alert_lines:
            self._alert_lines.append(text)
        self._flush_alerts()

    def _flush_alerts(self):
        if self._alert_defer > 0:
            return
        if self._alert_lines and not self._off_alert_shown:
            self._off_alert_shown = True
            QMessageBox.critical(self, "Power supply", "\n\n".join(self._alert_lines))
        self._alert_lines = []

    @contextmanager
    def _alert_batch(self):
        self._alert_defer += 1
        try:
            yield
        finally:
            self._alert_defer -= 1
            self._flush_alerts()

    def _hub_off(self, reason):
        """OFF darurat sambil mengunci scan (Enter saat OFF berjalan di loop bersarang tidak boleh masuk)."""
        previous = self._measuring
        self._measuring = True
        self.update_controls()
        try:
            return self.hub.emergency_off(reason)
        finally:
            self._measuring = previous
            self.update_controls()

    def _measure(self, group):
        """Jalankan satu Data instrumen. UI tetap hidup, scan dinonaktifkan, dan tidak pernah melempar."""
        self._measuring = True
        self.update_controls()
        self.message.setText("Mengukur…")
        try:
            result = self.hub.measure_group(group)
        except Exception as exc:  # jaring pengaman: kegagalan tak terduga = NG + matikan output
            result = InstResult(False, "ERR", None, f"Kesalahan tak terduga saat mengukur: {exc}", False)
            self.hub.shutdown("kesalahan tak terduga")
        finally:
            self._measuring = False
            self.update_controls()
            self._update_device_indicators()
        return result

    def _instrument_ng(self, group, result, remark_col, retry=False, step=None, note="", hint=None):
        step = self.current_step if step is None else step
        self._mark_cycle_ng(group.get("judge_ng", "NG") or "NG")
        self._reveal_ng(step)  # Step/Data tersembunyi yang NG tidak boleh diam: barisnya muncul
        self.put(step, remark_col, group.get("judge_ng", "NG") or "NG")
        text = (result.message or "Pengukuran NG.") + note
        if retry:
            text += hint if hint is not None else "\nTekan Enter di kotak scan (kosong) untuk mengulang."
        self.message.setText(text)
        self.row_status[step] = "ng"
        self.highlight_step()
        if result.popup:
            QMessageBox.warning(self, "Data tidak valid", text)
        self.scan_input.setFocus()

    @staticmethod
    def _psu_off_failed(group, result):
        # Penantian yang dibatalkan operator (Stop) bukan kegagalan OFF: OFF tetap berjalan di latar.
        return (not result.ok and group.get("mode") == "psu" and "dibatalkan oleh operator" not in (result.message or "")
                and normalize_inst("psu", group.get("instrument"))["action"] == "off")

    def _cleanup_text(self, failures, also_check=()):
        """Teks hasil aksi pembersih yang gagal; bila Output OFF gagal: peringatan besar + kotak dialog kritis."""
        lines = [f"Data '{g.get('name', '')}': {r.message}" for g, r in failures]
        if any(self._psu_off_failed(g, r) for g, r in list(failures) + list(also_check)):
            lines.append("OUTPUT POWER SUPPLY MUNGKIN MASIH ON - MATIKAN MANUAL.")
            self._raise_alert("Perintah Output OFF gagal. OUTPUT POWER SUPPLY MUNGKIN MASIH ON - MATIKAN MANUAL.")
        return ("\n" + "\n".join(lines)) if lines else ""

    def _clear_step_row(self, row):
        steps = self.config.get("steps", [])
        self.put(row, 1, steps[row].get("name_before", ""))
        self._forget_inst_values(row)
        for col in range(2, self.table.columnCount()):
            self.put(row, col, "")
        self.row_status.pop(row, None)
        self._unreveal_row(row)

    def _psu_restart_index(self, ng_step, start):
        """Titik ulang setelah output dimatikan karena NG: step yang PERTAMA menyalakan output pada sesi ON ini (bukan
        yang terdekat), supaya urutan power-up produk (mis. 5 V lalu 12 V) tidak dilompati. Hanya jika semua step dari
        sana sampai step NG berjenis Instrumen; bila ada step scan di antaranya, ulangi siklus dari awal.
        Return (indeks, siklus_penuh); indeks None = tidak ada titik ulang (sisa sesi lama / step ini mendahului ON)."""
        steps = self.config.get("steps", [])
        if start is None or start > ng_step:
            return None, False
        if all(steps[j].get("input_type") == "instrument" for j in range(start, ng_step + 1)):
            return start, False
        return 0, True

    def _step_turns_psu_on(self, step):
        return any(g.get("mode") == "psu" and normalize_inst("psu", g.get("instrument"))["action"] == "on"
                   for g in step.get("groups", []))

    def _psu_off_on_ng(self, ng_step):
        """NG INSTRUMEN dengan output PSU menyala: matikan output (opsi off_on_ng) dan tentukan titik ulang.
        NG non-instrumen (Excel/karakter/unik) tidak memanggil ini. Return catatan."""
        if not (self.hub.psu_on and self.hub.devices["psu"]["off_on_ng"]):
            return ""
        self._reveal_ng(ng_step)  # supaya nomor tampil pada pesan di bawah sudah final
        session_start = self._psu_session_step  # dibaca SEBELUM OFF (sinyal OFF menghapus catatan sesi)
        ok, text = self._hub_off("NG instrumen")
        if not ok:
            self._raise_alert(text)
            return "\n" + text
        note = "\nOutput PSU dimatikan karena NG."
        if self._ng_end(ng_step):  # siklus diakhiri: tidak ada pengulangan, jadi tidak ada titik ulang/pembersihan baris
            self._psu_session_step = None
            return note
        k, full = self._psu_restart_index(ng_step, session_start)
        self._psu_session_step = None
        steps = self.config.get("steps", [])
        if k is None:
            return note
        if full:
            columns = self.table.columnCount()
            snapshot = [self._text_at(ng_step, c) for c in range(columns)]  # teks ASLI (sel tersembunyi tidak hilang)
            self.current_step = 0
            self.clear_cycle_data()
            for column, text_value in enumerate(snapshot):  # baris yang NG tetap terlihat (teks Judge dan status merah)
                self.put(ng_step, column, text_value)
            self.row_status[ng_step] = "ng"
            self.cycle_started_at = None
            self.current_operator = ""
            self.cycle_operator_code = self.cycle_operator_name = ""
            self.cycle_product_codes = {}
            self._cycle_seen_values = set()
            self._auto_ng = bool(steps) and steps[0].get("input_type") == "instrument"
            return note + " Siklus diulang dari awal (ada step scan di antara step yang menyalakan power supply dan step NG)."
        if k < ng_step:
            for row in range(k, ng_step):
                self._clear_step_row(row)
            self.current_step = k
            return note + f" Enter akan mengulang dari {self._step_ref(k)} (step pertama yang menyalakan power supply)."
        return note + " Pengulangan akan menyalakan power supply lagi."

    # ---- r19: kunci Step (scan pertama diingat sampai Stop/tutup program) ----
    def _lock_clear(self):
        self._locks = {}
        self._lock_labels = {}

    def _lock_step_flag(self, idx):
        steps = self.config.get("steps") or []
        st = steps[idx] if isinstance(idx, int) and 0 <= idx < len(steps) and isinstance(steps[idx], dict) else {}
        return st.get("lock") is True and st.get("input_type") in ("operator", "barcode")

    def _lock_gate(self):
        """Kunci hanya berlaku bila masih ada Step scan TANPA kunci (satu scan manusia per siklus).
        Tanpa itu siklus akan berputar sendiri tanpa batas dan menyimpan baris tanpa henti."""
        steps = self.config.get("steps") or []
        return any(isinstance(st, dict) and st.get("input_type") in ("operator", "barcode") and st.get("lock") is not True for st in steps)

    def _lock_at(self, idx):
        """True bila Step idx terkunci dan sudah punya scan yang diingat."""
        return idx in self._locks and self._lock_step_flag(idx) and self._lock_gate()

    def _lock_pending(self):
        return self.running and self._lock_at(self.current_step)

    def _first_open_step(self, start=0):
        """Indeks Step pertama dari `start` yang BUKAN Step terkunci berisi (yang menunggu scan/pengukuran sungguhan)."""
        steps = self.config.get("steps") or []
        i = start
        while i < len(steps) - 1 and self._lock_at(i):
            i += 1
        return i

    def _lock_note(self):
        parts = []
        steps = self.config.get("steps") or []
        for idx in sorted(self._locks):
            if self._lock_at(idx) and idx < len(steps):
                name = str(steps[idx].get("name_before", "")).strip() or f"Step {idx + 1}"
                parts.append(f"{name}: {self._lock_labels.get(idx, self._locks[idx])}")
        return ("Terkunci - " + "; ".join(parts) + " (tekan Stop untuk mengganti)") if parts else ""

    def _lock_store(self, idx, code, label):
        """Dipanggil tepat sebelum advance_step pada scan yang LOLOS. Tidak berbuat apa-apa bila Step tidak terkunci."""
        if self._lock_step_flag(idx) and self._lock_gate():
            self._locks[idx] = code
            self._lock_labels[idx] = label
            self._lock_hit = True

    def _lock_replay(self):
        """Putar ulang scan yang diingat pada Step terkunci aktif lewat jalur scan biasa (validasi, tabel, CSV identik).
        Bila tidak lolos (mis. operator dihapus dari file), kunci Step itu dilepas dan Step minta scan manual."""
        idx = self.current_step
        self._lock_hit = False
        self._process_code(self._locks[idx], replay=True)
        if not self._lock_hit:
            self._locks.pop(idx, None)
            self._lock_labels.pop(idx, None)
            return False
        return True

    def _run_lock_step(self, gen):
        self._lock_scheduled = False
        if gen != self._auto_gen or not self.running or self._ng_hold:
            return
        if self._measuring:  # pengukuran masih berjalan: coba lagi sebentar lagi
            self._lock_scheduled = True
            QTimer.singleShot(50, lambda: self._run_lock_step(gen))
            return
        if self._lock_pending():
            self._lock_replay()

    def _schedule_auto(self, delay=0, include_step_delay=True, retry=False):
        """Jadwalkan pengukuran otomatis jika step aktif berjenis Instrumen (jeda sebelum mulai = opsi step)."""
        steps = self.config.get("steps") or []
        if self._auto_scheduled or not self.running or self.current_step >= len(steps):
            return
        if self._lock_pending() and not self._lock_scheduled:  # r19: Step terkunci diisi otomatis dari scan yang diingat
            self._lock_scheduled = True
            gen = self._auto_gen
            QTimer.singleShot(delay, lambda: self._run_lock_step(gen))
            return
        step = steps[self.current_step]
        if step.get("input_type") != "instrument":
            return
        if include_step_delay:
            delay += normalize_auto(step.get("auto"))["delay_ms"]
        self._auto_scheduled = True
        gen = self._auto_gen
        QTimer.singleShot(delay, lambda: self._run_auto_step(gen, retry))

    def _run_always_groups(self, groups, start_index, remark_col):
        """Setelah NG: jalankan hanya Data instrumen bertanda "selalu jalankan" (mis. Output OFF).
        Return daftar (data, hasil) yang GAGAL supaya kegagalan pembersihan sampai ke operator."""
        failures = []
        for index in range(start_index, len(groups)):
            group = groups[index]
            mode = group.get("mode")
            if mode in INSTRUMENT_MODES and normalize_inst(mode, group.get("instrument"))["always"]:
                result = self._measure(group)
                self._record_inst(self.current_step, index, result)
                if index + 2 < remark_col:
                    self.put(self.current_step, index + 2, result.text)
                if not result.ok:
                    failures.append((group, result))
        return failures

    def _run_auto_step(self, gen=None, retry=False):
        self._auto_scheduled = False
        if (gen is not None and gen != self._auto_gen) or not self.running or self._measuring:
            return
        steps = self.config.get("steps", [])
        if not steps:
            return
        self.current_step = min(self.current_step, len(steps) - 1)
        step = steps[self.current_step]
        if step.get("input_type") != "instrument":
            return
        opts = normalize_auto(step.get("auto"))
        remark_col = self.table.columnCount() - 1
        self._auto_ng = False
        self._auto_wait_ok = False
        self._auto_attempt = self._auto_attempt + 1 if retry else 1
        if not retry:
            self._auto_unattended_ms = 0
        self.row_status.pop(self.current_step, None)
        if not self.ensure_ip_link():
            self._auto_ng = True
            self._reveal_ng(self.current_step)
            self.put(self.current_step, remark_col, "NG")
            self.message.setText("Link IP tidak tersambung.\nTekan Enter di kotak scan (kosong) untuk mengulang.")
            self.row_status[self.current_step] = "ng"
            self.highlight_step()
            self.scan_input.setFocus()
            return
        self._forget_inst_values(self.current_step)
        for col in range(2, remark_col):
            self.put(self.current_step, col, "")
        self.put(self.current_step, remark_col, "")
        self.highlight_step()
        judge_ok_text = "OK"
        failed = None  # (group, hasil) dari NG pertama; Data berikutnya hanya jalan jika "selalu jalankan"
        extra = []     # kegagalan Data pembersih setelah NG pertama
        groups = step.get("groups", [])
        for index, group in enumerate(groups):
            mode = group.get("mode")
            if mode not in INSTRUMENT_MODES:
                continue
            if failed is not None and not normalize_inst(mode, group.get("instrument"))["always"]:
                continue
            result = self._measure(group)
            self._record_inst(self.current_step, index, result)
            if index + 2 < remark_col:
                self.put(self.current_step, index + 2, result.text)
            if not result.ok:
                if failed is None:
                    failed = (group, result)
                else:
                    extra.append((group, result))
                continue
            if failed is None:
                judge_ok_text = group.get("judge_ok", "OK") or "OK"
        if failed is not None:
            group, result = failed
            off_failed = any(self._psu_off_failed(g, r) for g, r in extra + [failed])
            will_retry = self._auto_attempt <= opts["retries"] and self.running and not off_failed
            off_note = ""
            cap_note = ""
            if will_retry and self.hub.psu_on:
                if self._psu_session_step == self.current_step:
                    # Step ini PEMULA sesi ON: matikan selama jeda; percobaan berikut menyalakan lagi dari awal.
                    if self.hub.devices["psu"]["off_on_ng"]:
                        ok_off, text_off = self._hub_off("jeda ulang otomatis")
                        if ok_off:
                            off_note = " Output PSU dimatikan selama jeda."
                        else:
                            self._raise_alert(text_off)
                            will_retry = False
                else:
                    # Output dinyalakan step LAIN (mis. tahap 5 V sebelum step ini): dibiarkan ON selama jeda karena
                    # pengulangan memerlukannya; mematikan lalu menyalakan hanya step ini akan melompati tahap awal.
                    # Total jeda tanpa pengawasan dibatasi MAX_UNATTENDED_RETRY_MS.
                    if self._auto_unattended_ms + opts["retry_delay_ms"] > MAX_UNATTENDED_RETRY_MS:
                        will_retry = False
                        cap_note = ("\nBatas total jeda ulang dengan output menyala dari step lain tercapai "
                                    f"({MAX_UNATTENDED_RETRY_MS / 60000:g} menit); ulang otomatis dihentikan.")
                    else:
                        self._auto_unattended_ms += opts["retry_delay_ms"]
            if will_retry:
                self._reveal_ng(self.current_step)
                self.put(self.current_step, remark_col, group.get("judge_ng", "NG") or "NG")
                self.row_status[self.current_step] = "ng"
                self.highlight_step()
                self.message.setText(f"{result.message}\nNG — mengulang otomatis ({self._auto_attempt}/{opts['retries']}) "
                                     f"dalam {opts['retry_delay_ms']} ms…{off_note}")
                self._schedule_auto(opts["retry_delay_ms"], include_step_delay=False, retry=True)
                return
            ng_step = self.current_step
            if self._ng_end(ng_step):
                self._auto_ng = False  # mode "Langsung NG": tidak menunggu Enter; pembersih tetap jalan seperti biasa
                with self._alert_batch():
                    note = cap_note + self._cleanup_text(extra, also_check=[failed]) + self._psu_off_on_ng(ng_step)
                self._instrument_ng(group, result, remark_col, step=ng_step, note=note)
                self._end_ng_cycle(ng_step)
                return
            self._auto_ng = True
            with self._alert_batch():
                note = cap_note + self._cleanup_text(extra, also_check=[failed]) + self._psu_off_on_ng(ng_step)
            enter_ok = steps[self.current_step].get("input_type") == "instrument"
            self._instrument_ng(group, result, remark_col, retry=True, step=ng_step, note=note,
                                hint=None if enter_ok else "\nScan ulang dari awal untuk mengulang.")
            return
        self.put(self.current_step, remark_col, judge_ok_text)
        self.row_status[self.current_step] = "ok"
        self.put(self.current_step, 1, step.get("name_after", ""))
        if self.cycle_started_at is None:
            self.cycle_started_at = datetime.now()
        if opts["auto_advance"] or step_hidden(step):  # Step tersembunyi tidak boleh menunggu Enter yang tak terlihat
            self.message.setText(step.get("name_after", ""))
            self.advance_step()
        else:
            self._auto_wait_ok = True
            self.message.setText(f"{step.get('name_after', '')}\nOK — tekan Enter di kotak scan (kosong) untuk lanjut.")
            self.highlight_step()
        self.scan_input.setFocus()

    def reset_total(self):
        answer = QMessageBox.question(
            self, "Reset Total",
            f"Yakin ingin mereset Total ({self.total}), OK ({self.ok_count}), dan NG ({self.ng_count}) menjadi 0?",
            QMessageBox.Yes | QMessageBox.No,
            QMessageBox.No,
        )
        if answer != QMessageBox.Yes:
            return
        self.total = self.ok_count = self.ng_count = 0
        self._cycle_ng = False
        self._save_session()
        self._update_counts()

    def clear_cycle_data(self):
        self.row_status = {}
        self.cycle_inst_values = {}
        self._revealed_rows, self._revealed_cells = set(), set()  # Step/Data tersembunyi kembali tersembunyi
        self._bulk = True
        for row, step in enumerate(self.config["steps"]):
            # Kembalikan Name ke kondisi sebelum input
            self.put(row, 1, step.get("name_before", ""))

            # Bersihkan seluruh kolom data
            for col in range(2, self.table.columnCount() - 1):
                self.put(row, col, "")

            # Bersihkan kolom Judge
            self.put(row, self.table.columnCount() - 1, "")
        self._bulk = False
        self._refresh_mapped()
        self._apply_hidden()


    def get_xlsx_column_values(self, file_path, column_letter, sheet_mode="specific", sheet_name="Sheet1"):
        """Baca kolom dari sheet tertentu atau seluruh sheet; hasil di-cache."""
        path = Path(file_path).expanduser()
        if not path.is_file():
            raise FileNotFoundError(f"File database Excel tidak ditemukan:\n{path}")
        column_letter = column_letter.strip().upper()
        if not column_letter or not column_letter.isalpha():
            raise ValueError("Kolom Excel harus berupa huruf, misalnya G atau AA.")
        column_index = column_index_from_string(column_letter)
        sheet_mode = sheet_mode or "specific"
        sheet_name = (sheet_name or "Sheet1").strip()
        cache_key = (str(path.resolve()), path.stat().st_mtime, column_letter, sheet_mode, sheet_name)
        if cache_key in self._xlsx_validation_cache:
            return self._xlsx_validation_cache[cache_key]
        workbook = None
        try:
            workbook = load_workbook(str(path), read_only=True, data_only=True)
            if sheet_mode == "all":
                worksheets = workbook.worksheets
            else:
                if sheet_name not in workbook.sheetnames:
                    raise ValueError(f"Sheet '{sheet_name}' tidak ditemukan di file Excel.")
                worksheets = [workbook[sheet_name]]
            values = []
            for worksheet in worksheets:
                for row_number, row in enumerate(worksheet.iter_rows(
                    min_row=1, min_col=column_index, max_col=column_index, values_only=True
                ), start=1):
                    value = row[0]
                    if value is None:
                        continue
                    text_value = str(value).strip().upper()
                    if text_value:
                        values.append((text_value, worksheet.title, row_number))
        finally:
            if workbook is not None:
                workbook.close()
        resolved_path = str(path.resolve())
        self._xlsx_validation_cache = {
            key: value for key, value in self._xlsx_validation_cache.items()
            if not (key[0] == resolved_path and key[2] == column_letter and key[3] == sheet_mode and key[4] == sheet_name)
        }
        self._xlsx_validation_cache[cache_key] = values
        # Buang indeks awalan milik daftar nilai yang sudah tidak ada di cache.
        live_ids = {id(v) for v in self._xlsx_validation_cache.values()}
        self._xlsx_prefix_index = {k: e for k, e in self._xlsx_prefix_index.items() if k[0] in live_ids}
        return values

    def validate_xlsx_group(self, group, value):
        """Cek barcode ke database Excel. Default (excel_found_result = "ng"): ditemukan = NG,
        tidak ditemukan = OK. Dengan "ok": ditemukan = OK, tidak ditemukan = NG."""
        found_ok = group.get("excel_found_result", "ng") == "ok"
        file_path = group.get("xlsx_path", "").strip()
        column_letter = group.get("xlsx_column", "G").strip().upper()
        match_chars = max(1, int_or(group.get("xlsx_match_chars", 8), 8))
        sheet_mode = group.get("xlsx_sheet_mode", "specific")
        sheet_name = group.get("xlsx_sheet_name", "Sheet1")
        normalized = value.strip().upper()
        if not file_path:
            return False, "Pilih file database Excel untuk data ini."
        if len(normalized) < match_chars:
            return False, f"Data hanya {len(normalized)} karakter; dibutuhkan {match_chars} karakter untuk pemeriksaan Excel."
        values = self.get_xlsx_column_values(file_path, column_letter, sheet_mode, sheet_name)
        prefix = normalized[:match_chars]
        entry = self._xlsx_prefix_index.get((id(values), match_chars))
        if entry is None or entry[0] is not values:
            index = {}
            for item, name, row_number in values:
                if len(item) >= match_chars:
                    index.setdefault(item[:match_chars], (name, row_number))  # kemunculan pertama
            if len(self._xlsx_prefix_index) > 64:
                self._xlsx_prefix_index.clear()
            entry = (values, index)
            self._xlsx_prefix_index[(id(values), match_chars)] = entry
        match = entry[1].get(prefix)
        if match:
            sheet, row_number = match
            if found_ok:
                return True, f"Barcode ditemukan di database Excel kolom {column_letter}, sheet '{sheet}' (baris {row_number}); valid."
            return False, f"Barcode sudah terdaftar di database Excel kolom {column_letter}, sheet '{sheet}' (baris {row_number}). Barcode ditolak."
        scope_text = f"sheet '{sheet_name}'" if sheet_mode == "specific" else "semua sheet"
        if found_ok:
            return False, f"Barcode tidak ditemukan di database Excel kolom {column_letter} ({scope_text}). Barcode ditolak."
        return True, f"Barcode tidak ditemukan di database Excel kolom {column_letter} ({scope_text}); valid."

    def process_scan(self):
        if not self.running or self._measuring:
            return

        code = self.scan_input.text().strip()
        self.scan_input.clear()
        self._process_code(code)

    def _process_code(self, code, replay=False):
        """Proses satu scan. replay=True: scan yang diingat Step terkunci diputar ulang (bukan ketikan operator)."""
        if not self.config.get("steps"):
            return

        steps = self.config["steps"]
        # Pastikan indeks step masih valid jika konfigurasi berubah
        self.current_step = min(self.current_step, len(steps) - 1)
        step = steps[self.current_step]

        if not replay and self._ng_hold:  # mode "Langsung NG": hasil NG tetap tampil; Enter kosong TIDAK mengulang apa pun
            step = steps[self._first_open_step(self.current_step)]  # r19: Step terkunci tidak menunggu scan
            if step.get("input_type") == "instrument":
                if self._ng_hold_wait:
                    self._leave_ng_hold()
                    self._schedule_auto()
                self.scan_input.setFocus()
                return
            if not code:
                return
            self._leave_ng_hold()

        if not replay:
            # r19: scan manusia tidak boleh masuk ke Step terkunci; isi dulu Step terkunci dari scan yang diingat.
            for _ in range(len(steps)):
                if not self._lock_pending():
                    break
                if not self._lock_replay():
                    return  # scan yang diingat tidak lolos lagi: kunci dilepas, scan ini tidak dipakai
            self.current_step = min(self.current_step, len(steps) - 1)
            step = steps[self.current_step]

        if step.get("input_type") == "instrument":
            # Step otomatis: isi scan diabaikan. Enter di kotak kosong = ulangi pengukuran setelah NG.
            if not code and self._auto_ng:
                self._schedule_auto()  # ulangi manual (jumlah ulang otomatis dimulai dari awal)
            elif not code and self._auto_wait_ok:
                self._auto_wait_ok = False
                self.advance_step()
            self.scan_input.setFocus()
            return

        if not code:
            return

        if not self.ensure_ip_link():
            self.scan_input.setFocus()
            return

        remark_col = self.table.columnCount() - 1

        # STEP OPERATOR
        if step.get("input_type") == "operator":
            operator = self.get_operators().get(code)

            if operator is None:
                self.put(self.current_step, remark_col, "NG")
                error_message = "ID operator tidak terdaftar. Silakan scan ulang."
                operators_path = resolve_operators_path(self.config.get("operators_file", ""))
                if not operators_path.exists():
                    error_message = (
                        f"File operator tidak ditemukan: {operators_path}\n"
                        "Buka 'Tambah Operator' untuk memilih atau membuat file operator."
                    )
                self.message.setText(error_message)
                self.row_status[self.current_step] = "ng"
                self.highlight_step()
                self.scan_input.setFocus()
                return

            self.current_operator = operator
            self.cycle_operator_code = code
            self.cycle_operator_name = operator
            if self.cycle_started_at is None:
                self.cycle_started_at = datetime.now()

            # Keep the process-step description unchanged. Data columns are configured
            # per group: use "Seluruh barcode" for the scanned ID and "Nama operator"
            # for the operator's registered name (e.g. Data 1 and Data 4).
            for col in range(2, remark_col):
                self.put(self.current_step, col, "")
            instrument_ng = None
            last_index = -1
            for index, group in enumerate(step.get("groups", [])):
                last_index = index
                mode = group.get("mode", "length")
                if mode in INSTRUMENT_MODES:
                    result = self._measure(group)
                    if index + 2 < remark_col:
                        self.put(self.current_step, index + 2, result.text)
                    if not result.ok:
                        instrument_ng = (group, result)
                        break
                    continue
                if mode == "operator_name":
                    value = operator
                elif mode == "all":
                    value = code
                else:
                    start = max(0, int_or(group.get("start", 1), 1) - 1)
                    length = max(0, int_or(group.get("length", 1), 1))
                    value = code[start:start + length]
                column = index + 2
                if column < remark_col:
                    self.put(self.current_step, column, value)
            if instrument_ng is not None:
                with self._alert_batch():
                    failures = self._run_always_groups(step.get("groups", []), last_index + 1, remark_col)
                    ng_step = self.current_step
                    note = self._cleanup_text(failures) + self._psu_off_on_ng(ng_step)
                self._instrument_ng(instrument_ng[0], instrument_ng[1], remark_col, step=ng_step, note=note)
                if self._ng_end(ng_step):
                    self._end_ng_cycle(ng_step)
                return
            self.put(self.current_step, remark_col, "OK")
            self.row_status[self.current_step] = "ok"
            self.message.setText(step.get("name_after", ""))
            self._lock_store(self.current_step, code, operator)
            self.advance_step()
            self.scan_input.setFocus()
            return

        # STEP BARCODE / INPUT DATA
        groups = step.get("groups", [])
        valid = True

        # Bersihkan data sebelumnya pada baris step aktif
        self._forget_inst_values(self.current_step)
        for col in range(2, remark_col):
            self.put(self.current_step, col, "")

        validation_message = ""
        popup_error = False
        judge_ok_text = "OK"
        judge_ng_text = "NG"
        last_index = -1
        ng_from_instrument = False
        for index, group in enumerate(groups):
            last_index = index
            if group.get("mode") in INSTRUMENT_MODES:
                # Data instrumen dijalankan saat barcode step ini dipindai, berurutan dengan Data lain.
                result = self._measure(group)
                self._record_inst(self.current_step, index, result)
                if index + 2 < remark_col:
                    self.put(self.current_step, index + 2, result.text)
                if not result.ok:
                    valid = False
                    ng_from_instrument = True
                    judge_ng_text = group.get("judge_ng", "NG") or "NG"
                    validation_message = result.message
                    popup_error = result.popup
                    break
                judge_ok_text = group.get("judge_ok", "OK") or "OK"
                continue
            if group.get("mode") == "all":
                value = code
            else:
                start = max(0, int_or(group.get("start", 1), 1) - 1)
                length = max(0, int_or(group.get("length", 1), 1))
                value = code[start:start + length]

            column = index + 2
            if column < remark_col:
                self.put(self.current_step, column, value)

            # Setiap jenis validasi diperiksa terpisah dan memiliki pesan error sendiri.
            if group.get("excel_enabled", group.get("validate", False) and group.get("source") == "excel"):
                try:
                    group_valid, _detail = self.validate_xlsx_group(group, value)
                except Exception as error:
                    group_valid, _detail = False, f"Gagal memvalidasi Excel: {error}"
                if not group_valid:
                    valid = False
                    judge_ng_text = group.get("judge_ng", "NG") or "NG"
                    validation_message = group.get("excel_error", "").strip() or _detail
                    popup_error = bool(group.get("excel_popup", False))
                    break

            if group.get("char_enabled", False):
                char_start = max(1, int_or(group.get("char_start", 1), 1))
                char_length = max(1, int_or(group.get("char_length", 1), 1))
                expected_chars = str(group.get("char_expected", ""))
                actual_chars = code[char_start - 1:char_start - 1 + char_length]
                if len(actual_chars) != char_length or actual_chars != expected_chars:
                    valid = False
                    judge_ng_text = group.get("judge_ng", "NG") or "NG"
                    validation_message = group.get("char_error", "").strip() or (
                        f"Karakter ke-{char_start} sampai ke-{char_start + char_length - 1} harus {expected_chars}."
                    )
                    popup_error = bool(group.get("char_popup", False))
                    break

            if group.get("unique", False):
                normalized_value = code.strip().upper()
                if normalized_value and normalized_value in self._cycle_seen_values:
                    valid = False
                    judge_ng_text = group.get("judge_ng", "NG") or "NG"
                    validation_message = group.get("unique_error", "").strip() or (
                        f"Data {group.get('name', index + 1)} duplikat; barcode sudah pernah dipindai pada siklus ini."
                    )
                    popup_error = bool(group.get("unique_popup", False))
                    break

            judge_ok_text = group.get("judge_ok", "OK") or "OK"

        if not valid:
            with self._alert_batch():
                failures = self._run_always_groups(groups, last_index + 1, remark_col)  # aksi pembersih tetap jalan
                ng_step = self.current_step
                self.put(ng_step, remark_col, judge_ng_text)
                display_error = validation_message or "Input NG. Periksa data dan silakan scan ulang."
                display_error += self._cleanup_text(failures)
                self.row_status[ng_step] = "ng"
                self._mark_cycle_ng(judge_ng_text)
                if ng_from_instrument:
                    display_error += self._psu_off_on_ng(ng_step)
            self.message.setText(display_error)
            self.highlight_step()
            if popup_error:
                QMessageBox.warning(self, "Data tidak valid", display_error)
            if self._ng_end(ng_step):
                self.cycle_product_codes[self.current_step] = code  # kode yang ditolak ikut tercatat di baris NG CSV
                self._end_ng_cycle(ng_step)
                return
            self.scan_input.setFocus()
            return

        # Catat nilai unik hanya setelah seluruh validasi pada Step ini berhasil.
        for index, group in enumerate(groups):
            if group.get("unique", False) and group.get("mode") not in INSTRUMENT_MODES:
                unique_value = code.strip().upper()
                if unique_value:
                    self._cycle_seen_values.add(unique_value)

        self.put(self.current_step, remark_col, judge_ok_text)
        self.row_status[self.current_step] = "ok"
        self.message.setText(step.get("name_after", ""))
        self.put(self.current_step, 1, step.get("name_after", ""))
        if self.cycle_started_at is None:
            self.cycle_started_at = datetime.now()
        self.cycle_product_codes[self.current_step] = code

        # Setiap input hanya diproses satu kali.
        self._lock_store(self.current_step, code, code)
        self.advance_step()
        self.scan_input.setFocus()

    def _end_ng_cycle(self, ng_step):
        """Mode "Langsung NG": Step NG/ERR mengakhiri siklus. Pembersih sudah dijalankan oleh jalur NG yang sama dengan mode ulang.
        Total +1 (NG sudah dihitung saat NG pertama; OK+NG = Total), baris NG merah dan pesannya TETAP tampil sampai scan berikutnya,
        siklus tidak diulang, lalu program kembali ke Step awal. Baris NG ditulis ke CSV hanya bila Hasil Tes memakai Judge; .dat tidak ditulis."""
        self._auto_gen += 1
        self._auto_scheduled = self._auto_ng = self._auto_wait_ok = False
        completed_at = datetime.now()
        self.total += 1
        ng_text = self._cycle_ng_text
        self._cycle_ng = False
        self._save_session()
        saving = self.config.get("saving")
        if isinstance(saving, dict) and saving.get("enabled") and saving.get("result_source") == "judge":
            self.save_completed_cycle(completed_at, ng_text)
        self._psu_session_step = None
        steps = self.config.get("steps", [])
        self._ng_hold_wait = bool(steps) and steps[self._first_open_step(0)].get("input_type") == "instrument"  # r19: lewati Step terkunci
        self._ng_hold = True
        text = self.message.text()
        tail = "Siklus diakhiri NG. Tekan Enter untuk uji berikutnya." if self._ng_hold_wait else "Siklus diakhiri NG. Scan produk berikutnya."
        self.message.setText(f"NG: {self._step_ref(ng_step)}\n{text}\n{tail}")
        self._set_message_style(True)
        self.current_step = 0
        self.current_operator = ""
        self.cycle_started_at = None
        self.cycle_operator_code = self.cycle_operator_name = ""
        self.cycle_product_codes = {}
        self._cycle_seen_values = set()
        self._update_counts()
        self.highlight_step()
        self.update_controls()
        self.scan_input.setFocus()

    def _leave_ng_hold(self):
        """Scan/Enter berikutnya setelah NG: bersihkan tabel NG dan mulai siklus baru dari Step awal."""
        self._ng_hold = self._ng_hold_wait = False
        self.clear_cycle_data()
        self._set_message_style(False)
        self.show_step_message()

    def advance_step(self):
        steps = self.config.get("steps", [])
        total_steps = len(steps)

        if total_steps == 0:
            self.current_step = 0
            return

        # Jika masih ada step berikutnya, pindah tanpa menambah Total.
        if self.current_step < total_steps - 1:
            self.current_step += 1
            self.show_step_message()
            self.highlight_step()
            self._schedule_auto()
            return

        # Hanya input valid pada step terakhir yang menyelesaikan satu siklus.
        completed_at = datetime.now()
        self.total += 1
        had_ng = self._cycle_ng
        if not had_ng:
            self.ok_count += 1
        self._cycle_ng = False
        self._save_session()
        self.save_completed_cycle(completed_at, self._cycle_ng_text if had_ng else None)
        self.save_dat_cycle(had_ng)  # r20: filter OK/NG/Semua; siklus yang berakhir NG ("Langsung NG") tidak pernah sampai sini, jadi .dat hanya memuat siklus yang selesai

        # Tampilkan siklus selesai (semua step hijau) selagi pop up tampil, baru reset.
        self._update_counts()
        self.highlight_step()
        end_popup = self.config.get("end_popup")
        if isinstance(end_popup, dict) and end_popup.get("enabled"):
            QMessageBox.information(
                self, "Sequence selesai",
                str(end_popup.get("message") or "").strip() or "Data telah tersimpan."
            )

        self.current_step = 0
        self.current_operator = ""
        self.cycle_started_at = None
        self.cycle_operator_code = ""
        self.cycle_operator_name = ""
        self.cycle_product_codes = {}
        self._cycle_seen_values = set()
        self.clear_cycle_data()
        self.refresh_table()
        self.show_step_message()
        self._schedule_auto(300)


    def get_filename_data_value(self, source):
        """Return the selected extracted data value for a filename component."""
        try:
            _, _, step_part, _, group_part = source.split("_")
            step_index = int(step_part) - 1
            group_index = int(group_part) - 1
            step = self.config.get("steps", [])[step_index]
            group = step.get("groups", [])[group_index]
            scanned_code = self.cycle_product_codes.get(step_index, "")
            mode = group.get("mode", "all")
            if mode in INSTRUMENT_MODES:
                return ""  # nilai instrumen tidak dipakai untuk nama file
            if mode == "operator_name":
                return self.cycle_operator_name
            if mode == "all":
                return scanned_code
            start = max(0, int_or(group.get("start", 1), 1) - 1)
            length = max(0, int_or(group.get("length", 1), 1))
            return scanned_code[start:start + length]
        except (ValueError, IndexError, KeyError, TypeError, AttributeError):
            return ""

    def save_dat_cycle(self, had_ng=False):
        """Tambahkan barcode lengkap sequence ini ke file .dat (satu kolom, ke bawah).
        Baris pertama = nama file, hanya ditulis saat file baru/kosong.
        r20: dat_saving.filter = "ok" (hanya siklus OK), "ng" (hanya siklus yang selesai dengan NG), selain itu semua siklus (bawaan)."""
        dat = self.config.get("dat_saving")
        if not isinstance(dat, dict) or not dat.get("enabled"):
            return
        only = dat.get("filter")
        if (only == "ok" and had_ng) or (only == "ng" and not had_ng):
            return

        # Barcode lengkap dari step barcode yang punya Data ber-mode "Seluruh barcode".
        lines = []
        for index, step in enumerate(self.config.get("steps", [])):
            if step.get("input_type") == "operator":
                continue
            if not any(group.get("mode") == "all" for group in step.get("groups", [])):
                continue
            lines.append(str(self.cycle_product_codes.get(index, "")))
        if not lines:
            return

        name = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", str(dat.get("filename", "")).strip())
        if name.lower().endswith(".dat"):
            name = name[:-4]
        name = name.strip(" .") or "hasil_pengujian"

        folder = Path(str(dat.get("destination", ""))).expanduser()
        if not folder.is_dir():
            QMessageBox.critical(
                self, "Gagal menyimpan .dat",
                f"Folder tujuan .dat tidak ditemukan:\n{folder}\nData siklus ini tidak tersimpan ke file .dat."
            )
            return

        output_path = folder / safe_file_stem(name, folder, ".dat")
        try:
            needs_header = not output_path.exists() or output_path.stat().st_size == 0
            text = ""
            if not needs_header:
                with output_path.open("rb") as existing:
                    existing.seek(-1, os.SEEK_END)
                    if existing.read(1) not in (b"\n", b"\r"):
                        text += "\r\n"  # file lama tanpa baris baru di akhir
            if needs_header:
                text += name + "\r\n"
            text += "".join(line + "\r\n" for line in lines)
            with output_path.open("a", newline="", encoding="utf-8") as file:
                file.write(text)
        except OSError as exc:
            QMessageBox.critical(
                self, "Gagal menyimpan .dat",
                f"Data siklus selesai, tetapi file .dat tidak dapat ditulis:\n{output_path}\n{exc}"
            )

    def save_completed_cycle(self, completed_at, ng_text=None):
        """Tulis satu baris CSV. ng_text: teks Judge NG bila siklus ini NG; dipakai di kolom Hasil Tes hanya bila
        saving.result_source = "judge" (bawaan: teks tetap result_text)."""
        saving = self.config.get("saving", {})
        if not saving.get("enabled", False):
            return

        targets = saving.get("targets")
        if not targets:
            # Compatibility with older single-file configurations.
            targets = [{
                "destination": saving.get("destination", ""),
                "filename": saving.get("filename", "hasil_pengujian.csv"),
                "date_prefix": saving.get("date_prefix", False),
            }]

        start_time = self.cycle_started_at or completed_at
        values = {
            "no": self.total,
            "hasil_tes": (ng_text if (ng_text is not None and saving.get("result_source") == "judge") else saving.get("result_text", "OK")),
            "waktu_mulai": start_time.strftime("%Y-%m-%d %H:%M:%S"),
            "kode_pekerja": self.cycle_operator_code,
            "nama_pekerja": self.cycle_operator_name,
            "lini": saving.get("line", ""),
            "waktu_berakhir": completed_at.strftime("%Y-%m-%d %H:%M:%S"),
        }
        for number, step_index in enumerate(
            [i for i, step in enumerate(self.config.get("steps", []))
             if step.get("input_type") == "barcode"], start=1
        ):
            values[f"kode_produk_{number}"] = self.cycle_product_codes.get(step_index, "")
        inst_labels = {}  # kolom nilai instrumen (nilai_step_S_group_G): hanya ada bila config memilihnya
        for step_no, step in enumerate(self.config.get("steps", []), start=1):
            for group_no, group in enumerate(step.get("groups", []), start=1):
                if group.get("mode") in INSTRUMENT_MODES:
                    key = f"nilai_step_{step_no}_group_{group_no}"
                    values[key] = self.cycle_inst_values.get((step_no - 1, group_no - 1), "")
                    inst_labels[key] = str(group.get("name", "")).strip() or f"Data {group_no} (Step {step_no})"

        create_labels = {}  # data Create: nilai tetap yang dibuat user (kolom CSV hanya bila dipilih di config)
        for number, item in enumerate(create_items(self.config), start=1):
            key = "create_" + item["id"]
            values[key] = item["value"]
            create_labels[key] = item["name"] or f"Data Create {number}"

        labels = {
            "no": "No", "hasil_tes": "Hasil Tes",
            "waktu_mulai": "Waktu tes dimulai",
            "kode_pekerja": "Kode Pekerja", "nama_pekerja": "Nama Pekerja",
            "lini": "Lini", "waktu_berakhir": "Waktu tes berakhir",
        }
        today_prefix = completed_at.strftime("%d%m%Y")
        for target in targets:
            columns = target.get("columns", saving.get("columns", []))
            if not columns:  # kolom kosong = semua kolom LAMA (nilai instrumen hanya bila dipilih)
                columns = [k for k in values if not k.startswith(("nilai_step_", "create_"))]
            headers = []
            row = []
            for key in columns:
                if key.startswith("kode_produk_"):
                    number = key.rsplit("_", 1)[-1]
                    default_header = f"Kode produk {number}"
                    header = saving.get("column_names", {}).get(key, default_header)
                elif key in labels:
                    header = saving.get("column_names", {}).get(key, labels[key])
                elif key in inst_labels:
                    header = saving.get("column_names", {}).get(key, inst_labels[key])
                elif key in create_labels:
                    header = saving.get("column_names", {}).get(key, create_labels[key])
                else:
                    continue
                headers.append(header)
                row.append(values.get(key, ""))
            if not headers:
                continue
            folder = Path(target.get("destination", "")).expanduser()
            # Build filename as: part1_part2 + free text.
            # An underscore is used only between part 1 and part 2 when both exist.
            # Free text is appended exactly as entered, so users may add their own underscore
            # and may also leave the field empty.
            filename_components = []
            for part_number, part_key in enumerate(("filename_part1", "filename_part2"), start=1):
                part_value = ""
                part_type = target.get(part_key, "none")
                if part_type == "date":
                    part_value = today_prefix
                elif part_type == "data":
                    source = target.get(f"filename_data{part_number}", "")
                    source_value = self.get_filename_data_value(source)
                    if source_value:
                        part_value = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", str(source_value)).strip(" ._")
                filename_components.append(part_value)

            part1, part2 = filename_components
            if part1 and part2:
                filename = f"{part1}_{part2}"
            else:
                filename = part1 or part2

            free_text = (target.get("filename_text") or "").strip()
            filename += ILLEGAL_NAME_CHARS.sub("_", free_text)
            # Keep a usable filename if all three configurable components are empty.
            filename = filename or "hasil_pengujian"
            filename = safe_file_stem(filename, folder, ".csv")

            if not folder.is_dir():
                QMessageBox.critical(
                    self, "Gagal menyimpan data",
                    f"Folder tujuan tidak ditemukan:\n{folder}\nData siklus ini tidak tersimpan ke tujuan tersebut."
                )
                continue

            output_path = folder / filename
            try:
                needs_header = not output_path.exists() or output_path.stat().st_size == 0
                if not needs_header:
                    with output_path.open("r", newline="", encoding="utf-8-sig") as existing_file:
                        existing_rows = csv.reader(existing_file)
                        existing_header = next(existing_rows, [])
                    # Remove the legacy title-only row from older versions, then write a clean CSV header.
                    if existing_header == ["hasil_pengujian"]:
                        needs_header = True
                        output_path.write_text("", encoding="utf-8-sig")
                    elif existing_header != headers:
                        clean_existing = [h.strip() for h in existing_header]
                        clean_new = [h.strip() for h in headers]
                        if sorted(clean_existing) == sorted(clean_new):
                            # Kolom sama, hanya urutan berbeda: susun data mengikuti
                            # urutan header yang sudah ada di file.
                            by_name = dict(zip(clean_new, row))
                            row = [by_name[h] for h in clean_existing]
                        else:
                            missing = [h for h in clean_existing if h not in clean_new]
                            extra = [h for h in clean_new if h not in clean_existing]
                            QMessageBox.critical(
                                self, "Kolom CSV berbeda",
                                f"Kolom konfigurasi berbeda dari header file:\n{output_path}\n\n"
                                f"Ada di file, tidak ada di konfigurasi: {', '.join(missing) or '-'}\n"
                                f"Ada di konfigurasi, tidak ada di file: {', '.join(extra) or '-'}\n\n"
                                "Samakan nama kolom di Edit Program, atau gunakan nama file baru."
                            )
                            continue
                with output_path.open("a", newline="", encoding="utf-8-sig") as file:
                    writer = csv.writer(file)
                    if needs_header:
                        writer.writerow(headers)
                    writer.writerow(row)
            except OSError as exc:
                QMessageBox.critical(
                    self, "Gagal menyimpan data",
                    f"Data siklus selesai, tetapi file tidak dapat ditulis:\n{output_path}\n{exc}"
                )

    def manage_operators(self):
        password, accepted = QInputDialog.getText(
            self, "Autentikasi Tambah Operator",
            "Masukkan password untuk membuka Tambah Operator:", QLineEdit.Password
        )
        if not accepted:
            return
        if password != PASSWORD_TAMBAH_OPERATOR:
            QMessageBox.warning(self, "Password salah", "Password tidak sesuai. Menu Tambah Operator tidak dibuka.")
            return
        path = resolve_operators_path(self.config.get("operators_file", ""))
        operators, error = read_operators_file(path)
        if error:
            QMessageBox.warning(
                self, "File operator tidak bisa dibaca",
                f"{path}\n\n{error}\n\nTabel dibuka kosong. Pilih file lain, atau Simpan untuk menimpa file ini."
            )
        dialog = OperatorDialog(operators, str(path), self)
        if dialog.exec() == QDialog.Accepted:
            new_path = resolve_operators_path(dialog.operators_file)
            if not write_operators_file(new_path, dialog.operators):
                return
            self.config["operators_file"] = "" if new_path == DEFAULT_OPERATORS_FILE else dialog.operators_file
            save_json(CONFIG_FILE, self.config)
            self._operators_path = None  # paksa baca ulang pada scan berikutnya
            QMessageBox.information(
                self, "Berhasil",
                f"{len(dialog.operators)} operator disimpan ke:\n{new_path}"
            )

    def reset_visa_connections(self):
        """Tombol "Reset VISA" (hanya saat program berhenti). Output PSU yang ON dimatikan hanya setelah user menyetujui."""
        if self.running or self._measuring:
            return
        allow = False
        if self.hub.psu_on:
            answer = QMessageBox.question(self, "Reset VISA", "Output power supply sedang ON. Reset VISA akan MEMATIKAN output "
                                          "itu lebih dulu. Lanjutkan?", QMessageBox.Yes | QMessageBox.No, QMessageBox.No)
            if answer != QMessageBox.Yes:
                return
            allow = True
        ok, results = self.hub.reset_visa(psu_off_ok=allow)
        title, text = format_visa_reset(ok, results)
        (QMessageBox.information if ok else QMessageBox.warning)(self, title, text)
        self.update_controls()

    def edit_program(self):
        password, accepted = QInputDialog.getText(
            self,
            "Autentikasi Edit Program",
            "Masukkan password untuk membuka Edit Program:",
            QLineEdit.Password,
        )
        if not accepted:
            return
        if password != PASSWORD_EDIT_PROGRAM:
            QMessageBox.warning(self, "Password salah", "Password tidak sesuai. Edit Program tidak dibuka.")
            return
        dialog = EditProgramDialog(self.config, self)
        if dialog.exec() == QDialog.Accepted:
            self.config = dialog.get_config()
            self.hub.configure(self.config.get("devices"))
            self._update_device_indicators()
            self._auto_ng = False
            self._ip_ok_until = 0.0
            save_json(CONFIG_FILE, self.config)
            self.title_label.setText(self.config.get("display_title", "BARCODE DATA INPUT"))
            self._lock_clear()  # urutan Step bisa berubah: kunci lama tidak berlaku
            self.current_step = 0
            self.current_operator = ""
            self.cycle_started_at = None
            self.cycle_operator_code = ""
            self.cycle_operator_name = ""
            self.cycle_product_codes = {}
            self._cycle_seen_values = set()
            self.refresh_table()
            self.show_step_message()

    def closeEvent(self, event):
        if self.running:
            QMessageBox.warning(
                self,
                "Program masih berjalan",
                "Tekan Stop sebelum menutup program."
            )
            event.ignore()
            return

        self._save_session()
        self.hub.close()
        event.accept()
