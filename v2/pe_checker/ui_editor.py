"""PE Checker v2 - modul ui_editor (kode dipindah apa adanya dari PE_Checker_v2.py r16)."""
import os
import json
import re
import time
from datetime import datetime
from pathlib import Path
from openpyxl.utils.cell import column_index_from_string
from PySide6.QtCore import Qt, QTimer
from PySide6.QtGui import QColor, QKeySequence, QShortcut
from PySide6.QtWidgets import QApplication, QWidget, QVBoxLayout, QHBoxLayout, QLabel, QLineEdit, QTableWidget, QTableWidgetItem, QHeaderView, QDialog, QSpinBox, QComboBox, QCheckBox, QGroupBox, QScrollArea, QFileDialog, QTabWidget, QSplitter, QListWidget, QListWidgetItem, QStackedWidget, QToolButton, QSizePolicy, QMenu, QWidgetAction, QDoubleSpinBox, QPlainTextEdit, QMessageBox
from .config import DMM_RESOLUTION_FUNCS, INSTRUMENT_MODES, MAX_UNATTENDED_RETRY_MS, PSU_MAX_I, PSU_MAX_V, check_ip_connection, normalize_devices, parse_limit, psu_limit_problem
from .instruments import format_visa_reset, InstrumentHub, dmm_range_ok, visa_diagnosis_text
from .ui_widgets import APP_QSS, BAD_FILENAME_CHARS, Button, FS_TTL, Form, MAX_GROUPS, MAX_STEPS
from .step_model import MAX_TABLE_COLS, create_items, default_group, default_step, export_group, group_modes, normalize_group, normalize_step, repolish, table_layout, truncation_info, workbook_sheetnames
from .ui_parts import CsvRemap, Fold, StepDelegate, StepListWidget
from .ui_group import GroupCard

class StepEditor(QWidget):
    """Editor untuk SATU step terpilih (hanya ini yang dibuat, bukan semua step)."""

    def __init__(self, dlg, index):
        super().__init__()
        self.dlg, self.index = dlg, index
        self.step = dlg.steps[index]
        self.cards = []
        step = self.step
        root = QVBoxLayout(self)
        root.setContentsMargins(4, 4, 12, 4)
        form = Form(label_width=180)
        self.before = QLineEdit(step["name_before"])
        self.after = QLineEdit(step["name_after"])
        self.message = QLineEdit(step["message_before"])
        self.message.setPlaceholderText("Kosong = pesan scan default")
        self.kind = QComboBox()
        self.kind.addItem("Operator ID", "operator")
        self.kind.addItem("Barcode produk", "barcode")
        self.kind.addItem("Instrumen (otomatis)", "instrument")
        self.kind.setCurrentIndex(max(0, self.kind.findData(step["input_type"])))
        form.addRow("Nama sebelum scan", self.before)
        form.addRow("Nama sesudah scan", self.after)
        form.addRow("Jenis input", self.kind)
        self.hidden = QCheckBox("Sembunyikan Step ini dari tabel (tetap dijalankan, lompat otomatis)")
        self.hidden.setChecked(bool(step.get("hidden")))
        self.hidden_note = QLabel()
        self.hidden_note.setWordWrap(True)
        form.addRow(self.hidden)
        form.addRow(self.hidden_note)
        self.lock = QCheckBox("Kunci Step ini (ingat scan pertama sampai Stop)")
        self.lock.setChecked(bool(step.get("lock")))
        self.lock.setToolTip("Untuk Step scan yang nilainya sama selama satu shift, mis. Operator ID. Setelah scan pertama OK, siklus berikutnya "
                             "mengisi Step ini sendiri dengan scan yang sama (nama tetap tampil). Tekan Stop atau tutup program: kunci dilepas "
                             "dan Step minta scan lagi. Tidak disimpan ke file.")
        self.lock_note = QLabel()
        self.lock_note.setWordWrap(True)
        form.addRow(self.lock)
        form.addRow(self.lock_note)
        self.on_ng = QComboBox()
        self.on_ng.addItem("Ulangi (tunggu Enter)", "retry")
        self.on_ng.addItem("Langsung NG (akhiri siklus, kembali ke awal)", "end")
        self.on_ng.setCurrentIndex(max(0, self.on_ng.findData(step["on_ng"] if step["on_ng"] in ("end", "retry") else "retry")))
        self.on_ng.setToolTip("Perilaku bila Step ini NG atau ERR (setelah 'Ulangi otomatis bila NG' habis, bila diatur). Ulangi: berhenti dan Enter "
                              "mengulang. Langsung NG: siklus diakhiri NG, baris NG tetap tampil sampai scan berikutnya, lalu kembali ke Step awal.")
        form.addRow("Bila NG:", self.on_ng)
        root.addLayout(form)
        self._update_hidden_ui()  # sesudah masuk layout: setVisible pada widget tanpa induk membuka jendela liar
        self._update_lock_ui()
        self.advanced = Fold("Lanjutan")
        self.advanced.set_builder(self._advanced_body)
        self._update_advanced_summary()
        root.addWidget(self.advanced)
        if step["message_before"]:
            self.advanced.set_open(True)
        self.auto_fold = None
        if step["input_type"] == "instrument":
            self.auto_fold = Fold("Opsi pengukuran otomatis", self._build_auto)
            self._update_auto_summary()
            root.addWidget(self.auto_fold)
            self.auto_fold.set_open(True)
        bar = QHBoxLayout()
        self.count = QSpinBox()
        self.count.setRange(0, MAX_GROUPS)
        self.count.setValue(len(step["groups"]))
        expand = Button("Buka semua validasi")
        collapse = Button("Ciutkan semua")
        bar.addWidget(QLabel("Jumlah kelompok data"))
        bar.addWidget(self.count)
        bar.addStretch()
        bar.addWidget(expand)
        bar.addWidget(collapse)
        root.addLayout(bar)
        self.cards_layout = QVBoxLayout()
        self.cards_layout.setSpacing(8)
        root.addLayout(self.cards_layout)
        root.addStretch()
        self._rebuild_cards(open_first=True)
        for widget in (self.before, self.after, self.message):
            widget.textChanged.connect(self._header_changed)
        self.kind.currentIndexChanged.connect(self._kind_changed)
        self.hidden.toggled.connect(self._hidden_toggled)
        self.lock.toggled.connect(self._lock_toggled)
        self.on_ng.currentIndexChanged.connect(self._on_ng_changed)
        self.count.valueChanged.connect(self._count_changed)
        expand.clicked.connect(self.expand_all)
        collapse.clicked.connect(self.collapse_all)

    def _advanced_body(self):
        body = QWidget()
        form = Form(body)
        form.addRow("Pesan sebelum scan", self.message)
        return body

    def _build_auto(self):
        a, w = self.step["auto"], {}
        self._auto_w = w
        body = QWidget()
        f = Form(body)
        w["delay"] = QSpinBox(); w["delay"].setRange(0, 600000); w["delay"].setSuffix(" ms"); w["delay"].setValue(a["delay_ms"])
        w["advance"] = QCheckBox("Maju otomatis bila OK (mati = tunggu Enter)"); w["advance"].setChecked(a["auto_advance"])
        w["retries"] = QSpinBox(); w["retries"].setRange(0, 100); w["retries"].setValue(a["retries"])
        w["retry_delay"] = QSpinBox(); w["retry_delay"].setRange(0, 60000); w["retry_delay"].setSuffix(" ms"); w["retry_delay"].setValue(a["retry_delay_ms"])
        hint = QLabel("Data dijalankan berurutan. Jika satu Data NG, Data berikutnya tidak dijalankan kecuali yang bertanda "
                      "\"Selalu jalankan\" (mis. Output OFF). Setelah ulang otomatis habis, step berhenti NG dan menunggu Enter.")
        hint.setObjectName("hint")
        hint.setWordWrap(True)
        policy = QSizePolicy(QSizePolicy.Ignored, QSizePolicy.Preferred)  # teks panjang jangan melebarkan editor
        policy.setHeightForWidth(True)
        hint.setSizePolicy(policy)
        hint.setMinimumWidth(1)
        f.addRow("Jeda sebelum mulai", w["delay"])
        f.addRow(w["advance"])
        f.addRow("Ulangi otomatis bila NG (kali)", w["retries"])
        f.addRow("Jeda antar ulangan", w["retry_delay"])
        f.addRow(hint)
        self._auto_warn = QLabel("Peringatan: total jeda ulang (kali x jeda) lebih dari 10 menit. Bila output power supply "
                                 "dinyalakan oleh step LAIN, ulang otomatis dihentikan setelah total jeda 10 menit "
                                 "(output dibiarkan menyala selama jeda itu). Simpan tetap bisa dilakukan.")
        self._auto_warn.setStyleSheet("color:#B45309;")
        self._auto_warn.setWordWrap(True)
        warn_policy = QSizePolicy(QSizePolicy.Ignored, QSizePolicy.Preferred)
        warn_policy.setHeightForWidth(True)
        self._auto_warn.setSizePolicy(warn_policy)
        self._auto_warn.setMinimumWidth(1)
        f.addRow(self._auto_warn)
        self._update_auto_warning()
        for widget in (w["delay"], w["retries"], w["retry_delay"]):
            widget.valueChanged.connect(self._auto_changed)
        w["advance"].toggled.connect(self._auto_changed)
        return body

    def _update_auto_warning(self):
        a = self.step["auto"]
        self._auto_warn.setVisible(a["retries"] * a["retry_delay_ms"] > MAX_UNATTENDED_RETRY_MS)

    def _auto_changed(self, *_):
        w, a = self._auto_w, self.step["auto"]
        a.update(delay_ms=w["delay"].value(), auto_advance=w["advance"].isChecked(),
                 retries=w["retries"].value(), retry_delay_ms=w["retry_delay"].value())
        self._update_auto_summary()
        self._update_auto_warning()
        self.dlg.group_changed(self.index)

    def _update_auto_summary(self):
        a = self.step["auto"]
        self.auto_fold.set_summary(f"Jeda {a['delay_ms']} ms · {'maju otomatis' if a['auto_advance'] else 'tunggu Enter'}"
                                   f" · ulang {a['retries']}x")

    def _update_advanced_summary(self):
        text = self.message.text().strip()
        self.advanced.set_summary(f"Pesan: {text}" if text else "Pesan scan default")

    def expand_all(self):
        for card in self.cards:
            card.set_open(True)
            for section in card.sections.values():
                section.set_open(True)

    def collapse_all(self):
        for card in self.cards:
            for section in card.sections.values():
                section.set_open(False)
            card.set_open(False)

    def _rebuild_cards(self, open_first=False):
        self.dlg.purge_fields()
        for card in self.cards:
            card.setParent(None)
            card.deleteLater()
        self.cards = []
        for gi, g in enumerate(self.step["groups"]):
            card = GroupCard(self.dlg, self.index, gi, self.step, g)
            self.cards.append(card)
            self.cards_layout.addWidget(card)
        if open_first and self.cards:
            self.cards[0].set_open(True)
        self.dlg.apply_issues()

    def _header_changed(self, *_):
        s = self.step
        s["name_before"], s["name_after"], s["message_before"] = self.before.text(), self.after.text(), self.message.text()
        self._update_advanced_summary()
        self.dlg.group_changed(self.index)

    def _update_hidden_ui(self, refused=False):
        """Checkbox "Sembunyikan": hanya Step Instrumen otomatis. Pesan inline menjelaskan alasannya."""
        instrument = self.step["input_type"] == "instrument"
        self.hidden.setEnabled(instrument)
        if not instrument:
            self.hidden_note.setStyleSheet("color:#B42318;" if refused else "color:#6B7280;")
            self.hidden_note.setText("Hanya Step Instrumen otomatis yang boleh disembunyikan. Step scan (Operator/Barcode) "
                                     "butuh input manusia, jadi harus tampil di tabel.")
        elif self.step.get("hidden"):
            self.hidden_note.setStyleSheet("color:#6B7280;")
            self.hidden_note.setText("Baris tidak tampil di tabel, tetapi tetap dijalankan. Bila NG atau ERR, baris muncul "
                                     "merah dan program berhenti menunggu Enter seperti biasa.")
        else:
            self.hidden_note.setStyleSheet("")
            self.hidden_note.setText("")
        self.hidden_note.setVisible(bool(self.hidden_note.text()))

    def _update_lock_ui(self):
        """Checkbox "Kunci": hanya Step scan (Operator/Barcode). Catatan bila semua Step scan terkunci (kunci tidak berlaku)."""
        scan = self.step["input_type"] in ("operator", "barcode")
        self.lock.setEnabled(scan)
        note = ""
        if self.step.get("lock") and scan:
            others = [s for s in self.dlg.steps if s is not self.step and s["input_type"] in ("operator", "barcode") and not s.get("lock")]
            if not others:
                note = ("Semua Step scan terkunci, jadi tidak ada scan manusia per siklus: kunci TIDAK berlaku "
                        "(program tetap minta scan). Sisakan minimal satu Step scan tanpa kunci (mis. barcode produk).")
        self.lock_note.setStyleSheet("color:#B42318;")
        self.lock_note.setText(note)
        self.lock_note.setVisible(bool(note))

    def _lock_toggled(self, checked):
        self.dlg.push_undo()
        self.step["lock"] = bool(checked)
        self._update_lock_ui()
        self.dlg.group_changed(self.index)

    def _on_ng_changed(self, *_):
        self.dlg.push_undo()
        self.step["on_ng"] = self.on_ng.currentData()
        self.dlg.group_changed(self.index)

    def _hidden_toggled(self, checked):
        if checked and self.step["input_type"] != "instrument":
            self.hidden.blockSignals(True)
            self.hidden.setChecked(False)  # ditolak
            self.hidden.blockSignals(False)
            self._update_hidden_ui(refused=True)
            return
        self.dlg.push_undo()
        self.step["hidden"] = bool(checked)
        self._update_hidden_ui()
        self.dlg.group_changed(self.index)

    def _kind_changed(self, *_):
        kind = self.kind.currentData()
        before = self.dlg.csv_maps()
        self.dlg.push_undo()
        self.step["input_type"] = kind
        if kind == "instrument":  # kunci hanya untuk Step scan
            self.step["lock"] = False
            self.lock.blockSignals(True)
            self.lock.setChecked(False)
            self.lock.blockSignals(False)
        self._update_lock_ui()
        if kind != "instrument":  # sembunyikan hanya untuk Step Instrumen: dibatalkan otomatis saat jenis berganti
            was_hidden = bool(self.step.get("hidden")) or any(g.get("hidden") for g in self.step["groups"])
            self.step["hidden"] = False
            for g in self.step["groups"]:
                g["hidden"] = False
            self.hidden.blockSignals(True)
            self.hidden.setChecked(False)
            self.hidden.blockSignals(False)
            self._update_hidden_ui(refused=was_hidden)
        else:
            self._update_hidden_ui()
        modes = group_modes(kind)
        for g in self.step["groups"]:
            if g["mode"] not in modes:  # mis. operator_name -> all; mode scan di step otomatis -> multimeter
                g["mode"] = "dmm" if kind == "instrument" else ("all" if g["mode"] == "operator_name" else "length")
        self.dlg.after_kind_change(before)

    def _count_changed(self, value):
        groups = self.step["groups"]
        self.dlg.push_undo(("count", self.step["_id"]))  # perubahan beruntun spinbox = satu langkah undo
        while len(groups) > value:
            groups.pop()
        while len(groups) < value:
            groups.append(normalize_group(default_group(len(groups)), len(groups), self.step["input_type"]))
        self._rebuild_cards()
        for card in self.cards[-1:]:
            card.set_open(True)
        self.dlg.group_changed(self.index, structural=True)


class EditProgramDialog(QDialog):
    def __init__(self, config, parent=None):
        super().__init__(parent)
        self.setWindowTitle("Edit Program")
        self.resize(1180, 760)
        self.setMinimumSize(900, 600)
        self.setSizeGripEnabled(True)
        self.setStyleSheet(APP_QSS)
        self.config = json.loads(json.dumps(config))
        raw_steps = self.config.get("steps", [])
        raw_steps = raw_steps if isinstance(raw_steps, list) else []
        self._truncation = truncation_info(raw_steps)
        self.hub = getattr(parent, "hub", None)
        if not isinstance(self.hub, InstrumentHub):
            self.hub = InstrumentHub(self)  # tanpa jendela utama (mis. tes): thread baru dimulai hanya jika dipakai
        self.devices = normalize_devices(self.config.get("devices"))
        self.dev_w = {}
        self._next_id = 0
        self.steps = [self._with_id(normalize_step(s, i)) for i, s in enumerate(raw_steps[:MAX_STEPS])]
        if not self.steps:
            self.steps = [self._with_id(default_step(0))]
        _global_end = self.config.get("ng_mode") == "end"  # r15: opsi global dipindah ke tiap Step; Step tanpa setelan sendiri mengikutinya
        for _st in self.steps:
            if _st["on_ng"] == "":
                _st["on_ng"] = "end" if _global_end else "retry"
        self.config.pop("ng_mode", None)
        self.create_model = create_items(self.config)               # data Create (daftar global)
        _lay = table_layout(self.config)
        self.layout_titles, self.layout_cols = dict(_lay["titles"]), _lay["cols"]  # judul kolom custom, jumlah kolom Data
        self.issues = {}
        self._fields = {}
        self._fs_cache = {}
        self.fs_checks = 0
        self._undo = None
        self._undo_tag = None
        self._undo_time = 0.0
        self._dirty = False
        self._copied = None
        self._editor = None
        self._current = -1
        self.column_names = {}
        self.target_widgets = []
        self._validate_timer = QTimer(self)
        self._validate_timer.setSingleShot(True)
        self._validate_timer.timeout.connect(self.validate_now)
        self._toast_timer = QTimer(self)
        self._toast_timer.setSingleShot(True)
        self._toast_timer.timeout.connect(self._show_status)

        root = QVBoxLayout(self)
        root.setContentsMargins(0, 0, 0, 8)
        root.setSpacing(6)
        main = QHBoxLayout()
        main.setSpacing(0)
        self.nav = QListWidget()
        self.nav.setObjectName("nav")
        self.nav.setFixedWidth(190)
        for text in ("Step", "Penyimpanan CSV", "File .dat", "Umum", "Data Create", "Tabel Utama (Excel)"):
            self.nav.addItem(text)
        self.stack = QStackedWidget()
        main.addWidget(self.nav)
        main.addWidget(self.stack, 1)
        root.addLayout(main, 1)

        self._build_steps_page()
        self._build_csv_page()
        self._build_dat_page()
        self._build_general_page()
        self._build_create_page()
        self._build_layout_page()

        footer = QHBoxLayout()
        footer.setContentsMargins(12, 0, 12, 0)
        self.toast_label = QLabel()
        self.toast_label.setObjectName("status")
        self.issue_link = Button("Ke masalah pertama ›")
        self.issue_link.setObjectName("link")
        self.issue_link.setCursor(Qt.PointingHandCursor)
        self.issue_link.clicked.connect(self._goto_first_issue)
        self.issue_link.hide()
        self.undo_button = Button("Urungkan perubahan")
        self.undo_button.setToolTip("Membatalkan aksi struktur terakhir (tambah, hapus, geser, tempel, jumlah data). "
                                    "Tidak tersedia setelah kamu mengedit isian.")
        self.undo_button.clicked.connect(self.undo)
        self.undo_button.setEnabled(False)
        self.cancel_button = Button("Batal")
        self.save_button = Button("Simpan Konfigurasi")
        self.save_button.setObjectName("primary")
        self.cancel_button.clicked.connect(self.reject)
        self.save_button.clicked.connect(self.validate_and_accept)
        footer.addWidget(self.toast_label, 1)
        footer.addWidget(self.issue_link)
        footer.addWidget(self.undo_button)
        footer.addWidget(self.cancel_button)
        footer.addWidget(self.save_button)
        root.addLayout(footer)

        self.nav.currentRowChanged.connect(self._page_changed)
        self.nav.setCurrentRow(0)
        self._refresh_list(select=0)
        self.validate_now()
        self._show_status()
        if self._truncation:
            self.toast(self._truncation_text(), bad=True)

    # ------------------------------------------------------------------ util umum
    def _with_id(self, step):
        self._next_id += 1
        step["_id"] = self._next_id
        return step

    def _truncation_text(self):
        shown = "; ".join(self._truncation[:4]) + (f"; dan {len(self._truncation) - 4} lainnya" if len(self._truncation) > 4 else "")
        return f"Peringatan: {shown} akan terpotong jika konfigurasi disimpan."

    def _show_status(self):
        self.toast_label.setProperty("toast", False)
        self.toast_label.setProperty("bad", False)
        repolish(self.toast_label)
        self.toast_label.setText("Ada perubahan belum disimpan" if self._dirty else "Belum ada perubahan")

    def toast(self, text, bad=False):
        self.toast_label.setProperty("toast", True)
        self.toast_label.setProperty("bad", bad)
        repolish(self.toast_label)
        self.toast_label.setText(text)
        self._toast_timer.start(7000)

    def _set_dirty(self):
        if not self._dirty:
            self._dirty = True
            if not self._toast_timer.isActive():
                self._show_status()

    def mark_edited(self, *_):
        """Edit isian: riwayat urungkan dikosongkan supaya tidak memulihkan snapshot lama."""
        self._undo = None
        self._undo_tag = None
        self.undo_button.setEnabled(False)
        self._set_dirty()

    def field(self, key, widget, mark=None):
        """Bungkus widget dengan label error di bawahnya; kotak merah jika key bermasalah."""
        box = QWidget()
        lay = QVBoxLayout(box)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.setSpacing(2)
        label = QLabel()
        label.setObjectName("err")
        label.setSizePolicy(QSizePolicy.Ignored, QSizePolicy.Preferred)
        label.hide()
        lay.addWidget(widget)
        lay.addWidget(label)
        self._fields[key] = (mark or widget, label)
        return box

    def purge_fields(self, step_index=None):
        for key in [k for k in self._fields if k[0] == "step"]:
            del self._fields[key]

    def apply_issues(self):
        for key, (widget, label) in list(self._fields.items()):
            message = self.issues.get(key, "")
            try:
                label.setText(message)
                label.setToolTip(message)
                label.setVisible(bool(message))
                if label.parentWidget() is not None:
                    label.parentWidget().updateGeometry()
                if bool(widget.property("invalid")) != bool(message):
                    widget.setProperty("invalid", bool(message))
                    repolish(widget)
            except RuntimeError:
                del self._fields[key]
        if self._editor is not None:
            for card in self._editor.cards:
                try:
                    card.refresh_badges()
                except RuntimeError:
                    pass

    def schedule_validate(self, *_):
        self._validate_timer.start(350)

    def has_issue(self, si, gi):
        return any(k[0] == "step" and k[1] == si and k[2] == gi for k in self.issues)

    def group_changed(self, step_index, structural=False):
        if structural:
            self._set_dirty()
        else:
            self.mark_edited()
        self._update_item(step_index)
        if step_index == self._current:
            self._update_title()
        self.schedule_validate()

    def push_undo(self, tag=None):
        now = time.monotonic()
        if tag is not None and tag == self._undo_tag and self._undo is not None and now - self._undo_time < 1.5:
            self._undo_time = now  # lanjutan perubahan yang sama: tetap satu langkah undo
            return
        self._undo = {"steps": json.loads(json.dumps(self.steps)), "csv": self._csv_live_state(),
                      "targets": self._live_targets(), "tab": self.targets_tabs.currentIndex(),
                      "current": self._current}
        self._undo_tag, self._undo_time = tag, now
        self.undo_button.setEnabled(True)
        self._set_dirty()

    def undo(self):
        snap = self._undo
        if snap is None:
            return
        self._undo = None
        self._undo_tag = None
        self.undo_button.setEnabled(False)
        self.steps = snap["steps"]
        self._current = max(0, min(snap["current"], len(self.steps) - 1))
        if json.dumps(self._live_targets(), sort_keys=True) != json.dumps(snap["targets"], sort_keys=True):
            self._set_targets(snap["targets"], select=snap["tab"])
        self._after_structure(self._current, state=snap["csv"])
        self.toast("Aksi terakhir diurungkan.")

    def _page_changed(self, row):
        if row < 0:
            return
        if row == 1:
            self._sync_csv_options()
        if row == 5:
            self._refresh_grid()
        self.stack.setCurrentIndex(row)

    @staticmethod
    def _scroll(widget):
        area = QScrollArea()
        area.setWidgetResizable(True)
        area.setWidget(widget)
        return area

    # ------------------------------------------------------------------ halaman Step
    def _build_steps_page(self):
        page = QWidget()
        outer = QVBoxLayout(page)
        outer.setContentsMargins(10, 10, 10, 4)
        self.banner = QLabel()
        self.banner.setObjectName("banner")
        self.banner.setWordWrap(True)
        self.banner.setVisible(bool(self._truncation))
        if self._truncation:
            self.banner.setText(self._truncation_text())
        outer.addWidget(self.banner)
        split = QSplitter(Qt.Horizontal)
        left = QWidget()
        ll = QVBoxLayout(left)
        ll.setContentsMargins(0, 0, 6, 0)
        self.step_search = QLineEdit()
        self.step_search.setPlaceholderText("Cari step (nomor atau nama)…")
        self.step_search.setClearButtonEnabled(True)
        self.step_filter = QComboBox()
        for text, data in (("Semua jenis", "all"), ("Hanya Operator ID", "operator"),
                           ("Hanya Barcode produk", "barcode"), ("Hanya Instrumen (otomatis)", "instrument"),
                           ("Yang bermasalah", "bad")):
            self.step_filter.addItem(text, data)
        self.step_list = StepListWidget()
        self.step_list.setObjectName("steps")
        self.step_list.setToolTip("Seret Step untuk mengubah posisinya (urutan eksekusi mengikuti posisi).")
        self.step_list.step_moved.connect(self.move_step)
        self.step_list.drag_refused.connect(lambda text: self.toast(text, bad=True))
        self.step_list.drag_blocked = self._drag_blocked
        self.step_list.setItemDelegate(StepDelegate(self.step_list))
        self.step_list.setUniformItemSizes(True)
        ll.addWidget(self.step_search)
        ll.addWidget(self.step_filter)
        ll.addWidget(self.step_list, 1)
        row = QHBoxLayout()
        row.setSpacing(4)
        buttons = {}
        for name, text, tip, handler in (
                ("add", "+ Tambah", "Tambah step di akhir", self.add_step),
                ("dup", "Duplikat", "Gandakan step terpilih (Ctrl+D)", self.duplicate_step),
                ("copy", "Salin", "Salin konfigurasi step terpilih (Ctrl+C)", self.copy_step),
                ("paste", "Tempel", "Tempel konfigurasi yang disalin ke step terpilih (Ctrl+V)", self.paste_step)):
            button = Button(text)
            button.setToolTip(tip)
            button.setStyleSheet("padding: 4px 8px;")
            button.clicked.connect(lambda _=False, h=handler: h())
            row.addWidget(button, 1)
            buttons[name] = button
        buttons["paste"].setEnabled(False)
        self.step_buttons = buttons
        more = QToolButton()
        more.setObjectName("more")
        more.setText("⋯")
        more.setToolTip("Hapus step, alat cepat")
        more.setPopupMode(QToolButton.InstantPopup)
        menu = QMenu(more)
        self._del_button = Button("Hapus step ini  (Delete)")
        self._del_button.setFlat(True)
        self._del_button.setStyleSheet("QPushButton { color: #B42318; border: none; text-align: left; padding: 6px 26px; background: transparent; }"
                                       "QPushButton:hover { background: #FDECEA; } QPushButton:disabled { color: #9CA3AF; }")
        del_action = QWidgetAction(menu)
        del_action.setDefaultWidget(self._del_button)
        menu.addAction(del_action)
        self._del_button.clicked.connect(lambda: (menu.close(), self.delete_step()))
        menu.addSeparator()
        tools_action = menu.addAction("Alat cepat: perintah copy step…", self.show_command_tool)
        self.step_actions = {"del": del_action, "tools": tools_action}
        more.setMenu(menu)
        row.addWidget(more)
        ll.addLayout(row)
        # Pintasan hanya saat daftar step terfokus (tidak menimpa Ctrl+C/V di kolom isian).
        self._step_shortcuts = []
        for keys, handler in (("Ctrl+C", self.copy_step), ("Ctrl+V", self.paste_step),
                              ("Ctrl+D", self.duplicate_step), ("Delete", self.delete_step)):
            shortcut = QShortcut(QKeySequence(keys), self.step_list)
            shortcut.setContext(Qt.WidgetShortcut)
            shortcut.setAutoRepeat(False)  # menahan tombol tidak mengulang aksi (hapus/duplikat massal)
            shortcut.activated.connect(handler)
            self._step_shortcuts.append(shortcut)
        self.command_fold = Fold("Alat cepat: perintah copy step")
        cbody = QWidget()
        cl = QVBoxLayout(cbody)
        help_label = QLabel("Contoh: copy step 2 for step 3 to 73  |  copy step 3 to step 10\n"
                            "Rentang tujuan inklusif. Bisa dijalankan berkali-kali.")
        help_label.setObjectName("hint")
        help_label.setWordWrap(True)
        self.step_command_input = QLineEdit()
        self.step_command_input.setPlaceholderText("copy step 2 for step 3 to 73")
        self.step_command_button = Button("Jalankan")
        crow = QHBoxLayout()
        crow.addWidget(self.step_command_input, 1)
        crow.addWidget(self.step_command_button)
        cl.addWidget(help_label)
        cl.addLayout(crow)
        self.command_fold.set_builder(lambda: cbody)
        self.command_fold.setVisible(False)
        self.step_command_button.clicked.connect(self.execute_step_command)
        self.step_command_input.returnPressed.connect(self.execute_step_command)
        ll.addWidget(self.command_fold)
        right = QWidget()
        rl = QVBoxLayout(right)
        rl.setContentsMargins(0, 0, 0, 0)
        rl.setSpacing(4)
        self.editor_title = QLabel()
        self.editor_title.setObjectName("h1")
        self.editor_title.setContentsMargins(8, 2, 8, 2)
        self.editor_area = QScrollArea()
        self.editor_area.setWidgetResizable(True)
        rl.addWidget(self.editor_title)
        rl.addWidget(self.editor_area, 1)
        split.addWidget(left)
        split.addWidget(right)
        split.setStretchFactor(0, 0)
        split.setStretchFactor(1, 1)
        split.setSizes([380, 780])
        left.setMinimumWidth(340)
        outer.addWidget(split, 1)
        self.stack.addWidget(page)
        self.step_search.textChanged.connect(self._apply_filter)
        self.step_filter.currentIndexChanged.connect(self._apply_filter)
        self.step_list.currentRowChanged.connect(self._on_row)

    def show_command_tool(self):
        self.command_fold.setVisible(True)
        self.command_fold.set_open(True)
        self.step_command_input.setFocus()

    def _update_title(self):
        step = self.steps[self._current]
        self.editor_title.setText(f"Step {self._current + 1} — {step['name_before'].strip() or '(tanpa nama)'}")

    def _update_step_buttons(self):
        self._del_button.setEnabled(len(self.steps) > 1)
        self.step_buttons["paste"].setEnabled(self._copied is not None)

    def _step_info(self, i, bad):
        step = self.steps[i]
        groups = step["groups"]
        chips = [(letter, label) for letter, label, key in (("E", "Excel", "excel_enabled"),
                 ("K", "Karakter", "char_enabled"), ("U", "Unik", "unique")) if any(g[key] for g in groups)]
        name = step["name_before"].strip() or "(tanpa nama)"
        tag = {"operator": "Operator", "instrument": "Instrumen"}.get(step["input_type"], "Barcode")
        tip = f"Step {i + 1}: {name}"
        if chips:
            tip += "\nValidasi aktif: " + ", ".join(label for _, label in chips)
        if bad:
            tip += "\nAda isian yang perlu diperbaiki"
        sub = f"{tag} · {len(groups)} data" + (" · Langsung NG" if step.get("on_ng") == "end" else "") + (" · Terkunci" if step.get("lock") else "")
        n_hidden = sum(1 for g in groups if g.get("hidden"))
        if step.get("hidden"):
            sub += " · TERSEMBUNYI di tabel"
            tip += "\nStep ini tersembunyi di tabel utama (tetap dijalankan)."
        elif n_hidden:
            sub += f" · {n_hidden} data tersembunyi"
        if n_hidden:
            tip += f"\n{n_hidden} Data tersembunyi di tabel utama (tetap dijalankan)."
        return {"no": i + 1, "title": name, "sub": sub, "bad": bad,
                "chips": [letter for letter, _ in chips]}, tip

    def _decorate_item(self, item, i, bad):
        info, tip = self._step_info(i, bad)
        item.setData(StepDelegate.ROLE, info)
        item.setText(f"{i + 1}. {info['title']}")
        item.setToolTip(tip)

    def _bad_steps(self):
        return {k[1] for k in self.issues if k[0] == "step"}

    def _update_item(self, i):
        item = self.step_list.item(i)  # baris daftar = nomor step (disembunyikan, tidak dihapus)
        if item is not None:
            self._decorate_item(item, i, i in self._bad_steps())
            self.step_list.update(self.step_list.indexFromItem(item))

    def _refresh_list(self, select=None):
        bad = self._bad_steps()
        self.step_list.blockSignals(True)
        self.step_list.clear()
        for i in range(len(self.steps)):
            item = QListWidgetItem()
            item.setData(Qt.UserRole, i)
            self._decorate_item(item, i, i in bad)
            self.step_list.addItem(item)
        self.step_list.blockSignals(False)
        self._apply_filter()
        if select is not None:
            self._select(select, force=True)

    def _apply_filter(self, *_):
        query = self.step_search.text().strip().lower()
        mode = self.step_filter.currentData()
        bad = self._bad_steps()
        for row in range(self.step_list.count()):
            item = self.step_list.item(row)
            i = item.data(Qt.UserRole)
            step = self.steps[i]
            ok = True
            if query:
                ok = query == str(i + 1) or query in step["name_before"].lower() or query in step["name_after"].lower()
            if ok and mode in ("operator", "barcode", "instrument"):
                ok = step["input_type"] == mode
            if ok and mode == "bad":
                ok = i in bad
            item.setHidden(not ok)

    def _on_row(self, row):
        item = self.step_list.item(row)
        if item is not None:
            self._select(item.data(Qt.UserRole))

    def _select(self, index, force=False):
        index = max(0, min(index, len(self.steps) - 1))
        self.step_list.blockSignals(True)
        self.step_list.setCurrentRow(index)
        self.step_list.blockSignals(False)
        if index == self._current and not force and self._editor is not None:
            return
        self._current = index
        self.refresh_step_editor()

    def refresh_step_editor(self):
        self.purge_fields()
        self._editor = StepEditor(self, self._current)
        old = self.editor_area.takeWidget()
        if old is not None:
            old.deleteLater()
        self.editor_area.setWidget(self._editor)
        self._update_title()
        self._update_step_buttons()
        self.apply_issues()
        self._update_item(self._current)
        self.schedule_validate()

    # ------------------------------------------------------------------ aksi step
    def csv_maps(self):
        """Peta nomor urut -> id step untuk pilihan CSV (sebelum/sesudah aksi struktur)."""
        prod, pos, n = {}, {}, 0
        for i, step in enumerate(self.steps):
            pos[i + 1] = step["_id"]
            if step["input_type"] == "barcode":
                n += 1
                prod[n] = step["_id"]
        return {"prod": prod, "pos": pos, "labels": dict(self.column_options())}

    def _after_structure(self, select, before=None, state=None):
        """Bangun ulang daftar/editor, petakan ulang pilihan CSV; return nomor step lama yang pilihan CSV-nya hilang."""
        self._refresh_list(select=select)
        remap = CsvRemap(before, self.csv_maps()) if before is not None else None
        removed = self._sync_csv_options(state=state, remap=remap)
        self.validate_now()
        if getattr(self, "grid_table", None) is not None:
            self._refresh_grid()
        return removed

    def after_kind_change(self, before):
        self._set_dirty()
        removed = self._sync_csv_options(remap=CsvRemap(before, self.csv_maps()))
        self.refresh_step_editor()
        self.validate_now()
        if getattr(self, "grid_table", None) is not None:
            self._refresh_grid()
        if removed:
            self.toast("Pilihan CSV untuk " + ", ".join(f"Step {n}" for n in removed) + " dihapus (step bukan barcode lagi).", bad=True)

    def _drag_blocked(self):
        if self.step_search.text().strip() or self.step_filter.currentData() != "all":
            return "Hapus pencarian/filter dulu sebelum memindahkan Step (urutan hanya jelas pada daftar penuh)."
        return ""

    def move_step(self, src, dst):
        """Pindahkan Step src ke posisi dst. Urutan eksekusi, nomor di editor, tanda tersembunyi, Data, dan pilihan CSV/.dat
        (terikat id Step) ikut berpindah utuh. Bisa diurungkan."""
        n = len(self.steps)
        if src == dst or not (0 <= src < n and 0 <= dst < n):
            return
        reason = self._drag_blocked()
        if reason:
            self.toast(reason, bad=True)
            return
        before = self.csv_maps()
        self.push_undo()
        step = self.steps.pop(src)
        self.steps.insert(dst, step)
        removed = self._after_structure(dst, before)
        text = f"Step {src + 1} dipindah ke posisi {dst + 1}."
        warn = False
        if self.steps[0]["input_type"] == "instrument":
            text += (" PERHATIAN: Step pertama sekarang Instrumen otomatis; program menjalankannya sendiri saat Start dan "
                     "mengulang siklus terus tanpa scan. Taruh Step scan di posisi 1 bila perlu.")
            warn = True
        if removed:
            text += " " + self._removed_text(removed) + "."
            warn = True
        self.toast(text, bad=warn)

    def add_step(self):
        if len(self.steps) >= MAX_STEPS:
            self.toast(f"Maksimal {MAX_STEPS} step.", bad=True)
            return
        before = self.csv_maps()
        self.push_undo()
        self.steps.append(self._with_id(default_step(len(self.steps))))
        self._after_structure(len(self.steps) - 1, before)
        self.toast(f"Step {len(self.steps)} ditambahkan.")

    def duplicate_step(self):
        if len(self.steps) >= MAX_STEPS:
            self.toast(f"Maksimal {MAX_STEPS} step.", bad=True)
            return
        before = self.csv_maps()
        self.push_undo()
        copy = json.loads(json.dumps(self.steps[self._current]))
        self.steps.insert(self._current + 1, self._with_id(copy))
        self._after_structure(self._current + 1, before)
        self.toast(f"Step {self._current} diduplikat menjadi Step {self._current + 1}.")

    def delete_step(self):
        if len(self.steps) <= 1:
            self.toast("Minimal harus ada 1 step.", bad=True)
            return
        before = self.csv_maps()
        self.push_undo()
        number = self._current + 1
        del self.steps[self._current]
        removed = self._after_structure(min(self._current, len(self.steps) - 1), before)
        text = f"Step {number} dihapus"
        if removed:
            text += ". " + self._removed_text(removed)
        self.toast(text + ". Klik Urungkan perubahan untuk membatalkan (selama belum mengedit isian).", bad=bool(removed))

    def copy_step(self):
        self._copied = json.loads(json.dumps(self.steps[self._current]))
        self.step_buttons["paste"].setEnabled(True)
        self.toast(f"Konfigurasi Step {self._current + 1} disalin. Pilih step tujuan lalu klik Tempel.")

    def paste_step(self):
        if not self._copied:
            self.toast("Belum ada konfigurasi yang disalin. Pilih Salin pada step sumber dulu.", bad=True)
            return
        before = self.csv_maps()
        self.push_undo()
        new = json.loads(json.dumps(self._copied))
        new["_id"] = self.steps[self._current]["_id"]  # slot yang sama: pilihan CSV tetap menunjuk slot ini
        self.steps[self._current] = new
        removed = self._after_structure(self._current, before)
        text = f"Konfigurasi ditempel ke Step {self._current + 1}."
        if removed:
            text += " " + self._removed_text(removed) + "."
        self.toast(text, bad=bool(removed))

    @staticmethod
    def _removed_text(removed):
        return "; ".join(f"Pilihan CSV untuk Step {n} dihapus" for n in removed)

    def execute_step_command(self):
        """Perintah copy step (perilaku sama dengan versi lama), tanpa pop-up."""
        command = self.step_command_input.text().strip()
        pattern = re.compile(
            r"^copy\s+(?:step\s*)?(\d+)\s+"
            r"(?:for\s+step\s+|to\s+(?:step\s*)?)"
            r"(\d+)(?:\s+to\s+(?:step\s*)?(\d+)|\s*-\s*(?:step\s*)?(\d+))?$",
            re.IGNORECASE,
        )
        match = pattern.match(command)
        if not match:
            self.toast("Format perintah tidak dikenali. Contoh: copy step 2 for step 3 to 73", bad=True)
            self.step_command_input.setFocus()
            return
        source = int(match.group(1))
        first_target = int(match.group(2))
        last_target = int(match.group(3) or match.group(4) or first_target)
        total = len(self.steps)
        if source < 1 or source > total or first_target < 1 or last_target < 1 or last_target > total:
            self.toast(f"Nomor Step harus berada antara 1 sampai {total}.", bad=True)
            return
        if last_target < first_target:
            self.toast("Nomor tujuan akhir harus lebih besar atau sama dengan tujuan awal.", bad=True)
            return
        def plain(step):
            return json.dumps({k: v for k, v in step.items() if k != "_id"}, sort_keys=True)
        source_config = json.loads(json.dumps(self.steps[source - 1]))
        if all(plain(self.steps[n - 1]) == plain(source_config) for n in range(first_target, last_target + 1)):
            self.step_command_input.clear()
            self.toast("Tidak ada perubahan: step tujuan sudah sama dengan Step %d." % source)
            return
        before = self.csv_maps()
        self.push_undo()
        for number in range(first_target, last_target + 1):
            new = json.loads(json.dumps(source_config))
            new["_id"] = self.steps[number - 1]["_id"]
            self.steps[number - 1] = new
        self.step_command_input.clear()
        removed = self._after_structure(self._current, before)
        count = last_target - first_target + 1
        text = (f"Step {source} disalin ke Step {first_target}"
                + (f" sampai {last_target}" if last_target != first_target else "") + f" ({count} step).")
        if removed:
            text += " " + self._removed_text(removed) + "."
        self.toast(text, bad=bool(removed))

    # ------------------------------------------------------------------ halaman CSV
    def column_options(self, all_=False):
        """Pilihan kolom CSV. all_=False: tanpa data yang 'disembunyikan dari pilihan'. Sumber: bawaan, 'Dari input Step'
        (kode produk, nilai instrumen) dan 'Dari input Create' (data Create)."""
        barcode_steps = [i for i, step in enumerate(self.steps) if step["input_type"] == "barcode"]
        options = [("no", "No"), ("hasil_tes", "Hasil Tes"), ("waktu_mulai", "Waktu tes dimulai"),
                   ("kode_pekerja", "Kode Pekerja"), ("nama_pekerja", "Nama Pekerja")]
        options += [(f"kode_produk_{n}", f"Kode produk {n} (Step {idx + 1})")
                    for n, idx in enumerate(barcode_steps, start=1)]
        options += self._inst_value_options(all_)  # hasil ukur: setelah kode produk, sebelum Lini dan waktu berakhir
        options += self._create_options(all_)
        options += [("lini", "Lini"), ("waktu_berakhir", "Waktu tes berakhir")]
        return options

    @staticmethod
    def option_kind(key):
        if key.startswith(("kode_produk_", "nilai_step_", "data_step_")):
            return "step"
        return "create" if key.startswith("create_") else "bawaan"

    def _create_options(self, all_=False):
        return [("create_" + it["id"], f"{it['name'] or 'Data Create ' + str(n)} (dari input Create)")
                for n, it in enumerate(self.create_model, start=1) if all_ or not it["hide_choice"]]

    def _inst_default_name(self, key):
        """Nama kolom bawaan = nama Data / data Create (user bebas menggantinya, mis. 'Tegangan LED A')."""
        found = re.fullmatch(r"nilai_step_(\d+)_group_(\d+)", key)
        if found:
            try:
                return self.steps[int(found.group(1)) - 1]["groups"][int(found.group(2)) - 1]["name"].strip() or f"Data {found.group(2)}"
            except (IndexError, KeyError):
                return key
        for n, it in enumerate(self.create_model, start=1):
            if "create_" + it["id"] == key:
                return it["name"] or f"Data Create {n}"
        return key

    def _inst_value_options(self, all_=False):
        """Nilai Data instrumen (DMM, V/A PSU, DIO) yang bisa dipilih sebagai kolom CSV."""
        out = []
        for step_no, step in enumerate(self.steps, start=1):
            for group_no, group in enumerate(step["groups"], start=1):
                if group["mode"] in INSTRUMENT_MODES and (all_ or not group.get("hide_choice")):
                    name = group["name"].strip() or f"Data {group_no}"
                    out.append((f"nilai_step_{step_no}_group_{group_no}", f"{name} (Step {step_no}, Data {group_no}, dari input Step)"))
        return out

    def _data_choices(self, all_=False):
        choices = []
        for step_no, step in enumerate(self.steps, start=1):
            if step["input_type"] != "barcode":
                continue
            for group_no, group in enumerate(step["groups"], start=1):
                if group["mode"] in INSTRUMENT_MODES or (group.get("hide_choice") and not all_):
                    continue  # nilai instrumen tidak dipakai untuk nama file; data yang disembunyikan dari pilihan tidak ditawarkan
                name = group["name"].strip() or f"Data {group_no}"
                choices.append((f"{name} — Data {group_no}, Step {step_no}", f"data_step_{step_no}_group_{group_no}"))
        return choices

    def _target_columns(self, t):
        """Kolom terpilih sebuah file CSV, urut sesuai daftar: yang dicentang + yang terpilih tetapi disembunyikan dari pilihan."""
        checked = {k for k, b in t["column_checks"].items() if b.isChecked()} | set(t.get("hidden_cols", []))
        order = t.get("_order") or list(t["column_checks"])  # urutan daftar saat terakhir dibangun (sebelum aksi struktur)
        return [k for k in order if k in checked] + [k for k in sorted(checked) if k not in order]

    def _build_csv_page(self):
        saving = self.config.get("saving")
        saving = saving if isinstance(saving, dict) else {}
        legacy_filename = saving.get("filename", "hasil_pengujian.csv")
        saved_targets = saving.get("targets")
        if not saved_targets:
            saved_targets = [{
                "destination": saving.get("destination", ""), "filename": legacy_filename,
                "filename_part1": "none", "filename_part2": "none",
                "filename_text": Path(str(legacy_filename)).stem or "hasil_pengujian",
                "date_prefix": saving.get("date_prefix", False),
            }]
        self.saved_targets = [t for t in saved_targets if isinstance(t, dict)] or [{}]
        self._legacy_columns = saving.get("columns", [])
        self._configured_names = saving.get("column_names", {})
        if not isinstance(self._configured_names, dict):
            self._configured_names = {}

        content = QWidget()
        lay = QVBoxLayout(content)
        lay.setContentsMargins(16, 12, 16, 12)
        title = QLabel("Penyimpanan CSV")
        title.setObjectName("h1")
        lay.addWidget(title)
        self.save_enabled = QCheckBox("Simpan hasil setiap siklus selesai")
        self.save_enabled.setChecked(bool(saving.get("enabled", False)))
        lay.addWidget(self.save_enabled)
        self.csv_body = QWidget()
        bl = QVBoxLayout(self.csv_body)
        bl.setContentsMargins(0, 0, 0, 0)
        top = QHBoxLayout()
        self.target_count = QSpinBox()
        self.target_count.setRange(1, 1000)
        self.target_count.setValue(max(1, min(1000, len(self.saved_targets))))
        top.addWidget(QLabel("Jumlah file tujuan"))
        top.addWidget(self.target_count)
        top.addStretch()
        bl.addLayout(top)
        tools = QHBoxLayout()
        tools.setSpacing(6)
        tools.addWidget(QLabel("Pengaturan file aktif:"))
        self.csv_buttons = {}
        for name, text, tip, handler in (
                ("dup", "Duplikat", "Buat file tujuan baru di akhir berisi salinan pengaturan file yang sedang aktif", self.duplicate_target),
                ("copy", "Salin", "Salin pengaturan file yang sedang aktif", self.copy_target),
                ("paste", "Tempel", "Timpa pengaturan file aktif dengan hasil Salin", self.paste_target)):
            button = Button(text)
            button.setToolTip(tip)
            button.clicked.connect(lambda _=False, h=handler: h())
            tools.addWidget(button)
            self.csv_buttons[name] = button
        self.csv_buttons["paste"].setEnabled(False)
        tools.addStretch()
        bl.addLayout(tools)
        self.csv_cmd_fold = Fold("Alat cepat: perintah copy file")
        cmd_body = QWidget()
        cmd_layout = QVBoxLayout(cmd_body)
        cmd_help = QLabel("Contoh: copy file 1 to file 2-5  |  copy file 1 for file 2 to 5  |  copy file 1 to file 3  |  copy 1 to 2-5\n"
                          "Rentang tujuan inklusif; jumlah file tidak berubah.")
        cmd_help.setObjectName("hint")
        cmd_help.setWordWrap(True)
        self.csv_cmd_input = QLineEdit()
        self.csv_cmd_input.setPlaceholderText("copy file 1 to file 2-5")
        self.csv_cmd_button = Button("Jalankan")
        cmd_row = QHBoxLayout()
        cmd_row.addWidget(self.csv_cmd_input, 1)
        cmd_row.addWidget(self.csv_cmd_button)
        self.csv_cmd_status = QLabel()
        self.csv_cmd_status.setObjectName("err")
        self.csv_cmd_status.setWordWrap(True)
        self.csv_cmd_status.hide()
        cmd_layout.addWidget(cmd_help)
        cmd_layout.addLayout(cmd_row)
        cmd_layout.addWidget(self.csv_cmd_status)
        self.csv_cmd_fold.set_builder(lambda: cmd_body)
        self.csv_cmd_button.clicked.connect(self.execute_target_command)
        self.csv_cmd_input.returnPressed.connect(self.execute_target_command)
        bl.addWidget(self.csv_cmd_fold)
        self._target_clip = None
        self.targets_tabs = QTabWidget()
        self.targets_tabs.setMinimumHeight(400)
        bl.addWidget(self.targets_tabs)
        fixed = QGroupBox("Isi tetap")
        fl = Form(fixed, label_width=170)
        self.line_input = QLineEdit(str(saving.get("line", "")))
        self.line_input.setPlaceholderText("contoh: Lini 1")
        self.line_input.setMaximumWidth(320)
        self.result_input = QLineEdit(str(saving.get("result_text", "OK")))
        self.result_input.setPlaceholderText("Contoh: LULUS")
        self.result_input.setMaximumWidth(320)
        fl.addRow("Lini", self.line_input)
        fl.addRow("Isi kolom Hasil Tes", self.field(("csv", "*", "result_text"), self.result_input))
        self.result_source = QComboBox()
        self.result_source.addItem("Teks tetap (seperti sekarang)", "fixed")
        self.result_source.addItem("Dari hasil Judge: teks di atas bila OK, teks Judge NG bila NG", "judge")
        self.result_source.setCurrentIndex(max(0, self.result_source.findData("judge" if saving.get("result_source") == "judge" else "fixed")))
        self.result_source.setToolTip("Dari hasil Judge: siklus OK menulis teks di atas; siklus NG menulis teks 'Judge jika tidak valid' Data yang NG "
                                      "(bawaan NG). Bersama mode 'Langsung NG', siklus NG juga ditulis sebagai baris NG (nilai yang sempat terukur terisi, "
                                      "sisanya kosong). Tanpa opsi ini siklus NG tidak ditulis.")
        fl.addRow("Sumber Hasil Tes", self.result_source)
        self.result_source.currentIndexChanged.connect(self._csv_edited)
        bl.addWidget(fixed)
        self.columns_fold = Fold("Nama kolom CSV (berlaku untuk semua file)")
        cbody = QWidget()
        self.columns_layout = Form(cbody, label_width=170)
        self.columns_fold.set_builder(lambda: cbody)
        bl.addWidget(self.columns_fold)
        bl.addStretch()
        lay.addWidget(self.csv_body, 1)
        self.stack.addWidget(self._scroll(content))
        self.rebuild_targets(initial=True)
        self._csv_enabled_changed(edit=False)
        self.save_enabled.toggled.connect(self._csv_enabled_changed)
        self.target_count.valueChanged.connect(self.rebuild_targets)
        self.line_input.textChanged.connect(self._csv_edited)
        self.result_input.textChanged.connect(self._csv_edited)

    def _csv_edited(self, *_):
        self.mark_edited()
        self.schedule_validate()

    def _csv_enabled_changed(self, *_, edit=True):
        self.csv_body.setEnabled(self.save_enabled.isChecked())
        if edit:
            self.mark_edited()
        self.schedule_validate()

    def _live_targets(self):
        return [{
            "destination": t["destination"].text().strip(),
            "filename": t["filename"].text().strip(),
            "filename_part1": t["filename_part1"].currentData(),
            "filename_part2": t["filename_part2"].currentData(),
            "filename_data1": t["filename_data1"].currentData(),
            "filename_data2": t["filename_data2"].currentData(),
            "filename_text": t["filename_text"].text().strip(),
            "date_prefix": t["date_prefix"].isChecked(),
            "filename_source": t["filename_source"].currentData(),
            "columns": self._target_columns(t),
        } for t in self.target_widgets]

    def _csv_live_state(self):
        """Pilihan CSV saat ini (kolom, data nama file, nama kolom) untuk dipetakan ulang/dipulihkan."""
        targets = []
        for t in self.target_widgets:
            if t.get("_populated"):
                targets.append({"columns": self._target_columns(t),
                                "data1": t["filename_data1"].currentData() or "",
                                "data2": t["filename_data2"].currentData() or ""})
            else:
                old = t["_old"]
                columns = old.get("columns", self._legacy_columns)
                targets.append({"columns": [k for k in columns if isinstance(k, str)] if isinstance(columns, list) else [],
                                "data1": old.get("filename_data1", "") or "", "data2": old.get("filename_data2", "") or ""})
        names = {k: f.text() for k, f in self.column_names.items()}
        for t in self.target_widgets:  # kolom terpilih yang disembunyikan dari pilihan: namanya tetap dibawa
            for k in t.get("hidden_cols", []):
                if k not in names and k in self._configured_names:
                    names[k] = self._configured_names[k]
        return {"targets": targets, "names": names}

    def rebuild_targets(self, *_args, initial=False, targets=None, quiet=False):
        old_targets = targets if targets is not None else self._live_targets()
        if not old_targets:
            old_targets = [dict(item) for item in self.saved_targets]
            for item in old_targets:
                item.setdefault("columns", self._legacy_columns)
        self.targets_tabs.clear()
        self.target_widgets = []
        for key in [k for k in self._fields if k[0] == "csv" and k[1] != "*"]:
            del self._fields[key]
        for index in range(self.target_count.value()):
            old = old_targets[index] if index < len(old_targets) else {
                "destination": old_targets[0].get("destination", "") if old_targets else "",
                "filename": f"hasil_pengujian_{index + 1}.csv" if index else "hasil_pengujian.csv",
                "filename_part1": "none", "filename_part2": "none",
                "filename_text": f"hasil_pengujian_{index + 1}" if index else "hasil_pengujian",
                "date_prefix": False, "filename_source": "", "columns": [],
            }
            self._make_target(index, old)
        self._sync_csv_options()
        if not initial:
            if not quiet:
                self.mark_edited()
            self.schedule_validate()

    # ---- salin/duplikat/tempel/perintah copy antar file tujuan
    _TARGET_CMD = re.compile(
        r"^copy\s+(?:file\s*)?(\d+)\s+(?:for\s+(?:file\s*)?|to\s+(?:file\s*)?)(\d+)"
        r"(?:\s+to\s+(?:file\s*)?(\d+)|\s*-\s*(?:file\s*)?(\d+))?$", re.IGNORECASE)

    def _set_targets(self, targets, select=None):
        """Ganti seluruh file tujuan dengan daftar ini (tanpa menandai sebagai edit isian)."""
        self.target_count.blockSignals(True)
        self.target_count.setValue(len(targets))
        self.target_count.blockSignals(False)
        self.rebuild_targets(targets=targets, quiet=True)
        if select is not None:
            self.targets_tabs.setCurrentIndex(max(0, min(select, len(targets) - 1)))
        self.validate_now()

    def duplicate_target(self):
        live = self._live_targets()
        cur = self.targets_tabs.currentIndex()
        if len(live) >= 1000:
            self.toast("Maksimal 1000 file tujuan.", bad=True)
            return
        self.push_undo()
        new = json.loads(json.dumps(live[cur]))
        # Akhiran unik pada teks nama file supaya salinan tidak menulis ke file yang sama dengan asalnya.
        base, number = new["filename_text"], 2
        while self._target_key(dict(new, filename_text=f"{base}_{number}")) in {self._target_key(t) for t in live}:
            number += 1
        new["filename_text"] = new["filename"] = f"{base}_{number}"
        live.append(new)
        self._set_targets(live, select=len(live) - 1)
        self.toast(f"File {len(live)} dibuat dari File {cur + 1}, cek folder dan nama file")

    @staticmethod
    def _target_key(t):
        """Identitas file keluaran sebuah target: folder + bagian nama file (tanpa membedakan huruf besar/kecil)."""
        folder = os.path.normcase(os.path.normpath(str(Path(t["destination"]).expanduser()))).lower()
        parts = []
        for n in (1, 2):
            kind = t.get(f"filename_part{n}")
            parts.append((kind, (t.get(f"filename_data{n}") or "") if kind == "data" else ""))
        return (folder, tuple(parts), t["filename_text"].strip().lower())

    def _same_file_warning(self):
        groups = {}
        for index, t in enumerate(self._live_targets(), start=1):
            groups.setdefault(self._target_key(t), []).append(index)
        notes = []
        for members in groups.values():
            if len(members) > 1:
                names = (" dan ".join(f"File {i}" for i in members) if len(members) == 2 else
                         "File " + ", ".join(str(i) for i in members[:-1]) + f" dan {members[-1]}")
                notes.append(f"{names} menulis ke file yang sama")
        return "; ".join(notes)

    def copy_target(self):
        cur = self.targets_tabs.currentIndex()
        self._target_clip = {"data": json.loads(json.dumps(self._live_targets()[cur])),
                             "maps": self.csv_maps(), "from": cur + 1}
        self.csv_buttons["paste"].setEnabled(True)
        self.toast(f"Pengaturan File {cur + 1} disalin. Pilih file tujuan lalu klik Tempel.")

    def _remap_target(self, entry, maps):
        """Petakan kolom + data nama file yang tersalin (nomor step saat disalin) ke nomor step sekarang."""
        state, _ = CsvRemap(maps, self.csv_maps()).apply({"targets": [{
            "columns": [k for k in entry["columns"] if isinstance(k, str)],
            "data1": entry.get("filename_data1") or "", "data2": entry.get("filename_data2") or ""}], "names": {}})
        new = json.loads(json.dumps(entry))
        new["columns"], new["filename_data1"], new["filename_data2"] = (
            state["targets"][0]["columns"], state["targets"][0]["data1"], state["targets"][0]["data2"])
        return new

    def paste_target(self):
        clip = self._target_clip
        if not clip:
            self.toast("Belum ada pengaturan yang disalin. Klik Salin pada file sumber dulu.", bad=True)
            return
        cur = self.targets_tabs.currentIndex()
        live = self._live_targets()
        self.push_undo()
        live[cur] = self._remap_target(clip["data"], clip["maps"])
        self._set_targets(live, select=cur)
        self.toast(f"Pengaturan File {clip['from']} ditempel ke File {cur + 1}.")

    def _csv_cmd_message(self, text, bad):
        """bad: True = kesalahan (merah), False = berhasil (hijau), "warn" = berhasil dengan peringatan (oranye)."""
        color = "#B45309" if bad == "warn" else ("#B42318" if bad else "#14532D")
        self.csv_cmd_status.setStyleSheet(f"color:{color};")
        self.csv_cmd_status.setText(text)
        self.csv_cmd_status.setVisible(bool(text))

    def execute_target_command(self):
        """Perintah copy antar file tujuan; kesalahan ditampilkan inline di panel."""
        match = self._TARGET_CMD.match(self.csv_cmd_input.text().strip())
        if not match:
            self._csv_cmd_message("Format tidak dikenali. Contoh: copy file 1 to file 2-5  |  copy 1 to 2-5", True)
            self.csv_cmd_input.setFocus()
            return
        source = int(match.group(1))
        first = int(match.group(2))
        last = int(match.group(3) or match.group(4) or first)
        total = self.target_count.value()
        if source < 1 or source > total or first < 1 or last < 1 or last > total:
            self._csv_cmd_message(f"Nomor file harus berada antara 1 sampai {total}.", True)
            return
        if last < first:
            self._csv_cmd_message("Nomor tujuan akhir harus lebih besar atau sama dengan tujuan awal.", True)
            return
        if first <= source <= last:
            self._csv_cmd_message("Sumber tidak boleh termasuk tujuan.", True)
            return
        live = self._live_targets()
        self.push_undo()
        base = live[source - 1]
        for number in range(first, last + 1):
            live[number - 1] = json.loads(json.dumps(base))  # salinan mandiri
        self._set_targets(live, select=self.targets_tabs.currentIndex())
        self.csv_cmd_input.clear()
        text = f"File {source} disalin ke File {first}" + (f" sampai {last}" if last != first else "") + f" ({last - first + 1} file)."
        warning = self._same_file_warning()
        if warning:
            self._csv_cmd_message(text + "\nPeringatan: " + warning + ". Ubah folder atau teks nama file agar tiap file berbeda.", "warn")
        else:
            self._csv_cmd_message(text, False)
        self.toast(text)

    def _make_target(self, index, old):
        tab = QWidget()
        tl = QHBoxLayout(tab)
        left = QWidget()
        form = Form(left, label_width=140)
        dest_row = QWidget()
        dl = QHBoxLayout(dest_row)
        dl.setContentsMargins(0, 0, 0, 0)
        destination = QLineEdit(str(old.get("destination", "")))
        destination.setPlaceholderText("Pilih folder yang sudah ada")
        browse = Button("Pilih folder…")
        browse.clicked.connect(lambda _=False, f=destination: self.browse_target_destination(f))
        dl.addWidget(destination, 1)
        dl.addWidget(browse)
        form.addRow("Folder tujuan", self.field(("csv", index, "destination"), dest_row, mark=destination))
        part1, part2 = QComboBox(), QComboBox()
        for combo in (part1, part2):
            combo.addItem("Tidak ada", "none")
            combo.addItem("Tanggal (ddmmyyyy)", "date")
            combo.addItem("Data hasil scan", "data")
        part1.setCurrentIndex(max(0, part1.findData(old.get("filename_part1", "none"))))
        part2.setCurrentIndex(max(0, part2.findData(old.get("filename_part2", "none"))))
        text = QLineEdit(str(old.get("filename_text", Path(str(old.get("filename", "hasil_pengujian.csv"))).stem
                                      or "hasil_pengujian")))
        text.setPlaceholderText("Contoh: hasil_pengujian")
        data1, data2 = QComboBox(), QComboBox()
        for combo in (data1, data2):
            combo.addItem("Pilih data ke x step ke x", "")
        form.addRow("Bagian nama file 1", part1)
        form.addRow("Data untuk bagian 1", data1)
        form.addRow("Bagian nama file 2", part2)
        form.addRow("Data untuk bagian 2", data2)
        form.addRow("Teks bebas (bagian 3)", self.field(("csv", index, "filename_text"), text))
        preview = QLabel()
        preview.setObjectName("preview")
        preview.setTextFormat(Qt.PlainText)
        preview.setWordWrap(True)
        form.addRow("Pratinjau nama file", preview)
        # Kontrol lama yang disimpan demi kompatibilitas config lama.
        source = QComboBox()
        source.addItem("Tidak ada tambahan", "")
        date_prefix = QCheckBox()
        columns_group = QGroupBox("Kolom yang disimpan ke file ini")
        cl = QVBoxLayout(columns_group)
        search = QLineEdit()
        search.setPlaceholderText("Cari kolom…")
        search.setClearButtonEnabled(True)
        cbar = QHBoxLayout()
        all_btn, none_btn = Button("Pilih semua"), Button("Kosongkan")
        cbar.addWidget(all_btn)
        cbar.addWidget(none_btn)
        cbar.addStretch()
        source_filter = QComboBox()  # sumber kolom: dari input Step atau dari input Create
        for src_label, src_data in (("Semua sumber", ""), ("Dari input Step", "step"), ("Dari input Create", "create"), ("Kolom bawaan", "bawaan")):
            source_filter.addItem(src_label, src_data)
        cl.addWidget(search)
        cl.addWidget(source_filter)
        cl.addLayout(cbar)
        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        cwidget = QWidget()
        cgrid = QVBoxLayout(cwidget)
        scroll.setWidget(cwidget)
        cl.addWidget(scroll, 1)
        columns_error = QLabel()
        columns_error.setObjectName("err")
        columns_error.hide()
        cl.addWidget(columns_error)
        self._fields[("csv", index, "columns")] = (columns_group, columns_error)
        tl.addWidget(left, 3)
        tl.addWidget(columns_group, 2)
        target = {
            "destination": destination, "filename": text, "filename_part1": part1, "filename_part2": part2,
            "filename_data1": data1, "filename_data2": data2, "filename_text": text, "filename_source": source,
            "date_prefix": date_prefix, "browse": browse, "column_checks": {},
            "_old": old, "_cgrid": cgrid, "_preview": preview, "_form": form, "_search": search, "_source": source_filter,
            "hidden_cols": [],
        }
        self.target_widgets.append(target)
        for combo in (part1, part2, data1, data2):
            combo.currentIndexChanged.connect(lambda *_a, t=target: self._target_edited(t))
        text.textChanged.connect(lambda *_a, t=target: self._target_edited(t))
        destination.textChanged.connect(self._csv_edited)
        search.textChanged.connect(lambda *_a, t=target: self._filter_columns(t))
        source_filter.currentIndexChanged.connect(lambda *_a, t=target: self._filter_columns(t))
        all_btn.clicked.connect(lambda _=False, t=target: self._set_all_columns(t, True))
        none_btn.clicked.connect(lambda _=False, t=target: self._set_all_columns(t, False))
        self.targets_tabs.addTab(tab, f"File {index + 1}")

    def _filter_columns(self, target):
        query = target["_search"].text().strip().lower()
        kind = target["_source"].currentData() if "_source" in target else ""
        for box in target["column_checks"].values():
            ok = (not query or query in box.text().lower()) and (not kind or box.property("kind") == kind)
            box.setVisible(ok)

    def _set_all_columns(self, target, on):
        for box in target["column_checks"].values():
            if not box.isHidden():
                box.setChecked(on)

    def _target_edited(self, target):
        self.mark_edited()
        self._target_changed(target)

    def _target_changed(self, target):
        for n in (1, 2):
            target["_form"].setRowVisible(target[f"filename_data{n}"], target[f"filename_part{n}"].currentData() == "data")
        self._update_preview(target)
        self.schedule_validate()

    def _update_preview(self, target):
        parts = []
        for n in (1, 2):
            kind = target[f"filename_part{n}"].currentData()
            if kind == "date":
                parts.append(datetime.now().strftime("%d%m%Y"))
            elif kind == "data" and target[f"filename_data{n}"].currentData():
                label = target[f"filename_data{n}"].currentText().split(" — ")[0]
                parts.append(f"<{label}>")
            else:
                parts.append("")
        base = f"{parts[0]}_{parts[1]}" if parts[0] and parts[1] else (parts[0] or parts[1])
        base += target["filename_text"].text().strip()
        target["_preview"].setText("Contoh: " + (base or "hasil_pengujian") + ".csv")

    def _sync_csv_options(self, state=None, remap=None):
        """Isi ulang pilihan data nama file, kolom CSV, dan nama kolom dari step terbaru.
        remap: petakan ulang pilihan yang terikat nomor step. Return nomor step lama yang pilihannya hilang."""
        if state is None:
            state = self._csv_live_state()
        removed = set()
        if remap is not None:
            state, removed = remap.apply(state)
            self._configured_names = {k: v for k, v in self._configured_names.items()
                                      if not k.startswith(("kode_produk_", "nilai_step_"))}
            self._remap_cells(remap)
        choices = self._data_choices()
        all_choices = dict((key, label) for label, key in self._data_choices(True))
        dropped = False
        for target, tstate in zip(self.target_widgets, state["targets"]):
            first = not target.get("_populated")
            for n in (1, 2):
                combo = target[f"filename_data{n}"]
                saved = tstate[f"data{n}"]
                combo.blockSignals(True)
                combo.clear()
                combo.addItem("Pilih data ke x step ke x", "")
                for label, key in choices:
                    combo.addItem(label, key)
                if saved and combo.findData(saved) < 0 and saved in all_choices:  # disembunyikan dari pilihan tetapi masih dipakai
                    combo.addItem("(disembunyikan dari pilihan) " + all_choices[saved], saved)
                index = combo.findData(saved)
                if saved and index < 0 and not first:
                    dropped = True
                combo.setCurrentIndex(max(0, index))
                combo.blockSignals(False)
            grid = target["_cgrid"]
            while grid.count():
                item = grid.takeAt(0)
                if item.widget():
                    item.widget().deleteLater()
            target["column_checks"] = {}
            visible_keys = set()
            for key, label in self.column_options():
                box = QCheckBox(label)
                box.setChecked(key in tstate["columns"])
                box.setProperty("kind", self.option_kind(key))
                box.toggled.connect(self._csv_edited)
                grid.addWidget(box)
                target["column_checks"][key] = box
                visible_keys.add(key)
            target["_order"] = [k for k, _ in self.column_options(True)]
            all_keys = set(target["_order"])
            target["hidden_cols"] = [k for k in tstate["columns"] if k in all_keys and k not in visible_keys]
            grid.addStretch()
            target["_populated"] = True
            self._filter_columns(target)
            self._target_changed(target)
        live_names = state["names"]
        while self.columns_layout.rowCount():
            self.columns_layout.removeRow(0)
        self.column_names = {}
        for key, default_label in self.column_options():
            default_text = self._inst_default_name(key) if key.startswith(("nilai_step_", "create_")) else default_label
            field = QLineEdit(live_names.get(key, self._configured_names.get(key, default_text)))
            field.setPlaceholderText("Nama kolom CSV")
            field.textChanged.connect(self.mark_edited)
            self.columns_layout.addRow(default_label, field)
            self.column_names[key] = field
        self._configured_names.update(state["names"])
        if dropped and not removed:
            self.toast("Pilihan data nama file yang sudah tidak ada dikosongkan.", bad=True)
        return sorted(removed)

    def _remap_cells(self, remap):
        """Isi kolom tabel yang menunjuk Data Step lain ikut berpindah mengikuti id Step (seperti pilihan CSV)."""
        for step in self.steps:
            cells = step.get("cells")
            if not cells:
                continue
            for col, key in list(cells.items()):
                if not key or key.startswith("create_"):
                    continue
                new = remap.data(key) if key.startswith("data_step_") else remap.col(key)
                if new:
                    cells[col] = new
                else:
                    del cells[col]  # sumbernya sudah tidak ada: kembali ke isi bawaan

    def _prune_cells(self):
        """Buang isi kolom yang menunjuk data Create yang sudah dihapus."""
        ids = {"create_" + it["id"] for it in self.create_model}
        for step in self.steps:
            for col, key in list(step.get("cells", {}).items()):
                if key.startswith("create_") and key not in ids:
                    del step["cells"][col]

    def _choices_changed(self):
        """Daftar pilihan berubah (data Create, 'sembunyikan dari pilihan'): segarkan opsi CSV dan editor tabel."""
        self._prune_cells()
        self._sync_csv_options()
        if getattr(self, "grid_table", None) is not None:
            self._refresh_grid()
        self.mark_edited()

    def browse_target_destination(self, field):
        folder = QFileDialog.getExistingDirectory(self, "Pilih folder tujuan", field.text().strip() or str(Path.home()))
        if folder:
            field.setText(folder)

    # ------------------------------------------------------------------ halaman Data Create
    def _build_create_page(self):
        content = QWidget()
        lay = QVBoxLayout(content)
        lay.setContentsMargins(16, 12, 16, 12)
        title = QLabel("Data Create")
        title.setObjectName("h1")
        hint = QLabel("Buat data sendiri: nama dan NILAI TETAP (teks atau angka). Data Create bisa dipakai sebagai isi kolom di tabel utama "
                      "(halaman Tabel Utama) dan sebagai kolom di Penyimpanan CSV. 'Sembunyikan dari pilihan' hanya mengurangi daftar "
                      "pilihan di editor; datanya tetap bekerja bila sudah dipilih.")
        hint.setObjectName("hint")
        hint.setWordWrap(True)
        self.create_table = QTableWidget(0, 3)
        self.create_table.setHorizontalHeaderLabels(["Nama data", "Nilai tetap", "Sembunyikan dari pilihan"])
        self.create_table.horizontalHeader().setSectionResizeMode(QHeaderView.Stretch)
        self.create_table.setMinimumHeight(260)
        bar = QHBoxLayout()
        add_btn, del_btn = Button("+ Tambah data Create"), Button("Hapus yang dipilih")
        bar.addWidget(add_btn)
        bar.addWidget(del_btn)
        bar.addStretch()
        lay.addWidget(title)
        lay.addWidget(hint)
        lay.addLayout(bar)
        lay.addWidget(self.create_table, 1)
        self._create_loading = False
        self._fill_create_table()
        self.create_table.itemChanged.connect(self._create_item_changed)
        add_btn.clicked.connect(self.add_create)
        del_btn.clicked.connect(self.delete_create)
        self.stack.addWidget(self._scroll(content))

    def _fill_create_table(self):
        self._create_loading = True
        self.create_table.setRowCount(len(self.create_model))
        for r, it in enumerate(self.create_model):
            self.create_table.setItem(r, 0, QTableWidgetItem(it["name"]))
            self.create_table.setItem(r, 1, QTableWidgetItem(it["value"]))
            box = QTableWidgetItem("")
            box.setFlags((box.flags() | Qt.ItemIsUserCheckable) & ~Qt.ItemIsEditable)
            box.setCheckState(Qt.Checked if it["hide_choice"] else Qt.Unchecked)
            self.create_table.setItem(r, 2, box)
        self._create_loading = False

    def add_create(self, name="", value=""):
        if len(self.create_model) >= 50:
            self.toast("Maksimal 50 data Create.", bad=True)
            return
        ids = [int(it["id"][1:]) for it in self.create_model if re.fullmatch(r"c\d+", it["id"])]
        new = {"id": f"c{max(ids, default=0) + 1}", "name": name if isinstance(name, str) else f"Data {len(self.create_model) + 1}",
               "value": value, "hide_choice": False}
        if not new["name"]:
            new["name"] = f"Data {len(self.create_model) + 1}"
        self.create_model.append(new)
        self._fill_create_table()
        self._choices_changed()
        return new["id"]

    def delete_create(self, row=None):
        row = self.create_table.currentRow() if not isinstance(row, int) else row
        if 0 <= row < len(self.create_model):
            del self.create_model[row]
            self._fill_create_table()
            self._choices_changed()

    def _create_item_changed(self, item):
        if self._create_loading:
            return
        r, c = item.row(), item.column()
        if not 0 <= r < len(self.create_model):
            return
        it = self.create_model[r]
        if c == 0:
            it["name"] = item.text().strip()
        elif c == 1:
            it["value"] = item.text()
        else:
            it["hide_choice"] = item.checkState() == Qt.Checked
        self._choices_changed()

    # ------------------------------------------------------------------ halaman Tabel Utama (Excel)
    def _auto_cols(self):
        return max((len(st["groups"]) for st in self.steps), default=0)

    def _build_layout_page(self):
        content = QWidget()
        lay = QVBoxLayout(content)
        lay.setContentsMargins(16, 12, 16, 12)
        title = QLabel("Tabel Utama (Excel)")
        title.setObjectName("h1")
        hint = QLabel("Cermin tabel di jendela utama: baris = Step, kolom = Data. Klik sebuah sel lalu pilih ISI sel itu: bawaan (Data ke-n "
                      "Step itu sendiri), kosong, 'Dari input Step' (Data Step mana pun: barcode atau nilai instrumen), atau 'Dari input "
                      "Create'. Judul kolom bisa diganti. Tanpa perubahan, tabel sama persis seperti biasa.")
        hint.setObjectName("hint")
        hint.setWordWrap(True)
        form_box = QWidget()
        form = Form(form_box, label_width=170)
        self.lay_title_edits = {}
        for key, label, default in (("no", "Judul kolom No", "No"), ("step", "Judul kolom Process Step", "Process Step"), ("judge", "Judul kolom Judge", "Judge")):
            edit = QLineEdit(self.layout_titles.get(key, ""))
            edit.setPlaceholderText(default)
            edit.textChanged.connect(lambda text, k=key: self.grid_set_title(k, text))
            form.addRow(label, edit)
            self.lay_title_edits[key] = edit
        self.grid_cols_spin = QSpinBox()
        self.grid_cols_spin.setRange(0, MAX_TABLE_COLS)
        self.grid_cols_spin.valueChanged.connect(self._grid_cols_changed)
        form.addRow("Jumlah kolom Data", self.grid_cols_spin)
        self.grid_table = QTableWidget(0, 0)
        self.grid_table.setMinimumHeight(300)
        self.grid_table.setSelectionMode(QTableWidget.SingleSelection)
        self.grid_table.setEditTriggers(QTableWidget.NoEditTriggers)
        self.grid_table.currentCellChanged.connect(self._grid_selected)
        edit_box = QGroupBox("Sel terpilih")
        el = Form(edit_box, label_width=170)
        self.grid_info = QLabel("Pilih sebuah sel di tabel.")
        self.grid_info.setObjectName("hint")
        self.grid_title = QLineEdit()
        self.grid_title.setPlaceholderText("Judul kolom (kosong = Data n)")
        self.grid_title.textEdited.connect(lambda text: self.grid_set_title(f"d{self.grid_table.currentColumn() + 1}", text)
                                           if self.grid_table.currentColumn() >= 0 else None)
        self.grid_src = QComboBox()
        self.grid_src.currentIndexChanged.connect(self._grid_src_changed)
        el.addRow(self.grid_info)
        el.addRow("Judul kolom ini", self.grid_title)
        el.addRow("Isi sel ini dari", self.grid_src)
        lay.addWidget(title)
        lay.addWidget(hint)
        lay.addWidget(form_box)
        lay.addWidget(self.grid_table, 1)
        lay.addWidget(edit_box)
        self.stack.addWidget(self._scroll(content))
        self._refresh_grid()

    def _grid_cols(self):
        return max(self._auto_cols(), self.layout_cols)

    def _group_key(self, si, gi):
        g = self.steps[si]["groups"][gi]
        return (f"nilai_step_{si + 1}_group_{gi + 1}" if g["mode"] in INSTRUMENT_MODES else f"data_step_{si + 1}_group_{gi + 1}")

    def _source_label(self, key):
        if key.startswith("create_"):
            for it in self.create_model:
                if "create_" + it["id"] == key:
                    return "Create: " + (it["name"] or "(tanpa nama)")
            return "(data Create sudah dihapus)"
        found = re.fullmatch(r"(?:data|nilai)_step_(\d+)_group_(\d+)", key)
        if found:
            si, gi = int(found.group(1)) - 1, int(found.group(2)) - 1
            if 0 <= si < len(self.steps) and 0 <= gi < len(self.steps[si]["groups"]):
                return f"Step {si + 1}: {self.steps[si]['groups'][gi]['name'].strip() or 'Data ' + str(gi + 1)} (Data {gi + 1})"
        return "(sumber hilang)"

    def _grid_cell_text(self, si, ci):
        cells = self.steps[si].get("cells", {})
        key = str(ci + 1)
        if key in cells:
            return "(kosong)" if cells[key] == "" else self._source_label(cells[key])
        groups = self.steps[si]["groups"]
        return (groups[ci]["name"].strip() or f"Data {ci + 1}") if ci < len(groups) else ""

    def _refresh_grid(self):
        t = self.grid_table
        if t is None:
            return
        cols = self._grid_cols()
        t.blockSignals(True)
        self.grid_cols_spin.blockSignals(True)
        self.grid_cols_spin.setRange(self._auto_cols(), MAX_TABLE_COLS)
        self.grid_cols_spin.setValue(cols)
        self.grid_cols_spin.blockSignals(False)
        t.setColumnCount(cols)
        t.setRowCount(len(self.steps))
        t.setHorizontalHeaderLabels([self.layout_titles.get(f"d{i + 1}", f"Data {i + 1}") for i in range(cols)])
        t.setVerticalHeaderLabels([f"{i + 1}. {st['name_before'].strip() or '(tanpa nama)'}" for i, st in enumerate(self.steps)])
        for si in range(len(self.steps)):
            for ci in range(cols):
                item = QTableWidgetItem(self._grid_cell_text(si, ci))
                if str(ci + 1) in self.steps[si].get("cells", {}):
                    item.setBackground(QColor("#E0F2FE"))  # sel yang diubah dari bawaan
                t.setItem(si, ci, item)
        t.blockSignals(False)
        self._grid_selected(t.currentRow(), t.currentColumn(), -1, -1)

    def _grid_selected(self, row, col, *_):
        self.grid_src.blockSignals(True)
        self.grid_src.clear()
        if row < 0 or col < 0 or row >= len(self.steps):
            self.grid_info.setText("Pilih sebuah sel di tabel.")
            self.grid_src.setEnabled(False)
            self.grid_title.setEnabled(False)
            self.grid_src.blockSignals(False)
            return
        self.grid_src.setEnabled(True)
        self.grid_title.setEnabled(True)
        step = self.steps[row]
        groups = step["groups"]
        default = (groups[col]["name"].strip() or f"Data {col + 1}") if col < len(groups) else "kosong"
        self.grid_info.setText(f"Step {row + 1}, kolom Data {col + 1}")
        self.grid_title.setText(self.layout_titles.get(f"d{col + 1}", ""))
        self.grid_src.addItem(f"(Bawaan: {default})", None)
        self.grid_src.addItem("(Kosong)", "")
        listed = set()
        for si, st in enumerate(self.steps):
            for gi, g in enumerate(st["groups"]):
                if not g.get("hide_choice"):
                    key = self._group_key(si, gi)
                    listed.add(key)
                    self.grid_src.addItem("Dari input Step: " + self._source_label(key).replace("Step ", "Step ", 1), key)
        for it in self.create_model:
            if not it["hide_choice"]:
                key = "create_" + it["id"]
                listed.add(key)
                self.grid_src.addItem("Dari input Create: " + (it["name"] or "(tanpa nama)"), key)
        current = step.get("cells", {}).get(str(col + 1))
        if current and current not in listed:
            self.grid_src.addItem("(disembunyikan dari pilihan) " + self._source_label(current), current)
        index = 0 if current is None else self.grid_src.findData(current)
        self.grid_src.setCurrentIndex(max(0, index))
        self.grid_src.blockSignals(False)

    def grid_set_source(self, row, col, key):
        """Isi sel (Step row, kolom Data col; 0-based): None = bawaan, "" = kosong, atau kunci sumber (create_x / data_step_S_group_G / nilai_step_S_group_G)."""
        cells = self.steps[row].setdefault("cells", {})
        if key is None:
            cells.pop(str(col + 1), None)
        else:
            cells[str(col + 1)] = key
        if not cells:
            self.steps[row].pop("cells", None)
        item = self.grid_table.item(row, col) if self.grid_table is not None else None
        if item is not None:
            item.setText(self._grid_cell_text(row, col))
            item.setBackground(QColor("#E0F2FE") if key is not None else QColor("#FFFFFF"))
        self.mark_edited()

    def _grid_src_changed(self, *_):
        row, col = self.grid_table.currentRow(), self.grid_table.currentColumn()
        if row >= 0 and col >= 0 and self.grid_src.count():
            self.grid_set_source(row, col, self.grid_src.currentData())

    def grid_set_title(self, key, text):
        """Judul kolom custom: key = no / step / judge / d1..dN. Kosong = judul bawaan."""
        if text.strip():
            self.layout_titles[key] = text.strip()
        else:
            self.layout_titles.pop(key, None)
        if key.startswith("d") and key[1:].isdigit() and self.grid_table is not None:
            i = int(key[1:]) - 1
            if 0 <= i < self.grid_table.columnCount():
                self.grid_table.setHorizontalHeaderItem(i, QTableWidgetItem(self.layout_titles.get(key, f"Data {i + 1}")))
        self.mark_edited()

    def _grid_cols_changed(self, value):
        self.layout_cols = value
        self._refresh_grid()
        self.mark_edited()

    # ------------------------------------------------------------------ halaman .dat & umum
    def _build_dat_page(self):
        dat = self.config.get("dat_saving", {}) if isinstance(self.config.get("dat_saving"), dict) else {}
        content = QWidget()
        lay = QVBoxLayout(content)
        lay.setContentsMargins(16, 12, 16, 12)
        title = QLabel("File .dat")
        title.setObjectName("h1")
        help_label = QLabel("Satu kolom ke bawah. Baris pertama berisi nama file; setiap sequence yang selesai menambahkan "
                            "barcode lengkap dari step ber-mode “Seluruh barcode” di baris berikutnya. Pilih hasil yang disimpan: "
                            "OK saja, NG saja, atau semua.")
        help_label.setObjectName("hint")
        help_label.setWordWrap(True)
        self.dat_enabled = QCheckBox("Simpan file .dat setiap sequence selesai")
        self.dat_enabled.setChecked(bool(dat.get("enabled", False)))
        self.dat_destination = QLineEdit(str(dat.get("destination", "")))
        self.dat_destination.setPlaceholderText("Pilih folder tujuan")
        self.dat_browse = Button("Pilih folder…")
        self.dat_browse.clicked.connect(lambda: self.browse_target_destination(self.dat_destination))
        row = QWidget()
        rl = QHBoxLayout(row)
        rl.setContentsMargins(0, 0, 0, 0)
        rl.addWidget(self.dat_destination, 1)
        rl.addWidget(self.dat_browse)
        self.dat_filename = QLineEdit(str(dat.get("filename", "")))
        self.dat_filename.setPlaceholderText("Nama file tanpa .dat, contoh: LOT_A")
        self.dat_filter = QComboBox()
        self.dat_filter.addItem("Semua (OK dan NG)", "all")
        self.dat_filter.addItem("OK saja", "ok")
        self.dat_filter.addItem("NG saja", "ng")
        self.dat_filter.setCurrentIndex(max(0, self.dat_filter.findData(dat.get("filter") if dat.get("filter") in ("ok", "ng") else "all")))
        self.dat_filter.setToolTip("Hanya siklus yang sampai selesai yang ditulis. Dengan opsi NG “Langsung NG”, siklus yang diakhiri NG "
                                   "tidak pernah ditulis ke .dat, apa pun pilihan ini.")
        self.dat_body = QWidget()
        form = Form(self.dat_body, label_width=140)
        form.addRow("Folder tujuan", self.field(("dat", "destination"), row, mark=self.dat_destination))
        form.addRow("Nama file", self.field(("dat", "filename"), self.dat_filename))
        form.addRow("Data yang disimpan", self.dat_filter)
        lay.addWidget(title)
        lay.addWidget(help_label)
        lay.addWidget(self.dat_enabled)
        lay.addWidget(self.dat_body)
        lay.addStretch()
        self.update_dat_controls(edit=False)
        self.dat_enabled.toggled.connect(self.update_dat_controls)
        self.dat_destination.textChanged.connect(self._csv_edited)
        self.dat_filename.textChanged.connect(self._csv_edited)
        self.dat_filter.currentIndexChanged.connect(self._csv_edited)
        self.stack.addWidget(self._scroll(content))

    def update_dat_controls(self, *_, edit=True):
        self.dat_body.setEnabled(self.dat_enabled.isChecked())
        if edit:
            self.mark_edited()
        self.schedule_validate()

    def _build_general_page(self):
        content = QWidget()
        lay = QVBoxLayout(content)
        lay.setContentsMargins(16, 12, 16, 12)
        title = QLabel("Umum")
        title.setObjectName("h1")
        lay.addWidget(title)
        form = Form(label_width=140)
        self.title_input = QLineEdit(str(self.config.get("display_title", "BARCODE DATA INPUT")))
        self.title_input.setPlaceholderText("Judul pada tampilan utama")
        form.addRow("Judul tampilan utama", self.title_input)
        lay.addLayout(form)
        end_cfg = self.config.get("end_popup", {}) if isinstance(self.config.get("end_popup"), dict) else {}
        end_box = QGroupBox("Pop up akhir sequence")
        el = Form(end_box, label_width=140)
        self.end_popup_enabled = QCheckBox("Tampilkan pop up setelah step terakhir valid")
        self.end_popup_enabled.setChecked(bool(end_cfg.get("enabled", False)))
        self.end_popup_message = QLineEdit(str(end_cfg.get("message", "Data telah tersimpan.")))
        self.end_popup_message.setPlaceholderText("Contoh: Data telah tersimpan.")
        self.end_popup_enabled.toggled.connect(self.end_popup_message.setEnabled)
        self.end_popup_message.setEnabled(self.end_popup_enabled.isChecked())
        el.addRow(self.end_popup_enabled)
        el.addRow("Isi pesan", self.end_popup_message)
        lay.addWidget(end_box)
        ip_cfg = self.config.get("ip_link", {}) if isinstance(self.config.get("ip_link"), dict) else {}
        ip_box = QGroupBox("Link IP")
        il = Form(ip_box, label_width=140)
        self.ip_enabled = QCheckBox("Program hanya bisa bekerja jika tersambung ke IP ini")
        self.ip_enabled.setChecked(bool(ip_cfg.get("enabled", False)))
        self.ip_host = QLineEdit(str(ip_cfg.get("host", "")))
        self.ip_host.setPlaceholderText("Contoh: 192.168.1.10")
        self.ip_port = QSpinBox()
        self.ip_port.setRange(0, 65535)
        try:
            self.ip_port.setValue(int(ip_cfg.get("port", 0)))
        except (TypeError, ValueError):
            self.ip_port.setValue(0)
        self.ip_port.setToolTip("0 = cek dengan ping. Isi port (mis. 445 untuk folder share) untuk cek koneksi TCP.")
        self.ip_test_button = Button("Tes Koneksi")
        self.ip_test_button.clicked.connect(self.test_ip_connection)
        self.ip_result = QLabel()
        trow = QHBoxLayout()
        trow.addWidget(self.ip_test_button)
        trow.addWidget(self.ip_result, 1)
        il.addRow(self.ip_enabled)
        il.addRow("IP / Host", self.ip_host)
        il.addRow("Port (0 = hanya ping)", self.ip_port)
        il.addRow(trow)
        lay.addWidget(ip_box)
        self._build_devices_section(lay)
        lay.addStretch()
        self.ip_enabled.toggled.connect(self._ip_controls)
        self._ip_controls(self.ip_enabled.isChecked())
        for widget in (self.title_input, self.end_popup_message, self.ip_host):
            widget.textChanged.connect(self.mark_edited)
        for widget in (self.end_popup_enabled, self.ip_enabled):
            widget.toggled.connect(self.mark_edited)
        self.ip_port.valueChanged.connect(self.mark_edited)
        self.stack.addWidget(self._scroll(content))

    # ---- bagian Perangkat (multimeter, power supply, digital IO) + log komunikasi
    def _build_devices_section(self, lay):
        box = QGroupBox("Perangkat (multimeter, power supply, digital IO)")
        bl = QVBoxLayout(box)
        self.sim_check = QCheckBox("Mode simulasi (tanpa perangkat)")
        self.sim_check.setChecked(self.devices["simulate"])
        hint = QLabel("Semua Data/step instrumen memakai nilai simulasi yang dapat diprediksi dan tidak ada perintah "
                      "dikirim ke perangkat. Cocok untuk merancang step dan mencoba alur. Perangkat yang diaktifkan "
                      "di bawah dipakai hanya jika mode simulasi mati.")
        hint.setObjectName("hint")
        hint.setWordWrap(True)
        self.sim_check.toggled.connect(self._sim_toggled)
        bl.addWidget(self.sim_check)
        bl.addWidget(hint)
        visa_row = QWidget()
        vl = QHBoxLayout(visa_row)
        vl.setContentsMargins(0, 0, 0, 0)
        vl.addWidget(QLabel("Lokasi DLL VISA (opsional):"))
        self.visa_dll_edit = QLineEdit(self.devices["visa_dll"])
        self.visa_dll_edit.setPlaceholderText("kosong = otomatis")
        visa_browse = Button("Pilih…")
        visa_browse.clicked.connect(self._browse_visa_dll)
        diag_button = Button("Salin diagnosis")
        diag_button.setToolTip("Menyalin informasi untuk laporan: versi program, bitness, pyvisa, dan daftar visa*.dll di PC ini.")
        diag_button.clicked.connect(self._copy_diagnosis)
        vl.addWidget(self.visa_dll_edit, 1)
        vl.addWidget(visa_browse)
        vl.addWidget(diag_button)
        reset_button = Button("Reset koneksi VISA")
        reset_button.setToolTip("Tutup semua sesi VISA, device clear + *CLS per instrumen, lalu hubungkan ulang (memakai pengaturan di form ini). "
                                "Tidak mengirim *RST. Output power supply yang ON dimatikan hanya setelah Anda setuju.")
        reset_button.clicked.connect(self._reset_visa)
        self.visa_reset_button = reset_button
        vl.addWidget(reset_button)
        visa_hint = QLabel("Biarkan KOSONG dulu (otomatis). Isi hanya jika Tes koneksi menyebut runtime VISA tidak ditemukan atau gagal "
                           "dimuat. Contoh yang mungkin: C:\\Windows\\System32\\visa64.dll (nama dan lokasi pasti belum diverifikasi; "
                           "klik Salin diagnosis untuk melihat visa*.dll yang ada). Program ini 64-bit, jadi pakai DLL 64-bit.")
        visa_hint.setObjectName("hint")
        visa_hint.setWordWrap(True)
        policy = QSizePolicy(QSizePolicy.Ignored, QSizePolicy.Preferred)
        policy.setHeightForWidth(True)
        visa_hint.setSizePolicy(policy)
        visa_hint.setMinimumWidth(1)
        bl.addWidget(visa_row)
        bl.addWidget(visa_hint)
        self.visa_dll_edit.textChanged.connect(self._visa_dll_changed)
        self.dev_cards = {}
        for kind, title in (("dio", "Digital IO — Contec DIO-1616LN-USB"), ("psu", "Power supply — Keysight E36231A"),
                            ("dmm", "Digital multimeter — Keysight 34450A")):
            card = Fold(title, lambda k=kind: self._build_device_body(k), switch_text="Aktif")
            card.switch.setChecked(self.devices[kind]["enabled"])
            card.switch.toggled.connect(lambda on, k=kind: self._device_toggled(k, on))
            self.dev_cards[kind] = card
            bl.addWidget(card)
            self._device_summary(kind)
            if self.devices[kind]["enabled"]:
                card.set_open(True)
        log_box = QGroupBox("Log komunikasi (200 baris terakhir)")
        ll = QVBoxLayout(log_box)
        self.log_view = QPlainTextEdit()
        self.log_view.setReadOnly(True)
        self.log_view.setMaximumBlockCount(200)
        self.log_view.setMinimumHeight(150)
        self.log_view.setPlaceholderText("Perintah yang dikirim ke perangkat dan balasannya muncul di sini. "
                                         "Salin isinya saat melaporkan masalah.")
        self.log_view.setPlainText(self.hub.log.text())
        log_row = QHBoxLayout()
        copy_button, clear_button = Button("Salin log"), Button("Bersihkan")
        copy_button.clicked.connect(self._copy_log)
        clear_button.clicked.connect(self._clear_log)
        log_row.addWidget(copy_button)
        log_row.addWidget(clear_button)
        log_row.addStretch()
        ll.addWidget(self.log_view)
        ll.addLayout(log_row)
        bl.addWidget(log_box)
        lay.addWidget(box)
        self.hub.log.line_added.connect(self._append_log)

    def _visa_dll_changed(self, text):
        self.devices["visa_dll"] = text.strip()
        self.mark_edited()

    def _browse_visa_dll(self):
        path, _ = QFileDialog.getOpenFileName(self, "Pilih DLL VISA", self.visa_dll_edit.text().strip() or "C:\\Windows\\System32",
                                              "DLL (*.dll)")
        if path:
            self.visa_dll_edit.setText(path)

    def diagnosis_text(self):
        return visa_diagnosis_text(self.devices["visa_dll"])

    def _copy_diagnosis(self):
        QApplication.clipboard().setText(self.diagnosis_text())
        self.toast("Diagnosis disalin ke clipboard; tempelkan ke laporan.")

    def _append_log(self, line):
        self.log_view.appendPlainText(line)

    def _copy_log(self):
        QApplication.clipboard().setText(self.hub.log.text())
        self.toast("Log komunikasi disalin ke clipboard.")

    def _clear_log(self):
        self.hub.log.clear()
        self.log_view.clear()

    def _sim_toggled(self, on):
        self.devices["simulate"] = bool(on)
        self.mark_edited()

    def _device_toggled(self, kind, on):
        self.devices[kind]["enabled"] = bool(on)
        if on:
            self.dev_cards[kind].set_open(True)
        self._device_summary(kind)
        self.mark_edited()

    def _device_summary(self, kind):
        d = self.devices[kind]
        if kind == "dio":
            text = f"Nama perangkat {d['name']}"
        else:
            text = d["resource"] or "VISA resource belum diisi"
            if kind == "psu":
                text += f" · batas aman {d['max_v']:g} V / {d['max_i']:g} A"
        self.dev_cards[kind].set_summary(text if d["enabled"] else "Nonaktif")

    def _build_device_body(self, kind):
        d, w = self.devices[kind], self.dev_w
        body = QWidget()
        f = Form(body, label_width=230)
        if kind == "dio":
            w["dio_name"] = QLineEdit(d["name"])
            w["dio_name"].setPlaceholderText("DIO000")
            w["dio_dll"] = QLineEdit(d["dll"])
            w["dio_dll"].setPlaceholderText("CDIO.dll")
            f.addRow("Nama perangkat (driver Contec)", w["dio_name"])
            f.addRow("Nama DLL driver", w["dio_dll"])
            warn = QLabel("PROVISIONAL: panggilan driver Contec belum diverifikasi ke CDIO.H. Mulai dengan Tes koneksi; "
                          "jika gagal, kirim isi Log komunikasi.")
            warn.setObjectName("hint")
            warn.setWordWrap(True)
            policy = QSizePolicy(QSizePolicy.Ignored, QSizePolicy.Preferred)
            policy.setHeightForWidth(True)
            warn.setSizePolicy(policy)
            warn.setMinimumWidth(1)
            f.addRow(warn)
        else:
            combo = QComboBox()
            combo.setEditable(True)
            combo.setInsertPolicy(QComboBox.InsertPolicy.NoInsert)
            combo.setEditText(d["resource"])
            combo.lineEdit().setPlaceholderText("mis. USB0::0x2A8D::0x2F02::<SERIAL>::0::INSTR")
            w[f"{kind}_resource"] = combo
            find_button = Button("Cari perangkat")
            find_button.clicked.connect(lambda _=False, k=kind: self._find_resources(k))
            row = QWidget()
            rl = QHBoxLayout(row)
            rl.setContentsMargins(0, 0, 0, 0)
            rl.addWidget(combo, 1)
            rl.addWidget(find_button)
            f.addRow("VISA resource", row)
            w[f"{kind}_find"] = QLabel()
            w[f"{kind}_find"].setWordWrap(True)
            w[f"{kind}_find"].hide()
            f.addRow(w[f"{kind}_find"])
        w[f"{kind}_timeout"] = QSpinBox()
        w[f"{kind}_timeout"].setRange(100, 120000)
        w[f"{kind}_timeout"].setSuffix(" ms")
        w[f"{kind}_timeout"].setValue(d["timeout_ms"])
        f.addRow("Timeout", w[f"{kind}_timeout"])
        if kind == "psu":
            w["psu_channel"] = QSpinBox(); w["psu_channel"].setRange(1, 9); w["psu_channel"].setValue(d["channel"])
            w["psu_max_v"] = QDoubleSpinBox(); w["psu_max_v"].setRange(0, PSU_MAX_V); w["psu_max_v"].setDecimals(3)
            w["psu_max_v"].setSuffix(" V"); w["psu_max_v"].setValue(d["max_v"])
            w["psu_max_i"] = QDoubleSpinBox(); w["psu_max_i"].setRange(0, PSU_MAX_I); w["psu_max_i"].setDecimals(3)
            w["psu_max_i"].setSuffix(" A"); w["psu_max_i"].setValue(d["max_i"])
            w["psu_off"] = QCheckBox("Matikan output saat Stop / tutup program"); w["psu_off"].setChecked(d["off_on_stop"])
            w["psu_ong"] = QCheckBox("Matikan output otomatis bila ada NG instrumen"); w["psu_ong"].setChecked(d["off_on_ng"])
            w["psu_ong"].setToolTip("HANYA NG instrumen yang mematikan output (NG validasi barcode seperti Excel/karakter/unik tidak). "
                                    "Enter-ulang dimulai dari step PERTAMA yang menyalakan power supply pada sesi ON ini (atau dari awal "
                                    "siklus bila ada step scan di antaranya). Pada ulang otomatis, output dimatikan selama jeda HANYA bila "
                                    "step itu pemula sesi ON; selain itu output dibiarkan menyala (total jeda dibatasi 10 menit).")
            w["psu_ovp"] = QCheckBox("Aktifkan proteksi OVP di perangkat (level = batas aman tegangan)")
            w["psu_ovp"].setChecked(d["ovp"])
            f.addRow("Channel", w["psu_channel"])
            f.addRow("Batas aman maksimum tegangan", w["psu_max_v"])
            f.addRow("Batas aman maksimum arus", w["psu_max_i"])
            f.addRow(w["psu_off"])
            f.addRow(w["psu_ong"])
            f.addRow(w["psu_ovp"])
        if kind == "dio":
            w["dio_reset"] = QCheckBox("Reset semua output ke 0 saat Stop / tutup program"); w["dio_reset"].setChecked(d["reset_on_stop"])
            f.addRow(w["dio_reset"])
        test_button = Button("Tes koneksi")
        test_button.clicked.connect(lambda _=False, k=kind: self._test_device(k))
        w[f"{kind}_result"] = QLabel()
        w[f"{kind}_result"].setWordWrap(True)
        trow = QHBoxLayout()
        trow.addWidget(test_button)
        trow.addWidget(w[f"{kind}_result"], 1)
        w[f"{kind}_test"] = test_button
        f.addRow(trow)
        for key, widget in list(w.items()):
            if not key.startswith(kind + "_"):
                continue
            if isinstance(widget, QComboBox):
                widget.currentTextChanged.connect(lambda *_a, k=kind: self._dev_update(k))
            elif isinstance(widget, QLineEdit):
                widget.textChanged.connect(lambda *_a, k=kind: self._dev_update(k))
            elif isinstance(widget, (QSpinBox, QDoubleSpinBox)):
                widget.valueChanged.connect(lambda *_a, k=kind: self._dev_update(k))
            elif isinstance(widget, QCheckBox):
                widget.toggled.connect(lambda *_a, k=kind: self._dev_update(k))
        return body

    def _dev_update(self, kind):
        d, w = self.devices[kind], self.dev_w
        d["timeout_ms"] = w[f"{kind}_timeout"].value()
        if kind == "dio":
            d["name"] = w["dio_name"].text().strip() or "DIO000"
            d["dll"] = w["dio_dll"].text().strip() or "CDIO.dll"
            d["reset_on_stop"] = w["dio_reset"].isChecked()
        else:
            d["resource"] = w[f"{kind}_resource"].currentText().strip()
        if kind == "psu":
            d["channel"] = w["psu_channel"].value()
            d["max_v"], d["max_i"] = w["psu_max_v"].value(), w["psu_max_i"].value()
            d["off_on_stop"] = w["psu_off"].isChecked()
            d["off_on_ng"] = w["psu_ong"].isChecked()
            d["ovp"] = w["psu_ovp"].isChecked()
        self._device_summary(kind)
        self.mark_edited()
        self.schedule_validate()

    def _reset_visa(self):
        allow = False
        if self.hub.psu_on:
            answer = QMessageBox.question(self, "Reset VISA", "Output power supply sedang ON. Reset VISA akan MEMATIKAN output "
                                          "itu lebih dulu. Lanjutkan?", QMessageBox.Yes | QMessageBox.No, QMessageBox.No)
            if answer != QMessageBox.Yes:
                return
            allow = True
        devices = json.loads(json.dumps(self.devices))
        devices["simulate"] = self.sim_check.isChecked()
        ok, results = self.hub.reset_visa(devices=devices, psu_off_ok=allow)
        title, text = format_visa_reset(ok, results)
        (QMessageBox.information if ok else QMessageBox.warning)(self, title, text)

    def _test_device(self, kind):
        label, button = self.dev_w[f"{kind}_result"], self.dev_w[f"{kind}_test"]
        button.setEnabled(False)
        label.setStyleSheet("color:#5B6573;")
        label.setText("Menguji koneksi…")
        ok, message = self.hub.test_device(kind, self.devices[kind], self.sim_check.isChecked(), self.devices["visa_dll"])
        label.setStyleSheet("color:#14532D;" if ok else "color:#B42318;")
        label.setText(message)
        button.setEnabled(True)
        return ok

    def _find_resources(self, kind):
        combo, label = self.dev_w[f"{kind}_resource"], self.dev_w[f"{kind}_find"]
        label.show()
        label.setStyleSheet("color:#5B6573;")
        label.setText("Mencari perangkat VISA…")
        ok, result = self.hub.find_resources(self.devices["visa_dll"])
        if ok:
            current = combo.currentText()
            combo.clear()
            combo.addItems(result)
            combo.setEditText(current or result[0])
            label.setStyleSheet("color:#14532D;")
            label.setText(f"{len(result)} perangkat ditemukan; pilih dari daftar.")
        else:
            label.setStyleSheet("color:#B42318;")
            label.setText(str(result))
        return ok

    def _ip_controls(self, on):
        for widget in (self.ip_host, self.ip_port, self.ip_test_button):
            widget.setEnabled(bool(on))

    def test_ip_connection(self):
        ok, reason = check_ip_connection(self.ip_host.text(), self.ip_port.value())
        host = self.ip_host.text().strip() or "-"
        if ok:
            self.ip_result.setText(f"Tersambung ke {host}.")
            self.ip_result.setStyleSheet("color:#14532D;")
        else:
            self.ip_result.setText(f"Tidak tersambung ke {host}. {reason}")
            self.ip_result.setStyleSheet("color:#B42318;")

    # ------------------------------------------------------------------ validasi
    def _fs(self, kind, text):
        """Cek file/folder/sheet dengan cache singkat (FS_TTL): path share yang lambat tidak membekukan UI
        pada setiap perubahan; path yang berubah dicek ulang, dan Simpan selalu memaksa cek baru."""
        key = (kind, text)
        now = time.monotonic()
        hit = self._fs_cache.get(key)
        if hit is not None and now - hit[0] < FS_TTL:
            return hit[1]
        self.fs_checks += 1
        try:
            path = Path(text).expanduser()
            if kind == "file":
                value = path.is_file()
            elif kind == "dir":
                value = path.is_dir()
            else:
                value = workbook_sheetnames(path)
        except (OSError, ValueError):
            value = ([], "File tidak dapat dibaca.") if kind == "sheets" else False
        if len(self._fs_cache) > 500:
            self._fs_cache.clear()
        self._fs_cache[key] = (now, value)
        return value

    def _instrument_issues(self, issues, si, gi, g):
        """Validasi inline parameter Data instrumen (nilai di atas batas aman PSU ditolak di editor)."""
        mode, p = g["mode"], g["inst"][g["mode"]]

        def bad(key, text):
            issues[("step", si, gi, "inst_" + key)] = text
        if mode in ("dmm", "psu"):
            lo = hi = None
            for key, label in (("min", "Min"), ("max", "Max")):
                try:
                    value = parse_limit(p[key])
                except ValueError:
                    bad(key, f"Batas {label} harus angka (atau kosong).")
                    continue
                if key == "min":
                    lo = value
                else:
                    hi = value
            if lo is not None and hi is not None and lo > hi:
                bad("max", "Batas Max tidak boleh lebih kecil dari Min.")
        if mode == "dmm":
            rng = p["range"].strip()
            keyword = rng.lower() in ("auto", "min", "max", "def")
            auto = rng.lower() in ("auto", "def")
            if not dmm_range_ok(rng) or (not keyword and float(rng) <= 0):
                bad("range", "Isi auto, min, max, def, atau angka lebih dari 0 (mis. 10).")
            if p["resolution"] and auto and p["function"] in DMM_RESOLUTION_FUNCS:
                bad("resolution", "Resolusi hanya bisa dengan range angka (bukan auto).")
        elif mode == "psu" and p["action"] == "on":
            for key, issue in (("voltage", "voltage"), ("current_limit", "current"), ("settle_ms", "settle")):
                if key in p.get("_invalid", {}):
                    bad(issue, f"Nilai di config tidak valid ({p['_invalid'][key]}); isi ulang dengan angka yang benar.")
            problem = psu_limit_problem(self.devices["psu"], p["voltage"], 0.0)
            if problem:
                bad("voltage", problem)
            problem = psu_limit_problem(self.devices["psu"], 0.0, p["current_limit"])
            if problem:
                bad("current", problem)
        elif mode == "dio":
            port_max = 0xFFFF if p["port"] == 2 else 0xFF
            if p["action"] == "write_bit" and p["value"] not in (0, 1):
                bad("value", "Nilai bit harus 0 atau 1.")
            if p["action"] == "write_port" and p["value"] > port_max:
                bad("value", f"Nilai port maksimum {port_max} (0x{port_max:X}).")
            if p["action"].startswith("read") and p["wait"]:
                limit = 1 if p["action"] == "read_bit" else port_max
                if p["wait_value"] > limit:
                    bad("wait_value", f"Nilai yang ditunggu maksimum {limit}.")

    def collect_issues(self):
        issues = {}
        for si, step in enumerate(self.steps):
            for gi, g in enumerate(step["groups"]):
                if g["mode"] in INSTRUMENT_MODES:
                    self._instrument_issues(issues, si, gi, g)
                    continue
                if not g["excel_enabled"]:
                    continue
                path_text = g["xlsx_path"].strip()
                file_ok = self._fs("file", path_text)
                if not file_ok:
                    issues[("step", si, gi, "xlsx_path")] = "Pilih file .xlsx yang tersedia."
                column = g["xlsx_column"].strip().upper()
                default_msg = "Isi huruf kolom, mis. G atau AA."
                if not column or not column.isalpha():
                    issues[("step", si, gi, "xlsx_column")] = default_msg
                else:
                    try:
                        column_index_from_string(column)
                    except Exception as exc:
                        issues[("step", si, gi, "xlsx_column")] = str(exc) or default_msg
                if g["xlsx_sheet_mode"] == "specific":
                    name = g["xlsx_sheet_name"].strip()
                    if not name:
                        issues[("step", si, gi, "xlsx_sheet_name")] = "Isi nama sheet."
                    elif file_ok:
                        names, error = self._fs("sheets", path_text)
                        if error:
                            issues[("step", si, gi, "xlsx_sheet_name")] = error
                        elif name not in names:
                            issues[("step", si, gi, "xlsx_sheet_name")] = f"Sheet '{name}' tidak ditemukan."
        if self.save_enabled.isChecked():
            for index, target in enumerate(self._live_targets()):
                if not self._fs("dir", target["destination"]):
                    issues[("csv", index, "destination")] = "Folder tujuan tidak ditemukan. Pilih folder yang sudah ada."
                if any(c in target["filename_text"] for c in BAD_FILENAME_CHARS):
                    issues[("csv", index, "filename_text")] = 'Tidak boleh memuat karakter \\ / : * ? " < > |.'
                if not target["columns"]:
                    issues[("csv", index, "columns")] = "Pilih minimal satu kolom."
            if not self.result_input.text().strip():
                issues[("csv", "*", "result_text")] = "Isi nilai yang disimpan pada kolom Hasil Tes."
        if self.dat_enabled.isChecked():
            folder_text = self.dat_destination.text().strip()
            name = self.dat_filename.text().strip()
            if not folder_text or not self._fs("dir", folder_text):
                issues[("dat", "destination")] = "Pilih folder tujuan .dat yang sudah ada."
            if not name or name.lower() == ".dat":
                issues[("dat", "filename")] = "Isi nama file .dat."
            elif any(c in name for c in BAD_FILENAME_CHARS):
                issues[("dat", "filename")] = 'Tidak boleh memuat karakter \\ / : * ? " < > |.'
        return issues

    def validate_now(self, force=False):
        self._validate_timer.stop()
        if force:
            self._fs_cache.clear()
        self.issues = self.collect_issues()
        self.apply_issues()
        counts = {"step": 0, "csv": 0, "dat": 0}
        for key in self.issues:
            counts[key[0]] += 1
        for row, section in ((0, "step"), (1, "csv"), (2, "dat")):
            item = self.nav.item(row)
            base = ("Step", "Penyimpanan CSV", "File .dat")[row]
            item.setText(base + (f"   ({counts[section]} masalah)" if counts[section] else ""))
            item.setForeground(QColor("#FCA5A5") if counts[section] else QColor("#E5E7EB"))
        bad_targets = {k[1] for k in self.issues if k[0] == "csv" and k[1] != "*"}
        for i in range(self.targets_tabs.count()):
            self.targets_tabs.setTabText(i, f"File {i + 1}" + ("  !" if i in bad_targets else ""))
            self.targets_tabs.setTabToolTip(i, "Ada isian yang perlu diperbaiki" if i in bad_targets else "")
        bad = self._bad_steps()
        for i in range(self.step_list.count()):
            item = self.step_list.item(i)
            info = item.data(StepDelegate.ROLE)
            if info is not None and info["bad"] != (i in bad):
                self._decorate_item(item, i, i in bad)
        self.step_list.viewport().update()
        self._apply_filter()
        total = len(self.issues)
        self.save_button.setEnabled(total == 0)
        self.save_button.setToolTip(f"{total} isian belum valid" if total else "Simpan dan tutup")
        self.issue_link.setVisible(total > 0)
        return self.issues

    def _goto_first_issue(self):
        if not self.issues:
            return
        key = next(iter(self.issues))
        widget = None
        if key[0] == "step":
            self.nav.setCurrentRow(0)
            self._select(key[1], force=self._current != key[1])
            if self._editor is not None and key[2] < len(self._editor.cards):
                card = self._editor.cards[key[2]]
                card.set_open(True)
                if key[3].startswith("inst"):
                    if card.inst_fold is not None:
                        card.inst_fold.set_open(True)
                else:
                    section = card.sections.get("excel")
                    if section is not None:
                        section.set_open(True)
                self.apply_issues()
            widget = self._fields.get(key, (None, None))[0]
        elif key[0] == "csv":
            self.nav.setCurrentRow(1)
            if key[1] != "*":
                self.targets_tabs.setCurrentIndex(key[1])
            widget = self._fields.get(key, (None, None))[0]
        else:
            self.nav.setCurrentRow(2)
            widget = self._fields.get(key, (None, None))[0]
        if widget is not None:
            def show():
                try:
                    widget.setFocus()
                    if key[0] == "step":
                        self.editor_area.ensureWidgetVisible(widget)
                except RuntimeError:
                    pass
            QTimer.singleShot(0, show)

    def validate_and_accept(self):
        self.validate_now(force=True)
        if self.issues:
            self._goto_first_issue()
            self.toast("Perbaiki isian yang bertanda merah sebelum menyimpan.", bad=True)
            return
        self.accept()

    # ------------------------------------------------------------------ hasil
    def get_column_options(self):
        return self.column_options()

    @staticmethod
    def _export_step(step):
        out = {
            "name_before": step["name_before"], "name_after": step["name_after"],
            "message_before": step["message_before"], "input_type": step["input_type"],
            "groups": [export_group(g) for g in step["groups"]],
        }
        if step["input_type"] == "instrument":
            out["auto"] = json.loads(json.dumps(step["auto"]))
            if step.get("hidden"):
                out["hidden"] = True
        if step.get("cells"):
            out["cells"] = dict(step["cells"])
        if step.get("on_ng") == "end":  # hanya ditulis bila bukan bawaan (Ulangi)
            out["on_ng"] = "end"
        if step.get("lock") and step["input_type"] in ("operator", "barcode"):  # r19: hanya ditulis bila aktif
            out["lock"] = True
        return out

    def get_config(self):
        self.config["steps"] = [self._export_step(step) for step in self.steps]
        self.config["display_title"] = self.title_input.text().strip() or "BARCODE DATA INPUT"
        self.config["end_popup"] = {
            "enabled": self.end_popup_enabled.isChecked(),
            "message": self.end_popup_message.text().strip() or "Data telah tersimpan.",
        }
        self.config["ip_link"] = {
            "enabled": self.ip_enabled.isChecked(),
            "host": self.ip_host.text().strip(),
            "port": self.ip_port.value(),
        }
        self.config.pop("ng_mode", None)  # opsi NG kini per Step (step.on_ng)
        live_targets = self._live_targets()
        used_columns = {k for t in live_targets for k in t["columns"]}
        self.config["saving"] = {
            "enabled": self.save_enabled.isChecked(),
            "targets": live_targets,
            "line": self.line_input.text().strip(),
            "result_text": self.result_input.text().strip(),
            "column_names": {key: field.text().strip() or key for key, field in self.column_names.items()
                             if not key.startswith(("nilai_step_", "create_")) or key in used_columns},  # nilai instrumen/Create: hanya yang dipilih
        }
        if self.result_source.currentData() == "judge":
            self.config["saving"]["result_source"] = "judge"
        for t in self.target_widgets:  # kolom terpilih yang disembunyikan dari pilihan: nama tetap tersimpan
            for key in t.get("hidden_cols", []):
                if key in self._configured_names and key not in self.config["saving"]["column_names"]:
                    self.config["saving"]["column_names"][key] = self._configured_names[key]
        if self.create_model:
            self.config["create_data"] = [dict({"id": it["id"], "name": it["name"], "value": it["value"]},
                                               **({"hide_choice": True} if it["hide_choice"] else {})) for it in self.create_model]
        else:
            self.config.pop("create_data", None)
        titles = {k: v for k, v in self.layout_titles.items() if v.strip()}
        auto_cols = max((len(st["groups"]) for st in self.steps), default=0)
        cols = self.layout_cols if self.layout_cols > auto_cols else 0
        if titles or cols:
            self.config["table_layout"] = dict({"titles": titles}, **({"cols": cols} if cols else {}))
        else:
            self.config.pop("table_layout", None)
        self.config["dat_saving"] = {
            "enabled": self.dat_enabled.isChecked(),
            "destination": self.dat_destination.text().strip(),
            "filename": self.dat_filename.text().strip(),
        }
        if self.dat_filter.currentData() in ("ok", "ng"):  # r20: ditulis hanya bila bukan bawaan (config lama tak berubah)
            self.config["dat_saving"]["filter"] = self.dat_filter.currentData()
        # Kunci opsional: hanya ditulis jika sudah ada di config atau berbeda dari bawaan (config lama tak berubah).
        devices = json.loads(json.dumps(self.devices))
        if "devices" in self.config or devices != normalize_devices({}):
            self.config["devices"] = devices
        return self.config
