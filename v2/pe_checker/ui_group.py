"""PE Checker v2 - modul ui_group (kode dipindah apa adanya dari PE_Checker_v2.py r16)."""
from pathlib import Path
from PySide6.QtWidgets import QWidget, QHBoxLayout, QLineEdit, QSpinBox, QComboBox, QCheckBox, QFileDialog, QDoubleSpinBox
from .config import DEVICE_LABELS, DIO_ACTIONS, DIO_TEXT_MAX, DIO_PORTS, DMM_FUNCTIONS, DMM_RESOLUTIONS, EXCEL_MSG_FOUND_NG, EXCEL_MSG_NOTFOUND_NG, INSTRUMENT_MODES, PSU_ACTIONS, PSU_MAX_I, PSU_MAX_V
from .ui_widgets import Button, Form, MODE_LABELS
from .step_model import group_modes, workbook_sheetnames
from .ui_parts import Fold

class GroupCard(Fold):
    """Satu Data pada sebuah step, sebagai kartu yang bisa dilipat."""

    def __init__(self, dlg, si, gi, step, g):
        super().__init__("", None, card=True)
        self.dlg, self.si, self.gi, self.step, self.g = dlg, si, gi, step, g
        self.w = {}
        self.sections = {}
        self.inst_fold = None
        self._rows = {}
        self._form = None
        self.set_builder(self._build)
        self.refresh_head()

    # ---------------------------------------------------------------- tampilan ringkas
    def active_labels(self):
        g = self.g
        return [label for label, on in (("Excel", g["excel_enabled"]), ("Karakter", g["char_enabled"]),
                                         ("Unik", g["unique"])) if on]

    def refresh_head(self):
        g = self.g
        name = g["name"].strip()
        self.set_title(f"Data {self.gi + 1}" + (f" — {name}" if name else ""))
        if g["mode"] in INSTRUMENT_MODES:
            self.set_summary(f"{DEVICE_LABELS[g['mode']]}: {self._inst_summary()}")
            for key, section in self.sections.items():
                section.set_summary(self._section_summary(key))
            self.refresh_badges()
            return
        if g["mode"] == "all":
            mode_text = "Seluruh barcode"
        elif g["mode"] == "operator_name":
            mode_text = "Nama operator"
        else:
            mode_text = f"Karakter ke-{g['start']}, {g['length']} buah"
        active = self.active_labels()
        self.set_summary(mode_text + ("  ·  Validasi: " + ", ".join(active) if active else ""))
        for key, section in self.sections.items():
            section.set_summary(self._section_summary(key))
        self.refresh_badges()

    def _section_summary(self, key):
        g = self.g
        if key == "excel":
            if not g["excel_enabled"]:
                return "Nonaktif"
            scope = "Semua sheet" if g["xlsx_sheet_mode"] == "all" else (g["xlsx_sheet_name"] or "?")
            return (f"Kol {g['xlsx_column'] or '?'} · {scope} · {g['xlsx_match_chars']} awal · "
                    f"{'OK' if g['excel_found_result'] == 'ok' else 'NG'} jika ada")
        if key == "char":
            if not g["char_enabled"]:
                return "Nonaktif"
            return f"Ke-{g['char_start']} s/d {g['char_start'] + g['char_length'] - 1} = {g['char_expected']}"
        if not g["unique"]:
            return "Nonaktif"
        return "Tidak boleh sama dalam satu siklus"

    def _inst_summary(self):
        mode = self.g["mode"]
        p = self.g["inst"][mode]
        limits = ""
        if mode in ("dmm", "psu") and (p["min"] or p["max"]):
            limits = f" · batas {p['min'] or '-'} .. {p['max'] or '-'}"
        if mode == "dmm":
            func = next(f[1] for f in DMM_FUNCTIONS if f[0] == p["function"])
            return f"{func} · range {p['range']} · {p['samples']} sampel{limits}" + (" · selalu jalankan" if p["always"] else "")
        if mode == "psu":
            tail = " · selalu jalankan" if p["always"] else ""
            if p["action"] == "on":
                return f"Set {p['voltage']:g} V / {p['current_limit']:g} A, output ON{limits}{tail}"
            return ("Output OFF" if p["action"] == "off" else f"Baca saja{limits}") + tail
        action = next(a[1] for a in DIO_ACTIONS if a[0] == p["action"])
        target = f"bit {p['bit']}" if p["action"].endswith("bit") else f"port {p['port'] if p['port'] < 2 else '0+1'}"
        extra = f" = {p['value']}" if p["action"].startswith("write") else (f", tunggu = {p['wait_value']}" if p["wait"] else "")
        if p["action"] == "read_bit" and p.get("expect", "") != "":
            extra += ", harapan = " + (p["text_1"] if p["expect"] == "1" else p["text_0"])
        return f"{action} {target}{extra}" + (" · selalu jalankan" if p["always"] else "")

    def own_issues(self):
        return [k for k in self.dlg.issues if k[0] == "step" and k[1] == self.si and k[2] == self.gi]

    def refresh_badges(self):
        own = self.own_issues()
        self.set_badge("Ada isian yang perlu diperbaiki" if own else "", "err")
        for key, section in self.sections.items():
            bad = key == "excel" and any(k[3].startswith("xlsx") for k in own)
            section.set_badge("Ada isian yang perlu diperbaiki" if bad else "", "err")
        if self.inst_fold is not None:
            bad_inst = any(k[3].startswith("inst") for k in own)
            self.inst_fold.set_badge("Ada isian yang perlu diperbaiki" if bad_inst else "", "err")

    # ---------------------------------------------------------------- isi kartu
    def _field(self, label_key, widget):
        return self.dlg.field(("step", self.si, self.gi, label_key), widget)

    def _bind(self, widget):
        if isinstance(widget, QLineEdit):
            widget.textChanged.connect(self._changed)
        elif isinstance(widget, (QSpinBox, QDoubleSpinBox)):
            widget.valueChanged.connect(self._changed)
        elif isinstance(widget, QComboBox):
            widget.currentTextChanged.connect(self._changed)
        elif isinstance(widget, QCheckBox):
            widget.toggled.connect(self._changed)
        return widget

    def _update_range_rows(self):
        mode = self.g["mode"]
        instrument = mode in INSTRUMENT_MODES
        for key in ("start", "length"):
            self._form.setRowVisible(self.w[key], mode == "length")
        # Validasi Excel/Karakter/Unik berlaku untuk barcode terpindai, bukan untuk Data instrumen.
        for section in self.sections.values():
            self._form.setRowVisible(section, not instrument)
        if self.inst_fold is not None:
            self._form.setRowVisible(self.inst_fold, instrument)
        if "hidden" in self.w:  # hanya Data instrumen di Step Instrumen otomatis
            self._form.setRowVisible(self.w["hidden"], instrument and self.step["input_type"] == "instrument")

    def _build(self):
        g, w = self.g, self.w
        body = QWidget()
        form = Form(body)
        self._form = form
        w["name"] = QLineEdit(g["name"])
        w["name"].setPlaceholderText("Nama kolom, misalnya Kode")
        w["mode"] = QComboBox()
        for mode_key in group_modes(self.step["input_type"]):
            w["mode"].addItem(MODE_LABELS[mode_key], mode_key)
        w["mode"].setCurrentIndex(max(0, w["mode"].findData(g["mode"])))
        w["start"] = QSpinBox(); w["start"].setRange(1, 9999); w["start"].setValue(g["start"])
        w["length"] = QSpinBox(); w["length"].setRange(1, 9999); w["length"].setValue(g["length"])
        w["judge_ok"] = QLineEdit(g["judge_ok"]); w["judge_ok"].setPlaceholderText("Contoh: PASS / ACCEPTED")
        w["judge_ng"] = QLineEdit(g["judge_ng"]); w["judge_ng"].setPlaceholderText("Contoh: FAIL / REJECT")
        form.addRow("Nama kolom", w["name"])
        form.addRow("Mode pengambilan", w["mode"])
        w["hidden"] = QCheckBox("Sembunyikan kolom ini dari tabel (tetap dijalankan)")
        w["hidden"].setChecked(bool(g.get("hidden")))
        w["hidden"].setToolTip("Data tetap dijalankan dan tersimpan ke CSV/.dat. Bila NG atau ERR, kolom muncul di tabel.")
        form.addRow(w["hidden"])
        self._bind(w["hidden"])
        w["hide_choice"] = QCheckBox("Sembunyikan dari PILIHAN (daftar editor tabel dan opsi CSV); tetap berjalan")
        w["hide_choice"].setChecked(bool(g.get("hide_choice")))
        w["hide_choice"].setToolTip("Hanya mengurangi daftar pilihan di editor. Data tetap dijalankan, tampil di tabel, dan "
                                    "tetap tersimpan bila sudah dipilih. Berbeda dari 'Sembunyikan kolom dari tabel'.")
        form.addRow(w["hide_choice"])
        self._bind(w["hide_choice"])
        form.addRow("Mulai karakter ke-", w["start"])
        form.addRow("Jumlah karakter", w["length"])
        self._update_range_rows()
        bad_excel = any(k[3].startswith("xlsx") for k in self.own_issues())
        for key, title, builder in (("excel", "1. Database Excel", self._build_excel),
                                    ("char", "2. Karakter / format barcode", self._build_char),
                                    ("unique", "3. Data unik", self._build_unique)):
            section = Fold(title, builder, switch_text="Aktif")
            flag = {"excel": "excel_enabled", "char": "char_enabled", "unique": "unique"}[key]
            section.switch.setChecked(g[flag])
            section.switch.toggled.connect(lambda on, k=key, f=flag: self._section_toggled(k, f, on))
            self.sections[key] = section
            form.addRow(section)
            if key == "excel" and bad_excel:  # tertutup kecuali yang bermasalah
                section.set_open(True)
        self.inst_fold = Fold("Parameter perangkat", self._build_inst)
        self.inst_fold.set_title(self._inst_title())
        form.addRow(self.inst_fold)
        if g["mode"] in INSTRUMENT_MODES:
            self.inst_fold.set_open(True)
        self._update_range_rows()
        form.addRow("Judge jika valid", w["judge_ok"])
        form.addRow("Judge jika tidak valid", w["judge_ng"])
        for key in ("name", "mode", "start", "length", "judge_ok", "judge_ng"):
            self._bind(w[key])
        self.refresh_head()
        return body

    def _section_toggled(self, key, flag, on):
        self.g[flag] = bool(on)
        section = self.sections[key]
        if section.body() is not None:
            section.body().setEnabled(bool(on))
        if on:
            section.set_open(True)
        self.refresh_head()
        self.dlg.group_changed(self.si)

    def _build_excel(self):
        g, w = self.g, self.w
        body = QWidget()
        f = Form(body)
        w["excel_found"] = QComboBox()
        w["excel_found"].addItem("NG (ditolak)", "ng")
        w["excel_found"].addItem("OK (diterima)", "ok")
        w["excel_found"].setCurrentIndex(max(0, w["excel_found"].findData(g["excel_found_result"])))
        path_row = QWidget()
        pl = QHBoxLayout(path_row)
        pl.setContentsMargins(0, 0, 0, 0)
        w["xlsx_path"] = QLineEdit(g["xlsx_path"])
        w["xlsx_path"].setPlaceholderText("Pilih file database .xlsx")
        browse = Button("Pilih file…")
        pl.addWidget(w["xlsx_path"], 1)
        pl.addWidget(browse)
        w["xlsx_column"] = QLineEdit(g["xlsx_column"]); w["xlsx_column"].setMaximumWidth(100)
        w["xlsx_match_chars"] = QSpinBox(); w["xlsx_match_chars"].setRange(1, 9999)
        w["xlsx_match_chars"].setValue(g["xlsx_match_chars"])
        w["xlsx_sheet_mode"] = QComboBox()
        w["xlsx_sheet_mode"].addItem("Sheet tertentu", "specific")
        w["xlsx_sheet_mode"].addItem("Semua sheet", "all")
        w["xlsx_sheet_mode"].setCurrentIndex(max(0, w["xlsx_sheet_mode"].findData(g["xlsx_sheet_mode"])))
        w["xlsx_sheet_name"] = QComboBox()
        w["xlsx_sheet_name"].setEditable(True)
        w["xlsx_sheet_name"].setInsertPolicy(QComboBox.InsertPolicy.NoInsert)
        w["xlsx_sheet_name"].setMinimumWidth(180)
        self._load_sheets(g["xlsx_sheet_name"], quiet=True)
        w["excel_error"] = QLineEdit(g["excel_error"])
        w["excel_popup"] = QCheckBox("Tampilkan pop-up untuk error Excel")
        w["excel_popup"].setChecked(g["excel_popup"])
        f.addRow("Hasil jika barcode ADA di Excel", w["excel_found"])
        f.addRow("File database Excel", self._field_path(path_row))
        f.addRow("Kolom Excel", self._field("xlsx_column", w["xlsx_column"]))
        f.addRow("Cocokkan karakter awal", w["xlsx_match_chars"])
        f.addRow("Cakupan sheet", w["xlsx_sheet_mode"])
        f.addRow("Nama sheet", self._field("xlsx_sheet_name", w["xlsx_sheet_name"]))
        f.addRow("Pesan jika NG", w["excel_error"])
        f.addRow(w["excel_popup"])
        browse.clicked.connect(self._browse_xlsx)
        w["xlsx_path"].editingFinished.connect(lambda: self._load_sheets(w["xlsx_sheet_name"].currentText()))
        w["excel_found"].currentIndexChanged.connect(self._found_changed)
        for key in ("excel_found", "xlsx_path", "xlsx_column", "xlsx_match_chars", "xlsx_sheet_mode",
                    "xlsx_sheet_name", "excel_error", "excel_popup"):
            self._bind(w[key])
        w["xlsx_sheet_mode"].currentIndexChanged.connect(self._sheet_mode_enable)
        self._sheet_mode_enable()
        body.setEnabled(g["excel_enabled"])
        return body

    def _field_path(self, row):
        return self.dlg.field(("step", self.si, self.gi, "xlsx_path"), row, mark=self.w["xlsx_path"])

    def _sheet_mode_enable(self, *_):
        self.w["xlsx_sheet_name"].setEnabled(self.w["xlsx_sheet_mode"].currentData() == "specific")

    def _found_changed(self, *_):
        w = self.w
        ok_mode = w["excel_found"].currentData() == "ok"
        current = w["excel_error"].text().strip()
        if ok_mode and current in ("", EXCEL_MSG_FOUND_NG):
            w["excel_error"].setText(EXCEL_MSG_NOTFOUND_NG)
        elif not ok_mode and current in ("", EXCEL_MSG_NOTFOUND_NG):
            w["excel_error"].setText(EXCEL_MSG_FOUND_NG)

    def _load_sheets(self, keep, quiet=False):
        combo = self.w["xlsx_sheet_name"]
        path = self.w["xlsx_path"].text().strip() if "xlsx_path" in self.w else self.g["xlsx_path"]
        names = []
        try:
            if path and Path(path).is_file():
                names = workbook_sheetnames(path)[0]
        except (OSError, ValueError):
            pass
        combo.blockSignals(True)
        combo.clear()
        combo.addItems(names)
        if keep:
            idx = combo.findText(keep)
            if idx >= 0:
                combo.setCurrentIndex(idx)
            else:
                combo.setEditText(keep)
        combo.blockSignals(False)
        if not quiet:
            self._changed()

    def _browse_xlsx(self):
        path, _ = QFileDialog.getOpenFileName(
            self, "Pilih database Excel", self.w["xlsx_path"].text().strip() or str(Path.home()),
            "Excel Workbook (*.xlsx)")
        if path:
            self.w["xlsx_path"].setText(path)
            self._load_sheets(self.w["xlsx_sheet_name"].currentText())

    def _build_char(self):
        g, w = self.g, self.w
        body = QWidget()
        f = Form(body)
        w["char_start"] = QSpinBox(); w["char_start"].setRange(1, 9999); w["char_start"].setValue(g["char_start"])
        w["char_length"] = QSpinBox(); w["char_length"].setRange(1, 9999); w["char_length"].setValue(g["char_length"])
        w["char_expected"] = QLineEdit(g["char_expected"]); w["char_expected"].setPlaceholderText("Contoh: ABC")
        w["char_error"] = QLineEdit(g["char_error"])
        w["char_popup"] = QCheckBox("Tampilkan pop-up untuk error karakter"); w["char_popup"].setChecked(g["char_popup"])
        f.addRow("Mulai dari karakter ke-", w["char_start"])
        f.addRow("Jumlah karakter", w["char_length"])
        f.addRow("Karakter yang diwajibkan", w["char_expected"])
        f.addRow("Pesan error", w["char_error"])
        f.addRow(w["char_popup"])
        for key in ("char_start", "char_length", "char_expected", "char_error", "char_popup"):
            self._bind(w[key])
        body.setEnabled(g["char_enabled"])
        return body

    def _build_unique(self):
        g, w = self.g, self.w
        body = QWidget()
        f = Form(body)
        w["unique_error"] = QLineEdit(g["unique_error"])
        w["unique_popup"] = QCheckBox("Tampilkan pop-up untuk error duplikat"); w["unique_popup"].setChecked(g["unique_popup"])
        f.addRow("Pesan error", w["unique_error"])
        f.addRow(w["unique_popup"])
        for key in ("unique_error", "unique_popup"):
            self._bind(w[key])
        body.setEnabled(g["unique"])
        return body

    # ---------------------------------------------------------------- parameter perangkat
    def _inst_title(self):
        mode = self.g["mode"]
        return f"Parameter {DEVICE_LABELS[mode].lower()}" if mode in INSTRUMENT_MODES else "Parameter perangkat"

    def _inst_field(self, key, widget):
        container = self.dlg.field(("step", self.si, self.gi, "inst_" + key), widget)
        self._rows[key] = container
        return container

    def _inst_row_visibility(self, *_):
        """Tampilkan hanya parameter yang relevan dengan aksi terpilih."""
        w, mode = self.w, self.g["mode"]
        if mode == "psu" and "i_action" in w:
            on = w["i_action"].currentData() == "on"
            for key in ("voltage", "current", "settle"):
                self._inst_form.setRowVisible(self._rows[key], on)
            self._inst_form.setRowVisible(self._rows["show"], w["i_action"].currentData() != "off")
            for key in ("min", "max"):
                self._inst_form.setRowVisible(self._rows[key], w["i_action"].currentData() != "off")
        if mode == "dio" and "i_action" in w:
            action = w["i_action"].currentData()
            self._inst_form.setRowVisible(self._rows["bit"], action.endswith("bit"))
            self._inst_form.setRowVisible(self._rows["port"], action.endswith("port"))
            self._inst_form.setRowVisible(self._rows["value"], action.startswith("write"))
            for key in ("wait", "wait_value", "wait_timeout"):
                self._inst_form.setRowVisible(self._rows[key], action.startswith("read"))
            for key in ("expect", "text_1", "text_0"):  # r18: hanya untuk Baca bit
                self._inst_form.setRowVisible(self._rows[key], action == "read_bit")
            wait_on = action.startswith("read") and w["i_wait"].isChecked()
            w["i_wait_value"].setEnabled(wait_on)
            w["i_wait_timeout"].setEnabled(wait_on)

    def _build_inst(self):
        self._rows = {}
        body = QWidget()
        self._inst_form = form = Form(body)
        mode = self.g["mode"]
        {"dmm": self._build_dmm, "psu": self._build_psu, "dio": self._build_dio}.get(mode, lambda f: None)(form)
        self._inst_mode = mode
        self._inst_row_visibility()
        return body

    def _spin(self, low, high, value, suffix=""):
        spin = QSpinBox()
        spin.setRange(low, high)
        spin.setValue(value)
        if suffix:
            spin.setSuffix(suffix)
        return spin

    def _dspin(self, high, value, suffix):
        spin = QDoubleSpinBox()
        spin.setRange(0, high)
        spin.setDecimals(3)
        spin.setSingleStep(0.1)
        spin.setValue(value)
        spin.setSuffix(suffix)
        return spin

    def _finish_inst(self, keys):
        for key in keys:
            self._bind(self.w[key])

    def _build_dmm(self, f):
        p, w = self.g["inst"]["dmm"], self.w
        w["i_function"] = QComboBox()
        for key, label, _scpi, _unit in DMM_FUNCTIONS:
            w["i_function"].addItem(label, key)
        w["i_function"].setCurrentIndex(max(0, w["i_function"].findData(p["function"])))
        w["i_range"] = QLineEdit(p["range"])
        w["i_range"].setPlaceholderText("auto, atau angka (mis. 10)")
        w["i_resolution"] = QComboBox()
        for res in DMM_RESOLUTIONS:
            w["i_resolution"].addItem(res or "Bawaan", res)
        w["i_resolution"].setCurrentIndex(max(0, w["i_resolution"].findData(p["resolution"])))
        w["i_delay"] = self._spin(0, 60000, p["delay_ms"], " ms")
        w["i_samples"] = self._spin(1, 1000, p["samples"])
        w["i_unit"] = QLineEdit(p["unit"])
        w["i_unit"].setPlaceholderText("kosong = otomatis menurut fungsi")
        w["i_decimals"] = self._spin(0, 9, p["decimals"])
        w["i_min"] = QLineEdit(p["min"]); w["i_min"].setPlaceholderText("kosong = tidak dinilai")
        w["i_max"] = QLineEdit(p["max"]); w["i_max"].setPlaceholderText("kosong = tidak dinilai")
        w["i_error"] = QLineEdit(p["error"])
        w["i_popup"] = QCheckBox("Tampilkan pop-up untuk NG multimeter"); w["i_popup"].setChecked(p["popup"])
        w["i_always"] = QCheckBox("Selalu jalankan (aksi pembersih)"); w["i_always"].setChecked(p["always"])
        w["i_always"].setToolTip("Tetap dijalankan walau Data sebelumnya NG, mis. Output OFF supaya output tidak tertinggal menyala.")
        f.addRow("Fungsi", w["i_function"])
        f.addRow("Range", self._inst_field("range", w["i_range"]))
        f.addRow("Resolusi (hanya dengan range angka)", self._inst_field("resolution", w["i_resolution"]))
        f.addRow("Tunda sebelum ukur", w["i_delay"])
        f.addRow("Jumlah sampel (rata-rata)", w["i_samples"])
        f.addRow("Satuan tampilan", w["i_unit"])
        f.addRow("Jumlah desimal", w["i_decimals"])
        f.addRow("Batas Min", self._inst_field("min", w["i_min"]))
        f.addRow("Batas Max", self._inst_field("max", w["i_max"]))
        f.addRow("Pesan jika NG", w["i_error"])
        f.addRow(w["i_popup"])
        f.addRow(w["i_always"])
        self._finish_inst(["i_function", "i_range", "i_resolution", "i_delay", "i_samples", "i_unit", "i_decimals",
                           "i_min", "i_max", "i_error", "i_popup", "i_always"])

    def _build_psu(self, f):
        p, w = self.g["inst"]["psu"], self.w
        w["i_action"] = QComboBox()
        for key, label in PSU_ACTIONS:
            w["i_action"].addItem(label, key)
        w["i_action"].setCurrentIndex(max(0, w["i_action"].findData(p["action"])))
        w["i_voltage"] = self._dspin(PSU_MAX_V, p["voltage"], " V")
        w["i_current"] = self._dspin(PSU_MAX_I, p["current_limit"], " A")
        w["i_settle"] = self._spin(0, 60000, p["settle_ms"], " ms")
        self._psu_initial = {"voltage": w["i_voltage"].value(), "current_limit": w["i_current"].value(),
                             "settle_ms": w["i_settle"].value()}
        w["i_show"] = QComboBox()
        w["i_show"].addItem("Tegangan terukur (V)", "v")
        w["i_show"].addItem("Arus terukur (A)", "i")
        w["i_show"].setCurrentIndex(max(0, w["i_show"].findData(p["show"])))
        w["i_min"] = QLineEdit(p["min"]); w["i_min"].setPlaceholderText("pada nilai terukur; kosong = tidak dinilai")
        w["i_max"] = QLineEdit(p["max"]); w["i_max"].setPlaceholderText("pada nilai terukur; kosong = tidak dinilai")
        w["i_error"] = QLineEdit(p["error"])
        w["i_popup"] = QCheckBox("Tampilkan pop-up untuk NG power supply"); w["i_popup"].setChecked(p["popup"])
        w["i_always"] = QCheckBox("Selalu jalankan (aksi pembersih)"); w["i_always"].setChecked(p["always"])
        w["i_always"].setToolTip("Tetap dijalankan walau Data sebelumnya NG, mis. Output OFF supaya output tidak tertinggal menyala.")
        f.addRow("Aksi", w["i_action"])
        f.addRow("Tegangan set", self._inst_field("voltage", w["i_voltage"]))
        f.addRow("Batas arus", self._inst_field("current", w["i_current"]))
        f.addRow("Waktu tunggu settling", self._inst_field("settle", w["i_settle"]))
        f.addRow("Nilai yang ditampilkan", self._inst_field("show", w["i_show"]))
        f.addRow("Batas Min", self._inst_field("min", w["i_min"]))
        f.addRow("Batas Max", self._inst_field("max", w["i_max"]))
        f.addRow("Pesan jika NG", w["i_error"])
        f.addRow(w["i_popup"])
        f.addRow(w["i_always"])
        self._finish_inst(["i_action", "i_voltage", "i_current", "i_settle", "i_show", "i_min", "i_max", "i_error", "i_popup",
                           "i_always"])
        w["i_action"].currentIndexChanged.connect(self._inst_row_visibility)

    def _build_dio(self, f):
        p, w = self.g["inst"]["dio"], self.w
        w["i_action"] = QComboBox()
        for key, label in DIO_ACTIONS:
            w["i_action"].addItem(label, key)
        w["i_action"].setCurrentIndex(max(0, w["i_action"].findData(p["action"])))
        w["i_bit"] = self._spin(0, 15, p["bit"])
        w["i_port"] = QComboBox()
        for key, label in DIO_PORTS:
            w["i_port"].addItem(label, key)
        w["i_port"].setCurrentIndex(max(0, w["i_port"].findData(p["port"])))
        w["i_value"] = self._spin(0, 65535, p["value"])
        w["i_wait"] = QCheckBox("Tunggu sampai nilai sama dengan:"); w["i_wait"].setChecked(p["wait"])
        w["i_wait_value"] = self._spin(0, 65535, p["wait_value"])
        w["i_wait_timeout"] = self._spin(0, 120000, p["wait_timeout_ms"], " ms")
        w["i_expect"] = QComboBox()
        for key, label in (("", "Tidak dinilai (hanya dibaca)"), ("1", "1 (Data NG bila terbaca 0)"), ("0", "0 (Data NG bila terbaca 1)")):
            w["i_expect"].addItem(label, key)
        w["i_expect"].setCurrentIndex(max(0, w["i_expect"].findData(p["expect"])))
        w["i_expect"].setToolTip("Kosong = Data tidak dinilai: selalu OK bila pembacaan berhasil. Bila diisi, Data NG jika nilai terbaca berbeda "
                                 "(pesan NG = 'Pesan jika NG'). Teks di tabel/CSV tetap nilai yang SEBENARNYA terbaca.")
        w["i_text_1"] = QLineEdit(p["text_1"]); w["i_text_1"].setMaxLength(DIO_TEXT_MAX)
        w["i_text_0"] = QLineEdit(p["text_0"]); w["i_text_0"].setMaxLength(DIO_TEXT_MAX)
        w["i_text_1"].setToolTip("Teks yang tampil di tabel dan masuk CSV bila bit terbaca 1 (bawaan 1). Contoh: ON. Kosong = bawaan.")
        w["i_text_0"].setToolTip("Teks yang tampil di tabel dan masuk CSV bila bit terbaca 0 (bawaan 0). Contoh: OFF. Kosong = bawaan.")
        w["i_error"] = QLineEdit(p["error"])
        w["i_popup"] = QCheckBox("Tampilkan pop-up untuk NG digital IO"); w["i_popup"].setChecked(p["popup"])
        w["i_always"] = QCheckBox("Selalu jalankan (aksi pembersih)"); w["i_always"].setChecked(p["always"])
        w["i_always"].setToolTip("Tetap dijalankan walau Data sebelumnya NG, mis. Output OFF supaya output tidak tertinggal menyala.")
        f.addRow("Aksi", w["i_action"])
        f.addRow("Nomor bit (0-15)", self._inst_field("bit", w["i_bit"]))
        f.addRow("Port", self._inst_field("port", w["i_port"]))
        f.addRow("Nilai yang ditulis", self._inst_field("value", w["i_value"]))
        f.addRow("Tunggu nilai", self._inst_field("wait", w["i_wait"]))
        f.addRow("Nilai yang ditunggu", self._inst_field("wait_value", w["i_wait_value"]))
        f.addRow("Timeout (timeout = NG)", self._inst_field("wait_timeout", w["i_wait_timeout"]))
        f.addRow("Nilai yang diharapkan", self._inst_field("expect", w["i_expect"]))
        f.addRow("Teks tampilan untuk nilai 1", self._inst_field("text_1", w["i_text_1"]))
        f.addRow("Teks tampilan untuk nilai 0", self._inst_field("text_0", w["i_text_0"]))
        f.addRow("Pesan jika NG", w["i_error"])
        f.addRow(w["i_popup"])
        f.addRow(w["i_always"])
        self._finish_inst(["i_action", "i_bit", "i_port", "i_value", "i_wait", "i_wait_value", "i_wait_timeout", "i_expect", "i_text_1", "i_text_0", "i_error", "i_popup",
                           "i_always"])
        w["i_action"].currentIndexChanged.connect(self._inst_row_visibility)
        w["i_wait"].toggled.connect(self._inst_row_visibility)

    def _pull_inst(self):
        w, g = self.w, self.g
        mode = getattr(self, "_inst_mode", None)
        if mode != g["mode"] or "i_error" not in w:
            return
        p = g["inst"][mode]
        if mode == "dmm":
            p.update(function=w["i_function"].currentData(), range=w["i_range"].text().strip() or "auto",
                     resolution=w["i_resolution"].currentData() or "", delay_ms=w["i_delay"].value(),
                     samples=w["i_samples"].value(), unit=w["i_unit"].text().strip(), decimals=w["i_decimals"].value(),
                     min=w["i_min"].text().strip(), max=w["i_max"].text().strip())
        elif mode == "psu":
            p.update(action=w["i_action"].currentData(), voltage=w["i_voltage"].value(), current_limit=w["i_current"].value(),
                     settle_ms=w["i_settle"].value(), show=w["i_show"].currentData(),
                     min=w["i_min"].text().strip(), max=w["i_max"].text().strip())
            flagged = p.get("_invalid", {})
            for key, widget in (("voltage", "i_voltage"), ("current_limit", "i_current"), ("settle_ms", "i_settle")):
                if key in flagged and w[widget].value() != self._psu_initial[key]:
                    del flagged[key]  # user mengisi ulang nilai itu: tandanya hilang
            if not flagged:
                p.pop("_invalid", None)
        else:
            p.update(action=w["i_action"].currentData(), bit=w["i_bit"].value(), port=w["i_port"].currentData(),
                     value=w["i_value"].value(), wait=w["i_wait"].isChecked(), wait_value=w["i_wait_value"].value(),
                     wait_timeout_ms=w["i_wait_timeout"].value(), expect=w["i_expect"].currentData() or "",
                     text_1=w["i_text_1"].text().strip() or "1", text_0=w["i_text_0"].text().strip() or "0")
        p["error"] = w["i_error"].text()
        p["popup"] = w["i_popup"].isChecked()
        p["always"] = w["i_always"].isChecked()

    def _mode_changed(self):
        """Mode pengambilan berganti: bangun ulang parameter perangkat untuk mode baru."""
        for key in [k for k in self.w if k.startswith("i_")]:
            del self.w[key]
        for key in [k for k in self.dlg._fields if k[0] == "step" and k[1] == self.si and k[2] == self.gi and k[3].startswith("inst")]:
            del self.dlg._fields[key]
        self._inst_mode = None
        self.inst_fold.set_title(self._inst_title())
        self.inst_fold.reset_body()
        if self.g["mode"] in INSTRUMENT_MODES:
            self.inst_fold.set_open(True)

    # ---------------------------------------------------------------- sinkron ke model
    def _changed(self, *_):
        w, g = self.w, self.g
        if "name" in w:
            previous_mode = g["mode"]
            g["name"] = w["name"].text(); g["mode"] = w["mode"].currentData()
            g["start"] = w["start"].value(); g["length"] = w["length"].value()
            g["judge_ok"] = w["judge_ok"].text(); g["judge_ng"] = w["judge_ng"].text()
            self._update_range_rows()
            if g["mode"] != previous_mode:
                self._mode_changed()
        if "hide_choice" in w and g.get("hide_choice") != w["hide_choice"].isChecked():
            g["hide_choice"] = w["hide_choice"].isChecked()
            self.dlg._choices_changed()
        if "hidden" in w:
            g["hidden"] = (w["hidden"].isChecked() and self.step["input_type"] == "instrument"
                           and g["mode"] in INSTRUMENT_MODES)
        if any(k.startswith("i_") for k in w):
            self._pull_inst()
        if "xlsx_path" in w:
            g["excel_found_result"] = w["excel_found"].currentData() or "ng"
            g["xlsx_path"] = w["xlsx_path"].text().strip()
            g["xlsx_column"] = w["xlsx_column"].text().strip().upper()
            g["xlsx_match_chars"] = w["xlsx_match_chars"].value()
            g["xlsx_sheet_mode"] = w["xlsx_sheet_mode"].currentData()
            g["xlsx_sheet_name"] = w["xlsx_sheet_name"].currentText().strip()
            g["excel_error"] = w["excel_error"].text(); g["excel_popup"] = w["excel_popup"].isChecked()
            self.sections["excel"].set_title(
                "1. Database Excel — ditemukan = " + ("OK, tidak ditemukan = NG" if g["excel_found_result"] == "ok" else "NG"))
        if "char_start" in w:
            g["char_start"] = w["char_start"].value(); g["char_length"] = w["char_length"].value()
            g["char_expected"] = w["char_expected"].text(); g["char_error"] = w["char_error"].text()
            g["char_popup"] = w["char_popup"].isChecked()
        if "unique_error" in w:
            g["unique_error"] = w["unique_error"].text(); g["unique_popup"] = w["unique_popup"].isChecked()
        self.refresh_head()
        self.dlg.group_changed(self.si)
