"""PE Checker v2 - modul ui_operator (kode dipindah apa adanya dari PE_Checker_v2.py r16)."""
from pathlib import Path
from PySide6.QtWidgets import QVBoxLayout, QHBoxLayout, QLabel, QLineEdit, QPushButton, QTableWidget, QTableWidgetItem, QMessageBox, QHeaderView, QDialog, QFileDialog
from .config import MAX_OPERATORS, read_operators_file, resolve_operators_path

class OperatorDialog(QDialog):
    def __init__(self, operators, file_path, parent=None):
        super().__init__(parent)
        self.setWindowTitle("Tambah Operator")
        self.resize(700, 540)
        self.operators = {}
        self.operators_file = ""

        root = QVBoxLayout(self)
        root.addWidget(QLabel(
            "Kelola daftar barcode operator dan nama pekerja.\n"
            "Daftar disimpan di file JSON di bawah ini. Clone lain cukup diarahkan ke file yang sama."
        ))

        # Pilihan file JSON operator (refer / update)
        file_row = QHBoxLayout()
        file_row.addWidget(QLabel("File operator:"))
        self.file_input = QLineEdit(str(file_path))
        self.file_input.setPlaceholderText("Contoh: D:\\Shared\\operators.json")
        browse_btn = QPushButton("Pilih File...")
        file_row.addWidget(self.file_input, 1)
        file_row.addWidget(browse_btn)
        root.addLayout(file_row)
        self._last_path_text = self.file_input.text()
        self.loaded_mtime = self.file_mtime(self.current_path())

        self.table = QTableWidget(0, 2)
        self.table.setHorizontalHeaderLabels(["Barcode Operator", "Nama Pekerja"])
        self.table.horizontalHeader().setSectionResizeMode(QHeaderView.Stretch)
        for barcode, name in operators.items():
            self.add_row(barcode, name)
        root.addWidget(self.table)

        self.count_label = QLabel()
        root.addWidget(self.count_label)
        self.table.model().rowsInserted.connect(self.update_count)
        self.table.model().rowsRemoved.connect(self.update_count)
        self.update_count()

        buttons = QHBoxLayout()
        add_btn = QPushButton("Tambah Baris")
        remove_btn = QPushButton("Hapus Baris Terpilih")
        save_btn = QPushButton("Simpan")
        cancel_btn = QPushButton("Batal")
        add_btn.clicked.connect(self.add_row_checked)
        remove_btn.clicked.connect(self.remove_rows)
        browse_btn.clicked.connect(self.browse_file)
        self.file_input.editingFinished.connect(self.on_path_edited)
        save_btn.clicked.connect(self.validate_and_accept)
        cancel_btn.clicked.connect(self.reject)
        for btn in (add_btn, remove_btn): buttons.addWidget(btn)
        buttons.addStretch()
        buttons.addWidget(cancel_btn)
        buttons.addWidget(save_btn)
        root.addLayout(buttons)

    @staticmethod
    def file_mtime(path):
        try:
            return path.stat().st_mtime_ns
        except OSError:
            return None

    def current_path(self):
        return resolve_operators_path(self.file_input.text())

    def update_count(self, *_args):
        self.count_label.setText(f"Jumlah baris: {self.table.rowCount()} / {MAX_OPERATORS}")

    def add_row(self, barcode="", name=""):
        row = self.table.rowCount()
        self.table.insertRow(row)
        self.table.setItem(row, 0, QTableWidgetItem(str(barcode)))
        self.table.setItem(row, 1, QTableWidgetItem(str(name)))

    def add_row_checked(self):
        if self.table.rowCount() >= MAX_OPERATORS:
            QMessageBox.warning(self, "Batas operator", f"Maksimal {MAX_OPERATORS} operator.")
            return
        self.add_row()
        self.table.setCurrentCell(self.table.rowCount() - 1, 0)

    def remove_rows(self):
        rows = sorted({i.row() for i in self.table.selectionModel().selectedRows()}, reverse=True)
        if not rows and self.table.currentRow() >= 0:
            rows = [self.table.currentRow()]
        for row in rows:
            self.table.removeRow(row)

    def table_has_data(self):
        for row in range(self.table.rowCount()):
            for col in (0, 1):
                item = self.table.item(row, col)
                if item and item.text().strip():
                    return True
        return False

    def browse_file(self):
        chosen, _ = QFileDialog.getSaveFileName(
            self, "Pilih file operator (.json)", str(self.current_path()),
            "File JSON (*.json)", options=QFileDialog.DontConfirmOverwrite
        )
        if not chosen:
            return
        if not chosen.lower().endswith(".json"):
            chosen += ".json"
        self.file_input.setText(chosen)
        self._last_path_text = chosen
        self.load_from_file(Path(chosen))

    def on_path_edited(self):
        text = self.file_input.text()
        if text == self._last_path_text:
            return
        self._last_path_text = text
        self.load_from_file(self.current_path())

    def load_from_file(self, path):
        """Dipanggil setelah file diganti: jika file sudah ada, isinya jadi acuan."""
        operators, error = read_operators_file(path)
        if error:
            QMessageBox.warning(
                self, "File tidak bisa dibaca",
                f"File operator tidak bisa dibaca:\n{path}\n\n{error}\n\n"
                "Tabel tidak diubah. Menyimpan akan menimpa file tersebut."
            )
            self.loaded_mtime = self.file_mtime(path)
            return
        if not path.exists():
            self.loaded_mtime = None
            QMessageBox.information(
                self, "File baru",
                f"File belum ada. File baru akan dibuat saat Simpan:\n{path}"
            )
            return
        if self.table_has_data():
            reply = QMessageBox.question(
                self, "Muat isi file",
                f"File ini berisi {len(operators)} operator.\n\n"
                "Ya = ganti tabel dengan isi file (acuan bersama).\n"
                "Tidak = pertahankan tabel saat ini (isi file akan ditimpa saat Simpan).",
                QMessageBox.Yes | QMessageBox.No, QMessageBox.Yes
            )
            if reply != QMessageBox.Yes:
                self.loaded_mtime = self.file_mtime(path)
                return
        self.table.setRowCount(0)
        for barcode, name in operators.items():
            self.add_row(barcode, name)
        self.loaded_mtime = self.file_mtime(path)

    def validate_and_accept(self):
        if not self.file_input.text().strip():
            QMessageBox.warning(self, "File belum diisi", "Isi atau pilih file operator terlebih dahulu.")
            return
        result = {}
        for row in range(self.table.rowCount()):
            a = self.table.item(row, 0)
            b = self.table.item(row, 1)
            barcode = a.text().strip() if a else ""
            name = b.text().strip() if b else ""
            if not barcode and not name:
                continue
            if not barcode or not name:
                QMessageBox.warning(self, "Data belum lengkap", f"Lengkapi barcode dan nama pada baris {row + 1}.")
                return
            if barcode in result:
                QMessageBox.warning(self, "Barcode duplikat", f"Barcode {barcode} terdaftar lebih dari sekali.")
                return
            result[barcode] = name
        if len(result) > MAX_OPERATORS:
            QMessageBox.warning(self, "Batas operator", f"Maksimal {MAX_OPERATORS} operator (saat ini {len(result)}).")
            return
        path = self.current_path()
        if self.file_mtime(path) != self.loaded_mtime:
            reply = QMessageBox.question(
                self, "File berubah",
                f"File operator diubah (mungkin dari clone lain) sejak dibuka:\n{path}\n\n"
                "Menyimpan akan menimpa perubahan tersebut. Lanjutkan?",
                QMessageBox.Yes | QMessageBox.No, QMessageBox.No
            )
            if reply != QMessageBox.Yes:
                return
        self.operators = result
        self.operators_file = self.file_input.text().strip()
        self.accept()
