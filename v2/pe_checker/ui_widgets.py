"""PE Checker v2 - modul ui_widgets (kode dipindah apa adanya dari PE_Checker_v2.py r16)."""
from PySide6.QtCore import Qt
from PySide6.QtWidgets import QLabel, QPushButton, QFormLayout, QSizePolicy

# ---------------------------------------------------------------------------
# DIALOG "EDIT PROGRAM" (v2): daftar step di kiri, editor step terpilih di kanan,
# navigasi samping (Step / Penyimpanan CSV / File .dat / Umum), validasi inline.
# Struktur hasil get_config() SAMA dengan versi lama (config.json tidak berubah).
# ---------------------------------------------------------------------------
MAX_GROUPS = 12
MODE_LABELS = {"length": "Jumlah karakter", "all": "Seluruh barcode", "operator_name": "Nama operator",
               "dmm": "Multimeter", "psu": "Power supply", "dio": "Digital IO"}
MAX_STEPS = 1000
BAD_FILENAME_CHARS = '<>:"/\\|?*'
FS_TTL = 4.0  # detik: hasil cek file/folder dipakai ulang supaya UI tidak menunggu share jaringan

APP_QSS = """
* { font-size: 13px; }
QDialog { background: #F4F6F8; }
QLabel#hint { color: #5B6573; }
QLabel#err { color: #B42318; font-size: 12px; }
QLabel#h1 { font-size: 18px; font-weight: bold; color: #111827; }
QLabel#status { color: #6B7280; padding: 4px 8px; }
QLabel#status[toast="true"] { background: #E7F5EC; color: #14532D; border-radius: 4px; }
QLabel#status[toast="true"][bad="true"] { background: #FDECEA; color: #B42318; }
QLabel#banner { background: #FEF3C7; color: #92400E; border: 1px solid #F59E0B; border-radius: 4px; padding: 6px 10px; }
QLabel#preview { background: #F3F4F6; color: #374151; border-radius: 4px; padding: 8px 10px; font-size: 13px; }
QSpinBox, QDoubleSpinBox { min-height: 24px; }
QLineEdit, QComboBox { border: 1px solid #8C97A5; border-radius: 4px; padding: 3px 6px;
    background: white; min-height: 24px; selection-background-color: #2563EB; }
QLineEdit:focus, QComboBox:focus { border: 2px solid #2563EB; }
QLineEdit:disabled, QComboBox:disabled { background: #E9EDF1; color: #6B7684; }
QLineEdit[invalid="true"], QComboBox[invalid="true"] { border: 2px solid #D92D20; background: #FFF5F4; }
QGroupBox[invalid="true"] { border: 2px solid #D92D20; }
QPushButton, QToolButton#more { border: 1px solid #8C97A5; border-radius: 4px; padding: 4px 12px; background: white; min-height: 24px; }
QPushButton:hover, QToolButton#more:hover { background: #EAF0F8; }
QPushButton:focus, QToolButton#more:focus { border: 2px solid #2563EB; }
QPushButton:disabled { color: #8A94A1; background: #ECEFF2; border-color: #C5CCD3; }
QToolButton#more::menu-indicator { image: none; }
QPushButton#primary { background: #1D4ED8; color: white; border-color: #1E40AF; font-weight: bold; padding: 4px 18px; }
QPushButton#primary:hover { background: #1E40AF; }
QPushButton#primary:disabled { background: #E5E7EB; border-color: #D1D5DB; color: #6B7280; }
QPushButton#link { border: none; background: transparent; color: #1D4ED8; text-decoration: underline; padding: 2px 6px; min-height: 0; }
QPushButton#link:hover { color: #1E40AF; background: transparent; }
QMenu { background: white; border: 1px solid #C5CCD3; padding: 4px; }
QMenu::item { padding: 6px 26px; }
QMenu::item:selected { background: #DCE8FF; color: #111827; }
QListWidget#nav { background: #1F2937; color: #E5E7EB; border: none; padding: 8px; outline: 0; }
QListWidget#nav::item { padding: 10px 12px; border-radius: 6px; margin-bottom: 2px; }
QListWidget#nav::item:selected { background: #2563EB; color: white; }
QListWidget#steps { background: white; border: 1px solid #C5CCD3; border-radius: 6px; outline: 0; }
QFrame#card { background: white; border: 1px solid #C5CCD3; border-radius: 8px; }
QFrame#section { background: #F8FAFC; border: 1px solid #DDE3E9; border-radius: 6px; }
QToolButton#fold { border: none; font-weight: bold; padding: 4px 2px; }
QToolButton#fold:focus { border: 2px solid #2563EB; border-radius: 4px; }
QGroupBox { border: 1px solid #C5CCD3; border-radius: 8px; margin-top: 12px; padding-top: 8px; background: white; }
QGroupBox::title { subcontrol-origin: margin; left: 10px; padding: 0 4px; font-weight: bold; }
QScrollArea { border: none; background: transparent; }
QTabWidget::pane { border: 1px solid #C5CCD3; border-radius: 8px; background: white; top: -1px; }
QTabBar::tab { background: #EEF1F4; border: 1px solid #C5CCD3; border-bottom: none; border-top-left-radius: 6px;
    border-top-right-radius: 6px; padding: 6px 16px; margin-right: 2px; color: #374151; }
QTabBar::tab:selected { background: white; color: #111827; font-weight: bold; }
QCheckBox:focus { color: #1D4ED8; }
"""

MAIN_QSS = """
QPushButton { border: 1px solid #8C97A5; border-radius: 4px; padding: 6px 14px; background: white; min-height: 24px; }
QPushButton:hover { background: #EAF0F8; }
QPushButton:disabled { color: #8A94A1; background: #ECEFF2; border-color: #C5CCD3; }
QLineEdit { border: 1px solid #8C97A5; border-radius: 4px; padding: 3px 6px; }
QLineEdit:focus { border: 2px solid #2563EB; }
QHeaderView::section { background: #E5EAF0; border: 1px solid #C5CCD3; padding: 6px; font-weight: bold; }
"""


class Button(QPushButton):
    """Tombol dialog: bukan tombol default, supaya Enter di kolom isian tidak menekannya."""

    def __init__(self, *args):
        super().__init__(*args)
        self.setAutoDefault(False)


class Form(QFormLayout):
    """Form dengan jarak label-field 12px dan lebar label seragam."""

    def __init__(self, parent=None, label_width=180):
        super().__init__(parent)
        self._label_width = label_width
        self.setHorizontalSpacing(12)
        self.setVerticalSpacing(8)
        self.setLabelAlignment(Qt.AlignLeft | Qt.AlignTop)
        self.setFieldGrowthPolicy(QFormLayout.AllNonFixedFieldsGrow)

    def addRow(self, *args):
        if len(args) == 2 and isinstance(args[0], str):
            label = QLabel(args[0])
            label.setMinimumWidth(self._label_width)
            label.setContentsMargins(0, 5, 0, 0)  # sejajar vertikal dengan tengah field
            return super().addRow(label, args[1])
        return super().addRow(*args)


class ElidedLabel(QLabel):
    """Label satu baris yang dipotong dengan "…" di kanan; teks penuh ada di tooltip."""

    def __init__(self, parent=None):
        super().__init__(parent)
        self._full = ""
        self.setSizePolicy(QSizePolicy.Ignored, QSizePolicy.Preferred)
        self.setMinimumWidth(10)

    def set_full_text(self, text):
        self._full = text
        self.setToolTip(text)
        self._elide()

    def resizeEvent(self, event):
        super().resizeEvent(event)
        self._elide()

    def _elide(self):
        self.setText(self.fontMetrics().elidedText(self._full, Qt.ElideRight, max(10, self.width() - 4)))
