"""PE Checker v2 - modul ui_parts (kode dipindah apa adanya dari PE_Checker_v2.py r16)."""
import re
from PySide6.QtCore import Qt, QRect, QSize, Signal
from PySide6.QtGui import QColor, QFont, QFontMetrics, QPainter
from PySide6.QtWidgets import QVBoxLayout, QHBoxLayout, QLabel, QCheckBox, QListWidget, QToolButton, QFrame, QStyledItemDelegate, QStyle, QAbstractItemView
from .ui_widgets import ElidedLabel

class CsvRemap:
    """Memetakan ulang pilihan CSV yang terikat nomor urut step (kode_produk_n,
    data_step_S_group_G, nama kolom) mengikuti perpindahan/penghapusan step lewat id step."""

    def __init__(self, before, after):
        self.b, self.a = before, after
        self.a_prod = {sid: n for n, sid in after["prod"].items()}
        self.a_pos = {sid: s for s, sid in after["pos"].items()}
        self.b_pos_of = {sid: s for s, sid in before["pos"].items()}

    def col(self, key):
        """Key kolom baru, atau None jika step-nya sudah tidak ada/bukan barcode lagi."""
        found = re.fullmatch(r"nilai_step_(\d+)_group_(\d+)", key)
        if found:  # nilai instrumen: terikat posisi Step, dipetakan lewat id Step seperti data_step_S_group_G
            sid = self.b["pos"].get(int(found.group(1)))
            pos = self.a_pos.get(sid) if sid is not None else None
            return None if pos is None else f"nilai_step_{pos}_group_{found.group(2)}"
        if not key.startswith("kode_produk_"):
            return key
        try:
            n = int(key.rsplit("_", 1)[1])
        except ValueError:
            return None
        sid = self.b["prod"].get(n)
        m = self.a_prod.get(sid) if sid is not None else None
        return None if m is None else f"kode_produk_{m}"

    def data(self, key):
        found = re.fullmatch(r"data_step_(\d+)_group_(\d+)", key or "")
        if not found:
            return key or ""
        sid = self.b["pos"].get(int(found.group(1)))
        pos = self.a_pos.get(sid) if sid is not None else None
        return "" if pos is None else f"data_step_{pos}_group_{found.group(2)}"

    def _removed_pos(self, key):
        found = (re.fullmatch(r"kode_produk_(\d+)", key) or re.fullmatch(r"data_step_(\d+)_group_\d+", key)
                 or re.fullmatch(r"nilai_step_(\d+)_group_\d+", key))
        if not found:
            return None
        n = int(found.group(1))
        sid = self.b["prod"].get(n) if key.startswith("kode_produk_") else self.b["pos"].get(n)
        return self.b_pos_of.get(sid)

    def apply(self, state):
        removed = set()
        targets = []
        for t in state["targets"]:
            cols = []
            for key in t["columns"]:
                new = self.col(key)
                if new is None:
                    pos = self._removed_pos(key)
                    if pos is not None:
                        removed.add(pos)
                else:
                    cols.append(new)
            entry = {"columns": cols}
            for n in (1, 2):
                old = t[f"data{n}"]
                new = self.data(old)
                if old and not new:
                    pos = self._removed_pos(old)
                    if pos is not None:
                        removed.add(pos)
                entry[f"data{n}"] = new
            targets.append(entry)
        names = {}
        for key, text in state["names"].items():
            new = self.col(key)
            if new is None:
                continue
            if text == self.b["labels"].get(key):  # nama bawaan lama memuat nomor step: pakai bawaan baru
                continue
            names[new] = text
        return {"targets": targets, "names": names}, removed


class StepListWidget(QListWidget):
    """Daftar Step yang bisa diseret untuk mengubah posisi. Qt TIDAK memindahkan item sendiri: dialog memindahkan Step di
    modelnya (step_moved), lalu daftar dibangun ulang. Garis biru tebal menandai tempat Step akan dijatuhkan."""
    step_moved = Signal(int, int)    # indeks asal, indeks tujuan (setelah dipindah)
    drag_refused = Signal(str)

    def __init__(self):
        super().__init__()
        self.setDragEnabled(True)
        self.setAcceptDrops(True)
        self.setDragDropMode(QAbstractItemView.InternalMove)
        self.setDefaultDropAction(Qt.MoveAction)
        self.setDropIndicatorShown(False)  # diganti garis sendiri (paintEvent)
        self._drop_at = None
        self.drag_blocked = lambda: ""    # dialog: teks alasan bila seret tidak boleh (mis. filter aktif), "" = boleh

    def _slot(self, pos):
        """Posisi sisip 0..jumlah dari koordinat viewport."""
        index = self.indexAt(pos)
        if not index.isValid():
            return self.count()
        return index.row() + (1 if pos.y() >= self.visualRect(index).center().y() else 0)

    def startDrag(self, actions):
        reason = self.drag_blocked()
        if reason:
            self.drag_refused.emit(reason)
            return
        super().startDrag(actions)

    def dragMoveEvent(self, event):
        self._drop_at = self._slot(event.position().toPoint())
        self.viewport().update()
        event.accept()

    def dragLeaveEvent(self, event):
        self._drop_at = None
        self.viewport().update()
        super().dragLeaveEvent(event)

    def dropEvent(self, event):
        slot = self._slot(event.position().toPoint())
        src = self.currentRow()
        self._drop_at = None
        self.viewport().update()
        event.setDropAction(Qt.IgnoreAction)
        event.ignore()
        if src < 0:
            return
        dst = slot - 1 if slot > src else slot
        if dst != src:
            self.step_moved.emit(src, dst)

    def paintEvent(self, event):
        super().paintEvent(event)
        if self._drop_at is None or self.count() == 0:
            return
        slot = min(self._drop_at, self.count())
        if slot < self.count():
            y = self.visualRect(self.indexFromItem(self.item(slot))).top()
        else:
            y = self.visualRect(self.indexFromItem(self.item(self.count() - 1))).bottom()
        painter = QPainter(self.viewport())
        painter.setPen(Qt.NoPen)
        painter.setBrush(QColor("#2563EB"))
        painter.drawRect(0, y - 1, self.viewport().width(), 3)
        painter.drawEllipse(2, y - 4, 8, 8)
        painter.end()


class StepDelegate(QStyledItemDelegate):
    """Baris daftar step: nomor rata kanan, judul tebal, subbaris abu-abu, chip validasi E K U,
    garis merah di kiri + "!" jika bermasalah."""
    ROLE = Qt.UserRole + 1

    def sizeHint(self, option, index):
        return QSize(0, 48)

    def paint(self, painter, option, index):
        d = index.data(self.ROLE)
        if not isinstance(d, dict):
            return super().paint(painter, option, index)
        painter.save()
        r = option.rect
        selected = bool(option.state & QStyle.StateFlag.State_Selected)
        painter.fillRect(r, QColor("#DCE8FF") if selected else QColor("#FFFFFF"))
        painter.setPen(QColor("#EEF1F4"))
        painter.drawLine(r.left(), r.bottom(), r.right(), r.bottom())
        base = QFont(option.font)
        base.setPixelSize(13)
        bold = QFont(base)
        bold.setBold(True)
        if d["bad"]:
            painter.fillRect(r.left(), r.top(), 3, r.height(), QColor("#D92D20"))
            painter.setFont(bold)
            painter.setPen(QColor("#D92D20"))
            painter.drawText(QRect(r.left() + 6, r.top(), 10, r.height()), Qt.AlignVCenter | Qt.AlignLeft, "!")
        painter.setFont(base)
        painter.setPen(QColor("#374151"))
        painter.drawText(QRect(r.left() + 16, r.top(), 30, r.height()), Qt.AlignVCenter | Qt.AlignRight, str(d["no"]))
        text_x = r.left() + 54
        right = r.right() - 8
        small = QFont(base)
        small.setPixelSize(11)
        small.setBold(True)
        for letter in reversed(d["chips"]):
            chip = QRect(right - 17, r.top() + (r.height() - 17) // 2, 17, 17)
            painter.setPen(Qt.NoPen)
            painter.setBrush(QColor("#E0E7FF"))
            painter.drawRoundedRect(chip, 4, 4)
            painter.setFont(small)
            painter.setPen(QColor("#3730A3"))
            painter.drawText(chip, Qt.AlignCenter, letter)
            right -= 21
        width = max(20, right - text_x - 6)
        painter.setFont(bold)
        painter.setPen(QColor("#111827"))
        title = QFontMetrics(bold).elidedText(d["title"], Qt.ElideRight, width)
        painter.drawText(QRect(text_x, r.top() + 6, width, 18), Qt.AlignVCenter | Qt.AlignLeft, title)
        sub_font = QFont(base)
        sub_font.setPixelSize(11)
        painter.setFont(sub_font)
        painter.setPen(QColor("#6B7280"))
        sub = QFontMetrics(sub_font).elidedText(d["sub"], Qt.ElideRight, width)
        painter.drawText(QRect(text_x, r.top() + 26, width, 16), Qt.AlignVCenter | Qt.AlignLeft, sub)
        painter.restore()


class Fold(QFrame):
    """Bagian yang bisa dilipat: judul, ringkasan satu baris (dipotong …), lencana, dan saklar opsional.
    Isi dibuat saat pertama dibuka (hemat waktu untuk banyak step/data)."""

    def __init__(self, title, build_body=None, switch_text=None, card=False, parent=None):
        super().__init__(parent)
        self.setObjectName("card" if card else "section")
        self._build_body = build_body
        self._body = None
        self._open = False
        outer = QVBoxLayout(self)
        outer.setContentsMargins(8, 4, 8, 6)
        outer.setSpacing(4)
        head = QHBoxLayout()
        head.setSpacing(8)
        self.arrow = QToolButton()
        self.arrow.setObjectName("fold")
        self.arrow.setText(title)
        self.arrow.setArrowType(Qt.RightArrow)
        self.arrow.setToolButtonStyle(Qt.ToolButtonTextBesideIcon)
        self.arrow.setCursor(Qt.PointingHandCursor)
        self.arrow.clicked.connect(lambda: self.set_open(not self._open))
        self.summary = ElidedLabel()
        self.summary.setObjectName("hint")
        self.badge = QLabel()
        self.badge.setFixedSize(18, 18)
        self.badge.setAlignment(Qt.AlignCenter)
        self.switch = QCheckBox(switch_text) if switch_text else None
        head.addWidget(self.arrow)
        head.addWidget(self.summary, 1)
        head.addWidget(self.badge)
        if self.switch is not None:
            head.addWidget(self.switch)
        outer.addLayout(head)
        self._holder = QVBoxLayout()
        outer.addLayout(self._holder)

    def set_builder(self, build_body):
        self._build_body = build_body

    def set_title(self, text):
        self.arrow.setText(text)

    def set_summary(self, text):
        self.summary.set_full_text(text)

    def set_badge(self, text, kind="ok"):
        """Lencana "!" merah 18px (teks penjelasan di tooltip) di kolom kanan lebar tetap."""
        if text and kind == "err":
            self.badge.setText("!")
            self.badge.setToolTip(text)
            self.badge.setStyleSheet("color:white;background:#D92D20;border-radius:9px;font-weight:bold;font-size:12px;")
        else:
            self.badge.setText("")
            self.badge.setToolTip("")
            self.badge.setStyleSheet("")

    def reset_body(self):
        """Buang isi yang sudah dibuat; dibuat ulang (jika terbuka) dengan pembangun saat ini."""
        if self._body is not None:
            self._holder.removeWidget(self._body)
            self._body.setParent(None)
            self._body.deleteLater()
            self._body = None
            if self._open:
                self.set_open(True)

    def is_open(self):
        return self._open

    def body(self):
        return self._body

    def set_open(self, value):
        value = bool(value)
        if value and self._body is None and self._build_body is not None:
            self._body = self._build_body()
            self._holder.addWidget(self._body)
        self._open = value
        if self._body is not None:
            self._body.setVisible(value)
        self.arrow.setArrowType(Qt.DownArrow if value else Qt.RightArrow)
