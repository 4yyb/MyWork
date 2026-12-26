"""PE Checker v2 - modul config (kode dipindah apa adanya dari PE_Checker_v2.py r16)."""
import os
import sys
import json
import re
import socket
import subprocess
import uuid
from pathlib import Path
from PySide6.QtGui import QColor
from PySide6.QtWidgets import QApplication, QMessageBox

# ---------------------------------------------------------------------------
# LOKASI CONFIG & SESSION
# config.json dan session.json SELALU dibaca/ditulis di folder yang sama dengan
# program ini (clone1.py atau clone1.exe). Tidak ada lokasi bersama di folder
# user, jadi setiap clone (folder berbeda) punya config & session sendiri.
# ---------------------------------------------------------------------------
def get_app_dir():
    if getattr(sys, "frozen", False):
        # PyInstaller (onefile/onedir) -> lokasi file .exe asli
        return Path(sys.executable).resolve().parent
    if "__compiled__" in globals():
        # Nuitka -> sys.argv[0] menunjuk ke lokasi .exe asli
        return Path(sys.argv[0]).resolve().parent
    # r17: modul ini ada di folder pe_checker/, jadi folder program = satu tingkat di atasnya (di sebelah PE_Checker_v2.py)
    return Path(__file__).resolve().parent.parent


# ---------------------------------------------------------------------------
# PASSWORD: ubah dua tulisan di bawah ini jika ingin mengganti password.
# ---------------------------------------------------------------------------
PASSWORD_TAMBAH_OPERATOR = "1234"       # membuka menu Tambah Operator
PASSWORD_EDIT_PROGRAM = "checkerPE1234"  # membuka Edit Program

APP_VERSION = "PE Checker v2 (build instrumen r20)"

APP_DIR = get_app_dir()
CONFIG_FILE = APP_DIR / "config.json"
SESSION_FILE = APP_DIR / "session.json"
# File operator bersama. Jika config.json tidak menyebut "operators_file", dipakai
# operators.json di folder program ini. Path dapat diubah lewat menu Tambah Operator
# supaya banyak clone memakai SATU file yang sama.
DEFAULT_OPERATORS_FILE = APP_DIR / "operators.json"
MAX_OPERATORS = 1000

# Warna baris step: kuning = menunggu scan, hijau = OK, merah = NG.
COLOR_WAITING = QColor("#FFFF00")
COLOR_OK = QColor("#66DD66")
COLOR_NG = QColor("#FF6B6B")

# Pesan bawaan validasi Excel (berbeda tergantung hasil "ditemukan" = OK atau NG).
EXCEL_MSG_FOUND_NG = "Barcode sudah terdaftar di database Excel."
EXCEL_MSG_NOTFOUND_NG = "Barcode tidak ditemukan di database Excel."

EMPTY_CONFIG = {
    "operators_file": "",
    "steps": [],
    "saving": {
        "enabled": False,
        "targets": [{
            "destination": "",
            "filename": "",
            "filename_part1": "none",
            "filename_part2": "none",
            "filename_text": "hasil_pengujian",
            "date_prefix": False,
            "filename_source": "",
            "columns": [],
        }],
        "line": "",
        "result_text": "OK",
        "column_names": {},
    },
}



def load_json(path, default):
    try:
        return json.loads(path.read_text(encoding="utf-8-sig"))
    except (OSError, ValueError, RecursionError):
        return json.loads(json.dumps(default))  # salinan baru, bukan objek bersama


def save_json(path, data):
    """Tulis JSON ke path. Return True jika berhasil; tampilkan pesan jika gagal."""
    text = json.dumps(data, indent=2, ensure_ascii=False)
    # Nama sementara unik per proses/pemanggilan supaya dua proses tidak saling menimpa.
    tmp = path.with_name(f"{path.name}.{os.getpid()}.{uuid.uuid4().hex}.tmp")
    try:
        # Tulis ke file sementara lalu ganti, supaya file tidak rusak jika terputus.
        tmp.write_text(text, encoding="utf-8")
        os.replace(tmp, path)
        return True
    except OSError:
        try:
            tmp.unlink()
        except OSError:
            pass
        try:
            path.write_text(text, encoding="utf-8")  # cara langsung sebagai cadangan
            return True
        except OSError as exc:
            if QApplication.instance() is not None:
                QMessageBox.critical(
                    None, "Gagal menulis file",
                    f"Tidak bisa menulis:\n{path}\n\n{exc}\n\n"
                    "Pastikan folder program tidak read-only "
                    "(hindari Program Files / Desktop yang dilindungi)."
                )
            return False


def int_or(value, default):
    """int(value), atau default jika config rusak (bukan angka)."""
    try:
        return int(value)
    except (TypeError, ValueError, OverflowError):
        return default


ILLEGAL_NAME_CHARS = re.compile(r'[<>:"/\\|?*\x00-\x1f]')
RESERVED_NAMES = re.compile(r"^(CON|PRN|AUX|NUL|COM[1-9]|LPT[1-9])$", re.IGNORECASE)


def safe_file_stem(stem, folder, extension, default="hasil_pengujian"):
    """Nama file aman (tanpa folder) untuk folder tujuan. Input normal tidak berubah.
    Karakter ilegal -> '_'; nama perangkat Windows (CON, NUL, COM1, ...) diawali '_';
    hasil harus tetap berada langsung di dalam folder, jika tidak dipakai nama default."""
    stem = ILLEGAL_NAME_CHARS.sub("_", str(stem))
    if RESERVED_NAMES.match(stem):
        stem = "_" + stem
    try:
        base = Path(folder).resolve()
        if (base / (stem + extension)).resolve().parent != base:
            stem = default
    except (OSError, ValueError, RuntimeError):
        stem = default
    return stem + extension


def resolve_operators_path(value):
    """Ubah teks path dari config menjadi Path. Kosong = operators.json di folder program;
    path relatif dihitung dari folder program."""
    value = (value or "").strip()
    if not value:
        return DEFAULT_OPERATORS_FILE
    path = Path(value).expanduser()
    if not path.is_absolute():
        path = APP_DIR / path
    return path


def read_operators_file(path):
    """Baca file operator. Return (dict barcode -> nama, pesan_error atau None).
    File yang belum ada dianggap kosong (bukan error)."""
    try:
        if not path.exists():
            return {}, None
    except (OSError, ValueError) as exc:
        return {}, str(exc)
    try:
        data = json.loads(path.read_text(encoding="utf-8-sig"))
    except (OSError, ValueError, RecursionError) as exc:
        return {}, str(exc)
    ops = data.get("operators") if isinstance(data, dict) else None
    if not isinstance(ops, dict):
        return {}, 'Format file tidak dikenali (isian "operators" tidak ditemukan).'
    return {str(k).strip(): str(v).strip() for k, v in ops.items() if str(k).strip()}, None


def write_operators_file(path, operators):
    """Tulis file operator. Return True jika berhasil."""
    try:
        path.parent.mkdir(parents=True, exist_ok=True)
    except OSError as exc:
        QMessageBox.critical(None, "Gagal menulis file", f"Tidak bisa membuat folder:\n{path.parent}\n\n{exc}")
        return False
    return save_json(path, {"operators": operators})


def check_ip_connection(host, port=0, timeout=1.5):
    """Cek koneksi ke host/IP. port > 0: sambung TCP ke port itu; port 0: ping.
    Return (True, "") jika tersambung, atau (False, alasan)."""
    host = (host or "").strip()
    if not host:
        return False, "Alamat IP belum diisi."
    if not re.fullmatch(r"[A-Za-z0-9._:\-]+", host) or host.startswith("-"):
        return False, "Alamat IP/host tidak valid."
    if port and port > 0:
        try:
            with socket.create_connection((host, int(port)), timeout=timeout):
                return True, ""
        except OSError as exc:
            return False, str(exc)
    if os.name == "nt":
        ping_exe = os.path.join(os.environ.get("SystemRoot", r"C:\Windows"), "System32", "ping.exe")
        cmd = [ping_exe if os.path.isfile(ping_exe) else "ping", "-n", "1", "-w", str(int(timeout * 1000)), host]
        flags = getattr(subprocess, "CREATE_NO_WINDOW", 0)
    else:
        cmd = ["ping", "-c", "1", "-W", str(max(1, int(round(timeout)))), host]
        flags = 0
    try:
        result = subprocess.run(
            cmd, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
            timeout=timeout + 2, creationflags=flags
        )
    except (OSError, subprocess.TimeoutExpired) as exc:
        return False, str(exc)
    if result.returncode == 0:
        return True, ""
    return False, "Tidak ada balasan (ping gagal)."


# ---------------------------------------------------------------------------
# LAPISAN INSTRUMEN (opsional): multimeter, power supply, digital IO.
# Semua panggilan perangkat berjalan di thread kerja terpisah dan dibatasi waktu;
# kegagalan selalu menjadi hasil NG dengan pesan jelas, tidak pernah crash.
# Sumber perintah: research/instruments.md. Perintah berlabel Verified (manual Keysight) dipakai apa adanya;
# Contec (CDIO.DLL) hanya berlabel Reported (wrapper pihak ketiga) dan SEMUANYA "BELUM DIUJI di perangkat".
# ---------------------------------------------------------------------------
INSTRUMENT_MODES = ("dmm", "psu", "dio")
DEVICE_LABELS = {"dmm": "Multimeter", "psu": "Power supply", "dio": "Digital IO"}

# Rentang pemrograman E36231A (manual): 0-30.9 V dan 0-20.6 A. Batas aman buatan user harus di bawahnya.
PSU_MAX_V, PSU_MAX_I = 30.9, 20.6

DEFAULT_DEVICES = {
    "simulate": False,
    "visa_dll": "",  # lokasi DLL VISA (kosong = otomatis); diteruskan ke pyvisa.ResourceManager(path)
    "dio": {"enabled": False, "name": "DIO000", "dll": "CDIO.dll", "timeout_ms": 2000, "reset_on_stop": True},
    "psu": {"enabled": False, "resource": "", "timeout_ms": 5000, "channel": 1,
            "max_v": 5.0, "max_i": 1.0, "off_on_stop": True, "ovp": False, "off_on_ng": True},
    "dmm": {"enabled": False, "resource": "", "timeout_ms": 5000},
}

# (kunci, nama tampilan, mnemonik SCPI, satuan)
DMM_FUNCTIONS = [
    ("dcv", "DC V", "VOLT:DC", "V"), ("acv", "AC V", "VOLT:AC", "V"),
    ("dci", "DC A", "CURR:DC", "A"), ("aci", "AC A", "CURR:AC", "A"),
    ("res2", "Resistansi 2-kawat", "RES", "Ω"), ("res4", "Resistansi 4-kawat", "FRES", "Ω"),
    ("freq", "Frekuensi", "FREQ", "Hz"),
]
# Nilai <resolution> yang diizinkan 34450A (manual Programmer's Reference hal. 67-81); tidak ada perintah NPLC.
DMM_RESOLUTIONS = ["", "3.00E-5", "2.00E-5", "1.50E-6"]
DMM_RESOLUTION_FUNCS = ("dcv", "acv", "dci", "aci", "res2", "res4")
PSU_ACTIONS = [("on", "Set + Output ON"), ("off", "Output OFF"), ("read", "Baca saja")]
DIO_ACTIONS = [("read_bit", "Baca bit"), ("write_bit", "Tulis bit"), ("read_port", "Baca port"), ("write_port", "Tulis port")]
DIO_TEXT_MAX = 40  # panjang maksimum teks tampilan nilai 1/0 pada Data DIO baca bit
DIO_OPTIONAL_DEFAULTS = {"expect": "", "text_1": "1", "text_0": "0"}  # kunci r18: hanya ditulis ke config bila bukan bawaan
DIO_PORTS = [(0, "Port 0 (bit 0-7)"), (1, "Port 1 (bit 8-15)"), (2, "Semua (16 bit)")]

DEFAULT_INST = {
    "dmm": {"function": "dcv", "range": "auto", "resolution": "", "delay_ms": 0, "samples": 1, "unit": "",
            "decimals": 3, "min": "", "max": "", "error": "Nilai multimeter di luar batas.", "popup": False, "always": False},
    "psu": {"action": "on", "voltage": 5.0, "current_limit": 0.5, "settle_ms": 300, "show": "v",
            "min": "", "max": "", "error": "Nilai power supply di luar batas.", "popup": False, "always": False},
    "dio": {"action": "read_bit", "bit": 0, "port": 0, "value": 0, "wait": False, "wait_value": 1,
            "wait_timeout_ms": 2000, "error": "Nilai input digital tidak sesuai.", "popup": False, "always": False,
            "expect": "", "text_1": "1", "text_0": "0"},
}

# Opsi per step Instrumen (semua opsional): jeda sebelum mulai, maju otomatis bila OK, ulang otomatis bila NG.
# Total jeda ulang otomatis yang diizinkan selagi output power supply dibiarkan ON oleh step LAIN (tanpa pengawasan).
MAX_UNATTENDED_RETRY_MS = 600000
DEFAULT_AUTO = {"delay_ms": 0, "auto_advance": True, "retries": 0, "retry_delay_ms": 1000}


def normalize_auto(raw):
    raw = raw if isinstance(raw, dict) else {}
    return {"delay_ms": _num(raw.get("delay_ms", 0), 0, 0, 600000, True),
            "auto_advance": bool(raw.get("auto_advance", True)),
            "retries": _num(raw.get("retries", 0), 0, 0, 100, True),
            "retry_delay_ms": _num(raw.get("retry_delay_ms", 1000), 1000, 0, 60000, True)}


class InstrumentError(Exception):
    """Kegagalan perangkat dengan pesan siap tampil (Bahasa Indonesia)."""


def _num(value, default, lo=None, hi=None, integer=False):
    try:
        number = float(str(value).strip().replace(",", ".")) if isinstance(value, str) else float(value)
    except (TypeError, ValueError, OverflowError):
        number = default
    if number != number or number in (float("inf"), float("-inf")):
        number = default
    if lo is not None:
        number = max(lo, number)
    if hi is not None:
        number = min(hi, number)
    return int(number) if integer else float(number)


def normalize_devices(raw):
    """Konfigurasi perangkat lengkap dengan nilai bawaan; config lama tanpa kunci "devices" = semua nonaktif."""
    raw = raw if isinstance(raw, dict) else {}
    out = json.loads(json.dumps(DEFAULT_DEVICES))
    out["simulate"] = bool(raw.get("simulate", False))
    out["visa_dll"] = str(raw.get("visa_dll", "")).strip()
    for kind in ("dio", "psu", "dmm"):
        src = raw.get(kind) if isinstance(raw.get(kind), dict) else {}
        dev = out[kind]
        dev["enabled"] = bool(src.get("enabled", False))
        dev["timeout_ms"] = _num(src.get("timeout_ms", dev["timeout_ms"]), dev["timeout_ms"], 100, 120000, True)
        if kind == "dio":
            dev["name"] = str(src.get("name", dev["name"])).strip() or "DIO000"
            dev["dll"] = str(src.get("dll", dev["dll"])).strip() or "CDIO.dll"
            dev["reset_on_stop"] = bool(src.get("reset_on_stop", True))
        else:
            dev["resource"] = str(src.get("resource", "")).strip()
        if kind == "psu":
            dev["channel"] = _num(src.get("channel", 1), 1, 1, 9, True)
            dev["max_v"] = _num(src.get("max_v", dev["max_v"]), dev["max_v"], 0, PSU_MAX_V)
            dev["max_i"] = _num(src.get("max_i", dev["max_i"]), dev["max_i"], 0, PSU_MAX_I)
            dev["off_on_stop"] = bool(src.get("off_on_stop", True))
            dev["ovp"] = bool(src.get("ovp", False))
            dev["off_on_ng"] = bool(src.get("off_on_ng", True))  # matikan output otomatis bila ada NG instrumen
    return out


def _psu_checked(raw, key, default, lo, hi, integer=False):
    """(nilai, teks_tak_valid). Nilai tak valid ("12V", null, NaN, di luar rentang) dicatat; nilai yang dikembalikan
    (bawaan/dijepit) hanya untuk tampilan editor: runtime menolak, editor menandai merah sampai diisi ulang."""
    if key not in raw:
        return (int(default) if integer else float(default)), None
    value = raw[key]
    bad = value is None or isinstance(value, bool)
    number = default
    if not bad:
        try:
            number = float(str(value).strip().replace(",", ".")) if isinstance(value, str) else float(value)
        except (TypeError, ValueError, OverflowError):
            bad = True
        else:
            bad = number != number or number in (float("inf"), float("-inf")) or number < lo or number > hi
    if bad:
        shown = _num(value, default, lo, hi, integer) if not (value is None or isinstance(value, bool)) else default
        return (int(shown) if integer else float(shown)), repr(value)
    return (int(number) if integer else float(number)), None


def normalize_inst(kind, raw):
    """Parameter sebuah Data bermode instrumen (nilai tak valid -> bawaan, dijepit ke rentang)."""
    raw = raw if isinstance(raw, dict) else {}
    p = dict(DEFAULT_INST[kind])
    if kind == "dmm":
        funcs = [f[0] for f in DMM_FUNCTIONS]
        p["function"] = raw.get("function") if raw.get("function") in funcs else "dcv"
        rng = str(raw.get("range", "auto")).strip()
        p["range"] = rng if rng else "auto"
        res = _num(raw.get("resolution", ""), -1.0)
        p["resolution"] = next((r for r in DMM_RESOLUTIONS[1:] if abs(float(r) - res) < 1e-12), "")
        p["delay_ms"] = _num(raw.get("delay_ms", 0), 0, 0, 60000, True)
        p["samples"] = _num(raw.get("samples", 1), 1, 1, 1000, True)
        p["unit"] = str(raw.get("unit", "")).strip()
        p["decimals"] = _num(raw.get("decimals", 3), 3, 0, 9, True)
    elif kind == "psu":
        p["action"] = raw.get("action") if raw.get("action") in [a[0] for a in PSU_ACTIONS] else "on"
        invalid = {}
        for key, default, hi, integer in (("voltage", 5.0, PSU_MAX_V, False), ("current_limit", 0.5, PSU_MAX_I, False),
                                          ("settle_ms", 300, 60000, True)):
            p[key], bad = _psu_checked(raw, key, default, 0, hi, integer)
            if bad is not None:
                invalid[key] = bad
        if isinstance(raw.get("_invalid"), dict):  # bendera dari model dialog (belum diperbaiki user)
            invalid.update({k: str(v) for k, v in raw["_invalid"].items() if k in ("voltage", "current_limit", "settle_ms")})
        if invalid:
            p["_invalid"] = invalid
        p["show"] = "i" if raw.get("show") == "i" else "v"
    else:
        p["action"] = raw.get("action") if raw.get("action") in [a[0] for a in DIO_ACTIONS] else "read_bit"
        p["bit"] = _num(raw.get("bit", 0), 0, 0, 15, True)
        p["port"] = _num(raw.get("port", 0), 0, 0, 2, True)
        p["value"] = _num(raw.get("value", 0), 0, 0, 65535, True)
        p["wait"] = bool(raw.get("wait", False))
        p["wait_value"] = _num(raw.get("wait_value", 1), 1, 0, 65535, True)
        p["wait_timeout_ms"] = _num(raw.get("wait_timeout_ms", 2000), 2000, 0, 120000, True)
        # r18 (baca bit): nilai yang diharapkan ("" = tidak dinilai, "0", "1") dan teks tampilan untuk 1/0 (kosong = bawaan "1"/"0")
        expect = raw.get("expect", "")
        p["expect"] = str(int(expect)) if isinstance(expect, (int, str)) and not isinstance(expect, bool) and str(expect).strip() in ("0", "1") else ""
        for key, default in (("text_1", "1"), ("text_0", "0")):
            shown = str(raw.get(key, default)).strip()[:DIO_TEXT_MAX]
            p[key] = shown or default
    if kind in ("dmm", "psu"):
        p["min"] = str(raw.get("min", "")).strip()
        p["max"] = str(raw.get("max", "")).strip()
    p["error"] = str(raw.get("error", DEFAULT_INST[kind]["error"]))
    p["popup"] = bool(raw.get("popup", False))
    p["always"] = bool(raw.get("always", False))  # "selalu jalankan": aksi pembersih walau Data sebelumnya NG
    return p


def parse_limit(text):
    """Batas Min/Max: kosong = tidak dinilai (None); angka = float; selain itu ValueError."""
    text = str(text).strip().replace(",", ".")
    if not text:
        return None
    value = float(text)
    if value != value or value in (float("inf"), float("-inf")):
        raise ValueError(text)
    return value


def psu_limit_problem(dev, voltage, current):
    """Pesan jika nilai melebihi batas aman global power supply, atau "" jika aman."""
    if voltage < 0 or current < 0:
        return "Tegangan/arus tidak boleh negatif."
    if voltage > dev["max_v"]:
        return f"Tegangan {voltage:g} V melebihi batas aman {dev['max_v']:g} V (Umum > Perangkat)."
    if current > dev["max_i"]:
        return f"Batas arus {current:g} A melebihi batas aman {dev['max_i']:g} A (Umum > Perangkat)."
    return ""
