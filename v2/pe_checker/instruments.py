"""PE Checker v2 - modul instruments (kode dipindah apa adanya dari PE_Checker_v2.py r16)."""
import os
import sys
import hashlib
import json
import re
import time
import queue
import ctypes
import collections
import atexit
import threading
import platform
import struct
import traceback
import weakref
from datetime import datetime
from pathlib import Path
from PySide6.QtCore import QTimer, QObject, QThread, Signal, QEventLoop
from .config import APP_VERSION, DEVICE_LABELS, DMM_FUNCTIONS, DMM_RESOLUTION_FUNCS, INSTRUMENT_MODES, InstrumentError, normalize_devices, normalize_inst, parse_limit, psu_limit_problem, DEFAULT_INST

class VisaError(InstrumentError):
    """Kegagalan VISA dengan jenis yang jelas: pyvisa_import (a), ivi_backend (b), visa_runtime (c), resource_open (d)."""

    def __init__(self, kind, message):
        super().__init__(message)
        self.kind = kind


def _exc_text(exc, limit=1200):
    """Teks exception lengkap (jenis + pesan + jejak) untuk laporan."""
    try:
        text = "".join(traceback.format_exception(type(exc), exc, exc.__traceback__)).strip()
    except Exception:
        text = f"{type(exc).__name__}: {exc}"
    return text[-limit:]


def pe_bitness(path):
    """32 atau 64 (dari header PE sebuah DLL/EXE), atau None bila tidak terbaca. Hanya membaca file."""
    try:
        with open(path, "rb") as fh:
            head = fh.read(4096)
        offset = struct.unpack_from("<I", head, 0x3C)[0]
        if head[offset:offset + 4] != b"PE\0\0":
            return None
        machine = struct.unpack_from("<H", head, offset + 4)[0]
        return {0x8664: 64, 0x14C: 32}.get(machine)
    except Exception:
        return None


def program_bitness():
    return struct.calcsize("P") * 8


KNOWN_VISA_DLLS = ("visa32.dll", "visa64.dll", "visa.dll")


def find_visa_dlls():
    """Cari berkas visa*.dll di lokasi umum (hanya membaca, tidak pernah melempar). Return [(path, bitness)]."""
    found, seen = [], set()
    root = os.environ.get("SystemRoot", r"C:\Windows")
    pf = os.environ.get("ProgramFiles", r"C:\Program Files")
    pf86 = os.environ.get("ProgramFiles(x86)", r"C:\Program Files (x86)")
    folders = [(os.path.join(root, "System32"), False), (os.path.join(root, "SysWOW64"), False)]
    for base in (pf, pf86):
        for sub in ("IVI Foundation/VISA", "Keysight/IO Libraries Suite", "National Instruments/Shared/VISA"):
            folders.append((os.path.join(base, *sub.split("/")), True))
    for folder, deep in folders:
        try:
            base = Path(folder)
            if not base.is_dir():
                continue
            for name in KNOWN_VISA_DLLS:  # hanya nama yang dikenal, bukan glob visa*.dll
                hits = base.glob(f"**/{name}") if deep else base.glob(name)
                for hit in hits:
                    key = str(hit).lower()
                    if key in seen:
                        continue
                    seen.add(key)
                    found.append((str(hit), pe_bitness(str(hit))))
                    if len(found) >= 40:
                        return found
        except Exception:
            continue
    return found


def import_pyvisa():
    """(a) Modul pyvisa harus bisa diimpor dari program ini."""
    try:
        import pyvisa
    except Exception as exc:
        raise VisaError("pyvisa_import", "(a) Modul pyvisa TIDAK bisa diimpor dari program ini. Ini masalah pada file "
                        f"program (exe), bukan pada VISA di PC. Detail lengkap:\n{_exc_text(exc)}")
    return pyvisa


def import_ivi_backend(pyvisa=None):
    """(b) Backend IVI pyvisa (pyvisa.ctwrapper) harus bisa diimpor; inilah yang memuat DLL VISA vendor."""
    pyvisa = pyvisa or import_pyvisa()
    try:
        from pyvisa import highlevel
        return highlevel.get_wrapper_class("ivi")
    except Exception as exc:
        raise VisaError("ivi_backend", "(b) Backend IVI pyvisa (pyvisa.ctwrapper) TIDAK bisa diimpor dari program ini; "
                        "pustaka VISA di PC tidak akan bisa dimuat. Ini kerusakan pada file program (exe), bukan masalah "
                        f"VISA di PC. Detail lengkap:\n{_exc_text(exc)}")


def _pyvisa_candidates(ivi):
    try:
        return [str(getattr(p, "path", p)) for p in ivi.get_library_paths()]
    except Exception:
        return []


def open_visa_manager(dll_path="", log=None):
    """Buka ResourceManager VISA (hanya backend IVI; pyvisa-py tidak dipakai di program ini).
    Tiga kegagalan berbeda: (a) pyvisa tidak terimpor, (b) backend IVI tidak terimpor, (c) runtime VISA tidak
    ditemukan / gagal dimuat. Kegagalan ke-(d) (resource gagal dibuka) ada di VisaTransport."""
    try:
        pyvisa = import_pyvisa()
        ivi = import_ivi_backend(pyvisa)
        dll_path = (dll_path or "").strip()
        bits = program_bitness()
        target = dll_path
        if dll_path:
            if not Path(dll_path).is_file():
                raise VisaError("visa_runtime", f"(c) Lokasi DLL VISA yang diisi tidak ada: {dll_path}. Kosongkan isian itu "
                                "(otomatis) atau perbaiki lokasinya (lihat 'Salin diagnosis' untuk daftar visa*.dll yang ada).")
        else:
            candidates = _pyvisa_candidates(ivi)
            if candidates:
                target = candidates[0]
                if log is not None:
                    log.add("VISA", "..", f"DLL VISA yang dipakai (dari pyvisa/PATH): {target}")
            else:
                # pyvisa tidak menemukan apa pun lewat PATH: coba lokasi umum yang bitness-nya cocok.
                scanned = find_visa_dlls()
                match = next((p for p, b in scanned if b == bits), None)
                if match is None:
                    listing = "\n".join(f"  - {p} ({b or '?'}-bit)" for p, b in scanned) or "  (tidak ada visa*.dll di lokasi umum)"
                    raise VisaError("visa_runtime",
                                    "(c) Runtime VISA tidak ditemukan. pyvisa mencari visa.dll/visa32.dll/visa64.dll lewat PATH "
                                    f"Windows dan tidak menemukannya. Program ini {bits}-bit, jadi butuh DLL VISA {bits}-bit. "
                                    f"Berkas visa*.dll di lokasi umum:\n{listing}\n"
                                    "Pasang Keysight IO Libraries Suite / NI-VISA, atau isi 'Lokasi DLL VISA' di Umum > Perangkat. "
                                    "(pyvisa-py tidak dipakai di program ini.)")
                target = match
                dll_path = match
                if log is not None:
                    log.add("VISA", "..", f"pyvisa tidak menemukan DLL lewat PATH; DLL VISA yang dipakai: {match}")
        spec = f"{dll_path}@ivi" if dll_path else "@ivi"
        try:
            return pyvisa.ResourceManager(spec)
        except Exception as exc:
            dll_bits = pe_bitness(target) if target else None
            hint = ""
            if dll_bits and dll_bits != bits:
                hint = f" DLL itu {dll_bits}-bit sedangkan program ini {bits}-bit: gunakan DLL {bits}-bit."
            elif "193" in str(exc):
                hint = " (WinError 193: berkas itu bukan DLL yang valid atau bitness-nya tidak cocok.)"
            raise VisaError("visa_runtime", f"(c) Runtime VISA DITEMUKAN tetapi GAGAL dimuat: {target or '(otomatis)'}.{hint} "
                            f"Detail: {type(exc).__name__}: {exc}")
    except VisaError as err:
        if log is not None:
            log.add("VISA", "!!", str(err).split("\n")[0])
        raise


def list_visa_resources(dll_path="", log=None):
    manager = open_visa_manager(dll_path, log)
    try:
        return [str(r) for r in manager.list_resources()]
    except Exception as exc:
        raise VisaError("resource_open", f"(d) VISA dimuat, tetapi pencarian perangkat gagal: {exc}")


def visa_diagnosis_text(dll_path=""):
    """Teks diagnosis untuk dilaporkan (hanya membaca; setiap bagian dilindungi supaya tidak pernah crash)."""
    lines = [f"{APP_VERSION}", f"Frozen (exe): {bool(getattr(sys, 'frozen', False))}; file: {sys.executable}",
             f"Python {platform.python_version()}, program {program_bitness()}-bit, mesin {platform.machine()}, {platform.platform()}",
             f"Env PYVISA_LIBRARY: {os.environ.get('PYVISA_LIBRARY', '(tidak diset)')}",
             f"Lokasi DLL VISA di pengaturan: {dll_path or '(kosong = otomatis)'}"]
    if dll_path:
        lines.append(f"  -> ada: {Path(dll_path).is_file()}; bitness: {pe_bitness(dll_path) or '?'}")
    try:
        import pyvisa
        try:
            from importlib import metadata
            version = metadata.version("pyvisa")
        except Exception:
            version = f"(metadata tidak ada) __version__={getattr(pyvisa, '__version__', '?')}"
        lines.append(f"pyvisa: terimpor, versi {version}, dari {getattr(pyvisa, '__file__', '?')}")
    except Exception as exc:
        lines.append(f"pyvisa: GAGAL diimpor -> {_exc_text(exc, 600)}")
        pyvisa = None
    if pyvisa is not None:
        try:
            from pyvisa import highlevel
            lines.append(f"pyvisa backends: {highlevel.list_backends()}")
            ivi = highlevel.get_wrapper_class("ivi")
            lines.append(f"backend IVI (ctwrapper): terimpor OK; jalur dari pyvisa: {_pyvisa_candidates(ivi) or '(tidak ada)'}")
        except Exception as exc:
            lines.append(f"backend IVI: GAGAL -> {_exc_text(exc, 600)}")
        try:
            from pyvisa import util
            details = util.get_system_details()
            backends = details.get("backends", {}) if isinstance(details, dict) else {}
            lines.append(f"pyvisa get_system_details backends: {json.dumps(backends, default=str, ensure_ascii=False)[:1200]}")
        except Exception as exc:
            lines.append(f"pyvisa get_system_details: tidak tersedia ({type(exc).__name__}: {exc})")
    try:
        found = find_visa_dlls()
        lines.append("Berkas visa*.dll yang ditemukan (System32, SysWOW64, folder umum IVI/Keysight/NI):")
        lines.extend(f"  - {p} ({b or '?'}-bit)" for p, b in found)
        if not found:
            lines.append("  (tidak ada)")
    except Exception as exc:
        lines.append(f"Pemindaian visa*.dll gagal: {exc}")
    return "\n".join(lines)


class CommLog(QObject):
    """Log komunikasi (200 baris terakhir): perintah terkirim dan balasan, untuk diagnosis."""
    line_added = Signal(str)

    def __init__(self, parent=None, maxlen=200):
        super().__init__(parent)
        self.lines = collections.deque(maxlen=maxlen)

    def add(self, who, arrow, text):
        stamp = datetime.now().strftime("%H:%M:%S.%f")[:-3]
        line = f"{stamp}  {who:<5} {arrow}  {text}"
        self.lines.append(line)
        self.line_added.emit(line)

    def text(self):
        return "\n".join(self.lines)

    def clear(self):
        self.lines.clear()


# ---------------------------------------------------------------------------
# r18: pemulihan VISA - saran pulih untuk error "sibuk"/NCIC/IO, kunci satu-salinan per perangkat.
# ---------------------------------------------------------------------------
RECOVERY_ADVICE = ("Saran pulih: (1) klik 'Reset VISA' di jendela utama (atau Umum > Perangkat > Reset koneksi VISA); "
                   "(2) tutup PE_Checker lain atau program lain yang memakai perangkat itu (cek Pengelola Tugas); "
                   "(3) bila masih gagal, matikan lalu nyalakan instrumen.")
_BUSY_MARKERS = ("RSRC_BUSY", "RSRC_LOCKED", "NCIC", "ERROR_IO", "VI_ERROR_INTF_NUM_NOT_CONFIG", "sibuk", "busy")


def with_advice(text):
    """Tambahkan saran pulih bila teks error VISA menunjukkan sesi sibuk/terkunci/NCIC/IO (tidak menambah dua kali)."""
    text = str(text)
    if RECOVERY_ADVICE in text:
        return text
    low = text.lower()
    if any(marker.lower() in low for marker in _BUSY_MARKERS):
        return f"{text} {RECOVERY_ADVICE}"
    return text


_LOCKS = {}
_LOCKS_GUARD = threading.Lock()


class DeviceLock:
    """Penjaga satu salinan per perangkat: mutex bernama Windows (kernel32.CreateMutexW, tanpa paket tambahan).
    Dilepas otomatis oleh Windows bila proses mati (kill/crash), jadi tidak ada kunci basi. Di dalam proses ini
    sebuah kunci boleh dipegang berkali-kali (hub + Tes koneksi). Di luar Windows tidak ada pemeriksaan."""

    @staticmethod
    def _name(key):
        return "Local\\PEChecker_" + hashlib.sha1(key.upper().encode("utf-8")).hexdigest()[:24]

    @staticmethod
    def acquire(key, what):
        """Pegang kunci perangkat; InstrumentError bila proses LAIN sudah memegangnya."""
        with _LOCKS_GUARD:
            held = _LOCKS.get(key)
            if held is not None:
                held[1] += 1
                return
            handle = None
            if os.name == "nt":
                try:
                    kernel = ctypes.WinDLL("kernel32", use_last_error=True)
                    kernel.CreateMutexW.restype = ctypes.c_void_p
                    kernel.CreateMutexW.argtypes = [ctypes.c_void_p, ctypes.c_int, ctypes.c_wchar_p]
                    kernel.CloseHandle.argtypes = [ctypes.c_void_p]
                    handle = kernel.CreateMutexW(None, False, DeviceLock._name(key))
                    already = ctypes.get_last_error() == 183  # ERROR_ALREADY_EXISTS
                    if handle and already:
                        kernel.CloseHandle(handle)
                        raise InstrumentError(
                            f"Program lain sedang berjalan atau sedang memegang perangkat ini ({what}). Tutup PE_Checker lain "
                            "(cek proses PE_Checker_v2 di Pengelola Tugas / Task Manager), lalu coba lagi. Program ini tidak "
                            "menutup proses lain secara otomatis.")
                except InstrumentError:
                    raise
                except Exception:
                    handle = None  # pemeriksaan tidak tersedia: jangan menghalangi pemakaian perangkat
            _LOCKS[key] = [handle, 1]

    @staticmethod
    def release(key):
        with _LOCKS_GUARD:
            held = _LOCKS.get(key)
            if held is None:
                return
            held[1] -= 1
            if held[1] <= 0:
                del _LOCKS[key]
                if held[0] and os.name == "nt":
                    try:
                        kernel = ctypes.WinDLL("kernel32", use_last_error=True)
                        kernel.CloseHandle.argtypes = [ctypes.c_void_p]
                        kernel.CloseHandle(held[0])
                    except Exception:
                        pass


class Transport:
    """Jalur komunikasi SCPI. Subclass: VisaTransport (nyata) dan transport palsu pada tes."""

    def write(self, command):
        raise NotImplementedError

    def query(self, command):
        raise NotImplementedError

    def close(self):
        pass


class VisaTransport(Transport):
    def __init__(self, label, who, resource, timeout_ms, log, visa_dll=""):
        self.label, self.who, self.log = label, who, log
        if not resource:
            raise InstrumentError(f"{label}: alamat VISA (resource) masih KOSONG di config, jadi tidak ada perintah yang dikirim. "
                                  f"Buka Edit Program > Umum > Perangkat > {label}, klik 'Cari perangkat', pilih alamatnya, lalu Simpan Konfigurasi. "
                                  "(Config yang disalin dari file lain tidak membawa alamat perangkat Anda.)")
        self._lock_key = f"visa:{resource}"
        DeviceLock.acquire(self._lock_key, f"{label}: {resource}")  # r18: proses lain memegang perangkat -> pesan jelas
        self._manager = None
        try:
            manager = open_visa_manager(visa_dll, log)
            self._manager = manager
        except BaseException:
            DeviceLock.release(self._lock_key)
            raise
        try:
            self._inst = manager.open_resource(resource)
            self._inst.timeout = timeout_ms
            self._inst.read_termination = "\n"   # Verified (PyVISA docs / manual 34450A: terminator LF)
            self._inst.write_termination = "\n"
        except Exception as exc:
            message = (f"(d) {label}: VISA ditemukan dan dimuat, tetapi resource gagal dibuka: {resource}: {exc}. "
                       "Periksa alamat (gunakan 'Cari perangkat'), kabel/daya, dan pastikan perangkat tidak dipakai program lain.")
            message = with_advice(message)
            log.add(who, "!!", message)
            self.close()
            raise VisaError("resource_open", message)

    def clear(self):
        """Device clear (viClear; USBTMC INITIATE_CLEAR). Membersihkan buffer I/O dan operasi tertunda; TIDAK mengirim *RST."""
        self.log.add(self.who, ">>", "device clear (viClear)")
        try:
            self._inst.clear()
        except Exception as exc:
            self.log.add(self.who, "!!", f"device clear gagal: {exc}")
            raise InstrumentError(with_advice(f"{self.label}: device clear gagal: {exc}"))

    def write(self, command):
        self.log.add(self.who, ">>", command)
        try:
            self._inst.write(command)
        except Exception as exc:
            self.log.add(self.who, "!!", str(exc))
            raise InstrumentError(with_advice(f"{self.label} tidak merespons: {exc}"))

    def query(self, command):
        self.log.add(self.who, ">>", command)
        try:
            reply = str(self._inst.query(command)).strip()
        except Exception as exc:
            self.log.add(self.who, "!!", str(exc))
            raise InstrumentError(with_advice(f"{self.label} tidak merespons: {exc}"))
        self.log.add(self.who, "<<", reply)
        return reply

    def close(self):
        try:
            self._inst.close()
        except Exception:
            pass
        try:
            if self._manager is not None:
                self._manager.close()  # r18: tutup juga ResourceManager milik transport ini (tidak ada sesi tertinggal)
        except Exception:
            pass
        key, self._lock_key = getattr(self, "_lock_key", None), None
        if key:
            DeviceLock.release(key)


def _sleep_ms(ms):
    if ms > 0:
        time.sleep(ms / 1000.0)


def _to_float(label, reply):
    try:
        value = float(reply.strip().split(",")[0])
    except (ValueError, IndexError):
        raise InstrumentError(f"Balasan {label.lower()} bukan angka: {reply!r}")
    if value != value:  # "NAN" lolos perbandingan apa pun: tolak sebagai pembacaan tak valid
        raise InstrumentError(f"{label}: pembacaan NaN (bukan angka): {reply!r}")
    if abs(value) > 9.0e37:  # konvensi SCPI: 9.9E37 = overload (BELUM DIUJI di perangkat)
        raise InstrumentError(f"{label}: overload (nilai melebihi range).")
    return value


def _scpi_error_code(reply):
    """Kode kesalahan dari balasan SYST:ERR? (mis. +0,"No error" -> 0)."""
    try:
        return int(float(reply.strip().split(",")[0]))
    except (ValueError, IndexError):
        return -1


_DMM_RANGE_RE = re.compile(r"^(auto|min|max|def|[+-]?(\d+\.?\d*|\.\d+)([eE][+-]?\d+)?)$", re.IGNORECASE)


def dmm_range_ok(text):
    """Range DMM yang boleh masuk ke perintah SCPI: auto/min/max/def atau angka (format ilmiah boleh)."""
    return bool(_DMM_RANGE_RE.match(str(text).strip()))


class VisaDmm:
    """Multimeter Keysight 34450A lewat VISA. Perintah Verified (Programmer's Reference): *CLS, *IDN?,
    CONF:<fungsi> [<range>[,<resolution>]], READ?, SYST:ERR?. Tidak ada perintah NPLC di 34450A."""
    KIND = "dmm"

    def __init__(self, dev, transport):
        self.dev, self.t = dev, transport

    def prepare(self):
        self.t.write("*CLS")

    def identify(self):
        return self.t.query("*IDN?")

    def _check_errors(self, step):
        reply = self.t.query("SYST:ERR?")
        if _scpi_error_code(reply) != 0:
            raise InstrumentError(f"Multimeter melaporkan kesalahan saat {step}: {reply}")

    def measure(self, p):
        func = next(f for f in DMM_FUNCTIONS if f[0] == p["function"])
        scpi, unit = func[2], func[3]
        rng = str(p["range"]).strip()
        if not dmm_range_ok(rng):  # jangan pernah meneruskan teks bebas dari config ke SCPI
            raise InstrumentError(f"Range multimeter tidak valid: {rng!r}. Isi auto, min, max, def, atau angka.")
        auto = rng.lower() in ("auto", "def")
        args = ""
        if rng.lower() == "def":
            args = " DEF"
        elif not auto:
            args = f" {rng}"
            # Dengan autorange resolusi tidak boleh diberi angka (manual hal. 80): hanya dengan range angka.
            if p["resolution"] and p["function"] in DMM_RESOLUTION_FUNCS:
                args += f",{p['resolution']}"
        self.t.write(f"CONF:{scpi}{args}")
        self._check_errors("konfigurasi")
        _sleep_ms(p["delay_ms"])
        total = 0.0
        for _ in range(p["samples"]):
            total += _to_float("Multimeter", self.t.query("READ?"))
        self._check_errors("pembacaan")
        return total / p["samples"], unit

    def close(self):
        self.t.close()


class VisaPsu:
    """Power supply Keysight E36231A lewat VISA (1 output). Bentuk perintah mengikuti contoh manual
    Programming Guide E36200 (Verified): VOLT/CURR <nilai>,(@1); OUTP 0|1,(@1); OUTP? (@1);
    MEAS:VOLT? CH1; SYST:ERR?; *CLS. Apakah (@1) diterima E36231A tidak dinyatakan eksplisit: kesalahan
    dibaca lewat SYST:ERR? SEBELUM output dinyalakan."""
    KIND = "psu"

    def __init__(self, dev, transport):
        self.dev, self.t = dev, transport
        self.output_on = False
        self._set_i = None  # batas arus terakhir yang diatur lewat program ini

    def prepare(self):
        self.t.write("*CLS")

    def identify(self):
        return self.t.query("*IDN?")

    def _check_errors(self, step):
        reply = self.t.query("SYST:ERR?")
        if _scpi_error_code(reply) != 0:
            raise InstrumentError(f"Power supply melaporkan kesalahan saat {step}: {reply}")

    def apply(self, p):
        """Urutan: [OVP] -> set V -> set I -> cek error -> output ON -> tunggu settling -> ukur."""
        problem = psu_limit_problem(self.dev, p["voltage"], p["current_limit"])
        if problem:
            raise InstrumentError(problem)
        ch = self.dev["channel"]
        if self.dev.get("ovp"):
            self.t.write(f"VOLT:PROT {self.dev['max_v']:g},(@{ch})")
            self.t.write(f"VOLT:PROT:STAT ON,(@{ch})")
            # Default OVP setelah *RST berkonflik antar dokumen: set eksplisit lalu BACA-BALIK sebelum output ON.
            level = _to_float("Power supply", self.t.query(f"VOLT:PROT? (@{ch})"))  # BELUM DIUJI (bentuk query)
            state = self.t.query(f"VOLT:PROT:STAT? (@{ch})")
            if abs(level - self.dev["max_v"]) > max(0.05, 0.01 * self.dev["max_v"]) or _scpi_error_code(state) != 1:
                raise InstrumentError(f"Power supply: OVP tidak sesuai setelah diatur (level {level:g} V, status {state!r}); "
                                      "output TIDAK dinyalakan.")
        # Output sudah ON dan batas arus TURUN: turunkan batas dulu, baru tegangan (tegangan baru tidak pernah muncul
        # sesaat dengan batas arus lama yang lebih besar). Selain itu: tegangan dulu, lalu arus.
        volt = f"VOLT {p['voltage']:g},(@{ch})"
        curr = f"CURR {p['current_limit']:g},(@{ch})"
        first, second = (curr, volt) if (self.output_on and self._set_i is not None and p["current_limit"] < self._set_i) else (volt, curr)
        self.t.write(first)
        self.t.write(second)
        self._set_i = p["current_limit"]
        self._check_errors("pengaturan tegangan/arus (output TIDAK dinyalakan)")
        self.t.write(f"OUTP 1,(@{ch})")
        self.output_on = True
        _sleep_ms(p["settle_ms"])
        volts, amps = self.read()
        self._check_errors("pengukuran")
        return volts, amps

    def read(self):
        ch = self.dev["channel"]
        volts = _to_float("Power supply", self.t.query(f"MEAS:VOLT? CH{ch}"))
        amps = _to_float("Power supply", self.t.query(f"MEAS:CURR? CH{ch}"))
        return volts, amps

    def output_off(self):
        ch = self.dev["channel"]
        self.t.write(f"OUTP 0,(@{ch})")
        state = self.t.query(f"OUTP? (@{ch})")  # spasi sebelum (@..) wajib (manual hal. 16)
        if _scpi_error_code(state) != 0:
            raise InstrumentError(f"Power supply masih melaporkan output ON setelah perintah OFF (balasan {state!r}).")
        self.output_on = False
        try:
            self.t.write(f"VOLT 0,(@{ch})")  # tegangan aman setelah output dimatikan
        except InstrumentError:
            pass

    def close(self):
        self.t.close()


# ======================================================================================
# PROVISIONAL — BELUM DIVERIFIKASI ke CDIO.H (header resmi Contec, di balik login myCONTEC).
# Nama fungsi, tipe argumen, nama DLL, nilai kembali (0 = sukses) dan kode error di bawah ini berasal dari
# wrapper pihak ketiga (research/instruments.md bagian 3, label Reported). Setelah driver API-DIO(WDM)
# terpasang, cocokkan dengan CDIO.H. Nama fungsi dikumpulkan di satu tempat (CDIO_FUNCTIONS) dan nama DLL
# bisa diubah di Edit Program > Umum > Perangkat > Digital IO, jadi koreksi tidak butuh perubahan besar.
# ======================================================================================
CDIO_FUNCTIONS = {"init": "DioInit", "exit": "DioExit", "inp_bit": "DioInpBit", "out_bit": "DioOutBit",
                  "inp_byte": "DioInpByte", "out_byte": "DioOutByte", "error_string": "DioGetErrorString"}


class CdioApi:
    """Pembungkus ctypes untuk driver Contec API-DIO(WDM) (PROVISIONAL, lihat banner di atas).
    Hanya Windows, hanya saat perangkat dipakai. Setiap panggilan: OSError/AttributeError dan kode kembali != 0
    diubah menjadi InstrumentError dengan pesan jelas."""

    # Kode kesalahan (Reported, wrapper pihak ketiga); BELUM DIUJI.
    KNOWN_ERRORS = {7: "perangkat baru bangun dari standby (jalankan ulang; DioResetDevice dianjurkan)",
                    10001: "ID perangkat tidak valid", 10051: "perangkat tidak ditemukan",
                    20100: "nomor port salah", 20102: "nomor bit salah", 20104: "nilai bit harus 0 atau 1",
                    20003: "perangkat dipakai proses lain"}

    def __init__(self, dll_name="CDIO.dll", dll=None):
        self.dll_name = dll_name
        if dll is not None:  # tes: objek DLL palsu
            self.dll = dll
            return
        if os.name != "nt":
            raise InstrumentError("Digital IO (Contec) hanya didukung di Windows dengan driver API-DIO(WDM) terpasang.")
        try:
            self.dll = ctypes.WinDLL(dll_name)
        except OSError as exc:
            raise InstrumentError(f"DLL {dll_name} tidak ditemukan. Pasang driver Contec API-DIO(WDM) untuk "
                                  f"DIO-1616LN-USB (64-bit), atau perbaiki nama DLL di pengaturan. Detail: {exc}")

    def _fn(self, key):
        name = CDIO_FUNCTIONS[key]
        try:
            return getattr(self.dll, name)
        except AttributeError:
            raise InstrumentError(f"Fungsi {name} tidak ada di {self.dll_name}. Nama fungsi PROVISIONAL: cocokkan dengan CDIO.H.")

    def _error_text(self, code):
        try:
            buf = ctypes.create_string_buffer(256)
            self._fn("error_string")(ctypes.c_long(code), buf)  # BELUM DIUJI
            text = buf.value.decode("ascii", "replace").strip()
            if text:
                return text
        except Exception:
            pass
        return self.KNOWN_ERRORS.get(code, "lihat Reference Manual Contec")

    def _call(self, key, what, *args):
        try:
            code = self._fn(key)(*args)
        except InstrumentError:
            raise
        except OSError as exc:
            raise InstrumentError(f"Digital IO: {what} gagal ({exc}).")
        if code != 0:
            raise InstrumentError(f"Digital IO: {what} gagal (kode Contec {code}: {self._error_text(code)}).")

    def init(self, name):
        dev_id = ctypes.c_short(0)
        self._call("init", "DioInit", name.encode("ascii", "replace"), ctypes.byref(dev_id))
        return dev_id.value

    def exit(self, dev_id):
        try:
            self._fn("exit")(ctypes.c_short(dev_id))
        except Exception:
            pass

    def inp_bit(self, dev_id, bit):
        value = ctypes.c_ubyte(0)
        self._call("inp_bit", "DioInpBit", ctypes.c_short(dev_id), ctypes.c_short(bit), ctypes.byref(value))
        return value.value

    def out_bit(self, dev_id, bit, value):
        self._call("out_bit", "DioOutBit", ctypes.c_short(dev_id), ctypes.c_short(bit), ctypes.c_ubyte(value))

    def inp_byte(self, dev_id, port):
        value = ctypes.c_ubyte(0)
        self._call("inp_byte", "DioInpByte", ctypes.c_short(dev_id), ctypes.c_short(port), ctypes.byref(value))
        return value.value

    def out_byte(self, dev_id, port, value):
        self._call("out_byte", "DioOutByte", ctypes.c_short(dev_id), ctypes.c_short(port), ctypes.c_ubyte(value))


class ContecDio:
    """CONTEC DIO-1616LN-USB: 16 input + 16 output. api bisa diganti (tes). PROVISIONAL: lihat banner CdioApi."""
    KIND = "dio"

    def __init__(self, dev, log, api=None):
        self.dev, self.log = dev, log
        self.api = api if api is not None else CdioApi(dev.get("dll", "CDIO.dll"))
        self.id = None

    def _log(self, arrow, text):
        self.log.add("DIO", arrow, text)

    def open(self):
        self._lock_key = f"contec:{self.dev['name']}"
        DeviceLock.acquire(self._lock_key, f"Digital IO {self.dev['name']}")  # r18
        self._log(">>", f"DioInit({self.dev['name']})")
        try:
            self.id = self.api.init(self.dev["name"])
        except InstrumentError:
            self._release_lock()
            raise
        except Exception as exc:
            self._release_lock()
            raise InstrumentError(f"Digital IO tidak merespons: {exc}")
        self._log("<<", f"id={self.id}")

    def _release_lock(self):
        key, self._lock_key = getattr(self, "_lock_key", None), None
        if key:
            DeviceLock.release(key)

    def _call(self, text, fn, *args):
        self._log(">>", text)
        try:
            result = fn(self.id, *args)
        except InstrumentError as exc:
            self._log("!!", str(exc))
            raise
        except Exception as exc:
            self._log("!!", str(exc))
            raise InstrumentError(f"Digital IO tidak merespons: {exc}")
        if result is not None:
            self._log("<<", str(result))
        return result

    def identify(self):
        value = self._call("DioInpByte(port 0)", self.api.inp_byte, 0)
        return f"Contec {self.dev['name']} tersambung (port 0 = 0x{value:02X}) — PROVISIONAL, belum diverifikasi ke CDIO.H"

    def read_bit(self, bit):
        return int(self._call(f"DioInpBit({bit})", self.api.inp_bit, bit))

    def write_bit(self, bit, value):
        self._call(f"DioOutBit({bit}, {value})", self.api.out_bit, bit, value)

    def read_port(self, port):
        if port == 2:
            return self.read_port(0) | (self.read_port(1) << 8)
        return int(self._call(f"DioInpByte({port})", self.api.inp_byte, port))

    def write_port(self, port, value):
        if port == 2:
            self.write_port(0, value & 0xFF)
            self.write_port(1, (value >> 8) & 0xFF)
            return
        self._call(f"DioOutByte({port}, 0x{value & 0xFF:02X})", self.api.out_byte, port, value & 0xFF)

    def reset_outputs(self):
        """Coba reset SEMUA port; kegagalan satu port tidak menghentikan port lain (kesalahan dikumpulkan)."""
        errors = []
        for port in (0, 1):
            try:
                self.write_port(port, 0)
            except Exception as exc:
                errors.append(f"port {port}: {exc}")
        if errors:
            raise InstrumentError("Digital IO: reset output tidak lengkap (" + "; ".join(errors) + ").")

    def close(self):
        if self.id is not None:
            try:
                self.api.exit(self.id)
            except Exception:
                pass
            self.id = None
        self._release_lock()


# ---- simulator: nilai wajar dan dapat diprediksi (untuk tes dan mode simulasi) ----
SIM_DMM_VALUES = {"dcv": 5.012, "acv": 3.300, "dci": 0.482, "aci": 0.120, "res2": 1000.5, "res4": 100.25, "freq": 1000.0}


class SimDmm:
    KIND = "dmm"

    def __init__(self, dev, log):
        self.dev, self.log = dev, log
        self.values = dict(SIM_DMM_VALUES)

    def identify(self):
        return "SIMULASI,Multimeter,0,1.0"

    def measure(self, p):
        func = next(f for f in DMM_FUNCTIONS if f[0] == p["function"])
        self.log.add("DMM", ">>", f"[SIM] ukur {func[1]} range={p['range']} sampel={p['samples']}")
        value = self.values[p["function"]]
        self.log.add("DMM", "<<", f"[SIM] {value}")
        return value, func[3]

    def close(self):
        pass


class SimPsu:
    """Beban simulasi 10 ohm: V terukur = V set, I terukur = min(batas arus, V/10) saat output ON."""
    KIND = "psu"
    LOAD_OHM = 10.0

    def __init__(self, dev, log):
        self.dev, self.log = dev, log
        self.voltage, self.current_limit, self.output_on = 0.0, 0.0, False

    def identify(self):
        return "SIMULASI,Power supply,0,1.0"

    def apply(self, p):
        problem = psu_limit_problem(self.dev, p["voltage"], p["current_limit"])
        if problem:
            raise InstrumentError(problem)
        self.log.add("PSU", ">>", f"[SIM] set {p['voltage']:g} V, batas {p['current_limit']:g} A, output ON")
        self.voltage, self.current_limit, self.output_on = p["voltage"], p["current_limit"], True
        return self.read()

    def read(self):
        if not self.output_on:
            return 0.0, 0.0
        return self.voltage, min(self.current_limit, self.voltage / self.LOAD_OHM)

    def output_off(self):
        self.log.add("PSU", ">>", "[SIM] output OFF")
        self.output_on = False
        self.voltage = 0.0

    def close(self):
        pass


class SimDio:
    """16 input + 16 output; input meniru output (loopback) kecuali nilai input diisi lewat set_inputs."""
    KIND = "dio"

    def __init__(self, dev, log):
        self.dev, self.log = dev, log
        self.outputs, self.inputs, self.loopback = 0, 0, True

    def identify(self):
        return f"SIMULASI,Digital IO {self.dev['name']} (port 0 = 0x{self._in() & 0xFF:02X})"

    def _in(self):
        return self.outputs if self.loopback else self.inputs

    def set_inputs(self, value):
        self.loopback, self.inputs = False, value & 0xFFFF

    def read_bit(self, bit):
        self.log.add("DIO", ">>", f"[SIM] baca bit {bit}")
        return (self._in() >> bit) & 1

    def write_bit(self, bit, value):
        self.log.add("DIO", ">>", f"[SIM] tulis bit {bit} = {value}")
        self.outputs = (self.outputs | (1 << bit)) if value else (self.outputs & ~(1 << bit))

    def read_port(self, port):
        self.log.add("DIO", ">>", f"[SIM] baca port {port}")
        value = self._in()
        return value & 0xFFFF if port == 2 else (value >> (8 * port)) & 0xFF

    def write_port(self, port, value):
        self.log.add("DIO", ">>", f"[SIM] tulis port {port} = 0x{value:X}")
        if port == 2:
            self.outputs = value & 0xFFFF
        else:
            self.outputs = (self.outputs & ~(0xFF << (8 * port))) | ((value & 0xFF) << (8 * port))

    def reset_outputs(self):
        self.log.add("DIO", ">>", "[SIM] reset semua output ke 0")
        self.outputs = 0

    def close(self):
        pass


class InstResult:
    """Hasil menjalankan sebuah Data instrumen."""
    __slots__ = ("ok", "text", "value", "message", "popup")

    def __init__(self, ok, text, value=None, message="", popup=False):
        self.ok, self.text, self.value, self.message, self.popup = ok, text, value, message, popup


class DeviceWorker(QThread):
    """Satu thread kerja: semua perintah perangkat berurutan; UI tidak pernah menunggu tanpa batas."""
    result_ready = Signal(int, bool, object)

    def __init__(self, parent=None):
        super().__init__(parent)
        self._queue = queue.Queue()

    def submit(self, job_id, fn):
        self._queue.put((job_id, fn))

    def stop(self):
        self._queue.put(None)

    def run(self):
        while True:
            item = self._queue.get()
            if item is None:
                return
            job_id, fn = item
            try:
                self.result_ready.emit(job_id, True, fn())
            except InstrumentError as exc:
                self.result_ready.emit(job_id, False, str(exc))
            except Exception as exc:  # kegagalan tak terduga di driver: tetap NG, bukan crash
                self.result_ready.emit(job_id, False, f"Kesalahan tak terduga ({type(exc).__name__}): {exc}")


def format_visa_reset(ok, results):
    """(judul, teks) laporan hasil Reset VISA per instrumen untuk jendela hasil."""
    if isinstance(results, dict) and results.get("refused"):
        return "Reset VISA dibatalkan", "Output power supply masih ON. Tidak ada yang diubah."
    lines = [f"{'✓' if r['ok'] else '✗'} {r['label']}: {r['message']}" for r in results]
    head = "Reset VISA selesai." if ok else "Reset VISA selesai, ada instrumen yang GAGAL."
    note = ("\n\n*RST tidak pernah dikirim (pengaturan instrumen tidak dikembalikan ke pabrik). "
            "Instrumen yang benar-benar hang tetap harus dimatikan lalu dinyalakan.")
    return ("Reset VISA", head + "\n\n" + "\n".join(lines) + note)


def arm_exit_watchdog(seconds=6.0, exit_fn=None):
    """r18: penjaga keluar. Dipanggil saat program berhenti SETELAH output power supply dimatikan: bila proses belum selesai
    dalam `seconds` (mis. thread perangkat macet di panggilan VISA), proses dihentikan paksa supaya tidak tertinggal di
    latar belakang. Mengembalikan Timer daemon (bisa dibatalkan lewat .cancel())."""
    timer = threading.Timer(seconds, exit_fn or (lambda: os._exit(0)))
    timer.daemon = True
    timer.start()
    return timer


def _dio_text_feature(p):
    """True bila Data DIO baca bit memakai fitur r18 (nilai diharapkan atau teks tampilan bukan bawaan)."""
    return p.get("expect", "") != "" or p.get("text_1", "1") != "1" or p.get("text_0", "0") != "0"


def format_inst_value(mode, p, raw):
    """Teks tampilan di tabel utama untuk hasil sebuah Data instrumen."""
    if mode == "dmm":
        unit = p["unit"] or raw["unit"]
        return f"{raw['value']:.{p['decimals']}f} {unit}".strip()
    if mode == "psu":
        if raw.get("off"):
            return "OFF"
        return f"{raw['v']:.3f} V" if p["show"] == "v" else f"{raw['i']:.3f} A"
    if raw.get("kind") == "bit":
        if p is not None and p.get("action") == "read_bit":  # r18: teks tampilan bebas untuk nilai terbaca (bawaan "1"/"0")
            return p.get("text_1", "1") if raw["value"] else p.get("text_0", "0")
        return str(raw["value"])
    width = 4 if raw.get("port") == 2 else 2
    return f"0x{raw['value']:0{width}X}"


STATUS_COLORS = {"on": "#16A34A", "ok": "#16A34A", "off": "#9CA3AF", "unknown": "#64748B",
                 "error": "#DC2626", "measuring": "#2563EB"}


def dio_used(steps):
    """Bit/port DIO yang dipakai config: (keluaran bit, keluaran port, masukan bit, masukan port), terurut."""
    found = {"write_bit": set(), "write_port": set(), "read_bit": set(), "read_port": set()}
    for step in steps:
        for g in step.get("groups", []) if isinstance(step, dict) else []:
            if g.get("mode") == "dio":
                p = normalize_inst("dio", g.get("instrument"))
                found[p["action"]].add(p["bit"] if p["action"].endswith("bit") else p["port"])
    return (sorted(found["write_bit"]), sorted(found["write_port"]), sorted(found["read_bit"]), sorted(found["read_port"]))


def device_status_view(hub, steps):
    """Struktur indikator dari status hub (tanpa menyentuh perangkat). Keadaan: on/off/ok (terhubung)/unknown
    (belum pernah ada perintah = TIDAK DIKETAHUI)/error (gagal atau tidak terhubung)/measuring."""
    d, stt, sim = hub.devices, hub.status, bool(hub.devices["simulate"])
    view = {"sim": sim, "psu": None, "dio": None, "dmm": None}
    if sim or d["psu"]["enabled"]:
        s = stt["psu"]
        vi = f" · {s['v']:.3f} V {s['i']:.3f} A (terbaca terakhir)" if s["v"] is not None else ""
        if hub.psu_alert_text:
            view["psu"] = {"state": "error", "text": "MUNGKIN MASIH ON (perintah OFF gagal)" + vi}
        elif s["error"]:
            view["psu"] = {"state": "error", "text": "gagal / tidak terhubung: " + s["error"][:80]}
        elif hub.psu_on:
            view["psu"] = {"state": "on", "text": "output ON" + vi}
        elif s["known"]:
            view["psu"] = {"state": "off", "text": "output OFF" + vi}
        else:
            view["psu"] = {"state": "unknown", "text": "belum ada perintah"}
    if sim or d["dio"]["enabled"]:
        outs, pouts, ins, pins = dio_used(steps)
        s = stt["dio"]
        out_items, in_items = [], []
        for b in outs:
            v = s["out"].get(b)
            out_items.append({"label": f"bit {b}", "state": "unknown" if v is None else ("on" if v else "off"), "value": v})
        for pt in pouts:
            v = s["pout"].get(pt)
            out_items.append({"label": f"port {pt}" + ("" if v is None else f" = 0x{v:02X}"),
                              "state": "unknown" if v is None else ("on" if v else "off"), "value": v})
        for b in ins:
            v = s["inp"].get(b)
            in_items.append({"label": f"bit {b}" + ("" if v is None else f" = {v}"),
                             "state": "unknown" if v is None else ("on" if v else "off"), "value": v})
        for pt in pins:
            v = s["pin"].get(pt)
            in_items.append({"label": f"port {pt}" + ("" if v is None else f" = 0x{v:02X}"),
                             "state": "unknown" if v is None else ("on" if v else "off"), "value": v})
        if out_items or in_items:
            view["dio"] = {"state": "error" if s["error"] else ("ok" if s["used"] else "unknown"),
                           "error": s["error"], "out": out_items, "in": in_items}
    if sim or d["dmm"]["enabled"]:
        s = stt["dmm"]
        text = {"measuring": "mengukur…", "error": "gagal / tidak terhubung: " + s["error"][:80],
                "ok": "terakhir " + s["text"], "unknown": "belum dipakai"}[s["state"]]
        view["dmm"] = {"state": s["state"], "text": text}
    return view


def step_io_view(hub, step):
    """IO yang dipakai SATU Step: input (DIO dibaca), output (DIO ditulis, PSU), dan DMM (bukan IO, hanya pengukuran).
    Status dari hub (perintah/hasil terakhir); Step tanpa IO menghasilkan daftar kosong."""
    groups = step.get("groups", []) if isinstance(step, dict) else []
    base = device_status_view(hub, [step] if isinstance(step, dict) else [])
    view = {"sim": base["sim"], "in": [], "out": [], "psu": None, "dmm": None}
    dio = base["dio"]
    if dio:
        view["in"], view["out"] = list(dio["in"]), list(dio["out"])
        if dio["state"] == "error":
            view["in" if dio["in"] and not dio["out"] else "out"].insert(0, {"label": "gagal: " + dio["error"], "state": "error"})
    if base["psu"] and any(g.get("mode") == "psu" for g in groups):
        view["psu"] = base["psu"]
    if base["dmm"] and any(g.get("mode") == "dmm" for g in groups):
        view["dmm"] = base["dmm"]
    return view


# Registri lampu per NAMA instrumen. PSU, DIO, DMM digambar dari status hub (tidak lewat registri). Instrumen baru cukup
# memanggil BarcodeApp.set_indikator("<nama>", "input" / "output", nilai, label="Nama tampil"): lampu berlabel nama itu
# otomatis muncul di baris yang sesuai. Nilai: True = hijau ON, False = abu OFF, None = ○ belum diketahui, "gagal" = merah.
_NILAI_INDIKATOR = {None: "unknown", True: "on", False: "off", "gagal": "error"}
NAMA_BAWAAN = ("psu", "dio", "dmm")


def _dot(state):
    return f'<span style="color:{STATUS_COLORS[state]}">{"○" if state == "unknown" else "●"}</span>'


_HUBS = weakref.WeakSet()
atexit.register(lambda: [hub._stop_worker() for hub in list(_HUBS)])


class InstrumentHub(QObject):
    """Titik tunggal ke semua perangkat: konfigurasi, pembuatan driver, thread kerja, log, penutupan aman."""
    psu_state_changed = Signal(bool)
    psu_alert = Signal(str)  # teks peringatan (output mungkin masih ON); "" = peringatan dibersihkan
    status_changed = Signal()  # indikator di jendela utama perlu digambar ulang (dari thread utama)

    def __init__(self, parent=None):
        super().__init__(parent)
        self.psu_alert_text = ""
        # Status TERAKHIR yang diketahui program dari perintah/hasil sendiri (tidak ada polling ke perangkat).
        # DIO: keluaran hanya "perintah terakhir" (perangkat tidak bisa dibaca balik); masukan = nilai terbaca terakhir.
        self.status = {"psu": {"known": False, "v": None, "i": None, "error": ""},
                       "dio": {"out": {}, "pout": {}, "inp": {}, "pin": {}, "used": False, "error": ""},
                       "dmm": {"state": "unknown", "text": "", "error": ""}}
        self.log = CommLog(self)
        self.devices = normalize_devices({})
        self.transport_factory = None  # tes: fungsi (kind, dev) -> Transport
        self.cdio_factory = None       # tes: fungsi () -> objek api CDIO
        self.psu_on = False
        self._instruments = {}         # hanya disentuh dari thread kerja
        self._touched = set()
        self._worker = DeviceWorker(self)
        self._worker.result_ready.connect(self._on_result)  # thread dimulai malas (saat pekerjaan pertama)
        _HUBS.add(self)
        self._results, self._abandoned = {}, set()
        self._next_job, self._wait, self._running_loop = 1, None, False

    # ---------------------------------------------------------------- konfigurasi
    def configure(self, devices):
        new = normalize_devices(devices)
        if json.dumps(new, sort_keys=True) != json.dumps(self.devices, sort_keys=True):
            self.devices = new
            if self._worker.isRunning():
                self._worker.submit(0, self._close_all)  # sambungan lama ditutup di thread kerja

    def _close_all(self):
        # Output yang masih ON dimatikan DULU sebelum sambungan ditutup (mis. Edit Program > Simpan setelah Stop gagal).
        psu = self._instruments.get("psu")
        if psu is not None and (self.psu_on or getattr(psu, "output_on", False)):
            try:
                self._psu_off_job()
            except Exception as exc:
                self.log.add("PSU", "!!", f"gagal mematikan output sebelum menutup sambungan: {exc}")
        for inst in self._instruments.values():
            try:
                inst.close()
            except Exception:
                pass
        self._instruments.clear()
        return True

    def has_active_devices(self):
        d = self.devices
        return d["simulate"] or any(d[k]["enabled"] for k in INSTRUMENT_MODES)

    def needs_shutdown(self):
        return bool(self._touched) or self.psu_on

    # ---------------------------------------------------------------- menjalankan pekerjaan dengan batas waktu
    def _on_result(self, job_id, ok, value):
        if job_id == 0:
            return
        if job_id in self._abandoned:
            self._abandoned.discard(job_id)
            self.log.add("SIS", "..", "perintah yang terlambat akhirnya selesai (hasil dibuang)")
            return
        self._results[job_id] = (ok, value)
        if self._wait is not None and self._wait[0] == job_id:
            self._wait[1].quit()

    def abort_wait(self):
        """Hentikan penantian yang sedang berjalan (tombol Stop); pekerjaan dianggap ditinggalkan."""
        if self._wait is not None:
            self._wait[2] = True
            self._wait[1].quit()

    def run(self, fn, budget_ms, label, force=False):
        """Jalankan fn di thread kerja; UI tetap hidup (event loop) dan menunggu paling lama budget_ms.
        force=True (penutupan aman) tetap diantrekan di belakang pekerjaan yang ditinggalkan, bukan ditolak."""
        if self._running_loop:
            return False, f"{label} sedang sibuk dengan pekerjaan lain."
        if self._abandoned and not force:
            return False, f"{label} masih sibuk dengan perintah sebelumnya yang tidak merespons. Periksa kabel/perangkat."
        job_id = self._next_job
        self._next_job += 1
        loop = QEventLoop()  # tanpa induk + deleteLater di akhir: tidak menumpuk sebagai anak hub
        self._wait = [job_id, loop, False]
        timer = QTimer()
        timer.setSingleShot(True)
        timer.timeout.connect(loop.quit)
        if not self._worker.isRunning():
            self._worker.start()
        self._worker.submit(job_id, fn)
        timer.start(int(budget_ms))
        self._running_loop = True
        try:
            loop.exec()
        finally:
            self._running_loop = False
            timer.stop()
            aborted = self._wait[2]
            self._wait = None
            timer.deleteLater()
            loop.deleteLater()
        if job_id in self._results:
            return self._results.pop(job_id)
        self._abandoned.add(job_id)
        if aborted:
            return False, f"{label}: dibatalkan oleh operator."
        return False, f"{label} tidak merespons: tidak ada balasan dalam {int(budget_ms)} ms."

    # ---------------------------------------------------------------- driver (dibuat di thread kerja)
    def _auto_clear(self, kind, transport):
        """r18: device clear sebelum perintah pertama. Gagal = hanya dicatat di Log komunikasi (koneksi tetap dilanjutkan).
        Device clear (IEEE 488.2 / USBTMC INITIATE_CLEAR) membersihkan buffer I/O dan operasi tertunda; ia tidak mengubah
        pengaturan atau keadaan output (BELUM DIUJI pada E36231A/34450A: dugaan dari standar)."""
        clear = getattr(transport, "clear", None)
        if clear is None:
            return
        try:
            clear()
            self.log.add("SIS", "..", f"{DEVICE_LABELS[kind]}: device clear sebelum perintah pertama OK")
        except Exception as exc:
            self.log.add("SIS", "!!", f"{DEVICE_LABELS[kind]}: device clear gagal ({exc}); koneksi tetap dilanjutkan")

    def _make_transport(self, kind, dev, visa_dll=None):
        if self.transport_factory is not None:
            return self.transport_factory(kind, dev)
        return VisaTransport(DEVICE_LABELS[kind], kind.upper(), dev["resource"], dev["timeout_ms"], self.log,
                             self.devices["visa_dll"] if visa_dll is None else visa_dll)

    def _make_real(self, kind, dev, visa_dll=None, auto_clear=True):
        if kind == "dio":
            inst = ContecDio(dev, self.log, api=self.cdio_factory() if self.cdio_factory else None)
            inst.open()
            return inst
        transport = self._make_transport(kind, dev, visa_dll)
        if auto_clear:
            self._auto_clear(kind, transport)
        inst = VisaDmm(dev, transport) if kind == "dmm" else VisaPsu(dev, transport)
        try:
            inst.prepare()  # *CLS: bersihkan antrian error lama
        except BaseException:
            try:
                transport.close()
            except Exception:
                pass
            raise
        return inst

    def _instance(self, kind):
        inst = self._instruments.get(kind)
        if inst is not None:
            return inst
        dev = self.devices[kind]
        if self.devices["simulate"]:
            inst = {"dmm": SimDmm, "psu": SimPsu, "dio": SimDio}[kind](dev, self.log)
        elif not dev["enabled"]:
            raise InstrumentError(f"{DEVICE_LABELS[kind]} belum diaktifkan (Edit Program > Umum > Perangkat).")
        else:
            inst = self._make_real(kind, dev)
        self._instruments[kind] = inst
        return inst

    def _note_start(self, mode):
        if mode == "dmm":
            self.status["dmm"]["state"] = "measuring"
            self.status_changed.emit()

    def _note_result(self, mode, p, ok, raw):
        """Catat hasil sebuah perintah untuk indikator (dipanggil di thread utama setelah perintah selesai)."""
        st = self.status[mode]
        if not ok:
            st["error"] = str(raw)[:200]
            if mode == "dmm":
                st["state"] = "error"
        else:
            st["error"] = ""
            if mode == "dmm":
                st["state"], st["text"] = "ok", format_inst_value("dmm", p, raw)
            elif mode == "psu":
                st["known"] = True
                if "v" in raw:
                    st["v"], st["i"] = raw["v"], raw["i"]
            else:
                st["used"] = True
                action = p["action"]
                key = {"write_bit": ("out", "bit"), "write_port": ("pout", "port"),
                       "read_bit": ("inp", "bit"), "read_port": ("pin", "port")}.get(action)
                if key and "value" in raw:
                    st[key[0]][p[key[1]]] = raw["value"]
        self.status_changed.emit()

    def _set_psu_state(self, on):
        if self.psu_on != on:
            self.psu_on = on
            self.psu_state_changed.emit(on)
        if not on:
            self._set_psu_alert("")

    def _set_psu_alert(self, text):
        if text != self.psu_alert_text:
            self.psu_alert_text = text
            self.psu_alert.emit(text)

    def _psu_off_job(self):
        """(thread kerja) Kirim OFF ke power supply; membuka ulang sambungan bila instance sudah dilupakan."""
        inst = self._instruments.get("psu")
        if inst is None:
            if not self.psu_on:
                return False
            inst = self._instance("psu")
        inst.output_off()
        self._set_psu_state(False)
        return True

    def _emergency_job(self):
        try:
            self._psu_off_job()
        except Exception as exc:
            self.log.add("PSU", "!!", f"OFF darurat gagal: {exc}")
            self._set_psu_alert(f"OUTPUT POWER SUPPLY MUNGKIN MASIH ON: perintah OFF gagal ({exc}). MATIKAN MANUAL.")

    def _queue_emergency_off(self):
        """Antre OFF di belakang pekerjaan yang sedang macet (FIFO) tanpa menunggu; dijalankan begitu worker bebas."""
        if not self._worker.isRunning():
            self._worker.start()
        self._worker.submit(0, self._emergency_job)

    @staticmethod
    def _was_aborted(text):
        return "dibatalkan oleh operator" in str(text)

    def emergency_off(self, reason):
        """OFF ringan (tanpa menutup sambungan) bila output ON. Return (ok, pesan).
        Penantian yang dibatalkan operator (Stop) BUKAN kegagalan: OFF diantre dan tetap berjalan; alarm hanya bila OFF
        benar-benar gagal (dilaporkan oleh _emergency_job)."""
        if not self.psu_on:
            return True, ""
        budget = 2 * self.devices["psu"]["timeout_ms"] + 2000
        ok, value = self.run(self._psu_off_job, budget, "Power supply", force=True)
        if not ok and self._was_aborted(value):
            self._queue_emergency_off()
            self.log.add("SIS", "..", f"penantian OFF dibatalkan operator ({reason}); OFF tetap berjalan di latar")
            return True, ""
        if not ok:
            text = f"OUTPUT POWER SUPPLY MUNGKIN MASIH ON: perintah OFF gagal ({value}). MATIKAN MANUAL."
            self._set_psu_alert(text)
            return False, text
        self.log.add("SIS", "..", f"output dimatikan otomatis ({reason})")
        return True, ""

    def _exec(self, mode, p):
        """Berjalan di thread kerja. Return dict mentah; InstrumentError untuk kegagalan."""
        inst = self._instance(mode)
        self._touched.add(mode)
        if mode == "dmm":
            value, unit = inst.measure(p)
            return {"value": value, "unit": unit, "numeric": value}
        if mode == "psu":
            try:
                if p["action"] == "off":
                    inst.output_off()
                    self._set_psu_state(False)
                    return {"off": True, "numeric": None}
                if p["action"] == "on":
                    try:
                        volts, amps = inst.apply(p)
                    finally:
                        self._set_psu_state(bool(inst.output_on))
                else:
                    volts, amps = inst.read()
                return {"v": volts, "i": amps, "numeric": volts if p["show"] == "v" else amps}
            except Exception:
                if p["action"] == "on":  # kegagalan di jalur pengukuran: matikan output lebih dulu
                    self._emergency_psu_off(inst)
                raise
        return self._exec_dio(inst, p)

    def _emergency_psu_off(self, inst):
        try:
            inst.output_off()
            self._set_psu_state(False)
        except Exception as exc:
            self.log.add("PSU", "!!", f"gagal mematikan output: {exc}")
            self._set_psu_alert(f"OUTPUT POWER SUPPLY MUNGKIN MASIH ON: perintah OFF gagal ({exc}). MATIKAN MANUAL.")

    def _exec_dio(self, inst, p):
        action = p["action"]
        if action == "write_bit":
            inst.write_bit(p["bit"], 1 if p["value"] else 0)
            return {"kind": "bit", "value": 1 if p["value"] else 0, "numeric": None}
        if action == "write_port":
            value = p["value"] & (0xFFFF if p["port"] == 2 else 0xFF)
            inst.write_port(p["port"], value)
            return {"kind": "port", "port": p["port"], "value": value, "numeric": None}
        reader = (lambda: inst.read_bit(p["bit"])) if action == "read_bit" else (lambda: inst.read_port(p["port"]))
        deadline = time.monotonic() + p["wait_timeout_ms"] / 1000.0
        while True:
            value = reader()
            if not p["wait"] or value == p["wait_value"]:
                break
            if time.monotonic() >= deadline:
                if action == "read_bit" and _dio_text_feature(p):  # r18: tampilkan nilai SEBENARNYA terbaca, bukan ERR
                    message = (f"Digital IO: nilai tidak mencapai {p['wait_value']} dalam "
                               f"{p['wait_timeout_ms']} ms (terakhir terbaca {value}).")
                    return {"kind": "bit", "port": p["port"], "value": value, "numeric": None, "timeout_message": message}
                raise InstrumentError(f"Digital IO: nilai tidak mencapai {p['wait_value']} dalam "
                                      f"{p['wait_timeout_ms']} ms (terakhir terbaca {value}).")
            time.sleep(0.02)
        return {"kind": "bit" if action == "read_bit" else "port", "port": p["port"], "value": value, "numeric": None}

    # ---------------------------------------------------------------- API untuk program utama
    def _budget(self, mode, p):
        t = self.devices[mode]["timeout_ms"]
        if mode == "dmm":
            return t * (3 + p["samples"]) + p["delay_ms"] + 1500
        if mode == "psu":
            return t * 8 + p["settle_ms"] + 1500
        return t * 4 + (p["wait_timeout_ms"] if p["wait"] else 0) + 1000

    def measure_group(self, group):
        """Jalankan sebuah Data instrumen; selalu mengembalikan InstResult (tidak pernah melempar)."""
        mode = group.get("mode")
        try:
            p = normalize_inst(mode, group.get("instrument"))
            label = DEVICE_LABELS[mode]
            if mode == "psu" and p["action"] == "on":
                if p.get("_invalid"):
                    shown = ", ".join(f"{k}={v}" for k, v in p["_invalid"].items())
                    return InstResult(False, "ERR", None, "Parameter power supply tidak valid di config.json "
                                      f"({shown}). Perbaiki di Edit Program; output TIDAK dinyalakan.", p["popup"])
                problem = psu_limit_problem(self.devices["psu"], p["voltage"], p["current_limit"])
                if problem:
                    return InstResult(False, "ERR", None, problem, p["popup"])
            force = mode == "psu" and p["action"] == "off"  # aksi OFF tidak boleh ditolak "masih sibuk"
            self._note_start(mode)
            ok, raw = self.run(lambda: self._exec(mode, p), self._budget(mode, p), label, force=force)
            self._note_result(mode, p, ok, raw)
            if not ok:
                if mode == "psu" and p["action"] == "on":
                    self._queue_emergency_off()  # pekerjaan ON yang macet/dibatalkan: OFF menyusul begitu worker bebas
                elif mode == "psu" and p["action"] == "off" and self.psu_on:
                    if self._was_aborted(raw):
                        self._queue_emergency_off()  # dibatalkan operator: OFF tetap berjalan, bukan alarm
                    else:
                        self._set_psu_alert(f"OUTPUT POWER SUPPLY MUNGKIN MASIH ON: Output OFF gagal ({raw}). MATIKAN MANUAL.")
                return InstResult(False, "ERR", None, str(raw), p["popup"])
            text = format_inst_value(mode, p, raw)
            if mode == "dio" and p["action"] == "read_bit":  # r18: penilaian baca bit (teks selalu nilai sebenarnya)
                if raw.get("timeout_message"):
                    return InstResult(False, text, None, raw["timeout_message"], p["popup"])
                if p["expect"] != "" and raw["value"] != int(p["expect"]):
                    return InstResult(False, text, None, p["error"].strip() or DEFAULT_INST["dio"]["error"], p["popup"])
            numeric = raw.get("numeric")
            if numeric is not None and mode in ("dmm", "psu"):
                try:
                    lo, hi = parse_limit(p["min"]), parse_limit(p["max"])
                except ValueError:
                    return InstResult(False, text, numeric, f"Batas Min/Max {label.lower()} bukan angka.", p["popup"])
                if (lo is not None and numeric < lo) or (hi is not None and numeric > hi):
                    lo_text = f"{lo:g}" if lo is not None else "-"
                    hi_text = f"{hi:g}" if hi is not None else "-"
                    message = p["error"].strip() or f"Nilai {text} di luar batas ({lo_text} .. {hi_text})."
                    return InstResult(False, text, numeric, message, p["popup"])
            return InstResult(True, text, numeric, "", p["popup"])
        except Exception as exc:  # jaring pengaman terakhir
            return InstResult(False, "ERR", None, f"Kesalahan tak terduga saat mengukur: {exc}", False)

    def _shutdown_job(self):
        """(thread kerja) OFF power supply + reset output DIO sesuai opsi; return daftar masalah."""
        msgs = []
        psu = self._instruments.get("psu")
        want_off = self.devices["psu"]["off_on_stop"] or self.devices["simulate"]
        if want_off and (psu is not None or self.psu_on):
            try:
                self._psu_off_job()
            except Exception as exc:
                msgs.append(f"Power supply: gagal mematikan output ({exc}). MATIKAN MANUAL.")
                self._set_psu_alert("OUTPUT POWER SUPPLY MUNGKIN MASIH ON: perintah OFF gagal. MATIKAN MANUAL.")
        dio = self._instruments.get("dio")
        if dio is not None and self.devices["dio"]["reset_on_stop"]:
            try:
                dio.reset_outputs()
            except Exception as exc:
                msgs.append(f"Digital IO: gagal reset output ({exc}).")
        return msgs

    def _shutdown_direct(self):
        """Dipanggil saat pengukuran sedang berjalan (mis. aboutToQuit lewat logoff/shutdown Windows): OFF langsung
        diantre ke worker TANPA event loop bersarang, lalu ditunggu beberapa detik."""
        done, box = threading.Event(), []

        def job():
            try:
                box.append(self._shutdown_job())
            except Exception as exc:
                box.append([f"Penutupan perangkat gagal: {exc}"])
            finally:
                done.set()
        if not self._worker.isRunning():
            self._worker.start()
        self._worker.submit(0, job)
        if not done.wait(self._shutdown_budget() / 1000.0 + 8.0):
            return ["Penutupan perangkat tidak selesai tepat waktu. Power supply mungkin masih ON: matikan manual."]
        return box[0]

    def shutdown(self, reason):
        """Matikan output PSU / reset output DIO sesuai opsi. Return daftar pesan masalah (kosong = aman)."""
        if not self.needs_shutdown():
            return []
        if self._running_loop:
            self.abort_wait()
            problems = self._shutdown_direct()
        else:
            problems = []
            # Pekerjaan yang ditinggalkan (mis. Stop saat mengukur) masih bisa berjalan: beri waktu ekstra, lalu OFF dikirim.
            budget = self._shutdown_budget() + (10000 if self._abandoned else 0)
            ok, value = self.run(self._shutdown_job, budget, "Penutupan perangkat", force=True)
            if ok:
                problems.extend(value)
            else:
                problems.append(f"{value} Power supply mungkin masih ON: matikan manual." if self.psu_on else str(value))
        if "dio" in self._touched and self.devices["dio"]["reset_on_stop"]:  # reset_outputs = perintah, bukan pembacaan
            if any(str(m).startswith("Digital IO") for m in problems):
                self.status["dio"]["error"] = "gagal reset output"
            else:
                for table in ("out", "pout"):
                    for key in self.status["dio"][table]:
                        self.status["dio"][table][key] = 0
        self.status_changed.emit()
        self.log.add("SIS", "..", f"penutupan aman ({reason}): " + ("OK" if not problems else "; ".join(problems)))
        return problems

    def _shutdown_budget(self):
        return 2 * self.devices["psu"]["timeout_ms"] + 2 * self.devices["dio"]["timeout_ms"] + 1000

    # ---------------------------------------------------------------- alat untuk dialog
    def test_device(self, kind, dev, simulate, visa_dll=None):
        """Tes koneksi memakai pengaturan di form (belum disimpan). Return (ok, pesan)."""
        dev = normalize_devices({kind: dev})[kind]
        label = DEVICE_LABELS[kind]

        def job():
            if simulate:
                inst = {"dmm": SimDmm, "psu": SimPsu, "dio": SimDio}[kind](dev, self.log)
            else:
                if not dev["enabled"]:
                    raise InstrumentError(f"{label} belum diaktifkan: centang Aktif dulu.")
                inst = self._make_real(kind, dev, visa_dll)
            try:
                return inst.identify()
            finally:
                inst.close()

        ok, value = self.run(job, dev["timeout_ms"] * 3 + 1500, label)
        return ok, (f"Tersambung: {value}" if ok else str(value))

    def reset_visa(self, devices=None, psu_off_ok=False):
        """Reset koneksi VISA (tombol "Reset VISA"). Urutan, per instrumen VISA (34450A, E36231A):
        0) Bila output power supply ON: hanya dengan izin (psu_off_ok) output dimatikan DULU (aturan keselamatan program);
           tanpa izin tidak ada yang disentuh dan hasilnya {"refused": "psu_on"}.
        1) tutup semua sesi VISA program; 2) buka sesi baru; 3) DEVICE CLEAR (inst.clear()); 4) *CLS; 5) *IDN? (hubungkan ulang);
        6) tutup sesi uji. *RST TIDAK PERNAH dikirim. Digital IO (Contec) bukan VISA: tidak diproses.
        Return (ok, hasil): hasil = daftar {"kind","label","ok","message"} atau {"refused": ...}."""
        devs = normalize_devices(devices) if devices is not None else self.devices
        simulate = devs["simulate"]
        psu_active = self.psu_on or (self._instruments.get("psu") is not None and getattr(self._instruments["psu"], "output_on", False))
        if psu_active and not psu_off_ok:
            return False, {"refused": "psu_on"}
        kinds = [k for k in ("dmm", "psu") if simulate or devs[k]["enabled"]]

        def job():
            results = []
            self._close_all()  # PSU yang masih ON dimatikan lebih dulu (izin sudah ada), lalu semua sesi ditutup
            self.log.add("SIS", "..", "Reset VISA: semua sesi program ditutup")
            for kind in kinds:
                label, dev, steps = DEVICE_LABELS[kind], devs[kind], []
                try:
                    if simulate:
                        self.log.add(kind.upper(), ">>", "[SIM] device clear")
                        self.log.add(kind.upper(), ">>", "[SIM] *CLS")
                        results.append({"kind": kind, "label": label, "ok": True,
                                        "message": "Simulasi: sesi ditutup, device clear dan *CLS (tiruan) OK; tidak ada perangkat nyata."})
                        continue
                    transport = self._make_transport(kind, dev, devs["visa_dll"])  # sesi baru
                    try:
                        clear_note = "device clear OK"
                        clear = getattr(transport, "clear", None)
                        if clear is not None:  # urutan: sesi baru -> device clear -> *CLS -> *IDN?
                            try:
                                clear()
                            except Exception as exc:
                                clear_note = f"device clear GAGAL ({exc}); koneksi tetap jalan"
                                self.log.add("SIS", "!!", f"{label}: {clear_note}")
                        inst = VisaDmm(dev, transport) if kind == "dmm" else VisaPsu(dev, transport)
                        inst.prepare()  # *CLS
                        ident = inst.identify()
                    finally:
                        transport.close()
                    results.append({"kind": kind, "label": label, "ok": True,
                                    "message": f"Terhubung ulang: {ident}. {clear_note}; *CLS OK; sesi uji ditutup."})
                except Exception as exc:
                    results.append({"kind": kind, "label": label, "ok": False, "message": with_advice(str(exc))})
            if not simulate and devs["dio"]["enabled"]:
                results.append({"kind": "dio", "label": DEVICE_LABELS["dio"], "ok": True,
                                "message": "Digital IO (Contec) bukan VISA: tidak diproses."})
            return results

        budget = sum(2 * devs[k]["timeout_ms"] * 6 + 3000 for k in kinds) + 2 * devs["psu"]["timeout_ms"] + 3000
        ok, value = self.run(job, budget, "Reset koneksi VISA", force=True)
        if not ok:
            return False, [{"kind": "-", "label": "Reset VISA", "ok": False, "message": with_advice(str(value))}]
        self._touched.clear()
        self.status["psu"].update(known=False, v=None, i=None, error="")
        self.status_changed.emit()
        return all(r["ok"] for r in value), value

    def find_resources(self, visa_dll=None):
        """Cari perangkat VISA. Return (ok, daftar atau pesan error)."""
        path = self.devices["visa_dll"] if visa_dll is None else visa_dll
        ok, value = self.run(lambda: list_visa_resources(path, self.log), 10000, "Pencarian VISA")
        if ok and not value:
            return False, ("Tidak ada perangkat VISA ditemukan. Periksa kabel USB dan driver. Untuk 34450A: antarmuka USB "
                           "bisa tertulis Disabled dari pabrik: aktifkan lewat menu I/O di panel depan. Perangkat yang "
                           "sedang dipakai aplikasi lain juga tidak muncul.")
        return ok, value

    def _stop_worker(self):
        try:
            if self._worker.isRunning():
                self._worker.submit(0, self._close_all)
                self._worker.stop()
                if not self._worker.wait(1500):
                    self.log.add("SIS", "!!", "thread perangkat belum berhenti dalam 1,5 detik (mungkin macet di panggilan VISA)")
        except RuntimeError:
            pass

    def close(self):
        self.shutdown("tutup program")
        self._stop_worker()
