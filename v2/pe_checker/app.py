"""PE Checker v2 - modul app (kode dipindah apa adanya dari PE_Checker_v2.py r16)."""
import sys
from pathlib import Path
from PySide6.QtWidgets import QApplication
from .config import APP_DIR, APP_VERSION, DEVICE_LABELS, InstrumentError
from .instruments import arm_exit_watchdog, CdioApi, CommLog, InstrumentHub, VisaError, VisaTransport, _exc_text, open_visa_manager, program_bitness, visa_diagnosis_text
from .ui_widgets import MAIN_QSS
from .ui_main import BarcodeApp

def run_selftest(out_path, visa_dll=""):
    """Pemeriksa mandiri tanpa jendela (PE_Checker_v2.exe --selftest [--visa-dll=PATH]): memeriksa komponen pyvisa
    dan backend IVI di dalam exe, simulator, serta pesan jika runtime VISA / driver Contec tidak ada.
    GAGAL jika pyvisa atau backend IVI tidak bisa diimpor. Hasil ditulis ke selftest.txt di folder program."""
    lines, ok_all = [], True

    def log(text):
        lines.append(text)
    log(f"{APP_VERSION}; program {program_bitness()}-bit; frozen={bool(getattr(sys, 'frozen', False))}")
    # (a) pyvisa dan semua submodul yang dibutuhkan backend IVI harus ada di dalam exe
    try:
        import pyvisa
        try:
            from importlib import metadata
            version = metadata.version("pyvisa")
        except Exception:
            version = f"unknown (metadata tidak terbundel; __version__={getattr(pyvisa, '__version__', '?')})"
        log(f"(a) pyvisa terimpor, versi {version}.")
    except Exception as exc:
        log(f"GAGAL (a): pyvisa tidak bisa diimpor:\n{_exc_text(exc)}")
        ok_all = False
    import importlib
    for module in ("pyvisa.highlevel", "pyvisa.ctwrapper", "pyvisa.ctwrapper.functions", "pyvisa.ctwrapper.highlevel",
                   "pyvisa.resources", "pyvisa.rname", "pyvisa.constants", "pyvisa.errors", "pyvisa.attributes",
                   "pyvisa.events", "pyvisa.util", "typing_extensions"):
        try:
            importlib.import_module(module)
        except Exception as exc:
            log(f"GAGAL: submodul {module} tidak bisa diimpor: {exc}")
            ok_all = False
    # (b) backend IVI
    try:
        from pyvisa import highlevel
        backends = highlevel.list_backends()
        cls = highlevel.get_wrapper_class("ivi")
        log(f"(b) backend IVI terimpor: {cls.__module__}.{cls.__name__}; list_backends()={backends}")
        if "ivi" not in backends:
            log("GAGAL (b): 'ivi' tidak ada di list_backends().")
            ok_all = False
    except Exception as exc:
        log(f"GAGAL (b): backend IVI tidak bisa diimpor:\n{_exc_text(exc)}")
        ok_all = False
    try:
        importlib.import_module("pyvisa_py")
        log("Catatan: pyvisa_py ada di program (tidak dipakai).")
    except Exception:
        log("pyvisa_py tidak terbundel (sesuai rancangan; program hanya memakai backend IVI).")
    # (c) runtime VISA di PC ini
    visa_found = False
    try:
        manager = open_visa_manager(visa_dll)
        visa_found = True
        found = [str(r) for r in manager.list_resources()]
        log(f"(c) Runtime VISA dimuat; {len(found)} perangkat terlihat: {found}")
        if found:
            try:
                transport = VisaTransport("Selftest", "SELF", found[0], 3000, CommLog(), visa_dll)
                log(f"    *IDN? dari {found[0]}: {transport.query('*IDN?')}")
                transport.close()
            except InstrumentError as exc:
                log(f"    *IDN? gagal: {exc}")
    except VisaError as exc:
        log(f"(c/{exc.kind}) {exc}")
        if exc.kind in ("pyvisa_import", "ivi_backend"):
            ok_all = False
    except Exception as exc:
        log(f"Kesalahan tak terduga saat memeriksa VISA: {_exc_text(exc)}")
        ok_all = False
    log("Diagnosis lengkap:\n" + visa_diagnosis_text(visa_dll))
    hub = InstrumentHub()
    hub.configure({"simulate": True, "psu": {"max_v": 12, "max_i": 2}})
    expected = {"dmm": ("5.012 V", {"function": "dcv"}), "psu": ("5.000 V", {"action": "on", "voltage": 5, "current_limit": 0.5}),
                "dio": ("1", {"action": "read_bit", "bit": 0})}
    hub.measure_group({"mode": "dio", "instrument": {"action": "write_bit", "bit": 0, "value": 1}})
    for mode, (want, params) in expected.items():
        result = hub.measure_group({"mode": mode, "instrument": params})
        good = result.ok and result.text == want
        ok_all = ok_all and good
        log(f"Simulasi {DEVICE_LABELS[mode]}: {result.text} ({'OK' if good else 'GAGAL: ' + result.message})")
    hub.shutdown("selftest")
    hub.close()
    try:
        CdioApi()
        log("CDIO.dll berhasil dimuat (driver Contec terpasang).")
    except InstrumentError as exc:
        log(f"Driver Contec: {exc}")
    log("SELFTEST " + ("OK" if ok_all else "GAGAL") + ("" if visa_found else " (runtime VISA tidak dimuat di PC ini; itu bukan kegagalan selftest)"))
    try:
        Path(out_path).write_text("\n".join(lines) + "\n", encoding="utf-8")
    except OSError:
        pass
    return 0 if ok_all else 1


def main():
    app = QApplication(sys.argv)
    app.aboutToQuit.connect(lambda: arm_exit_watchdog(6.0))  # r18: tidak ada proses PE_Checker tertinggal setelah keluar
    if "--selftest" in sys.argv:
        dll_arg = next((a.split("=", 1)[1] for a in sys.argv if a.startswith("--visa-dll=")), "")
        sys.exit(run_selftest(APP_DIR / "selftest.txt", dll_arg))
    app.setStyleSheet(MAIN_QSS)
    window = BarcodeApp()
    window.show()
    sys.exit(app.exec())
