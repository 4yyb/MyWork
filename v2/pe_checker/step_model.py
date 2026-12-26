"""PE Checker v2 - modul step_model (kode dipindah apa adanya dari PE_Checker_v2.py r16)."""
import os
import json
from pathlib import Path
from openpyxl import load_workbook
from .config import EXCEL_MSG_FOUND_NG, EXCEL_MSG_NOTFOUND_NG, INSTRUMENT_MODES, normalize_auto, normalize_inst, DIO_OPTIONAL_DEFAULTS
from .ui_widgets import MAX_GROUPS, MAX_STEPS

def _clamp_int(value, default=1, lo=1, hi=9999):
    try:
        number = int(value)
    except (TypeError, ValueError):
        number = default
    return max(lo, min(hi, number))


_SHEET_CACHE = {}


def workbook_sheetnames(path):
    """(daftar nama sheet, pesan_error) sebuah .xlsx; di-cache per path + waktu ubah."""
    try:
        text = str(path)
        key = (text, os.stat(text).st_mtime_ns)
    except (OSError, ValueError):
        return [], "File tidak dapat dibaca."
    if key not in _SHEET_CACHE:
        try:
            wb = load_workbook(text, read_only=True, data_only=True)
            try:
                _SHEET_CACHE[key] = (list(wb.sheetnames), "")
            finally:
                wb.close()
        except Exception as exc:
            _SHEET_CACHE[key] = ([], str(exc) or "File Excel tidak dapat dibaca.")
    return _SHEET_CACHE[key]


def default_group(j):
    return {
        "name": f"Data {j + 1}", "start": 1, "length": 1, "mode": "length",
        "excel_enabled": False, "xlsx_path": "", "xlsx_column": "G", "xlsx_match_chars": 8,
        "xlsx_sheet_mode": "specific", "xlsx_sheet_name": "Sheet1",
        "excel_error": EXCEL_MSG_FOUND_NG, "excel_popup": False,
        "char_enabled": False, "char_start": 1, "char_length": 3, "char_expected": "ABC",
        "char_error": "Format karakter barcode tidak sesuai.", "char_popup": False,
        "unique": False, "unique_error": "Barcode sudah pernah digunakan.", "unique_popup": False,
        "judge_ok": "OK", "judge_ng": "NG",
        "inst": {k: normalize_inst(k, {}) for k in INSTRUMENT_MODES},
    }


MAX_TABLE_COLS = 40   # batas jumlah kolom Data di tabel utama (tata letak Excel)


MSG_STYLE_NORMAL = "background: #F1F5F9; border: 2px solid #64748B; font-size: 20px; font-weight: bold; padding: 10px;"
MSG_STYLE_NG = "background: #FEE2E2; border: 3px solid #B91C1C; color: #7F1D1D; font-size: 20px; font-weight: bold; padding: 10px;"


def create_items(config):
    """Data Create: daftar global {id, name, value, hide_choice}. Tidak ada kunci = daftar kosong (config lama)."""
    raw = config.get("create_data") if isinstance(config, dict) else None
    out, seen = [], set()
    for i, it in enumerate(raw if isinstance(raw, list) else []):
        if not isinstance(it, dict):
            continue
        cid = str(it.get("id") or f"c{i + 1}").strip() or f"c{i + 1}"
        if cid in seen:
            continue
        seen.add(cid)
        out.append({"id": cid, "name": str(it.get("name", "")).strip(), "value": str(it.get("value", "")),
                    "hide_choice": it.get("hide_choice") is True})
    return out


def table_layout(config):
    """Tata letak tabel utama: judul kolom custom dan jumlah kolom Data. Tanpa kunci = tabel bawaan."""
    raw = config.get("table_layout") if isinstance(config, dict) else None
    raw = raw if isinstance(raw, dict) else {}
    titles = raw.get("titles") if isinstance(raw.get("titles"), dict) else {}
    try:
        cols = int(raw.get("cols", 0))
    except (TypeError, ValueError):
        cols = 0
    return {"titles": {str(k): str(v) for k, v in titles.items() if str(v).strip()}, "cols": max(0, min(cols, MAX_TABLE_COLS))}


def norm_cells(raw):
    """Isi kolom tabel per Step: {"<nomor kolom Data>": kunci sumber atau "" (kosong)}. Kunci lain/rusak dibuang."""
    out = {}
    if isinstance(raw, dict):
        for k, v in raw.items():
            if str(k).isdigit() and 1 <= int(k) <= MAX_TABLE_COLS and isinstance(v, str):
                out[str(int(k))] = v.strip()
    return out


def step_hidden(step):
    """Step disembunyikan dari tabel utama (tetap dijalankan). HANYA Step Instrumen otomatis; selain itu diabaikan."""
    return isinstance(step, dict) and step.get("hidden") is True and step.get("input_type") == "instrument"


def group_hidden(step, group):
    """Kolom Data disembunyikan dari tabel utama (tetap dijalankan). Hanya Data instrumen di Step Instrumen."""
    return (isinstance(step, dict) and isinstance(group, dict) and step.get("input_type") == "instrument"
            and group.get("hidden") is True and group.get("mode") in INSTRUMENT_MODES)


def group_modes(kind):
    """Mode pengambilan yang valid untuk jenis step ini."""
    if kind == "instrument":
        return list(INSTRUMENT_MODES)
    return ["length", "all"] + (["operator_name"] if kind == "operator" else []) + list(INSTRUMENT_MODES)


def normalize_group(g, j, kind):
    """Nilai kontrol sebuah Data (sama dengan yang dibuat widget versi lama dari config)."""
    if not isinstance(g, dict):
        g = {}
    found = g.get("excel_found_result", "ng")
    found = found if found in ("ng", "ok") else "ng"
    err = g.get("excel_error", EXCEL_MSG_NOTFOUND_NG if found == "ok" else EXCEL_MSG_FOUND_NG)
    cur = str(err).strip()
    if found == "ok" and cur in ("", EXCEL_MSG_FOUND_NG):
        err = EXCEL_MSG_NOTFOUND_NG
    elif found == "ng" and cur in ("", EXCEL_MSG_NOTFOUND_NG):
        err = EXCEL_MSG_FOUND_NG
    modes = group_modes(kind)
    fallback = "dmm" if kind == "instrument" else "length"
    mode = g.get("mode", fallback)
    mode = mode if mode in modes else fallback
    inst_src = g.get("inst") if isinstance(g.get("inst"), dict) else {}
    insts = {k: normalize_inst(k, inst_src.get(k)) for k in INSTRUMENT_MODES}
    if mode in INSTRUMENT_MODES and isinstance(g.get("instrument"), dict):
        insts[mode] = normalize_inst(mode, g["instrument"])
    path = str(g.get("xlsx_path", ""))
    sheet = g.get("xlsx_sheet_name", "Sheet1")
    if not sheet:
        # Kombo nama sheet versi lama memilih sheet pertama file jika nama kosong.
        names = []
        try:
            if path.strip() and Path(path.strip()).is_file():
                names = workbook_sheetnames(path.strip())[0]
        except (OSError, ValueError):
            pass
        sheet = names[0] if names else ""
    sheet_mode = g.get("xlsx_sheet_mode", "specific")
    legacy_expected = g.get("expected", g.get("xlsx_required_prefix", ""))
    legacy_char = bool(g.get("validate", False) and g.get("source", "text") == "text" and legacy_expected)
    legacy_prefix = bool(g.get("xlsx_required_prefix", ""))
    return {
        "name": str(g.get("name", f"Data {j + 1}")), "mode": mode,
        "start": _clamp_int(g.get("start", 1)), "length": _clamp_int(g.get("length", 1)),
        "excel_enabled": bool(g.get("excel_enabled", g.get("validate", False) and g.get("source") == "excel")),
        "xlsx_path": path.strip(),
        "xlsx_column": str(g.get("xlsx_column", "G")).strip().upper(),
        "xlsx_match_chars": _clamp_int(g.get("xlsx_match_chars", 8), 8),
        "xlsx_sheet_mode": sheet_mode if sheet_mode in ("specific", "all") else "specific",
        "xlsx_sheet_name": str(sheet).strip(),
        "excel_error": str(err), "excel_popup": bool(g.get("excel_popup", False)),
        "excel_found_result": found,
        "char_enabled": bool(g.get("char_enabled", legacy_char or legacy_prefix)),
        "char_start": _clamp_int(g.get("char_start", 1)),
        "char_length": _clamp_int(g.get("char_length", len(legacy_expected) if legacy_expected else 3), 3),
        "char_expected": str(g.get("char_expected", legacy_expected)),
        "char_error": str(g.get("char_error", "Format karakter barcode tidak sesuai.")),
        "char_popup": bool(g.get("char_popup", False)),
        "unique": bool(g.get("unique", False)),
        "unique_error": str(g.get("unique_error", "Barcode sudah pernah digunakan.")),
        "unique_popup": bool(g.get("unique_popup", False)),
        "judge_ok": str(g.get("judge_ok", "OK")), "judge_ng": str(g.get("judge_ng", "NG")),
        "inst": insts,
        "hidden": g.get("hidden") is True and kind == "instrument" and mode in INSTRUMENT_MODES,  # sembunyikan kolom
        "hide_choice": g.get("hide_choice") is True,  # sembunyikan dari DAFTAR PILIHAN (editor tabel dan CSV); tetap dijalankan
    }


def normalize_step(raw, index):
    if not isinstance(raw, dict):
        raw = {}
    kind = raw.get("input_type", "barcode")
    kind = kind if kind in ("operator", "barcode", "instrument") else "operator"
    groups = raw.get("groups", [])
    groups = groups if isinstance(groups, list) else []
    return {
        "name_before": str(raw.get("name_before", "")), "name_after": str(raw.get("name_after", "")),
        "message_before": str(raw.get("message_before", "")), "input_type": kind,
        "hidden": raw.get("hidden") is True and kind == "instrument",  # sembunyikan baris (hanya Step Instrumen)
        "lock": raw.get("lock") is True and kind in ("operator", "barcode"),  # r19: scan pertama diingat sampai Stop/tutup
        "cells": norm_cells(raw.get("cells")),
        "on_ng": raw.get("on_ng") if raw.get("on_ng") in ("end", "retry") else "",  # "" = belum diatur (ikut ng_mode global lama / Ulangi)
        "groups": [normalize_group(g, j, kind) for j, g in enumerate(groups[:MAX_GROUPS])],
        "auto": normalize_auto(raw.get("auto")),
    }


def default_step(index):
    return normalize_step({"name_before": f"Step {index + 1}", "name_after": f"Step {index + 1} selesai",
                           "input_type": "barcode", "groups": []}, index)


def export_group(g):
    """Bentuk akhir sebuah Data di config.json (sama dengan versi lama; kunci "instrument" hanya untuk mode instrumen)."""
    out = _export_group_base(g)
    if g.get("hidden"):
        out["hidden"] = True  # hanya ditulis bila aktif: config lama tidak berubah
    if g.get("hide_choice"):
        out["hide_choice"] = True
    if g["mode"] in INSTRUMENT_MODES:
        out["instrument"] = {k: v for k, v in json.loads(json.dumps(g["inst"][g["mode"]])).items() if k != "_invalid"}
        if g["mode"] == "dio":  # kunci r18 hanya ditulis bila bukan bawaan: config lama tidak berubah
            for key, default in DIO_OPTIONAL_DEFAULTS.items():
                if out["instrument"].get(key) == default:
                    out["instrument"].pop(key, None)
    return out


def _export_group_base(g):
    return {
        "name": g["name"].strip() or "Data", "mode": g["mode"],
        "start": g["start"], "length": g["length"],
        "excel_enabled": g["excel_enabled"], "xlsx_path": g["xlsx_path"].strip(),
        "xlsx_column": g["xlsx_column"].strip().upper(), "xlsx_match_chars": g["xlsx_match_chars"],
        "xlsx_sheet_mode": g["xlsx_sheet_mode"], "xlsx_sheet_name": g["xlsx_sheet_name"].strip(),
        "excel_error": g["excel_error"], "excel_popup": g["excel_popup"],
        "excel_found_result": g["excel_found_result"] or "ng",
        "char_enabled": g["char_enabled"], "char_start": g["char_start"], "char_length": g["char_length"],
        "char_expected": g["char_expected"], "char_error": g["char_error"], "char_popup": g["char_popup"],
        "unique": g["unique"], "unique_error": g["unique_error"], "unique_popup": g["unique_popup"],
        "judge_ok": g["judge_ok"].strip() or "OK", "judge_ng": g["judge_ng"].strip() or "NG",
    }


def truncation_info(raw_steps):
    """Daftar catatan data yang akan terpotong (batas tetap seperti versi lama)."""
    notes = []
    if not isinstance(raw_steps, list):
        return notes
    if len(raw_steps) > MAX_STEPS:
        notes.append(f"{len(raw_steps) - MAX_STEPS} step terakhir (batas {MAX_STEPS} step)")
    for i, step in enumerate(raw_steps[:MAX_STEPS], start=1):
        groups = step.get("groups") if isinstance(step, dict) else None
        if isinstance(groups, list) and len(groups) > MAX_GROUPS:
            notes.append(f"{len(groups) - MAX_GROUPS} Data pada Step {i} (batas {MAX_GROUPS} Data per step)")
    return notes


def repolish(widget):
    widget.style().unpolish(widget)
    widget.style().polish(widget)
    widget.update()
