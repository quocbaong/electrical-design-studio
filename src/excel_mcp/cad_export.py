"""Pass design data to the existing AutoLISP renderer through Windows COM."""
from __future__ import annotations

import math
import re
import tempfile
import time
from pathlib import Path

from excel_mcp.design_workbook import PHASES, THREE_PHASES, as_number, as_text


META_FIELDS = {
    "CAB_NAME": "name", "CAB_DESC": "description", "PLACE": "place", "FROM": "incoming",
    "FORM": "form", "IP": "ip", "VOLTAGE": "voltage", "ISC": "isc", "KS": "ks",
    "MAIN_ICU": "main_icu", "MAIN_TYPE": "main_type", "MAIN_IN": "main_in",
    "INCOMING_OPT": "incoming_option",
}


def _with_unit(value, unit):
    text = as_text(value)
    numeric = as_number(value)
    return f"{numeric:g} {unit}" if numeric is not None else text


def _feeder(cabinet_name, load):
    identity = as_text(load.get("id"))
    name = as_text(load.get("name"))
    phase = as_text(load.get("phase")).upper()
    label = f"{cabinet_name} / {identity or name or 'lộ mới'}"
    if not (identity and name):
        raise ValueError(f"{label}: nhập mã lộ và tên thiết bị.")
    if phase not in PHASES:
        raise ValueError(f"{label}: chọn pha R, Y, B, RYB hoặc RYBN trước khi vẽ.")
    power = as_number(load.get("power"))
    demand = as_number(load.get("demand"))
    if power is None and demand is None:
        raise ValueError(f"{label}: nhập công suất đặt hoặc công suất tính toán.")
    if demand is None:
        demand = power
    current = as_number(load.get("current"))
    existing_current = {key: as_number(load.get(field)) for key, field in
                        (("IR", "current_r"), ("IY", "current_y"), ("IB", "current_b"), ("I3P", "current_3p"))}
    three_phase = phase in THREE_PHASES
    phase_key = "I3P" if three_phase else f"I{phase}"
    if current is None:
        current = existing_current[phase_key]
    if current is None and demand == 0:
        current = 0
    if current is None:
        voltage = as_number(load.get("voltage"))
        factor = as_number(load.get("power_factor"))
        if not voltage or voltage <= 0 or factor is None or not 0 < factor <= 1:
            raise ValueError(f"{label}: nhập dòng tính toán, hoặc điện áp và Cosφ hợp lệ.")
        current = demand * 1000 / (voltage * factor * (math.sqrt(3) if three_phase else 1))
    if current < 0 or demand < 0 or (power is not None and power < 0):
        raise ValueError(f"{label}: công suất và dòng điện phải từ 0 trở lên.")
    # A single-phase load belongs to the phase currently selected in the editor.
    currents = dict.fromkeys(existing_current, 0)
    currents[phase_key] = current
    breaker_type = as_text(load.get("breaker_type")).upper()
    poles = {"RYB": "3P", "RYBN": "4P"}.get(phase, "1P")
    tag_type = breaker_type if not breaker_type or re.search(r"\dP$", breaker_type) else f"{breaker_type}-{poles}"
    block = as_text(load.get("block")) or ("RCBO" if breaker_type.startswith("RCBO") else "CB")
    return {
        "ID": identity, "EQUIP": name, "PHA": phase, "PDAT": power if power is not None else 0,
        "PTT": demand, **currents, "GROUP": as_text(load.get("group")),
        "TAG1": _with_unit(load.get("icu"), "kA"), "TAG2": tag_type,
        "TAG3": _with_unit(load.get("breaker"), "A"), "CABLE": as_text(load.get("cable")),
        "BLK": block, "STARTER": as_text(load.get("starter")) or "NONE",
        "CHANGED": 1 if load.get("is_changed") else 0,
    }


def drawing_data(cabinets, unit_mode):
    """Build the associations consumed by sld:draw-cabinet."""
    if unit_mode not in {"A", "KW"} or not cabinets:
        raise ValueError("Chọn ít nhất một tủ và đơn vị hiển thị A hoặc kW.")
    result = []
    for cabinet in cabinets:
        name = as_text(cabinet.get("name"))
        if not name or not cabinet.get("loads"):
            raise ValueError(f"{name or 'Tủ mới'}: nhập tên tủ và ít nhất một lộ.")
        feeders = [_feeder(name, load) for load in cabinet["loads"]]
        meta = {key: as_text(cabinet.get(field)) for key, field in META_FIELDS.items()}
        meta["PANEL_UID"] = as_text(cabinet.get("panel_uid")) or name.upper()
        ks = as_number(cabinet.get("ks"))
        power = sum(load["PDAT"] for load in feeders) * ks if ks and ks > 0 else sum(load["PTT"] for load in feeders)
        meta["PCAL"] = f"{power:.2f}"
        meta["MAIN_NOTE"] = ""
        rccbs = cabinet.get("rccbs", {})
        for feeder in feeders:
            group = feeder["GROUP"]
            if group and group not in rccbs:
                raise ValueError(f"{name} / {feeder['ID']}: nhóm RCCB {group} chưa có thông số.")
        result.append({"META": meta, "RCCBS": rccbs, "FEEDERS": feeders})
    return {"UNITMODE": unit_mode, "CABINETS": result}


def _lisp_string(value):
    safe = str(value).replace("\r", " ").replace("\n", " ").replace("\x00", "")
    return '"' + safe.replace("\\", "\\\\").replace('"', '\\"') + '"'


def _lisp_data(value):
    if isinstance(value, dict):
        pairs = (f"({_lisp_string(key)} . {_lisp_data(item)})" for key, item in value.items())
        return "(" + " ".join(pairs) + ")"
    if isinstance(value, list):
        return "(" + " ".join(map(_lisp_data, value)) + ")"
    if isinstance(value, (int, float)):
        return f"{value:.8f}".rstrip("0").rstrip(".") or "0"
    return _lisp_string(value)


def _autocad_app():
    import winreg
    from pywintypes import com_error
    from win32com.client import Dispatch, GetActiveObject

    prog_id = "AutoCAD.Application"
    try:
        return GetActiveObject(prog_id)
    except com_error as exc:
        if exc.hresult == -2147221005:  # CO_E_CLASSSTRING
            # Some installations register only versioned ProgIDs.
            root = winreg.HKEY_CLASSES_ROOT
            names = (winreg.EnumKey(root, i) for i in range(winreg.QueryInfoKey(root)[0]))
            versions = [name for name in names if re.fullmatch(r"AutoCAD\.Application\.\d+(?:\.\d+)?", name, re.I)]
            versions.sort(key=lambda name: tuple(map(int, name.split(".")[2:])), reverse=True)
            for name in versions:
                try:
                    return GetActiveObject(name)
                except com_error:
                    continue
            if versions:
                prog_id = versions[0]
    try:
        return Dispatch(prog_id)
    except com_error as exc:
        raise RuntimeError("Không kết nối được AutoCAD. Mở AutoCAD và một bản vẽ DWG rồi thử lại.") from exc


def _ready_document(app):
    from pywintypes import com_error

    deadline = time.monotonic() + 10
    created = False
    doc = None
    while True:
        try:
            if doc is None:
                app.Visible = True
                try:
                    doc = app.ActiveDocument
                except (AttributeError, com_error):
                    doc = None
                if doc is None:
                    documents = app.Documents
                    if documents.Count != 0:
                        raise AttributeError("AutoCAD.ActiveDocument")
                    # Never repeat Add if AutoCAD accepted it but lost the response.
                    created = True
                    doc = documents.Add()
            if doc.GetVariable("CMDACTIVE"):
                raise RuntimeError("Kết thúc lệnh đang chạy trong AutoCAD rồi thử lại.")
            return doc
        except (AttributeError, com_error) as exc:
            if created and doc is None:
                raise RuntimeError("Không tạo được bản vẽ. Mở một bản vẽ DWG trong AutoCAD rồi thử lại.") from exc
            if time.monotonic() >= deadline:
                raise RuntimeError("AutoCAD chưa sẵn sàng. Đóng hộp thoại và mở bản vẽ DWG rồi thử lại.") from exc
        time.sleep(0.25)


def send_drawing(cabinets, unit_mode, lisp_path):
    data = drawing_data(cabinets, unit_mode)
    if not lisp_path.is_file():
        raise FileNotFoundError(f"Thiếu bộ vẽ AutoCAD: {lisp_path}")

    import pythoncom

    pythoncom.CoInitialize()
    payload = None
    try:
        app = _autocad_app()
        doc = _ready_document(app)
        with tempfile.NamedTemporaryFile(mode="w", encoding="utf-8", suffix=".sld-data", delete=False) as file:
            payload = Path(file.name)
            file.write(_lisp_data(data))
        renderer = _lisp_string(lisp_path.as_posix())
        data_file = _lisp_string(payload.as_posix())
        doc.SendCommand(f"(progn (load {renderer}) (sld:draw-data-file {data_file}))\n")
    except Exception:
        if payload is not None:
            payload.unlink(missing_ok=True)
        raise
    finally:
        pythoncom.CoUninitialize()
    return f"Đã gửi {len(cabinets)} tủ sang AutoCAD (tủ đã có sẽ tự cập nhật tại chỗ; tủ mới chọn điểm đặt)."
