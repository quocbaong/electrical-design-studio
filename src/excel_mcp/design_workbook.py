"""Workbook adapters for the single-line design view."""
from __future__ import annotations

import math
import os
import re
import tempfile
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill

THREE_PHASES = ("RYB", "RYBN")
PHASES = ("R", "Y", "B", *THREE_PHASES)
FEEDER_COLUMNS = {
    2: "id", 3: "name", 5: "phase", 6: "load_type", 7: "power", 8: "voltage",
    9: "power_factor", 12: "group", 13: "demand", 14: "current_r", 15: "current_y",
    16: "current_b", 17: "current_3p", 18: "current", 24: "breaker_type",
    26: "icu", 28: "breaker", 29: "cable", 30: "block", 31: "starter",
    32: "wire_type", 33: "wire_size",
}
CABINET_CELLS = {
    "C5": "name", "C6": "description", "C7": "place", "C8": "incoming", "C9": "form",
    "C10": "ip", "G11": "voltage", "J5": "ks", "J10": "main_icu", "J12": "main_type",
    "J13": "main_in", "J14": "incoming_option", "Y5": "mba_kva", "Y7": "main_length",
}
NUMBER_FIELDS = {"power", "voltage", "power_factor", "demand", "current_r", "current_y",
                 "current_b", "current_3p", "current"}


def as_text(value):
    return "" if value is None else str(value).strip()


def as_number(value):
    if value in (None, ""):
        return None
    try:
        result = float(str(value).replace(",", "."))
        return result if math.isfinite(result) else None
    except ValueError:
        return None


def normalize(value):
    return as_text(value).casefold()


def valid_load(value):
    return re.match(r"^[13](?:-|$)", as_text(value)) is not None


def _schedule_cabinets(sheet, warnings):
    cabinets = {}
    for index, row in enumerate(sheet.iter_rows(min_row=11, max_col=34), start=11):
        _, origin, destination, description, power, load_type, voltage, factor, _, _, _, demand, _, current, breaker, icu, *rest = row
        if not (as_text(origin.value) and as_text(destination.value) and valid_load(load_type.value)):
            continue
        errors = [cell.column_letter for cell in row if cell.data_type == "e"]
        relevant = set(errors) & {"B", "C", "D", "E", "F", "G", "H", "L", "N", "O", "P", "S"}
        if relevant:
            warnings.append(f"{sheet.title}!{index}: ô lỗi {', '.join(sorted(relevant))}.")
        source, target = as_text(origin.value), as_text(destination.value)
        cabinet = cabinets.setdefault(source, {
            "name": source, "sheet": sheet.title, "voltage": "", "loads": [], "rccbs": {},
        })
        phase = "RYB" if as_text(load_type.value).startswith("3") else ""
        cabinet["loads"].append({
            "id": target, "name": as_text(description.value), "source_row": index,
            "phase": phase, "load_type": as_text(load_type.value), "power": as_number(power.value),
            "voltage": as_number(voltage.value), "power_factor": as_number(factor.value),
            "demand": as_number(demand.value), "current": as_number(current.value),
            "breaker": as_text(breaker.value), "icu": as_text(icu.value), "cable": as_text(rest[2].value),
        })
        if phase and not cabinet["voltage"] and as_number(voltage.value):
            cabinet["voltage"] = f"{as_number(voltage.value):g} V"
    return list(cabinets.values())


def _cabinet_sheet(sheet):
    cabinet = {key: as_text(sheet[address].value) for address, key in CABINET_CELLS.items()}
    if not cabinet["voltage"]:
        line = as_number(sheet["C11"].value)
        phase = as_number(sheet["C12"].value)
        cabinet["voltage"] = f"{line:g}/{phase:g} V" if line and phase else f"{line:g} V" if line else ""
    cabinet.update(name=cabinet["name"] or sheet.title, sheet=sheet.title,
                   isc=as_text(sheet["Y12"].value), loads=[], rccbs={})
    for index, row in enumerate(sheet.iter_rows(min_row=18, max_col=max(FEEDER_COLUMNS), values_only=True), start=18):
        if not as_text(row[1]):
            continue
        if normalize(row[23]) == "rccb":
            cabinet["rccbs"][as_text(row[1])] = {
                "TAG1": as_text(row[25]), "TAG2": as_text(row[26]), "TAG3": as_text(row[27]),
                "BLK": as_text(row[29]) or "RCCB",
            }
            continue
        load = {key: (as_number if key in NUMBER_FIELDS else as_text)(row[column - 1])
                for column, key in FEEDER_COLUMNS.items()}
        cabinet["loads"].append({**load, "source_row": index})
    return cabinet


def parse_tncof_panel_rows(rows_data, sheet_name="", header_row=None):
    """Parse TNCOF multi-panel rows (A..AH) into a single SLD cabinet dict with auto phase balancing."""
    def _cell(vals, idx):
        return vals[idx] if idx < len(vals) else None

    def _clean_multiline(val):
        return " / ".join(part.strip() for part in as_text(val).splitlines() if part.strip())

    def _is_header(vals):
        a, b, c = _cell(vals, 0), _cell(vals, 1), _cell(vals, 2)
        if not as_text(b):
            return False
        if isinstance(a, (int, float)) and not isinstance(a, bool):
            return True
        if as_text(a).isdigit():
            return True
        return as_text(c) == ""

    def _format_num(val):
        num = as_number(val)
        return f"{num:g}" if num is not None else as_text(val)

    normalized_rows = []
    for idx, item in enumerate(rows_data):
        if isinstance(item, dict):
            normalized_rows.append({
                "row": item.get("row", idx + 1),
                "values": list(item.get("values") or []),
                "strikethrough": bool(item.get("strikethrough", False)),
                "is_red_marked": bool(item.get("is_red_marked", False)),
            })
        else:
            normalized_rows.append({
                "row": idx + 1,
                "values": list(item),
                "strikethrough": False,
                "is_red_marked": False,
            })

    if not normalized_rows:
        raise ValueError("Vùng chọn đang trống. Hãy bôi đen 1 tủ điện trên Excel.")

    detected_header = header_row
    feeder_rows = normalized_rows
    if detected_header is None and _is_header(normalized_rows[0]["values"]):
        detected_header = normalized_rows[0]
        feeder_rows = normalized_rows[1:]

    cabinet_name = ""
    description = ""
    ks = ""
    main_in = ""
    main_icu = ""
    main_type = "MCCB-3P"
    isc = ""
    voltage = "400/230 V"

    if detected_header:
        hv = detected_header["values"] if isinstance(detected_header, dict) else list(detected_header)
        cabinet_name = _clean_multiline(_cell(hv, 1))
        description = _clean_multiline(_cell(hv, 3))
        ks = _format_num(_cell(hv, 9))
        main_in_num = as_number(_cell(hv, 14))
        main_in = f"{main_in_num:g} A" if main_in_num is not None else as_text(_cell(hv, 14))
        main_icu_num = as_number(_cell(hv, 15))
        main_icu = f"{main_icu_num:g} kA" if main_icu_num is not None else as_text(_cell(hv, 15))
        isc_num = as_number(_cell(hv, 33))
        isc = f"{isc_num:g} kA" if isc_num is not None else as_text(_cell(hv, 33))
        src_type = as_text(_cell(hv, 5))
        if src_type.startswith("1"):
            voltage = "230 V"
            poles = "2P"
        else:
            voltage = "400/230 V"
            poles = "3P"
        if main_in_num is not None:
            if main_in_num >= 1600:
                main_type = f"ACB-{poles}"
            elif main_in_num >= 100:
                main_type = f"MCCB-{poles}"
            else:
                main_type = f"MCB-{poles}"

    warnings = []
    loads = []
    phase_currents = {"R": 0.0, "Y": 0.0, "B": 0.0}

    for item in feeder_rows:
        vals = item["values"]
        row_num = item["row"]
        if item["strikethrough"]:
            continue
        origin = _clean_multiline(_cell(vals, 1))
        cid = _clean_multiline(_cell(vals, 2))
        name = _clean_multiline(_cell(vals, 3))
        load_type = as_text(_cell(vals, 5)).upper()

        if not cid and not name:
            continue
        if normalize(cid) in {"total", "tổng", "tong", "to", "đến"} or normalize(name) in {"total", "tổng", "tong"}:
            continue
        if _is_header(vals) and origin and cabinet_name and origin.casefold() != cabinet_name.casefold():
            # Stop if selection accidentally spilled into the next cabinet header
            break
        if not cabinet_name and origin:
            cabinet_name = origin

        power = as_number(_cell(vals, 4))
        demand = as_number(_cell(vals, 11))
        if power == 0 and (demand is None or demand == 0) and "SPARE" not in name.upper() and "DỰ PHÒNG" not in name.upper():
            continue

        volt = as_number(_cell(vals, 6))
        cosphi = as_number(_cell(vals, 7))
        itt = as_number(_cell(vals, 13))
        cb_num = as_number(_cell(vals, 14))
        icu_num = as_number(_cell(vals, 15))
        wire_size = _format_num(_cell(vals, 17))
        cable_raw = _clean_multiline(_cell(vals, 18))
        cables_per_phase = as_number(_cell(vals, 19))

        if load_type.startswith("3") or (volt is not None and volt >= 350):
            phase = "RYB"
            if volt is None:
                volt = 380.0
        else:
            phase = min(("R", "Y", "B"), key=lambda p: phase_currents[p])
            phase_currents[phase] += itt if itt is not None and itt > 0 else (power or 0.0)
            if volt is None:
                volt = 220.0

        if cb_num is not None:
            if cb_num >= 100:
                breaker_type = "MCCB"
                block = "CB"
                icu = f"{icu_num:g} kA" if icu_num is not None else "25 kA"
            elif load_type == "1-SO":
                breaker_type = "RCBO"
                block = "RCBO"
                icu = "30mA"
            else:
                breaker_type = "MCB"
                block = "CB"
                icu = f"{icu_num:g} kA" if icu_num is not None else "10 kA"
            breaker = f"{cb_num:g}A"
        else:
            breaker_type = "MCB"
            block = "CB"
            breaker = as_text(_cell(vals, 14))
            icu = f"{icu_num:g} kA" if icu_num is not None else ""
            warnings.append(f"Dòng {row_num} ({cid or name}): thiếu dòng CB (cột O).")

        cable = cable_raw
        if cables_per_phase is not None and cables_per_phase > 1 and cable:
            prefix = f"{cables_per_phase:g}x"
            if not cable.lower().startswith(prefix.lower()):
                cable = f"{prefix}({cable})"
        if not cable:
            warnings.append(f"Dòng {row_num} ({cid or name}): thiếu thông số cáp (cột S).")

        wire_type = "Dây đơn" if "x1c" in cable.lower() else ("Dây CO" if cable else "")

        cur_r = itt if phase == "R" else 0.0
        cur_y = itt if phase == "Y" else 0.0
        cur_b = itt if phase == "B" else 0.0
        cur_3p = itt if phase in THREE_PHASES else 0.0

        def _r(val):
            return round(val, 4) if val is not None else None

        loads.append({
            "id": cid or f"L{len(loads) + 1}",
            "name": name or cid or f"LOAD {len(loads) + 1}",
            "source_row": row_num,
            "phase": phase,
            "load_type": load_type,
            "power": _r(power) if power is not None else 0.0,
            "voltage": _r(volt),
            "power_factor": _r(cosphi) if cosphi is not None else 0.85,
            "demand": _r(demand) if demand is not None else (_r(power) if power is not None else 0.0),
            "current": _r(itt),
            "current_r": _r(cur_r),
            "current_y": _r(cur_y),
            "current_b": _r(cur_b),
            "current_3p": _r(cur_3p),
            "breaker_type": breaker_type,
            "breaker": breaker,
            "icu": icu,
            "block": block,
            "cable": cable,
            "wire_type": wire_type,
            "wire_size": wire_size,
            "group": "",
            "starter": "NONE",
            "is_changed": bool(item["is_red_marked"]),
        })

    if not loads:
        raise ValueError("Không tìm thấy lộ nhánh hợp lệ nào trong vùng đã chọn.")

    final_name = cabinet_name or "TU-MOI"
    cabinet = {
        "panel_uid": final_name.upper(),
        "name": final_name,
        "sheet": sheet_name,
        "description": description,
        "place": "",
        "incoming": "",
        "voltage": voltage,
        "form": "2B",
        "ip": "42",
        "ks": ks or "0.8",
        "main_type": main_type,
        "main_in": main_in,
        "main_icu": main_icu,
        "mba_kva": "",
        "main_length": "",
        "isc": isc,
        "incoming_option": "NONE",
        "rccbs": {},
        "loads": loads,
    }
    return {"cabinet": cabinet, "warnings": warnings}


def read_design(path):
    """Read only recognized, visible design sheets and cached Excel values."""
    source = Path(path).resolve()
    if source.suffix.lower() not in (".xlsx", ".xlsm"):
        raise ValueError("Chọn workbook định dạng .xlsx hoặc .xlsm.")
    cabinets, warnings = [], []
    workbook = load_workbook(source, read_only=True, data_only=True, keep_links=False)
    try:
        for sheet in workbook:
            if sheet.sheet_state != "visible":
                continue
            source_header, target_header = (normalize(sheet[cell].value) for cell in ("B10", "C10"))
            if source_header in {"from", "từ"} and target_header in {"to", "đến"}:
                cabinets.extend(_schedule_cabinets(sheet, warnings))
            elif normalize(sheet["B17"].value) in {"mã lộ", "ma lo"}:
                cabinets.append(_cabinet_sheet(sheet))
    finally:
        workbook.close()
    if not cabinets:
        raise ValueError("Workbook chưa có bảng Từ/Đến hoặc sheet tủ với tiêu đề Mã lộ tại B17.")
    return {"source": str(source), "cabinets": cabinets, "warnings": warnings}


def sample_design():
    cabinets = [{
        "name": name, "description": "LIGHTING & POWER", "place": "OFFICE",
        "incoming": "FROM DB-LP", "voltage": "400/230 V", "form": "2B", "ip": "31",
        "ks": "0.800", "main_type": "MCB-3P", "main_in": "250 A", "main_icu": "15 kA",
        "mba_kva": "1000", "main_length": "50.0", "isc": "12.73 kA", "incoming_option": "NONE", "rccbs": {},
        "loads": [
            {"id": "L1", "name": "LIGHTING", "phase": "Y", "power": 1, "voltage": 230,
             "power_factor": 0.95, "breaker_type": "MCB", "breaker": "16A", "block": "CB", "icu": "15 kA",
             "cable": "3x1C-1.5mm² Cu/PVC", "wire_type": "Dây đơn", "wire_size": "1.5", "starter": "NONE"},
            {"id": "S1", "name": "SOCKET", "phase": "R", "power": 2, "voltage": 230,
             "power_factor": 0.9, "breaker_type": "RCBO", "breaker": "16A", "block": "RCBO", "icu": "30 mA",
             "cable": "3C-2.5mm² Cu/PVC/PVC", "wire_type": "Dây CO", "wire_size": "2.5", "starter": "NONE"},
            {"id": "M1", "name": "MOTOR", "phase": "RYB", "power": 5, "voltage": 400,
             "power_factor": 0.85, "breaker_type": "MCCB", "breaker": "25A", "block": "CB", "icu": "15 kA",
             "cable": "4C-4mm² Cu/XLPE/PVC", "wire_type": "Dây CO", "wire_size": "4", "starter": "NONE"},
        ],
    } for name in ("DB-OFF", "DB-OFF (2)", "DB-OFF (3)", "DB-OFF (4)")]
    return {"source": "", "warnings": [], "cabinets": cabinets}


def _set_cell(sheet, row, column, value):
    cell = sheet.cell(row, column, value)
    if isinstance(value, str):
        cell.data_type = "s"
    return cell


def write_design(path, design):
    """Export a new workbook using the cabinet layout, without altering the source."""
    target = Path(path).resolve()
    if target.suffix.lower() != ".xlsx":
        raise ValueError("Chọn tên file xuất có đuôi .xlsx.")
    if design.get("source") and target == Path(design["source"]).resolve():
        raise ValueError("Chọn tên khác để giữ nguyên workbook nguồn.")
    if not design.get("cabinets"):
        raise ValueError("Thêm ít nhất một tủ trước khi xuất.")
    workbook = Workbook()
    workbook.remove(workbook.active)
    temp_path = None
    try:
        for cabinet in design["cabinets"]:
            name = re.sub(r'[\\/*?:\[\]]', "_", as_text(cabinet.get("name"))).strip("'")[:31] or "Tu"
            base, index = name, 2
            while name.casefold() in {title.casefold() for title in workbook.sheetnames}:
                suffix = f"_{index}"
                name = base[:31 - len(suffix)] + suffix
                index += 1
            sheet = workbook.create_sheet(name)
            sheet["A1"] = "BẢNG THÔNG TIN TỦ ĐIỆN VÀ PHỤ TẢI"
            for address, field in CABINET_CELLS.items():
                cell = sheet[address]
                _set_cell(sheet, cell.row, cell.column, as_text(cabinet.get(field)))
            _set_cell(sheet, 12, 25, as_text(cabinet.get("isc")))
            headers = {
                1: "STT", 2: "Mã lộ", 3: "Tên thiết bị", 5: "Pha", 6: "Loại tải", 7: "P đặt (kW)",
                8: "Điện áp (V)", 9: "Cosφ", 12: "Nhóm RCCB", 13: "Ptt (kW)", 14: "I R (A)",
                15: "I Y (A)", 16: "I B (A)", 17: "I 3 pha (A)", 18: "Itt (A)", 24: "Loại CB",
                26: "Icu", 28: "In CB", 29: "Cáp", 30: "Block", 31: "Khởi động",
                32: "Loại dây", 33: "Tiết diện",
            }
            for column, label in headers.items():
                cell = sheet.cell(17, column, label)
                cell.fill = PatternFill("solid", fgColor="0D6652")
                cell.font = Font(color="FFFFFF", bold=True)
                sheet.column_dimensions[cell.column_letter].width = 34 if column in {3, 29} else 15
            row = 18
            for group, rccb in cabinet.get("rccbs", {}).items():
                for column, value in {2: group, 24: "RCCB", 26: rccb.get("TAG1"), 27: rccb.get("TAG2"),
                                      28: rccb.get("TAG3"), 30: rccb.get("BLK")}.items():
                    _set_cell(sheet, row, column, as_text(value))
                row += 1
            for number, load in enumerate(cabinet.get("loads", []), start=1):
                sheet.cell(row, 1, number)
                for column, key in FEEDER_COLUMNS.items():
                    value = load.get(key)
                    _set_cell(sheet, row, column, (as_number if key in NUMBER_FIELDS else as_text)(value))
                row += 1
            sheet.freeze_panes = "D18"
        with tempfile.NamedTemporaryFile(dir=target.parent, suffix=".xlsx", delete=False) as temporary:
            temp_path = Path(temporary.name)
        workbook.save(temp_path)
        os.replace(temp_path, target)
    finally:
        workbook.close()
        if temp_path is not None:
            temp_path.unlink(missing_ok=True)
    return target
