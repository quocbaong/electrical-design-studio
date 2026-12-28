"""Revision diff engine for Power Load Schedule workbooks (TNCOF-compatible)."""
from __future__ import annotations

import math
import re
from datetime import datetime
from pathlib import Path
from typing import Any

from openpyxl import load_workbook

from excel_mcp.design_workbook import as_number, as_text, normalize

# Editable input columns on TNCOF schedule (1-based Excel column letters)
INPUT_COLUMNS = {
    "name": (3, "D"),          # Tên tải
    "power": (4, "E"),         # P đặt (kW)
    "load_type": (5, "F"),     # Loại tải (3-DB, 3-M, 1-L, 1-SO...)
    "power_factor": (7, "H"),  # Cosφ
    "qty": (8, "I"),           # Số lượng
    "material": (20, "U"),     # Vật liệu Cu/Al
    "length_m": (21, "V"),     # Chiều dài cáp (m)
}

# Auto-calculated result columns watched after recalculation
WATCHED_CALC_COLUMNS = {
    "cb": (14, "O", "CB"),
    "wire_size": (17, "R", "Tiết diện"),
    "cable": (18, "S", "Cáp"),
}


def _cell(row: list[Any], idx: int) -> Any:
    return row[idx] if idx < len(row) else None


def _is_formula(val: Any) -> bool:
    return isinstance(val, str) and val.strip().startswith("=")


def _strip_circuit_suffix(cid: str) -> str:
    """Strip trailing spare/duty tags like '(SP)', '(DUTY)', '(STANDBY)' for flexible matching."""
    return re.sub(r"\s*\((?:sp|spare|duty|standby|dp|dự phòng)\)\s*$", "", normalize(cid))


def _is_header_row(row: list[Any]) -> bool:
    a, b, c = _cell(row, 0), _cell(row, 1), _cell(row, 2)
    if not as_text(b):
        return False
    if isinstance(a, (int, float)) and not isinstance(a, bool):
        return True
    if as_text(a).isdigit():
        return True
    return as_text(c) == ""


def _values_differ(old_val: Any, new_val: Any) -> bool:
    if new_val is None or (isinstance(new_val, str) and new_val.strip() == ""):
        return False
    n_old = as_number(old_val)
    n_new = as_number(new_val)
    if n_old is not None and n_new is not None:
        return not math.isclose(n_old, n_new, rel_tol=1e-6, abs_tol=1e-6)
    return as_text(old_val) != as_text(new_val)


def _fmt_val(val: Any) -> str:
    n = as_number(val)
    if n is not None:
        return f"{n:g}"
    txt = as_text(val)
    return txt if txt else "(trống)"


def read_incoming_tncof_records(path: str, sheet_name: str | None = None) -> dict[str, Any]:
    """Read feeder records from an incoming Excel file (.xlsx/.xlsm) if it follows TNCOF layout."""
    source = Path(path).expanduser().resolve()
    if not source.is_file():
        raise FileNotFoundError(f"Không tìm thấy file: {source}")

    wb = load_workbook(source, read_only=True, data_only=True, keep_links=False)
    try:
        target_sheets = []
        if sheet_name and sheet_name in wb.sheetnames:
            target_sheets = [wb[sheet_name]]
        else:
            for ws in wb:
                if ws.sheet_state != "visible":
                    continue
                b10 = normalize(ws["B10"].value)
                c10 = normalize(ws["C10"].value)
                if b10 in {"from", "từ"} and c10 in {"to", "đến"}:
                    target_sheets.append(ws)
            if not target_sheets:
                target_sheets = [wb.active]

        records: list[dict[str, Any]] = []
        recognized_tncof = False
        preview_rows: list[list[Any]] = []

        for ws in target_sheets:
            b10 = normalize(ws["B10"].value)
            c10 = normalize(ws["C10"].value)
            is_tncof = b10 in {"from", "từ"} and c10 in {"to", "đến"}
            if is_tncof:
                recognized_tncof = True
                for row in ws.iter_rows(min_row=11, max_col=22, values_only=True):
                    vals = list(row)
                    panel = as_text(_cell(vals, 1))
                    cid = as_text(_cell(vals, 2))
                    if not panel or not cid or _is_header_row(vals):
                        continue
                    if normalize(cid) in {"to", "đến", "total", "tổng", "tong"}:
                        continue
                    records.append({
                        "panel": panel,
                        "circuit_id": cid,
                        "name": as_text(_cell(vals, 3)),
                        "power": as_number(_cell(vals, 4)),
                        "load_type": as_text(_cell(vals, 5)),
                        "power_factor": as_number(_cell(vals, 7)),
                        "qty": as_number(_cell(vals, 8)),
                        "material": as_text(_cell(vals, 20)),
                        "length_m": as_number(_cell(vals, 21)),
                    })
            else:
                for row in ws.iter_rows(min_row=1, max_row=200, max_col=20, values_only=True):
                    vals = [as_text(v) if not isinstance(v, (int, float)) else v for v in row]
                    if any(v not in (None, "") for v in vals):
                        preview_rows.append(vals)

        return {
            "recognized_tncof": recognized_tncof,
            "records": records,
            "preview_rows": preview_rows,
            "sheet": target_sheets[0].title if target_sheets else "",
        }
    finally:
        wb.close()


def _aggregate_duplicate_records(incoming_records: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """Deterministically sum power when multiple sub-component rows share the same (panel, circuit_id)."""
    grouped: dict[tuple[str, str], dict[str, Any]] = {}
    counts: dict[tuple[str, str], int] = {}
    order: list[tuple[str, str]] = []
    for rec in incoming_records:
        panel = as_text(rec.get("panel"))
        cid = as_text(rec.get("circuit_id"))
        if not cid:
            continue
        key = (normalize(panel), normalize(cid))
        p_num = as_number(rec.get("power"))
        if key not in grouped:
            copy_rec = dict(rec)
            copy_rec["power"] = p_num if p_num is not None else rec.get("power")
            grouped[key] = copy_rec
            counts[key] = 1
            order.append(key)
        else:
            prev = grouped[key]
            prev_p = as_number(prev.get("power"))
            if p_num is not None and as_text(rec.get("action")).upper() != "DELETE":
                prev["power"] = round((prev_p or 0.0) + p_num, 4)
            counts[key] += 1
            if as_text(rec.get("action")).upper() == "DELETE":
                prev["action"] = "DELETE"
            if counts[key] > 1 and not prev.get("_merged_name"):
                # Keep short parent equipment label when summing sub-components (e.g. AHU fan + heater)
                cid_upper = cid.upper()
                if "AHU" in cid_upper:
                    prev["name"] = "AHU"
                prev["_merged_name"] = True
    result = []
    for k in order:
        item = grouped[k]
        item.pop("_merged_name", None)
        result.append(item)
    return result


def compute_revision_plan(
    base_values: list[list[Any]],
    base_formulas: list[list[Any]],
    incoming_records: list[dict[str, Any]],
    start_row: int = 1,
    rev_tag: str | None = None,
    detect_deletions: bool = True,
) -> dict[str, Any]:
    """Compare incoming feeder records against the base schedule while protecting all formulas."""
    tag = rev_tag or datetime.now().strftime("Rev %d/%m")
    incoming_records = _aggregate_duplicate_records(incoming_records)

    base_index: dict[tuple[str, str], dict[str, Any]] = {}
    circuit_index: dict[str, list[dict[str, Any]]] = {}
    panel_last_row: dict[str, int] = {}
    panel_display: dict[str, str] = {}

    for idx, row_vals in enumerate(base_values):
        excel_row = start_row + idx
        row_fmls = base_formulas[idx] if idx < len(base_formulas) else []
        panel = as_text(_cell(row_vals, 1))
        cid = as_text(_cell(row_vals, 2))
        if not panel:
            continue
        p_key = normalize(panel)
        if p_key not in panel_display:
            panel_display[p_key] = panel
        if _is_header_row(row_vals):
            panel_last_row.setdefault(p_key, excel_row)
            continue
        if not cid or normalize(cid) in {"to", "đến", "total", "tổng", "tong"}:
            continue
        c_key = normalize(cid)
        panel_last_row[p_key] = excel_row
        entry_obj = {
            "row": excel_row,
            "panel": panel,
            "circuit_id": cid,
            "values": row_vals,
            "formulas": row_fmls,
        }
        base_index[(p_key, c_key)] = entry_obj
        circuit_index.setdefault(c_key, []).append(entry_obj)
        stripped = _strip_circuit_suffix(cid)
        if stripped and stripped != c_key:
            circuit_index.setdefault(stripped, []).append(entry_obj)

    updates: list[dict[str, Any]] = []
    additions: list[dict[str, Any]] = []
    deletions: list[dict[str, Any]] = []
    skipped_formulas: list[dict[str, Any]] = []

    seen_keys: set[tuple[str, str]] = set()
    touched_panels: set[str] = set()

    for rec in incoming_records:
        panel = as_text(rec.get("panel"))
        cid = as_text(rec.get("circuit_id"))
        action = as_text(rec.get("action")).upper()
        if not cid:
            continue
        c_key = normalize(cid)
        matched_entry = None
        if panel:
            key = (normalize(panel), c_key)
            touched_panels.add(key[0])
            matched_entry = base_index.get(key)
        if matched_entry is None:
            candidates = circuit_index.get(c_key) or circuit_index.get(_strip_circuit_suffix(cid)) or []
            if len(candidates) == 1:
                matched_entry = candidates[0]
                key = (normalize(matched_entry["panel"]), normalize(matched_entry["circuit_id"]))
            elif not panel:
                continue

        if action == "DELETE":
            if matched_entry is not None:
                entry = matched_entry
                old_p = _fmt_val(_cell(entry["values"], 4))
                deletions.append({
                    "row": entry["row"],
                    "panel": entry["panel"],
                    "circuit_id": entry["circuit_id"],
                    "old_power": old_p,
                    "note": f"[{tag}] DELETED (P cũ: {old_p} kW)",
                })
                seen_keys.add(key)
            continue

        if matched_entry is not None:
            seen_keys.add(key)
            entry = matched_entry
            row_num = entry["row"]
            for field, (col_idx, col_letter) in INPUT_COLUMNS.items():
                if field not in rec or rec[field] is None or rec[field] == "":
                    continue
                new_val = rec[field]
                old_val = _cell(entry["values"], col_idx)
                old_fml = _cell(entry["formulas"], col_idx)
                if _is_formula(old_fml):
                    if _values_differ(old_val, new_val):
                        skipped_formulas.append({
                            "cell": f"{col_letter}{row_num}",
                            "formula": old_fml,
                            "panel": entry["panel"],
                            "circuit_id": entry["circuit_id"],
                        })
                    continue
                if _values_differ(old_val, new_val):
                    updates.append({
                        "row": row_num,
                        "col": col_letter,
                        "cell": f"{col_letter}{row_num}",
                        "panel": entry["panel"],
                        "circuit_id": entry["circuit_id"],
                        "field": field,
                        "old_val": old_val,
                        "new_val": new_val,
                        "note": f"[{tag}] Cũ: {_fmt_val(old_val)} -> Mới: {_fmt_val(new_val)}",
                    })
        else:
            p_key = key[0]
            if p_key in panel_last_row:
                additions.append({
                    "panel": panel_display.get(p_key, panel),
                    "panel_key": p_key,
                    "after_row": panel_last_row[p_key],
                    "record": rec,
                    "note": f"[{tag}] NEW LOAD: {as_text(rec.get('name')) or cid}",
                })

    if detect_deletions and touched_panels:
        for key, entry in base_index.items():
            if key[0] in touched_panels and key not in seen_keys:
                old_p_num = as_number(_cell(entry["values"], 4))
                # Do not mark already-zeroed loads as newly deleted
                if old_p_num is not None and old_p_num == 0:
                    continue
                old_fml_e = _cell(entry["formulas"], 4)
                if _is_formula(old_fml_e):
                    skipped_formulas.append({
                        "cell": f"E{entry['row']}",
                        "formula": old_fml_e,
                        "panel": entry["panel"],
                        "circuit_id": entry["circuit_id"],
                    })
                    continue
                old_p = _fmt_val(_cell(entry["values"], 4))
                deletions.append({
                    "row": entry["row"],
                    "panel": entry["panel"],
                    "circuit_id": entry["circuit_id"],
                    "old_power": old_p,
                    "note": f"[{tag}] DELETED (P cũ: {old_p} kW)",
                })

    return {
        "rev_tag": tag,
        "updates": updates,
        "additions": additions,
        "deletions": deletions,
        "skipped_formulas": skipped_formulas,
    }


def diff_post_calc(
    pre_values: list[list[Any]],
    post_values: list[list[Any]],
    start_row: int = 1,
    rev_tag: str | None = None,
) -> dict[str, Any]:
    """Compare pre- vs post-recalculation values on CB/Cable columns (O, R, S)."""
    tag = rev_tag or datetime.now().strftime("Rev %d/%m")
    calc_marks: list[dict[str, Any]] = []
    changed_panels: set[str] = set()

    # Map rows by (panel, circuit_id) to stay resilient even if rows were inserted
    def _index(rows):
        out = {}
        for idx, r in enumerate(rows):
            panel = as_text(_cell(r, 1))
            cid = as_text(_cell(r, 2))
            if not panel:
                continue
            key = (normalize(panel), normalize(cid))
            out[key] = (start_row + idx, panel, r)
        return out

    pre_map = _index(pre_values)
    post_map = _index(post_values)

    for key, (post_row, panel, post_r) in post_map.items():
        if key not in pre_map:
            continue
        _, _, pre_r = pre_map[key]
        for _, (col_idx, col_letter, label) in WATCHED_CALC_COLUMNS.items():
            old_v = _cell(pre_r, col_idx)
            new_v = _cell(post_r, col_idx)
            if _values_differ(old_v, new_v):
                changed_panels.add(panel)
                calc_marks.append({
                    "cell": f"{col_letter}{post_row}",
                    "panel": panel,
                    "label": label,
                    "old_val": old_v,
                    "new_val": new_v,
                    "note": f"[{tag} Auto-Calc] {label} đổi: {_fmt_val(old_v)} -> {_fmt_val(new_v)}",
                })

    return {
        "calc_marks": calc_marks,
        "changed_panels": sorted(changed_panels),
    }

