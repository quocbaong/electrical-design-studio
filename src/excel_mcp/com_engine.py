"""COM automation engine for Microsoft Excel and WPS Spreadsheets, with openpyxl fallback."""

from __future__ import annotations

import datetime as dt
import os
from pathlib import Path
from typing import Any

import openpyxl
import pythoncom
import win32com.client

EXCEL_PROGID = "Excel.Application"
WPS_PROGIDS = ("KET.Application", "et.Application")


def _with_com(fn):
    """Run a callable with COM initialized on the current thread."""
    pythoncom.CoInitialize()
    try:
        return fn()
    finally:
        pythoncom.CoUninitialize()


def _try_get_active(progid: str) -> Any | None:
    try:
        return win32com.client.GetActiveObject(progid)
    except Exception:
        return None


def _try_dispatch(progid: str) -> Any | None:
    try:
        app = win32com.client.Dispatch(progid)
        app.Visible = True
        return app
    except Exception:
        return None


def _detect_running() -> dict[str, Any]:
    """Return active COM application instances for MS Excel and WPS."""
    excel_app = _try_get_active(EXCEL_PROGID)
    wps_app = None
    wps_progid = None
    for pid in WPS_PROGIDS:
        wps_app = _try_get_active(pid)
        if wps_app is not None:
            wps_progid = pid
            break
    return {
        "excel": excel_app,
        "wps": wps_app,
        "wps_progid": wps_progid,
    }


def _resolve_app(engine: str = "auto", start_if_needed: bool = False) -> tuple[str, Any]:
    """Resolve target COM application ('excel' or 'wps')."""
    eng = (engine or "auto").lower().strip()
    running = _detect_running()

    if eng == "excel":
        app = running["excel"]
        if app is None and start_if_needed:
            app = _try_dispatch(EXCEL_PROGID)
        if app is None:
            raise RuntimeError("Microsoft Excel is not running. Open Excel or use excel_open_file / excel_new_workbook.")
        return "excel", app

    if eng == "wps":
        app = running["wps"]
        if app is None and start_if_needed:
            for pid in WPS_PROGIDS:
                app = _try_dispatch(pid)
                if app is not None:
                    break
        if app is None:
            raise RuntimeError("WPS Spreadsheets is not running (or not installed).")
        return "wps", app

    # auto: prefer whichever has an open workbook, else whichever is running
    candidates: list[tuple[str, Any]] = []
    if running["excel"] is not None:
        candidates.append(("excel", running["excel"]))
    if running["wps"] is not None:
        candidates.append(("wps", running["wps"]))

    for name, app in candidates:
        try:
            if app.Workbooks.Count > 0:
                return name, app
        except Exception:
            pass

    if candidates:
        return candidates[0]

    if start_if_needed:
        app = _try_dispatch(EXCEL_PROGID)
        if app is not None:
            return "excel", app
        for pid in WPS_PROGIDS:
            app = _try_dispatch(pid)
            if app is not None:
                return "wps", app

    raise RuntimeError(
        "Neither Microsoft Excel nor WPS Spreadsheets is currently running. "
        "Open a workbook or call excel_open_file / excel_new_workbook."
    )


def _resolve_workbook(app: Any, workbook_name: str | None = None) -> Any:
    import time

    workbooks = None
    last_exc: Exception | None = None
    for _ in range(5):
        try:
            workbooks = app.Workbooks
            _ = workbooks.Count
            break
        except Exception as exc:
            last_exc = exc
            time.sleep(0.25)
    if workbooks is None:
        raise RuntimeError(
            "Excel/WPS đang bận (có thể con trỏ đang sửa dở trong 1 ô hoặc đang mở hộp thoại). "
            "Hãy bấm Esc/Enter trong Excel rồi thử lại."
        ) from last_exc
    if workbooks.Count == 0:
        raise RuntimeError("No workbook is currently open in the target application.")
    if not workbook_name:
        return app.ActiveWorkbook
    target = workbook_name.lower().strip()
    for wb in workbooks:
        if wb.Name.lower() == target or str(wb.FullName).lower() == target:
            return wb
    raise RuntimeError(f"Workbook '{workbook_name}' not found among open workbooks.")


def _resolve_sheet(wb: Any, sheet_name: str | None = None) -> Any:
    if not sheet_name:
        return wb.ActiveSheet
    try:
        return wb.Worksheets(sheet_name)
    except Exception as exc:
        raise RuntimeError(f"Worksheet '{sheet_name}' not found in '{wb.Name}'.") from exc


_EXCEL_ERRORS = {
    -2146826288: "#NULL!",
    -2146826281: "#DIV/0!",
    -2146826273: "#VALUE!",
    -2146826265: "#REF!",
    -2146826259: "#NAME?",
    -2146826252: "#NUM!",
    -2146826246: "#N/A",
}


def _to_json_value(val: Any) -> Any:
    if isinstance(val, int) and val in _EXCEL_ERRORS:
        return _EXCEL_ERRORS[val]
    if val is None or isinstance(val, (bool, int, float, str)):
        return val
    if isinstance(val, (dt.datetime, dt.date)):
        return val.isoformat()
    return str(val)


def _normalize_2d(raw: Any) -> list[list[Any]]:
    if raw is None:
        return [[None]]
    if not isinstance(raw, tuple):
        return [[_to_json_value(raw)]]
    rows: list[list[Any]] = []
    for row in raw:
        if isinstance(row, tuple):
            rows.append([_to_json_value(cell) for cell in row])
        else:
            rows.append([_to_json_value(row)])
    return rows


def _hex_to_ole_color(hex_color: str) -> int:
    c = hex_color.strip().lstrip("#")
    if len(c) == 3:
        c = "".join(ch * 2 for ch in c)
    if len(c) != 6:
        raise ValueError(f"Invalid hex color '{hex_color}'. Expected #RRGGBB.")
    r = int(c[0:2], 16)
    g = int(c[2:4], 16)
    b = int(c[4:6], 16)
    return (b << 16) | (g << 8) | r


def get_engine_status(preferred_engine: str = "auto") -> dict[str, Any]:
    """Inspect running MS Excel and WPS Spreadsheets instances and active selection."""
    def _run():
        running = _detect_running()
        apps_info: dict[str, Any] = {
            "excel": {"connected": False, "workbooks": []},
            "wps": {"connected": False, "workbooks": []},
        }

        for key, app in (("excel", running["excel"]), ("wps", running["wps"])):
            if app is None:
                continue
            info: dict[str, Any] = {
                "connected": True,
                "version": str(getattr(app, "Version", "")),
                "active_workbook": None,
                "active_sheet": None,
                "selection_address": None,
                "workbooks": [],
            }
            try:
                if app.ActiveWorkbook is not None:
                    info["active_workbook"] = app.ActiveWorkbook.Name
                if app.ActiveSheet is not None:
                    info["active_sheet"] = app.ActiveSheet.Name
                if app.Selection is not None:
                    info["selection_address"] = app.Selection.Address.replace("$", "")
            except Exception:
                pass
            try:
                for wb in app.Workbooks:
                    sheets = [ws.Name for ws in wb.Worksheets]
                    info["workbooks"].append({
                        "name": wb.Name,
                        "full_name": str(wb.FullName),
                        "saved": bool(wb.Saved),
                        "sheets": sheets,
                    })
            except Exception:
                pass
            apps_info[key] = info

        active_engine = None
        if preferred_engine in ("excel", "wps") and apps_info[preferred_engine]["connected"]:
            active_engine = preferred_engine
        elif apps_info["excel"]["connected"] and apps_info["excel"]["workbooks"]:
            active_engine = "excel"
        elif apps_info["wps"]["connected"] and apps_info["wps"]["workbooks"]:
            active_engine = "wps"
        elif apps_info["excel"]["connected"]:
            active_engine = "excel"
        elif apps_info["wps"]["connected"]:
            active_engine = "wps"

        return {
            "active_engine": active_engine,
            "preferred_engine": preferred_engine,
            "excel": apps_info["excel"],
            "wps": apps_info["wps"],
        }

    return _with_com(_run)


def open_workbook(path: str, engine: str = "auto") -> dict[str, Any]:
    """Open an existing workbook in MS Excel or WPS Spreadsheets."""
    abs_path = str(Path(path).expanduser().resolve())
    if not os.path.exists(abs_path):
        raise FileNotFoundError(f"File not found: {abs_path}")

    def _run():
        eng, app = _resolve_app(engine=engine, start_if_needed=True)
        wb = app.Workbooks.Open(abs_path)
        sheets = [ws.Name for ws in wb.Worksheets]
        return {
            "engine": eng,
            "workbook": wb.Name,
            "full_name": str(wb.FullName),
            "active_sheet": wb.ActiveSheet.Name,
            "sheets": sheets,
        }

    return _with_com(_run)


def create_workbook(engine: str = "auto") -> dict[str, Any]:
    """Create a new blank workbook in MS Excel or WPS Spreadsheets."""
    def _run():
        eng, app = _resolve_app(engine=engine, start_if_needed=True)
        wb = app.Workbooks.Add()
        sheets = [ws.Name for ws in wb.Worksheets]
        return {
            "engine": eng,
            "workbook": wb.Name,
            "active_sheet": wb.ActiveSheet.Name,
            "sheets": sheets,
        }

    return _with_com(_run)


# Lightweight in-memory overlay so formatting applied via COM (AI / Quick Actions)
# shows up INSTANTLY on Tab 1 without forcing a disk save or slow COM style scans.
_LIVE_STYLE_OVERRIDES: dict[tuple[str, str], dict[tuple[int, int], dict[str, Any]]] = {}


def _record_style_override(wb_name: str, sheet_name: str, r1: int, c1: int, r2: int, c2: int, style: dict[str, Any]) -> None:
    if (r2 - r1 + 1) * (c2 - c1 + 1) > 2000:
        return
    key = (str(wb_name).lower(), str(sheet_name))
    store = _LIVE_STYLE_OVERRIDES.setdefault(key, {})
    for r in range(r1, r2 + 1):
        for c in range(c1, c2 + 1):
            cur = store.setdefault((r, c), {})
            cur.update({k: v for k, v in style.items() if v is not None})


def _apply_style_overrides(
    wb_name: str,
    sheet_name: str,
    base_r: int,
    base_c: int,
    rows_count: int,
    cols_count: int,
    bg_colors: list[list[str | None]] | None,
    font_colors: list[list[str | None]] | None,
    bold_flags: list[list[bool]] | None,
    italic_flags: list[list[bool]] | None,
):
    store = _LIVE_STYLE_OVERRIDES.get((str(wb_name).lower(), str(sheet_name)))
    if not store:
        return bg_colors, font_colors, bold_flags, italic_flags
    if bg_colors is None:
        bg_colors = [[None] * cols_count for _ in range(rows_count)]
    if font_colors is None:
        font_colors = [[None] * cols_count for _ in range(rows_count)]
    if bold_flags is None:
        bold_flags = [[False] * cols_count for _ in range(rows_count)]
    if italic_flags is None:
        italic_flags = [[False] * cols_count for _ in range(rows_count)]
    for (r, c), st in store.items():
        ri = r - base_r
        ci = c - base_c
        if 0 <= ri < rows_count and 0 <= ci < cols_count:
            if "bg" in st:
                bg_colors[ri][ci] = st["bg"]
            if "fg" in st:
                font_colors[ri][ci] = st["fg"]
            if "bold" in st:
                bold_flags[ri][ci] = bool(st["bold"])
            if "italic" in st:
                italic_flags[ri][ci] = bool(st["italic"])
    return bg_colors, font_colors, bold_flags, italic_flags


def save_workbook(
    workbook_name: str | None = None,
    save_as_path: str | None = None,
    engine: str = "auto",
) -> dict[str, Any]:
    """Save the active or named workbook."""
    def _run():
        eng, app = _resolve_app(engine=engine, start_if_needed=False)
        wb = _resolve_workbook(app, workbook_name)
        if save_as_path:
            target = str(Path(save_as_path).expanduser().resolve())
            wb.SaveAs(target)
        else:
            wb.Save()
        wb_low = str(wb.Name).lower()
        for k in [key for key in _LIVE_STYLE_OVERRIDES if key[0] == wb_low]:
            _LIVE_STYLE_OVERRIDES.pop(k, None)
        return {
            "engine": eng,
            "workbook": wb.Name,
            "full_name": str(wb.FullName),
            "saved": bool(wb.Saved),
        }

    return _with_com(_run)


def list_sheets(workbook_name: str | None = None, engine: str = "auto") -> dict[str, Any]:
    """List sheets in the target workbook."""
    def _run():
        eng, app = _resolve_app(engine=engine, start_if_needed=False)
        wb = _resolve_workbook(app, workbook_name)
        return {
            "engine": eng,
            "workbook": wb.Name,
            "active_sheet": wb.ActiveSheet.Name,
            "sheets": [ws.Name for ws in wb.Worksheets],
        }

    return _with_com(_run)


def create_sheet(name: str, workbook_name: str | None = None, engine: str = "auto") -> dict[str, Any]:
    """Add a new worksheet to the target workbook."""
    def _run():
        eng, app = _resolve_app(engine=engine, start_if_needed=False)
        wb = _resolve_workbook(app, workbook_name)
        ws = wb.Worksheets.Add(After=wb.Worksheets(wb.Worksheets.Count))
        ws.Name = name
        return {
            "engine": eng,
            "workbook": wb.Name,
            "created_sheet": ws.Name,
            "sheets": [s.Name for s in wb.Worksheets],
        }

    return _with_com(_run)


def _ole_color_to_hex(ole_val: Any) -> str | None:
    """Convert an Excel OLE BGR color integer to CSS #RRGGBB string."""
    if ole_val is None or isinstance(ole_val, bool):
        return None
    try:
        n = int(ole_val)
    except (TypeError, ValueError):
        return None
    if n < 0:
        return None
    r = n & 0xFF
    g = (n >> 8) & 0xFF
    b = (n >> 16) & 0xFF
    return f"#{r:02X}{g:02X}{b:02X}"


def _color_backup_path() -> Path:
    base = Path(os.environ.get("LOCALAPPDATA") or Path.home()) / "ElectricalDesignStudio"
    base.mkdir(parents=True, exist_ok=True)
    return base / "revision_color_backup.json"


def _load_color_backups() -> dict[str, dict[str, Any]]:
    import json

    path = _color_backup_path()
    if not path.is_file():
        return {}
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
        return data if isinstance(data, dict) else {}
    except Exception:
        return {}


def _save_color_backups(data: dict[str, dict[str, Any]]) -> None:
    import json

    path = _color_backup_path()
    path.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")


def _sheet_backup_key(wb: Any, ws: Any) -> str:
    try:
        wb_id = str(wb.FullName).replace("\\", "/").lower()
    except Exception:
        wb_id = str(wb.Name).lower()
    return f"{wb_id}|{ws.Name}"


def _load_xlsx_theme_colors(full_name: str) -> list[str]:
    """Extract the 12 Office theme colors from xl/theme/theme1.xml in OOXML order."""
    import xml.etree.ElementTree as ET
    import zipfile

    # Standard fallback Office palette (lt1, dk1, lt2, dk2, accent1..accent6, hlink, folHlink)
    default = [
        "FFFFFF", "000000", "EEECE1", "1F497D",
        "4F81BD", "C0504D", "9BBB59", "8064A2", "4BACC6", "F79646",
        "0000FF", "800080",
    ]
    order = ("lt1", "dk1", "lt2", "dk2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink", "folHlink")
    try:
        with zipfile.ZipFile(full_name, "r") as zf:
            if "xl/theme/theme1.xml" not in zf.namelist():
                return default
            root = ET.fromstring(zf.read("xl/theme/theme1.xml"))
        ns = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main"}
        scheme = root.find(".//a:clrScheme", ns)
        if scheme is None:
            return default
        colors = list(default)
        for idx, tag in enumerate(order):
            node = scheme.find(f"a:{tag}", ns)
            if node is None:
                continue
            srgb = node.find("a:srgbClr", ns)
            sysclr = node.find("a:sysClr", ns)
            if srgb is not None and srgb.attrib.get("val"):
                colors[idx] = srgb.attrib["val"].upper()
            elif sysclr is not None and sysclr.attrib.get("lastClr"):
                colors[idx] = sysclr.attrib["lastClr"].upper()
        return colors
    except Exception:
        return default


def _apply_tint(hex_rgb: str, tint: float) -> str:
    """Apply OOXML tint (-1..+1) to an RRGGBB hex string."""
    import colorsys

    r = int(hex_rgb[0:2], 16) / 255.0
    g = int(hex_rgb[2:4], 16) / 255.0
    b = int(hex_rgb[4:6], 16) / 255.0
    h, l, s = colorsys.rgb_to_hls(r, g, b)
    if tint < 0:
        l = l * (1.0 + tint)
    else:
        l = l * (1.0 - tint) + tint
    l = max(0.0, min(1.0, l))
    nr, ng, nb = colorsys.hls_to_rgb(h, l, s)
    return f"{int(round(nr * 255)):02X}{int(round(ng * 255)):02X}{int(round(nb * 255)):02X}"


def _openpyxl_color_to_hex(color_obj: Any, ignore_hex: set[str], theme_colors: list[str] | None = None) -> str | None:
    if color_obj is None:
        return None
    ctype = getattr(color_obj, "type", None)
    rgb = None
    if ctype == "rgb":
        raw = str(color_obj.rgb or "").upper()
        if len(raw) == 8:
            raw = raw[2:]
        if len(raw) == 6:
            rgb = raw
    elif ctype == "theme" and theme_colors:
        try:
            t_idx = int(color_obj.theme)
            if 0 <= t_idx < len(theme_colors):
                base = theme_colors[t_idx]
                tint = float(getattr(color_obj, "tint", 0.0) or 0.0)
                rgb = _apply_tint(base, tint) if abs(tint) > 1e-6 else base
        except (TypeError, ValueError):
            rgb = None
    elif ctype == "indexed":
        try:
            from openpyxl.styles.colors import COLOR_INDEX

            i_idx = int(color_obj.indexed)
            if 0 <= i_idx < len(COLOR_INDEX):
                raw = str(COLOR_INDEX[i_idx]).upper()
                if len(raw) == 8:
                    raw = raw[2:]
                if len(raw) == 6:
                    rgb = raw
        except Exception:
            rgb = None
    if rgb and rgb not in ignore_hex:
        return f"#{rgb}"
    return None


def _read_styles_fast(
    full_name: str,
    sheet_name: str,
    base_r: int,
    base_c: int,
    rows_count: int,
    cols_count: int,
) -> tuple[list[list[str | None]] | None, list[list[str | None]] | None, list[list[bool]] | None, list[list[bool]] | None]:
    """Read cell fill/font colors (RGB, Theme+tint, Indexed) plus bold/italic flags via openpyxl with zero COM overhead."""
    if not full_name or not os.path.isfile(full_name):
        return None, None, None, None
    style_r = min(rows_count, 300)
    style_c = min(cols_count, 40)
    if style_r <= 0 or style_c <= 0 or style_r * style_c > 12000:
        return None, None, None, None
    theme_colors = _load_xlsx_theme_colors(full_name)
    wb_xl = openpyxl.load_workbook(full_name, read_only=True, data_only=True, keep_links=False)
    try:
        if sheet_name not in wb_xl.sheetnames:
            return None, None, None, None
        ws_xl = wb_xl[sheet_name]
        bg_colors: list[list[str | None]] = [[None] * cols_count for _ in range(rows_count)]
        font_colors: list[list[str | None]] = [[None] * cols_count for _ in range(rows_count)]
        bold_flags: list[list[bool]] = [[False] * cols_count for _ in range(rows_count)]
        italic_flags: list[list[bool]] = [[False] * cols_count for _ in range(rows_count)]
        for r_idx, row in enumerate(
            ws_xl.iter_rows(
                min_row=base_r,
                max_row=base_r + style_r - 1,
                min_col=base_c,
                max_col=base_c + style_c - 1,
            )
        ):
            for c_idx, cell in enumerate(row):
                fill = getattr(cell, "fill", None)
                if fill and getattr(fill, "fill_type", None) == "solid":
                    bg_hex = _openpyxl_color_to_hex(fill.fgColor, {"FFFFFF", "000000"}, theme_colors)
                    if bg_hex:
                        bg_colors[r_idx][c_idx] = bg_hex
                font = getattr(cell, "font", None)
                if font:
                    fg_hex = _openpyxl_color_to_hex(font.color, {"000000"}, theme_colors)
                    if fg_hex:
                        font_colors[r_idx][c_idx] = fg_hex
                    if font.bold:
                        bold_flags[r_idx][c_idx] = True
                    if font.italic:
                        italic_flags[r_idx][c_idx] = True
        return bg_colors, font_colors, bold_flags, italic_flags
    finally:
        wb_xl.close()


def read_range(
    sheet: str | None = None,
    range_ref: str | None = None,
    workbook_name: str | None = None,
    max_rows: int = 100,
    max_cols: int = 30,
    include_formulas: bool = True,
    include_styles: bool = True,
    engine: str = "auto",
) -> dict[str, Any]:
    """Read values (and optionally formulas + cell colors) from a range or UsedRange."""
    def _run():
        eng, app = _resolve_app(engine=engine, start_if_needed=False)
        wb = _resolve_workbook(app, workbook_name)
        ws = _resolve_sheet(wb, sheet)

        used = ws.UsedRange
        total_rows = int(used.Rows.Count)
        total_cols = int(used.Columns.Count)
        if range_ref:
            rng = ws.Range(range_ref)
        else:
            r_count = total_rows if max_rows <= 0 else min(total_rows, max_rows)
            c_count = total_cols if max_cols <= 0 else min(total_cols, max_cols)
            top_left = used.Cells(1, 1)
            bottom_right = used.Cells(r_count, c_count)
            rng = ws.Range(top_left, bottom_right)

        values = _normalize_2d(rng.Value)
        formulas = _normalize_2d(rng.Formula) if include_formulas else None
        full_name = ""
        is_saved = True
        base_r = int(rng.Row)
        base_c = int(rng.Column)
        try:
            full_name = str(wb.FullName)
            is_saved = bool(wb.Saved)
        except Exception:
            pass

        # If workbook is unsaved, newly edited (un-saved colors), OneDrive URL, or non-.xlsx/.xlsm,
        # snapshot an in-memory copy to a temp file via SaveCopyAs without touching the user's file.
        temp_style_path = ""
        needs_snapshot = (
            include_styles
            and bool(values)
            and (
                not is_saved
                or not full_name
                or not os.path.isfile(full_name)
                or Path(full_name).suffix.lower() not in (".xlsx", ".xlsm")
            )
        )
        if needs_snapshot:
            import tempfile
            import uuid

            suffix = Path(full_name).suffix.lower() if full_name else ".xlsx"
            if suffix not in (".xlsx", ".xlsm"):
                suffix = ".xlsx"
            cand = os.path.join(tempfile.gettempdir(), f"eds_style_{uuid.uuid4().hex}{suffix}")
            try:
                wb.SaveCopyAs(cand)
                if os.path.isfile(cand):
                    temp_style_path = cand
            except Exception:
                try:
                    if os.path.isfile(cand):
                        os.unlink(cand)
                except Exception:
                    pass

        return {
            "engine": eng,
            "workbook": wb.Name,
            "sheet": ws.Name,
            "address": rng.Address.replace("$", ""),
            "rows": len(values),
            "cols": len(values[0]) if values else 0,
            "total_rows": total_rows,
            "total_cols": total_cols,
            "values": values,
            "formulas": formulas,
            "_full_name": full_name,
            "_temp_style_path": temp_style_path,
            "_base_r": base_r,
            "_base_c": base_c,
        }

    result = _with_com(_run)
    full_name = result.pop("_full_name", "")
    temp_style_path = result.pop("_temp_style_path", "")
    base_r = result.pop("_base_r", 1)
    base_c = result.pop("_base_c", 1)
    bg_colors = None
    font_colors = None
    bold_flags = None
    italic_flags = None
    style_source = temp_style_path or full_name
    try:
        if include_styles and result["values"] and style_source:
            try:
                bg_colors, font_colors, bold_flags, italic_flags = _read_styles_fast(
                    full_name=style_source,
                    sheet_name=result["sheet"],
                    base_r=base_r,
                    base_c=base_c,
                    rows_count=result["rows"],
                    cols_count=result["cols"],
                )
            except Exception:
                bg_colors = font_colors = bold_flags = italic_flags = None
            bg_colors, font_colors, bold_flags, italic_flags = _apply_style_overrides(
                result["workbook"],
                result["sheet"],
                base_r,
                base_c,
                result["rows"],
                result["cols"],
                bg_colors,
                font_colors,
                bold_flags,
                italic_flags,
            )
    finally:
        if temp_style_path:
            try:
                os.unlink(temp_style_path)
            except Exception:
                pass
    result["bg_colors"] = bg_colors
    result["font_colors"] = font_colors
    result["bold_flags"] = bold_flags
    result["italic_flags"] = italic_flags
    return result


def read_selection(engine: str = "auto", max_rows: int = 100, max_cols: int = 30) -> dict[str, Any]:
    """Read the currently selected range in MS Excel or WPS Spreadsheets."""
    def _run():
        eng, app = _resolve_app(engine=engine, start_if_needed=False)
        wb = _resolve_workbook(app, None)
        ws = wb.ActiveSheet
        sel = app.Selection
        if sel is None:
            return read_range(sheet=ws.Name, workbook_name=wb.Name, max_rows=max_rows, max_cols=max_cols, engine=eng)
        r_count = min(sel.Rows.Count, max_rows)
        c_count = min(sel.Columns.Count, max_cols)
        rng = ws.Range(sel.Cells(1, 1), sel.Cells(r_count, c_count))
        values = _normalize_2d(rng.Value)
        formulas = _normalize_2d(rng.Formula)
        return {
            "engine": eng,
            "workbook": wb.Name,
            "sheet": ws.Name,
            "address": rng.Address.replace("$", ""),
            "rows": len(values),
            "cols": len(values[0]) if values else 0,
            "values": values,
            "formulas": formulas,
        }

    return _with_com(_run)


def write_range(
    data: list[list[Any]],
    start_cell: str = "A1",
    sheet: str | None = None,
    workbook_name: str | None = None,
    auto_fit: bool = True,
    engine: str = "auto",
) -> dict[str, Any]:
    """Write a 2D array of values or formulas starting at start_cell."""
    if not data or not isinstance(data, list):
        raise ValueError("data must be a non-empty 2D list.")
    num_rows = len(data)
    num_cols = max((len(r) for r in data), default=0)
    if num_cols == 0:
        raise ValueError("data rows must not be empty.")
    padded = [list(r) + [None] * (num_cols - len(r)) for r in data]

    def _run():
        eng, app = _resolve_app(engine=engine, start_if_needed=False)
        wb = _resolve_workbook(app, workbook_name)
        ws = _resolve_sheet(wb, sheet)
        top_left = ws.Range(start_cell)
        bottom_right = ws.Cells(top_left.Row + num_rows - 1, top_left.Column + num_cols - 1)
        rng = ws.Range(top_left, bottom_right)
        rng.Value = padded
        if auto_fit:
            rng.Columns.AutoFit()
        try:
            app.ScreenUpdating = True
            wb.Activate()
            ws.Activate()
            app.Calculate()
        except Exception:
            pass
        return {
            "engine": eng,
            "workbook": wb.Name,
            "sheet": ws.Name,
            "address": rng.Address.replace("$", ""),
            "rows_written": num_rows,
            "cols_written": num_cols,
        }

    return _with_com(_run)


def write_cell(
    cell: str,
    value: Any,
    sheet: str | None = None,
    workbook_name: str | None = None,
    engine: str = "auto",
) -> dict[str, Any]:
    """Write a single value or formula to a cell."""
    def _run():
        eng, app = _resolve_app(engine=engine, start_if_needed=False)
        wb = _resolve_workbook(app, workbook_name)
        ws = _resolve_sheet(wb, sheet)
        rng = ws.Range(cell)
        rng.Value = value
        try:
            app.ScreenUpdating = True
            wb.Activate()
            ws.Activate()
            app.Calculate()
        except Exception:
            pass
        return {
            "engine": eng,
            "workbook": wb.Name,
            "sheet": ws.Name,
            "cell": rng.Address.replace("$", ""),
            "value": _to_json_value(rng.Value),
            "formula": _to_json_value(rng.Formula),
        }

    return _with_com(_run)


def delete_rows(
    start_row: int,
    end_row: int | None = None,
    sheet: str | None = None,
    workbook_name: str | None = None,
    engine: str = "auto",
) -> dict[str, Any]:
    """Delete rows from start_row through end_row (or through end of UsedRange if end_row is omitted)."""
    if start_row < 1:
        raise ValueError("start_row must be >= 1.")

    def _run():
        eng, app = _resolve_app(engine=engine, start_if_needed=False)
        wb = _resolve_workbook(app, workbook_name)
        ws = _resolve_sheet(wb, sheet)
        used = ws.UsedRange
        last_used = int(used.Row) + int(used.Rows.Count) - 1
        target_end = last_used if (end_row is None or end_row <= 0) else int(end_row)
        if target_end < start_row:
            return {
                "engine": eng,
                "workbook": wb.Name,
                "sheet": ws.Name,
                "deleted": 0,
                "message": "Không có hàng nào để xóa.",
            }
        old_upd = app.ScreenUpdating
        old_alerts = app.DisplayAlerts
        app.ScreenUpdating = False
        app.DisplayAlerts = False
        try:
            # Guard: convert kept cells (rows 1..start_row-1) to static values if they
            # reference rows being deleted, preventing #REF! errors.
            if start_row > 1:
                try:
                    last_col = int(used.Column) + int(used.Columns.Count) - 1
                    kept_rng = ws.Range(ws.Cells(1, 1), ws.Cells(start_row - 1, last_col))
                    vals = kept_rng.Value
                    fmls = kept_rng.Formula
                    if isinstance(fmls, tuple) and isinstance(vals, tuple):
                        import re as _re
                        pat = _re.compile(r"\$?[A-Z]{1,3}\$?(\d+)")
                        for r_i, f_row in enumerate(fmls):
                            if not isinstance(f_row, tuple):
                                continue
                            for c_i, f_cell in enumerate(f_row):
                                if isinstance(f_cell, str) and f_cell.startswith("="):
                                    if any(int(m.group(1)) >= start_row for m in pat.finditer(f_cell)):
                                        ws.Cells(r_i + 1, c_i + 1).Value = vals[r_i][c_i]
                except Exception:
                    pass
            rng = ws.Rows(f"{start_row}:{target_end}")
            rng.Delete()
        except Exception:
            # Fallback if merged cells or protected areas block row Delete
            ws.Rows(f"{start_row}:{target_end}").Clear()
        finally:
            app.DisplayAlerts = old_alerts
            app.ScreenUpdating = old_upd
        try:
            wb.Activate()
            ws.Activate()
            app.Calculate()
        except Exception:
            pass
        return {
            "engine": eng,
            "workbook": wb.Name,
            "sheet": ws.Name,
            "deleted_from": start_row,
            "deleted_to": target_end,
            "deleted": target_end - start_row + 1,
        }

    return _with_com(_run)


def delete_cols(
    start_col: int | str,
    end_col: int | str | None = None,
    sheet: str | None = None,
    workbook_name: str | None = None,
    engine: str = "auto",
) -> dict[str, Any]:
    """Delete columns from start_col through end_col (or end of UsedRange). Accepts index or letter."""
    def _col_to_str(c: int | str) -> str:
        if isinstance(c, str) and c.strip().isalpha():
            return c.strip().upper()
        n = int(c)
        s = ""
        while n > 0:
            n, rem = divmod(n - 1, 26)
            s = chr(65 + rem) + s
        return s

    def _run():
        eng, app = _resolve_app(engine=engine, start_if_needed=False)
        wb = _resolve_workbook(app, workbook_name)
        ws = _resolve_sheet(wb, sheet)
        used = ws.UsedRange
        last_col_idx = int(used.Column) + int(used.Columns.Count) - 1
        c1 = _col_to_str(start_col)
        c2 = _col_to_str(end_col if end_col else last_col_idx)
        old_upd = app.ScreenUpdating
        app.ScreenUpdating = False
        try:
            ws.Columns(f"{c1}:{c2}").Delete()
        except Exception:
            ws.Columns(f"{c1}:{c2}").Clear()
        finally:
            app.ScreenUpdating = old_upd
        try:
            wb.Activate()
            ws.Activate()
            app.Calculate()
        except Exception:
            pass
        return {
            "engine": eng,
            "workbook": wb.Name,
            "sheet": ws.Name,
            "deleted_cols": f"{c1}:{c2}",
        }

    return _with_com(_run)


def clear_range(
    range_ref: str,
    sheet: str | None = None,
    workbook_name: str | None = None,
    contents_only: bool = False,
    engine: str = "auto",
) -> dict[str, Any]:
    """Clear a range (contents and formatting, or contents only)."""
    def _run():
        eng, app = _resolve_app(engine=engine, start_if_needed=False)
        wb = _resolve_workbook(app, workbook_name)
        ws = _resolve_sheet(wb, sheet)
        rng = ws.Range(range_ref)
        if contents_only:
            rng.ClearContents()
        else:
            rng.Clear()
        try:
            app.ScreenUpdating = True
            wb.Activate()
            ws.Activate()
            app.Calculate()
        except Exception:
            pass
        return {
            "engine": eng,
            "workbook": wb.Name,
            "sheet": ws.Name,
            "cleared": rng.Address.replace("$", ""),
        }

    return _with_com(_run)


def format_range(
    range_ref: str,
    sheet: str | None = None,
    workbook_name: str | None = None,
    bold: bool | None = None,
    italic: bool | None = None,
    font_size: int | None = None,
    font_color: str | None = None,
    bg_color: str | None = None,
    number_format: str | None = None,
    align: str | None = None,
    border: bool = False,
    auto_fit: bool = False,
    engine: str = "auto",
) -> dict[str, Any]:
    """Apply formatting to a range in MS Excel or WPS Spreadsheets."""
    align_map = {"left": -4131, "center": -4108, "right": -4152}

    def _run():
        eng, app = _resolve_app(engine=engine, start_if_needed=False)
        wb = _resolve_workbook(app, workbook_name)
        ws = _resolve_sheet(wb, sheet)
        rng = ws.Range(range_ref)

        if bold is not None:
            rng.Font.Bold = bool(bold)
        if italic is not None:
            rng.Font.Italic = bool(italic)
        if font_size is not None:
            rng.Font.Size = int(font_size)
        if font_color:
            rng.Font.Color = _hex_to_ole_color(font_color)
        if bg_color:
            rng.Interior.Color = _hex_to_ole_color(bg_color)
        _record_style_override(
            wb.Name,
            ws.Name,
            int(rng.Row),
            int(rng.Column),
            int(rng.Row) + int(rng.Rows.Count) - 1,
            int(rng.Column) + int(rng.Columns.Count) - 1,
            {
                "bg": bg_color,
                "fg": font_color,
                "bold": bool(bold) if bold is not None else None,
                "italic": bool(italic) if italic is not None else None,
            },
        )
        if number_format:
            rng.NumberFormat = number_format
        if align and align.lower() in align_map:
            rng.HorizontalAlignment = align_map[align.lower()]
        if border:
            for border_id in (7, 8, 9, 10, 11, 12):  # Left, Top, Bottom, Right, InsideV, InsideH
                try:
                    b = rng.Borders(border_id)
                    b.LineStyle = 1
                    b.Weight = 2
                except Exception:
                    pass
        if auto_fit:
            rng.Columns.AutoFit()

        return {
            "engine": eng,
            "workbook": wb.Name,
            "sheet": ws.Name,
            "address": rng.Address.replace("$", ""),
            "formatted": True,
        }

    return _with_com(_run)


def clone_template_sheet(
    path: str | None = None,
    source_workbook_name: str | None = None,
    sheet: str | None = None,
    target_workbook_name: str | None = None,
    new_name: str | None = None,
    engine: str = "auto",
) -> dict[str, Any]:
    """Copy a whole worksheet (formatting, merges, formulas, widths) from a template into the target workbook."""
    abs_path = str(Path(path).expanduser().resolve()) if path else None
    if abs_path and not os.path.exists(abs_path):
        raise FileNotFoundError(f"Không tìm thấy file mẫu: {abs_path}")

    def _run():
        eng, app = _resolve_app(engine=engine, start_if_needed=True)
        if app.Workbooks.Count == 0:
            target = app.Workbooks.Add()
        else:
            target = _resolve_workbook(app, target_workbook_name)

        src_wb = None
        opened_here = False
        for wb in app.Workbooks:
            full = str(wb.FullName).lower()
            if (abs_path and full == abs_path.lower()) or (
                source_workbook_name and wb.Name.lower() == source_workbook_name.lower()
            ):
                src_wb = wb
                break

        old_alerts = app.DisplayAlerts
        app.DisplayAlerts = False
        try:
            if src_wb is None:
                if not abs_path:
                    raise RuntimeError(
                        "File mẫu được nạp bằng bản cũ nên thiếu đường dẫn. "
                        "Hãy bấm 'Xóa mẫu' rồi 'Chọn & Nạp file mẫu' lại một lần."
                    )
                src_wb = app.Workbooks.Open(abs_path, 0, True)  # UpdateLinks=0, ReadOnly=True
                opened_here = True

            src_ws = _resolve_sheet(src_wb, sheet)
            src_name = src_ws.Name
            src_ws.Copy(None, target.Worksheets(target.Worksheets.Count))
            new_ws = target.Worksheets(target.Worksheets.Count)
            if new_name:
                try:
                    new_ws.Name = new_name[:31]
                except Exception:
                    pass
            result = {
                "engine": eng,
                "workbook": target.Name,
                "created_sheet": new_ws.Name,
                "source_sheet": src_name,
                "source_workbook": src_wb.Name,
            }
        finally:
            if opened_here and src_wb is not None:
                try:
                    src_wb.Close(False)
                except Exception:
                    pass
            app.DisplayAlerts = old_alerts

        try:
            target.Activate()
            target.Worksheets(result["created_sheet"]).Activate()
        except Exception:
            pass
        return result

    return _with_com(_run)


def duplicate_sheet(
    sheet: str | None = None,
    workbook_name: str | None = None,
    engine: str = "auto",
) -> dict[str, Any]:
    """Duplicate the current (edited) sheet inside the same workbook, keeping all changes."""
    def _run():
        eng, app = _resolve_app(engine=engine, start_if_needed=False)
        wb = _resolve_workbook(app, workbook_name)
        ws = _resolve_sheet(wb, sheet)
        src_name = ws.Name
        ws.Copy(None, wb.Worksheets(wb.Worksheets.Count))
        new_ws = wb.Worksheets(wb.Worksheets.Count)
        try:
            wb.Activate()
            new_ws.Activate()
        except Exception:
            pass
        return {"engine": eng, "workbook": wb.Name, "source_sheet": src_name, "created_sheet": new_ws.Name}

    return _with_com(_run)


def compact_cells(values: list[list[Any]], formulas: list[list[Any]] | None = None, max_chars: int = 24000) -> list[str]:
    """Return non-empty cells as 'A1: content' lines (formula preferred) for AI context."""
    def col_letter(idx: int) -> str:
        s = ""
        n = idx + 1
        while n > 0:
            n, rem = divmod(n - 1, 26)
            s = chr(65 + rem) + s
        return s

    src = formulas or values
    out: list[str] = []
    total = 0
    for r, row in enumerate(src):
        for c, cell in enumerate(row):
            if cell is None or cell == "":
                continue
            line = f"{col_letter(c)}{r + 1}: {cell}"
            total += len(line)
            if total > max_chars:
                return out
            out.append(line)
    return out


def offline_inspect(
    path: str,
    sheet: str | None = None,
    max_rows: int = 100,
    max_cols: int = 30,
) -> dict[str, Any]:
    """Read an .xlsx/.xlsm file directly via openpyxl without launching Excel or WPS."""
    abs_path = str(Path(path).expanduser().resolve())
    wb = openpyxl.load_workbook(abs_path, data_only=False)
    try:
        ws = wb[sheet] if sheet else wb.active
        r_limit = min(ws.max_row or 1, max_rows)
        c_limit = min(ws.max_column or 1, max_cols)
        rows_data: list[list[Any]] = []
        for row in ws.iter_rows(min_row=1, max_row=r_limit, min_col=1, max_col=c_limit, values_only=True):
            rows_data.append([_to_json_value(c) for c in row])
        return {
            "engine": "openpyxl",
            "full_name": abs_path,
            "workbook": Path(abs_path).name,
            "sheet": ws.title,
            "sheets": list(wb.sheetnames),
            "rows": len(rows_data),
            "cols": len(rows_data[0]) if rows_data else 0,
            "values": rows_data,
        }
    finally:
        wb.close()


def _col_letter_to_index(col: str | int) -> int:
    if isinstance(col, int):
        return col
    idx = 0
    for ch in col.strip().upper():
        if "A" <= ch <= "Z":
            idx = idx * 26 + (ord(ch) - ord("A") + 1)
    return max(1, idx)


def read_selected_rows_full(
    engine: str = "auto",
    max_col: str = "AH",
    max_rows: int = 300,
    row_start: int | None = None,
    row_end: int | None = None,
    sheet: str | None = None,
    workbook_name: str | None = None,
) -> dict[str, Any]:
    """Read full rows (A..max_col) for the selected panel in Excel/WPS, including strikethrough and red-mark flags."""
    red_bg = _hex_to_ole_color("#FFC7CE")
    red_fg = _hex_to_ole_color("#C00000")
    max_col_idx = _col_letter_to_index(max_col)

    def _is_header_values(row_vals: list[Any]) -> bool:
        a = row_vals[0] if len(row_vals) > 0 else None
        b = row_vals[1] if len(row_vals) > 1 else None
        c = row_vals[2] if len(row_vals) > 2 else None
        b_txt = "" if b is None else str(b).strip()
        c_txt = "" if c is None else str(c).strip()
        if not b_txt:
            return False
        if isinstance(a, (int, float)) and not isinstance(a, bool):
            return True
        try:
            int(str(a).strip())
            return True
        except Exception:
            pass
        return c_txt == ""

    def _run():
        eng, app = _resolve_app(engine=engine, start_if_needed=False)
        wb = _resolve_workbook(app, workbook_name)
        ws = _resolve_sheet(wb, sheet)

        if row_start is not None and row_end is not None:
            r1 = max(1, int(row_start))
            r2 = max(r1, min(int(row_end), r1 + max_rows - 1))
        else:
            sel = app.Selection
            if sel is None:
                raise RuntimeError("Chưa chọn vùng tủ nào trên Excel/WPS.")
            r1 = int(sel.Row)
            r2 = min(r1 + int(sel.Rows.Count) - 1, r1 + max_rows - 1)

        rng = ws.Range(ws.Cells(r1, 1), ws.Cells(r2, max_col_idx))
        raw_vals = _normalize_2d(rng.Value)

        rows_out: list[dict[str, Any]] = []
        for idx, vals in enumerate(raw_vals):
            excel_row = r1 + idx
            strikethrough = False
            is_red = False
            for check_col in (3, 4, 5):  # C, D, E
                try:
                    if bool(ws.Cells(excel_row, check_col).Font.Strikethrough):
                        strikethrough = True
                        break
                except Exception:
                    pass
            for check_col in (5, 15, 18, 19):  # E, O, R, S
                try:
                    cell = ws.Cells(excel_row, check_col)
                    if int(cell.Interior.Color) == red_bg or int(cell.Font.Color) == red_fg:
                        is_red = True
                        break
                except Exception:
                    pass
            rows_out.append({
                "row": excel_row,
                "values": vals,
                "strikethrough": strikethrough,
                "is_red_marked": is_red,
            })

        header_row = None
        if rows_out and not _is_header_values(rows_out[0]["values"]):
            target_panel = ""
            for item in rows_out:
                b_val = item["values"][1] if len(item["values"]) > 1 else None
                if b_val is not None and str(b_val).strip():
                    target_panel = str(b_val).strip().casefold()
                    break
            if target_panel and r1 > 1:
                up_start = max(1, r1 - 150)
                up_rng = ws.Range(ws.Cells(up_start, 1), ws.Cells(r1 - 1, max_col_idx))
                up_vals = _normalize_2d(up_rng.Value)
                for offset in range(len(up_vals) - 1, -1, -1):
                    cand = up_vals[offset]
                    b_cand = str(cand[1]).strip().casefold() if len(cand) > 1 and cand[1] is not None else ""
                    if b_cand == target_panel and _is_header_values(cand):
                        header_row = {
                            "row": up_start + offset,
                            "values": cand,
                            "strikethrough": False,
                            "is_red_marked": False,
                        }
                        break

        return {
            "engine": eng,
            "workbook": wb.Name,
            "full_name": str(wb.FullName),
            "sheet": ws.Name,
            "start_row": r1,
            "end_row": r2,
            "header_row": header_row,
            "rows": rows_out,
        }

    return _with_com(_run)


def snapshot_sheet_rows(
    sheet: str | None = None,
    start_row: int = 1,
    end_row: int | None = None,
    max_col: str = "AH",
    workbook_name: str | None = None,
    engine: str = "auto",
) -> dict[str, Any]:
    """Read values and formulas simultaneously for a sheet range."""
    max_col_idx = _col_letter_to_index(max_col)

    def _run():
        eng, app = _resolve_app(engine=engine, start_if_needed=False)
        wb = _resolve_workbook(app, workbook_name)
        ws = _resolve_sheet(wb, sheet)
        used = ws.UsedRange
        last_used = int(used.Row) + int(used.Rows.Count) - 1
        r1 = max(1, int(start_row))
        r2 = max(r1, min(last_used, int(end_row)) if end_row else last_used)
        rng = ws.Range(ws.Cells(r1, 1), ws.Cells(r2, max_col_idx))
        values = _normalize_2d(rng.Value)
        formulas = _normalize_2d(rng.Formula)
        return {
            "engine": eng,
            "workbook": wb.Name,
            "full_name": str(wb.FullName),
            "sheet": ws.Name,
            "start_row": r1,
            "end_row": r2,
            "values": values,
            "formulas": formulas,
        }

    return _with_com(_run)


def _apply_comment(rng: Any, note_text: str) -> None:
    try:
        rng.ClearComments()
    except Exception:
        pass
    if not note_text:
        return
    try:
        cmt = rng.AddComment(str(note_text))
        try:
            cmt.Shape.TextFrame.AutoSize = True
        except Exception:
            pass
    except Exception:
        pass


def mark_cell_revision(
    sheet: str | None,
    cell_addr: str,
    note_text: str,
    bg_color: str = "#FFC7CE",
    font_color: str = "#C00000",
    strikethrough: bool = False,
    workbook_name: str | None = None,
    engine: str = "auto",
) -> dict[str, Any]:
    """Highlight a cell in red and attach a revision Comment/Note."""
    return apply_revision_marks(
        marks=[{
            "cell": cell_addr,
            "note": note_text,
            "bg_color": bg_color,
            "font_color": font_color,
            "strikethrough": strikethrough,
        }],
        sheet=sheet,
        workbook_name=workbook_name,
        engine=engine,
    )


def apply_revision_marks(
    marks: list[dict[str, Any]],
    sheet: str | None = None,
    workbook_name: str | None = None,
    engine: str = "auto",
) -> dict[str, Any]:
    """Batch-apply red revision highlights, strikethrough, and Comments while backing up original colors."""
    red_bg = _hex_to_ole_color("#FFC7CE")
    red_fg = _hex_to_ole_color("#C00000")

    def _run():
        eng, app = _resolve_app(engine=engine, start_if_needed=False)
        wb = _resolve_workbook(app, workbook_name)
        ws = _resolve_sheet(wb, sheet)
        backups = _load_color_backups()
        sheet_key = _sheet_backup_key(wb, ws)
        sheet_store = backups.setdefault(sheet_key, {})

        old_upd = app.ScreenUpdating
        app.ScreenUpdating = False
        applied = 0
        try:
            for item in marks:
                addr = item.get("cell")
                if not addr:
                    continue
                rng = ws.Range(addr)
                # Backup each cell's original color once before overwriting with revision red
                try:
                    for cell in rng:
                        c_addr = str(cell.Address).replace("$", "")
                        if c_addr in sheet_store:
                            continue
                        cur_bg_idx = cell.Interior.ColorIndex
                        cur_bg = None if cur_bg_idx in (-4142, None) else int(cell.Interior.Color)
                        cur_fg_idx = cell.Font.ColorIndex
                        cur_fg = None if cur_fg_idx in (-4105, None) else int(cell.Font.Color)
                        if cur_bg == red_bg and cur_fg == red_fg:
                            continue
                        sheet_store[c_addr] = {
                            "bg_index": int(cur_bg_idx) if cur_bg_idx is not None else -4142,
                            "bg_color": cur_bg,
                            "fg_index": int(cur_fg_idx) if cur_fg_idx is not None else -4105,
                            "fg_color": cur_fg,
                            "bold": bool(cell.Font.Bold),
                        }
                except Exception:
                    pass
                bg = item.get("bg_color", "#FFC7CE")
                fg = item.get("font_color", "#C00000")
                if bg:
                    rng.Interior.Color = _hex_to_ole_color(bg)
                if fg:
                    rng.Font.Color = _hex_to_ole_color(fg)
                rng.Font.Bold = bool(item.get("bold", True))
                if item.get("strikethrough"):
                    rng.Font.Strikethrough = True
                note = item.get("note")
                if note:
                    _apply_comment(rng.Cells(1, 1), str(note))
                applied += 1
        finally:
            app.ScreenUpdating = old_upd
        _save_color_backups(backups)
        return {"engine": eng, "workbook": wb.Name, "sheet": ws.Name, "marked": applied}

    return _with_com(_run)


def clear_revision_marks(
    range_ref: str | None = None,
    sheet: str | None = None,
    workbook_name: str | None = None,
    engine: str = "auto",
) -> dict[str, Any]:
    """Clear red revision highlight, strikethrough, and Comments, restoring backed-up original cell colors."""
    red_bg = _hex_to_ole_color("#FFC7CE")
    red_fg = _hex_to_ole_color("#C00000")

    def _restore_or_clear(cell: Any, sheet_store: dict[str, Any]) -> None:
        c_addr = str(cell.Address).replace("$", "")
        saved = sheet_store.pop(c_addr, None)
        if saved:
            try:
                if saved.get("bg_color") is None or saved.get("bg_index") == -4142:
                    cell.Interior.ColorIndex = -4142
                else:
                    cell.Interior.Color = int(saved["bg_color"])
                if saved.get("fg_color") is None or saved.get("fg_index") == -4105:
                    cell.Font.ColorIndex = -4105
                else:
                    cell.Font.Color = int(saved["fg_color"])
                cell.Font.Bold = bool(saved.get("bold", False))
            except Exception:
                cell.Interior.ColorIndex = -4142
                cell.Font.ColorIndex = -4105
        else:
            cell.Interior.ColorIndex = -4142  # xlColorIndexNone
            cell.Font.ColorIndex = -4105      # xlColorIndexAutomatic
        cell.Font.Strikethrough = False
        try:
            cell.ClearComments()
        except Exception:
            pass

    def _run():
        eng, app = _resolve_app(engine=engine, start_if_needed=False)
        wb = _resolve_workbook(app, workbook_name)
        ws = _resolve_sheet(wb, sheet)
        backups = _load_color_backups()
        sheet_key = _sheet_backup_key(wb, ws)
        sheet_store = backups.get(sheet_key, {})

        target_rng = None
        if range_ref:
            target_rng = ws.Range(range_ref)
        elif app.Selection is not None:
            try:
                sel = app.Selection
                # Only treat Excel selection as a targeted range if user selected >1 cell or a red-marked cell
                if int(sel.Count) > 1:
                    target_rng = sel
                else:
                    c1 = sel.Cells(1, 1)
                    if int(c1.Interior.Color) == red_bg or int(c1.Font.Color) == red_fg:
                        target_rng = sel
            except Exception:
                target_rng = None

        old_upd = app.ScreenUpdating
        app.ScreenUpdating = False
        cleared_count = 0
        restored_count = 0
        try:
            if target_rng is not None:
                for cell in target_rng:
                    if str(cell.Address).replace("$", "") in sheet_store:
                        restored_count += 1
                    _restore_or_clear(cell, sheet_store)
                    cleared_count += 1
                cleared_label = target_rng.Address.replace("$", "")
                mode = "selection"
            else:
                # Clear ONLY backed-up / red-marked cells on the sheet (preserves original panel colors!)
                used = ws.UsedRange
                r1 = int(used.Row)
                r2 = r1 + int(used.Rows.Count) - 1
                c1 = int(used.Column)
                c2 = min(c1 + int(used.Columns.Count) - 1, 35)
                for r in range(r1, r2 + 1):
                    for c in range(c1, c2 + 1):
                        cell = ws.Cells(r, c)
                        try:
                            c_addr = str(cell.Address).replace("$", "")
                            if c_addr in sheet_store:
                                _restore_or_clear(cell, sheet_store)
                                cleared_count += 1
                                restored_count += 1
                            elif int(cell.Interior.Color) == red_bg or int(cell.Font.Color) == red_fg:
                                _restore_or_clear(cell, sheet_store)
                                cleared_count += 1
                        except Exception:
                            pass
                cleared_label = f"toàn sheet {ws.Name} ({cleared_count} ô Note đỏ, đã khôi phục màu gốc {restored_count} ô)"
                mode = "all"
        finally:
            app.ScreenUpdating = old_upd

        if sheet_key in backups:
            if sheet_store:
                backups[sheet_key] = sheet_store
            else:
                backups.pop(sheet_key, None)
            _save_color_backups(backups)

        return {
            "engine": eng,
            "workbook": wb.Name,
            "sheet": ws.Name,
            "cleared_range": cleared_label,
            "cleared_count": cleared_count,
            "restored_count": restored_count,
            "mode": mode,
        }

    return _with_com(_run)


def insert_load_row_preserving_formulas(
    sheet: str | None,
    after_row: int,
    workbook_name: str | None = None,
    engine: str = "auto",
) -> dict[str, Any]:
    """Insert a new row inside the panel's SUM range (shifting after_row down), copy formulas/formatting, and clear input cells."""
    def _run():
        eng, app = _resolve_app(engine=engine, start_if_needed=False)
        wb = _resolve_workbook(app, workbook_name)
        ws = _resolve_sheet(wb, sheet)
        target_row = int(after_row)
        old_upd = app.ScreenUpdating
        app.ScreenUpdating = False
        try:
            # Inserting AT the last feeder row shifts it down by 1 so SUM(Lxx:Lyy) expands automatically!
            ws.Rows(target_row).Insert(-4121)  # xlDown
            ws.Rows(target_row + 1).Copy(ws.Rows(target_row))
            for col_letter in ("C", "D", "E", "I", "V"):
                ws.Range(f"{col_letter}{target_row}").ClearContents()
            try:
                ws.Rows(target_row).ClearComments()
            except Exception:
                pass
        finally:
            app.ScreenUpdating = old_upd
        return {"engine": eng, "workbook": wb.Name, "sheet": ws.Name, "inserted_row": target_row}

    return _with_com(_run)


def write_cells_and_calculate(
    cell_updates: list[tuple[str, Any]],
    sheet: str | None = None,
    workbook_name: str | None = None,
    engine: str = "auto",
) -> dict[str, Any]:
    """Write multiple cell values in one COM session and trigger Excel recalculation."""
    def _run():
        eng, app = _resolve_app(engine=engine, start_if_needed=False)
        wb = _resolve_workbook(app, workbook_name)
        ws = _resolve_sheet(wb, sheet)
        old_upd = app.ScreenUpdating
        app.ScreenUpdating = False
        try:
            for addr, val in cell_updates:
                ws.Range(addr).Value = val
        finally:
            app.ScreenUpdating = old_upd
        try:
            app.Calculate()
        except Exception:
            pass
        return {"engine": eng, "workbook": wb.Name, "sheet": ws.Name, "written": len(cell_updates)}

    return _with_com(_run)


def focus_cell(
    cell: str,
    sheet: str | None = None,
    workbook_name: str | None = None,
    engine: str = "auto",
) -> None:
    """Activate sheet and scroll Excel/WPS to bring cell into view."""
    def _run():
        _, app = _resolve_app(engine=engine, start_if_needed=False)
        wb = _resolve_workbook(app, workbook_name)
        ws = _resolve_sheet(wb, sheet)
        try:
            wb.Activate()
            ws.Activate()
            rng = ws.Range(cell)
            rng.Select()
            app.ActiveWindow.ScrollRow = max(1, int(rng.Row) - 3)
        except Exception:
            pass

    _with_com(_run)
