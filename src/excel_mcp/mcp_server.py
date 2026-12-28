"""Excel Studio MCP Server with Antigravity Left-Sidebar & Side-Pane UI."""

from __future__ import annotations

import json
import os
import re
import urllib.error
import urllib.request
from pathlib import Path
from typing import Any

from mcp.server.mcpserver import MCPServer
from mcp.types import CallToolResult, TextContent

from excel_mcp import com_engine

APP_URI = "ui://excel-studio/app.html"

PANE_META = {
    "ui": {"resourceUri": APP_URI},
    "com.google.antigravity/ui": {
        "entrypoints": [
            {"type": "aux_pane", "title": "Excel Studio"},
            {"type": "global", "title": "Excel Studio"},
        ]
    },
}

APP_ONLY_META = {"ui": {"visibility": ["app"]}}

mcp = MCPServer("excel-studio")


def _config_path() -> Path:
    if (override := os.environ.get("EXCEL_STUDIO_CONFIG")):
        return Path(override)
    return Path(__file__).resolve().parents[2] / "studio_config.json"


def _load_config() -> dict[str, Any]:
    cfg = _config_path()
    if cfg.exists():
        try:
            return json.loads(cfg.read_text(encoding="utf-8"))
        except Exception:
            pass
    return {}


def _save_config(data: dict[str, Any]) -> None:
    path = _config_path()
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")


def _load_api_key() -> str:
    env_key = os.environ.get("GEMINI_API_KEY") or os.environ.get("GOOGLE_API_KEY") or ""
    if env_key.strip():
        return env_key.strip()
    return str(_load_config().get("gemini_api_key") or "").strip()


def _save_api_key(api_key: str) -> None:
    data = _load_config()
    data["gemini_api_key"] = api_key.strip()
    _save_config(data)


def _load_template() -> dict[str, Any] | None:
    tpl = _load_config().get("reference_template")
    return tpl if isinstance(tpl, dict) else None


def _save_template(tpl: dict[str, Any] | None) -> None:
    data = _load_config()
    if tpl is None:
        data.pop("reference_template", None)
    else:
        data["reference_template"] = tpl
    _save_config(data)


def _template_summary() -> dict[str, Any] | None:
    tpl = _load_template()
    if not tpl:
        return None
    return {
        "name": tpl.get("name"),
        "sheet": tpl.get("sheet"),
        "rows": tpl.get("rows"),
        "cols": tpl.get("cols"),
    }


def _app_html_path() -> Path:
    override = os.environ.get("EXCEL_STUDIO_APP_HTML")
    if override:
        return Path(override)
    return Path(__file__).resolve().parent / "assets" / "app.html"


def _ok_result(summary: str, payload: dict[str, Any]) -> CallToolResult:
    return CallToolResult(
        content=[TextContent(type="text", text=summary)],
        structured_content=payload,
    )


def _build_studio_state(
    engine: str = "auto",
    workbook_name: str | None = None,
    sheet: str | None = None,
    range_ref: str | None = None,
    max_rows: int = 300,
    max_cols: int = 60,
) -> dict[str, Any]:
    status = com_engine.get_engine_status(preferred_engine=engine)
    preview: dict[str, Any] | None = None
    preview_error: str | None = None

    active_eng = status.get("active_engine")
    if active_eng:
        eng_info = status.get(active_eng, {})
        if eng_info.get("workbooks"):
            try:
                preview = com_engine.read_range(
                    sheet=sheet,
                    range_ref=range_ref,
                    workbook_name=workbook_name,
                    max_rows=max_rows,
                    max_cols=max_cols,
                    include_formulas=True,
                    engine=active_eng,
                )
            except Exception as exc:
                preview_error = str(exc)

    return {
        "status": status,
        "preview": preview,
        "preview_error": preview_error,
        "has_api_key": bool(_load_api_key()),
        "template": _template_summary(),
    }


@mcp.resource(
    APP_URI,
    name="Excel Studio UI",
    mime_type="text/html;profile=mcp-app",
    meta={"ui": {"prefersBorder": False}},
)
def get_studio_html() -> str:
    path = _app_html_path()
    if not path.exists():
        return "<!doctype html><html><body><h3>Excel Studio UI not built yet.</h3></body></html>"
    return path.read_text(encoding="utf-8")


@mcp.tool(name="excel_open_studio", title="Excel Studio", meta=PANE_META)
def excel_open_studio(
    engine: str = "auto",
    workbook_name: str | None = None,
    sheet: str | None = None,
    range_ref: str | None = None,
) -> CallToolResult:
    """Open the interactive Excel Studio UI connected to Microsoft Excel & WPS Spreadsheets."""
    state = _build_studio_state(
        engine=engine,
        workbook_name=workbook_name,
        sheet=sheet,
        range_ref=range_ref,
    )
    st = state["status"]
    excel_ok = st["excel"]["connected"]
    wps_ok = st["wps"]["connected"]
    summary = (
        f"Excel Studio ready. MS Excel: {'Connected' if excel_ok else 'Not running'}, "
        f"WPS Spreadsheets: {'Connected' if wps_ok else 'Not running'}."
    )
    return _ok_result(summary, state)


@mcp.tool(name="app_refresh_state", meta=APP_ONLY_META)
def app_refresh_state(
    engine: str = "auto",
    workbook_name: str | None = None,
    sheet: str | None = None,
    range_ref: str | None = None,
    max_rows: int = 300,
    max_cols: int = 60,
) -> CallToolResult:
    """App-only: refresh Excel/WPS connection status and live sheet preview."""
    state = _build_studio_state(
        engine=engine,
        workbook_name=workbook_name,
        sheet=sheet,
        range_ref=range_ref,
        max_rows=max_rows,
        max_cols=max_cols,
    )
    return _ok_result("Refreshed Excel Studio state.", state)


@mcp.tool(name="app_sync_grid_to_excel", meta=APP_ONLY_META)
def app_sync_grid_to_excel(
    values: list[list[Any]],
    formulas: list[list[Any]] | None = None,
    start_cell: str = "A1",
    sheet: str | None = None,
    workbook_name: str | None = None,
    engine: str = "auto",
) -> CallToolResult:
    """App-only: force-push the current UI grid (formulas preferred) directly into Excel/WPS."""
    try:
        if not values:
            return _ok_result("Không có dữ liệu để đồng bộ.", {"error": "Lưới giao diện đang trống."})

        merged: list[list[Any]] = []
        for r_idx, row in enumerate(values):
            out_row: list[Any] = []
            f_row = formulas[r_idx] if formulas and r_idx < len(formulas) else []
            for c_idx, val in enumerate(row):
                f_val = f_row[c_idx] if c_idx < len(f_row) else None
                if isinstance(f_val, str) and f_val.startswith("="):
                    out_row.append(f_val)
                else:
                    out_row.append(val)
            merged.append(out_row)

        clean_start = (start_cell or "A1").split(":")[0].replace("$", "").strip() or "A1"
        written = com_engine.write_range(
            data=merged,
            start_cell=clean_start,
            sheet=sheet,
            workbook_name=workbook_name,
            auto_fit=False,
            engine=engine,
        )
        state = _build_studio_state(engine=engine, workbook_name=written["workbook"], sheet=written["sheet"])
        state["ai_summary"] = (
            f"Đã ép đồng bộ {written['rows_written']}×{written['cols_written']} ô sang "
            f"{written['workbook']} / {written['sheet']} ({written['address']})."
        )
        return _ok_result(state["ai_summary"], state)
    except Exception as exc:
        return _ok_result(f"Sync error: {exc}", {"error": str(exc)})


@mcp.tool(name="app_read_selection", meta=APP_ONLY_META)
def app_read_selection(engine: str = "auto") -> CallToolResult:
    """App-only: read current selection from Excel or WPS."""
    try:
        sel = com_engine.read_selection(engine=engine, max_rows=500, max_cols=60)
        return _ok_result(f"Selection {sel['address']}", {"selection": sel})
    except Exception as exc:
        return _ok_result(f"Selection error: {exc}", {"error": str(exc)})


def _pick_excel_file_dialog(title: str = "Chọn file Excel") -> str | None:
    import tkinter as tk
    from tkinter import filedialog

    root = tk.Tk()
    try:
        root.withdraw()
        root.attributes("-topmost", True)
        root.update()
        selected = filedialog.askopenfilename(
            parent=root,
            title=title,
            filetypes=[
                ("Excel & WPS files", "*.xlsx *.xlsm *.xls *.et"),
                ("All files", "*.*"),
            ],
        )
        return selected or None
    finally:
        root.destroy()


@mcp.tool(name="app_pick_and_load_file", meta=APP_ONLY_META)
def app_pick_and_load_file(
    mode: str = "template",
    engine: str = "auto",
) -> CallToolResult:
    """App-only: open native Windows Explorer file picker and load as template or open in Excel/WPS."""
    try:
        title = "Chọn file Excel làm mẫu" if mode == "template" else "Chọn file Excel / WPS để mở"
        picked = _pick_excel_file_dialog(title=title)
        if not picked:
            return _ok_result("Đã hủy chọn file.", {"cancelled": True})

        if mode == "template":
            res = app_set_template(path=picked)
            payload = dict(res.structured_content or {})
            payload["picked_path"] = picked
            return _ok_result(res.content[0].text if res.content else "Đã nạp mẫu.", payload)

        com_engine.open_workbook(path=picked, engine=engine)
        state = _build_studio_state(engine=engine)
        state["picked_path"] = picked
        return _ok_result(f"Đã mở file: {picked}", state)
    except Exception as exc:
        return _ok_result(f"File picker error: {exc}", {"error": str(exc)})


@mcp.tool(name="app_set_template", meta=APP_ONLY_META)
def app_set_template(
    path: str | None = None,
    sheet: str | None = None,
    from_active: bool = False,
    clear: bool = False,
    workbook_name: str | None = None,
    engine: str = "auto",
) -> CallToolResult:
    """App-only: load a reference Excel file (or active workbook) as a template for AI."""
    try:
        if clear:
            _save_template(None)
            return _ok_result("Đã xóa file mẫu.", {"template": None})

        if from_active:
            data = com_engine.read_range(
                sheet=sheet,
                workbook_name=workbook_name,
                max_rows=120,
                max_cols=30,
                include_formulas=True,
                engine=engine,
            )
            status = com_engine.get_engine_status(preferred_engine=engine)
            full_name = None
            eng_info = status.get(status.get("active_engine") or "", {}) or {}
            for wb in eng_info.get("workbooks", []):
                if wb.get("name") == data["workbook"]:
                    full_name = wb.get("full_name")
            local_path = full_name if full_name and os.path.exists(full_name) else None
            tpl = {
                "name": data["workbook"],
                "sheet": data["sheet"],
                "rows": data["rows"],
                "cols": data["cols"],
                "path": local_path,
                "source_workbook_name": data["workbook"],
                "cells": com_engine.compact_cells(data["values"], data["formulas"]),
            }
        elif path and path.strip():
            clean_path = str(Path(path.strip().strip('"')).expanduser().resolve())
            data = com_engine.offline_inspect(path=clean_path, sheet=sheet, max_rows=120, max_cols=30)
            tpl = {
                "name": data["workbook"],
                "sheet": data["sheet"],
                "rows": data["rows"],
                "cols": data["cols"],
                "path": clean_path,
                "source_workbook_name": None,
                "cells": com_engine.compact_cells(data["values"]),
            }
        else:
            return _ok_result("Thiếu đường dẫn file mẫu.", {"error": "Vui lòng nhập đường dẫn file mẫu hoặc chọn 'Lấy file đang mở làm mẫu'."})

        _save_template(tpl)
        summary = _template_summary()
        return _ok_result(f"Đã nạp file mẫu: {tpl['name']} ({tpl['sheet']}).", {"template": summary})
    except Exception as exc:
        return _ok_result(f"Template error: {exc}", {"error": str(exc)})


@mcp.tool(name="app_set_api_key", meta=APP_ONLY_META)
def app_set_api_key(api_key: str) -> CallToolResult:
    """App-only: save Gemini API key locally so Excel Studio AI works directly in any view."""
    _save_api_key(api_key)
    return _ok_result("Đã lưu Gemini API Key.", {"has_api_key": bool(_load_api_key())})


def _call_gemini_for_excel(api_key: str, prompt: str, context_json: str) -> dict[str, Any]:
    system_instruction = (
        "Bạn là trợ lý chuyên gia Microsoft Excel & WPS Spreadsheets. "
        "Dựa trên yêu cầu của người dùng và dữ liệu bảng tính hiện tại, hãy trả về JSON hợp lệ với cấu trúc:\n"
        '{"summary": "Mô tả ngắn tiếng Việt việc đã làm", "operations": [ ... ]}\n'
        "Các operation hỗ trợ:\n"
        '1. {"op": "create_sheet", "name": "TenSheet"}\n'
        '2. {"op": "write_range", "start_cell": "A1", "data": [[...]], "auto_fit": true}\n'
        '3. {"op": "write_cell", "cell": "C2", "value": "=SUM(C3:C6)"}\n'
        '4. {"op": "format_range", "range_ref": "A1:J1", "bold": true, "italic": false, '
        '"font_size": 11, "font_color": "#FFFFFF", "bg_color": "#107C41", '
        '"number_format": "0.00", "align": "center", "border": true, "auto_fit": true}\n'
        '5. {"op": "delete_rows", "start_row": 22, "end_row": 0}  (end_row=0 nghĩa là xóa từ start_row đến hết bảng)\n'
        '6. {"op": "delete_cols", "start_col": "K", "end_col": null}  (xóa cột từ start_col đến hết)\n'
        '7. {"op": "clear_range", "range_ref": "A22:Z100", "contents_only": false}\n'
        "Nếu người dùng yêu cầu 'chỉ giữ lại đến hàng N', hãy dùng delete_rows với start_row = N+1, end_row = 0.\n"
        "Lưu ý: Công thức Excel luôn dùng tiếng Anh (SUM, AVERAGE, IF, VLOOKUP...) và bắt đầu bằng '='. "
        "Chỉ trả về JSON thuần, không bọc markdown."
    )
    tpl = _load_template()
    tpl_section = ""
    if tpl:
        cells = tpl.get("cells") or []
        tpl_section = (
            f"\n\nFILE MẪU ĐANG NẠP ({tpl.get('name')} - Sheet: {tpl.get('sheet')}):\n"
            "Các ô có dữ liệu của file mẫu (địa chỉ: nội dung/công thức). "
            "Hãy bám đúng vị trí ô, tiêu đề, công thức và bố cục này:\n"
            + "\n".join(cells)
        )

    ctx = context_json or "{}"
    if len(ctx) > 12000:
        ctx = ctx[:12000] + "\n... (đã rút gọn ngữ cảnh để tiết kiệm token)"
    user_text = f"Yêu cầu: {prompt}\n\nNgữ cảnh bảng tính hiện tại:\n{ctx}{tpl_section}"
    body = {
        "systemInstruction": {"parts": [{"text": system_instruction}]},
        "contents": [{"role": "user", "parts": [{"text": user_text}]}],
        "generationConfig": {
            "temperature": 0.2,
            "responseMimeType": "application/json",
        },
    }
    last_err: Exception | None = None
    for model_name in ("gemini-3.5-flash-lite", "gemini-3.1-flash-lite", "gemini-3.5-flash", "gemini-2.5-flash-lite"):
        url = f"https://generativelanguage.googleapis.com/v1beta/models/{model_name}:generateContent?key={api_key}"
        req = urllib.request.Request(
            url,
            data=json.dumps(body).encode("utf-8"),
            headers={"Content-Type": "application/json"},
            method="POST",
        )
        try:
            with urllib.request.urlopen(req, timeout=30) as resp:
                raw = json.loads(resp.read().decode("utf-8"))
            text = raw["candidates"][0]["content"]["parts"][0]["text"]
            return json.loads(text)
        except urllib.error.HTTPError as exc:
            err_body = exc.read().decode("utf-8", errors="ignore")
            last_err = RuntimeError(f"Gemini API lỗi ({exc.code}) với {model_name}: {err_body[:240]}")
            if exc.code in (404, 429, 503):
                continue
            raise last_err from exc
        except (TimeoutError, urllib.error.URLError, json.JSONDecodeError) as exc:
            last_err = RuntimeError(f"Gemini API lỗi với {model_name}: {exc}")
            continue
    assert last_err is not None
    raise last_err


def _execute_operations(
    operations: list[dict[str, Any]],
    sheet: str | None,
    workbook_name: str | None,
    engine: str,
) -> tuple[int, list[str], str | None]:
    count = 0
    errors: list[str] = []
    current_sheet = sheet
    for idx, op in enumerate(operations, start=1):
        if not isinstance(op, dict):
            continue
        kind = str(op.get("op") or op.get("type") or op.get("action") or "").lower().strip()
        target_sheet = op.get("sheet") or current_sheet
        try:
            if kind in ("create_sheet", "add_sheet") and op.get("name"):
                res = com_engine.create_sheet(name=str(op["name"]), workbook_name=workbook_name, engine=engine)
                current_sheet = res["created_sheet"]
                count += 1
            elif kind in ("write_range", "update_range", "set_range"):
                data = op.get("data") if op.get("data") is not None else op.get("values")
                start_raw = str(op.get("start_cell") or op.get("cell") or op.get("range") or "A1")
                start_cell = start_raw.split(":")[0].replace("$", "").strip() or "A1"
                if data:
                    com_engine.write_range(
                        data=data,
                        start_cell=start_cell,
                        sheet=target_sheet,
                        workbook_name=workbook_name,
                        auto_fit=bool(op.get("auto_fit", True)),
                        engine=engine,
                    )
                    count += 1
                else:
                    errors.append(f"Thao tác #{idx} ({kind}) thiếu dữ liệu 'data'.")
            elif kind in ("write_cell", "update_cell", "set_cell"):
                cell_addr = str(op.get("cell") or op.get("range_ref") or op.get("range") or "").split(":")[0].strip()
                if cell_addr:
                    com_engine.write_cell(
                        cell=cell_addr,
                        value=op.get("value"),
                        sheet=target_sheet,
                        workbook_name=workbook_name,
                        engine=engine,
                    )
                    count += 1
                else:
                    errors.append(f"Thao tác #{idx} ({kind}) thiếu địa chỉ ô 'cell'.")
            elif kind in ("format_range", "format"):
                rng_ref = str(op.get("range_ref") or op.get("range") or op.get("address") or "").strip()
                if rng_ref:
                    com_engine.format_range(
                        range_ref=rng_ref,
                        sheet=target_sheet,
                        workbook_name=workbook_name,
                        bold=op.get("bold"),
                        italic=op.get("italic"),
                        font_size=op.get("font_size"),
                        font_color=op.get("font_color"),
                        bg_color=op.get("bg_color"),
                        number_format=op.get("number_format"),
                        align=op.get("align"),
                        border=bool(op.get("border", False)),
                        auto_fit=bool(op.get("auto_fit", False)),
                        engine=engine,
                    )
                    count += 1
                else:
                    errors.append(f"Thao tác #{idx} ({kind}) thiếu 'range_ref'.")
            elif kind in ("delete_rows", "remove_rows", "drop_rows"):
                start_r = int(op.get("start_row") or op.get("from_row") or op.get("row") or 0)
                end_r_raw = op.get("end_row") if op.get("end_row") is not None else op.get("to_row")
                end_r = int(end_r_raw) if end_r_raw not in (None, "") else None
                if start_r >= 1:
                    com_engine.delete_rows(
                        start_row=start_r,
                        end_row=end_r,
                        sheet=target_sheet,
                        workbook_name=workbook_name,
                        engine=engine,
                    )
                    count += 1
                else:
                    errors.append(f"Thao tác #{idx} ({kind}) thiếu 'start_row' hợp lệ.")
            elif kind in ("delete_cols", "delete_columns", "remove_cols"):
                start_c = op.get("start_col") or op.get("from_col") or op.get("col")
                end_c = op.get("end_col") or op.get("to_col")
                if start_c:
                    com_engine.delete_cols(
                        start_col=start_c,
                        end_col=end_c,
                        sheet=target_sheet,
                        workbook_name=workbook_name,
                        engine=engine,
                    )
                    count += 1
                else:
                    errors.append(f"Thao tác #{idx} ({kind}) thiếu 'start_col'.")
            elif kind in ("clear_range", "clear", "clear_contents"):
                rng_ref = str(op.get("range_ref") or op.get("range") or op.get("address") or "").strip()
                if rng_ref:
                    com_engine.clear_range(
                        range_ref=rng_ref,
                        sheet=target_sheet,
                        workbook_name=workbook_name,
                        contents_only=bool(op.get("contents_only", kind == "clear_contents")),
                        engine=engine,
                    )
                    count += 1
                else:
                    errors.append(f"Thao tác #{idx} ({kind}) thiếu 'range_ref'.")
            else:
                errors.append(f"Thao tác #{idx} không hỗ trợ: '{kind or 'empty'}'.")
        except Exception as exc:
            errors.append(f"Lỗi thao tác #{idx} ({kind}): {exc}")
    return count, errors, current_sheet


def _clone_from_template(workbook_name: str | None, engine: str, new_name: str | None = None) -> dict[str, Any]:
    tpl = _load_template()
    if not tpl:
        raise RuntimeError("Chưa nạp file mẫu. Bấm 'Chọn & Nạp file mẫu' trước.")
    return com_engine.clone_template_sheet(
        path=tpl.get("path"),
        source_workbook_name=tpl.get("source_workbook_name"),
        sheet=tpl.get("sheet"),
        target_workbook_name=workbook_name,
        new_name=new_name,
        engine=engine,
    )


@mcp.tool(name="app_duplicate_sheet", meta=APP_ONLY_META)
def app_duplicate_sheet(
    sheet: str | None = None,
    workbook_name: str | None = None,
    engine: str = "auto",
) -> CallToolResult:
    """App-only: duplicate the sheet currently being edited (keeps all changes)."""
    try:
        res = com_engine.duplicate_sheet(sheet=sheet, workbook_name=workbook_name, engine=engine)
        state = _build_studio_state(engine=engine, workbook_name=res["workbook"], sheet=res["created_sheet"])
        state["ai_summary"] = f"Đã nhân bản sheet '{res['source_sheet']}' (kèm mọi thay đổi) thành '{res['created_sheet']}'."
        return _ok_result(state["ai_summary"], state)
    except Exception as exc:
        return _ok_result(f"Duplicate error: {exc}", {"error": str(exc)})


@mcp.tool(name="app_clone_template", meta=APP_ONLY_META)
def app_clone_template(
    workbook_name: str | None = None,
    new_name: str | None = None,
    engine: str = "auto",
) -> CallToolResult:
    """App-only: copy the loaded template sheet 1:1 (format, merges, formulas) into the current workbook."""
    try:
        res = _clone_from_template(workbook_name=workbook_name, engine=engine, new_name=new_name)
        state = _build_studio_state(engine=engine, workbook_name=res["workbook"], sheet=res["created_sheet"])
        state["ai_summary"] = (
            f"Đã tạo sheet '{res['created_sheet']}' giống hệt mẫu "
            f"{res['source_workbook']} ({res['source_sheet']})."
        )
        return _ok_result(state["ai_summary"], state)
    except Exception as exc:
        return _ok_result(f"Clone template error: {exc}", {"error": str(exc)})


@mcp.tool(name="excel_clone_template")
def excel_clone_template(workbook_name: str | None = None, new_name: str | None = None, engine: str = "auto") -> str:
    """Copy the reference template sheet loaded in Excel Studio 1:1 (formatting, merged cells, formulas, column widths) into the active workbook."""
    return json.dumps(
        _clone_from_template(workbook_name=workbook_name, engine=engine, new_name=new_name),
        ensure_ascii=False,
        indent=2,
    )


_TEMPLATE_KEYWORDS = ("mẫu", "mau", "giống", "giong", "theo file", "template", "y hệt", "như file", "nhu file")


@mcp.tool(name="app_ai_execute", meta=APP_ONLY_META)
def app_ai_execute(
    prompt: str,
    context_json: str = "{}",
    range_ref: str | None = None,
    sheet: str | None = None,
    workbook_name: str | None = None,
    engine: str = "auto",
) -> CallToolResult:
    """App-only: execute natural language instruction directly on Excel/WPS."""
    try:
        api_key = _load_api_key()
        low_prompt = prompt.lower()

        # Lệnh nhanh: "chỉ giữ lại đến hàng/dòng số N" -> xóa trực tiếp từ N+1 đến hết
        keep_match = re.search(r"(?:giữ\s*lại|giu\s*lai).{0,20}(?:hàng|hang|dòng|dong)\s*(?:số|so)?\s*(\d+)", low_prompt)
        if keep_match:
            keep_n = int(keep_match.group(1))
            res = com_engine.delete_rows(
                start_row=keep_n + 1,
                end_row=None,
                sheet=sheet,
                workbook_name=workbook_name,
                engine=engine,
            )
            state = _build_studio_state(engine=engine, workbook_name=workbook_name, sheet=sheet)
            deleted = res.get("deleted", 0)
            state["ai_summary"] = (
                f"Đã giữ lại đến hàng {keep_n} và xóa {deleted} hàng phía dưới "
                f"trên {res['workbook']} / {res['sheet']}."
            )
            return _ok_result(state["ai_summary"], state)

        # Có file mẫu + yêu cầu nhắc tới "mẫu/giống/theo file" -> sao chép nguyên sheet mẫu trước
        if _load_template() and any(k in low_prompt for k in _TEMPLATE_KEYWORDS):
            cloned = _clone_from_template(workbook_name=workbook_name, engine=engine)
            new_sheet = cloned["created_sheet"]
            summary = (
                f"Đã tạo sheet '{new_sheet}' giống hệt mẫu {cloned['source_workbook']} "
                f"({cloned['source_sheet']}) - giữ nguyên định dạng, ô gộp, công thức."
            )
            if api_key:
                extra_prompt = (
                    f"{prompt}\n\n(LƯU Ý: Sheet '{new_sheet}' đã được sao chép Y HỆT file mẫu. "
                    "Chỉ trả về operations cho phần chỉnh sửa/bổ sung mà người dùng yêu cầu thêm; "
                    "nếu người dùng chỉ muốn tạo giống mẫu thì trả operations rỗng [].)"
                )
                try:
                    plan = _call_gemini_for_excel(api_key=api_key, prompt=extra_prompt, context_json=context_json)
                    ops = plan.get("operations") or []
                    if ops:
                        done, op_errors, new_sheet = _execute_operations(
                            ops, sheet=new_sheet, workbook_name=cloned["workbook"], engine=engine
                        )
                        if done > 0:
                            summary += f" {plan.get('summary') or ''} [Đã ghi {done} thao tác bổ sung]".rstrip()
                        if op_errors:
                            summary += f" (Lỗi chỉnh thêm: {'; '.join(op_errors[:2])})"
                except Exception as gem_exc:
                    summary += f" (Bỏ qua bước AI chỉnh thêm: {gem_exc})"
            state = _build_studio_state(engine=engine, workbook_name=cloned["workbook"], sheet=new_sheet)
            state["ai_summary"] = summary
            return _ok_result(summary, state)

        if not api_key:
            low = low_prompt
            if "công suất" in low or "cong suat" in low:
                return app_quick_action(
                    action="power_load_template",
                    range_ref=range_ref,
                    sheet=sheet,
                    workbook_name=workbook_name,
                    engine=engine,
                )
            if "tô đậm" in low or "to dam" in low or "header" in low:
                return app_quick_action(
                    action="format_header",
                    range_ref=range_ref,
                    sheet=sheet,
                    workbook_name=workbook_name,
                    engine=engine,
                )
            if "viền" in low or "vien" in low or "border" in low:
                return app_quick_action(
                    action="format_border",
                    range_ref=range_ref,
                    sheet=sheet,
                    workbook_name=workbook_name,
                    engine=engine,
                )
            return _ok_result(
                "Chưa có Gemini API Key.",
                {
                    "need_api_key": True,
                    "error": (
                        "Chưa cấu hình Gemini API Key để xử lý lệnh AI tự do ngay tại đây. "
                        "Bấm nút 'API Key' bên cạnh để nhập key."
                    ),
                },
            )

        plan = _call_gemini_for_excel(api_key=api_key, prompt=prompt, context_json=context_json)
        ops = plan.get("operations") or []
        done, op_errors, final_sheet = _execute_operations(
            ops, sheet=sheet, workbook_name=workbook_name, engine=engine
        )
        state = _build_studio_state(engine=engine, workbook_name=workbook_name, sheet=final_sheet)
        target_label = f"{workbook_name or 'Active'} / {final_sheet or 'Active'}"
        if done == 0:
            err_detail = "; ".join(op_errors) if op_errors else "AI không trả về thao tác nào để ghi vào Excel."
            state["error"] = f"Excel chưa được sửa ({target_label}): {err_detail}"
            return _ok_result(state["error"], state)

        base_summary = plan.get("summary") or f"Đã thực hiện {done} thao tác."
        state["ai_summary"] = f"{base_summary} [Đã ghi {done} thao tác vào {target_label}]"
        if op_errors:
            state["error"] = "Một số thao tác lỗi: " + "; ".join(op_errors[:3])
        return _ok_result(state["ai_summary"], state)
    except Exception as exc:
        return _ok_result(f"AI execute error: {exc}", {"error": str(exc)})


@mcp.tool(name="app_quick_action", meta=APP_ONLY_META)
def app_quick_action(
    action: str,
    range_ref: str | None = None,
    sheet: str | None = None,
    workbook_name: str | None = None,
    engine: str = "auto",
) -> CallToolResult:
    """App-only: run direct spreadsheet templates or formatting actions from Excel Studio UI."""
    try:
        if action == "power_load_template":
            rows = [
                [
                    "STT",
                    "Tên tủ / Thiết bị",
                    "Pđ (kW)",
                    "Hệ số Ks",
                    "Ptt (kW)",
                    "U (V)",
                    "Cosφ",
                    "Itt (A)",
                    "Aptomat (A)",
                    "Ghi chú",
                ],
                [1, "Tủ tổng MSB", 0, 0.85, "=C2*D2", 380, 0.85, "=E2*1000/(1.732*F2*G2)", "250A", "Nguồn chính"],
                [2, "Tủ DB-Tầng 1 (Chiếu sáng)", 12.5, 0.9, "=C3*D3", 380, 0.85, "=E3*1000/(1.732*F3*G3)", "32A", ""],
                [3, "Tủ DB-Tầng 1 (Ổ cắm)", 18.0, 0.75, "=C4*D4", 380, 0.85, "=E4*1000/(1.732*F4*G4)", "40A", ""],
                [4, "Tủ DB-HVAC (Điều hòa)", 45.0, 0.8, "=C5*D5", 380, 0.85, "=E5*1000/(1.732*F5*G5)", "80A", ""],
                [5, "Tủ Bơm PCCC / Cấp nước", 22.0, 1.0, "=C6*D6", 380, 0.82, "=E6*1000/(1.732*F6*G6)", "50A", "Ưu tiên"],
                ["", "TỔNG CỘNG", "=SUM(C3:C6)", "", "=SUM(E3:E6)", "", "", "=E7*1000/(1.732*380*0.85)", "", ""],
            ]
            com_engine.write_range(
                data=rows,
                start_cell="A1",
                sheet=sheet,
                workbook_name=workbook_name,
                auto_fit=True,
                engine=engine,
            )
            com_engine.write_cell(
                cell="C2",
                value="=SUM(C3:C6)",
                sheet=sheet,
                workbook_name=workbook_name,
                engine=engine,
            )
            com_engine.format_range(
                range_ref="A1:J1",
                sheet=sheet,
                workbook_name=workbook_name,
                bold=True,
                font_color="#FFFFFF",
                bg_color="#107C41",
                align="center",
                border=True,
                auto_fit=True,
                engine=engine,
            )
            com_engine.format_range(
                range_ref="A2:J7",
                sheet=sheet,
                workbook_name=workbook_name,
                border=True,
                auto_fit=True,
                engine=engine,
            )
            com_engine.format_range(
                range_ref="A7:J7",
                sheet=sheet,
                workbook_name=workbook_name,
                bold=True,
                bg_color="#E8F5E9",
                engine=engine,
            )
            com_engine.format_range(
                range_ref="C2:E7",
                sheet=sheet,
                workbook_name=workbook_name,
                number_format="0.00",
                engine=engine,
            )
            com_engine.format_range(
                range_ref="H2:H7",
                sheet=sheet,
                workbook_name=workbook_name,
                number_format="0.0",
                engine=engine,
            )
            state = _build_studio_state(engine=engine, workbook_name=workbook_name, sheet=sheet)
            return _ok_result("Đã tạo mẫu Bảng tính công suất điện.", state)

        target = range_ref or "A1"
        if action == "format_header":
            com_engine.format_range(
                range_ref=target,
                sheet=sheet,
                workbook_name=workbook_name,
                bold=True,
                font_color="#FFFFFF",
                bg_color="#107C41",
                align="center",
                border=True,
                auto_fit=True,
                engine=engine,
            )
        elif action == "format_border":
            com_engine.format_range(
                range_ref=target,
                sheet=sheet,
                workbook_name=workbook_name,
                border=True,
                auto_fit=True,
                engine=engine,
            )
        else:
            return _ok_result(f"Unknown action: {action}", {"error": f"Lệnh không hỗ trợ: {action}"})

        state = _build_studio_state(engine=engine, workbook_name=workbook_name, sheet=sheet)
        return _ok_result(f"Đã thực hiện {action} trên {target}.", state)
    except Exception as exc:
        return _ok_result(f"Quick action error: {exc}", {"error": str(exc)})


@mcp.tool(name="excel_status")
def excel_status(engine: str = "auto") -> str:
    """Check connection status for Microsoft Excel and WPS Spreadsheets, open workbooks, and selection."""
    return json.dumps(com_engine.get_engine_status(preferred_engine=engine), ensure_ascii=False, indent=2)


@mcp.tool(name="excel_open_file")
def excel_open_file(path: str, engine: str = "auto") -> str:
    """Open an Excel/WPS workbook file (.xlsx, .xlsm, .xls, .et). engine: 'auto' | 'excel' | 'wps'."""
    return json.dumps(com_engine.open_workbook(path=path, engine=engine), ensure_ascii=False, indent=2)


@mcp.tool(name="excel_new_workbook")
def excel_new_workbook(engine: str = "auto") -> str:
    """Create a new blank workbook in Microsoft Excel or WPS Spreadsheets. engine: 'auto' | 'excel' | 'wps'."""
    return json.dumps(com_engine.create_workbook(engine=engine), ensure_ascii=False, indent=2)


@mcp.tool(name="excel_save_workbook")
def excel_save_workbook(
    workbook_name: str | None = None,
    save_as_path: str | None = None,
    engine: str = "auto",
) -> str:
    """Save the active or named workbook (optionally to a new path)."""
    return json.dumps(
        com_engine.save_workbook(workbook_name=workbook_name, save_as_path=save_as_path, engine=engine),
        ensure_ascii=False,
        indent=2,
    )


@mcp.tool(name="excel_list_sheets")
def excel_list_sheets(workbook_name: str | None = None, engine: str = "auto") -> str:
    """List all worksheets in the active or named workbook."""
    return json.dumps(com_engine.list_sheets(workbook_name=workbook_name, engine=engine), ensure_ascii=False, indent=2)


@mcp.tool(name="excel_create_sheet")
def excel_create_sheet(name: str, workbook_name: str | None = None, engine: str = "auto") -> str:
    """Create a new worksheet in the active or named workbook."""
    return json.dumps(
        com_engine.create_sheet(name=name, workbook_name=workbook_name, engine=engine),
        ensure_ascii=False,
        indent=2,
    )


@mcp.tool(name="excel_read_range")
def excel_read_range(
    sheet: str | None = None,
    range_ref: str | None = None,
    workbook_name: str | None = None,
    max_rows: int = 100,
    max_cols: int = 30,
    include_formulas: bool = True,
    engine: str = "auto",
) -> str:
    """Read cell values and formulas from a range (e.g. 'A1:F20') or UsedRange if range_ref is omitted."""
    return json.dumps(
        com_engine.read_range(
            sheet=sheet,
            range_ref=range_ref,
            workbook_name=workbook_name,
            max_rows=max_rows,
            max_cols=max_cols,
            include_formulas=include_formulas,
            engine=engine,
        ),
        ensure_ascii=False,
        indent=2,
    )


@mcp.tool(name="excel_read_selection")
def excel_read_selection(engine: str = "auto", max_rows: int = 100, max_cols: int = 30) -> str:
    """Read the currently selected cells in Microsoft Excel or WPS Spreadsheets."""
    return json.dumps(
        com_engine.read_selection(engine=engine, max_rows=max_rows, max_cols=max_cols),
        ensure_ascii=False,
        indent=2,
    )


@mcp.tool(name="excel_write_range")
def excel_write_range(
    data: list[list[Any]],
    start_cell: str = "A1",
    sheet: str | None = None,
    workbook_name: str | None = None,
    auto_fit: bool = True,
    engine: str = "auto",
) -> str:
    """Write a 2D array of values or formulas (starting with '=') beginning at start_cell."""
    return json.dumps(
        com_engine.write_range(
            data=data,
            start_cell=start_cell,
            sheet=sheet,
            workbook_name=workbook_name,
            auto_fit=auto_fit,
            engine=engine,
        ),
        ensure_ascii=False,
        indent=2,
    )


@mcp.tool(name="excel_write_cell")
def excel_write_cell(
    cell: str,
    value: Any,
    sheet: str | None = None,
    workbook_name: str | None = None,
    engine: str = "auto",
) -> str:
    """Write a single value or formula (e.g. '=SUM(A1:A10)') into a cell."""
    return json.dumps(
        com_engine.write_cell(cell=cell, value=value, sheet=sheet, workbook_name=workbook_name, engine=engine),
        ensure_ascii=False,
        indent=2,
    )


@mcp.tool(name="excel_format_range")
def excel_format_range(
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
) -> str:
    """Format a range (bold, italic, font_size, #RRGGBB colors, number_format, align, border, auto_fit)."""
    return json.dumps(
        com_engine.format_range(
            range_ref=range_ref,
            sheet=sheet,
            workbook_name=workbook_name,
            bold=bold,
            italic=italic,
            font_size=font_size,
            font_color=font_color,
            bg_color=bg_color,
            number_format=number_format,
            align=align,
            border=border,
            auto_fit=auto_fit,
            engine=engine,
        ),
        ensure_ascii=False,
        indent=2,
    )


@mcp.tool(name="excel_inspect_file_offline")
def excel_inspect_file_offline(
    path: str,
    sheet: str | None = None,
    max_rows: int = 100,
    max_cols: int = 30,
) -> str:
    """Inspect an .xlsx/.xlsm file directly using openpyxl without opening Excel or WPS."""
    return json.dumps(
        com_engine.offline_inspect(path=path, sheet=sheet, max_rows=max_rows, max_cols=max_cols),
        ensure_ascii=False,
        indent=2,
    )


@mcp.tool(name="app_send_selection_to_sld", meta=APP_ONLY_META)
def app_send_selection_to_sld(
    engine: str = "auto",
    row_start: int | None = None,
    row_end: int | None = None,
    sheet: str | None = None,
    workbook_name: str | None = None,
) -> CallToolResult:
    """App-only: parse the selected panel on Excel/WPS and send it straight to Tab 2 (SLD)."""
    from excel_mcp import design_workbook

    try:
        sel = com_engine.read_selected_rows_full(
            engine=engine,
            row_start=row_start,
            row_end=row_end,
            sheet=sheet,
            workbook_name=workbook_name,
        )
        parsed = design_workbook.parse_tncof_panel_rows(
            sel["rows"],
            sheet_name=sel["sheet"],
            header_row=sel.get("header_row"),
        )
        cabinet = parsed["cabinet"]
        warnings = parsed["warnings"]
        changed_count = sum(1 for load in cabinet["loads"] if load.get("is_changed"))
        summary = f"Đã gửi tủ {cabinet['name']} ({len(cabinet['loads'])} lộ"
        if changed_count:
            summary += f", {changed_count} lộ có Note đỏ"
        summary += ") sang Tab Sơ đồ đơn tuyến."
        if warnings:
            summary += f" Cảnh báo: {len(warnings)} dòng cần kiểm tra."
        return _ok_result(summary, {
            "cabinet": cabinet,
            "warnings": warnings,
            "source": sel.get("full_name", ""),
            "summary": summary,
        })
    except Exception as exc:
        return _ok_result(f"Send to SLD error: {exc}", {"error": str(exc)})


@mcp.tool(name="excel_send_selection_to_sld")
def excel_send_selection_to_sld(
    engine: str = "auto",
    row_start: int | None = None,
    row_end: int | None = None,
    sheet: str | None = None,
    workbook_name: str | None = None,
) -> str:
    """Parse the selected panel on Excel/WPS into an SLD cabinet JSON payload."""
    res = app_send_selection_to_sld(
        engine=engine,
        row_start=row_start,
        row_end=row_end,
        sheet=sheet,
        workbook_name=workbook_name,
    )
    return json.dumps(res.structured_content or {}, ensure_ascii=False, indent=2)


def _call_gemini_for_revision_mapping(
    api_key: str,
    preview_rows: list[list[Any]],
    base_panels: list[str],
) -> list[dict[str, Any]]:
    """Use Gemini only to map non-TNCOF incoming spreadsheet rows into standardized input records."""
    import urllib.error
    import urllib.request

    system_prompt = (
        "Bạn là kỹ sư MEP. Nhiệm vụ DUY NHẤT của bạn là đọc bảng tải đầu vào từ bộ môn khác và ánh xạ sang "
        "danh sách JSON các tải đầu vào (KHÔNG tự tính CB, cáp hay công thức). "
        "Quy tắc BẮT BUỘC:\n"
        "1. Nếu bảng có cột công suất cập nhật cuối cùng (ví dụ 'CÔNG SUẤT ĐIỆN KRUGER (kW)' hoặc cột revision ngoài cùng bên phải), "
        "BẮT BUỘC ưu tiên lấy giá trị từ cột cuối cùng đó thay cho cột công suất cũ; nếu ô đó trống thì mới lấy cột CS ĐIỆN (kW/BỘ).\n"
        "2. Nếu ô công suất cuối ghi 'BỎ', 'BỎ QUẠT NÀY', 'DELETE', 'HỦY' -> đặt action='DELETE', power=0.\n"
        "3. Khi xác định load_type (1-M hay 3-M): nếu cột 'Ghi chú' có ghi nguồn điện cập nhật (ví dụ '380 - 3 - 50' hoặc '3P'), "
        "BẮT BUỘC ưu tiên theo cột 'Ghi chú' thay cho cột 'NGUỒN CẤP' cũ; với quạt/động cơ 3 pha >= 4kW mặc định là '3-M' nếu không ghi rõ 1 pha.\n"
        "4. Nếu 1 dòng gộp nhiều thiết bị kiểu '01-EAF-1.01, 02, 03' hoặc '01-SEAF-R.01, 02', hãy tách thành từng mã riêng "
        "('01-EAF-1.01', '01-EAF-1.02', '01-EAF-1.03') với công suất từng bộ (kW/bộ).\n"
        "5. Nếu 1 thiết bị chính (như AHU/FCU/Chiller) gồm nhiều dòng thành phần con bên dưới không có mã riêng "
        "(ví dụ dòng cha '04-AHU-2.01A, 01B' để '-', dòng con là Quạt 7.5 kW và Điện trở 69 kW), "
        "KHÔNG tự cộng nhẩm — hãy xuất riêng từng dòng con với ĐÚNG mã thiết bị cha và đúng số kW của dòng đó "
        "(vd 04-AHU-2.01A: 7.5, 04-AHU-2.01A: 69, 04-AHU-2.01B: 7.5, 04-AHU-2.01B: 69), Python sẽ tự cộng tổng chính xác.\n"
        "6. Nếu file không có cột Tên tủ (Panel), BẮT BUỘC để panel='' (KHÔNG tự đoán tên tủ) và đặt action='UPDATE' (trừ khi dòng bị bỏ).\n"
        "Trả về DUY NHẤT một JSON array gồm các object: "
        '[{"panel": "", "circuit_id": "mã lộ/thiết bị", "name": "tên tải", '
        '"power": số_kW_hoặc_null, "load_type": "3-M/1-M/3-FF/1-L/1-SO/...", "power_factor": số_hoặc_null, '
        '"qty": 1, "length_m": null, "action": "UPDATE|DELETE"}].'
    )
    user_payload = json.dumps({
        "existing_panels": base_panels[:60],
        "incoming_preview_rows": preview_rows[:120],
    }, ensure_ascii=False)
    body = {
        "contents": [{"role": "user", "parts": [{"text": f"{system_prompt}\n\nDữ liệu:\n{user_payload}"}]}],
        "generationConfig": {"temperature": 0.1, "responseMimeType": "application/json"},
    }
    last_err: Exception | None = None
    for model_name in ("gemini-3.5-flash-lite", "gemini-3.1-flash-lite", "gemini-3.5-flash", "gemini-2.5-flash-lite"):
        url = f"https://generativelanguage.googleapis.com/v1beta/models/{model_name}:generateContent?key={api_key}"
        req = urllib.request.Request(
            url,
            data=json.dumps(body).encode("utf-8"),
            headers={"Content-Type": "application/json"},
            method="POST",
        )
        try:
            with urllib.request.urlopen(req, timeout=35) as resp:
                data = json.loads(resp.read().decode("utf-8"))
            text = data["candidates"][0]["content"]["parts"][0]["text"]
            parsed = json.loads(text)
            return parsed if isinstance(parsed, list) else []
        except urllib.error.HTTPError as exc:
            err_body = exc.read().decode("utf-8", errors="ignore")
            last_err = RuntimeError(f"Gemini API lỗi ({exc.code}) với {model_name}: {err_body[:240]}")
            if exc.code in (404, 429, 503):
                continue
            raise last_err from exc
        except (TimeoutError, urllib.error.URLError, json.JSONDecodeError) as exc:
            last_err = RuntimeError(f"Gemini API lỗi với {model_name}: {exc}")
            continue
    assert last_err is not None
    raise last_err


@mcp.tool(name="app_apply_revision_file", meta=APP_ONLY_META)
def app_apply_revision_file(
    incoming_path: str | None = None,
    sheet: str | None = None,
    workbook_name: str | None = None,
    engine: str = "auto",
    detect_deletions: bool = True,
) -> CallToolResult:
    """App-only: compare an incoming Excel revision against the active schedule, update inputs safely, and add red notes."""
    from excel_mcp import revision_engine

    try:
        path = incoming_path
        if not path:
            path = _pick_excel_file_dialog(title="Chọn file Excel thay đổi cần nạp (Note đỏ)")
            if not path:
                return _ok_result("Đã hủy chọn file thay đổi.", {"cancelled": True})

        pre = com_engine.snapshot_sheet_rows(
            sheet=sheet,
            start_row=1,
            max_col="AH",
            workbook_name=workbook_name,
            engine=engine,
        )
        target_wb = pre["workbook"]
        target_sheet = pre["sheet"]

        incoming = revision_engine.read_incoming_tncof_records(path, sheet_name=target_sheet)
        records = incoming["records"]
        if not incoming["recognized_tncof"]:
            api_key = _load_api_key()
            if not api_key:
                return _ok_result(
                    "File nạp không theo mẫu TNCOF và chưa có Gemini API Key để ánh xạ cột.",
                    {"error": "File mới khác bố cục mẫu TNCOF. Hãy nhập Gemini API Key để AI tự ánh xạ cột.", "need_api_key": True},
                )
            base_panels = sorted({
                str(r[1]).strip()
                for r in pre["values"]
                if len(r) > 1 and r[1] not in (None, "")
            })
            records = _call_gemini_for_revision_mapping(api_key, incoming["preview_rows"], base_panels)

        effective_detect_deletions = detect_deletions if incoming["recognized_tncof"] else False
        plan = revision_engine.compute_revision_plan(
            base_values=pre["values"],
            base_formulas=pre["formulas"],
            incoming_records=records,
            start_row=pre["start_row"],
            detect_deletions=effective_detect_deletions,
        )

        # 1. Apply input updates and deletion zeroing (never hard-delete rows)
        cell_writes: list[tuple[str, Any]] = []
        marks: list[dict[str, Any]] = []
        for upd in plan["updates"]:
            cell_writes.append((upd["cell"], upd["new_val"]))
            marks.append({"cell": upd["cell"], "note": upd["note"]})
        for dele in plan["deletions"]:
            row_n = dele["row"]
            cell_writes.append((f"E{row_n}", 0))
            marks.append({
                "cell": f"B{row_n}:S{row_n}",
                "note": dele["note"],
                "strikethrough": True,
            })

        if cell_writes:
            com_engine.write_cells_and_calculate(
                cell_updates=cell_writes,
                sheet=target_sheet,
                workbook_name=target_wb,
                engine=engine,
            )

        # 2. Insert new loads in descending row order so earlier row numbers stay valid
        add_writes: list[tuple[str, Any]] = []
        add_marks: list[dict[str, Any]] = []
        for add in sorted(plan["additions"], key=lambda item: item["after_row"], reverse=True):
            ins = com_engine.insert_load_row_preserving_formulas(
                sheet=target_sheet,
                after_row=add["after_row"],
                workbook_name=target_wb,
                engine=engine,
            )
            new_r = ins["inserted_row"]
            rec = add["record"]
            add_writes.append((f"B{new_r}", add["panel"]))
            add_writes.append((f"C{new_r}", rec.get("circuit_id", "")))
            for field, (_, col_letter) in revision_engine.INPUT_COLUMNS.items():
                val = rec.get(field)
                if val not in (None, ""):
                    add_writes.append((f"{col_letter}{new_r}", val))
            add_marks.append({"cell": f"B{new_r}:F{new_r}", "note": add["note"]})

        if add_writes:
            com_engine.write_cells_and_calculate(
                cell_updates=add_writes,
                sheet=target_sheet,
                workbook_name=target_wb,
                engine=engine,
            )

        # 3. Post-calculation diff for CB / wire size / cable changes
        post = com_engine.snapshot_sheet_rows(
            sheet=target_sheet,
            start_row=1,
            max_col="AH",
            workbook_name=target_wb,
            engine=engine,
        )
        post_diff = revision_engine.diff_post_calc(
            pre_values=pre["values"],
            post_values=post["values"],
            start_row=pre["start_row"],
            rev_tag=plan["rev_tag"],
        )
        for cm in post_diff["calc_marks"]:
            marks.append({"cell": cm["cell"], "note": cm["note"]})

        all_marks = marks + add_marks
        if all_marks:
            com_engine.apply_revision_marks(
                marks=all_marks,
                sheet=target_sheet,
                workbook_name=target_wb,
                engine=engine,
            )
            first_cell = str(all_marks[0].get("cell", "A1")).split(":")[0]
            try:
                com_engine.focus_cell(
                    cell=first_cell,
                    sheet=target_sheet,
                    workbook_name=target_wb,
                    engine=engine,
                )
            except Exception:
                pass

        updated_rows = len({u["row"] for u in plan["updates"]})
        added_rows = len(plan["additions"])
        deleted_rows = len(plan["deletions"])
        calc_panels = post_diff["changed_panels"]

        summary = f"Revision [{plan['rev_tag']}]: cập nhật {updated_rows} lộ, thêm {added_rows} lộ, bỏ {deleted_rows} lộ"
        if calc_panels:
            summary += f" — {len(calc_panels)} tủ nhảy cấp CB/cáp: {', '.join(calc_panels[:6])}"
        elif updated_rows == 0 and added_rows == 0 and deleted_rows == 0:
            summary = f"Không phát hiện thay đổi nào so với file {Path(path).name}."

        state = _build_studio_state(engine=engine, workbook_name=target_wb, sheet=target_sheet)
        state["ai_summary"] = summary
        state["revision_marks"] = all_marks
        state["revision_report"] = {
            "rev_tag": plan["rev_tag"],
            "updated_rows": updated_rows,
            "updated_cells": len(plan["updates"]),
            "added_rows": added_rows,
            "deleted_rows": deleted_rows,
            "calc_changed_panels": calc_panels,
            "skipped_formulas": plan["skipped_formulas"],
            "marks": all_marks,
        }
        return _ok_result(summary, state)
    except Exception as exc:
        return _ok_result(f"Revision error: {exc}", {"error": str(exc)})


@mcp.tool(name="excel_apply_revision_file")
def excel_apply_revision_file(
    incoming_path: str | None = None,
    sheet: str | None = None,
    workbook_name: str | None = None,
    engine: str = "auto",
) -> str:
    """Apply an incoming revision Excel file onto the active schedule with red highlights and Comments."""
    res = app_apply_revision_file(
        incoming_path=incoming_path,
        sheet=sheet,
        workbook_name=workbook_name,
        engine=engine,
    )
    return json.dumps((res.structured_content or {}).get("revision_report", res.structured_content or {}), ensure_ascii=False, indent=2)


@mcp.tool(name="app_clear_revision_marks", meta=APP_ONLY_META)
def app_clear_revision_marks(
    range_ref: str | None = None,
    sheet: str | None = None,
    workbook_name: str | None = None,
    engine: str = "auto",
) -> CallToolResult:
    """App-only: clear red revision highlight, strikethrough, and Comments on the selected range."""
    try:
        res = com_engine.clear_revision_marks(
            range_ref=range_ref,
            sheet=sheet,
            workbook_name=workbook_name,
            engine=engine,
        )
        state = _build_studio_state(engine=engine, workbook_name=res["workbook"], sheet=res["sheet"])
        state["ai_summary"] = f"Đã xóa màu Note đỏ & Comment trên vùng {res['cleared_range']}."
        return _ok_result(state["ai_summary"], state)
    except Exception as exc:
        return _ok_result(f"Clear revision error: {exc}", {"error": str(exc)})


def main() -> None:
    mcp.run()


if __name__ == "__main__":
    main()
