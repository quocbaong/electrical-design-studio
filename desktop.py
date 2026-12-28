"""One desktop window for Excel and single-line electrical design."""
from __future__ import annotations

import os
import sys
import traceback
from pathlib import Path

ROOT = Path(__file__).resolve().parent
ASSETS = ROOT / "src" / "excel_mcp" / "assets"
RENDERER = ROOT / "VeSoDoDonTuyen_UI.lsp" if (ROOT / "VeSoDoDonTuyen_UI.lsp").is_file() else ROOT.parent / "VeSoDoDonTuyen_UI.lsp"
PORTABLE = os.environ.get("ELECTRICAL_STUDIO_PORTABLE") == "1"
user_data = Path(os.environ.get("LOCALAPPDATA") or Path.home()) / "ElectricalDesignStudio"
DATA_DIR = Path(os.environ.get("ELECTRICAL_STUDIO_DATA_DIR", user_data))
CONFIG_PATH = Path(os.environ.setdefault("EXCEL_STUDIO_CONFIG", str(DATA_DIR / "studio_config.json")))

source_root = ROOT
if PORTABLE and ROOT.parent.parent.name == "dist":
    candidate = ROOT.parent.parent.parent
    if (candidate / "build_desktop.py").is_file():
        source_root = candidate
legacy_config = source_root / "studio_config.json"
if legacy_config.is_file() and not CONFIG_PATH.exists():
    CONFIG_PATH.parent.mkdir(parents=True, exist_ok=True)
    try:
        with CONFIG_PATH.open("xb") as config:
            config.write(legacy_config.read_bytes())
    except FileExistsError:
        pass

if PORTABLE or sys.stdout is None or sys.stderr is None:
    DATA_DIR.mkdir(parents=True, exist_ok=True)

sys.path.insert(0, str(ROOT / "src"))

# pythonw.exe khong co console: ghi log ra file
if sys.stdout is None or sys.stderr is None:
    sys.stdout = sys.stderr = open(DATA_DIR / "excel_studio.log", "a", encoding="utf-8", buffering=1)

import webview

from excel_mcp import cad_export, com_engine, design_workbook, mcp_server

ALLOWED = {
    "app_refresh_state", "app_sync_grid_to_excel", "app_read_selection", "app_pick_and_load_file",
    "app_set_template", "app_set_api_key", "app_duplicate_sheet", "app_clone_template",
    "app_ai_execute", "app_quick_action", "app_send_selection_to_sld",
    "app_apply_revision_file", "app_clear_revision_marks",
    "excel_new_workbook", "excel_open_file", "excel_save_workbook", "excel_write_cell",
}


class Api:
    def call_tool(self, name: str, params: dict | None = None) -> dict:
        try:
            if name not in ALLOWED:
                raise ValueError(f"Lenh khong ho tro: {name}")
            res = getattr(mcp_server, name)(**(params or {}))
            if isinstance(res, str):
                return {"content": [{"type": "text", "text": res}]}
            return res.model_dump(by_alias=True, exclude_none=True, mode="json")
        except Exception as exc:
            traceback.print_exc()
            return {"isError": True, "content": [{"type": "text", "text": str(exc)}]}

    def design_action(self, action: str, params: dict | None = None) -> dict:
        params = params or {}
        try:
            if action == "sample":
                return {"design": design_workbook.sample_design()}
            if action == "pick":
                paths = webview.windows[0].create_file_dialog(
                    webview.FileDialog.OPEN, file_types=("Workbook Excel (*.xlsx;*.xlsm)",),
                )
                return {"design": design_workbook.read_design(paths[0])} if paths else {"cancelled": True}
            if action == "read":
                return {"design": design_workbook.read_design(params["path"])}
            if action == "active":
                status = com_engine.get_engine_status()
                current = status.get(status.get("active_engine"), {})
                workbook = next((item for item in current.get("workbooks", [])
                                 if item["name"] == current.get("active_workbook")), None)
                if not workbook or not Path(workbook["full_name"]).is_file():
                    raise ValueError("Mở và lưu workbook .xlsx hoặc .xlsm trong Excel/WPS trước.")
                return {"design": design_workbook.read_design(workbook["full_name"])}
            if action == "export":
                filename = webview.windows[0].create_file_dialog(
                    webview.FileDialog.SAVE, save_filename="So-do-don-tuyen.xlsx",
                    file_types=("Workbook Excel (*.xlsx)",),
                )
                if not filename:
                    return {"cancelled": True}
                path = filename if isinstance(filename, str) else filename[0]
                output = design_workbook.write_design(path, params["design"])
                return {"message": f"Đã xuất {output.name}.", "path": str(output)}
            if action == "draw":
                return {"message": cad_export.send_drawing(params["cabinets"], params["unit"], RENDERER)}
            raise ValueError("Yêu cầu thiết kế không hợp lệ.")
        except Exception as exc:
            traceback.print_exc()
            return {"error": str(exc)}


def pick_file(title: str = "") -> str | None:
    """Hop thoai chon file cua cua so (thay cho tkinter)."""
    picked = webview.windows[0].create_file_dialog(
        webview.FileDialog.OPEN,
        file_types=("Excel files (*.xlsx;*.xlsm;*.xls;*.et)", "All files (*.*)"),
    )
    return picked[0] if picked else None


def main() -> None:
    mcp_server._pick_excel_file_dialog = pick_file
    webview.create_window(
        "Electrical Design Studio",
        str(ASSETS / "host.html"),
        js_api=Api(),
        width=1150,
        height=850,
        min_size=(800, 600),
        maximized=True,
    )
    if PORTABLE:
        webview.start(private_mode=False, storage_path=str(DATA_DIR / "webview"))
    else:
        webview.start()


if __name__ == "__main__":
    try:
        main()
    except Exception:
        traceback.print_exc()
        if sys.platform == "win32":
            import ctypes
            ctypes.windll.user32.MessageBoxW(0, traceback.format_exc()[-1500:], "Electrical Design Studio", 0x10)
        raise
