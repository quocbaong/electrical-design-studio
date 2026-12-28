"""Unit and smoke tests for Excel Studio MCP."""

from __future__ import annotations

import json
from pathlib import Path

import openpyxl

from excel_mcp import com_engine, mcp_server


def test_app_html_built():
    html = mcp_server.get_studio_html()
    assert "Excel Studio" in html
    assert "excel_open_studio" not in html or "app_refresh_state" in html
    assert len(html.encode("utf-8")) < 10 * 1024 * 1024


def test_engine_status_returns_valid_structure():
    status = com_engine.get_engine_status()
    assert "excel" in status
    assert "wps" in status
    assert isinstance(status["excel"]["connected"], bool)
    assert isinstance(status["wps"]["connected"], bool)


def test_hex_to_ole_color():
    assert com_engine._hex_to_ole_color("#FF0000") == 0x0000FF
    assert com_engine._hex_to_ole_color("#00FF00") == 0x00FF00
    assert com_engine._hex_to_ole_color("#0000FF") == 0xFF0000


def test_offline_inspect_openpyxl(tmp_path: Path):
    xlsx = tmp_path / "sample.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Data"
    ws.append(["Item", "Qty", "Price"])
    ws.append(["Cable", 10, 5000])
    wb.save(xlsx)

    res = com_engine.offline_inspect(str(xlsx))
    assert res["engine"] == "openpyxl"
    assert res["sheet"] == "Data"
    assert res["values"][0] == ["Item", "Qty", "Price"]
    assert res["values"][1] == ["Cable", 10, 5000]


def test_mcp_open_studio_tool_result():
    res = mcp_server.excel_open_studio()
    assert res.content
    assert res.structured_content is not None
    assert "status" in res.structured_content
    data = json.loads(mcp_server.excel_status())
    assert "excel" in data and "wps" in data


def test_app_set_and_clear_template(tmp_path: Path, monkeypatch):
    monkeypatch.setattr(mcp_server, "_config_path", lambda: tmp_path / "studio_config.json")
    xlsx = tmp_path / "tpl.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Mau"
    ws.append(["STT", "Hạng mục", "Đơn giá", "Thành tiền"])
    ws.append([1, "Tủ điện", 1000, "=C2*2"])
    wb.save(xlsx)

    res = mcp_server.app_set_template(path=str(xlsx))
    assert res.structured_content["template"]["name"] == "tpl.xlsx"
    assert res.structured_content["template"]["sheet"] == "Mau"
    tpl = mcp_server._load_template()
    assert tpl["path"].lower().endswith("tpl.xlsx")
    assert "D2: =C2*2" in tpl["cells"]

    cleared = mcp_server.app_set_template(clear=True)
    assert cleared.structured_content["template"] is None


def test_compact_cells_skips_empty():
    cells = com_engine.compact_cells([[None, "A"], [None, None], [5, ""]])
    assert cells == ["B1: A", "A3: 5"]
