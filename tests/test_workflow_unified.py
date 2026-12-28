from pathlib import Path

from openpyxl import load_workbook

from excel_mcp.cad_export import _lisp_data, drawing_data
from excel_mcp.design_workbook import parse_tncof_panel_rows
from excel_mcp.revision_engine import compute_revision_plan, diff_post_calc


def _load_tncof_rows(start_row: int, end_row: int):
    import pytest
    matches = list(Path(__file__).resolve().parents[2].glob("*Power Load Schedule*.xlsx"))
    if not matches:
        pytest.skip("Optional local TNCOF sample workbook not present.")
    source = matches[0]
    wb = load_workbook(source, read_only=True, data_only=True, keep_links=False)
    try:
        ws = wb["TRANS-02"]
        rows = []
        for idx, row in enumerate(
            ws.iter_rows(min_row=start_row, max_row=end_row, max_col=34, values_only=True),
            start=start_row,
        ):
            rows.append({
                "row": idx,
                "values": list(row),
                "strikethrough": False,
                "is_red_marked": idx == start_row + 1,
            })
        return rows
    finally:
        wb.close()


def test_parse_tncof_panel_rows_real_cabinets():
    mcc_rows = _load_tncof_rows(22, 34)
    mcc_res = parse_tncof_panel_rows(mcc_rows, sheet_name="TRANS-02")
    mcc = mcc_res["cabinet"]
    assert mcc["name"] == "MCC-CHILL&COOL"
    assert mcc["panel_uid"] == "MCC-CHILL&COOL"
    assert len(mcc["loads"]) >= 5
    assert mcc["loads"][0]["is_changed"] is True
    assert all(load["phase"] in {"R", "Y", "B", "RYB", "RYBN"} for load in mcc["loads"])

    mdb_rows = _load_tncof_rows(35, 72)
    # Mark one row as strikethrough (deleted) and ensure it is skipped
    mdb_rows[2]["strikethrough"] = True
    mdb_res = parse_tncof_panel_rows(mdb_rows, sheet_name="TRANS-02")
    mdb = mdb_res["cabinet"]
    assert mdb["name"] == "MDB-UTI.1"
    assert len(mdb["loads"]) >= 10
    # Verify 1-phase loads are auto-balanced across R/Y/B
    single_phases = {load["phase"] for load in mdb["loads"] if load["load_type"].startswith("1-")}
    if single_phases:
        assert single_phases.issubset({"R", "Y", "B"})

    # Verify CAD payload includes PANEL_UID and CHANGED flags
    payload = drawing_data([mcc], "A")
    meta = payload["CABINETS"][0]["META"]
    assert meta["PANEL_UID"] == "MCC-CHILL&COOL"
    assert payload["CABINETS"][0]["FEEDERS"][0]["CHANGED"] == 1
    lisp_text = _lisp_data(payload)
    assert '"PANEL_UID"' in lisp_text
    assert '"CHANGED"' in lisp_text


def test_revision_diff_protects_formulas_and_marks_changes():
    base_values = [
        [1, "MSB-02", None, "MAIN PANEL", 500, "3-DB", 380, 0.85, 1, 0.8, None, 400, None, 600, 800, 50, None, 240, "4C-240"],
        [None, "MSB-02", "MCC-CHILL", "TỦ CHILLER", 300, "3-DB", 380, 0.85, 1, None, None, 300, None, 536, 630, 50, None, 185, "4C-185"],
        [2, "DB-OFF", None, "OFFICE PANEL", 50, "3-DB", 380, 0.85, 1, 0.8, None, 40, None, 72, 100, 25, None, 25, "4C-25"],
        [None, "DB-OFF", "L1", "CHIẾU SÁNG 1", 2.0, "1-L", 220, 0.9, 1, None, None, 2.0, None, 10.1, 16, 10, None, 2.5, "3x1C-2.5 Cu/PVC"],
        [None, "DB-OFF", "S1", "Ổ CẮM 1", 3.0, "1-SO", 220, 0.9, 1, None, None, 3.0, None, 15.1, 20, 10, None, 2.5, "3C-2.5 Cu/PVC/PVC"],
        [None, "DB-OFF", "AC1", "ĐIỀU HÒA 1", 5.0, "3-M", 380, 0.85, 1, None, None, 5.0, None, 8.9, 16, 10, None, 2.5, "4C-2.5 Cu/XLPE/PVC"],
    ]
    base_formulas = [
        [1, "MSB-02", None, "MAIN PANEL", "=SUM(E16:E16)", "3-DB", 380, 0.85, 1, 0.8, None, "=E15*J15", None, "=L15*1.5", 800, 50, None, 240, "4C-240"],
        [None, "MSB-02", "MCC-CHILL", "TỦ CHILLER", "=L22", "3-DB", 380, 0.85, 1, None, None, "=E16", None, "=L16*1.5", 630, 50, None, 185, "4C-185"],
        [2, "DB-OFF", None, "OFFICE PANEL", "=SUM(E18:E20)", "3-DB", 380, 0.85, 1, 0.8, None, "=E17*J17", None, "=L17*1.5", 100, 25, None, 25, "4C-25"],
        [None, "DB-OFF", "L1", "CHIẾU SÁNG 1", 2.0, "1-L", 220, 0.9, 1, None, None, "=E18", None, "=L18*5", "=VLOOKUP(N18,T,2)", 10, None, 2.5, "3x1C-2.5 Cu/PVC"],
        [None, "DB-OFF", "S1", "Ổ CẮM 1", 3.0, "1-SO", 220, 0.9, 1, None, None, "=E19", None, "=L19*5", "=VLOOKUP(N19,T,2)", 10, None, 2.5, "3C-2.5 Cu/PVC/PVC"],
        [None, "DB-OFF", "AC1", "ĐIỀU HÒA 1", 5.0, "3-M", 380, 0.85, 1, None, None, "=E20", None, "=L20*2", "=VLOOKUP(N20,T,2)", 10, None, 2.5, "4C-2.5 Cu/XLPE/PVC"],
    ]
    incoming = [
        {"panel": "MSB-02", "circuit_id": "MCC-CHILL", "power": 350.0},  # formula =L22 must be skipped!
        {"panel": "DB-OFF", "circuit_id": "L1", "power": 4.5},           # update
        {"panel": "DB-OFF", "circuit_id": "S1", "power": 3.0},           # unchanged
        # AC1 omitted -> detected as DELETED
        {"panel": "DB-OFF", "circuit_id": "M2", "name": "QUẠT HÚT", "power": 7.5, "load_type": "3-M"},  # ADD
    ]

    plan = compute_revision_plan(base_values, base_formulas, incoming, start_row=15, rev_tag="Rev 27/12")
    assert len(plan["skipped_formulas"]) == 1
    assert plan["skipped_formulas"][0]["cell"] == "E16"
    assert plan["skipped_formulas"][0]["formula"] == "=L22"

    assert len(plan["updates"]) == 1
    assert plan["updates"][0]["cell"] == "E18"
    assert "Cũ: 2 -> Mới: 4.5" in plan["updates"][0]["note"]

    assert len(plan["additions"]) == 1
    assert plan["additions"][0]["panel"] == "DB-OFF"
    assert plan["additions"][0]["after_row"] == 20

    assert len(plan["deletions"]) == 1
    assert plan["deletions"][0]["circuit_id"] == "AC1"
    assert "DELETED" in plan["deletions"][0]["note"]

    # Simulate post-recalculation CB jump on L1 (16 -> 25)
    post_values = [list(r) for r in base_values]
    post_values[3][14] = 25
    post_values[3][18] = "3x1C-4 Cu/PVC"
    post_diff = diff_post_calc(base_values, post_values, start_row=15, rev_tag="Rev 27/12")
    assert post_diff["changed_panels"] == ["DB-OFF"]
    assert {m["cell"] for m in post_diff["calc_marks"]} == {"O18", "S18"}


def test_autolisp_balanced_and_has_xdata_upsert():
    root = Path(__file__).resolve().parents[1]
    lsp_path = root / "VeSoDoDonTuyen_UI.lsp"
    if not lsp_path.is_file():
        lsp_path = root.parent / "VeSoDoDonTuyen_UI.lsp"
    text = lsp_path.read_text(encoding="utf-8")
    depth = 0
    in_str = False
    esc = False
    in_cmt = False
    for ch in text:
        if in_cmt:
            if ch == "\n":
                in_cmt = False
            continue
        if in_str:
            if esc:
                esc = False
            elif ch == "\\":
                esc = True
            elif ch == '"':
                in_str = False
            continue
        if ch == ";":
            in_cmt = True
        elif ch == '"':
            in_str = True
        elif ch == "(":
            depth += 1
        elif ch == ")":
            depth -= 1
            assert depth >= 0, "Unmatched closing parenthesis in VeSoDoDonTuyen_UI.lsp"
    assert depth == 0 and not in_str
    for symbol in ("MEP_SLD_PANEL", "sld:find-cabinet-by-id", "E-SLD-REV", "c:VESLD_LIST", "c:VESLD_GANTHE", "c:VESLD_XOA", "c:VESLD_CLEARREV"):
        assert symbol in text

