from pathlib import Path

import pytest
from openpyxl import load_workbook

from excel_mcp.cad_export import _lisp_data, drawing_data
from excel_mcp.design_workbook import read_design, sample_design, write_design


def test_supplied_schedule_maps_to_cabinet_and_feeder():
    source = next(Path(__file__).resolve().parents[2].glob("*Power Load Schedule*.xlsx"))
    design = read_design(source)
    panel = next(c for c in design["cabinets"] if c["sheet"] == "TRANS-02" and c["name"] == "MSB-02")
    feeder = next(load for load in panel["loads"] if load["id"] == "MDB-UTI.1")
    assert feeder["name"].startswith("TỦ NGUỒN")
    assert feeder["power"] == pytest.approx(275.891)
    assert feeder["voltage"] == 380
    assert feeder["phase"] == "RYB"
    assert not any(c.get("sheet") in {"TRANS-01 (2)", "Parameter Table", "Prameter Table 01"}
                   for c in design["cabinets"])


def test_export_round_trip_preserves_data_and_source(tmp_path):
    design = sample_design()
    first = design["cabinets"][0]["loads"][0]
    first.update(name='=Equipment "A"', demand=0.8, current=4.1)
    target = tmp_path / "design.xlsx"
    write_design(target, design)
    workbook = load_workbook(target)
    try:
        assert workbook.active["C18"].data_type == "s"
    finally:
        workbook.close()
    imported = read_design(target)
    load = imported["cabinets"][0]["loads"][0]
    assert (load["name"], load["demand"], load["current"]) == ('=Equipment "A"', 0.8, 4.1)
    assert (load["wire_type"], load["wire_size"]) == ("Dây đơn", "1.5")
    assert imported["cabinets"][0]["mba_kva"] == "1000"
    with pytest.raises(ValueError, match="giữ nguyên workbook nguồn"):
        write_design(target, imported)


def test_drawing_payload_preserves_current_and_checks_phase():
    cabinets = sample_design()["cabinets"]
    assert [panel["name"] for panel in cabinets] == ["DB-OFF", "DB-OFF (2)", "DB-OFF (3)", "DB-OFF (4)"]
    cabinets[0]["loads"][0].update(current=5.5, name='Đèn "A"')
    cabinets[0]["loads"][2].update(phase="RYBN")
    data = drawing_data(cabinets, "A")
    feeder = data["CABINETS"][0]["FEEDERS"][0]
    assert feeder["IY"] == 5.5 and feeder["IR"] == feeder["I3P"] == 0
    assert data["CABINETS"][0]["FEEDERS"][2]["TAG2"] == "MCCB-4P"
    assert data["CABINETS"][0]["META"]["PCAL"] == "6.40"
    assert r'Đèn \"A\"' in _lisp_data(data)
    cabinets[0]["loads"][0]["phase"] = ""
    with pytest.raises(ValueError, match="chọn pha"):
        drawing_data(cabinets, "A")
