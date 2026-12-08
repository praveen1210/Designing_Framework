"""
Checks the Python engine against values Excel itself calculated, for all three
sheets (SST-BODY, SST-LEG, SST-RC).

    pip install pytest openpyxl
    pytest -v

For each sheet: case 1 = the workbook as saved, case 2 = different yellow
inputs, recalculated by a spreadsheet engine. If the workbook is found in the
repo root, extra tests read it live, so a formula change in Excel shows up here.
"""
import json
import math
import sys
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "engine"))
sys.path.insert(0, str(ROOT / "tools"))

from prop_sst import (  # noqa: E402
    SHEETS, SHEET_CELLS, SstInputs, calculate, default_inputs, extn_label, title_block,
)

GOLDEN = json.loads((ROOT / "tests" / "expected_sst.json").read_text(encoding="utf-8"))
WORKBOOK = ROOT / "PROP_Calculator(Square).xlsx"
TOL = 1e-6
IDS = [c["name"] for c in GOLDEN["cases"]]


def _check(case):
    sheet = case["sheet"]
    res = calculate(SstInputs.from_dict(case["inputs"], sheet), sheet)
    for key, expected in case["results"].items():
        assert getattr(res, key) == pytest.approx(expected, abs=TOL), key
    assert len(res.rows) == len(case["rows"]) == 9
    for got, exp in zip(res.rows, case["rows"]):
        assert got.label == exp["label"]
        for _, key in SHEET_CELLS[sheet]["table"]:
            assert getattr(got, key) == pytest.approx(exp[key], abs=TOL), f"{exp['label']} {key}"


@pytest.mark.parametrize("case", GOLDEN["cases"], ids=IDS)
def test_matches_excel_golden(case):
    _check(case)


@pytest.mark.skipif(not WORKBOOK.exists(), reason="workbook not in repo root")
@pytest.mark.parametrize("sheet", list(SHEETS))
def test_matches_live_workbook(sheet):
    from export_expected import export
    _check(export(str(WORKBOOK), sheet))


@pytest.mark.parametrize("sheet,f91", [("SST-BODY", 25365.76), ("SST-LEG", 455055), ("SST-RC", 25365.76)])
def test_defaults_match_excel(sheet, f91):
    assert default_inputs(sheet).base_width_conc_lvl == f91


def test_body_table_shown_to_2_decimals():
    res = calculate(SstInputs())
    assert f"{res.rows[0].l1:.2f}" == "23331.48"
    assert f"{res.rows[2].l2:.2f}" == "25365.76"
    assert f"{res.rows[8].l3_diag:.2f}" == "45373.28"


def test_leg_is_half_of_full_width():
    inp = default_inputs("SST-LEG")
    leg = calculate(inp, "SST-LEG")
    assert leg.rows[2].l2 == pytest.approx(inp.base_width_conc_lvl / 2)
    assert f"{leg.rows[0].l1:.2f}" == "226510.36"


# ---------------- RC ----------------
def test_rc_c25_is_c27_plus_c29_when_blank():
    res = calculate(default_inputs("SST-RC"), "SST-RC")
    assert res.conc_to_gl == 2225                       # "2225 = 225 + 2000"
    assert res.existing_stub_height == pytest.approx(1225.71)   # E87 = C25 - C27 - C17
    res = calculate(SstInputs.from_dict({"rc_height": 2500}, "SST-RC"), "SST-RC")
    assert res.conc_to_gl == 2725


def test_rc_typed_c25_wins():
    res = calculate(SstInputs.from_dict({"conc_to_gl": 2400}, "SST-RC"), "SST-RC")
    assert res.conc_to_gl == 2400


def test_rc_has_top_of_existing_stub_column():
    res = calculate(default_inputs("SST-RC"), "SST-RC")
    assert f"{res.rows[0].lt:.2f}" == "12204.72"
    assert [k for _, k in SHEET_CELLS["SST-RC"]["table"]] == \
        ["l1", "l1_diag", "l2", "l2_diag", "lt", "lt_diag", "l3", "l3_diag"]


def test_rc_cells_are_shifted_two_columns():
    rc, body = SHEET_CELLS["SST-RC"], SHEET_CELLS["SST-BODY"]
    assert (body["hole_gap"], rc["hole_gap"]) == ("T35", "V35")
    assert (body["client"], rc["client"]) == ("L65", "N65")
    assert rc["doc_no"][0] == "P80" and rc["doc_no"][-1] == "AI80"
    assert rc["top_of_stub_height"] == "C17" and rc["stub_below_gl"] == "C40"


def test_diagonal_is_side_times_root2():
    for sheet in SHEETS:
        for r in calculate(default_inputs(sheet), sheet).rows:
            assert r.l2_diag == pytest.approx(r.l2 * math.sqrt(2))


def test_bad_input_rejected():
    with pytest.raises(ValueError):
        calculate(SstInputs(slope_vertical=0))
    with pytest.raises(ValueError):
        calculate(SstInputs(), "SST-ARM")


@pytest.mark.parametrize("ext,label", [(-3000, "-3.0M BODY EXTN"), (0, "+0.0M BODY EXTN"), (9000, "+9.0M BODY EXTN")])
def test_extension_labels(ext, label):
    assert extn_label(ext) == label


# ---------------- title block / drawing labels ----------------
@pytest.mark.parametrize("case", GOLDEN["cases"], ids=IDS)
def test_title_block_defaults_match_excel(case):
    labels = title_block(SstInputs.from_dict(case["inputs"], case["sheet"]))
    for key, expected in case["labels"].items():
        if key == "doc_no":   # Excel strip holds 20 characters; the page allows 25
            assert labels[key][:len(expected)] == expected and not any(labels[key][len(expected):])
        else:
            assert labels[key] == expected, key


def test_title_block_blank_fields_follow_excel_links():
    tb = title_block(SstInputs(dsgn_name="ABC", chkd_name="XYZ", appd_name="PQR", dsgn_date="01.01.27"))
    assert (tb["rev_designed"], tb["rev_drawn"], tb["rev_approved"]) == ("ABC", "XYZ", "PQR")
    assert tb["chkd_date"] == tb["appd_date"] == "01.01.27"


def test_title_block_overrides_win():
    tb = title_block(SstInputs(rev_checked="KMR", chkd_date="05.01.27", appd_date="06.01.27"))
    assert tb["rev_checked"] == "KMR"
    assert (tb["chkd_date"], tb["appd_date"]) == ("05.01.27", "06.01.27")


def test_doc_no_one_char_per_box():
    tb = title_block(SstInputs(doc_no="ABC"))
    assert tb["doc_no"][:4] == ["A", "B", "C", ""] and len(tb["doc_no"]) == 25
    full = title_block(SstInputs(doc_no="O240-T-TL-0S-DC-XXXX-1234"))   # 25 characters
    assert "".join(full["doc_no"]) == "O240-T-TL-0S-DC-XXXX-1234"


def test_balloon_default_is_51():
    assert title_block(SstInputs())["balloon_mark"] == "51"


def test_job_no_and_title_per_sheet():
    body, rc = title_block(default_inputs("SST-BODY")), title_block(default_inputs("SST-RC"))
    assert body["job_no"] == rc["job_no"] == "O24016-T-TL"
    assert body["title"].startswith("GA OF PROP TYPE SST") and rc["title"].endswith("(ONE CORNER ONLY)")
    assert (SHEET_CELLS["SST-BODY"]["title"], SHEET_CELLS["SST-RC"]["title"]) == ("R74", "T74")
    assert (SHEET_CELLS["SST-BODY"]["job_no"], SHEET_CELLS["SST-RC"]["job_no"]) == ("N73", "P73")
