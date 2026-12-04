"""
Read the inputs and results that Excel saved in the workbook and write them as
golden test cases (JSON), one per sheet.

    python tools/export_expected.py "PROP_Calculator(Square).xlsx" tests/expected_sst.json

Run it again whenever the Excel formulas change, then run the tests.
"""
import json
import sys
import warnings
from pathlib import Path

import openpyxl

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "engine"))
from prop_sst import SHEETS, SHEET_CELLS, RESULT_CELLS, LINK_KEYS  # noqa: E402

warnings.filterwarnings("ignore")  # openpyxl warns about embedded pictures

NUMERIC_INPUTS = ["top_of_stub_height", "conc_to_gl", "stub_below_gl", "leg_width", "plate_dim_1",
                  "plate_dim_2", "hole_gap", "slope_vertical", "slope_horizontal", "base_width_conc_lvl",
                  "rc_conc_to_gl", "rc_height"]
TEXT_INPUTS = ["leg_size_text_2", "leg_size_text_3", "hole_text", "slotted_hole_text", "angle_size_text"]
LABEL_KEYS = ["tower_slope_label", "rev_date", "rev_no", "rev_desc", "rev_designed", "rev_checked", "rev_drawn",
              "rev_checked_2", "rev_approved", "client", "project", "dsgn_name", "drwn_name", "chkd_name",
              "appd_name", "dsgn_date", "drwn_date", "chkd_date", "appd_date", "job_no", "title"]


def text(v):
    return "" if v is None else str(v)


def export(xlsx_path: str, sheet: str = "SST-BODY") -> dict:
    ws = openpyxl.load_workbook(xlsx_path, data_only=True)[SHEETS[sheet]["title"]]
    cells = SHEET_CELLS[sheet]
    inputs = {k: ws[cells[k]].value for k in NUMERIC_INPUTS + TEXT_INPUTS if k in cells}
    return {
        "sheet": sheet,
        "inputs": inputs,
        "results": {k: ws[c].value for k, c in RESULT_CELLS[sheet].items()},
        "rows": [
            {"label": ws[f"D{r}"].value, **{k: ws[f"{col}{r}"].value for col, k in cells["table"]}}
            for r in range(74, 83)
        ],
        # text Excel shows in the title block (numbers as Excel prints them, e.g. 0 -> "0");
        # link fields are compared with what the formula shows
        "labels": {**{k: text(ws[cells[k]].value) for k in LABEL_KEYS},
                   "doc_no": [text(ws[c].value) for c in cells["doc_no"]]},
    }


if __name__ == "__main__":
    src = sys.argv[1]
    out = sys.argv[2] if len(sys.argv) > 2 else "tests/expected_sst.json"
    cases = []
    for sh in SHEETS:
        c = export(src, sh)
        c["name"] = f"{sh}: Excel as saved"
        cases.append(c)
    json.dump({"source": Path(src).name, "cases": cases}, open(out, "w", encoding="utf-8"), indent=2, ensure_ascii=False)
    print("written", out)
