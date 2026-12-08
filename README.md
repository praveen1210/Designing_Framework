# PROP TYPE SST FOR RECTANGULAR TOWER — Design Framework

Fill in the values and get the full GA sheet (drawing + body extension table) as a
PDF file, a print-out, or your own Excel workbook filled with the same values.

**Hosted:** https://praveen1210.github.io/Designing_Framework/
(GitHub Pages, deployed from the `web/` folder by `.github/workflows/pages.yml` on every push to `pkr-sample`)

Prop types (one sheet each in `PROP_Calculator(Square).xlsx`):

| PROP TYPE | Excel sheet |
|---|---|
| BODY EXTN | PROP TYPE SST-BODY |
| LEG EXTN | PROP TYPE SST-LEG |
| RC | PROP TYPE SST-RC |

```
web/index.html              the page (open it, or use the hosted link)
web/prop_engine.js          calculation engine + which cell holds what, per prop type
web/sst_*_template.js       drawing background + field positions per prop type (generated)
web/logos.js                default client logos (generated from logo/)
web/excel_export.js         Export Excel: fills the workbook in the browser
web/excel_template.js       the workbook itself, embedded (generated)
web/pdf_export.js           Export PDF: writes the A3 PDF file in the browser
logo/                       default client logos (PNG/JPG; file name = name in the dropdown)
engine/prop_sst.py          same engine in Python (tests, batch / DXF later)
tests/                      checks both engines against Excel-calculated values
tools/                      rebuild the generated files (see below)
lisp/PROP1_AUTO.LSP         parked until the AutoCAD requirement is final
```

## Using the page

1. Pick the **PROP TYPE** (BODY EXTN / LEG EXTN / RC) at the top. Each keeps its own values,
   remembered in the browser.
2. Type the values in the boxes; the drawing underneath updates straight away.
   Grey text = the field follows the Excel formula (e.g. revision "Designed" = DSGN name);
   type to override, clear to follow again.
   RC: "Conc. level total" (C25) left blank = C27 + C29, like the "2225 = 225 + 2000" on the sheet.
   Job No. and Title (one line per row, as on the drawing) are in the Title block panel.
   Doc. No. takes up to 25 characters; the strip on the drawing is drawn as 25 boxes.
   A long client name or Job No. is made smaller to fit its box (the client name never runs
   behind the logo); the exported Excel uses a matching smaller font.
3. **Client logo**: pick ADANI / CPTCL / POWERGRID, or **Add logo** to upload another image.
   Added logos are kept in that browser; **Save inputs** puts the logo inside the .json so it
   travels with the file. To make a logo a default for everyone, put it in `logo/` and run
   `python tools/build_logos.py`.
4. **Preview** shows the drawing full screen (Esc to close). On the drawing: zoom − / + /
   Fit / 1:1 (Ctrl + wheel), drag to pan, minimize, maximize. **Input Markers** (yellow when on)
   highlights the editable values on the drawing; they are never printed.
5. **Export PDF** downloads `PROP_<type>_<date>.pdf` (A3 landscape, 300 dpi). **Print** opens the
   print dialog (A3, landscape, margins *None*).
6. **Export Excel** → `PROP_<type>_<date>.xlsx`: only the selected prop type's sheet, with its
   chosen logo and the balloon number. Values only: the formulas on the drawing
   are replaced by their values and the calculation rows under the drawing are removed, so the file
   (and anything printed or saved from it) shows the drawing only.
7. **Dark mode / Light mode** button at the top right; the choice is remembered. The drawing stays white.

The calculation table and summary are not shown on the page; they appear on the drawing
and in the exported Excel only.

## Tests

```
pip install -r requirements.txt
pytest -v                                 # Python engine vs Excel, all prop types
node --test tests/engine_parity.test.js   # browser engine vs Excel, all prop types
node --test tests/excel_export.test.js    # Export Excel: values only, nothing below the drawing
```

For each prop type: the workbook as saved, plus different inputs recalculated by a
spreadsheet engine. A further test reads `PROP_Calculator(Square).xlsx` live, so a
formula change in Excel fails until the engines are updated.

## When the Excel changes

| Change | Run |
|---|---|
| any change (so Export Excel uses it) | `python tools/build_excel_template.py` |
| formulas | update both engines, then `python tools/export_expected.py "PROP_Calculator(Square).xlsx" tests/expected_sst.json` |
| drawing / cell layout (needs LibreOffice) | `python tools/build_template.py "PROP_Calculator(Square).xlsx" --sheet SST-BODY` (and `SST-LEG`, `SST-RC`) |
| default logos | `python tools/build_logos.py` |

## Notes

- RC sits two columns to the right of BODY/LEG in the Excel; `SHEET_CELLS` in the engines
  holds that map, so the page, tests and Excel export never hard-code cell addresses.
- Excel quirks kept as-is (override them on the page if they are wrong): the revision
  "CHECKED" cell shows the label "CHKD" (formula points at the label cell), and revision
  "DRAWN" shows the CHKD name.
- Hole gauge uses `150 − hole gap` like the Excel; the 150 is fixed in the sheet.
- LEG EXTN F91 is 455055 in the Excel (BODY and RC use 25365.76).
