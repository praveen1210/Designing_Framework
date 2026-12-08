"""
Rebuild a drawing template (web/sst_body_template.js, sst_leg_template.js, sst_rc_template.js)
from its Excel sheet.

Run this when the drawing or the cell layout in the Excel changes:

    python tools/build_template.py "PROP_Calculator(Square).xlsx" --sheet SST-BODY
    python tools/build_template.py "PROP_Calculator(Square).xlsx" --sheet SST-LEG
    python tools/build_template.py "PROP_Calculator(Square).xlsx" --sheet SST-RC

What it does:
 1. Copies the workbook and blanks the label cells (yellow inputs, calculated labels,
    the table, title-block fields) at XML level, so pictures and shapes are kept.
    The client logo picture is taken out too (the page draws the chosen logo there).
 2. Copies it again with each label cell filled with its own marker colour; the
    balloon circle and the logo picture get a marker colour as well.
 3. Prints both to PDF with LibreOffice and rasterises the sheet's page at 200 dpi.
 4. Finds each marker colour -> pixel box of that field on the page.
 5. Removes leftover yellow from the background and writes the template JS.

Which cell holds which value comes from engine/prop_sst.py (SHEET_CELLS), so the
fields are named (e.g. "hole_gap", "table.0.l1", "doc_no.3"), not cell addresses.

Needs: LibreOffice (soffice on PATH or --soffice), pip install openpyxl pymupdf pillow numpy
"""
import argparse
import base64
import io
import json
import re
import shutil
import subprocess
import sys
import tempfile
import warnings
import zipfile
from pathlib import Path

try:
    import pymupdf as fitz
except ImportError:  # older versions
    import fitz
import numpy as np
import openpyxl
from PIL import Image

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "engine"))
from prop_sst import SHEETS, SHEET_CELLS  # noqa: E402

warnings.filterwarnings("ignore")

# Named fields drawn on the sheet (F91 lives in the calculation block, off the page)
DRAWN_KEYS = [
    # inputs
    "top_of_stub_height", "conc_to_gl", "rc_conc_to_gl", "rc_height", "stub_below_gl",
    "leg_width", "leg_size_text_2", "leg_size_text_3", "hole_text", "slotted_hole_text",
    "plate_dim_1", "plate_dim_2", "hole_gap", "angle_size_text", "slope_vertical", "slope_horizontal",
    "tower_slope_label",
    # values calculated from the inputs
    "gauge_half", "gauge_half_2", "slope_horizontal_2", "slope_face_length", "slope_develop_length",
    # title block
    "rev_date", "rev_no", "rev_desc", "rev_designed", "rev_checked", "rev_drawn", "rev_checked_2",
    "rev_approved", "client", "project", "dsgn_name", "drwn_name", "chkd_name", "appd_name",
    "dsgn_date", "drwn_date", "chkd_date", "appd_date", "job_no", "title",
]

# Rotated dimension values stacked along one vertical dimension line, top to bottom.
# Excel top-aligns them in their cells; on the drawing each value belongs centred
# between two dimension ticks, so the ticks are found in the drawing itself.
VERTICAL_DIM_STACKS = [["plate_dim_1", "plate_dim_2"]]   # 70 / 50

# Shapes that get a text field: field name -> preset geometry of the shape in the drawing
SHAPE_FIELDS = {"balloon_mark": "flowChartConnector"}   # empty circle next to the angle size (51)
LOGO_FIELD = "logo"                                       # client logo picture in the title block
DOC_NO_BOXES = 25   # the 20 doc. no. cells are redrawn as one strip of 25 boxes
DPI = 200


def field_cells(sheet: str) -> dict:
    """{field name: cell} for every text field drawn on this sheet."""
    cells = SHEET_CELLS[sheet]
    out = {k: cells[k] for k in DRAWN_KEYS if k in cells}
    for i, ref in enumerate(cells["doc_no"]):
        out[f"doc_no.{i}"] = ref
    for r in range(9):
        for col, key in cells["table"]:
            out[f"table.{r}.{key}"] = f"{col}{74 + r}"
    return out


def sheet_xml_path(z: zipfile.ZipFile, sheet_name: str) -> str:
    wb = z.read("xl/workbook.xml").decode("utf8")
    rels = z.read("xl/_rels/workbook.xml.rels").decode("utf8")
    rid = re.search(r'<sheet [^>]*name="%s"[^>]*r:id="([^"]+)"' % re.escape(sheet_name), wb).group(1)
    target = re.search(r'Id="%s"[^>]*Target="([^"]+)"' % rid, rels) or \
        re.search(r'Target="([^"]+)"[^>]*Id="%s"' % rid, rels)
    return "xl/" + target.group(1).lstrip("/").replace("xl/", "")


def drawing_xml_path(z: zipfile.ZipFile, sheet_xml: str):
    rels_path = sheet_xml.replace("worksheets/", "worksheets/_rels/") + ".rels"
    try:
        rels = z.read(rels_path).decode("utf8")
    except KeyError:
        return None
    m = re.search(r'Target="([^"]*drawings/[^"]+)"', rels)
    return "xl/drawings/" + m.group(1).split("drawings/")[1] if m else None


def logo_rel_id(drawing_xml: str, client_row: int):
    """r:embed id of the picture anchored on the client row (the client logo)."""
    for m in re.finditer(r"<xdr:(twoCellAnchor|oneCellAnchor)[^>]*>(.*?)</xdr:\1>", drawing_xml, re.S):
        body = m.group(2)
        emb = re.search(r'r:embed="([^"]+)"', body)
        row = re.search(r"<xdr:from>.*?<xdr:row>(\d+)</xdr:row>", body, re.S)
        if emb and row and int(row.group(1)) + 1 == client_row:
            return emb.group(1)
    return None


def marker_rgb(i: int) -> str:
    return "%02X%02XE7" % (3 + 3 * (i % 80), 0x7B + 8 * (i // 80))


def png_bytes(rgba, size=(8, 8)) -> bytes:
    buf = io.BytesIO()
    Image.new("RGBA", size, rgba).save(buf, "PNG")
    return buf.getvalue()


def rewrite(src: Path, dst: Path, edits: dict, extra: dict = None):
    """Copy the xlsx, applying edits {part path: fn(xml) -> xml} and adding extra {path: bytes}."""
    with zipfile.ZipFile(src) as zi, zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zo:
        for item in zi.infolist():
            if item.filename == "xl/calcChain.xml":
                continue
            data = zi.read(item.filename)
            if item.filename in edits:
                data = edits[item.filename](data.decode("utf8")).encode("utf8")
            elif item.filename == "[Content_Types].xml":
                data = re.sub(rb'<Override PartName="/xl/calcChain.xml"[^>]*/>', b"", data)
            elif item.filename == "xl/_rels/workbook.xml.rels":
                data = re.sub(rb'<Relationship [^>]*calcChain[^>]*/>', b"", data)
            zo.writestr(item, data)
        for path, data in (extra or {}).items():
            zo.writestr(path, data)


def blank_cells(xml: str, cells, style_for=None) -> str:
    for c in cells:
        def repl(m):
            s = style_for(c) if style_for else (m.group(1) or "")
            return f'<c r="{c}"{s}/>'
        xml, n = re.subn(r'<c r="%s"( s="\d+")?[^>]*?(?:/>|>.*?</c>)' % c, repl, xml, count=1)
        if n != 1:
            raise SystemExit(f"cell {c} not found in sheet XML")
    return xml


def add_marker_styles(src: Path, dst: Path, cells):
    """Append one solid-fill cell style per cell; return ({cell: colour}, {cell: style index})."""
    with zipfile.ZipFile(src) as z:
        styles = z.read("xl/styles.xml").decode("utf8")
    fills_m = re.search(r'<fills count="(\d+)">(.*?)</fills>', styles, re.S)
    xfs_m = re.search(r'<cellXfs count="(\d+)">(.*?)</cellXfs>', styles, re.S)
    nf, nx = int(fills_m.group(1)), int(xfs_m.group(1))
    colors, new_fills, new_xfs, style_idx = {}, "", "", {}
    for i, c in enumerate(cells):
        rgb = marker_rgb(i)
        colors[c] = rgb
        new_fills += f'<fill><patternFill patternType="solid"><fgColor rgb="FF{rgb}"/><bgColor indexed="64"/></patternFill></fill>'
        new_xfs += f'<xf numFmtId="0" fontId="0" fillId="{nf + i}" borderId="0" xfId="0" applyFill="1"/>'
        style_idx[c] = nx + i
    styles = styles.replace(fills_m.group(0), f'<fills count="{nf + len(cells)}">{fills_m.group(2)}{new_fills}</fills>')
    styles = styles.replace(xfs_m.group(0), f'<cellXfs count="{nx + len(cells)}">{xfs_m.group(2)}{new_xfs}</cellXfs>')
    with zipfile.ZipFile(src) as zi, zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zo:
        for item in zi.infolist():
            zo.writestr(item, styles.encode("utf8") if item.filename == "xl/styles.xml" else zi.read(item.filename))
    return colors, style_idx


def merged_cells(ws, cell):
    for m in ws.merged_cells.ranges:
        if cell in m:
            return [ws.cell(r, c).coordinate for r in range(m.min_row, m.max_row + 1)
                    for c in range(m.min_col, m.max_col + 1)]
    return [cell]


def is_yellow(cell) -> bool:
    try:
        return bool(cell.fill.fill_type) and str(cell.fill.fgColor.rgb) == "FFFFFF00"
    except Exception:
        return False


def vertical_dim_spans(bg: np.ndarray, boxes: dict, names: list) -> dict:
    """Find the ticks of the vertical dimension line just left of the stacked fields and
    return {name: [y_top, y_bottom]} = the gap between consecutive ticks."""
    if not all(n in boxes for n in names):
        return {}
    dark = bg.mean(axis=2) < 200   # thin drawing lines render grey, not black
    x0 = boxes[names[0]][0]
    y_top, y_bot = boxes[names[0]][1], boxes[names[-1]][3]
    line_x = max(range(x0 - 30, x0), key=lambda x: dark[y_top:y_bot, x].sum())
    rows = [y for y in range(y_top - 15, y_bot + 15) if dark[y, line_x - 20:line_x - 2].mean() > 0.9]
    ticks = []
    for y in rows:                       # merge neighbouring rows of one thick line
        if ticks and y - ticks[-1][-1] <= 2:
            ticks[-1].append(y)
        else:
            ticks.append([y])
    ticks = [sum(t) / len(t) for t in ticks]
    if len(ticks) != len(names) + 1:
        print(f"WARNING: expected {len(names) + 1} dimension ticks for {names}, found {len(ticks)}; keeping Excel position")
        return {}
    return {n: [round(ticks[i]), round(ticks[i + 1])] for i, n in enumerate(names)}


def to_png(xlsx: Path, soffice: str, out_dir: Path, page_no: int, n_sheets: int) -> np.ndarray:
    subprocess.run([soffice, "--headless", "--convert-to", "pdf", "--outdir", str(out_dir), str(xlsx)],
                   check=True, capture_output=True, timeout=300)
    pdf = fitz.open(out_dir / (xlsx.stem + ".pdf"))
    # each sheet is set to fit one A3 page, so page N = sheet N
    if len(pdf) != n_sheets:
        raise SystemExit(f"expected {n_sheets} pages (one per sheet), got {len(pdf)} - check print areas")
    pix = pdf[page_no].get_pixmap(dpi=DPI)
    return np.array(Image.frombytes("RGB", (pix.width, pix.height), pix.samples)).astype(int)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("xlsx")
    ap.add_argument("--sheet", default="SST-BODY", choices=list(SHEETS))
    ap.add_argument("--out", help="default: web/sst_<sheet>_template.js")
    ap.add_argument("--soffice", default=shutil.which("soffice") or r"C:\Program Files\LibreOffice\program\soffice.exe")
    a = ap.parse_args()

    title = SHEETS[a.sheet]["title"]
    out = a.out or str(Path(__file__).resolve().parents[1] / "web" / f"{a.sheet.lower().replace('-', '_')}_template.js")
    src = Path(a.xlsx)
    wb = openpyxl.load_workbook(src)
    ws = wb[title]
    page_no, n_sheets = wb.sheetnames.index(title), len(wb.sheetnames)
    tmp = Path(tempfile.mkdtemp())

    names = field_cells(a.sheet)                     # name -> cell
    label_cells = list(names.values())
    # other yellow cells on the page (e.g. RC's " =" and " +"): kept, but their yellow is removed
    static_yellow = [c.coordinate for row in ws.iter_rows(max_row=84) for c in row
                     if is_yellow(c) and c.coordinate not in label_cells]
    marked_cells = label_cells + static_yellow

    with zipfile.ZipFile(src) as z:
        sx = sheet_xml_path(z, title)
        dx = drawing_xml_path(z, sx)
        drawing = z.read(dx).decode("utf8") if dx else ""
    dx_rels = dx.replace("drawings/", "drawings/_rels/") + ".rels" if dx else None
    client_row = int(re.sub(r"[A-Z]", "", SHEET_CELLS[a.sheet]["client"]))
    logo_rid = logo_rel_id(drawing, client_row)
    if not logo_rid:
        print("WARNING: client logo picture not found")

    def retarget_logo(media_name):
        def edit(rels):
            return re.sub(r'(<Relationship [^>]*Id="%s"[^>]*Target=")[^"]*(")' % logo_rid,
                          r"\g<1>../media/%s\2" % media_name, rels)
        return edit

    def png_content_type(xml):
        if 'Extension="png"' not in xml:
            xml = xml.replace("<Types ", "<Types ", 1).replace(
                "</Types>", '<Default Extension="png" ContentType="image/png"/></Types>')
        return xml

    # 1. clean background (labels blanked, logo picture replaced by a transparent pixel)
    clean = tmp / "clean.xlsx"
    edits = {sx: lambda xml: blank_cells(xml, label_cells), "[Content_Types].xml": png_content_type}
    extra = {}
    if logo_rid:
        edits[dx_rels] = retarget_logo("df_blank_logo.png")
        extra["xl/media/df_blank_logo.png"] = png_bytes((255, 255, 255, 0))
    rewrite(src, clean, edits, extra)

    # 2. marker copy (merged ranges get the colour on every cell)
    styled = tmp / "styled.xlsx"
    colors, style_idx = add_marker_styles(src, styled, marked_cells)
    marker = tmp / "marker.xlsx"

    def mark(xml):
        xml = blank_cells(xml, marked_cells, lambda c: f' s="{style_idx[c]}"')
        for c in marked_cells:
            for mc in merged_cells(ws, c)[1:]:
                xml = re.sub(r'<c r="%s"( s="\d+")?' % mc, f'<c r="{mc}" s="{style_idx[c]}"', xml, count=1)
        return xml
    n = len(marked_cells)
    shape_colors = {name: marker_rgb(n + i) for i, name in enumerate(SHAPE_FIELDS)}
    logo_color = marker_rgb(n + len(SHAPE_FIELDS))

    def mark_shapes(xml):
        for name, prst in SHAPE_FIELDS.items():
            i = xml.find(f'prst="{prst}"')
            if i < 0:
                print("WARNING: shape not found:", name)
                continue
            end = xml.find("</a:prstGeom>", i) + len("</a:prstGeom>")
            xml = xml[:end] + f'<a:solidFill><a:srgbClr val="{shape_colors[name]}"/></a:solidFill>' + xml[end:]
        return xml
    edits = {sx: mark, "[Content_Types].xml": png_content_type}
    extra = {}
    if dx:
        edits[dx] = mark_shapes
    if logo_rid:
        edits[dx_rels] = retarget_logo("df_marker_logo.png")
        extra["xl/media/df_marker_logo.png"] = png_bytes(tuple(int(logo_color[i:i + 2], 16) for i in (0, 2, 4)) + (255,))
    rewrite(styled, marker, edits, extra)

    bg = to_png(clean, a.soffice, tmp, page_no, n_sheets)
    mk = to_png(marker, a.soffice, tmp, page_no, n_sheets)

    # 3. boxes
    cell_to_name = {c: nm for nm, c in names.items()}
    wanted = {**{cell_to_name.get(c, c): rgb for c, rgb in colors.items()}, **shape_colors}
    if logo_rid:
        wanted[LOGO_FIELD] = logo_color
    boxes = {}
    for key, hexc in wanted.items():
        r, g, b = (int(hexc[i:i + 2], 16) for i in (0, 2, 4))
        ys, xs = np.nonzero((abs(mk[..., 0] - r) <= 1) & (mk[..., 1] == g) & (mk[..., 2] == b))
        if len(xs) == 0:
            print("WARNING: not visible on page:", key)
            continue
        boxes[key] = [int(xs.min()), int(ys.min()), int(xs.max() + 1), int(ys.max() + 1)]

    # 4. remove leftover yellow fill around yellow cells only (other boxes sit next to logos)
    R, G, B = bg[..., 0], bg[..., 1], bg[..., 2]
    yellow_keys = [cell_to_name.get(c, c) for c in marked_cells if is_yellow(ws[c])]
    for x0, y0, x1, y1 in (boxes[k] for k in yellow_keys if k in boxes):
        sl = (slice(max(0, y0 - 3), y1 + 3), slice(max(0, x0 - 3), x1 + 3))
        yel = (R[sl] > 180) & (G[sl] > 180) & (B[sl] < 200) & ((R[sl] - B[sl]) > 40)
        bg[sl][yel] = 255

    # 5. font sizes: pixels per point from the table row height
    row_pt = ws.row_dimensions[74].height or 15
    t0 = boxes[f"table.0.{SHEET_CELLS[a.sheet]['table'][0][1]}"]
    px_per_pt = (t0[3] - t0[1]) / row_pt
    fields = {}
    for key, box in boxes.items():
        if key in SHAPE_FIELDS:
            h = box[3] - box[1]
            fields[key] = {"box": box, "rot": 0, "align": "center", "size": round(h * 0.5, 1),
                           "bold": False, "font": "Arial Narrow", "wrap": False}
        elif key == LOGO_FIELD:
            fields[key] = {"box": box, "image": True}
        elif key in names:
            cell = ws[names[key]]
            fields[key] = {"cell": names[key], "box": box, "rot": cell.alignment.textRotation or 0,
                           "align": cell.alignment.horizontal or "general",
                           "size": round((cell.font.sz or 11) * px_per_pt, 1),
                           "bold": bool(cell.font.b), "font": cell.font.name,
                           "wrap": bool(cell.alignment.wrapText)}

    # doc. no.: one strip instead of 20 cells; inner cell lines cleared, the page draws 25 boxes
    doc = [boxes[k] for k in sorted((k for k in boxes if k.startswith("doc_no.")), key=lambda k: int(k.split(".")[1]))]
    if doc:
        sx0, sy0 = min(b[0] for b in doc), min(b[1] for b in doc)
        sx1, sy1 = max(b[2] for b in doc), max(b[3] for b in doc)
        dark = bg.mean(axis=2) < 140
        mid = (sy0 + sy1) // 2
        line = int(dark[mid, doc[0][2]:doc[1][0]].sum()) or 2       # thickness of the line between box 1 and 2
        bg[sy0:sy1, sx0:sx1] = 255                                   # keep the strip's outer border only
        first = ws[names["doc_no.0"]]
        for k in list(fields):
            if k.startswith("doc_no."):
                del fields[k]
        fields["doc_no"] = {"box": [sx0, sy0, sx1, sy1], "boxes": DOC_NO_BOXES, "line": line,
                            "size": round((first.font.sz or 11) * px_per_pt, 1), "bold": bool(first.font.b),
                            "font": first.font.name, "rot": 0, "align": "center", "wrap": False}

    for stack in VERTICAL_DIM_STACKS:
        for key, span in vertical_dim_spans(bg, boxes, stack).items():
            fields[key]["span"] = span      # page centres the value between these two ticks

    img = Image.fromarray(bg.astype("uint8")).quantize(colors=48, method=Image.Quantize.MEDIANCUT,
                                                       dither=Image.Dither.NONE)
    buf = io.BytesIO()
    img.save(buf, "PNG", optimize=True)
    tpl = {"name": title, "W": int(bg.shape[1]), "H": int(bg.shape[0]),
           "bg": "data:image/png;base64," + base64.b64encode(buf.getvalue()).decode(), "fields": fields}
    Path(out).write_text(
        "// Generated by tools/build_template.py from the Excel sheet. Background = sheet page with the\n"
        "// label cells and client logo blanked; fields = pixel box of each named field on that page (200 dpi, A3).\n"
        "window.TEMPLATES = window.TEMPLATES || {};\n"
        f'window.TEMPLATES["{a.sheet}"] = {json.dumps(tpl)};\n', encoding="utf8")
    print(f"written {out}  ({len(fields)} fields)")


if __name__ == "__main__":
    main()
