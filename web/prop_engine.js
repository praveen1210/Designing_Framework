/*
 * PROP TYPE SST calculation engine (browser + Node) for the three sheets of
 * PROP_Calculator(Square).xlsx:
 *
 *   SST-BODY  "BODY EXTN"  'PROP TYPE SST-BODY'
 *   SST-LEG   "LEG EXTN"   'PROP TYPE SST-LEG'
 *   SST-RC    "RC"         'PROP TYPE SST-RC'
 *
 * Same formulas as engine/prop_sst.py — both are tested against
 * tests/expected_sst.json (values calculated by Excel).
 *
 *   D = F91 + 2tan*ext
 *   BODY: L1 = D - 2tan*H1      L2 = D      L3 = D + 2tan*H3
 *   LEG : L1 = (D - 2tan*H1)/2  L2 = D/2    L3 = (D + 2tan*H3)/2
 *   RC  : as LEG, plus top of existing stub  LT = (D + 2tan*E87)/2,  E87 = C25 - C27 - C17
 *
 * SHEET_CELLS says which Excel cell holds each value on each sheet (RC is
 * shifted two columns to the right of BODY/LEG).
 */
(function (root, factory) {
  if (typeof module === "object" && module.exports) module.exports = factory();
  else root.PropEngine = factory();
})(typeof self !== "undefined" ? self : this, function () {
  "use strict";

  const SHEETS = {
    "SST-BODY": { title: "PROP TYPE SST-BODY", label: "BODY EXTN", mode: "body" },
    "SST-LEG":  { title: "PROP TYPE SST-LEG",  label: "LEG EXTN",  mode: "half" },
    "SST-RC":   { title: "PROP TYPE SST-RC",   label: "RC",        mode: "rc" },
  };
  const BODY_EXTENSIONS = [-3000, -1500, 0, 1500, 3000, 4500, 6000, 7500, 9000];
  const ANGLE_FLANGE_FOR_GAUGE = 150; // Excel "=150-T35" (hard-coded in the sheet)

  const PROJECT_TEXT = 'TRANSMISSION LINE PACKAGE TL04 FOR ±800KV HVDC BIPOLE LINE (HEXA LAPWING) BETWEEN KPS2 (HVDC) & NAGPUR (HVDC) (WITH DEDICATED METALLIC RETURN) - PART-4 ASSOCIATED WITH "TRANSMISSION SYSTEM FOR EVACUATION OF POWER FROM POTENTIAL RENEWABLE ENERGY ZONE IN KHAVDA AREA OF GUJARAT UNDER PHASE-V (8GW) PART A" THROUGH TARIFF BASED COMPETITIVE BIDDING (TBCB) ROUTE; SPECIFICATION NO.: CC/T/W-TW/DOM/A04/24/04450';

  const TITLE_BODY = 'GA OF PROP TYPE SST\n(-3M TO 9M EXTN.)\nFOR TOWER TYPE-"DC(15°-30°)"\n(765KV D/C HEXA. ACSR ZEBRA) \n(WIND ZONE - 3)';
  const TITLE_RC = 'GA OF 2M RC PROP TYPE SST\n(-3M TO 9M EXTN.)\nFOR TOWER TYPE-"DC(15°-30°)"\n(765KV D/C HEXA. ACSR ZEBRA) \n(WIND ZONE - 3)\n(ONE CORNER ONLY)';

  const DEFAULT_INPUTS = {
    top_of_stub_height: 774.29,   // C18 (RC: C17)
    conc_to_gl: 225,              // C25 (RC: C25 = C27 + C29, see below)
    stub_below_gl: 3300,          // C40
    leg_width: 250,               // B32
    leg_size_text_2: "X250",      // B31
    leg_size_text_3: "X18(H)",    // B30
    hole_text: "17.5Ø HOLE",      // Y30 (RC: AA30)
    slotted_hole_text: "17.5Ø HOLE\nSLOTTED HOLE", // N33 (RC: P33)
    plate_dim_1: 70,              // W31 (RC: Y31)
    plate_dim_2: 50,              // W32 (RC: Y32)
    hole_gap: 30,                 // T35 (RC: V35)
    angle_size_text: "L150X150X12", // S37 (RC: U37)
    slope_vertical: 40595,        // AD32 (RC: AF32)
    slope_horizontal: 10940,      // AE37 (RC: AG37)
    base_width_conc_lvl: 25365.76, // F91

    // ---- drawing labels / title block (text only, no calculation) ----
    tower_slope_label: "TOWER SLOPE",
    balloon_mark: "51",                         // empty circle next to the angle size (not in the Excel)
    logo: "POWERGRID",                          // client logo (name of a logo in logos.js or an added one)
    rev_date: "04.09.2026",
    rev_no: "0",
    rev_desc: "First Submission for approval",
    rev_designed: "",   // blank = Excel link (DSGN name)
    rev_checked: "",    // blank = Excel link (the label "CHKD")
    rev_drawn: "",      // blank = Excel link (CHKD name)
    rev_checked_2: "FD",
    rev_approved: "",   // blank = Excel link (APPD name)
    client: "POWER GRID CORPORATION OF INDIA LTD",
    project: PROJECT_TEXT,
    dsgn_name: "UMW", drwn_name: "CRV", chkd_name: "CRV", appd_name: "RJR",
    dsgn_date: "03.12.25", drwn_date: "03.12.25",
    chkd_date: "",      // blank = Excel link (DSGN date)
    appd_date: "",      // blank = Excel link (CHKD date)
    doc_no: "O240-T-TL-0S-DC-XXXX",  // one character per box, up to 25 boxes
    job_no: "O24016-T-TL",
    title: TITLE_BODY                 // drawing title (one line per row)
  };

  // Values saved in the Excel for each sheet
  function defaultInputs(sheet) {
    const d = Object.assign({}, DEFAULT_INPUTS);
    if (sheet === "SST-LEG") d.base_width_conc_lvl = 455055;
    if (sheet === "SST-RC") {
      d.rc_conc_to_gl = 225;   // C27
      d.rc_height = 2000;      // C29
      d.conc_to_gl = "";       // C25: blank = C27 + C29 (Excel shows "2225 = 225 + 2000")
      d.title = TITLE_RC;
    }
    return d;
  }

  // ---------------- which cell holds what, per sheet ----------------
  const col = (c, n) => { // shift a column letter by n
    let v = 0; for (const ch of c) v = v * 26 + ch.charCodeAt(0) - 64;
    v += n; let s = ""; while (v > 0) { const r = (v - 1) % 26; s = String.fromCharCode(65 + r) + s; v = Math.floor((v - 1) / 26); }
    return s;
  };
  const shift = (ref, n) => { const m = ref.match(/^([A-Z]+)(\d+)$/); return col(m[1], n) + m[2]; };

  // BODY/LEG cells; RC = same cell two columns to the right unless listed in RC_OVERRIDE
  const BASE_CELLS = {
    // inputs
    top_of_stub_height: "C18", conc_to_gl: "C25", stub_below_gl: "C40",
    leg_width: "B32", leg_size_text_2: "B31", leg_size_text_3: "B30",
    hole_text: "Y30", slotted_hole_text: "N33", plate_dim_1: "W31", plate_dim_2: "W32",
    hole_gap: "T35", angle_size_text: "S37", slope_vertical: "AD32", slope_horizontal: "AE37",
    base_width_conc_lvl: "F91", tower_slope_label: "AD40",
    // calculated labels on the drawing
    gauge_half: "S35", gauge_half_2: "U35", slope_horizontal_2: "AH34",
    slope_face_length: "AF32", slope_develop_length: "AG31",
    // title block
    rev_date: "L60", rev_no: "P60", rev_desc: "R60", rev_designed: "AA60", rev_checked: "AC60",
    rev_drawn: "AE60", rev_checked_2: "AG60", rev_approved: "AI60",
    client: "L65", project: "N71",
    dsgn_name: "N75", drwn_name: "N76", chkd_name: "N77", appd_name: "N78",
    dsgn_date: "P75", drwn_date: "P76", chkd_date: "P77", appd_date: "P78",
    job_no: "N73", title: "R74",
  };
  const NOT_SHIFTED = ["top_of_stub_height", "conc_to_gl", "stub_below_gl", "leg_width",
    "leg_size_text_2", "leg_size_text_3", "base_width_conc_lvl"];
  const DOC_NO_BASE = "N O P Q R S T U V W X Y Z AA AB AC AD AE AF AG".split(" ");   // the 20 Excel cells of the strip
  const DOC_NO_BOXES = 25;   // the strip is drawn (and exported) as 25 boxes

  function buildCells(sheet) {
    const rc = sheet === "SST-RC";
    const cells = {};
    for (const [k, ref] of Object.entries(BASE_CELLS)) cells[k] = rc && !NOT_SHIFTED.includes(k) ? shift(ref, 2) : ref;
    if (rc) Object.assign(cells, { top_of_stub_height: "C17", rc_conc_to_gl: "C27", rc_height: "C29" });
    cells.doc_no = DOC_NO_BASE.map(c => (rc ? col(c, 2) : c) + "80");
    const cols = rc ? ["l1", "l1_diag", "l2", "l2_diag", "lt", "lt_diag", "l3", "l3_diag"]
                    : ["l1", "l1_diag", "l2", "l2_diag", "l3", "l3_diag"];
    cells.table = cols.map((key, i) => [String.fromCharCode(69 + i), key]); // E, F, G...
    return cells;
  }
  const SHEET_CELLS = {};
  for (const s of Object.keys(SHEETS)) SHEET_CELLS[s] = buildCells(s);

  // "link" inputs: blank = same as the Excel formula
  const LINK_KEYS = ["rev_designed", "rev_checked", "rev_drawn", "rev_approved", "chkd_date", "appd_date"];

  const round = (v, d) => { const f = Math.pow(10, d); return Math.round(v * f) / f; };
  const deg = (r) => (r * 180) / Math.PI;
  const str = v => (v == null ? "" : String(v));
  const blank = v => str(v).trim() === "";

  function extnLabel(ext) {
    return (ext < 0 ? "-" : "+") + (Math.abs(ext) / 1000).toFixed(1) + "M BODY EXTN";
  }

  // RC C25 = C27 + C29 unless typed
  function concToGl(p, sheet) {
    if (sheet === "SST-RC" && blank(p.conc_to_gl)) return Number(p.rc_conc_to_gl) + Number(p.rc_height);
    return Number(p.conc_to_gl);
  }

  // Text for each title-block field, following the Excel links when left blank
  function titleBlock(input) {
    const p = Object.assign({}, DEFAULT_INPUTS, input || {});
    const pick = (v, linked) => (blank(v) ? str(linked) : str(v));
    const chkdDate = pick(p.chkd_date, p.dsgn_date);
    const t = {
      tower_slope_label: p.tower_slope_label, balloon_mark: p.balloon_mark,
      rev_date: p.rev_date, rev_no: p.rev_no, rev_desc: p.rev_desc,
      rev_designed: pick(p.rev_designed, p.dsgn_name),
      rev_checked: pick(p.rev_checked, "CHKD"),
      rev_drawn: pick(p.rev_drawn, p.chkd_name),
      rev_checked_2: p.rev_checked_2,
      rev_approved: pick(p.rev_approved, p.appd_name),
      client: p.client, project: p.project, job_no: p.job_no, title: p.title,
      dsgn_name: p.dsgn_name, drwn_name: p.drwn_name, chkd_name: p.chkd_name, appd_name: p.appd_name,
      dsgn_date: p.dsgn_date, drwn_date: p.drwn_date, chkd_date: chkdDate, appd_date: pick(p.appd_date, chkdDate),
    };
    for (const k in t) t[k] = str(t[k]);
    t.doc_no = Array.from({ length: DOC_NO_BOXES }, (_, i) => str(p.doc_no)[i] || "");
    return t;
  }

  function calculate(input, sheet) {
    sheet = sheet || "SST-BODY";
    if (!SHEETS[sheet]) throw new Error("Unknown sheet " + sheet);
    const mode = SHEETS[sheet].mode;
    const p = Object.assign(defaultInputs(sheet), input || {});
    const num = (k, v) => {
      v = Number(v === undefined ? p[k] : v);
      if (!isFinite(v)) throw new Error(k + " must be a number");
      return v;
    };
    const ad32 = num("slope_vertical"), ae37 = num("slope_horizontal");
    if (ad32 === 0) throw new Error("Slope vertical cannot be 0");

    const ah34 = ae37;
    const af32 = round(Math.sqrt(ae37 * ae37 + ad32 * ad32), 3);
    const ag31 = round(Math.sqrt(af32 * af32 + ah34 * ah34), 3);
    const n88 = ANGLE_FLANGE_FOR_GAUGE - num("hole_gap");
    const n89 = n88 / 2;

    const c25 = num("conc_to_gl", concToGl(p, sheet));
    const i86 = num("leg_width");
    const i87 = num("stub_below_gl") + c25;
    const i90 = ae37 / ad32, i91 = i90 * 2;
    const i92 = af32 / ad32, i93 = ag31 / ad32;
    const i95 = ah34 / af32, i97 = ag31 / af32;
    const i88 = (i95 * i86) / i93;

    const f91 = num("base_width_conc_lvl"), f92 = i91;
    const f93 = num("top_of_stub_height"), f94 = i87 - i88;
    // RC only: conc. level to top of existing stub (E87 = C25 - C27 - C17)
    const e87 = mode === "rc" ? c25 - num("rc_conc_to_gl") - f93 : null;

    const rows = BODY_EXTENSIONS.map((ext) => {
      const d = f91 + f92 * ext;
      const r = { body_extn: ext, label: extnLabel(ext) };
      if (mode === "body") { r.l1 = d - f92 * f93; r.l2 = d; r.l3 = d + f92 * f94; }
      else { r.l1 = (d - f92 * f93) / 2; r.l2 = d / 2; r.l3 = (d + f92 * f94) / 2; }
      if (mode === "rc") { r.lt = (d + f92 * e87) / 2; r.lt_diag = Math.sqrt(2 * r.lt * r.lt); }
      r.l1_diag = Math.sqrt(2 * r.l1 * r.l1); r.l2_diag = Math.sqrt(2 * r.l2 * r.l2); r.l3_diag = Math.sqrt(2 * r.l3 * r.l3);
      return r;
    });

    return {
      sheet, inputs: p, labels: titleBlock(p), conc_to_gl: c25,
      slope_face_length: af32, slope_develop_length: ag31, slope_horizontal_2: ah34,
      gauge_total: n88, gauge_half: n89,
      conc_to_bottom_of_stub: i87, bottom_vertical_diff: i88,
      tan: i90, angle_deg: deg(Math.atan(i90)), two_tan: i91,
      face: i92, face_x2200: 2200 * i92, develop: i93, develop_x2200: 2200 * i93,
      second_slope_tan: i95, second_slope_deg: deg(Math.atan(i95)),
      second_slope_cos: i97, l1_height: f93, l3_height: f94,
      existing_stub_height: e87, rows
    };
  }

  return { SHEETS, SHEET_CELLS, LINK_KEYS, BODY_EXTENSIONS, DEFAULT_INPUTS, DOC_NO_BOXES,
           defaultInputs, calculate, titleBlock, extnLabel };
});
