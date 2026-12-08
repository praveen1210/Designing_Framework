// Checks the browser engine against the same Excel golden values as the Python tests.
//   node --test tests/engine_parity.test.js
const test = require("node:test");
const assert = require("node:assert");
const path = require("path");
const { calculate, titleBlock, SHEET_CELLS } = require(path.join(__dirname, "..", "web", "prop_engine.js"));
const golden = require("./expected_sst.json");

const close = (a, b, msg) => assert.ok(Math.abs(a - b) <= 1e-6, `${msg}: got ${a}, expected ${b}`);

for (const c of golden.cases) {
  test(`JS engine matches Excel: ${c.name}`, () => {
    const r = calculate(c.inputs, c.sheet);
    for (const [k, v] of Object.entries(c.results)) close(r[k], v, k);
    c.rows.forEach((exp, i) => {
      assert.strictEqual(r.rows[i].label, exp.label);
      for (const [, k] of SHEET_CELLS[c.sheet].table) close(r.rows[i][k], exp[k], `${exp.label} ${k}`);
    });
  });
  test(`JS title block matches Excel: ${c.name}`, () => {
    const r = calculate(c.inputs, c.sheet);
    for (const [k, v] of Object.entries(c.labels)) {
      if (k === "doc_no") {   // Excel strip holds 20 characters; the page allows 25
        assert.deepStrictEqual(r.labels.doc_no.slice(0, v.length), v);
        assert.ok(r.labels.doc_no.slice(v.length).every(ch => ch === ""));
      } else assert.deepStrictEqual(r.labels[k], v, k);
    }
  });
}

test("RC: C25 = C27 + C29 when blank, typed value wins", () => {
  assert.strictEqual(calculate({}, "SST-RC").conc_to_gl, 2225);
  assert.strictEqual(calculate({ rc_height: 2500 }, "SST-RC").conc_to_gl, 2725);
  assert.strictEqual(calculate({ conc_to_gl: 2400 }, "SST-RC").conc_to_gl, 2400);
  close(calculate({}, "SST-RC").existing_stub_height, 1225.71, "E87");
});

test("RC cells are two columns right of BODY", () => {
  assert.strictEqual(SHEET_CELLS["SST-RC"].hole_gap, "V35");
  assert.strictEqual(SHEET_CELLS["SST-RC"].doc_no[0], "P80");
  assert.strictEqual(SHEET_CELLS["SST-RC"].top_of_stub_height, "C17");
  assert.strictEqual(SHEET_CELLS["SST-RC"].table.length, 8);
});

test("title block: blank follows Excel link, override wins, doc no split", () => {
  let tb = titleBlock({ dsgn_name: "ABC", chkd_name: "XYZ", dsgn_date: "01.01.27" });
  assert.strictEqual(tb.rev_designed, "ABC"); assert.strictEqual(tb.rev_drawn, "XYZ");
  assert.strictEqual(tb.chkd_date, "01.01.27"); assert.strictEqual(tb.appd_date, "01.01.27");
  tb = titleBlock({ rev_checked: "KMR", appd_date: "06.01.27", doc_no: "ABC" });
  assert.strictEqual(tb.rev_checked, "KMR"); assert.strictEqual(tb.appd_date, "06.01.27");
  assert.deepStrictEqual(tb.doc_no.slice(0, 4), ["A", "B", "C", ""]);
  assert.strictEqual(tb.doc_no.length, 25);
  assert.strictEqual(titleBlock({ doc_no: "O240-T-TL-0S-DC-XXXX-1234" }).doc_no.join(""), "O240-T-TL-0S-DC-XXXX-1234");
  assert.strictEqual(tb.balloon_mark, "51");
});

test("rejects bad input", () => {
  assert.throws(() => calculate({ slope_vertical: 0 }));
  assert.throws(() => calculate({}, "SST-ARM"));
});
