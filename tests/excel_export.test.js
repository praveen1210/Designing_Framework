// Export Excel: values only, nothing below the drawing, values = engine.
//   node --test tests/excel_export.test.js      (Node 18+)
const test = require("node:test");
const assert = require("node:assert");
const fs = require("fs");
const path = require("path");
const E = require(path.join(__dirname, "..", "web", "prop_engine.js"));
const X = require(path.join(__dirname, "..", "web", "excel_export.js"));

const tplJs = fs.readFileSync(path.join(__dirname, "..", "web", "excel_template.js"), "utf8");
const TEMPLATE = tplJs.match(/data: "([^"]+)"/)[1];
const SHEET_XML = { "SST-BODY": "xl/worksheets/sheet1.xml", "SST-LEG": "xl/worksheets/sheet2.xml", "SST-RC": "xl/worksheets/sheet3.xml" };

async function exportWith(states) {
  const blob = await X.build(TEMPLATE, states, E, {});
  const entries = X._readZip(new Uint8Array(await blob.arrayBuffer()));
  const dec = new TextDecoder();
  const read = async name => dec.decode(await X._inflate(entries.find(e => e.name === name)));
  return { entries, read };
}
const cellText = (xml, ref) => {
  const m = xml.match(new RegExp(`<c r="${ref}"[^>]*?(?:/>|>([\\s\\S]*?)</c>)`));
  if (!m || !m[1]) return "";
  const v = m[1].match(/<v>([^<]*)<\/v>/) || m[1].match(/<t[^>]*>([^<]*)<\/t>/);
  return v ? v[1].replace(/&quot;/g, '"').replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&amp;/g, "&") : "";
};

const changed = {
  "SST-BODY": Object.assign(E.defaultInputs("SST-BODY"), { slope_vertical: 38200, dsgn_name: "PKR", job_no: "J-123", title: "LINE 1\nLINE 2" }),
  "SST-LEG": E.defaultInputs("SST-LEG"),
  "SST-RC": Object.assign(E.defaultInputs("SST-RC"), { rc_height: 2500 }),
};

test("no formulas and nothing below row 84 on any sheet", async () => {
  const { read } = await exportWith(changed);
  for (const [sheet, part] of Object.entries(SHEET_XML)) {
    const xml = await read(part);
    assert.ok(!/<f[ >\/]/.test(xml), `${sheet}: formula left`);
    const rows = [...xml.matchAll(/<row r="(\d+)"/g)].map(m => +m[1]);
    assert.ok(Math.max(...rows) <= 84, `${sheet}: rows below the drawing`);
    assert.ok(![...xml.matchAll(/<mergeCell ref="[A-Z]+(\d+):[A-Z]+(\d+)"/g)].some(m => +m[2] > 84), `${sheet}: merged cells below the drawing`);
  }
});

test("written values = engine values (table, slope lengths, links, job no, title)", async () => {
  const { read } = await exportWith(changed);
  for (const [sheet, part] of Object.entries(SHEET_XML)) {
    const xml = await read(part), res = E.calculate(changed[sheet], sheet), cells = E.SHEET_CELLS[sheet];
    res.rows.forEach((row, i) => {
      for (const [col, key] of cells.table) assert.ok(Math.abs(Number(cellText(xml, col + (74 + i))) - row[key]) < 1e-9, `${sheet} ${col}${74 + i}`);
    });
    assert.ok(Math.abs(Number(cellText(xml, cells.slope_develop_length)) - res.slope_develop_length) < 1e-9);
    assert.strictEqual(cellText(xml, cells.rev_designed), res.labels.rev_designed);
    assert.strictEqual(cellText(xml, cells.job_no), res.labels.job_no);
    assert.strictEqual(cellText(xml, cells.title), res.labels.title);
  }
  const body = await read(SHEET_XML["SST-BODY"]);
  assert.strictEqual(cellText(body, "AA60"), "PKR");             // revision "Designed" follows DSGN name
  const rc = await read(SHEET_XML["SST-RC"]);
  assert.strictEqual(cellText(rc, "C25"), "2725");               // RC C25 = 225 + 2500, as a value
});

test("workbook no longer asks Excel to recalculate", async () => {
  const { read, entries } = await exportWith(changed);
  assert.ok(!/fullCalcOnLoad/.test(await read("xl/workbook.xml")));
  assert.ok(!entries.some(e => e.name === "xl/calcChain.xml"));
});
