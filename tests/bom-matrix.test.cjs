const {test} = require("node:test");
const assert = require("node:assert/strict");
const SoBom = require("../web/so-bom.js");
const Matrix = require("../web/bom-matrix.js");

const sb = SoBom.parseSuperBomSheets({
  "2028 ABC Base BOM": [
    ["Part", "Name", null, "ABC10", "ABC20"],
    [null, null, null, "M01", "M02"],
    ["D100", "Frame", null, 1, 1],
    ["P100", "Panel", null, 0],
    ["P100", "Panel", null, null, 2],
  ],
  "CRM Option BOM": [
    ["SAP Code", "Spec and Option", "BOM Level"], [], ["ZG01", "Outside"], ["Z001", "Door"],
    ["S00101", "Door A", 0, "P100", "Panel", 1, null, null, "( 2028ABC10 )"],
    [1, null, 0, "P200", "Handle", 2, null, null, "( 2028ABC20 )"],
    ["S00102", "Door B", 0, "P300", "Lock", 1],
    ["S00103", "No door"],
  ],
  "CRM Change": [[], [], ["2028 ABC20", "SA2800101", null, "SA2800102"]],
  "Consumable BOM": [["Part", "Name", "Qty"], ["P300", "Spare", 1]],
});
const sheet = sb.baseSheets[0];

test("catalog indexes child parts, search labels and options with blank BOM level", () => {
  const items = Matrix.catalog(sb);
  assert.equal(items.length, 3);
  assert.deepEqual(items[0].rows, [5, 6]);
  assert.match(items[0].search, /outside door.*p200 handle/);
  assert.equal(items[0].special, true);
  assert.deepEqual(items[2].rows, []);
});

test("model columns keep blank and zero distinct, retain duplicate inputs and separate consumables", () => {
  const data = Matrix.build(sb, sheet, ["S00101", "S00101"], true);
  assert.deepEqual(data.base.map(r => r.values), [[1, 1], [0, null], [null, 2]]);
  assert.deepEqual(data.options.map(r => r.values), [[1, null], [null, 2], [1, null], [null, 2]]);
  assert.deepEqual(data.consumables.map(r => r.values), [[1, 1]]);
  assert.equal(data.results[0].lines.find(l => l.part === "P100").quantity, 2);
  assert.equal(data.results[1].lines.find(l => l.part === "P200").quantity, 4);
});

test("model-specific CRM replacements align with the right source row and model", () => {
  const data = Matrix.build(sb, sheet, ["SA2800101"], false);
  assert.deepEqual(data.options.map(r => [r.row, ...r.values]), [[5, 1, null], [6, 2, null], [7, null, 1]]);
  assert.deepEqual(data.results.map(r => r.crmChanges.length), [0, 1]);
  assert.equal(data.results[1].lines.filter(l => l.part === "P300").length, 2);
});

test("CSV guards formula-like text while preserving signed quantities and quotes", () => {
  const csv = Matrix.csv([[" =A1", -3, '1" wheel', null]]);
  assert.equal(csv, '\ufeff"\' =A1","-3","1"" wheel",""');
});
