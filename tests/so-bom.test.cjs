const {test} = require("node:test");
const assert = require("node:assert/strict");
const {parseSuperBomSheets, generateSoBom, optionParts} = require("../web/so-bom.js");

function sample() {
  return parseSuperBomSheets({
    "2027 QZX Base BOM": [
      ["Part", "Name", null, "QZX10.1", "QZX20.1"],
      [null, null, null, "V001", "V002"],
      ["D001", "Vehicle", null, 1, 1],
      [],
      ["P001", "Bolt", null, 3, 0],
      [" P002", "Panel", null, null, 1],
    ],
    "CRM Option BOM": [
      ["SAP Code", "Spec and Option", "BOM Level"], [], [], [],
      ["S00101", "No kit"],
      ["S00102", "Kit", 0, "p001", "Bolt", "2"],
      [1, null, 0, "P003", "Washer", 4],
      ["S00103", "Original", 0, "P004", "Rack", 1],
      ["S00201", "Decals", 0, "P005", "Small", 1, null, null, "( 2025QZX10.1 2027QZX10.1 )"],
      [3, null, 0, "P006", "Large", 1, null, null, "( 2027QZX20.1 )"],
      [null, null, 0, "P007", "Series", 1, null, null, "( 2027QZX )"],
      [null, null, 0, "P008", "Excluded", 1, null, null, "2027QZX"],
      ["S00301", "Broken", 0, "P009", "Cable", "invalid"],
    ],
    "Consumable BOM": [["Part", "Name", "Qty"], [], ["P001", "Accessory", 1]],
    "CRM Change": [[], [], ["2027 QZX", "SV2700103", null, "SV2700102", null, null, "SV2700101"]],
  });
}

test("matrix parsing retains Excel row numbers, blank quantities, zeroes and warnings", () => {
  const sb = sample();
  assert.equal(sb.format, 1);
  assert.deepEqual(sb.baseSheets[0].rowNumbers, [3, 5, 6]);
  assert.deepEqual(sb.consumableRowNumbers, [3]);
  assert.match(sb.warnings[0], /2027 QZX Base BOM row 6.*" P002"/);
  assert.deepEqual(optionParts(sb, 4), []);
  assert.deepEqual(optionParts(sb, 5), [6, 7]);
  const result = generateSoBom(sb, {modelYear: 2027, model: "QZX20.1"});
  assert.equal(result.material, "V002");
  assert.equal(result.lines.find(line => line.description === "Bolt").quantity, 0);
  assert.equal(result.warnings[0].kind, "suspicious-part");
});

test("tracing follows merged quantities and sorting without changing the SO BOM", () => {
  const sb = sample();
  const input = {materialCode: "V001", optionCodes: ["SV2700103"]};
  const result = generateSoBom(sb, input);
  assert.equal(result.ok, true);
  assert.equal("trace" in result, false);
  assert.deepEqual(result.lines, [
    {part: "D001", description: "Vehicle", quantity: 1, station: "X"},
    {part: "P001", description: "Accessory", quantity: 1, station: null},
    {part: "P001", description: "Bolt", quantity: 5, station: null},
    {part: "P003", description: "Washer", quantity: 4, station: null},
  ]);
  const {trace, ...tracedResult} = generateSoBom(sb, input, {trace: true});
  assert.deepEqual(tracedResult, result);
  assert.deepEqual(trace.sources.map(sources => sources.map(s => [s.kind, s.row, Number(s.quantity)])), [
    [["base", 3, 1]], [["consumable", 3, 1]], [["base", 5, 3], ["option", 6, 2]], [["option", 7, 4]],
  ]);
  assert.deepEqual(trace.decisions.map(d => [d.input, d.code, d.lookup, d.row, d.action]), [
    ["SV2700103", "SV2700102", "S00102", 6, "include"],
    ["SV2700103", "SV2700102", "S00102", 7, "include"],
  ]);
  assert.deepEqual(input.optionCodes, ["SV2700103"]);
});

test("CRM Change respects the exception code and distinguishes empty, skipped and bad options", () => {
  const input = {materialCode: "V001", optionCodes: ["SV2700103", "SV2700101", "SV2716501", "S99999", "S00301"]};
  const result = generateSoBom(sample(), input, {trace: true});
  assert.deepEqual(result.crmChanges, []);
  assert.equal(result.ok, false);
  assert.deepEqual(result.issues.map(i => i.kind), ["missing-option-bom", "quantity-not-number"]);
  assert.deepEqual(result.trace.decisions.map(d => d.action), ["include", "empty", "skip", "missing", "invalid"]);
  assert.ok(result.lines.some(line => line.part === "P004"));
});

test("Special defaults to series substring matching and can distinguish exact model tokens", () => {
  const sb = sample();
  const input = {materialCode: "V001", optionCodes: ["S00201"]};
  const legacy = generateSoBom(sb, input);
  const exact = generateSoBom(sb, input, {trace: true, exactModel: true});
  assert.deepEqual(legacy.lines.map(line => line.part), ["D001", "P001", "P001", "P006", "P007", "P005"]);
  assert.deepEqual(exact.lines.map(line => line.part), ["D001", "P001", "P001", "P007", "P005"]);
  assert.deepEqual(exact.trace.decisions.map(d => d.action), ["include", "exclude", "include", "exclude"]);
});

test("older format 1 caches leave unknown source rows blank", () => {
  const sb = sample();
  delete sb.baseSheets[0].rowNumbers;
  delete sb.consumableRowNumbers;
  const {trace} = generateSoBom(sb, {materialCode: "V001"}, {trace: true});
  assert.deepEqual(trace.sources.map(sources => sources[0].row), [null, null, null]);
});

test("an oversized extra row count is bounded and reported", () => {
  const sb = sample();
  sb.optionRows = sb.optionRows.slice(0, 7);
  sb.optionRows[6][0] = 1000;
  assert.deepEqual(optionParts(sb, 5), [6, 7]);
  const result = generateSoBom(sb, {materialCode: "V001", optionCodes: ["S00102"]});
  assert.equal(result.ok, false);
  assert.equal(result.issues[0].kind, "invalid-option-count");
});
