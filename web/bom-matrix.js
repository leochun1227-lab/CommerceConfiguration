// Turn the generator's decisions into rows for the matrix. Keep workbook rows
// distinct even when two parts have the same number or two inputs map to one code.
const BomMatrix = (() => {
  const engine = typeof module !== "undefined" && module.exports ? require("./so-bom.js") : SoBom;

  function catalog(sb) {
    let group = "", field = "";
    const items = [];
    sb.optionRows.forEach(([code, name], index) => {
      if (/^ZG\d+$/.test(code)) { group = name; field = ""; }
      else if (/^Z\d+$/.test(code)) field = name;
      else if (index >= 4 && /^S\w+/.test(code)) {
        const rows = engine.optionParts(sb, index);
        const parts = rows.map(n => sb.optionRows[n - 1]);
        const text = [code, name, group, field, ...parts.flatMap(r => [r[3], r[4], r[6]])];
        items.push({code, name, group, field, rows, special: parts.some(r => r[6]), search: text.join(" ").toLowerCase()});
      }
    });
    return items;
  }

  function build(sb, sheet, optionCodes, exactModel) {
    const results = sheet.models.map(model => engine.generateSoBom(sb, {
      materialCode: model.material, modelYear: sheet.year, series: sheet.series, model: model.name, optionCodes
    }, {trace: true, exactModel}));
    const base = sheet.rows.map(([part, description, ...quantities], i) => ({
      part, description, row: sheet.rowNumbers?.[i], values: sheet.models.map((_, j) => quantities[j] ?? null)
    }));
    const opts = new Map();
    results.forEach((result, j) => {
      const occurrences = new Map();
      for (const d of result.trace.decisions) {
        if (d.action !== "include" && d.action !== "exclude" && d.action !== "invalid") continue;
        const key = JSON.stringify([d.input, d.code, d.row]);
        const occurrence = (occurrences.get(key) || 0) + 1;
        occurrences.set(key, occurrence);
        const id = key + occurrence;
        if (!opts.has(id)) opts.set(id, {
          input: d.input, lookup: d.lookup, row: d.row, special: d.special, part: d.part,
          description: sb.optionRows[d.row - 1]?.[4], values: sheet.models.map(() => null)
        });
        if (d.action === "include") opts.get(id).values[j] = d.quantity;
      }
    });
    const consumables = sb.consumables.map(([part, description, quantity], i) => ({
      part, description, row: sb.consumableRowNumbers?.[i], values: sheet.models.map(() => quantity)
    }));
    return {results, base, options: [...opts.values()], consumables};
  }

  function csv(rows) {
    const cell = value => {
      let text = String(value ?? "");
      if (typeof value === "string" && /^\s*[=+@\-]/.test(value)) text = "'" + text;
      return '"' + text.replace(/"/g, '""') + '"';
    };
    return "\ufeff" + rows.map(row => row.map(cell).join(",")).join("\r\n");
  }

  return {catalog, build, csv};
})();
if (typeof module !== "undefined" && module.exports) module.exports = BomMatrix;
