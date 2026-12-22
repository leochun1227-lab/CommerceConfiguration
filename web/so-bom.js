const SoBom = (() => {
// Sales-order BOM ("SO BOM") generation for the SAP upload transaction ZPPC03.
//
// This is a faithful re-implementation of the CRMBOM macro in Copy_Macro_v16.6.xlsm:
//   base BOM of the model + parts of every selected option + consumables,
// read from the SuperBOM workbook (CRM_BOM_vX.xlsx). The only difference is the
// source of the selected option codes: the macro reads them from the spec sheet
// Excel, this module receives them from the stored vehicle configuration.
//
// Pure module (no DOM, no dependencies) so it runs in the browser and in `node --test`.

const SUPER_BOM_FORMAT = 1;
const SO_BOM_ITEM_NUMBER = 10;
const SO_BOM_PLANT = 3111;
const SO_BOM_BASE_QUANTITY = 1;

const OPTION_SHEET = 'CRM Option BOM';
const CONSUMABLE_SHEET = 'Consumable BOM';
const CRM_CHANGE_SHEET = 'CRM Change';
const BASE_SHEET_PATTERN = /^(\d{4}) (\S+) Base BOM$/;

// "CRM Change" tab of Copy_Macro_v16.6.xlsm: option codes that are wrong in CRM for a
// model and must be replaced before the option BOM is looked up. A SuperBOM workbook
// that carries its own "CRM Change" sheet overrides this list.
const DEFAULT_CRM_CHANGES = [
  ['2024 SRP18', 'SP2404029', 'SP2404030', ''],
  ['2025 SRH', 'SH2513102', 'SH2513103', ''],
  ['2025 SRH', 'SH2509808', 'SH2509809', ''],
  ['2024 SRT', 'ST2409803', 'ST2409806', ''],
  ['2024 SRL', 'SL2409802', 'SL2409805', ''],
  ['2024 SRL', 'SL2409803', 'SL2409806', ''],
  ['2024 NGB', 'SB2409802', 'SB2409805', ''],
  ['2024 NGB', 'SB2409803', 'SB2409806', ''],
  ['2024 NGC', 'SC2409802', 'SC2409805', ''],
  ['2024 NGC', 'SC2409803', 'SC2409806', ''],
  ['2023 SRC', 'SR2309802', 'SR2309805', ''],
  ['2023 SRC', 'SR2309803', 'SR2309806', ''],
  ['2024 SRP', 'SP2409802', 'SP2409805', ''],
  ['2024 SRP', 'SP2409803', 'SP2409806', ''],
  ['2024 SRP', 'SP2410402', 'SP2410404', ''],
  ['2023 SRC', 'SR2310402', 'SR2310404', ''],
  ['2024 SRT', 'ST2410402', 'ST2410405', ''],
  ['2024 NGC', 'SC2410402', 'SC2410404', ''],
  ['2024 NGB', 'SB2410402', 'SB2410404', ''],
  ['2026 SRC', 'SR2610402', 'SR2610404', ''],
  ['2026 SRT', 'ST2610402', 'ST2410405', ''],
  ['2025 SRV22.3', 'SV2503503', 'SV2503506', ''],
  ['2024 SRT', 'ST2403602', 'ST2403603', 'ST2410403'],
  ['2024 SRT', 'ST2410401', 'ST2410407', ''],
  ['2024 SRT', 'ST2410404', 'ST2410405', ''],
  ['2024 SRT', 'ST2410503', 'ST2410504', ''],
  ['2026 SRT', 'ST2603602', 'ST2603603', 'ST2610403'],
  ['2026 SRT', 'ST2610401', 'ST2610407', ''],
  ['2026 SRT', 'ST2610404', 'ST2610405', ''],
  ['2026 SRT', 'ST2610503', 'ST2610504', ''],
].map(([model, wrong, correct, except]) => ({model, wrong, correct, except}));

// Chassis prefix -> series used in the Base BOM sheet names ("data" tab of the macro).
const CHASSIS_PREFIX_SERIES = {
  LRV: 'SRC', NG: 'NG', RRV: 'RRV', LRP: 'SRP', LRX: 'SRX', LRT: 'SRT', NGC: 'NGC', NGB: 'NGB', LRL: 'SRL', LRH: 'SRH',
  SRC: 'SRC', SRP: 'SRP', SRT: 'SRT', SRL: 'SRL', SRH: 'SRH', SRS: 'SRS', SRX: 'SRX', SRV: 'SRV', SRM: 'SRM',
};

const isBlank = (value) => value === null || value === undefined || value === '';
const asText = (value) => (isBlank(value) ? '' : String(value));
const sameText = (a, b) => asText(a).toLowerCase() === asText(b).toLowerCase();

// VBA IsNumeric for the values that occur in the SuperBOM (numbers and numeric text).
function isNumericLike(value) {
  if (typeof value === 'number') return Number.isFinite(value);
  if (typeof value !== 'string') return false;
  return /^[+-]?(\d+(\.\d*)?|\.\d+)([eEdD][+-]?\d+)?$/.test(value.trim());
}

const toNumber = (value) => (typeof value === 'number' ? value : Number(String(value).trim().replace(/[dD]/, 'e')));

/** "SRC266337" / "src-266337" -> "SRC266337" (the key used by the schedule and by Commerce). */
function normalizeChassis(chassis) {
  return asText(chassis).trim().toUpperCase().replace(/[\s-]+/g, '');
}

/** "SRC266337" -> "SRC-266337": the chassis spelling the macro uses for its file names. */
function dashedChassis(chassis) {
  const plain = normalizeChassis(chassis);
  const match = plain.match(/^([A-Z]+)(\d.*)$/);
  return match ? `${match[1]}-${match[2]}` : plain;
}

function seriesFromChassis(chassis) {
  const prefix = (normalizeChassis(chassis).match(/^[A-Z]+/) || [''])[0];
  return CHASSIS_PREFIX_SERIES[prefix] || prefix;
}

// ---------------------------------------------------------------------------
// SuperBOM workbook -> compact JSON
// ---------------------------------------------------------------------------

// A part number SAP will not accept as it stands: a placeholder such as "?" or one typed with spaces around it.
const isSuspiciousPart = (part) => typeof part === 'string' && (part !== part.trim() || !/^[A-Za-z0-9][A-Za-z0-9._/-]{3,}$/.test(part.trim()));

const lastFilledRow = (rows, column) => {
  for (let index = rows.length - 1; index >= 0; index -= 1) {
    if (!isBlank(rows[index]?.[column])) return index + 1;
  }
  return 0;
};

const trimTrailing = (cells) => {
  let end = cells.length;
  while (end > 0 && isBlank(cells[end - 1])) end -= 1;
  return cells.slice(0, end).map((cell) => (cell === undefined ? null : cell));
};

/**
 * Turn the SuperBOM workbook into the JSON the generator works on.
 * `sheets` maps a sheet name to its rows (arrays of raw cell values, row 1 first, column A first).
 */
function parseSuperBomSheets(sheets, meta = {}) {
  const optionSheet = sheets[OPTION_SHEET];
  const consumableSheet = sheets[CONSUMABLE_SHEET];
  if (!optionSheet) throw new Error(`Sheet "${OPTION_SHEET}" not found - this is not a SuperBOM (CRM BOM) workbook.`);
  if (!consumableSheet) throw new Error(`Sheet "${CONSUMABLE_SHEET}" not found - this is not a SuperBOM (CRM BOM) workbook.`);
  if (asText(optionSheet[0]?.[2]).trim() !== 'BOM Level') throw new Error('Old Standard CRM BOM: column C of "CRM Option BOM" must be "BOM Level".');

  const warnings = [];
  const flagPart = (part, where) => {
    if (isSuspiciousPart(part)) warnings.push(`${where}: part number "${part}" is not a clean SAP part number.`);
  };
  // columns A SAP Code, B Spec and Option, C BOM Level, D Part Number, E Part Name, F Qty, I Special
  const optionRows = optionSheet.map((row = []) => trimTrailing([row[0], row[1], row[2], row[3], row[4], row[5], row[8]]));
  const optionLastRowA = lastFilledRow(optionSheet, 0);
  optionRows.forEach((row, index) => {
    if (index >= 4 && !isBlank(row[2])) flagPart(row[3], `${OPTION_SHEET} row ${index + 1}`);
  });

  const consumables = [];
  const consumableRowNumbers = [];
  const consumableLast = lastFilledRow(consumableSheet, 0);
  for (let index = 1; index < consumableLast; index += 1) {
    const row = consumableSheet[index] || [];
    if (isBlank(row[0])) continue;
    if (!isNumericLike(row[2])) warnings.push(`${CONSUMABLE_SHEET} row ${index + 1}: quantity "${asText(row[2])}" is not a number.`);
    flagPart(row[0], `${CONSUMABLE_SHEET} row ${index + 1}`);
    consumables.push([row[0], isBlank(row[1]) ? null : row[1], isBlank(row[2]) ? null : row[2]]);
    consumableRowNumbers.push(index + 1);
  }

  const baseSheets = [];
  for (const [title, rows] of Object.entries(sheets)) {
    const match = title.match(BASE_SHEET_PATTERN);
    if (!match) continue;
    const header = rows[0] || [];
    const materials = rows[1] || [];
    let lastColumn = header.length;
    while (lastColumn > 0 && isBlank(header[lastColumn - 1])) lastColumn -= 1;
    const columns = [];
    for (let column = 3; column < lastColumn; column += 1) {
      if (!isBlank(header[column])) columns.push(column);
    }
    const models = columns.map((column) => ({name: header[column], material: isBlank(materials[column]) ? null : materials[column]}));
    const partRows = [];
    const rowNumbers = [];
    const lastRow = lastFilledRow(rows, 0);
    for (let index = 2; index < lastRow; index += 1) {
      const row = rows[index] || [];
      const quantities = columns.map((column) => (isBlank(row[column]) ? null : row[column]));
      if (isBlank(row[0])) {
        if (quantities.some((quantity) => quantity !== null)) warnings.push(`${title} row ${index + 1}: quantities without a part number were ignored.`);
        continue;
      }
      quantities.forEach((quantity, position) => {
        if (quantity !== null && !isNumericLike(quantity)) warnings.push(`${title} row ${index + 1}, ${asText(models[position].name)}: quantity "${asText(quantity)}" is not a number.`);
      });
      if (quantities.some((quantity) => quantity !== null)) flagPart(row[0], `${title} row ${index + 1}`);
      partRows.push(trimTrailing([row[0], isBlank(row[1]) ? null : row[1], ...quantities]));
      rowNumbers.push(index + 1);
    }
    baseSheets.push({title, year: Number(match[1]), series: match[2], models, rows: partRows, rowNumbers});
  }
  if (!baseSheets.length) throw new Error('No "<year> <series> Base BOM" sheet found - this is not a SuperBOM (CRM BOM) workbook.');

  let crmChanges = DEFAULT_CRM_CHANGES;
  let crmChangesSource = 'built-in (Copy_Macro_v16.6)';
  const changeSheet = sheets[CRM_CHANGE_SHEET];
  if (changeSheet) {
    crmChanges = [];
    crmChangesSource = 'workbook';
    for (let index = 2; index < changeSheet.length; index += 1) {
      const row = changeSheet[index] || [];
      if (isBlank(row[0]) || isBlank(row[1])) continue;
      crmChanges.push({model: asText(row[0]), wrong: asText(row[1]), correct: asText(row[3]), except: asText(row[6])});
    }
  }

  const optionCodes = optionRows.filter((row, index) => index >= 4 && typeof row[0] === 'string' && /^S\w+/.test(row[0]) && !isNumericLike(row[0])).length;
  return {
    format: SUPER_BOM_FORMAT,
    meta,
    optionRows,
    optionLastRowA,
    consumables,
    consumableRowNumbers,
    baseSheets,
    crmChanges,
    crmChangesSource,
    stats: {
      optionCodes,
      optionsWithParts: optionRows.filter((row, index) => index >= 4 && !isBlank(row[0]) && !isNumericLike(row[0]) && !isBlank(row[2])).length,
      consumables: consumables.length,
      baseSheets: baseSheets.length,
      models: baseSheets.reduce((total, sheet) => total + sheet.models.length, 0),
    },
    warnings,
  };
}

// ---------------------------------------------------------------------------
// Excel-compatible ordering (the macro sorts the generated rows by description)
// ---------------------------------------------------------------------------

// Excel sorts text with the Windows "word sort": case-insensitive, hyphens and apostrophes
// ignored, punctuation before digits before letters.
const PUNCTUATION_ORDER = ' !"#$%&()*,./:;?@[\\]^_`{|}~+<=>';

function textSortKey(value) {
  const folded = String(value).normalize('NFD').replace(/[̀-ͯ]/g, '').toUpperCase();
  const weights = [];
  let ignored = 0;
  for (const char of folded) {
    if (char === "'" || char === '-') {
      ignored += 1;
      continue;
    }
    const code = char.codePointAt(0);
    if (char === ' ' || char === '\t') weights.push(0);
    else if (code >= 48 && code <= 57) weights.push(1e6 + code);
    else if (code >= 65 && code <= 90) weights.push(2e6 + code);
    else {
      const position = PUNCTUATION_ORDER.indexOf(char);
      if (position >= 0) weights.push(position);
      else if (/\p{L}/u.test(char)) weights.push(3e6 + code);
      else weights.push(1000 + code);
    }
  }
  return {weights, ignored};
}

function excelTextCompare(a, b) {
  const left = textSortKey(a);
  const right = textSortKey(b);
  const length = Math.min(left.weights.length, right.weights.length);
  for (let index = 0; index < length; index += 1) {
    if (left.weights[index] !== right.weights[index]) return left.weights[index] - right.weights[index];
  }
  if (left.weights.length !== right.weights.length) return left.weights.length - right.weights.length;
  return left.ignored - right.ignored;
}

/** Ascending Excel sort of cell values: numbers first, then text, blanks last. */
function excelValueCompare(a, b) {
  const rank = (value) => (isBlank(value) ? 2 : typeof value === 'number' ? 0 : 1);
  if (rank(a) !== rank(b)) return rank(a) - rank(b);
  if (rank(a) === 0) return a - b;
  if (rank(a) === 1) return excelTextCompare(a, b);
  return 0;
}

// ---------------------------------------------------------------------------
// Generation
// ---------------------------------------------------------------------------

function findBaseColumn(superBom, {materialCode, modelYear, series, model}) {
  if (!isBlank(materialCode)) {
    for (const sheet of superBom.baseSheets) {
      const position = sheet.models.findIndex((entry) => sameText(asText(entry.material).trim(), asText(materialCode).trim()));
      if (position >= 0) return {sheet, position};
    }
  }
  if (!isBlank(modelYear) && !isBlank(model)) {
    const wantedSeries = asText(series) || asText(model).slice(0, 3);
    const sheet = superBom.baseSheets.find((entry) => sameText(entry.title, `${modelYear} ${wantedSeries} Base BOM`));
    if (sheet) {
      // Range.Find starts after the first cell and wraps around.
      const order = [...sheet.models.keys()].slice(1).concat(0);
      const position = order.find((index) => sameText(sheet.models[index].name, model));
      if (position !== undefined) return {sheet, position};
    }
  }
  return null;
}

function applyCrmChanges(codes, changes, modelYear, modelName) {
  const applied = [];
  const full = `${modelYear} ${modelName}`;
  const short = `${modelYear} ${asText(modelName).slice(0, 3)}`;
  for (let index = 0; index < codes.length; index += 1) {
    for (const change of changes) {
      if ((change.model !== full && change.model !== short) || codes[index] !== change.wrong) continue;
      if (change.except && codes.some((code) => sameText(code, change.except))) continue;
      applied.push({model: change.model, wrong: change.wrong, correct: change.correct});
      codes[index] = change.correct;
    }
  }
  return applied;
}

function findOptionRow(superBom, lookup) {
  // Range("A5:A" & lastrow).Find(...): whole-cell, case-insensitive, row 5 is looked at last.
  const rows = superBom.optionRows;
  const last = Math.min(superBom.optionLastRowA, rows.length);
  for (let rowNumber = 6; rowNumber <= last; rowNumber += 1) {
    if (sameText(rows[rowNumber - 1]?.[0], lookup)) return rowNumber - 1;
  }
  if (last >= 5 && sameText(rows[4]?.[0], lookup)) return 4;
  return -1;
}

/** Expand a zero-based option index into its one-based Excel rows. A numeric BOM level 0 is valid. */
function optionParts(superBom, index, onOverflow) {
  const rows = superBom.optionRows;
  if (isBlank(rows[index]?.[2])) return [];
  const countCell = rows[index + 1]?.[0];
  const extra = isNumericLike(countCell) ? Math.floor(toNumber(countCell)) : 0;
  // Bound even a corrupted count to the sheet. Generation reports the truncated group.
  const last = index + extra;
  if (last >= rows.length) onOverflow?.(index + 2);
  const numbers = [];
  for (let i = index; i <= last && i < rows.length; i++) numbers.push(i + 1);
  return numbers;
}

function specialApplies(value, seriesKey, modelKey) {
  const special = asText(value).toLowerCase();
  // Existing SO BOM uses substring matching. Matrix can instead compare whole
  // series/model tokens, keeping spaces inside names such as "SRC20F 2 Bunks".
  const listed = modelKey
    ? special.split(/[(),;]|\s+(?=\d{4}[a-z])/).some(token => token.trim() === seriesKey || token.trim() === modelKey)
    : special.includes(seriesKey);
  return special.includes('(') ? listed : !listed;
}

/**
 * Build the SO BOM lines of one vehicle.
 *
 * input: {
 *   materialCode   vehicle material (SAP / Commerce product code, e.g. "Z12112513") - preferred way to find the model
 *   modelYear, model, series   fallback: the way the macro finds the model ("2027", "SRC22S", "SRC")
 *   optionCodes    selected option codes in configuration order (e.g. "SR2716604")
 * }
 * result: {ok, issues[], warnings[], lines[], material, modelName, modelYear, series, sheetTitle, crmChanges[]}
 * lines: {part, description, quantity, station} - first line stays first, the rest is sorted like the macro does.
 * Optional trace adds the original contributions for each sorted line and a decision per option row.
 * exactModel is for Matrix comparisons only. Default calls retain the existing SO BOM rules.
 */
function generateSoBom(superBom, input, {trace = false, exactModel = false} = {}) {
  const issues = [];
  const warnings = [];
  const sources = trace ? new Map() : null;
  const decisions = trace ? [] : null;
  const base = findBaseColumn(superBom, input);
  if (!base) {
    const wanted = !isBlank(input.materialCode) ? `material ${input.materialCode}` : `${asText(input.modelYear)} ${asText(input.model)}`.trim() || 'this vehicle';
    return {ok: false, issues: [{kind: 'missing-standard-bom', detail: wanted, message: `Missing Standard BOM (${wanted})`}], warnings, lines: [], crmChanges: [],
      ...(trace && {trace: {sources: [], decisions}})};
  }
  const {sheet, position} = base;
  const modelName = asText(sheet.models[position].name);
  const material = sheet.models[position].material;
  const modelYear = sheet.year;
  if (isBlank(material)) issues.push({kind: 'missing-material', message: `${sheet.title}: no material code in row 2 for ${modelName}`});
  const compact = (value) => asText(value).toLowerCase().replace(/[^a-z0-9]/g, '');
  if (!isBlank(input.model) && compact(input.model) !== compact(modelName)) {
    warnings.push({kind: 'model-mismatch', expected: asText(input.model), actual: modelName, message: `Schedule model "${asText(input.model)}" differs from the SuperBOM model "${modelName}" of material ${asText(material)}.`});
  }
  if (!isBlank(input.modelYear) && Number(input.modelYear) !== modelYear) {
    warnings.push({kind: 'year-mismatch', expected: asText(input.modelYear), actual: String(modelYear), message: `Schedule model year "${asText(input.modelYear)}" differs from the SuperBOM sheet "${sheet.title}".`});
  }

  const lines = [];
  const addQuantity = (line, quantity) => {
    line.quantity = toNumber(line.quantity) + toNumber(quantity);
  };
  // Range("I3:I" & k).Find(part): whole-cell, case-insensitive, the first row is looked at last.
  const findLine = (part) => {
    for (let index = 1; index < lines.length; index += 1) {
      if (sameText(lines[index].part, part)) return lines[index];
    }
    return lines.length && sameText(lines[0].part, part) ? lines[0] : null;
  };

  // 1. base BOM of the model
  for (const [index, row] of sheet.rows.entries()) {
    const quantity = row[2 + position];
    if (isBlank(quantity)) continue;
    if (!isNumericLike(quantity)) issues.push({kind: 'quantity-not-number', message: `${sheet.title}: quantity "${asText(quantity)}" of ${asText(row[0])} is not a number`});
    const line = {part: row[0], description: isBlank(row[1]) ? null : row[1], quantity, station: asText(row[0]).slice(0, 1).toLowerCase() === 'd' ? 'X' : null};
    lines.push(line);
    // Older format-1 caches have no row numbers. Blank source rows may have been removed.
    if (trace) sources.set(line, [{kind: 'base', quantity, row: sheet.rowNumbers?.[index] ?? null}]);
  }

  // 2. option BOM of every selected option
  const codes = (input.optionCodes || []).map((code) => asText(code).trim());
  const originalCodes = trace ? codes.slice() : null;
  const crmChanges = applyCrmChanges(codes, superBom.crmChanges || [], modelYear, modelName);
  const specialKey = `${modelYear}${modelName.slice(0, 3)}`.toLowerCase();
  const modelKey = exactModel ? `${modelYear}${modelName}`.toLowerCase() : null;
  for (const [index, code] of codes.entries()) {
    const skip = code === '' || code[0] !== 'S' || code.slice(4, 7) === '165';
    const lookup = skip ? null : `S${code.slice(-5)}`;
    const record = (action, row = null, quantity = null) => {
      if (!trace) return;
      const cells = superBom.optionRows[row - 1];
      decisions.push({input: originalCodes[index], code, lookup, row, action,
        part: cells?.[3] ?? null, quantity, special: asText(cells?.[6])});
    };
    if (skip) {
      record('skip');
      continue;
    }
    const rowIndex = findOptionRow(superBom, lookup);
    if (rowIndex < 0) {
      issues.push({kind: 'missing-option-bom', code, message: `Missing Option ${code} BOM`});
      record('missing');
      continue;
    }
    const parts = optionParts(superBom, rowIndex, countRow => {
      issues.push({kind: 'invalid-option-count', code, message: `Option ${code}: extra rows in "${OPTION_SHEET}" A${countRow} exceed the sheet length`});
      record('invalid', countRow);
    });
    if (!parts.length) record('empty', rowIndex + 1);
    for (const rowNumber of parts) {
      const row = superBom.optionRows[rowNumber - 1] || [];
      const part = row[3];
      const quantity = isBlank(row[5]) ? 0 : row[5];
      if (!specialApplies(row[6], specialKey, modelKey)) {
        record('exclude', rowNumber, quantity);
        continue;
      }
      if (isBlank(part)) {
        issues.push({kind: 'option-without-part', code, message: `Option ${code}: row ${rowNumber} of "${OPTION_SHEET}" has no part number`});
        record('invalid', rowNumber, quantity);
        continue;
      }
      if (!isNumericLike(quantity)) {
        issues.push({kind: 'quantity-not-number', code, message: `Option ${code}: quantity "${asText(quantity)}" of ${asText(part)} is not a number`});
        record('invalid', rowNumber, quantity);
        continue;
      }
      let line = findLine(part);
      if (line) addQuantity(line, quantity);
      else {
        line = {part, description: isBlank(row[4]) ? null : row[4], quantity: toNumber(quantity), station: null};
        lines.push(line);
        if (trace) sources.set(line, []);
      }
      if (trace) sources.get(line).push({kind: 'option', quantity: toNumber(quantity), row: rowNumber, code, lookup});
      record('include', rowNumber, toNumber(quantity));
    }
  }

  // 3. consumables (always appended, never merged)
  for (const [index, [part, description, quantity]] of superBom.consumables.entries()) {
    const line = {part, description, quantity, station: null};
    lines.push(line);
    if (trace) sources.set(line, [{kind: 'consumable', quantity, row: superBom.consumableRowNumbers?.[index] ?? null}]);
  }

  for (const line of lines) {
    if (isSuspiciousPart(line.part)) {
      warnings.push({kind: 'suspicious-part', part: line.part, description: asText(line.description).trim(), message: `Part number "${line.part}" (${asText(line.description).trim()}) is not a clean SAP part number - fix it in the SuperBOM or SAP will reject the row.`});
    }
  }

  // 4. the macro sorts everything below the first row by description
  const sorted = lines.slice(0, 1).concat(
    lines
      .slice(1)
      .map((line, index) => ({line, index}))
      .sort((a, b) => excelValueCompare(a.line.description, b.line.description) || a.index - b.index)
      .map((entry) => entry.line),
  );

  return {
    ok: issues.length === 0,
    issues,
    warnings,
    lines: sorted,
    material,
    modelName,
    modelYear,
    series: sheet.series,
    sheetTitle: sheet.title,
    crmChanges,
    ...(trace && {trace: {sources: sorted.map(line => sources.get(line)), decisions}}),
  };
}

// ---------------------------------------------------------------------------
// Upload sheet (the "SO BOM Template" layout ZPPC03 reads)
// ---------------------------------------------------------------------------

const SO_BOM_HEADER = [
  ['销售订单', '销售订单行号', '物料编码', '工厂', '基本数量', '创建日期', '物料描述', 'BOM文本', '组件物料号', '组件物料描述', '工位', '组件数量 ', '组件计量单位', '组件报废百分比', '成本核算标识 ', '存储地点'],
  ['是', '是', '是', '是', '是', '是', '否', '否', '是', '否', '否', '是', '否', '否', '否', '否'],
];
// header cell styles per column: 1 = mandatory (red), 2 = mandatory date (red, yyyymmdd), 3 = optional (grey)
const HEADER_STYLES = [1, 1, 1, 1, 1, 2, 3, 3, 1, 3, 3, 1, 3, 3, 3, 3];
const COLUMN_WIDTHS = [9.5703125, 14, 9.5703125, 5.28515625, 9.5703125, 9.5703125, 9.5703125, 9.5703125, 11.7109375, 14, 5.28515625, 10, 14, 16.140625, 14.42578125, 9.5703125];

/** "20261211": the creation date the way the upload sheet wants it (yyyymmdd, local time). */
function soBomDate(date = new Date()) {
  const two = (value) => String(value).padStart(2, '0');
  return `${date.getFullYear()}${two(date.getMonth() + 1)}${two(date.getDate())}`;
}

/**
 * Data rows (A..P) of one vehicle as the macro writes them. The macro leaves the creation date (column F) empty;
 * pass `createdOn` ("yyyymmdd") to fill it. The station column keeps its "X" on the semi-van row.
 */
function soBomDataRows(salesOrder, result, createdOn = '') {
  return result.lines.map((line) => {
    const row = new Array(16).fill(null);
    row[0] = asText(salesOrder).trim();
    row[1] = SO_BOM_ITEM_NUMBER;
    row[2] = result.material;
    row[3] = SO_BOM_PLANT;
    row[4] = SO_BOM_BASE_QUANTITY;
    row[5] = asText(createdOn).trim() || null;
    row[8] = line.part;
    row[9] = line.description;
    row[10] = line.station;
    row[11] = isNumericLike(line.quantity) ? toNumber(line.quantity) : line.quantity;
    return row;
  });
}

const xmlText = (value) => String(value).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g, '');
const columnName = (index) => {
  let name = '';
  for (let n = index + 1; n > 0; n = Math.floor((n - 1) / 26)) name = String.fromCharCode(65 + ((n - 1) % 26)) + name;
  return name;
};

const NS_MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const NS_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const XML_HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';

// Same fonts, fills, borders and cell formats as the workbook the macro saves.
const STYLES_XML = `${XML_HEAD}<styleSheet xmlns="${NS_MAIN}"><numFmts count="1"><numFmt numFmtId="164" formatCode="yyyymmdd"/></numFmts><fonts count="2"><font><sz val="11"/><color theme="1"/><name val="Aptos Narrow"/><family val="2"/><scheme val="minor"/></font><font><sz val="11"/><color rgb="FF000000"/><name val="Aptos Narrow"/><family val="2"/><scheme val="minor"/></font></fonts><fills count="4"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FFFF0000"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FFD8D8D8"/></patternFill></fill></fills><borders count="2"><border><left/><right/><top/><bottom/><diagonal/></border><border><left style="thin"><color indexed="64"/></left><right style="thin"><color indexed="64"/></right><top style="thin"><color indexed="64"/></top><bottom style="thin"><color indexed="64"/></bottom><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="4"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf><xf numFmtId="164" fontId="1" fillId="2" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf><xf numFmtId="0" fontId="1" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles><dxfs count="0"/><tableStyles count="0" defaultTableStyle="TableStyleMedium2" defaultPivotStyle="PivotStyleLight16"/></styleSheet>`;

function sheetXml(grid, {widths, selected}) {
  const strings = grid.strings;
  let body = '';
  let lastRow = 1;
  grid.rows.forEach((cells, offset) => {
    if (!cells) return;
    const rowNumber = offset + 1;
    let xml = '';
    cells.forEach((cell, column) => {
      if (!cell || isBlank(cell.value)) return;
      const style = cell.style ? ` s="${cell.style}"` : '';
      const ref = `${columnName(column)}${rowNumber}`;
      if (typeof cell.value === 'number') xml += `<c r="${ref}"${style}><v>${cell.value}</v></c>`;
      else {
        const text = String(cell.value);
        if (!strings.index.has(text)) {
          strings.index.set(text, strings.list.length);
          strings.list.push(text);
        }
        strings.count += 1;
        xml += `<c r="${ref}"${style} t="s"><v>${strings.index.get(text)}</v></c>`;
      }
    });
    if (!xml) return;
    body += `<row r="${rowNumber}" spans="1:16">${xml}</row>`;
    lastRow = rowNumber;
  });
  const cols = widths
    ? `<cols>${widths.map((width, index) => `<col min="${index + 1}" max="${index + 1}" width="${width}" bestFit="1" customWidth="1"/>`).join('')}</cols>`
    : '';
  const dimension = body ? `A1:P${lastRow}` : 'A1';
  return `${XML_HEAD}<worksheet xmlns="${NS_MAIN}" xmlns:r="${NS_REL}"><dimension ref="${dimension}"/><sheetViews><sheetView${selected ? ' tabSelected="1"' : ''} workbookViewId="0"/></sheetViews><sheetFormatPr defaultRowHeight="15"/>${cols}<sheetData>${body}</sheetData><pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/></worksheet>`;
}

const headerCells = (rowIndex) => SO_BOM_HEADER[rowIndex].map((value, column) => ({value, style: HEADER_STYLES[column]}));
const dataCells = (row) => row.map((value) => ({value}));

/**
 * Lay the vehicles out on the upload sheet.
 * layout "single" / "merged": header in rows 1-2, data from row 3 (what ZPPC03 expects).
 * layout "macro-merge": what combine.xlsm produces - first block at row 3, every vehicle with its own
 *   header and one empty row between vehicles.
 */
function soBomSheetRows(blocks, layout = 'merged') {
  const rows = [];
  if (layout === 'macro-merge') {
    let next = 2; // zero-based index of row 3
    for (const block of blocks) {
      rows[next] = headerCells(0);
      rows[next + 1] = headerCells(1);
      block.forEach((row, offset) => {
        rows[next + 2 + offset] = dataCells(row);
      });
      next += block.length + 3;
    }
    return rows;
  }
  rows.push(headerCells(0), headerCells(1));
  for (const block of blocks) for (const row of block) rows.push(dataCells(row));
  return rows;
}

const encoder = new TextEncoder();

const CRC_TABLE = (() => {
  const table = new Uint32Array(256);
  for (let n = 0; n < 256; n += 1) {
    let c = n;
    for (let k = 0; k < 8; k += 1) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    table[n] = c >>> 0;
  }
  return table;
})();

function crc32(data) {
  let c = 0xffffffff;
  for (let index = 0; index < data.length; index += 1) c = CRC_TABLE[(c ^ data[index]) & 0xff] ^ (c >>> 8);
  return (c ^ 0xffffffff) >>> 0;
}

/** Minimal ZIP writer (stored entries). entries: [{name, data: Uint8Array | string}] */
function buildZip(entries, date = new Date()) {
  const dosTime = (date.getHours() << 11) | (date.getMinutes() << 5) | (date.getSeconds() >> 1);
  const dosDate = (Math.max(0, date.getFullYear() - 1980) << 9) | ((date.getMonth() + 1) << 5) | date.getDate();
  const files = entries.map((entry) => {
    const data = typeof entry.data === 'string' ? encoder.encode(entry.data) : entry.data;
    return {name: encoder.encode(entry.name), data, crc: crc32(data)};
  });
  const size = files.reduce((total, file) => total + 30 + file.name.length + file.data.length + 46 + file.name.length, 22);
  const out = new Uint8Array(size);
  const view = new DataView(out.buffer);
  let offset = 0;
  const central = [];
  for (const file of files) {
    central.push(offset);
    view.setUint32(offset, 0x04034b50, true);
    view.setUint16(offset + 4, 20, true);
    view.setUint16(offset + 6, 0x0800, true); // UTF-8 names
    view.setUint16(offset + 8, 0, true);
    view.setUint16(offset + 10, dosTime, true);
    view.setUint16(offset + 12, dosDate, true);
    view.setUint32(offset + 14, file.crc, true);
    view.setUint32(offset + 18, file.data.length, true);
    view.setUint32(offset + 22, file.data.length, true);
    view.setUint16(offset + 26, file.name.length, true);
    view.setUint16(offset + 28, 0, true);
    out.set(file.name, offset + 30);
    out.set(file.data, offset + 30 + file.name.length);
    offset += 30 + file.name.length + file.data.length;
  }
  const centralStart = offset;
  files.forEach((file, index) => {
    view.setUint32(offset, 0x02014b50, true);
    view.setUint16(offset + 4, 20, true);
    view.setUint16(offset + 6, 20, true);
    view.setUint16(offset + 8, 0x0800, true);
    view.setUint16(offset + 10, 0, true);
    view.setUint16(offset + 12, dosTime, true);
    view.setUint16(offset + 14, dosDate, true);
    view.setUint32(offset + 16, file.crc, true);
    view.setUint32(offset + 20, file.data.length, true);
    view.setUint32(offset + 24, file.data.length, true);
    view.setUint16(offset + 28, file.name.length, true);
    view.setUint32(offset + 42, central[index], true);
    out.set(file.name, offset + 46);
    offset += 46 + file.name.length;
  });
  view.setUint32(offset, 0x06054b50, true);
  view.setUint16(offset + 8, files.length, true);
  view.setUint16(offset + 10, files.length, true);
  view.setUint32(offset + 12, offset - centralStart, true);
  view.setUint32(offset + 16, centralStart, true);
  return out;
}

/**
 * Write the upload workbook. `blocks` holds the data rows of each vehicle (see soBomDataRows).
 * "single" and "merged" give the macro's workbook: sheet "SO BOM Template" + empty "Sheet1".
 * "macro-merge" gives the combine.xlsm workbook: everything on "Sheet1".
 */
function buildSoBomWorkbook(blocks, {layout = 'merged', theme = '', creator = 'Dealer Portal', now = new Date()} = {}) {
  const macroMerge = layout === 'macro-merge';
  const grid = {rows: soBomSheetRows(blocks, layout), strings: {list: [], index: new Map(), count: 0}};
  const mainSheet = sheetXml(grid, {widths: macroMerge ? null : COLUMN_WIDTHS, selected: true});
  const sheets = macroMerge ? [{name: 'Sheet1', xml: mainSheet}] : [
    {name: 'SO BOM Template', xml: mainSheet},
    {name: 'Sheet1', xml: sheetXml({rows: [], strings: grid.strings}, {widths: null, selected: false})},
  ];
  const strings = grid.strings;
  const sharedStrings = `${XML_HEAD}<sst xmlns="${NS_MAIN}" count="${strings.count}" uniqueCount="${strings.list.length}">${strings.list
    .map((text) => `<si><t${/^\s|\s$/.test(text) ? ' xml:space="preserve"' : ''}>${xmlText(text)}</t></si>`)
    .join('')}</sst>`;
  const stamp = now.toISOString().replace(/\.\d+Z$/, 'Z');
  const sheetOverrides = sheets.map((_, index) => `<Override PartName="/xl/worksheets/sheet${index + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`).join('');
  const themeOverride = theme ? '<Override PartName="/xl/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>' : '';
  const next = sheets.length + 1;
  const entries = [
    {name: '[Content_Types].xml', data: `${XML_HEAD}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>${sheetOverrides}${themeOverride}<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/><Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/><Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/><Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/></Types>`},
    {name: '_rels/.rels', data: `${XML_HEAD}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>`},
    {name: 'docProps/app.xml', data: `${XML_HEAD}<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"><Application>Microsoft Excel</Application><DocSecurity>0</DocSecurity><ScaleCrop>false</ScaleCrop><HeadingPairs><vt:vector size="2" baseType="variant"><vt:variant><vt:lpstr>Worksheets</vt:lpstr></vt:variant><vt:variant><vt:i4>${sheets.length}</vt:i4></vt:variant></vt:vector></HeadingPairs><TitlesOfParts><vt:vector size="${sheets.length}" baseType="lpstr">${sheets.map((sheet) => `<vt:lpstr>${xmlText(sheet.name)}</vt:lpstr>`).join('')}</vt:vector></TitlesOfParts><LinksUpToDate>false</LinksUpToDate><SharedDoc>false</SharedDoc><HyperlinksChanged>false</HyperlinksChanged><AppVersion>16.0300</AppVersion></Properties>`},
    {name: 'docProps/core.xml', data: `${XML_HEAD}<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dc:creator>${xmlText(creator)}</dc:creator><cp:lastModifiedBy>${xmlText(creator)}</cp:lastModifiedBy><dcterms:created xsi:type="dcterms:W3CDTF">${stamp}</dcterms:created><dcterms:modified xsi:type="dcterms:W3CDTF">${stamp}</dcterms:modified></cp:coreProperties>`},
    {name: 'xl/workbook.xml', data: `${XML_HEAD}<workbook xmlns="${NS_MAIN}" xmlns:r="${NS_REL}"><workbookPr defaultThemeVersion="202300"/><bookViews><workbookView xWindow="0" yWindow="0" windowWidth="28800" windowHeight="15720"/></bookViews><sheets>${sheets.map((sheet, index) => `<sheet name="${xmlText(sheet.name)}" sheetId="${index + 1}" r:id="rId${index + 1}"/>`).join('')}</sheets><calcPr calcId="191029"/></workbook>`},
    {name: 'xl/_rels/workbook.xml.rels', data: `${XML_HEAD}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${sheets.map((_, index) => `<Relationship Id="rId${index + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${index + 1}.xml"/>`).join('')}${theme ? `<Relationship Id="rId${next + 2}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/>` : ''}<Relationship Id="rId${next}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/><Relationship Id="rId${next + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/></Relationships>`},
    ...sheets.map((sheet, index) => ({name: `xl/worksheets/sheet${index + 1}.xml`, data: sheet.xml})),
    ...(theme ? [{name: 'xl/theme/theme1.xml', data: theme}] : []),
    {name: 'xl/styles.xml', data: STYLES_XML},
    {name: 'xl/sharedStrings.xml', data: sharedStrings},
  ];
  return buildZip(entries, now);
}

/** File name the macro gives a single vehicle: "SRC-266337 SO BOM.xlsx". */
const soBomFileName = (chassis) => `${dashedChassis(chassis)} SO BOM.xlsx`;

// ---------------------------------------------------------------------------
// Stored configuration -> option codes
// ---------------------------------------------------------------------------

/**
 * Read the option codes out of the Commerce configuration mirror
 * (`/commerce/config/<chassis>`: {productCode, groups: [{g, c: [[option, value, valueId], ...]}]}).
 * `codes` is null when the mirror still has the old format without value ids.
 */
function configurationOptionCodes(config) {
  const codes = [];
  let pairs = 0;
  let withCodeColumn = 0;
  for (const group of Object.values(config?.groups || {})) {
    if (!group || typeof group !== 'object') continue;
    for (const pair of Object.values(group.c || {})) {
      if (!Array.isArray(pair)) continue;
      pairs += 1;
      if (pair.length < 3) continue;
      withCodeColumn += 1;
      // an option with several values keeps their codes joined with "; "
      for (const code of asText(pair[2]).split(';')) {
        if (code.trim()) codes.push(code.trim());
      }
    }
  }
  return {productCode: asText(config?.productCode).trim(), pairs, codes: pairs > 0 && withCodeColumn === 0 ? null : codes};
}

return {SUPER_BOM_FORMAT, SO_BOM_ITEM_NUMBER, SO_BOM_PLANT, SO_BOM_BASE_QUANTITY, OPTION_SHEET, CONSUMABLE_SHEET, CRM_CHANGE_SHEET, DEFAULT_CRM_CHANGES, CHASSIS_PREFIX_SERIES, isNumericLike, normalizeChassis, dashedChassis, seriesFromChassis, isSuspiciousPart, parseSuperBomSheets, optionParts, excelTextCompare, excelValueCompare, generateSoBom, SO_BOM_HEADER, soBomDate, soBomDataRows, soBomSheetRows, buildZip, buildSoBomWorkbook, soBomFileName, configurationOptionCodes};
})();
if (typeof module !== 'undefined' && module.exports) module.exports = SoBom;
