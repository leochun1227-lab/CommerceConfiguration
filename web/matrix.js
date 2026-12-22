(() => {
  "use strict";
  const $ = id => document.getElementById(id);
  const esc = value => String(value ?? "").replace(/[&<>"']/g, c =>
    ({"&":"&amp;", "<":"&lt;", ">":"&gt;", '"':"&quot;", "'":"&#39;"}[c]));
  const params = new URLSearchParams(location.search);
  function saved(key) { try { return localStorage.getItem(key); } catch { return null; } }
  let lang = (params.get("lang") || saved("commerceLang")) === "en" ? "en" : "zh";
  const t = (zh, en) => lang === "en" ? en : zh;
  const fmt = n => n.toLocaleString("en-US");
  let sb, fileName, catalog, sheet, modelIndex, matrix;
  let tab = "matrix", scope = "parts", codes = [], csvRows = [];
  const folded = new Set(["consumables"]);
  const current = () => matrix.results[modelIndex];
  const exact = () => $("mode").value === "model";
  const kindLabel = kind => ({
    base: t("标准件", "Base"), option: t("选配件", "Options"), consumable: t("耗材", "Consumables")
  })[kind];
  const sourceNo = n => n ? t("第 " + n + " 行", "Row " + n) : "";
  const matches = (values, q) => !q || values.join(" ").toLowerCase().includes(q);
  const empty = msg => '<div class="empty">' + esc(msg) + '</div>';
  const noRows = () => empty(t("没有匹配的记录", "No matching rows"));
  const tag = label => '<span class="tag">' + esc(label) + '</span>';

  function language() {
    document.documentElement.lang = t("zh-CN", "en");
    document.title = t("SuperBOM 矩阵", "SuperBOM Matrix");
    document.querySelectorAll("[data-en]").forEach(el => {
      const key = el.tagName === "INPUT" ? "placeholder" : "textContent";
      el.dataset.zh ??= el[key];
      el[key] = t(el.dataset.zh, el.dataset.en);
      if (key === "placeholder") el.setAttribute("aria-label", el[key]);
    });
    $("lang").textContent = t("EN", "中文");
    $("back").href = "index.html?" + new URLSearchParams({lang, source: params.get("source") || "firebase"}) + "#bom";
    $("intro").innerHTML = [
      ["Base BOM", t("按年份、系列和车型对照零件数量。", "Compare quantities by year, series and model.")],
      ["CRM Option BOM", t("检查选配、代码替换和 Special 条件。", "Check options, replacements and Special conditions.")],
      ["Consumable BOM", t("核对每台车额外追加的耗材。", "Check consumables added to each vehicle.")]
    ].map(([title, text]) => '<div><b>' + title + '</b><p class="muted">' + text + '</p></div>').join("");
    if (sb) { renderFile(); renderChoices(); renderOutput(); }
  }

  function dialog(title, html) {
    $("dialogTitle").textContent = title;
    $("dialogBody").innerHTML = html;
    $("popup").showModal();
    $("dialogBody").scrollTop = 0;
  }
  $("close").onclick = () => $("popup").close();
  $("lang").onclick = () => { lang = t("en", "zh"); language(); };

  $("rules").onclick = () => {
    const rules = [
      ["Base BOM", t("优先用物料号匹配第 2 行，找不到时按年份、系列与第 1 行车型匹配。读取第 3 行起各零件的车型列，跳过空白，保留 0。标准件号以 D 开头时工位填 X。",
        "Match the material in row 2 first, then year, series and model in row 1. Read the model column from row 3, skipping blanks and keeping zero. Base parts starting with D get station X.")],
      ["CRM Change", t("依次按年份＋车型或年份＋系列检查完整 CRM 码。选中了例外码时不替换。工作簿内的 CRM Change 表优先，否则使用内置表。",
        "Match full CRM codes by year and model or series, in order. An exception code prevents the change. A CRM Change sheet overrides the built-in table.")],
      ["CRM Option BOM", t("跳过非 S 开头或第 5 至 7 位为 165 的代码。用 S 加末 5 位查 A 列。C 列为空时无零件，数字 0 有效。下一行 A 列的数字是需要追加读取的行数。D、E、F 列分别为零件号、名称和数量，空数量按 0 计算。",
        "Skip non-S codes and codes with 165 at positions 5–7. Look up S plus the last five characters in column A. Blank C means no parts, but zero is valid. A number in the next A cell counts extra rows. D/E/F hold part, name and quantity. Blank F counts as zero.")],
      ["Special", t("I 列为空时适用所有车型。有括号时只计入列出的范围，无括号时排除列出的范围。SO BOM 按年份＋车型前三位做包含匹配。按具体车型对比时，只认完整的年份系列或年份车型。",
        "Blank I applies to all. Parentheses include only the listed matches, otherwise listed matches are excluded. SO BOM checks for year plus the first three model characters as a substring. Exact mode checks whole year-series or year-model entries.")],
      [t("数量合并","Merging"), t("选配零件命中已有零件号时累加，忽略大小写，首行最后匹配。未命中则新增一行。重复输入会重复计入。矩阵按原始行展示，试算明细显示合并结果。",
        "Add option quantities to an existing part, ignoring case and searching the first line last. Otherwise add a row. Repeated inputs count repeatedly. The matrix shows source rows and the preview shows merged quantities.")],
      ["Consumable BOM", t("从第 2 行起逐行追加有零件号的耗材，即使同号也单列。结果保留首行，其余按零件描述排序。", "Append consumables with a part number from row 2, even if already present. Keep the first result line fixed and sort the rest by description.")]
    ];
    dialog(t("计算规则", "Calculation rules"), '<p class="muted">' +
      t("沿用 SO BOM 中的 Copy_Macro_v16.6 计算逻辑，读取 Excel 已保存的数值，不执行 VBA。", "Uses the SO BOM implementation of Copy_Macro_v16.6. Reads saved Excel values without running VBA.") +
      '</p><table>' + rules.map(([k, v]) => '<tr><td>' + k + '</td><td>' + v + '</td></tr>').join("") + '</table>');
  };

  function renderFile() {
    const {optionCodes, models, consumables} = sb.stats;
    $("source").innerHTML = '<b>' + esc(fileName) + '</b><span>' +
      t(`${fmt(models)} 个车型　${fmt(optionCodes)} 个选项　${fmt(consumables)} 项耗材`,
        `${fmt(models)} models　${fmt(optionCodes)} options　${fmt(consumables)} consumables`) + '</span>';
    if (!sb.consumableRowNumbers || sb.baseSheets.some(s => !s.rowNumbers)) {
      const info = document.createElement("small");
      info.textContent = t("旧缓存缺少标准件或耗材行号，重新载入 Excel 即可查看。", "Reload Excel to see base or consumable row numbers missing from the old cache.");
      $("source").append(info);
    }
    $("pick").querySelector("span").textContent = t("更换 SuperBOM", "Change SuperBOM");
    $("warnings").hidden = !sb.warnings.length;
    $("warnings").querySelector("span").textContent = t(sb.warnings.length + " 处待检查", "Warnings (" + sb.warnings.length + ")");
  }
  $("warnings").onclick = () => {
    dialog(t("工作簿检查", "Workbook checks"), '<p class="muted">' +
      t("零件号按原值参与计算。请在 Excel 中核对后重新载入。","Part numbers are used as entered. Check the original Excel file and reload it after editing.") +
      '</p><ol>' + sb.warnings.map(w => {
        const index = sb.baseSheets.findIndex(s => w.startsWith(s.title + " row "));
        const part = /part number "(.*)" is not/.exec(w)?.[1];
        const goto = index >= 0 && part ? ` <button class="link" data-sheet="${index}" data-part="${esc(part)}">${t("定位零件","Show part")}</button>` : "";
        return '<li>' + esc(SuperBomFile.warning(w, lang)) + goto + '</li>';
      }).join("") + '</ol>');
    $("dialogBody").querySelectorAll("[data-sheet]").forEach(btn => btn.onclick = () => {
      $("popup").close();
      setSheet(sb.baseSheets[btn.dataset.sheet]);
      folded.delete("base");
      selectTab("matrix");
      $("filter").value = btn.dataset.part.trim();
      renderTable();
    });
  };

  function selectOptions(id, list, index) {
    $(id).replaceChildren(...list.map((name, i) => new Option(name, i)));
    $(id).selectedIndex = index;
  }
  const years = () => [...new Set(sb.baseSheets.map(s => s.year))].sort((a, b) => b - a);
  const yearSheets = year => sb.baseSheets.filter(s => s.year === year);

  function setSheet(next, index = 0) {
    sheet = next;
    modelIndex = index;
    selectOptions("year", years(), years().indexOf(sheet.year));
    const list = yearSheets(sheet.year);
    selectOptions("series", list.map(s => s.series), list.indexOf(sheet));
    selectOptions("model", sheet.models.map(m => [m.name, m.material].filter(Boolean).join("  /  ")), index);
    $("filter").value = "";
    $("table").scrollTo(0, 0);
    recalculate();
  }
  $("year").onchange = () => {
    const list = yearSheets(years()[$("year").value]);
    const next = list.find(s => s.series === sheet.series) || list[0];
    setSheet(next, Math.max(0, next.models.findIndex(m => m.name === sheet.models[modelIndex].name)));
  };
  $("series").onchange = () => setSheet(yearSheets(sheet.year)[$("series").value]);
  $("model").onchange = () => { modelIndex = Number($("model").value); renderOutput(); };
  $("mode").onchange = () => recalculate();

  function load(sbFile, name) {
    if (sbFile?.format !== SoBom.SUPER_BOM_FORMAT || !sbFile.baseSheets?.some(s => s.models.length))
      throw new Error(t("未找到有效的车型列。", "No model columns found."));
    const items = BomMatrix.catalog(sbFile);
    sb = {...sbFile, baseSheets: sbFile.baseSheets.filter(s => s.models.length)};
    fileName = name;
    catalog = items;
    codes = [];
    tab = "matrix";
    scope = items.some(i => i.rows.length) ? "parts" : "all";
    $("find").value = "";
    $("welcome").hidden = true;
    $("work").hidden = false;
    $("error").hidden = true;
    folded.clear(); folded.add("consumables");
    renderFile(); renderChoices(); setSheet(yearSheets(years()[0])[0]);
  }
  async function openFile(file) {
    if (!file || $("pick").disabled) return;
    $("pick").disabled = $("browse").disabled = true;
    try {
      const data = await SuperBomFile.read(file, lang);
      load(data, file.name);
    } catch (e) {
      $("error").textContent = t("无法载入文件。", "Cannot load file. ") + e.message;
      $("error").hidden = false;
    } finally { $("pick").disabled = $("browse").disabled = false; }
  }
  $("pick").onclick = $("browse").onclick = () => $("file").click();
  $("file").onchange = e => { openFile(e.target.files[0]); e.target.value = ""; };
  window.addEventListener("dragover", e => {
    e.preventDefault();
    if (e.dataTransfer.types.includes("Files")) document.body.classList.add("drag");
  });
  window.addEventListener("dragleave", e => { if (!e.relatedTarget) document.body.classList.remove("drag"); });
  window.addEventListener("drop", e => {
    e.preventDefault(); document.body.classList.remove("drag"); openFile(e.dataTransfer.files[0]);
  });

  function renderChoices() {
    $("count").textContent = codes.length;
    $("clear").disabled = !codes.length;
    document.querySelectorAll("[data-scope]").forEach(b => b.setAttribute("aria-pressed", b.dataset.scope === scope));
    const q = $("find").value.trim().toLowerCase();
    const selected = new Set(codes);
    const lookup = new Map(catalog.map(item => [item.code, item]));
    const items = scope === "selected" ? codes.map((code, pos) => {
      const item = code.startsWith("S") ? lookup.get("S" + code.slice(-5)) : null;
      return {...item, code, pos, search: code.toLowerCase() + " " + (item?.search || "")};
    }) : catalog;
    let group, html = "";
    for (const item of items) {
      if ((scope === "parts" && !item.rows.length) || !item.search.includes(q)) continue;
      const checked = selected.has(item.code);
      if (group !== item.field) {
        group = item.field;
        if (group) html += '<div class="group">' + esc(group) + '</div>';
      }
      html += `<label class="${checked ? "checked" : ""}" title="${esc(item.group)}">
        <input type="checkbox" value="${esc(item.code)}" ${item.pos != null ? 'data-pos="' + item.pos + '"' : ""} ${checked ? "checked" : ""}>
        <span><code>${esc(item.code)}</code>${item.special ? tag("Special") : ""}${item.rows?.length === 0 ? tag(t("无零件","No parts")) : ""}
        <p>${esc(item.name || t("查看选项判定","See option rules"))}</p></span></label>`;
    }
    $("choices").innerHTML = html || (scope === "selected" && !codes.length ? empty(t("尚未选择选项","No options selected")) : noRows());
  }

  function changeCodes() {
    folded.delete("options");
    $("table").scrollTop = 0;
    $("filter").value = "";
    renderChoices();
    recalculate();
  }
  $("scope").onclick = e => {
    if (!e.target.dataset.scope) return;
    scope = e.target.dataset.scope;
    $("find").value = ""; $("choices").scrollTop = 0; renderChoices();
  };
  $("choices").onchange = e => {
    const input = e.target, code = input.value;
    if (input.checked) codes.push(code);
    else codes.splice(input.dataset.pos ?? codes.indexOf(code), 1);
    const index = [...$("choices").querySelectorAll("input")].indexOf(input);
    changeCodes();
    $("choices").querySelectorAll("input")[index]?.focus({preventScroll:true});
  };
  $("find").oninput = () => { $("choices").scrollTop = 0; renderChoices(); };
  $("clear").onclick = () => { codes = []; if (scope === "selected") scope = "all"; changeCodes(); };
  $("paste").onclick = () => {
    dialog(t("输入选项代码", "Enter option codes"),
      '<p>' + t("用空格、换行或逗号分隔。使用完整 CRM 码可触发 CRM 替换，S 短码直接查表。重复代码会重复计入。", "Separate by spaces, newlines or commas. Use full CRM codes for substitution rules or short S codes for direct lookup. Repeated codes count repeatedly.") +
      '</p><textarea id="codes" aria-label="CRM option codes" placeholder="SR2716601, S00804"></textarea>' +
      '<div class="row"><button id="apply" class="primary push">' + t("应用并试算", "Apply codes") + '</button></div>');
    $("codes").value = codes.join("\n");
    $("codes").focus();
    $("apply").onclick = () => {
      codes = $("codes").value.trim().toUpperCase().split(/[\s,;，；]+/).filter(Boolean);
      $("popup").close();
      $("find").value = "";
      scope = codes.length ? "selected" : "all";
      changeCodes();
      selectTab("decisions");
    };
  };

  function recalculate() {
    matrix = BomMatrix.build(sb, sheet, codes, exact());
    renderOutput();
  }

  function renderOutput() {
    const result = current();
    const counts = [
      ...["base", "option", "consumable"].map(kind => [kindLabel(kind), result.trace.sources.reduce(
        (n, row) => n + row.filter(s => s.kind === kind).length, 0)]),
      [t("合并后行数", "BOM rows"), result.lines.length]
    ];
    $("summary").innerHTML = counts.map(([label, n]) => `<div>${label}<strong>${fmt(n)}</strong></div>`).join("");
    const messages = [];
    if (result.issues.length) {
      messages.push('<div class="notice bad">' + t("试算不完整。", "Partial result. ") +
        result.issues.map(i => esc(i.message)).join(" / ") + '</div>');
    }
    if (result.warnings.length) {
      messages.push('<div class="notice">' + result.warnings.map(w =>
        w.kind === "suspicious-part" ? t("请核对零件号", "Check part number") + ' <code>' + esc(JSON.stringify(w.part)) + '</code>'
          : esc(w.message)).join(" / ") + '</div>');
    }
    if (exact()) {
      messages.push('<div class="notice">' + t("按具体车型对比中。原 SO BOM 仍按系列匹配。", "Exact model preview. SO BOM still matches by series.") + '</div>');
    } else if (result.trace.decisions.some(d => d.special && /\d{4}[a-z]{3}\d/i.test(d.special))) {
      messages.push('<div class="notice">' + t("Special 含具体车型。按系列匹配可能计入同系列其他车型的零件。", "Special names specific models. Series matching may include parts for other models.") + '</div>');
    }
    if (tab === "matrix" && codes.length && !result.trace.decisions.some(d => d.action === "include") && result.ok) {
      messages.push('<div class="notice">' + t("当前选项未增加零件，详见“选项判定”。", "These options add no parts. See Option rules for details.") + '</div>');
    }
    $("messages").innerHTML = messages.join("");
    document.querySelectorAll("[data-tab]").forEach(b => b.setAttribute("aria-pressed", b.dataset.tab === tab));
    renderTable();
  }

  const partHead = () => t("零件号", "Part no.");
  const nameHead = () => t("零件名称", "Description");
  const qtyHead = () => t("数量", "Qty");
  const partCell = (part, detail = "") => '<td class="part code' + (SoBom.isSuspiciousPart(part) ? " flag" : "") +
    '">' + esc(part) + (detail ? '<small>' + esc(detail) + '</small>' : "") + '</td>';
  const wrap = (header, body) => '<table><thead><tr>' + header + '</tr></thead><tbody>' + body + '</tbody></table>';
  const textCell = value => '<td>' + esc(value) + '</td>';

  function renderMatrix(q) {
    const models = sheet.models;
    $("subtitle").innerHTML = '<b>' + esc(sheet.title) + '</b>　' + t("点击列头切换车型，横线表示未计入。", "Select a column to switch model. A dash means no contribution.");
    const header = `<th class="part">${partHead()}</th><th>${nameHead()}</th>` + models.map((m, i) =>
      `<th class="qty ${i === modelIndex ? "active" : ""}"><button data-column="${i}" aria-pressed="${i === modelIndex}">${esc(m.name)}<small>${esc(m.material)}</small></button></th>`
    ).join("");
    csvRows = [[t("来源", "Source"), t("Excel 行", "Excel row"), t("输入代码","Input"), t("查表码","Lookup"), "Special", partHead(), nameHead(),
      ...models.map(m => m.name + " / " + (m.material ?? ""))]];
    let body = "";
    for (const [key, title] of [["options", "CRM Option BOM"], ["base", sheet.title], ["consumables", "Consumable BOM"]]) {
      const rows = matrix[key].filter(r => matches([r.part, r.description, r.input, r.lookup, r.special, sourceNo(r.row)], q));
      if (!rows.length) continue;
      const show = !!q || !folded.has(key);
      const label = kindLabel({base:"base", options:"option", consumables:"consumable"}[key]);
      body += `<tr><td class="section" colspan="${2 + models.length}"><button data-fold="${key}" aria-expanded="${show}" ${q ? "disabled" : ""}>${label} <small>${rows.length}</small></button></td></tr>`;
      for (const r of rows) {
        csvRows.push([title, r.row, r.input, r.lookup, r.special, r.part, r.description, ...r.values]);
        if (!show) continue;
        const origin = [r.input, sourceNo(r.row)].filter(Boolean).join(" / ");
        const qty = r.values.map((v, i) => {
          const blank = v == null || v === "";
          return `<td class="qty ${i === modelIndex ? "active" : ""} ${blank ? "blank" : ""}">${blank ? "–" : esc(v)}</td>`;
        }).join("");
        body += '<tr>' + partCell(r.part, origin) + '<td class="desc">' + esc(r.description) +
          (r.special ? '<small>Special　' + esc(r.special) + '</small>' : "") + '</td>' + qty + '</tr>';
      }
    }
    return body ? wrap(header, body) : noRows();
  }

  function renderDetail(q) {
    const res = current(), decisions = res.trace.decisions;
    const rows = [];
    let head, subtitle;
    if (tab === "lines") {
      subtitle = t("按 SO BOM 顺序显示。来源标出工作表行号和每次用量。", "SO BOM order. Sources show Excel row and quantity per contribution.");
      head = [partHead(), nameHead(), t("工位", "Station"), qtyHead(), t("数量来源", "Contributions")];
      res.lines.forEach((line, i) => {
        const source = res.trace.sources[i].map(s =>
          [kindLabel(s.kind), s.code, sourceNo(s.row)].filter(Boolean).join(" ") + " × " + (s.quantity ?? "—")).join(" + ");
        rows.push([line.part, line.description, line.station, line.quantity, source]);
      });
    } else if (tab === "decisions") {
      subtitle = t("选项查找与 Special 判定。数量列显示原始用量。", "Option lookup and Special matching. Quantities are before filtering.");
      const actions = {
        include: t("计入", "Included"), exclude: t("排除", "Excluded"), invalid: t("数据异常", "Invalid"),
        empty: t("无零件", "No parts"), skip: t("跳过", "Skipped"), missing: t("未找到", "Not found")
      };
      head = [t("输入代码", "Input"), t("替换后", "Resolved"), t("查表码", "Lookup"), t("行号", "Row"), partHead(), qtyHead(), t("判定", "Decision"), "Special"];
      decisions.forEach(d => rows.push([d.input, d.code, d.lookup, d.row, d.part, d.quantity, actions[d.action], d.special]));
    } else {
      subtitle = (sb.crmChangesSource === "workbook" ? "CRM Change" : "Copy_Macro_v16.6") +
        t(`　本次替换 ${res.crmChanges.length} 次。需输入完整 CRM 代码。`,
          `　${res.crmChanges.length} changes applied. Enter full CRM codes to match.`);
      head = [t("适用范围","Scope"), t("原代码","Original"), t("替换为","Replacement"), t("例外码","Exception"), t("本次试算","This preview")];
      for (const rule of sb.crmChanges) {
        const applied = res.crmChanges.some(r => r.model === rule.model && r.wrong === rule.wrong && r.correct === rule.correct);
        rows.push([rule.model, rule.wrong, rule.correct, rule.except, applied ? t("已替换", "Applied") : "–"]);
      }
    }
    $("subtitle").innerHTML = '<b>' + esc(sheet.models[modelIndex].name) + '</b>　' + subtitle;
    csvRows = [head, ...rows.filter(row => matches(row, q))];
    if (!rows.length && tab === "decisions") return empty(t("先勾选选项，或粘贴 CRM 代码查看判定。", "Select options or paste CRM codes to inspect decisions."));
    if (csvRows.length === 1) return noRows();
    const body = csvRows.slice(1).map(row => {
      if (tab === "lines") return '<tr>' + partCell(row[0]) + '<td class="desc">' + esc(row[1]) + '</td>' +
        textCell(row[2]) + '<td class="amount">' + esc(row[3]) + '</td>' + textCell(row[4]) + '</tr>';
      const status = tab === "decisions" ? 6 : 4;
      return '<tr>' + row.map((value, i) => {
        if (i !== status) return textCell(value);
        const positive = value === t("计入", "Included") || value === t("已替换","Applied");
        return '<td class="' + (positive ? "included" : "muted") + '">' + esc(value) + '</td>';
      }).join("") + '</tr>';
    }).join("");
    return wrap(head.map((v, i) => '<th' + (i === 0 && tab === "lines" ? ' class="part"' : '') + '>' + v + '</th>').join(""), body);
  }
  function revealModel() {
    // Keep the selected column beside the frozen part number even on narrow screens.
    const view = $("table"), active = view.querySelector("th.active");
    if (active) {
      const left = view.getBoundingClientRect().left;
      const first = view.querySelector("th.part").offsetWidth;
      const rect = active.getBoundingClientRect();
      if (rect.left < left + first) view.scrollLeft += rect.left - left - first;
      else if (rect.right > left + view.clientWidth) view.scrollLeft += rect.right - left - view.clientWidth;
    }
  }
  function renderTable() {
    const q = $("filter").value.trim().toLowerCase();
    $("table").innerHTML = tab === "matrix" ? renderMatrix(q) : renderDetail(q);
    revealModel();
    $("export").disabled = csvRows.length < 2 || (tab === "lines" && !current().ok);
  }
  function selectTab(next) {
    tab = next;
    $("filter").value = "";
    renderOutput();
    $("table").scrollTop = 0;
    if (tab !== "matrix") $("table").scrollLeft = 0;
  }
  window.addEventListener("resize", () => { if (sb && tab === "matrix") revealModel(); });
  $("tabs").onclick = e => { if (e.target.dataset.tab) selectTab(e.target.dataset.tab); };
  $("filter").oninput = () => { renderTable(); $("table").scrollTop = 0; };
  $("table").onclick = e => {
    const btn = e.target.closest("button");
    if (!btn) return;
    const {column, fold} = btn.dataset;
    if (column != null) {
      modelIndex = Number(column);
      $("model").selectedIndex = modelIndex;
      renderOutput();
    } else if (fold) {
      if (folded.has(fold)) folded.delete(fold); else folded.add(fold);
      renderTable();
    }
    $("table").querySelector(column != null ? `[data-column="${column}"]` : `[data-fold="${fold}"]`)?.focus({preventScroll:true});
  };
  $("export").onclick = () => {
    const a = document.createElement("a");
    const target = tab === "matrix" ? sheet.series : sheet.models[modelIndex].name;
    a.download = `SuperBOM-${sheet.year}-${target}-${tab}-${$("mode").value}.csv`;
    a.href = URL.createObjectURL(new Blob([BomMatrix.csv(csvRows)], {type:"text/csv;charset=utf-8"}));
    a.click();
    setTimeout(() => URL.revokeObjectURL(a.href), 1000);
  };

  language();
  try {
    const cache = JSON.parse(saved(SuperBomFile.key) || "null");
    if (cache?.superBom) load(cache.superBom, cache.fileName);
  } catch {
    $("error").textContent = t("无法读取缓存，请重新选择 Excel。", "The cached workbook is unreadable. Select the Excel file again.");
    $("error").hidden = false;
  }
})();
