// Both pages read the same Excel ranges, including blank rows and columns.
// Loading a file here never writes to the SO BOM order or translation caches.
const SuperBomFile = (() => {
  const XLSX_URL = "https://cdn.sheetjs.com/xlsx-0.20.3/package/dist/xlsx.full.min.js";
  let xlsxLib = null;
  function loadXlsx(lang) {
    if (window.XLSX) return Promise.resolve(window.XLSX);
    if (!xlsxLib) xlsxLib = new Promise((ok, bad) => {
      const sc = document.createElement("script"); sc.src = XLSX_URL;
      sc.onload = () => ok(window.XLSX); sc.onerror = () => { xlsxLib = null; bad(new Error(lang === "en" ? "Could not load the Excel reader. Check the network." : "Excel 组件加载失败，请检查网络")); };
      document.head.appendChild(sc);
    });
    return xlsxLib;
  }

  async function read(file, lang) {
    const X = await loadXlsx(lang), wb = X.read(await file.arrayBuffer(), {type: "array"}), sheets = Object.create(null);
    wb.SheetNames.forEach(name => {
      const ws = wb.Sheets[name];
      if (!ws || !ws["!ref"]) { sheets[name] = []; return; }
      const range = X.utils.decode_range(ws["!ref"]); range.s = {r: 0, c: 0};   // keep row/column positions as in Excel
      sheets[name] = X.utils.sheet_to_json(ws, {header: 1, raw: true, defval: null, blankrows: true, range});
    });
    return SoBom.parseSuperBomSheets(sheets, {fileName: file.name});
  }

  function warning(w, lang) {
    if (lang === "en") return w;
    let m = /^(.*) row (\d+): part number "(.*)" is not a clean SAP part number\.$/.exec(w);
    if (m) return `${m[1]} 第 ${m[2]} 行：零件号 "${m[3]}" 不是正常的 SAP 零件号（占位符，或者前后多了空格）`;
    m = /^(.*) row (\d+)(?:, (.*))?: quantity "(.*)" is not a number\.$/.exec(w);
    if (m) return `${m[1]} 第 ${m[2]} 行${m[3] ? "（" + m[3] + "）" : ""}：数量 "${m[4]}" 不是数字`;
    m = /^(.*) row (\d+): quantities without a part number were ignored\.$/.exec(w);
    if (m) return `${m[1]} 第 ${m[2]} 行：有数量但没有零件号，这一行没有用`;
    return w;
  }

  return {key: "commerceSuperBom", loadXlsx, read, warning};
})();
