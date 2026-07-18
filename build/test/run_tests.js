#!/usr/bin/env node
/* =========================================================
 * 醫療品質指標月報產生器 — 自動化測試
 *
 * 用法：node run_tests.js [來源資料夾]
 *   來源資料夾需包含 一(1)~(5) 來源檔與 二(1)/(2) 參考檔
 *   未指定時預設為 code 資料夾的上層（即「月報表範例」）
 *
 * 測試內容：
 *   [單元] 燈號公式、SPC 判定、管制圖名稱比對、數值格式
 *   [整合] 以範例檔產出月報與摘要表
 *   [結構] 輸出與參考檔逐格比對：工作表／合併儲存格／欄寬／
 *          靜態欄位／數值欄位／燈號／SPC／填色／Word 表格結構
 * ========================================================= */
'use strict';
const fs = require('fs');
const path = require('path');

/* ---------- 載入依賴（優先 lib/，避免依賴 node_modules） ---------- */
const LIBDIR = path.join(__dirname, '..', 'lib');
const XLSX = require(path.join(LIBDIR, 'xlsx.full.min.js'));
global.ExcelJS = require(path.join(LIBDIR, 'exceljs.min.js'));
global.JSZip = require(path.join(LIBDIR, 'jszip.min.js'));
const XLSXLib = XLSX;
const core = require(path.join(__dirname, '..', 'app_core.js'));
core.setXLSX(XLSX);

const SRC = path.resolve(process.argv[2] || path.join(__dirname, '..', '..', '..'));
const ROCY = 115, MON = 3; // 範例資料的管制圖涵蓋至 2026/03，故以 115年3月 測試

const FILES = {
  comp: '一(1).個別群組報表(綜合).xls',
  psy: '一(2).個別群組報表(精神).xls',
  qip: '一(3).月指標_臨床指標-115-○(月).xlsx',
  ch1: '一(4).管制圖下載(綜合).xls',
  ch2: '一(5).管制圖下載(精神).xls',
  refX: '二(1).115年○月醫療品質指標月報(TCPI.QIP).xlsx',
  refW: '二(2).115年○月份醫療品質指標監測摘要表.docx',
};

/* ---------- 極簡測試框架 ---------- */
let passed = 0, failed = 0;
const failures = [];
function check(name, cond, detail) {
  if (cond) { passed++; }
  else { failed++; failures.push({ name, detail: detail || '' }); }
}
function eq(name, actual, expect) {
  check(name, actual === expect, `期望 ${JSON.stringify(expect)}，實際 ${JSON.stringify(actual)}`);
}
function section(t) { console.log('\n── ' + t + ' ──'); }

/* ---------- 工具 ---------- */
function trimS(v) { return v === null || v === undefined ? '' : String(v).trim(); }
function numEq(a, b, tol) {
  const na = core.toNum(a), nb = core.toNum(b);
  if (na === null || nb === null) return trimS(a) === trimS(b);
  return Math.abs(na - nb) <= (tol === undefined ? 0.005 : tol);
}
function cellPlain(v) { // ExcelJS 值 → 純文字/數值
  if (v === null || v === undefined) return '';
  if (typeof v === 'object') {
    if (Array.isArray(v.richText)) return v.richText.map(r => r.text).join('');
    if (v.result !== undefined) return cellPlain(v.result);
    if (v.formula !== undefined) return '';
    if (v.text !== undefined) return String(v.text);
    return '';
  }
  return v;
}
function hasFill(cell) {
  const f = cell.fill;
  return !!(f && f.type === 'pattern' && f.pattern && f.pattern !== 'none');
}

async function main() {
  /* ================= 單元測試 ================= */
  section('單元測試：TCPI 燈號公式');
  eq('負向>閾值→紅燈', core.tcpiLight('負向', 12.08, 11.85, 10.82), '紅燈(超過閾值)');
  eq('負向>目標值→黃燈', core.tcpiLight('負向', 11.0, 11.85, 10.82), '黃燈(超過目標值)');
  eq('負向未超標→空', core.tcpiLight('負向', 9.9, 11.85, 10.82), '');
  eq('負向等於閾值→落入黃燈判定(依公式為嚴格大於)', core.tcpiLight('負向', 11.85, 11.85, 10.82), '黃燈(超過目標值)');
  eq('正向<閾值→紅燈', core.tcpiLight('正向', 44.12, 61.37, 65.0), '紅燈(低於閾值)');
  eq('正向<目標值→黃燈', core.tcpiLight('正向', 63.0, 61.37, 65.0), '黃燈(低於目標值)');
  eq('正向達標→空', core.tcpiLight('正向', 66.0, 61.37, 65.0), '');
  eq('參考指標→空', core.tcpiLight('參考指標', 99, 1, 1), '');
  eq('閾值為---→不判紅', core.tcpiLight('負向', 99, '---', 1), '黃燈(超過目標值)');
  eq('閾值目標皆---→空', core.tcpiLight('負向', 99, '---', '---'), '');
  eq('數值NP→空', core.tcpiLight('負向', 'NP', 1, 1), '');

  section('單元測試：QIP 燈號公式');
  eq('負向>閾值→超過閾值', core.qipLight('負向', 12.08, 11.85), '超過閾值');
  eq('負向未超→空', core.qipLight('負向', 11.0, 11.85), '');
  eq('正向<閾值→低於閾值', core.qipLight('正向', 90.0, 93.0), '低於閾值');
  eq('正向達標→空', core.qipLight('正向', 95.0, 93.0), '');
  eq('參考指標→空', core.qipLight('參考指標', '---', 0), '');

  section('單元測試：SPC 判定');
  const chart = { base: 'x', sheet: 'x_1', months: {
    202601: { v: 0.95, ucl: 0.9, p2: 0.85, m2: 0.75, lcl: 0.7 },   // > UCL
    202602: { v: 0.88, ucl: 0.9, p2: 0.85, m2: 0.75, lcl: 0.7 },   // > +2σ
    202603: { v: 0.80, ucl: 0.9, p2: 0.85, m2: 0.75, lcl: 0.7 },   // 穩定
    202604: { v: 0.65, ucl: 0.9, p2: 0.85, m2: 0.75, lcl: 0.7 },   // < LCL
    202605: { v: 0.73, ucl: 0.9, p2: 0.85, m2: 0.75, lcl: 0.7 },   // < -2σ
  } };
  eq('高於UCL→>3σ', core.judgeSPC(chart, 202601), '>3σ');
  eq('高於+2σ→>2σ', core.judgeSPC(chart, 202602), '>2σ');
  eq('管制限內→穩定', core.judgeSPC(chart, 202603), '穩定');
  eq('低於LCL→>3σ', core.judgeSPC(chart, 202604), '>3σ');
  eq('低於-2σ→>2σ', core.judgeSPC(chart, 202605), '>2σ');
  eq('查無當月→null', core.judgeSPC(chart, 202612), null);
  const degChart = { base: 'y', sheet: 'y_1', months: {
    202603: { v: 0, denom: 0, ucl: 0.006, p2: 0.006, m2: 0.006, lcl: 0.006 },
  } };
  eq('當月分母0(管制限退化)→null 不誤判', core.judgeSPC(degChart, 202603), null);

  section('單元測試：管制圖名稱比對');
  const charts = [
    { base: core.norm('心臟科加護病房中心導管使用'), sheet: 'a', months: { 1: {} } },
    { base: core.norm('心臟科加護病房中心導管相關血流感'), sheet: 'b', months: { 1: {} } }, // 31字截斷
    { base: core.norm('急性缺血性中風或暫時性腦缺血(TIA)病人出院給予降血脂藥物'), sheet: 'c', months: { 1: {} } },
  ];
  eq('完整名稱精確匹配', (core.findChart(charts, '心臟科加護病房中心導管使用') || {}).sheet, 'a');
  eq('截斷名稱前綴匹配', (core.findChart(charts, '心臟科加護病房中心導管相關血流感染(CLABSI)') || {}).sheet, 'b');
  eq('全形/空白正規化匹配', (core.findChart(charts, '心臟科加護病房 中心導管使用') || {}).sheet, 'a');
  eq('查無→null', core.findChart(charts, '不存在的指標'), null);

  section('單元測試：數值格式');
  eq('fmt2 四捨五入', core.fmt2(10.804), '10.80');
  eq('fmt2 整數補零', core.fmt2(100), '100.00');
  eq('fmt2 字串NP原樣', core.fmt2('NP'), 'NP');
  eq('fmt2 空值→空字串', core.fmt2(null), '');

  /* ================= 整合測試 ================= */
  section('整合測試：來源檔解析');
  const read = f => XLSX.read(fs.readFileSync(path.join(SRC, f)), { type: 'buffer' });
  const srcComp = core.parseGroupReport(read(FILES.comp));
  const srcPsy = core.parseGroupReport(read(FILES.psy));
  const srcQip = core.parseQipSource(read(FILES.qip));
  const chartsAll = [...core.parseCharts(read(FILES.ch1)), ...core.parseCharts(read(FILES.ch2))];
  eq('一(1) 綜合指標數', Object.keys(srcComp).length, 138);
  eq('一(2) 精神指標數', Object.keys(srcPsy).length, 18);
  eq('一(3) QIP指標數', Object.keys(srcQip).length, 41);
  eq('一(4)+(5) 有效管制圖數', chartsAll.length, 171);
  check('AMI-01 數值正確', numEq(srcComp['AMI-01'].value, 96.43), JSON.stringify(srcComp['AMI-01']));
  check('HA01-01 數值正確', numEq(srcQip['HA01-01'].value, 2.44), JSON.stringify(srcQip['HA01-01']));

  section('整合測試：產出月報與摘要表');
  const tplX = fs.readFileSync(path.join(SRC, FILES.refX)); // 參考檔即範本
  const res = await core.generateMonthly({
    templateBuffer: tplX, rocY: ROCY, mon: MON,
    srcComp, srcPsy, srcQip, charts: chartsAll,
  });
  check('月報 buffer 產出', res.xlsxBuffer && res.xlsxBuffer.byteLength > 10000);
  eq('指標總列數', res.items.length, 198);
  check('警告含 HA01-03 缺來源', res.warnings.some(w => w.includes('HA01-03')));

  const pick = core.pickSummary(res.items);
  check('紅燈項目數 > 0', pick.reds.length > 0, String(pick.reds.length));
  check('黃燈項目數 > 0', pick.yellows.length > 0, String(pick.yellows.length));
  check('紅燈含 加護病房死亡率', pick.reds.some(r => String(r.name).includes('加護病房死亡率')));
  check('黃燈含 總剖腹產率', pick.yellows.some(r => String(r.name).includes('總剖腹產率')));
  check('QIP與TCPI重複指標已去重',
    !pick.reds.some(r => String(r.name).includes('急性心肌梗塞住院中死亡率')),
    '摘要表不應同時出現 TCPI「AMI住院中死亡率」與 QIP「急性心肌梗塞住院中死亡率」');

  // 產生器輸出的 tagged 範本
  const tplW = fs.readFileSync(path.join(__dirname, '..', 'template_summary_tagged.docx'));
  const docxBuf = await core.generateSummary({
    templateBuffer: tplW, rocY: ROCY, mon: MON, reds: pick.reds, yellows: pick.yellows,
  });
  check('摘要表 buffer 產出', docxBuf && docxBuf.length > 5000);

  /* ================= 結構比對：月報 vs 參考檔 二(1) ================= */
  section('結構比對：月報 Excel vs 參考檔 二(1)');
  const wbOut = new ExcelJS.Workbook();
  await wbOut.xlsx.load(res.xlsxBuffer);
  const wbRef = new ExcelJS.Workbook();
  await wbRef.xlsx.load(tplX);

  eq('工作表名稱一致', wbOut.worksheets.map(w => w.name).join(','), wbRef.worksheets.map(w => w.name).join(','));

  // ── 參考檔已知不一致（經查證以本工具判定為準）──────────────────
  // AMI-24：管制圖「出院時給予乙型阻斷劑_151」自帶判讀規則之
  //         「任一點落於3SD之外」異常點清單明確列出 2026/03，
  //         參考檔 SPC 欄之「穩定」為當初人工填寫疏漏。
  // AMI-32：2026/03 數值 0.8966 低於 -2σ(0.9059)、高於 LCL(0.874)，
  //         依作業規範單點超出 2σ 應標「>2σ」，參考檔「穩定」為人工疏漏。
  const SPC_OVERRIDES = { 'AMI-24': '>3σ', 'AMI-32': '>2σ' };
  // HA01-03 不存在於一(3)來源檔：設計上留空並發出警告（參考檔為人工另行填入）
  const MISSING_SOURCE_OK = new Set(['HA01-03']);

  const SHEETS = [
    { name: 'TCPI_綜合照護', firstRow: 5, staticCols: [1, 2, 3, 4, 5, 6, 7, 12, 13], dataCols: [8, 9, 10], lightCol: 14, spcCol: 11, colorCols: 14 },
    { name: 'TCPI_急性精神', firstRow: 5, staticCols: [1, 2, 3, 4, 5, 6, 7, 12, 13], dataCols: [8, 9, 10], lightCol: 14, spcCol: 11, colorCols: 14 },
    { name: 'QIP', firstRow: 4, staticCols: [1, 2, 3, 4, 5, 9], dataCols: [6, 7, 8], lightCol: 10, spcCol: null, colorCols: 10 },
  ];
  for (const cfg of SHEETS) {
    const so = wbOut.getWorksheet(cfg.name), sr = wbRef.getWorksheet(cfg.name);
    const tag = '[' + cfg.name + '] ';
    eq(tag + '列數一致', so.rowCount, sr.rowCount);
    eq(tag + '合併儲存格一致',
      JSON.stringify(Object.keys(so._merges || {}).sort()),
      JSON.stringify(Object.keys(sr._merges || {}).sort()));
    // 欄寬
    let widthOK = true, widthDetail = '';
    for (let c = 1; c <= 15; c++) {
      const wo = (so.getColumn(c).width || 0).toFixed(1), wr = (sr.getColumn(c).width || 0).toFixed(1);
      if (wo !== wr) { widthOK = false; widthDetail += `欄${c}: ${wo} vs ${wr}; `; }
    }
    check(tag + '欄寬一致', widthOK, widthDetail);
    // 標題：參考檔的 ○ 換成月份後應與輸出相同
    const t0 = String(cellPlain(so.getCell('A1').value));
    const tr = String(cellPlain(sr.getCell('A1').value)).replace(/(\d{2,3})\s*年\s*[○\d]{1,2}\s*月/g, ROCY + '年' + MON + '月');
    eq(tag + '標題已代入年月', t0, tr);

    let nStatic = 0, nData = 0, nLight = 0, nSpc = 0, nFill = 0;
    const badStatic = [], badData = [], badLight = [], badSpc = [], badFill = [];
    for (let r = cfg.firstRow; r <= sr.rowCount; r++) {
      const code = trimS(cellPlain(sr.getCell(r, 2).value));
      if (!code || code.startsWith('本表') || code.startsWith('<')) continue;
      // 靜態欄位逐格比對
      for (const c of cfg.staticCols) {
        const a = cellPlain(so.getCell(r, c).value), b = cellPlain(sr.getCell(r, c).value);
        if (numEq(a, b, 1e-9) || trimS(a) === trimS(b)) nStatic++;
        else badStatic.push(`${code} 欄${c}: ${JSON.stringify(a)} vs ${JSON.stringify(b)}`);
      }
      // 數值欄位（同一來源資料，應與參考檔相同）
      for (const c of cfg.dataCols) {
        const a = cellPlain(so.getCell(r, c).value), b = cellPlain(sr.getCell(r, c).value);
        if (MISSING_SOURCE_OK.has(code)) {
          if (trimS(a) === '') nData++; // 設計行為：來源缺漏 → 留空待人工填寫
          else badData.push(`${code} 欄${c}: 來源缺漏應留空，實際 ${JSON.stringify(a)}`);
        } else if (numEq(a, b)) nData++;
        else badData.push(`${code} 欄${c}: ${JSON.stringify(a)} vs ${JSON.stringify(b)}`);
      }
      // 燈號（參考檔 QIP 為公式，取其快取結果；無快取則略過）
      const la = trimS(cellPlain(so.getCell(r, cfg.lightCol).value));
      const lbRaw = sr.getCell(r, cfg.lightCol).value;
      const lb = trimS(cellPlain(lbRaw));
      if (lbRaw && typeof lbRaw === 'object' && lbRaw.formula !== undefined && lbRaw.result === undefined) {
        // 公式無快取結果，無法比對
      } else if (la === lb) nLight++;
      else badLight.push(`${code}: ${JSON.stringify(la)} vs ${JSON.stringify(lb)}`);
      // SPC（僅比對雙方皆非 --- 的列；參考檔可能含人工填寫之無管制圖指標）
      if (cfg.spcCol) {
        const sa = trimS(cellPlain(so.getCell(r, cfg.spcCol).value));
        const sb = trimS(cellPlain(sr.getCell(r, cfg.spcCol).value));
        const expectSpc = SPC_OVERRIDES[code] !== undefined ? SPC_OVERRIDES[code] : sb;
        if (sa !== '---' && expectSpc !== '---') {
          if (sa === expectSpc) nSpc++;
          else badSpc.push(`${code}: ${JSON.stringify(sa)} vs 預期 ${JSON.stringify(expectSpc)}`);
        }
      }
      // 填色：紅/黃燈列應有填色、且與參考檔填色列一致
      const fa = hasFill(so.getCell(r, 3)), fb = hasFill(sr.getCell(r, 3));
      if (fa === fb) nFill++;
      else badFill.push(`${code}: 輸出${fa ? '有' : '無'}填色 vs 參考${fb ? '有' : '無'}填色`);
    }
    check(tag + `靜態欄位逐格一致（${nStatic} 格）`, badStatic.length === 0, badStatic.slice(0, 5).join(' | '));
    check(tag + `分子/分母/數值與參考檔一致（${nData} 格）`, badData.length === 0, badData.slice(0, 5).join(' | '));
    check(tag + `燈號與參考檔一致（${nLight} 列）`, badLight.length === 0, badLight.slice(0, 8).join(' | '));
    if (cfg.spcCol) check(tag + `SPC 與參考檔一致（${nSpc} 列）`, badSpc.length === 0, badSpc.slice(0, 8).join(' | '));
    check(tag + `填色列與參考檔一致（${nFill} 列）`, badFill.length === 0, badFill.slice(0, 8).join(' | '));
  }

  /* ================= Excel 相容性防回歸（對應 115年6月檔案打不開事件） ================= */
  section('Excel 相容性：輸出檔不得帶有已知損壞特徵');
  {
    const zOut = await JSZip.loadAsync(res.xlsxBuffer);
    const zTpl = await JSZip.loadAsync(tplX);

    // 1. definedNames 必須與範本完全一致（ExcelJS 曾把 3 個工作表層級的
    //    _xlnm._FilterDatabase 合併成 1 個全域名稱，導致 Excel 拒開）
    const wbOutXml = await zOut.file('xl/workbook.xml').async('string');
    const wbTplXml = await zTpl.file('xl/workbook.xml').async('string');
    const dnOf = x => (x.match(/<definedNames>[\s\S]*?<\/definedNames>/) || [''])[0];
    eq('definedNames 與範本完全一致', dnOf(wbOutXml), dnOf(wbTplXml));
    eq('_FilterDatabase 保留 3 個工作表層級定義',
      (dnOf(wbOutXml).match(/_xlnm\._FilterDatabase/g) || []).length, 3);
    check('_FilterDatabase 均保留 localSheetId 與 hidden',
      !/<definedName name="_xlnm\._FilterDatabase"(?![^>]*localSheetId)/.test(dnOf(wbOutXml)));

    // 2. 不得出現 DPI -1 溢位（ExcelJS pageSetup 已知問題）
    let dpiBad = false;
    for (const p of Object.keys(zOut.files)) {
      if (!/^xl\/worksheets\/sheet\d+\.xml$/.test(p)) continue;
      const x = await zOut.file(p).async('string');
      if (x.includes('4294967295')) dpiBad = true;
    }
    check('無 horizontalDpi/verticalDpi 溢位值', !dpiBad);

    // 3. 公式已改為值，calcChain 必須移除且無殘留引用（孤兒 calcChain 會觸發修復）
    check('calcChain.xml 已移除', !zOut.file('xl/calcChain.xml'));
    const ctOut = await zOut.file('[Content_Types].xml').async('string');
    check('[Content_Types] 無 calcChain 殘留', !ctOut.includes('calcChain'));
    const relsOut = await zOut.file('xl/_rels/workbook.xml.rels').async('string');
    check('workbook.rels 無 calcChain 殘留', !relsOut.includes('calcChain'));

    // 4. 除了預期修改的部件，其餘部件必須與範本位元組完全一致
    //    （printerSettings、headerFooter、theme、sharedStrings 等全保留）
    const MODIFIED = new Set([
      'xl/worksheets/sheet1.xml', 'xl/worksheets/sheet2.xml', 'xl/worksheets/sheet3.xml',
      'xl/styles.xml', 'xl/workbook.xml', '[Content_Types].xml', 'xl/_rels/workbook.xml.rels',
      'xl/calcChain.xml',
    ]);
    const diffParts = [], missingParts = [];
    for (const p of Object.keys(zTpl.files)) {
      if (zTpl.files[p].dir || MODIFIED.has(p)) continue;
      if (!zOut.file(p)) { missingParts.push(p); continue; }
      const a = await zOut.file(p).async('uint8array');
      const b = await zTpl.file(p).async('uint8array');
      if (a.length !== b.length || !a.every((v, i) => v === b[i])) diffParts.push(p);
    }
    check('範本部件無遺失', missingParts.length === 0, missingParts.join(','));
    check('未修改部件與範本位元組一致', diffParts.length === 0, diffParts.join(','));
    // workbook.xml 僅允許 definedNames 以外零差異（即應與範本完全相同）
    eq('workbook.xml 與範本一致', wbOutXml, wbTplXml);

    // 5. 修改過的工作表 XML 仍為可解析的合法結構（SheetJS 能完整重讀）
    const reread = XLSXLib.read(res.xlsxBuffer, { type: 'array' });
    eq('輸出可被完整重讀（工作表數）', reread.SheetNames.length, 3);
    const j = XLSXLib.utils.sheet_to_json(reread.Sheets['TCPI_綜合照護'], { header: 1 });
    check('重讀後資料列完整', j.length >= 140, String(j.length));

    // 6. inlineStr 皆正確轉義（不得出現裸露的 & < >）
    let escBad = '';
    for (const p of ['xl/worksheets/sheet1.xml', 'xl/worksheets/sheet2.xml', 'xl/worksheets/sheet3.xml']) {
      const f = zOut.file(p); if (!f) continue;
      const x = await f.async('string');
      const m = x.match(/&(?!amp;|lt;|gt;|quot;|apos;|#)/);
      if (m) escBad = p;
    }
    check('無未轉義的 XML 字元', escBad === '', escBad);
  }

  /* ================= 結構比對：摘要表 vs 參考檔 二(2) ================= */
  section('結構比對：摘要表 Word vs 參考檔 二(2)');
  const refW = fs.readFileSync(path.join(SRC, FILES.refW));
  const zo = await JSZip.loadAsync(docxBuf);
  const zr = await JSZip.loadAsync(refW);
  const xo = await zo.file('word/document.xml').async('string');
  const xr = await zr.file('word/document.xml').async('string');

  const getTables = x => x.match(/<w:tbl>[\s\S]*?<\/w:tbl>/g) || [];
  const to = getTables(xo), tr2 = getTables(xr);
  eq('表格數量', to.length, tr2.length);

  const rowsOf = t => t.match(/<w:tr(?:\s[^>]*)?>[\s\S]*?<\/w:tr>/g) || [];
  const cellsOf = row => (row.match(/<w:tc>/g) || []).length;
  const gridColsOf = t => (t.match(/<w:gridCol[^>]*>/g) || []).length;
  const textOf = frag => (frag.match(/<w:t[^>]*>([^<]*)<\/w:t>/g) || [])
    .map(m => m.replace(/<[^>]+>/g, '')).join('');

  for (let i = 0; i < Math.min(to.length, tr2.length); i++) {
    const tag = `[表${i + 1}] `;
    eq(tag + '欄格線數(gridCol)', gridColsOf(to[i]), gridColsOf(tr2[i]));
    const ro = rowsOf(to[i]), rr = rowsOf(tr2[i]);
    check(tag + '有資料列', ro.length >= 2, String(ro.length));
    eq(tag + '表頭文字一致', textOf(ro[0]), textOf(rr[0]));
    // 參考檔第2列為類別列（gridSpan 合併）——輸出類別列應同樣結構
    const spanOf = row => { const m = row.match(/w:gridSpan w:val="(\d+)"/); return m ? m[1] : null; };
    eq(tag + '類別列合併欄數一致', spanOf(ro[1]), spanOf(rr[1]));
    // 項目列儲存格數應與參考檔一致
    const itemRowO = ro.find(r => /<w:tc>/.test(r) && spanOf(r) === null);
    const itemRowR = rr.find(r => /<w:tc>/.test(r) && spanOf(r) === null);
    if (itemRowO && itemRowR) eq(tag + '項目列儲存格數一致', cellsOf(itemRowO), cellsOf(itemRowR));
    // 佔位符不得殘留
    check(tag + '無殘留佔位符', !/«[A-Z]+»/.test(to[i]), (to[i].match(/«[A-Z]+»/g) || []).join(','));
    // 項次連號
    const nums = ro.map(r => textOf(r)).map(t => (t.match(/^(\d+)/) || [])[1]).filter(Boolean).map(Number);
    check(tag + '項次連續編號', nums.every((n, j) => n === j + 1), nums.join(','));
  }
  // 標題（○→月份後應一致）
  const titleO = (textOf(xo.split('<w:tbl>')[0]) || '').trim();
  check('標題含正確年月', titleO.includes(ROCY + '年' + MON + '月份醫療品質指標監測摘要表'), titleO.slice(0, 60));
  check('文件無殘留佔位符', !/«[A-Z]+»/.test(xo));
  // 數值格式：表格內數值應為兩位小數
  const valcells = (to.join('').match(/<w:t[^>]*>\d+\.\d<\/w:t>/g) || []);
  check('數值皆為兩位小數', valcells.length === 0, valcells.slice(0, 5).join(','));

  /* ================= 結果 ================= */
  console.log('\n════════════════════════════════════');
  console.log(`測試結果：${passed} 通過 / ${failed} 失敗`);
  if (failed) {
    console.log('\n失敗清單：');
    for (const f of failures) console.log('  ✗ ' + f.name + (f.detail ? '\n      ' + f.detail : ''));
    process.exit(1);
  } else {
    console.log('全部通過 ✓');
  }
}

main().catch(e => { console.error('測試執行錯誤：', e); process.exit(2); });
