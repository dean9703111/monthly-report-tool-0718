/* =========================================================
 * 醫療品質指標月報產生器 — 核心邏輯
 * 在瀏覽器與 Node 皆可執行（UMD 風格）
 * 依賴：SheetJS(XLSX)、ExcelJS、JSZip 由外部注入
 * ========================================================= */
(function (root, factory) {
  if (typeof module === 'object' && module.exports) module.exports = factory();
  else root.AppCore = factory();
}(typeof self !== 'undefined' ? self : this, function () {
  'use strict';

  /* ---------- 共用工具 ---------- */
  const FW = '（）＋－％／＜＞', HW = '()+-%/<>';
  function norm(s) {
    if (s === null || s === undefined) return '';
    s = String(s).replace(/[\s　]+/g, '');
    let out = '';
    for (const ch of s) {
      const i = FW.indexOf(ch);
      out += i >= 0 ? HW[i] : ch;
    }
    return out;
  }
  function isNum(v) { return typeof v === 'number' && isFinite(v); }
  function toNum(v) {
    if (isNum(v)) return v;
    if (typeof v === 'string') {
      const t = v.trim().replace(/,/g, '');
      if (t !== '' && !isNaN(Number(t))) return Number(t);
    }
    return null;
  }
  function round2(v) { return Math.round(v * 100) / 100; }
  function fmt2(v) {
    const n = toNum(v);
    if (n === null) return v === null || v === undefined ? '' : String(v);
    return (Math.round(n * 100) / 100).toFixed(2);
  }
  function xmlEscape(s) {
    return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;')
      .replace(/>/g, '&gt;').replace(/"/g, '&quot;').replace(/'/g, '&apos;');
  }

  /* ---------- 來源檔解析（SheetJS workbook 物件） ---------- */

  // 一(1)/(2) 個別群組報表：code -> {name, numer, denom, value}
  function parseGroupReport(wb) {
    const ws = wb.Sheets[wb.SheetNames[0]];
    const rows = XLSXRef.utils.sheet_to_json(ws, { header: 1, defval: null });
    const map = {};
    for (let i = 1; i < rows.length; i++) {
      const r = rows[i];
      const code = r && r[0] !== null ? String(r[0]).trim() : '';
      if (!code || code.startsWith('<') || code === '指標代碼') continue;
      map[code] = { name: r[1], numer: r[5], denom: r[6], value: r[7] };
    }
    return map;
  }

  // 一(3) 月指標：取名稱含「指標」的工作表  code -> {name, numer, denom, value}
  function parseQipSource(wb) {
    let name = wb.SheetNames.find(n => n.includes('指標') && !n.includes('要素'));
    if (!name) name = wb.SheetNames[wb.SheetNames.length - 1];
    const ws = wb.Sheets[name];
    const rows = XLSXRef.utils.sheet_to_json(ws, { header: 1, defval: null });
    const map = {};
    for (let i = 2; i < rows.length; i++) {
      const r = rows[i];
      const code = r && r[0] !== null ? String(r[0]).trim() : '';
      if (!code || code.startsWith('<')) continue;
      map[code] = { name: r[1], numer: r[3], denom: r[4], value: r[5] };
    }
    return map;
  }

  // 一(4)/(5) 管制圖：[{base, sheet, months:{yyyymm:{v,ucl,p2,m2,lcl}}}]
  function parseCharts(wb) {
    const out = [];
    for (const sn of wb.SheetNames) {
      if (sn === '總表') continue;
      const base = norm(sn.replace(/_\d*$/, ''));
      if (!base || base.startsWith('無效工作表')) continue;
      const ws = wb.Sheets[sn];
      const rows = XLSXRef.utils.sheet_to_json(ws, { header: 1, defval: null });
      let hdr = -1;
      for (let i = 0; i < rows.length; i++) {
        if (rows[i] && String(rows[i][0]).trim() === 'Date') { hdr = i; break; }
      }
      if (hdr < 0) continue;
      const months = {};
      for (let i = hdr + 1; i < rows.length; i++) {
        const r = rows[i];
        const d = r ? toNum(r[0]) : null;
        if (d === null || d < 190001 || d > 300012) break;
        months[d] = { v: toNum(r[3]), denom: toNum(r[2]), ucl: toNum(r[4]), p2: toNum(r[5]), m2: toNum(r[9]), lcl: toNum(r[10]) };
      }
      if (Object.keys(months).length) out.push({ base, sheet: sn, months });
    }
    return out;
  }

  // 指標名稱 → 管制圖（最長前綴匹配）
  function findChart(charts, indicatorName) {
    const n = norm(indicatorName);
    if (!n) return null;
    let best = null;
    for (const c of charts) {
      if (n === c.base || n.startsWith(c.base)) {
        if (!best || c.base.length > best.base.length) best = c;
      }
    }
    return best;
  }

  // SPC 判定
  function judgeSPC(chart, yyyymm) {
    const m = chart.months[yyyymm];
    if (!m || m.v === null) return null;
    // 當月分母為 0（無個案）或管制限退化（UCL≦LCL）時，該月無有效觀測，不判定
    if (m.denom !== null && m.denom === 0) return null;
    if (m.ucl !== null && m.lcl !== null && m.ucl <= m.lcl) return null;
    if (m.ucl !== null && m.v > m.ucl) return '>3σ';
    if (m.lcl !== null && m.v < m.lcl) return '>3σ';
    if (m.p2 !== null && m.v > m.p2) return '>2σ';
    if (m.m2 !== null && m.v < m.m2) return '>2σ';
    return '穩定';
  }

  /* ---------- 燈號公式（依 超過閾值判斷公式.txt） ---------- */
  function tcpiLight(pn, value, th, tgt) {
    if (pn === '參考指標') return '';
    const v = toNum(value), t = toNum(th), g = toNum(tgt);
    if (v === null) return '';
    if (pn === '負向') {
      if (t !== null && v > t) return '紅燈(超過閾值)';
      if (g !== null && v > g) return '黃燈(超過目標值)';
      return '';
    }
    if (pn === '正向') {
      if (t !== null && v < t) return '紅燈(低於閾值)';
      if (g !== null && v < g) return '黃燈(低於目標值)';
      return '';
    }
    return '';
  }
  function qipLight(pn, value, th) {
    if (pn === '參考指標') return '';
    const v = toNum(value), t = toNum(th);
    if (v === null) return '';
    if (pn === '負向') return (t !== null && v > t) ? '超過閾值' : '';
    if (pn === '正向') return (t !== null && v < t) ? '低於閾值' : '';
    return '';
  }

  /* ---------- 月報 Excel 產生 ---------- */
  function replaceYM(text, rocY, mon) {
    if (typeof text !== 'string') return text;
    return text.replace(/(\d{2,3})\s*年\s*[○\d]{1,2}\s*月/g, rocY + '年' + mon + '月');
  }

  /**
   * 產生月報（外科手術式修補範本，不經 ExcelJS 重寫，確保 Excel 可開啟）
   * @returns {xlsxBuffer, items, warnings}
   */
  async function generateMonthly(opts) {
    const { templateBuffer, rocY, mon, srcComp, srcPsy, srcQip, charts } = opts;
    const yyyymm = (Number(rocY) + 1911) * 100 + Number(mon);
    const warnings = [];
    const items = [];

    const JSZipRef = (typeof JSZip !== 'undefined') ? JSZip : require('jszip');
    const XP = (typeof XlsxPatch !== 'undefined') ? XlsxPatch : require('./xlsx_patch.js');

    const { zip, sheets, sst } = await XP.openWorkbook(JSZipRef, templateBuffer);
    const stylesPath = 'xl/styles.xml';
    const styles = new XP.StylePatch(await zip.file(stylesPath).async('string'));

    const RED = 'FFFF6161', YEL = 'FFFFF261';

    /* --- TCPI 兩張表 --- */
    const tcpiSheets = [
      { name: 'TCPI_綜合照護', src: srcComp, srcLabel: '一(1)個別群組報表(綜合)' },
      { name: 'TCPI_急性精神', src: srcPsy, srcLabel: '一(2)個別群組報表(精神)' },
    ];
    for (const cfg of tcpiSheets) {
      const path = sheets[cfg.name];
      if (!path || !zip.file(path)) { warnings.push('範本缺少工作表：' + cfg.name); continue; }
      const sp = new XP.SheetPatch(await zip.file(path).async('string'), sst);

      // 標題與表頭年月（A1、H3）
      for (const [r, c] of [[1, 1], [3, 8]]) {
        const t = sp.readText(r, c);
        if (t && /\d{2,3}\s*年/.test(t)) sp.setValue(r, c, replaceYM(t, rocY, mon));
      }

      let curCat = '';
      const mx = sp.maxRow();
      for (let r = 5; r <= mx; r++) {
        const codeS = String(sp.readText(r, 2) || '').trim();
        if (!codeS || codeS.startsWith('<') || codeS.startsWith('本表')) continue;
        const catT = String(sp.readText(r, 1) || '').trim();
        if (catT) curCat = catT.replace(/\n/g, '');
        const name = String(sp.readText(r, 3) || '');
        const repUnit = String(sp.readText(r, 4) || '');
        const respUnit = String(sp.readText(r, 5) || '');
        const pn = String(sp.readText(r, 6) || '').trim();
        const unit = String(sp.readText(r, 7) || '');
        const th = sp.readVal(r, 12);
        const tgt = sp.readVal(r, 13);

        const src = cfg.src ? cfg.src[codeS] : undefined;
        let numer = null, denom = null, value = null;
        if (!cfg.src) {
          warnings.push(cfg.name + '：未提供來源檔 ' + cfg.srcLabel + '，' + codeS + ' 留空');
        } else if (!src) {
          warnings.push(cfg.name + '：' + codeS + ' ' + name + ' 在 ' + cfg.srcLabel + ' 找不到，數值留空，請人工確認');
        } else {
          numer = src.numer; denom = src.denom; value = src.value;
        }
        sp.setValue(r, 8, toNum(numer) !== null ? toNum(numer) : (numer || null));
        sp.setValue(r, 9, toNum(denom) !== null ? toNum(denom) : (denom || null));
        sp.setValue(r, 10, toNum(value) !== null ? round2(toNum(value)) : (value || null));

        // SPC
        let spc;
        if (pn === '參考指標') {
          spc = '參考指標';
        } else if (!charts || !charts.length) {
          spc = '---';
        } else {
          const lookupName = (src && src.name) ? src.name : name;
          const chart = findChart(charts, lookupName);
          if (!chart) {
            spc = '---';
            warnings.push(cfg.name + '：' + codeS + ' ' + name + ' 找不到對應管制圖，SPC欄填「---」');
          } else {
            const j = judgeSPC(chart, yyyymm);
            if (j === null) {
              spc = '---';
              warnings.push(cfg.name + '：' + codeS + ' 管制圖「' + chart.sheet + '」無 ' + yyyymm + ' 當月有效資料（查無該月、或當月分母為0），SPC欄填「---」');
            } else spc = j;
          }
        }
        sp.setValue(r, 11, spc);

        // 燈號與填色
        const light = tcpiLight(pn, value, th, tgt);
        sp.setValue(r, 14, light);
        const fillKey = light.startsWith('紅燈') ? RED : light.startsWith('黃燈') ? YEL : 'none';
        sp.setRowFill(r, 14, fillKey, styles);

        items.push({
          system: 'TCPI', sheet: cfg.name, code: codeS, cat: curCat,
          name: name, repUnit: repUnit, respUnit: respUnit, pn: pn, unit: unit,
          numer: numer, denom: denom, value: value, th: th, tgt: tgt,
          spc: spc, light: light,
        });
      }
      zip.file(path, sp.serialize());
    }

    /* --- QIP --- */
    const qPath = sheets['QIP'];
    if (qPath && zip.file(qPath)) {
      const sp = new XP.SheetPatch(await zip.file(qPath).async('string'), sst);
      for (const [r, c] of [[1, 1], [2, 6]]) {
        const t = sp.readText(r, c);
        if (t && /\d{2,3}\s*年/.test(t)) sp.setValue(r, c, replaceYM(t, rocY, mon));
      }
      let curCat = '';
      const mx = sp.maxRow();
      for (let r = 4; r <= mx; r++) {
        const codeS = String(sp.readText(r, 2) || '').trim();
        if (!codeS || codeS.startsWith('<') || codeS.startsWith('本表')) continue;
        const catT = String(sp.readText(r, 1) || '').trim();
        if (catT) curCat = catT.replace(/\n/g, '');
        const name = String(sp.readText(r, 3) || '');
        const unit = String(sp.readText(r, 4) || '');
        const pn = String(sp.readText(r, 5) || '').trim();
        const th = sp.readVal(r, 9);

        const src = srcQip ? srcQip[codeS] : undefined;
        let numer = null, denom = null, value = null;
        if (!srcQip) {
          warnings.push('QIP：未提供來源檔 一(3)月指標，' + codeS + ' 留空');
        } else if (!src) {
          warnings.push('QIP：' + codeS + ' ' + name + ' 在 一(3)月指標 找不到，數值留空，請人工確認');
        } else {
          numer = src.numer; denom = src.denom; value = src.value;
          if (src.denom !== null && src.denom !== undefined && toNum(src.denom) === null) {
            numer = '---'; denom = '---';
          }
        }
        sp.setValue(r, 6, toNum(numer) !== null ? toNum(numer) : (numer || null));
        sp.setValue(r, 7, toNum(denom) !== null ? toNum(denom) : (denom || null));
        sp.setValue(r, 8, toNum(value) !== null ? round2(toNum(value)) : (value || null));

        const light = qipLight(pn, value, th);
        sp.setValue(r, 10, light);
        sp.setRowFill(r, 10, light !== '' ? RED : 'none', styles);

        items.push({
          system: 'QIP', sheet: 'QIP', code: codeS, cat: curCat,
          name: name, repUnit: null, respUnit: null, pn: pn, unit: unit,
          numer: numer, denom: denom, value: value, th: th, tgt: null,
          spc: null, light: light,
        });
      }
      zip.file(qPath, sp.serialize());
    } else warnings.push('範本缺少工作表：QIP');

    zip.file(stylesPath, styles.serialize());
    await XP.removeCalcChain(zip);

    const xlsxBuffer = await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
    return { xlsxBuffer, items, warnings };
  }

  /* ---------- 摘要表項目挑選 ---------- */
  function pickSummary(items) {
    const reds = [], yellows = [], dedups = [];
    const tcpiRed = items.filter(i => i.system === 'TCPI' && i.light.startsWith('紅燈'));
    // TCPI 紅燈
    for (const i of tcpiRed) {
      reds.push({
        cat: i.cat, name: i.name,
        resp: (i.respUnit ? String(i.respUnit) : '') + (i.repUnit ? '\n(' + String(i.repUnit) + ')' : ''),
        pn: i.pn, unit: i.unit, numer: i.numer, denom: i.denom, value: i.value,
        th: i.th,
        note: (i.spc === '>2σ' || i.spc === '>3σ') ? i.spc : '',
      });
    }
    // QIP 紅（超過/低於閾值），與 TCPI 紅燈去重
    for (const i of items) {
      if (i.system !== 'QIP' || i.light === '') continue;
      const dup = tcpiRed.some(t => {
        const a = norm(t.name), b = norm(i.name);
        const sameNums = String(t.numer) === String(i.numer) && String(t.denom) === String(i.denom);
        const numericPair = toNum(i.denom) !== null && toNum(i.denom) > 0 &&
          toNum(t.value) !== null && toNum(i.value) !== null &&
          Math.abs(toNum(t.value) - toNum(i.value)) < 0.005;
        return sameNums && ((a.startsWith(b) || b.startsWith(a)) || numericPair);
      });
      if (dup) { dedups.push(String(i.name)); continue; }
      reds.push({
        cat: i.cat, name: i.name, resp: '', pn: i.pn, unit: i.unit,
        numer: i.numer, denom: i.denom, value: i.value, th: i.th, note: '',
      });
    }
    // 黃燈：TCPI 黃燈，或 SPC 超過 2σ/3σ 而未達紅燈者
    for (const i of items) {
      if (i.system !== 'TCPI' || i.light.startsWith('紅燈')) continue;
      const sig = (i.spc === '>2σ' || i.spc === '>3σ') ? i.spc : '';
      const yl = i.light.startsWith('黃燈');
      if (!yl && !sig) continue;
      const noteParts = [];
      if (yl) noteParts.push(i.light.includes('低於') ? '低於目標值' : '超過目標值');
      if (sig) noteParts.push(sig);
      yellows.push({
        cat: i.cat, name: i.name,
        resp: (i.respUnit ? String(i.respUnit) : '') + (i.repUnit ? '\n(' + String(i.repUnit) + ')' : ''),
        pn: i.pn, unit: i.unit, numer: i.numer, denom: i.denom, value: i.value,
        th: i.tgt,
        note: noteParts.join('\n'),
      });
    }
    return { reds, yellows, dedups };
  }

  /* ---------- 摘要表 Word 產生 ---------- */
  function fillPlaceholder(rowXml, map) {
    let out = rowXml;
    for (const [k, v] of Object.entries(map)) {
      const txt = v === null || v === undefined ? '' : String(v);
      const esc = txt.split('\n').map(xmlEscape).join('</w:t><w:br/><w:t xml:space="preserve">');
      out = out.replace(k, esc);
    }
    return out;
  }

  function buildTableRows(tblXml, groups) {
    // 找出 «CAT» 列與 «NUM» 列
    const trRe = /<w:tr(?:\s[^>]*)?>[\s\S]*?<\/w:tr>/g;
    let catRow = null, itemRow = null, m;
    while ((m = trRe.exec(tblXml)) !== null) {
      if (m[0].includes('«CAT»')) catRow = m[0];
      if (m[0].includes('«NUM»')) itemRow = m[0];
    }
    if (!catRow || !itemRow) throw new Error('範本表格缺少佔位列');
    let rowsXml = '';
    let num = 0;
    for (const g of groups) {
      rowsXml += fillPlaceholder(catRow, { '«CAT»': g.cat });
      for (const it of g.items) {
        num += 1;
        rowsXml += fillPlaceholder(itemRow, {
          '«NUM»': num, '«NAME»': it.name, '«RESP»': it.resp, '«PN»': it.pn,
          '«UNIT»': it.unit, '«NUMER»': it.numer === null || it.numer === undefined ? '' : String(it.numer),
          '«DENOM»': it.denom === null || it.denom === undefined ? '' : String(it.denom),
          '«VAL»': fmt2(it.value), '«TH»': fmt2(it.th), '«NOTE»': it.note,
        });
      }
    }
    if (!groups.length) {
      rowsXml = fillPlaceholder(catRow, { '«CAT»': '本月無此類指標' });
    }
    return tblXml.replace(catRow, 'PLACEHOLDER').replace(itemRow, '')
      .replace('PLACEHOLDER', rowsXml);
  }

  function groupByCat(list) {
    const order = [], map = {};
    for (const it of list) {
      const cat = it.cat || '未分類';
      if (!(cat in map)) { map[cat] = []; order.push(cat); }
      map[cat].push(it);
    }
    return order.map(c => ({ cat: c, items: map[c] }));
  }

  async function generateSummary(opts) {
    const { templateBuffer, rocY, mon, reds, yellows } = opts;
    const JSZipRef = (typeof JSZip !== 'undefined') ? JSZip : require('jszip');
    const zip = await JSZipRef.loadAsync(templateBuffer);
    let xml = await zip.file('word/document.xml').async('string');
    xml = xml.replace('«ROCY»', xmlEscape(String(rocY))).replace('«MON»', xmlEscape(String(mon)));

    const tblRe = /<w:tbl>[\s\S]*?<\/w:tbl>/g;
    const tables = xml.match(tblRe);
    if (!tables || tables.length < 2) throw new Error('範本表格數量異常');
    const newT0 = buildTableRows(tables[0], groupByCat(reds));
    const newT1 = buildTableRows(tables[1], groupByCat(yellows));
    xml = xml.replace(tables[0], newT0).replace(tables[1], newT1);

    zip.file('word/document.xml', xml);
    return zip.generateAsync ? await zip.generateAsync({ type: typeof window !== 'undefined' ? 'blob' : 'nodebuffer', compression: 'DEFLATE' }) : null;
  }

  /* SheetJS reference (injected) */
  let XLSXRef = (typeof XLSX !== 'undefined') ? XLSX : (typeof require === 'function' ? tryRequire('xlsx') : null);
  function tryRequire(m) { try { return require(m); } catch (e) { return null; } }
  function setXLSX(x) { XLSXRef = x; }

  return {
    norm, toNum, fmt2, parseGroupReport, parseQipSource, parseCharts,
    findChart, judgeSPC, tcpiLight, qipLight,
    generateMonthly, pickSummary, generateSummary, setXLSX,
  };
}));
