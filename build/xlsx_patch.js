/* =========================================================
 * xlsx_patch.js — 以 JSZip 對 xlsx 範本做外科手術式修補
 *
 * 為何不用 ExcelJS 寫檔：ExcelJS 讀寫整個活頁簿時會破壞
 * 範本的部分結構，導致 Excel 拒絕開啟，實測問題包括：
 *   1. 三個工作表層級的隱藏 _xlnm._FilterDatabase 內建名稱
 *      被合併成單一全域名稱（不合 OOXML 規範）
 *   2. pageSetup 寫出 horizontalDpi="4294967295"（-1 溢位）
 *   3. printerSettings 關聯遺失、部件重新編號
 * 本模組只修改：目標儲存格的值、儲存格樣式索引（填色）、
 * styles.xml 追加的樣式，以及移除 calcChain（公式改值後
 * calcChain 會成為孤兒引用，Excel 會要求修復）。
 * 其餘部件與範本位元組完全一致。
 * ========================================================= */
(function (root, factory) {
  if (typeof module === 'object' && module.exports) module.exports = factory();
  else root.XlsxPatch = factory();
}(typeof self !== 'undefined' ? self : this, function () {
  'use strict';

  /* ---------- XML 工具 ---------- */
  function esc(s) {
    return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;')
      .replace(/>/g, '&gt;').replace(/"/g, '&quot;').replace(/'/g, '&apos;');
  }
  function unesc(s) {
    return String(s)
      .replace(/&#x([0-9a-fA-F]+);/g, (_, h) => String.fromCodePoint(parseInt(h, 16)))
      .replace(/&#(\d+);/g, (_, d) => String.fromCodePoint(Number(d)))
      .replace(/&lt;/g, '<').replace(/&gt;/g, '>')
      .replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, '&');
  }
  function colLetter(n) { // 1 -> A
    let s = '';
    while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); }
    return s;
  }
  function colNumber(letters) {
    let n = 0;
    for (const ch of letters) n = n * 26 + (ch.charCodeAt(0) - 64);
    return n;
  }

  /* ---------- sharedStrings ---------- */
  function parseSharedStrings(xml) {
    if (!xml) return [];
    const out = [];
    const siRe = /<si>([\s\S]*?)<\/si>|<si\/>/g;
    let m;
    while ((m = siRe.exec(xml)) !== null) {
      const body = m[1] || '';
      const ts = body.match(/<t[^>]*>([\s\S]*?)<\/t>/g) || [];
      out.push(ts.map(t => unesc(t.replace(/^<t[^>]*>/, '').replace(/<\/t>$/, ''))).join(''));
    }
    return out;
  }

  /* ---------- styles.xml 修補器 ---------- */
  function StylePatch(xml) {
    const fillsM = xml.match(/<fills count="(\d+)">([\s\S]*?)<\/fills>/);
    const xfsM = xml.match(/<cellXfs count="(\d+)">([\s\S]*?)<\/cellXfs>/);
    if (!fillsM || !xfsM) throw new Error('styles.xml 結構異常');
    this.xml = xml;
    this.fills = fillsM[2].match(/<fill\/>|<fill>[\s\S]*?<\/fill>/g) || [];
    this.xfs = xfsM[2].match(/<xf\b[^>]*\/>|<xf\b[^>]*>[\s\S]*?<\/xf>/g) || [];
    this.origFills = this.fills.length;
    this.origXfs = this.xfs.length;
    this.cache = {};
  }
  StylePatch.prototype.fillIdOf = function (xfIdx) {
    const xf = this.xfs[xfIdx];
    if (!xf) return 0;
    const m = xf.match(/fillId="(\d+)"/);
    return m ? Number(m[1]) : 0;
  };
  StylePatch.prototype.isNoFill = function (xfIdx) {
    const fid = this.fillIdOf(xfIdx);
    const f = this.fills[fid] || '';
    return f.indexOf('patternType="none"') >= 0 || f === '<fill/>' || f.indexOf('patternFill') < 0;
  };
  StylePatch.prototype.ensureFill = function (argb) {
    for (let i = 0; i < this.fills.length; i++) {
      if (this.fills[i].indexOf('patternType="solid"') >= 0 && this.fills[i].indexOf('rgb="' + argb + '"') >= 0) return i;
    }
    this.fills.push('<fill><patternFill patternType="solid"><fgColor rgb="' + argb + '"/><bgColor indexed="64"/></patternFill></fill>');
    return this.fills.length - 1;
  };
  StylePatch.prototype.noneFillId = function () {
    for (let i = 0; i < this.fills.length; i++) {
      if (this.fills[i].indexOf('patternType="none"') >= 0) return i;
    }
    this.fills.push('<fill><patternFill patternType="none"/></fill>');
    return this.fills.length - 1;
  };
  // 取得「orig 樣式 + 指定填色」的樣式索引；key: 'none' 或 'FFxxxxxx'
  StylePatch.prototype.variant = function (origIdx, key) {
    if (key === 'none' && this.isNoFill(origIdx)) return origIdx;
    const ck = origIdx + '|' + key;
    if (this.cache[ck] !== undefined) return this.cache[ck];
    const targetFid = key === 'none' ? this.noneFillId() : this.ensureFill(key);
    let xf = this.xfs[origIdx] || '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>';
    // 只改 opening tag 的屬性
    if (/fillId="\d+"/.test(xf)) xf = xf.replace(/fillId="\d+"/, 'fillId="' + targetFid + '"');
    else xf = xf.replace(/<xf\b/, '<xf fillId="' + targetFid + '"');
    if (/applyFill="\d+"/.test(xf)) xf = xf.replace(/applyFill="\d+"/, 'applyFill="1"');
    else xf = xf.replace(/(<xf\b[^>]*?)(\/?>)/, '$1 applyFill="1"$2');
    this.xfs.push(xf);
    const idx = this.xfs.length - 1;
    this.cache[ck] = idx;
    return idx;
  };
  StylePatch.prototype.serialize = function () {
    let xml = this.xml;
    xml = xml.replace(/<fills count="\d+">[\s\S]*?<\/fills>/,
      '<fills count="' + this.fills.length + '">' + this.fills.join('') + '</fills>');
    xml = xml.replace(/<cellXfs count="\d+">[\s\S]*?<\/cellXfs>/,
      '<cellXfs count="' + this.xfs.length + '">' + this.xfs.join('') + '</cellXfs>');
    return xml;
  };

  /* ---------- 工作表修補器 ---------- */
  function SheetPatch(xml, sst) {
    this.xml = xml;
    this.sst = sst;
    this.rows = new Map();   // rowNum -> {orig, open, content, selfClosing, cells: Map(col -> cell), order:[col...], dirty}
    const rowRe = /<row\b[^>]*\/>|<row\b[^>]*>[\s\S]*?<\/row>/g;
    let m;
    while ((m = rowRe.exec(xml)) !== null) {
      const raw = m[0];
      const openM = raw.match(/^<row\b[^>]*?(\/?)>/);
      const open = openM[0];
      const selfClosing = openM[1] === '/';
      const rM = open.match(/ r="(\d+)"/);
      if (!rM) continue;
      const rowNum = Number(rM[1]);
      const content = selfClosing ? '' : raw.slice(open.length, raw.length - '</row>'.length);
      const cells = new Map(); const order = [];
      const cellRe = /<c\b[^>]*\/>|<c\b[^>]*>[\s\S]*?<\/c>/g;
      let cm;
      while ((cm = cellRe.exec(content)) !== null) {
        const cxml = cm[0];
        const refM = cxml.match(/ r="([A-Z]+)(\d+)"/);
        if (!refM) continue;
        const col = colNumber(refM[1]);
        const sM = cxml.match(/ s="(\d+)"/);
        const tM = cxml.match(/ t="(\w+)"/);
        cells.set(col, { col, xml: cxml, s: sM ? Number(sM[1]) : null, t: tM ? tM[1] : null });
        order.push(col);
      }
      this.rows.set(rowNum, { orig: raw, open: open, selfClosing, cells, order, dirty: false });
    }
  }
  SheetPatch.prototype.maxRow = function () {
    let mx = 0; for (const k of this.rows.keys()) if (k > mx) mx = k; return mx;
  };
  SheetPatch.prototype.readText = function (rowNum, col) {
    const row = this.rows.get(rowNum);
    if (!row) return '';
    const c = row.cells.get(col);
    if (!c) return '';
    if (c.t === 's') {
      const vM = c.xml.match(/<v>([\s\S]*?)<\/v>/);
      return vM ? (this.sst[Number(vM[1])] || '') : '';
    }
    if (c.t === 'inlineStr') {
      const ts = c.xml.match(/<t[^>]*>([\s\S]*?)<\/t>/g) || [];
      return ts.map(t => unesc(t.replace(/^<t[^>]*>/, '').replace(/<\/t>$/, ''))).join('');
    }
    if (c.t === 'str') {
      const vM = c.xml.match(/<v>([\s\S]*?)<\/v>/);
      return vM ? unesc(vM[1]) : '';
    }
    const vM = c.xml.match(/<v>([\s\S]*?)<\/v>/);
    return vM ? vM[1] : '';
  };
  SheetPatch.prototype.readVal = function (rowNum, col) { // 數值 cell → number；其他 → 文字
    const row = this.rows.get(rowNum);
    const c = row && row.cells.get(col);
    if (!c) return null;
    if (c.t === null) {
      const vM = c.xml.match(/<v>([\s\S]*?)<\/v>/);
      if (!vM) return null;
      const n = Number(vM[1]);
      return isNaN(n) ? vM[1] : n;
    }
    const t = this.readText(rowNum, col);
    return t === '' ? null : t;
  };
  SheetPatch.prototype._setCellXml = function (rowNum, col, buildFn) {
    const row = this.rows.get(rowNum);
    if (!row) return false;
    let c = row.cells.get(col);
    if (!c) { // 範本中缺格：以同列相鄰格樣式補建
      let s = null;
      for (const cc of row.cells.values()) { if (cc.s !== null) { s = cc.s; break; } }
      c = { col, xml: '', s: s, t: null };
      row.cells.set(col, c);
      row.order.push(col); row.order.sort((a, b) => a - b);
    }
    c.xml = buildFn('r="' + colLetter(col) + rowNum + '"' + (c.s !== null ? ' s="' + c.s + '"' : ''));
    row.dirty = true;
    return true;
  };
  SheetPatch.prototype.setValue = function (rowNum, col, val) {
    if (val === null || val === undefined || val === '') {
      return this._setCellXml(rowNum, col, attrs => '<c ' + attrs + '/>');
    }
    if (typeof val === 'number' && isFinite(val)) {
      const s = String(val);
      return this._setCellXml(rowNum, col, attrs => '<c ' + attrs + '><v>' + s + '</v></c>');
    }
    const text = esc(String(val));
    return this._setCellXml(rowNum, col, attrs =>
      '<c ' + attrs + ' t="inlineStr"><is><t xml:space="preserve">' + text + '</t></is></c>');
  };
  SheetPatch.prototype.setRowFill = function (rowNum, cols, fillKey, styles) {
    const row = this.rows.get(rowNum);
    if (!row) return;
    for (let col = 1; col <= cols; col++) {
      const c = row.cells.get(col);
      if (!c) continue;
      const orig = c.s === null ? 0 : c.s;
      const ns = styles.variant(orig, fillKey);
      if (ns === orig) continue;
      if (/ s="\d+"/.test(c.xml)) c.xml = c.xml.replace(/ s="\d+"/, ' s="' + ns + '"');
      else c.xml = c.xml.replace(/^<c\b/, '<c s="' + ns + '"');
      c.s = ns;
      row.dirty = true;
    }
  };
  SheetPatch.prototype.serialize = function () {
    let xml = this.xml;
    for (const row of this.rows.values()) {
      if (!row.dirty) continue;
      const inner = row.order.map(col => row.cells.get(col).xml).join('');
      const open = row.selfClosing ? row.open.replace(/\/>$/, '>') : row.open;
      const rebuilt = open + inner + '</row>';
      xml = xml.replace(row.orig, rebuilt);
    }
    return xml;
  };

  /* ---------- 活頁簿層級 ---------- */
  async function openWorkbook(JSZipRef, buffer) {
    const zip = await JSZipRef.loadAsync(buffer);
    const wbXml = await zip.file('xl/workbook.xml').async('string');
    const relsXml = await zip.file('xl/_rels/workbook.xml.rels').async('string');
    const rels = {};
    const relRe = /<Relationship\b[^>]*\/>/g;
    let m;
    while ((m = relRe.exec(relsXml)) !== null) {
      const id = (m[0].match(/Id="([^"]+)"/) || [])[1];
      const tg = (m[0].match(/Target="([^"]+)"/) || [])[1];
      if (id && tg) rels[id] = tg.replace(/^\//, '').replace(/^(?!xl\/)/, 'xl/');
    }
    const sheets = {};
    const shRe = /<sheet\b[^>]*\/>/g;
    while ((m = shRe.exec(wbXml)) !== null) {
      const name = (m[0].match(/name="([^"]+)"/) || [])[1];
      const rid = (m[0].match(/r:id="([^"]+)"/) || [])[1];
      if (name && rid && rels[rid]) sheets[unesc(name)] = rels[rid];
    }
    const sstFile = zip.file('xl/sharedStrings.xml');
    const sst = parseSharedStrings(sstFile ? await sstFile.async('string') : '');
    return { zip, sheets, sst };
  }

  // 公式已改為值，移除 calcChain 及其所有引用，避免 Excel 要求修復
  async function removeCalcChain(zip) {
    if (!zip.file('xl/calcChain.xml')) return;
    zip.remove('xl/calcChain.xml');
    const ctPath = '[Content_Types].xml';
    let ct = await zip.file(ctPath).async('string');
    ct = ct.replace(/<Override[^>]*PartName="\/xl\/calcChain\.xml"[^>]*\/>/, '');
    zip.file(ctPath, ct);
    const relsPath = 'xl/_rels/workbook.xml.rels';
    let rels = await zip.file(relsPath).async('string');
    rels = rels.replace(/<Relationship\b[^>]*Target="calcChain\.xml"[^>]*\/>/, '');
    zip.file(relsPath, rels);
  }

  return { esc, unesc, colLetter, colNumber, parseSharedStrings, StylePatch, SheetPatch, openWorkbook, removeCalcChain };
}));
