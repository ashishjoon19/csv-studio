'use strict';
/* Zero-dependency .xlsx writer (OpenXML, stored zip). Runs in browser and Node. */
(function (root) {
  const X = {};
  const MAX_ROWS = 1048576, MAX_COLS = 16384;

  // ---------- CRC32 + ZIP (store) ----------
  let CRC_TABLE = null;
  function crc32(u8) {
    if (!CRC_TABLE) {
      CRC_TABLE = new Uint32Array(256);
      for (let n = 0; n < 256; n++) {
        let c = n;
        for (let k = 0; k < 8; k++) c = c & 1 ? 0xEDB88320 ^ (c >>> 1) : c >>> 1;
        CRC_TABLE[n] = c >>> 0;
      }
    }
    let crc = 0xFFFFFFFF;
    for (let i = 0; i < u8.length; i++) crc = CRC_TABLE[(crc ^ u8[i]) & 0xFF] ^ (crc >>> 8);
    return (crc ^ 0xFFFFFFFF) >>> 0;
  }
  const enc = new TextEncoder();

  function buildZip(entries) {
    const parts = [];
    const central = [];
    let offset = 0;
    const now = new Date();
    const dosTime = (now.getHours() << 11) | (now.getMinutes() << 5) | (now.getSeconds() >> 1);
    const dosDate = ((now.getFullYear() - 1980) << 9) | ((now.getMonth() + 1) << 5) | now.getDate();
    for (const e of entries) {
      const name = enc.encode(e.name);
      const data = typeof e.data === 'string' ? enc.encode(e.data) : e.data;
      const crc = crc32(data);
      const lh = new DataView(new ArrayBuffer(30));
      lh.setUint32(0, 0x04034b50, true); lh.setUint16(4, 20, true); lh.setUint16(6, 0x0800, true); lh.setUint16(8, 0, true);
      lh.setUint16(10, dosTime, true); lh.setUint16(12, dosDate, true); lh.setUint32(14, crc, true);
      lh.setUint32(18, data.length, true); lh.setUint32(22, data.length, true); lh.setUint16(26, name.length, true); lh.setUint16(28, 0, true);
      parts.push(new Uint8Array(lh.buffer), name, data);
      const ch = new DataView(new ArrayBuffer(46));
      ch.setUint32(0, 0x02014b50, true); ch.setUint16(4, 20, true); ch.setUint16(6, 20, true); ch.setUint16(8, 0x0800, true); ch.setUint16(10, 0, true);
      ch.setUint16(12, dosTime, true); ch.setUint16(14, dosDate, true); ch.setUint32(16, crc, true);
      ch.setUint32(20, data.length, true); ch.setUint32(24, data.length, true); ch.setUint16(28, name.length, true);
      ch.setUint16(30, 0, true); ch.setUint16(32, 0, true); ch.setUint16(34, 0, true); ch.setUint16(36, 0, true); ch.setUint32(38, 0, true); ch.setUint32(42, offset, true);
      central.push(new Uint8Array(ch.buffer), name);
      offset += 30 + name.length + data.length;
    }
    let centralSize = 0;
    for (const c of central) centralSize += c.length;
    const eocd = new DataView(new ArrayBuffer(22));
    eocd.setUint32(0, 0x06054b50, true); eocd.setUint16(4, 0, true); eocd.setUint16(6, 0, true);
    eocd.setUint16(8, entries.length, true); eocd.setUint16(10, entries.length, true);
    eocd.setUint32(12, centralSize, true); eocd.setUint32(16, offset, true); eocd.setUint16(20, 0, true);
    return parts.concat(central, [new Uint8Array(eocd.buffer)]);
  }

  // ---------- XML helpers ----------
  const BAD = /[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]/g;
  function esc(s) {
    return String(s).replace(BAD, '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  }
  function colName(i) {
    let s = ''; i++;
    while (i > 0) { const m = (i - 1) % 26; s = String.fromCharCode(65 + m) + s; i = Math.floor((i - 1) / 26); }
    return s;
  }
  function sheetName(raw, used) {
    let n = String(raw || 'Sheet').replace(/\.[^.]+$/, '').replace(/[\\/?*\[\]:]/g, '_').replace(/^'+|'+$/g, '').trim();
    if (!n) n = 'Sheet';
    n = n.slice(0, 31);
    let base = n, k = 2;
    while (used.has(n.toLowerCase())) { const suf = '_' + k++; n = base.slice(0, 31 - suf.length) + suf; }
    used.add(n.toLowerCase());
    return n;
  }
  // plain numbers only: no leading zeros, <= 15 digits, so Excel never truncates or flips anything
  const PLAIN_NUM = /^-?(?:0|[1-9]\d{0,14})(?:\.\d{1,15})?$/;
  function isSafeNumber(v) {
    if (!PLAIN_NUM.test(v)) return false;
    const digits = v.replace(/^-/, '').replace('.', '').replace(/^0+/, '');
    return digits.length <= 15;
  }

  function sheetXml(headers, rows, keepText) {
    const ncol = headers.length;
    if (ncol > MAX_COLS) throw new Error('Too many columns for Excel (' + ncol + ' > ' + MAX_COLS + ').');
    if (rows.length + 1 > MAX_ROWS) throw new Error('Too many rows for one Excel sheet (' + (rows.length + 1) + ' > ' + MAX_ROWS + '). Use a SQL LIMIT or filter first.');
    const widths = headers.map((h) => Math.min(60, Math.max(8, String(h).length + 3)));
    const sample = Math.min(rows.length, 1000);
    for (let r = 0; r < sample; r++) {
      const row = rows[r];
      for (let c = 0; c < ncol; c++) {
        const v = row[c];
        if (v === undefined) continue;
        const firstLine = v.indexOf('\n') >= 0 ? v.split('\n').reduce((a, b) => (b.length > a.length ? b : a), '') : v;
        const w = Math.min(60, firstLine.length + 2);
        if (w > widths[c]) widths[c] = w;
      }
    }
    // a column is written as real numbers only if EVERY non-blank value is a safe plain number
    // (so mixed columns such as 05255072 / 26096512 stay uniformly text)
    const numCol = new Array(ncol).fill(!keepText);
    if (!keepText) {
      for (let r = 0; r < rows.length; r++) {
        const row = rows[r];
        for (let c = 0; c < ncol; c++) {
          if (!numCol[c]) continue;
          const v = row[c];
          if (v !== undefined && v !== '' && !isSafeNumber(v)) numCol[c] = false;
        }
      }
    }
    const out = [];
    out.push('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">');
    out.push('<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>');
    out.push('<sheetFormatPr defaultRowHeight="15"/><cols>');
    for (let c = 0; c < ncol; c++) out.push('<col min="' + (c + 1) + '" max="' + (c + 1) + '" width="' + widths[c].toFixed(2) + '" customWidth="1"/>');
    out.push('</cols><sheetData>');
    let hdr = '<row r="1" ht="20" customHeight="1">';
    for (let c = 0; c < ncol; c++) hdr += '<c r="' + colName(c) + '1" s="1" t="inlineStr"><is><t xml:space="preserve">' + esc(headers[c]) + '</t></is></c>';
    out.push(hdr + '</row>');
    let chunk = [];
    for (let r = 0; r < rows.length; r++) {
      const row = rows[r];
      const rn = r + 2;
      let x = '<row r="' + rn + '">';
      for (let c = 0; c < ncol; c++) {
        const v = row[c] === undefined ? '' : row[c];
        if (v === '') continue;
        const ref = colName(c) + rn;
        if (numCol[c]) x += '<c r="' + ref + '"><v>' + v + '</v></c>';
        else x += '<c r="' + ref + '"' + (v.indexOf('\n') >= 0 ? ' s="2"' : '') + ' t="inlineStr"><is><t xml:space="preserve">' + esc(v) + '</t></is></c>';
      }
      chunk.push(x + '</row>');
      if (chunk.length >= 2000) { out.push(chunk.join('')); chunk = []; }
    }
    if (chunk.length) out.push(chunk.join(''));
    out.push('</sheetData>');
    if (ncol > 0) out.push('<autoFilter ref="A1:' + colName(ncol - 1) + (rows.length + 1) + '"/>');
    out.push('</worksheet>');
    return out.join('');
  }

  const STYLES = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
    '<fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font></fonts>' +
    '<fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF1F3864"/><bgColor indexed="64"/></patternFill></fill></fills>' +
    '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>' +
    '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
    '<cellXfs count="3"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>' +
    '<xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment vertical="center"/></xf>' +
    '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf></cellXfs>' +
    '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>';

  // sheets: [{name, headers, rows}] ; returns Uint8Array[] (zip parts)
  function buildWorkbook(sheets, opts) {
    opts = opts || {};
    if (!sheets.length) throw new Error('Nothing to export.');
    const used = new Set();
    const names = sheets.map((s) => sheetName(s.name, used));
    const entries = [];
    entries.push({ name: '[Content_Types].xml', data: '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
      sheets.map((s, i) => '<Override PartName="/xl/worksheets/sheet' + (i + 1) + '.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>').join('') +
      '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>' });
    entries.push({ name: '_rels/.rels', data: '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>' });
    entries.push({ name: 'xl/workbook.xml', data: '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>' +
      names.map((n, i) => '<sheet name="' + esc(n) + '" sheetId="' + (i + 1) + '" r:id="rId' + (i + 1) + '"/>').join('') + '</sheets></workbook>' });
    entries.push({ name: 'xl/_rels/workbook.xml.rels', data: '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      sheets.map((s, i) => '<Relationship Id="rId' + (i + 1) + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet' + (i + 1) + '.xml"/>').join('') +
      '<Relationship Id="rId' + (sheets.length + 1) + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>' });
    entries.push({ name: 'xl/styles.xml', data: STYLES });
    sheets.forEach((s, i) => entries.push({ name: 'xl/worksheets/sheet' + (i + 1) + '.xml', data: sheetXml(s.headers, s.rows, !!opts.keepText) }));
    return buildZip(entries);
  }

  X.buildWorkbook = buildWorkbook;
  X.sheetName = sheetName;
  X.isSafeNumber = isSafeNumber;
  root.CsvXlsx = X;
  if (typeof module !== 'undefined' && module.exports) module.exports = X;
})(typeof window !== 'undefined' ? window : globalThis);
