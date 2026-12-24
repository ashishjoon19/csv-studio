'use strict';
/* CSV Studio engine: CSV parsing, SQL-over-CSV, filters, sorting, cleaning.
   Pure JavaScript, no dependencies, no network, no eval / Function constructor. */
(function (root) {
  const E = {};

  // ------------------------------------------------------------------ value parsing
  const NUM_RE = /^[+-]?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?$/;
  const CUR = '₹$€£¥';

  function parseNumber(s) {
    if (s === null || s === undefined) return null;
    let t = String(s).trim();
    if (t === '') return null;
    let neg = false, pct = false;
    if (/^\(.*\)$/.test(t)) { neg = true; t = t.slice(1, -1).trim(); }
    if (t.endsWith('%')) { pct = true; t = t.slice(0, -1).trim(); }
    t = t.replace(new RegExp('^([+-]?)\\s*[' + CUR + ']\\s*'), '$1').replace(new RegExp('\\s*[' + CUR + ']$'), '');
    if (/^[+-]?\d{1,3}(,\d{3})+(\.\d+)?$/.test(t) || /^[+-]?\d{1,2}(,\d{2})+,\d{3}(\.\d+)?$/.test(t)) t = t.replace(/,/g, '');
    if (!NUM_RE.test(t)) return null;
    let n = Number(t);
    if (!isFinite(n)) return null;
    if (neg) n = -n;
    if (pct) n /= 100;
    return n;
  }

  function mkDate(y, mo, d, h, mi, sec) {
    if (mo < 1 || mo > 12 || d < 1 || d > 31) return null;
    const dt = Date.UTC(y, mo - 1, d, h || 0, mi || 0, sec || 0);
    const chk = new Date(dt);
    if (chk.getUTCMonth() !== mo - 1) return null;
    return dt;
  }

  function parseDate(s) {
    if (s === null || s === undefined) return null;
    const t = String(s).trim();
    if (t === '') return null;
    let m = /^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})(?:[ T](\d{1,2}):(\d{2})(?::(\d{2}))?)?$/.exec(t);
    if (m) return mkDate(+m[1], +m[2], +m[3], +m[4], +m[5], +m[6]);
    m = /^(\d{1,2})[-/.](\d{1,2})[-/.](\d{4})(?:[ T](\d{1,2}):(\d{2})(?::(\d{2}))?)?$/.exec(t);
    if (m) {
      let a = +m[1], b = +m[2];
      let day = a, mon = b;            // day-first by default (dd-mm-yyyy)
      if (b > 12 && a <= 12) { day = b; mon = a; }
      return mkDate(+m[3], mon, day, +m[4], +m[5], +m[6]);
    }
    return null;
  }

  function fmtNum(n) {
    if (!isFinite(n)) return '';
    const r = Math.round(n * 1e6) / 1e6;
    return String(r);
  }

  function colLetters(i) {
    let s = '';
    i++;
    while (i > 0) { const m = (i - 1) % 26; s = String.fromCharCode(65 + m) + s; i = Math.floor((i - 1) / 26); }
    return s;
  }
  function lettersToIdx(l) {
    let n = 0;
    for (const ch of l.toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64);
    return n - 1;
  }

  function resolveCol(spec, headers, allowAny) {
    const s0 = String(spec).trim();
    if (!s0) return -1;
    if (allowAny && (s0 === '*' || s0.toLowerCase() === '(any column)')) return -2;
    const find = (s) => {
      const low = s.toLowerCase();
      for (let i = 0; i < headers.length; i++) if (String(headers[i]).trim().toLowerCase() === low) return i;
      return -1;
    };
    let i = find(s0);
    if (i >= 0) return i;
    if (/^\d+$/.test(s0)) { const n = +s0; if (n >= 1 && n <= headers.length) return n - 1; }
    if (/^[A-Za-z]{1,3}$/.test(s0)) { const li = lettersToIdx(s0); if (li < headers.length) return li; }
    const dot = s0.indexOf('.');
    if (dot > 0) { i = find(s0.slice(dot + 1)); if (i >= 0) return i; }
    throw new Error("Column '" + s0 + "' was not found. Available columns: " + headers.map((h) => "'" + h + "'").join(', '));
  }

  // ------------------------------------------------------------------ CSV parsing
  function decodeBuffer(buf, encoding) {
    const u8 = new Uint8Array(buf);
    let enc = encoding && encoding !== 'auto' ? encoding : null;
    let off = 0;
    if (u8.length >= 3 && u8[0] === 0xEF && u8[1] === 0xBB && u8[2] === 0xBF) { enc = enc || 'utf-8'; off = 3; }
    else if (u8.length >= 2 && u8[0] === 0xFF && u8[1] === 0xFE) { enc = enc || 'utf-16le'; off = 2; }
    else if (u8.length >= 2 && u8[0] === 0xFE && u8[1] === 0xFF) { enc = enc || 'utf-16be'; off = 2; }
    const body = off ? u8.subarray(off) : u8;
    if (enc) return { text: new TextDecoder(enc).decode(body), encoding: enc };
    try { return { text: new TextDecoder('utf-8', { fatal: true }).decode(body), encoding: 'utf-8' }; }
    catch (e) { return { text: new TextDecoder('windows-1252').decode(body), encoding: 'windows-1252' }; }
  }

  function parseCsv(text, delim, maxRows) {
    const rows = [];
    let row = [];
    let field = '';
    let inQ = false;
    let any = false;
    const n = text.length;
    for (let i = 0; i < n; i++) {
      const ch = text.charCodeAt(i);
      if (inQ) {
        if (ch === 34) {
          if (text.charCodeAt(i + 1) === 34) { field += '"'; i++; } else inQ = false;
        } else field += text[i];
        continue;
      }
      if (ch === 34 && field === '') { inQ = true; any = true; continue; }
      if (text[i] === delim) { row.push(field); field = ''; any = true; continue; }
      if (ch === 13 || ch === 10) {
        if (ch === 13 && text.charCodeAt(i + 1) === 10) i++;
        if (any || field !== '' || row.length) {
          row.push(field);
          rows.push(row);
          if (maxRows && rows.length >= maxRows) return rows;
        }
        row = []; field = ''; any = false;
        continue;
      }
      field += text[i];
      any = true;
    }
    if (any || field !== '' || row.length) { row.push(field); rows.push(row); }
    return rows;
  }

  function detectDelimiter(text) {
    const sample = text.length > 300000 ? text.slice(0, 300000) : text;
    let best = ',', bestScore = -1;
    for (const d of [',', ';', '\t', '|']) {
      const rows = parseCsv(sample, d, 30);
      if (!rows.length) continue;
      const w = rows[0].length;
      if (w < 2) continue;
      let same = 0;
      for (const r of rows) if (r.length === w) same++;
      const score = same * 1000 + w;
      if (score > bestScore) { bestScore = score; best = d; }
    }
    return best;
  }

  function makeTable(rows) {
    let maxCols = 0;
    for (const r of rows) if (r.length > maxCols) maxCols = r.length;
    if (!rows.length) return { headers: [], rows: [] };
    const headers = [];
    for (let c = 0; c < maxCols; c++) {
      const h = c < rows[0].length ? String(rows[0][c]).trim() : '';
      headers.push(h === '' ? 'Column' + (c + 1) : h);
    }
    const data = new Array(rows.length - 1);
    for (let i = 1; i < rows.length; i++) {
      const r = rows[i];
      if (r.length < maxCols) while (r.length < maxCols) r.push('');
      data[i - 1] = r;
    }
    return { headers, rows: data };
  }

  function loadCsvBuffer(buf, opts) {
    opts = opts || {};
    const dec = decodeBuffer(buf, opts.encoding);
    let delim = ',';
    if (opts.delimiter && opts.delimiter !== 'auto') delim = opts.delimiter === 'tab' ? '\t' : opts.delimiter;
    else delim = detectDelimiter(dec.text);
    const table = makeTable(parseCsv(dec.text, delim));
    table.delimiter = delim;
    table.encoding = dec.encoding;
    return table;
  }

  function toCsv(headers, rows, delim) {
    delim = delim || ',';
    const q = (v) => {
      v = v === null || v === undefined ? '' : String(v);
      return (v.includes(delim) || v.includes('"') || v.includes('\n') || v.includes('\r')) ? '"' + v.replace(/"/g, '""') + '"' : v;
    };
    const out = [headers.map(q).join(delim)];
    for (const r of rows) out.push(r.map(q).join(delim));
    return out.join('\r\n') + '\r\n';
  }

  // ------------------------------------------------------------------ comparison helpers
  function makeValue(raw) {
    const n = parseNumber(raw);
    return { s: String(raw), n, d: n === null ? parseDate(raw) : null };
  }

  function likeToRegex(p, ci) {
    let out = '^';
    for (const ch of p) {
      if (ch === '%') out += '[\\s\\S]*';
      else if (ch === '_') out += '[\\s\\S]';
      else out += ch.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    }
    return new RegExp(out + '$', ci ? 'i' : '');
  }

  function makeRegex(pattern, ci) {
    try { return new RegExp(pattern, ci ? 'i' : ''); }
    catch (e) { throw new Error("Invalid regular expression '" + pattern + "': " + e.message); }
  }

  function applyFn(fn, v) {
    switch (fn) {
      case 'UPPER': return v.toUpperCase();
      case 'LOWER': return v.toLowerCase();
      case 'TRIM': return v.trim();
      case 'LENGTH': return String(v.length);
      default: return v;
    }
  }

  // compile a comparison predicate -> function(cellString) -> bool
  function compileCmp(node, cs) {
    const ci = !cs;
    const op = node.op;
    let test;
    if (op === 'NULL') {
      test = (c) => c.trim() === '';
    } else if (op === 'LIKE' || op === 'ILIKE') {
      const re = likeToRegex(node.val, op === 'ILIKE' ? true : ci);
      test = (c) => re.test(c);
    } else if (op === 'REGEXP') {
      const re = makeRegex(node.val, ci);
      test = (c) => re.test(c);
    } else if (op === 'CONTAINS') {
      const needle = ci ? node.val.toLowerCase() : node.val;
      test = (c) => (ci ? c.toLowerCase() : c).includes(needle);
    } else if (op === 'STARTS') {
      const needle = ci ? node.val.toLowerCase() : node.val;
      test = (c) => (ci ? c.toLowerCase() : c).startsWith(needle);
    } else if (op === 'ENDS') {
      const needle = ci ? node.val.toLowerCase() : node.val;
      test = (c) => (ci ? c.toLowerCase() : c).endsWith(needle);
    } else if (op === 'BETWEEN') {
      const a = makeValue(node.val), b = makeValue(node.val2);
      test = (c) => {
        if (c.trim() === '') return false;
        const cn = parseNumber(c);
        if (cn !== null && a.n !== null && b.n !== null) return cn >= Math.min(a.n, b.n) && cn <= Math.max(a.n, b.n);
        const cd = parseDate(c);
        if (cd !== null && a.d !== null && b.d !== null) return cd >= Math.min(a.d, b.d) && cd <= Math.max(a.d, b.d);
        const x = ci ? c.toLowerCase() : c;
        const lo = ci ? a.s.toLowerCase() : a.s, hi = ci ? b.s.toLowerCase() : b.s;
        return x >= lo && x <= hi;
      };
    } else if (op === 'IN') {
      const vals = node.vals.map(makeValue);
      test = (c) => {
        const cn = parseNumber(c);
        const x = ci ? c.toLowerCase() : c;
        for (const v of vals) {
          if (cn !== null && v.n !== null) { if (cn === v.n) return true; }
          else if ((ci ? v.s.toLowerCase() : v.s) === x) return true;
        }
        return false;
      };
    } else {
      const v = makeValue(node.val);
      test = (c) => {
        const blank = c.trim() === '';
        if (blank && v.s.trim() !== '') return op === '!=';   // blanks are "not equal" (Excel-like)
        const cn = blank ? null : parseNumber(c);
        let cmp;
        if (cn !== null && v.n !== null) cmp = cn < v.n ? -1 : cn > v.n ? 1 : 0;
        else {
          const cd = (cn === null && !blank) ? parseDate(c) : null;
          if (cd !== null && v.d !== null) cmp = cd < v.d ? -1 : cd > v.d ? 1 : 0;
          else {
            const x = ci ? c.toLowerCase() : c, y = ci ? v.s.toLowerCase() : v.s;
            cmp = x < y ? -1 : x > y ? 1 : 0;
          }
        }
        switch (op) {
          case '=': return cmp === 0;
          case '!=': return cmp !== 0;
          case '>': return cmp > 0;
          case '>=': return cmp >= 0;
          case '<': return cmp < 0;
          case '<=': return cmp <= 0;
        }
        return false;
      };
    }
    const fn = node.fn;
    const neg = !!node.neg;
    return (c) => {
      const v = fn ? applyFn(fn, c) : c;
      const r = test(v);
      return neg ? !r : r;
    };
  }

  // ------------------------------------------------------------------ SQL tokenizer / parser
  const KEYWORDS = new Set(['AND', 'OR', 'NOT', 'LIKE', 'ILIKE', 'REGEXP', 'RLIKE', 'REGEX', 'BETWEEN', 'IN', 'IS', 'NULL', 'EMPTY', 'CONTAINS', 'STARTS', 'ENDS', 'WITH']);

  function tokenize(text) {
    const toks = [];
    let i = 0;
    const n = text.length;
    while (i < n) {
      const ch = text[i];
      if (/\s/.test(ch)) { i++; continue; }
      if (ch === '(') { toks.push({ t: 'lp' }); i++; continue; }
      if (ch === ')') { toks.push({ t: 'rp' }); i++; continue; }
      if (ch === ',') { toks.push({ t: 'comma' }); i++; continue; }
      if (ch === "'") {
        let j = i + 1, v = '';
        while (j < n) {
          if (text[j] === "'") { if (text[j + 1] === "'") { v += "'"; j += 2; continue; } break; }
          v += text[j++];
        }
        if (j >= n) throw new Error('Unterminated string literal in query.');
        toks.push({ t: 'str', v }); i = j + 1; continue;
      }
      if (ch === '"' || ch === '`' || ch === '[') {
        const close = ch === '[' ? ']' : ch;
        const j = text.indexOf(close, i + 1);
        if (j < 0) throw new Error('Unterminated quoted identifier in query.');
        toks.push({ t: 'id', v: text.slice(i + 1, j), quoted: true }); i = j + 1; continue;
      }
      const m = /^(>=|<=|<>|!=|==|=|>|<)/.exec(text.slice(i, i + 2));
      if (m) { toks.push({ t: 'op', v: m[1] === '<>' ? '!=' : m[1] === '==' ? '=' : m[1] }); i += m[1].length; continue; }
      if (ch === ';') throw new Error('Only a single SQL statement is allowed (unexpected ";").');
      let j = i;
      while (j < n && !/[\s=!<>(),'"`\[\];]/.test(text[j])) j++;
      if (j === i) throw new Error("Unexpected character '" + ch + "' in query.");
      const w = text.slice(i, j);
      const up = w.toUpperCase();
      if (KEYWORDS.has(up)) toks.push({ t: 'kw', v: up });
      else toks.push({ t: 'id', v: w, quoted: false });
      i = j;
    }
    return toks;
  }

  function parseWhere(text) {
    const toks = tokenize(text);
    let p = 0;
    const peek = () => toks[p];
    const isKw = (v) => toks[p] && toks[p].t === 'kw' && toks[p].v === v;

    function parseValue() {
      const t = toks[p];
      if (!t || (t.t !== 'str' && t.t !== 'id')) throw new Error('Expected a value in query near: ' + describeTok(t));
      p++;
      let v = t.v;
      if (t.t === 'id' && !t.quoted) {
        while (toks[p] && toks[p].t === 'id' && !toks[p].quoted) { v += ' ' + toks[p].v; p++; }
      }
      return v;
    }
    function describeTok(t) { return t ? (t.v !== undefined ? t.v : t.t) : 'end of query'; }

    function parseOr() {
      let left = parseAnd();
      while (isKw('OR')) { p++; left = { k: 'OR', l: left, r: parseAnd() }; }
      return left;
    }
    function parseAnd() {
      let left = parseNot();
      while (isKw('AND')) { p++; left = { k: 'AND', l: left, r: parseNot() }; }
      return left;
    }
    function parseNot() {
      if (isKw('NOT')) {
        const save = p;
        p++;
        // "NOT col op val" (boolean NOT) vs. infix "col NOT LIKE" handled in predicate
        return { k: 'NOT', n: parseNot() };
      }
      return parsePrimary();
    }
    function parsePrimary() {
      const t = peek();
      if (!t) throw new Error('Unexpected end of query.');
      if (t.t === 'lp') {
        p++;
        const e = parseOr();
        if (!toks[p] || toks[p].t !== 'rp') throw new Error("Missing closing ')' in query.");
        p++;
        return e;
      }
      return parsePredicate();
    }
    function parsePredicate() {
      let t = toks[p];
      if (!t || t.t !== 'id') throw new Error('Expected a column name in query near: ' + describeTok(t));
      p++;
      let col = t.v, fn = null;
      if (!t.quoted && /^(UPPER|LOWER|TRIM|LENGTH|LEN)$/i.test(col) && toks[p] && toks[p].t === 'lp') {
        fn = col.toUpperCase() === 'LEN' ? 'LENGTH' : col.toUpperCase();
        p++;
        const ct = toks[p];
        if (!ct || ct.t !== 'id') throw new Error('Expected a column name inside ' + fn + '().');
        col = ct.v; p++;
        if (!toks[p] || toks[p].t !== 'rp') throw new Error("Missing ')' after " + fn + '(...).');
        p++;
      }
      let neg = false;
      let nt = toks[p];
      if (!nt) throw new Error("Incomplete condition for column '" + col + "'.");
      if (nt.t === 'kw' && nt.v === 'IS') {
        p++;
        let n2 = false;
        if (isKw('NOT')) { n2 = true; p++; }
        if (isKw('NULL') || isKw('EMPTY')) { p++; return { k: 'CMP', col, fn, op: 'NULL', neg: n2 }; }
        throw new Error('Expected NULL or EMPTY after IS.');
      }
      if (nt.t === 'kw' && nt.v === 'NOT') { neg = true; p++; nt = toks[p]; if (!nt) throw new Error('Incomplete condition.'); }
      if (nt.t === 'op') {
        p++;
        return { k: 'CMP', col, fn, op: nt.v, val: parseValue(), neg };
      }
      if (nt.t === 'kw') {
        switch (nt.v) {
          case 'LIKE': case 'ILIKE': p++; return { k: 'CMP', col, fn, op: nt.v, val: parseValue(), neg };
          case 'REGEXP': case 'RLIKE': case 'REGEX': p++; return { k: 'CMP', col, fn, op: 'REGEXP', val: parseValue(), neg };
          case 'CONTAINS': p++; return { k: 'CMP', col, fn, op: 'CONTAINS', val: parseValue(), neg };
          case 'STARTS': p++; if (isKw('WITH')) p++; return { k: 'CMP', col, fn, op: 'STARTS', val: parseValue(), neg };
          case 'ENDS': p++; if (isKw('WITH')) p++; return { k: 'CMP', col, fn, op: 'ENDS', val: parseValue(), neg };
          case 'BETWEEN': {
            p++;
            const v1 = parseValue();
            if (!isKw('AND')) throw new Error('BETWEEN requires: BETWEEN a AND b');
            p++;
            const v2 = parseValue();
            return { k: 'CMP', col, fn, op: 'BETWEEN', val: v1, val2: v2, neg };
          }
          case 'IN': {
            p++;
            if (!toks[p] || toks[p].t !== 'lp') throw new Error("IN requires a list in parentheses: IN ('a','b')");
            p++;
            const vals = [];
            for (;;) {
              vals.push(parseValue());
              if (toks[p] && toks[p].t === 'comma') { p++; continue; }
              break;
            }
            if (!toks[p] || toks[p].t !== 'rp') throw new Error("Missing ')' after IN list.");
            p++;
            return { k: 'CMP', col, fn, op: 'IN', vals, neg };
          }
        }
      }
      throw new Error("Unexpected '" + describeTok(nt) + "' after column '" + col + "'.");
    }

    const ast = parseOr();
    if (p < toks.length) throw new Error("Unexpected '" + describeTok(toks[p]) + "' in query condition.");
    return ast;
  }

  // compile AST -> function(row) -> bool
  function compileAst(node, headers, cs) {
    switch (node.k) {
      case 'AND': { const a = compileAst(node.l, headers, cs), b = compileAst(node.r, headers, cs); return (r) => a(r) && b(r); }
      case 'OR': { const a = compileAst(node.l, headers, cs), b = compileAst(node.r, headers, cs); return (r) => a(r) || b(r); }
      case 'NOT': { const a = compileAst(node.n, headers, cs); return (r) => !a(r); }
      case 'CMP': {
        const ci = resolveCol(node.col, headers, true);
        const test = compileCmp(node, cs);
        if (ci === -2) {
          return (r) => { for (let i = 0; i < r.length; i++) if (test(r[i] === undefined ? '' : r[i])) return true; return false; };
        }
        return (r) => test(r[ci] === undefined ? '' : r[ci]);
      }
    }
    throw new Error('Internal error: bad condition node.');
  }

  // ------------------------------------------------------------------ SQL clauses
  function stripComments(sql) {
    let out = '';
    let q = null;
    const n = sql.length;
    for (let i = 0; i < n; i++) {
      const ch = sql[i], nx = sql[i + 1];
      if (!q) {
        if (ch === '-' && nx === '-') { while (i < n && sql[i] !== '\n') i++; out += ' '; continue; }
        if (ch === '/' && nx === '*') { i += 2; while (i + 1 < n && !(sql[i] === '*' && sql[i + 1] === '/')) i++; i++; out += ' '; continue; }
        if (ch === "'" || ch === '"' || ch === '`') q = ch;
        else if (ch === '[') q = ']';
      } else if (ch === q) q = null;
      out += ch;
    }
    return out.trim().replace(/;+\s*$/, '').trim();
  }

  function splitTopLevel(text, sep) {
    const parts = [];
    if (!text || !text.trim()) return parts;
    let depth = 0, q = null, cur = '';
    for (let i = 0; i < text.length; i++) {
      const ch = text[i];
      if (q) { cur += ch; if (ch === q) q = null; continue; }
      if (ch === "'" || ch === '"' || ch === '`') { q = ch; cur += ch; continue; }
      if (ch === '[') { q = ']'; cur += ch; continue; }
      if (ch === '(') depth++;
      else if (ch === ')' && depth > 0) depth--;
      else if (ch === sep && depth === 0) { parts.push(cur.trim()); cur = ''; continue; }
      cur += ch;
    }
    if (cur.trim() !== '') parts.push(cur.trim());
    return parts;
  }

  function unquoteIdent(raw) {
    const t = String(raw).trim();
    if (t.length >= 2) {
      const a = t[0], b = t[t.length - 1];
      if ((a === '[' && b === ']') || (a === '"' && b === '"') || (a === '`' && b === '`') || (a === "'" && b === "'")) return t.slice(1, -1);
    }
    return t;
  }

  const CLAUSES = ['SELECT', 'FROM', 'WHERE', 'GROUP BY', 'HAVING', 'ORDER BY', 'LIMIT', 'OFFSET'];
  const CLAUSE_RES = CLAUSES.map((k) => ({ k, re: new RegExp('^' + k.replace(' ', '\\s+') + '(?=\\s|$|\\()', 'i') }));

  function splitClauses(sql) {
    const found = [];
    let depth = 0, q = null;
    for (let i = 0; i < sql.length; i++) {
      const ch = sql[i];
      if (q) { if (ch === q) q = null; continue; }
      if (ch === "'" || ch === '"' || ch === '`') { q = ch; continue; }
      if (ch === '[') { q = ']'; continue; }
      if (ch === '(') { depth++; continue; }
      if (ch === ')') { if (depth > 0) depth--; continue; }
      if (depth) continue;
      if (i > 0 && !/\s/.test(sql[i - 1])) continue;
      const slice = sql.slice(i, i + 12);
      for (const c of CLAUSE_RES) {
        const m = c.re.exec(slice);
        if (m) { found.push({ k: c.k, start: i, bodyStart: i + m[0].length }); i += m[0].length - 1; break; }
      }
    }
    const res = { 'SELECT': '', 'FROM': '', 'WHERE': '', 'GROUP BY': '', 'HAVING': '', 'ORDER BY': '', 'LIMIT': '', 'OFFSET': '' };
    if (!found.length) { res.WHERE = sql; return res; }
    if (found[0].start > 0 && sql.slice(0, found[0].start).trim() !== '') {
      // text before the first keyword (legacy rule such as "Salary > 1000 ORDER BY Salary") is the WHERE condition
      found.unshift({ k: 'WHERE', start: 0, bodyStart: 0 });
    }
    for (let k = 0; k < found.length; k++) {
      const end = k + 1 < found.length ? found[k + 1].start : sql.length;
      res[found[k].k] = sql.slice(found[k].bodyStart, end).trim();
    }
    return res;
  }

  // ------------------------------------------------------------------ aggregates & sorting
  function aggregate(fn, colIdx, distinct, rows) {
    if (fn === 'COUNT') {
      if (colIdx === -2) return String(rows.length);
      if (distinct) {
        const set = new Set();
        for (const r of rows) { const v = r[colIdx]; if (v !== undefined && v.trim() !== '') set.add(v.toLowerCase()); }
        return String(set.size);
      }
      let c = 0;
      for (const r of rows) { const v = r[colIdx]; if (v !== undefined && v.trim() !== '') c++; }
      return String(c);
    }
    let sum = 0, cnt = 0, min = Infinity, max = -Infinity;
    for (const r of rows) {
      const n = parseNumber(r[colIdx]);
      if (n === null) continue;
      sum += n; cnt++;
      if (n < min) min = n;
      if (n > max) max = n;
    }
    if (!cnt) return '';
    if (fn === 'SUM') return fmtNum(sum);
    if (fn === 'AVG') return fmtNum(sum / cnt);
    if (fn === 'MIN') return fmtNum(min);
    if (fn === 'MAX') return fmtNum(max);
    return '';
  }

  function detectColType(rows, idx) {
    let nums = 0, dates = 0, total = 0;
    for (let i = 0; i < rows.length; i++) {
      const v = rows[i][idx];
      if (v === undefined || v.trim() === '') continue;
      total++;
      if (parseNumber(v) !== null) nums++;
      else if (parseDate(v) !== null) dates++;
    }
    if (!total) return 'text';
    if (nums === total) return 'number';
    if (dates === total) return 'date';
    return 'text';
  }

  // keys: [{idx, dir:'asc'|'desc', type?}] ; returns new array, blanks always last, stable
  function sortRows(rows, keys) {
    if (!rows.length || !keys.length) return rows;
    const prepared = keys.map((k) => {
      const type = k.type && k.type !== 'auto' ? k.type : detectColType(rows, k.idx);
      const mult = k.dir === 'desc' ? -1 : 1;
      return { idx: k.idx, type, mult };
    });
    const dec = rows.map((r, i) => {
      const ks = prepared.map((k) => {
        const v = r[k.idx] === undefined ? '' : r[k.idx];
        if (v.trim() === '') return null;
        if (k.type === 'number') return parseNumber(v);
        if (k.type === 'date') return parseDate(v);
        return v.toLowerCase();
      });
      return { r, i, ks };
    });
    const coll = new Intl.Collator(undefined, { numeric: true, sensitivity: 'base' });
    dec.sort((a, b) => {
      for (let k = 0; k < prepared.length; k++) {
        const x = a.ks[k], y = b.ks[k];
        if (x === null && y === null) continue;
        if (x === null) return 1;
        if (y === null) return -1;
        let c;
        if (prepared[k].type === 'text') c = coll.compare(x, y);
        else c = x < y ? -1 : x > y ? 1 : 0;
        if (c !== 0) return c * prepared[k].mult;
      }
      return a.i - b.i;
    });
    return dec.map((d) => d.r);
  }

  // ------------------------------------------------------------------ SQL executor
  function getAggName(specs, fn, argRaw, headers, distinct) {
    fn = fn.toUpperCase();
    const arg = argRaw.trim();
    let ci;
    if (arg === '*') {
      if (fn !== 'COUNT') throw new Error("Aggregate '" + fn + "(*)' requires a column name.");
      ci = -2;
    } else ci = resolveCol(unquoteIdent(arg), headers, false);
    for (const s of specs) if (s.kind === 'AGG' && s.fn === fn && s.idx === ci && !!s.distinct === !!distinct) return s.name;
    const name = '__h' + specs.length;
    specs.push({ kind: 'AGG', fn, idx: ci, distinct: !!distinct, name });
    return name;
  }
  function getColName(specs, colSpec, headers) {
    const ci = resolveCol(colSpec, headers, false);
    for (const s of specs) if (s.kind === 'COL' && s.idx === ci) return s.name;
    const name = '__h' + specs.length;
    specs.push({ kind: 'COL', idx: ci, name });
    return name;
  }
  function scalar(spec, row) {
    const v = spec.idx >= 0 && row[spec.idx] !== undefined ? String(row[spec.idx]) : '';
    return spec.kind === 'FUNC' ? applyFn(spec.fn, v) : v;
  }

  function runSql(table, sqlText, cs) {
    let sql = stripComments(sqlText || '');
    if (!sql) throw new Error('SQL query is empty.');
    if (/^\s*(INSERT|UPDATE|DELETE|DROP|ALTER|CREATE|TRUNCATE|REPLACE|MERGE|EXEC)\b/i.test(sql)) {
      throw new Error('Only SELECT queries are supported. Your CSV file is never modified.');
    }
    const headers = table.headers;
    const total = table.rows.length;
    const clauses = splitClauses(sql);
    if (/\bJOIN\b/i.test(clauses.FROM)) throw new Error('JOIN is not supported: queries run on one CSV at a time.');

    // ---- SELECT list
    let selBody = clauses.SELECT.trim();
    let distinct = false, top = 0;
    if (!selBody) selBody = '*';
    for (let guard = 0; guard < 3; guard++) {
      let m;
      if ((m = /^DISTINCT\s+(.+)$/is.exec(selBody))) { distinct = true; selBody = m[1].trim(); }
      else if ((m = /^TOP\s+(\d+)\s+(.+)$/is.exec(selBody))) { top = +m[1]; selBody = m[2].trim(); }
      else break;
    }
    const specs = [];
    let hasAgg = false;
    for (const item of splitTopLevel(selBody, ',')) {
      if (item === '*') { headers.forEach((h, i) => specs.push({ kind: 'COL', idx: i, name: h })); continue; }
      let expr = item, alias = '';
      const ma = /^(.+?)\s+AS\s+(\[[^\]]+\]|"[^"]+"|`[^`]+`|'[^']+'|\S+)\s*$/is.exec(item);
      if (ma) { expr = ma[1].trim(); alias = unquoteIdent(ma[2]); }
      let m;
      if ((m = /^(COUNT|SUM|AVG|MIN|MAX)\s*\(\s*(DISTINCT\s+)?(.+?)\s*\)$/is.exec(expr))) {
        hasAgg = true;
        const fn = m[1].toUpperCase();
        const arg = m[3].trim();
        let idx, dflt;
        if (arg === '*') {
          if (fn !== 'COUNT') throw new Error("Aggregate '" + fn + "(*)' requires a column name.");
          idx = -2; dflt = fn + '(*)';
        } else { const cn = unquoteIdent(arg); idx = resolveCol(cn, headers, false); dflt = fn + '(' + cn + ')'; }
        specs.push({ kind: 'AGG', fn, idx, distinct: !!m[2], name: alias || dflt });
      } else if ((m = /^(UPPER|LOWER|TRIM|LENGTH|LEN)\s*\(\s*(.+?)\s*\)$/is.exec(expr))) {
        const fn = m[1].toUpperCase() === 'LEN' ? 'LENGTH' : m[1].toUpperCase();
        const cn = unquoteIdent(m[2]);
        specs.push({ kind: 'FUNC', fn, idx: resolveCol(cn, headers, false), name: alias || fn + '(' + cn + ')' });
      } else {
        const cn = unquoteIdent(expr);
        const idx = resolveCol(cn, headers, false);
        specs.push({ kind: 'COL', idx, name: alias || headers[idx] });
      }
    }
    if (!specs.length) throw new Error('SELECT list is empty.');

    // ---- WHERE
    let filtered = table.rows;
    if (clauses.WHERE.trim()) {
      const test = compileAst(parseWhere(clauses.WHERE), headers, cs);
      filtered = [];
      for (const r of table.rows) if (test(r)) filtered.push(r);
    }
    const matched = filtered.length;

    // ---- hidden helper columns (ORDER BY / HAVING may use columns/aggregates outside SELECT)
    const visCount = specs.length;
    const orderPlan = [];
    for (const raw of splitTopLevel(clauses['ORDER BY'], ',')) {
      let colText = raw, dir = 'asc';
      const md = /^(.+?)\s+(ASC|DESC)\s*$/is.exec(raw);
      if (md) { colText = md[1]; dir = md[2].toUpperCase() === 'DESC' ? 'desc' : 'asc'; }
      const cn = unquoteIdent(colText);
      let name = null;
      for (const s of specs) if (s.name.toLowerCase() === cn.toLowerCase()) { name = s.name; break; }
      if (name === null) {
        let m;
        if (/^\d+$/.test(cn)) {
          const pos = +cn;
          if (pos < 1 || pos > visCount) throw new Error('ORDER BY position ' + pos + ' is out of range (1..' + visCount + ').');
          name = specs[pos - 1].name;
        } else if ((m = /^(COUNT|SUM|AVG|MIN|MAX)\s*\(\s*(DISTINCT\s+)?(.+?)\s*\)$/is.exec(cn))) {
          name = getAggName(specs, m[1], m[3], headers, !!m[2]);
        } else name = getColName(specs, cn, headers);
      }
      orderPlan.push({ name, dir });
    }
    let havingText = clauses.HAVING;
    if (havingText.trim()) {
      const re = /\b(COUNT|SUM|AVG|MIN|MAX)\s*\(\s*(DISTINCT\s+)?([^()]*?)\s*\)/gi;
      const ms = [...havingText.matchAll(re)];
      for (let i = ms.length - 1; i >= 0; i--) {
        const m = ms[i];
        const nm = getAggName(specs, m[1], m[3], headers, !!m[2]);
        havingText = havingText.slice(0, m.index) + '[' + nm + ']' + havingText.slice(m.index + m[0].length);
      }
    }
    for (let i = visCount; i < specs.length; i++) if (specs[i].kind === 'AGG') hasAgg = true;
    const outHeaders = specs.map((s) => s.name);
    const W = outHeaders.length;

    // ---- GROUP BY / projection
    let proj = [];
    const groupText = clauses['GROUP BY'];
    if (groupText.trim() || hasAgg) {
      const groups = new Map();
      if (groupText.trim()) {
        const gi = splitTopLevel(groupText, ',').map((g) => resolveCol(unquoteIdent(g), headers, false));
        for (const r of filtered) {
          const key = gi.map((i) => String(r[i]).toLowerCase()).join('\u0000');
          let g = groups.get(key);
          if (!g) { g = []; groups.set(key, g); }
          g.push(r);
        }
      } else groups.set('__all__', filtered);
      for (const rows of groups.values()) {
        const sample = rows.length ? rows[0] : [];
        const out = new Array(W);
        for (let c = 0; c < W; c++) {
          const sp = specs[c];
          out[c] = sp.kind === 'AGG' ? aggregate(sp.fn, sp.idx, sp.distinct, rows) : scalar(sp, sample);
        }
        proj.push(out);
      }
    } else {
      const seen = distinct ? new Set() : null;
      for (const r of filtered) {
        const out = new Array(W);
        for (let c = 0; c < W; c++) out[c] = scalar(specs[c], r);
        if (seen) {
          const sig = out.slice(0, visCount).join('\u0000').toLowerCase();
          if (seen.has(sig)) continue;
          seen.add(sig);
        }
        proj.push(out);
      }
    }

    // ---- HAVING
    if (havingText.trim()) {
      const test = compileAst(parseWhere(havingText), outHeaders, cs);
      proj = proj.filter((r) => test(r));
    }

    // ---- ORDER BY
    if (orderPlan.length && proj.length > 1) {
      const keys = orderPlan.map((o) => {
        const idx = outHeaders.findIndex((h) => h.toLowerCase() === o.name.toLowerCase());
        return { idx: idx < 0 ? 0 : idx, dir: o.dir };
      });
      proj = sortRows(proj, keys);
    }

    // ---- OFFSET / LIMIT
    let offset = 0, limit = top;
    if (clauses.OFFSET.trim()) { const m = /^\s*(\d+)/.exec(clauses.OFFSET); if (m) offset = +m[1]; }
    if (clauses.LIMIT.trim()) {
      const lt = clauses.LIMIT; let m;
      if ((m = /^\s*(\d+)\s*,\s*(\d+)\s*$/.exec(lt))) { offset = +m[1]; limit = +m[2]; }
      else if ((m = /^\s*(\d+)\s+OFFSET\s+(\d+)\s*$/i.exec(lt))) { limit = +m[1]; offset = +m[2]; }
      else if ((m = /^\s*(\d+)\s*$/.exec(lt))) limit = +m[1];
      else throw new Error("Invalid LIMIT clause: '" + lt + "'.");
    }
    const start = Math.min(offset, proj.length);
    const end = limit > 0 ? Math.min(start + limit, proj.length) : proj.length;
    let rows = proj.slice(start, end);
    if (visCount < W) rows = rows.map((r) => r.slice(0, visCount));
    return { headers: outHeaders.slice(0, visCount), rows, total, matched };
  }

  // ------------------------------------------------------------------ filter bar (non-SQL)
  const FILTER_OPS = [
    ['eq', 'Equals'], ['ne', 'Not equals'], ['gt', 'Greater than'], ['ge', 'Greater or equal'], ['lt', 'Less than'], ['le', 'Less or equal'],
    ['between', 'Between'], ['contains', 'Contains'], ['notcontains', 'Does not contain'], ['starts', 'Starts with'], ['ends', 'Ends with'],
    ['empty', 'Is empty'], ['notempty', 'Is not empty'], ['regex', 'Matches regex'], ['notregex', 'Not regex'],
  ];
  function filterNode(col, op, v1, v2) {
    switch (op) {
      case 'eq': return { k: 'CMP', col, op: '=', val: v1 };
      case 'ne': return { k: 'CMP', col, op: '!=', val: v1 };
      case 'gt': return { k: 'CMP', col, op: '>', val: v1 };
      case 'ge': return { k: 'CMP', col, op: '>=', val: v1 };
      case 'lt': return { k: 'CMP', col, op: '<', val: v1 };
      case 'le': return { k: 'CMP', col, op: '<=', val: v1 };
      case 'between': return { k: 'CMP', col, op: 'BETWEEN', val: v1, val2: v2 };
      case 'contains': return { k: 'CMP', col, op: 'CONTAINS', val: v1 };
      case 'notcontains': return { k: 'CMP', col, op: 'CONTAINS', val: v1, neg: true };
      case 'starts': return { k: 'CMP', col, op: 'STARTS', val: v1 };
      case 'ends': return { k: 'CMP', col, op: 'ENDS', val: v1 };
      case 'empty': return { k: 'CMP', col, op: 'NULL' };
      case 'notempty': return { k: 'CMP', col, op: 'NULL', neg: true };
      case 'regex': return { k: 'CMP', col, op: 'REGEXP', val: v1 };
      case 'notregex': return { k: 'CMP', col, op: 'REGEXP', val: v1, neg: true };
    }
    return null;
  }

  // view = { sql, fcol, fop, fv1, fv2, cs, sortCol, sortDir, top }
  function applyView(table, view) {
    let cur = { headers: table.headers, rows: table.rows, total: table.rows.length, matched: table.rows.length };
    if (view.sql && view.sql.trim()) {
      const r = runSql(table, view.sql, !!view.cs);
      cur = { headers: r.headers, rows: r.rows, total: table.rows.length, matched: r.matched };
    }
    if (view.fop && view.fop !== 'none') {
      const needsVal = !['empty', 'notempty'].includes(view.fop);
      if (!(needsVal && (view.fv1 === undefined || view.fv1 === '')) && !(view.fop === 'between' && (view.fv2 === undefined || view.fv2 === ''))) {
        const col = view.fcol && view.fcol !== '(Any column)' ? view.fcol : '*';
        const node = filterNode(col, view.fop, view.fv1 || '', view.fv2 || '');
        const test = compileAst(node, cur.headers, !!view.cs);
        const rows = [];
        for (const r of cur.rows) if (test(r)) rows.push(r);
        cur = { headers: cur.headers, rows, total: cur.total, matched: rows.length };
      }
    }
    if (view.sortCol) {
      const idx = cur.headers.findIndex((h) => h === view.sortCol);
      if (idx >= 0) cur = { headers: cur.headers, rows: sortRows(cur.rows, [{ idx, dir: view.sortDir === 'desc' ? 'desc' : 'asc' }]), total: cur.total, matched: cur.matched };
    }
    if (view.top && view.top > 0 && cur.rows.length > view.top) cur = { headers: cur.headers, rows: cur.rows.slice(0, view.top), total: cur.total, matched: cur.matched };
    return cur;
  }

  // ------------------------------------------------------------------ cleaning
  const CLEAN_MODES = [
    ['unwrap', 'Unwrap ="value"  ->  value'],
    ['regex', 'Regex replace / remove'],
    ['plain', 'Plain text find & replace'],
    ['digits', 'Keep digits only (0-9)'],
    ['letters', 'Keep letters only'],
    ['eqquote', 'Remove = and " characters'],
    ['trim', 'Trim / collapse extra spaces'],
    ['upper', 'UPPER CASE'],
    ['lower', 'lower case'],
    ['title', 'Title Case'],
  ];
  function makeCellTransform(mode, o) {
    o = o || {};
    const ci = !o.cs;
    switch (mode) {
      case 'unwrap': return (v) => { const m = /^\s*=\s*"([\s\S]*)"\s*$/.exec(v); return m ? m[1].replace(/""/g, '"') : v; };
      case 'regex': {
        const re = new RegExp(o.pattern || '(?!)', 'g' + (ci ? 'i' : ''));
        return (v) => v.replace(re, o.replacement || '');
      }
      case 'plain': {
        const find = o.pattern || '';
        if (!find) return (v) => v;
        const re = new RegExp(find.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'), 'g' + (ci ? 'i' : ''));
        return (v) => v.replace(re, () => o.replacement || '');
      }
      case 'digits': return (v) => v.replace(/[^0-9]/g, '');
      case 'letters': return (v) => v.replace(/[^\p{L}]/gu, '');
      case 'eqquote': return (v) => v.replace(/[="]/g, '');
      case 'trim': return (v) => v.replace(/\s+/g, ' ').trim();
      case 'upper': return (v) => v.toUpperCase();
      case 'lower': return (v) => v.toLowerCase();
      case 'title': return (v) => v.toLowerCase().replace(/(^|[\s\-_/(])(\p{L})/gu, (m, a, b) => a + b.toUpperCase());
    }
    throw new Error('Unknown clean mode: ' + mode);
  }
  // returns {changed, previews:[{row, col, before, after}], rows (new array) }
  function cleanTable(table, colIdx, mode, o, apply) {
    const f = makeCellTransform(mode, o);
    let changed = 0;
    const previews = [];
    const out = apply ? new Array(table.rows.length) : null;
    for (let r = 0; r < table.rows.length; r++) {
      const row = table.rows[r];
      let nr = null;
      for (let c = 0; c < row.length; c++) {
        if (colIdx >= 0 && c !== colIdx) continue;
        const before = row[c];
        const after = f(before);
        if (after !== before) {
          changed++;
          if (previews.length < 12) previews.push({ row: r + 1, col: table.headers[c], before, after });
          if (apply) { if (!nr) nr = row.slice(); nr[c] = after; }
        }
      }
      if (apply) out[r] = nr || row;
    }
    return { changed, previews, rows: out };
  }

  Object.assign(E, {
    parseNumber, parseDate, fmtNum, colLetters, resolveCol, decodeBuffer, parseCsv, detectDelimiter, makeTable,
    loadCsvBuffer, toCsv, runSql, applyView, sortRows, detectColType, FILTER_OPS, CLEAN_MODES, cleanTable, stripComments,
  });
  root.CsvEngine = E;
  if (typeof module !== 'undefined' && module.exports) module.exports = E;
})(typeof window !== 'undefined' ? window : globalThis);
