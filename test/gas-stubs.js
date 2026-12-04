/**
 * Minimal in-memory fakes of the Apps Script services Code.gs uses, for local testing with Node.
 * Real Google/Discord behaviour is NOT simulated - only enough to exercise the script's own logic.
 * Unknown methods on sheets/ranges/UI are chainable no-ops (see chain_()).
 */
'use strict';
const fs = require('fs');
const path = require('path');
const vm = require('vm');

const TZ = 'Australia/Adelaide';

// ---- Utilities.formatDate: subset of Java SimpleDateFormat
function formatDate(date, tz, pattern) {
  const p = {};
  new Intl.DateTimeFormat('en-AU', {
    timeZone: tz, year: 'numeric', month: 'numeric', day: 'numeric', hour: 'numeric', minute: 'numeric',
    second: 'numeric', hourCycle: 'h23', weekday: 'long',
  }).formatToParts(date).forEach(x => { p[x.type] = x.value; });
  const M = Number(p.month), H = Number(p.hour);
  const months = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];
  const pad = (n, w) => String(n).padStart(w, '0');
  return pattern.replace(/'[^']*'|y+|M+|d+|E+|H+|h+|m+|s+|a/g, t => {
    if (t[0] === "'") return t.slice(1, -1);
    const n = t.length;
    switch (t[0]) {
      case 'y': return n === 2 ? p.year.slice(-2) : p.year;
      case 'M': return n >= 4 ? months[M - 1] : n === 3 ? months[M - 1].slice(0, 3) : pad(M, n);
      case 'd': return pad(Number(p.day), n);
      case 'E': return n >= 4 ? p.weekday : p.weekday.slice(0, 3);
      case 'H': return pad(H, n);
      case 'h': return pad(H % 12 === 0 ? 12 : H % 12, n);
      case 'm': return pad(Number(p.minute), n);
      case 's': return pad(Number(p.second), n);
      case 'a': return H < 12 ? 'AM' : 'PM';
    }
    return t;
  });
}

/** Proxy that answers any unknown method with a function returning the proxy itself. */
/** A DataValidationBuilder that remembers list / range criteria, strictness and help text, like the real one. */
function newDataValidation_() {
  const st = { type: null, values: [], allowInvalid: true, help: null };
  const b = chain_({
    requireValueInList: (v, show) => { st.type = 'VALUE_IN_LIST'; st.values = [v, show]; return b; },
    requireValueInRange: (r, show) => { st.type = 'VALUE_IN_RANGE'; st.values = [r, show]; return b; },
    setAllowInvalid: x => { st.allowInvalid = x; return b; },
    setHelpText: t => { st.help = t; return b; },
    build: () => ({ getCriteriaType: () => st.type, getCriteriaValues: () => st.values.slice(), getAllowInvalid: () => st.allowInvalid, getHelpText: () => st.help }),
  });
  return b;
}
function chain_(target) {
  const p = new Proxy(target, {
    get(t, k) {
      if (k in t) return t[k];
      if (typeof k === 'symbol' || k === 'then') return undefined;
      return () => p;
    },
  });
  return p;
}

// ---- Spreadsheet fakes
class FakeSheet {
  constructor(ss, name, id) { this.ss = ss; this.name = name; this.id = id; this.data = []; this.maxRows = 1000; this.maxCols = 26; this.notes = {}; this.hidden = false; }
  getName() { return this.name; }
  setName(n) { this.name = n; return this.p; }
  getSheetId() { return this.id; }
  hideSheet() { this.hidden = true; return this.p; }
  showSheet() { this.hidden = false; return this.p; }
  isSheetHidden() { return !!this.hidden; }
  getMaxRows() { return this.maxRows; }
  getMaxColumns() { return this.maxCols; }
  getLastRow() { let l = 0; this.data.forEach((r, i) => { if (r && r.some(v => v !== '' && v !== undefined)) l = i + 1; }); return l; }
  getLastColumn() { let l = 0; this.data.forEach(r => (r || []).forEach((v, j) => { if (v !== '' && v !== undefined) l = Math.max(l, j + 1); })); return l; }
  cell(r, c) { const row = this.data[r - 1]; const v = row ? row[c - 1] : undefined; return v === undefined ? '' : v; }
  put(r, c, v) {
    while (this.data.length < r) this.data.push([]);
    this.data[r - 1][c - 1] = v;
    this.maxRows = Math.max(this.maxRows, r); this.maxCols = Math.max(this.maxCols, c);
  }
  getRange(r, c, nr, nc) {
    if (typeof r === 'string') throw new Error('A1 notation not supported by the fake: ' + r);
    return new FakeRange(this, r, c, nr || 1, nc || 1).p;
  }
  appendRow(vals) { const r = this.getLastRow() + 1; vals.forEach((v, j) => this.put(r, j + 1, v)); return this.p; }
  deleteRow(r) { this.data.splice(r - 1, 1); this.maxRows--; }
  deleteRows(r, n) { this.data.splice(r - 1, n); this.maxRows -= n; }
  deleteColumn(c) { this.data.forEach(row => row && row.splice(c - 1, 1)); }
  moveColumns(range, dest) {   // like Sheets: dest is the column index before the move
    const c = range.getColumn();
    this.data.forEach(row => {
      if (!row) return;
      while (row.length < Math.max(c, dest)) row.push('');
      const v = row.splice(c - 1, 1)[0];
      row.splice(c < dest ? dest - 2 : dest - 1, 0, v);
    });
  }
  insertRowsAfter(after, n) { this.data.splice(after, 0, ...Array.from({ length: n }, () => [])); this.maxRows += n; }
  clear() { this.data = []; return this.p; }
}
class FakeRange {
  constructor(sh, r, c, nr, nc) { Object.assign(this, { sh, r, c, nr, nc }); this.p = chain_(this); }
  getRow() { return this.r; }
  getColumn() { return this.c; }
  getNumRows() { return this.nr; }
  getSheet() { return this.sh.p; }
  getA1Notation() { return 'R' + this.r + 'C' + this.c + ':R' + (this.r + this.nr - 1) + 'C' + (this.c + this.nc - 1); }
  getValues() { return Array.from({ length: this.nr }, (_, i) => Array.from({ length: this.nc }, (_, j) => this.sh.cell(this.r + i, this.c + j))); }
  getValue() { return this.sh.cell(this.r, this.c); }
  setValues(v) { v.forEach((row, i) => row.forEach((x, j) => this.sh.put(this.r + i, this.c + j, x))); return this.p; }
  setValue(x) { for (let i = 0; i < this.nr; i++) for (let j = 0; j < this.nc; j++) this.sh.put(this.r + i, this.c + j, x); return this.p; }
  clear() { for (let i = 0; i < this.nr; i++) for (let j = 0; j < this.nc; j++) if (this.sh.data[this.r + i - 1]) this.sh.data[this.r + i - 1][this.c + j - 1] = ''; return this.p; }
  setNote(n) { this.sh.notes[this.r + ',' + this.c] = n; return this.p; }
  setDataValidation(rule) { this.sh.rules = this.sh.rules || {}; for (let i = 0; i < this.nr; i++) for (let j = 0; j < this.nc; j++) this.sh.rules[(this.r + i) + ',' + (this.c + j)] = rule; return this.p; }
  getDataValidation() { return (this.sh.rules && this.sh.rules[this.r + ',' + this.c]) || null; }
  setBackground(c) { this.sh.bg = this.sh.bg || {}; for (let i = 0; i < this.nr; i++) for (let j = 0; j < this.nc; j++) this.sh.bg[(this.r + i) + ',' + (this.c + j)] = c; return this.p; }
  getBackground() { return (this.sh.bg && this.sh.bg[this.r + ',' + this.c]) || null; }
  insertCheckboxes() { for (let i = 0; i < this.nr; i++) if (this.sh.cell(this.r + i, this.c) === '') this.sh.put(this.r + i, this.c, false); return this.p; }
}
class FakeSpreadsheet {
  constructor(id) { this.id = id || 'SS_TEST_ID'; this.sheets = []; this.active = null; this.nextId = 1; this.tz = null; this.p = chain_(this); this.insertSheet('Sheet1'); }
  getId() { return this.id; }
  getSpreadsheetTimeZone() { return this.tz || TZ; }
  getSheets() { return this.sheets.map(s => s.p); }
  getSheetByName(n) { const s = this.sheets.find(x => x.name === n); return s ? s.p : null; }
  insertSheet(n) { const s = new FakeSheet(this, n, this.nextId++); s.p = chain_(s); this.sheets.push(s); return s.p; }
  deleteSheet(sp) { this.sheets = this.sheets.filter(s => s.p !== sp); }
  getActiveSheet() { return this.active || this.sheets[0].p; }
  setActiveSheet(s) { this.active = s; return s; }
  toast() {}
}

/**
 * Builds a vm context with fakes and loads Code.gs into it.
 * Returns { ctx, ss, fetches, alerts, props, setFetchResponder(fn), select(sheetName,row), answer(buttonName) }.
 */
function loadCodeGs(opts) {
  opts = opts || {};
  const ss = new FakeSpreadsheet();
  if (opts.spreadsheetTz) ss.tz = opts.spreadsheetTz;
  const fetches = [], alerts = [], logs = [];
  const props = {};
  let responder = () => ({ code: 200, body: '{"id":"111111111111111111","channel_id":"222222222222222222"}' });
  let selection = { sheet: null, row: 2 };
  let nextAnswer = 'YES';

  const ui = chain_({
    Button: { YES: 'YES', NO: 'NO', OK: 'OK', CANCEL: 'CANCEL' },
    ButtonSet: { YES_NO: 'YES_NO', OK: 'OK', OK_CANCEL: 'OK_CANCEL' },
    alert: (...a) => { alerts.push(a.length === 1 ? a[0] : a[0] + '\n' + a[1]); return a.length > 2 ? nextAnswer : 'OK'; },
    prompt: () => ({ getSelectedButton: () => nextAnswer, getResponseText: () => opts.promptText || '' }),
  });

  const ctx = {
    console, Date, JSON, Math, Object, Array, String, Number, RegExp, Error, Intl, encodeURIComponent, decodeURIComponent,
    Logger: { log: m => logs.push(String(m)) },
    Session: { getScriptTimeZone: () => TZ, getActiveUser: () => ({ getEmail: () => opts.email || '' }) },
    Utilities: {
      formatDate,
      sleep: () => {},
      getUuid: () => require('crypto').randomUUID(),
      DigestAlgorithm: { MD5: 'md5' },
      Charset: { UTF_8: 'utf8' },
      computeDigest: (alg, text) => Array.from(require('crypto').createHash(alg).update(String(text), 'utf8').digest()),
      base64Encode: bytes => Buffer.from(bytes).toString('base64'),
    },
    PropertiesService: {
      getScriptProperties: () => ({
        getProperty: k => (k in props ? props[k] : null),
        setProperty: (k, v) => { props[k] = String(v); },
        deleteProperty: k => { delete props[k]; },
        getProperties: () => Object.assign({}, props),
      }),
    },
    LockService: { getScriptLock: () => ({ tryLock: () => true, waitLock: () => {}, releaseLock: () => {} }) },
    SpreadsheetApp: chain_({
      getUi: () => ui,
      getActiveSpreadsheet: () => ss.p,
      getActiveSheet: () => (selection.sheet ? ss.getSheetByName(selection.sheet) : ss.getActiveSheet()),
      openById: () => ss.p,
      newDataValidation: () => newDataValidation_(),
      DataValidationCriteria: { VALUE_IN_LIST: 'VALUE_IN_LIST', VALUE_IN_RANGE: 'VALUE_IN_RANGE' },
    }),
    UrlFetchApp: {
      fetch: (url, req) => {
        const rec = { url, method: (req && req.method) || 'get', payload: req && req.payload ? safeJson(req.payload) : null, headers: req && req.headers };
        fetches.push(rec);
        const r = responder(rec) || { code: 200, body: '{}' };
        return { getResponseCode: () => r.code, getContentText: () => r.body || '', getHeaders: () => r.headers || {} };
      },
    },
    ScriptApp: chain_({ getProjectTriggers: () => [] }),
    HtmlService: { createHtmlOutput: h => chain_({ html: h, getContent: () => h }) },
  };
  // patch active range lookup for selectedEvent_()
  const origGetSheetByName = ss.getSheetByName.bind(ss);
  ss.getSheetByName = n => {
    const s = origGetSheetByName(n);
    if (s && selection.sheet === n) s.getActiveRange = () => ({ getRow: () => selection.row });
    return s;
  };

  vm.createContext(ctx);
  const src = fs.readFileSync(path.join(__dirname, '..', 'Code.gs'), 'utf8');
  // top-level const/let are not visible as context properties, so expose the ones tests want
  vm.runInContext(src + '\n;globalThis.__consts = { TAB, EVENT_HEADERS, DROPDOWN_LISTS, DROPDOWN_BANNER, DROPDOWN_NOTE, TASK_HEADERS, TEMPLATE_HEADERS, CONFIG_KEYS, CONFIG_GROUPS, HEADER_NOTES, HELP_LINES, HELP_VERSION };', ctx, { filename: 'Code.gs' });

  return {
    ctx, ss, fetches, alerts, logs, props, consts: ctx.__consts,
    setFetchResponder: fn => { responder = fn; },
    select: (sheet, row) => { selection = { sheet, row }; },
    answer: b => { nextAnswer = b; },
  };
}

function safeJson(x) { try { return JSON.parse(x); } catch (e) { return x; } }

module.exports = { loadCodeGs, formatDate, TZ };
