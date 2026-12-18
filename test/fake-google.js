// Minimal in-memory stand-ins for SpreadsheetApp, MailApp, ScriptApp and Charts:
// just enough of the real API for Code.gs to run unchanged under Node.
const fs = require('fs');
const path = require('path');
const vm = require('vm');

function a1ToRowCol(a1) {
  const m = a1.match(/^([A-Z]+)(\d+)$/);
  let col = 0;
  for (const ch of m[1]) col = col * 26 + (ch.charCodeAt(0) - 64);
  return [Number(m[2]), col];
}

class FakeRange {
  constructor(sheet, row, col, rows, cols) { Object.assign(this, { sheet, row, col, rows, cols }); }
  cells(fn) { for (let r = 0; r < this.rows; r++) for (let c = 0; c < this.cols; c++) fn(this.row + r, this.col + c, r, c); }
  getValues() { const out = []; this.cells((R, C, r, c) => { (out[r] = out[r] || [])[c] = this.sheet.get(R, C); }); return out; }
  setValues(v) {
    if (v.length !== this.rows || v.some((row) => row.length !== this.cols)) throw new Error(`setValues: data ${v.length}x${v[0].length} does not match range ${this.rows}x${this.cols}`);
    this.cells((R, C, r, c) => this.sheet.set(R, C, v[r][c])); return this;
  }
  setValue(v) { this.sheet.set(this.row, this.col, v); return this; }
  fmt(key, val) { this.cells((R, C) => { this.sheet.formats[`${R},${C}`] = { ...(this.sheet.formats[`${R},${C}`] || {}), [key]: val }; }); return this; }
  setNumberFormat(f) { return this.fmt('numberFormat', f); }
  setFontWeight(w) { return this.fmt('fontWeight', w); }
  setBackground(b) { return this.fmt('background', b); }
  setFontSize(s) { return this.fmt('fontSize', s); }
  setFontColor(c) { return this.fmt('fontColor', c); }
  setFontColors(m) { this.cells((R, C, r, c) => { this.sheet.formats[`${R},${C}`] = { ...(this.sheet.formats[`${R},${C}`] || {}), fontColor: m[r][c] }; }); return this; }
}

class FakeSheet {
  constructor(name, values) { this.name = name; this.data = []; this.formats = {}; this.charts = []; (values || []).forEach((r, i) => r.forEach((v, j) => this.set(i + 1, j + 1, v))); }
  get(r, c) { return (this.data[r - 1] && this.data[r - 1][c - 1] !== undefined) ? this.data[r - 1][c - 1] : ''; }
  set(r, c, v) { (this.data[r - 1] = this.data[r - 1] || [])[c - 1] = v; }
  getName() { return this.name; }
  getRange(a, b, c, d) {
    if (typeof a === 'string') { const [r, col] = a1ToRowCol(a); return new FakeRange(this, r, col, 1, 1); }
    return new FakeRange(this, a, b, c || 1, d || 1);
  }
  getDataRange() {
    const rows = this.data.length;
    const cols = Math.max(0, ...this.data.map((r) => (r ? r.length : 0)));
    return new FakeRange(this, 1, 1, Math.max(rows, 1), Math.max(cols, 1));
  }
  clear() { this.data = []; this.formats = {}; return this; }
  getCharts() { return this.charts.slice(); }
  removeChart(c) { this.charts = this.charts.filter((x) => x !== c); }
  insertChart(c) { this.charts.push(c); }
  newChart() {
    const spec = { ranges: [], options: {} };
    const b = {
      setChartType(t) { spec.type = t; return b; },
      addRange(r) { spec.ranges.push(r); return b; },
      setPosition(r, c) { spec.position = [r, c]; return b; },
      setOption(k, v) { spec.options[k] = v; return b; },
      build() { return spec; },
    };
    return b;
  }
  autoResizeColumns() { return this; }
  // Test helper: the displayed table as plain rows.
  rowsAt(row, col, nCols) {
    const out = [];
    for (let r = row; this.get(r, col) !== ''; r++) out.push(Array.from({ length: nCols }, (_, i) => this.get(r, col + i)));
    return out;
  }
}

function loadCsv(file) {
  const text = fs.readFileSync(file, 'utf8').trim();
  return text.split('\n').map((line) => {
    const out = []; let cur = ''; let q = false;
    for (const ch of line) {
      if (q) { if (ch === '"') q = false; else cur += ch; } else if (ch === '"') q = true; else if (ch === ',') { out.push(cur); cur = ''; } else cur += ch;
    }
    out.push(cur);
    // Sheets turns numeric cells into numbers.
    return out.map((v) => (v !== '' && !isNaN(Number(v)) ? Number(v) : v));
  });
}

function makeEnvironment(ordersValues, settingsValues) {
  const sheets = {};
  if (ordersValues) sheets.Orders = new FakeSheet('Orders', ordersValues);
  if (settingsValues) sheets.Settings = new FakeSheet('Settings', settingsValues);
  const sent = [];
  let triggers = [];
  const ss = {
    getSheetByName: (n) => sheets[n] || null,
    insertSheet: (n) => (sheets[n] = new FakeSheet(n)),
    getUrl: () => 'https://docs.google.com/spreadsheets/d/demo',
  };
  const context = {
    SpreadsheetApp: { getActiveSpreadsheet: () => ss, getUi: () => ({ createMenu: () => { const m = { addItem: () => m, addSeparator: () => m, addToUi: () => m }; return m; } }) },
    MailApp: { sendEmail: (msg) => sent.push(msg) },
    Charts: { ChartType: { COLUMN: 'COLUMN' } },
    ScriptApp: {
      newTrigger: (fn) => { const t = { fn }; const b = { timeBased: () => b, everyDays: (n) => { t.everyDays = n; return b; }, atHour: (h) => { t.hour = h; return b; }, create: () => { const tr = { getHandlerFunction: () => t.fn, spec: t }; triggers.push(tr); return tr; } }; return b; },
      getProjectTriggers: () => triggers.slice(),
      deleteTrigger: (tr) => { triggers = triggers.filter((x) => x !== tr); },
    },
    console,
  };
  vm.createContext(context);
  for (const f of ['report.gs', 'Code.gs']) {
    vm.runInContext(fs.readFileSync(path.join(__dirname, '..', 'src', f), 'utf8'), context, { filename: f });
  }
  return { context, sheets, sent, triggers: () => triggers };
}

module.exports = { makeEnvironment, loadCsv, FakeSheet };
