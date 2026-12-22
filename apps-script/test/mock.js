// Nachgebautes Google Sheet für Tests des Apps Scripts (nur was Code.gs benutzt)
const fs = require('fs');

function colNum(L) { return L.split('').reduce((n, c) => n * 26 + c.charCodeAt(0) - 64, 0); }

class Range {
  constructor(sh, r, c, nr, nc) { Object.assign(this, { sh, r, c, nr, nc }); }
  getSheet() { return this.sh; } getRow() { return this.r; } getColumn() { return this.c; }
  getNumRows() { return this.nr; } getNumColumns() { return this.nc; }
  getValues() {
    const o = [];
    for (let i = 0; i < this.nr; i++) { const row = []; for (let j = 0; j < this.nc; j++) row.push(this.sh.get(this.r + i, this.c + j)); o.push(row); }
    return o;
  }
  getValue() { return this.sh.get(this.r, this.c); }
  setValue(v) { return this.setValues([[v]]); }
  setValues(v) {
    if (v.length !== this.nr || v.some(r => r.length !== this.nc)) throw new Error('setValues: Größe passt nicht ' + v.length + 'x' + v[0].length + ' vs ' + this.nr + 'x' + this.nc);
    v.forEach((row, i) => row.forEach((x, j) => {
      if (typeof x === 'string' && x[0] === '=') throw new Error('Formel geschrieben: ' + x);
      if (typeof x === 'string' && x[0] === "'") x = x.slice(1);
      const rule = this.sh.valid[(this.c + j)];
      if (rule && this.r + i > 1 && x !== '' && rule.indexOf(String(x)) < 0) throw new Error('Datenvalidierung verletzt: ' + x + ' in Spalte ' + (this.c + j) + ' von ' + this.sh.n);
      this.sh.set(this.r + i, this.c + j, x);
    }));
    return this;
  }
  clearContent() { for (let i = 0; i < this.nr; i++) for (let j = 0; j < this.nc; j++) this.sh.set(this.r + i, this.c + j, ''); return this; }
  clearDataValidations() { for (let j = 0; j < this.nc; j++) delete this.sh.valid[this.c + j]; return this; }
  setDataValidation(rule) { for (let j = 0; j < this.nc; j++) { if (rule) this.sh.valid[this.c + j] = rule._list; else delete this.sh.valid[this.c + j]; } return this; }
  setNumberFormat() { return this; } setNote() { return this; } setFontWeight() { return this; } setBackground() { return this; } setFontColor() { return this; }
  protect() { const p = new Prot(this.sh); this.sh.prot.push(p); p.type = 'RANGE'; return p; }
  setFormula() { throw new Error('setFormula benutzt'); }
}
class Prot { constructor(sh) { this.sh = sh; this.desc = ''; this.type = 'SHEET'; }
  setDescription(d) { this.desc = d; return this; } getDescription() { return this.desc; } setWarningOnly(w) { this.warn = w; return this; } setUnprotectedRanges(r) { this.unprot = r; return this; }
  remove() { this.sh.prot = this.sh.prot.filter(p => p !== this); } }
class Sheet {
  constructor(n) { this.n = n; this.d = []; this.valid = {}; this.prot = []; this.hidden = []; }
  getName() { return this.n; } setName(n) { this.n = n; return this; }
  get(r, c) { const row = this.d[r - 1]; const v = row ? row[c - 1] : undefined; return v === undefined || v === null ? '' : v; }
  set(r, c, v) { (this.d[r - 1] = this.d[r - 1] || [])[c - 1] = v; }
  getRange(a, b, c, d) {
    if (typeof a === 'string') {
      const m = a.match(/^([A-Z]+)(\d*)(?::([A-Z]+)(\d*))?$/);
      const c1 = colNum(m[1]), r1 = +m[2] || 1, c2 = m[3] ? colNum(m[3]) : c1, r2 = m[4] ? +m[4] : (m[3] ? this.getMaxRows() : r1);
      return new Range(this, r1, c1, r2 - r1 + 1, c2 - c1 + 1);
    }
    return new Range(this, a, b, c || 1, d || 1);
  }
  getLastRow() { let l = 0; this.d.forEach((r, i) => { if (r && r.some(x => x !== '' && x != null)) l = i + 1; }); return l; }
  getLastColumn() { let l = 0; this.d.forEach(r => { if (r) r.forEach((x, j) => { if (x !== '' && x != null) l = Math.max(l, j + 1); }); }); return l; }
  getMaxRows() { return Math.max(1000, this.d.length); } getMaxColumns() { return 26; }
  getDataRange() { return new Range(this, 1, 1, Math.max(1, this.getLastRow()), Math.max(1, this.getLastColumn())); }
  clearContents() { this.d = []; return this; }
  deleteRow(i) { this.d.splice(i - 1, 1); }
  hideColumns(c) { this.hidden.push(c); } setFrozenRows() {} setConditionalFormatRules() {}
  getProtections(t) { return this.prot.filter(p => p.type === t); }
  protect() { const p = new Prot(this); this.prot.push(p); return p; }
}

function makeEnv(codeFile) {
  let sheets = [new Sheet('Tabelle1')];
  const ss = {
    getSheetByName: n => sheets.find(s => s.n === n) || null,
    insertSheet: n => { const s = new Sheet(n); sheets.push(s); return s; },
    getSheets: () => sheets.slice(),
    deleteSheet: s => { sheets = sheets.filter(x => x !== s); },
    _active: null, setActiveSheet(s) { this._active = s; },
    moveActiveSheet(i) { sheets = sheets.filter(x => x !== this._active); sheets.splice(i - 1, 0, this._active); },
    getUrl: () => 'https://docs.google.com/spreadsheets/d/test'
  };
  const rule = () => { const b = { _list: null, requireValueInList(l) { b._list = l; return b; }, setAllowInvalid() { return b; }, build() { return { _list: b._list }; } }; return b; };
  const cf = () => { const b = new Proxy({}, { get: (t, k) => k === 'build' ? () => ({}) : () => b }); return b; };
  const mails = [], props = {}, fail = { mail: false };
  let uuid = 0;
  const g = {
    SpreadsheetApp: { getActiveSpreadsheet: () => ss, getActive: () => ss, newDataValidation: rule, newConditionalFormatRule: cf,
      flush() {}, ProtectionType: { SHEET: 'SHEET', RANGE: 'RANGE' }, getUi: () => ({ createMenu: () => ({ addItem() { return this; }, addToUi() {} }) }) },
    LockService: { getScriptLock: () => ({ waitLock() {}, tryLock: () => true, releaseLock() {} }) },
    PropertiesService: { getScriptProperties: () => ({ getProperty: k => k in props ? props[k] : null, setProperty(k, v) { props[k] = v; }, deleteProperty(k) { delete props[k]; },
      getKeys: () => Object.keys(props), getProperties: () => Object.assign({}, props) }) },
    Utilities: { formatDate: () => '10.12.2026 22:00', getUuid: () => ('00000000' + (++uuid).toString(16)).slice(-8) + '-aaaa-bbbb-cccc-dddddddddddd' },
    ContentService: { createTextOutput: t => ({ setMimeType: () => JSON.parse(t) }), MimeType: {} },
    MailApp: { sendEmail: m => { if (fail.mail) throw new Error('Mail-Kontingent'); mails.push(m); } },
    console
  };
  const code = fs.readFileSync(codeFile || __dirname + '/../Code.gs', 'utf8');
  const api = new Function(...Object.keys(g), code + '\nreturn { setup, doPost, doGet, onEdit, neuBerechnen, refresh_, normPhone_, HEAD, SH, nachholen: typeof nachholen === "function" ? nachholen : null };')(...Object.values(g));
  return { ss, api, mails, props, fail, sheets: () => sheets };
}

function table(sheet) {
  if (!sheet || sheet.getLastRow() < 1) return [];
  const v = sheet.getRange(1, 1, sheet.getLastRow(), Math.max(1, sheet.getLastColumn())).getValues();
  return v.slice(1).filter(r => r.some(x => x !== '')).map(r => Object.fromEntries(v[0].map((h, i) => [h, r[i]])));
}

module.exports = { makeEnv, table };
