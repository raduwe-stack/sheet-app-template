// Version 1.1.2 - a small stand-in for Google Apps Script, so the code can be tested on a computer or in a browser page
(function (g) {
  const parts = (d, z) => { const o = {}; new Intl.DateTimeFormat('en-GB', { timeZone: z, year: 'numeric', month: '2-digit', day: '2-digit', hour: '2-digit', minute: '2-digit', second: '2-digit', hourCycle: 'h23' }).formatToParts(d).forEach(p => { o[p.type] = p.value; }); return o; };
  let NOW = null, id = 0, COPIES = [];
  const newId = p => p + String(++id).padStart(30, '0');
  const fmt = (d, z, f) => { const o = parts(d, z); return f.replace('yyyy', o.year).replace('MM', o.month).replace('dd', o.day).replace('HH', o.hour).replace('mm', o.minute).replace('ss', o.second); };
  const midnight = (iso, z) => { const u = new Date(iso + 'T00:00:00Z'), o = parts(u, z), off = Date.UTC(o.year, o.month - 1, o.day, o.hour, o.minute, o.second) - u; return new Date(u - off); };
  class Range {
    constructor(s, r, c, n, m) { if (r < 1 || c < 1 || n < 1 || m < 1 || r + n - 1 > s.R || c + m - 1 > s.C) throw new Error('The coordinates of the range are outside the dimensions of the sheet. ' + [s.name, r, c, n, m, s.R, s.C]); Object.assign(this, { s, r, c, n, m }); }
    each(f) { for (let i = 0; i < this.n; i++) for (let j = 0; j < this.m; j++) f(this.r + i, this.c + j, i, j); return this; }
    getValues() { return Array.from({ length: this.n }, (_, i) => Array.from({ length: this.m }, (_, j) => { const v = this.s.cell(this.r + i, this.c + j).v; return v === undefined ? '' : v; })); }
    getValue() { return this.getValues()[0][0]; }
    getDisplayValues() { return this.getValues().map(r => r.map(v => v instanceof Date ? fmt(v, this.s.ss.tz, 'dd/MM/yyyy') : String(v))); }
    getDisplayValue() { return this.getDisplayValues()[0][0]; }
    setValues(a) { if (a.length !== this.n || a.some(r => r.length !== this.m)) throw new Error('The data does not match the range: ' + a.length + 'x' + a[0].length + ' / ' + this.n + 'x' + this.m); return this.each((r, c, i, j) => this.s.put(r, c, a[i][j])); }
    setValue(v) { return this.each((r, c) => this.s.put(r, c, v)); }
    setNumberFormat(f) { return this.each((r, c) => { this.s.cell(r, c, 1).f = f; }); }
    setNumberFormats(a) { return this.each((r, c, i, j) => { this.s.cell(r, c, 1).f = a[i][j]; }); }
    setDataValidation(d) { return this.each((r, c) => { this.s.cell(r, c, 1).d = d; }); }
    clearDataValidations() { return this.each((r, c) => { this.s.cell(r, c, 1).d = null; }); }
    clearContent() { return this.each((r, c) => { this.s.cell(r, c, 1).v = undefined; }); }
    protect() { return { setDescription() { return this; }, setWarningOnly() { return this; } }; }
    getSheet() { return this.s; } getRow() { return this.r; } getColumn() { return this.c; } getNumRows() { return this.n; } getNumColumns() { return this.m; } getLastRow() { return this.r + this.n - 1; }
  }
  ['setFontWeight', 'setBackground', 'setFontColor'].forEach(k => { Range.prototype[k] = function () { return this; }; });
  class Sheet {
    constructor(ss, name) { this.ss = ss; this.name = name; this.R = 200; this.C = 26; this.rows = []; this.frozen = 0; }
    cell(r, c, make) { const a = this.rows[r] || (make ? this.rows[r] = [] : null); return a ? a[c] || (make ? a[c] = {} : {}) : {}; }
    put(r, c, v) {
      const x = this.cell(r, c, 1);
      if (v === null || v === undefined || v === '') { x.v = undefined; return; }
      if (typeof v === 'string') {
        if (v[0] === '=') throw new Error('A formula was written: ' + v);
        if (v[0] === "'") v = v.slice(1);
        else if (x.f !== '@') { const m = v.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/); if (/^[+-]?\d+(\.\d+)?$/.test(v)) v = Number(v); else if (m) v = midnight(m[3] + '-' + m[2].padStart(2, 0) + '-' + m[1].padStart(2, 0), this.ss.tz); else if (/^[+\-]/.test(v)) throw new Error('A formula was written: ' + v); }
      }
      if (x.d && !x.d.allow && !x.d.list.includes(String(v))) throw new Error('The data you entered in ' + this.name + ' ' + r + ',' + c + ' violates the data validation rules: ' + v);
      if (typeof v === 'string' && v.length > 50000) throw new Error('Your input contains more than the maximum of 50000 characters in a single cell.');
      x.v = v;
    }
    getRange(a, b, n, m) { if (typeof a === 'string') { const [x, y] = a.split(':').map(s => s.charCodeAt(0) - 64); return new Range(this, 1, x, this.R, y - x + 1); } return new Range(this, a, b, n === undefined ? 1 : n, m === undefined ? 1 : m); }
    getLastRow() { for (let i = this.rows.length - 1; i > 0; i--) if (this.rows[i] && this.rows[i].some(x => x && x.v !== undefined)) return i; return 0; }
    getLastColumn() { let m = 0; this.rows.forEach(r => r && r.forEach((x, i) => { if (x && x.v !== undefined) m = Math.max(m, i); })); return m; }
    getDataRange() { return this.getRange(1, 1, Math.max(1, this.getLastRow()), Math.max(1, this.getLastColumn())); }
    getMaxRows() { return this.R; } getMaxColumns() { return this.C; }
    insertRowsAfter(r, n) { const f = (this.rows[r] || []).map(x => x && { f: x.f, d: x.d }); if (!this.rows[r]) this.rows[r] = []; for (let i = 0; i < n; i++) this.rows.splice(r + 1, 0, f.map(x => x && { ...x })); this.R += n; }
    insertColumnAfter() { this.C++; } insertColumnsAfter(c, n) { this.C += n; }
    deleteRows(r, n) { if (this.R - n <= this.frozen) throw new Error('It is not possible to delete all the non-frozen rows.'); this.rows.splice(r, n); this.R -= n; }
    getName() { return this.name; } setName(n) { if (this.ss.sheets.some(x => x !== this && x.name.toLowerCase() === n.toLowerCase())) throw new Error('A sheet with the name already exists'); this.name = n; return this; }
    setFrozenRows(n) { this.frozen = n; } setColumnWidth() {} hideSheet() {} getSheetId() { return 1; }
  }
  class SS {
    constructor(name) { this.name = name; this.id = newId('S'); this.tz = 'America/New_York'; this.sheets = [new Sheet(this, 'Sheet1')]; }
    getId() { return this.id; } getUrl() { return 'https://docs.google.com/spreadsheets/d/' + this.id; }
    getSheetByName(n) { return this.sheets.find(s => s.name.toLowerCase() === String(n).toLowerCase()) || null; } getSheets() { return this.sheets.slice(); }
    insertSheet(n, i) { if (this.getSheetByName(n)) throw new Error('A sheet with the name "' + n + '" already exists'); if (i > this.sheets.length) throw new Error('Sheet index out of range'); const s = new Sheet(this, n); this.sheets.splice(i === undefined ? this.sheets.length : i, 0, s); return s; }
    deleteSheet(s) { this.sheets = this.sheets.filter(x => x !== s); } setSpreadsheetLocale() {} setSpreadsheetTimeZone(z) { this.tz = z; }
  }
  const books = {}, props = {}, cache = {}, files = {}, folders = {};
  let triggers = [], locked = false;
  class File { constructor(n, b, f) { Object.assign(this, { n, b, f, id: newId('F'), t: Date.now() + id, x: false }); files[this.id] = this; } getName() { return this.n; } getUrl() { return 'https://drive.google.com/file/d/' + this.id; } getBlob() { return this.b; } setTrashed(v) { this.x = v; } getDateCreated() { return this.t; } getId() { return this.id; } makeCopy(n, f) { const c = new File(n, this.b, f); COPIES.push({ name: n, rows: this.ss ? this.ss.sheets.map(s => s.name + ':' + s.getLastRow()) : [] }); return c; } }
  const iter = a => ({ hasNext: () => a.length > 0, next: () => a.shift() });
  class Folder { constructor(n) { this.n = n; this.id = newId('D'); folders[this.id] = this; } getId() { return this.id; } isTrashed() { return false; } own() { return Object.values(files).filter(f => f.f === this && !f.x); } getFiles() { return iter(this.own()); } getFilesByName(n) { return iter(this.own().filter(f => f.n === n)); } createFile(b) { return new File(b.n, b, this); } }
  const blob = (h, n, type) => ({ h, n, getAs() { return this; }, setName(x) { this.n = x; return this; }, getBytes: () => Array.from(unescape(encodeURIComponent('%PDF-1.4 ' + h))).map(c => c.charCodeAt(0)), getContentType: () => type || 'application/pdf' });
  g.SpreadsheetApp = { create: n => { const s = new SS(n); books[s.id] = s; const f = new File(n, null, null); delete files[f.id]; f.id = s.id; f.ss = s; files[s.id] = f; return s; }, openById: i => { if (!books[i]) throw new Error('Requested entity was not found.'); return books[i]; }, flush() {},
    newDataValidation() { const d = { list: null, allow: true }; return { requireValueInList(l) { if (!l.length) throw new Error('empty list'); d.list = l; return this; }, setAllowInvalid(v) { d.allow = v; return this; }, build: () => d }; } };
  g.PropertiesService = { getScriptProperties: () => ({ getProperty: k => k in props ? props[k] : null, setProperty: (k, v) => { props[k] = String(v); } }) };
  g.CacheService = { getScriptCache: () => ({ get: k => k in cache ? cache[k] : null, put: (k, v) => { if (v.length > 100000) throw new Error('Argument too large: value'); cache[k] = v; }, remove: k => { delete cache[k]; } }) };
  g.LockService = { getScriptLock: () => { let h = false; return { tryLock: () => { if (locked && !h) return !!LockService.own; locked = h = LockService.own = true; return true; }, releaseLock: () => { locked = h = LockService.own = false; } }; } };
  g.Utilities = { formatDate: (d, z, f) => fmt(d, z, f), parseDate: (s, z) => midnight(s, z), base64Encode: b => (typeof btoa === 'function' ? btoa(b.map(c => String.fromCharCode(c)).join('')) : '') };
  g.ScriptApp = { getProjectTriggers: () => triggers.slice(), deleteTrigger: t => { triggers = triggers.filter(x => x !== t); }, newTrigger: h => { const t = { h, getHandlerFunction: () => h }, b = { forSpreadsheet: () => b, onEdit: () => b, timeBased: () => b, everyDays: () => b, atHour: () => b, create: () => { triggers.push(t); return t; } }; return b; } };
  g.DriveApp = { createFolder: n => new Folder(n), getFolderById: i => { if (!folders[i]) throw new Error('not found'); return folders[i]; }, getFileById: i => { if (!files[i]) throw new Error('not found'); return files[i]; } };
  g.HtmlService = { createHtmlOutput: h => ({ getBlob: () => blob(h) }) };
  g.Session = { getActiveUser: () => ({ getEmail: () => g.VISITOR ? '' : 'owner@example.com' }), getEffectiveUser: () => ({ getEmail: () => 'owner@example.com' }) };
  g.Logger = { log: s => { g.LOGS = (g.LOGS || []).concat(s); } };
  // helpers for the tests
  const RealDate = Date;
  g.MOCK = { props, cache, files, books, copies: COPIES, triggers: () => triggers.map(t => t.h), ss: () => books[props.SS_ID], clearCache: () => Object.keys(cache).forEach(k => delete cache[k]),
    setNow(iso) { if (!iso) { g.Date = RealDate; return; } NOW = new RealDate(iso).getTime(); g.Date = class extends RealDate { constructor(...a) { if (a.length) super(...a); else super(NOW); } static now() { return NOW; } }; } };
})(typeof globalThis !== 'undefined' ? globalThis : window);
