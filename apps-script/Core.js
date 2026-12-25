/** Version 1.1.2 - Core: schema (Settings, Tables, Fields tabs), records, history. The same for every package. */

// ---------- API ----------
// who may call what: view = every approved device, edit = devices allowed to edit, master = master devices only
const API = {
  load: ['view', function () { return load_(); }],
  history: ['view', function () { return getHistory_(); }],
  save: ['edit', function (p) { return save_(p); }],
  remove: ['edit', function (p) { return remove_(p); }],
  flow: ['edit', function (p) { return flowAct_(p); }],
  report: ['edit', function (p) { return makeReport_(p); }],
  saveSettings: ['master', function (p) { return saveSettings_(p); }],
  applySchema: ['master', function () { return applyFromApp_(); }],
  devices: ['master', function () { return getDevices_(); }],
  setDevice: ['master', function (p) { return setDevice_(p); }],
  accessLog: ['master', function () { return getAccessLog_(); }],
  archivePreview: ['master', function (p) { return archivePreview_(p); }],
  archiveRun: ['master', function (p) { return archiveRun_(p); }],
  sampleLoad: ['master', function () { return sampleLoad_(); }],
  sampleRemove: ['master', function () { return sampleRemove_(); }]
};
function api_(b) {
  try {
    const ss = ss_();
    if (b.fn === 'register') return { ok: true, data: register_(ss, b.did, b.arg, b.kind), me: meOut_() };
    if (!Object.prototype.hasOwnProperty.call(API, b.fn)) return { ok: false, error: tr('Unknown request') };
    const no = checkAccess_(ss, b, API[b.fn][0]);
    if (no) return no;
    return { ok: true, data: API[b.fn][1](b.arg && typeof b.arg === 'object' ? b.arg : {}), me: meOut_() };
  } catch (err) {
    return { ok: false, error: String(err && err.message ? err.message : err), me: meOut_() };
  }
}

// ---------- Small helpers ----------
let LOCKED = false;
function lock_(f) {
  const l = LockService.getScriptLock();
  if (!l.tryLock(20000)) throw new Error(tr('The app is busy. Please try again in a moment.'));
  LOCKED = true;
  try { return f(); } finally { LOCKED = false; try { SpreadsheetApp.flush(); } catch (err) {} l.releaseLock(); }
}
function cacheGet_(k) { try { const s = CacheService.getScriptCache().get(k); return s ? JSON.parse(s) : null; } catch (err) { return null; } }
function cachePut_(k, o, sec) { try { CacheService.getScriptCache().put(k, JSON.stringify(o), sec); } catch (err) {} }
function cacheDrop_(k) { try { CacheService.getScriptCache().remove(k); } catch (err) {} }
// text that starts with = + - @ could become a formula: a leading apostrophe keeps it as plain text in Google Sheets
function safe_(x) { x = String(x === undefined || x === null ? '' : x); return /^[=+\-@']/.test(x) ? "'" + x : x; }
function unsafe_(x) { return String(x).replace(/^'(?=[=+\-@'])/, ''); }
function same_(a, b) { return String(a).trim().toLowerCase() === String(b).trim().toLowerCase(); }
function yes_(v) { return v === true || /^(yes|y|true|1|ya)$/i.test(String(v).trim()); }
function tz_() { return settings_().timeZone; }
function now_() { return Utilities.formatDate(new Date(), tz_(), 'yyyy-MM-dd HH:mm:ss'); }
function today_() { return Utilities.formatDate(new Date(), tz_(), 'yyyy-MM-dd'); }
function dayNo_(iso) { const p = String(iso).split('-'); return Math.round(Date.UTC(+p[0], +p[1] - 1, +p[2]) / 86400000); }
function addDays_(iso, n) { return new Date((dayNo_(iso) + Number(n)) * 86400000).toISOString().slice(0, 10); }
function isDate_(s) { return /^\d{4}-\d{2}-\d{2}$/.test(s) && !isNaN(Date.parse(s + 'T00:00:00Z')) && addDays_(s, 0) === s; }
function toNum_(v) {
  if (typeof v === 'number') return v;
  const s = String(v).trim();
  return s !== '' && isFinite(s) ? Number(s) : NaN;
}
function hash_(s) { let h = 5381; for (let i = 0; i < s.length; i++) h = (h * 33 ^ s.charCodeAt(i)) >>> 0; return h.toString(36); }
function by_(list, key) { return list.filter(function (x) { return x.key === key; })[0] || null; }
function room_(sh, row) { const m = sh.getMaxRows(); if (row > m) sh.insertRowsAfter(m, Math.max(100, row - m)); }

// ---------- The three setup tabs ----------
const TAB_SET = 'Settings', TAB_TAB = 'Tables', TAB_FLD = 'Fields', TAB_HIS = 'History', TAB_DEV = 'Devices', TAB_ACC = 'Access log', TAB_SYS = '_System';
const HDR_SET = ['Setting', 'Value', 'What it does', 'Key (do not edit)'];
const HDR_TAB = ['Table', 'Icon', 'Type', 'Code prefix', 'Key (do not edit)'];
const HDR_FLD = ['Table', 'Field', 'Type', 'Required', 'Options / Refers to', 'Show in list', 'Private', 'Key (do not edit)'];
const TYPES = ['Text', 'Long text', 'Number', 'Date', 'Choice', 'Reference'];
const ICONS = ['book', 'users', 'loan', 'box', 'tag', 'list', 'tool', 'cart', 'money', 'calendar', 'note', 'truck'];
const CODE = 'Code'; // heading of the first column in every data tab
const CORE_SETTINGS = [
  ['appName', 'App name', '', '', 'Shown at the top of the app and in the browser tab.'],
  ['businessName', 'Business name', '', '', 'Printed at the top of PDF reports.'],
  ['logo', 'Logo', '', '', 'Optional. Paste the Google Drive link of a PNG or JPG image. Printed on PDF reports.'],
  ['theme', 'Theme', 'Terracotta', 'Terracotta, Walnut, Ink', 'Colors of the app and the PDF reports.'],
  ['currency', 'Currency symbol', 'Rp', '', 'Shown in front of amounts.'],
  ['numberStyle', 'Number style', 'Comma', 'Comma, Dot', 'How large numbers are written. Comma = 1,000. Dot = 1.000.'],
  ['timeZone', 'Time zone', 'Asia/Jakarta', '', 'For example Asia/Jakarta, Asia/Makassar or Europe/London.'],
  ['newDevices', 'New devices', 'Wait for approval', 'Wait for approval, View only', 'What a new device can do before a master looks at it. "View only" lets anyone with the link see your data, except private fields.'],
  ['dailyBackup', 'Daily backup', 'Off', 'On, Off', 'Copies the spreadsheet every night and keeps the last 14 copies.']
];
function optList_(s) {
  return String(s || '').split(/[,\n]/).map(function (x) { return x.trim(); }).filter(String);
}
function settingRows_() {
  const p = pack_();
  return CORE_SETTINGS.map(function (r) {
    r = r.slice();
    if (r[0] === 'appName') r[2] = p.name;
    if (r[0] === 'theme') r[2] = p.theme;
    return r;
  }).concat(p.settings || []);
}
function head_(sh, H) {
  sh.getRange(1, 1, 1, H.length).setValues([H]).setFontWeight('bold').setBackground('#96452A').setFontColor('#FFFFFF');
  sh.setFrozenRows(1);
}
function greyKey_(sh, col) {
  sh.getRange(1, col, sh.getMaxRows(), 1).setFontColor('#B0A8A2');
  sh.getRange(1, col).setBackground('#EFEAE6');
  sh.setColumnWidth(col, 120);
  try { sh.getRange(1, col, sh.getMaxRows(), 1).protect().setDescription('Keys link your data to the app').setWarningOnly(true); } catch (err) {}
}
function dropdown_(sh, col, list, strict) {
  sh.getRange(2, col, sh.getMaxRows() - 1, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(list, true).setAllowInvalid(!strict).build());
}
// creates every tab that is missing and adds settings that are new in this version; never changes what is there
function prepareSheets_(ss) {
  const p = pack_();
  let sh = ss.getSheetByName(TAB_SET);
  if (!sh) {
    sh = ss.insertSheet(TAB_SET, 0);
    sh.getRange('A:D').setNumberFormat('@');
    head_(sh, HDR_SET); greyKey_(sh, 4);
    sh.setColumnWidth(1, 170); sh.setColumnWidth(2, 220); sh.setColumnWidth(3, 480);
  }
  const have = {};
  sh.getDataRange().getValues().forEach(function (r) { have[String(r[3])] = 1; });
  settingRows_().forEach(function (r) {
    if (have[r[0]]) return;
    const n = sh.getLastRow() + 1;
    sh.getRange(n, 1, 1, 4).setValues([[r[1], safe_(r[2]), r[4], r[0]]]);
    if (r[3]) sh.getRange(n, 2).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(optList_(r[3]), true).setAllowInvalid(false).build());
  });
  if (!ss.getSheetByName(TAB_TAB)) {
    sh = ss.insertSheet(TAB_TAB, 1);
    sh.getRange('A:E').setNumberFormat('@');
    head_(sh, HDR_TAB); greyKey_(sh, 5);
    sh.getRange(2, 1, p.tables.length, 5).setValues(p.tables.map(function (t) { return [t[1], t[2], t[3], safe_(t[4]), t[0]]; }));
    dropdown_(sh, 2, ICONS); dropdown_(sh, 3, ['List', 'Transactions'], true);
  }
  if (!ss.getSheetByName(TAB_FLD)) {
    sh = ss.insertSheet(TAB_FLD, 2);
    sh.getRange('A:H').setNumberFormat('@');
    head_(sh, HDR_FLD); greyKey_(sh, 8);
    const name = {};
    p.tables.forEach(function (t) { name[t[0]] = t[1]; });
    sh.getRange(2, 1, p.fields.length, 8).setValues(p.fields.map(function (f) { return [name[f[0]], f[2], f[3], f[4], f[5], f[6], f[7], f[1]]; }));
    dropdown_(sh, 3, TYPES.concat('Automatic'), true); dropdown_(sh, 4, ['Yes', 'No'], true); dropdown_(sh, 6, ['Yes', 'No'], true); dropdown_(sh, 7, ['Yes', 'No'], true);
    sh.setColumnWidth(5, 300);
  }
  hisSheet_(ss); devSheet_(ss); accSheet_(ss);
  if (!ss.getSheetByName(TAB_SYS)) {
    sh = ss.insertSheet(TAB_SYS);
    sh.getRange('A:A').setNumberFormat('@');
    sh.getRange(1, 1, 3, 1).setValues([['Used by the app. Do not edit.'], [''], ['']]);
    sh.hideSheet();
  }
}
// row 2 = the applied schema, row 3 = codes of loaded sample data. One cell holds up to 50,000 characters, so long text uses more columns.
function sysRead_(row) {
  const sh = ss_().getSheetByName(TAB_SYS);
  if (!sh) return null;
  const s = sh.getRange(row, 1, 1, sh.getLastColumn()).getValues()[0].map(function (x) { return String(x); }).join('');
  try { return s ? JSON.parse(s) : null; } catch (err) { return null; }
}
function sysWrite_(row, o) {
  const sh = ss_().getSheetByName(TAB_SYS), s = o ? JSON.stringify(o) : '', c = [];
  for (let i = 0; i < s.length; i += 40000) c.push(s.substr(i, 40000));
  sh.getRange(row, 1, 1, sh.getMaxColumns()).clearContent();
  if (c.length > sh.getMaxColumns()) sh.insertColumnsAfter(sh.getMaxColumns(), c.length - sh.getMaxColumns());
  if (c.length) sh.getRange(row, 1, 1, c.length).setNumberFormat('@').setValues([c]);
}

// ---------- Settings ----------
let SET_C = null;
function settings_(fresh) {
  if (SET_C && !fresh) return SET_C;
  const c = fresh ? null : cacheGet_('settings');
  if (c) return (SET_C = c);
  const raw = {}, out = {}, sh = ss_().getSheetByName(TAB_SET);
  if (sh) sh.getDataRange().getValues().forEach(function (r) { raw[String(r[3])] = r[1]; });
  settingRows_().forEach(function (r) { // a wrong value never breaks the app: the default is used instead
    let v = raw[r[0]] === undefined ? r[2] : unsafe_(raw[r[0]]).trim();
    if (typeof r[2] === 'number') { v = toNum_(v); if (isNaN(v) || v < 0) v = r[2]; }
    else if (r[3] && optList_(r[3]).indexOf(v) < 0) v = r[2];
    out[r[0]] = v;
  });
  if (!out.appName) out.appName = pack_().name;
  if (!zoneOk_(out.timeZone)) out.timeZone = 'Asia/Jakarta';
  cachePut_('settings', out, 300);
  return (SET_C = out);
}
function zoneOk_(z) { try { new Intl.DateTimeFormat('en', { timeZone: z }); return /^[A-Za-z]+\/[A-Za-z_\/\-]+$|^(GMT|UTC)$/.test(z); } catch (err) { return false; } }
function saveSettings_(p) {
  return lock_(function () {
    const ss = ss_(), sh = ss.getSheetByName(TAB_SET), old = settings_(true), v = p.values || {}, log = [];
    const rows = sh.getDataRange().getValues(), todo = [];
    settingRows_().forEach(function (r) {
      const k = r[0];
      if (!Object.prototype.hasOwnProperty.call(v, k)) return;
      let x = String(v[k] === null ? '' : v[k]).trim();
      if (x.length > 300) throw new Error(tr('{0} is too long', r[1]));
      if (typeof r[2] === 'number') {
        const n = toNum_(x);
        if (isNaN(n) || n < 0) throw new Error(tr('{0} must be a number, 0 or higher', r[1]));
        if (k === 'loanDays' && (n < 1 || n > 3650 || n % 1)) throw new Error(tr('{0} must be a whole number of days, 1 or more', r[1]));
        x = String(n);
      } else if (r[3] && optList_(r[3]).indexOf(x) < 0) throw new Error(tr('Choose a value for {0}', r[1]));
      if (k === 'appName' && !x) throw new Error(tr('{0} is required', r[1]));
      if (k === 'timeZone' && !zoneOk_(x)) throw new Error(tr('Unknown time zone: {0}', x));
      if (String(old[k]) === x) return;
      for (let i = 1; i < rows.length; i++) if (String(rows[i][3]) === k) { todo.push([i + 1, x]); log.push(r[1] + ': ' + (old[k] === '' ? '-' : old[k]) + ' > ' + (x || '-')); }
    });
    todo.forEach(function (t) { sh.getRange(t[0], 2).setValue(safe_(t[1])); });
    cacheDrop_('settings');
    const s = settings_(true);
    if (s.timeZone !== old.timeZone) ss.setSpreadsheetTimeZone(s.timeZone);
    if (s.dailyBackup !== old.dailyBackup) setBackup_(s.dailyBackup === 'On');
    if (log.length) log_('Settings changed', '', log.join('; '));
    return load_();
  });
}

// ---------- Schema: read the Tables and Fields tabs, check them, then apply ----------
let SCH_C = null;
function schema_() {
  if (SCH_C) return SCH_C;
  SCH_C = cacheGet_('schema') || sysRead_(2);
  if (!SCH_C) throw new Error(tr('This app is not set up yet. The owner needs to run setup() in the Apps Script editor.'));
  cachePut_('schema', SCH_C, 600);
  return SCH_C;
}
function table_(key) { const t = by_(schema_().tables, String(key)); if (!t) throw new Error(tr('Table not found')); return t; }
function slug_(name, used) {
  const w = String(name).replace(/[^A-Za-z0-9 ]/g, '').trim().split(/\s+/).filter(String);
  let b = w.map(function (x, i) { return i ? x[0].toUpperCase() + x.slice(1).toLowerCase() : x.toLowerCase(); }).join('') || 'field';
  if (/^\d|^(code|constructor|prototype)$/.test(b)) b = 'f' + b;
  let k = b, n = 2;
  while (used[k]) k = b + n++;
  return k;
}
function buildSchema_(ss, old) {
  const err = [], tSh = ss.getSheetByName(TAB_TAB), fSh = ss.getSheetByName(TAB_FLD), p = pack_();
  if (!tSh || !fSh) throw new Error(tr('The tabs "Tables" and "Fields" must exist. Run setup() again to create a missing one.'));
  const txt = function (x) { return unsafe_(x === null || x === undefined ? '' : x).trim(); };
  const tR = tSh.getDataRange().getValues().slice(1), fR = fSh.getDataRange().getValues().slice(1);
  const tables = [], tKeys = {}, reserved = [TAB_SET, TAB_TAB, TAB_FLD, TAB_HIS, TAB_DEV, TAB_ACC, TAB_SYS];
  // existing keys first, so a new row never takes the key of an old one
  tR.forEach(function (r) { const k = txt(r[4]); if (k && !tKeys[k]) { tKeys[k] = 1; r.k = k; } });
  tR.forEach(function (r, i) {
    const name = txt(r[0]);
    if (!name) { if (txt(r[1]) || txt(r[3]) || txt(r[4])) err.push(tr('Tables row {0}: the table name is empty', i + 2)); return; }
    if (!r.k) { r.k = slug_(name, tKeys); tKeys[r.k] = 1; }
    if (name.length > 40 || /[\[\]:*?\/\\']/.test(name)) err.push(tr('Tables row {0}: "{1}" is not a valid name (up to 40 characters, without [ ] : * ? / \\ \')', i + 2, name));
    if (reserved.some(function (x) { return same_(x, name); })) err.push(tr('Tables row {0}: the name "{1}" is used by the app. Choose another name.', i + 2, name));
    if (tables.some(function (t) { return same_(t.name, name); })) err.push(tr('Tables row {0}: the name "{1}" is used twice', i + 2, name));
    const type = txt(r[2]) || 'List', prefix = txt(r[3]);
    if (['List', 'Transactions'].indexOf(type) < 0) err.push(tr('Tables row {0}: the type must be List or Transactions', i + 2));
    if (!/^[A-Za-z0-9._\-]{0,10}$/.test(prefix)) err.push(tr('Tables row {0}: the code prefix can only use letters, numbers, dots and dashes (up to 10)', i + 2));
    tables.push({ key: r.k, name: name, icon: ICONS.indexOf(txt(r[1])) >= 0 ? txt(r[1]) : 'list', type: type, prefix: prefix, fields: [], row: i + 2 });
  });
  // a table can be found by its new name, or by its old name when it was renamed only in the Tables tab
  const find = function (n) {
    const a = tables.filter(function (t) { return same_(t.name, n); })[0];
    if (a || !old) return a || null;
    const o = old.tables.filter(function (t) { return same_(t.name, n); })[0];
    return o ? by_(tables, o.key) : null;
  };
  const fKeys = {}, fix = [];
  fR.forEach(function (r) {
    const t = find(txt(r[0])), k = txt(r[7]);
    if (!t) return;
    fKeys[t.key] = fKeys[t.key] || {};
    if (k && !fKeys[t.key][k]) { fKeys[t.key][k] = 1; r.k = k; }
  });
  fR.forEach(function (r, i) {
    const n = i + 2, tn = txt(r[0]), name = txt(r[1]), type = txt(r[2]) || 'Text', opt = txt(r[4]);
    if (!tn && !name) return;
    if (!name) return err.push(tr('Fields row {0}: the field name is empty', n));
    const t = find(tn);
    if (!t) return err.push(tr('Fields row {0}: there is no table called "{1}"', n, tn));
    if (!r.k) { r.k = slug_(name, fKeys[t.key]); fKeys[t.key][r.k] = 1; }
    const pf = p.fields.filter(function (x) { return x[0] === t.key && x[1] === r.k; })[0];
    if (name.length > 40 || same_(name, CODE)) err.push(tr('Fields row {0}: "{1}" cannot be used as a field name', n, name));
    if (t.fields.some(function (f) { return same_(f.name, name); })) err.push(tr('Fields row {0}: {1} already has a field called "{2}"', n, t.name, name));
    const f = { key: r.k, name: name, type: type, req: yes_(r[3]), list: yes_(r[5]), priv: yes_(r[6]), pack: !!pf };
    if (pf && pf[3] !== type) err.push(tr('Fields row {0}: "{1}" is needed by the app, so its type must stay {2}', n, name, pf[3]));
    if (!pf && TYPES.indexOf(type) < 0) err.push(tr('Fields row {0}: the type must be one of {1}', n, TYPES.join(', ')));
    if (type === 'Choice') {
      f.opts = optList_(opt);
      if (!f.opts.length) err.push(tr('Fields row {0}: write the options for "{1}", separated by commas', n, name));
      if (pf && r.k === (p.flow || {}).paid) f.opts = ['Yes', 'No'];
    }
    if (type === 'Reference') {
      const to = find(opt);
      if (!to) err.push(tr('Fields row {0}: "{1}" must refer to a table. There is no table called "{2}".', n, name, opt));
      else {
        f.ref = to.key;
        const want = pf && p.tables.filter(function (x) { return x[1] === pf[5]; })[0];
        if (want && want[0] !== to.key) err.push(tr('Fields row {0}: "{1}" is needed by the app, so it must keep its table', n, name));
      }
    }
    t.fields.push(f);
    fix.push([n, t, f]);
  });
  tables.forEach(function (t) { if (!t.fields.length) err.push(tr('Table "{0}" has no fields. Add at least one row in the Fields tab.', t.name)); });
  p.tables.forEach(function (x) { if (!by_(tables, x[0])) err.push(tr('The table "{0}" is needed by the app. Put its row back in the Tables tab (key: {1}).', x[1], x[0])); });
  p.fields.forEach(function (x) {
    const t = by_(tables, x[0]);
    if (t && !by_(t.fields, x[1])) err.push(tr('The field "{0}" in {1} is needed by the app. Put its row back in the Fields tab (key: {2}).', x[2], t.name, x[1]));
  });
  return { schema: { tables: tables }, err: err, fix: fix };
}
function applySchema_(ss) {
  const old = sysRead_(2), b = buildSchema_(ss, old), log = [];
  if (b.err.length) throw new Error(tr('Nothing was changed. Please fix this first:') + '\n- ' + b.err.slice(0, 8).join('\n- '));
  // check every existing tab before touching anything
  b.schema.tables.forEach(function (t) {
    const o = old && by_(old.tables, t.key), sh = o && ss.getSheetByName(o.name);
    if (o && !sh) throw new Error(tr('The tab "{0}" is missing. Rename it back, then try again.', o.name));
    if (sh) {
      const h = headers_(sh);
      o.fields.forEach(function (f) { if (by_(t.fields, f.key) && h[f.name.toLowerCase()] === undefined) throw new Error(tr('The column "{0}" is missing in the tab "{1}". Put its heading back, then try again. To rename a column, use the Fields tab.', f.name, o.name)); });
      if (h[CODE.toLowerCase()] === undefined) throw new Error(tr('The column "{0}" is missing in the tab "{1}". Put its heading back, then try again. To rename a column, use the Fields tab.', CODE, o.name));
    }
    if (!same_((o || {}).name || '', t.name)) {
      const clash = ss.getSheetByName(t.name);
      if (clash && old && old.tables.some(function (x) { return x.key !== t.key && same_(x.name, t.name) && by_(b.schema.tables, x.key); })) throw new Error(tr('The name "{0}" is still used by another table. Rename them one at a time.', t.name));
      if (clash && o) throw new Error(tr('A tab called "{0}" already exists. Choose another name.', t.name));
    }
  });
  b.schema.tables.forEach(function (t, i) {
    const o = old && by_(old.tables, t.key);
    let sh = o ? ss.getSheetByName(o.name) : ss.getSheetByName(t.name);
    if (!sh) {
      sh = ss.insertSheet(t.name, 3 + i);
      sh.getRange(1, 1, sh.getMaxRows(), 1).setNumberFormat('@');
      head_(sh, [CODE]);
      log.push(tr('table {0} added', t.name));
    } else if (sh.getName() !== t.name) { sh.setName(t.name); log.push(o.name + ' > ' + t.name); }
    if (headers_(sh)[CODE.toLowerCase()] === undefined) throw new Error(tr('A tab called "{0}" already exists. Choose another name.', t.name));
    t.fields.forEach(function (f) {
      const of = o && by_(o.fields, f.key), h = headers_(sh);
      let c = of ? h[of.name.toLowerCase()] : h[f.name.toLowerCase()];
      if (of && of.name !== f.name) {
        if (!same_(of.name, f.name) && h[f.name.toLowerCase()] !== undefined) throw new Error(tr('The tab "{0}" already has a column called "{1}". Choose another name.', t.name, f.name));
        sh.getRange(1, c).setValue(f.name); log.push(t.name + ': ' + of.name + ' > ' + f.name);
      }
      if (c === undefined) {
        c = sh.getLastColumn() + 1;
        if (c > sh.getMaxColumns()) sh.insertColumnAfter(sh.getMaxColumns());
        sh.getRange(1, c).setValue(f.name).setFontWeight('bold').setBackground('#96452A').setFontColor('#FFFFFF');
        if (o) log.push(tr('{0}: field {1} added', t.name, f.name));
      }
      if (!of || of.type !== f.type) sh.getRange(2, c, sh.getMaxRows() - 1, 1).setNumberFormat(format_(f));
      if (!of || JSON.stringify(of.opts) !== JSON.stringify(f.opts) || of.type !== f.type) {
        const rg = sh.getRange(2, c, sh.getMaxRows() - 1, 1);
        if (f.type === 'Choice') rg.setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(f.opts, true).setAllowInvalid(true).build());
        else if (of) rg.clearDataValidations();
      }
    });
    if (o) o.fields.forEach(function (f) { if (!by_(t.fields, f.key)) log.push(tr('{0}: field {1} hidden, data kept', t.name, f.name)); });
  });
  if (old) old.tables.forEach(function (t) { if (!by_(b.schema.tables, t.key)) log.push(tr('table {0} hidden, data kept', t.name)); });
  // write keys and current names back, so the tabs always match the app
  const tSh = ss.getSheetByName(TAB_TAB), fSh = ss.getSheetByName(TAB_FLD);
  b.schema.tables.forEach(function (t) { tSh.getRange(t.row, 5).setValue(t.key); delete t.row; });
  b.fix.forEach(function (x) {
    fSh.getRange(x[0], 1).setValue(x[1].name);
    fSh.getRange(x[0], 8).setValue(x[2].key);
    if (x[2].ref) fSh.getRange(x[0], 5).setValue(by_(b.schema.tables, x[2].ref).name);
  });
  sysWrite_(2, b.schema);
  cacheDrop_('schema');
  SCH_C = b.schema;
  return log;
}
function applyFromApp_() {
  return lock_(function () {
    cacheDrop_('settings');
    const old = settings_(true), log = applySchema_(ss_());
    ss_().setSpreadsheetTimeZone(old.timeZone);
    setBackup_(old.dailyBackup === 'On');
    if (log.length) log_('Tables and fields changed', '', log.join('; '));
    const d = load_();
    d.applied = log;
    return d;
  });
}
function format_(f) { return f.type === 'Date' ? 'dd/mm/yyyy' : f.type === 'Number' || f.type === 'Automatic' ? 'General' : '@'; }
function headers_(sh) {
  const h = {}, n = sh.getLastColumn();
  if (n) sh.getRange(1, 1, 1, n).getValues()[0].forEach(function (x, i) { x = String(x).trim().toLowerCase(); if (x && h[x] === undefined) h[x] = i + 1; });
  return h;
}

// ---------- Reading records ----------
let DATE_C = {};
function cell_(v, f, z) {
  if (Object.prototype.toString.call(v) === '[object Date]') {
    const k = v.getTime();
    return DATE_C[k] || (DATE_C[k] = Utilities.formatDate(v, z, 'yyyy-MM-dd'));
  }
  if (v === null || v === undefined || v === '') return '';
  if (f.type === 'Number' || f.type === 'Automatic') { const n = toNum_(v); return isNaN(n) ? String(v) : n; }
  v = unsafe_(v);
  if (f.type === 'Date') { // a date typed as text, such as 5/1/2027
    const m = v.trim().match(/^(\d{1,2})[\/.\-](\d{1,2})[\/.\-](\d{4})$/);
    if (m) { const iso = m[3] + '-' + m[2].padStart(2, '0') + '-' + m[1].padStart(2, '0'); if (isDate_(iso)) return iso; }
  }
  return v;
}
function read_(t) {
  const sh = ss_().getSheetByName(t.name);
  if (!sh) throw new Error(tr('The tab "{0}" is missing. Rename it back, then try again.', t.name));
  const vals = sh.getDataRange().getValues(), h = headers_(sh), z = tz_();
  const cols = [{ key: 'code', name: CODE, type: 'Text' }].concat(t.fields).map(function (f) {
    const c = h[f.name.toLowerCase()];
    if (c === undefined) throw new Error(tr('The column "{0}" is missing in the tab "{1}". Put its heading back, then try again. To rename a column, use the Fields tab.', f.name, t.name));
    return [f, c];
  });
  const rows = [];
  for (let i = 1; i < vals.length; i++) {
    const r = { _r: i + 1 };
    let any = false;
    cols.forEach(function (c) { const v = cell_(vals[i][c[1] - 1], c[0], z); r[c[0].key] = v; if (v !== '' && c[0].type !== 'Automatic') any = true; });
    if (!any) continue;
    r.code = String(r.code).trim();
    r._v = sig_(t, r);
    rows.push(r);
  }
  return { sh: sh, h: h, rows: rows, t: t };
}
// fingerprint of a record, to notice when somebody else changed it in the meantime
function sig_(t, r) { return hash_(t.fields.filter(function (f) { return f.type !== 'Automatic'; }).map(function (f) { return String(r[f.key]); }).join('\u0001')); }
function readAll_() { const D = {}; schema_().tables.forEach(function (t) { D[t.key] = read_(t); }); return D; }
function get_(T, code) { const c = String(code); return T.rows.filter(function (r) { return r.code === c; })[0] || null; }

// ---------- Writing records ----------
function put_(f, v) {
  if (v === '' || v === null || v === undefined) return '';
  if (f.type === 'Date') return Utilities.parseDate(v, tz_(), 'yyyy-MM-dd');
  if (typeof v === 'number') return v;
  return safe_(v);
}
function nextCode_(T, n) {
  const pre = T.t.prefix, k = 'SEQ_' + T.t.key;
  let max = Number(prop_(k)) || 0;
  T.rows.forEach(function (r) { if (r.code.indexOf(pre) === 0 && /^\d{1,9}$/.test(r.code.slice(pre.length))) max = Math.max(max, Number(r.code.slice(pre.length))); });
  const out = [];
  for (let i = 1; i <= n; i++) out.push(pre + String(max + i).padStart(3, '0'));
  setProp_(k, max + n); // numbers are never used again, even after a record is deleted or archived
  return out;
}
function insert_(T, recs) {
  if (!recs.length) return;
  const w = T.sh.getLastColumn(), row = T.sh.getLastRow() + 1, all = [{ key: 'code', name: CODE, type: 'Text' }].concat(T.t.fields);
  const vals = [], fm = [], base = [];
  for (let i = 0; i < w; i++) base.push('General');
  all.forEach(function (f) { base[T.h[f.name.toLowerCase()] - 1] = format_(f); });
  recs.forEach(function (r) {
    T.t.fields.forEach(function (f) { if (r[f.key] === undefined) r[f.key] = ''; });
    const v = [];
    for (let i = 0; i < w; i++) v.push('');
    all.forEach(function (f) { v[T.h[f.name.toLowerCase()] - 1] = put_(f, r[f.key]); });
    vals.push(v); fm.push(base);
  });
  room_(T.sh, row + recs.length - 1);
  T.sh.getRange(row, 1, recs.length, w).setNumberFormats(fm).setValues(vals);
  recs.forEach(function (r, i) { r._r = row + i; r._v = sig_(T.t, r); T.rows.push(r); });
}
function update_(T, rec, ch) { // writes only the changed cells, so extra columns and formulas of the owner stay untouched
  Object.keys(ch).forEach(function (k) {
    const f = k === 'code' ? { key: 'code', name: CODE, type: 'Text' } : by_(T.t.fields, k);
    T.sh.getRange(rec._r, T.h[f.name.toLowerCase()]).setNumberFormat(format_(f)).setValue(put_(f, ch[k]));
    rec[k] = ch[k];
  });
  rec._v = sig_(T.t, rec);
}
function deleteRows_(T, rows) { // from the bottom up, neighbours together
  const s = rows.map(function (r) { return r._r; }).sort(function (a, b) { return b - a; });
  for (let i = 0; i < s.length;) {
    let n = 1;
    while (i + n < s.length && s[i + n] === s[i] - n) n++;
    const first = s[i + n - 1];
    if (T.sh.getMaxRows() - n < 2) T.sh.insertRowsAfter(T.sh.getMaxRows(), 10); // a tab must keep at least one row below the heading
    T.sh.deleteRows(first, n);
    i += n;
  }
  const gone = {};
  rows.forEach(function (r) { gone[r._r] = 1; });
  T.rows = T.rows.filter(function (r) { return !gone[r._r]; });
}
function check_(t, f, v, old, D) {
  v = v === null || v === undefined ? '' : v;
  if (typeof v === 'string') v = f.type === 'Long text' ? v.replace(/\r/g, '').trim() : v.replace(/\s+/g, ' ').trim();
  if (v === '') { if (f.req) throw new Error(tr('{0} is required', f.name)); return ''; }
  if (old !== undefined && v === old) return v; // an older value may stay, even if the options changed
  if (f.type === 'Number') {
    const n = toNum_(v);
    if (isNaN(n) || Math.abs(n) > 1e15) throw new Error(tr('{0} must be a number', f.name));
    return n;
  }
  v = String(v);
  if (f.type === 'Date') { if (!isDate_(v)) throw new Error(tr('{0} must be a valid date', f.name)); return v; }
  if (f.type === 'Choice') { if (f.opts.indexOf(v) < 0) throw new Error(tr('Choose a value for {0}', f.name)); return v; }
  if (f.type === 'Reference') { if (!get_(D[f.ref], v)) throw new Error(tr('{0} was not found. It may have been deleted.', f.name)); return v; }
  if (v.length > (f.type === 'Long text' ? 5000 : 300)) throw new Error(tr('{0} is too long', f.name));
  return v;
}
function label_(t, r) { return r ? String(r[t.fields[0].key] || r.code) : ''; }
function show_(f, v, D) {
  if (v === '' || v === undefined) return '-';
  if (f.type === 'Reference') { const r = get_(D[f.ref], v); return r && D[f.ref].t.fields[0].type !== 'Reference' ? label_(D[f.ref].t, r) : String(v); }
  if (f.type === 'Date') return dm_(v);
  return String(v).slice(0, 120);
}
function dm_(iso) { return isDate_(String(iso)) ? String(iso).split('-').reverse().join('/') : String(iso); }
function name_(t, r, D) { return r.code + ' ' + show_(t.fields[0], r[t.fields[0].key], D); }
function checkSame_(T, code, v) {
  const r = get_(T, code);
  if (!r) throw new Error(tr('This record no longer exists. The list has been refreshed.'));
  if (v !== r._v) throw new Error(tr('Someone else just changed this record. Close it, look again, then repeat your change.'));
  return r;
}
function save_(p) {
  return lock_(function () {
    const D = readAll_(), t = table_(p.t), T = D[t.key], v = p.values || {}, fl = flow_();
    const rec = p.code ? checkSame_(T, p.code, p.v) : null, ch = {}, log = [];
    if (fl && fl.c.table === t.key && !rec) throw new Error(tr('Unknown request'));
    const shut = rec ? fl ? fl.shut(t.key) : [] : [];
    t.fields.forEach(function (f) {
      if (f.type === 'Automatic' || shut.indexOf(f.key) >= 0) return;
      if (!Object.prototype.hasOwnProperty.call(v, f.key) && rec) return;
      const n = check_(t, f, v[f.key], rec ? rec[f.key] : undefined, D);
      if (rec && String(n) === String(rec[f.key])) return;
      ch[f.key] = n;
      if (rec) log.push(f.priv ? tr('{0} changed', f.name) : f.name + ': ' + show_(f, rec[f.key], D) + ' > ' + show_(f, n, D));
    });
    if (fl) fl.beforeSave(t.key, rec, ch, D);
    if (rec) {
      if (log.length) { const n0 = name_(t, rec, D); update_(T, rec, ch); log_('Edit', t.name + ' ' + n0, log.join('; ')); }
    } else {
      let code = String(v.code || '').trim();
      if (code) {
        if (!/^[A-Za-z0-9._\/\-]{1,30}$/.test(code)) throw new Error(tr('The code can only use letters, numbers, dots, slashes and dashes (up to 30)'));
        if (T.rows.some(function (r) { return same_(r.code, code); })) throw new Error(tr('The code {0} is already used', code));
      } else code = nextCode_(T, 1)[0];
      ch.code = code;
      insert_(T, [ch]);
      log_('Add', t.name + ' ' + name_(t, ch, D), '');
    }
    return load_(D);
  });
}
function usedBy_(tKey, code, D) {
  const out = [];
  schema_().tables.forEach(function (t) {
    t.fields.forEach(function (f) {
      if (f.type !== 'Reference' || f.ref !== tKey) return;
      const n = D[t.key].rows.filter(function (r) { return String(r[f.key]) === code; }).length;
      if (n) out.push(n + ' ' + t.name);
    });
  });
  return out;
}
function remove_(p) {
  return lock_(function () {
    const D = readAll_(), t = table_(p.t), T = D[t.key], rec = checkSame_(T, p.code, p.v), u = usedBy_(t.key, rec.code, D);
    if (u.length) throw new Error(tr('{0} cannot be deleted because it is used in: {1}', label_(t, rec), u.join(', ')));
    const n = name_(t, rec, D), info = t.fields.filter(function (f) { return !f.priv && rec[f.key] !== ''; }).map(function (f) { return f.name + ': ' + show_(f, rec[f.key], D); }).join('; ');
    deleteRows_(T, [rec]);
    log_('Delete', t.name + ' ' + n, info);
    return load_(); // rows moved up, so read again
  });
}

// ---------- Loading everything the page needs ----------
function load_(D) {
  D = D || readAll_();
  const fl = flow_(), full = !ME || ME.master || ME.edit, s = settings_();
  if (fl) fl.derive(D);
  tidy_(D);
  const out = { tables: [], data: {}, today: today_(), warn: [], sample: !!sysRead_(3) };
  schema_().tables.forEach(function (t) {
    const hide = {};
    t.fields.forEach(function (f) { if (f.priv && !full) hide[f.key] = 1; });
    out.tables.push({ key: t.key, name: t.name, icon: t.icon, type: t.type, prefix: t.prefix, fields: t.fields.filter(function (f) { return !hide[f.key]; }) });
    const seen = {};
    out.data[t.key] = D[t.key].rows.map(function (r) {
      const o = {}, c = r.code.toLowerCase();
      if (seen[c]) out.warn.push(tr('The code {0} appears twice in {1}. Change one of them in the spreadsheet.', r.code, t.name));
      seen[c] = 1;
      Object.keys(r).forEach(function (k) { if (k !== '_r' && !hide[k] && r[k] !== '') o[k] = r[k]; });
      return o;
    });
  });
  out.warn = ME && ME.master ? out.warn.slice(0, 3) : [];
  out.settings = {};
  settingRows_().forEach(function (r) { if (r[0] !== 'logo' || (ME && ME.master)) out.settings[r[0]] = s[r[0]]; });
  if (fl) out.flow = fl.c;
  if (ME && ME.master) {
    out.form = settingRows_().map(function (r) { return { key: r[0], name: r[1], num: typeof r[2] === 'number', opts: r[3] ? optList_(r[3]) : null, help: r[4] }; });
    out.url = ss_().getUrl();
    out.waiting = devList_(ss_()).filter(function (d) { return d.wait; }).length;
  }
  return out;
}
// Rows pasted straight into the spreadsheet get a code, and automatic columns there are kept up to date.
function tidy_(D) {
  const jobs = [];
  schema_().tables.forEach(function (t) {
    const T = D[t.key], none = T.rows.filter(function (r) { return !r.code; });
    if (none.length) jobs.push(function () { const c = nextCode_(T, none.length); none.forEach(function (r, i) { r.code = c[i]; }); column_(T, 'code', none); });
    t.fields.filter(function (f) { return f.type === 'Automatic'; }).forEach(function (f) {
      const diff = T.rows.filter(function (r) { return r._auto && String(r._auto[f.key]) !== String(r[f.key]); });
      if (diff.length) jobs.push(function () { diff.forEach(function (r) { r[f.key] = r._auto[f.key]; }); column_(T, f.key, diff); });
    });
  });
  if (jobs.length) {
    // the page only gets here without a lock when it just reads. Then another device may be writing: read again next time instead.
    const l = LockService.getScriptLock(), had = LOCKED;
    if (had || l.tryLock(3000)) {
      try {
        const mark = function (T) { return JSON.stringify(T.rows.map(function (r) { return [r._r, r._v]; })); };
        const moved = !had && schema_().tables.some(function (t) { return mark(read_(t)) !== mark(D[t.key]); });
        if (!moved) jobs.forEach(function (j) { j(); });
      } finally { if (!had) { SpreadsheetApp.flush(); l.releaseLock(); } }
    }
  }
  schema_().tables.forEach(function (t) {
    D[t.key].rows = D[t.key].rows.filter(function (r) { return r.code; });
    D[t.key].rows.forEach(function (r) { if (r._auto) { Object.keys(r._auto).forEach(function (k) { r[k] = r._auto[k]; }); delete r._auto; } });
  });
}
function column_(T, key, recs) { // writes one column for many rows, in blocks of neighbouring rows
  const f = key === 'code' ? { name: CODE, type: 'Text' } : by_(T.t.fields, key), c = T.h[f.name.toLowerCase()];
  const s = recs.slice().sort(function (a, b) { return a._r - b._r; });
  for (let i = 0; i < s.length;) {
    let n = 1;
    while (i + n < s.length && s[i + n]._r === s[i]._r + n) n++;
    T.sh.getRange(s[i]._r, c, n, 1).setValues(s.slice(i, i + n).map(function (r) { return [put_(f, r[key])]; }));
    i += n;
  }
}

// ---------- Sample data ----------
function sampleLoad_() {
  return lock_(function () {
    const D = readAll_(), p = pack_(), done = {};
    if (sysRead_(3)) throw new Error(tr('Sample data is already loaded'));
    if (p.tables.some(function (t) { return D[t[0]].rows.length; })) throw new Error(tr('Sample data can only be loaded while the app is still empty'));
    p.tables.forEach(function (x) {
      const T = D[x[0]], list = p.sample[x[0]] || [], isFlow = p.flow && p.flow.table === x[0];
      const keys = p.fields.filter(function (f) { return f[0] === x[0]; }).map(function (f) { return f[1]; }), codes = nextCode_(T, list.length);
      const recs = isFlow ? flow_().sample(list, done, codes) : list.map(function (v, i) { const r = { code: codes[i] }; v.forEach(function (y, j) { r[keys[j]] = y; }); return r; });
      insert_(T, recs);
      done[x[0]] = codes;
    });
    sysWrite_(3, done);
    log_('Sample data loaded', '', '');
    return load_();
  });
}
function sampleRemove_() {
  return lock_(function () {
    const D = readAll_(), S = sysRead_(3);
    if (!S) throw new Error(tr('There is no sample data'));
    const is = function (k, c) { return (S[k] || []).indexOf(c) >= 0; };
    schema_().tables.forEach(function (t) {
      t.fields.filter(function (f) { return f.type === 'Reference'; }).forEach(function (f) {
        const real = D[t.key].rows.filter(function (r) { return !is(t.key, r.code) && is(f.ref, String(r[f.key])); })[0];
        if (real) throw new Error(tr('{0} {1} is your own record but uses sample data. Delete it first.', t.name, real.code));
      });
    });
    Object.keys(S).forEach(function (k) { if (D[k]) deleteRows_(D[k], D[k].rows.filter(function (r) { return is(k, r.code); })); });
    sysWrite_(3, null);
    log_('Sample data removed', '', '');
    return load_();
  });
}

// ---------- History ----------
function logSheet_(ss, name, H) {
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, sh.getMaxRows(), H.length).setNumberFormat('@');
    head_(sh, H);
  }
  return sh;
}
function logRow_(sh, vals) {
  const row = sh.getLastRow() + 1;
  room_(sh, row);
  sh.getRange(row, 1, 1, vals.length).setNumberFormat('@').setValues([vals.map(function (x) { return safe_(String(x).slice(0, 2000)); })]);
}
function hisSheet_(ss) { return logSheet_(ss, TAB_HIS, ['Time', 'Action', 'Record', 'Details', 'Device']); }
function log_(action, rec, detail, dev) {
  try { logRow_(hisSheet_(ss_()), [now_(), action, rec, detail, dev || (ME ? devLabel_(ME) : 'Owner')]); } catch (err) {}
  if (ME && !ME.master) accLog_(ME, action, rec);
}
function lastRows_(sh, w, max) {
  if (!sh || sh.getLastRow() < 2) return [];
  const n = Math.min(max, sh.getLastRow() - 1);
  return sh.getRange(sh.getLastRow() - n + 1, 1, n, w).getDisplayValues().reverse().map(function (r) { return r.map(unsafe_); });
}
function getHistory_() { return lastRows_(ss_().getSheetByName(TAB_HIS), 5, 500); }

// Runs when somebody edits the spreadsheet by hand (installed by setup)
function onSheetEdit(e) {
  try {
    const rg = e.range, sh = rg.getSheet(), n = sh.getName();
    if (n === TAB_DEV) { devClear_(); return; }
    if (n === TAB_SET) { cacheDrop_('settings'); return; }
    if ([TAB_TAB, TAB_FLD, TAB_HIS, TAB_ACC, TAB_SYS].indexOf(n) >= 0) return;
    const t = schema_().tables.filter(function (x) { return x.name === n; })[0];
    if (!t) return;
    const one = rg.getNumRows() === 1 && rg.getNumColumns() === 1, head = sh.getRange(1, rg.getColumn()).getDisplayValue(), f = t.fields.filter(function (x) { return x.name === head; })[0];
    const w = function (x) { return x === undefined || x === '' ? '-' : x; };
    log_('Edited in spreadsheet', n + ', row ' + rg.getRow() + (one ? '' : ' to ' + rg.getLastRow()),
      !one ? rg.getNumRows() + ' rows, ' + rg.getNumColumns() + ' columns' : f && f.priv ? tr('{0} changed', head) : head + ': ' + w(e.oldValue) + ' > ' + w(e.value), 'Spreadsheet');
  } catch (err) {}
}
