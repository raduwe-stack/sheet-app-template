/** Version 1.1.2 - Reports: A4 PDF reports, yearly archive and daily backup. */
const MONTHS = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];
const PDF_COLOR = { Terracotta: ['#96452A', '#E9B667', '#FCF3EC'], Walnut: ['#50311F', '#E5B45C', '#F8F1E5'], Ink: ['#26231F', '#F2C838', '#F7F5EF'] };

// ---------- Google Drive folders (remembered by ID, so another folder with the same name is never used) ----------
function folder_(kind) {
  const k = 'FOLDER_' + kind.toUpperCase(), id = prop_(k);
  if (id) { try { const f = DriveApp.getFolderById(id); if (!f.isTrashed()) return f; } catch (err) {} }
  const f = DriveApp.createFolder(settings_().appName + ' - ' + kind);
  setProp_(k, f.getId());
  return f;
}

// ---------- PDF building blocks ----------
const pdf_ = {
  esc: function (s) { return String(s).replace(/[&<>"]/g, function (x) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[x]; }); },
  num: function (n) {
    n = Number(n) || 0;
    const dot = settings_().numberStyle === 'Dot', p = String(Math.round(Math.abs(n) * 100) / 100).split('.');
    return (n < 0 ? '-' : '') + p[0].replace(/\B(?=(\d{3})+$)/g, dot ? '.' : ',') + (p[1] ? (dot ? ',' : '.') + p[1] : '');
  },
  money: function (n) { return settings_().currency + pdf_.num(n); },
  tiles: function (a) {
    return '<table class="tl"><tr>' + a.map(function (x) { return '<td><div class="l">' + pdf_.esc(x[0]) + '</div><div class="v">' + pdf_.esc(x[1]) + '</div><div class="l">' + (x[2] ? pdf_.esc(x[2]) : '&nbsp;') + '</div></td>'; }).join('') + '</tr></table>';
  },
  // head: [[title, right?]], widths in percent
  table: function (head, rows, w) {
    return '<table class="dt"><thead><tr>' + head.map(function (x, i) { return '<th style="width:' + w[i] + '%' + (x[1] ? ';text-align:right' : '') + '">' + pdf_.esc(x[0]) + '</th>'; }).join('') + '</tr></thead>' +
      rows.map(function (r, n) { return '<tr' + (n % 2 ? ' class="z"' : '') + '>' + r.map(function (v, i) { return '<td' + (head[i][1] ? ' class="r"' : '') + '>' + pdf_.esc(typeof v === 'number' ? pdf_.num(v) : v) + '</td>'; }).join('') + '</tr>'; }).join('') + '</table>';
  },
  bars: function (labels, vals) {
    const H = 90, max = Math.max.apply(null, vals.concat([1])), col = (PDF_COLOR[settings_().theme] || PDF_COLOR.Terracotta)[0];
    return '<table class="ch"><tr>' + vals.map(function (v) {
      return '<td style="vertical-align:bottom;height:' + (H + 16) + 'px"><div>' + (v ? pdf_.num(v) : '') + '</div>' + (v ? '<div style="height:' + Math.max(2, Math.round(v / max * H)) + 'px;background:' + col + ';width:60%;margin:0 auto"></div>' : '') + '</td>';
    }).join('') + '</tr><tr>' + labels.map(function (l) { return '<td style="border-top:1px solid #C9BDB4">' + pdf_.esc(l) + '</td>'; }).join('') + '</tr></table>';
  }
};
function logo_() {
  const m = String(settings_().logo || '').match(/[-\w]{25,}/);
  if (!m) return '';
  try {
    const b = DriveApp.getFileById(m[0]).getBlob();
    return /^image\/(png|jpe?g|gif)$/.test(b.getContentType()) ? 'data:' + b.getContentType() + ';base64,' + Utilities.base64Encode(b.getBytes()) : '';
  } catch (err) { return ''; } // without access to the logo the report is still made
}
function pdfFile_(title, period, body, name, folder) {
  const s = settings_(), c = PDF_COLOR[s.theme] || PDF_COLOR.Terracotta, logo = logo_(), E = pdf_.esc;
  const css = '@page{size:A4;margin:12mm}body{font-family:Arial,Helvetica,sans-serif;font-size:9pt;color:#2B211C;margin:0}table{border-collapse:collapse;width:100%}' +
    '.hd td{background:' + c[0] + ';color:#fff;padding:12px 14px;vertical-align:middle}.hd{border-bottom:4px solid ' + c[1] + '}.co{font-size:9pt}.tt{font-size:17pt;font-weight:bold;margin:2px 0}' +
    'h2{font-size:11pt;color:' + c[0] + ';margin:16px 0 6px}.tl{margin-top:12px}.tl td{border:1px solid #E2D8CF;background:' + c[2] + ';padding:7px 9px;width:25%}.l{font-size:7.5pt;color:#6E6058}.v{font-size:14pt;font-weight:bold;color:' + c[0] + ';margin:2px 0}' +
    '.dt th{background:' + c[0] + ';color:#fff;font-size:8pt;padding:5px 6px;text-align:left}.dt td{font-size:8.5pt;padding:4px 6px;border-bottom:1px solid #E2D8CF}.dt .r{text-align:right}.dt .z td{background:' + c[2] + '}.dt tr{page-break-inside:avoid}' +
    '.ch td{text-align:center;font-size:7.5pt;color:#6E6058;padding:2px 1px}.nt{color:#6E6058}.ft{margin-top:18px;padding-top:6px;border-top:1px solid #E2D8CF;font-size:7.5pt;color:#6E6058}';
  const html = '<html><head><meta charset="utf-8"><style>' + css + '</style></head><body><table class="hd"><tr><td><div class="co">' + E(s.businessName || s.appName) + '</div><div class="tt">' + E(title) + '</div><div class="co">' + E(period) + '</div></td>' +
    (logo ? '<td style="text-align:right;width:120px"><img src="' + logo + '" style="height:50px;max-width:110px"></td>' : '') + '</tr></table>' + body +
    '<div class="ft">' + E(tr('Printed on {0} from {1}.', dm_(today_()), s.appName)) + '</div></body></html>';
  const blob = HtmlService.createHtmlOutput(html).getBlob().getAs('application/pdf').setName(name + '.pdf');
  const old = folder.getFilesByName(name + '.pdf');
  while (old.hasNext()) old.next().setTrashed(true); // the same report again replaces the older file
  return folder.createFile(blob);
}
function reportBody_(D, per) {
  const fl = flow_();
  if (fl && fl.report) return fl.report(D, per);
  // packages without their own report: every transaction of the period
  return schema_().tables.filter(function (t) { return t.type === 'Transactions'; }).map(function (t) {
    const d = t.fields.filter(function (f) { return f.type === 'Date'; })[0], show = t.fields.filter(function (f) { return f.list && !f.priv; }).slice(0, 6);
    const rows = D[t.key].rows.filter(function (r) { return d && String(r[d.key]).indexOf(per) === 0; });
    return '<h2>' + pdf_.esc(t.name + ' (' + rows.length + ')') + '</h2>' + (rows.length ? pdf_.table([[CODE]].concat(show.map(function (f) { return [f.name, f.type === 'Number']; })),
      rows.map(function (r) { return [r.code].concat(show.map(function (f) { return typeof r[f.key] === 'number' ? r[f.key] : show_(f, r[f.key], D); })); }), [12].concat(show.map(function () { return 88 / show.length; }))) : '<p class="nt">' + pdf_.esc(tr('Nothing in this period.')) + '</p>');
  }).join('');
}
function periodName_(per) { return per.length === 4 ? per : tr(MONTHS[Number(per.slice(5)) - 1]) + ' ' + per.slice(0, 4); }
function makeReport_(p) {
  const per = String(p.period || '');
  if (!/^20\d{2}(-(0[1-9]|1[0-2]))?$/.test(per)) throw new Error(tr('Choose a month or a year'));
  if (per > today_().slice(0, per.length)) throw new Error(tr('This period has not started yet'));
  const title = per.length === 4 ? tr('Yearly report') : tr('Monthly report');
  const f = pdfFile_(title, periodName_(per), reportBody_(readAll_(), per), title + ' ' + per, folder_('Reports'));
  log_('Report', title + ' ' + per, '');
  // the file stays in the owner's Drive; the content is sent along so other devices can save it too
  return { name: f.getName(), url: f.getUrl(), b64: Utilities.base64Encode(f.getBlob().getBytes()) };
}

// ---------- Yearly archive ----------
function archiveYear_(p) {
  const y = Number(p && p.year), now = Number(today_().slice(0, 4));
  if (!(y >= 2000 && y < 2100 && y % 1 === 0)) throw new Error(tr('Choose a year'));
  if (y >= now) throw new Error(tr('{0} can be archived from 1 January {1}', y, y + 1));
  return y;
}
function archivePlan_(D, y) {
  const fl = flow_(), out = [];
  schema_().tables.forEach(function (t) {
    if (t.type !== 'Transactions') return;
    const d = t.fields.filter(function (f) { return f.type === 'Date'; })[0];
    const past = D[t.key].rows.filter(function (r) { return d && isDate_(String(r[d.key])) && Number(String(r[d.key]).slice(0, 4)) <= y; });
    const go = past.filter(function (r) { return fl && fl.c.table === t.key ? fl.canArchive(r, y) : true; });
    // records that other records still point to must stay
    const free = go.filter(function (r) { return !usedBy_(t.key, r.code, D).length; });
    out.push({ key: t.key, name: t.name, rows: free, keep: past.length - free.length });
  });
  return out;
}
function archivePreview_(p) {
  const y = archiveYear_(p);
  return { year: y, tables: archivePlan_(readAll_(), y).map(function (x) { return { name: x.name, n: x.rows.length, keep: x.keep }; }) };
}
function archiveRun_(p) {
  const y = archiveYear_(p);
  if (String(p.confirm || '').trim().toUpperCase() !== 'ARCHIVE ' + y) throw new Error(tr('Type {0} to confirm', 'ARCHIVE ' + y));
  return lock_(function () {
    const D = readAll_(), plan = archivePlan_(D, y), n = plan.reduce(function (s, x) { return s + x.rows.length; }, 0);
    if (!n) throw new Error(tr('There is nothing to archive for {0}', y));
    SpreadsheetApp.flush();
    // 1. a full copy and the yearly report are saved first; only then are rows removed
    const f = folder_('Archive'), name = settings_().appName + ' ' + y + ' (archived ' + now_().slice(0, 16).replace(':', '.') + ')';
    const copy = DriveApp.getFileById(prop_('SS_ID')).makeCopy(name, f);
    const rep = pdfFile_(tr('Yearly report'), String(y), reportBody_(D, String(y)), tr('Yearly report') + ' ' + y + ' (archive)', f);
    // 2. remove closed records; lists (type List) always stay
    plan.forEach(function (x) { if (x.rows.length) deleteRows_(D[x.key], x.rows); });
    log_('Yearly archive', String(y), plan.map(function (x) { return x.name + ': ' + x.rows.length + ' archived, ' + x.keep + ' kept'; }).join('; ') + '. Copy: ' + copy.getName());
    return { n: n, copy: copy.getUrl(), report: rep.getUrl(), load: load_() };
  });
}

// ---------- Daily backup ----------
function setBackup_(on) {
  const t = ScriptApp.getProjectTriggers().filter(function (x) { return x.getHandlerFunction() === 'backupDaily'; });
  if (on && !t.length) ScriptApp.newTrigger('backupDaily').timeBased().everyDays(1).atHour(2).create();
  if (!on) t.forEach(function (x) { ScriptApp.deleteTrigger(x); });
}
function backupDaily() {
  if (Date.now() - (Number(prop_('LAST_BACKUP')) || 0) < 20 * 3600000) return; // at most once a day, whoever calls it
  setProp_('LAST_BACKUP', Date.now());
  const f = folder_('Backup'), pre = 'Backup ';
  DriveApp.getFileById(prop_('SS_ID')).makeCopy(pre + now_().slice(0, 16).replace(':', '.'), f);
  const all = [], it = f.getFiles();
  while (it.hasNext()) { const x = it.next(); if (x.getName().indexOf(pre) === 0) all.push(x); }
  all.sort(function (a, b) { return b.getDateCreated() - a.getDateCreated(); });
  all.slice(14).forEach(function (x) { x.setTrashed(true); }); // keep the last 14
}
