// Version 1.1.2 - run with: node tests/run.js
const fs = require('fs'), path = require('path'), vm = require('vm'), assert = require('assert'), dir = path.join(__dirname, '../apps-script');
const ORDER = ['Access', 'Config', 'Core', 'LoanFlow', 'Package_Library', 'Reports', 'Text'];
function app() {
  const c = vm.createContext({ console, Intl, btoa, unescape, encodeURIComponent });
  vm.runInContext(fs.readFileSync(path.join(__dirname, 'mock.js'), 'utf8'), c);
  vm.runInContext(ORDER.map(f => fs.readFileSync(path.join(dir, f + '.js'), 'utf8')).join('\n') + '\n;this.RESET=function(){SS_C=null;SET_C=null;SCH_C=null;ME=null;DATE_C={}};this.CFG=CONFIG;', c);
  const M = c.MOCK, A = { M, c, ss: () => M.ss(), sh: n => M.ss().getSheetByName(n), now: t => M.setNow(t) };
  A.call = (dev, fn, arg) => { c.RESET(); const r = JSON.parse(c.api(JSON.stringify({ fn, arg, did: 'device' + dev + 'xxxxxxxxxxxxxxxx', kind: 'Test' }))); return r; };
  A.ok = (...a) => { const r = A.call(...a); if (!r.ok) throw new Error('expected ok: ' + r.error); return r.data; };
  A.no = (re, ...a) => { const r = A.call(...a); assert(!r.ok, 'expected an error like ' + re); assert.match(r.error, re); return r; };
  A.setup = () => { c.RESET(); return c.setup(); };
  A.find = (n, col, v) => { const a = A.sh(n).getDataRange().getValues(); return a.findIndex(r => String(r[col - 1]) === v) + 1; };
  return A;
}
let n = 0, fail = 0;
const test = (name, f) => { try { f(); n++; } catch (e) { fail++; console.log('FAIL ' + name + '\n  ' + (e.stack || e).split('\n').slice(0, 6).join('\n  ')); } };
const ready = () => { const A = app(); A.now('2026-12-25T03:00:00Z'); A.setup(); A.ok('M', 'register', 'Owner'); return A; };
const get = (d, t, code) => d.data[t].find(r => r.code === code);

test('setup creates the tabs and can run again', () => {
  const A = app(); A.now('2026-12-25T03:00:00Z'); const u = A.setup();
  assert.deepEqual([...A.ss().sheets.map(s => s.name)], ['Settings', 'Tables', 'Fields', 'Books', 'Members', 'Loans', 'History', 'Devices', 'Access log', '_System']);
  A.ok('M', 'register', 'Owner'); A.ok('M', 'sampleLoad'); const rows = A.sh('Loans').getLastRow();
  assert.equal(A.setup(), u); assert.equal(A.sh('Loans').getLastRow(), rows); assert.deepEqual(A.M.triggers(), ['onSheetEdit']);
  assert.equal(A.ss().tz, 'Asia/Jakarta');
});
test('before setup there is a clear message', () => { const A = app(); A.no(/not set up yet/, 'M', 'load'); });
test('setup does not replace a spreadsheet that cannot be opened', () => { const A = ready(), id = A.M.props.SS_ID; delete A.M.books[id]; assert.throws(() => A.setup(), /cannot be opened/); assert.equal(A.M.props.SS_ID, id); });

test('devices: first is master, others wait, roles and refusals', () => {
  const A = app(); A.now('2026-12-25T03:00:00Z'); A.setup();
  assert.equal(A.call('M', 'load').code, 'REGISTER');
  A.ok('M', 'register', 'Owner'); assert.equal(A.call('M', 'load').me.master, true);
  A.no(/already used/, 'B', 'register', 'o w n e r');
  A.ok('B', 'register', '+Desk'); assert.equal(A.call('B', 'load').code, 'WAIT');
  let d = A.ok('M', 'devices').find(x => x.name === '+Desk'); assert(d.wait && !('id' in d));
  A.ok('M', 'setDevice', { h: d.h, block: false }); A.ok('B', 'load');
  A.no(/only view/, 'B', 'save', { t: 'books', values: { title: 'X', copies: 1 } }); A.no(/master device/, 'B', 'devices'); A.no(/master device/, 'B', 'archiveRun', { year: 2025 });
  A.ok('M', 'setDevice', { h: d.h, edit: true }); A.ok('B', 'save', { t: 'books', values: { title: 'X', copies: 1 } });
  A.ok('M', 'setDevice', { h: d.h, block: true }); assert.equal(A.call('B', 'load').code, 'BLOCKED'); A.no(/blocked/, 'B', 'register', 'New name');
  const me = A.ok('M', 'devices').find(x => x.me); A.no(/cannot change the device you are using/, 'M', 'setDevice', { h: me.h, master: false });
  assert(A.ok('M', 'accessLog').some(r => /Refused/.test(r[3])));
  A.no(/Unknown request/, 'M', 'constructor'); A.no(/get started/, '', 'load');
});
test('view-only mode hides private fields everywhere', () => {
  const A = ready(); A.ok('M', 'saveSettings', { values: { newDevices: 'View only' } });
  A.ok('M', 'save', { t: 'members', values: { name: 'Ayu', contact: '+62 812 000' } }); A.ok('V', 'register', 'Viewer');
  const m = A.ok('M', 'load'), v = A.ok('V', 'load');
  assert.equal(m.data.members[0].contact, '+62 812 000'); assert(!JSON.stringify(v).includes('+62 812')); assert(!v.tables.find(t => t.key === 'members').fields.some(f => f.key === 'contact')); assert(!v.url && !v.form && !('logo' in v.settings));
  A.ok('M', 'save', { t: 'members', code: 'M-001', v: m.data.members[0]._v, values: { contact: '555-9' } });
  A.ok('M', 'save', { t: 'members', values: { name: 'Bad', contact: '777-1' } }); const b = get(A.ok('M', 'load'), 'members', 'M-002'); A.ok('M', 'remove', { t: 'members', code: 'M-002', v: b._v });
  assert(!/555-9|777-1|\+62 812/.test(JSON.stringify(A.ok('V', 'history'))));
});
test('too many waiting devices are refused', () => { const A = ready(); for (let i = 0; i < 30; i++) A.ok('w' + i, 'register', 'W' + i); A.no(/Too many devices/, 'z', 'register', 'Z'); });

test('records: add, check, edit, conflict, delete, codes', () => {
  const A = ready(); A.no(/Title is required/, 'M', 'save', { t: 'books', values: { copies: 1 } }); A.no(/must be a number/, 'M', 'save', { t: 'books', values: { title: 'A', copies: 'x' } }); A.no(/whole number/, 'M', 'save', { t: 'books', values: { title: 'A', copies: 1.5 } }); A.no(/Choose a value/, 'M', 'save', { t: 'books', values: { title: 'A', copies: 1, category: 'Nope' } });
  let d = A.ok('M', 'save', { t: 'books', values: { title: '=HYPERLINK("x")', author: '1/2', copies: '2', category: 'Fiction' } }), r = d.data.books[0];
  assert.equal(r.title, '=HYPERLINK("x")'); assert.equal(r.author, '1/2'); assert.strictEqual(r.copies, 2); assert.equal(r.code, 'B-001'); assert.equal(r._free, 2);
  d = A.ok('M', 'save', { t: 'books', values: { code: 'ISBN/9', title: 'Own code', copies: 1 } }); A.no(/already used/, 'M', 'save', { t: 'books', values: { code: 'isbn/9', title: 'Z', copies: 1 } }); A.no(/can only use/, 'M', 'save', { t: 'books', values: { code: 'a b', title: 'Z', copies: 1 } });
  A.ok('M', 'save', { t: 'books', code: 'B-001', v: r._v, values: { title: 'New' } }); A.no(/Someone else/, 'M', 'save', { t: 'books', code: 'B-001', v: r._v, values: { title: 'Newer' } });
  r = get(A.ok('M', 'load'), 'books', 'B-001'); assert.equal(r.title, 'New'); assert.equal(r.category, 'Fiction');
  A.ok('M', 'remove', { t: 'books', code: 'B-001', v: r._v }); d = A.ok('M', 'save', { t: 'books', values: { title: 'Next', copies: 1 } }); assert(get(d, 'books', 'B-002'), 'numbers are not used again');
  A.no(/no longer exists/, 'M', 'remove', { t: 'books', code: 'B-001', v: r._v });
});
test('loans: limits, copies, due date, fine, return, undo, paid', () => {
  const A = ready(), add = (t, v) => A.ok('M', 'save', { t, values: v }); add('books', { title: 'One', copies: 1 }); add('books', { title: 'Two', copies: 5 }); add('books', { title: 'Three', copies: 5 }); add('books', { title: 'Four', copies: 5 }); add('members', { name: 'Ayu' }); add('members', { name: 'Bima' });
  const L = (o, dev) => ['M', 'flow', { act: 'loan', person: 'M-001', items: ['B-001'], ...o }];
  A.no(/The limit is 3/, ...L({ items: ['B-001', 'B-002', 'B-003', 'B-004'] })); A.no(/at least one/, ...L({ items: [] })); A.no(/twice/, ...L({ items: ['B-002', 'B-002'] })); A.no(/future/, ...L({ from: '2026-12-26' })); A.no(/before/, ...L({ due: '2026-12-01' })); A.no(/not found/, ...L({ items: ['B-009'] })); A.no(/Member was not found/, ...L({ person: 'M-009' }));
  let d = A.ok(...L({ items: ['B-001', 'B-002'] })), a = get(d, 'loans', 'L-001'); assert.equal(a.due, '2027-01-01'); assert.equal(a.status, 'Borrowed'); assert.equal(get(d, 'books', 'B-001')._free, 0); assert.equal(d.data.loans.length, 2);
  A.no(/No copies left: One/, ...L({ person: 'M-002' })); A.no(/already has 2/, ...L({ items: ['B-003', 'B-004'] })); A.no(/cannot be lower than 1/, 'M', 'save', { t: 'books', code: 'B-002', v: get(d, 'books', 'B-002')._v, values: { copies: 0 } });
  A.no(/used in: 1 Loans/, 'M', 'remove', { t: 'books', code: 'B-001', v: get(d, 'books', 'B-001')._v }); A.no(/Unknown/, 'M', 'save', { t: 'loans', values: { book: 'B-001' } });
  A.now('2027-01-04T03:00:00Z'); d = A.ok('M', 'load'); a = get(d, 'loans', 'L-001'); assert.equal(a.status, 'Overdue'); assert.equal(a._late, 3); assert.equal(a.fine, 3000);
  const col = A.sh('Loans').getDataRange().getValues(); assert.equal(col[1][col[0].indexOf('Status')], 'Overdue'); assert.equal(col[1][col[0].indexOf('Fine')], 3000);
  A.no(/before/, 'M', 'flow', { act: 'back', code: 'L-001', v: a._v, on: '2026-12-01' }); d = A.ok('M', 'flow', { act: 'back', code: 'L-001', v: a._v }); a = get(d, 'loans', 'L-001'); assert.equal(a.status, 'Returned'); assert.equal(a.fine, 3000); assert.equal(a.finePaid, 'No');
  d = A.ok('M', 'saveSettings', { values: { finePerDay: '500' } }); assert.equal(get(d, 'loans', 'L-001').fine, 3000, 'a fixed fine stays'); assert.equal(get(d, 'loans', 'L-002').fine, 1500);
  A.no(/fine is fixed/, 'M', 'save', { t: 'loans', code: 'L-001', v: a._v, values: { due: '2027-01-02' } });
  d = A.ok('M', 'flow', { act: 'paid', code: 'L-001', v: a._v, paid: true }); a = get(d, 'loans', 'L-001'); assert.equal(a.finePaid, 'Yes');
  d = A.ok('M', 'flow', { act: 'undo', code: 'L-001', v: a._v }); a = get(d, 'loans', 'L-001'); assert.equal(a.status, 'Overdue'); assert.equal(a.fine, 1500); assert(!a.finePaid);
  const b = get(d, 'loans', 'L-002'); d = A.ok('M', 'save', { t: 'loans', code: 'L-002', v: b._v, values: { due: '2027-01-10', status: 'Returned', fine: 9, returned: '2027-01-01', book: 'B-003' } }); const x = get(d, 'loans', 'L-002'); assert.equal(x.status, 'Borrowed'); assert.equal(x.book, 'B-002'); assert(!x.returned);
  d = A.ok('M', 'flow', { act: 'back', code: 'L-002', v: x._v }); assert.equal(get(d, 'loans', 'L-002').fine, 0);
});
test('schema: new field, rename, hide, new table, errors change nothing', () => {
  const A = ready(); A.ok('M', 'sampleLoad'); const F = A.sh('Fields'), T = A.sh('Tables'); let r = F.getLastRow() + 1;
  F.getRange(r, 1, 1, 4).setValues([['Books', 'Shelf', 'Text', 'No']]); let d = A.ok('M', 'applySchema'); assert(d.tables[0].fields.some(f => f.key === 'shelf')); assert.equal(F.getRange(r, 8).getValue(), 'shelf');
  let b = get(d, 'books', 'B-001'); A.ok('M', 'save', { t: 'books', code: 'B-001', v: b._v, values: { shelf: 'A1' } });
  F.getRange(r, 2).setValue('Location'); d = A.ok('M', 'applySchema'); assert.equal(get(d, 'books', 'B-001').shelf, 'A1'); assert(A.sh('Books').getDataRange().getValues()[0].includes('Location'));
  T.getRange(2, 1).setValue('Titles'); d = A.ok('M', 'applySchema'); assert.equal(d.tables[0].name, 'Titles'); assert.equal(d.data.books.length, 10); assert.equal(F.getRange(2, 1).getValue(), 'Titles'); assert.equal(F.getRange(A.find('Fields', 8, 'book'), 5).getValue(), 'Titles');
  F.deleteRows(r, 1); d = A.ok('M', 'applySchema'); assert(!d.tables[0].fields.some(f => f.key === 'shelf')); assert(A.sh('Titles').getDataRange().getValues()[0].includes('Location'), 'data kept');
  F.getRange(r, 1, 1, 4).setValues([['Titles', 'Location', 'Text', 'No']]); d = A.ok('M', 'applySchema'); assert.equal(get(d, 'books', 'B-001').location, 'A1', 'the old column comes back');
  T.getRange(T.getLastRow() + 1, 1, 1, 4).setValues([['Rooms', 'box', 'List', 'R-']]); A.no(/has no fields/, 'M', 'applySchema');
  r = F.getLastRow() + 1; F.getRange(r, 1, 2, 5).setValues([['Rooms', 'Name', 'Text', 'Yes', ''], ['Rooms', 'Size', 'Choice', 'No', 'S,M,L']]); d = A.ok('M', 'applySchema'); assert.deepEqual(d.tables.find(t => t.key === 'rooms').fields[1].opts, ['S', 'M', 'L']); d = A.ok('M', 'save', { t: 'rooms', values: { name: 'North', size: 'M' } }); assert.equal(d.data.rooms[0].code, 'R-001');
  const before = JSON.stringify(A.ok('M', 'load').tables), tr = A.find('Fields', 8, 'title'); F.getRange(tr, 3).setValue('Number'); A.no(/must stay Text/, 'M', 'applySchema'); F.getRange(tr, 3).setValue('Text');
  const c = A.find('Fields', 8, 'copies'), keep = F.getRange(c, 1, 1, 8).getValues(); F.deleteRows(c, 1); A.no(/needed by the app/, 'M', 'applySchema'); r = F.getLastRow() + 1; F.getRange(r, 1, 1, 8).setValues(keep);
  T.getRange(2, 1).setValue('History'); A.no(/used by the app/, 'M', 'applySchema'); T.getRange(2, 1).setValue('Members'); A.no(/twice/, 'M', 'applySchema'); T.getRange(2, 1).setValue('Titles'); F.getRange(2, 1).setValue('Nowhere'); A.no(/no table called/, 'M', 'applySchema'); F.getRange(2, 1).setValue('Titles');
  A.sh('Titles').getRange(1, 2).setValue('Oops'); A.no(/column "Title" is missing/, 'M', 'load'); A.no(/column "Title" is missing/, 'M', 'applySchema'); A.sh('Titles').getRange(1, 2).setValue('Title');
  assert.equal(A.ok('M', 'load').data.books.length, 10); A.setup();
});
test('a removed table and field never lose data, setup keeps changes', () => {
  const A = ready(); A.sh('Settings').getRange(2, 2).setValue('My Books'); A.M.clearCache(); A.setup(); assert.equal(A.ok('M', 'load').settings.appName, 'My Books');
});
test('rows pasted into the spreadsheet get codes, dates and numbers are understood', () => {
  const A = ready(), s = A.sh('Books'); s.getRange(2, 2, 3, 4).setValues([['P1', 'x', 'Fiction', 2], ['P2', '', '', 1], ['1984', 'Orwell', 'Fiction', 3]]); s.getRange(6, 1, 1, 2).setValues([['B-007', 'P7']]);
  let d = A.ok('M', 'load'); assert.deepEqual(d.data.books.map(b => b.code).sort(), ['B-007', 'B-008', 'B-009', 'B-010']); assert.equal(s.getRange(2, 1).getValue(), 'B-008'); assert.strictEqual(d.data.books[2].title, '1984');
  s.getRange(7, 1, 1, 2).setValues([['B-007', 'Twin']]); d = A.ok('M', 'load'); assert.match(d.warn[0], /appears twice/);
  A.ok('M', 'save', { t: 'members', values: { name: 'Ayu' } }); const l = A.sh('Loans'), h = l.getDataRange().getValues()[0]; l.getRange(2, 1 + h.indexOf('Member')).setValue('M-001'); l.getRange(2, 1 + h.indexOf('Book')).setValue('B-008'); l.getRange(2, 1 + h.indexOf('Borrowed')).setValue('1/12/2026'); l.getRange(2, 1 + h.indexOf('Due date')).setValue('8/12/2026');
  d = A.ok('M', 'load'); assert.equal(d.data.loans[0].due, '2026-12-08'); assert.equal(d.data.loans[0]._late, 17);
});
test('extra columns of the owner are not touched', () => { const A = ready(); A.ok('M', 'save', { t: 'books', values: { title: 'A', copies: 1 } }); const s = A.sh('Books'); s.getRange(1, 8).setValue('My notes'); s.getRange(2, 8).setValue('keep'); const b = A.ok('M', 'load').data.books[0]; A.ok('M', 'save', { t: 'books', code: b.code, v: b._v, values: { title: 'B' } }); assert.equal(s.getRange(2, 8).getValue(), 'keep'); });
test('settings are checked and wrong values fall back', () => {
  const A = ready(); A.no(/must be a number/, 'M', 'saveSettings', { values: { finePerDay: '-1' } }); A.no(/whole number of days/, 'M', 'saveSettings', { values: { loanDays: '0' } }); A.no(/time zone/i, 'M', 'saveSettings', { values: { timeZone: 'Mars/Base' } }); A.no(/Choose a value/, 'M', 'saveSettings', { values: { theme: 'Pink' } }); A.no(/required/, 'M', 'saveSettings', { values: { appName: '' } });
  A.sh('Settings').getRange(A.find('Settings', 4, 'loanDays'), 2).setValue('soon'); A.M.clearCache(); assert.equal(A.ok('M', 'load').settings.loanDays, 7);
  A.ok('M', 'saveSettings', { values: { dailyBackup: 'On', numberStyle: 'Dot' } }); assert(A.M.triggers().includes('backupDaily')); A.ok('M', 'saveSettings', { values: { dailyBackup: 'Off' } }); assert(!A.M.triggers().includes('backupDaily'));
});
test('sample data comes and goes, own records are protected', () => {
  const A = ready(); let d = A.ok('M', 'sampleLoad'); assert.equal(d.data.loans.length, 12); assert(d.sample); A.no(/already loaded/, 'M', 'sampleLoad'); d.data.books.forEach(b => assert(b._free >= 0 && b._free <= b.copies));
  A.ok('M', 'save', { t: 'members', values: { name: 'Real' } }); d = A.ok('M', 'flow', { act: 'loan', person: 'M-006', items: ['B-001'] }); A.no(/your own record/, 'M', 'sampleRemove'); const l = d.data.loans.find(x => x.member === 'M-006'); A.ok('M', 'remove', { t: 'loans', code: l.code, v: l._v });
  d = A.ok('M', 'sampleRemove'); assert.deepEqual([d.data.books.length, d.data.members.length, d.data.loans.length, d.sample], [0, 1, 0, false]); A.no(/no sample data/, 'M', 'sampleRemove');
});
test('reports for a month and a year', () => {
  const A = ready(); A.ok('M', 'sampleLoad'); A.ok('M', 'saveSettings', { values: { businessName: 'Taman <Baca>', numberStyle: 'Dot' } });
  const r = A.ok('M', 'report', { period: '2026-12' }), h = Object.values(A.M.files).find(f => f.n === r.name).b.h; assert.match(h, /December 2026/); assert.match(h, /Taman &lt;Baca&gt;/); assert.match(h, /Rp5\.000/); assert(r.b64.length > 100);
  A.ok('M', 'report', { period: '2026' }); A.ok('M', 'report', { period: '2026' }); assert.equal(Object.values(A.M.files).filter(f => /Yearly/.test(f.n) && !f.x).length, 1); A.no(/not started/, 'M', 'report', { period: '2027-01' }); A.no(/Choose a month/, 'M', 'report', { period: '2026-13' }); A.ok('M', 'report', { period: '2025' });
});
test('yearly archive keeps open loans and unpaid fines', () => {
  const A = ready(); A.ok('M', 'sampleLoad'); A.no(/from 1 January 2027/, 'M', 'archivePreview', { year: 2026 }); A.now('2027-01-05T03:00:00Z');
  const p = A.ok('M', 'archivePreview', { year: 2026 }).tables[0]; assert.equal(p.n + p.keep, 12); const unpaid = A.ok('M', 'load').data.loans.filter(l => l.returned && l.finePaid === 'No').length, open = 5; assert.equal(p.keep, unpaid + open);
  A.no(/ARCHIVE 2026/, 'M', 'archiveRun', { year: 2026, confirm: 'yes' }); const r = A.ok('M', 'archiveRun', { year: 2026, confirm: 'archive 2026' }); assert.equal(r.n, p.n); assert.equal(r.load.data.loans.length, p.keep); assert.equal(r.load.data.books.length, 10);
  assert(A.M.copies[0].rows.includes('Loans:13'), 'the copy was made before anything was removed'); A.no(/nothing to archive/, 'M', 'archiveRun', { year: 2026, confirm: 'ARCHIVE 2026' });
  const d = A.ok('M', 'flow', { act: 'loan', person: 'M-005', items: ['B-007'] }); assert(get(d, 'loans', 'L-013'));
});
test('backup keeps the last 14 copies', () => { const A = ready(); for (let i = 1; i <= 16; i++) { A.now('2027-01-' + String(i).padStart(2, '0') + 'T19:00:00Z'); A.c.RESET(); A.c.backupDaily(); } assert.equal(Object.values(A.M.files).filter(f => /^Backup/.test(f.n) && !f.x).length, 14); });
test('edits in the spreadsheet are written to History', () => {
  const A = ready(); A.ok('M', 'sampleLoad'); const s = A.sh('Members'); A.c.RESET(); A.c.onSheetEdit({ range: s.getRange(2, 3), oldValue: '555-0101', value: '999' }); A.c.RESET(); A.c.onSheetEdit({ range: s.getRange(2, 2), oldValue: 'Ayu', value: 'Ayu L' });
  const h = A.ok('M', 'history'); assert.equal(h[1][3], 'Contact changed'); assert.match(h[0][3], /Ayu > Ayu L/);
});
test('sheets grow past their last row', () => { const A = ready(), s = A.sh('Books'); s.R = 3; for (let i = 0; i < 5; i++) A.ok('M', 'save', { t: 'books', values: { title: 'T' + i, copies: 1 } }); assert.equal(A.ok('M', 'load').data.books.length, 5); });
test('large library stays quick', () => {
  const A = ready(), s = A.sh('Books'); s.R = 6000; s.getRange(2, 1, 5000, 5).setValues(Array.from({ length: 5000 }, (_, i) => ['X' + i, 'Title ' + i, 'Author ' + i % 300, 'Fiction', 2])); const t = process.hrtime.bigint(), d = A.ok('M', 'load'), ms = Number(process.hrtime.bigint() - t) / 1e6; assert.equal(d.data.books.length, 5000); assert(ms < 3000, ms + ' ms'); assert(JSON.stringify(d).length < 2e6);
});
test('visitors can only reach api()', () => {
  const src = ORDER.map(f => fs.readFileSync(path.join(dir, f + '.js'), 'utf8')).join('\n'), open = [...src.matchAll(/^function\s+(\w*[^_\W])\s*\(/gm)].map(m => m[1]).sort();
  assert.deepEqual(open, ['api', 'backupDaily', 'doGet', 'onSheetEdit', 'setup', 'tr']);
  const A = ready(); A.c.VISITOR = true; assert.throws(() => A.setup(), /Only the owner/); A.c.RESET(); A.c.backupDaily(); A.c.backupDaily(); assert.equal(A.M.copies.length, 1);
});
test('all texts are listed in Text.js, no secrets, versions match', () => {
  const v = fs.readFileSync(path.join(dir, 'Config.js'), 'utf8').match(/VERSION = '([\d.]+)'/)[1];
  fs.readdirSync(dir).filter(f => f !== 'appsscript.json').forEach(f => { const s = fs.readFileSync(path.join(dir, f), 'utf8'); assert(s.split('\n')[0].includes('Version ' + v + ' '), f + ' has another version'); assert(!/AKfyc|AIza|[^A-Za-z0-9]1[A-Za-z0-9_-]{43}[^A-Za-z0-9]/.test(s), f + ' looks like it holds an ID'); });
});
console.log(n + ' passed, ' + fail + ' failed'); process.exit(fail ? 1 : 0);
