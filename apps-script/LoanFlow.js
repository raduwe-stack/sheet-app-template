/** Version 1.1.1 - LoanFlow: the Loan-Return pattern (library, tool rental, ...). Any package with flow.type 'LOAN' uses it.
 *  c = the names of the tables and fields, written in the package. Other patterns (Stock In-Out, Order Status, Daily Log)
 *  can be added the same way: a new entry in FLOWS with the same functions.
 */
var FLOWS = typeof FLOWS === 'undefined' ? {} : FLOWS;
function flow_() { const c = pack_().flow; return c ? FLOWS[c.type](c) : null; }
function flowAct_(p) {
  const fl = flow_();
  if (!fl || !Object.prototype.hasOwnProperty.call(fl.act, p.act)) throw new Error(tr('Unknown request'));
  return lock_(function () { const D = readAll_(); fl.act[p.act](p, D); return load_(D); });
}
FLOWS.LOAN = function (c) {
  const open = function (r) { return r[c.back] === ''; };
  const late = function (due, on) { return isDate_(due) && isDate_(on) ? Math.max(0, dayNo_(on) - dayNo_(due)) : 0; };
  const fine = function (r, on) { return late(r[c.due], on) * settings_().finePerDay; };
  const out = function (D, code) { return D[c.table].rows.filter(function (r) { return open(r) && String(r[c.item]) === code; }).length; };
  const title = function (D, r) { return show_(by_(D[c.table].t.fields, c.item), r[c.item], D); };
  const who = function (D, r) { return show_(by_(D[c.table].t.fields, c.person), r[c.person], D); };
  const desc = function (D, r) { return r.code + ' ' + title(D, r) + ' - ' + who(D, r); };
  const find = function (p, D) { return checkSame_(D[c.table], p.code, p.v); };
  const set = function (D, r, ch, action, detail) { const d = desc(D, r); update_(D[c.table], r, ch); log_(action, D[c.table].t.name + ' ' + d, detail); };

  const F = { c: c };
  // fields that change only through the buttons Return, Undo return and Fine paid
  F.shut = function (key) { return key === c.table ? [c.item, c.person, c.back, c.paid] : []; };

  // status, fine and free copies; _auto is copied to the spreadsheet by tidy_()
  F.derive = function (D) {
    const now = today_(), used = {};
    D[c.table].rows.forEach(function (r) {
      const o = open(r), a = {};
      a[c.status] = !o ? 'Returned' : late(r[c.due], now) ? 'Overdue' : 'Borrowed';
      a[c.fine] = o ? fine(r, now) : typeof r[c.fine] === 'number' ? r[c.fine] : 0;
      r._auto = a;
      r._late = late(r[c.due], o ? now : r[c.back]);
      if (o) used[r[c.item]] = (used[r[c.item]] || 0) + 1;
    });
    D[c.items].rows.forEach(function (r) { r._free = Math.max(0, (Number(r[c.qty]) || 0) - (used[r.code] || 0)); });
  };

  F.beforeSave = function (key, rec, ch, D) {
    if (key === c.items && ch[c.qty] !== undefined) {
      const n = ch[c.qty], used = rec ? out(D, rec.code) : 0, name = by_(D[key].t.fields, c.qty).name;
      if (n % 1 || n < 0) throw new Error(tr('{0} must be a whole number, 0 or higher', name));
      if (n < used) throw new Error(tr('{0} cannot be lower than {1}, the number on loan now', name, used));
    }
    if (key === c.table && rec) {
      const a = ch[c.from] || rec[c.from], b = ch[c.due] || rec[c.due], T = D[key].t;
      if (a > today_()) throw new Error(tr('{0} cannot be in the future', by_(T.fields, c.from).name));
      if (b < a) throw new Error(tr('{0} cannot be before {1}', by_(T.fields, c.due).name, by_(T.fields, c.from).name));
      if (!open(rec)) {
        if (rec[c.back] < a) throw new Error(tr('{0} cannot be before {1}', by_(T.fields, c.back).name, by_(T.fields, c.from).name));
        if (ch[c.due] !== undefined) throw new Error(tr('This loan is closed and its fine is fixed. Use Undo return first.'));
      }
    }
  };

  F.act = {
    // one form, several items: every item becomes its own record so it can be returned separately
    loan: function (p, D) {
      const T = D[c.table], f = function (k) { return by_(T.t.fields, k); }, max = settings_().maxItems, v = p.values || {};
      const person = check_(T.t, f(c.person), p.person, undefined, D), items = Array.isArray(p.items) ? p.items.map(String) : [];
      if (!items.length) throw new Error(tr('Choose at least one from {0}', D[c.items].t.name));
      if (items.length > 20) throw new Error(tr('Too many at once'));
      if (items.some(function (x, i) { return items.indexOf(x) !== i; })) throw new Error(tr('The same item was chosen twice'));
      const from = check_(T.t, f(c.from), p.from || today_(), undefined, D), due = check_(T.t, f(c.due), p.due || addDays_(from, settings_().loanDays), undefined, D);
      if (from > today_()) throw new Error(tr('{0} cannot be in the future', f(c.from).name));
      if (due < from) throw new Error(tr('{0} cannot be before {1}', f(c.due).name, f(c.from).name));
      const has = T.rows.filter(function (r) { return open(r) && String(r[c.person]) === person; }).length;
      if (max && has + items.length > max) throw new Error(tr('{0} already has {1} on loan. The limit is {2}.', label_(D[c.people].t, get_(D[c.people], person)), has, max));
      items.forEach(function (x) {
        check_(T.t, f(c.item), x, undefined, D);
        const it = get_(D[c.items], x);
        if ((Number(it[c.qty]) || 0) - out(D, x) < 1) throw new Error(tr('No copies left: {0}', label_(D[c.items].t, it)));
      });
      const base = {}, own = [c.item, c.person, c.from, c.due, c.back, c.paid];
      T.t.fields.forEach(function (x) { if (x.type !== 'Automatic' && own.indexOf(x.key) < 0) base[x.key] = check_(T.t, x, v[x.key], undefined, D); });
      const codes = nextCode_(T, items.length);
      insert_(T, items.map(function (x, i) {
        const r = Object.assign({ code: codes[i] }, base);
        r[c.item] = x; r[c.person] = person; r[c.from] = from; r[c.due] = due;
        return r;
      }));
      T.rows.slice(-items.length).forEach(function (r) { log_('New loan', T.t.name + ' ' + desc(D, r), f(c.due).name + ': ' + dm_(due)); });
    },
    back: function (p, D) {
      const r = find(p, D), on = p.on || today_(), ch = {};
      if (!open(r)) throw new Error(tr('This loan is already closed'));
      if (!isDate_(on) || on > today_()) throw new Error(tr('{0} cannot be in the future', by_(D[c.table].t.fields, c.back).name));
      if (on < r[c.from]) throw new Error(tr('{0} cannot be before {1}', by_(D[c.table].t.fields, c.back).name, by_(D[c.table].t.fields, c.from).name));
      const x = fine(r, on);
      ch[c.back] = on; ch[c.status] = 'Returned'; ch[c.fine] = x; // the fine is fixed now: later changes of the rate do not touch it
      ch[c.paid] = x ? (p.paid === true ? 'Yes' : 'No') : '';
      set(D, r, ch, 'Return', x ? 'Fine: ' + x + (p.paid === true ? ' (paid)' : ' (not paid)') : 'On time');
    },
    undo: function (p, D) {
      const r = find(p, D), ch = {}, it = get_(D[c.items], r[c.item]);
      if (open(r)) throw new Error(tr('This loan is still open'));
      if (it && (Number(it[c.qty]) || 0) - out(D, it.code) < 1) throw new Error(tr('No copies left: {0}', title(D, r)));
      ch[c.back] = ''; ch[c.paid] = '';
      set(D, r, ch, 'Undo return', '');
    },
    paid: function (p, D) {
      const r = find(p, D), ch = {};
      if (open(r) || !(Number(r[c.fine]) > 0)) throw new Error(tr('There is no fine to pay'));
      ch[c.paid] = p.paid === true ? 'Yes' : 'No';
      set(D, r, ch, 'Fine paid', ch[c.paid] + ' (' + r[c.fine] + ')');
    }
  };

  // yearly archive: only closed loans; an unpaid fine keeps the loan in the app
  F.canArchive = function (r, yr) { return !open(r) && String(r[c.back]).slice(0, 4) <= String(yr) && !(Number(r[c.fine]) > 0 && r[c.paid] !== 'Yes'); };

  F.sample = function (list, done, codes) {
    const now = today_();
    return list.map(function (x, i) {
      const r = { code: codes[i] };
      r[c.person] = done[c.people][x[0]]; r[c.item] = done[c.items][x[1]];
      r[c.from] = addDays_(now, x[2]); r[c.due] = addDays_(now, x[3]); r[c.back] = x[4] === null ? '' : addDays_(now, x[4]);
      const n = x[4] === null ? 0 : fine(r, r[c.back]);
      r[c.fine] = n; r[c.paid] = n ? (i % 2 ? 'No' : 'Yes') : '';
      return r;
    });
  };

  // report for one month ('2027-01') or one year ('2027')
  F.report = function (D, per) {
    const T = D[c.table], rows = T.rows, inP = function (d) { return String(d).indexOf(per) === 0; }, now = today_(), N = D[c.items].t.name, P = D[c.people].t.name;
    F.derive(D);
    rows.forEach(function (r) { Object.keys(r._auto).forEach(function (k) { r[k] = r._auto[k]; }); });
    const made = rows.filter(function (r) { return inP(r[c.from]); }), back = rows.filter(function (r) { return !open(r) && inP(r[c.back]); });
    const lateBack = back.filter(function (r) { return r._late; }), lateNow = rows.filter(function (r) { return open(r) && r._late; });
    const sum = function (a) { return a.reduce(function (s, r) { return s + (Number(r[c.fine]) || 0); }, 0); };
    const paid = sum(back.filter(function (r) { return r[c.paid] === 'Yes'; })), all = sum(back);
    const top = function (k) {
      const m = {};
      made.forEach(function (r) { const o = m[r[k]] || (m[r[k]] = { r: r, n: 0, late: 0 }); o.n++; if (r._late) o.late++; });
      return Object.keys(m).map(function (x) { return m[x]; }).sort(function (a, b) { return b.n - a.n; });
    };
    const items = top(c.item), people = top(c.person), th = pdf_;
    let h = th.tiles([[tr('New loans'), th.num(made.length)], [tr('Returned'), th.num(back.length)], [tr('Returned late'), th.num(lateBack.length), back.length ? Math.round(lateBack.length / back.length * 100) + '%' : ''],
      [tr('Fines'), th.money(all), tr('Paid: {0}', th.money(paid))]]);
    if (per.length === 4) {
      const m = [0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0];
      made.forEach(function (r) { m[Number(r[c.from].slice(5, 7)) - 1]++; });
      h += '<h2>' + th.esc(tr('Loans per month')) + '</h2>' + th.bars(MONTHS.map(function (x) { return tr(x).slice(0, 3); }), m);
    }
    const none = '<p class="nt">' + th.esc(tr('Nothing in this period.')) + '</p>';
    h += '<h2>' + th.esc(tr('Most borrowed')) + '</h2>' + (items.length ? th.table([['#', 1], [N], [tr('Loans'), 1]], items.slice(0, 15).map(function (x, i) { return [i + 1, title(D, x.r), x.n]; }), [8, 77, 15]) : none);
    h += '<h2>' + th.esc(tr('Most active: {0}', P)) + '</h2>' + (people.length ? th.table([['#', 1], [P], [tr('Loans'), 1], [tr('Late'), 1]], people.slice(0, 15).map(function (x, i) { return [i + 1, who(D, x.r), x.n, x.late]; }), [8, 62, 15, 15]) : none);
    h += '<h2>' + th.esc(tr('Returned late')) + '</h2>' + (lateBack.length ? th.table([[tr('Returned')], [N], [P], [tr('Days late'), 1], [tr('Fine'), 1], [tr('Paid')]],
      lateBack.sort(function (a, b) { return a[c.back] < b[c.back] ? -1 : 1; }).map(function (r) { return [dm_(r[c.back]), title(D, r), who(D, r), r._late, th.money(r[c.fine]), r[c.fine] ? tr(r[c.paid] === 'Yes' ? 'Yes' : 'No') : '-']; }), [13, 34, 23, 10, 12, 8]) : none);
    h += '<h2>' + th.esc(tr('Overdue now ({0})', dm_(now))) + '</h2>' + (lateNow.length ? th.table([[tr('Due')], [N], [P], [tr('Days late'), 1], [tr('Fine so far'), 1]],
      lateNow.sort(function (a, b) { return b._late - a._late; }).map(function (r) { return [dm_(r[c.due]), title(D, r), who(D, r), r._late, th.money(r[c.fine])]; }), [13, 38, 25, 11, 13]) : none);
    return h;
  };
  return F;
};
