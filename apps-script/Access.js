/** Version 1.1.2 - Access: which devices may open the app, without passwords or tokens.
 *  - Everyone who opens the link registers the device (browser) with a unique name.
 *  - The FIRST device becomes the MASTER. New devices wait for approval, or can only view (Settings: New devices).
 *  - The Devices tab can also be edited by hand: Role MASTER/USER, Can edit YES/NO, Status ACTIVE/WAITING/BLOCKED.
 *  - The Access log tab records what devices without the master role do.
 */
const DEV_HDR = ['Device ID', 'Name', 'Type', 'Role', 'Can edit', 'Status', 'First seen', 'Last seen', 'Opens'];
const MAX_WAIT = 30; // no more than this many devices can wait at once, so nobody can flood the list
let ME = null; // the device that is calling now

function didOf_(s) { s = String(s || '').replace(/[^A-Za-z0-9]/g, ''); return s.length >= 16 ? s.slice(0, 40) : ''; }
function kindOf_(s) { return String(s || '').replace(/[\r\n\t]/g, ' ').slice(0, 60).trim(); }
function devLabel_(d) { return (d.name + (d.kind ? ' (' + d.kind + ')' : '')).slice(0, 80); }
function meOut_() { return ME ? { name: ME.name, master: ME.master, edit: ME.master || ME.edit, wait: ME.wait, blocked: ME.blocked } : null; }
function accSheet_(ss) { return logSheet_(ss, TAB_ACC, ['Time', 'Device', 'Type', 'Action', 'Record']); }
function devSheet_(ss) {
  let sh = ss.getSheetByName(TAB_DEV);
  if (!sh) {
    sh = logSheet_(ss, TAB_DEV, DEV_HDR);
    dropdown_(sh, 4, ['MASTER', 'USER'], true); dropdown_(sh, 5, ['YES', 'NO'], true); dropdown_(sh, 6, ['ACTIVE', 'WAITING', 'BLOCKED'], true);
  }
  return sh;
}
function devList_(ss) {
  const c = cacheGet_('devices');
  if (c) return c;
  const sh = devSheet_(ss), n = sh.getLastRow() - 1, out = [];
  if (n > 0) sh.getRange(2, 1, n, DEV_HDR.length).getDisplayValues().forEach(function (v, i) {
    const id = v[0].trim(), st = v[5].trim().toUpperCase();
    if (id) out.push({ row: i + 2, id: id, name: unsafe_(v[1]).trim(), kind: unsafe_(v[2]).trim(), master: v[3].trim().toUpperCase() === 'MASTER', edit: yes_(v[4]),
      wait: st === 'WAITING', blocked: st !== 'ACTIVE' && st !== 'WAITING', first: v[6], last: v[7], opens: Number(v[8]) || 0 });
  });
  cachePut_('devices', out, 60);
  return out;
}
function devClear_() { cacheDrop_('devices'); }
function devFind_(ss, id) { return devList_(ss).filter(function (d) { return d.id === id; })[0] || null; }
function accLog_(d, action, rec) {
  if (!d || d.master) return;
  try { logRow_(accSheet_(ss_()), [now_(), d.name, d.kind, action, String(rec || '').slice(0, 300)]); } catch (err) {}
}
function devTouch_(ss, d, isOpen) { // "Last seen" at most every 10 minutes, "Opens" at most every 30 minutes
  try {
    const kO = 'open_' + d.id, kT = 'seen_' + d.id, open = isOpen && !cacheGet_(kO);
    if (!open && cacheGet_(kT)) return;
    const sh = devSheet_(ss);
    if (sh.getRange(d.row, 1).getDisplayValue().trim() !== d.id) { devClear_(); return; }
    sh.getRange(d.row, 3).setValue(safe_(d.kind));
    sh.getRange(d.row, 8).setValue(now_());
    if (open) { sh.getRange(d.row, 9).setValue(String(d.opens + 1)); accLog_(d, 'Open app', ''); cachePut_(kO, 1, 1800); }
    cachePut_(kT, 1, 600);
    devClear_();
  } catch (err) {}
}
// returns null when the call may continue, or the answer to send back
function checkAccess_(ss, b, need) {
  const id = didOf_(b.did), d = id ? devFind_(ss, id) : null;
  ME = null;
  if (!d) return { ok: false, code: 'REGISTER', error: tr('Name this device to get started.') };
  if (kindOf_(b.kind)) d.kind = kindOf_(b.kind);
  ME = d;
  if (d.wait) return { ok: false, code: 'WAIT', error: tr('This device is waiting for approval. Ask the owner to approve it on a master device.'), me: meOut_() };
  if (d.blocked) return { ok: false, code: 'BLOCKED', error: tr('This device is blocked. Contact the owner of this app.'), me: meOut_() };
  if (need === 'master' && !d.master) return { ok: false, error: tr('Only a master device can do this.'), me: meOut_() };
  if (need === 'edit' && !d.master && !d.edit) {
    accLog_(d, 'Refused: no permission to edit', '');
    return { ok: false, error: tr('This device can only view. Ask a master device for permission to edit.'), me: meOut_() };
  }
  devTouch_(ss, d, b.fn === 'load');
  return null;
}
// registers a new device, or renames the one that is calling
function register_(ss, did, name, kind) {
  const id = didOf_(did), n = String(name || '').replace(/\s+/g, ' ').trim(), key = function (s) { return s.toLowerCase().replace(/\s/g, ''); };
  if (!id) throw new Error(tr('This browser cannot store app data. Turn off private browsing and try again.'));
  if (!n) throw new Error(tr('{0} is required', tr('Device name')));
  if (n.length > 30) throw new Error(tr('{0} is too long', tr('Device name')));
  return lock_(function () {
    devClear_();
    const list = devList_(ss), sh = devSheet_(ss);
    if (list.some(function (x) { return x.id !== id && key(x.name) === key(n); })) throw new Error(tr('The name "{0}" is already used by another device. Try "{0} 2".', n));
    let d = list.filter(function (x) { return x.id === id; })[0];
    if (d) {
      ME = d;
      if (d.wait) throw new Error(tr('This device is waiting for approval. Ask the owner to approve it on a master device.'));
      if (d.blocked) throw new Error(tr('This device is blocked. Contact the owner of this app.'));
      if (d.name !== n) { const old = d.name; sh.getRange(d.row, 2).setValue(safe_(n)); d.name = n; log_('Device renamed', old + ' > ' + n, ''); }
    } else {
      const first = !list.some(function (x) { return x.master; }), wait = !first && settings_().newDevices !== 'View only';
      if (!first && list.filter(function (x) { return x.wait; }).length >= MAX_WAIT) throw new Error(tr('Too many devices are waiting for approval. Contact the owner of this app.'));
      d = { id: id, name: n, kind: kindOf_(kind), master: first, edit: first, wait: wait, blocked: false, opens: 0 };
      const row = sh.getLastRow() + 1;
      room_(sh, row);
      sh.getRange(row, 1, 1, 9).setNumberFormat('@').setValues([[id, safe_(n), safe_(d.kind), first ? 'MASTER' : 'USER', first ? 'YES' : 'NO', wait ? 'WAITING' : 'ACTIVE', now_(), now_(), '0']]);
      ME = d;
      if (first) log_('Device registered', n, 'First device, now the master'); else accLog_(d, wait ? 'New device, waiting for approval' : 'New device, view only', '');
    }
    devClear_();
    return true;
  });
}

// ---------- Master only ----------
function getAccessLog_() { return lastRows_(ss_().getSheetByName(TAB_ACC), 5, 500); }
function getDevices_() { // h = a stand-in for the device ID, because the real ID works like a key
  return devList_(ss_()).map(function (d) {
    return { h: hash_(d.id), name: d.name, kind: d.kind, master: d.master, edit: d.master || d.edit, wait: d.wait, blocked: d.blocked, first: d.first, last: d.last, opens: d.opens, me: !!ME && ME.id === d.id };
  }).sort(function (a, b) { return (b.wait - a.wait) || (b.me - a.me) || (b.master - a.master) || (a.last < b.last ? 1 : -1); });
}
function setDevice_(p) {
  return lock_(function () {
    devClear_();
    const d = devList_(ss_()).filter(function (x) { return hash_(x.id) === String(p.h); })[0], sh = devSheet_(ss_()), log = [];
    if (!d) throw new Error(tr('Device not found'));
    if (ME.id === d.id) throw new Error(tr('You cannot change the device you are using now. Use another master device.'));
    if (typeof p.master === 'boolean' && p.master !== d.master) {
      sh.getRange(d.row, 4).setValue(p.master ? 'MASTER' : 'USER'); log.push(p.master ? 'now a master' : 'no longer a master');
      if (p.master && (d.wait || d.blocked)) sh.getRange(d.row, 6).setValue('ACTIVE');
    }
    if (typeof p.edit === 'boolean' && p.edit !== d.edit) { sh.getRange(d.row, 5).setValue(p.edit ? 'YES' : 'NO'); log.push(p.edit ? 'can edit' : 'can only view'); }
    if (typeof p.block === 'boolean') { sh.getRange(d.row, 6).setValue(p.block ? 'BLOCKED' : 'ACTIVE'); log.push(p.block ? 'blocked' : d.wait ? 'approved' : 'unblocked'); }
    devClear_();
    if (log.length) log_('Device changed', d.name, log.join(', '));
    return getDevices_();
  });
}
