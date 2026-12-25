// Version 1.1.1 - collects every text used by the app into apps-script/Text.js (existing translations are kept)
const fs = require('fs'), path = require('path'), dir = path.join(__dirname, '../apps-script');
const src = f => fs.readFileSync(path.join(dir, f), 'utf8'), keys = new Set();
const files = fs.readdirSync(dir).filter(f => /\.(js|html)$/.test(f) && f !== 'Text.js');
const add = s => keys.add(s.replace(/\\(['\\])/g, '$1'));
for (const f of files) {
  const s = src(f), S = "'((?:[^'\\\\\\n]|\\\\.)*)'";
  for (const m of s.matchAll(new RegExp('\\b(?:tr|T)\\(\\s*' + S, 'g'))) add(m[1]);
  // tr(a ? 'x' : 'y'), count(n, 'one', 'many'), b('label', ...)
  for (const m of s.matchAll(/\b(?:tr|T)\((?!')((?:'(?:[^'\\]|\\.)*'|[^()']|\([^()]*\))*)\)/g)) for (const q of m[1].matchAll(new RegExp("[?:]\\s*" + S, 'g'))) add(q[1]);
  for (const m of s.matchAll(new RegExp('\\bcount\\(.{1,60}?,\\s*' + S + ',\\s*' + S, 'g'))) { add(m[1]); add(m[2]); }
  for (const m of s.matchAll(new RegExp('\\bb\\((?:[^()\']*\\?\\s*)?' + S + '(?:\\s*:\\s*' + S + ')?,\\s*\\{', 'g'))) { add(m[1]); if (m[2]) add(m[2]); }
}
'January February March April May June July August September October November December Active Overdue Returned Unpaid Borrowed Comma Dot On Off Terracotta Walnut Ink'.split(' ').forEach(add);
['Wait for approval', 'View only'].forEach(add);
const vm = require('vm'), c = {}; vm.createContext(c);
vm.runInContext(src('Core.js') + src('Package_Library.js') + ';this.X=[CORE_SETTINGS,PACKAGES]', c);
for (const r of [...c.X[0], ...Object.values(c.X[1]).flatMap(p => p.settings)]) { add(r[1]); if (r[4]) add(r[4]); }
for (const p of Object.values(c.X[1])) add(p.tagline);
let old = {};
try { const o = {}; vm.createContext(o); vm.runInContext(src('Text.js') + ';this.X=TEXT', o); old = o.X; } catch (e) {}
const q = s => "'" + s.replace(/\\/g, '\\\\').replace(/'/g, "\\'").replace(/\n/g, '\\n') + "'";
const out = `/** Version ${JSON.parse(JSON.stringify((src('Config.js').match(/VERSION = '([\d.]+)'/) || [])[1]))} - Text: every text of the app in one place.
 *  To translate the app, change only the part AFTER the colon. Keep {0}, {1}, ... where they are.
 */
function tr(k) {
  const a = arguments;
  return String(TEXT[k] || k).replace(/\\{(\\d)\\}/g, function (m, i) { return a[+i + 1] === undefined ? m : a[+i + 1]; });
}
const TEXT = {
${[...keys].filter(k => /[A-Za-z]/.test(k)).sort((a, b) => a.localeCompare(b)).map(k => '  ' + q(k) + ': ' + q(old[k] || k)).join(',\n')}
};
`;
fs.writeFileSync(path.join(dir, 'Text.js'), out);
console.log(keys.size + ' texts');
