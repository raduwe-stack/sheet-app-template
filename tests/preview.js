// Version 1.1.2 - builds tests/preview.html: the whole app running in one browser page on simulated Google services.
// Run: node tests/preview.js   then open tests/preview.html
const fs = require('fs'), path = require('path'), dir = path.join(__dirname, '../apps-script'), rd = f => fs.readFileSync(path.join(dir, f), 'utf8');
const js = fs.readFileSync(path.join(__dirname, 'mock.js'), 'utf8') + ';(function(){' + ['Text', 'Access', 'Config', 'Core', 'LoanFlow', 'Package_Library', 'Reports'].map(f => rd(f + '.js')).join('\n') +
  `;HtmlService.createTemplateFromFile=function(){const t={evaluate(){window.PAGE_BOOT=t.BOOT;return{setTitle(){return this},addMetaTag(){return this}}}};return t};
  setup();doGet();const fresh=()=>{SS_C=null;SET_C=null;SCH_C=null;ME=null;DATE_C={}};window.SERVER=s=>{fresh();return api(s)};
  const mk=(ok,no)=>({withSuccessHandler:f=>mk(f,no),withFailureHandler:f=>mk(ok,f),api:s=>setTimeout(()=>{if(window.OFFLINE)return no(new Error('x'));ok(window.SERVER(s))},window.DELAY||150)});
  window.google={script:{run:mk(()=>{},()=>{})}};})();`;
const html = rd('Index.html').replace('<script>const BOOT = <?!= BOOT ?>;</script>', () => '<script>' + js.replace(/<\/script/g, '<\\/script') + '</script><script>const BOOT = JSON.parse(window.PAGE_BOOT);</script>');
fs.writeFileSync(path.join(__dirname, 'preview.html'), html); console.log('tests/preview.html');
