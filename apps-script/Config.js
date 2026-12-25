/** Version 1.1.1 - Config: the only file you may want to edit, plus setup() and the web page.
 *
 *  FIRST STEP: change the values below if you like, save, then run setup() from the Apps Script editor.
 *  setup() creates a NEW spreadsheet in your own Google Drive and remembers its ID in Script Properties.
 *  This code holds no IDs, tokens or secrets, so the same code works for everyone. See GUIDE.md.
 */
const CONFIG = {
  // Which ready-made package setup() installs. Available now: 'LIBRARY'
  PACKAGE: 'LIBRARY',
  // How the spreadsheet reads typed dates and numbers. 'en_GB' = 31/12/2026 and 1,000.50. 'in_ID' = 31/12/2026 and 1.000,50
  LOCALE: 'en_GB',
  // "Need help?" contact shown in the About menu. Leave both empty to hide it.
  HELP: {
    WHATSAPP: '', // international format, digits only, e.g. '6281234567890'
    EMAIL: ''
  }
};
const VERSION = '1.1.1';

// ---------- Script Properties ----------
function prop_(k) { return PropertiesService.getScriptProperties().getProperty(k); }
function setProp_(k, v) { PropertiesService.getScriptProperties().setProperty(k, String(v)); }
let SS_C = null;
function ss_() {
  if (SS_C) return SS_C;
  const id = prop_('SS_ID');
  if (!id) throw new Error(tr('This app is not set up yet. The owner needs to run setup() in the Apps Script editor.'));
  return (SS_C = SpreadsheetApp.openById(id));
}
function pack_() {
  const p = PACKAGES[prop_('PACKAGE') || CONFIG.PACKAGE];
  if (!p) throw new Error(tr('Unknown package: {0}', prop_('PACKAGE') || CONFIG.PACKAGE));
  return p;
}

// ---------- Web page ----------
function doGet() {
  let s = null;
  try { s = settings_(); } catch (err) {}
  const p = pack_(), name = s ? s.appName : p.name;
  const t = HtmlService.createTemplateFromFile('Index');
  // values for the page are sent as JSON; "<" is escaped so they are safe inside <script>
  t.BOOT = JSON.stringify({ version: VERSION, name: name, business: s ? s.businessName : '', theme: s ? s.theme : p.theme,
    tagline: p.tagline, scene: p.scene, text: TEXT, help: { wa: CONFIG.HELP.WHATSAPP.replace(/\D/g, ''), email: CONFIG.HELP.EMAIL.trim() } })
    .replace(/</g, '\\u003c').replace(/\u2028|\u2029/g, ' ');
  return t.evaluate().setTitle(name)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover');
}
// Called by the page through google.script.run. Everything travels as JSON text.
// IMPORTANT: the page can call every function whose name does not end with _ . Give every new function a name ending with _
// so that it can only be reached through api(), where the device is checked first.
function api(s) {
  let b = null;
  try { b = JSON.parse(s); } catch (err) {}
  return JSON.stringify(api_(b || {}));
}

// ---------- SETUP: run once from the editor. Safe to run again: it never deletes data. ----------
function setup() {
  // visitors of the web page can call any public function, so make sure the owner is running this from the editor
  if (Session.getActiveUser().getEmail() !== Session.getEffectiveUser().getEmail()) throw new Error('Only the owner can run setup().');
  let ss = null;
  const old = prop_('SS_ID');
  if (old) {
    try { ss = SpreadsheetApp.openById(old); }
    catch (err) {
      // never replace an existing spreadsheet silently: it may only be a temporary Google error
      throw new Error('The spreadsheet of this app cannot be opened. If you deleted it and want a new one, remove SS_ID in Project Settings > Script Properties, then run setup() again. Google said: ' + err.message);
    }
    Logger.log('Using the existing spreadsheet: ' + ss.getUrl());
  }
  if (!PACKAGES[CONFIG.PACKAGE]) throw new Error('Unknown PACKAGE "' + CONFIG.PACKAGE + '" in Config. Available: ' + Object.keys(PACKAGES).join(', '));
  if (!ss) {
    ss = SpreadsheetApp.create(PACKAGES[CONFIG.PACKAGE].name);
    setProp_('PACKAGE', CONFIG.PACKAGE);
    setProp_('SS_ID', ss.getId());
    ss.setSpreadsheetLocale(CONFIG.LOCALE);
    Logger.log('New spreadsheet created: ' + ss.getUrl());
  } else if (prop_('PACKAGE') !== CONFIG.PACKAGE) {
    Logger.log('NOTE: this app was installed with the package ' + prop_('PACKAGE') + '. It is not changed. For another package, create a new Apps Script project.');
  }
  SS_C = ss;
  prepareSheets_(ss);
  applySchema_(ss);
  ss.setSpreadsheetTimeZone(settings_(true).timeZone);
  ss.getSheets().forEach(function (sh) { // remove the empty default tab
    if (sh.getLastRow() === 0 && /1$/.test(sh.getName())) { try { ss.deleteSheet(sh); } catch (err) {} }
  });
  installEditTrigger_(ss);
  setBackup_(settings_().dailyBackup === 'On');
  Logger.log('SETUP COMPLETE. Next step: Deploy > New deployment > Web app (see GUIDE.md).');
  return ss.getUrl();
}
function installEditTrigger_(ss) {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'onSheetEdit') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('onSheetEdit').forSpreadsheet(ss).onEdit().create();
}
