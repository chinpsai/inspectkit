// INSPECTKIT - Apps Script backend (phase 1: login, profile, master lists)
const VERSION = '1.1.0';
const T = {
  tc:  { sheet: 'TownCouncils', cols: ['Town Council'] },
  bld: { sheet: 'Buildings',    cols: ['Block / Building', 'Address', 'Town Council', 'Installation Licence No.'] },
  lic: { sheet: 'Licenses',     cols: ['Licence No.', 'Holder', 'Valid from', 'Valid to'] }
};
const SEED_TC = ['HBPTC', 'MYTTC', 'SBTC', 'NSTC', 'WCTC', 'CCKTC', 'JBTC', 'PRPTC & SKTC', 'AMKTC'];

function doGet(e) {
  if (e && e.parameter && e.parameter.json)
    return ContentService.createTextOutput(JSON.stringify({ ok: true, msg: 'InspectKit API is running' })).setMimeType(ContentService.MimeType.JSON);
  setup_();
  return HtmlService.createTemplateFromFile('app').evaluate()
    .setTitle('InspectKit')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover');
}

// Run once from the editor (Run > setup) to create the sheets and authorise.
function setup() { setup_(); folder_(); }

function include(f) { return HtmlService.createHtmlOutputFromFile(f).getContent(); }

function ss_() { return SpreadsheetApp.getActiveSpreadsheet(); }
function pin_(v) { v = String(v == null ? '' : v).trim(); return /^\d+$/.test(v) ? ('0000' + v).slice(-Math.max(4, v.length)) : v; }
function fmt_(v) { return v instanceof Date ? Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd') : String(v == null ? '' : v); }

function setup_() {
  const ss = ss_();
  let u = ss.getSheetByName('Users');
  if (!u) {
    u = ss.insertSheet('Users');
    u.getRange('B:B').setNumberFormat('@');
    u.getRange(1, 1, 3, 3).setValues([['Name', 'PIN', 'Role (Admin or Borrower)'], ['Admin', '1234', 'Admin'], ['Staff 1', '1111', 'User']]);
    u.getRange(1, 1, 1, 3).setFontWeight('bold'); u.setFrozenRows(1); u.setColumnWidth(3, 190);
  }
  if (!ss.getSheetByName('Reports')) {
    const r = ss.insertSheet('Reports');
    r.getRange(1, 1, 1, 8).setValues([['ID', 'Inspection date', 'Installation', 'Address', 'Licence No.', 'Submitted by', 'Drive link', 'Created']]).setFontWeight('bold');
    r.getRange('B:B').setNumberFormat('@'); r.setFrozenRows(1);
  }
  Object.keys(T).forEach(k => {
    if (ss.getSheetByName(T[k].sheet)) return;
    const sh = ss.insertSheet(T[k].sheet);
    sh.getRange(1, 1, 1, T[k].cols.length + 1).setValues([['ID'].concat(T[k].cols)]).setFontWeight('bold');
    sh.getRange(2, 2, 500, T[k].cols.length).setNumberFormat('@');
    sh.setFrozenRows(1);
    if (k == 'tc') sh.getRange(2, 1, SEED_TC.length, 2).setValues(SEED_TC.map(n => [Utilities.getUuid(), n]));
  });
}

function findUser_(name, pin) {
  const rows = ss_().getSheetByName('Users').getDataRange().getValues();
  const n = String(name || '').trim().toLowerCase(), p = pin_(pin);
  if (!n || !p) return null;
  for (let i = 1; i < rows.length; i++) {
    const r = rows[i];
    if (String(r[0]).trim().toLowerCase() == n && pin_(r[1]) == p)
      return { name: String(r[0]).trim(), admin: String(r[2]).trim().toLowerCase() == 'admin', row: i + 1 };
  }
  return null;
}

function rows_(k) {
  const sh = ss_().getSheetByName(T[k].sheet);
  return sh.getDataRange().getValues().slice(1).filter(r => r[0])
    .map(r => ({ id: String(r[0]), v: T[k].cols.map((c, i) => fmt_(r[i + 1])) }));
}

function state_(user) {
  const cols = {}, data = {};
  Object.keys(T).forEach(k => { cols[k] = T[k].cols; data[k] = rows_(k); });
  const reports = ss_().getSheetByName('Reports').getDataRange().getValues().slice(1).filter(r => r[0])
    .map(r => ({ id: String(r[0]), date: fmt_(r[1]), name: String(r[2]), by: String(r[5]), url: String(r[6]) })).reverse().slice(0, 40);
  return { me: user.name, admin: user.admin, ver: VERSION, cols: cols, data: data, reports: reports };
}

function folder_() {
  const p = PropertiesService.getScriptProperties(), id = p.getProperty('REP_FOLDER');
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} }
  const f = DriveApp.createFolder('InspectKit Reports'); p.setProperty('REP_FOLDER', f.getId()); return f;
}

function lock_(fn) {
  const l = LockService.getScriptLock(); l.waitLock(15000);
  try { return fn(); } finally { l.releaseLock(); }
}

// Called by the app screen (google.script.run)
function rpc(p) {
  try {
    setup_();
    const q = JSON.parse(p);
    const name = String(q.name || '').trim();
    const lk = 'fail_' + name.toLowerCase(), cache = CacheService.getScriptCache();
    if (Number(cache.get(lk) || 0) >= 5) return { error: 'Too many wrong attempts. Try again in 10 minutes.', auth: false };
    const user = findUser_(name, q.pin);
    if (!user) { cache.put(lk, String(Number(cache.get(lk) || 0) + 1), 600); return { error: 'Wrong name or PIN.', auth: false }; }
    cache.remove(lk);

    if (q.a == 'save' || q.a == 'del') {
      if (!user.admin) return { error: 'Only admins can change the master list.', state: state_(user) };
      const k = q.t; if (!T[k]) return { error: 'Unknown list.' };
      return lock_(() => {
        const sh = ss_().getSheetByName(T[k].sheet);
        const ids = sh.getRange(1, 1, Math.max(sh.getLastRow(), 1), 1).getValues();
        let at = 0;
        for (let i = 1; i < ids.length; i++) if (ids[i][0] == q.id) { at = i + 1; break; }
        if (q.a == 'del') { if (at) sh.deleteRow(at); return { state: state_(user) }; }
        const v = (q.v || []).slice(0, T[k].cols.length).map(x => String(x || '').trim());
        if (!v[0]) return { error: 'The first field cannot be empty.' };
        while (v.length < T[k].cols.length) v.push('');
        if (at) sh.getRange(at, 2, 1, v.length).setValues([v]);
        else { const r = sh.getLastRow() + 1; sh.getRange(r, 1, 1, v.length + 1).setValues([[Utilities.getUuid()].concat(v)]); }
        return { state: state_(user) };
      });
    }
    if (q.a == 'rep') {
      if (!q.b64 || !q.meta) return { error: 'Nothing to upload.' };
      const fname = String(q.fname || 'EI-R1.pdf').replace(/[\\/:*?"<>|]/g, '_');
      const f = folder_().createFile(Utilities.newBlob(Utilities.base64Decode(q.b64), 'application/pdf', fname));
      f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
      return lock_(() => {
        const sh = ss_().getSheetByName('Reports'), m = q.meta, r = sh.getLastRow() + 1;
        sh.getRange(r, 1, 1, 8).setValues([[Utilities.getUuid(), String(m.date || ''), String(m.name || ''), String(m.address || ''), String(m.licNo || ''), user.name, f.getUrl(), new Date().toISOString()]]);
        return { url: f.getUrl(), state: state_(user) };
      });
    }
    if (q.a == 'pin') {
      if (String(q.old || '') !== String(q.pin || '')) return { error: 'Current PIN is not correct.' };
      if (!/^\d{4,8}$/.test(String(q.nw || ''))) return { error: 'New PIN must be 4 to 8 digits.' };
      return lock_(() => {
        ss_().getSheetByName('Users').getRange(user.row, 2).setNumberFormat('@').setValue(String(q.nw));
        return { state: state_(user) };
      });
    }
    return { state: state_(user) };
  } catch (err) {
    return { error: 'Server error: ' + err.message };
  }
}
