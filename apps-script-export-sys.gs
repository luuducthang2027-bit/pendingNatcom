/* ===== System export (WMS Export_Summary) – 2026-12-22 =====
   The web reads the Export_Summary file (only stock out = Stocks DUMEZ = NATCOM_NEW), and saves the lines
   here in the hidden sheet EXPORT_SYS. The web compares them with each goods line: decision (DC) + branch + goods code. */
var X_SHEET = 'EXPORT_SYS', X_HEAD = ['Sig', 'Date out', 'Export code', 'Branch', 'DC', 'Code', 'Name', 'Qty', 'Stock receiver', 'Interpretation', 'File', 'Imported', 'Stock out'];
function xSheet_() {
  var ss = SpreadsheetApp.getActive(), sh = ss.getSheetByName(X_SHEET);
  if (!sh) {
    sh = ss.insertSheet(X_SHEET); sh.getRange(1, 1, 3000, X_HEAD.length).setNumberFormat('@');
    sh.getRange(1, 1, 1, X_HEAD.length).setValues([X_HEAD]).setFontWeight('bold').setBackground('#1F3864').setFontColor('#ffffff');
    sh.setFrozenRows(1); sh.hideSheet();
  }
  return sh;
}
function expList_(u) {
  var sh = xSheet_(), n = sh.getLastRow(), rows = [];
  if (n > 1) rows = sh.getRange(2, 1, n - 1, X_HEAD.length).getDisplayValues().map(function (r) { return [r[1], r[2], r[3], r[4], r[5], Number(r[7]) || 0, r[10], r[12] || 'NEW']; });
  return { ok: true, rows: rows, info: PropertiesService.getScriptProperties().getProperty('expInfo') || '' };
}
// lines: [{sig, date, px, br, dc, code, name, qty, rcv, note}], same sig is never saved twice
function expImport_(u, lines, file) {
  if (!(u.role === 'admin' || normPerms_(u).imp)) return deny_();
  if (!lines || !lines.length) return { ok: false, error: 'No export lines from Stocks DUMEZ (NATCOM_NEW)' };
  var lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    var sh = xSheet_(), n = sh.getLastRow(), seen = {};
    if (n > 1) sh.getRange(2, 1, n - 1, 1).getValues().forEach(function (r) { seen[r[0]] = 1; });
    var now = Utilities.formatDate(new Date(), 'America/Port-au-Prince', 'yyyy-MM-dd HH:mm'), add = [];
    lines.forEach(function (x) { var s = String(x.sig || ''); if (!s || seen[s]) return; seen[s] = 1;
      add.push([s, x.date, x.px, x.br, x.dc, x.code, x.name, String(x.qty), x.rcv, x.note, file || '', now, x.wh || 'NEW'].map(function (v) { return String(v == null ? '' : v).slice(0, 2000); })); });
    if (add.length) { sh.getRange(sh.getLastRow() + 1, 1, add.length, X_HEAD.length).setNumberFormat('@').setValues(add); }
    var info = now + ' · ' + (file || '') + ' · +' + add.length + ' new lines (' + (lines.length - add.length) + ' already saved) · by ' + u.username;
    PropertiesService.getScriptProperties().setProperty('expInfo', info);
    log_(u.username, 'expImport', info);
    var res = expList_(u); res.added = add.length; res.skipped = lines.length - add.length; return res;
  } finally { lock.releaseLock(); }
}
function expClear_(u) {
  if (u.role !== 'admin') return deny_();
  var sh = xSheet_(), n = sh.getLastRow(); if (n > 1) sh.getRange(2, 1, n - 1, X_HEAD.length).clearContent();
  PropertiesService.getScriptProperties().setProperty('expInfo', 'cleared ' + Utilities.formatDate(new Date(), 'America/Port-au-Prince', 'yyyy-MM-dd HH:mm') + ' by ' + u.username);
  return expList_(u);
}
/* doPost cases (added next to case 'trans'):
   case 'expList': return json_(expList_(u));
   case 'expImport': return json_(expImport_(u, req.lines, req.file));
   case 'expClear': return json_(expClear_(u)); */
