/* ===== System export result written into each goods sheet (2026-12-22) =====
   The web computes the comparison (same as its yellow "System export" column) and sends it here;
   it goes into a column "System export" after the last column of each goods sheet (values only, colours by rule). */
var SX_SHEETS = { ME: 'ME DEPT', Radio: 'Radio DEPT', TRAN: 'TRAN DEPT', INF: 'INF DEPT', NOC: 'NOC DEPT', BIG: 'PLAN PHASE 3' };
var SX_HEAD = 'System export';
function sxCol_(sh) {
  var w = sh.getLastColumn(), h = sh.getRange(1, 1, 1, w).getDisplayValues()[0], i = h.indexOf(SX_HEAD);
  if (i >= 0) return i + 1;
  var c = w + 1; if (sh.getMaxColumns() < c) sh.insertColumnsAfter(sh.getMaxColumns(), c - sh.getMaxColumns());
  sh.getRange(1, c).setValue(SX_HEAD).setFontWeight('bold').setBackground('#FFD966').setFontColor('#000000').setWrap(true).setHorizontalAlignment('center').setVerticalAlignment('middle');
  sh.setColumnWidth(c, 130);
  var rg = sh.getRange(2, c, Math.max(1, sh.getMaxRows() - 1), 1), rules = sh.getConditionalFormatRules();
  rules.push(SpreadsheetApp.newConditionalFormatRule().whenTextStartsWith('OK').setBackground('#B7E1C1').setFontColor('#11683A').setBold(true).setRanges([rg]).build());
  rules.push(SpreadsheetApp.newConditionalFormatRule().whenTextStartsWith('Short').setBackground('#FFE58A').setFontColor('#7A5200').setBold(true).setRanges([rg]).build());
  rules.push(SpreadsheetApp.newConditionalFormatRule().whenTextStartsWith('Over').setBackground('#F4B6B6').setFontColor('#B42318').setBold(true).setRanges([rg]).build());
  rules.push(SpreadsheetApp.newConditionalFormatRule().whenTextStartsWith('Not exported').setBackground('#FFF6CC').setFontColor('#8A6D00').setRanges([rg]).build());
  sh.setConditionalFormatRules(rules);
  return c;
}
// data: { ME: [[row, text], ...], Radio: [...], ... }
function sxWrite_(u, data, info) {
  if (!(u.role === 'admin' || normPerms_(u).imp)) return deny_();
  var ss = SpreadsheetApp.getActive(), out = [];
  var lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    Object.keys(data || {}).forEach(function (k) {
      var sh = ss.getSheetByName(SX_SHEETS[k]); if (!sh) return;
      var n = sh.getLastRow(); if (n < 2) return;
      var flt = sh.getFilter(), saved = [];
      if (flt) { var fr = flt.getRange(); for (var fc = fr.getColumn(); fc <= fr.getLastColumn(); fc++) { var cr = flt.getColumnFilterCriteria(fc); if (cr) { saved.push([fc, cr.copy().build()]); flt.removeColumnFilterCriteria(fc); } } }
      var c = sxCol_(sh), col = []; for (var i = 2; i <= n; i++) col.push(['']);
      var cnt = 0; (data[k] || []).forEach(function (x) { var r = Number(x[0]); if (r >= 2 && r <= n) { col[r - 2][0] = String(x[1] || ''); cnt++; } });
      sh.getRange(2, c, n - 1, 1).setValues(col);
      if (info) sh.getRange(1, c).setNote('Updated ' + Utilities.formatDate(new Date(), 'America/Port-au-Prince', 'yyyy-MM-dd HH:mm') + ' by ' + u.username + '\n' + info);
      if (saved.length) { SpreadsheetApp.flush(); saved.forEach(function (s) { flt.setColumnFilterCriteria(s[0], s[1]); }); }
      out.push(SX_SHEETS[k] + ' ' + cnt);
    });
    return { ok: true, written: out.join(', ') };
  } finally { lock.releaseLock(); }
}
/* doPost: case 'sxWrite': return json_(sxWrite_(u, req.data, req.info)); */
