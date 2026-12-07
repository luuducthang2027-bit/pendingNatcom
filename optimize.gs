
/* ---------------- performance: keep formulas only where there is data ---------------- */
// sheet -> [sentinel formula column, empty rows of formulas to keep below the data]
var W_FILL = { 'ME DEPT': [7, 200], 'Radio DEPT': [7, 200], 'TRAN DEPT': [7, 200], 'INF DEPT': [7, 200], 'NOC DEPT': [7, 200], 'DATA': [3, 500], 'INVENTORY': [6, 1000] };

function lastDataRow_(sh, cols) {
  var n = sh.getLastRow(); if (n < 2) return 1;
  var w = Math.max.apply(null, cols), v = sh.getRange(2, 1, n - 1, w).getValues();
  for (var i = v.length - 1; i >= 0; i--) for (var k = 0; k < cols.length; k++) if (v[i][cols[k] - 1] !== '') return i + 2;
  return 1;
}
// copy the formula cells (relative, R1C1) of the last formula row above r1 into rows r1..r2; input cells are left alone
function fillFormulas_(sh, r1, r2) {
  var sent = (W_FILL[sh.getName()] || [7])[0];
  var src = r1 - 1;
  while (src > 1 && !sh.getRange(src, sent).getFormula()) src--;
  if (src < 2) return;
  var w = sh.getLastColumn(), f = sh.getRange(src, 1, 1, w).getFormulasR1C1()[0], n = r2 - r1 + 1;
  if (r2 > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), r2 - sh.getMaxRows());
  for (var c = 0; c < w; c++) {
    if (!f[c]) continue;
    var dest = sh.getRange(r1, c + 1, n, 1), cur = dest.getFormulas(), vals = dest.getValues(), out = [], ok = true;
    for (var i = 0; i < n; i++) { if (vals[i][0] !== '' && !cur[i][0]) { ok = false; break; } out.push([f[c]]); }
    if (ok) dest.setFormulasR1C1(out);
  }
}
// called from onEdit: typing/pasting below the kept formula rows adds the formulas automatically
function autoFillFormulas_(e) {
  try {
    if (!e || !e.range) return;
    var sh = e.range.getSheet(), cfg = W_FILL[sh.getName()]; if (!cfg) return;
    var r1 = Math.max(2, e.range.getRow()), r2 = e.range.getLastRow(); if (r2 < r1) return;
    var g = sh.getRange(r1, cfg[0], r2 - r1 + 1, 1).getFormulas();
    if (g.every(function (x) { return x[0]; })) return;
    fillFormulas_(sh, r1, r2);
  } catch (err) { console.error(err); }
}
/** Run once (and again any time): removes formulas from empty rows far below the data. */
function optimizeSheet() {
  var ss = SpreadsheetApp.getActive(), log = [];
  var dataCols = { 'DATA': [1, 2], 'INVENTORY': [1, 2, 3, 5] };
  Object.keys(W_FILL).forEach(function (name) {
    var sh = ss.getSheetByName(name); if (!sh) return;
    var L = lastDataRow_(sh, dataCols[name] || [1, 3, 6, 10]), keep = L + W_FILL[name][1], max = sh.getLastRow();
    if (keep < max) sh.getRange(keep + 1, 1, max - keep, sh.getLastColumn()).clearContent();
    log.push(name + ': data to row ' + L + ', formulas kept to ' + Math.min(keep, max) + ' (cleared ' + Math.max(0, max - keep) + ' rows)');
  });
  var ds = ss.getSheetByName('DECISION SUMMARY');
  if (ds) {
    var used = Number(ds.getRange('Q6').getValue()) || 0, keepD = Math.max(400, used * 3 + 1), maxD = ds.getLastRow();
    if (keepD < maxD) { ds.getRange(keepD + 1, 1, maxD - keepD, 14).clearContent(); ds.getRange(keepD + 1, 18, maxD - keepD, 2).clearContent(); }
    log.push('DECISION SUMMARY: ' + used + ' decisions, formulas kept to row ' + Math.min(keepD, maxD));
  }
  SpreadsheetApp.flush();
  Logger.log(log.join('\n'));
}

// after a script import (onEdit does not fire): make sure formulas reach past the new data
function topUpFormulas_() {
  var ss = SpreadsheetApp.getActive(), dataCols = { 'DATA': [1, 2], 'INVENTORY': [1, 2, 3, 5] };
  Object.keys(W_FILL).forEach(function (name) {
    var sh = ss.getSheetByName(name); if (!sh) return;
    var cfg = W_FILL[name], L = lastDataRow_(sh, dataCols[name] || [1, 3, 6, 10]), n = sh.getLastRow(); if (n < 2) return;
    var f = sh.getRange(2, cfg[0], n - 1, 1).getFormulas(), lastF = 1;
    for (var r = f.length - 1; r >= 0; r--) if (f[r][0]) { lastF = r + 2; break; }
    if (lastF < L + Math.floor(cfg[1] / 2)) fillFormulas_(sh, lastF + 1, L + cfg[1]);
  });
}
