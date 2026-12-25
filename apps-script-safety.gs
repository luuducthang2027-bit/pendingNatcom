/* ===== Data safety (2026-12-24) – lives in the Apps Script project "pendingnew2026" =====
   1) backup      : every 2 days all input sheets are copied to the file "SAO LUU - Pending Natcom" (last 10 copies kept)
   2) recycle bin : a deleted line / trip is first copied to the sheet DELETED_LINES; the admin can restore it on the web
   3) save_       : a line is written only if the sheet row still holds the line the user was looking at,
                    and delete respects the user's branches
*/
var BK_KEEP = 10, BK_FILE = 'SAO LUU - Pending Natcom', DL_SHEET = 'DELETED_LINES';
var DL_HEAD = ['ID', 'Time', 'User', 'Dept', 'Sheet row', 'Branch', 'Decision', 'Goods', 'Quantity', 'Restored', 'Data (JSON)'];

// No time trigger (that would need one more Google permission): the web app asks "rev" every 20 s in the background,
// and the first request after 2 days makes the copy. Nobody waits for it and it does not hold the write lock.
var BK_EVERY = 2 * 86400000;
function bkDue_() {
  try {
    var p = PropertiesService.getScriptProperties(), c = CacheService.getScriptCache();
    if (Date.now() - Number(p.getProperty('BK_AT') || 0) < BK_EVERY || c.get('bk_run')) return;
    c.put('bk_run', '1', 600);
    p.setProperty('BK_AT', String(Date.now() - BK_EVERY + 2 * 3600000)); // if it fails: try again in 2 hours
    backupNow_('auto');
  } catch (e) { console.error('bkDue_: ' + e); }
}

function bkFile_() {
  var p = PropertiesService.getScriptProperties(), id = p.getProperty('BK_ID');
  if (id) { try { return SpreadsheetApp.openById(id); } catch (e) { console.error('backup file: ' + e); } }
  var f = SpreadsheetApp.create(BK_FILE);
  f.getSheets()[0].setName('LOG').appendRow(['Copy', 'Time', 'By', 'Sheets', 'Rows', 'Result']);
  p.setProperty('BK_ID', f.getId());
  return f;
}
function backupNow_(by) {
  var p = PropertiesService.getScriptProperties(), tz = 'America/Port-au-Prince', now = new Date();
  var tag = Utilities.formatDate(now, tz, 'yyMMdd-HHmm'), out = [], rows = 0;
  try {
    var ss = SpreadsheetApp.getActive(), bk = bkFile_(), log = bk.getSheetByName('LOG');
    var names = W_DEPTS.map(function (d) { return d.sheet; }).concat(['LISTS', W_USERS_SHEET, T_SHEET, DL_SHEET, 'DATA']);
    names.forEach(function (nm) {
      var sh = ss.getSheetByName(nm); if (!sh) return;
      var n = sh.getLastRow(), w = sh.getLastColumn(); if (n < 1 || w < 1) return;
      var src = sh.getRange(1, 1, n, w), v = src.getValues(), fx = src.getFormulas();
      var c = sh.copyTo(bk).setName(nm + ' ' + tag); c.showSheet();
      if (c.getFilter()) c.getFilter().remove();
      if (c.getMaxRows() > n + 1) c.deleteRows(n + 2, c.getMaxRows() - n - 1);
      if (c.getMaxColumns() > w) c.deleteColumns(w + 1, c.getMaxColumns() - w);
      for (var j = 0; j < w; j++) { // formulas -> values (their source sheets are not in the backup file)
        var has = false; for (var i = 0; i < n; i++) if (fx[i][j]) { has = true; break; }
        if (has) c.getRange(1, j + 1, n, 1).setValues(v.map(function (r) { return [r[j]]; }));
      }
      out.push(nm); rows += n - 1;
    });
    SpreadsheetApp.flush();
    log.appendRow([tag, Utilities.formatDate(now, tz, 'yyyy-MM-dd HH:mm'), by, out.join(', '), rows, 'OK']);
    var tags = {}; bk.getSheets().forEach(function (s) { var m = s.getName().match(/ (\d{6}-\d{4})$/); if (m) (tags[m[1]] = tags[m[1]] || []).push(s); });
    Object.keys(tags).sort().reverse().slice(BK_KEEP).forEach(function (t) { tags[t].forEach(function (s) { bk.deleteSheet(s); }); });
    p.setProperty('BK_INFO', JSON.stringify({ at: Utilities.formatDate(now, tz, 'dd/MM/yyyy HH:mm'), sheets: out.length, rows: rows, ok: true }));
    p.setProperty('BK_AT', String(now.getTime()));
    return { ok: true, sheets: out.length, rows: rows };
  } catch (e) {
    p.setProperty('BK_INFO', JSON.stringify({ at: Utilities.formatDate(now, tz, 'dd/MM/yyyy HH:mm'), ok: false, error: String(e.message || e).slice(0, 200) }));
    console.error('backup: ' + e); throw e;
  }
}

/* ---- recycle bin ---- */
function dlSheet_() {
  var ss = SpreadsheetApp.getActive(), sh = ss.getSheetByName(DL_SHEET);
  if (!sh) {
    sh = ss.insertSheet(DL_SHEET, ss.getNumSheets()); sh.getRange(1, 1, sh.getMaxRows(), DL_HEAD.length).setNumberFormat('@');
    sh.getRange(1, 1, 1, DL_HEAD.length).setValues([DL_HEAD]).setFontWeight('bold').setBackground('#1F3864').setFontColor('#ffffff');
    sh.setFrozenRows(1); sh.hideSheet();
  }
  return sh;
}
function dlAdd_(u, list) { // list: [{dept, row, branch, dc, goods, qty, data}]
  if (!list.length) return;
  var sh = dlSheet_(), now = Utilities.formatDate(new Date(), 'America/Port-au-Prince', 'yyyy-MM-dd HH:mm:ss');
  sh.getRange(sh.getLastRow() + 1, 1, list.length, DL_HEAD.length).setNumberFormat('@').setValues(list.map(function (x) {
    return [Utilities.getUuid().slice(0, 13), now, u.username, x.dept, String(x.row), x.branch, x.dc, x.goods, x.qty, '', JSON.stringify(x.data)].map(function (v) { return v == null ? '' : String(v); });
  }));
  SpreadsheetApp.flush();
}
function trash_() {
  var sh = dlSheet_(), n = sh.getLastRow(), k = Math.min(300, n - 1), info = {};
  try { info = JSON.parse(PropertiesService.getScriptProperties().getProperty('BK_INFO') || '{}'); } catch (e) {}
  var id = PropertiesService.getScriptProperties().getProperty('BK_ID');
  return { ok: true, backup: info, backupUrl: id ? 'https://docs.google.com/spreadsheets/d/' + id + '/edit' : '',
    rows: k > 0 ? sh.getRange(n - k + 1, 1, k, 10).getDisplayValues().reverse() : [] };
}
function restore_(u, id) {
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var bin = dlSheet_(), n = bin.getLastRow(), v = n > 1 ? bin.getRange(2, 1, n - 1, DL_HEAD.length).getDisplayValues() : [], i = -1;
    v.forEach(function (r, k) { if (r[0] === String(id)) i = k; });
    if (i < 0) return { ok: false, error: 'Line not found' };
    if (v[i][9]) return { ok: false, error: 'This line was already restored' };
    var data = JSON.parse(v[i][10]), dept = v[i][3];
    if (dept === 'TRIP') {
      if (tRead_().some(function (t) { return t.id === data.id; })) return { ok: false, error: 'This trip already exists' };
      tSheet_(T_SHEET, T_HEAD).appendRow(T_COLS.map(function (c) { return tStr_(data[c]); }));
    } else {
      var d = W_DEPTS.filter(function (x) { return x.key === dept; })[0]; if (!d) return { ok: false, error: 'Unknown department' };
      var sh = SpreadsheetApp.getActive().getSheetByName(d.sheet); clearFilter_(sh);
      var at = lastInputRow_(sh) + 1; ensureFormulaRows_(sh, at, at);
      Object.keys(data).forEach(function (c) { if (W_COLS[c] && data[c] !== '') sh.getRange(at, W_COLS[c]).setValue(wConv_(c, data[c])); });
      fitFilter_(sh); SpreadsheetApp.flush(); bumpRev_(d.sheet);
    }
    bin.getRange(i + 2, 10).setValue(Utilities.formatDate(new Date(), 'America/Port-au-Prince', 'yyyy-MM-dd HH:mm') + ' by ' + u.username);
    log_(u.username, 'restore ' + dept, v[i].slice(5, 9).join(' · '));
    return trash_();
  } finally { lock.releaseLock(); }
}

/* ---- writing ---- */
function wConv_(col, val) {
  if (val === null || val === undefined) return '';
  if ((col === 'D' || col === 'O' || col === 'S') && val && /^\d{4}-\d{2}-\d{2}$/.test(val)) { var p = val.split('-'); return new Date(+p[0], +p[1] - 1, +p[2]); }
  if ((col === 'J' || col === 'K' || col === 'M') && val !== '' && !isNaN(Number(val))) return Number(val);
  return val;
}
// chk = {A:..,C:..,F:..,J:..} as the user saw them; a different value means the row now holds another line or was changed
function sameLine_(cur, chk) {
  return Object.keys(chk || {}).every(function (c) { return !W_COLS[c] || String(cell_(cur[W_COLS[c] - 1])).trim() === String(chk[c] == null ? '' : chk[c]).trim(); });
}
// req: { dept, rows:[{r: number|null, f:{A:..,F:..}, chk:{..}}], del:[row numbers], delChk:[{..}] }
function save_(u, req) {
  var P = normPerms_(u), d = null;
  W_DEPTS.forEach(function (x) { if (x.key === req.dept) d = x; });
  if (!d) return { ok: false, error: 'Unknown department' };
  if (P.depts[d.key] !== 'edit') return { ok: false, error: 'You cannot edit ' + d.sheet };
  var allowed = {};
  (P.edit || []).forEach(function (g) { (W_GROUPS[g] || []).forEach(function (c) { allowed[c] = 1; }); });
  var brSet = P.branches === 'ALL' ? null : String(P.branches).split(',').map(function (s) { return normBranch_(s.trim().toUpperCase()); });
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var sh = SpreadsheetApp.getActive().getSheetByName(d.sheet), last = sh.getLastRow();
    var res = { added: [], updated: 0, deleted: 0 }, rows = req.rows || [], del = req.del || [], delChk = req.delChk || [];
    var codeMap = null, notFound = [];
    var codeToName = function (code) {
      if (!codeMap) { codeMap = {}; var sd = SpreadsheetApp.getActive().getSheetByName('DATA'), n = sd.getLastRow();
        if (n > 1) sd.getRange(2, 1, n - 1, 2).getValues().forEach(function (r) { var k = String(r[0]).trim(); if (!k || r[1] === '') return; if (!(k in codeMap)) codeMap[k] = r[1]; var k2 = k.replace(/^0+/, ''); if (k2 && !(k2 in codeMap)) codeMap[k2] = r[1]; }); }
      var c = String(code).trim(); return codeMap[c] || codeMap[c.replace(/^0+/, '')] || null; };
    var adds = [], ups = [];
    rows.forEach(function (it) {
      var f = it.f || (it.f = {});
      if (f.A != null) f.A = normBranch_(f.A);
      if ('G' in f) { var nm = String(f.G).trim() === '' ? '' : codeToName(f.G); if (nm === null) notFound.push(String(f.G)); else f.F = nm; delete f.G; }
      Object.keys(f).forEach(function (c) { if (!W_COLS[c]) delete f[c]; else if (!allowed[c]) throw new Error('You cannot edit column ' + c); });
      (it.r ? ups : adds).push(it);
    });
    if (adds.length && !P.add) throw new Error('You cannot add lines');
    if (del.length && !P.del) throw new Error('You cannot delete lines');
    // check every line first: nothing is written when one of them is not allowed or has moved
    var readLine = function (r, chk) {
      r = Number(r); if (!(r >= 2 && r <= last) || r % 1) throw new Error('Row ' + r + ' does not exist any more – please reload');
      var cur = sh.getRange(r, 1, 1, W_READ_COLS).getValues()[0];
      if (brSet && brSet.indexOf(normBranch_(String(cur[0]).trim().toUpperCase())) < 0) throw new Error('Row ' + r + ' is outside your branches');
      if (!sameLine_(cur, chk)) throw new Error('ROW_CHANGED');
      return cur;
    };
    if (brSet) rows.forEach(function (it) { if (it.f.A != null && it.f.A !== '' && brSet.indexOf(String(it.f.A).trim().toUpperCase()) < 0) throw new Error('Branch ' + it.f.A + ' is outside your branches'); });
    var olds = ups.map(function (it) { return readLine(it.r, it.chk); }), gone = del.map(function (r, i) { return readLine(r, delChk[i]); });
    clearFilter_(sh);
    var hist = [];
    ups.forEach(function (it, i) {
      Object.keys(it.f).forEach(function (col) {
        hist.push('row ' + it.r + ' ' + col + ': ' + String(cell_(olds[i][W_COLS[col] - 1])).slice(0, 60) + ' → ' + String(it.f[col] == null ? '' : it.f[col]).slice(0, 60));
        sh.getRange(it.r, W_COLS[col]).setValue(wConv_(col, it.f[col]));
      });
      res.updated++;
    });
    if (adds.length) {
      var start = lastInputRow_(sh) + 1, end = start + adds.length - 1;
      ensureFormulaRows_(sh, start, end);
      Object.keys(W_COLS).forEach(function (col) {
        var any = false, block = adds.map(function (it) { if (col in it.f) any = true; return [wConv_(col, it.f[col])]; });
        if (any) sh.getRange(start, W_COLS[col], adds.length, 1).setValues(block);
      });
      adds.forEach(function (it, k) { res.added.push({ tmp: it.tmp, r: start + k }); });
    }
    if (del.length) {
      dlAdd_(u, gone.map(function (cur, i) { // to the recycle bin first, then clear
        var data = {}; Object.keys(W_COLS).forEach(function (c) { data[c] = cell_(cur[W_COLS[c] - 1]); });
        return { dept: d.key, row: del[i], branch: data.A, dc: data.C, goods: data.F, qty: data.J, data: data };
      }));
      del.forEach(function (r) { Object.keys(W_COLS).forEach(function (c) { sh.getRange(r, W_COLS[c]).clearContent(); }); res.deleted++; });
    }
    fitFilter_(sh);
    SpreadsheetApp.flush();
    bumpRev_(d.sheet);
    log_(u.username, 'save ' + d.key, (JSON.stringify({ add: res.added.length, upd: res.updated, del: res.deleted }) + (hist.length ? ' | ' + hist.join('; ') : '')).slice(0, 1500));
    res.ok = true; res.rev = getRev_(); if (notFound.length) res.notFound = notFound;
    return res;
  } finally { lock.releaseLock(); }
}
function transDelete_(u, id) {
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var t = tRead_().filter(function (r) { return r.id === id; })[0]; if (!t) return { ok: false, error: 'Trip not found' };
    var row = t._row; delete t._row;
    dlAdd_(u, [{ dept: 'TRIP', row: row, branch: t.branch, dc: t.decision, goods: t.from + ' -> ' + t.to, qty: '', data: t }]);
    tSheet_(T_SHEET, T_HEAD).deleteRow(row);
    tSheet_(T_LOG, T_LOGH).appendRow([tNow_(), u.username, id, 'Deleted', '', '', '', '', '', '', '', tStr_(t.from + ' -> ' + t.to)]);
    log_(u.username, 'transDelete', id);
    return transList_(u);
  } finally { lock.releaseLock(); }
}
/* doGet / doPost: action 'rev' calls bkDue_() after reading the revision.
   doPost cases:
   case 'trash': return json_(admin_(u) ? trash_() : deny_());
   case 'restore': return json_(admin_(u) ? restore_(u, req.id) : deny_());
   case 'backupNow': if (!admin_(u)) return json_(deny_()); backupNow_(u.username); return json_(trash_()); */
