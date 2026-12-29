/* =====================================================================
 * Pending Tracker – Web API (Apps Script, bound to "new pending 102026")
 * The web app (GitHub Pages) reads/writes the DEPT sheets through this.
 * Deploy: Deploy > New deployment > Web app, Execute as: Me,
 *         Who has access: Anyone.
 * ===================================================================== */

var W_DEPTS = [
  { key: 'ME', sheet: 'ME DEPT' },
  { key: 'Radio', sheet: 'Radio DEPT' },
  { key: 'TRAN', sheet: 'TRAN DEPT' },
  { key: 'INF', sheet: 'INF DEPT' },
  { key: 'NOC', sheet: 'NOC DEPT' },
  { key: 'BIG', sheet: 'BIG PLAN' }
];
// input columns the web may write (1-based) – formulas are never touched
var W_COLS = { A: 1, C: 3, D: 4, E: 5, F: 6, I: 9, J: 10, K: 11, M: 13, N: 14, O: 15, P: 16, Q: 17, R: 18, S: 19 };
var W_READ_COLS = 19;
// editable column groups (Editor rights)
var W_GROUPS = {
  decision: ['A', 'C', 'D', 'E'],
  goods: ['F', 'I', 'J'],
  received: ['K', 'M'],
  transport: ['N', 'O'],
  phone: ['P'],
  notes: ['Q'],
  export: ['R', 'S']
};
var W_USERS_SHEET = 'USERS';
var W_SESSION_H = 8;

/* ---------------- entry points ---------------- */
function doGet(e) {
  var a = (e && e.parameter && e.parameter.action) || 'ping';
  if (a === 'rev') return json_({ ok: true, rev: getRev_() });
  return json_({ ok: true, app: 'Pending Tracker API', rev: getRev_() });
}

function doPost(e) {
  var req;
  try { req = JSON.parse(e.postData.contents || '{}'); } catch (err) { return json_({ ok: false, error: 'Bad request' }); }
  try {
    var a = req.action;
    if (a === 'login') return json_(login_(req.username, req.password));
    if (a === 'ssoLogin') return json_(ssoLogin_(req.portalToken));
    if (a === 'rev') return json_({ ok: true, rev: getRev_() });
    var u = session_(req.token);
    if (!u) return json_({ ok: false, error: 'SESSION_EXPIRED' });
    switch (a) {
      case 'me': return json_({ ok: true, user: publicUser_(u) });
      case 'data': return json_(getData_(u));
      case 'catalog': return json_(getCatalog_());
      case 'save': return json_(save_(u, req));
      case 'changePassword': return json_(changePassword_(u, req.oldPassword, req.newPassword));
      case 'logout': CacheService.getScriptCache().remove('S_' + req.token); return json_({ ok: true });
      case 'users': return json_(admin_(u) ? { ok: true, users: listUsers_() } : deny_());
      case 'saveUser': return json_(admin_(u) ? saveUser_(req.user) : deny_());
      case 'deleteUser': return json_(admin_(u) ? deleteUser_(req.username, u) : deny_());
      case 'log': return json_(admin_(u) ? { ok: true, log: readLog_(200) } : deny_());
    }
    return json_({ ok: false, error: 'Unknown action' });
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message || err) });
  }
}

function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function deny_() { return { ok: false, error: 'Not allowed' }; }
function admin_(u) { return u.role === 'admin'; }

/* ---------------- revision (2-way sync) ---------------- */
function getRev_() { return PropertiesService.getScriptProperties().getProperty('REV') || '0'; }
var W_REVKEY = { 'ME DEPT': 'ME', 'Radio DEPT': 'Radio', 'TRAN DEPT': 'TRAN', 'INF DEPT': 'INF', 'NOC DEPT': 'NOC', 'INVENTORY': 'INV', 'LISTS': 'LISTS' };
function bumpRev_(sheetName) {
  try {
    var p = PropertiesService.getScriptProperties(), now = String(Date.now());
    p.setProperty('REV', now);
    if (sheetName && W_REVKEY[sheetName]) p.setProperty('REV_' + W_REVKEY[sheetName], now);
  } catch (e) {}
}
function partRev_(k) { return PropertiesService.getScriptProperties().getProperty('REV_' + k) || '0'; }
// cache a JSON value in chunks (CacheService: 100 KB per key), keyed by version; 10 min TTL as safety net
function cached_(key, ver, build) {
  var c = CacheService.getScriptCache(), head = c.get('C_' + key);
  if (head) {
    var h = JSON.parse(head);
    if (h.v === ver) {
      var keys = []; for (var i = 0; i < h.n; i++) keys.push('C_' + key + '_' + i);
      var got = c.getAll(keys), str = '';
      for (var j = 0; j < h.n; j++) { if (got[keys[j]] == null) { str = null; break; } str += got[keys[j]]; }
      if (str !== null) return JSON.parse(str);
    }
  }
  var val = build(), s = JSON.stringify(val), parts = {}, n = Math.ceil(s.length / 90000) || 1;
  for (var k = 0; k < n; k++) parts['C_' + key + '_' + k] = s.substr(k * 90000, 90000);
  try { c.putAll(parts, 600); c.put('C_' + key, JSON.stringify({ v: ver, n: n }), 600); } catch (e) {}
  return val;
}
function bumpCat_() {
  try { PropertiesService.getScriptProperties().setProperty('CATREV', String(Date.now())); } catch (e) {}
}

/* ---------------- users / sessions ---------------- */
function usersSheet_() {
  var ss = SpreadsheetApp.getActive();
  var sh = ss.getSheetByName(W_USERS_SHEET);
  if (!sh) {
    sh = ss.insertSheet(W_USERS_SHEET);
    sh.getRange(1, 1, 1, 9).setValues([['Username', 'Salt', 'Hash', 'Name', 'Role', 'Perms (JSON)', 'Active', 'Created', 'Last login']]);
    sh.setFrozenRows(1);
    sh.hideSheet();
  }
  return sh;
}
function hash_(salt, pw) {
  var b = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + '|' + pw, Utilities.Charset.UTF_8);
  return Utilities.base64Encode(b);
}
function readUsers_() {
  var sh = usersSheet_(), n = sh.getLastRow();
  if (n < 2) return [];
  return sh.getRange(2, 1, n - 1, 9).getValues().map(function (r, i) {
    var p = {}; try { p = JSON.parse(r[5] || '{}'); } catch (e) {}
    return { row: i + 2, username: String(r[0]).trim(), salt: r[1], hash: r[2], name: r[3], role: r[4] || 'viewer', perms: p, active: r[6] !== false && r[6] !== 'FALSE', lastLogin: r[8] };
  }).filter(function (u) { return u.username; });
}
function findUser_(name) {
  name = String(name || '').trim().toLowerCase();
  var us = readUsers_();
  for (var i = 0; i < us.length; i++) if (us[i].username.toLowerCase() === name) return us[i];
  return null;
}
function login_(username, password) {
  // 5 wrong passwords lock that username for 15 minutes
  var fc = CacheService.getScriptCache(), fk = 'F_' + String(username || '').trim().toLowerCase().slice(0, 40), fails = Number(fc.get(fk) || 0);
  if (fails >= 5) return { ok: false, error: 'Too many wrong passwords, try again in 15 minutes' };
  var u = findUser_(username);
  if (!u || !u.active || hash_(u.salt, String(password || '')) !== u.hash) { fc.put(fk, String(fails + 1), 900); return { ok: false, error: 'Wrong username or password' }; }
  fc.remove(fk);
  var token = Utilities.getUuid() + Utilities.getUuid().slice(0, 8);
  CacheService.getScriptCache().put('S_' + token, u.username, W_SESSION_H * 3600);
  usersSheet_().getRange(u.row, 9).setValue(new Date());
  return { ok: true, token: token, user: publicUser_(u), rev: getRev_() };
}
// Single sign-on from the AssetHome portal: the server checks the portal session itself, so no tool password ever reaches the browser.
// Portal admin -> first active admin account; anyone else -> the account with the same username (if the admin created one).
function ssoLogin_(pt) {
  var q = qltsUser_(String(pt || ''), 'pending');
  if (!q) return { ok: false, error: 'SSO' };
  var u = findUser_(q.user);
  if (u && !u.active) u = null;
  if (!u && q.role === 'admin') readUsers_().forEach(function (x) { if (!u && x.active && x.role === 'admin') u = x; });
  if (!u) return { ok: false, error: 'SSO' };
  var token = Utilities.getUuid() + Utilities.getUuid().slice(0, 8);
  CacheService.getScriptCache().put('S_' + token, u.username, Math.min(W_SESSION_H, 12) * 3600);
  return { ok: true, token: token, user: publicUser_(u), rev: getRev_() };
}
function session_(token) {
  if (!token) return null;
  var c = CacheService.getScriptCache(), name = c.get('S_' + token);
  if (!name) return null;
  var u = findUser_(name);
  if (!u || !u.active) return null;
  c.put('S_' + token, name, W_SESSION_H * 3600);
  return u;
}
function normPerms_(u) {
  var p = u.perms || {}, out = { depts: {}, branches: p.branches || 'ALL', edit: p.edit || [], hide: p.hide || [], add: !!p.add, del: !!p.del, imp: !!p.imp, exp: p.exp !== false };
  W_DEPTS.forEach(function (d) {
    var v = (p.depts || {})[d.key];
    out.depts[d.key] = u.role === 'admin' ? 'edit' : (v || 'view');
    if (u.role === 'viewer' && out.depts[d.key] === 'edit') out.depts[d.key] = 'view';
  });
  if (u.role === 'admin') { out.branches = 'ALL'; out.edit = Object.keys(W_GROUPS); out.hide = []; out.add = out.del = out.imp = out.exp = true; }
  return out;
}
function publicUser_(u) { return { username: u.username, name: u.name || u.username, role: u.role, perms: normPerms_(u) }; }
function listUsers_() {
  return readUsers_().map(function (u) { var p = publicUser_(u); p.active = u.active; p.lastLogin = u.lastLogin ? Utilities.formatDate(new Date(u.lastLogin), 'America/Port-au-Prince', 'dd/MM/yyyy HH:mm') : ''; return p; });
}
function saveUser_(x) {
  if (!x || !x.username) return { ok: false, error: 'Username required' };
  var sh = usersSheet_(), u = findUser_(x.username);
  var perms = JSON.stringify(x.perms || {});
  if (u) {
    sh.getRange(u.row, 4, 1, 4).setValues([[x.name || u.name, x.role || u.role, perms, x.active !== false]]);
    if (x.password) { var s = Utilities.getUuid(); sh.getRange(u.row, 2, 1, 2).setValues([[s, hash_(s, x.password)]]); }
  } else {
    if (!x.password) return { ok: false, error: 'Password required for a new user' };
    var salt = Utilities.getUuid();
    sh.appendRow([x.username.trim(), salt, hash_(salt, x.password), x.name || x.username, x.role || 'viewer', perms, x.active !== false, new Date(), '']);
  }
  log_('admin', 'saveUser', x.username);
  return { ok: true, users: listUsers_() };
}
function deleteUser_(name, me) {
  if (String(name).toLowerCase() === me.username.toLowerCase()) return { ok: false, error: 'You cannot delete yourself' };
  var u = findUser_(name); if (!u) return { ok: false, error: 'Not found' };
  usersSheet_().deleteRow(u.row);
  return { ok: true, users: listUsers_() };
}
function changePassword_(u, oldPw, newPw) {
  if (hash_(u.salt, String(oldPw || '')) !== u.hash) return { ok: false, error: 'Current password is wrong' };
  if (!newPw || String(newPw).length < 6) return { ok: false, error: 'New password: at least 6 characters' };
  var s = Utilities.getUuid();
  usersSheet_().getRange(u.row, 2, 1, 2).setValues([[s, hash_(s, newPw)]]);
  return { ok: true };
}
/** Run once from the editor: creates/resets an admin account. */
function setupAdmin_() {
  var name = 'admin', pw = 'Nc' + Utilities.getUuid().replace(/-/g, '').slice(0, 14);
  saveUser_({ username: name, name: 'Admin', role: 'admin', password: pw, perms: {} });
  Logger.log('Admin user: ' + name + '  password: ' + pw);
  return pw;
}

/* ---------------- reading ---------------- */
function cell_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, 'America/Port-au-Prince', 'yyyy-MM-dd');
  return v === null || v === undefined ? '' : v;
}
function getData_(u) {
  var ss = SpreadsheetApp.getActive(), P = normPerms_(u), out = {};
  var hideCols = [];
  (P.hide || []).forEach(function (g) { (W_GROUPS[g] || []).forEach(function (c) { hideCols.push(W_COLS[c] - 1); }); });
  var brSet = P.branches === 'ALL' ? null : String(P.branches).split(',').map(function (s) { return s.trim().toUpperCase(); });
  W_DEPTS.forEach(function (d) {
    if (P.depts[d.key] === 'none') return;
    var all = cached_('D_' + d.key, partRev_(d.key), function () {
      var sh = ss.getSheetByName(d.sheet); if (!sh) return [];
      var n = sh.getLastRow(); if (n < 2) return [];
      var vals = sh.getRange(2, 1, n - 1, W_READ_COLS).getValues(), rows = [];
      for (var i = 0; i < vals.length; i++) {
        var r = vals[i];
        if (r[0] === '' && r[2] === '' && r[5] === '' && r[9] === '') continue;
        rows.push({ r: i + 2, v: r.map(cell_) });
      }
      return rows;
    });
    out[d.key] = all.filter(function (x) { return !brSet || brSet.indexOf(String(x.v[0]).trim().toUpperCase()) >= 0; })
      .map(function (x) { if (!hideCols.length) return x; return { r: x.r, v: x.v.map(function (c, i) { return hideCols.indexOf(i) >= 0 ? '' : c; }) }; });
  });
  var lists = cached_('LISTS', partRev_('LISTS'), function () {
    var lv = ss.getSheetByName('LISTS').getRange(2, 1, 59, 3).getValues(), o = { branches: [], carriers: [], warehouses: [] };
    lv.forEach(function (r) {
      if (r[0] !== '') o.branches.push(String(r[0]));
      if (r[1] !== '') o.carriers.push(String(r[1]));
      if (r[2] !== '') o.warehouses.push(String(r[2]));
    });
    return o;
  });
  var stock = cached_('INV', partRev_('INV'), function () {
    var inv = ss.getSheetByName('INVENTORY'), st = {};
    if (inv && inv.getLastRow() > 1) {
      inv.getRange(2, 1, inv.getLastRow() - 1, 6).getValues().forEach(function (r) {
        var code = String(r[5] || r[2] || '').trim(); if (!code || r[4] === '') return;
        var wh = String(r[0] || '').trim();
        if (!st[code]) st[code] = { t: 0 };
        st[code].t += Number(r[4]) || 0;
        if (wh) st[code][wh] = (st[code][wh] || 0) + (Number(r[4]) || 0);
      });
    }
    return st;
  });
  var catRev = PropertiesService.getScriptProperties().getProperty('CATREV') || '0';
  return { ok: true, rev: getRev_(), catVer: catRev, user: publicUser_(u), depts: out, lists: lists, stock: stock };
}
function getCatalog_() {
  var sh = SpreadsheetApp.getActive().getSheetByName('DATA'), n = sh.getLastRow();
  var v = n > 1 ? sh.getRange(2, 1, n - 1, 4).getValues() : [];
  var cat = [];
  v.forEach(function (r) { if (r[0] !== '' || r[1] !== '') cat.push([String(r[0]).trim(), String(r[1]), String(r[2] || ''), String(r[3] || '')]); });
  var catRev = PropertiesService.getScriptProperties().getProperty('CATREV') || '0';
  return { ok: true, catVer: catRev, catalog: cat };
}

/* ---------------- writing ---------------- */
// req: { dept, rows:[{r: number|null, f:{A:..,F:..}}], del:[rowNumbers] }
function save_(u, req) {
  var P = normPerms_(u), d = null;
  W_DEPTS.forEach(function (x) { if (x.key === req.dept) d = x; });
  if (!d) return { ok: false, error: 'Unknown department' };
  if (P.depts[d.key] !== 'edit') return { ok: false, error: 'You cannot edit ' + d.sheet };
  var allowed = {};
  (P.edit || []).forEach(function (g) { (W_GROUPS[g] || []).forEach(function (c) { allowed[c] = 1; }); });
  var brSet = P.branches === 'ALL' ? null : String(P.branches).split(',').map(function (s) { return s.trim().toUpperCase(); });
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var sh = SpreadsheetApp.getActive().getSheetByName(d.sheet);
    clearFilter_(sh);
    var res = { added: [], updated: 0, deleted: 0 };
    var rows = req.rows || [];
    var conv = function (col, val) {
      if (val === null || val === undefined) return '';
      if ((col === 'D' || col === 'O' || col === 'S') && val && /^\d{4}-\d{2}-\d{2}$/.test(val)) {
        var p = val.split('-'); return new Date(+p[0], +p[1] - 1, +p[2]);
      }
      if ((col === 'J' || col === 'K' || col === 'M') && val !== '' && !isNaN(Number(val))) return Number(val);
      return val;
    };
    var checkCols = function (f) {
      Object.keys(f).forEach(function (col) {
        if (!W_COLS[col]) delete f[col];
        else if (!allowed[col]) throw new Error('You cannot edit column ' + col);
      });
    };
    // goods code only (G): the name in F is taken from DATA, like typing the code in column G of the sheet
    var codeMap = null, notFound = [];
    var codeToName = function (code) {
      if (!codeMap) { codeMap = {}; var sd = SpreadsheetApp.getActive().getSheetByName('DATA'), n = sd.getLastRow();
        if (n > 1) sd.getRange(2, 1, n - 1, 2).getValues().forEach(function (r) { var k = String(r[0]).trim(); if (!k || r[1] === '') return; if (!(k in codeMap)) codeMap[k] = r[1]; var k2 = k.replace(/^0+/, ''); if (k2 && !(k2 in codeMap)) codeMap[k2] = r[1]; }); }
      var c = String(code).trim(); return codeMap[c] || codeMap[c.replace(/^0+/, '')] || null; };
    rows.forEach(function (it) { var f = it.f || (it.f = {}); if (!('G' in f)) return;
      var nm = String(f.G).trim() === '' ? '' : codeToName(f.G); if (nm === null) notFound.push(String(f.G)); else f.F = nm; delete f.G; });
    var adds = [], ups = [];
    rows.forEach(function (it) { checkCols(it.f || (it.f = {})); (it.r ? ups : adds).push(it); });
    // updates: cell by cell
    ups.forEach(function (it) {
      if (brSet) {
        var b = String(sh.getRange(it.r, 1).getValue()).trim().toUpperCase();
        if (brSet.indexOf(b) < 0) throw new Error('Row ' + it.r + ' is outside your branches');
      }
      Object.keys(it.f).forEach(function (col) { sh.getRange(it.r, W_COLS[col]).setValue(conv(col, it.f[col])); });
      res.updated++;
    });
    // new lines: one block per column
    if (adds.length) {
      if (!P.add) throw new Error('You cannot add lines');
      var start = lastInputRow_(sh) + 1, end = start + adds.length - 1;
      ensureFormulaRows_(sh, start, end);
      Object.keys(W_COLS).forEach(function (col) {
        var any = false, block = adds.map(function (it) { if (col in it.f) any = true; return [conv(col, it.f[col])]; });
        if (any) sh.getRange(start, W_COLS[col], adds.length, 1).setValues(block);
      });
      adds.forEach(function (it, k) { res.added.push({ tmp: it.tmp, r: start + k }); });
    }
    (req.del || []).forEach(function (r) {
      if (!P.del) throw new Error('You cannot delete lines');
      Object.keys(W_COLS).forEach(function (c) { sh.getRange(r, W_COLS[c]).clearContent(); });
      res.deleted++;
    });
    fitFilter_(sh);
    SpreadsheetApp.flush();
    bumpRev_(d.sheet);
    log_(u.username, 'save ' + d.key, JSON.stringify({ add: res.added.length, upd: res.updated, del: res.deleted }));
    res.ok = true; res.rev = getRev_(); if (notFound.length) res.notFound = notFound;
    return res;
  } finally { lock.releaseLock(); }
}
// Show every row before writing (a filter hides rows and makes pasted data land out of sight)
function clearFilter_(sh) {
  var f = sh.getFilter(); if (!f) return;
  var r = f.getRange();
  for (var c = r.getColumn(); c <= r.getLastColumn(); c++) { try { if (f.getColumnFilterCriteria(c)) f.removeColumnFilterCriteria(c); } catch (e) {} }
}
// Keep the filter buttons covering all rows, including the new ones
function fitFilter_(sh) {
  var f = sh.getFilter(); if (!f) return;
  var r = f.getRange(), last = sh.getLastRow();
  if (r.getLastRow() >= last) return;
  var row = r.getRow(), col = r.getColumn(), w = r.getNumColumns();
  f.remove(); sh.getRange(row, col, last - row + 1, w).createFilter();
}
function lastInputRow_(sh) {
  var n = sh.getLastRow(); if (n < 2) return 1;
  var v = sh.getRange(2, 1, n - 1, 10).getValues();
  for (var i = v.length - 1; i >= 0; i--) {
    var r = v[i];
    if (r[0] !== '' || r[2] !== '' || r[5] !== '' || r[9] !== '') return i + 2;
  }
  return 1;
}
function ensureFormulaRows_(sh, r1, r2) {
  if (r2 > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), r2 - sh.getMaxRows());
  var g = sh.getRange(r1, 7, r2 - r1 + 1, 1).getFormulas();
  var missing = g.some(function (x) { return !x[0]; });
  if (!missing) return;
  var src = r1 - 1;
  while (src > 1 && !sh.getRange(src, 7).getFormula()) src--;
  if (src < 2) return;
  var w = sh.getLastColumn(), dest = sh.getRange(r1, 1, r2 - r1 + 1, w);
  sh.getRange(src, 1, 1, w).copyTo(dest, SpreadsheetApp.CopyPasteType.PASTE_FORMULA, false);
  sh.getRange(src, 1, 1, w).copyTo(dest, SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
  Object.keys(W_COLS).forEach(function (c) { sh.getRange(r1, W_COLS[c], r2 - r1 + 1, 1).clearContent(); });
}

/* ---------------- change log ---------------- */
function log_(user, action, detail) {
  try {
    var ss = SpreadsheetApp.getActive(), sh = ss.getSheetByName('WEB_LOG');
    if (!sh) { sh = ss.insertSheet('WEB_LOG'); sh.appendRow(['Time', 'User', 'Action', 'Detail']); sh.hideSheet(); }
    sh.appendRow([new Date(), user, action, detail]);
  } catch (e) {}
}
function readLog_(n) {
  var sh = SpreadsheetApp.getActive().getSheetByName('WEB_LOG'); if (!sh || sh.getLastRow() < 2) return [];
  var k = Math.min(n, sh.getLastRow() - 1);
  return sh.getRange(sh.getLastRow() - k + 1, 1, k, 4).getValues().reverse().map(function (r) {
    return [Utilities.formatDate(new Date(r[0]), 'America/Port-au-Prince', 'dd/MM HH:mm'), r[1], r[2], r[3]];
  });
}

/* ===== performance (in Mã.gs): formulas only where there is data ===== */
// See optimize.gs in this repo: W_FILL, lastDataRow_, fillFormulas_, autoFillFormulas_ (called first in onEdit),
// topUpFormulas_ (called by importRows before flush) and optimizeSheet (run once from the editor).

/* ===== branch codes (in Mã.gs): normBranch_, fixBranchEdit_ (called in onEdit), fixBranchCodes (twice a day), setupBranchSchedule (run once) =====
   OUE01/OUE02/OUE03 -> OUE1/OUE2/OUE3 in every sheet (typed cells and drop-down lists); save_ also normalises column A. */

/* ===== BIG PLAN (in Mã.gs): addBigPlan() run once on 2026-12-17 – 6th input sheet copied from NOC DEPT, wired into
   DECISION SUMMARY (P7/Q7, CHOOSE/IF chains), DASHBOARD PRO, PLAN, CALC (rows 7496-8993), REPORT, SUM BIG PLAN.
   DEPT_SHEETS / ALL_DEPTS_ / W_DEPTS / W_FILL include 'BIG PLAN'. ===== */

/* ===== 2026-12-17 speed cleanup (in Mã.gs) =====
   goodsMap_(): goods code -> name map cached in CacheService (onEdit no longer reads 11k DATA rows on every paste; cleared when DATA is edited).
   fixInputFormulas(): run once – column H (Short Goods Name) cleared in every input sheet (nothing used it), typed codes left in G fixed,
   every formula column made identical on all rows (AC = version counting all 6 input sheets). */

/* ===== 2026-12-17 onEdit rewrite (in Mã.gs) =====
   onEdit -> editInput_(sh, rg) for the input sheets: all reads first, then writes (the old version read up to 100 cells
   one by one after writing and hit the 30 s limit, so pasted codes never got their names). Writes only touch visible
   rows: on a filtered sheet Sheets drops a write that covers a hidden row. fixInputFormulas() lifts the filter while
   it writes and puts it back. */

/* ================= Vehicle booking (TRANSPORT BOOKING) – only users the admin allows ================= */
var T_SHEET = 'TRANSPORT BOOKING', T_LOG = 'TRANSPORT_LOG';
var T_COLS = ['id', 'created', 'createdBy', 'date', 'from', 'to', 'branch', 'vtype', 'carrier', 'plate', 'driver', 'phone', 'decision', 'cargo',
  'status', 'leftAt', 'lat', 'lng', 'place', 'locAt', 'eta', 'incident', 'incidentNote', 'unloaded', 'unloadedAt', 'returning', 'backAt',
  'fromLat', 'fromLng', 'destLat', 'destLng', 'note', 'updated', 'updatedBy'];
var T_HEAD = ['ID', 'Created', 'Created by', 'Departure date', 'From', 'To', 'Branch', 'Vehicle type', 'Carrier', 'Plate', 'Driver', 'Driver phone', 'Decision codes', 'Cargo',
  'Status', 'Left warehouse at', 'Lat', 'Lng', 'Current place', 'Position time', 'ETA', 'Incident', 'Incident note', 'Unloaded', 'Unloaded at', 'Returning', 'Back at',
  'From lat', 'From lng', 'Dest lat', 'Dest lng', 'Note', 'Updated', 'Updated by'];
var T_LOGH = ['Time', 'User', 'Trip ID', 'Status', 'Lat', 'Lng', 'Place', 'ETA', 'Incident', 'Unloaded', 'Returning', 'Note'];
var T_STATUS = ['Booked', 'Left warehouse', 'On the way', 'Arrived', 'Unloaded', 'Returning', 'Back', 'Cancelled'];

function transPerm_(u) { if (u.role === 'admin') return 'edit'; var p = normPerms_(u).trans; return p || 'none'; }
function tSheet_(name, head) {
  var ss = SpreadsheetApp.getActive(), sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name); sh.getRange(1, 1, 1000, head.length).setNumberFormat('@');
    sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold').setBackground('#1F3864').setFontColor('#ffffff').setWrap(true);
    sh.setFrozenRows(1); if (name === T_LOG) sh.hideSheet();
  }
  return sh;
}
function tStr_(v) { if (v === null || v === undefined) return ''; v = String(v); return /^[=+\-@]/.test(v) && !/^-?\d/.test(v) ? "'" + v : v; }
function tRead_() {
  var sh = tSheet_(T_SHEET, T_HEAD), n = sh.getLastRow(); if (n < 2) return [];
  return sh.getRange(2, 1, n - 1, T_COLS.length).getDisplayValues().map(function (r, i) { var o = { _row: i + 2 }; T_COLS.forEach(function (c, j) { o[c] = r[j]; }); return o; }).filter(function (o) { return o.id; });
}
function transList_(u) {
  var p = transPerm_(u); if (p === 'none') return deny_();
  var trips = tRead_(), lg = tSheet_(T_LOG, T_LOGH), n = lg.getLastRow(), log = [];
  if (n > 1) { var from = Math.max(2, n - 3000); log = lg.getRange(from, 1, n - from + 1, T_LOGH.length).getDisplayValues(); }
  trips.forEach(function (t) { delete t._row; });
  return { ok: true, perm: p, trips: trips, log: log, now: Utilities.formatDate(new Date(), 'America/Port-au-Prince', "yyyy-MM-dd'T'HH:mm") };
}
function tNow_() { return Utilities.formatDate(new Date(), 'America/Port-au-Prince', "yyyy-MM-dd'T'HH:mm"); }
function transSave_(u, t) {
  if (transPerm_(u) !== 'edit') return deny_();
  if (!t) return { ok: false, error: 'No data' };
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var sh = tSheet_(T_SHEET, T_HEAD), all = tRead_(), cur = t.id ? all.filter(function (x) { return x.id === t.id; })[0] : null, now = tNow_();
    var o = cur || { id: Utilities.getUuid().slice(0, 8).toUpperCase(), created: now, createdBy: u.username, status: 'Booked' };
    ['date', 'from', 'to', 'branch', 'vtype', 'carrier', 'plate', 'driver', 'phone', 'decision', 'cargo', 'eta', 'fromLat', 'fromLng', 'destLat', 'destLng', 'note'].forEach(function (k) { if (k in t) o[k] = t[k]; });
    if (t.status && T_STATUS.indexOf(t.status) >= 0) o.status = t.status;
    o.branch = String(o.branch || '').toUpperCase().replace(/^OUE0([1-9])$/, 'OUE$1');
    o.updated = now; o.updatedBy = u.username;
    var row = T_COLS.map(function (c) { return tStr_(o[c]); });
    if (cur) sh.getRange(cur._row, 1, 1, T_COLS.length).setValues([row]); else sh.appendRow(row);
    tSheet_(T_LOG, T_LOGH).appendRow([now, u.username, o.id, cur ? 'Edited' : 'Booked', '', '', '', tStr_(o.eta), '', '', '', tStr_(cur ? 'details edited' : (o.from + ' -> ' + o.to))]);
    log_(u.username, cur ? 'transEdit' : 'transBook', o.id + ' ' + o.from + ' -> ' + o.to);
    return transList_(u);
  } finally { lock.releaseLock(); }
}
// status / position update (end of day or any time)
function transUpdate_(u, id, x) {
  if (transPerm_(u) !== 'edit') return deny_();
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var sh = tSheet_(T_SHEET, T_HEAD), t = tRead_().filter(function (r) { return r.id === id; })[0]; if (!t) return { ok: false, error: 'Trip not found' };
    var now = tNow_(); x = x || {};
    if (x.status && T_STATUS.indexOf(x.status) >= 0) {
      if (x.status !== t.status) {
        if (x.status === 'Left warehouse' && !t.leftAt) t.leftAt = x.at || now;
        if (x.status === 'Unloaded') { t.unloaded = 'Yes'; if (!t.unloadedAt) t.unloadedAt = x.at || now; }
        if (x.status === 'Returning') { t.returning = 'Yes'; if (!t.unloaded) t.unloaded = 'Yes'; }
        if (x.status === 'Back') { t.backAt = x.at || now; t.returning = 'Yes'; }
        if (['On the way', 'Arrived'].indexOf(x.status) >= 0 && !t.leftAt) t.leftAt = x.at || now;
      }
      t.status = x.status;
    }
    if (x.lat !== undefined && x.lat !== '' && x.lng !== undefined && x.lng !== '') { t.lat = x.lat; t.lng = x.lng; t.locAt = x.locAt || now; }
    if (x.place !== undefined) t.place = x.place;
    if (x.eta !== undefined) t.eta = x.eta;
    if (x.incident !== undefined) { t.incident = x.incident ? 'Yes' : ''; t.incidentNote = x.incident ? (x.incidentNote || t.incidentNote || '') : ''; }
    if (x.note !== undefined && x.note !== '') t.note = x.note;
    t.updated = now; t.updatedBy = u.username;
    sh.getRange(t._row, 1, 1, T_COLS.length).setValues([T_COLS.map(function (c) { return tStr_(t[c]); })]);
    tSheet_(T_LOG, T_LOGH).appendRow([now, u.username, id, t.status, tStr_(x.lat || ''), tStr_(x.lng || ''), tStr_(x.place || ''), tStr_(t.eta), x.incident ? 'Yes' : '', t.unloaded || '', t.returning || '', tStr_([x.incident ? x.incidentNote : '', x.note].filter(String).join(' | '))]);
    return transList_(u);
  } finally { lock.releaseLock(); }
}
function transDelete_(u, id) {
  var t = tRead_().filter(function (r) { return r.id === id; })[0]; if (!t) return { ok: false, error: 'Trip not found' };
  tSheet_(T_SHEET, T_HEAD).deleteRow(t._row);
  tSheet_(T_LOG, T_LOGH).appendRow([tNow_(), u.username, id, 'Deleted', '', '', '', '', '', '', '', t.from + ' -> ' + t.to]);
  log_(u.username, 'transDelete', id);
  return transList_(u);
}

/* 2026-12-22: sheet "BIG PLAN" was renamed "PLAN PHASE 3" by the user. In the live Code.gs the sheet-name literals
   (DEPT_SHEETS, ALL_DEPTS_, web DEPTS {key:'BIG'}, W_REVKEY, W_FILL, the AC-formula check in fixInputFormulas) now say 'PLAN PHASE 3'.
   The sheet had been pasted as values (no formulas); fixPlan3() put back G, L, T..AD from the other goods sheets (320 rows). Deployed as version 12. */


/* ===== Đăng nhập 1 lần qua AssetHome (29/12/2026) =====
   Trang của tool gửi phiên đăng nhập trang chủ; máy chủ tự đọc Sheet "Home Web" (cùng tài khoản chủ)
   để biết người đó là ai, có quyền tool này không. Không còn mật khẩu tool nào đi qua trình duyệt. */
var QLTS_HOME_ID = '1pU9gkyYcVsawNL8U0Ck2kvjwCp6wwWr9C7cMMxWSodM';
function qltsUser_(token, app) {
  token = String(token || '');
  if (token.length < 40 || token.length > 120) return null;
  var c = CacheService.getScriptCache(), k = 'qu_' + token, raw = c.get(k), u = null;
  if (raw) u = JSON.parse(raw);
  else {
    var ss = SpreadsheetApp.openById(QLTS_HOME_ID), s = ss.getSheetByName('Sessions').getDataRange().getValues(), name = '';
    for (var i = 1; i < s.length; i++) if (s[i][0] === token && new Date(s[i][3]) > new Date()) { name = String(s[i][1]).toLowerCase(); break; }
    if (!name) return null;
    ss.getSheetByName('Users').getDataRange().getValues().slice(1).forEach(function (r) {
      if (String(r[0]).toLowerCase() === name && !(r[7] === false || String(r[7]).toUpperCase() === 'FALSE')) u = { user: name, name: String(r[3] || name), role: String(r[4]), apps: String(r[5] || '') };
    });
    if (!u) return null;
    c.put(k, JSON.stringify(u), 300);
  }
  return u.role === 'admin' || u.apps === '*' || u.apps.split(',').indexOf(app) >= 0 ? u : null;
}
