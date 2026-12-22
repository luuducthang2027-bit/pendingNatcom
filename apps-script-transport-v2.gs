/* ===== Vehicle booking v2 (2026-12-22) – appended at the END of Mã.gs: these definitions replace the earlier ones =====
   Trips come from the transport control sheet CONTROL_TRANSPORT_FROM_JULY_2026, sheet "2026 DETAIL"
   (https://docs.google.com/spreadsheets/d/1vI3j6ImlM9eNfHbq5APOfKEsQTzFfrTd1lLhoF6qhlQ, gid 257444868).
   The deputy head then tracks each trip: plate, driver, where it is, arrived, reason for a delay, returning. */
var T_SRC_ID = '1vI3j6ImlM9eNfHbq5APOfKEsQTzFfrTd1lLhoF6qhlQ', T_SRC_GID = 257444868;
var T_COLS = ['id', 'created', 'createdBy', 'date', 'from', 'to', 'branch', 'vtype', 'carrier', 'plate', 'driver', 'phone', 'decision', 'cargo',
  'status', 'leftAt', 'lat', 'lng', 'place', 'locAt', 'eta', 'incident', 'incidentNote', 'unloaded', 'unloadedAt', 'returning', 'backAt',
  'fromLat', 'fromLng', 'destLat', 'destLng', 'note', 'updated', 'updatedBy', 'src', 'delay', 'km', 'arrivedAt'];
var T_HEAD = ['ID', 'Created', 'Created by', 'Departure date', 'From', 'To', 'Branch', 'Vehicle type', 'Carrier', 'Plate', 'Driver', 'Driver phone', 'Decision codes', 'Cargo',
  'Status', 'Left warehouse at', 'Lat', 'Lng', 'Current place', 'Position time', 'ETA', 'Incident', 'Incident note', 'Unloaded', 'Unloaded at', 'Returning', 'Back at',
  'From lat', 'From lng', 'Dest lat', 'Dest lng', 'Note', 'Updated', 'Updated by', 'Source trip (control sheet)', 'Reason for delay', 'Km', 'Arrived at'];
var T_LOGH = ['Time', 'User', 'Trip ID', 'Status', 'Lat', 'Lng', 'Place', 'ETA', 'Incident', 'Unloaded', 'Returning', 'Note'];

function tSheet_(name, head) {
  var ss = SpreadsheetApp.getActive(), sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name); sh.getRange(1, 1, 1000, head.length).setNumberFormat('@');
    sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold').setBackground('#1F3864').setFontColor('#ffffff').setWrap(true);
    sh.setFrozenRows(1); if (name === T_LOG) sh.hideSheet();
  } else if (name === T_SHEET && sh.getLastColumn() < head.length) { // v2 added columns at the end
    var c0 = sh.getLastColumn() + 1, n = head.length - c0 + 1;
    if (sh.getMaxColumns() < head.length) sh.insertColumnsAfter(sh.getMaxColumns(), head.length - sh.getMaxColumns());
    sh.getRange(1, c0, Math.max(1000, sh.getMaxRows()), n).setNumberFormat('@');
    sh.getRange(1, c0, 1, n).setValues([head.slice(c0 - 1)]).setFontWeight('bold').setBackground('#1F3864').setFontColor('#ffffff').setWrap(true);
  }
  return sh;
}
function tRead_() {
  var sh = tSheet_(T_SHEET, T_HEAD), n = sh.getLastRow(); if (n < 2) return [];
  return sh.getRange(2, 1, n - 1, T_COLS.length).getDisplayValues().map(function (r, i) { var o = { _row: i + 2 }; T_COLS.forEach(function (c, j) { o[c] = r[j]; }); return o; }).filter(function (o) { return o.id; });
}
// trips of the control sheet (all of them – the web shows the recent ones, older ones help with routes / carriers)
function transSrc_() {
  var ss = SpreadsheetApp.openById(T_SRC_ID), sh = null;
  ss.getSheets().forEach(function (s) { if (s.getSheetId() === T_SRC_GID) sh = s; });
  sh = sh || ss.getSheetByName('2026 DETAIL'); if (!sh) return [];
  var n = sh.getLastRow(); if (n < 3) return [];
  var rg = sh.getRange(1, 1, n, 22), V = rg.getValues(), D = rg.getDisplayValues(), seen = {}, out = [];
  for (var i = 0; i < n; i++) {
    var d = V[i][2]; if (!(d instanceof Date) || isNaN(d)) continue;
    var r = D[i], type = r[3].trim(), from = r[4].trim(), to = r[5].trim(); if (!type || !to) continue;
    var ds = Utilities.formatDate(new Date(d.getTime() + 12 * 3600000), 'GMT', 'yyyy-MM-dd') /* control sheet has no time zone: noon GMT keeps the day */, base = [ds, type, from, to, r[20].trim()].join('|');
    seen[base] = (seen[base] || 0) + 1;
    out.push({ key: base + '#' + seen[base], date: ds, type: type, from: from, to: to, branch: r[7].trim().toUpperCase().replace(/^OUE0([1-9])$/, 'OUE$1'),
      qty: r[9].trim(), kmOver: r[12].trim(), total: r[17].trim(), cargo: r[18].trim(), plan: r[19].trim(), partner: r[20].trim(), pay: r[21].trim(), row: i + 1 });
  }
  return out;
}
function transList_(u, withSrc) {
  var p = transPerm_(u); if (p === 'none') return deny_();
  var trips = tRead_(), lg = tSheet_(T_LOG, T_LOGH), n = lg.getLastRow(), log = [], src = null, srcErr = '';
  if (n > 1) { var from = Math.max(2, n - 3000); log = lg.getRange(from, 1, n - from + 1, T_LOGH.length).getDisplayValues(); }
  trips.forEach(function (t) { delete t._row; });
  if (withSrc !== false) { try { src = transSrc_(); } catch (e) { srcErr = String(e.message || e); } }
  return { ok: true, perm: p, trips: trips, log: log, src: src, srcErr: srcErr, srcUrl: 'https://docs.google.com/spreadsheets/d/' + T_SRC_ID + '/edit#gid=' + T_SRC_GID, now: tNow_() };
}
function tFromSrc_(u, s, now) {
  return { id: Utilities.getUuid().slice(0, 8).toUpperCase(), created: now, createdBy: u.username, status: 'Booked', src: s.key, date: s.date, from: s.from, to: s.to,
    branch: String(s.branch || '').toUpperCase(), vtype: s.type, carrier: s.partner, decision: s.plan, cargo: s.cargo };
}
var T_EDIT_KEYS = ['date', 'from', 'to', 'branch', 'vtype', 'carrier', 'plate', 'driver', 'phone', 'decision', 'cargo', 'eta', 'fromLat', 'fromLng', 'destLat', 'destLng', 'note', 'delay', 'km'];
function transSave_(u, t) {
  if (transPerm_(u) !== 'edit') return deny_();
  if (!t) return { ok: false, error: 'No data' };
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var sh = tSheet_(T_SHEET, T_HEAD), all = tRead_(), now = tNow_();
    var cur = t.id ? all.filter(function (x) { return x.id === t.id; })[0] : (t.src ? all.filter(function (x) { return x.src === t.src.key; })[0] : null);
    var o = cur || (t.src ? tFromSrc_(u, t.src, now) : { id: Utilities.getUuid().slice(0, 8).toUpperCase(), created: now, createdBy: u.username, status: 'Booked' });
    T_EDIT_KEYS.forEach(function (k) { if (k in t) o[k] = t[k]; });
    if (t.status && T_STATUS.indexOf(t.status) >= 0) o.status = t.status;
    o.branch = String(o.branch || '').toUpperCase().replace(/^OUE0([1-9])$/, 'OUE$1');
    o.updated = now; o.updatedBy = u.username;
    var row = T_COLS.map(function (c) { return tStr_(o[c]); });
    if (cur) sh.getRange(cur._row, 1, 1, T_COLS.length).setValues([row]); else sh.appendRow(row);
    tSheet_(T_LOG, T_LOGH).appendRow([now, u.username, o.id, cur ? 'Edited' : 'Booked', '', '', '', tStr_(o.eta), '', '', '', tStr_(cur ? 'details edited' : (o.from + ' -> ' + o.to))]);
    log_(u.username, cur ? 'transEdit' : 'transBook', o.id + ' ' + o.from + ' -> ' + o.to);
    return transList_(u, false);
  } finally { lock.releaseLock(); }
}
// status / position update; id "S:<key>" = a trip of the control sheet that is not tracked yet (x.src carries it)
function transUpdate_(u, id, x) {
  if (transPerm_(u) !== 'edit') return deny_();
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var sh = tSheet_(T_SHEET, T_HEAD), all = tRead_(), now = tNow_(); x = x || {};
    var t = all.filter(function (r) { return r.id === id || (x.src && r.src === x.src.key); })[0], isNew = false;
    if (!t) { if (!x.src) return { ok: false, error: 'Trip not found' }; t = tFromSrc_(u, x.src, now); isNew = true; }
    if (x.status && T_STATUS.indexOf(x.status) >= 0) {
      if (x.status !== t.status) {
        if (['Left warehouse', 'On the way', 'Arrived', 'Unloaded'].indexOf(x.status) >= 0 && !t.leftAt) t.leftAt = x.at || now;
        if (['Arrived', 'Unloaded', 'Returning', 'Back'].indexOf(x.status) >= 0 && !t.arrivedAt) t.arrivedAt = x.at || now;
        if (x.status === 'Unloaded') { t.unloaded = 'Yes'; if (!t.unloadedAt) t.unloadedAt = x.at || now; }
        if (x.status === 'Returning') { t.returning = 'Yes'; if (!t.unloaded) t.unloaded = 'Yes'; }
        if (x.status === 'Back') { t.backAt = x.at || now; t.returning = 'Yes'; }
      }
      t.status = x.status;
    }
    if (x.lat !== undefined && x.lat !== '' && x.lng !== undefined && x.lng !== '') { t.lat = x.lat; t.lng = x.lng; t.locAt = x.locAt || now; }
    ['place', 'eta', 'delay', 'plate', 'driver', 'phone', 'km'].forEach(function (k) { if (x[k] !== undefined) t[k] = x[k]; });
    if (x.incident !== undefined) { t.incident = x.incident ? 'Yes' : ''; t.incidentNote = x.incident ? (x.incidentNote || t.incidentNote || '') : ''; }
    if (x.note !== undefined && x.note !== '') t.note = x.note;
    t.updated = now; t.updatedBy = u.username;
    var row = T_COLS.map(function (c) { return tStr_(t[c]); });
    if (isNew) sh.appendRow(row); else sh.getRange(t._row, 1, 1, T_COLS.length).setValues([row]);
    tSheet_(T_LOG, T_LOGH).appendRow([now, u.username, t.id, t.status, tStr_(x.lat || ''), tStr_(x.lng || ''), tStr_(x.place || ''), tStr_(t.eta), x.incident ? 'Yes' : '', t.unloaded || '', t.returning || '',
      tStr_([x.incident ? x.incidentNote : '', x.delay ? 'Delay: ' + x.delay : '', x.note].filter(String).join(' | '))]);
    return transList_(u, false);
  } finally { lock.releaseLock(); }
}
function testTransSrc() { var s = transSrc_(); Logger.log(s.length + ' trips, last: ' + JSON.stringify(s[s.length - 1])); }
