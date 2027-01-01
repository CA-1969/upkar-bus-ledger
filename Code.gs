/**
 * Bus Booking Ledger – Google Sheets backend (Apps Script).
 * Bound to a Google Sheet. Script properties required: OPERATOR_KEY, CA_KEY.
 * Deploy as Web app: Execute as Me, access Anyone. Paste the /exec URL into SHEETS_URL in index.html.
 * The "Entries" sheet is readable by you directly; the last column (JSON) is what the app reads – do not edit it by hand.
 */
var HEAD = ['ID','Date','Type','Invoice','Party / Principal','Bus','Route','Place of supply','Value','CGST','SGST','IGST','Total','Received','Mode','Reference','Fare collected (commission)','Commission %','Remarks','Entered by','Updated','JSON'];
var TYPES = {event:'Event / Charter',edu:'Educational (exempt)',stage:'Stage carriage (exempt)',comm:'Commission'};

function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    var q = JSON.parse(e.postData.contents);
    var props = PropertiesService.getScriptProperties();
    var role = q.key && q.key === props.getProperty('CA_KEY') ? 'ca'
             : q.key && q.key === props.getProperty('OPERATOR_KEY') ? 'operator' : null;
    if (!role) return out({error: 'Invalid access key'});
    if (q.action === 'login' || q.action === 'list') return out({role: role, data: readAll()});
    if (q.action === 'save') { saveEntry(q.entry, role); return out({ok: true}); }
    if (q.action === 'del') { delEntry(q.id, role); return out({ok: true}); }
    if (q.action === 'cfg') {
      if (role !== 'ca' && !onlyCommSettle(q.cfg)) return out({error: 'Only the CA can change settings'});
      cfgSheet().getRange('A1').setValue(JSON.stringify(q.cfg)); return out({ok: true});
    }
    return out({error: 'Unknown action'});
  } catch (err) { return out({error: String(err)}); }
  finally { try { lock.releaseLock(); } catch (x) {} }
}
function doGet() { return out({ok: true, app: 'bus-booking-ledger'}); }
function out(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

// the operator may tick "settled" / generate commission invoice numbers; anything else is CA-only
function onlyCommSettle(newCfg) {
  var old = readCfg(), ok = true;
  Object.keys(newCfg).forEach(function (k) {
    if (k === 'settled' || k === 'commInv') return;
    if (JSON.stringify(newCfg[k]) !== JSON.stringify(old[k])) ok = false;
  });
  return ok;
}
function sheet(name, head) {
  var ss = SpreadsheetApp.getActive(), sh = ss.getSheetByName(name);
  if (!sh) { sh = ss.insertSheet(name); if (head) { sh.appendRow(head); sh.setFrozenRows(1); sh.getRange(1,1,1,head.length).setFontWeight('bold'); } }
  return sh;
}
function entrySheet() { return sheet('Entries', HEAD); }
function cfgSheet() { return sheet('Settings', null); }
function readCfg() { try { return JSON.parse(cfgSheet().getRange('A1').getValue() || '{}'); } catch (e) { return {}; } }
function readAll() {
  var sh = entrySheet(), n = sh.getLastRow(), list = [];
  if (n > 1) sh.getRange(2, HEAD.length, n - 1, 1).getValues().forEach(function (r) { if (r[0]) { try { list.push(JSON.parse(r[0])); } catch (x) {} } });
  return {entries: list, cfg: readCfg()};
}
function findRow(sh, id) {
  var n = sh.getLastRow(); if (n < 2) return -1;
  var ids = sh.getRange(2, 1, n - 1, 1).getValues();
  for (var i = 0; i < ids.length; i++) if (ids[i][0] === id) return i + 2;
  return -1;
}
function locked(date) { var c = readCfg(); return !!(c.locked && c.locked[String(date).slice(0, 7)]); }
function saveEntry(e, role) {
  if (!e || !e.id) throw new Error('Bad entry');
  var sh = entrySheet(), row = findRow(sh, e.id);
  if (role !== 'ca') {
    if (locked(e.date)) throw new Error('Month is locked by CA');
    if (row > 0) { var old = JSON.parse(sh.getRange(row, HEAD.length).getValue()); if (locked(old.date)) throw new Error('Month is locked by CA'); }
  }
  var vals = [e.id, e.date, TYPES[e.type] || e.type, e.inv || '', e.type === 'comm' ? e.principal : (e.party || ''), e.vehicle || '', e.route || '',
    e.pos || '', e.base || 0, e.cgst || 0, e.sgst || 0, e.igst || 0, e.total || 0, e.received || 0, e.mode || '', e.ref || '',
    e.gross || '', e.commPct || '', e.note || '', e.by || '', new Date(), JSON.stringify(e)];
  if (row > 0) sh.getRange(row, 1, 1, vals.length).setValues([vals]); else sh.appendRow(vals);
}
function delEntry(id, role) {
  var sh = entrySheet(), row = findRow(sh, id); if (row < 0) return;
  if (role !== 'ca') { var old = JSON.parse(sh.getRange(row, HEAD.length).getValue()); if (locked(old.date)) throw new Error('Month is locked by CA'); }
  sh.deleteRow(row);
}