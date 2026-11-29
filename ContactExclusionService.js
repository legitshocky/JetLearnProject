// ============================================================
// CONTACT EXCLUSIONS — contacts you unticked stay skipped
// In the migration form every number / email on the deal is ticked by default. When you UNTICK one (an old parent, a wrong number), it is
// remembered for that learner: the next manual migration shows it unticked, and auto migration never messages it.
// Only contacts you unticked are skipped; nothing else is ever left out. Ticking it again brings it back.
// Stored in the "Contact Exclusions" sheet of the audit spreadsheet (one row per skipped contact, editable by hand).
// ============================================================

var CONTACT_EXCL_COLS = ['JLID', 'Kind', 'Value', 'Excluded By', 'When'];

function _getContactExclSheet() {
  var ss = SpreadsheetApp.openById(CONFIG.AUDIT_SHEET_ID);
  var sh = ss.getSheetByName('Contact Exclusions');
  if (!sh) {
    sh = ss.insertSheet('Contact Exclusions');
    sh.appendRow(CONTACT_EXCL_COLS);
    sh.getRange(1, 1, 1, CONTACT_EXCL_COLS.length).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

// phone -> last 10 digits (so +44 7401 469536, 447401469536 and 07401469536 are the same contact), email -> lower case
function _ceKey(kind, value) {
  if (kind === 'phone') return String(value == null ? '' : value).replace(/\D/g, '').slice(-10);
  return String(value == null ? '' : value).trim().toLowerCase();
}

function getContactExclusions(jlid) {
  var out = { phones: [], emails: [] };
  try {
    jlid = String(jlid || '').trim().toLowerCase();
    if (!jlid) return out;
    var sh = _getContactExclSheet();
    var last = sh.getLastRow();
    if (last < 2) return out;
    sh.getRange(2, 1, last - 1, 3).getValues().forEach(function(r) {
      if (String(r[0]).trim().toLowerCase() !== jlid) return;
      var k = _ceKey(String(r[1]), r[2]);
      if (!k) return;
      (String(r[1]) === 'phone' ? out.phones : out.emails).push(k);
    });
  } catch (e) { Logger.log('[ContactExclusions] read failed: ' + e.message); }
  return out;
}

function setContactExcluded(jlid, kind, value, excluded, who) {
  try {
    jlid = String(jlid || '').trim();
    kind = String(kind || '');
    if (!jlid || (kind !== 'phone' && kind !== 'email')) return { success: false, message: 'Bad request.' };
    var key = _ceKey(kind, value);
    if (!key) return { success: false, message: 'No contact given.' };
    var sh = _getContactExclSheet();
    var last = sh.getLastRow();
    var rows = last >= 2 ? sh.getRange(2, 1, last - 1, 3).getValues() : [];
    var hits = [];
    rows.forEach(function(r, i) { if (String(r[0]).trim().toLowerCase() === jlid.toLowerCase() && String(r[1]) === kind && _ceKey(kind, r[2]) === key) hits.push(i + 2); });
    if (excluded) {
      if (!hits.length) sh.appendRow([jlid, kind, String(value), who || '', new Date()]);
    } else {
      hits.reverse().forEach(function(rowNo) { sh.deleteRow(rowNo); });
    }
    return { success: true, excluded: !!excluded };
  } catch (e) {
    Logger.log('[ContactExclusions] set failed: ' + e.message);
    return { success: false, message: e.message };
  }
}
