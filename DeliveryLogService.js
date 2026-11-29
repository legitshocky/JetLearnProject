// ============================================================
// DELIVERY LOG — who got the migration message, and who did not
// Every migration (manual form or auto) records, per recipient: WhatsApp numbers, parent emails and the teachers' emails
// -> sent / failed (with the reason) / not-sent (a contact on the deal that was not messaged, and why).
// The result goes back to the screen, onto the HubSpot ticket (auto) and into the "Delivery Log" sheet so it can be checked later.
// ============================================================

var DELIVERY_LOG_COLS = ['Timestamp', 'JLID', 'Learner', 'Run', 'Channel', 'To', 'Who', 'Status', 'Reason', 'RunId'];

function _dlDigits(v) { return String(v == null ? '' : v).replace(/\D/g, ''); }

function _getDeliveryLogSheet() {
  var ss = SpreadsheetApp.openById(CONFIG.AUDIT_SHEET_ID);
  var sh = ss.getSheetByName('Delivery Log');
  if (!sh) {
    sh = ss.insertSheet('Delivery Log');
    sh.appendRow(DELIVERY_LOG_COLS);
    sh.getRange(1, 1, 1, DELIVERY_LOG_COLS.length).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

// Adds a "not-sent" row for every phone / email on the deal that this migration did not attempt. Pure given `contacts` (testable).
function _dlAddNotSent(deliveries, contacts, opts) {
  opts = opts || {};
  var tried = { phone: {}, email: {} };
  (deliveries || []).forEach(function(d) {
    if (d.channel === 'WhatsApp') tried.phone[_dlDigits(d.to).slice(-10)] = true;
    else if (d.channel === 'Email' && /parent/i.test(d.who || '')) tried.email[String(d.to).toLowerCase()] = true;
  });
  var seenP = {}, seenE = {};
  ((contacts && contacts.contacts) || []).forEach(function(c) {
    var k = _dlDigits(c.number).slice(-10);
    if (!k || seenP[k] || tried.phone[k]) return;
    seenP[k] = true;
    var exP = (opts.excludedPhones || []).indexOf(k) !== -1;
    deliveries.push({ channel: 'WhatsApp', to: c.number, who: c.label || 'Contact on the deal', status: 'not-sent',
      reason: exP ? 'Skipped: you unticked this contact' : opts.whatsappOff ? 'WhatsApp was switched off for this migration' : 'Not selected for this migration' });
  });
  ((contacts && contacts.emails) || []).forEach(function(e) {
    var k = String(e || '').toLowerCase();
    if (!k || seenE[k] || tried.email[k]) return;
    seenE[k] = true;
    var exE = (opts.excludedEmails || []).indexOf(k) !== -1;
    deliveries.push({ channel: 'Email', to: e, who: 'Parent / contact on the deal', status: 'not-sent',
      reason: exE ? 'Skipped: you unticked this contact' : opts.emailOff ? 'Parent email was switched off for this migration' : 'Not selected for this migration' });
  });
  return deliveries;
}

// One short block for the HubSpot ticket note / audit notes.
function _formatDeliveryNote(deliveries, practiceDoc) {
  var lines = [];
  var by = function(ch) { return (deliveries || []).filter(function(d) { return d.channel === ch; }); };
  ['WhatsApp', 'Email'].forEach(function(ch) {
    var rows = by(ch);
    if (!rows.length) return;
    lines.push((ch === 'WhatsApp' ? 'WhatsApp' : 'Emails') + ':');
    rows.forEach(function(d) {
      lines.push('  ' + (d.status === 'sent' ? '✅ sent   ' : d.status === 'failed' ? '❌ FAILED ' : '⚠ not sent ') + d.to + (d.who ? ' (' + d.who + ')' : '') + (d.reason ? ' — ' + d.reason : ''));
    });
  });
  var bad = (deliveries || []).filter(function(d) { return d.status !== 'sent'; });
  if (bad.length) lines.unshift('⚠ ' + bad.length + ' recipient(s) did NOT get the message — check below.');
  if (practiceDoc) {
    lines.push('Practice document: ' + (practiceDoc.status === 'success' ? '✅ ' : practiceDoc.status === 'skipped' ? '➖ not updated — ' : '❌ NOT updated — ') + (practiceDoc.detail || ''));
  }
  return lines.join('\n');
}

function _logDeliveries(data, runId, deliveries, runType) {
  try {
    if (!deliveries || !deliveries.length) return;
    var sh = _getDeliveryLogSheet();
    var now = new Date();
    var rows = deliveries.map(function(d) {
      return [now, data.jlid || '', data.learner || '', runType || '', d.channel, String(d.to || ''), d.who || '', d.status, d.reason || '', runId || ''];
    });
    sh.getRange(sh.getLastRow() + 1, 1, rows.length, DELIVERY_LOG_COLS.length).setValues(rows);
  } catch (e) {
    Logger.log('[DeliveryLog] write failed: ' + e.message);
  }
}

// Screen: the latest run for a learner, or (no JLID) every problem from the last 7 days.
function getDeliveryReport(jlid) {
  try {
    jlid = String(jlid || '').trim();
    var sh = _getDeliveryLogSheet();
    var last = sh.getLastRow();
    if (last < 2) return { success: true, jlid: jlid, rows: [], when: '' };
    var vals = sh.getRange(2, 1, last - 1, DELIVERY_LOG_COLS.length).getValues();
    var toRow = function(r) { return { when: (r[0] instanceof Date ? r[0].toISOString() : String(r[0])), jlid: r[1], learner: r[2], run: r[3], channel: r[4], to: r[5], who: r[6], status: r[7], reason: r[8], runId: r[9] }; };
    if (jlid) {
      var mine = vals.filter(function(r) { return String(r[1]).trim() === jlid; });
      if (!mine.length) return { success: true, jlid: jlid, rows: [], when: '' };
      var runId = mine[mine.length - 1][9];
      var rows = mine.filter(function(r) { return r[9] === runId; }).map(toRow);
      return { success: true, jlid: jlid, rows: rows, when: rows[0].when };
    }
    var cutoff = new Date().getTime() - 7 * 24 * 3600 * 1000;
    var bad = vals.filter(function(r) { return r[7] !== 'sent' && new Date(r[0]).getTime() >= cutoff; }).map(toRow).reverse().slice(0, 200);
    return { success: true, jlid: '', rows: bad, problems: true };
  } catch (e) {
    return { success: false, message: e.message };
  }
}
