// ============================================================
// LEAVE OFFERS — the parent taps a button on the "class cancelled for planned leave" WhatsApp message
//
// When exactly ONE class is cancelled for the teacher's leave, the WhatsApp message carries quick-reply buttons:
//   [Slot 1] [Slot 2] [Slot 3]              (3 open slots)
//   [Slot 1] [Slot 2]                       (2 slots)
//   [Slot 1]                                (1 slot)
// WATI delivers a tap to our webhook as an ordinary message whose text is the button label. This file remembers what each parent was
// offered ("Leave Offers" sheet) and, on a tap, records the choice on the JetGuide's HubSpot task and the deal, and thanks the parent.
// Nothing is booked automatically: the offered slot is "subject to confirmation", the JetGuide confirms with the teacher.
// ============================================================

var LEAVE_OFFER_COLS = ['Created', 'JLID', 'Learner', 'Teacher', 'Phone Key', 'Phone', 'Class', 'Slot 1', 'Slot 2', 'Slot 3', 'Status', 'Choice', 'Replied At', 'Task Id', 'Deal Id', 'JetGuide', 'Parent', 'Group'];
var LEAVE_BUTTONS = ['Slot 1', 'Slot 2', 'Slot 3'];
var LEAVE_OFFER_DAYS = 14;

// WhatsApp returns a button's text as it was typed in the template ("SLOT 1", "Slot 1", ...): match it ignoring capitals and spaces
function _loCanon(text) {
  var k = String(text == null ? '' : text).toLowerCase().replace(/\s+/g, '');
  for (var i = 0; i < LEAVE_BUTTONS.length; i++) if (LEAVE_BUTTONS[i].toLowerCase().replace(/\s+/g, '') === k) return LEAVE_BUTTONS[i];
  return '';
}

function _loDigitsKey(p) { return String(p == null ? '' : p).replace(/\D/g, '').slice(-10); }

// Every WhatsApp message passes through here, so a cheap check first: no offer was sent in the last 14 days = nothing to do.
function _loActive(nowMs) {
  try {
    var last = parseInt(PropertiesService.getScriptProperties().getProperty('LEAVE_OFFERS_LAST') || '0', 10);
    return last > 0 && ((nowMs || new Date().getTime()) - last) < LEAVE_OFFER_DAYS * 86400000;
  } catch (e) { return false; }
}

function _loSheet() {
  var ss = SpreadsheetApp.openById(CONFIG.AUDIT_SHEET_ID);
  var sh = ss.getSheetByName('Leave Offers');
  if (!sh) {
    sh = ss.insertSheet('Leave Offers');
    sh.appendRow(LEAVE_OFFER_COLS);
    sh.getRange(1, 1, 1, LEAVE_OFFER_COLS.length).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

// offer: { jlid, learner, teacher, phones:[...], classLabel, slots:[...], taskId, dealId, jetGuide, parentName }
function saveLeaveOffers(offer) {
  try {
    var phones = (offer.phones || []).filter(Boolean);
    if (!phones.length) return { saved: 0 };
    var sh = _loSheet(), now = new Date(), group = 'lo_' + now.getTime();
    var rows = phones.map(function(p) {
      return [now, offer.jlid || '', offer.learner || '', offer.teacher || '', _loDigitsKey(p), String(p), offer.classLabel || '', (offer.slots || [])[0] || '', (offer.slots || [])[1] || '', (offer.slots || [])[2] || '',
        'open', '', '', offer.taskId || '', offer.dealId || '', offer.jetGuide || '', offer.parentName || '', group];
    });
    sh.getRange(sh.getLastRow() + 1, 1, rows.length, LEAVE_OFFER_COLS.length).setValues(rows);
    try { PropertiesService.getScriptProperties().setProperty('LEAVE_OFFERS_LAST', String(now.getTime())); } catch (pe) {}
    return { saved: rows.length, group: group };
  } catch (e) {
    Logger.log('[LeaveOffers] save failed: ' + e.message);
    return { saved: 0, error: e.message };
  }
}

// The newest offer for this phone that still waits for the parent's tap (open), not older than 14 days.
function _loFind(waId, statuses, nowMs) {
  var key = _loDigitsKey(waId);
  if (!key) return null;
  var sh = _loSheet(), last = sh.getLastRow();
  if (last < 2) return null;
  var vals = sh.getRange(2, 1, last - 1, LEAVE_OFFER_COLS.length).getValues();
  var cutoff = (nowMs || new Date().getTime()) - LEAVE_OFFER_DAYS * 86400000;
  for (var i = vals.length - 1; i >= 0; i--) {
    var r = vals[i];
    if (String(r[4]) !== key || statuses.indexOf(String(r[10])) === -1) continue;
    var created = r[0] instanceof Date ? r[0].getTime() : new Date(r[0]).getTime();
    if (!(created >= cutoff)) continue;
    return { rowNo: i + 2, jlid: r[1], learner: r[2], teacher: r[3], phone: r[5], classLabel: r[6], option1: r[7], option2: r[8], option3: r[9], status: r[10], taskId: r[13], dealId: r[14], jetGuide: r[15], parent: r[16], group: r[17] };
  }
  return null;
}

function _loUpdate(offer, status, choice) {
  var sh = _loSheet();
  sh.getRange(offer.rowNo, 11, 1, 3).setValues([[status, choice || '', new Date()]]);
  // the other numbers of the same parent got the same offer: once one of them answers, the rest are closed
  var last = sh.getLastRow();
  if (offer.group && last >= 2) {
    var grp = sh.getRange(2, 18, last - 1, 1).getValues(), st = sh.getRange(2, 11, last - 1, 1).getValues();
    for (var i = 0; i < grp.length; i++) {
      if (String(grp[i][0]) === offer.group && (i + 2) !== offer.rowNo && String(st[i][0]) === 'open') sh.getRange(i + 2, 11).setValue('answered-elsewhere');
    }
  }
}

// Adds a line to the JetGuide's task (keeps what is already there)
function _loTaskAppend(taskId, text) {
  try {
    if (!taskId) return false;
    var token = PropertiesService.getScriptProperties().getProperty('HUBSPOT_API_KEY');
    var g = monitoredFetch('https://api.hubapi.com/crm/v3/objects/tasks/' + taskId + '?properties=hs_task_body', { method: 'get', headers: { Authorization: 'Bearer ' + token }, muteHttpExceptions: true });
    var cur = g.getResponseCode() === 200 ? ((JSON.parse(g.getContentText()).properties || {}).hs_task_body || '') : '';
    var r = monitoredFetch('https://api.hubapi.com/crm/v3/objects/tasks/' + taskId, { method: 'patch', headers: { Authorization: 'Bearer ' + token, 'Content-Type': 'application/json' },
      payload: JSON.stringify({ properties: { hs_task_body: (cur ? cur + '\n\n' : '') + text, hs_task_priority: 'HIGH', hs_task_status: 'NOT_STARTED' } }), muteHttpExceptions: true });
    return r.getResponseCode() === 200;
  } catch (e) { Logger.log('[LeaveOffers] task update failed: ' + e.message); return false; }
}

function _loRecord(offer, text) {
  var okTask = _loTaskAppend(offer.taskId, text);
  var okNote = false;
  try { if (offer.dealId) okNote = addNoteToHubSpotDeal(offer.dealId, text); } catch (e) {}
  return okTask || okNote;
}

function _loReply(waId, text) {
  try { return sendWatiSessionMessage(waId, text); } catch (e) { Logger.log('[LeaveOffers] reply failed: ' + e.message); return null; }
}

// Called by the WATI webhook for every incoming message. Returns true when the message was a reply to a leave offer (so nothing else handles it).
function handleLeaveButtonReply(waId, text, nowMs) {
  try {
    text = _loCanon(text);
    if (!text || !_loActive(nowMs)) return false;
    var offer = _loFind(waId, ['open'], nowMs);
    if (!offer) return false;
    var who = (offer.parent ? offer.parent + ' (' : '(') + offer.learner + ', ' + offer.jlid + ')';
    if (text === 'Slot 1' || text === 'Slot 2' || text === 'Slot 3') {
      var label = text === 'Slot 1' ? offer.option1 : text === 'Slot 2' ? offer.option2 : offer.option3;
      if (!label) { return false; }   // that button was not part of what this parent received
      _loUpdate(offer, 'chosen', text + ': ' + label);
      _loRecord(offer, '✅ Parent reply to the make-up offer: ' + who + ' tapped ' + text + ' — ' + label + ' with ' + offer.teacher + ' (for the class on ' + offer.classLabel + '). Please confirm it with the teacher and book it.');
      _loReply(waId, 'Thank you! We have noted ' + label + ' for ' + offer.learner + '’s make-up class. Our team will confirm it with you shortly.');
      return true;
    }
    return true;
  } catch (e) {
    Logger.log('[LeaveOffers] button reply failed: ' + e.message);
    return false;
  }
}
