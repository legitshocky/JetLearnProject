/**
 * WrongFormService.js
 *
 * Teachers may fill the migration form for ONE thing only: a course change (CCTC). Every other reason is raised by CLS / TP / ops.
 * A migration ticket is wrong when:
 *   - a teacher filled it for any reason that is not a course change, or
 *   - its JLID is empty or matches no learner (whoever filled it).
 * A wrong ticket is flagged in the "Wrong Form Log" sheet, the person who filled it is emailed (their CLS and TP copied) saying the form
 * is cancelled and the right one must be filled, and the ticket moves to Migration Cancelled (only while it is still new).
 * The monthly report per teacher is built from the log and shown in the Command centre ("Form quality").
 *
 * Safe to run often: each ticket is handled once. Only tickets created from WF_STARTS_ON are looked at.
 * The hourly trigger only ACTS when the Script Property WRONG_FORM_ENABLED is "true". "Check now" in the app only looks.
 */
var WF_PIPELINE = '66161281';
var WF_STARTS_ON = '2026-12-15';
var WF_LOOKBACK_DAYS = 3;
var WF_NEW_STAGES = ['128913747', '128913748'];     // Migration Triggered, Work in progress: nobody has acted on it yet
var WF_CANCELLED_STAGE = '133821818';
var WF_TAB = 'Wrong Form Log';
var WF_HEADERS = ['Ticket ID', 'Month', 'Raised', 'JLID', 'Learner', 'Teacher', 'Filled By', 'CLS', 'TP', 'Reason On Form', 'Problem', 'Emailed To', 'Ticket Cancelled', 'Ticket Link', 'Logged'];
var WF = { ID: 0, MONTH: 1, RAISED: 2, JLID: 3, LEARNER: 4, TEACHER: 5, BY: 6, CLS: 7, TP: 8, REASON: 9, PROBLEM: 10, EMAILED: 11, CANCELLED: 12, LINK: 13, LOGGED: 14 };
var WF_PROPS = ['hs_all_associated_contact_emails', 'subject', 'learner_uid', 'reason_of_migration__t_', 'current_teacher__t_', 'createdate', 'hs_pipeline_stage'];

function _wfToken() { return PropertiesService.getScriptProperties().getProperty('HUBSPOT_API_KEY'); }
function _wfEnabled() { return PropertiesService.getScriptProperties().getProperty('WRONG_FORM_ENABLED') === 'true'; }

function _wfSheet() {
  var ss = SpreadsheetApp.openById(OBL_SHEET_ID), sh = ss.getSheetByName(WF_TAB);
  if (!sh) { sh = ss.insertSheet(WF_TAB); sh.appendRow(WF_HEADERS); sh.getRange(1, 1, 1, WF_HEADERS.length).setFontWeight('bold'); sh.setFrozenRows(1); }
  return sh;
}

// A teacher's row by their own email (teachers fill the form with their own address)
function _wfTeacherByEmail(email) {
  var out = null;
  try {
    var sheet = _getCachedSheetData(CONFIG.SHEETS.TEACHER_DATA), low = String(email || '').toLowerCase();
    for (var r = 1; r < sheet.length; r++) {
      if (String(sheet[r][8] || '').trim().toLowerCase() === low) {
        out = { name: String(sheet[r][1] || '').trim(), email: low, tpName: String(sheet[r][6] || '').trim(), clsName: String(sheet[r][7] || '').trim(),
                clsEmail: String(sheet[r][9] || '').trim(), tpEmail: String(sheet[r][10] || '').trim() };
        break;
      }
    }
  } catch (e) { Logger.log('[WrongForm] teacher lookup: ' + e.message); }
  return out;
}

function _wfIsCourseChange(reason) { return String(reason || '').toLowerCase().indexOf('course change') > -1; }

// What is wrong with this ticket? null = nothing, 'wait' = who filled it is not known yet. Never writes anything.
function _wfAssess(t) {
  var p = t.properties || {}, problems = [];
  var submitters = String(p.hs_all_associated_contact_emails || '').toLowerCase().split(/[;,\s]+/).filter(Boolean);
  if (!submitters.length) return 'wait';
  var currentTeacher = ''; try { currentTeacher = getTeacherLabel(p.current_teacher__t_) || ''; } catch (e) {}
  var ticketTeacher = _lfTeacher(currentTeacher);
  var staff = _lfFilledByStaff(submitters.join(','), ticketTeacher);
  var own = staff ? null : _wfTeacherByEmail(submitters[0]);
  var who = own || ticketTeacher;
  var jlid = String(p.learner_uid || '').trim(), reason = String(p.reason_of_migration__t_ || '').trim();

  if (!jlid) problems.push('No JLID on the form');
  else {
    var hs = fetchHubspotByJlid(jlid);
    if (!hs.success && /No learner found/i.test(hs.message || '')) problems.push('JLID ' + jlid + ' matches no learner');
  }
  if (!staff && !_wfIsCourseChange(reason)) problems.push('A teacher filled it for "' + (reason || 'no reason') + '". Teachers fill the form for a course change only');
  if (!problems.length) return null;
  return {
    problems: problems, staff: staff, to: submitters[0], jlid: jlid, reason: reason,
    teacher: own ? own.name : (staff ? '' : currentTeacher), filledBy: staff ? 'CLS/TP/ops' : 'Teacher',
    cls: who.clsEmail || '', tp: who.tpEmail || '',
    learner: String(p.subject || '').replace(/\s*-?\s*Migration Request Raised\s*$/i, '').trim() || jlid || 'the learner',
    raised: p.createdate, stage: p.hs_pipeline_stage
  };
}

function _wfCompose(a) {
  var spec = { headerLabel: 'JetLearn · Migration form', tag: 'Form cancelled', tone: 'bad', learnerName: a.learner, jlid: a.jlid, teacherName: String(a.teacher || a.to.split('@')[0]).split(/\s+/)[0],
    paras: [], rows: [], actionTitle: 'What to do', ctaLabel: 'Open the migration form', ctaHref: LATE_FORM_FORM_URL };
  spec.paras.push('The migration form for ' + a.learner + (a.jlid ? ' (' + a.jlid + ')' : '') + ' has been cancelled because it was filled incorrectly.');
  a.problems.forEach(function(x) { spec.rows.push({ l: 'Problem', v: x }); });
  spec.rows.push({ l: 'Reason chosen', v: a.reason || 'None' });
  spec.actionText = a.staff
    ? 'Please check the JLID and fill the migration form again.'
    : 'Teachers fill the migration form for a course change only. For any other change, tell your CLS or TP manager and they will raise it. If this was a course change, please fill the form again with the correct JLID.';
  spec.footer = 'Your CLS and TP managers are copied. Forms filled incorrectly are counted in the monthly report.';
  return spec;
}

function _wfCancelTicket(id, why) {
  var h = { 'Authorization': 'Bearer ' + _wfToken(), 'Content-Type': 'application/json' };
  var r = monitoredFetch('https://api.hubapi.com/crm/v3/objects/tickets/' + id, { method: 'patch', headers: h, muteHttpExceptions: true,
    payload: JSON.stringify({ properties: { reason_for_migration_cancellation: why, hs_pipeline_stage: WF_CANCELLED_STAGE } }) });
  return r.getResponseCode() === 200;
}

function _wfLog(a, id, emailed, cancelled) {
  var d = new Date(Number(a.raised) || a.raised || new Date());
  _wfSheet().appendRow([id, Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM'), Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd'),
    a.jlid, a.learner, a.teacher || '', a.filledBy + ' (' + a.to + ')', a.cls, a.tp, a.reason, a.problems.join('; '), emailed, cancelled ? 'Yes' : 'No',
    'https://app.hubspot.com/contacts/7729491/record/0-5/' + id, new Date()]);
}

// dry = only report what would happen
function scanWrongForms(dry) {
  var out = { checked: 0, flagged: [], acted: 0, dry: !!dry };
  try {
    if (!_wfToken()) { out.error = 'No HubSpot key.'; return out; }
    var props = PropertiesService.getScriptProperties();
    var floor = new Date(WF_STARTS_ON + 'T00:00:00').getTime();
    var since = Math.max(new Date().getTime() - WF_LOOKBACK_DAYS * 86400000, floor);
    var resp = monitoredFetch('https://api.hubapi.com/crm/v3/objects/tickets/search', { method: 'post',
      headers: { 'Authorization': 'Bearer ' + _wfToken(), 'Content-Type': 'application/json' }, muteHttpExceptions: true,
      payload: JSON.stringify({ filterGroups: [{ filters: [{ propertyName: 'hs_pipeline', operator: 'EQ', value: WF_PIPELINE }, { propertyName: 'createdate', operator: 'GTE', value: String(since) }] }],
        properties: WF_PROPS, sorts: [{ propertyName: 'createdate', direction: 'DESCENDING' }], limit: 100 }) });
    if (resp.getResponseCode() !== 200) { out.error = 'HubSpot search failed (HTTP ' + resp.getResponseCode() + ').'; return out; }
    (JSON.parse(resp.getContentText()).results || []).forEach(function(t) {
      if (props.getProperty('WF_' + t.id)) return;
      if (STAGE_IS_CANCELLED(t.properties.hs_pipeline_stage)) return;
      out.checked++;
      var a = _wfAssess(t);
      if (a === 'wait' || !a) { if (a === null) props.setProperty('WF_' + t.id, 'ok'); return; }
      var item = { ticketId: t.id, learner: a.learner, jlid: a.jlid, teacher: a.teacher || a.to, filledBy: a.filledBy, problems: a.problems, reason: a.reason, willCancel: WF_NEW_STAGES.indexOf(a.stage) > -1 };
      out.flagged.push(item);
      if (dry) return;
      var emailed = '', cancelled = false;
      try {
        var tpl = HtmlService.createTemplateFromFile('KitTeacherTemplate'); tpl.data = _wfCompose(a);
        var cc = [a.cls, a.tp].filter(function(e, i, arr) { return e && isValidEmail(e) && arr.indexOf(e) === i && e.toLowerCase() !== a.to; }).join(',');
        sendTrackedEmail({ to: a.to, cc: cc, subject: 'Migration form cancelled: ' + a.learner + (a.jlid ? ' (' + a.jlid + ')' : ''), htmlBody: tpl.evaluate().getContent(), jlid: a.jlid });
        emailed = a.to + (cc ? ' (cc ' + cc + ')' : '');
      } catch (se) { Logger.log('[WrongForm] email failed for ' + t.id + ': ' + se.message); emailed = 'FAILED: ' + se.message; }
      if (item.willCancel) cancelled = _wfCancelTicket(t.id, 'Incorrect form: ' + a.problems.join('; '));
      try { addNoteToHubSpotTicket(t.id, 'Incorrect form. ' + a.problems.join('. ') + '.<br>' + (emailed.indexOf('FAILED') === 0 ? 'The email could not be sent.' : 'Emailed ' + emailed + '.') + '<br>' + (cancelled ? 'Ticket cancelled.' : 'Ticket left as it is (already being worked on).')); } catch (ne) {}
      _wfLog(a, t.id, emailed, cancelled);
      if (emailed.indexOf('FAILED') !== 0) props.setProperty('WF_' + t.id, 'flagged');   // a failed email is tried again on the next run
      out.acted++;
    });
  } catch (e) { Logger.log('[WrongForm] scan failed: ' + e.message); out.error = e.message; }
  return out;
}
function STAGE_IS_CANCELLED(stage) { return ['133821818', '153457301'].indexOf(String(stage)) > -1; }

function wrongFormTrigger() { if (_wfEnabled()) scanWrongForms(false); }
function setupWrongFormTrigger() {
  ScriptApp.getProjectTriggers().forEach(function(t) { if (t.getHandlerFunction() === 'wrongFormTrigger') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('wrongFormTrigger').timeBased().everyHours(1).create();
}

// ── App: preview, switch, report ──
function wrongFormPreview() { var r = scanWrongForms(true); r.enabled = _wfEnabled(); return r; }
function setWrongFormAuto(on) {
  PropertiesService.getScriptProperties().setProperty('WRONG_FORM_ENABLED', on ? 'true' : 'false');
  if (on) setupWrongFormTrigger();
  return { success: true, enabled: !!on };
}

// month = 'yyyy-MM'. One block per teacher: how many wrong forms and why.
function getWrongFormReport(month) {
  try {
    var sh = _wfSheet(), n = sh.getLastRow(), rows = n > 1 ? sh.getRange(2, 1, n - 1, WF_HEADERS.length).getValues() : [];
    var months = {}, by = {};
    rows.forEach(function(r) { months[r[WF.MONTH]] = true; });
    var list = Object.keys(months).sort().reverse();
    month = month || list[0] || Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM');
    rows.filter(function(r) { return r[WF.MONTH] === month; }).forEach(function(r) {
      var key = String(r[WF.TEACHER] || r[WF.BY]).trim() || 'Unknown';
      var o = by[key] || (by[key] = { teacher: key, count: 0, wrongReason: 0, badJlid: 0, cls: r[WF.CLS], tp: r[WF.TP], items: [] });
      o.count++;
      if (/matches no learner|No JLID/i.test(r[WF.PROBLEM])) o.badJlid++;
      if (/Teachers fill the form/i.test(r[WF.PROBLEM])) o.wrongReason++;
      o.items.push({ ticketId: r[WF.ID], jlid: r[WF.JLID], learner: r[WF.LEARNER], reason: r[WF.REASON], problem: r[WF.PROBLEM], cancelled: r[WF.CANCELLED], link: r[WF.LINK],
        raised: r[WF.RAISED] instanceof Date ? Utilities.formatDate(r[WF.RAISED], Session.getScriptTimeZone(), 'yyyy-MM-dd') : String(r[WF.RAISED]) });
    });
    var teachers = Object.keys(by).map(function(k) { return by[k]; }).sort(function(a, b) { return b.count - a.count; });
    return { success: true, month: month, months: list, teachers: teachers, total: teachers.reduce(function(s, x) { return s + x.count; }, 0), enabled: _wfEnabled() };
  } catch (e) { return { success: false, message: e.message }; }
}
