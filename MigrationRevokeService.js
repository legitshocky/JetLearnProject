// ============================================================
// REVOKE A MIGRATION — the learner goes back to the old teacher, the migration ticket is cancelled, the parent is told
//
//   same course (teacher-only migration): the old teacher continues the course the learner was on
//   CCTC: the learner stays on the NEW course, but with the OLD teacher (the old teacher has been upskilled)
//
// Order is chosen so the learner is never left without classes:
//   1. checks (nothing is touched if one fails)            2. book the classes with the returning teacher
//   3. cancel the leaving teacher's FUTURE classes         4. ticket -> Migration Cancelled, reason "Current Teacher Upskilled"
//   5. tell the parent (WhatsApp + email, every contact)   6. tell the teacher who is losing the learner
// The calendar rules of the clean-up apply to step 3 unchanged: only future classes, exact (<JLID>) title, verified afterwards.
// ============================================================

var JL_REVOKE_TEMPLATE = 'migration_cancelled_old_teacher';
var JL_REVOKE_REASON = 'Current Teacher Upskilled';

// what the WATI template says (create it in WATI with exactly these variable names)
var JL_REVOKE_TEMPLATE_TEXT = 'Dear {{Parent}},\n\nFollowing our recent discussion with the Curriculum Expert, we\u2019re writing to inform you that *{{Learner}}* will continue the course with the same instructor, {{Teacher}}, who best aligns with the learning needs and goals.\n\n'
  + '\uD83D\uDC69\u200D\uD83C\uDFEB Teacher: {{Teacher}}\n\uD83D\uDCD6 Course: {{Course}}\n\uD83D\uDCC5 Class Schedule: {{Weekday}} at {{Time}}\n\uD83D\uDD17 Join Zoom Meeting: {{Link}}\n\n'
  + 'We are confident this will keep *{{Learner}}\u2019s* learning experience on track. If you have any questions or need further assistance, feel free to reach out \u2014 we\u2019re always here to support you.\n\nWarm regards,\nTeam JetLearn';

// the form's timezone select holds an IANA name or a GMT label: both end up as an IANA name
function _mrvIana(v) {
  v = String(v || '').trim();
  var m = v.match(/^([A-Za-z_]+(?:\/[A-Za-z_\-]+)+)/);
  if (m) return m[1];
  try { var z = _gmtLabelToIana(v); if (z) return z; } catch (e) {}
  return 'Europe/London';
}

function _mrvNorm(o) {
  o = o || {};
  var sessions = (o.classSessions || []).map(function(s) { return { day: String(s.day || '').trim(), time: String(s.time || '').trim(), every: s.every || 'weekly', repeat: s.repeat }; }).filter(function(s) { return s.day && s.time; });
  var n = parseInt(o.totalClasses, 10);
  return {
    jlid: String(o.jlid || '').trim(), learner: String(o.learner || '').trim(),
    returnTeacher: _otcStrip(o.returnTeacher), removeTeacher: _otcStrip(o.removeTeacher),
    cctc: !!o.cctc, course: String(o.course || '').trim(), sessions: sessions,
    startDate: String(o.startDate || '').trim(), iana: _mrvIana(o.iana),
    totalClasses: isNaN(n) ? 0 : n, performedBy: String(o.performedBy || ''),
    skipBooking: !!o.skipBooking, clsManager: String(o.clsManager || '').trim(), jetGuide: String(o.jetGuide || '').trim(), phones: o.phones || null, emails: o.emails || null
  };
}

function _mrvProblems(d, forRun) {
  var p = [];
  if (!/^JL\d+[A-Za-z0-9]*$/i.test(d.jlid)) p.push('Load a learner (JLID) first.');
  if (!d.returnTeacher) p.push('Choose the teacher the learner goes back to.');
  if (!d.removeTeacher) p.push('Choose the teacher who is leaving the learner.');
  if (d.returnTeacher && d.removeTeacher && d.returnTeacher.toLowerCase() === d.removeTeacher.toLowerCase()) p.push('The two teachers are the same person.');
  if (!d.skipBooking) {
    if (!d.course) p.push('Give the course the classes are for.');
    if (!d.sessions.length) p.push('Add at least one class day and time (in the form above).');
    if (!/^\d{4}-\d{2}-\d{2}$/.test(d.startDate)) p.push('Give a start date for the classes.');
    if (d.totalClasses < 1 || d.totalClasses > 60) p.push('Total classes must be between 1 and 60.');
  }
  return p;
}

// Everything the person should see before anything changes. Read-only.
function previewMigrationRevoke(opts) {
  var d = _mrvNorm(opts), out = { success: false, checks: [], blocks: [], warnings: [] };
  try {
    var probs = _mrvProblems(d);
    if (probs.length) { out.message = probs.join(' '); return out; }
    var now = new Date().getTime();

    // the ticket
    var tk = MIG_AUTO.cancelTicket(d.jlid, JL_REVOKE_REASON, true);
    out.ticket = tk;
    if (!tk.success) out.blocks.push(tk.message);
    else if (tk.already) out.warnings.push('The ticket is already cancelled. It will be left as it is.');
    else out.checks.push('Ticket ' + tk.stageName + ' → Migration Cancelled (reason: ' + JL_REVOKE_REASON + ').');

    // the leaving teacher's future classes
    var cx = cancelOldTeacherFutureClasses(d.jlid, d.removeTeacher, d.returnTeacher, { dryRun: true, log: false });
    out.cancel = cx;
    if (!cx.success) out.blocks.push(cx.message);
    else if (cx.none) out.warnings.push(d.removeTeacher + ' has no future class for this learner on the calendar, so there is nothing to cancel.');
    else out.checks.push(cx.totalFuture + ' future class(es) of ' + d.removeTeacher + ' will be cancelled (past classes are never touched).');

    // the returning teacher: does anything exist already?
    var existing = 0;
    try {
      var info = _lookupTeacherCalendarInfo(d.returnTeacher) || {};
      if (!info.calendarId && !info.email) out.blocks.push(d.returnTeacher + ' is not in the teacher sheet with a calendar, so classes cannot be booked.');
      else existing = _otcCollect(info.calendarId, d.jlid, now, function(ev) { return _otcTitleHas(ev.summary, d.jlid); }).reduce(function(n, it) { return n + it.futureCount; }, 0);
    } catch (ee) { out.warnings.push('Could not read ' + d.returnTeacher + '’s calendar (' + ee.message + ').'); }
    out.existing = existing;
    if (d.skipBooking) out.checks.push('No new classes will be booked (you chose to skip booking).');
    else if (existing > 0) out.warnings.push(d.returnTeacher + ' already has ' + existing + ' future class(es) for this learner. Booking again would double them, so tick “Skip booking” if these are the right ones.');
    else out.checks.push(d.totalClasses + ' classes will be booked with ' + d.returnTeacher + ' (' + d.sessions.map(function(s) { return s.day.slice(0, 3) + ' ' + s.time; }).join(', ') + ') from ' + d.startDate + ', course: ' + d.course + '.');

    // CCTC: the returning teacher must be able to teach the new course
    if (d.cctc && d.course) {
      var up = _lfUpskilled(d.returnTeacher, d.course);
      if (up === false) out.warnings.push(d.returnTeacher + ' is not upskilled for ' + d.course + ' yet. Revoke goes ahead anyway; make sure they can teach it.');
      else if (up === null) out.warnings.push('Could not check whether ' + d.returnTeacher + ' is upskilled for ' + d.course + '. Check before you continue.');
      else out.checks.push(d.returnTeacher + ' is upskilled for ' + d.course + '.');
    }

    // the deal and the practice document
    try {
      var dl = _mrvReadDeal(d.jlid);
      if (dl.error) out.warnings.push(dl.error + ' The deal will not be updated.');
      else {
        var pl = _mrvDealPlan(dl, d.returnTeacher);
        if (!pl.teacherId) out.blocks.push('No HubSpot teacher id found for ' + d.returnTeacher + ', so the deal\u2019s current teacher cannot be set back.');
        else out.checks.push('Deal: current teacher \u2192 ' + d.returnTeacher + (pl.previousChanged ? ', removed from previous teachers' : '') + ', migration requests ' + pl.countBefore + ' \u2192 ' + pl.count + '.');
        out.checks.push(dl.hs.practiceDocumentLink ? 'Practice document: access goes back to ' + d.returnTeacher + ', and ' + d.removeTeacher + ' loses it.' : 'The deal has no practice document link, so no document access changes.');
      }
    } catch (de) { out.warnings.push('Could not read the deal (' + de.message + ').'); }

    try {
      var ft = _mrvFindUpskillTasks(d.jlid, d.removeTeacher);
      if (!ft.error && ft.ids.length) out.checks.push(ft.ids.length + ' upskilling task(s) for ' + d.removeTeacher + ' will be removed from the deal.');
    } catch (ue) {}

    // who will hear about it
    var c = getWatiContactsForJlid(d.jlid) || {};
    out.contacts = (c.contacts || []).map(function(x) { return { number: x.number, label: x.label || '' }; });
    out.emails = c.emails || [];
    if (!out.contacts.length && !out.emails.length) out.warnings.push('No phone number or email was found on the deal, so the parent cannot be told from here.');
    var rinfo = {}; try { rinfo = _lookupTeacherCalendarInfo(d.removeTeacher) || {}; } catch (e3) {}
    out.removeTeacherEmail = rinfo.email || '';
    if (!rinfo.email) out.warnings.push(d.removeTeacher + ' has no email in the teacher sheet, so they cannot be told.');

    out.success = out.blocks.length === 0;
    out.message = out.success ? 'Ready. Nothing has been changed yet.' : 'Cannot revoke yet: ' + out.blocks.join(' ');
    return out;
  } catch (e) {
    Logger.log('[previewMigrationRevoke] ' + e.message);
    out.message = 'Could not prepare the revoke: ' + e.message;
    return out;
  }
}


// ── what the migration wrote on the DEAL, put back: current teacher, previous teachers (the old teacher was appended), request count (+1) ──
function _mrvTeacherHsId(name) {
  var id = null;
  try { id = getTeacherHsId((typeof resolveTeacherName === 'function') ? resolveTeacherName(name) : name) || getTeacherHsId(name); } catch (e) {}
  return id || null;
}
function _mrvSameName(a, b) { return String(a || '').trim().toLowerCase() === String(b || '').trim().toLowerCase(); }

function _mrvReadDeal(jlid) {
  var h = fetchHubspotByJlid(jlid);
  if (!h || !h.success || !h.data || !h.data.dealId) return { error: 'No HubSpot deal found for ' + jlid + '.' };
  var token = PropertiesService.getScriptProperties().getProperty('HUBSPOT_API_KEY');
  var r = monitoredFetch('https://api.hubapi.com/crm/v3/objects/deals/' + h.data.dealId + '?properties=current_teacher,previous_teachers,migration_request_count',
    { method: 'get', headers: { 'Authorization': 'Bearer ' + token }, muteHttpExceptions: true });
  if (r.getResponseCode() !== 200) return { error: 'HubSpot would not give the deal (HTTP ' + r.getResponseCode() + ').' };
  return { dealId: h.data.dealId, token: token, props: JSON.parse(r.getContentText()).properties || {}, hs: h.data };
}

// the values the deal should hold after the undo
function _mrvDealPlan(deal, returnTeacher) {
  var p = deal.props, prev = String(p.previous_teachers || '').split(';').map(function(x) { return x.trim(); }).filter(Boolean);
  var kept = prev.filter(function(x) { return !_mrvSameName(x, returnTeacher); });
  var cnt = parseInt(p.migration_request_count || '0', 10); if (isNaN(cnt)) cnt = 0;
  var id = _mrvTeacherHsId(returnTeacher);
  return { teacherId: id, previous: kept.join('; '), previousChanged: kept.length !== prev.length, count: String(Math.max(cnt - 1, 0)), countBefore: cnt };
}

function _mrvUndoDeal(jlid, returnTeacher) {
  var out = { success: false, message: '' };
  var deal = _mrvReadDeal(jlid);
  if (deal.error) { out.message = deal.error; return out; }
  var plan = _mrvDealPlan(deal, returnTeacher);
  if (!plan.teacherId) { out.message = 'No HubSpot teacher id found for ' + returnTeacher + ', so the deal\u2019s current teacher was NOT changed back.'; return out; }
  var props = { current_teacher: plan.teacherId, previous_teachers: plan.previous, migration_request_count: plan.count };
  var r = monitoredFetch('https://api.hubapi.com/crm/v3/objects/deals/' + deal.dealId, { method: 'PATCH', headers: { Authorization: 'Bearer ' + deal.token, 'Content-Type': 'application/json' }, payload: JSON.stringify({ properties: props }), muteHttpExceptions: true });
  var code = r.getResponseCode();
  if (code !== 200 && code !== 204) { out.message = 'HubSpot would not update the deal (HTTP ' + code + ': ' + String(r.getContentText()).slice(0, 160) + ').'; return out; }
  var after = _mrvReadDeal(jlid);
  var okNow = !after.error && String(after.props.current_teacher || '') === String(plan.teacherId);
  out.success = okNow;
  out.message = okNow ? 'Deal: current teacher set back to ' + returnTeacher + (plan.previousChanged ? ', removed from previous teachers' : '') + ', migration requests ' + plan.countBefore + ' \u2192 ' + plan.count + '. Checked in HubSpot.'
    : 'The deal update was sent, but HubSpot still shows a different current teacher. Check the deal.';
  return out;
}

// the migration's booking-log rows for the leaving teacher: marked Cancelled (their calendar events are removed by the clean-up)
function _mrvMarkLog(jlid, teacher) {
  var n = 0;
  try {
    var lg = getBookingLogForJlid(jlid), sh = _getClassBookingLogSheet();
    ((lg && lg.success && lg.rows) || []).forEach(function(r) {
      if (r.status !== 'Active' || String(r.eventTitle || '').indexOf('Reserved : ') === 0) return;
      var t = String(r.teacherName || '').toLowerCase(), w = String(teacher || '').toLowerCase();
      if (t && w && (t.indexOf(w) !== -1 || w.indexOf(t) !== -1)) { sh.getRange(r.rowIndex, 15).setValue('Cancelled'); n++; }
    });
  } catch (e) { Logger.log('[revoke] booking log: ' + e.message); }
  return n;
}

// HubSpot tasks on the deal that the migration created for the leaving teacher ("Upskilling Required: <teacher> \u2192 ..."), not yet started
function _mrvFindUpskillTasks(jlid, teacher) {
  var deal = _mrvReadDeal(jlid);
  if (deal.error) return { error: deal.error, ids: [] };
  var H = { Authorization: 'Bearer ' + deal.token, 'Content-Type': 'application/json' };
  var a = monitoredFetch('https://api.hubapi.com/crm/v4/objects/deals/' + deal.dealId + '/associations/tasks', { method: 'get', headers: H, muteHttpExceptions: true });
  if (a.getResponseCode() !== 200) return { error: 'Could not list the deal\u2019s tasks (HTTP ' + a.getResponseCode() + ').', ids: [] };
  var ids = ((JSON.parse(a.getContentText()).results) || []).map(function(r) { return String(r.toObjectId); });
  if (!ids.length) return { ids: [], token: deal.token };
  var rd = monitoredFetch('https://api.hubapi.com/crm/v3/objects/tasks/batch/read', { method: 'post', headers: H, muteHttpExceptions: true,
    payload: JSON.stringify({ properties: ['hs_task_subject', 'hs_task_status'], inputs: ids.map(function(i) { return { id: i }; }) }) });
  if (rd.getResponseCode() !== 200) return { error: 'Could not read the deal\u2019s tasks (HTTP ' + rd.getResponseCode() + ').', ids: [] };
  var want = ('Upskilling Required: ' + teacher + ' \u2192').toLowerCase();
  var hit = ((JSON.parse(rd.getContentText()).results) || []).filter(function(t) {
    var p = t.properties || {};
    return String(p.hs_task_subject || '').toLowerCase().indexOf(want) === 0 && String(p.hs_task_status || '') !== 'COMPLETED';
  }).map(function(t) { return t.id; });
  return { ids: hit, token: deal.token };
}
function _mrvUndoUpskillTasks(jlid, teacher) {
  var out = { removed: 0, failed: false, message: '' };
  try {
    var f = _mrvFindUpskillTasks(jlid, teacher);
    if (f.error) { out.failed = true; out.message = f.error; return out; }
    if (!f.ids.length) { out.message = 'No open upskilling task for ' + teacher + ' on the deal.'; return out; }
    f.ids.forEach(function(id) {
      var r = monitoredFetch('https://api.hubapi.com/crm/v3/objects/tasks/' + id, { method: 'delete', headers: { Authorization: 'Bearer ' + f.token }, muteHttpExceptions: true });
      if (r.getResponseCode() === 204 || r.getResponseCode() === 200) out.removed++; else out.failed = true;
    });
    out.message = out.failed ? 'Removed ' + out.removed + ' of ' + f.ids.length + ' upskilling task(s); HubSpot refused the rest. Delete them by hand.' : 'Removed ' + out.removed + ' upskilling task(s) for ' + teacher + ' from the deal.';
    return out;
  } catch (e) { out.failed = true; out.message = 'Could not remove the upskilling task: ' + e.message; return out; }
}

function _mrvScheduleText(sessions) { return sessions.map(function(s) { return s.day + ' at ' + s.time; }).join(', '); }

// Runs it. Returns { success, steps:[{key,label,status,detail}], deliveries, message }.
function runMigrationRevoke(opts) {
  var d = _mrvNorm(opts), out = { success: false, steps: [], deliveries: [], message: '' };
  var step = function(key, label, status, detail) { out.steps.push({ key: key, label: label, status: status, detail: detail || '' }); };
  try {
    var pv = previewMigrationRevoke(opts);
    if (!pv.success) { out.message = pv.message; return out; }
    var hs = null; try { var h = fetchHubspotByJlid(d.jlid); if (h && h.success) hs = h.data; } catch (he) {}
    hs = hs || {};
    var learner = d.learner || hs.learnerName || d.jlid;
    var allOk = true;

    // 1. classes with the returning teacher
    var booked = 0;
    if (d.skipBooking || pv.existing > 0) {
      step('book', 'Classes with ' + d.returnTeacher, 'skipped', d.skipBooking ? 'You chose to skip booking.' : 'Already has ' + pv.existing + ' future class(es) for this learner.');
    } else {
      // the learner's class notes (zoom link, practice account login...) are kept, and the JetGuide is on the classes, as in the migration itself
      var desc = ''; try { var ed = getExistingEventDescription(d.jlid); if (ed && ed.success) desc = ed.description || ''; } catch (de) {}
      var bk = bookClassesWithNewTeacher(d.jlid, learner, d.returnTeacher, d.sessions, d.course, d.startDate, d.iana, d.totalClasses,
        (hs.parentEmail ? [hs.parentEmail] : []), d.performedBy || 'Migration revoke', hs.zoomLink || '', d.jetGuide || hs.jetGuideName || '', desc, '');
      if (bk && bk.success !== false) { booked = bk.occurrences || d.totalClasses; step('book', 'Classes with ' + d.returnTeacher, 'done', booked + ' classes booked.'); }
      else {
        step('book', 'Classes with ' + d.returnTeacher, 'failed', (bk && bk.message) || 'Booking failed.');
        out.message = 'Stopped: the classes could not be booked with ' + d.returnTeacher + ', so nothing else was changed. ' + ((bk && bk.message) || '');
        return out;
      }
    }

    // 2. cancel the leaving teacher's future classes
    var cx = cancelOldTeacherFutureClasses(d.jlid, d.removeTeacher, d.returnTeacher, { performedBy: d.performedBy, learner: learner });
    step('cancel', d.removeTeacher + '’s future classes', cx.success ? (cx.none ? 'skipped' : 'done') : 'failed', cx.message);
    if (!cx.success) allOk = false;

    var marked = _mrvMarkLog(d.jlid, d.removeTeacher);
    if (marked) step('log', 'Booking log', 'done', marked + ' booking row(s) of ' + d.removeTeacher + ' marked Cancelled.');

    // the deal: what the migration changed is put back
    var du = _mrvUndoDeal(d.jlid, d.returnTeacher);
    step('deal', 'HubSpot deal', du.success ? 'done' : 'failed', du.message);
    if (!du.success) allOk = false;

    // the upskilling task the migration made for the new teacher's TP manager (the certificate is left alone)
    var ut = _mrvUndoUpskillTasks(d.jlid, d.removeTeacher);
    step('task', 'Upskilling task', ut.failed ? 'failed' : (ut.removed ? 'done' : 'skipped'), ut.message);
    if (ut.failed) allOk = false;

    // the practice document: access back to the returning teacher, the leaving teacher loses it
    if (hs.practiceDocumentLink) {
      var pdr = _updateExistingPracticeDocTeacher(hs.practiceDocumentLink, d.returnTeacher);
      step('doc', 'Practice document', pdr.success ? 'done' : 'failed', pdr.success ? d.returnTeacher + ' has access' + (pdr.removed.length ? '; access removed for ' + pdr.removed.join(', ') : '') + '.' : (pdr.error || 'the sharing could not be updated'));
      if (!pdr.success) allOk = false;
    } else step('doc', 'Practice document', 'skipped', 'The deal has no practice document link.');

    // 3. the ticket
    var tk = MIG_AUTO.cancelTicket(d.jlid, JL_REVOKE_REASON, false);
    step('ticket', 'Migration ticket', tk.success ? 'done' : 'failed', tk.message);
    if (!tk.success) allOk = false;

    // 4. the parent: every contact on the deal that is still ticked
    var contacts = getWatiContactsForJlid(d.jlid) || {};
    var wantP = d.phones ? d.phones.map(function(x) { return String(x).replace(/\D/g, '').slice(-10); }) : null;
    var wantE = d.emails ? d.emails.map(function(x) { return String(x).toLowerCase(); }) : null;
    var schedule = _mrvScheduleText(d.sessions);
    var days = d.sessions.map(function(s) { return s.day; }).join(' & '), times = d.sessions.map(function(s) { return s.time; }).join(' & ');
    var params = [{ name: 'Parent', value: hs.parentName || 'Parent' }, { name: 'Learner', value: learner }, { name: 'Teacher', value: d.returnTeacher },
      { name: 'Course', value: d.course || hs.course || '' }, { name: 'Weekday', value: days || 'unchanged' }, { name: 'Time', value: times || 'unchanged' }, { name: 'Link', value: hs.zoomLink || '' }];
    var seenP = {};
    (contacts.contacts || []).forEach(function(c) {
      var key = String(c.number).replace(/\D/g, '').slice(-10);
      if (!key || seenP[key]) return; seenP[key] = true;
      if (wantP && wantP.indexOf(key) === -1) { out.deliveries.push({ channel: 'WhatsApp', to: c.number, who: c.label || 'Contact on the deal', status: 'not-sent', reason: 'Skipped: you unticked this contact' }); return; }
      try {
        var r = sendWatiMessage(c.number, JL_REVOKE_TEMPLATE, params);
        out.deliveries.push({ channel: 'WhatsApp', to: c.number, who: c.label || 'Contact on the deal', status: r && r.success ? 'sent' : 'failed', reason: r && r.success ? '' : ((r && r.message) || 'WATI refused the message') });
      } catch (we) { out.deliveries.push({ channel: 'WhatsApp', to: c.number, who: c.label || 'Contact on the deal', status: 'failed', reason: we.message }); }
    });
    var msgText = JL_REVOKE_TEMPLATE_TEXT.replace(/\{\{Parent\}\}/g, hs.parentName || 'Parent').replace(/\{\{Learner\}\}/g, learner).replace(/\{\{Teacher\}\}/g, d.returnTeacher)
      .replace(/\{\{Course\}\}/g, d.course || hs.course || '').replace(/\{\{Weekday\}\}/g, days || 'unchanged').replace(/\{\{Time\}\}/g, times || 'unchanged').replace(/\{\{Link\}\}/g, hs.zoomLink || '');
    var seenE = {};
    (contacts.emails || []).forEach(function(e) {
      var k = String(e || '').toLowerCase(); if (!k || seenE[k]) return; seenE[k] = true;
      if (wantE && wantE.indexOf(k) === -1) { out.deliveries.push({ channel: 'Email', to: e, who: 'Parent / contact on the deal', status: 'not-sent', reason: 'Skipped: you unticked this contact' }); return; }
      try {
        sendTrackedEmail({ to: e, subject: 'JetLearn - ' + learner + ' - Class Update', jlid: d.jlid,
          htmlBody: getMigrationParentFallbackEmailHTML({ messageText: msgText, learnerName: learner }) });
        out.deliveries.push({ channel: 'Email', to: e, who: 'Parent / contact on the deal', status: 'sent', reason: '' });
      } catch (ee) { out.deliveries.push({ channel: 'Email', to: e, who: 'Parent / contact on the deal', status: 'failed', reason: ee.message }); }
    });
    var sent = out.deliveries.filter(function(x) { return x.status === 'sent'; }).length, failed = out.deliveries.filter(function(x) { return x.status === 'failed'; });
    step('parent', 'Parent told', failed.length ? 'failed' : (sent ? 'done' : 'failed'),
      sent + ' message(s) sent' + (failed.length ? ', ' + failed.length + ' FAILED: ' + failed.map(function(x) { return x.channel + ' ' + x.to + ' (' + x.reason + ')'; }).join('; ') : '') + (sent ? '' : ' — nobody was told, tell the parent yourself.'));
    if (failed.length || !sent) allOk = false;
    try { _logDeliveries({ jlid: d.jlid, learner: learner }, Utilities.getUuid(), out.deliveries, 'Migration revoke'); } catch (le) {}

    // 5. both teachers hear about it, in the same layout as the parent email, with their TP and CLS copied
    var tRet = _lfTeacher(d.returnTeacher), tRem = _lfTeacher(d.removeTeacher);
    var clsMgr = ''; try { clsMgr = d.clsManager ? (findClsEmailByManagerName(d.clsManager) || '') : ''; } catch (ce) {}
    var cc = []; [clsMgr, tRet.clsEmail, tRem.clsEmail, tRet.tpEmail, tRem.tpEmail].forEach(function(e) { e = String(e || '').trim(); if (e && cc.indexOf(e.toLowerCase()) === -1 && [tRet.email, tRem.email].map(function(x) { return String(x || '').toLowerCase(); }).indexOf(e.toLowerCase()) === -1) cc.push(e.toLowerCase()); });
    var tdata = { learner: learner, jlid: d.jlid, course: d.course || hs.course || '', returnTeacher: d.returnTeacher, removeTeacher: d.removeTeacher, startDate: d.startDate, clsManager: d.clsManager || '', booked: booked,
      classSessions: d.sessions };
    try { tdata.classSessions = _enrichSessionsWithCET(d.sessions, d.iana); } catch (ee) {}
    var mails = [
      { key: 'teacher_back', label: d.returnTeacher + ' told', to: tRet.email, subject: 'Realignment: ' + learner + ' (' + d.jlid + ') continues with you', mode: 'back', toName: d.returnTeacher },
      { key: 'teacher_gone', label: d.removeTeacher + ' told', to: tRem.email, subject: 'Migration cancelled: ' + learner + ' (' + d.jlid + ')', mode: 'gone', toName: d.removeTeacher }
    ];
    mails.forEach(function(m) {
      if (!m.to) { step(m.key, m.label, 'failed', 'No email in the teacher sheet. Tell them yourself.'); allOk = false; return; }
      try {
        sendTrackedEmail({ to: m.to, cc: cc.join(','), subject: m.subject, jlid: d.jlid, htmlBody: getRevokeTeacherEmailHTML(Object.assign({}, tdata, { mode: m.mode, toName: m.toName })) });
        step(m.key, m.label, 'done', 'Email sent to ' + m.to + (cc.length ? ', copied to ' + cc.join(', ') : '') + '.');
      } catch (te) { step(m.key, m.label, 'failed', te.message); allOk = false; }
    });

    out.success = allOk;
    out.message = allOk ? 'Migration revoked: ' + learner + ' is back with ' + d.returnTeacher + '.' : 'Revoke finished with problems. Read the steps below and fix what failed.';
    try { logAction('Migration Revoked', d.jlid, learner, d.returnTeacher, d.removeTeacher, d.course, allOk ? 'Success' : 'Partial Success', out.steps.map(function(s) { return s.label + ': ' + s.status; }).join(' | '), JL_REVOKE_REASON, d.performedBy); } catch (le2) {}
    return out;
  } catch (e) {
    Logger.log('[runMigrationRevoke] ' + e.message);
    out.message = 'Revoke stopped: ' + e.message;
    return out;
  }
}

function escapeHtmlServer_(s) { return String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;'); }

// teacher emails of a revoke use the same HTML layout as the migration emails (RevokeTeacherTemplate.html is the old-teacher template with revoke wording)
function getRevokeTeacherEmailHTML(data) {
  var template = HtmlService.createTemplateFromFile('RevokeTeacherTemplate');
  template.data = data;
  template.comments = '';
  return template.evaluate().getContent();
}
