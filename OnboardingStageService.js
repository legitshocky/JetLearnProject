// After the welcome message: check the teacher's slot, then (on the user's OK) move the deal to 8.1 Schedule Finalisation.
var OTS_STAGE = '1811602';
var OTS_FROM = ['closedwon', '969395013', '1811602'];          // 7, 7.1, 8.1
var OTS_SAYANI = '76621881';
var OTS_COVER = { email: 'anusha.tammina@jet-learn.com', name: 'Anusha Tammina', fallbackId: '724432796', until: '2027-01-31' };   // Sayani's wedding leave
var OTS_PROPS = ['dealname', 'dealstage', 'onboarding_owner', 'full_payment_received__y_n_', 'onboarding_pending_reason_codes', 'current_teacher', 'trial_teacher_manager',
  'amount', 'timelines_chat_link', 'current_course', 'time_zone', 'payment_type', 'subscription_tenure', 'payment_term', 'sibling_deal', 'learner_practice_document_link'];
var OTS_REQUIRED = { timelines_chat_link: 'WATI Chat Link', current_course: 'Current Course', time_zone: 'Time Zone', payment_type: 'Payment Type',
  subscription_tenure: 'Subscription Tenure', payment_term: 'Payment Term', sibling_deal: 'Sibling Deal' };

// Sayani's cover, for anything sent to a TP manager. Returns null when no cover applies.
function _tpCover(managerName, ownerId) {
  if (!/sayani/i.test(String(managerName || '')) && String(ownerId || '') !== OTS_SAYANI) return null;
  if (Utilities.formatDate(new Date(), 'Europe/Paris', 'yyyy-MM-dd') > OTS_COVER.until) return null;
  return { name: OTS_COVER.name, email: OTS_COVER.email, ownerId: getHubSpotOwnerIdByEmail(OTS_COVER.email) || OTS_COVER.fallbackId };
}

function _otsFetch(path, method, body) {
  var opt = { method: method || 'get', muteHttpExceptions: true, headers: { Authorization: 'Bearer ' + PropertiesService.getScriptProperties().getProperty('HUBSPOT_API_KEY'), 'Content-Type': 'application/json' } };
  if (body) opt.payload = JSON.stringify(body);
  var r = monitoredFetch('https://api.hubapi.com' + path, opt);
  var code = r.getResponseCode();
  if (code < 200 || code > 299) throw new Error('HubSpot refused (HTTP ' + code + '): ' + r.getContentText().slice(0, 200));
  return JSON.parse(r.getContentText() || '{}');
}

function _otsOptions(prop) {
  return (_otsFetch('/crm/v3/properties/deals/' + prop).options || []).filter(function(o) { return !o.hidden; }).map(function(o) { return { value: o.value, label: String(o.label).trim() }; });
}

// The stored value of a dropdown option, found by its label or value.
function _otsPick(options, text) {
  var want = String(text || '').trim().toLowerCase().replace(/\s+/g, ' ');
  if (!want) return null;
  return options.filter(function(o) { return o.label.toLowerCase().replace(/\s+/g, ' ') === want || String(o.value).toLowerCase() === want; })[0] || null;
}

// Is the teacher's slot open at each requested CET time? yes / closed (ask to open it) / taken (another learner: ask for a different teacher) / unknown
function _otsAvailability(teacher, sessions, startDate, jlid) {
  var chk = checkBookingConflicts(teacher, sessions, startDate, 'Europe/Paris');
  if (!chk.success || chk.unverifiable) return { state: 'unknown', why: chk.message || 'The teacher\'s calendar could not be read.' };
  var others = chk.conflicts.filter(function(c) { return !jlid || String(c.eventTitle).indexOf(jlid) === -1; });
  var learners = others.filter(function(c) { return /\bJL\d{4,}/i.test(c.eventTitle); });
  if (learners.length) return { state: 'taken', why: 'Another learner is there: ' + learners.map(function(c) { return c.day + ' ' + c.time + ' ' + c.eventTitle; }).join('; ') };
  if (others.length) return { state: 'closed', why: 'Busy: ' + others.map(function(c) { return c.day + ' ' + c.time + ' ' + c.eventTitle; }).join('; ') };

  var cal = _lookupTeacherCalendarInfo(teacher).calendarId, base = new Date(startDate + 'T00:00:00Z'), missing = [];
  sessions.forEach(function(s) {
    var t = _parse12hTime(s.time), day = _DAY_INDEX[s.day];
    if (!t || day === undefined) { missing.push(s.day + ' ' + s.time); return; }
    var d = new Date(base.getTime() + ((day - base.getUTCDay() + 7) % 7) * 86400000);
    var start = d.getTime() + (t.h * 60 + t.m) * 60000 - Math.round(_tzOffsetHours(d.toISOString().slice(0, 10), 'Europe/Paris') * 60) * 60000;
    var list = Calendar.Events.list(cal, { timeMin: new Date(start).toISOString(), timeMax: new Date(start + 3600000).toISOString(), singleEvents: true, maxResults: 20 });
    var open = (list.items || []).some(function(ev) { return ev.status !== 'cancelled' && (/availability\s*hour/i.test(ev.summary || '') || (jlid && String(ev.summary || '').indexOf(jlid) > -1)); });
    if (!open) missing.push(s.day + ' ' + s.time);
  });
  return missing.length ? { state: 'closed', why: 'No open slot on the calendar at ' + missing.join(', ') + ' CET.' } : { state: 'yes', why: '' };
}

// The amount received equals the deal amount = full payment; any other amount = an instalment.
function _otsFullPaid(form, p) {
  var got = parseFloat(form.amountReceived), total = parseFloat(p.amount);
  if (!isNaN(got) && !isNaN(total) && total > 0) return got === total && !form.isTokenPayment ? 'Yes' : 'No';
  return p.full_payment_received__y_n_ || (form.isTokenPayment === false ? 'Yes' : 'No');
}

// Works out what it can. Whatever it cannot work out stays empty and is asked on screen (answers).
function _otsPlan(form, who, answers) {
  answers = answers || {};
  if (!form || !form.dealId) throw new Error('No HubSpot deal for this learner, so there is nothing to move.');
  var p = _otsFetch('/crm/v3/objects/deals/' + encodeURIComponent(form.dealId) + '?properties=' + OTS_PROPS.join(',')).properties || {};
  var today = Utilities.formatDate(new Date(), 'Europe/Paris', 'yyyy-MM-dd');

  var teachers = _otsOptions('current_teacher'), owners = _otsOptions('onboarding_owner');
  var email = '';
  try { email = Session.getActiveUser().getEmail() || ''; } catch (e) {}
  email = email || String(who || '');
  var owner = _otsPick(owners, answers.owner || email), teacher = _otsPick(teachers, answers.teacher || form.teacherName);
  var teacherName = teacher ? teacher.label : String(form.teacherName || '');

  var sessions = [], why = '';
  var tz = form.selectedTimezone || form.manualTimezone || form.timezone || p.time_zone || '';
  var rows = (form.classSessions || []).filter(function(s) { return s.day && s.time; });
  if (!rows.length) why = 'No class day and time was filled in.';
  else if (!tz || !_tzToIana(tz)) why = 'The time zone is not recognised, so the time could not be converted to CET.';
  else sessions = _enrichSessionsWithCET(rows, tz).map(function(s) { return { day: s.dayCET, time: s.timeCET }; });
  var requested = String(answers.requested || '').trim() || (sessions.length ? sessions.map(function(s) { return s.day.slice(0, 3) + ' ' + s.time; }).join(', ') + ' CET' : '');

  var av = { state: 'unknown', why: why };
  if (answers.available) av = { state: answers.available, why: 'Answered by hand.' };
  else if (sessions.length && teacherName) {
    var startDate = String(form.startDate || '') > today ? String(form.startDate) : today;
    try { av = _otsAvailability(teacherName, sessions, startDate, String(form.jlid || '').trim()); }
    catch (e) { av = { state: 'unknown', why: 'The calendar could not be read: ' + e.message }; }
  }

  var manager = String(answers.manager || p.trial_teacher_manager || ''), managerName = '', taskOwner = manager;
  if (manager === OTS_SAYANI && today <= OTS_COVER.until) {
    taskOwner = getHubSpotOwnerIdByEmail(OTS_COVER.email) || OTS_COVER.fallbackId;
    managerName = OTS_COVER.name + ' (covering Sayani)';
  } else if (manager) {
    try { var o = _otsFetch('/crm/v3/owners/' + manager); managerName = ((o.firstName || '') + ' ' + (o.lastName || '')).trim() || o.email; } catch (e) { managerName = 'owner ' + manager; }
  }

  var fields = {};
  Object.keys(OTS_REQUIRED).forEach(function(k) { if (!p[k] && answers.fields && String(answers.fields[k] || '').trim()) fields[k] = String(answers.fields[k]).trim(); });
  return {
    props: p, sessions: sessions, startDate: String(form.startDate || '') > today ? String(form.startDate) : today, requested: requested, availability: av, taskOwner: taskOwner, taskOwnerName: managerName,
    owner: owner, ownerEmail: email, teacher: teacher, teacherName: teacherName, teachers: teachers, owners: owners, fields: fields,
    fullPayment: _otsFullPaid(form, p),
    missing: Object.keys(OTS_REQUIRED).filter(function(k) { return !p[k] && !fields[k]; })
  };
}

// Other teachers free at the requested time: ready for the course, best audit first. Stops at 3, or after 60 seconds.
function findAlternateTeachers(form, who) {
  try {
    var started = new Date().getTime();
    var x = _otsPlan(form, who, { available: 'closed' });
    if (!x.sessions.length) return { success: false, message: 'A search needs the class day, time and time zone on the card.' };
    var course = String(form.course || '').trim() || (function() { var c = _otsPick(_otsOptions('current_course'), x.props.current_course); return c ? c.label : ''; })();
    if (!course) return { success: false, message: 'No course on the card or the deal, so teachers cannot be matched.' };
    var ready = _triReadyTeachers(course, x.teacherName), audit = {};
    try { audit = _buildAuditScoreMap(); } catch (e) {}
    var score = function(r) { var a = audit[r.norm]; return a && a.avgScore != null ? a.avgScore : 0; };
    ready.sort(function(a, b) { return (score(b) - score(a)) || (b.progNum - a.progNum); });
    var found = [], checked = 0;
    for (var i = 0; i < ready.length && found.length < 3 && new Date().getTime() - started < 60000; i++) {
      var option = _otsPick(x.teachers, ready[i].teacher);
      if (!option) continue;                       // cannot be set on the deal
      checked++;
      try {
        if (_otsAvailability(option.label, x.sessions, x.startDate, String(form.jlid || '').trim()).state === 'yes')
          found.push({ value: option.value, name: option.label, progress: ready[i].progress, audit: score(ready[i]) });
      } catch (e2) { Logger.log('[OTS alt] ' + option.label + ': ' + e2.message); }
    }
    return { success: true, course: course, teachers: found, checked: checked, ready: ready.length };
  } catch (e) {
    Logger.log('[OTS alt] ' + e.message);
    return { success: false, message: e.message };
  }
}

// What would happen, and the questions still open. Changes nothing.
function checkOnboardingStage(form, who) {
  try {
    var x = _otsPlan(form, who);
    return { success: true, requested: x.requested, state: x.availability.state, why: x.availability.why, teacher: x.teacherName,
      ownerEmail: x.ownerEmail, fullPayment: x.fullPayment, taskOwner: x.taskOwnerName,
      blocked: OTS_FROM.indexOf(x.props.dealstage) === -1 ? 'The deal is not in 7, 7.1 or 8.1, so it cannot be moved from here.' : '',
      teacherOptions: x.teacher ? null : x.teachers, ownerOptions: x.owner ? null : x.owners,
      managerOptions: x.taskOwner ? null : _otsOptions('trial_teacher_manager'),
      missing: x.missing.map(function(k) {
        var options = [];
        try { options = _otsOptions(k); } catch (e) {}
        return { name: k, label: OTS_REQUIRED[k], options: options };
      }) };
  } catch (e) {
    Logger.log('[OTS check] ' + e.message);
    return { success: false, message: e.message };
  }
}

// One note per onboarding: the slot lines go into the onboarding note from the last 14 days. A new note only when there is none.
function _otsWriteNote(dealId, lines) {
  try {
    var found = _otsFetch('/crm/v3/objects/notes/search', 'post', {
      filterGroups: [{ filters: [{ propertyName: 'associations.deal', operator: 'EQ', value: String(dealId) },
        { propertyName: 'hs_createdate', operator: 'GTE', value: String(new Date().getTime() - 14 * 86400000) }] }],
      properties: ['hs_note_body'], sorts: [{ propertyName: 'hs_createdate', direction: 'DESCENDING' }], limit: 20 }).results || [];
    var note = found.filter(function(n) { return /Classes (Offered|day)/i.test(String(n.properties.hs_note_body || '')); })[0];
    if (note) {
      // an earlier run's slot lines are replaced, not repeated
      var teacher = (lines.match(/Teacher : ([^<]+)<br>Teacher Available : Yes/) || [])[1];
      var body = String(note.properties.hs_note_body).split(/(?:<br\s*\/?>|\n)*\s*Requested Day and Time/i)[0];
      if (teacher) body = body.replace(/(Current Teacher : )[^<\n]*/i, function(m, label) { return m.indexOf(teacher) > -1 ? m : label + teacher; });
      _otsFetch('/crm/v3/objects/notes/' + note.id, 'patch', { properties: { hs_note_body: body.replace(/\r?\n/g, '<br>') + '<br>' + lines } });
      return true;
    }
  } catch (e) { Logger.log('[OTS note] ' + e.message); }
  return addNoteToHubSpotDeal(dealId, lines);
}

// Writes: deal fields and stage, note, and the task when the slot is not available.
function applyOnboardingStage(form, answers, who) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    answers = answers || {};
    var x = _otsPlan(form, who, answers), state = x.availability.state;
    var open = [];
    if (OTS_FROM.indexOf(x.props.dealstage) === -1) return { success: false, message: 'The deal is not in 7, 7.1 or 8.1.' };
    if (!x.teacher) open.push('teacher');
    if (!x.owner) open.push('onboarding owner');
    if (!x.requested) open.push('requested day and time');
    if (state === 'unknown') open.push('is the teacher available');
    if (state !== 'yes' && !x.taskOwner) open.push('who gets the task');
    x.missing.forEach(function(k) { open.push(OTS_REQUIRED[k]); });
    if (open.length) return { success: false, message: 'Please answer: ' + open.join(', ') + '.' };

    var ok = state === 'yes';
    var update = { dealstage: OTS_STAGE, onboarding_owner: x.owner.value, current_teacher: x.teacher.value,
      full_payment_received__y_n_: answers.fullPayment === 'Yes' ? 'Yes' : 'No',
      onboarding_pending_reason_codes: ok ? 'Class booking WIP' : 'Task on TP' };
    Object.keys(x.fields).forEach(function(k) { update[k] = x.fields[k]; });
    _otsFetch('/crm/v3/objects/deals/' + encodeURIComponent(form.dealId), 'patch', { properties: update });

    var note = 'Requested Day and Time : ' + x.requested + '<br>Teacher : ' + x.teacher.label + '<br>Teacher Available : ' + (ok ? 'Yes' : 'No') + (ok ? '' : '<br>' + x.availability.why)
      + (answers.parentAlt ? '<br>Alternate teacher OK : ' + (answers.parentAlt === 'yes' ? 'Yes' : 'No') : '')
      + (answers.alternateFor && answers.alternateFor !== x.teacher.label ? '<br>Requested teacher ' + answers.alternateFor + ' was not available.' : '');
    if (ok && answers.alternateFor && x.props.learner_practice_document_link) {
      try { _updateExistingPracticeDocTeacher(x.props.learner_practice_document_link, x.teacher.label); } catch (pe) { Logger.log('[OTS doc] ' + pe.message); }
    }
    var warn = _otsWriteNote(form.dealId, note) ? '' : ' The note could not be added.';
    var taskKey = 'OTS_TASK_' + form.dealId, taskText = '';
    var props = PropertiesService.getScriptProperties();
    if (!ok && props.getProperty(taskKey) !== x.requested + '|' + x.teacher.label) {
      var ask = answers.parentAlt === 'yes' ? 'An alternate teacher is fine and none was found free. Please open a slot or provide a teacher.'
        : answers.parentAlt === 'no' ? 'This teacher is needed. Please get the slot opened.'
        : state === 'taken' ? 'Another learner is already in this slot. Please suggest a different teacher.' : 'Please ask the teacher to open this slot.';
      _otsFetch('/crm/v3/objects/tasks', 'post', {
        properties: { hs_task_subject: 'Onboarding Teacher Slot', hs_task_status: 'NOT_STARTED', hs_task_priority: 'HIGH', hs_task_type: 'TODO', hs_timestamp: new Date().getTime(),
          hubspot_owner_id: String(x.taskOwner), hs_task_body: (form.jlid || '') + ' ' + (form.learnerName || '') + '<br>' + note + '<br>' + ask },
        associations: [{ to: { id: String(form.dealId) }, types: [{ associationCategory: 'HUBSPOT_DEFINED', associationTypeId: 216 }] }]
      });
      props.setProperty(taskKey, x.requested + '|' + x.teacher.label);
      taskText = ' Task given to ' + x.taskOwnerName + ', due today.';
    }
    return { success: true, message: 'Deal moved to 8.1 Schedule Finalisation.' + taskText + warn };
  } catch (e) {
    Logger.log('[OTS apply] ' + e.message);
    return { success: false, message: e.message };
  } finally {
    try { lock.releaseLock(); } catch (e2) {}
  }
}
