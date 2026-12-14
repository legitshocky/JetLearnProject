// After the welcome message: check the teacher's slot, then (on the user's OK) move the deal to 8.1 Schedule Finalisation.
var OTS_STAGE = '1811602';
var OTS_FROM = ['closedwon', '969395013', '1811602'];          // 7, 7.1, 8.1
var OTS_SAYANI = '76621881';
var OTS_COVER = { email: 'anusha.tammina@jet-learn.com', name: 'Anusha Tammina', fallbackId: '724432796', until: '2027-01-31' };   // Sayani's wedding leave
var OTS_PROPS = ['dealname', 'dealstage', 'onboarding_owner', 'full_payment_received__y_n_', 'onboarding_pending_reason_codes', 'current_teacher', 'trial_teacher_manager',
  'timelines_chat_link', 'current_course', 'time_zone', 'payment_type', 'subscription_tenure', 'payment_term', 'sibling_deal'];
var OTS_REQUIRED = { timelines_chat_link: 'WATI Chat Link', current_course: 'Current Course', time_zone: 'Time Zone', payment_type: 'Payment Type',
  subscription_tenure: 'Subscription Tenure', payment_term: 'Payment Term', sibling_deal: 'Sibling Deal' };

function _otsFetch(path, method, body) {
  var opt = { method: method || 'get', muteHttpExceptions: true, headers: { Authorization: 'Bearer ' + PropertiesService.getScriptProperties().getProperty('HUBSPOT_API_KEY'), 'Content-Type': 'application/json' } };
  if (body) opt.payload = JSON.stringify(body);
  var r = monitoredFetch('https://api.hubapi.com' + path, opt);
  var code = r.getResponseCode();
  if (code < 200 || code > 299) throw new Error('HubSpot refused (HTTP ' + code + '): ' + r.getContentText().slice(0, 200));
  return JSON.parse(r.getContentText() || '{}');
}

// The stored value of a dropdown option, found by its label or value.
function _otsOption(prop, text) {
  var want = String(text || '').trim().toLowerCase().replace(/\s+/g, ' ');
  if (!want) return '';
  var hit = (_otsFetch('/crm/v3/properties/deals/' + prop).options || []).filter(function(o) {
    return String(o.label).trim().toLowerCase().replace(/\s+/g, ' ') === want || String(o.value).trim().toLowerCase() === want;
  })[0];
  return hit ? hit.value : '';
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

function _otsPlan(form, who) {
  if (!form || !form.dealId) throw new Error('No HubSpot deal on this form, so there is nothing to move.');
  if (!form.teacherName) throw new Error('No teacher on the form.');
  var tz = form.selectedTimezone || form.manualTimezone || form.timezone || '';
  if (!tz || !_tzToIana(tz)) throw new Error('The time zone on the form is not recognised, so the time cannot be converted to CET.');
  var sessions = _enrichSessionsWithCET((form.classSessions || []).filter(function(s) { return s.day && s.time; }), tz)
    .map(function(s) { return { day: s.dayCET, time: s.timeCET }; });
  if (!sessions.length) throw new Error('No class day and time on the form.');
  var today = Utilities.formatDate(new Date(), 'Europe/Paris', 'yyyy-MM-dd');
  var startDate = String(form.startDate || '') > today ? String(form.startDate) : today;

  var p = _otsFetch('/crm/v3/objects/deals/' + encodeURIComponent(form.dealId) + '?properties=' + OTS_PROPS.join(',')).properties || {};
  var email = '';
  try { email = Session.getActiveUser().getEmail() || ''; } catch (e) {}
  email = email || String(who || '');
  var manager = String(p.trial_teacher_manager || ''), managerName = '', taskOwner = manager;
  if (manager === OTS_SAYANI && today <= OTS_COVER.until) {
    taskOwner = getHubSpotOwnerIdByEmail(OTS_COVER.email) || OTS_COVER.fallbackId;
    managerName = OTS_COVER.name + ' (covering Sayani)';
  } else if (manager) {
    try { var o = _otsFetch('/crm/v3/owners/' + manager); managerName = ((o.firstName || '') + ' ' + (o.lastName || '')).trim() || o.email; } catch (e) { managerName = 'owner ' + manager; }
  }
  var av = _otsAvailability(form.teacherName, sessions, startDate, String(form.jlid || '').trim());
  return {
    props: p,
    requested: sessions.map(function(s) { return s.day.slice(0, 3) + ' ' + s.time; }).join(', ') + ' CET',
    availability: av, taskOwner: taskOwner, taskOwnerName: managerName,
    owner: _otsOption('onboarding_owner', email), ownerEmail: email,
    teacher: _otsOption('current_teacher', form.teacherName),
    fullPayment: p.full_payment_received__y_n_ || (form.isTokenPayment === false ? 'Yes' : 'No'),
    missing: Object.keys(OTS_REQUIRED).filter(function(k) { return !p[k]; }).map(function(k) { return OTS_REQUIRED[k]; })
  };
}

// What would happen, for the person to check. Changes nothing.
function checkOnboardingStage(form, who) {
  try {
    var x = _otsPlan(form, who), blocks = [];
    if (OTS_FROM.indexOf(x.props.dealstage) === -1) blocks.push('The deal is not in 7, 7.1 or 8.1, so it will not be moved.');
    if (!x.teacher) blocks.push(form.teacherName + ' is not in the Current Teacher list in HubSpot.');
    if (!x.owner) blocks.push((x.ownerEmail || 'Your login') + ' is not in the Onboarding Owner list in HubSpot.');
    if (x.missing.length) blocks.push('Fill these on the deal first: ' + x.missing.join(', ') + '.');
    if (x.availability.state === 'unknown') blocks.push(x.availability.why);
    if (x.availability.state !== 'yes' && !x.taskOwner) blocks.push('The deal has no Calibration Teacher Manager to give the task to.');
    return { success: true, requested: x.requested, state: x.availability.state, why: x.availability.why, teacher: form.teacherName,
      ownerEmail: x.ownerEmail, fullPayment: x.fullPayment, taskOwner: x.taskOwnerName, blocks: blocks };
  } catch (e) {
    Logger.log('[OTS check] ' + e.message);
    return { success: false, message: e.message };
  }
}

// Checks again, then writes: deal fields and stage, note, and the task when the slot is not available.
function applyOnboardingStage(form, fullPayment, who) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    var x = _otsPlan(form, who), state = x.availability.state;
    if (OTS_FROM.indexOf(x.props.dealstage) === -1 || !x.teacher || !x.owner || x.missing.length || state === 'unknown' || (state !== 'yes' && !x.taskOwner))
      return { success: false, message: 'Something changed since the check. Press Check again.' };
    var ok = state === 'yes';
    _otsFetch('/crm/v3/objects/deals/' + encodeURIComponent(form.dealId), 'patch', { properties: {
      dealstage: OTS_STAGE, onboarding_owner: x.owner, current_teacher: x.teacher,
      full_payment_received__y_n_: fullPayment === 'Yes' ? 'Yes' : 'No',
      onboarding_pending_reason_codes: ok ? 'Class booking WIP' : 'Task on TP'
    } });
    var note = 'Requested Day and Time : ' + x.requested + '<br>Teacher : ' + form.teacherName + '<br>Teacher Available : ' + (ok ? 'Yes' : 'No') + (ok ? '' : '<br>' + x.availability.why);
    var warn = addNoteToHubSpotDeal(form.dealId, note) ? '' : ' The note could not be added.';
    var taskKey = 'OTS_TASK_' + form.dealId, taskText = '';
    var props = PropertiesService.getScriptProperties();
    if (!ok && props.getProperty(taskKey) !== x.requested + '|' + form.teacherName) {
      var ask = state === 'taken' ? 'Another learner is already in this slot. Please suggest a different teacher.' : 'Please ask the teacher to open this slot.';
      _otsFetch('/crm/v3/objects/tasks', 'post', {
        properties: { hs_task_subject: 'Onboarding Teacher Slot', hs_task_status: 'NOT_STARTED', hs_task_priority: 'HIGH', hs_task_type: 'TODO', hs_timestamp: new Date().getTime(),
          hubspot_owner_id: String(x.taskOwner), hs_task_body: (form.jlid || '') + ' ' + (form.learnerName || '') + '<br>' + note + '<br>' + ask },
        associations: [{ to: { id: String(form.dealId) }, types: [{ associationCategory: 'HUBSPOT_DEFINED', associationTypeId: 216 }] }]
      });
      props.setProperty(taskKey, x.requested + '|' + form.teacherName);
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
