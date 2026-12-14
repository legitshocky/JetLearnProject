// Onboarding with no agreed time: find the teacher's really free weekly slots and share up to three with the parent.
var SHARE_TEMPLATE = 'onboarding_schedule_finalization_message';
var SHARE_PAST_DAYS = 21, SHARE_AHEAD_DAYS = 28;       // learners on a break, or starting in a few weeks, still own their slot
var SHARE_ASK = 'Share your preference if the above slots do not work';

function _shareEvents(calendarId, fromMs, toMs, q) {
  var out = [], token = null;
  do {
    // only the fields used here: whole events for 7 weeks run Apps Script out of memory
    var opt = { timeMin: new Date(fromMs).toISOString(), timeMax: new Date(toMs).toISOString(), singleEvents: true, maxResults: 500,
      fields: 'nextPageToken,items(status,summary,transparency,start/dateTime,end/dateTime,attendees/email)' };
    if (q) opt.q = q;
    if (token) opt.pageToken = token;
    var res = Calendar.Events.list(calendarId, opt);
    out = out.concat(res.items || []);
    token = res.nextPageToken;
  } while (token);
  return out.filter(function(e) { return e.status !== 'cancelled' && e.start && e.start.dateTime && e.end && e.end.dateTime; });
}

// The weekly hours (CET) an event covers, e.g. ["Monday 14", ...]
function _shareHours(ev) {
  var keys = [], end = new Date(ev.end.dateTime).getTime();
  for (var t = new Date(ev.start.dateTime).getTime(); t < end; t += 3600000)
    keys.push(Utilities.formatDate(new Date(t), 'Europe/Paris', 'EEEE H'));
  return keys;
}

// The parent's zone: what is on the card, else what is on the deal. Never guessed.
function _shareZone(form) {
  var code = String((form && (form.selectedTimezone || form.manualTimezone || form.timezone)) || '').trim();
  if (!code && form && form.dealId) code = String((_otsFetch('/crm/v3/objects/deals/' + encodeURIComponent(form.dealId) + '?properties=time_zone').properties || {}).time_zone || '').trim();
  var iana = code ? _tzToIana(code) : null;
  if (!iana) return null;
  return { iana: iana, label: /^[A-Z]{2,5}$/i.test(code) ? code.toUpperCase() : iana.split('/').pop().replace(/_/g, ' ') + ' time' };
}

// The next time this weekly CET hour comes round, written as the parent will see it (their day and time, summer time included)
function _shareLocal(day, hour, zone, now) {
  for (var t = now - (now % 3600000) + 3600000; t < now + 8 * 86400000; t += 3600000) {
    if (Utilities.formatDate(new Date(t), 'Europe/Paris', 'EEEE H') !== day + ' ' + hour) continue;
    var p = Utilities.formatDate(new Date(t), zone.iana, 'EEEE H m').split(' '), h = parseInt(p[1], 10), m = parseInt(p[2], 10);
    return p[0] + ' ' + (h % 12 || 12) + (m ? ':' + ('0' + m).slice(-2) : '') + ' ' + (h >= 12 ? 'PM' : 'AM') + ' ' + zone.label;
  }
  return '';
}

function getShareSlots(teacherName, form) {
  try {
    var zone = _shareZone(form);
    if (!zone) return { success: false, message: 'The parent\'s time zone is missing or not recognised. Choose it on the card, then try again.' };
    var info = _lookupTeacherCalendarInfo(teacherName);
    if (!info.calendarId) return { success: false, message: 'No calendar found for ' + teacherName + '.' };
    var now = new Date().getTime(), from = now - SHARE_PAST_DAYS * 86400000, to = now + SHARE_AHEAD_DAYS * 86400000;
    var mine = _shareEvents(info.calendarId, from, to);
    var ids = [String(info.calendarId).toLowerCase(), String(info.email || '').toLowerCase()];
    var parts = String(teacherName).toLowerCase().split(/\s+/).filter(function(p) { return p.length >= 3; });
    // the class calendar holds every teacher's lessons, so ask only for this teacher's (by email, then by name)
    var found = [];
    [info.email || info.calendarId, teacherName].forEach(function(q) {
      found = found.concat(_shareEvents(CONFIG.CLASS_SCHEDULE_CALENDAR_ID, from, to, q));
    });
    var theirs = found.filter(function(e) {
      var guests = (e.attendees || []).map(function(a) { return String(a.email || '').toLowerCase(); });
      var title = String(e.summary || '').toLowerCase();
      return ids.some(function(i) { return i && guests.indexOf(i) > -1; }) || (parts.length && parts.every(function(p) { return title.indexOf(p) > -1; }));
    });
    var isOpenMarker = function(e) { return /availability\s*hour/i.test(e.summary || ''); };
    var taken = {};
    mine.concat(theirs).forEach(function(e) {
      if (isOpenMarker(e)) return;
      var learner = /\bJL\d{4,}/i.test(e.summary || '');
      // a learner class any week in the window owns the hour; other busy entries only if they are still ahead
      if (!learner && (e.transparency === 'transparent' || new Date(e.end.dateTime).getTime() < now)) return;
      _shareHours(e).forEach(function(k) { taken[k] = true; });
    });
    var open = {};
    mine.filter(function(e) { var s = new Date(e.start.dateTime).getTime(); return isOpenMarker(e) && s >= now && s < now + 14 * 86400000; })
      .forEach(function(e) { _shareHours(e).forEach(function(k) { if (!taken[k]) open[k] = true; }); });
    var order = ['Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday', 'Sunday'];
    var slots = Object.keys(open).map(function(k) { var p = k.split(' '); return { day: p[0], h: parseInt(p[1], 10) }; })
      .sort(function(a, b) { return (order.indexOf(a.day) - order.indexOf(b.day)) || (a.h - b.h); })
      .map(function(s) {
        var cet = s.day + ' ' + (s.h % 12 || 12) + ' ' + (s.h >= 12 ? 'PM' : 'AM') + ' CET';
        return { parent: _shareLocal(s.day, s.h, zone, now), cet: cet };
      }).filter(function(s) { return s.parent; });
    return { success: true, teacher: teacherName, slots: slots, zone: zone.label };
  } catch (e) {
    Logger.log('[SHARE slots] ' + e.message);
    return { success: false, message: 'The calendar could not be read: ' + e.message };
  }
}

// Sends the chosen slots. Empty places read "N/A"; the first empty one can ask for the parent's preference instead.
function sendShareSlots(form, slots, askPreference, holdBy) {
  try {
    var picked = (slots || []).filter(function(x) { return x && x.parent; }).slice(0, 3);
    slots = picked.map(function(x) { return x.parent; });   // the parent only ever sees their own time
    if (!slots.length) return { success: false, message: 'Pick at least one slot.' };
    if (!form || !form.dealId || !form.teacherName) return { success: false, message: 'Deal and teacher are needed.' };
    var p = _otsFetch('/crm/v3/objects/deals/' + encodeURIComponent(form.dealId) + '?properties=dealname,phone_number_deal_').properties || {};
    var phone = _obcCleanPhone(p.phone_number_deal_);
    if (!phone) return { success: false, message: 'There is no phone number on the deal.' };
    var key = String(form.teacherName).trim().toLowerCase();
    var t = (getTeacherData() || []).filter(function(x) { return String(x.name || '').trim().toLowerCase() === key; })[0];
    var teacher = (t && t.prefix ? String(t.prefix).trim().replace(/\.?$/, '.') + ' ' : '') + form.teacherName;
    var values = slots.slice();
    while (values.length < 3) { values.push(askPreference && values.length === slots.length ? SHARE_ASK : 'N/A'); }
    var held = '';
    if (holdBy) {
      var parsed = picked.map(function(x) {
        var m = String(x.cet).match(/^(\w+) (\d{1,2}) (AM|PM)/);
        return { day: m[1], time: ('0' + ((+m[2] % 12) + (m[3] === 'PM' ? 12 : 0))).slice(-2) + ':00' };
      });
      var h = holdSlots(form.jlid, form.learnerName || p.dealname, form.teacherName, parsed, form.course, holdBy);
      if (!h.success) return { success: false, message: 'Nothing was sent, the slots could not be held. ' + h.message };
      held = ' Held for 48 hours.';
    }
    var res = sendWatiMessage(phone, SHARE_TEMPLATE, [
      { name: 'learner', value: form.learnerName || p.dealname || '' }, { name: 'current_teacher', value: '*' + teacher + '*' },
      { name: 'Slot1', value: values[0] }, { name: 'Slot2', value: values[1] }, { name: 'Slot3', value: values[2] }
    ]);
    if (!res || !res.success) return { success: false, message: 'WhatsApp did not send: ' + ((res && (res.error || res.message)) || 'unknown error') };
    var noted = _otsWriteNote(form.dealId, 'Requested Day and Time : TBD<br>Teacher : ' + form.teacherName + '<br>Slots shared with parent : ' + picked.map(function(x) { return x.parent + (x.parent === x.cet ? '' : ' (' + x.cet + ')'); }).join(', '));
    return { success: true, message: 'Slots sent to the parent.' + held + (noted ? '' : ' The note could not be added.') };
  } catch (e) {
    Logger.log('[SHARE send] ' + e.message);
    return { success: false, message: e.message };
  }
}
