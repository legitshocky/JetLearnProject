// ============================================================
// TEACHER LEAVE CHECK — is the teacher a learner is being migrated to on leave for any of the first 4 classes?
//
// Leave is read from the calendars themselves: an event with "leave" in its title ("On Leave") on the teacher's own calendar, or on the
// class-schedule calendar with the teacher as a guest. A full-day leave is an all-day event; a slot leave is a timed event.
//
// What the result means for a migration:
//   * the FIRST class falls on leave  -> change the teacher, or delay the migration/start (the result suggests the first start date that is clear)
//   * a LATER class (2nd, 3rd, 4th...) falls on leave -> that class is cancelled; the parent is told by WhatsApp and email which date, and
//     asked for their make-up preferences (sendLeaveNotice)
// Read-only: this never changes a calendar.
// ============================================================

// WhatsApp: four WATI templates (category Utility). Button labels are fixed text in a template, so the slot itself goes in the message
// body ({{slot1}}..{{slot3}}) and the quick-reply buttons are "Slot 1" / "Slot 2" / "Slot 3" (WhatsApp allows at most 3 buttons).
// We either OFFER SLOTS or offer NO make-up: nothing asks the parent for preferences (that would create an expectation we may not meet).
//   class_cancelled_leave_3slots    buttons: Slot 1 | Slot 2 | Slot 3   variables: parent_name, learner_name, teacher, dates, slot1, slot2, slot3
//   class_cancelled_leave_2slots    buttons: Slot 1 | Slot 2            variables: ..., slot1, slot2
//   class_cancelled_leave_1slot     buttons: Slot 1                     variables: ..., slot1
//   class_cancelled_leave_nomakeup  no buttons                          variables: parent_name, learner_name, teacher, dates
// Slot buttons only when exactly ONE class is cancelled and slots are open (a tap cannot say which of several messages it answers). With
// several cancelled classes, no open slot, or when the person chooses "no make-up", the "nomakeup" message is sent.
var LEAVE_TEMPLATES = { three: 'class_cancelled_leave_3slots', two: 'class_cancelled_leave_2slots', one: 'class_cancelled_leave_1slot', none: 'class_cancelled_leave_nomakeup' };
var _LV_HEAD = ["Hi {{parent_name}},", "", "We are writing to let you know that {{learner_name}}'s class with {{teacher}} on {{dates}} will not take place because of a planned leave. We are sorry for the inconvenience.", ""];
var JL_LEAVE_TEMPLATES_TEXT = {
  three: _LV_HEAD.concat(["Make-up slots (subject to confirmation):", "Slot 1: {{slot1}}", "Slot 2: {{slot2}}", "Slot 3: {{slot3}}", "", "Please tap the slot that suits you.", "", "Team JetLearn"]).join("\n"),
  two: _LV_HEAD.concat(["Make-up slots (subject to confirmation):", "Slot 1: {{slot1}}", "Slot 2: {{slot2}}", "", "Please tap the slot that suits you.", "", "Team JetLearn"]).join("\n"),
  one: _LV_HEAD.concat(["Make-up slot (subject to confirmation):", "Slot 1: {{slot1}}", "", "Please tap Slot 1 if it suits you.", "", "Team JetLearn"]).join("\n"),
  none: _LV_HEAD.concat(["Your other classes continue as scheduled. Thank you for your understanding.", "", "Team JetLearn"]).join("\n")
};
// The email carries the same message in one text (it has no buttons: the parent just replies with the slot)
var JL_LEAVE_TEMPLATE_TEXT = [
  "Hi {{parent_name}},",
  "",
  "We are writing to let you know that {{learner_name}}'s class with {{teacher}} on {{dates}} will not take place because of a planned leave.",
  "",
  "We are sorry for the inconvenience. {{makeup}}",
  "",
  "Thank you for your understanding.",
  "Team JetLearn"
].join("\n");

var _TL_LEAVE_RE = /\bleaves?\b/i;
var _TL_DAYS = { Sunday: 0, Monday: 1, Tuesday: 2, Wednesday: 3, Thursday: 4, Friday: 5, Saturday: 6 };
var _TL_CODE_DOW = { SU: 0, MO: 1, TU: 2, WE: 3, TH: 4, FR: 5, SA: 6 };

function _tlPad(n) { return ('0' + n).slice(-2); }
function _tlIso(d) { return d.getUTCFullYear() + '-' + _tlPad(d.getUTCMonth() + 1) + '-' + _tlPad(d.getUTCDate()); }
function _tlAddDays(iso, n) { var d = new Date(iso + 'T00:00:00Z'); d.setUTCDate(d.getUTCDate() + n); return _tlIso(d); }
function _tlDow(iso) { return new Date(iso + 'T00:00:00Z').getUTCDay(); }
function _tlParseTime(t) {
  var m = String(t || '').match(/(\d{1,2}):(\d{2})\s*(AM|PM)/i);
  if (!m) return null;
  var h = parseInt(m[1], 10) % 12;
  if (/PM/i.test(m[3])) h += 12;
  return { h: h, m: parseInt(m[2], 10) };
}
function _tlInstant(iso, h, m, tz) { return Utilities.parseDate(iso + ' ' + _tlPad(h) + ':' + _tlPad(m), tz, 'yyyy-MM-dd HH:mm').getTime(); }

// Days between repeats of one class row
function _tlStepDays(s) {
  var e = String(s.every || 'weekly').toLowerCase();
  if (e === '2w') return 14;
  if (e === '4w' || e === 'monthly') return 28;
  if (e === 'custom' && s.repeat) {
    var iv = Math.max(1, parseInt(s.repeat.interval, 10) || 1), u = s.repeat.unit || 'week';
    return u === 'day' ? iv : u === 'week' ? iv * 7 : 28 * iv;
  }
  return 7;
}

// The class dates of the first `windowDays` from startISO, numbered in time order across every weekly row.
function _tlOccurrences(sessions, startISO, tz, windowDays) {
  var occ = [];
  (sessions || []).forEach(function(s, idx) {
    var t = _tlParseTime(s.time), dow = _TL_DAYS[s.day];
    if (!t || dow === undefined) return;
    var dows = [dow];
    if (String(s.every || '').toLowerCase() === 'custom' && s.repeat && s.repeat.unit === 'week') {
      (s.repeat.byDays || []).forEach(function(c) { var x = _TL_CODE_DOW[String(c).toUpperCase()]; if (x !== undefined && dows.indexOf(x) === -1) dows.push(x); });
    }
    var step = _tlStepDays(s), monthlyOnce = String(s.every || '').toLowerCase() === 'monthly';
    dows.forEach(function(dw) {
      var first = startISO;
      while (_tlDow(first) !== dw) first = _tlAddDays(first, 1);
      for (var d = first; d <= _tlAddDays(startISO, windowDays); d = _tlAddDays(d, step)) {
        var start = _tlInstant(d, t.h, t.m, tz);
        occ.push({ sessionIndex: idx, dateISO: d, startMs: start, endMs: start + 3600000 });
        if (monthlyOnce) break;
      }
    });
  });
  occ.sort(function(a, b) { return a.startMs - b.startMs; });
  occ.forEach(function(o, i) { o.ordinal = i + 1; });
  return occ;
}

// Calendar events -> { startMs, endMs, title, allDay }. All-day leave covers whole days (read as Europe/Paris days, the schedule's reference).
function _tlNormalise(items) {
  var out = [];
  (items || []).forEach(function(ev) {
    if (ev.status === 'cancelled' || !_TL_LEAVE_RE.test(ev.summary || '')) return;
    if (ev.start && ev.start.date) {
      out.push({ startMs: _tlInstant(ev.start.date, 0, 0, 'Europe/Paris'), endMs: _tlInstant((ev.end && ev.end.date) || _tlAddDays(ev.start.date, 1), 0, 0, 'Europe/Paris'), title: ev.summary, allDay: true, id: ev.id });
    } else if (ev.start && ev.start.dateTime) {
      out.push({ startMs: new Date(ev.start.dateTime).getTime(), endMs: new Date(ev.end.dateTime).getTime(), title: ev.summary, allDay: false, id: ev.id });
    }
  });
  return out;
}

function _tlMerge(leaves) {
  var seen = {}, out = [];
  leaves.slice().sort(function(a, b) { return a.startMs - b.startMs; }).forEach(function(l) {
    var k = l.startMs + '|' + l.endMs;
    if (seen[k]) return;
    seen[k] = true; out.push(l);
  });
  return out;
}

function _tlFetch(calId, fromMs, toMs, guestEmail) {
  var items = [], token = '', guard = 0;
  do {
    var args = { timeMin: new Date(fromMs).toISOString(), timeMax: new Date(toMs).toISOString(), singleEvents: true, maxResults: 250, showDeleted: false, q: 'leave' };
    if (token) args.pageToken = token;
    var r = Calendar.Events.list(calId, args);
    (r.items || []).forEach(function(ev) {
      if (guestEmail) { // class-schedule calendar: only events with this teacher on them
        var g = (ev.attendees || []).map(function(a) { return String(a.email || '').toLowerCase(); });
        if (g.indexOf(guestEmail) === -1) return;
      }
      items.push(ev);
    });
    token = r.nextPageToken || '';
  } while (token && ++guard < 6);
  return _tlNormalise(items);
}

function _tlAnalyse(occ, leaves) {
  occ.forEach(function(o) {
    o.leave = null;
    leaves.forEach(function(l) { if (!o.leave && o.startMs < l.endMs && o.endMs > l.startMs) o.leave = l; });
    o.affected = !!o.leave;
  });
  return occ;
}

function _tlLabel(ms, tz) { return Utilities.formatDate(new Date(ms), tz, 'EEE d MMM yyyy, h:mm a'); }

// teacherName; sessions [{day, time '5:00 PM', every?, repeat?}] in the time zone `iana`; startISO 'YYYY-MM-DD' (the first possible class date)
function checkTeacherLeave(teacherName, classSessions, startISO, iana, opts) {
  opts = opts || {};
  var wantClasses = opts.classes || 4, tz = iana || 'Europe/Paris';
  var out = { success: false, teacher: String(teacherName || '').replace(/^TJL\d+\s*-\s*/i, '').trim(), classes: wantClasses, timezone: tz, leaves: [], occurrences: [], firstAffected: false, laterAffected: [], noticeLabels: [], affectedCount: 0,
    recommendChange: false, recommendReason: '', level: 'ok', message: '' };
  try {
    if (!out.teacher) { out.message = 'Select the new teacher first.'; return out; }
    if (!/^\d{4}-\d{2}-\d{2}$/.test(String(startISO || ''))) { out.message = 'Pick the start date first.'; return out; }
    var info = _lookupTeacherCalendarInfo(out.teacher) || {};
    var calId = info.calendarId || info.email || '';

    // the first N classes, in time order across every weekly day (up to ~20 weeks out so a fortnightly or monthly rhythm still gets its 4 classes)
    var occ = _tlOccurrences(classSessions, startISO, tz, 140).slice(0, wantClasses);
    // leave is read far enough to cover those classes and a delay of up to 4 weeks
    var fromMs = _tlInstant(startISO, 0, 0, tz);
    var lastEnd = occ.length ? occ[occ.length - 1].endMs : fromMs + 28 * 86400000;
    var toMs = Math.max(lastEnd, _tlInstant(_tlAddDays(startISO, 28), 0, 0, tz)) + 28 * 86400000 + 86400000;

    var leaves = [], errors = [];
    if (calId) { try { leaves = leaves.concat(_tlFetch(calId, fromMs, toMs, '')); } catch (e1) { errors.push('the teacher\u2019s own calendar (' + e1.message + ')'); } }
    else errors.push('the teacher\u2019s own calendar (no calendar on file)');
    if (info.email && typeof CONFIG !== 'undefined' && CONFIG.CLASS_SCHEDULE_CALENDAR_ID) {
      try { leaves = leaves.concat(_tlFetch(CONFIG.CLASS_SCHEDULE_CALENDAR_ID, fromMs, toMs, String(info.email).toLowerCase())); } catch (e2) { errors.push('the class schedule calendar (' + e2.message + ')'); }
    }
    leaves = _tlMerge(leaves);
    if (errors.length && !leaves.length && (errors.length >= 2 || !info.email)) {
      out.unreadable = true;
      out.message = 'Could not read ' + errors.join(' and ') + ', so leave could not be checked. Check ' + out.teacher + '\u2019s calendar by hand.';
      return out;
    }
    if (errors.length) out.partial = 'Could not read ' + errors.join(' and ') + '.';

    _tlAnalyse(occ, leaves);
    var inRange = leaves.filter(function(l) { return occ.length ? (l.endMs > fromMs && l.startMs < lastEnd) : true; });
    out.leaves = inRange.map(function(l) {
      return { title: l.title, allDay: l.allDay, from: _tlLabel(l.startMs, tz), to: _tlLabel(l.endMs, tz), hits: occ.filter(function(o) { return o.leave === l; }).map(function(o) { return o.ordinal; }) };
    });
    out.occurrences = occ.map(function(o) { return { ordinal: o.ordinal, when: _tlLabel(o.startMs, tz), dateISO: o.dateISO, affected: o.affected, leave: o.leave ? o.leave.title : '' }; });
    out.firstAffected = occ.length > 0 && occ[0].affected;
    out.laterAffected = occ.filter(function(o) { return o.ordinal > 1 && o.affected; }).map(function(o) { return { ordinal: o.ordinal, when: _tlLabel(o.startMs, tz), dateISO: o.dateISO }; });
    out.noticeLabels = out.laterAffected.map(function(x) { return x.when; });
    out.affectedCount = occ.filter(function(o) { return o.affected; }).length;
    if (out.laterAffected.length && opts.makeup !== false) {
      var cancelledOcc = occ.filter(function(o) { return o.ordinal > 1 && o.affected; }).map(function(o) { return { startMs: o.startMs, label: _tlLabel(o.startMs, tz) }; });
      out.makeup = findMakeupSlots(out.teacher, opts.jlid || '', cancelledOcc, tz, { perClass: 3 });
    }

    // the first start date (a week at a time, up to 4 weeks) on which the first class is clear
    if (out.firstAffected) {
      for (var k = 1; k <= 4; k++) {
        var s2 = _tlAddDays(startISO, 7 * k);
        var o2 = _tlAnalyse(_tlOccurrences(classSessions, s2, tz, 140).slice(0, wantClasses), leaves);
        if (o2.length && !o2[0].affected) { out.suggestedStart = s2; out.suggestedFirst = _tlLabel(o2[0].startMs, tz); out.suggestedAffected = o2.filter(function(o) { return o.affected; }).length; break; }
      }
    }

    // when is it simply better to choose another teacher?
    if (out.firstAffected && !out.suggestedStart) { out.recommendChange = true; out.recommendReason = 'there is no clear start within 4 weeks'; }
    else if (out.affectedCount >= 2) { out.recommendChange = true; out.recommendReason = out.affectedCount + ' of the first ' + occ.length + ' classes fall on leave'; }

    var advice = out.recommendChange ? ' We recommend choosing another teacher (' + out.recommendReason + ').' : '';
    out.success = true;
    if (!occ.length) { out.level = leaves.length ? 'info' : 'ok'; out.message = 'Add the class days and times to check them against the leave.'; }
    else if (out.firstAffected) {
      out.level = 'bad';
      out.message = out.teacher + ' is on leave for the FIRST class (' + _tlLabel(occ[0].startMs, tz) + (occ[0].leave ? ', ' + occ[0].leave.title : '') + '). Choose another teacher or delay the start' + (out.suggestedStart ? ' (first clear start: ' + out.suggestedFirst + (out.suggestedAffected ? ', but ' + out.suggestedAffected + ' of the first ' + occ.length + ' classes would still be on leave' : '') + ')' : '') + '.' + advice;
    }
    else if (out.laterAffected.length) { out.level = 'warn'; out.message = out.teacher + ' is on leave for ' + out.laterAffected.length + ' of the first ' + occ.length + ' classes: ' + out.noticeLabels.join('; ') + '. The parent should be told those classes are cancelled.' + advice; }
    else if (inRange.length) { out.level = 'info'; out.message = out.teacher + ' has leave around these dates, but none of the first ' + occ.length + ' classes fall on it.'; }
    else { out.level = 'ok'; out.message = out.teacher + ' is not on leave for the first ' + occ.length + ' classes.'; }
    return out;
  } catch (e) {
    Logger.log('[checkTeacherLeave] ' + e.message);
    out.message = 'Could not check leave: ' + e.message;
    return out;
  }
}

// Tells the parent (WhatsApp + email) that the listed classes are cancelled for planned leave and asks for make-up preferences.
// ctx: { jlid, learner, parentName, teacher, labels: ['Sun 20 Dec 2026, 5:00 PM', ...], phones: [], emails: [] }
function sendLeaveNotice(ctx) {
  var deliveries = [];
  var labels = (ctx.labels || []).filter(Boolean);
  if (!labels.length) return { deliveries: deliveries, text: '' };
  var dates = labels.length === 1 ? labels[0] : labels.slice(0, -1).join(', ') + ' and ' + labels[labels.length - 1];
  var parent = String(ctx.parentName || 'there').trim().split(/\s+/)[0] || 'there';
  var learner = ctx.learner || 'your child', teacher = ctx.teacher || 'the teacher';
  var mode = ctx.mode === 'none' ? 'none' : 'slots';   // what the person chose on the form: offer slots, or no make-up
  var clean = function(o) { return String(o).replace(/[\r\n\t]+/g, ' ').replace(/\s{2,}/g, ' ').trim().slice(0, 60); };

  // slot buttons only when ONE class is cancelled and there is something to choose from
  var slots = (mode === 'slots' && labels.length === 1) ? (((ctx.makeupGroups || [])[0] || {}).options || []).map(clean).filter(Boolean).slice(0, 3) : [];
  var kind = mode === 'none' ? 'none' : slots.length >= 3 ? 'three' : slots.length === 2 ? 'two' : slots.length === 1 ? 'one' : 'none';
  // the email lists the slot(s) only when the WhatsApp offers them too (one cancelled class with open slots); otherwise it just informs
  var makeupText = kind === 'none' ? 'Your other classes continue as scheduled.' : (ctx.makeupText || _tlMakeupText(ctx.makeupGroups, ctx.teacher));
  var text = JL_LEAVE_TEMPLATE_TEXT.replace('{{parent_name}}', parent).replace('{{learner_name}}', learner).replace('{{teacher}}', teacher).replace('{{dates}}', dates).replace('{{makeup}}', makeupText);
  var params = [{ name: 'parent_name', value: parent }, { name: 'learner_name', value: learner }, { name: 'teacher', value: teacher }, { name: 'dates', value: dates }];
  slots.forEach(function(sl, i) { params.push({ name: 'slot' + (i + 1), value: sl }); });

  var who = 'Parent (leave notice)', sentPhones = [];
  (ctx.phones || []).filter(Boolean).forEach(function(phone) {
    try {
      var r = sendWatiMessage(phone, LEAVE_TEMPLATES[kind], params);
      var okSend = !!(r && r.success);
      if (okSend) sentPhones.push(phone);
      deliveries.push({ channel: 'WhatsApp', to: phone, who: who, status: okSend ? 'sent' : 'failed', reason: okSend ? '' : ((r && r.message) || 'WATI did not accept it') });
    } catch (e) { deliveries.push({ channel: 'WhatsApp', to: phone, who: who, status: 'failed', reason: e.message }); }
  });
  var emails = (ctx.emails || []).filter(Boolean);
  if (emails.length) {
    try {
      sendTrackedEmail({ to: emails.join(','), subject: 'JetLearn - ' + (ctx.learner || 'Class') + ' - class cancelled for planned leave', htmlBody: getMigrationParentFallbackEmailHTML({ messageText: text, learnerName: ctx.learner }), jlid: ctx.jlid });
      emails.forEach(function(a) { deliveries.push({ channel: 'Email', to: a, who: who, status: 'sent', reason: '' }); });
    } catch (e2) { emails.forEach(function(a) { deliveries.push({ channel: 'Email', to: a, who: who, status: 'failed', reason: e2.message }); }); }
  }
  return { deliveries: deliveries, text: text, makeupText: makeupText, kind: kind, mode: mode, slots: slots, classLabel: labels[0], sentPhones: sentPhones, template: LEAVE_TEMPLATES[kind] };
}

// ───────────────────────── make-up slots the teacher really has open ─────────────────────────
var _TL_AVAIL_WORDS = ['availability', 'available hours', 'teaching hours'];

function _tlOverlap(a0, a1, b0, b1) { return a0 < b1 && a1 > b0; }

// This learner's class(es) cancelled for the leave -> up to `perClass` open slots of the teacher each (never the same slot twice, never when the
// teacher or the learner is busy or on leave, only at hours a family can attend). Read-only.
// cancelled: [{ startMs, label }]
function findMakeupSlots(teacherName, jlid, cancelled, iana, opts) {
  opts = opts || {};
  var tz = iana || 'Europe/Paris', perClass = opts.perClass || 2, horizonDays = opts.horizonDays || 14, nowMs = opts.nowMs || new Date().getTime();
  var out = { success: false, groups: [], any: false, message: '' };
  try {
    cancelled = (cancelled || []).filter(function(c) { return c && c.startMs; }).slice(0, 4);
    if (!cancelled.length) { out.success = true; out.message = 'No cancelled class to find a make-up for.'; return out; }
    var info = _lookupTeacherCalendarInfo(teacherName) || {};
    var calId = info.calendarId || info.email || '';
    if (!calId) { out.message = 'The teacher has no calendar on file, so open slots cannot be read.'; return out; }
    var starts = cancelled.map(function(c) { return c.startMs; });
    var fromMs = Math.max(nowMs + 24 * 3600000, Math.min.apply(null, starts) - 2 * 86400000), toMs = Math.max.apply(null, starts) + horizonDays * 86400000;
    if (fromMs >= toMs) { out.message = 'The window for a make-up has already passed.'; return out; }

    // the teacher's own calendar: open hours and everything that blocks them
    var avail = [], busy = [];
    var list = Calendar.Events.list(calId, { timeMin: new Date(fromMs).toISOString(), timeMax: new Date(toMs).toISOString(), singleEvents: true, maxResults: 2500, showDeleted: false });
    (list.items || []).forEach(function(ev) {
      if (ev.status === 'cancelled') return;
      var title = String(ev.summary || '').toLowerCase();
      var s = ev.start && ev.start.dateTime ? new Date(ev.start.dateTime).getTime() : NaN, e = ev.end && ev.end.dateTime ? new Date(ev.end.dateTime).getTime() : NaN;
      if (ev.start && ev.start.date) { // all-day: only leave blocks
        if (_TL_LEAVE_RE.test(ev.summary || '')) busy.push([_tlInstant(ev.start.date, 0, 0, 'Europe/Paris'), _tlInstant(ev.end.date || _tlAddDays(ev.start.date, 1), 0, 0, 'Europe/Paris')]);
        return;
      }
      if (isNaN(s) || isNaN(e)) return;
      if (_TL_AVAIL_WORDS.some(function(w) { return title.indexOf(w) !== -1; })) avail.push([s, e]);
      else if (title.indexOf('out of operation') === -1) busy.push([s, e]);
    });
    if (!avail.length) {
      out.reason = 'no-availability';
      out.groups = cancelled.map(function(c) { return { forLabel: c.label || _tlLabel(c.startMs, tz), options: [] }; });
      out.success = true;
      out.message = String(teacherName) + ' has no availability hours on their calendar for these dates, so no slot can be offered.';
      return out;
    }
    // classes booked on the class-schedule calendar: the teacher's (busy) and this learner's (busy for the family)
    var learnerBusy = [];
    try {
      var email = String(info.email || '').toLowerCase();
      var parts = String(teacherName || '').toLowerCase().split(/\s+/).filter(function(p) { return p.length >= 3; });
      var token = '', guard = 0;
      do {
        var args = { timeMin: new Date(fromMs).toISOString(), timeMax: new Date(toMs).toISOString(), singleEvents: true, maxResults: 2500, showDeleted: false };
        if (token) args.pageToken = token;
        var ml = Calendar.Events.list(CONFIG.CLASS_SCHEDULE_CALENDAR_ID, args);
        (ml.items || []).forEach(function(ev) {
          if (ev.status === 'cancelled' || !ev.start || !ev.start.dateTime) return;
          var t = String(ev.summary || '').toLowerCase(), g = (ev.attendees || []).map(function(a) { return String(a.email || '').toLowerCase(); });
          var s = new Date(ev.start.dateTime).getTime(), e = new Date(ev.end.dateTime).getTime();
          if ((email && g.indexOf(email) !== -1) || (parts.length && parts.every(function(p) { return t.indexOf(p) !== -1; }))) busy.push([s, e]);
          if (jlid && t.indexOf('(' + String(jlid).toLowerCase() + ')') !== -1) learnerBusy.push([s, e]);
        });
        token = ml.nextPageToken || '';
      } while (token && ++guard < 5);
    } catch (me) { Logger.log('[findMakeupSlots] class schedule calendar: ' + me.message); }

    // every free hour inside the open hours
    var cands = [];
    avail.forEach(function(a) {
      for (var cur = Math.max(a[0], fromMs); cur + 3600000 <= Math.min(a[1], toMs); cur += 3600000) {
        if (busy.some(function(b) { return _tlOverlap(cur, cur + 3600000, b[0], b[1]); })) continue;
        if (learnerBusy.some(function(b) { return _tlOverlap(cur, cur + 3600000, b[0], b[1]); })) continue;
        var hr = parseInt(Utilities.formatDate(new Date(cur), tz, 'H'), 10);
        if (hr < 8 || hr > 19) continue; // family hours (8:00 to 20:00 start)
        cands.push(cur);
      }
    });
    var tod = function(ms) { return parseInt(Utilities.formatDate(new Date(ms), tz, 'H'), 10) * 60 + parseInt(Utilities.formatDate(new Date(ms), tz, 'm'), 10); };
    var used = {};
    cancelled.forEach(function(c) {
      var ranked = cands.filter(function(ms) { return !used[ms]; }).map(function(ms) {
        return { ms: ms, score: Math.abs(ms - c.startMs) / 86400000 * 100 + Math.abs(tod(ms) - tod(c.startMs)) / 10 };
      }).sort(function(a, b) { return a.score - b.score; });
      var chosen = [], days = {};
      ranked.forEach(function(r) {
        var d = Utilities.formatDate(new Date(r.ms), tz, 'yyyy-MM-dd');
        if (chosen.length >= perClass || days[d]) return;
        days[d] = true; chosen.push(r.ms); used[r.ms] = true;
      });
      out.groups.push({ forLabel: c.label || _tlLabel(c.startMs, tz), options: chosen.sort(function(a, b) { return a - b; }).map(function(ms) { return { startMs: ms, label: Utilities.formatDate(new Date(ms), tz, 'EEE d MMM, h:mm a') }; }) });
    });
    out.any = out.groups.some(function(g) { return g.options.length; });
    out.reason = out.any ? '' : 'no-free-slot';
    out.success = true;
    out.message = out.any ? 'Open slots found for the make-up.' : 'No open slot found in the next ' + horizonDays + ' days.';
    return out;
  } catch (e) {
    Logger.log('[findMakeupSlots] ' + e.message);
    out.message = 'Could not read the open slots: ' + e.message;
    return out;
  }
}

// groups = [{ forLabel, options:[label...] }] -> the sentence for the parent ("" variables are not allowed in a WhatsApp template)
function _tlMakeupText(groups, teacher) {
  // one clean line per option (it ends up in a WhatsApp variable); groups left with nothing are dropped
  var clean = function(o) { return String(o).replace(/[\r\n\t]+/g, ' ').replace(/\s{2,}/g, ' ').trim().slice(0, 60); };
  var withSlots = (groups || []).map(function(g) { return g ? { forLabel: g.forLabel, options: (g.options || []).map(clean).filter(Boolean) } : null; }).filter(function(g) { return g && g.options.length; });
  var parts = withSlots.slice(0, 3).map(function(g) {
    return ((groups || []).length > 1 ? 'For ' + g.forLabel + ': ' : '') + g.options.join(' or ');
  });
  if (!parts.length) return 'Your other classes continue as scheduled.';
  return 'Possible make-up slots with ' + (teacher || 'the teacher') + ' (subject to confirmation): ' + parts.join(' | ') + '. Please reply with the slot that suits you.';
}

// A HubSpot task for the JetGuide: the parent has been told, now check the reply and arrange the make-up.
// ctx: { jlid, learner, parentName, teacher, labels[], makeupText, dealId, jetGuide }
function createMakeupTask(ctx) {
  var out = { ok: false, taskId: '', owner: '', message: '' };
  try {
    var token = PropertiesService.getScriptProperties().getProperty('HUBSPOT_API_KEY');
    if (!token) { out.message = 'No HubSpot token.'; return out; }
    var guide = null;
    try { guide = (_getJetGuideRows() || []).filter(function(r) { return r.name.toLowerCase() === String(ctx.jetGuide || '').trim().toLowerCase(); })[0] || null; } catch (e1) {}
    var ownerId = guide && guide.hubspotId ? guide.hubspotId : '';
    if (!ownerId) { try { ownerId = getHubSpotOwnerIdByName(ctx.jetGuide) || ''; } catch (e2) {} }
    var labels = (ctx.labels || []).join('; ');
    var due = new Date(); due.setDate(due.getDate() + 2);
    var body = 'Class(es) of ' + ctx.learner + ' (' + ctx.jlid + ') with ' + ctx.teacher + ' are cancelled for the teacher\u2019s planned leave: ' + labels + '.\n\n'
      + 'The parent' + (ctx.parentName ? ' (' + ctx.parentName + ')' : '') + ' has been told by WhatsApp and email and asked for make-up preferences.\n'
      + (ctx.makeupText ? 'What we offered: ' + ctx.makeupText + '\n' : '') + '\n'
      + (ctx.noAvailability ? 'NOTE: ' + ctx.teacher + ' has no availability marked on their calendar, so no slot could be offered. Ask ' + ctx.teacher + ' (or their TP manager) for 1-2 slots, or use another teacher, then confirm with the parent.\n\n' : '')
      + 'To do: check the parent\u2019s reply, confirm a make-up class with ' + ctx.teacher + ' (or another teacher), and book it.';
    // the text the person saw (and maybe edited) on the form wins over our default
    var subject = String(ctx.subject || '').trim().slice(0, 250) || ('Arrange make-up: ' + ctx.learner + ' \u2013 ' + ctx.teacher + ' on leave (' + labels + ')');
    if (String(ctx.body || '').trim()) body = String(ctx.body).trim().slice(0, 4000);
    var dd = parseInt(ctx.dueDays, 10); if (!isNaN(dd) && dd >= 0 && dd <= 30) { due = new Date(); due.setDate(due.getDate() + dd); }
    var prio = ['HIGH', 'MEDIUM', 'LOW'].indexOf(String(ctx.priority || '').toUpperCase()) !== -1 ? String(ctx.priority).toUpperCase() : 'HIGH';
    var payload = { properties: { hs_task_subject: subject, hs_task_body: body, hs_task_status: 'NOT_STARTED', hs_task_priority: prio, hs_task_type: 'TODO', hs_timestamp: due.getTime() } };
    if (ownerId) payload.properties.hubspot_owner_id = String(ownerId);
    if (ctx.dealId) payload.associations = [{ to: { id: String(ctx.dealId) }, types: [{ associationCategory: 'HUBSPOT_DEFINED', associationTypeId: 216 }] }];
    var resp = monitoredFetch('https://api.hubapi.com/crm/v3/objects/tasks', { method: 'post', headers: { Authorization: 'Bearer ' + token, 'Content-Type': 'application/json' }, payload: JSON.stringify(payload), muteHttpExceptions: true });
    var code = resp.getResponseCode();
    if (code !== 201 && code !== 200) { out.message = 'HubSpot would not create the task (HTTP ' + code + ').'; return out; }
    out.ok = true; out.owner = ownerId ? (ctx.jetGuide || ownerId) : ''; out.taskId = (JSON.parse(resp.getContentText()) || {}).id || '';
    out.message = ownerId ? 'Task created for ' + ctx.jetGuide + '.' : 'Task created but NOT assigned: no HubSpot user found for JetGuide "' + (ctx.jetGuide || '') + '".';
    return out;
  } catch (e) {
    Logger.log('[createMakeupTask] ' + e.message);
    out.message = e.message;
    return out;
  }
}
