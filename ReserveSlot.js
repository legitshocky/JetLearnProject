// ─────────────────────────────────────────────────────────────────────────────
// reserveCalendarSlot
// Books the first requested slot (date + "HH:00 AM/PM - HH:00 AM/PM" in CET) as
// a 12-week weekly recurring event on the class-schedule calendar and the
// teacher's own calendar.
// Called from Teacher Persona "📅 Reserve Slot" button.
// Returns { success, message, title, start, end, occurrences, eventSeriesId }
// ─────────────────────────────────────────────────────────────────────────────
function _courseTypeLabel(courseName, jlid) {
  // Check course name first — GCSE and other specific courses override JLID suffix
  var c = String(courseName || '').toLowerCase();
  if (c.indexOf('gcse') > -1) return 'GCSE';
  if (c.indexOf('financial') > -1 || c.indexOf('finlit') > -1) return 'Financial Literacy';
  if (c.indexOf('math') > -1) return 'Fun with Maths';

  // Fall back to JLID suffix
  var j = String(jlid || '').toUpperCase();
  var m = j.match(/(FL|[CM])\d*$/);
  var suf = m ? m[1] : '';
  if (suf === 'FL') return 'Financial Literacy';
  if (suf === 'M') return 'Fun with Maths';
  if (suf === 'C') return 'AI-Coding';

  if (c.indexOf('coding') > -1 || c.indexOf('code') > -1 || c.indexOf('ai') > -1) return 'AI-Coding';
  return courseName || 'Lesson';
}

// ─────────────────────────────────────────────────────────────────────────────
// Looks up a teacher's calendar ID, jetlearn email, and teacher ID by name.
// Reads "Migration Teacher" tab (col A=name, col B=calendarId) and "Teacher Data"
// (col B=name, col A=teacherId, col I=email). Returns {calendarId, email, teacherId}.
// ─────────────────────────────────────────────────────────────────────────────
function _lookupTeacherCalendarInfo(teacherName) {
  var info = { calendarId: '', email: '', teacherId: '' };
  var tNorm = normalizeTeacherName(teacherName);
  try {
    var migSS    = SpreadsheetApp.openById(CONFIG.AUDIT_SHEET_ID);
    var migSheet = migSS.getSheetByName('Migration Teacher');
    if (migSheet) {
      var migRows = migSheet.getDataRange().getValues();
      for (var i = 0; i < migRows.length; i++) {
        var n   = String(migRows[i][0] || '').trim();
        var cid = String(migRows[i][1] || '').trim();
        if (n && normalizeTeacherName(n) === tNorm && cid.indexOf('@') > -1) {
          info.calendarId = cid;
          break;
        }
      }
    }
  } catch(e) { Logger.log('[_lookupTeacherCalendarInfo] Migration Teacher lookup error: ' + e.message); }

  try {
    var tdRows = _getCachedSheetData(CONFIG.SHEETS.TEACHER_DATA);
    for (var j = 1; j < tdRows.length; j++) {
      var n2 = String(tdRows[j][1] || '').trim();
      if (n2 && normalizeTeacherName(n2) === tNorm) {
        info.email      = String(tdRows[j][8] || '').trim().toLowerCase();
        info.teacherId  = String(tdRows[j][0] || '').trim();
        break;
      }
    }
  } catch(e) { Logger.log('[_lookupTeacherCalendarInfo] Teacher Data lookup error: ' + e.message); }

  if (!info.calendarId) info.calendarId = info.email;
  if (!info.email && info.calendarId && info.calendarId.indexOf('@') > -1) info.email = info.calendarId;
  return info;
}

// Parses a GMT-offset timezone label into a fixed offset in minutes (no DST).
// Handles both "(GMT+05:30) ..." and "(GMT +5:30) ..." formats.
function _gmtLabelToOffsetMinutes(gmtLabel) {
  var m = String(gmtLabel || '').match(/GMT\s*([+-])\s*(\d{1,2}):(\d{2})/);
  if (!m) return 60; // default CET
  var sign = (m[1] === '-') ? -1 : 1;
  var hh = parseInt(m[2], 10);
  var mm = parseInt(m[3], 10);
  return sign * (hh * 60 + mm);
}

var _DAY_INDEX = { Sunday: 0, Monday: 1, Tuesday: 2, Wednesday: 3, Thursday: 4, Friday: 5, Saturday: 6 };

// Normalizes "(GMT +5:30) ..." / "(GMT+05:30) ..." into "(GMT+05:30) ..." so labels
// from the migration form can be matched against TIMEZONE_IANA_MAP keys.
function _normalizeGmtLabel(label) {
  return String(label || '').replace(/GMT\s*([+-])\s*(\d{1,2}):(\d{2})/, function(_, sign, hh, mm) {
    return 'GMT' + sign + (hh.length < 2 ? '0' + hh : hh) + ':' + mm;
  }).trim();
}

// Resolves a GMT-offset label to an IANA timezone (for DST-aware offset lookup),
// matching loosely on the normalized "(GMT+HH:MM) ..." prefix + city list.
function _gmtLabelToIana(label) {
  var norm = _normalizeGmtLabel(label);
  for (var key in TIMEZONE_IANA_MAP) {
    if (_normalizeGmtLabel(key) === norm) return TIMEZONE_IANA_MAP[key];
  }
  return null;
}

// Returns the UTC offset (in minutes) for `gmtLabel` on `dateStr`, DST-aware if a
// matching IANA timezone is known; otherwise falls back to the fixed GMT offset
// parsed from the label.
function _resolveOffsetMinutes(dateStr, gmtLabel) {
  var iana = _gmtLabelToIana(gmtLabel);
  if (iana) {
    try {
      return Math.round(_tzOffsetHours(dateStr, iana) * 60);
    } catch(e) {}
  }
  return _gmtLabelToOffsetMinutes(gmtLabel);
}

// ─────────────────────────────────────────────────────────────────────────────
// checkBookingConflicts
// Pre-booking guard: for each session's FIRST occurrence, checks the teacher's
// personal calendar and the master class calendar for overlapping events.
// classSessions: [{ day: 'Monday', time: '5:00 PM' }, ...]; iana e.g. "Asia/Kolkata".
// Returns { success, conflicts: [{day, time, eventTitle, calendar}], unverifiable }
// ─────────────────────────────────────────────────────────────────────────────
function checkBookingConflicts(teacherName, classSessions, startDate, iana) {
  try {
    if (!teacherName || !classSessions || !classSessions.length || !startDate) {
      return { success: false, message: 'Teacher, sessions, and start date required.' };
    }
    iana = iana || 'Europe/London';
    var info = _lookupTeacherCalendarInfo(teacherName);
    var teacherEmailLower = (info.email || '').toLowerCase();
    var calIdLower = (info.calendarId || '').toLowerCase();

    var sdp = String(startDate).split('-');
    var startBase = new Date(Date.UTC(parseInt(sdp[0],10), parseInt(sdp[1],10)-1, parseInt(sdp[2],10)));
    var nameParts = String(teacherName).trim().toLowerCase().split(/\s+/).filter(function(p){ return p.length >= 3; });

    var conflicts = [];
    var unverifiable = !info.calendarId;

    classSessions.forEach(function(sess) {
      var dayIdx = _DAY_INDEX[sess.day];
      var t = _parse12hTime(sess.time);
      if (dayIdx === undefined || !t) return;

      var diff = (dayIdx - startBase.getUTCDay() + 7) % 7;
      var occDate = new Date(startBase.getTime() + diff * 86400000);
      var oy = occDate.getUTCFullYear(), om = occDate.getUTCMonth() + 1, od = occDate.getUTCDate();
      var pad = function(n) { return ('0' + n).slice(-2); };
      var dateStr = oy + '-' + pad(om) + '-' + pad(od);

      var offMins;
      try { offMins = Math.round(_tzOffsetHours(dateStr, iana) * 60); }
      catch(e) { offMins = 0; }
      var slotStartMs = Date.UTC(oy, om-1, od, t.h, t.m) - offMins * 60000;
      var slotEndMs   = slotStartMs + 3600000;
      var tMin = new Date(slotStartMs).toISOString();
      var tMax = new Date(slotEndMs).toISOString();

      // Teacher's personal calendar — any busy event is a conflict, except
      // "Availability Hour" markers, which represent OPEN slots, not bookings.
      if (info.calendarId) {
        try {
          var persList = Calendar.Events.list(info.calendarId, {
            timeMin: tMin, timeMax: tMax, singleEvents: true, maxResults: 20
          });
          (persList.items || []).forEach(function(ev) {
            if (ev.status === 'cancelled' || ev.transparency === 'transparent') return;
            if (/availability\s*hour/i.test(ev.summary || '')) return;
            conflicts.push({ day: sess.day, time: sess.time, eventTitle: ev.summary || 'Busy', calendar: 'teacher' });
          });
        } catch(pe) {
          Logger.log('[checkBookingConflicts] personal cal error: ' + pe.message);
          unverifiable = true;
        }
      }

      // Master class calendar — conflict only if the event involves this teacher
      // (same Availability Hour exclusion — those are open-slot markers, not bookings)
      try {
        var masterList = Calendar.Events.list(CONFIG.CLASS_SCHEDULE_CALENDAR_ID, {
          timeMin: tMin, timeMax: tMax, singleEvents: true, maxResults: 50
        });
        (masterList.items || []).forEach(function(ev) {
          if (ev.status === 'cancelled') return;
          if (/availability\s*hour/i.test(ev.summary || '')) return;
          var guests = (ev.attendees || []).map(function(a){ return (a.email || '').toLowerCase(); });
          var guestMatch = (calIdLower && guests.indexOf(calIdLower) > -1)
                        || (teacherEmailLower && guests.indexOf(teacherEmailLower) > -1);
          var titleLow = (ev.summary || '').toLowerCase();
          var nameMatch = nameParts.length > 0 && nameParts.every(function(p){ return titleLow.indexOf(p) > -1; });
          if (guestMatch || nameMatch) {
            conflicts.push({ day: sess.day, time: sess.time, eventTitle: ev.summary || 'Class', calendar: 'master' });
          }
        });
      } catch(me) {
        Logger.log('[checkBookingConflicts] master cal error: ' + me.message);
      }
    });

    // De-duplicate (same event may appear on both calendars)
    var seen = {};
    conflicts = conflicts.filter(function(c) {
      var k = c.day + '|' + c.time + '|' + c.eventTitle;
      if (seen[k]) return false;
      seen[k] = true; return true;
    });

    return { success: true, conflicts: conflicts, unverifiable: unverifiable };
  } catch(e) {
    Logger.log('[checkBookingConflicts] Error: ' + e.message);
    return { success: false, message: e.message };
  }
}

// Parses "HH:MM AM/PM" (12-hour) into {h, m} 24-hour.
function _parse12hTime(timeStr) {
  var m = String(timeStr || '').match(/^(\d{1,2})(?::(\d{2}))?\s*(AM|PM)$/i);
  if (!m) return null;
  var h = parseInt(m[1], 10), mn = m[2] ? parseInt(m[2], 10) : 0, ap = m[3].toUpperCase();
  if (ap === 'PM' && h !== 12) h += 12;
  if (ap === 'AM' && h === 12) h = 0;
  return { h: h, m: mn };
}

// ─────────────────────────────────────────────────────────────────────────────
// bookClassesWithNewTeacher
// Books each weekly class session (from the Migration form's "Class Schedule"
// rows) as a recurring weekly event with the new teacher, starting from the
// next occurrence of that weekday on/after startDate, in the given GMT-offset
// timezone (e.g. "(GMT+01:00) ..."). Invites hello@jet-learn.com (organizer),
// the new teacher, and any extra parent emails.
// classSessions: [{ day: 'Monday', time: '5:00 PM' }, ...]
// Returns { success, message, booked: [{day, time, start, end}], occurrences }
// ─────────────────────────────────────────────────────────────────────────────
// Splits `total` occurrences evenly across `parts` weekly sessions.
// Remainder (if not evenly divisible) goes to the earliest sessions first.
// e.g. _splitEvenly(24, 2) = [12, 12]; _splitEvenly(25, 2) = [13, 12]
function _splitEvenly(total, parts) {
  if (parts <= 0) return [];
  var base = Math.floor(total / parts);
  var remainder = total % parts;
  var out = [];
  for (var i = 0; i < parts; i++) out.push(base + (i < remainder ? 1 : 0));
  return out;
}

function _getJetGuideEmailMap() {
  try { return getJetGuideEmailMap(); } catch(e) { return {}; }
}

// Columns: A Timestamp, B JLID, C Learner, D Teacher, E Course, F Sessions, G Weeks(total),
// H Start Date, I Timezone, J Performed By, K Class Link, L Event Title,
// M Master Event IDs (JSON [{eventId,calendarId,day,time}]), N Teacher Event IDs (same shape), O Status
var CLASS_BOOKING_LOG_COLS = ['Timestamp','JLID','Learner','Teacher','Course','Sessions','Weeks','Start Date','Timezone','Performed By','Class Link','Event Title','Master Event IDs','Teacher Event IDs','Status'];

function _getClassBookingLogSheet() {
  var ss = SpreadsheetApp.openById(CONFIG.AUDIT_SHEET_ID);
  var sheet = ss.getSheetByName('Class Booking Log');
  if (!sheet) {
    sheet = ss.insertSheet('Class Booking Log');
    sheet.appendRow(CLASS_BOOKING_LOG_COLS);
    sheet.getRange(1, 1, 1, CLASS_BOOKING_LOG_COLS.length).setFontWeight('bold');
    sheet.setFrozenRows(1);
  } else if (sheet.getLastColumn() < CLASS_BOOKING_LOG_COLS.length) {
    // Upgrade older sheets missing the newer tracking columns
    sheet.getRange(1, 1, 1, CLASS_BOOKING_LOG_COLS.length).setValues([CLASS_BOOKING_LOG_COLS]);
  }
  return sheet;
}

function _logBooking(jlid, learnerName, teacherName, courseName, booked, numEvents, startDate, gmtTimezoneLabel, performedBy, classLink, title, masterEventIds, teacherEventIds) {
  try {
    var sheet = _getClassBookingLogSheet();
    var sessionStr = booked.map(function(b) { return b.day + ' ' + b.time + (b.count ? ' (x' + b.count + ')' : '') + (_everyLabel(b.every, b.repeat) ? ' ' + _everyLabel(b.every, b.repeat) : ''); }).join(', ');
    sheet.appendRow([
      new Date(),
      jlid || '',
      learnerName || '',
      teacherName || '',
      courseName || '',
      sessionStr,
      numEvents || '',
      startDate || '',
      gmtTimezoneLabel || '',
      performedBy || '',
      classLink || '',
      title || '',
      JSON.stringify(masterEventIds || []),
      JSON.stringify(teacherEventIds || []),
      'Active'
    ]);
  } catch(e) {
    Logger.log('[_logBooking] Failed to write booking log: ' + e.message);
  }
}

// How often a booked class repeats.
//   every: 'weekly' (default) | '2w' | '4w' | 'monthly' | 'custom'
//   repeat (only for 'custom', same idea as Google Calendar's "Custom recurrence"):
//     { interval: 1-99, unit: 'day'|'week'|'month'|'year', byDays: ['MO','WE'] (week), monthly: 'day'|'nth' (month),
//       end: { type: 'never'|'count'|'until', count: n, until: 'YYYY-MM-DD' } }
//   occDate = the first class date (UTC midnight), count = total occurrences from the booking split ('never' uses it).
var _REC_DOW = ['SU', 'MO', 'TU', 'WE', 'TH', 'FR', 'SA'];

// Attrition (the teacher left / is on leave): the learner is given 2 extra classes on top of what is left.
var ATTRITION_EXTRA_CLASSES = 2;
function _isAttritionReason(reason) {
  var r = String(reason || '').toLowerCase();
  return ['attrition', 'teacher on leave', 'maternity', 'higher studies'].some(function(k) { return r.indexOf(k) !== -1; });
}
// remaining = the result of getRemainingClassesForJlid ({ classesLeft, classesDone }). Returns what to book and the lines to show.
//   "40 classes used out of 48 / 8 classes pending / 2 classes added for attrition of teacher / 10 classes booked with <teacher>"
function _classPlan(remaining, reason, teacher) {
  var left = Math.max(0, Math.round(Number(remaining && remaining.classesLeft) || 0));
  var done = Math.max(0, Math.round(Number(remaining && remaining.classesDone) || 0));
  var extra = _isAttritionReason(reason) ? ATTRITION_EXTRA_CLASSES : 0;
  var toBook = left + extra;
  var lines = [done + ' classes used out of ' + (done + left), left + ' classes pending'];
  if (extra) lines.push(extra + ' classes added for attrition of teacher');
  lines.push(toBook + ' classes booked' + (teacher ? ' with ' + teacher : ''));
  return { used: done, total: done + left, pending: left, extra: extra, toBook: toBook, lines: lines };
}

function _customRRule(rp, count, occDate) {
  var freq = { day: 'DAILY', week: 'WEEKLY', month: 'MONTHLY', year: 'YEARLY' }[String(rp.unit || 'week').toLowerCase()] || 'WEEKLY';
  var parts = ['FREQ=' + freq];
  var iv = Math.max(1, Math.min(99, parseInt(rp.interval, 10) || 1));
  if (iv > 1) parts.push('INTERVAL=' + iv);
  var dow = occDate ? _REC_DOW[occDate.getUTCDay()] : '';
  if (freq === 'WEEKLY') {
    var days = (rp.byDays || []).map(function(d) { return String(d).toUpperCase(); }).filter(function(d) { return _REC_DOW.indexOf(d) !== -1; });
    if (dow && days.indexOf(dow) === -1) days.push(dow); // the class day itself is always part of it
    days = _REC_DOW.filter(function(d) { return days.indexOf(d) !== -1; });
    var order = ['MO', 'TU', 'WE', 'TH', 'FR', 'SA', 'SU'];
    days.sort(function(a, b) { return order.indexOf(a) - order.indexOf(b); });
    if (days.length) parts.push('BYDAY=' + days.join(','));
  } else if (freq === 'MONTHLY' && occDate) {
    if (rp.monthly === 'day') parts.push('BYMONTHDAY=' + occDate.getUTCDate());
    else { var nth = Math.ceil(occDate.getUTCDate() / 7); parts.push('BYDAY=' + (nth >= 5 ? '-1' : String(nth)) + dow); }
  }
  var end = rp.end || {};
  if (end.type === 'until' && /^\d{4}-\d{2}-\d{2}$/.test(String(end.until || ''))) parts.push('UNTIL=' + String(end.until).replace(/-/g, '') + 'T235959Z');
  else if (end.type === 'count' && parseInt(end.count, 10) > 0) parts.push('COUNT=' + Math.min(500, parseInt(end.count, 10)));
  else parts.push('COUNT=' + Math.max(1, parseInt(count, 10) || 1));
  return 'RRULE:' + parts.join(';');
}

function _recurrenceRule(every, count, occDate, repeat) {
  var n = Math.max(1, parseInt(count, 10) || 1);
  var e = String(every || 'weekly').toLowerCase();
  if (e === 'custom' && repeat) return _customRRule(repeat, count, occDate);
  if (e === '2w' || e === 'biweekly') return 'RRULE:FREQ=WEEKLY;INTERVAL=2;COUNT=' + n;
  if (e === '4w') return 'RRULE:FREQ=WEEKLY;INTERVAL=4;COUNT=' + n;
  if (e === 'monthly' && occDate) {
    var nth = Math.ceil(occDate.getUTCDate() / 7);
    var dow = _REC_DOW[occDate.getUTCDay()];
    return 'RRULE:FREQ=MONTHLY;BYDAY=' + (nth >= 5 ? '-1' : String(nth)) + dow + ';COUNT=' + n;
  }
  return 'RRULE:FREQ=WEEKLY;COUNT=' + n;
}

// "every 2 weeks on Mon, Wed, ends after 12" — for messages and logs
function _repeatText(rp) {
  if (!rp) return '';
  var unit = String(rp.unit || 'week'), iv = Math.max(1, parseInt(rp.interval, 10) || 1);
  var names = { MO: 'Mon', TU: 'Tue', WE: 'Wed', TH: 'Thu', FR: 'Fri', SA: 'Sat', SU: 'Sun' };
  var t = iv === 1 ? 'every ' + unit : 'every ' + iv + ' ' + unit + 's';
  if (unit === 'week' && (rp.byDays || []).length > 1) t += ' on ' + rp.byDays.map(function(d) { return names[String(d).toUpperCase()] || d; }).join(', ');
  if (unit === 'month') t += rp.monthly === 'day' ? ' (same date)' : ' (same weekday)';
  var end = rp.end || {};
  if (end.type === 'count' && end.count) t += ', ends after ' + end.count;
  else if (end.type === 'until' && end.until) t += ', ends ' + end.until;
  return t;
}

function _everyLabel(every, repeat) {
  var e = String(every || 'weekly').toLowerCase();
  if (e === 'custom') return _repeatText(repeat);
  return e === '2w' ? 'every 2 weeks' : e === '4w' ? 'every 4 weeks' : e === 'monthly' ? 'monthly' : '';
}

function bookClassesWithNewTeacher(jlid, learnerName, teacherName, classSessions, courseName, startDate, gmtTimezoneLabel, numEvents, extraEmails, performedBy, classLink, jetGuideName, eventDescription, migrationPrefix) {
  try {
    if (!teacherName) return { success: false, message: 'New teacher required.' };
    if (!classSessions || !classSessions.length) return { success: false, message: 'No class sessions to book.' };
    if (!startDate) return { success: false, message: 'Start date required.' };

    var info = _lookupTeacherCalendarInfo(teacherName);
    var masterCal = CalendarApp.getCalendarById(CONFIG.CLASS_SCHEDULE_CALENDAR_ID);
    if (!masterCal) return { success: false, message: 'Class schedule calendar not accessible.' };

    // numEvents is now the TOTAL number of classes to book across all weekly
    // sessions — split evenly (remainder to earliest sessions) rather than
    // booking that many occurrences of EVERY session.
    var TOTAL_EVENTS = (numEvents > 0) ? numEvents : 12;
    var perSessionCounts = _splitEvenly(TOTAL_EVENTS, classSessions.length);
    var courseType = _courseTypeLabel(courseName, jlid);
    var _baseTitle = (learnerName || 'Learner') + ' (' + (jlid || 'N/A') + ') : Jetlearn ' + courseType + ' Lesson'
      + (info.teacherId ? (' (' + info.teacherId + ')') : '');
    // Title is set after _isGmeet is known — placeholder for now
    var title = _baseTitle;

    // Detect GMeet link — extract meeting code for conferenceData
    var _gmeetCode = (function() {
      if (!classLink) return '';
      var m = classLink.match(/meet\.google\.com\/([a-z0-9\-]+)/i);
      return m ? m[1] : '';
    })();
    var _isGmeet = !!_gmeetCode;
    // All events get GMEET prefix when it's a GMeet class
    if (_isGmeet) title = 'GMEET : ' + _baseTitle;

    var eventOptions = {};

    var guests = [];
    if (info.email) guests.push(info.email);
    (extraEmails || []).forEach(function(e) { if (e && guests.indexOf(e) === -1) guests.push(e); });
    var _jgRows = (typeof _getJetGuideRows === 'function') ? _getJetGuideRows() : [];
    var _jgRecord = _jgRows.find(function(r) { return r.name === jetGuideName; });
    var jetGuideEmail = (_jgRecord && _jgRecord.addToClass && _jgRecord.email) ? _jgRecord.email : null;
    if (jetGuideEmail && guests.indexOf(jetGuideEmail) === -1) guests.push(jetGuideEmail);

    // gmtTimezoneLabel is now an IANA id (e.g. "Asia/Kolkata") passed directly from the booking picker
    var iana = gmtTimezoneLabel || 'Europe/London';

    var sdp = String(startDate).split('-');
    var sYr = parseInt(sdp[0], 10), sMo = parseInt(sdp[1], 10), sDy = parseInt(sdp[2], 10);
    // Find next occurrence using UTC date arithmetic
    var startBase = new Date(Date.UTC(sYr, sMo - 1, sDy));

    var attendees = guests.map(function(g) { return { email: g }; });

    var booked = [];
    var masterEventIds = [];
    var teacherEventIds = [];
    var actualTotal = 0;
    classSessions.forEach(function(sess, sessIdx) {
      var dayIdx = _DAY_INDEX[sess.day];
      var t = _parse12hTime(sess.time);
      if (dayIdx === undefined || !t) return;

      var sessCount = perSessionCounts[sessIdx] || 0;
      if (String(sess.every || '').toLowerCase() === 'custom' && sess.repeat && sess.repeat.end && sess.repeat.end.type === 'count' && parseInt(sess.repeat.end.count, 10) > 0) sessCount = parseInt(sess.repeat.end.count, 10);
      if (sessCount <= 0) return;

      var diff = (dayIdx - startBase.getUTCDay() + 7) % 7;
      var occDate = new Date(startBase.getTime() + diff * 24 * 60 * 60 * 1000);
      var oy = occDate.getUTCFullYear(), om = occDate.getUTCMonth() + 1, od = occDate.getUTCDate();

      // Local datetime strings in the parent's timezone (no offset conversion — Calendar API handles it)
      var pad = function(n) { return ('0' + n).slice(-2); };
      var dateStr  = oy + '-' + pad(om) + '-' + pad(od);
      var startLocal = dateStr + 'T' + pad(t.h) + ':' + pad(t.m) + ':00';
      var endH = t.h + 1, endD = od;
      if (endH >= 24) { endH -= 24; endD += 1; }
      var endDateStr = oy + '-' + pad(om) + '-' + pad(endD);
      var endLocal   = endDateStr + 'T' + pad(endH) + ':' + pad(t.m) + ':00';

      var eventBody = {
        summary: title,
        start:   { dateTime: startLocal, timeZone: iana },
        end:     { dateTime: endLocal,   timeZone: iana },
        recurrence: [_recurrenceRule(sess.every, sessCount, occDate, sess.repeat)],
        attendees: attendees,
        guestsCanSeeOtherGuests: false,
        guestsCanInviteOthers: false,
        responseRequested: true,
        reminders: {
          useDefault: false,
          overrides: [
            { method: 'popup', minutes: 10 },
            { method: 'email',  minutes: 300 }  // 5 hours before
          ]
        },
        sendUpdates: 'all'
      };
      var descParts = [];
      if (classLink && !_isGmeet) descParts.push('Join Zoom Meeting : ' + classLink);
      if (classLink &&  _isGmeet) descParts.push('Join Google Meet : ' + classLink);
      if (eventDescription) descParts.push(eventDescription);
      if (descParts.length) eventBody.description = descParts.join('\n\n');
      if (classLink) eventBody.location = classLink;

      // Wire up "Join with Google Meet" button using the existing meeting code
      if (_isGmeet) {
        eventBody.conferenceData = {
          conferenceId: _gmeetCode,
          conferenceSolution: {
            key: { type: 'hangoutsMeet' },
            name: 'Google Meet'
          },
          entryPoints: [{
            entryPointType: 'video',
            uri: 'https://meet.google.com/' + _gmeetCode,
            label: 'meet.google.com/' + _gmeetCode
          }]
        };
      }

      var insertOpts = { conferenceDataVersion: _isGmeet ? 1 : 0 };
      var created = Calendar.Events.insert(eventBody, CONFIG.CLASS_SCHEDULE_CALENDAR_ID, insertOpts);
      if (created && created.id) {
        _hideGuestList(CONFIG.CLASS_SCHEDULE_CALENDAR_ID, created.id);
        masterEventIds.push({ eventId: created.id, calendarId: CONFIG.CLASS_SCHEDULE_CALENDAR_ID, day: sess.day, time: sess.time });
        // Patch first occurrence of first session only with "Migration : <title>"
        if (sessIdx === 0) {
          try {
            var instances = Calendar.Events.instances(CONFIG.CLASS_SCHEDULE_CALENDAR_ID, created.id, { maxResults: 1 });
            if (instances && instances.items && instances.items.length) {
              var firstInst = instances.items[0];
              // First occurrence always gets "Migration : " prefix
              // title already has "GMEET : " prefix if it's a GMeet class
              Calendar.Events.patch({ summary: 'Migration : ' + title }, CONFIG.CLASS_SCHEDULE_CALENDAR_ID, firstInst.id);
            }
          } catch(me) {
            Logger.log('[bookClassesWithNewTeacher] Migration tag patch failed: ' + me.message);
          }
        }
      }

      if (info.calendarId && info.calendarId !== CONFIG.CLASS_SCHEDULE_CALENDAR_ID) {
        try {
          var teacherBody = {
            summary: title,
            start:   { dateTime: startLocal, timeZone: iana },
            end:     { dateTime: endLocal,   timeZone: iana },
            recurrence: [_recurrenceRule(sess.every, sessCount, occDate, sess.repeat)],
            sendUpdates: 'none'
          };
          if (descParts.length) teacherBody.description = descParts.join('\n\n');
          if (classLink) teacherBody.location = classLink;
          var teacherCreated = Calendar.Events.insert(teacherBody, info.calendarId);
          if (teacherCreated && teacherCreated.id) {
            teacherEventIds.push({ eventId: teacherCreated.id, calendarId: info.calendarId, day: sess.day, time: sess.time });
          }
        } catch(te) {
          Logger.log('[bookClassesWithNewTeacher] Could not write to teacher calendar: ' + te.message);
        }
      }

      actualTotal += sessCount;
      booked.push({ day: sess.day, time: sess.time, start: startLocal, end: endLocal, timezone: iana, count: sessCount, every: sess.every || 'weekly', repeat: sess.repeat || null });
    });

    if (!booked.length) return { success: false, message: 'No valid sessions could be parsed.' };

    Logger.log('[bookClassesWithNewTeacher] Booked ' + booked.length + ' session(s), ' + actualTotal + ' total classes for ' + (learnerName || jlid) + ' with ' + teacherName);
    _logBooking(jlid, learnerName, teacherName, courseName, booked, actualTotal, startDate, gmtTimezoneLabel, performedBy, classLink, title, masterEventIds, teacherEventIds);

    return { success: true, title: title, booked: booked, occurrences: actualTotal };
  } catch(e) {
    Logger.log('[bookClassesWithNewTeacher] Error: ' + e.message);
    return { success: false, message: e.message };
  }
}

// Hides the guest list from teacher/parent invitees (privacy) by patching
// guestsCanSeeOtherGuests=false on the recurring event series via Advanced Calendar API.
// CalendarApp's series id is "<eventId>" or "<eventId>_<recurrenceId>"; strip suffix for the master event.
function _hideGuestList(calendarId, seriesId) {
  try {
    var eventId = String(seriesId || '').split('_')[0];
    if (!eventId) return;
    Calendar.Events.patch({ guestsCanSeeOtherGuests: false, guestsCanInviteOthers: false }, calendarId, eventId);
  } catch(e) {
    Logger.log('[_hideGuestList] ' + calendarId + ' ' + seriesId + ': ' + e.message);
  }
}

function reserveCalendarSlot(jlid, learnerName, teacherName, teacherCalendarId, teacherEmail, requestedSlots, courseName, performedBy, teacherId, timeZone, numEvents, extraEmails) {
  try {
    if (!teacherName) return { success: false, message: 'Teacher name required.' };
    if (!requestedSlots || !requestedSlots.length) return { success: false, message: 'No requested slot to reserve.' };

    var validSlots = requestedSlots.filter(function(s) { return s && s.date && s.slot; });
    if (!validSlots.length) return { success: false, message: 'Invalid slot data.' };

    // Caller may omit calendar info (e.g. direct reserve — any learner/teacher, no
    // persona search result to pull it from) — resolve it here in that case.
    if (!teacherCalendarId && !teacherEmail && !teacherId) {
      var lookedUp = _lookupTeacherCalendarInfo(teacherName);
      teacherCalendarId = lookedUp.calendarId;
      teacherEmail      = lookedUp.email;
      teacherId         = lookedUp.teacherId;
    }

    var tz = timeZone || 'Europe/Berlin';
    var courseType = _courseTypeLabel(courseName, jlid);
    var title = 'Reserved : ' + (learnerName || 'Learner') + ' (' + (jlid || 'N/A') + ') : Jetlearn ' + courseType + ' Lesson'
      + (teacherId ? (' (' + teacherId + ')') : '');

    var desc  = 'JLID: ' + (jlid || 'N/A')
      + '\nLearner: ' + (learnerName || 'N/A')
      + '\nTeacher: ' + teacherName
      + '\nCourse: ' + (courseName || 'N/A')
      + '\nReserved via Teacher Intelligence Center'
      + (performedBy ? ('\nBy: ' + performedBy) : '');

    var guests = [];
    if (teacherEmail) guests.push(teacherEmail);
    (extraEmails || []).forEach(function(e) { if (e && guests.indexOf(e) === -1) guests.push(e); });
    var attendees = guests.map(function(g) { return { email: g }; });

    var masterCal = CalendarApp.getCalendarById(CONFIG.CLASS_SCHEDULE_CALENDAR_ID);
    if (!masterCal) return { success: false, message: 'Class schedule calendar not accessible.' };

    // numEvents is the TOTAL classes to reserve — split evenly across all requested
    // weekly slots (remainder to earliest slots), same behavior as migration booking.
    var TOTAL_EVENTS = (numEvents > 0) ? numEvents : 12;
    var perSlotCounts = _splitEvenly(TOTAL_EVENTS, validSlots.length);

    var booked = [];
    var masterEventIds = [];
    var teacherEventIds = [];
    var actualTotal = 0;
    var firstStart = null, firstEnd = null;

    validSlots.forEach(function(slot, idx) {
      var slotCount = perSlotCounts[idx] || 0;
      if (slotCount <= 0) return;

      var range = _slotStringToUtcMs(slot.date, slot.slot, tz);
      if (!range) { Logger.log('[reserveCalendarSlot] Could not parse slot: ' + slot.slot); return; }
      var startDt = new Date(range[0]), endDt = new Date(range[1]);
      if (!firstStart) { firstStart = startDt; firstEnd = endDt; }

      var eventBody = {
        summary: title,
        start:   { dateTime: startDt.toISOString(), timeZone: tz },
        end:     { dateTime: endDt.toISOString(), timeZone: tz },
        recurrence: ['RRULE:FREQ=WEEKLY;COUNT=' + slotCount],
        attendees: attendees,
        description: desc,
        guestsCanSeeOtherGuests: false,
        guestsCanInviteOthers: false,
        sendUpdates: 'all'
      };

      var created = Calendar.Events.insert(eventBody, CONFIG.CLASS_SCHEDULE_CALENDAR_ID);
      if (created && created.id) {
        _hideGuestList(CONFIG.CLASS_SCHEDULE_CALENDAR_ID, created.id);
        masterEventIds.push({ eventId: created.id, calendarId: CONFIG.CLASS_SCHEDULE_CALENDAR_ID, date: slot.date, time: slot.slot });
      }

      // Best-effort: also place series on teacher's own calendar if accessible and distinct
      if (teacherCalendarId && teacherCalendarId !== CONFIG.CLASS_SCHEDULE_CALENDAR_ID) {
        try {
          var teacherBody = {
            summary: title,
            start:   { dateTime: startDt.toISOString(), timeZone: tz },
            end:     { dateTime: endDt.toISOString(), timeZone: tz },
            recurrence: ['RRULE:FREQ=WEEKLY;COUNT=' + slotCount],
            description: desc,
            sendUpdates: 'none'
          };
          var teacherCreated = Calendar.Events.insert(teacherBody, teacherCalendarId);
          if (teacherCreated && teacherCreated.id) {
            teacherEventIds.push({ eventId: teacherCreated.id, calendarId: teacherCalendarId, date: slot.date, time: slot.slot });
          }
        } catch(te) {
          Logger.log('[reserveCalendarSlot] Could not write to teacher calendar: ' + te.message);
        }
      }

      actualTotal += slotCount;
      booked.push({ date: slot.date, time: slot.slot, count: slotCount });
    });

    if (!booked.length) return { success: false, message: 'No valid slots could be booked.' };

    Logger.log('[reserveCalendarSlot] Booked ' + booked.length + ' slot(s), ' + actualTotal + ' total classes for ' + (learnerName || jlid) + ' with ' + teacherName);
    _logBooking(jlid, learnerName, teacherName, courseName,
      booked.map(function(b) { return { day: b.date, time: b.time, count: b.count }; }),
      actualTotal, Utilities.formatDate(firstStart, tz, 'yyyy-MM-dd'), tz, performedBy, '', title, masterEventIds, teacherEventIds);

    return {
      success: true,
      title: title,
      start: firstStart ? firstStart.toISOString() : '',
      end: firstEnd ? firstEnd.toISOString() : '',
      occurrences: actualTotal,
      booked: booked
    };
  } catch(e) {
    Logger.log('[reserveCalendarSlot] Error: ' + e.message);
    return { success: false, message: e.message };
  }
}

// Returns Active bookings from the Class Booking Log for a JLID, most recent first.
// Each row includes rowIndex so the UI can pass it straight to cancelBookedClasses.
function getBookingLogForJlid(jlid) {
  try {
    if (!jlid) return { success: false, message: 'JLID required.' };
    var sheet = _getClassBookingLogSheet();
    var lastRow = sheet.getLastRow();
    if (lastRow < 2) return { success: true, rows: [] };

    var data = sheet.getRange(2, 1, lastRow - 1, CLASS_BOOKING_LOG_COLS.length).getValues();
    var jlidUpper = String(jlid).toUpperCase().trim();
    var rows = [];
    data.forEach(function(r, idx) {
      if (String(r[1] || '').toUpperCase().trim() !== jlidUpper) return;
      var status = String(r[14] || 'Active').trim();
      rows.push({
        rowIndex:    idx + 2,
        timestamp:   r[0] instanceof Date ? Utilities.formatDate(r[0], Session.getScriptTimeZone(), 'dd/MM/yyyy HH:mm') : String(r[0] || ''),
        jlid:        String(r[1] || ''),
        learnerName: String(r[2] || ''),
        teacherName: String(r[3] || ''),
        courseName:  String(r[4] || ''),
        sessions:    String(r[5] || ''),
        weeks:       r[6],
        startDate:   String(r[7] || ''),
        timezone:    String(r[8] || ''),
        performedBy: String(r[9] || ''),
        eventTitle:  String(r[11] || ''),
        status:      status
      });
    });
    rows.sort(function(a, b) { return b.rowIndex - a.rowIndex; }); // most recent first
    return { success: true, rows: rows };
  } catch(e) {
    Logger.log('[getBookingLogForJlid] Error: ' + e.message);
    return { success: false, message: e.message };
  }
}

// Deletes every calendar event series (master + teacher calendar) recorded for
// a Class Booking Log row, then marks the row "Cancelled". Best-effort — a
// missing/already-deleted event doesn't fail the whole operation.
function cancelBookedClasses(rowIndex) {
  try {
    if (!rowIndex) return { success: false, message: 'No rowIndex provided.' };
    var sheet = _getClassBookingLogSheet();
    var row = sheet.getRange(rowIndex, 1, 1, CLASS_BOOKING_LOG_COLS.length).getValues()[0];
    if (!row || !row[1]) return { success: false, message: 'Booking log row not found.' };

    var status = String(row[14] || '').trim();
    if (status === 'Cancelled') return { success: false, message: 'This booking was already cancelled.' };

    var masterEventIds = [];
    var teacherEventIds = [];
    try { masterEventIds = JSON.parse(row[12] || '[]'); } catch(e) {}
    try { teacherEventIds = JSON.parse(row[13] || '[]'); } catch(e) {}

    var deleted = 0, failed = 0;
    masterEventIds.concat(teacherEventIds).forEach(function(ev) {
      if (!ev || !ev.eventId || !ev.calendarId) return;
      try {
        Calendar.Events.remove(ev.calendarId, ev.eventId);
        deleted++;
      } catch(re) {
        // Already deleted / not found is fine — anything else counts as a real failure
        if (String(re.message || '').indexOf('404') === -1 && String(re.message || '').toLowerCase().indexOf('not found') === -1) failed++;
        Logger.log('[cancelBookedClasses] remove failed for ' + ev.eventId + ': ' + re.message);
      }
    });

    sheet.getRange(rowIndex, 15).setValue('Cancelled'); // col O = Status
    Logger.log('[cancelBookedClasses] row=' + rowIndex + ' deleted=' + deleted + ' failed=' + failed);

    return { success: true, deleted: deleted, failed: failed };
  } catch(e) {
    Logger.log('[cancelBookedClasses] Error: ' + e.message);
    return { success: false, message: e.message };
  }
}

// ─────────────────────────────────────────────────────────────────────────────
// getTeacherWeekGrid
// Powers the Book Classes week-grid UI. For each requested teacher, reads their
// REAL personal calendar (Calendar.Events.list, singleEvents expanded) for the
// Mon–Sun week starting at weekStartDate ('YYYY-MM-DD'). "Availability Hour"
// events are open slots; everything else is a booked class. Booked events are
// best-effort matched against the Class Booking Log (Active rows, same teacher,
// same event title) so the UI can offer Edit/Cancel with a real rowIndex.
// Returns { success, events: [{ teacher, title, startUtc, endUtc, type:
//   'open'|'busy', rowIndex, jlid, learnerName, courseName }] }
// ─────────────────────────────────────────────────────────────────────────────
function getTeacherWeekGrid(teacherNames, weekStartDate) {
  try {
    if (!teacherNames || !teacherNames.length) return { success: false, message: 'Pick at least one teacher.' };
    if (!weekStartDate) return { success: false, message: 'Week start date required.' };

    var sdp = String(weekStartDate).split('-');
    var monday = new Date(Date.UTC(parseInt(sdp[0],10), parseInt(sdp[1],10)-1, parseInt(sdp[2],10)));
    var sunday = new Date(monday.getTime() + 7 * 86400000);

    var logSheet = _getClassBookingLogSheet();
    var lastRow = logSheet.getLastRow();
    var logRows = lastRow >= 2 ? logSheet.getRange(2, 1, lastRow - 1, CLASS_BOOKING_LOG_COLS.length).getValues() : [];

    var events = [];
    teacherNames.forEach(function(teacherName) {
      var info = _lookupTeacherCalendarInfo(teacherName);
      if (!info.calendarId) return;
      try {
        var list = Calendar.Events.list(info.calendarId, {
          timeMin: monday.toISOString(), timeMax: sunday.toISOString(),
          singleEvents: true, orderBy: 'startTime', maxResults: 250
        });
        (list.items || []).forEach(function(ev) {
          if (ev.status === 'cancelled') return;
          if (!ev.start || !ev.start.dateTime || !ev.end || !ev.end.dateTime) return; // skip all-day markers
          var isOpen = /availability\s*hour/i.test(ev.summary || '');
          var rec = {
            teacher: teacherName,
            title: ev.summary || (isOpen ? 'Open' : 'Booked'),
            startUtc: ev.start.dateTime,
            endUtc: ev.end.dateTime,
            type: isOpen ? 'open' : 'busy',
            rowIndex: null, jlid: '', learnerName: '', courseName: ''
          };
          if (!isOpen) {
            var titleNorm = String(ev.summary || '').replace(/^Migration\s*:\s*/i, '').trim();
            for (var i = 0; i < logRows.length; i++) {
              var r = logRows[i];
              if (String(r[14] || 'Active').trim() !== 'Active') continue;
              if (normalizeTeacherName(String(r[3] || '')) !== normalizeTeacherName(teacherName)) continue;
              if (String(r[11] || '').trim() === titleNorm) {
                rec.rowIndex = i + 2;
                rec.jlid = String(r[1] || '');
                rec.learnerName = String(r[2] || '');
                rec.courseName = String(r[4] || '');
                break;
              }
            }
          }
          events.push(rec);
        });
      } catch (te) {
        Logger.log('[getTeacherWeekGrid] ' + teacherName + ': ' + te.message);
      }
    });

    return { success: true, events: events };
  } catch (e) {
    Logger.log('[getTeacherWeekGrid] Error: ' + e.message);
    return { success: false, message: e.message };
  }
}

// Returns the UTC offset (in hours, can be fractional e.g. India = 5.5) of `timeZone`
// on the given date, using the IANA tz database via Utilities.formatDate.
function _tzOffsetHours(dateStr, timeZone) {
  try {
    var ref = new Date(dateStr + 'T12:00:00Z'); // midday UTC avoids date-boundary edge cases
    var s = Utilities.formatDate(ref, timeZone, 'Z'); // e.g. "+0100", "-0500", "+0530"
    var sign = s.charAt(0) === '-' ? -1 : 1;
    var hh = parseInt(s.substring(1, 3), 10);
    var mm = parseInt(s.substring(3, 5), 10);
    return sign * (hh + mm / 60);
  } catch(e) {
    return 1; // fall back to CET
  }
}

// Fetches the description/notes from the most recent upcoming (or recent past) calendar event
// for a given JLID on the class schedule calendar. Returns { success, description, eventTitle }.
// A slot held with "Reserve Slot" is not a class: its title starts with "Reserved :" and its note says "Reserved via Teacher Intelligence Center".
// Anything that reads a learner's classes / class notes from the calendar must skip these (they still block the teacher's availability).
function _isReservedCalendarEvent(summary, description) {
  return /^\s*reserved\s*:/i.test(String(summary || '')) || /Reserved via Teacher Intelligence Center/i.test(String(description || ''));
}

function getExistingEventDescription(jlid) {
  try {
    if (!jlid) return { success: false, message: 'JLID required.' };

    // Use Advanced Calendar API to search by title — much faster than getEvents over a range
    var jlidUpper = String(jlid).toUpperCase().trim();
    var now = new Date();

    function _searchEvents(timeMin, timeMax) {
      var r = Calendar.Events.list(CONFIG.CLASS_SCHEDULE_CALENDAR_ID, {
        q: jlidUpper, timeMin: timeMin, timeMax: timeMax,
        singleEvents: true, orderBy: 'startTime', maxResults: 25
      });
      return ((r && r.items) || []).filter(function(e) { return !_isReservedCalendarEvent(e.summary, e.description); });
    }

    // Prefer upcoming events (now → +60 days) — reflects the active class type (Zoom vs GMeet)
    var items = _searchEvents(now.toISOString(), new Date(now.getTime() + 60 * 24 * 60 * 60 * 1000).toISOString());
    // Fall back to recent past if nothing upcoming
    if (!items.length) {
      items = _searchEvents(new Date(now.getTime() - 30 * 24 * 60 * 60 * 1000).toISOString(), now.toISOString());
    }

    var match = null;
    var firstItem = items.length ? items[0] : null;
    for (var i = 0; i < items.length; i++) {
      var desc = (items[i].description || '').trim();
      if (desc) { match = { desc: desc, title: items[i].summary || '', item: items[i] }; break; }
    }

    // Even if no description found, return event time info from first matched event
    var eventStart    = firstItem ? (firstItem.start.dateTime || firstItem.start.date || '') : '';
    var eventTimeZone = firstItem ? (firstItem.start.timeZone || '') : '';

    if (!match) return { success: false, message: 'No event with notes found for ' + jlid + '.', eventStart: eventStart, eventTimeZone: eventTimeZone };

    // Strip HTML tags, convert <br> to newlines
    var clean = match.desc
      .replace(/<br\s*\/?>/gi, '\n')
      .replace(/<\/p>/gi, '\n')
      .replace(/<[^>]+>/g, '')
      .replace(/&amp;/g, '&').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&nbsp;/g, ' ').replace(/&#39;/g, "'").replace(/&quot;/g, '"')
      .replace(/\n{3,}/g, '\n\n')
      .trim();

    return { success: true, description: clean, eventTitle: match.title, eventStart: eventStart, eventTimeZone: eventTimeZone };
  } catch(e) {
    Logger.log('[getExistingEventDescription] ' + e.message);
    return { success: false, message: e.message };
  }
}

// One-time utility: patch ALL events on the class calendar to hide guest lists.
// Run once from GAS editor: patchAllEventsHideGuests()
function patchAllEventsHideGuests() {
  var now = new Date();
  var from = new Date(now.getTime() - 30 * 24 * 60 * 60 * 1000);
  var to   = new Date(now.getTime() + 365 * 24 * 60 * 60 * 1000);
  var pageToken;
  var patched = 0, errors = 0;
  do {
    var params = { timeMin: from.toISOString(), timeMax: to.toISOString(), maxResults: 250, singleEvents: false };
    if (pageToken) params.pageToken = pageToken;
    var res = Calendar.Events.list(CONFIG.CLASS_SCHEDULE_CALENDAR_ID, params);
    (res.items || []).forEach(function(ev) {
      try {
        Calendar.Events.patch({ guestsCanSeeOtherGuests: false, guestsCanInviteOthers: false }, CONFIG.CLASS_SCHEDULE_CALENDAR_ID, ev.id);
        patched++;
      } catch(e) { errors++; Logger.log('Patch error ' + ev.id + ': ' + e.message); }
    });
    pageToken = res.nextPageToken;
  } while (pageToken);
  Logger.log('Patched: ' + patched + ', Errors: ' + errors);
}

// Parses "YYYY-MM-DD" + "HH:00 AM/PM - HH:00 AM/PM" as local time in `timeZone` into [startMs, endMs] UTC.
function _slotStringToUtcMs(dateStr, slotStr, timeZone) {
  var di = slotStr.indexOf(' - ');
  if (di === -1) return null;
  var startStr = slotStr.substring(0, di).trim();
  var endStr   = slotStr.substring(di + 3).trim();
  function p12(ts) {
    var m = ts.match(/^(\d{1,2}):(\d{2})\s*(AM|PM)$/i);
    if (!m) return null;
    var h = parseInt(m[1]), mn = parseInt(m[2]), ap = m[3].toUpperCase();
    if (ap === 'PM' && h !== 12) h += 12;
    if (ap === 'AM' && h === 12) h = 0;
    return { h: h, m: mn };
  }
  var st = p12(startStr), et = p12(endStr);
  if (!st || !et) return null;
  var dp = dateStr.split('-');
  var yr = parseInt(dp[0]), mo = parseInt(dp[1]), dy = parseInt(dp[2]);
  var tzOffMin = Math.round(_tzOffsetHours(dateStr, timeZone || 'Europe/Berlin') * 60);
  var endDy = (et.h <= st.h && et.h < 12) ? dy + 1 : dy;
  return [
    Date.UTC(yr, mo - 1, dy,    st.h, st.m - tzOffMin, 0),
    Date.UTC(yr, mo - 1, endDy, et.h, et.m - tzOffMin, 0)
  ];
}
