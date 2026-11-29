// ============================================================
// LEARNER CALENDAR CLEAN-UP after a migration — old teacher's FUTURE classes, and old people still on the guest list
//
// The teacher sheet cannot be trusted for this: a teacher who left the company is no longer in it, but their classes are still on the
// calendar. So this works from the CALENDAR itself: it finds this learner's classes there (title contains "(<JLID>)" exactly) and
// shows who is on them. A person then ticks what to cancel and which guests to remove (manual form), or, for auto migration, the
// obvious case is handled: a class titled with a teacher code (TJL...) that is NOT the new teacher's.
//
// Hard rules:
//   1. Only classes that start strictly AFTER "now" are ever touched. A class that already started, is starting now, or happened is
//      never deleted or edited. A weekly series with past classes is cut with an end date just before its first future class (like
//      "delete this and following events"); a series that has not started is removed. Guest changes are made on future occurrences only.
//   2. Only this learner's classes: exact "(<JLID>)" in the title, so JL123C never matches JL123C2.
//   3. The new teacher's classes can never be cancelled, and the new teacher, the organizer, the event creator and the parents (contacts
//      on the deal) can never be removed as guests.
//   4. The server re-checks everything the screen sends; it never trusts the screen.
//   5. Afterwards it re-reads the calendars: nothing cancelled is left, no removed guest is left on a future class, and the last 90 days
//      of this learner's past classes are all still there. The result says plainly what was and was not done.
//   Calendar emails are off (sendUpdates none): the migration messages already tell parent and teachers.
// ============================================================

function _otcPad(n) { return ('0' + n).slice(-2); }

function _otcUntil(ms) {
  var d = new Date(ms);
  return d.getUTCFullYear() + _otcPad(d.getUTCMonth() + 1) + _otcPad(d.getUTCDate()) + 'T' + _otcPad(d.getUTCHours()) + _otcPad(d.getUTCMinutes()) + _otcPad(d.getUTCSeconds()) + 'Z';
}

// Same recurrence, but ending (UNTIL) instead of counting. Non-RRULE lines (EXDATE...) are kept.
function _otcRuleWithUntil(recurrence, untilMs) {
  return (recurrence || []).map(function(line) {
    if (!/^RRULE:/i.test(line)) return line;
    var parts = line.replace(/^RRULE:/i, '').split(';').filter(function(p) { return !/^(COUNT|UNTIL)=/i.test(p); });
    parts.push('UNTIL=' + _otcUntil(untilMs));
    return 'RRULE:' + parts.join(';');
  });
}

function _otcStartMs(ev) {
  return (ev && ev.start && ev.start.dateTime) ? new Date(ev.start.dateTime).getTime() : NaN; // all-day events are not classes
}

function _otcTitleHas(title, token) {
  token = String(token || '').trim().toLowerCase();
  return !!token && String(title || '').toLowerCase().indexOf('(' + token + ')') !== -1;
}

// "Aarav (JL123C2) : Jetlearn Coding Lesson (TJL1280)" -> "TJL1280" (the last teacher code in the title), or ''
function _otcCodeInTitle(title) {
  var m = String(title || '').match(/\((TJL\d+)\)/gi);
  return m && m.length ? m[m.length - 1].replace(/[()]/g, '') : '';
}

function _otcGuests(ev) { return (ev.attendees || []).map(function(a) { return String(a.email || '').toLowerCase(); }); }

function _otcHasNew(ev, ctx) {
  return (ctx.newEmail && _otcGuests(ev).indexOf(ctx.newEmail) !== -1) || _otcTitleHas(ev.summary, ctx.newId);
}

// Any event of this learner on the class-schedule calendar (used to show the review screen).
function _otcMatchLearner(ev, ctx) { return _otcTitleHas(ev.summary, ctx.jlid); }

// The obvious old-teacher class: this learner's, not the new teacher's, and either the old teacher is on it (email / code, when we know
// them) or its title carries a teacher code that is not the new teacher's (works for a teacher who is no longer in the sheet).
function _otcMatchMaster(ev, ctx) {
  if (!_otcTitleHas(ev.summary, ctx.jlid) || _otcHasNew(ev, ctx)) return false;
  var code = _otcCodeInTitle(ev.summary).toLowerCase();
  var oldKnown = (ctx.oldEmail && _otcGuests(ev).indexOf(ctx.oldEmail) !== -1) || _otcTitleHas(ev.summary, ctx.oldId);
  return !!oldKnown || (!!code && code !== String(ctx.newId || '').toLowerCase());
}

// The old teacher's OWN calendar: this learner's events that are not the new teacher's.
function _otcMatchOwn(ev, ctx) {
  return _otcTitleHas(ev.summary, ctx.jlid) && !_otcHasNew(ev, ctx);
}

function _otcAttendeeList(a) {
  return (a || []).map(function(x) { return { email: String(x.email || '').toLowerCase(), responseStatus: x.responseStatus || '', organizer: !!x.organizer, self: !!x.self }; });
}

function _otcFutureInstances(calId, eventId, nowMs) {
  var out = [], token = '', guard = 0;
  do {
    var args = { timeMin: new Date(nowMs).toISOString(), maxResults: 250, showDeleted: false };
    if (token) args.pageToken = token;
    var r = Calendar.Events.instances(calId, eventId, args);
    (r.items || []).forEach(function(i) {
      var s = _otcStartMs(i);
      if (i.status !== 'cancelled' && !isNaN(s) && s > nowMs) out.push({ id: i.id, startMs: s, start: i.start.dateTime, attendees: i.attendees || [] });
    });
    token = r.nextPageToken || '';
  } while (token && ++guard < 8);
  out.sort(function(a, b) { return a.startMs - b.startMs; });
  return out;
}

// Everything on one calendar that matches. Read-only.
function _otcCollect(calId, jlid, nowMs, matchFn) {
  var items = [], token = '', guard = 0, seenSeries = {};
  do {
    var args = { q: jlid, showDeleted: false, singleEvents: false, maxResults: 250, timeMin: new Date(nowMs).toISOString() };
    if (token) args.pageToken = token;
    var list = Calendar.Events.list(calId, args);
    (list.items || []).forEach(function(ev) {
      if (ev.status === 'cancelled' || !matchFn(ev)) return;
      var base = { calendarId: calId, eventId: ev.id, title: ev.summary || '', attendees: _otcAttendeeList(ev.attendees), rawAttendees: ev.attendees || [],
        organizerEmail: String((ev.organizer && ev.organizer.email) || '').toLowerCase(), creatorEmail: String((ev.creator && ev.creator.email) || '').toLowerCase(), summaryRaw: ev.summary || '' };
      if (ev.recurrence && ev.recurrence.length) {
        var fut = _otcFutureInstances(calId, ev.id, nowMs);
        if (!fut.length) return;
        var masterStart = _otcStartMs(ev);
        var whole = !isNaN(masterStart) && masterStart > nowMs && masterStart >= fut[0].startMs - 1000;
        seenSeries[ev.id] = true;
        items.push(Object.assign(base, { kind: 'series', action: whole ? 'remove' : 'truncate', recurrence: ev.recurrence, firstMs: fut[0].startMs, lastMs: fut[fut.length - 1].startMs,
          untilMs: fut[0].startMs - 1000, masterStartMs: masterStart, futureCount: fut.length, futureIds: fut.map(function(f) { return f.id; }), futureInstances: fut }));
      } else {
        var s = _otcStartMs(ev);
        if (isNaN(s) || s <= nowMs) return;
        items.push(Object.assign(base, { kind: 'single', action: 'remove', recurringId: ev.recurringEventId || '', firstMs: s, lastMs: s, futureCount: 1, futureIds: [ev.id],
          futureInstances: [{ id: ev.id, startMs: s, start: ev.start.dateTime, attendees: ev.attendees || [] }] }));
      }
    });
    token = list.nextPageToken || '';
  } while (token && ++guard < 8);
  // a modified instance of a collected series is already covered by the series
  return items.filter(function(it) { return !(it.kind === 'single' && it.recurringId && seenSeries[it.recurringId]); });
}

// This learner's recent PAST classes on the calendar (ids), to prove afterwards that none disappeared.
function _otcPastIds(calId, jlid, nowMs, matchFn) {
  var ids = {}, token = '', guard = 0;
  do {
    var args = { q: jlid, showDeleted: false, singleEvents: true, maxResults: 250, timeMin: new Date(nowMs - 90 * 86400000).toISOString(), timeMax: new Date(nowMs).toISOString() };
    if (token) args.pageToken = token;
    var list = Calendar.Events.list(calId, args);
    (list.items || []).forEach(function(ev) {
      var s = _otcStartMs(ev);
      if (ev.status !== 'cancelled' && !isNaN(s) && s <= nowMs && matchFn(ev)) ids[ev.id] = true;
    });
    token = list.nextPageToken || '';
  } while (token && ++guard < 8);
  return ids;
}

// Cancels one planned item. The guards are the last line of defence: they refuse anything that is not strictly in the future.
function _otcApply(item, nowMs) {
  if (!(item.firstMs > nowMs)) throw new Error('refused: a class in the past');
  if (item.kind === 'series' && item.action === 'truncate') {
    if (!(item.untilMs < item.firstMs)) throw new Error('refused: the end date would reach a future class');
    Calendar.Events.patch({ recurrence: _otcRuleWithUntil(item.recurrence, item.untilMs) }, item.calendarId, item.eventId, { sendUpdates: 'none' });
    return;
  }
  if (item.kind === 'series' && !(item.masterStartMs > nowMs)) throw new Error('refused: the series already has past classes');
  Calendar.Events.remove(item.calendarId, item.eventId, { sendUpdates: 'none' });
}

// Takes guests off FUTURE occurrences only. emailsLower = emails to remove.
function _otcRemoveGuests(item, emailsLower, nowMs) {
  var drop = function(list) { return (list || []).filter(function(a) { return emailsLower.indexOf(String(a.email || '').toLowerCase()) === -1; }); };
  var done = 0;
  if (item.kind === 'series' && item.masterStartMs > nowMs) {
    // the whole series is in the future: one change on the series
    Calendar.Events.patch({ attendees: drop(item.rawAttendees) }, item.calendarId, item.eventId, { sendUpdates: 'none' });
    return item.futureCount;
  }
  (item.futureInstances || []).forEach(function(inst) {
    if (!(inst.startMs > nowMs)) throw new Error('refused: a class in the past');
    Calendar.Events.patch({ attendees: drop(inst.attendees) }, item.calendarId, inst.id, { sendUpdates: 'none' });
    done++;
  });
  return done;
}

function _otcDescribe(item, label) {
  var f = function(ms) { return Utilities.formatDate(new Date(ms), 'Europe/Paris', 'EEE d MMM yyyy HH:mm') + ' CET'; };
  return { calendar: label, title: item.title, action: item.action === 'truncate' ? 'Stop the series after today (past classes stay)' : (item.kind === 'series' ? 'Remove the whole series (it had not started)' : 'Remove 1 class'),
    futureCount: item.futureCount, first: f(item.firstMs), last: f(item.lastMs) };
}

function _otcStrip(n) { return String(n || '').replace(/^TJL\d+\s*-\s*/i, '').trim(); }

// On another person's calendar an event organized elsewhere is only an INVITATION copy of the class (the real class lives on the class
// schedule calendar). We cannot edit it there, and we do not need to: cancelling the real class removes the copy by itself.
function _otcIsCopy(it, t) { return !t.master && !!it.organizerEmail && it.organizerEmail !== String(t.calId).toLowerCase(); }

function _otcFriendlyError(e, label) {
  var m = String((e && e.message) || e);
  if (/forbidden|\b403\b|insufficient|not have (the )?permission/i.test(m)) {
    var who = '';
    try { who = Session.getEffectiveUser().getEmail(); } catch (x) {}
    return label + ': the app is not allowed to change this calendar' + (who ? ' (it runs as ' + who + ')' : '') + '. Ask the calendar\u2019s owner to share it with that account with "Make changes to events", or delete the class there by hand.';
  }
  return label + ': ' + m;
}

function _otcContext(jlid, oldTeacher, newTeacher) {
  var out = { jlid: String(jlid || '').trim(), oldTeacher: _otcStrip(oldTeacher), newTeacher: _otcStrip(newTeacher), oldInfo: {}, newInfo: {} };
  try { if (out.oldTeacher) out.oldInfo = _lookupTeacherCalendarInfo(out.oldTeacher) || {}; } catch (e) {}
  try { if (out.newTeacher) out.newInfo = _lookupTeacherCalendarInfo(out.newTeacher) || {}; } catch (e2) {}
  out.oldEmail = (out.oldInfo.email || '').toLowerCase(); out.oldId = out.oldInfo.teacherId || '';
  out.newEmail = (out.newInfo.email || '').toLowerCase(); out.newId = out.newInfo.teacherId || '';
  return out;
}

// Guests on the learner's remaining classes that nobody has said are fine (for the note: "check these").
function _otcUnrecognisedGuests(items, ctx, knownEmails) {
  var known = {}; (knownEmails || []).forEach(function(e) { known[String(e).toLowerCase()] = true; });
  if (ctx.newEmail) known[ctx.newEmail] = true;
  var seen = {}, out = [];
  items.forEach(function(it) {
    it.attendees.forEach(function(a) {
      if (!a.email || known[a.email] || a.organizer || a.email === it.organizerEmail || a.email === it.creatorEmail || seen[a.email]) return;
      seen[a.email] = true; out.push(a.email);
    });
  });
  return out;
}

// ───────────────────────── AUTO MIGRATION: the obvious case, no questions asked ─────────────────────────
function cancelOldTeacherFutureClasses(jlid, oldTeacher, newTeacher, opts) {
  opts = opts || {};
  var nowMs = opts.nowMs || new Date().getTime();
  var out = { success: false, dryRun: !!opts.dryRun, jlid: String(jlid || '').trim(), oldTeacher: '', newTeacher: '', items: [], totalFuture: 0, removed: 0, remaining: 0, pastIntact: true, errors: [], guestsToCheck: [], message: '' };
  try {
    var ctx = _otcContext(jlid, oldTeacher, newTeacher);
    out.oldTeacher = ctx.oldTeacher; out.newTeacher = ctx.newTeacher;
    if (!/^JL\d+[A-Za-z0-9]*$/i.test(out.jlid)) { out.message = 'No valid learner ID.'; return out; }
    if (!ctx.newTeacher) { out.message = 'The new teacher is not known, so it is not safe to tell the two teachers apart.'; return out; }
    if (!ctx.newEmail && !ctx.newId) { out.message = 'The new teacher (' + ctx.newTeacher + ') has no email or teacher code in the teacher sheet, so their classes cannot be told apart from the old teacher’s. Use the calendar review instead.'; return out; }
    if (ctx.oldTeacher && ctx.oldTeacher.toLowerCase() === ctx.newTeacher.toLowerCase()) { out.success = true; out.skipped = true; out.message = 'The old and new teacher are the same person, so nothing was cancelled.'; return out; }

    var targets = [{ label: 'Class schedule calendar', calId: CONFIG.CLASS_SCHEDULE_CALENDAR_ID, master: true, match: function(ev) { return _otcMatchMaster(ev, ctx); }, all: function(ev) { return _otcMatchLearner(ev, ctx); } }];
    if (ctx.oldInfo.calendarId && ctx.oldInfo.calendarId !== CONFIG.CLASS_SCHEDULE_CALENDAR_ID) {
      targets.push({ label: "Old teacher's own calendar", calId: ctx.oldInfo.calendarId, match: function(ev) { return _otcMatchOwn(ev, ctx); }, all: function(ev) { return _otcMatchLearner(ev, ctx); } });
    }

    var plans = [];
    targets.forEach(function(t) {
      try {
        var items = _otcCollect(t.calId, out.jlid, nowMs, t.match);
        var copies = items.filter(function(i) { return _otcIsCopy(i, t); });
        items = items.filter(function(i) { return !_otcIsCopy(i, t); });
        out.copiesSeen = (out.copiesSeen || 0) + copies.length;
        plans.push({ t: t, items: items, past: opts.dryRun ? null : _otcPastIds(t.calId, out.jlid, nowMs, t.match) });
        items.forEach(function(it) { out.items.push(_otcDescribe(it, t.label)); out.totalFuture += it.futureCount; });
      } catch (ce) { out.errors.push(t.label + ': could not read the calendar (' + ce.message + ')'); }
    });
    if (out.errors.length) { out.message = 'Could not read every calendar, so nothing was cancelled: ' + out.errors.join('; '); return out; }

    // other future classes of this learner that were NOT cancelled, and any unexpected guests on them: listed for a person to look at
    try {
      var master = targets[0];
      var rest = _otcCollect(master.calId, out.jlid, nowMs, master.all).filter(function(it) { return !plans[0].items.some(function(p) { return p.eventId === it.eventId; }); });
      var parents = []; try { parents = (getWatiContactsForJlid(out.jlid) || {}).emails || []; } catch (pe) {}
      out.guestsToCheck = _otcUnrecognisedGuests(rest, ctx, parents.concat([(CONFIG.EMAIL && CONFIG.EMAIL.FROM) || '']));
      out.otherFuture = rest.length;
    } catch (re) { Logger.log('[otc] leftover scan: ' + re.message); }

    if (!out.totalFuture) { out.success = true; out.message = 'No future class of an old teacher was found on the calendar for this learner. Nothing to cancel.'; out.none = true; return out; }
    if (opts.maxClasses && out.totalFuture > opts.maxClasses) { out.message = out.totalFuture + ' future classes match, more than the safe limit of ' + opts.maxClasses + '. Nothing was cancelled; check them by hand.'; out.tooMany = true; return out; }
    if (opts.dryRun) { out.success = true; out.message = out.totalFuture + ' future class(es) would be cancelled. Past classes are never touched.'; return out; }

    plans.forEach(function(p) {
      p.items.forEach(function(it) {
        try { _otcApply(it, nowMs); out.removed += it.futureCount; }
        catch (ae) { out.errors.push(_otcFriendlyError(ae, p.t.label + ' "' + it.title + '"')); }
      });
    });
    _otcVerify(plans, out, nowMs);

    out.success = out.errors.length === 0 && out.remaining === 0 && out.pastIntact;
    out.message = out.success
      ? 'Cancelled ' + out.removed + ' future class(es) of the old teacher. Checked afterwards: none left, past classes untouched.'
      : 'NOT fully done: ' + (out.errors.length ? out.errors.join('; ') + '. ' : '') + (out.remaining ? out.remaining + ' future class(es) are still on the calendar. ' : '') + (out.pastIntact ? '' : 'A past class could not be found afterwards - check the calendar now.');
    if (opts.log !== false) {
      try { logAction('Old Teacher Classes Cancelled', out.jlid, opts.learner || '', out.oldTeacher, out.newTeacher, '', out.success ? 'Success' : 'Partial Success', out.message, '', opts.performedBy || ''); } catch (le) {}
    }
    return out;
  } catch (e) {
    Logger.log('[cancelOldTeacherFutureClasses] ' + e.message);
    out.errors.push(e.message);
    out.message = 'Could not cancel: ' + e.message;
    return out;
  }
}

// Shared check: no collected item is left in the future (leftovers are removed one by one, still strictly future), and no past class went missing.
function _otcVerify(plans, out, nowMs) {
  plans.forEach(function(p) {
    var left = _otcCollect(p.t.calId, out.jlid, nowMs, p.t.match).filter(function(it) { return !_otcIsCopy(it, p.t); });
    left.forEach(function(it) {
      var ids = it.kind === 'series' ? it.futureIds : [it.eventId];
      ids.forEach(function(id) { try { Calendar.Events.remove(p.t.calId, id, { sendUpdates: 'none' }); } catch (re) { /* checked below */ } });
    });
    _otcCollect(p.t.calId, out.jlid, nowMs, p.t.match).forEach(function(it) { if (_otcIsCopy(it, p.t)) out.pendingCopies = (out.pendingCopies || 0) + it.futureCount; else out.remaining += it.futureCount; });
    var pastNow = _otcPastIds(p.t.calId, out.jlid, nowMs, p.t.match);
    Object.keys(p.past || {}).forEach(function(id) { if (!pastNow[id]) out.pastIntact = false; });
  });
}

// ───────────────────────── MANUAL: look at the calendar, tick what goes ─────────────────────────
function _otcReviewTargets(ctx, extraCalendarId) {
  var all = function(ev) { return _otcMatchLearner(ev, ctx); };
  var t = [{ label: 'Class schedule calendar', calId: CONFIG.CLASS_SCHEDULE_CALENDAR_ID, auto: function(ev) { return _otcMatchMaster(ev, ctx); }, all: all, master: true }];
  var own = String(extraCalendarId || '').trim() || ctx.oldInfo.calendarId || '';
  if (own && own !== CONFIG.CLASS_SCHEDULE_CALENDAR_ID) t.push({ label: 'Calendar of ' + own, calId: own, auto: function(ev) { return _otcMatchOwn(ev, ctx); }, all: all, master: false });
  return t;
}

// Everything on the calendar for this learner from now on, with who is on it. Read-only.
function reviewLearnerCalendar(jlid, newTeacher, oldTeacher, extraCalendarId) {
  var out = { success: false, jlid: String(jlid || '').trim(), newTeacher: _otcStrip(newTeacher), oldTeacher: _otcStrip(oldTeacher), events: [], errors: [], message: '' };
  try {
    var nowMs = new Date().getTime();
    if (!/^JL\d+[A-Za-z0-9]*$/i.test(out.jlid)) { out.message = 'No valid learner ID.'; return out; }
    var ctx = _otcContext(jlid, oldTeacher, newTeacher);
    if (!ctx.newTeacher) { out.message = 'Select the new teacher first, so their classes are protected.'; return out; }
    if (!ctx.newEmail && !ctx.newId) { out.message = 'The new teacher (' + ctx.newTeacher + ') has no email or teacher code in the teacher sheet, so their classes cannot be recognised. Fix that first.'; return out; }
    var parents = []; try { parents = ((getWatiContactsForJlid(out.jlid) || {}).emails || []).map(function(e) { return String(e).toLowerCase(); }); } catch (pe) {}
    out.newTeacherEmail = ctx.newEmail; out.parentEmails = parents;
    _otcReviewTargets(ctx, extraCalendarId).forEach(function(t) {
      try {
        _otcCollect(t.calId, out.jlid, nowMs, t.all).forEach(function(it) {
          var hasNew = _otcHasNew({ summary: it.summaryRaw, attendees: it.rawAttendees }, ctx);
          out.events.push({
            key: t.calId + '|' + it.eventId, calendarId: t.calId, calendar: t.label, title: it.title, kind: it.kind, futureCount: it.futureCount,
            desc: _otcDescribe(it, t.label), hasNewTeacher: hasNew, isCopy: _otcIsCopy(it, t), organizer: it.organizerEmail,
            defaultCancel: !_otcIsCopy(it, t) && !hasNew && t.auto({ summary: it.summaryRaw, attendees: it.rawAttendees }),
            attendees: it.attendees.map(function(a) {
              var role = a.email === ctx.newEmail ? 'new teacher' : (a.organizer || a.email === it.organizerEmail) ? 'organizer' : a.email === it.creatorEmail ? 'creator' : parents.indexOf(a.email) !== -1 ? 'parent' : a.email === t.calId.toLowerCase() ? 'calendar owner' : 'other';
              return { email: a.email, role: role, status: a.responseStatus, protectedGuest: role !== 'other' };
            })
          });
        });
      } catch (ce) { out.errors.push(t.label + ': ' + ce.message); }
    });
    out.success = out.errors.length === 0 || out.events.length > 0;
    out.message = out.events.length ? out.events.length + ' event(s) of this learner on the calendar from now on.' : 'No future class of this learner is on the calendar.';
    return out;
  } catch (e) {
    Logger.log('[reviewLearnerCalendar] ' + e.message);
    out.message = e.message;
    return out;
  }
}

// selection = { cancel: ['cal|eventId', ...], removeGuests: [{ key: 'cal|eventId', emails: [...] }], extraCalendarId }
// Re-reads the calendar itself and refuses anything unsafe, whatever the screen sent.
function applyLearnerCalendarCleanup(jlid, newTeacher, oldTeacher, selection, performedBy, learner, nowOverride) {
  var out = { success: false, jlid: String(jlid || '').trim(), cancelled: [], guestsRemoved: [], skipped: [], errors: [], removed: 0, remaining: 0, pastIntact: true, message: '' };
  try {
    var nowMs = nowOverride || new Date().getTime();
    selection = selection || {};
    if (!/^JL\d+[A-Za-z0-9]*$/i.test(out.jlid)) { out.message = 'No valid learner ID.'; return out; }
    var ctx = _otcContext(jlid, oldTeacher, newTeacher);
    if (!ctx.newTeacher || (!ctx.newEmail && !ctx.newId)) { out.message = 'The new teacher cannot be recognised, so nothing was changed.'; return out; }
    var parents = []; try { parents = ((getWatiContactsForJlid(out.jlid) || {}).emails || []).map(function(e) { return String(e).toLowerCase(); }); } catch (pe) {}

    var targets = _otcReviewTargets(ctx, selection.extraCalendarId);
    var byKey = {}, plans = [], copyKeys = {}, copyItems = [];
    out.copies = []; out.pendingCopies = 0;
    targets.forEach(function(t) {
      var items = _otcCollect(t.calId, out.jlid, nowMs, t.all);
      items.forEach(function(it) { it.__t = t; it.__copy = _otcIsCopy(it, t); byKey[t.calId + '|' + it.eventId] = it; });
      plans.push({ t: { label: t.label, calId: t.calId, match: t.all }, items: items, past: _otcPastIds(t.calId, out.jlid, nowMs, t.all) });
    });

    var cancelKeys = (selection.cancel || []).filter(function(k, i, a) { return a.indexOf(k) === i; });
    var cancelSet = {};
    var toCancel = [];
    cancelKeys.forEach(function(k) {
      var it = byKey[k];
      if (!it) { out.skipped.push('A selected class is no longer on the calendar (' + k + ')'); return; }
      if (_otcHasNew({ summary: it.summaryRaw, attendees: it.rawAttendees }, ctx)) { out.skipped.push('"' + it.title + '" belongs to the new teacher, so it was not cancelled'); return; }
      if (it.__copy) { copyKeys[k] = true; copyItems.push(it); return; }
      cancelSet[k] = true; toCancel.push(it);
    });
    var guestOps = [];
    (selection.removeGuests || []).forEach(function(g) {
      var it = byKey[g.key];
      if (!it) { out.skipped.push('A class selected for guest removal is no longer on the calendar'); return; }
      if (cancelSet[g.key] || copyKeys[g.key]) return; // the whole class is going anyway
      if (it.__copy) { out.skipped.push('Guests on "' + it.title + '" were not changed: it is only a copy of a class organized by ' + (it.organizerEmail || 'another calendar')); return; }
      var ok = [];
      (g.emails || []).forEach(function(raw) {
        var e = String(raw || '').toLowerCase().trim();
        var why = !e ? 'empty' : e === ctx.newEmail ? 'is the new teacher' : (e === it.organizerEmail || e === it.creatorEmail) ? 'is the organizer of the class'
          : parents.indexOf(e) !== -1 ? 'is a parent contact on the deal' : e === it.calendarId.toLowerCase() ? 'owns this calendar' : !it.attendees.some(function(a) { return a.email === e; }) ? 'is not on this class' : '';
        if (why) out.skipped.push(e + ' was not removed from "' + it.title + '": ' + why); else ok.push(e);
      });
      if (ok.length) guestOps.push({ item: it, emails: ok });
    });

    var total = 0; toCancel.forEach(function(it) { total += it.futureCount; }); guestOps.forEach(function(g) { total += g.item.futureCount; });
    if (total > 300) { out.message = 'This would change ' + total + ' classes, more than the safe limit of 300. Nothing was changed.'; return out; }
    if (!toCancel.length && !guestOps.length) {
      out.success = true; out.nothing = true;
      out.message = copyItems.length ? 'Only copies of a class were selected. Cancel the real class on the class schedule calendar instead; the copies go away by themselves.' : 'Nothing was selected, so nothing was changed.';
      copyItems.forEach(function(it) { out.copies.push({ calendar: it.__t.label, title: it.title, futureCount: it.futureCount, handled: false }); });
      return out;
    }

    toCancel.forEach(function(it) {
      try { _otcApply(it, nowMs); out.removed += it.futureCount; out.cancelled.push(_otcDescribe(it, it.__t.label)); }
      catch (ae) { out.errors.push(_otcFriendlyError(ae, it.__t.label + ' "' + it.title + '"')); }
    });
    copyItems.forEach(function(it) {
      var covered = out.cancelled.some(function(c) { return c.title === it.title; });
      out.copies.push({ calendar: it.__t.label, title: it.title, futureCount: it.futureCount, handled: covered });
      if (!covered) out.skipped.push('"' + it.title + '" on ' + it.__t.label + ' is only a copy of a class organized by ' + (it.organizerEmail || 'another calendar') + ', so it was not changed. Cancel the real class there.');
    });
    guestOps.forEach(function(g) {
      try { var n = _otcRemoveGuests(g.item, g.emails, nowMs); out.guestsRemoved.push({ title: g.item.title, emails: g.emails, occurrences: n }); }
      catch (ge) { out.errors.push(_otcFriendlyError(ge, 'Guests on "' + g.item.title + '"')); }
    });

    // verify: cancelled classes gone, removed guests gone from every future class, nothing in the past lost
    plans.forEach(function(p) {
      var left = _otcCollect(p.t.calId, out.jlid, nowMs, p.t.match);
      left.forEach(function(it) {
        var key = p.t.calId + '|' + it.eventId;
        if (copyKeys[key]) { out.pendingCopies += it.futureCount; return; }
        if (cancelSet[key]) {
          out.remaining += it.futureCount;
          return;
        }
        guestOps.filter(function(g) { return g.item.eventId === it.eventId && g.item.calendarId === it.calendarId; }).forEach(function(g) {
          (it.futureInstances || []).forEach(function(inst) {
            (inst.attendees || []).forEach(function(a) { if (g.emails.indexOf(String(a.email || '').toLowerCase()) !== -1) out.remaining++; });
          });
        });
      });
      var pastNow = _otcPastIds(p.t.calId, out.jlid, nowMs, p.t.match);
      Object.keys(p.past || {}).forEach(function(id) { if (!pastNow[id]) out.pastIntact = false; });
    });

    out.success = out.errors.length === 0 && out.remaining === 0 && out.pastIntact;
    out.message = out.success
      ? 'Done and checked: ' + out.cancelled.length + ' class series/classes cancelled (' + out.removed + ' future class(es)), guests removed on ' + out.guestsRemoved.length + ' class(es). Nothing left behind, past classes untouched.'
      : 'NOT fully done: ' + (out.errors.length ? out.errors.join('; ') + '. ' : '') + (out.remaining ? out.remaining + ' item(s) still need attention on the calendar. ' : '') + (out.pastIntact ? '' : 'A past class could not be found afterwards - check the calendar now.');
    if (out.pendingCopies) out.message += ' ' + out.pendingCopies + ' invitation cop' + (out.pendingCopies === 1 ? 'y' : 'ies') + ' on other calendars still show until Google syncs (usually a few minutes); nothing more to do for those.';
    try { logAction('Learner Calendar Cleaned', out.jlid, learner || '', ctx.oldTeacher, ctx.newTeacher, '', out.success ? 'Success' : 'Partial Success',
      out.message + (out.guestsRemoved.length ? ' Guests removed: ' + out.guestsRemoved.map(function(g) { return g.emails.join(', '); }).join('; ') : ''), '', performedBy || ''); } catch (le) {}
    return out;
  } catch (e) {
    Logger.log('[applyLearnerCalendarCleanup] ' + e.message);
    out.errors.push(e.message);
    out.message = 'Could not clean the calendar: ' + e.message;
    return out;
  }
}

// One block for the ticket note.
function _otcNote(res) {
  if (!res) return '';
  var guests = (res.guestsToCheck && res.guestsToCheck.length) ? '\n  ⚠ Please check these guests on the learner’s remaining classes: ' + res.guestsToCheck.join(', ') : '';
  var other = res.otherFuture ? '\n  ' + res.otherFuture + ' other future event(s) of this learner were left untouched (the new teacher’s classes).' : '';
  if (res.skipped || res.none) return '➖ Old teacher classes: ' + res.message + other + guests;
  return (res.success ? '✅ ' : '❌ ') + 'Old teacher classes: ' + res.message
    + (res.items && res.items.length ? '\n' + res.items.map(function(i) { return '  - ' + i.calendar + ': ' + i.title + ' (' + i.futureCount + ' from ' + i.first + ' to ' + i.last + ')'; }).join('\n') : '')
    + other + guests;
}
