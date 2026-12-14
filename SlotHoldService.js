// Slot holds: keeps a teacher's weekly slot "Reserved" while a parent decides, so other teams do not take it.
// A hold is an ordinary reservation in the Class Booking Log (so booking the real classes removes it) plus an expiry.
var HOLD_HOURS = 48, HOLD_WEEKS = 4, HOLD_PREFIX = 'SLOT_HOLD_';

function _holdCet(ms, fmt) { return Utilities.formatDate(new Date(ms), 'Europe/Paris', fmt); }

// slots: [{ day: 'Monday', time: '17:00' }] in CET
function holdSlots(jlid, learnerName, teacherName, slots, course, who) {
  var lock = LockService.getScriptLock();
  try {
    jlid = String(jlid || '').trim();
    if (!jlid || !teacherName || !slots || !slots.length) return { success: false, message: 'Learner, teacher and time are needed.' };
    lock.waitLock(30000);                       // two people must not hold the same slot
    releaseExpiredHolds();
    var info = _lookupTeacherCalendarInfo(teacherName);
    if (!info.calendarId) return { success: false, message: 'No calendar found for ' + teacherName + '.' };
    var wanted = slots.map(function(s) {
      var o = _triOccurrence(s.day, s.time, 'Europe/Paris');
      if (!o) throw new Error('Time not understood: ' + s.day + ' ' + s.time);
      return { day: s.day, time: s.time, startMs: o.startMs };
    });
    var from = Math.min.apply(null, wanted.map(function(w) { return w.startMs; }));
    var to = Math.max.apply(null, wanted.map(function(w) { return w.startMs; })) + HOLD_WEEKS * 7 * 86400000;
    var events = _shareEvents(info.calendarId, from, to)
      .concat(_shareEvents(CONFIG.CLASS_SCHEDULE_CALENDAR_ID, from, to, info.email || info.calendarId));
    var hours = {};
    wanted.forEach(function(w) { hours[_holdCet(w.startMs, 'EEEE H')] = true; });
    var clash = events.filter(function(e) {
      if (/availability\s*hour/i.test(e.summary || '') || e.transparency === 'transparent') return false;
      if (String(e.summary || '').toUpperCase().indexOf(jlid.toUpperCase()) > -1) return false;   // this learner's own
      return _shareHours(e).some(function(k) { return hours[k]; });
    })[0];
    if (clash) return { success: false, message: 'Not free any more: ' + _holdCet(new Date(clash.start.dateTime).getTime(), 'EEE d MMM HH:mm') + ' ' + (clash.summary || 'busy') };

    var id = new Date().getTime().toString(36);
    var requested = wanted.map(function(w) {
      return { date: _holdCet(w.startMs, 'yyyy-MM-dd'), slot: _holdCet(w.startMs, 'hh:mm a') + ' - ' + _holdCet(w.startMs + 3600000, 'hh:mm a') };
    });
    var res = reserveCalendarSlot(jlid, learnerName, teacherName, info.calendarId, info.email, requested, course || '',
      'Hold ' + id + (who ? ' · ' + who : ''), info.teacherId, 'Europe/Paris', HOLD_WEEKS * requested.length);
    if (!res.success) return res;
    var hold = { id: id, jlid: jlid, teacher: teacherName, slots: slots, who: who || '', expires: new Date().getTime() + HOLD_HOURS * 3600000 };
    PropertiesService.getScriptProperties().setProperty(HOLD_PREFIX + id, JSON.stringify(hold));
    _holdTimer();
    return { success: true, hold: hold, message: 'Held for ' + HOLD_HOURS + ' hours.' };
  } catch (e) {
    Logger.log('[holdSlots] ' + e.message);
    return { success: false, message: e.message };
  } finally {
    try { lock.releaseLock(); } catch (le) {}
  }
}

function _holdAll() {
  var all = PropertiesService.getScriptProperties().getProperties(), out = [];
  Object.keys(all).forEach(function(k) {
    if (k.indexOf(HOLD_PREFIX) === 0) try { out.push(JSON.parse(all[k])); } catch (e) {}
  });
  return out;
}

// Holds still running, for one learner
function getSlotHolds(jlid) {
  var key = String(jlid || '').trim().toUpperCase(), now = new Date().getTime();
  return { success: true, holds: _holdAll().filter(function(h) { return h.expires > now && String(h.jlid).toUpperCase() === key; }) };
}

function releaseSlotHold(id) {
  try {
    var props = PropertiesService.getScriptProperties(), raw = props.getProperty(HOLD_PREFIX + id);
    if (!raw) return { success: true };
    var hold = JSON.parse(raw), log = getBookingLogForJlid(hold.jlid);
    if (!log.success) return log;
    var rows = log.rows.filter(function(r) { return r.status === 'Active' && String(r.performedBy).indexOf('Hold ' + id) === 0; });
    for (var i = 0; i < rows.length; i++) {
      var c = cancelBookedClasses(rows[i].rowIndex);
      if (!c.success || c.failed) return { success: false, message: c.message || 'Some calendar entries could not be removed. Remove them in Manage Bookings.' };
    }
    props.deleteProperty(HOLD_PREFIX + id);
    return { success: true };
  } catch (e) {
    Logger.log('[releaseSlotHold] ' + e.message);
    return { success: false, message: e.message };
  }
}

// Runs every hour, and before any new hold
function releaseExpiredHolds() {
  var now = new Date().getTime();
  _holdAll().filter(function(h) { return h.expires <= now; }).forEach(function(h) { releaseSlotHold(h.id); });
}

function _holdTimer() {
  try {
    var there = ScriptApp.getProjectTriggers().some(function(t) { return t.getHandlerFunction() === 'releaseExpiredHolds'; });
    if (!there) ScriptApp.newTrigger('releaseExpiredHolds').timeBased().everyHours(1).create();
  } catch (e) { Logger.log('[holdTimer] ' + e.message); }
}
