// Compares a migration ticket's class day/time (CET) with what is really on the class calendar.
// A slot counts as regular only when it appears at least CT_MIN times, so one-off makeup classes are ignored.
// Checking is read only. applyClassTimeFromCalendar writes the two ticket fields and a note, only when a person asks.
var CT_MIN = 3, CT_PAST_DAYS = 42, CT_AHEAD_DAYS = 28;
var CT_DAYS = ['Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday', 'Sunday'];

// "5_pm", "5 PM", "5:00 PM", "12 am" -> "17:00"
function _ctTime24(value) {
  var m = String(value || '').replace(/_/g, ' ').trim().match(/^(\d{1,2})(?::(\d{2}))?\s*(am|pm)?/i);
  if (!m) return '';
  var h = parseInt(m[1], 10);
  if (m[3]) h = (h % 12) + (m[3].toLowerCase() === 'pm' ? 12 : 0);
  return ('0' + h).slice(-2) + ':' + (m[2] || '00');
}

// "17:00" -> the exact option of regular_class_time__in_cet_ ('' when the time is not on a quarter hour)
function _ctHubSpotTime(t24) {
  var h = parseInt(t24.slice(0, 2), 10), m = t24.slice(3, 5);
  if (['00', '15', '30', '45'].indexOf(m) < 0) return '';
  var h12 = h % 12 || 12, ap = h < 12 ? 'AM' : 'PM';
  if (m === '00' && h < 3) ap = 'am';   // HubSpot spells "12 am", "1 am", "2 am" in lower case
  return h12 + (m === '00' ? '' : ':' + m) + ' ' + ap;
}

function _ctLabel(s) { return s.day + ' ' + (_ctHubSpotTime(s.time) || s.time).toUpperCase() + ' CET'; }

// events: [{ start: ms }] -> which weekly slots are regular, preferring what is booked ahead
function _ctRegularSlots(starts, nowMs, dayTimeOf) {
  var seen = {}, map = {};
  starts.forEach(function(ms) {
    if (seen[ms]) return;          // the same class copied twice counts once
    seen[ms] = true;
    var dt = dayTimeOf(ms), key = dt.day + '|' + dt.time;
    var s = map[key] || (map[key] = { day: dt.day, time: dt.time, past: 0, ahead: 0 });
    if (ms < nowMs) s.past++; else s.ahead++;
  });
  var all = Object.keys(map).map(function(k) { return map[k]; });
  var ahead = all.filter(function(s) { return s.ahead >= CT_MIN; });
  var regular = ahead;
  if (!ahead.length) {
    // nothing is booked often enough ahead: trust the past only if the upcoming bookings do not contradict it
    var past = all.filter(function(s) { return s.past >= CT_MIN; });
    var contradicted = all.some(function(s) { return s.ahead > 0 && s.past < CT_MIN; });
    regular = contradicted ? [] : past;
  }
  regular.forEach(function(s) { s.count = s.past + s.ahead; });
  regular.sort(function(a, b) { return b.count - a.count || CT_DAYS.indexOf(a.day) - CT_DAYS.indexOf(b.day); });
  return regular;
}

function _ctCalendarStarts(jlid, nowMs) {
  var starts = [], token = null, pages = 0, tag = '(' + jlid + ')';
  do {
    var args = { q: jlid, singleEvents: true, showDeleted: false, maxResults: 250,
      timeMin: new Date(nowMs - CT_PAST_DAYS * 86400000).toISOString(), timeMax: new Date(nowMs + CT_AHEAD_DAYS * 86400000).toISOString() };
    if (token) args.pageToken = token;
    var list = Calendar.Events.list(CONFIG.CLASS_SCHEDULE_CALENDAR_ID, args);
    (list.items || []).forEach(function(ev) {
      var title = String(ev.summary || '');
      if (ev.status === 'cancelled' || !ev.start || !ev.start.dateTime) return;
      if (title.toUpperCase().indexOf(tag) < 0 || _isReservedCalendarEvent(title, ev.description || '')) return;
      starts.push(new Date(ev.start.dateTime).getTime());
    });
    token = list.nextPageToken; pages++;
  } while (token && pages < 4);
  return starts;
}

function checkClassTimeAgainstCalendar(jlid, ticketDay, ticketTime) {
  try {
    jlid = String(jlid || '').trim().toUpperCase();
    if (!jlid) return { success: false, message: 'JLID required.' };
    var now = new Date().getTime();
    var starts = _ctCalendarStarts(jlid, now);
    var regular = _ctRegularSlots(starts, now, function(ms) {
      var d = new Date(ms);
      return { day: Utilities.formatDate(d, 'Europe/Paris', 'EEEE'), time: Utilities.formatDate(d, 'Europe/Paris', 'HH:mm') };
    });
    var t24 = _ctTime24(ticketTime), day = String(ticketDay || '').trim();
    var out = { success: true, found: starts.length, ticket: day && t24 ? _ctLabel({ day: day, time: t24 }) : 'not set',
      slots: regular.map(function(s) { return { day: s.day, time: s.time, count: s.count, label: _ctLabel(s) }; }) };
    if (!regular.length) out.status = starts.length ? 'unclear' : 'none';
    else out.status = regular.some(function(s) { return s.day.toLowerCase() === day.toLowerCase() && s.time === t24; }) ? 'match' : 'differs';
    return out;
  } catch (e) {
    Logger.log('[checkClassTime] ' + e.message);
    return { success: false, message: e.message };
  }
}

// Re-reads the calendar itself (never trusts the screen), then writes the main slot to the ticket and lists all slots in a note.
function applyClassTimeFromCalendar(ticketId, jlid) {
  try {
    if (!ticketId) return { success: false, message: 'Ticket required.' };
    var token = PropertiesService.getScriptProperties().getProperty('HUBSPOT_API_KEY');
    var url = 'https://api.hubapi.com/crm/v3/objects/tickets/' + encodeURIComponent(ticketId);
    var got = monitoredFetch(url + '?properties=learner_uid,regular_class_day__t_,regular_class_time__in_cet_',
      { headers: { 'Authorization': 'Bearer ' + token }, muteHttpExceptions: true });
    if (got.getResponseCode() !== 200) return { success: false, message: 'Could not read the ticket (HTTP ' + got.getResponseCode() + ').' };
    var props = JSON.parse(got.getContentText()).properties || {};
    if (String(props.learner_uid || '').trim().toUpperCase() !== String(jlid || '').trim().toUpperCase()) return { success: false, message: 'This ticket belongs to another learner.' };

    var check = checkClassTimeAgainstCalendar(jlid, props.regular_class_day__t_, props.regular_class_time__in_cet_);
    if (!check.success) return check;
    if (check.status !== 'differs') return { success: false, message: 'Nothing to update: the calendar no longer shows a different regular slot.' };
    var main = check.slots[0], time = _ctHubSpotTime(main.time);
    if (!time) return { success: false, message: main.label + ' is not on a quarter hour, so it cannot be saved. Set it on the ticket by hand.' };

    var res = monitoredFetch(url, { method: 'PATCH', headers: { 'Authorization': 'Bearer ' + token, 'Content-Type': 'application/json' },
      payload: JSON.stringify({ properties: { regular_class_day__t_: main.day, regular_class_time__in_cet_: time } }), muteHttpExceptions: true });
    if (res.getResponseCode() !== 200) return { success: false, message: 'HubSpot error ' + res.getResponseCode() + ': ' + res.getContentText().slice(0, 200) };
    try {
      addNoteToHubSpotTicket(ticketId, 'Class time updated from the class calendar.<br>Was: ' + check.ticket + '<br>Now: ' + main.label
        + '<br>Regular slots on the calendar: ' + check.slots.map(function(s) { return s.label + ' (seen ' + s.count + ' times)'; }).join(', '));
    } catch (ne) { Logger.log('[applyClassTime] note failed: ' + ne.message); }
    return { success: true, day: main.day, time: time, label: main.label };
  } catch (e) {
    Logger.log('[applyClassTime] ' + e.message);
    return { success: false, message: e.message };
  }
}
