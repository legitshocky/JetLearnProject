// Offering a teacher's slot to the parent, from the Ticket desk.
//   getSlotOffer        fills the WATI template in the parent's local time (nothing is sent).
//                       The teacher is never named to the parent: availability can change before the parent answers.
//   sendSlotOffer       sends the template on WhatsApp after the operator confirms, then records it
//   markSlotOffered     sent by hand or by the app: teacher on the ticket, stage Parent Approval Pending
//   confirmSlotOffer    the parent agreed: agreed day/time on the ticket, slot status Confirmed by Parents
// The ticket keeps the OLD day/time until the parent agrees, because auto-migration books from these fields.
var OFFER_STAGE = '128913749';            // WIP - Parent Approval Pending
var OFFER_CONFIRMED = 'Slots Matched';    // HubSpot's value for "Confirmed by Parents"

function _offerKey(ticketId) { return 'SLOT_OFFER_' + ticketId; }

function _offerWhen(slot, tz) {
  var o = _triOccurrence(slot.day, slot.time, 'Europe/Paris');
  if (!o) return slot.day + ' ' + slot.time + ' CET';
  return Utilities.formatDate(new Date(o.startMs), tz, 'EEEE h:mm a');
}

// The five templates approved in WATI. The text here is the preview and the ticket note; WATI sends its own approved copy.
var OFFER_TAIL = '\n\nProposed class time: *{{new_time}}* ({{time_zone}})\nCurrent class time: {{current_time}}';
var OFFER_CLOSE = '\n\nShall we reserve this slot? Teacher availability changes quickly, so please reply soon.\n\nThank you,\nTeam JetLearn';
var OFFER_TEMPLATES = {
  migration_slot_offer_new_course: 'Hi {{parent_name}},\n\nGreat news: {{learner_name}} is ready for the next step, *{{new_course}}*!\n\nThis course goes a level further, so we want {{learner_name}} to start it with a teacher who specialises in it. That means:\n- building on what {{learner_name}} already knows\n- expert guidance from the very first class\n- more confidence and real projects to show off' + OFFER_TAIL + '\n\nShall we reserve it? Teacher slots fill quickly, so please reply soon.\n\nThank you,\nTeam JetLearn',
  migration_slot_offer_teacher_unavailable: "Hi {{parent_name}},\n\n{{learner_name}}'s current teacher cannot continue the *{{course}}* classes due to personal commitments. We are arranging a new teacher so that learning is not interrupted." + OFFER_TAIL + OFFER_CLOSE,
  migration_slot_offer_after_prm: "Hi {{parent_name}},\n\nAs per your discussion with our curriculum experts, we are arranging a new teacher for {{learner_name}}'s *{{course}}* classes." + OFFER_TAIL + OFFER_CLOSE,
  migration_slot_offer_course_after_prm: 'Hi {{parent_name}},\n\nAs per your discussion with our curriculum experts, {{learner_name}} is moving to *{{new_course}}*. We are arranging a teacher who specialises in this course.' + OFFER_TAIL + OFFER_CLOSE,
  migration_slot_offer_new_teacher: 'Hi {{parent_name}},\n\nWe want {{learner_name}} to keep learning with the best support, so we are arranging a new teacher for the *{{course}}* classes.' + OFFER_TAIL + '\n\nYour new teacher will be briefed on the progress so far, so {{learner_name}} can continue from the same point.' + OFFER_CLOSE
};

function _offerTemplateFor(reason) {
  var r = String(reason || '').trim().toLowerCase();
  if (r === 'course change after prm') return 'migration_slot_offer_course_after_prm';
  if (r === 'teacher change after prm') return 'migration_slot_offer_after_prm';
  if (r === 'attrition') return 'migration_slot_offer_teacher_unavailable';
  if (r.indexOf('course change') > -1) return 'migration_slot_offer_new_course';
  return 'migration_slot_offer_new_teacher';
}

function _offerPhones(jlid, data) {
  var out = [], seen = {};
  var add = function(n) {
    var m = String(n || '').match(/^(.+?)\s*\((.+?)\)$/);
    var num = String(m ? m[1] : n || '').replace(/\D/g, '');
    if (num.length < 7 || seen[num.slice(-10)]) return;
    seen[num.slice(-10)] = true; out.push(num);
  };
  try { var pr = data.dealId ? getPhoneNumbersForDeal(data.dealId) : null; ((pr && pr.all) || []).forEach(add); } catch (e) { Logger.log('[offerPhones] ' + e.message); }
  add(data.parentContact);
  var skip = [];
  try { skip = getContactExclusions(jlid).phones || []; } catch (e) {}
  return out.filter(function(n) { return skip.indexOf(n.slice(-10)) === -1; });
}

// The template, its filled-in values and the preview. Nothing is sent.
function getSlotOffer(jlid, teacher, slots, currentDay, currentTime, course, reason, templateName) {
  try {
    if (!jlid || !teacher || !slots || !slots.length) return { success: false, message: 'Learner, teacher and time are needed.' };
    var deal = fetchHubspotByJlid(jlid);
    if (!deal.success) return deal;
    var d = deal.data;
    var tz = '';
    try { tz = _resolveIanaFromTimezoneOrCountry(d.timezone, d.country); } catch (e) {}
    var known = !!tz;
    tz = tz || 'Europe/Paris';
    var t24 = _ctTime24(currentTime);
    var template = OFFER_TEMPLATES[templateName] ? templateName : _offerTemplateFor(reason);
    var values = {
      parent_name: String(d.parentName || '').trim().split(/\s+/)[0] || 'there',
      learner_name: d.learnerName || 'your child',
      new_time: slots.map(function(s) { return _offerWhen(s, tz); }).join(' and '),
      current_time: currentDay && t24 ? _offerWhen({ day: currentDay, time: t24 }, tz) : '',
      time_zone: known ? tz.split('/').pop().replace(/_/g, ' ') + ' time' : 'CET'
    };
    values[template.indexOf('course') > -1 ? 'new_course' : 'course'] = String(course || '').trim();
    var message = OFFER_TEMPLATES[template].replace(/\{\{(\w+)\}\}/g, function(all, k) { return values[k] || all; });
    var missing = Object.keys(values).filter(function(k) { return !values[k]; });
    return { success: true, template: template, templates: Object.keys(OFFER_TEMPLATES), values: values, message: message,
      missing: missing, phones: _offerPhones(jlid, d), zoneKnown: known };
  } catch (e) {
    Logger.log('[getSlotOffer] ' + e.message);
    return { success: false, message: e.message };
  }
}

// Sends the approved template to the chosen parent number, then records the offer on the ticket.
function sendSlotOffer(ticketId, jlid, teacher, slots, currentDay, currentTime, course, reason, templateName, phone) {
  try {
    var t = _offerTicket(ticketId, jlid);
    if (t.error) return { success: false, message: t.error };
    if (!getTeacherHsId(teacher)) return { success: false, message: teacher + ' has no HubSpot ID in the teacher sheet. Nothing was sent.' };
    var o = getSlotOffer(jlid, teacher, slots, currentDay, currentTime, course, reason, templateName);
    if (!o.success) return o;
    if (o.missing.length) return { success: false, message: 'Missing: ' + o.missing.join(', ') + '. Nothing was sent.' };
    var number = String(phone || '').replace(/\D/g, '');
    if (o.phones.indexOf(number) === -1) return { success: false, message: 'That number is not on this learner. Nothing was sent.' };
    sendWatiMessage(number, o.template, Object.keys(o.values).map(function(k) { return { name: k, value: o.values[k] }; }));
    var res = markSlotOffered(ticketId, jlid, teacher, slots, o.message);
    if (!res.success) return { success: false, sent: true, message: 'The message WAS sent, but the ticket was not updated: ' + res.message };
    return res;
  } catch (e) {
    Logger.log('[sendSlotOffer] ' + e.message);
    return { success: false, message: e.message };
  }
}

function _offerTicket(ticketId, jlid) {
  var token = PropertiesService.getScriptProperties().getProperty('HUBSPOT_API_KEY');
  var url = 'https://api.hubapi.com/crm/v3/objects/tickets/' + encodeURIComponent(ticketId);
  var res = monitoredFetch(url + '?properties=learner_uid', { headers: { 'Authorization': 'Bearer ' + token }, muteHttpExceptions: true });
  if (res.getResponseCode() !== 200) return { error: 'Could not read the ticket (HTTP ' + res.getResponseCode() + ').' };
  var uid = String((JSON.parse(res.getContentText()).properties || {}).learner_uid || '').trim().toUpperCase();
  if (uid !== String(jlid || '').trim().toUpperCase()) return { error: 'This ticket belongs to another learner.' };
  return {
    patch: function(props) {
      var r = monitoredFetch(url, { method: 'PATCH', headers: { 'Authorization': 'Bearer ' + token, 'Content-Type': 'application/json' },
        payload: JSON.stringify({ properties: props }), muteHttpExceptions: true });
      return r.getResponseCode() === 200 ? '' : 'HubSpot error ' + r.getResponseCode() + ': ' + r.getContentText().slice(0, 200);
    }
  };
}

function _offerSlotsText(slots) { return slots.map(function(s) { return s.day + ' ' + s.time + ' CET'; }).join(', '); }

function markSlotOffered(ticketId, jlid, teacher, slots, message) {
  try {
    if (!ticketId || !teacher || !slots || !slots.length) return { success: false, message: 'Ticket, teacher and time are needed.' };
    var t = _offerTicket(ticketId, jlid);
    if (t.error) return { success: false, message: t.error };
    var teacherId = getTeacherHsId(teacher);
    if (!teacherId) return { success: false, message: teacher + ' has no HubSpot ID in the teacher sheet, so the ticket was not changed.' };
    var err = t.patch({ hs_pipeline_stage: OFFER_STAGE, new_teacher: teacherId, migration_slot_status__t_: 'Matched by Ops' });
    if (err) return { success: false, message: err };
    var offer = { teacher: teacher, slots: slots, at: new Date().getTime() };
    PropertiesService.getScriptProperties().setProperty(_offerKey(ticketId), JSON.stringify(offer));
    try { addNoteToHubSpotTicket(ticketId, 'Slot offered to parent: ' + teacher + ', ' + _offerSlotsText(slots) + '<br><br>' + String(message || '').replace(/\n/g, '<br>')); }
    catch (ne) { Logger.log('[markSlotOffered] note failed: ' + ne.message); }
    return { success: true, offer: offer };
  } catch (e) {
    Logger.log('[markSlotOffered] ' + e.message);
    return { success: false, message: e.message };
  }
}

function confirmSlotOffer(ticketId, jlid) {
  try {
    var raw = PropertiesService.getScriptProperties().getProperty(_offerKey(ticketId));
    if (!raw) return { success: false, message: 'No offer is recorded for this ticket.' };
    var offer = JSON.parse(raw), main = offer.slots[0], time = _ctHubSpotTime(main.time);
    if (!time) return { success: false, message: main.time + ' is not on a quarter hour. Set it on the ticket by hand.' };
    var t = _offerTicket(ticketId, jlid);
    if (t.error) return { success: false, message: t.error };
    var teacherId = getTeacherHsId(offer.teacher);
    if (!teacherId) return { success: false, message: offer.teacher + ' has no HubSpot ID in the teacher sheet.' };
    var err = t.patch({ new_teacher: teacherId, regular_class_day__t_: main.day, regular_class_time__in_cet_: time, migration_slot_status__t_: OFFER_CONFIRMED });
    if (err) return { success: false, message: err };
    try { addNoteToHubSpotTicket(ticketId, 'Parent agreed: ' + offer.teacher + ', ' + _offerSlotsText(offer.slots) + (offer.slots.length > 1 ? '<br>The ticket holds one slot; check the other class days before executing.' : '')); }
    catch (ne) { Logger.log('[confirmSlotOffer] note failed: ' + ne.message); }
    return { success: true, teacher: offer.teacher, day: main.day, time: time, many: offer.slots.length > 1 };
  } catch (e) {
    Logger.log('[confirmSlotOffer] ' + e.message);
    return { success: false, message: e.message };
  }
}

// ── Last class date: keeping pending migrations visible ──
function markParentTold(ticketId, jlid) {
  try {
    var t = _offerTicket(ticketId, jlid);
    if (t.error) return { success: false, message: t.error };
    var on = Utilities.formatDate(new Date(), 'Europe/Paris', 'yyyy-MM-dd');
    addNoteToHubSpotTicket(ticketId, 'Parent told that the migration is still pending.');
    PropertiesService.getScriptProperties().setProperty('DUE_TOLD_' + ticketId, on);
    return { success: true, on: on };
  } catch (e) {
    Logger.log('[markParentTold] ' + e.message);
    return { success: false, message: e.message };
  }
}

function moveLastClassDate(ticketId, jlid, date) {
  try {
    if (!/^\d{4}-\d{2}-\d{2}$/.test(String(date || ''))) return { success: false, message: 'Pick a date.' };
    if (date < Utilities.formatDate(new Date(), 'Europe/Paris', 'yyyy-MM-dd')) return { success: false, message: 'The new date is in the past.' };
    var t = _offerTicket(ticketId, jlid);
    if (t.error) return { success: false, message: t.error };
    var err = t.patch({ pre_migration_last_class_conducted_date__t_: date });
    if (err) return { success: false, message: err };
    PropertiesService.getScriptProperties().deleteProperty('DUE_TOLD_' + ticketId);
    try { addNoteToHubSpotTicket(ticketId, 'Pre-migration last class date moved to ' + date + '.'); } catch (ne) { Logger.log('[moveLastClassDate] note failed: ' + ne.message); }
    return { success: true };
  } catch (e) {
    Logger.log('[moveLastClassDate] ' + e.message);
    return { success: false, message: e.message };
  }
}

// Teacher is free at the learner's current class time: nothing for the parent to choose, so no offer is needed.
function assignSameSlot(ticketId, jlid, teacher, reason) {
  try {
    if (!ticketId || !teacher) return { success: false, message: 'Ticket and teacher are needed.' };
    var t = _offerTicket(ticketId, jlid);
    if (t.error) return { success: false, message: t.error };
    var teacherId = getTeacherHsId(teacher);
    if (!teacherId) return { success: false, message: teacher + ' has no HubSpot ID in the teacher sheet, so the ticket was not changed.' };
    var needsCls = TRI_CLS_REASONS.indexOf(String(reason || '').trim().toLowerCase()) > -1;
    var err = t.patch({ new_teacher: teacherId, migration_slot_status__t_: 'Matched by Ops', hs_pipeline_stage: needsCls ? '128913752' : '1065336836' });
    if (err) return { success: false, message: err };
    PropertiesService.getScriptProperties().deleteProperty(_offerKey(ticketId));
    try { addNoteToHubSpotTicket(ticketId, teacher + ' is free at the current class time, so no new slot was offered.'); } catch (ne) { Logger.log('[assignSameSlot] note failed: ' + ne.message); }
    return { success: true, stageLabel: needsCls ? 'CLS Pending' : 'Execution Pending' };
  } catch (e) {
    Logger.log('[assignSameSlot] ' + e.message);
    return { success: false, message: e.message };
  }
}
