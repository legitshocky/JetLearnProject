// ============================================================
// SCHEDULE AI — how often does this learner's class repeat?
// People write it in the ticket / deal ("one class every 2 weeks", "fortnightly", "once a month"); the booking needs it as a repeat rule.
// Reads the text, decides per class day: weekly | 2w | 4w | monthly, and quotes the words it relied on. Weekly unless the text clearly says otherwise.
// Used by auto migration (so the classes are booked the way people asked) and by the manual migration form (pre-fills the repeat boxes).
// ============================================================

var _SS_EVERY = { weekly: 1, '2w': 1, '4w': 1, monthly: 1 };

// Deterministic fallback (and a cross-check): plain-language phrases for each rhythm.
function _freqFromRegex(text) {
  var t = String(text || '').toLowerCase().replace(/\s+/g, ' ');
  var rules = [
    ['monthly', /(once|one class|1 class|a class)\s*(a|per|in a|every)\s*month|\bmonthly\b|every month\b|once in a month/],
    ['4w',      /every (4|four) weeks|once (in|every) (4|four) weeks|(4|four)[- ]weekly|one class (in|every) (4|four) weeks/],
    ['2w',      /every (2|two) weeks|once (in|every) (2|two) weeks|fortnight|bi-?weekly|alternate weeks?|every other week|one class (in|every) (2|two) weeks|1 class (in|every) 2 weeks/]
  ];
  for (var i = 0; i < rules.length; i++) {
    var m = t.match(rules[i][1]);
    if (m) return { every: rules[i][0], evidence: m[0] };
  }
  return null;
}

// Turns the AI's JSON into { sessions:[{day,every}], evidence, confidence } for exactly the class days we have.
function _ssNormalize(raw, days) {
  var out = { sessions: [], evidence: '', confidence: 'low' };
  if (!raw || typeof raw !== 'object') return out;
  var okEvery = function(v) { v = String(v || '').toLowerCase().trim(); return _SS_EVERY[v] ? v : ''; };
  var global = okEvery(raw.every || raw.frequency);
  var byDay = {};
  (raw.sessions || raw.perSession || []).forEach(function(s) {
    var d = String(s && s.day || '').trim().toLowerCase(), e = okEvery(s && s.every);
    if (d && e) byDay[d] = e;
  });
  (days || []).forEach(function(day) {
    var e = byDay[String(day).toLowerCase()] || (global && (days || []).length === 1 ? global : '') || (global && !Object.keys(byDay).length ? global : '');
    out.sessions.push({ day: day, every: e || 'weekly' });
  });
  out.evidence = String(raw.evidence || '').slice(0, 200);
  out.confidence = String(raw.confidence || '').toLowerCase() === 'high' ? 'high' : 'low';
  // a non-weekly answer with no quoted evidence is not trusted
  if (!out.evidence && out.sessions.some(function(s) { return s.every !== 'weekly'; })) {
    out.sessions = out.sessions.map(function(s) { return { day: s.day, every: 'weekly' }; });
    out.confidence = 'low';
  }
  return out;
}

// facts: { text: 'all the free text we have', structured: 'plain lines (frequency, timings)' }
function aiReadSchedule(facts, days) {
  facts = facts || {};
  days = days || [];
  var all = [facts.text || '', facts.structured || ''].join('\n');
  var rx = _freqFromRegex(all);
  var res = { sessions: days.map(function(d) { return { day: d, every: 'weekly' }; }), evidence: '', confidence: 'low', source: 'default', ai: false };
  if (!all.trim()) return res;
  // Nothing in the notes hints at anything but weekly: do not spend time asking the AI.
  if (!/fortnight|alternat|bi[- ]?week|every\s+(other|\d|two|three|four|second|third|fourth)|other week|once\s+(a|in|every)|month|\b(2|two|3|three|4|four)\s*weeks?\b|\b[24]w\b/i.test(all)) return res;

  var ai = null;
  try {
    var prompt = 'You read notes about when an online coding class repeats for ONE learner and decide how often each weekly class day repeats.\n'
      + 'Class days: ' + JSON.stringify(days) + '\n\nNotes:\n' + all.slice(0, 3500) + '\n\n'
      + 'Allowed values per class day: "weekly" (every week, the normal case), "2w" (one class every 2 weeks / fortnightly / alternate weeks), '
      + '"4w" (every 4 weeks), "monthly" (once a month). '
      + 'Use weekly unless the notes clearly say otherwise. "2 classes a week" or "twice a week" means weekly on two days, NOT less often. '
      + 'Only choose a non-weekly value when you can quote the exact words that say so. If the notes talk about a different learner, a past arrangement, or are unclear, use weekly.\n'
      + 'Answer JSON only: {"sessions":[{"day":"<one of the class days>","every":"weekly|2w|4w|monthly"}],"confidence":"high|low","evidence":"exact words from the notes, or empty"}';
    var out = JSON.parse(_callGemini([{ role: 'user', parts: [{ text: prompt }] }], _fastGeminiModel(), 512));
    ai = _ssNormalize(out, days);
    res.ai = true;
  } catch (e) {
    Logger.log('[ScheduleAI] AI unavailable: ' + e.message);
  }

  if (ai && ai.confidence === 'high' && ai.sessions.some(function(s) { return s.every !== 'weekly'; })) {
    res.sessions = ai.sessions; res.evidence = ai.evidence; res.confidence = 'high'; res.source = 'ai';
  } else if (!ai && rx) {
    // the AI could not be reached: fall back to the plain-language match, applied to every class day
    res.sessions = days.map(function(d) { return { day: d, every: rx.every }; });
    res.evidence = rx.evidence; res.confidence = 'high'; res.source = 'text-match';
  } else if (ai) {
    res.evidence = ''; res.source = 'ai';
  }
  return res;
}

function _ssStripHtml(s) { return String(s == null ? '' : s).replace(/<[^>]*>/g, ' ').replace(/&nbsp;/g, ' ').replace(/\s+/g, ' ').trim(); }

function _ssDealFacts(dealId) {
  try {
    if (!dealId) return '';
    var token = PropertiesService.getScriptProperties().getProperty('HUBSPOT_API_KEY');
    var r = monitoredFetch('https://api.hubapi.com/crm/v3/objects/deals/' + dealId + '?properties=frequency_of_classes,class_timings', { method: 'get', headers: { Authorization: 'Bearer ' + token }, muteHttpExceptions: true });
    if (r.getResponseCode() !== 200) return '';
    var p = JSON.parse(r.getContentText()).properties || {};
    return (p.frequency_of_classes ? 'Deal: frequency of classes = ' + p.frequency_of_classes + '\n' : '') + (p.class_timings ? 'Deal: class timings = ' + p.class_timings + '\n' : '');
  } catch (e) { return ''; }
}

// Ticket (+ deal) text for a learner's open migration ticket. props = ticket properties.
function _ssFactsFromTicket(props, dealId) {
  props = props || {};
  return {
    text: [props.subject, _ssStripHtml(props.content)].filter(Boolean).join('\n'),
    structured: (props.regular_class_day__t_ ? 'Ticket: regular class day = ' + props.regular_class_day__t_ + '\n' : '')
      + (props.regular_class_time__in_cet_ ? 'Ticket: regular class time (CET) = ' + props.regular_class_time__in_cet_ + '\n' : '')
      + _ssDealFacts(dealId)
  };
}

// Manual migration form: the repeat suggestions for this learner. Never changes anything.
function aiReadMigrationSchedule(jlid) {
  try {
    jlid = String(jlid || '').trim();
    if (!jlid) return { success: false, message: 'JLID needed.' };
    var token = PropertiesService.getScriptProperties().getProperty('HUBSPOT_API_KEY');
    var hdr = { Authorization: 'Bearer ' + token, 'Content-Type': 'application/json' };
    var tr = monitoredFetch('https://api.hubapi.com/crm/v3/objects/tickets/search', {
      method: 'post', headers: hdr, muteHttpExceptions: true,
      payload: JSON.stringify({ filterGroups: [{ filters: [{ propertyName: 'learner_uid', operator: 'EQ', value: jlid }] }],
        properties: ['subject', 'content', 'regular_class_day__t_', 'regular_class_time__in_cet_'], sorts: [{ propertyName: 'createdate', direction: 'DESCENDING' }], limit: 1 })
    });
    var ticket = tr.getResponseCode() === 200 ? (JSON.parse(tr.getContentText()).results || [])[0] : null;
    var dr = monitoredFetch('https://api.hubapi.com/crm/v3/objects/deals/search', {
      method: 'post', headers: hdr, muteHttpExceptions: true,
      payload: JSON.stringify({ filterGroups: [{ filters: [{ propertyName: 'jetlearner_id', operator: 'EQ', value: jlid }] }], properties: ['dealname'], limit: 1 })
    });
    var deal = dr.getResponseCode() === 200 ? (JSON.parse(dr.getContentText()).results || [])[0] : null;
    if (!ticket && !deal) return { success: true, found: false, sessions: [], message: 'No ticket or deal text to read.' };

    var tp = (ticket && ticket.properties) || {};
    var days = String(tp.regular_class_day__t_ || '').split(/[;,\/&]|\band\b/i).map(function(d) { return d.trim(); }).filter(Boolean)
      .map(function(d) { var full = { mon: 'Monday', tue: 'Tuesday', wed: 'Wednesday', thu: 'Thursday', fri: 'Friday', sat: 'Saturday', sun: 'Sunday' }[d.slice(0, 3).toLowerCase()]; return full || ''; })
      .filter(Boolean);
    // the form passes its own class days when the ticket has none
    return { success: true, found: true, ticketDays: days, facts: _ssFactsFromTicket(tp, deal && deal.id) };
  } catch (e) {
    Logger.log('[aiReadMigrationSchedule] ' + e.message);
    return { success: false, message: e.message };
  }
}

// Called by the form with the class days it currently shows, returns what AI read.
function aiAnalyseMigrationSchedule(jlid, formDays) {
  try {
    var base = aiReadMigrationSchedule(jlid);
    if (!base.success) return base;
    if (!base.found) return { success: true, found: false, sessions: [] };
    var days = (formDays && formDays.length) ? formDays : base.ticketDays;
    if (!days || !days.length) return { success: true, found: true, sessions: [], message: 'No class days to apply it to.' };
    var r = aiReadSchedule(base.facts, days);
    r.success = true; r.found = true;
    return r;
  } catch (e) {
    return { success: false, message: e.message };
  }
}
