/**
 * KitTrackingService.js
 * ─────────────────────────────────────────────────────────────────────────────
 * Automates kit delivery follow-up via WATI WhatsApp.
 *
 * Flow:
 *   Daily trigger → sendKitFollowUps()
 *     → reads Kit Tracking sheet
 *     → sends WATI "migration_kit_fup_sent_by_us" template for overdue rows
 *     → marks Follow-up Sent + stores phone
 *
 *   WATI webhook → handleKitReply(waId, buttonText)
 *     → matches phone to sheet row
 *     → "Kit Received"     → fills Delivery Date, updates HubSpot kit status
 *     → "Not Received yet" → flags sheet, adds HubSpot deal note
 *     → "Need To Check"    → flags sheet for manual review
 *
 * Sheet: "Kit Tracking" (SHEET_ID_KIT_TRACKING)
 * Columns (1-indexed):
 *   A(1)  Sr No         B(2)  Learner Name   C(3)  Kit
 *   D(4)  Country       E(5)  Price EUR       F(6)  Site
 *   G(7)  Date of Order H(8)  Timestamp Month I(9)  ETA
 *   J(10) Delivery Date K(11) Time Taken      L(12) Reason
 *   M(13) Subscription  N(14) Roadmap         O(15) Col 15
 *   P(16) JLID          Q(17) Follow-up Sent  R(18) Follow-up Sent At
 *   S(19) Parent Response  T(20) Phone Sent To
 */

// ── Column indices (1-based for getRange) ─────────────────────────────────────
var KIT_COL = {
  SR_NO:              1,
  LEARNER_NAME:       2,
  KIT:                3,
  COUNTRY:            4,
  PRICE:              5,
  SITE:               6,
  DATE_OF_ORDER:      7,
  ETA:                9,
  DELIVERY_DATE:      10,
  TIME_TAKEN:         11,
  REASON:             12,
  SUBSCRIPTION:       13,
  ROADMAP:            14,
  SENT_BY:            15,
  JLID:               16,
  FOLLOWUP_SENT:      17,
  FOLLOWUP_SENT_AT:   18,
  PARENT_RESPONSE:    19,
  PHONE_SENT_TO:      20,
  FOLLOWUP2_SENT:     21,
  FOLLOWUP2_SENT_AT:  22,
  // Address collection columns (appended — W, X)
  DELIVERY_ADDRESS:   23,
  ADDR_STATUS:        24,  // HubSpot / Requested / Received / Verified
  // Escalation columns — Y, Z
  ESCALATED:          25,
  ESCALATED_AT:       26,
  // Refunded flag — AA(27)
  REFUNDED:           27,
  // Address-nudge pipeline columns (appended — AB..AF)
  ADDR_REQUESTED_AT:  28,  // Timestamp, set once on first address request (Day-0 anchor)
  MODULE_START_DATE:  29,  // Snapshot of HubSpot module_start_date at request time
  NUDGE_TIER:         30,  // urgent / medium / default — frozen at Day 0
  NUDGE_STAGE:        31,  // '' / whatsapp_sent / email_sent / call_nudge_sent
  NUDGE_STAGE_AT:     32,  // Timestamp of last nudge stage change
  // Order-placement columns (appended — AG..AK)
  ORDER_PLACED:       33,  // 'TRUE' / ''
  ORDER_PLACED_AT:    34,
  ORDER_STORE:        35,
  ORDER_TRACKING_NO:  36,
  ORDER_TRACKING_URL: 37,
  // Link-open / submission timeline columns (appended — AL..AO)
  LINK_OPEN_COUNT:      38,  // Number of times the public address page was loaded
  LINK_FIRST_OPENED_AT: 39,  // Timestamp of first open
  LINK_LAST_OPENED_AT:  40,  // Timestamp of most recent open
  ADDR_SUBMITTED_AT:    41,  // Timestamp the parent actually submitted the form
  // Parent-purchased/reimbursement columns (appended — AP..AV) — used when
  // an address issue or local out-of-stock means the parent buys the kit
  // themselves and JetLearn reimburses on invoice, instead of JetLearn
  // ordering it. The actual expense still lands in PRICE/SITE/SENT_BY
  // (same columns the normal flow uses) so it shows up in existing expense
  // views — these columns are only the extra reimbursement-specific tracking
  // on top (invoice proof, pending/paid status).
  REIMBURSEMENT:            42,  // 'TRUE' / '' — was this kit parent-purchased for reimbursement
  REIMBURSEMENT_AMOUNT:     43,
  REIMBURSEMENT_INVOICE_LINK: 44,
  REIMBURSEMENT_REASON:     45,  // Address/Delivery Issue, Out of Stock in Region, Other
  REIMBURSEMENT_STATUS:     46,  // 'Pending' / 'Reimbursed'
  REIMBURSEMENT_REQUESTED_AT: 47,
  REIMBURSEMENT_PAID_AT:    48,
  // Manual "Follow-up" button tracking (appended — AW/AX) — separate from the
  // automated NUDGE_STAGE cadence: ops can send an extra reminder any time,
  // and this alternates urgency copy (odd count = normal, even = urgent).
  MANUAL_REMINDER_COUNT:   49,
  MANUAL_REMINDER_LAST_AT: 50,
  // HubSpot deal ID — written lazily on first open/add so UI can link directly
  HS_DEAL_ID:              51,
  // Parent contact fields — written when address is received so Order Details
  // never needs a HubSpot call (AZ, BA, BB)
  PARENT_NAME:             52,
  PARENT_PHONE:            53,
  PARENT_EMAIL:            54,
  // Structured address fields — written when address is received so Order
  // Details never needs a second sheet/HubSpot call (BC, BD, BE, BF)
  ADDR_LINE:               55,
  ADDR_CITY:               56,
  ADDR_STATE:              57,
  ADDR_POSTAL:             58,
  // Teacher thread columns — the email thread with the teacher for this kit (KitTeacherNotifyService.js)
  TEACHER_THREAD:          59,  // Gmail thread id
  TEACHER_NOTIFIED_AT:     60,
  TEACHER_TOLD_ETA:        61,  // the delivery date the teacher was last told
  TEACHER_STAGE:           62,  // ordered / delayed / reminder / check_cls / delivered / reorder / cancelled
  TEACHER_REMINDED_AT:     63,
  // Third delivery reminder (BN, BO)
  FOLLOWUP3_SENT:          66,
  FOLLOWUP3_SENT_AT:       67,
  // Address change tracking (BL, BM): the address we held when the parent was last asked, and whether they simply confirmed it
  ADDR_PREV:               64,  // the address on file at the time of the latest request / confirmation
  ADDR_OUTCOME:            65   // 'confirmed' when the parent tapped "Yes, Same Address"
};

// Last column currently used by the Kit Tracking sheet — use this (not
// KIT_COL.REFUNDED) for any full-row range read, since REFUNDED is no
// longer the last column.
var KIT_LAST_COL = KIT_COL.ADDR_POSTAL;

// ── HubSpot kit property map ──────────────────────────────────────────────────
// Fetch current learning_kit_cost directly from deal GET — bypasses search cache
function _getHubSpotDealKitCost(dealId, token) {
  try {
    var resp = monitoredFetch(
      'https://api.hubapi.com/crm/v3/objects/deals/' + dealId + '?properties=learning_kit_cost',
      { headers: { 'Authorization': 'Bearer ' + token }, muteHttpExceptions: true }
    );
    if (resp.getResponseCode() === 200) {
      var d = JSON.parse(resp.getContentText());
      return parseFloat((d.properties || {}).learning_kit_cost) || 0;
    }
    Logger.log('[_getHubSpotDealKitCost] HTTP ' + resp.getResponseCode());
  } catch(e) { Logger.log('[_getHubSpotDealKitCost] ERROR: ' + e.message); }
  return 0;
}

// Patch learning_kit_cost on a deal (used by add + refund)
function _patchHubSpotKitCost(dealId, token, newValue) {
  try {
    var resp = monitoredFetch('https://api.hubapi.com/crm/v3/objects/deals/' + dealId, {
      method: 'PATCH',
      headers: { 'Authorization': 'Bearer ' + token, 'Content-Type': 'application/json' },
      payload: JSON.stringify({ properties: { learning_kit_cost: newValue } }),
      muteHttpExceptions: true
    });
    Logger.log('[_patchHubSpotKitCost] dealId=' + dealId + ' newValue=' + newValue + ' HTTP ' + resp.getResponseCode());
    return resp.getResponseCode() === 200;
  } catch(e) { Logger.log('[_patchHubSpotKitCost] ERROR: ' + e.message); return false; }
}

function _kitPropertyForType(kitName) {
  if (!kitName) return null;
  var k = kitName.toLowerCase().trim();
  if (k.indexOf('vr')       > -1 || k.indexOf('oculus') > -1 || k.indexOf('headset') > -1) return 'vr_headset__oculus_status'; // confirmed via API
  if (k.indexOf('microbit') > -1)                                                            return 'microbit_kit_status';           // confirmed via API
  if (k.indexOf('makey')    > -1)                                                            return 'makey_makey_kit_status';         // confirmed via API (no __t_)
  if (k.indexOf('arduino')  > -1)                                                            return 'arduino_kit_status';             // confirmed via API
  return null;
}

// ── Fetch delivery address from HubSpot contact associated with a deal ───────
function _fetchContactAddress(dealId) {
  try {
    var token = PropertiesService.getScriptProperties().getProperty('HUBSPOT_API_KEY');
    if (!token || !dealId) return {};
    var assocRes = monitoredFetch(
      'https://api.hubapi.com/crm/v3/objects/deals/' + dealId + '/associations/contacts',
      { method: 'get', headers: { 'Authorization': 'Bearer ' + token }, muteHttpExceptions: true }
    );
    if (assocRes.getResponseCode() !== 200) return {};
    var assocData = JSON.parse(assocRes.getContentText());
    if (!assocData.results || !assocData.results.length) return {};
    var contactId = assocData.results[0].id || assocData.results[0].toObjectId;
    if (!contactId) return {};
    var cRes = monitoredFetch(
      'https://api.hubapi.com/crm/v3/objects/contacts/' + contactId + '?properties=address,city,state,zip,country',
      { method: 'get', headers: { 'Authorization': 'Bearer ' + token }, muteHttpExceptions: true }
    );
    if (cRes.getResponseCode() !== 200) return {};
    var p = (JSON.parse(cRes.getContentText()).properties) || {};
    return { address: p.address || '', city: p.city || '', state: p.state || '', zip: p.zip || '', country: p.country || '' };
  } catch(e) {
    Logger.log('[KitTracking] _fetchContactAddress error: ' + e.message);
    return {};
  }
}

// ── Count line items on the deal itself ───────────────────────────────────────
// >1 subscription line item on the deal = renewed learner (added a new course/term
// to an existing deal rather than this being their first subscription line).
function _countDealLineItems(dealId) {
  try {
    var token = PropertiesService.getScriptProperties().getProperty('HUBSPOT_API_KEY');
    if (!token || !dealId) return 0;
    var res = monitoredFetch(
      'https://api.hubapi.com/crm/v3/objects/deals/' + dealId + '/associations/line_items',
      { method: 'get', headers: { 'Authorization': 'Bearer ' + token }, muteHttpExceptions: true }
    );
    if (res.getResponseCode() !== 200) return 0;
    var data = JSON.parse(res.getContentText());
    return (data.results || []).length;
  } catch(e) {
    Logger.log('[KitTracking] _countDealLineItems error: ' + e.message);
    return 0;
  }
}

// ── Build "Delivery to …" address string for WATI ────────────────────────────
function _buildKitAddress(learnerName, addrObj, fallbackCountry) {
  var parts = [addrObj.address, addrObj.city, addrObj.state, addrObj.country || fallbackCountry]
    .filter(function(p) { return p && String(p).trim(); });
  return 'Delivery to ' + (learnerName || '') + (parts.length ? ', ' + parts.join(', ') : '');
}

// ── Update HubSpot contact address from free-text (best-effort, non-fatal) ───
function _updateHubSpotContactAddress(dealId, addressText) {
  try {
    var token = PropertiesService.getScriptProperties().getProperty('HUBSPOT_API_KEY');
    if (!token || !dealId) return;
    var assocRes = monitoredFetch(
      'https://api.hubapi.com/crm/v3/objects/deals/' + dealId + '/associations/contacts',
      { method: 'get', headers: { 'Authorization': 'Bearer ' + token }, muteHttpExceptions: true }
    );
    if (assocRes.getResponseCode() !== 200) return;
    var assocData = JSON.parse(assocRes.getContentText());
    if (!assocData.results || !assocData.results.length) return;
    var contactId = assocData.results[0].id || assocData.results[0].toObjectId;
    if (!contactId) return;
    // Store raw text in HubSpot contact `address` field (single line)
    monitoredFetch('https://api.hubapi.com/crm/v3/objects/contacts/' + contactId, {
      method: 'PATCH',
      headers: { 'Authorization': 'Bearer ' + token, 'Content-Type': 'application/json' },
      payload: JSON.stringify({ properties: { address: String(addressText).substring(0, 255) } }),
      muteHttpExceptions: true
    });
    Logger.log('[KitTracking] HubSpot contact address updated for contactId=' + contactId);
  } catch(e) {
    Logger.log('[KitTracking] _updateHubSpotContactAddress error: ' + e.message);
  }
}

// ── Find the open (non-refunded, non-delivered) Kit Tracking row for a JLID ──
// Shared by the address-bridge and link-open tracking. Returns the sheet
// rowIndex, or 0 if there's no clean single match (none / ambiguous).
// ── DIAGNOSTIC — read-only. Lists every Kit Tracking row for a JLID with its
// SR_NO, sheet row number, and the fields that decide "open" vs "closed", so
// you can see exactly which duplicate rows are causing an ambiguous bridge
// match before deleting/editing anything. Run from the Apps Script editor's
// function dropdown, check the log.
function diagListKitRowsForJlid(jlid) {
  jlid = String(jlid || 'JL39611449152C2').trim().toUpperCase();
  var sheet = _getKitSheet();
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) { Logger.log('[KitDiag] Sheet has no data rows.'); return; }

  var raw = sheet.getRange(2, 1, lastRow - 1, KIT_LAST_COL).getValues();
  var found = 0;
  raw.forEach(function(r, idx) {
    if (String(r[KIT_COL.JLID - 1] || '').trim().toUpperCase() !== jlid) return;
    found++;
    var sheetRow = idx + 2;
    var isRefunded = String(r[KIT_COL.REFUNDED - 1] || '').trim().toUpperCase() === 'TRUE';
    var deliveryDate = r[KIT_COL.DELIVERY_DATE - 1];
    var isDelivered = !!deliveryDate;
    var isOpen = !isRefunded && !isDelivered;
    Logger.log('[KitDiag] sheetRow=' + sheetRow + ' srNo=' + r[KIT_COL.SR_NO - 1]
      + ' kit=' + r[KIT_COL.KIT - 1] + ' addrStatus=' + r[KIT_COL.ADDR_STATUS - 1]
      + ' orderPlaced=' + r[KIT_COL.ORDER_PLACED - 1] + ' deliveryDate=' + deliveryDate
      + ' refunded=' + r[KIT_COL.REFUNDED - 1]
      + ' → ' + (isOpen ? 'OPEN (counts toward ambiguity)' : 'closed (ignored)'));
  });
  Logger.log('[KitDiag] Total rows for ' + jlid + ': ' + found);
}

// Was reading all 41 columns for every row just to match one JLID column —
// measured (2026-07-30) at ~3.7s on the live Kits sheet, the single biggest
// cost on the public address-page load. Now reads only the JLID column to
// find candidate rows, then a tiny 2-column read (REFUNDED/DELIVERY_DATE)
// only for actual matches — same matching semantics, far less data shipped.
function _findOpenKitRowByJlid(jlid) {
  var sheet = _getKitSheet();
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return 0;

  var jlidCol = sheet.getRange(2, KIT_COL.JLID, lastRow - 1, 1).getValues();

  var matchRows = [];
  jlidCol.forEach(function(r, idx) {
    if (String(r[0] || '').trim().toUpperCase() === jlid) matchRows.push(idx + 2);
  });
  if (matchRows.length === 0) return 0;

  var candidates = [];
  matchRows.forEach(function(rowIndex) {
    var flags = sheet.getRange(rowIndex, KIT_COL.DELIVERY_DATE > KIT_COL.REFUNDED ? KIT_COL.REFUNDED : KIT_COL.DELIVERY_DATE,
      1, Math.abs(KIT_COL.DELIVERY_DATE - KIT_COL.REFUNDED) + 1).getValues()[0];
    var refundedIdx = KIT_COL.REFUNDED - Math.min(KIT_COL.REFUNDED, KIT_COL.DELIVERY_DATE);
    var deliveredIdx = KIT_COL.DELIVERY_DATE - Math.min(KIT_COL.REFUNDED, KIT_COL.DELIVERY_DATE);
    var isRefunded = String(flags[refundedIdx] || '').trim().toUpperCase() === 'TRUE';
    var isDelivered = !!flags[deliveredIdx];
    if (isRefunded || isDelivered) return;
    candidates.push(rowIndex);
  });
  return candidates.length === 1 ? candidates[0] : 0;
}

// ── Address validation + rejection ────────────────────────────────────────────
// Countries JetLearn cannot ship learning kits to — lower-case, letters and single spaces only
// (matched as WHOLE names, so "oman" does not block Romania). Mirrored in the public page's JS.
var KIT_UNSHIPPABLE_COUNTRIES = [
  // Africa
  'algeria', 'angola', 'benin', 'botswana', 'burkina faso', 'burundi', 'cape verde', 'cabo verde', 'cameroon',
  'central african republic', 'chad', 'comoros', 'congo', 'democratic republic of the congo', 'dr congo', 'drc',
  'djibouti', 'egypt', 'equatorial guinea', 'eritrea', 'eswatini', 'swaziland', 'ethiopia', 'gabon', 'gambia',
  'ghana', 'guinea', 'guinea bissau', 'ivory coast', 'cote d ivoire', 'kenya', 'lesotho', 'liberia', 'libya',
  'madagascar', 'malawi', 'mali', 'mauritania', 'mauritius', 'morocco', 'mozambique', 'namibia', 'niger',
  'nigeria', 'rwanda', 'sao tome', 'sao tome and principe', 'senegal', 'seychelles', 'sierra leone', 'somalia',
  'south africa', 'south sudan', 'sudan', 'tanzania', 'togo', 'tunisia', 'uganda', 'zambia', 'zimbabwe',
  // Middle East
  'saudi arabia', 'ksa', 'qatar', 'kuwait', 'bahrain', 'iran', 'iraq', 'jordan', 'lebanon', 'israel',
  'palestine', 'state of palestine', 'syria', 'yemen', 'oman',
  // South Asia (India is shippable)
  'pakistan', 'bangladesh', 'sri lanka', 'nepal', 'bhutan', 'maldives', 'afghanistan'
];
// Names that contain a blocked name but ARE shippable
var KIT_COUNTRY_EXCEPTIONS = ['papua new guinea'];

var KIT_STREET_RE = /\b(road|rd|street|st|avenue|ave|lane|ln|drive|dr|close|way|court|ct|crescent|place|pl|terrace|gardens|grove|square|park|hill|row|walk|mews|boulevard|blvd|house|flat|apartment|apt|unit|block|building|villa|tower|plot|sector|floor|suite|po box|colony|nagar|marg|chowk|society|estate|cottage|farm|barn|lodge|manor|view|rise|green|common|highway|hwy|bypass)\b/i;
var KIT_CHATTY_RE  = /\b(we|i|my|our|us|am|are|will|going|gone|away|please|pls|thanks|thank|hello|hi|hey|sorry|cannot|can't|cant|won't|tomorrow|today|tonight|yesterday|ok|okay|yes|no one|nobody|someone|receive|holiday|vacation|travel|travelling|traveling|busy|later|wait)\b/gi;

// "Côte d'Ivoire" → " cote d ivoire " (accents stripped, punctuation → spaces, padded for whole-name matching)
function _kitNormCountry(country) {
  return ' ' + String(country || '').toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g, '')
    .replace(/[^a-z]+/g, ' ').trim() + ' ';
}

// Two-letter codes (HubSpot can hold either a name or an ISO code) — only matched when the WHOLE value is the code
var KIT_UNSHIPPABLE_ISO = ['dz','ao','bj','bw','bf','bi','cv','cm','cf','td','km','cg','cd','dj','eg','gq','er','sz','et','ga','gm','gh','gn','gw','ci','ke','ls','lr','ly','mg','mw','ml','mr','mu','ma','mz','na','ne','ng','rw','st','sn','sc','sl','so','za','ss','sd','tz','tg','tn','ug','zm','zw','sa','qa','kw','bh','ir','iq','jo','lb','il','ps','sy','ye','om','pk','bd','lk','np','bt','mv','af'];

function _kitCountryBlocked(country) {
  var c = _kitNormCountry(country);
  if (c.trim() === '') return false;
  if (/^ [a-z]{2} $/.test(c)) return KIT_UNSHIPPABLE_ISO.indexOf(c.trim()) !== -1;
  if (KIT_COUNTRY_EXCEPTIONS.some(function(e) { return c.indexOf(' ' + e + ' ') !== -1; })) return false;
  return KIT_UNSHIPPABLE_COUNTRIES.some(function(b) { return c.indexOf(' ' + b + ' ') !== -1; });
}

// Learner is in a country we can't ship kits to → tell the CLS manager to change the course / roadmap
// (and leave a note on the deal). Emailed once per learner+kit per 6 hours so repeat clicks don't spam.
// Returns { clsName, clsEmail, emailSent, deduped }
function _kitNotifyCLSCountryBlocked(jlid, hsData, kitName, country, source) {
  var out = { clsName: '', clsEmail: '', emailSent: false, deduped: false };
  jlid = String(jlid || '').trim().toUpperCase();
  var d = hsData || {};
  out.clsName = String(d.clsManagerName || '').trim();

  var cache = CacheService.getScriptCache();
  var dedupeKey = 'KIT_BLOCK_ALERT_' + jlid + '_' + String(kitName || '').toLowerCase().replace(/[^a-z0-9]+/g, '');
  try { if (cache.get(dedupeKey)) { out.deduped = true; return out; } } catch(ce) {}

  try { out.clsEmail = out.clsName ? (findClsEmailByManagerName(out.clsName) || '') : ''; } catch(fe) {}
  var ops = (CONFIG.EMAIL && CONFIG.EMAIL.FROM) || 'hello@jet-learn.com';
  var firstName = out.clsName ? out.clsName.split(/\s+/)[0] : 'team';
  var row = function(k, v) { return '<tr><td style="padding:4px 16px 4px 0"><strong>' + k + '</strong></td><td>' + (v || '—') + '</td></tr>'; };

  try {
    sendTrackedEmail({
      to: out.clsEmail || ops,
      cc: out.clsEmail ? ops : undefined,
      subject: 'Action needed: kit can\'t be shipped to ' + (country || 'this country') + ' — ' + (d.learnerName || jlid),
      jlid: jlid,
      htmlBody:
        '<html><body style="font-family:sans-serif;font-size:14px;color:#1e293b;">' +
        '<p>Hi ' + firstName + ',</p>' +
        '<p>We need to send a <strong>' + (kitName || 'learning') + ' kit</strong> to the learner below, but their country ' +
        '(<strong>' + (country || 'unknown') + '</strong>) is <strong>outside our logistics operations</strong> — we cannot ship kits there.</p>' +
        '<p>Please speak to the parent and <strong>change the course or roadmap</strong> so it no longer depends on a physical kit ' +
        '(or agree another option with them), then let the kit team know.</p>' +
        '<table style="border-collapse:collapse;">' +
        row('JLID', jlid) + row('Learner', d.learnerName) + row('Parent', d.parentName) +
        row('Kit', kitName) + row('Country', country) + row('Found at', source || 'address request') +
        '</table>' +
        (out.clsEmail ? '' : '<p style="color:#b91c1c;">We could not find the CLS manager\'s email (' + (out.clsName || 'no CLS on the deal') + ') — sending to the ops inbox instead.</p>') +
        '<p>— JetLearn Operations Platform</p></body></html>'
    });
    out.emailSent = true;
  } catch(ee) { Logger.log('[KitTracking] CLS country-blocked email failed for ' + jlid + ': ' + ee.message); }

  try {
    if (d.dealId) {
      _addNoteToDeal(d.dealId,
        '[Kit Logistics] Cannot ship the ' + (kitName || '') + ' kit to ' + (country || 'this country') + ' — outside our logistics operations. ' +
        (out.emailSent ? ('CLS' + (out.clsName ? ' (' + out.clsName + ')' : '') + ' asked to change the course / roadmap.') : 'CLS could NOT be emailed — follow up manually.') +
        ' (found at: ' + (source || 'address request') + ')');
    }
  } catch(ne) { Logger.log('[KitTracking] country-blocked note failed: ' + ne.message); }

  if (out.emailSent) { try { cache.put(dedupeKey, '1', 21600); } catch(ce2) {} }
  Logger.log('[KitTracking] country blocked ' + jlid + ' (' + country + ') cls="' + out.clsName + '" email=' + out.clsEmail + ' sent=' + out.emailSent);
  return out;
}

// Explicit "Email CLS" button on the red banner.
function ktNotifyCLSShipBlocked(jlid, kitName) {
  try {
    jlid = String(jlid || '').trim().toUpperCase();
    if (!jlid) return { success: false, message: 'JLID required' };
    var hs = fetchHubspotByJlid(jlid, true);
    if (!hs || !hs.success || !hs.data) return { success: false, message: 'HubSpot lookup failed for ' + jlid };
    if (!_kitCountryBlocked(hs.data.country)) return { success: false, message: (hs.data.country || 'This country') + ' is not on the blocked list.' };
    var r = _kitNotifyCLSCountryBlocked(jlid, hs.data, kitName, hs.data.country, 'kit tracking');
    return { success: true, clsName: r.clsName, clsEmail: r.clsEmail, emailSent: r.emailSent, deduped: r.deduped };
  } catch(e) {
    Logger.log('[KitTracking] ktNotifyCLSShipBlocked ERROR: ' + e.message);
    return { success: false, message: e.message };
  }
}

// 'Rejected: …' (ops refused it) or 'Closed: …' (row superseded) — both leave the row out of
// the normal Requested/Received flow but visible in the Asking Address tab.
function _kitIsClosedAddrStatus(status) {
  return /^(Rejected|Closed)\b/.test(String(status || '').trim());
}

// Heuristic "is this actually a postal address?" — catches replies like
// "we are going away on 16th October, no one will be there" being saved as an address.
function _kitLooksLikeAddress(text) {
  var t = String(text || '').replace(/\s+/g, ' ').trim();
  if (t.length < 10)  return { ok: false, reason: 'too short to be a full address' };
  if (t.length > 400) return { ok: false, reason: 'too long to be an address' };
  if (!/[A-Za-z]/.test(t)) return { ok: false, reason: 'has no street or place name' };

  var score = 0;
  if (/\d/.test(t)) score += 2;                                                   // house number / postcode
  if (KIT_STREET_RE.test(t)) score += 2;                                          // street / building word
  if ((t.match(/,/g) || []).length >= 2) score += 1;                              // comma-separated parts
  if (/\b[A-Z]{1,2}\d[A-Z\d]?\s*\d[A-Z]{2}\b/i.test(t)) score += 3;               // UK postcode
  if (/\b\d{5}(?:-\d{4})?\b/.test(t) || /\b\d{6}\b/.test(t)) score += 2;          // US ZIP / India PIN

  var chatty = (t.match(KIT_CHATTY_RE) || []).length;
  if (chatty >= 2 && score < 5) return { ok: false, reason: 'reads like a message, not an address' };
  if (score < 3) return { ok: false, reason: 'does not look like a full address' };
  return { ok: true };
}

// Structured form fields → same test on the combined text, plus a basic address-line check.
function _kitValidateStructuredAddress(p) {
  p = p || {};
  var line = String(p.address || '').trim();
  if (line.length < 4 || !/[A-Za-z0-9]/.test(line)) {
    return { ok: false, message: 'Please enter your full street address.' };
  }
  // The address line has to stand on its own — the city/postcode below must not rescue a sentence or gibberish
  if ((line.match(KIT_CHATTY_RE) || []).length >= 2) {
    return { ok: false, message: 'That doesn\'t look like a delivery address (reads like a message, not an address). Please enter your house number and street.' };
  }
  if (!/\d/.test(line) && !KIT_STREET_RE.test(line) && line.split(/\s+/).length < 2) {
    return { ok: false, message: 'That doesn\'t look like a delivery address. Please enter your house number and street.' };
  }
  var combined = [line, p.city, p.state, p.postalCode].filter(function(x) { return x && String(x).trim(); }).join(', ');
  var chk = _kitLooksLikeAddress(combined);
  if (!chk.ok) {
    return { ok: false, message: 'That doesn\'t look like a delivery address (' + chk.reason + '). Please enter your house number and street.' };
  }
  return { ok: true };
}

// Closes the single leftover address-first row (same JLID + same kit, no order yet) when an order
// is added through Add Kit Entry. Only acts when exactly one such row exists — never guesses.
function _kitCloseDanglingAddressRow(jlid, kitName, exceptRow) {
  jlid = String(jlid || '').trim().toUpperCase();
  if (!jlid) return;
  var sheet = _getKitSheet();
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return;
  var kitLow = String(kitName || '').trim().toLowerCase();
  var jlidCol = sheet.getRange(2, KIT_COL.JLID, lastRow - 1, 1).getValues();
  var candidates = [];
  jlidCol.forEach(function(r, i) {
    var rowIndex = i + 2;
    if (rowIndex === exceptRow || String(r[0] || '').trim().toUpperCase() !== jlid) return;
    var row = sheet.getRange(rowIndex, 1, 1, KIT_LAST_COL).getValues()[0];
    var st = String(row[KIT_COL.ADDR_STATUS - 1] || '').trim();
    var placed = String(row[KIT_COL.ORDER_PLACED - 1] || '').trim().toUpperCase() === 'TRUE';
    var hasOrderDate = !!row[KIT_COL.DATE_OF_ORDER - 1];
    var sameKit = String(row[KIT_COL.KIT - 1] || '').trim().toLowerCase() === kitLow;
    if (!placed && !hasOrderDate && sameKit && (st === 'Requested' || st === 'Received')) candidates.push(rowIndex);
  });
  if (candidates.length === 1) {
    sheet.getRange(candidates[0], KIT_COL.ADDR_STATUS).setValue('Closed: Order placed separately');
    sheet.getRange(candidates[0], KIT_COL.NUDGE_STAGE).setValue('');
    Logger.log('[KitTracking] closed dangling address row ' + candidates[0] + ' for ' + jlid + ' (order added on row ' + exceptRow + ')');
  } else if (candidates.length > 1) {
    Logger.log('[KitTracking] ' + candidates.length + ' open address rows for ' + jlid + ' — left as is, close manually');
  }
}

// ── Record that the public address page was opened (called from the JSON
// API's addressFormContext branch, every time the page loads/reloads) ────────
// Best-effort and silent — link-open tracking must never affect what the
// parent sees on the page.
function recordKitAddressLinkOpen(jlid) {
  try {
    if (!jlid) return;
    var rowIndex = _findOpenKitRowByJlid(String(jlid).trim().toUpperCase());
    if (!rowIndex) return;

    // LINK_OPEN_COUNT/LINK_FIRST_OPENED_AT/LINK_LAST_OPENED_AT are contiguous
    // columns (38-40) — batch into one read + one write instead of the
    // previous ~5 separate getRange().getValue()/setValue() round trips.
    var sheet = _getKitSheet();
    var block = sheet.getRange(rowIndex, KIT_COL.LINK_OPEN_COUNT, 1, 3).getValues()[0];
    var count = block[0];
    count = (typeof count === 'number' && count > 0) ? count + 1 : 1;
    var firstOpened = block[1];
    var now = new Date();
    sheet.getRange(rowIndex, KIT_COL.LINK_OPEN_COUNT, 1, 3)
      .setValues([[count, firstOpened || now, now]]);
  } catch(e) {
    Logger.log('[KitTracking] recordKitAddressLinkOpen error: ' + e.message);
  }
}

// ── Public parent-facing "Track My Kit" page context ─────────────────────────
// Returns EVERY kit row for the JLID (order history — a learner can have
// multiple kits purchased over time), newest first by sheet row order (rows
// are appended chronologically). Unlike _findOpenKitRowByJlid (which
// deliberately refuses ambiguous/closed matches for the address flow), this
// intentionally shows all of them, including delivered/refunded ones.
// There's no live carrier API behind this (see chat) — it's a friendly
// display of exactly what ops has entered in the sheet.
function getKitTrackContext(jlid) {
  try {
    jlid = String(jlid || '').replace(/^"+|"+$/g, '').trim().toUpperCase();
    if (!jlid) return { success: false, message: 'Missing learner reference in this link.' };

    var sheet = _getKitSheet();
    var lastRow = sheet.getLastRow();
    if (lastRow < 2) return { success: false, message: 'No kit found for this link.' };

    // Read only this learner's rows: scan the JLID column (one narrow read) instead of pulling every row and column of the sheet.
    var jlidCol = sheet.getRange(2, KIT_COL.JLID, lastRow - 1, 1).getValues();
    var raw = [];
    for (var ji = 0; ji < jlidCol.length; ji++) {
      if (String(jlidCol[ji][0] || '').trim().toUpperCase() === jlid) raw.push(sheet.getRange(ji + 2, 1, 1, KIT_LAST_COL).getValues()[0]);
    }
    var _fmt = function(v) { return v ? Utilities.formatDate(new Date(v), Session.getScriptTimeZone(), 'MMM d, yyyy') : ''; };
    var learnerName = '';
    var kits = [];

    for (var i = 0; i < raw.length; i++) {
      var r = raw[i];
      if (String(r[KIT_COL.JLID - 1] || '').trim().toUpperCase() !== jlid) continue;

      learnerName = String(r[KIT_COL.LEARNER_NAME - 1] || '').trim() || learnerName;
      var addrStatus     = String(r[KIT_COL.ADDR_STATUS - 1]     || '').trim();
      // 'TRUE' via ORDER_PLACED covers rows created through Mark Order Placed;
      // DATE_OF_ORDER falls back for older rows whose order predates that flag
      // (order date was filled at Add Entry time, before this pipeline existed).
      var orderPlaced    = String(r[KIT_COL.ORDER_PLACED - 1]    || '').trim().toUpperCase() === 'TRUE'
                            || !!r[KIT_COL.DATE_OF_ORDER - 1];
      var deliveryDate   = r[KIT_COL.DELIVERY_DATE - 1];
      var isRefunded     = String(r[KIT_COL.REFUNDED - 1]        || '').trim().toUpperCase() === 'TRUE';
      // Address is confirmed under any of: the current 'Received' status, the
      // older 'Verified' status, or simply having a delivery address on file
      // at all (belt-and-braces for legacy rows with an odd/blank status).
      var addrConfirmed = addrStatus === 'Received' || addrStatus === 'Verified'
                            || !!String(r[KIT_COL.DELIVERY_ADDRESS - 1] || '').trim();

      var stage = 'address_pending';
      if (isRefunded) stage = 'refunded';
      else if (deliveryDate) stage = 'delivered';
      else if (orderPlaced) stage = 'order_placed';
      else if (addrConfirmed) stage = 'address_received';

      kits.push({
        kitName: String(r[KIT_COL.KIT - 1] || '').trim(),
        stage: stage,
        orderDate: _fmt(r[KIT_COL.DATE_OF_ORDER - 1]),
        eta: _fmt(r[KIT_COL.ETA - 1]),
        deliveryDate: _fmt(deliveryDate),
        trackingNo: String(r[KIT_COL.ORDER_TRACKING_NO - 1] || '').trim(),
        trackingUrl: String(r[KIT_COL.ORDER_TRACKING_URL - 1] || '').trim(),
        store: String(r[KIT_COL.ORDER_STORE - 1] || '').trim()
      });
    }

    if (!kits.length) return { success: false, message: 'We could not find a kit for this link. Please contact JetLearn support.' };
    kits.reverse(); // newest (highest sheet row) first

    return {
      success: true,
      jlid: jlid,
      learnerName: learnerName,
      kits: kits
    };
  } catch(e) {
    Logger.log('[KitTracking] getKitTrackContext ERROR: ' + e.message);
    return { success: false, message: 'Something went wrong loading this page. Please contact JetLearn support.' };
  }
}

// Cached wrapper for the public Track My Kit API (2 minutes: a parent reopening the link or a chat-app link preview does not re-read the sheet).
function getKitTrackContextCached(jlid) {
  var id = String(jlid || '').replace(/^"+|"+$/g, '').trim().toUpperCase();
  var cache = CacheService.getScriptCache();
  var key = 'trackCtx_' + id;
  try { var hit = id ? cache.get(key) : null; if (hit) return JSON.parse(hit); } catch (e) {}
  var ctx = getKitTrackContext(id);
  if (ctx && ctx.success) { try { cache.put(key, JSON.stringify(ctx), 120); } catch (e2) {} }
  return ctx;
}

// Short public URL for the Track My Kit page — sent to parents once the
// order is placed so they actually have a way to reach it (see
// markKitOrderPlaced below).
function getKitTrackLink(jlid, learnerName) {
  var url = 'https://jetlearn-kit-links.web.app/track/' + encodeURIComponent(jlid);
  // First name only, so the page can greet the learner instantly instead of waiting for the backend (same trick as the address link;
  // WATI rejects URLs with percent-encoded spaces, hence a single word).
  var first = String(learnerName || '').trim().split(/\s+/)[0];
  if (first) url += '?name=' + encodeURIComponent(first);
  return url;
}

// ── Country → Amazon storefront domain ────────────────────────────────
// Best-effort lookup, case/whitespace-insensitive on the HubSpot country
// value. Falls back to amazon.com (global) if the country isn't mapped —
// ops should double-check the fallback case manually.
var KIT_AMAZON_DOMAINS = {
  'united states': 'amazon.com', 'usa': 'amazon.com', 'us': 'amazon.com',
  'united kingdom': 'amazon.co.uk', 'uk': 'amazon.co.uk',
  'india': 'amazon.in',
  'germany': 'amazon.de',
  'italy': 'amazon.it',
  'france': 'amazon.fr',
  'spain': 'amazon.es',
  'canada': 'amazon.ca',
  'australia': 'amazon.com.au',
  'japan': 'amazon.co.jp',
  'united arab emirates': 'amazon.ae', 'uae': 'amazon.ae',
  'saudi arabia': 'amazon.sa',
  'netherlands': 'amazon.nl',
  'sweden': 'amazon.se',
  'poland': 'amazon.pl',
  'belgium': 'amazon.com.be',
  'singapore': 'amazon.sg',
  'mexico': 'amazon.com.mx',
  'brazil': 'amazon.com.br',
  'turkey': 'amazon.com.tr',
  'egypt': 'amazon.eg',
  'south africa': 'amazon.com' // no local Amazon storefront
};
function _kitAmazonDomainForCountry(country) {
  var key = String(country || '').trim().toLowerCase();
  return KIT_AMAZON_DOMAINS[key] || 'amazon.com';
}

// Reads the LATEST "Learner Address Submissions" row for a JLID (that sheet
// stores Address/City/State/PostalCode/Country as separate columns from the
// original public-form submission — see LearnerAddressFormService.js). Newest
// first, since a parent could have resubmitted more than once. Returns null
// if this JLID never came through that form (e.g. address entered manually
// by ops in Add Kit Entry) — caller falls back to the flattened string.
// Was reading all 9 columns for every row in the (append-only, ever-growing)
// submissions log just to match one JLID column — same class of bug fixed
// in _findOpenKitRowByJlid (2026-07-30). Now reads only the JLID column
// first to find the matching row, then a small targeted 5-column read for
// just that row.
function _getStructuredAddressForJlid(jlid) {
  try {
    var sheet = _lafGetLogSheet();
    var lastRow = sheet.getLastRow();
    if (lastRow < 2) return null;
    var jlidCol = sheet.getRange(2, 2, lastRow - 1, 1).getValues(); // B — JLID only
    var jlidUpper = String(jlid).trim().toUpperCase();
    var matchRow = -1;
    for (var i = jlidCol.length - 1; i >= 0; i--) {
      if (String(jlidCol[i][0] || '').trim().toUpperCase() === jlidUpper) { matchRow = i + 2; break; }
    }
    if (matchRow < 0) return null;
    // Cols 3-14: Parent Name, Contact, Learner, Email, Address, City, State, PostalCode, Country, Deal ID, HS Notes, PATCH Status
    var row = sheet.getRange(matchRow, 3, 1, 9).getValues()[0]; // C:K
    return {
      parentName:    String(row[0] || '').trim(),
      parentContact: String(row[1] || '').trim(),
      email:         String(row[3] || '').trim(),
      address:       String(row[4] || '').trim(),
      city:          String(row[5] || '').trim(),
      state:         String(row[6] || '').trim(),
      postalCode:    String(row[7] || '').trim(),
      country:       String(row[8] || '').trim()
    };
  } catch(e) {
    Logger.log('[KitTracking] _getStructuredAddressForJlid error: ' + e.message);
    return null;
  }
}

// ── "Order Details" panel — everything ops needs to actually place the
// order (Amazon or otherwise) for one kit, without opening the sheet.
// Pulls parent name/phone/email from HubSpot (not stored in the Kit sheet
// itself) plus the delivery address and kit/country already on the row.
function getKitOrderDetails(rowIndex) {
  if (!rowIndex) return { success: false, message: 'No rowIndex' };
  try {
    var _odCacheKey = 'kitOD_' + rowIndex;
    var _odCache = CacheService.getScriptCache();
    var _odCached = _odCache.get(_odCacheKey);
    if (_odCached) {
      try { return JSON.parse(_odCached); } catch(_) {}
    }
    var sheet = _getKitSheet();
    var row = sheet.getRange(rowIndex, 1, 1, KIT_LAST_COL).getValues()[0];
    var jlid = String(row[KIT_COL.JLID - 1] || '').trim();
    var learnerName = String(row[KIT_COL.LEARNER_NAME - 1] || '').trim();
    var kitName = String(row[KIT_COL.KIT - 1] || '').trim();
    var deliveryAddress = String(row[KIT_COL.DELIVERY_ADDRESS - 1] || '').trim();
    var sheetCountry = String(row[3] || '').trim(); // col D — Country

    if (!deliveryAddress) {
      return { success: false, message: 'No delivery address on file for this row yet — request/verify the address first.' };
    }

    // Read cached parent contact from Kit sheet (written when address was received)
    var parentName  = String(row[KIT_COL.PARENT_NAME  - 1] || '').trim();
    var parentPhone = String(row[KIT_COL.PARENT_PHONE - 1] || '').trim();
    var parentEmail = String(row[KIT_COL.PARENT_EMAIL - 1] || '').trim();
    var country = sheetCountry;

    // Also check Learner Address Submissions sheet — has parentName/Contact from v9.87+
    var structured = jlid ? _getStructuredAddressForJlid(jlid) : null;
    if (structured) {
      parentName  = parentName  || structured.parentName    || '';
      parentPhone = parentPhone || structured.parentContact || '';
    }

    // Only call HubSpot if both Kit sheet and submissions sheet are empty (old rows)
    if (jlid && (!parentName || !parentPhone)) {
      var hs = fetchHubspotByJlid(jlid, true);
      if (hs && hs.success && hs.data) {
        parentName  = parentName  || hs.data.parentName    || '';
        parentPhone = parentPhone || hs.data.parentContact || '';
        parentEmail = parentEmail || hs.data.parentEmail   || '';
        country = hs.data.country || sheetCountry;
        // Backfill Kit sheet so next open is instant
        try {
          if (hs.data.parentName)    sheet.getRange(rowIndex, KIT_COL.PARENT_NAME).setValue(hs.data.parentName);
          if (hs.data.parentContact) sheet.getRange(rowIndex, KIT_COL.PARENT_PHONE).setValue(hs.data.parentContact);
          if (hs.data.parentEmail)   sheet.getRange(rowIndex, KIT_COL.PARENT_EMAIL).setValue(hs.data.parentEmail);
        } catch(_bf) {}
      }
    }

    var _odResult = {
      success: true,
      jlid: jlid,
      learnerName: learnerName,
      kitName: kitName,
      parentName: parentName,
      parentPhone: parentPhone,
      parentEmail: parentEmail,
      country: (structured && structured.country) || country,
      deliveryAddress: deliveryAddress,
      addressLine: structured ? structured.address : '',
      city: structured ? structured.city : '',
      state: structured ? structured.state : '',
      postalCode: structured ? structured.postalCode : '',
      amazonDomain: _kitAmazonDomainForCountry((structured && structured.country) || country)
    };
    try { _odCache.put(_odCacheKey, JSON.stringify(_odResult), 300); } catch(_) {}
    return _odResult;
  } catch(e) {
    Logger.log('[KitTracking] getKitOrderDetails ERROR: ' + e.message);
    return { success: false, message: e.message };
  }
}

// Sends the "track your kit" link via WhatsApp. Uses template
// 'kit_tracking_link_v1' (named params: ParentName / kit_name / track_link)
// — NOT YET CREATED IN WATI. Create it there and get it Meta-approved before
// this will actually send; until then sendWatiMessage will fail and this
// logs the failure without throwing, matching every other WATI send in this
// file (see chat history — approval always happens in the WATI dashboard,
// never in code).
// Tries the body-link template first (kit_tracking_link_v1 — full URL in a
// {{track_link}} body variable). If that template doesn't exist/isn't
// approved yet, falls back to the button variant (kit_tracking_link_btn_v1 —
// a dynamic-URL CTA button whose Meta-imposed single {{1}} suffix carries
// just the JLID, appended to a fixed base URL set on the button itself in
// WATI). Meta sometimes rejects a bare URL sitting in body text but allows
// the same URL as a proper button, so having both ready covers whichever
// one clears approval — only one needs to actually exist in WATI for this
// to work; the other attempt just fails and falls through harmlessly.
function sendKitTrackingLinkWhatsApp(phone, parentName, kitName, jlid, learnerName) {
  try {
    var bodyRes = sendWatiMessage(phone, 'kit_tracking_link_v1', [
      { name: 'ParentName',  value: parentName || '' },
      { name: 'kit_name',    value: kitName || '' },
      { name: 'track_link',  value: getKitTrackLink(jlid, learnerName) }
    ]);
    if (bodyRes && bodyRes.success) return bodyRes;
    Logger.log('[KitTracking] kit_tracking_link_v1 send failed, trying button variant: ' + (bodyRes && bodyRes.message));
  } catch(e) {
    Logger.log('[KitTracking] kit_tracking_link_v1 error, trying button variant: ' + e.message);
  }
  try {
    return sendWatiMessage(phone, 'kit_tracking_link_btn_v1', [
      { name: 'ParentName', value: parentName || '' },
      { name: 'kit_name',   value: kitName || '' },
      { name: '1',          value: jlid || '' }
    ]);
  } catch(e2) {
    Logger.log('[KitTracking] kit_tracking_link_btn_v1 error: ' + e2.message);
    return { success: false, message: e2.message };
  }
}

// ── "Send Tracking Link" action — WhatsApp + Email, on demand ────────────────
// Called from the Kits table's "Send Tracking Link" button. fetchHubspotByJlid
// only exposes a single parentContact/parentEmail (not the multi-contact fan-out
// sendKitAddressVerifyRequest does via a separate HubSpot associations call),
// so this reaches the primary contact only — same reach as the automatic
// order-placed notice.
function sendKitTrackingLink(rowIndex) {
  if (!rowIndex) return { success: false, message: 'No rowIndex' };
  try {
    var sheet = _getKitSheet();
    var row = sheet.getRange(rowIndex, 1, 1, KIT_LAST_COL).getValues()[0];
    var jlid = String(row[KIT_COL.JLID - 1] || '').trim();
    var kitName = String(row[KIT_COL.KIT - 1] || '').trim();
    if (!jlid) return { success: false, message: 'This row has no JLID.' };

    var hs = fetchHubspotByJlid(jlid);
    if (!hs || !hs.success || !hs.data) return { success: false, message: 'Could not look up learner in HubSpot.' };
    var d = hs.data;

    var whatsappSent = false, emailSent = false;
    var phone = _normalisePhone(d.parentContact || '');
    if (phone) {
      var waRes = sendKitTrackingLinkWhatsApp(phone, d.parentName, kitName, jlid, d.learnerName);
      whatsappSent = !!(waRes && waRes.success);
    }

    var emailRes = sendKitTrackingLinkEmail({
      parentEmail: d.parentEmail,
      parentName: d.parentName,
      learnerName: d.learnerName,
      kitName: kitName,
      jlid: jlid,
      trackLink: getKitTrackLink(jlid, d.learnerName)
    });
    emailSent = !!(emailRes && emailRes.success);

    Logger.log('[KitTracking] sendKitTrackingLink jlid=' + jlid + ' whatsappSent=' + whatsappSent + ' emailSent=' + emailSent);
    if (!whatsappSent && !emailSent) {
      return { success: false, message: 'Could not send via WhatsApp or email — check the WATI template is approved and the deal has a valid phone/email.' };
    }
    return { success: true, whatsappSent: whatsappSent, emailSent: emailSent };
  } catch(e) {
    Logger.log('[KitTracking] sendKitTrackingLink ERROR: ' + e.message);
    return { success: false, message: e.message };
  }
}

// ── Urgency tier from HubSpot module_start_date ──────────────────────────────
// Frozen at Day 0 (address-request time) — drives the nudge cadence in
// checkKitAddressNudges(). Falls back to 'default' when the start date is
// missing or unparseable.
function _kitComputeNudgeTier(moduleStartDateStr) {
  if (!moduleStartDateStr) return 'default';
  var startDate = (moduleStartDateStr instanceof Date) ? moduleStartDateStr : new Date(moduleStartDateStr);
  if (isNaN(startDate.getTime())) return 'default';
  startDate.setHours(0, 0, 0, 0);
  var today = new Date();
  today.setHours(0, 0, 0, 0);
  var daysToStart = Math.floor((startDate - today) / 86400000);
  if (daysToStart <= 7) return 'urgent';
  if (daysToStart <= 21) return 'medium';
  return 'default';
}

// ── Send the WhatsApp address-request link ───────────────────────────────────
// Uses the new branded short link (jetlearn-kit-links.web.app/kit/{JLID}) via
// getAddressFormLink() (LearnerAddressFormService.js). Falls back to the older
// free-text 'migration_address_template' if the new 'kit_address_request_link'
// WATI template hasn't been approved yet in the WATI dashboard.
// Makey Makey needs household materials bought by the parent: send the list (PDF is attached to the WATI template)
// when we first ask for the address, send the kit, or ask them to buy it. ONE TIME ONLY per learner and number. Never blocks the main message.
function sendMakeyMaterialsList(phone, parentName, learnerName, kitName) {
  try {
    if (!phone || !/makey/i.test(String(kitName || ''))) return false;
    var store = PropertiesService.getScriptProperties();
    var key = 'MAKEY_LIST_' + String(phone).replace(/\D/g, '').slice(-10) + '_' + String(learnerName || '').trim().toLowerCase();
    if (store.getProperty(key)) return false;
    var res = sendWatiMessage(phone, 'migration_makey_makey_requirement', [
      { name: 'Parent',  value: String(parentName || 'Parent') },
      { name: 'Learner', value: String(learnerName || 'your child') }
    ]);
    if (res && res.success === false) { Logger.log('[Makey list] not sent: ' + (res.error || res.message || '')); return false; }
    store.setProperty(key, new Date().toISOString());
    return true;
  } catch (e) {
    Logger.log('[Makey list] ' + e.message);
    return false;
  }
}

function sendKitAddressLinkWhatsApp(phone, parentName, kitName, jlid, learnerName, useHsForm) {
  try {
    var linkRes = getAddressFormLink(jlid, learnerName, useHsForm);
    var link = (linkRes && linkRes.success) ? linkRes.url : '';
    if (link) {
      // This template uses NUMBERED placeholders ({{1}}/{{2}}/{{3}}), so the
      // param `name` must literally be "1"/"2"/"3" — WATI's own paramName
      // convention for numbered templates, not a descriptive label. Named
      // labels here caused a silent rejection ("cannot have typos or blank
      // text") despite looking correct.
      var wRes = sendWatiMessage(phone, 'kit_address_request_link_v2', [
        { name: 'ParentName', value: parentName },
        { name: 'kit_name', value: kitName    },
        { name: 'address_link', value: link       }
      ]);
      if (wRes && wRes.success) return wRes;
      Logger.log('[KitTracking] kit_address_request_link send failed, falling back to migration_address_template: ' + (wRes && wRes.error));
    }
  } catch(e) {
    Logger.log('[KitTracking] sendKitAddressLinkWhatsApp error, falling back: ' + e.message);
  }
  // Fallback — template not yet approved or link build failed
  return sendWatiMessage(phone, 'migration_address_template', [
    { name: 'Parent',   value: parentName },
    { name: 'Kit_type', value: kitName    }
  ]);
}

// ── Send the yes/no address-reconfirm quick-reply template ───────────────────
// Used instead of the plain address-link ask when HubSpot already has an
// address on file — lets the parent confirm it's still correct with one tap
// instead of retyping everything. "No" falls through to the full link flow
// (see handleKitAddressReconfirmReply below).
function sendKitAddressReconfirmWhatsApp(phone, parentName, kitName, existingAddress) {
  // v2 template uses NAMED placeholders ({{Parent}}, {{kit_name}}, {{address}})
  // instead of numbered ({{1}}/{{2}}/{{3}}) — the param `name` here must match
  // the placeholder name exactly (case-sensitive), unlike numbered templates
  // where WATI maps by array order regardless of the name label.
  return sendWatiMessage(phone, 'kit_address_reconfirm_v2', [
    { name: 'Parent',   value: parentName      },
    { name: 'kit_name', value: kitName         },
    { name: 'address',  value: existingAddress }
  ]);
}

// ── Manually trigger a yes/no reconfirm using the address ALREADY on file in
// OUR OWN sheet (not a fresh HubSpot lookup — that's permanently blocked).
// Called from the "Verify Address" button when an address already exists
// for this kit (e.g. entered directly in the Add Kit Entry form, or via
// Kit-1 already Verified) and you just want a quick parent yes/no rather
// than starting a whole new address-request round-trip.
function sendKitAddressVerifyRequest(jlid, rowIndex) {
  try {
    jlid = String(jlid || '').trim().toUpperCase();
    if (!jlid) return { success: false, message: 'JLID required.' };

    if (!rowIndex || rowIndex <= 0) rowIndex = _findOpenKitRowByJlid(jlid);
    if (!rowIndex) return { success: false, message: 'No Kit Tracking row found for ' + jlid + '.' };

    var sheet = _getKitSheet();
    var existingAddress = String(sheet.getRange(rowIndex, KIT_COL.DELIVERY_ADDRESS).getValue() || '').trim();
    if (!existingAddress) return { success: false, message: 'No address on file for this kit yet — use "Request via WhatsApp" instead.' };

    var hs = fetchHubspotByJlid(jlid);
    if (!hs || !hs.success) return { success: false, message: 'HubSpot lookup failed for ' + jlid };
    var d = hs.data;
    var phone = _normalisePhone(d.parentContact || '');
    if (!phone) return { success: false, message: 'No phone number for ' + jlid };

    // Reach every contact on the deal, same as the main address-request flow
    var allPhones = [];
    if (d.dealId) {
      try {
        var phoneRes = getPhoneNumbersForDeal(d.dealId);
        allPhones = (phoneRes && phoneRes.all) ? phoneRes.all.map(function(p) { return _normalisePhone(p.replace(/\s*\(.*\)$/, '')); }) : [];
      } catch(pe) { Logger.log('[KitTracking] getPhoneNumbersForDeal failed: ' + pe.message); }
    }
    var phoneSet = {};
    var phonesToMessage = [];
    [phone].concat(allPhones).forEach(function(p) {
      if (p && !phoneSet[p]) { phoneSet[p] = true; phonesToMessage.push(p); }
    });

    var kitName = String(sheet.getRange(rowIndex, KIT_COL.KIT).getValue() || '');
    var anySent = false;
    var wRes = null;
    phonesToMessage.forEach(function(p) {
      var res = sendKitAddressReconfirmWhatsApp(p, d.parentName || '', kitName, existingAddress);
      if (res && res.success) { anySent = true; sendMakeyMaterialsList(p, d.parentName, d.learnerName, kitName); }
      if (!wRes) wRes = res;
    });
    if (!anySent) return { success: false, message: 'WATI send failed: ' + (wRes && wRes.error ? wRes.error : 'Unknown') };

    // Set to Requested + stamp nudge fields so it's tracked like any other
    // address ask (shows in Asking Address tab, gets nudged if no reply).
    sheet.getRange(rowIndex, KIT_COL.ADDR_STATUS).setValue('Requested');
    sheet.getRange(rowIndex, KIT_COL.PHONE_SENT_TO).setValue(phonesToMessage.join(','));
    var alreadyRequestedAt = sheet.getRange(rowIndex, KIT_COL.ADDR_REQUESTED_AT).getValue();
    if (!alreadyRequestedAt) {
      var tier = _kitComputeNudgeTier(d.startingDate || d.moduleStartDate);
      sheet.getRange(rowIndex, KIT_COL.ADDR_REQUESTED_AT).setValue(new Date());
      sheet.getRange(rowIndex, KIT_COL.MODULE_START_DATE).setValue(d.startingDate || '');
      sheet.getRange(rowIndex, KIT_COL.NUDGE_TIER).setValue(tier);
    }
    sheet.getRange(rowIndex, KIT_COL.NUDGE_STAGE).setValue('whatsapp_sent');
    sheet.getRange(rowIndex, KIT_COL.NUDGE_STAGE_AT).setValue(new Date());

    Logger.log('[KitTracking] Verify-address reconfirm sent for ' + jlid);
    return { success: true };
  } catch(e) {
    Logger.log('[KitTracking] sendKitAddressVerifyRequest ERROR: ' + e.message);
    return { success: false, message: e.message };
  }
}

// ── Handle the reply to the yes/no address-reconfirm template ────────────────
// Called from doPost's WATI webhook routing (Code.js) when the parent taps
// "Yes, Same Address" or "No, Need To Update". Matches by phone against rows
// still ADDR_STATUS='Requested' (mirrors handleKitReply's matching pattern).
function handleKitAddressReconfirmReply(waId, buttonText) {
  try {
    var normPhone = _normalisePhone(waId);
    if (!normPhone) return;

    var sheet = _getKitSheet();
    var lastRow = sheet.getLastRow();
    if (lastRow < 2) return;

    var raw = sheet.getRange(2, 1, lastRow - 1, KIT_LAST_COL).getValues();
    var matched = false;
    var nearMisses = [];
    raw.forEach(function(row, idx) {
      var rowIndex     = idx + 2;
      var addrStatus   = String(row[KIT_COL.ADDR_STATUS - 1]   || '').trim();
      // PHONE_SENT_TO may hold multiple comma-joined numbers (every contact
      // the request fanned out to) — split BEFORE normalising each one, since
      // normalising the raw comma-joined string first would strip the comma
      // and merge all numbers into one unmatchable blob.
      var phonesOnRow = String(row[KIT_COL.PHONE_SENT_TO - 1] || '')
        .split(',').map(function(p) { return _normalisePhone(p); }).filter(Boolean);
      var phoneHit = phonesOnRow.indexOf(normPhone) > -1;
      if (phoneHit && addrStatus !== 'Requested') {
        nearMisses.push('row=' + rowIndex + ' jlid=' + (row[KIT_COL.JLID - 1] || '') + ' addrStatus="' + addrStatus + '"');
      }
      if (addrStatus !== 'Requested' || !phoneHit) return;
      matched = true;

      var jlid        = String(row[KIT_COL.JLID - 1]         || '').trim();
      var kitName     = String(row[KIT_COL.KIT - 1]           || '').trim();
      var learnerName = String(row[KIT_COL.LEARNER_NAME - 1]  || '').trim();
      var hs = jlid ? fetchHubspotByJlid(jlid) : null;
      var parentName = (hs && hs.success && hs.data) ? hs.data.parentName : '';

      if (buttonText === 'Yes, Same Address') {
        // The address was never cleared for the reconfirm path (see
        // requestKitDeliveryAddress) — it's still sitting right there in
        // this row, exactly what was sent in the reconfirm message. No need
        // to re-fetch or rewrite it — just flip the status.
        sheet.getRange(rowIndex, KIT_COL.ADDR_STATUS).setValue('Received');
        sheet.getRange(rowIndex, KIT_COL.NUDGE_STAGE_AT).setValue(new Date());
        sheet.getRange(rowIndex, KIT_COL.ADDR_SUBMITTED_AT).setValue(new Date());
        try { _kitEnsureAddrCols(sheet); sheet.getRange(rowIndex, KIT_COL.ADDR_OUTCOME).setValue('confirmed'); } catch (oc) {}
        try {
          sendWatiMessage(normPhone, 'kit_address_received_confirmation', [
            { name: '1', value: parentName }, { name: '2', value: kitName }
          ]);
        } catch(we) { Logger.log('[KitTracking] reconfirm-yes confirmation send failed: ' + we.message); }
        Logger.log('[KitTracking] Address reconfirmed (same) row=' + rowIndex + ' jlid=' + jlid);

      } else if (buttonText === 'No, Need To Update') {
        try {
          sendKitAddressLinkWhatsApp(normPhone, parentName, kitName, jlid, learnerName);
        } catch(we2) { Logger.log('[KitTracking] reconfirm-no link send failed: ' + we2.message); }
        Logger.log('[KitTracking] Address reconfirm=No, sent fresh link row=' + rowIndex + ' jlid=' + jlid);
      }
    });
    if (!matched) {
      Logger.log('[KitTracking] handleKitAddressReconfirmReply: NO ROW MATCHED for waId=' + waId +
        ' normPhone=' + normPhone + ' button="' + buttonText + '"' +
        (nearMisses.length ? ' — near misses (phone matched, status wrong): ' + nearMisses.join('; ') : ' — no row had this phone in PHONE_SENT_TO at all'));
    }
  } catch(e) {
    Logger.log('[KitTracking] handleKitAddressReconfirmReply ERROR: ' + e.message);
  }
}

// ── Create a minimal Kit Tracking row (Learner + Kit + JLID only, no order
// details yet) — used so an address request can start the whole pipeline
// (Address column, timeline, nudges) BEFORE an order has actually been
// placed, matching the "address first, then order" workflow.
function _createBareKitRow(jlid, learnerName, kitName) {
  var sheet = _getKitSheet();
  var sheetLastRow = sheet.getLastRow();

  var lastDataRow = 1;
  if (sheetLastRow >= 2) {
    var colA = sheet.getRange(2, 1, sheetLastRow - 1, 1).getValues();
    for (var i = colA.length - 1; i >= 0; i--) {
      if (String(colA[i][0]).trim() !== '') { lastDataRow = i + 2; break; }
    }
  }

  var lastSrNo = 0;
  if (sheetLastRow >= 2) {
    var srValues = sheet.getRange(2, KIT_COL.SR_NO, sheetLastRow - 1, 1).getValues();
    srValues.forEach(function(r) {
      var v = parseInt(r[0], 10);
      if (!isNaN(v) && v > lastSrNo) lastSrNo = v;
    });
  }

  var writeRow = lastDataRow + 1;
  sheet.getRange(writeRow, KIT_COL.SR_NO).setValue(lastSrNo + 1);
  sheet.getRange(writeRow, KIT_COL.LEARNER_NAME).setValue(learnerName || '');
  sheet.getRange(writeRow, KIT_COL.KIT).setValue(kitName || '');
  sheet.getRange(writeRow, KIT_COL.JLID).setValue(jlid || '');
  Logger.log('[KitTracking] _createBareKitRow: created row ' + writeRow + ' for ' + jlid);
  return writeRow;
}


var _kitAddrColsEnsured = false;
function _kitEnsureAddrCols(sheet) {
  if (_kitAddrColsEnsured) return;
  try {
    var have = sheet.getMaxColumns();
    if (have < KIT_COL.ADDR_OUTCOME) sheet.insertColumnsAfter(have, KIT_COL.ADDR_OUTCOME - have);
    [[KIT_COL.ADDR_PREV, 'Previous Address'], [KIT_COL.ADDR_OUTCOME, 'Address Outcome']].forEach(function(h) {
      var c = sheet.getRange(1, h[0]);
      if (!String(c.getValue() || '').trim()) c.setValue(h[1]);
    });
    _kitAddrColsEnsured = true;
  } catch (e) { Logger.log('[KitTracking] _kitEnsureAddrCols: ' + e.message); }
}

function _kitAddrNorm(a) { return String(a || '').toLowerCase().replace(/[^a-z0-9]/g, ''); }

// "confirmed" (parent tapped Yes, same address), "resubmitted_same", "updated" or "" (first address / nothing to compare).
function _kitAddrChange(status, address, prev, outcome) {
  if (String(status || '').trim() !== 'Received') return '';
  if (String(outcome || '') === 'confirmed') return 'confirmed';
  if (!String(prev || '').trim() || !String(address || '').trim()) return '';
  return _kitAddrNorm(prev) === _kitAddrNorm(address) ? 'resubmitted_same' : 'updated';
}

// ── One row per learner: a JLID that already has a row in Kit Tracking is always updated, never duplicated ──
// Newest row for the JLID, preferring one for the same kit. 0 = this JLID has no row yet.
function _findKitRowForReuse(jlid, kitName) {
  var sheet = _getKitSheet();
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return 0;
  var id = String(jlid || '').trim().toUpperCase();
  var kit = String(kitName || '').trim().toLowerCase();
  var jl = sheet.getRange(2, KIT_COL.JLID, lastRow - 1, 1).getValues();
  var kits = sheet.getRange(2, KIT_COL.KIT, lastRow - 1, 1).getValues();
  var any = 0, same = 0;
  for (var i = 0; i < jl.length; i++) {
    if (String(jl[i][0] || '').trim().toUpperCase() !== id) continue;
    any = i + 2;
    if (kit && String(kits[i][0] || '').trim().toLowerCase() === kit) same = i + 2;
  }
  return same || any;
}

// Is the row's previous order cycle finished (ordered / delivered / refunded)? Then a new request starts a fresh cycle on the same row.
function _kitRowCycleClosed(rowVals) {
  return String(rowVals[KIT_COL.ORDER_PLACED - 1] || '').trim().toUpperCase() === 'TRUE'
    || !!rowVals[KIT_COL.DELIVERY_DATE - 1]
    || String(rowVals[KIT_COL.REFUNDED - 1] || '').trim().toUpperCase() === 'TRUE';
}

// Full copy of a row before its values are overwritten, so earlier kits / orders are never lost.
function _kitArchiveRow(rowIndex, rowVals, why) {
  try {
    var ssId = PropertiesService.getScriptProperties().getProperty('SHEET_ID_KIT_TRACKING') || '17Jsa2Kl2AkI5SgtlITYGqb-Q-PxfzkNFzzG5HwBJp_Q';
    var ss = SpreadsheetApp.openById(ssId);
    var h = ss.getSheetByName('Kit Row History');
    if (!h) { h = ss.insertSheet('Kit Row History'); h.appendRow(['Archived At', 'Why', 'Row', 'JLID', 'Learner', 'Kit', 'Address', 'Order Placed At', 'Delivery Date', 'Whole row (JSON)']); }
    h.appendRow([new Date(), why, rowIndex, rowVals[KIT_COL.JLID - 1], rowVals[KIT_COL.LEARNER_NAME - 1], rowVals[KIT_COL.KIT - 1],
      rowVals[KIT_COL.DELIVERY_ADDRESS - 1], rowVals[KIT_COL.ORDER_PLACED_AT - 1] || '', rowVals[KIT_COL.DELIVERY_DATE - 1] || '',
      JSON.stringify(rowVals.map(function(v) { return v instanceof Date ? v.toISOString() : v; }))]);
  } catch (e) { Logger.log('[KitTracking] _kitArchiveRow: ' + e.message); }
}

var KIT_CYCLE_RESET = ['PRICE', 'SITE', 'DATE_OF_ORDER', 'ETA', 'DELIVERY_DATE', 'TIME_TAKEN', 'REASON', 'SUBSCRIPTION', 'ROADMAP', 'SENT_BY',
  'FOLLOWUP_SENT', 'FOLLOWUP_SENT_AT', 'PARENT_RESPONSE', 'FOLLOWUP2_SENT', 'FOLLOWUP2_SENT_AT', 'ESCALATED', 'ESCALATED_AT', 'REFUNDED',
  'ADDR_REQUESTED_AT', 'MODULE_START_DATE', 'NUDGE_TIER', 'NUDGE_STAGE', 'NUDGE_STAGE_AT', 'ORDER_PLACED', 'ORDER_PLACED_AT', 'ORDER_STORE',
  'ORDER_TRACKING_NO', 'ORDER_TRACKING_URL', 'REIMBURSEMENT', 'REIMBURSEMENT_AMOUNT', 'REIMBURSEMENT_INVOICE_LINK', 'REIMBURSEMENT_REASON',
  'REIMBURSEMENT_STATUS', 'REIMBURSEMENT_REQUESTED_AT', 'REIMBURSEMENT_PAID_AT', 'MANUAL_REMINDER_COUNT', 'MANUAL_REMINDER_LAST_AT'];

// Same row, new cycle: archive what was there, clear the order / follow-up state, keep the learner, address and parent contact.
function _kitResetRowForNewCycle(rowIndex, kitName, why) {
  var sheet = _getKitSheet();
  var vals = sheet.getRange(rowIndex, 1, 1, KIT_LAST_COL).getValues()[0];
  if (!_kitRowCycleClosed(vals)) {
    if (kitName && String(vals[KIT_COL.KIT - 1] || '').trim().toLowerCase() !== String(kitName).trim().toLowerCase()) sheet.getRange(rowIndex, KIT_COL.KIT).setValue(kitName);
    return false;
  }
  _kitArchiveRow(rowIndex, vals, why);
  KIT_CYCLE_RESET.forEach(function(k) { if (KIT_COL[k]) sheet.getRange(rowIndex, KIT_COL[k]).setValue(''); });
  if (kitName) sheet.getRange(rowIndex, KIT_COL.KIT).setValue(kitName);
  return true;
}

// What the Ask for Address box needs: is there an address on file for this JLID (and which row holds it)?
function getKitAddressOnFile(jlid) {
  try {
    var id = String(jlid || '').trim().toUpperCase();
    if (!id) return { success: false, message: 'JLID required.' };
    var sheet = _getKitSheet();
    var lastRow = sheet.getLastRow();
    if (lastRow < 2) return { success: true, onFile: false, rowIndex: 0 };
    var vals = sheet.getRange(2, 1, lastRow - 1, KIT_LAST_COL).getValues();
    var hit = 0, latest = 0;
    for (var i = vals.length - 1; i >= 0; i--) {
      if (String(vals[i][KIT_COL.JLID - 1] || '').trim().toUpperCase() !== id) continue;
      if (!latest) latest = i + 2;
      if (!hit && String(vals[i][KIT_COL.DELIVERY_ADDRESS - 1] || '').trim()) hit = i + 2;
    }
    if (!hit) return { success: true, onFile: false, rowIndex: latest };
    var r = vals[hit - 2];
    return {
      success: true, onFile: true, rowIndex: hit, address: String(r[KIT_COL.DELIVERY_ADDRESS - 1] || '').trim(),
      kit: String(r[KIT_COL.KIT - 1] || '').trim(), addrStatus: String(r[KIT_COL.ADDR_STATUS - 1] || '').trim(),
      ordered: String(r[KIT_COL.ORDER_PLACED - 1] || '').trim().toUpperCase() === 'TRUE', delivered: !!r[KIT_COL.DELIVERY_DATE - 1],
      refunded: String(r[KIT_COL.REFUNDED - 1] || '').trim().toUpperCase() === 'TRUE'
    };
  } catch (e) { return { success: false, message: e.message }; }
}

// "Place order" straight from the Ask for Address box: the address on file is used as it is. Puts the learner's row in
// "Address received - pending order" (starting a fresh cycle on the same row if the last kit was already ordered / delivered).
function prepareKitRowForNewOrder(jlid, kitName) {
  try {
    var id = String(jlid || '').trim().toUpperCase();
    if (!id || !kitName) return { success: false, message: 'JLID and kit are required.' };
    var f = getKitAddressOnFile(id);
    if (!f.success || !f.onFile) return { success: false, message: 'No address on file for ' + id + ' — request it first.' };
    var sheet = _getKitSheet();
    // The learner's row for THIS kit if there is one (a JLID can have older rows for other kits); otherwise the row that holds the address.
    var rowIndex = _findKitRowForReuse(id, kitName) || f.rowIndex;
    if (rowIndex !== f.rowIndex) {
      var src = sheet.getRange(f.rowIndex, 1, 1, KIT_LAST_COL).getValues()[0];
      var dst = sheet.getRange(rowIndex, KIT_COL.DELIVERY_ADDRESS).getValue();
      if (!String(dst || '').trim()) {
        ['DELIVERY_ADDRESS', 'ADDR_LINE', 'ADDR_CITY', 'ADDR_STATE', 'ADDR_POSTAL', 'PARENT_NAME', 'PARENT_PHONE', 'PARENT_EMAIL'].forEach(function(k) {
          if (KIT_COL[k] && KIT_COL[k] <= KIT_LAST_COL) sheet.getRange(rowIndex, KIT_COL[k]).setValue(src[KIT_COL[k] - 1]);
        });
      }
    }
    var reset = _kitResetRowForNewCycle(rowIndex, kitName, 'New order placed from the same row');
    sheet.getRange(rowIndex, KIT_COL.ADDR_STATUS).setValue('Received');
    var row = sheet.getRange(rowIndex, 1, 1, KIT_LAST_COL).getValues()[0];
    return { success: true, rowIndex: rowIndex, jlid: id, learnerName: String(row[KIT_COL.LEARNER_NAME - 1] || ''), kit: String(row[KIT_COL.KIT - 1] || kitName), startedNewCycle: reset };
  } catch (e) {
    Logger.log('[prepareKitRowForNewOrder] ' + e.message);
    return { success: false, message: e.message };
  }
}

// ── Request delivery address from parent via WATI ────────────────────────────
// Call before placing a kit order when HubSpot address is blank. If no
// rowIndex is given, reuses an existing open row for this JLID if one exists,
// otherwise creates a minimal row so the pipeline (Address column, timeline,
// nudges) starts tracking immediately — order details get filled in later
// via "Mark Order Placed".
// useHsForm: if true, always sends the older native HubSpot "Kit Address
// Form" share link (manual choice via the "Send Link Via" selector) instead
// of our own page, and skips the yes/no reconfirm (that's specific to our
// own page's flow) — just a straight link ask either way.
// Returns { success, addressSource, address, phone, needsWati, watiSent, rowIndex }
function requestKitDeliveryAddress(jlid, kitName, rowIndex, useHsForm, force, mode) {
  try {
    if (!jlid || !kitName) return { success: false, message: 'JLID and kit name required' };

    if (!rowIndex || rowIndex <= 0) {
      rowIndex = _findKitRowForReuse(String(jlid).trim().toUpperCase(), kitName) || 0;
    }

    var hs = fetchHubspotByJlid(jlid);
    if (!hs || !hs.success) return { success: false, message: 'HubSpot lookup failed for ' + jlid };

    var d           = hs.data;

    // Country is outside our logistics — don't ask the parent for an address we can't use. Nothing is sent to
    // the parent; the CLS manager is emailed to change the course / roadmap. `force` = ops knows better
    // (e.g. the parent has a shippable address in another country).
    if (!force && _kitCountryBlocked(d.country)) {
      var al = _kitNotifyCLSCountryBlocked(jlid, d, kitName, d.country, 'address request');
      return {
        success: false, shipBlocked: true, country: d.country,
        clsName: al.clsName, clsNotified: al.emailSent || al.deduped,
        message: 'We can\'t ship kits to ' + d.country + '. ' +
          (al.emailSent ? 'CLS' + (al.clsName ? ' (' + al.clsName + ')' : '') + ' has been emailed to change the course / roadmap.'
                        : (al.deduped ? 'CLS was already emailed about this recently.' : 'CLS could NOT be emailed — please follow up manually.'))
      };
    }
    var phone       = _normalisePhone(d.parentContact || '');
    var parentName  = d.parentName  || '';
    var learnerName = d.learnerName || '';

    if (!rowIndex || rowIndex <= 0) {
      rowIndex = _createBareKitRow(String(jlid).trim().toUpperCase(), learnerName, kitName);
    }

    // Reach EVERY contact on the deal (both parents/guardians), not just the
    // primary one — a deal can have multiple associated HubSpot contacts.
    var allPhones = [];
    var allEmails = [];
    if (d.dealId) {
      try {
        var phoneRes = getPhoneNumbersForDeal(d.dealId);
        allPhones = (phoneRes && phoneRes.all) ? phoneRes.all.map(function(p) { return _normalisePhone(p.replace(/\s*\(.*\)$/, '')); }) : [];
      } catch(pe) { Logger.log('[KitTracking] getPhoneNumbersForDeal failed: ' + pe.message); }
      try {
        var emailRes = getEmailsForDeal(d.dealId);
        allEmails = (emailRes && emailRes.all) ? emailRes.all : [];
      } catch(ee) { Logger.log('[KitTracking] getEmailsForDeal failed: ' + ee.message); }
    }
    // De-dupe phones, always include the primary contact first
    var phoneSet = {};
    var phonesToMessage = [];
    [phone].concat(allPhones).forEach(function(p) {
      if (p && !phoneSet[p]) { phoneSet[p] = true; phonesToMessage.push(p); }
    });

    if (phonesToMessage.length === 0) return { success: false, message: 'No phone number for ' + jlid };

    // Same learner, same row: if the last kit's cycle is finished, archive it and start the new one on this row.
    var startedNewCycle = false;
    if (rowIndex > 0) {
      try { startedNewCycle = _kitResetRowForNewCycle(rowIndex, kitName, 'New address request on the same row'); } catch (re) { Logger.log('[KitTracking] row reset failed: ' + re.message); }
    }

    // Check whether an address is already on file — from OUR OWN sheet, not
    // HubSpot (the HubSpot contact address fields are permanently blank here
    // due to a portal scope restriction we can't get lifted — see CHANGELOG
    // V7.90/91 — so _fetchContactAddress() would always return nothing and
    // silently kill the reconfirm feature). Never assume it's still current
    // — parents move — so we still always message the parent. But if there
    // IS an address, ask a quick yes/no reconfirm instead of making them
    // retype everything; "No" falls through to the full address-link flow.
    var existingAddrStr = '';
    if (!useHsForm && rowIndex > 0 && mode !== 'request') {
      try {
        existingAddrStr = String(_getKitSheet().getRange(rowIndex, KIT_COL.DELIVERY_ADDRESS).getValue() || '').trim();
      } catch(fae) { Logger.log('[KitTracking] existing-address lookup failed: ' + fae.message); }
    }

    var wRes = null;
    var anyWatiSent = false;
    phonesToMessage.forEach(function(p) {
      var res = existingAddrStr
        ? sendKitAddressReconfirmWhatsApp(p, parentName, kitName, existingAddrStr)
        : sendKitAddressLinkWhatsApp(p, parentName, kitName, jlid, learnerName, useHsForm);
      if (res && res.success) { anyWatiSent = true; sendMakeyMaterialsList(p, parentName, learnerName, kitName); }
      if (!wRes) wRes = res; // keep first result for the error message below
    });

    if (!anyWatiSent) {
      return { success: false, message: 'WATI send failed: ' + (wRes && wRes.error ? wRes.error : 'Unknown') };
    }

    // Fire the branded email in parallel with the WhatsApp send — both
    // channels go out together at request time, to every contact email found.
    try {
      var linkRes = getAddressFormLink(jlid, learnerName);
      if (linkRes && linkRes.success && allEmails.length > 0) {
        sendKitAddressReminderEmail({
          jlid: jlid, learnerName: learnerName, kitName: kitName,
          parentName: parentName, parentEmail: allEmails
        });
      }
    } catch(emErr) {
      Logger.log('[KitTracking] Parallel email send failed (non-fatal): ' + emErr.message);
    }

    // Cache pending request (TTL 8 hours) — for WATI free-text reply path
    var cachePayload = JSON.stringify({
      jlid:        jlid,
      kitName:     kitName,
      learnerName: learnerName,
      parentName:  parentName,
      rowIndex:    rowIndex || 0,
      requestedAt: new Date().toISOString()
    });
    CacheService.getScriptCache().put('KIT_ADDR_REQ_' + phone, cachePayload, 28800);

    // Add to ScriptProperties queue — poll trigger can enumerate even without sheet row
    _kitAddrQueueAdd({
      jlid:        jlid,
      kitName:     kitName,
      phone:       phone,
      parentName:  parentName,
      learnerName: learnerName,
      dealId:      d.dealId || '',
      rowIndex:    rowIndex || 0,
      requestedAt: new Date().toISOString()
    });

    // Update sheet if row provided
    if (rowIndex > 0) {
      try {
        var sheet2 = _getKitSheet();
        sheet2.getRange(rowIndex, KIT_COL.ADDR_STATUS).setValue('Requested');
        // Only blank the address when actually asking for a fresh one — the
        // reconfirm path (existingAddrStr set) keeps it, since "Yes, Same
        // Address" needs it still there to confirm against.
        var prevAddrNow = String(sheet2.getRange(rowIndex, KIT_COL.DELIVERY_ADDRESS).getValue() || '').trim();
        try {
          _kitEnsureAddrCols(sheet2);
          if (prevAddrNow) sheet2.getRange(rowIndex, KIT_COL.ADDR_PREV).setValue(prevAddrNow);
          sheet2.getRange(rowIndex, KIT_COL.ADDR_OUTCOME).setValue('');
        } catch (pe0) { Logger.log('[KitTracking] prev-address note failed: ' + pe0.message); }
        if (!existingAddrStr) {
          // asking for a fresh address: keep a copy of the old one in the history sheet before clearing it
          try {
            var prevRow = sheet2.getRange(rowIndex, 1, 1, KIT_LAST_COL).getValues()[0];
            if (String(prevRow[KIT_COL.DELIVERY_ADDRESS - 1] || '').trim()) _kitArchiveRow(rowIndex, prevRow, 'Address re-requested (old address kept here)');
          } catch (pa) {}
          sheet2.getRange(rowIndex, KIT_COL.DELIVERY_ADDRESS).setValue('');
        }
        // Store EVERY phone the reconfirm/link went to, comma-joined — not
        // just the primary — so a reply from any guardian on the deal
        // (not just the first) still matches back to this row.
        sheet2.getRange(rowIndex, KIT_COL.PHONE_SENT_TO).setValue(phonesToMessage.join(','));

        // Stamp nudge-pipeline fields — only on the FIRST request, so a resend
        // doesn't reset the Day-0 anchor or re-freeze the urgency tier.
        var alreadyRequestedAt = sheet2.getRange(rowIndex, KIT_COL.ADDR_REQUESTED_AT).getValue();
        if (!alreadyRequestedAt) {
          var tier = _kitComputeNudgeTier(d.startingDate || d.moduleStartDate);
          sheet2.getRange(rowIndex, KIT_COL.ADDR_REQUESTED_AT).setValue(new Date());
          sheet2.getRange(rowIndex, KIT_COL.MODULE_START_DATE).setValue(d.startingDate || '');
          sheet2.getRange(rowIndex, KIT_COL.NUDGE_TIER).setValue(tier);
          sheet2.getRange(rowIndex, KIT_COL.NUDGE_STAGE).setValue('whatsapp_sent');
          sheet2.getRange(rowIndex, KIT_COL.NUDGE_STAGE_AT).setValue(new Date());
        }
      } catch(se2) {}
    }

    // NOTE: previously PATCHed the deal's kit-status property to "Asked for
    // address" here. Removed — that property change re-triggers a legacy
    // external automation (native "Kit Address Form", hsforms.com link) that
    // predates this pipeline and isn't ours to control. We now own the whole
    // address-request flow through our own WATI templates, so this step just
    // caused a confusing duplicate message with the old wording/link.

    Logger.log('[KitTracking] Address request sent via WATI for ' + jlid + ' phone=' + phone);

    // Pre-warm the address form context cache so the parent's first page load
    // hits cache instead of paying the HubSpot round-trip latency.
    try {
      var _ctx = getAddressFormContext(jlid);
      if (_ctx && _ctx.success) {
        var _cache = CacheService.getScriptCache();
        _cache.put('addrFormCtx_' + jlid.toUpperCase(), JSON.stringify(_ctx), 21600);
        Logger.log('[KitTracking] Pre-warmed addrFormCtx cache for ' + jlid);
      }
    } catch(_ce) { Logger.log('[KitTracking] Cache pre-warm failed: ' + _ce.message); }

    return { success: true, addressSource: 'wati_requested',
             phone: phone, needsWati: true, watiSent: true, rowIndex: rowIndex,
             mode: existingAddrStr ? 'confirm' : 'request', startedNewCycle: startedNewCycle };

  } catch(e) {
    Logger.log('[KitTracking] requestKitDeliveryAddress ERROR: ' + e.message);
    return { success: false, message: e.message };
  }
}

// ── Called from doPost when parent replies with address text ─────────────────
// Returns true if the reply was handled as an address, false if not a pending request
function handleKitAddressReply(phone, addressText) {
  try {
    Logger.log('[KitTracking] handleKitAddressReply phone=' + phone + ' text="' + String(addressText).substring(0,100) + '"');

    var sc       = CacheService.getScriptCache();
    var cacheKey = 'KIT_ADDR_REQ_' + phone;
    var cached   = sc.get(cacheKey);
    if (!cached) {
      Logger.log('[KitTracking] No pending address request for phone ' + phone);
      return false;
    }

    var meta     = JSON.parse(cached);
    var rowIndex = meta.rowIndex || 0;
    var addrText = String(addressText).trim();

    // Not an address (e.g. "we're away on 16th Oct, no one to receive it") — don't save it as one,
    // don't flip the row to Received. Keep the pending request open so a real address is still
    // accepted, and leave the parent's message on the deal for ops to read.
    var addrCheck = _kitLooksLikeAddress(addrText);
    if (!addrCheck.ok) {
      Logger.log('[KitTracking] handleKitAddressReply: NOT an address for ' + meta.jlid + ' (' + addrCheck.reason + '): "' + addrText.substring(0, 120) + '"');
      try {
        // The same reply must leave ONE note on the deal, however many times it reaches us (webhook retries, re-processing).
        var _naKey = 'KIT_NOTADDR_' + _ktHash(String(meta.jlid || '') + '|' + addrText.toLowerCase().replace(/\s+/g, ' '));
        var _props = PropertiesService.getScriptProperties();
        var _naSeen = _props.getProperty(_naKey);
        if (_naSeen && (Date.now() - Number(_naSeen)) < 3 * 86400000) {
          Logger.log('[KitTracking] not-an-address note already written for ' + meta.jlid + ' — skipped');
          return true;
        }
        _props.setProperty(_naKey, String(Date.now()));

        // Reject it properly: tell the parent we need a full address and send the address link again (at most once every 12 hours per
        // learner, so a parent who keeps writing something else does not get a stream of messages).
        var reAsked = false;
        var _raKey = 'KIT_NOTADDR_REASK_' + String(meta.jlid || '');
        var _raLast = _props.getProperty(_raKey);
        if (!_raLast || (Date.now() - Number(_raLast)) > 12 * 3600000) {
          try {
            var reRes = sendKitAddressLinkWhatsApp(phone, meta.parentName || '', meta.kitName || '', meta.jlid, meta.learnerName || '');
            reAsked = !!(reRes && reRes.success);
            if (reAsked) _props.setProperty(_raKey, String(Date.now()));
          } catch (rae) { Logger.log('[KitTracking] re-ask failed: ' + rae.message); }
        }

        var hsBad = meta.jlid ? fetchHubspotByJlid(meta.jlid, true) : null;
        if (hsBad && hsBad.success && hsBad.data && hsBad.data.dealId) {
          _addNoteToDeal(hsBad.data.dealId,
            '[Kit Address] Parent replied on WhatsApp but it was not saved as an address (' + addrCheck.reason + '):\n"' +
            addrText.substring(0, 400) + '"\n' + (reAsked ? 'We asked them to fill in the full address using the address link.' : 'The address request is still open (they already have the address link).'));
        }
      } catch(nbe) { Logger.log('[KitTracking] not-an-address note failed (non-fatal): ' + nbe.message); }
      return true; // handled — don't let other handlers treat it as an address
    }

    // Update sheet row
    var sheet = _getKitSheet();
    if (rowIndex > 0) {
      sheet.getRange(rowIndex, KIT_COL.DELIVERY_ADDRESS).setValue(addrText);
      sheet.getRange(rowIndex, KIT_COL.ADDR_STATUS).setValue('Received');
      sheet.getRange(rowIndex, KIT_COL.ADDR_SUBMITTED_AT).setValue(new Date());
    } else {
      // Find row by JLID
      var lastRow = sheet.getLastRow();
      if (lastRow >= 2) {
        var rows = sheet.getRange(2, 1, lastRow - 1, KIT_COL.JLID).getValues();
        for (var i = 0; i < rows.length; i++) {
          if (String(rows[i][KIT_COL.JLID - 1] || '').trim() === meta.jlid) {
            sheet.getRange(i + 2, KIT_COL.DELIVERY_ADDRESS).setValue(addrText);
            sheet.getRange(i + 2, KIT_COL.ADDR_STATUS).setValue('Received');
            sheet.getRange(i + 2, KIT_COL.ADDR_SUBMITTED_AT).setValue(new Date());
            break;
          }
        }
      }
    }

    // Push address back to HubSpot contact (best-effort)
    try {
      var hs = fetchHubspotByJlid(meta.jlid);
      if (hs && hs.success && hs.data && hs.data.dealId) {
        _updateHubSpotContactAddress(hs.data.dealId, addrText);
      }
    } catch(hse) {
      Logger.log('[KitTracking] handleKitAddressReply: HS update failed (non-fatal): ' + hse.message);
    }

    // Send thank-you reply to parent — {{1}}=Parent {{2}}=Kit
    try {
      sendWatiMessage(phone, 'kit_address_received_confirmation', [
        { name: '1', value: meta.parentName || '' },
        { name: '2', value: meta.kitName    || '' }
      ]);
    } catch(we) {}

    sc.remove(cacheKey);
    _kitAddrQueueRemove(meta.jlid); // clean ScriptProperties queue too
    Logger.log('[KitTracking] Address captured for ' + meta.jlid + ': "' + addrText + '"');
    return true;

  } catch(e) {
    Logger.log('[KitTracking] handleKitAddressReply ERROR: ' + e.message);
    return false;
  }
}

// ── Poll HubSpot for address after parent fills the form ─────────────────────
// Called from auto-trigger (pollPendingKitAddresses) and "Check for Reply" button.
// When address found: updates sheet, sends WATI confirmation, clears cache.
// Returns { received, address, confirmationSent }
// "Check Reply" — manual ops action from the Add Kit modal, asking "has the
// parent's address actually come through yet?" Previously this polled
// HubSpot's CONTACT-level address/city/state fields directly — those persist
// across every kit a family has ever ordered, so any family who'd EVER had an
// address saved would show as "received" instantly, even with zero action on
// the new public portal, and would re-fire the confirmation WhatsApp on every
// check. Fixed (2026-07-30) to read this row's own ADDR_STATUS/DELIVERY_ADDRESS
// instead — those are only ever written by an actual event: the public-form
// bridge (_bridgeAddressToKitTracking) or an explicit "Yes, Same Address"
// WhatsApp reply (handleKitAddressReconfirmReply). No confirmation is sent
// here — whichever of those two paths set 'Received' already sent it once.
function checkKitAddressReply(jlid, rowIndex, kitName) {
  try {
    if (!jlid) return { received: false };

    if (!rowIndex || rowIndex <= 0) {
      rowIndex = _findOpenKitRowByJlid(String(jlid).trim().toUpperCase()) || 0;
    }
    if (!rowIndex || rowIndex <= 0) return { received: false, message: 'No Kit Tracking row found for ' + jlid };

    var sheet = _getKitSheet();
    var addrStatus = String(sheet.getRange(rowIndex, KIT_COL.ADDR_STATUS).getValue() || '').trim();
    var addrStr = String(sheet.getRange(rowIndex, KIT_COL.DELIVERY_ADDRESS).getValue() || '').trim();

    if (addrStatus !== 'Received' || !addrStr) {
      return { received: false, waiting: true };
    }

    Logger.log('[KitTracking] checkKitAddressReply: row ' + rowIndex + ' already Received for ' + jlid);
    return { received: true, address: addrStr };

  } catch(e) {
    Logger.log('[KitTracking] checkKitAddressReply ERROR: ' + e.message);
    return { received: false, message: e.message };
  }
}

// ── ScriptProperties queue helpers ───────────────────────────────────────────
// Stores pending address requests so poll can find them even without a sheet row.
var _KIT_ADDR_QUEUE_KEY = 'KIT_ADDR_QUEUE';

function _kitAddrQueueGet() {
  try {
    var raw = PropertiesService.getScriptProperties().getProperty(_KIT_ADDR_QUEUE_KEY);
    return raw ? JSON.parse(raw) : [];
  } catch(e) { return []; }
}

function _kitAddrQueueAdd(entry) {
  try {
    var queue = _kitAddrQueueGet();
    // Remove stale entry for same JLID first (re-request scenario)
    queue = queue.filter(function(q) { return q.jlid !== entry.jlid; });
    queue.push(entry);
    PropertiesService.getScriptProperties().setProperty(_KIT_ADDR_QUEUE_KEY, JSON.stringify(queue));
    Logger.log('[KitAddrQueue] Added JLID=' + entry.jlid + ' queue size=' + queue.length);
  } catch(e) {
    Logger.log('[KitAddrQueue] _kitAddrQueueAdd ERROR: ' + e.message);
  }
}

function _kitAddrQueueRemove(jlid) {
  try {
    var queue = _kitAddrQueueGet().filter(function(q) { return q.jlid !== jlid; });
    PropertiesService.getScriptProperties().setProperty(_KIT_ADDR_QUEUE_KEY, JSON.stringify(queue));
    Logger.log('[KitAddrQueue] Removed JLID=' + jlid + ' queue size=' + queue.length);
  } catch(e) {
    Logger.log('[KitAddrQueue] _kitAddrQueueRemove ERROR: ' + e.message);
  }
}

// ── DISABLED (2026-07-30) — was auto-confirming addresses off stale data ────
// `address`/`city`/`state` are CONTACT-level HubSpot properties, not deal-
// level. Once any parent had ever had an address saved on their contact
// record (any prior kit, any prior order), every future "Ask for Address"
// request for a DIFFERENT kit self-confirmed off that old leftover value on
// the very next 1-min poll cycle — regardless of whether the parent touched
// the new public portal at all. Customers were getting "we've received your
// address" moments after a request went out, sometimes duplicated, without
// ever actually submitting anything. The real, reliable signal now is
// `_bridgeAddressToKitTracking()` (fires once, on an actual public-form
// submission) or an explicit "Yes, Same Address" WhatsApp button reply
// (handleKitAddressReconfirmReply) — both are deliberate, per-request
// events, not a blind contact-property scan. This function is kept as a
// harmless no-op (rather than deleting) since a trigger may still call it;
// do not re-enable the HubSpot-contact-address checks below without first
// gating on a per-request freshness signal (e.g. property last-modified
// time after ADDR_REQUESTED_AT).
function pollPendingKitAddresses() {
  Logger.log('[KitAddrPoll] Disabled — see comment above pollPendingKitAddresses(). No-op.');
}

// ── HubSpot form webhook handler — fires instantly on form submit ─────────────
// Called from doPost when HubSpot Kit Address Form is submitted.
// Matches submission to pending queue entry by phone or email, sends WATI immediately.
function _handleKitAddressFormWebhook(payload) {
  Logger.log('[KitAddrWebhook] Processing form submission...');

  // Extract fields from submission data array
  var fields = {};
  (payload.data || []).forEach(function(f) {
    fields[String(f.name || '').toLowerCase()] = String(f.value || '').trim();
  });
  Logger.log('[KitAddrWebhook] Fields: ' + JSON.stringify(fields));

  // Build address string from submitted fields
  var addrParts = [
    fields['address'] || fields['street'] || fields['street_address'] || '',
    fields['city']    || '',
    fields['state']   || fields['county'] || '',
    fields['zip']     || fields['postcode'] || fields['postal_code'] || '',
    fields['country'] || ''
  ].filter(function(p) { return p && p.trim(); });

  // Also try a single combined address field
  if (!addrParts.length) {
    var combined = fields['full_address'] || fields['delivery_address'] || fields['address_line_1'] || '';
    if (combined) addrParts = [combined];
  }

  var addrStr = addrParts.join(', ');
  Logger.log('[KitAddrWebhook] Parsed address: "' + addrStr + '"');

  if (!addrStr) {
    Logger.log('[KitAddrWebhook] No address found in form fields — skipping');
    return;
  }

  var whCheck = _kitLooksLikeAddress(addrStr);
  if (!whCheck.ok) {
    Logger.log('[KitAddrWebhook] NOT an address (' + whCheck.reason + ') — not saved: "' + addrStr.substring(0, 120) + '"');
    return;
  }

  // Match to pending queue entry by phone or email
  var submittedPhone = _normalisePhone(fields['phone'] || fields['mobilephone'] || fields['phone_number'] || '');
  var submittedEmail = fields['email'] || '';
  var queue = _kitAddrQueueGet();

  Logger.log('[KitAddrWebhook] Queue size=' + queue.length + ' phone="' + submittedPhone + '" email="' + submittedEmail + '"');

  var matched = null;

  // Match by phone first
  if (submittedPhone) {
    queue.forEach(function(q) {
      if (!matched && _normalisePhone(q.phone) === submittedPhone) matched = q;
    });
  }

  // Fallback: match by email via HubSpot lookup
  if (!matched && submittedEmail) {
    queue.forEach(function(q) {
      if (matched) return;
      try {
        var hs = fetchHubspotByJlid(q.jlid);
        if (hs && hs.success && (hs.data.parentEmail || '').toLowerCase() === submittedEmail.toLowerCase()) {
          matched = q;
        }
      } catch(le) {}
    });
  }

  // Last resort: if only one entry in queue, assume it's the one
  if (!matched && queue.length === 1) {
    matched = queue[0];
    Logger.log('[KitAddrWebhook] Single queue entry — assuming match: JLID=' + matched.jlid);
  }

  if (!matched) {
    Logger.log('[KitAddrWebhook] No matching queue entry found — poll will catch it shortly');
    return;
  }

  Logger.log('[KitAddrWebhook] Matched JLID=' + matched.jlid + ' kit=' + matched.kitName);

  // Send confirmation WATI immediately — {{1}}=Parent {{2}}=Kit
  var confirmSent = false;
  if (matched.phone) {
    try {
      var wRes = sendWatiMessage(matched.phone, 'kit_address_received_confirmation', [
        { name: '1', value: matched.parentName || '' },
        { name: '2', value: matched.kitName    || '' }
      ]);
      confirmSent = !!(wRes && wRes.success);
      Logger.log('[KitAddrWebhook] WATI confirmation sent=' + confirmSent);
    } catch(we) {
      Logger.log('[KitAddrWebhook] WATI error: ' + we.message);
    }
  }

  // Update sheet row if exists
  if (matched.rowIndex > 0) {
    try {
      var sh = _getKitSheet();
      sh.getRange(matched.rowIndex, KIT_COL.DELIVERY_ADDRESS).setValue(addrStr);
      sh.getRange(matched.rowIndex, KIT_COL.ADDR_STATUS).setValue('Received');
      sh.getRange(matched.rowIndex, KIT_COL.ADDR_SUBMITTED_AT).setValue(new Date());
    } catch(se) {}
  }

  // Clear cache + queue
  if (matched.phone) {
    try { CacheService.getScriptCache().remove('KIT_ADDR_REQ_' + matched.phone); } catch(ce) {}
  }
  _kitAddrQueueRemove(matched.jlid);

  Logger.log('[KitAddrWebhook] Done. JLID=' + matched.jlid + ' address="' + addrStr + '" confirm=' + confirmSent);
}

// ── Truncate a Date to a "yyyy-MM-dd" day-boundary in the script's timezone ──
// Used for nudge day-math so a trigger firing at 23:58 vs 00:02 never causes
// an off-by-one-day miscount.
function _kitDayKey(date) {
  return Utilities.formatDate(date, Session.getScriptTimeZone(), 'yyyy-MM-dd');
}
function _kitDaysBetween(earlier, later) {
  var d1 = new Date(_kitDayKey(earlier) + 'T00:00:00');
  var d2 = new Date(_kitDayKey(later) + 'T00:00:00');
  return Math.round((d2 - d1) / 86400000);
}

// ── Nudge tier thresholds (days-since-request) ───────────────────────────────
var KIT_NUDGE_THRESHOLDS = {
  urgent:  { email: 0, call: 1  },
  medium:  { email: 3, call: 7  },
  default: { email: 7, call: 14 }
};

// ── Daily nudge check for address requests that got no reply ─────────────────
// Advances NUDGE_STAGE: '' → whatsapp_sent → email_sent → call_nudge_sent.
// Idempotent: only fires the NEXT stage once, guarded by NUDGE_STAGE itself
// (not by re-deriving from date math), so re-runs never double-send.
function checkKitAddressNudges() {
  try {
    var sheet = _getKitSheet();
    var lastRow = sheet.getLastRow();
    if (lastRow < 2) { Logger.log('[KitNudge] No data rows.'); return; }

    var raw = sheet.getRange(2, 1, lastRow - 1, KIT_LAST_COL).getValues();
    var today = new Date();
    var emailsSent = 0, callNudgesSent = 0;

    raw.forEach(function(r, idx) {
      var rowIndex   = idx + 2;
      var addrStatus = String(r[KIT_COL.ADDR_STATUS - 1] || '').trim();
      var requestedAt = r[KIT_COL.ADDR_REQUESTED_AT - 1];
      var stage      = String(r[KIT_COL.NUDGE_STAGE - 1] || '').trim();
      var tier       = String(r[KIT_COL.NUDGE_TIER - 1]  || '').trim() || 'default';
      var isRefunded = String(r[KIT_COL.REFUNDED - 1] || '').trim().toUpperCase() === 'TRUE';

      // Only rows still waiting on an address, with a Day-0 anchor stamped
      // (rejected/closed rows are not waiting on the parent — never nudge them)
      if (isRefunded || addrStatus === 'Received' || _kitIsClosedAddrStatus(addrStatus) || !requestedAt || !stage) return;
      if (stage === 'call_nudge_sent') return; // final stage already reached

      var daysSince = _kitDaysBetween(requestedAt, today);
      var thresholds = KIT_NUDGE_THRESHOLDS[tier] || KIT_NUDGE_THRESHOLDS.default;

      var jlid = String(r[KIT_COL.JLID - 1] || '').trim();
      var learnerName = String(r[KIT_COL.LEARNER_NAME - 1] || '').trim();
      var kitName = String(r[KIT_COL.KIT - 1] || '').trim();

      if (stage === 'whatsapp_sent' && daysSince >= thresholds.email) {
        try {
          var hs = jlid ? fetchHubspotByJlid(jlid) : null;
          if (hs && hs.success && hs.data) {
            var emailsForDeal = hs.data.dealId ? getEmailsForDeal(hs.data.dealId) : null;
            var recipients = (emailsForDeal && emailsForDeal.all && emailsForDeal.all.length)
              ? emailsForDeal.all
              : hs.data.parentEmail;
            sendKitAddressReminderEmail({
              jlid: jlid, learnerName: learnerName, kitName: kitName,
              parentName: hs.data.parentName, parentEmail: recipients
            });
            emailsSent++;
          }
        } catch(ee) {
          Logger.log('[KitNudge] email nudge failed for ' + jlid + ': ' + ee.message);
        }
        sheet.getRange(rowIndex, KIT_COL.NUDGE_STAGE).setValue('email_sent');
        sheet.getRange(rowIndex, KIT_COL.NUDGE_STAGE_AT).setValue(today);
        return;
      }

      if (stage === 'email_sent' && daysSince >= thresholds.call) {
        try {
          sendAppMail({
            to: 'hello@jet-learn.com',
            subject: 'Action needed: call parent — ' + (learnerName || jlid) + ' kit address',
            htmlBody:
              '<p>No response yet on the kit delivery-address request for the learner below ' +
              '(' + daysSince + ' days since we asked). Please call the parent directly.</p>' +
              '<table style="border-collapse:collapse;font-family:sans-serif;font-size:14px;">' +
              '<tr><td style="padding:4px 16px 4px 0"><strong>JLID</strong></td><td>' + (jlid || '—') + '</td></tr>' +
              '<tr><td style="padding:4px 16px 4px 0"><strong>Learner</strong></td><td>' + (learnerName || '—') + '</td></tr>' +
              '<tr><td style="padding:4px 16px 4px 0"><strong>Kit</strong></td><td>' + (kitName || '—') + '</td></tr>' +
              '<tr><td style="padding:4px 16px 4px 0"><strong>Urgency tier</strong></td><td>' + tier + '</td></tr>' +
              '</table>' +
              '<p>— JetLearn Operations Platform</p>',
            name: (CONFIG.EMAIL && CONFIG.EMAIL.FROM_NAME) || 'JetLearn Ops',
            from: (CONFIG.EMAIL && CONFIG.EMAIL.FROM) || undefined
          });
          callNudgesSent++;
        } catch(ce) {
          Logger.log('[KitNudge] call-me email failed for ' + jlid + ': ' + ce.message);
        }
        sheet.getRange(rowIndex, KIT_COL.NUDGE_STAGE).setValue('call_nudge_sent');
        sheet.getRange(rowIndex, KIT_COL.NUDGE_STAGE_AT).setValue(today);
        return;
      }
    });

    Logger.log('[KitNudge] checkKitAddressNudges done. emails=' + emailsSent + ' callNudges=' + callNudgesSent);
  } catch(e) {
    Logger.log('[KitNudge] checkKitAddressNudges ERROR: ' + e.message);
  }
}

// Installs the daily address-nudge trigger (8 AM — before the 9 AM delivery
// follow-up trigger). Run once from the editor.
function setupKitAddressNudgeTrigger() {
  ScriptApp.getProjectTriggers().forEach(function(t) {
    if (t.getHandlerFunction() === 'checkKitAddressNudges') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('checkKitAddressNudges').timeBased().everyDays(1).atHour(8).create();
  Logger.log('[KitTracking] Daily 8AM checkKitAddressNudges trigger created.');
  return 'Daily 8AM address-nudge trigger installed.';
}

// ── Register 1-min address poll trigger (fallback) ────────────────────────────
function setupKitAddressPollTrigger() {
  ScriptApp.getProjectTriggers().forEach(function(t) {
    if (t.getHandlerFunction() === 'pollPendingKitAddresses') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('pollPendingKitAddresses').timeBased().everyMinutes(1).create();
  Logger.log('[KitTracking] 1-min kit address poll trigger created.');
}

// Installs the daily kit follow-up trigger (9 AM). Run once from the editor,
// or call again any time — it de-dupes existing triggers first.
function setupKitFollowUpTrigger() {
  ScriptApp.getProjectTriggers().forEach(function(t) {
    if (t.getHandlerFunction() === 'sendKitFollowUps') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('sendKitFollowUps').timeBased().everyDays(1).atHour(9).create();
  Logger.log('[KitTracking] Daily 9AM sendKitFollowUps trigger created.');
  return 'Daily 9AM kit follow-up trigger installed.';
}

// ── Get Kit Tracking sheet ────────────────────────────────────────────────────
function _getKitSheet() {
  var ssId = PropertiesService.getScriptProperties().getProperty('SHEET_ID_KIT_TRACKING');
  if (!ssId) {
    // Fallback: hardcoded ID from plan
    ssId = '17Jsa2Kl2AkI5SgtlITYGqb-Q-PxfzkNFzzG5HwBJp_Q';
  }
  var ss = SpreadsheetApp.openById(ssId);
  // Try tab named "Kit Tracking", fall back to first sheet
  var sheet = ss.getSheetByName('Kits') || ss.getSheetByName('Kit Tracking') || ss.getSheets()[0];
  if (typeof _ktEnsureCols === 'function') _ktEnsureCols(sheet);
  return sheet;
}

// ── Parse DD/MM/YYYY → Date ───────────────────────────────────────────────────
function _parseDMY(str) {
  if (!str) return null;
  var s = String(str).trim();
  // Handle Date objects returned by Sheets
  if (s.indexOf('/') === -1 && s.indexOf('-') === -1) return null;
  var parts = s.indexOf('/') > -1 ? s.split('/') : s.split('-');
  if (parts.length !== 3) return null;
  // DD/MM/YYYY
  var d = parseInt(parts[0], 10);
  var m = parseInt(parts[1], 10) - 1;
  var y = parseInt(parts[2], 10);
  var dt = new Date(y, m, d);
  return isNaN(dt.getTime()) ? null : dt;
}

// ── Format Date → DD/MM/YYYY ──────────────────────────────────────────────────
function _formatDMY(date) {
  var d = date.getDate();
  var m = date.getMonth() + 1;
  var y = date.getFullYear();
  return (d < 10 ? '0' + d : d) + '/' + (m < 10 ? '0' + m : m) + '/' + y;
}

// ── Format a sheet cell (Date or string) as "DD/MM/YYYY, HH:MM" for timeline display ──
function _kitFormatDateTime(val) {
  if (!val) return '';
  var d = (val instanceof Date) ? val : new Date(val);
  if (isNaN(d.getTime())) return String(val);
  var dd = d.getDate(), mm = d.getMonth() + 1, yyyy = d.getFullYear();
  var hh = d.getHours(), min = d.getMinutes();
  return (dd < 10 ? '0' + dd : dd) + '/' + (mm < 10 ? '0' + mm : mm) + '/' + yyyy + ', ' +
    (hh < 10 ? '0' + hh : hh) + ':' + (min < 10 ? '0' + min : min);
}

// ── Normalise phone → digits only, no leading + ───────────────────────────────
function _normalisePhone(raw) {
  if (!raw) return '';
  return String(raw).replace(/[^0-9]/g, '');
}

// ─────────────────────────────────────────────────────────────────────────────
// ALL KIT PROPERTIES  (used for multi-kit HubSpot search)
// ─────────────────────────────────────────────────────────────────────────────
var KIT_HS_PROPS = [
  'vr_headset__oculus_status',   // confirmed
  'microbit_kit_status',          // confirmed
  'makey_makey_kit_status',       // confirmed (no __t_)
  'arduino_kit_status'            // confirmed
];

// ─────────────────────────────────────────────────────────────────────────────
// In-memory cache for the �Sent� deals list � fetched once per trigger run
var _kitSentDealsCache = null;

// AUTO-FIND JLID  — searches HubSpot deals where ANY kit property = �Sent� (internal enum value)
// then matches by learner name. Fetches once per execution, reuses cached results for all rows.
// ─────────────────────────────────────────────────────────────────────────────
function _findJlidByKitStatus(learnerName, kitName) {
  try {
    var token = PropertiesService.getScriptProperties().getProperty('HUBSPOT_API_KEY');
    if (!token) return null;

    // Use cached results if already fetched this execution
    var results = _kitSentDealsCache;
    if (!results) {
      var filterGroups = KIT_HS_PROPS.map(function(prop) {
        return { filters: [{ propertyName: prop, operator: 'EQ', value: 'Sent' }] };
      });
      var body = {
        filterGroups: filterGroups,
        properties: ['jetlearner_id', 'dealname'].concat(KIT_HS_PROPS),
        limit: 200
      };
      var resp = monitoredFetch('https://api.hubapi.com/crm/v3/objects/deals/search', {
        method: 'post',
        headers: { 'Authorization': 'Bearer ' + token, 'Content-Type': 'application/json' },
        payload: JSON.stringify(body),
        muteHttpExceptions: true
      });
      var respCode = resp.getResponseCode();
      var respText = resp.getContentText();
      Logger.log('[KitTracking] _findJlidByKitStatus: HTTP ' + respCode + ' (fresh fetch)');
      var data = JSON.parse(respText);
      results = (data && data.results) || [];
      _kitSentDealsCache = results; // cache for rest of run
      Logger.log('[KitTracking] _findJlidByKitStatus: ' + results.length + ' deals cached with any kit=�Sent�');
    }

    if (!results || !results.length) return null;

    var nameLower = learnerName.toLowerCase().trim();
    var match = null;

    // Pass 1 — full name match
    results.forEach(function(deal) {
      if (match) return;
      var dealName = String((deal.properties && deal.properties.dealname) || '').toLowerCase();
      var jlid     = String((deal.properties && deal.properties.jetlearner_id) || '').trim();
      if (jlid && dealName.indexOf(nameLower) > -1) match = jlid;
    });

    // Pass 2 — first name only (fallback)
    if (!match) {
      var firstName = nameLower.split(' ')[0];
      if (firstName.length > 2) {
        results.forEach(function(deal) {
          if (match) return;
          var dealName = String((deal.properties && deal.properties.dealname) || '').toLowerCase();
          var jlid     = String((deal.properties && deal.properties.jetlearner_id) || '').trim();
          if (jlid && dealName.indexOf(firstName) > -1) match = jlid;
        });
      }
    }

    if (match) {
      Logger.log('[KitTracking] _findJlidByKitStatus: matched JLID=' + match + ' for "' + learnerName + '" (kit: ' + kitName + ')');
    } else {
      Logger.log('[KitTracking] _findJlidByKitStatus: no name match for "' + learnerName + '" in ' + results.length + ' results');
    }
    return match;

  } catch (e) {
    Logger.log('[KitTracking] _findJlidByKitStatus ERROR: ' + e.message);
    return null;
  }
}

// ─────────────────────────────────────────────────────────────────────────────
// SEND KIT FOLLOW-UPS  (daily trigger at 8am)
// ─────────────────────────────────────────────────────────────────────────────
function sendKitFollowUps() {
  Logger.log('[KitTracking] sendKitFollowUps started');
  try {
    var sheet = _getKitSheet();
    var lastRow = sheet.getLastRow();
    if (lastRow < 2) {
      Logger.log('[KitTracking] No data rows found.');
      return;
    }

    var today = new Date();
    today.setHours(0, 0, 0, 0);

    var rows = sheet.getRange(2, 1, lastRow - 1, KIT_COL.REFUNDED).getValues();
    var sent = 0;

    rows.forEach(function(row, idx) {
      var sheetRow = idx + 2;

      // Refunded kits need no delivery follow-up
      if (String(row[KIT_COL.REFUNDED - 1] || '').trim().toUpperCase() === 'TRUE') return;

      var jlid          = String(row[KIT_COL.JLID - 1]          || '').trim();
      var deliveryDate  = String(row[KIT_COL.DELIVERY_DATE - 1]  || '').trim();
      var followupSent  = String(row[KIT_COL.FOLLOWUP_SENT - 1]  || '').trim();
      var etaRaw        = row[KIT_COL.ETA - 1];
      var kitName       = String(row[KIT_COL.KIT - 1]            || '').trim();
      var learnerName   = String(row[KIT_COL.LEARNER_NAME - 1]   || '').trim();

      if (deliveryDate) return;
      if (followupSent === 'TRUE' || followupSent === 'true' || followupSent === true) return;
      if (!learnerName || !kitName) return;

      // Only process 2026+ rows � skip if no order date or order date < 2026
      var orderRawCheck  = row[KIT_COL.DATE_OF_ORDER - 1];
      var orderYearCheck = null;
      if (orderRawCheck instanceof Date) orderYearCheck = orderRawCheck.getFullYear();
      else { var od = _parseDMY(String(orderRawCheck || '')); if (od) orderYearCheck = od.getFullYear(); }
      if (!orderYearCheck || orderYearCheck < 2026) return;

      // Auto-fill JLID from HubSpot if missing
      if (!jlid) {
        Logger.log('[KitTracking] Row ' + sheetRow + ': no JLID — auto-searching HubSpot for "' + learnerName + '" / ' + kitName);
        jlid = _findJlidByKitStatus(learnerName, kitName) || '';
        if (jlid) {
          sheet.getRange(sheetRow, KIT_COL.JLID).setValue(jlid);
          Logger.log('[KitTracking] Row ' + sheetRow + ': auto-filled JLID=' + jlid);
        } else {
          Logger.log('[KitTracking] Row ' + sheetRow + ': could not auto-find JLID, skipping.');
          return;
        }
      }

      // Parse ETA — skip if future
      var etaDate = null;
      if (etaRaw instanceof Date) {
        etaDate = etaRaw;
      } else {
        etaDate = _parseDMY(String(etaRaw));
      }
      if (!etaDate) {
        Logger.log('[KitTracking] Row ' + sheetRow + ': cannot parse ETA "' + etaRaw + '", skipping.');
        return;
      }
      etaDate.setHours(0, 0, 0, 0);
      if (etaDate > today) {
        Logger.log('[KitTracking] Row ' + sheetRow + ': ETA ' + _formatDMY(etaDate) + ' is future, skipping.');
        return;
      }

      // Fetch parent phone + name from HubSpot
      var hs = fetchHubspotByJlid(jlid);
      if (!hs || !hs.success || !hs.data.parentContact) {
        Logger.log('[KitTracking] Row ' + sheetRow + ': HubSpot lookup failed for ' + jlid + ' — ' + (hs && hs.message));
        return;
      }

      var phone      = _normalisePhone(hs.data.parentContact);
      var parentName = hs.data.parentName || learnerName || 'Parent';

      if (!phone) {
        Logger.log('[KitTracking] Row ' + sheetRow + ': no phone for ' + jlid + ', skipping.');
        return;
      }

      // Send WATI template
      Logger.log('[KitTracking] Sending follow-up for row ' + sheetRow + ' JLID=' + jlid + ' phone=' + phone + ' kit=' + kitName);
      var watiResult = sendWatiMessage(phone, 'migration_kit_fup_sent_by_us', [
        { name: 'Parent',   value: parentName  },
        { name: 'Kit_name', value: kitName     },
        { name: 'Learner',  value: learnerName }
      ]);
      Logger.log('[KitTracking] WATI result: ' + JSON.stringify(watiResult));

      // Mark sheet
      sheet.getRange(sheetRow, KIT_COL.FOLLOWUP_SENT).setValue('TRUE');
      sheet.getRange(sheetRow, KIT_COL.FOLLOWUP_SENT_AT).setValue(new Date());
      sheet.getRange(sheetRow, KIT_COL.PHONE_SENT_TO).setValue(phone);
      sent++;
    });

    Logger.log('[KitTracking] sendKitFollowUps done. Sent ' + sent + ' first reminders.');

    // -- 2nd reminder pass ---------------------------------------------
    // Rows where: 1st follow-up sent 2+ days ago, no response, no 2nd follow-up sent
    var sent2 = 0;
    var twoDaysAgo = new Date(today);
    twoDaysAgo.setDate(twoDaysAgo.getDate() - 2);

    // Re-read sheet (may have been updated above)
    var rows2 = sheet.getRange(2, 1, lastRow - 1, KIT_COL.FOLLOWUP2_SENT_AT).getValues();

    rows2.forEach(function(row, idx) {
      var sheetRow = idx + 2;

      var deliveryDate   = String(row[KIT_COL.DELIVERY_DATE - 1]   || '').trim();
      var followupSent   = String(row[KIT_COL.FOLLOWUP_SENT - 1]   || '').trim();
      var followup2Sent  = String(row[KIT_COL.FOLLOWUP2_SENT - 1]  || '').trim();
      var parentResponse = String(row[KIT_COL.PARENT_RESPONSE - 1] || '').trim();
      var sentAtRaw      = row[KIT_COL.FOLLOWUP_SENT_AT - 1];
      var learnerName    = String(row[KIT_COL.LEARNER_NAME - 1]    || '').trim();
      var kitName        = String(row[KIT_COL.KIT - 1]             || '').trim();
      var jlid           = String(row[KIT_COL.JLID - 1]            || '').trim();
      var phone          = String(row[KIT_COL.PHONE_SENT_TO - 1]   || '').trim();

      if (deliveryDate)   return; // already delivered
      if (parentResponse) return; // already replied
      if (followup2Sent === 'TRUE' || followup2Sent === 'true' || followup2Sent === true) return; // already 2nd sent
      if (followupSent  !== 'TRUE' && followupSent !== 'true'  && followupSent  !== true)  return; // 1st not sent yet

      // Parse 1st follow-up timestamp
      var sentAt = (sentAtRaw instanceof Date) ? sentAtRaw : (sentAtRaw ? new Date(sentAtRaw) : null);
      if (!sentAt || isNaN(sentAt.getTime())) return;
      sentAt.setHours(0, 0, 0, 0);
      if (sentAt > twoDaysAgo) return; // less than 2 days old

      // Need phone to send
      if (!phone) {
        Logger.log('[KitTracking] 2nd reminder row ' + sheetRow + ': no phone, skipping.');
        return;
      }

      // Need HubSpot for parent name
      var parentName = learnerName || 'Parent';
      if (jlid) {
        try {
          var hs2 = fetchHubspotByJlid(jlid);
          if (hs2 && hs2.success && hs2.data.parentName) parentName = hs2.data.parentName;
        } catch(he) {}
      }

      Logger.log('[KitTracking] Sending 2nd reminder row ' + sheetRow + ' JLID=' + jlid + ' phone=' + phone);
      sendWatiMessage(phone, 'migration_kit_fup_sent_by_us', [
        { name: 'Parent',   value: parentName  },
        { name: 'Kit_name', value: kitName     },
        { name: 'Learner',  value: learnerName }
      ]);

      sheet.getRange(sheetRow, KIT_COL.FOLLOWUP2_SENT).setValue('TRUE');
      sheet.getRange(sheetRow, KIT_COL.FOLLOWUP2_SENT_AT).setValue(new Date());
      sent2++;
    });

    Logger.log('[KitTracking] sendKitFollowUps done. 2nd reminders sent: ' + sent2);

    // ── 3rd reminder: 2nd one unanswered 2+ days ──────────────────────────
    var haveCols = sheet.getMaxColumns();
    if (haveCols < KIT_COL.FOLLOWUP3_SENT_AT) sheet.insertColumnsAfter(haveCols, KIT_COL.FOLLOWUP3_SENT_AT - haveCols);
    sheet.getRange(1, KIT_COL.FOLLOWUP3_SENT, 1, 2).setValues([['Follow-up 3 Sent', 'Follow-up 3 Sent At']]);
    var sent3 = 0;
    var recentLimit = new Date(today);
    recentLimit.setDate(recentLimit.getDate() - 10);
    var rows3r = sheet.getRange(2, 1, lastRow - 1, KIT_COL.FOLLOWUP3_SENT_AT).getValues();

    rows3r.forEach(function(row, idx) {
      var sheetRow = idx + 2;
      var isTrue = function(col) { return String(row[col - 1] || '').trim().toUpperCase() === 'TRUE'; };

      if (String(row[KIT_COL.DELIVERY_DATE - 1] || '').trim() || String(row[KIT_COL.PARENT_RESPONSE - 1] || '').trim()) return;
      if (isTrue(KIT_COL.REFUNDED) || isTrue(KIT_COL.ESCALATED) || isTrue(KIT_COL.FOLLOWUP3_SENT) || !isTrue(KIT_COL.FOLLOWUP2_SENT)) return;

      var at2 = row[KIT_COL.FOLLOWUP2_SENT_AT - 1];
      var sent2At = (at2 instanceof Date) ? at2 : (at2 ? new Date(at2) : null);
      if (!sent2At || isNaN(sent2At.getTime())) return;
      sent2At.setHours(0, 0, 0, 0);
      // Older rows are left to the escalation step, so no stale reminders go out
      if (sent2At > twoDaysAgo || sent2At < recentLimit) return;

      var phone = String(row[KIT_COL.PHONE_SENT_TO - 1] || '').trim();
      if (!phone) return;
      var learnerName = String(row[KIT_COL.LEARNER_NAME - 1] || '').trim();
      var parentName  = learnerName || 'Parent';
      var jlid        = String(row[KIT_COL.JLID - 1] || '').trim();
      if (jlid) {
        try {
          var hs3r = fetchHubspotByJlid(jlid);
          if (hs3r && hs3r.success && hs3r.data.parentName) parentName = hs3r.data.parentName;
        } catch (he3) {}
      }

      sendWatiMessage(phone, 'migration_kit_fup_sent_by_us', [
        { name: 'Parent',   value: parentName },
        { name: 'Kit_name', value: String(row[KIT_COL.KIT - 1] || '').trim() },
        { name: 'Learner',  value: learnerName }
      ]);
      sheet.getRange(sheetRow, KIT_COL.FOLLOWUP3_SENT).setValue('TRUE');
      sheet.getRange(sheetRow, KIT_COL.FOLLOWUP3_SENT_AT).setValue(new Date());
      sent3++;
    });

    Logger.log('[KitTracking] sendKitFollowUps done. 3rd reminders sent: ' + sent3);

    // ── Escalate to CLS after the last reminder is unanswered 2+ days ────────
    var escalated = 0;
    var twoDaysAgo2 = new Date(today);
    twoDaysAgo2.setDate(twoDaysAgo2.getDate() - 2);

    var rows3 = sheet.getRange(2, 1, lastRow - 1, KIT_COL.FOLLOWUP3_SENT_AT).getValues();

    rows3.forEach(function(row, idx) {
      var sheetRow = idx + 2;

      var deliveryDate   = String(row[KIT_COL.DELIVERY_DATE  - 1] || '').trim();
      var parentResponse = String(row[KIT_COL.PARENT_RESPONSE - 1] || '').trim();
      var fup2Sent       = String(row[KIT_COL.FOLLOWUP2_SENT  - 1] || '').trim();
      var fup2SentAt     = row[KIT_COL.FOLLOWUP2_SENT_AT - 1];
      var alreadyEsc     = String(row[KIT_COL.ESCALATED       - 1] || '').trim();
      var jlid           = String(row[KIT_COL.JLID            - 1] || '').trim();
      var learnerName    = String(row[KIT_COL.LEARNER_NAME    - 1] || '').trim();
      var kitName        = String(row[KIT_COL.KIT             - 1] || '').trim();

      if (deliveryDate)   return; // delivered
      if (parentResponse) return; // replied
      if (alreadyEsc === 'TRUE' || alreadyEsc === 'true') return; // already escalated
      if (fup2Sent !== 'TRUE' && fup2Sent !== 'true') return; // 2nd reminder not sent yet

      var sentAt2 = (fup2SentAt instanceof Date) ? fup2SentAt : (fup2SentAt ? new Date(fup2SentAt) : null);
      if (!sentAt2 || isNaN(sentAt2.getTime())) return;
      sentAt2.setHours(0,0,0,0);
      if (sentAt2 > twoDaysAgo2) return; // not 2 days old yet
      // A recent 2nd reminder must be followed by the 3rd (and 2 quiet days) before CLS is told
      if (sentAt2 >= recentLimit && String(row[KIT_COL.PHONE_SENT_TO - 1] || '').trim()) {
        var at3 = row[KIT_COL.FOLLOWUP3_SENT_AT - 1];
        var sent3At = at3 ? new Date(at3) : null;
        if (!sent3At || isNaN(sent3At.getTime())) return;
        sent3At.setHours(0, 0, 0, 0);
        if (sent3At > twoDaysAgo2) return;
      }

      Logger.log('[KitTracking] Escalating row ' + sheetRow + ' JLID=' + jlid);

      // Fetch learner deal info
      var dealId = '', currentTeacher = '', parentName = learnerName, courseName = '';
      if (jlid) {
        try {
          var hs3 = fetchHubspotByJlid(jlid);
          if (hs3 && hs3.success && hs3.data) {
            dealId         = hs3.data.dealId        || '';
            currentTeacher = hs3.data.currentTeacher || '';
            parentName     = hs3.data.parentName    || learnerName;
            courseName     = hs3.data.courseName    || '';
          }
        } catch(he) { Logger.log('[KitTracking] esc HubSpot fetch err: ' + he.message); }
      }

      // Look up CLS + TP manager emails from teacher sheet
      var mgrs = _kitGetTeacherManagerEmails(currentTeacher);

      // Send escalation email
      _sendKitEscalationEmail({
        jlid: jlid, learnerName: learnerName, parentName: parentName,
        kitName: kitName, courseName: courseName, currentTeacher: currentTeacher,
        clsManagerEmail: mgrs.clsEmail, clsManagerName: mgrs.clsName,
        tpManagerEmail:  mgrs.tpEmail
      });

      // Create HubSpot task on deal
      if (dealId) {
        _createKitEscalationTask(dealId, { jlid: jlid, learnerName: learnerName, kitName: kitName, courseName: courseName, clsManagerEmail: mgrs.clsEmail });
      }

      // Update HubSpot kit status enum to "Escalated to CLS" (VR/Microbit/Makey Makey only —
      // Arduino's status property has no such option, so it's skipped for that kit).
      if (dealId) {
        try {
          var escKitProp = _kitPropertyForType(kitName);
          if (escKitProp && escKitProp !== 'arduino_kit_status') {
            var escToken = PropertiesService.getScriptProperties().getProperty('HUBSPOT_API_KEY');
            var escProps = {}; escProps[escKitProp] = 'Escalated to CLS';
            monitoredFetch('https://api.hubapi.com/crm/v3/objects/deals/' + dealId, {
              method: 'PATCH',
              headers: { 'Authorization': 'Bearer ' + escToken, 'Content-Type': 'application/json' },
              payload: JSON.stringify({ properties: escProps }),
              muteHttpExceptions: true
            });
          }
        } catch(escErr) { Logger.log('[KitTracking] escalation HS status patch error: ' + escErr.message); }
      }

      // Mark escalated in sheet
      sheet.getRange(sheetRow, KIT_COL.ESCALATED).setValue('TRUE');
      sheet.getRange(sheetRow, KIT_COL.ESCALATED_AT).setValue(new Date());
      try { kitTeacherNotify(sheetRow, 'check_cls', { reason: 'parent_silent' }); } catch (kte5) { Logger.log('[KitTracking] teacher notify failed: ' + kte5.message); }
      escalated++;
    });

    Logger.log('[KitTracking] sendKitFollowUps done. Escalations: ' + escalated);

    // Teachers: nudge on kits that are running late (only kits already in a teacher thread)
    try { kitTeacherFollowups(); } catch (kft) { Logger.log('[KitTracking] teacher follow-ups failed: ' + kft.message); }
    try { if (typeof scanLateMigrationForms === 'function') scanLateMigrationForms(); } catch (lfe) { Logger.log('[KitTracking] late-form scan failed: ' + lfe.message); }
    try { if (typeof runKitFormReminders === 'function') runKitFormReminders(); } catch (kfe) { Logger.log('[KitTracking] form reminders failed: ' + kfe.message); }
  } catch (e) {
    Logger.log('[KitTracking] sendKitFollowUps ERROR: ' + e.message + '\n' + e.stack);
  }
}

// ── Kit escalation helpers ────────────────────────────────────────────────────

function _kitGetTeacherManagerEmails(teacherName) {
  var result = { clsName: '', clsEmail: '', tpName: '', tpEmail: '' };
  if (!teacherName) return result;
  try {
    var sheet = _getCachedSheetData(CONFIG.SHEETS.TEACHER_DATA);
    var nameLower = String(teacherName).trim().toLowerCase();
    for (var r = 1; r < sheet.length; r++) {
      var rowName = String(sheet[r][1] || '').trim().toLowerCase();
      if (rowName === nameLower) {
        result.tpName  = String(sheet[r][6]  || '').trim();
        result.clsName = String(sheet[r][7]  || '').trim();
        result.clsEmail = String(sheet[r][9] || '').trim();
        result.tpEmail  = String(sheet[r][10]|| '').trim();
        break;
      }
    }
  } catch(e) {
    Logger.log('[KitTracking] _kitGetTeacherManagerEmails err: ' + e.message);
  }
  return result;
}

function _sendKitEscalationEmail(d) {
  try {
    var to  = d.clsManagerEmail || CONFIG.EMAIL.MAIN_MANAGER;
    var cc  = ['sourav.pal@jet-learn.com'];
    if (d.tpManagerEmail) cc.push(d.tpManagerEmail);
    var ccStr = cc.join(',');

    var subject = '[Action Required] Kit Not Received — ' + d.learnerName + ' (' + d.jlid + ')';
    var body =
      '<p>Hi ' + (d.clsManagerName || 'Team') + ',</p>' +
      '<p>The kit follow-up sequence for the learner below has completed. ' +
      'WhatsApp reminders were sent but <strong>no response was received</strong>. ' +
      'The kit has not been confirmed as delivered.</p>' +
      '<table style="border-collapse:collapse;font-family:sans-serif;font-size:14px;">' +
      '<tr><td style="padding:4px 16px 4px 0"><strong>JLID</strong></td><td>' + (d.jlid || '—') + '</td></tr>' +
      '<tr><td style="padding:4px 16px 4px 0"><strong>Learner</strong></td><td>' + (d.learnerName || '—') + '</td></tr>' +
      '<tr><td style="padding:4px 16px 4px 0"><strong>Parent</strong></td><td>' + (d.parentName || '—') + '</td></tr>' +
      '<tr><td style="padding:4px 16px 4px 0"><strong>Kit</strong></td><td>' + (d.kitName || '—') + '</td></tr>' +
      '<tr><td style="padding:4px 16px 4px 0"><strong>Current Teacher</strong></td><td>' + (d.currentTeacher || '—') + '</td></tr>' +
      '<tr><td style="padding:4px 16px 4px 0"><strong>Course</strong></td><td>' + (d.courseName || '—') + '</td></tr>' +
      '</table>' +
      '<p><strong>⚠️ Recommended action:</strong> If the kit cannot be confirmed, ' +
      'please consider <strong>skipping the course module</strong> that requires this kit ' +
      'and update the learner\'s roadmap accordingly.</p>' +
      '<p>A task has been created in HubSpot on this learner\'s deal.</p>' +
      '<p>— JetLearn Operations Platform</p>';

    sendAppMail({ to: to, cc: ccStr, subject: subject, htmlBody: body,
      name: CONFIG.EMAIL.FROM_NAME || 'JetLearn Ops', from: CONFIG.EMAIL.FROM });
    Logger.log('[KitTracking] Escalation email → ' + to + ' CC: ' + ccStr);
  } catch(e) {
    Logger.log('[KitTracking] _sendKitEscalationEmail ERROR: ' + e.message);
  }
}

function _createKitEscalationTask(dealId, d) {
  try {
    var token = PropertiesService.getScriptProperties().getProperty('HUBSPOT_API_KEY') || '';
    if (!token || !dealId) return;
    var due = new Date(); due.setDate(due.getDate() + 1);
    var taskProps = {
      hs_task_subject:  '[Kit Not Received] ' + d.learnerName + ' — ' + d.kitName,
      hs_task_body:     'Kit has not been confirmed as delivered after 2 WhatsApp follow-ups.\n\n' +
                        'JLID: ' + d.jlid + '\nKit: ' + d.kitName +
                        (d.courseName ? '\nCourse: ' + d.courseName : '') +
                        '\n\nAction: Contact parent directly. If unresolved, skip the course module that requires this kit and update the learner\'s roadmap.',
      hs_task_status:   'NOT_STARTED',
      hs_task_priority: 'HIGH',
      hs_task_type:     'TODO',
      hs_timestamp:     due.getTime()
    };
    var clsOwnerId = d.clsManagerEmail
      ? _resolveHubSpotOwnerIdByEmail(d.clsManagerEmail, token) : null;
    if (clsOwnerId) taskProps.hubspot_owner_id = clsOwnerId;
    var payload = {
      properties: taskProps,
      associations: [{
        to:    { id: String(dealId) },
        types: [{ associationCategory: 'HUBSPOT_DEFINED', associationTypeId: 216 }]
      }]
    };
    monitoredFetch('https://api.hubapi.com/crm/v3/objects/tasks', {
      method: 'post',
      headers: { 'Authorization': 'Bearer ' + token, 'Content-Type': 'application/json' },
      payload: JSON.stringify(payload),
      muteHttpExceptions: true
    });
    Logger.log('[KitTracking] HubSpot task created for deal ' + dealId);
  } catch(e) {
    Logger.log('[KitTracking] _createKitEscalationTask ERROR: ' + e.message);
  }
}

// ─────────────────────────────────────────────────────────────────────────────
// HANDLE KIT REPLY  (called from doPost WATI webhook)
// ─────────────────────────────────────────────────────────────────────────────
function handleKitReply(waId, buttonText) {
  Logger.log('[KitTracking] handleKitReply waId=' + waId + ' btn="' + buttonText + '"');
  try {
    var normPhone = _normalisePhone(waId);
    if (!normPhone) {
      Logger.log('[KitTracking] No phone in waId, aborting.');
      return;
    }

    var sheet   = _getKitSheet();
    var lastRow = sheet.getLastRow();
    if (lastRow < 2) return;

    var rows = sheet.getRange(2, 1, lastRow - 1, KIT_COL.PHONE_SENT_TO).getValues();

    // Collect pending rows for this phone (siblings share same parent phone) —
    // but ONLY ones that actually had a "did you receive it?" follow-up sent
    // (FOLLOWUP_SENT='TRUE'). Bug found 2026-08-16: matching on phone + empty
    // deliveryDate alone would sweep up a BRAND NEW kit (just ordered, ETA
    // days out, no follow-up sent yet) into a "Kit Received" reply that was
    // actually about an older sibling kit on the same phone — auto-marking it
    // delivered the same day it was ordered. Requiring FOLLOWUP_SENT scopes
    // the reply to rows a confirmation prompt was genuinely sent for.
    var matchedRows = [];
    rows.forEach(function(row, idx) {
      var phone        = _normalisePhone(String(row[KIT_COL.PHONE_SENT_TO - 1] || ''));
      var deliveryDate = String(row[KIT_COL.DELIVERY_DATE - 1] || '').trim();
      var followupSent = String(row[KIT_COL.FOLLOWUP_SENT - 1] || '').trim().toUpperCase() === 'TRUE';
      if (phone && phone === normPhone && !deliveryDate && followupSent) matchedRows.push(idx + 2);
    });

    if (!matchedRows.length) {
      Logger.log('[KitTracking] No matching (follow-up-sent) pending row for phone ' + normPhone);
      return;
    }
    Logger.log('[KitTracking] Found ' + matchedRows.length + ' pending row(s) for phone ' + normPhone);

    matchedRows.forEach(function(matchRow) {
    var dataRow      = rows[matchRow - 2];
    var jlid         = String(dataRow[KIT_COL.JLID - 1]         || '').trim();
    var kitName      = String(dataRow[KIT_COL.KIT - 1]          || '').trim();
    var learnerName  = String(dataRow[KIT_COL.LEARNER_NAME - 1] || '').trim();
    var orderDateRaw = dataRow[KIT_COL.DATE_OF_ORDER - 1];
    var normJlid = jlid.replace(/[^A-Z0-9]$/i, '').trim();
    Logger.log('[KitTracking] Processing row ' + matchRow + ' JLID=' + normJlid + ' kit=' + kitName);

    // Write parent response
    sheet.getRange(matchRow, KIT_COL.PARENT_RESPONSE).setValue(buttonText);

    if (buttonText === 'Kit Received') {
      var today = new Date();

      // Fill Delivery Date + Time Taken
      sheet.getRange(matchRow, KIT_COL.DELIVERY_DATE).setValue(_formatDMY(today));
      var orderDate = (orderDateRaw instanceof Date) ? orderDateRaw : _parseDMY(String(orderDateRaw || ''));
      if (orderDate) {
        var diffDays = Math.round((today - orderDate) / (1000 * 60 * 60 * 24));
        sheet.getRange(matchRow, KIT_COL.TIME_TAKEN).setValue(diffDays + ' days');
      }

      // Update HubSpot kit status � internal enum value is "Received" (label: "Received by the Parents")
      if (normJlid) _updateHubspotKitStatus(normJlid, kitName, 'Received');
      try { kitTeacherNotify(matchRow, 'delivered'); } catch (kte2) { Logger.log('[KitTracking] teacher notify failed: ' + kte2.message); }

      // Auto-reply to parent - confirm via template (session messages unreliable)
      try {
        var confirmResult = sendWatiMessage(normPhone, 'kit_received_confirmation', [
          { name: 'kit',     value: kitName     },
          { name: 'learner', value: learnerName }
        ]);
        Logger.log('[KitTracking] Confirmation template result: ' + JSON.stringify(confirmResult));
      } catch(re) { Logger.log('[KitTracking] Auto-reply error: ' + re.message); }


      Logger.log('[KitTracking] Kit confirmed received � row ' + matchRow + ' updated.');

    } else if (buttonText === 'Not Received yet') {
      // Add HubSpot note
      if (normJlid) {
        var hs1 = fetchHubspotByJlid(normJlid);
        if (hs1 && hs1.success && hs1.data.dealId) {
          _addNoteToDeal(hs1.data.dealId,
            '[Kit Follow-up] Parent replied �Not Received yet� for kit: ' + kitName +
            ' on ' + _formatDMY(new Date()) + '. Verify with logistics and update parent.');
        }
      }
      // Auto-reply via template
      try {
        sendWatiMessage(normPhone, 'kit_not_received_reply', [
          { name: 'kit',     value: kitName     },
          { name: 'learner', value: learnerName }
        ]);
      } catch(re) { Logger.log('[KitTracking] Auto-reply error: ' + re.message); }

      Logger.log('[KitTracking] Not received � row ' + matchRow + ' flagged, HS note added.');

    } else if (buttonText === 'Need To check') {
      // Add HubSpot note
      if (normJlid) {
        var hs2 = fetchHubspotByJlid(normJlid);
        if (hs2 && hs2.success && hs2.data.dealId) {
          _addNoteToDeal(hs2.data.dealId,
            '[Kit Follow-up] Parent replied �Need To Check� for kit: ' + kitName +
            ' on ' + _formatDMY(new Date()) + '. Awaiting parent confirmation in 12-24 hrs.');
        }
      }
      // Auto-reply via template
      try {
        sendWatiMessage(normPhone, 'kit_need_to_check_reply', [
          { name: 'kit',     value: kitName     },
          { name: 'learner', value: learnerName }
        ]);
      } catch(re) { Logger.log('[KitTracking] Auto-reply error: ' + re.message); }

      Logger.log('[KitTracking] Need to check � row ' + matchRow + ' flagged, HS note added.');
    }

    }); // end matchedRows.forEach
  } catch (e) {
    Logger.log('[KitTracking] handleKitReply ERROR: ' + e.message + '\n' + e.stack);
  }
}

// ── ONE-TIME DIAGNOSTIC — find correct HubSpot internal names + enum values ───
// Run from GAS editor → check Execution Log
function diagKitHubSpotProperties() {
  var token = PropertiesService.getScriptProperties().getProperty('HUBSPOT_API_KEY');
  if (!token) { Logger.log('[KitDiag] No HUBSPOT_API_KEY set'); return; }

  // 1. Check deal property names for learning kit cost
  var costProps = ['learning_kit_cost', 'learning_kits_total_cost', 'total_learning_kit_cost', 'kit_cost'];
  Logger.log('[KitDiag] === Checking Learning Kit Cost property names ===');
  costProps.forEach(function(prop) {
    Utilities.sleep(800);
    var r = monitoredFetch('https://api.hubapi.com/crm/v3/properties/deals/' + prop, {
      headers: { 'Authorization': 'Bearer ' + token },
      muteHttpExceptions: true
    });
    if (r.getResponseCode() === 200) {
      var d = JSON.parse(r.getContentText());
      Logger.log('[KitDiag] FOUND: "' + prop + '" | label: "' + d.label + '" | type: ' + d.fieldType);
    } else {
      Logger.log('[KitDiag] NOT FOUND: "' + prop + '" (HTTP ' + r.getResponseCode() + ')');
    }
  });

  // 2. Check kit status enum values
  Logger.log('[KitDiag] === Checking kit status enum values ===');
  var kitProps = ['microbit_kit_status', 'makey_makey_kit_status', 'vr_headset__oculus_status', 'arduino_kit_status'];
  kitProps.forEach(function(prop) {
    Utilities.sleep(800);
    var r = monitoredFetch('https://api.hubapi.com/crm/v3/properties/deals/' + prop, {
      headers: { 'Authorization': 'Bearer ' + token },
      muteHttpExceptions: true
    });
    if (r.getResponseCode() !== 200) {
      Logger.log('[KitDiag] "' + prop + '" HTTP ' + r.getResponseCode() + ' (not found)');
      return;
    }
    var d = JSON.parse(r.getContentText());
    var options = (d.options || []).map(function(o) { return '"' + o.value + '" -> ' + o.label; });
    Logger.log('[KitDiag] "' + prop + '":\n  ' + (options.length ? options.join('\n  ') : '(no options)'));
  });
}

// ─────────────────────────────────────────────────────────────────────────────
// ONE-TIME DIAGNOSTIC � run manually to see valid enum values for kit properties
function diagKitEnumValues() {
  var token = PropertiesService.getScriptProperties().getProperty('HUBSPOT_API_KEY');
  // Use exact property names from _kitPropertyForType + common variants
  var props = [
    'microbit_kit_status',
    'vr_headset__oculus_status',    // double underscore
    'vr_headset_oculus_status',     // single underscore variant
    'makey_makey_kit_status',       // without __t_
    'makey_makey_kit_status__t_',   // with __t_
    'arduino_kit_status'
  ];
  props.forEach(function(prop) {
    Utilities.sleep(1500); // avoid bandwidth quota
    var resp = monitoredFetch('https://api.hubapi.com/crm/v3/properties/deals/' + prop, {
      headers: { 'Authorization': 'Bearer ' + token },
      muteHttpExceptions: true
    });
    var code = resp.getResponseCode();
    if (code !== 200) { Logger.log('[KitEnum] ' + prop + ': HTTP ' + code + ' (not found or error)'); return; }
    var data = JSON.parse(resp.getContentText());
    var options = (data.options || []).map(function(o) { return o.label + ' ? "' + o.value + '"'; });
    Logger.log('[KitEnum] ' + prop + ':\n  ' + (options.length ? options.join('\n  ') : '(no options � text field?)'));
  });
}

// UPDATE HUBSPOT KIT STATUS  (PATCH deal property)
// ─────────────────────────────────────────────────────────────────────────────
function _updateHubspotKitStatus(jlid, kitName, statusValue) {
  try {
    var prop = _kitPropertyForType(kitName);
    if (!prop) {
      Logger.log('[KitTracking] Unknown kit type "' + kitName + '" — no HubSpot property to update.');
      return;
    }

    var hs = fetchHubspotByJlid(jlid);
    if (!hs || !hs.success || !hs.data.dealId) {
      Logger.log('[KitTracking] Cannot update HubSpot — no dealId for ' + jlid);
      return;
    }

    var token = PropertiesService.getScriptProperties().getProperty('HUBSPOT_API_KEY');
    if (!token) {
      Logger.log('[KitTracking] HUBSPOT_API_KEY not set.');
      return;
    }

    var url = 'https://api.hubapi.com/crm/v3/objects/deals/' + hs.data.dealId;
    var resp = monitoredFetch(url, {
      method: 'PATCH',
      headers: {
        'Authorization': 'Bearer ' + token,
        'Content-Type': 'application/json'
      },
      payload: JSON.stringify({ properties: { [prop]: statusValue } }),
      muteHttpExceptions: true
    });

    var code = resp.getResponseCode();
    Logger.log('[KitTracking] HubSpot PATCH ' + prop + '="' + statusValue + '" → HTTP ' + code);
    if (code !== 200) {
      Logger.log('[KitTracking] HubSpot error body: ' + resp.getContentText().substring(0, 300));
    }
  } catch (e) {
    Logger.log('[KitTracking] _updateHubspotKitStatus ERROR: ' + e.message);
  }
}

// ─────────────────────────────────────────────────────────────────────────────
// GET KIT STATUS ENUM VALUES — callable from client to discover valid HubSpot values
// ─────────────────────────────────────────────────────────────────────────────
function getKitStatusEnums() {
  try {
    var token = PropertiesService.getScriptProperties().getProperty('HUBSPOT_API_KEY');
    if (!token) return { success: false, message: 'No API key' };
    var props = ['microbit_kit_status', 'makey_makey_kit_status', 'vr_headset__oculus_status', 'arduino_kit_status'];
    var results = {};
    props.forEach(function(prop) {
      Utilities.sleep(500);
      var resp = monitoredFetch('https://api.hubapi.com/crm/v3/properties/deals/' + prop, {
        headers: { 'Authorization': 'Bearer ' + token },
        muteHttpExceptions: true
      });
      var code = resp.getResponseCode();
      if (code === 200) {
        var d = JSON.parse(resp.getContentText());
        results[prop] = (d.options || []).map(function(o) { return { label: o.label, value: o.value }; });
      } else {
        results[prop] = 'HTTP ' + code;
      }
    });
    return { success: true, enums: results };
  } catch(e) {
    return { success: false, message: e.message };
  }
}

// ─────────────────────────────────────────────────────────────────────────────
// ADD NOTE TO HUBSPOT DEAL
// ─────────────────────────────────────────────────────────────────────────────
function _addNoteToDeal(dealId, noteBody) {
  try {
    var token = PropertiesService.getScriptProperties().getProperty('HUBSPOT_API_KEY');
    if (!token || !dealId || !noteBody) return;

    // Create note via CRM v3 engagements (Notes)
    var payload = {
      properties: {
        hs_note_body:      noteBody,
        hs_timestamp:      String(new Date().getTime())
      }
    };
    var resp = monitoredFetch('https://api.hubapi.com/crm/v3/objects/notes', {
      method: 'post',
      headers: { 'Authorization': 'Bearer ' + token, 'Content-Type': 'application/json' },
      payload: JSON.stringify(payload),
      muteHttpExceptions: true
    });

    var noteId = null;
    try { noteId = JSON.parse(resp.getContentText()).id; } catch(e2) {}

    // Associate note to deal
    if (noteId) {
      monitoredFetch(
        'https://api.hubapi.com/crm/v3/objects/notes/' + noteId + '/associations/deals/' + dealId + '/note_to_deal',
        {
          method: 'put',
          headers: { 'Authorization': 'Bearer ' + token, 'Content-Type': 'application/json' },
          payload: '{}',
          muteHttpExceptions: true
        }
      );
    }
    Logger.log('[KitTracking] Note added to deal ' + dealId + ' (noteId=' + noteId + ')');
  } catch (e) {
    Logger.log('[KitTracking] _addNoteToDeal ERROR: ' + e.message);
  }
}

// ─────────────────────────────────────────────────────────────────────────────
// GET KIT TRACKING DATA  (called from client dashboard)
// ─────────────────────────────────────────────────────────────────────────────
function getKitTrackingData() {
  try {
    var sheet   = _getKitSheet();
    var lastRow = sheet.getLastRow();
    if (lastRow < 2) return { success: true, rows: [], stats: { total: 0, delivered: 0, awaiting: 0, notReceived: 0, overdue: 0 } };

    var today = new Date();
    today.setHours(0, 0, 0, 0);

    var raw  = sheet.getRange(2, 1, lastRow - 1, KIT_LAST_COL).getValues();
    var addrExtra = [];
    try { if (sheet.getMaxColumns() >= KIT_COL.ADDR_OUTCOME) addrExtra = sheet.getRange(2, KIT_COL.ADDR_PREV, lastRow - 1, 2).getValues(); } catch (ae) {}
    var rows = [];

    var cutoff = new Date(2026, 0, 1); // Jan 1 2026 — ignore older rows

    raw.forEach(function(r, idx) {
      var srNo         = r[KIT_COL.SR_NO - 1];
      var learnerName  = String(r[KIT_COL.LEARNER_NAME - 1]   || '').trim();
      var kit          = String(r[KIT_COL.KIT - 1]            || '').trim();
      var orderRaw     = r[KIT_COL.DATE_OF_ORDER - 1];
      var tsMonth      = String(r[7]                           || '').trim(); // col H = Timestamp month
      var etaRaw       = r[KIT_COL.ETA - 1];
      // Delivery date — handle both Date objects and DD/MM/YYYY strings
      var deliveryRaw  = r[KIT_COL.DELIVERY_DATE - 1];
      var deliveryDate = '';
      if (deliveryRaw instanceof Date && !isNaN(deliveryRaw.getTime())) {
        deliveryDate = _formatDMY(deliveryRaw);
      } else if (deliveryRaw) {
        var dStr = String(deliveryRaw).trim();
        // Strip full timestamp if present (e.g. "Fri Apr 03 2026 00:00:00 GMT+0530...")
        if (dStr.length > 10 && dStr.indexOf('/') === -1) {
          var parsed = new Date(dStr);
          deliveryDate = isNaN(parsed.getTime()) ? dStr : _formatDMY(parsed);
        } else {
          deliveryDate = dStr;
        }
      }
      var timeTaken    = String(r[KIT_COL.TIME_TAKEN - 1]     || '').trim();
      var followupSent  = String(r[KIT_COL.FOLLOWUP_SENT - 1]   || '').trim();
      var sentAt        = r[KIT_COL.FOLLOWUP_SENT_AT - 1];
      var response      = String(r[KIT_COL.PARENT_RESPONSE - 1] || '').trim();
      var jlid          = String(r[KIT_COL.JLID - 1]            || '').trim();
      var followup2Sent = String(r[KIT_COL.FOLLOWUP2_SENT - 1]  || '').trim();
      var sentAt2       = r[KIT_COL.FOLLOWUP2_SENT_AT - 1];
      var addrStatus    = String(r[KIT_COL.ADDR_STATUS - 1]     || '').trim();
      var nudgeStage    = String(r[KIT_COL.NUDGE_STAGE - 1]     || '').trim();
      var orderPlaced   = String(r[KIT_COL.ORDER_PLACED - 1]    || '').trim().toUpperCase() === 'TRUE';

      if (!learnerName && !kit) return; // blank row

      // Parse order date — skip rows before Jan 2026. EXCEPTION: address-first
      // rows (created via _createBareKitRow, no order placed yet) have no
      // order date at all — never filter those out, or they'd be invisible
      // in the dashboard with no way to ever reach "Mark Order Placed".
      var orderDate = null;
      if (orderRaw instanceof Date) {
        orderDate = orderRaw;
      } else if (orderRaw) {
        orderDate = _parseDMY(String(orderRaw));
      }
      // Skip old rows — EXCEPT address-pipeline rows (no order yet, OR still
      // waiting on address), which must always be visible regardless of date.
      var isAddressPipelineRow = !orderPlaced && (addrStatus === 'Requested' || addrStatus === 'Received' || _kitIsClosedAddrStatus(addrStatus));
      var isAddressFirstRow = !orderRaw && addrStatus && !orderPlaced;
      if (!isAddressPipelineRow && !isAddressFirstRow && (!orderDate || orderDate < cutoff)) return;

      // Build orderMonth label e.g. �April 2026� � always from parsed orderDate (never col H formula)
      var MONTHS = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];
      var orderMonth = orderDate ? (MONTHS[orderDate.getMonth()] + ' ' + orderDate.getFullYear()) : '';

      // Parse ETA
      var etaStr = '';
      var etaDate = null;
      if (etaRaw instanceof Date) {
        etaDate = etaRaw;
        etaStr  = _formatDMY(etaRaw);
      } else if (etaRaw) {
        etaDate = _parseDMY(String(etaRaw));
        etaStr  = String(etaRaw).trim();
      }
      if (etaDate) etaDate.setHours(0, 0, 0, 0);

      var fupSentBool  = (followupSent  === 'TRUE' || followupSent  === 'true');
      var fup2SentBool = (followup2Sent === 'TRUE' || followup2Sent === 'true');
      var sentAtStr    = '';
      if (sentAt instanceof Date) sentAtStr = _formatDMY(sentAt);
      else if (sentAt) sentAtStr = String(sentAt).trim();
      var sentAt2Str = '';
      if (sentAt2 instanceof Date) sentAt2Str = _formatDMY(sentAt2);
      else if (sentAt2) sentAt2Str = String(sentAt2).trim();

      // Days since 2nd follow-up
      var daysSince2nd = null;
      if (fup2SentBool && sentAt2) {
        var t2 = (sentAt2 instanceof Date) ? sentAt2 : new Date(sentAt2);
        t2.setHours(0,0,0,0);
        daysSince2nd = Math.floor((today - t2) / 86400000);
      }

      // Compute status — refunded wins over everything (no ETA/overdue tracking applies)
      var isRefunded = String(r[26] || '').trim().toUpperCase() === 'TRUE';
      var needsCall = (nudgeStage === 'call_nudge_sent' && addrStatus !== 'Received' && !_kitIsClosedAddrStatus(addrStatus));

      // 'Requested' or 'Received' status is sufficient proof the row is in the
      // address pipeline — no need to gate on ADDR_REQUESTED_AT being stamped,
      // since that excludes rows where the request was sent outside the app or
      // where the stamp failed. Legacy rows only have 'Verified' (not these two).
      var addrRequestedAtRaw = r[KIT_COL.ADDR_REQUESTED_AT - 1];
      var inAddressPipeline = !orderPlaced && !isRefunded &&
        (addrStatus === 'Requested' || addrStatus === 'Received' || _kitIsClosedAddrStatus(addrStatus));

      var status = 'pending';
      if (isRefunded) {
        status = 'refunded';
      } else if (deliveryDate || response === 'Kit Received') {
        status = 'delivered';
      } else if (response === 'Not Received yet') {
        status = 'not_received';
      } else if (response === 'Need To check') {
        status = 'need_check';
      } else if (fup2SentBool && !response) {
        // 2nd reminder sent, still no reply ? escalated
        status = 'escalated';
      } else if (fupSentBool && !response) {
        status = 'awaiting';
      } else if (!fupSentBool && etaDate && etaDate <= today) {
        status = 'overdue';
      } else if (inAddressPipeline && addrStatus === 'Received') {
        // Parent confirmed address via the NEW pipeline — ready to order
        status = 'addr_received_pending_order';
      }

      rows.push({
        rowIndex:      idx + 2,
        srNo:          srNo || (idx + 1),
        learnerName:   learnerName,
        kit:           kit,
        orderMonth:    orderMonth,
        eta:           etaStr,
        deliveryDate:  deliveryDate,
        timeTaken:     timeTaken,
        followupSent:  fupSentBool,
        sentAt:        sentAtStr,
        followup2Sent: fup2SentBool,
        sentAt2:       sentAt2Str,
        daysSince2nd:  daysSince2nd,
        response:      response,
        jlid:          jlid,
        status:        status,
        refunded:      isRefunded,
        addrStatus:    addrStatus,
        orderPlaced:   orderPlaced,
        needsCall:     needsCall,
        inAddressPipeline: inAddressPipeline,
        nudgeStage:    nudgeStage,
        nudgeTier:     String(r[KIT_COL.NUDGE_TIER - 1] || '').trim(),
        // Address timeline — requested / opened / submitted
        addrRequestedAt:   _kitFormatDateTime(r[KIT_COL.ADDR_REQUESTED_AT - 1]),
        linkOpenCount:     r[KIT_COL.LINK_OPEN_COUNT - 1] || 0,
        linkFirstOpenedAt: _kitFormatDateTime(r[KIT_COL.LINK_FIRST_OPENED_AT - 1]),
        linkLastOpenedAt:  _kitFormatDateTime(r[KIT_COL.LINK_LAST_OPENED_AT - 1]),
        addrSubmittedAt:   _kitFormatDateTime(r[KIT_COL.ADDR_SUBMITTED_AT - 1]),
        addrChange:        _kitAddrChange(r[KIT_COL.ADDR_STATUS - 1], r[KIT_COL.DELIVERY_ADDRESS - 1], (addrExtra[idx] || [])[0], (addrExtra[idx] || [])[1]),
        prevAddress:       String((addrExtra[idx] || [])[0] || ''),
        // Extra detail fields
        country:      String(r[3]  || '').trim(),   // D: Country
        price:        String(r[4]  || '').trim(),   // E: Price EUR
        site:         String(r[5]  || '').trim(),   // F: Site
        orderDate:    (function() {
          var v = r[6];
          if (v instanceof Date) return _formatDMY(v);
          return String(v || '').trim();
        })(),                                        // G: Date of Order
        reason:       String(r[11] || '').trim(),   // L: Reason
        subscription: String(r[12] || '').trim(),   // M: Subscription
        roadmap:      String(r[13] || '').trim(),   // N: Roadmap
        sentBy:       String(r[14] || '').trim(),   // O: Sent By
        phone:        (function() { var p = String(r[19]||'').split(',').map(function(x){return x.replace(/\D/g,'');}).filter(Boolean); return p[0]||''; })(),
        phones:       String(r[19]||'').split(',').map(function(x){return x.replace(/\D/g,'');}).filter(Boolean),  // T: Phone Sent To (may be multi)
        // Reimbursement (parent-purchased kits)
        isReimbursement:      String(r[KIT_COL.REIMBURSEMENT - 1] || '').trim().toUpperCase() === 'TRUE',
        reimbursementAmount:  String(r[KIT_COL.REIMBURSEMENT_AMOUNT - 1] || '').trim(),
        reimbursementInvoiceLink: String(r[KIT_COL.REIMBURSEMENT_INVOICE_LINK - 1] || '').trim(),
        reimbursementReason:  String(r[KIT_COL.REIMBURSEMENT_REASON - 1] || '').trim(),
        reimbursementStatus:  String(r[KIT_COL.REIMBURSEMENT_STATUS - 1] || '').trim(),
        hsDealId:     String(r[KIT_COL.HS_DEAL_ID    - 1] || '').trim(),
        parentName:      String(r[KIT_COL.PARENT_NAME      - 1] || '').trim(),
        parentPhone:     String(r[KIT_COL.PARENT_PHONE     - 1] || '').trim(),
        parentEmail:     String(r[KIT_COL.PARENT_EMAIL     - 1] || '').trim(),
        deliveryAddress: String(r[KIT_COL.DELIVERY_ADDRESS - 1] || '').trim(),
        addrLine:        String(r[KIT_COL.ADDR_LINE        - 1] || '').trim(),
        addrCity:        String(r[KIT_COL.ADDR_CITY        - 1] || '').trim(),
        addrState:       String(r[KIT_COL.ADDR_STATE       - 1] || '').trim(),
        addrPostal:      String(r[KIT_COL.ADDR_POSTAL      - 1] || '').trim()
      });
    });

    var reimbursementPendingCount = rows.filter(function(r) {
      return r.isReimbursement && r.reimbursementStatus === 'Pending';
    }).length;

    // Stats
    var stats = {
      total:       rows.length,
      delivered:   rows.filter(function(r) { return r.status === 'delivered'; }).length,
      awaiting:    rows.filter(function(r) { return r.status === 'awaiting'; }).length,
      notReceived: rows.filter(function(r) { return r.status === 'not_received' || r.status === 'need_check'; }).length,
      overdue:     rows.filter(function(r) { return r.status === 'overdue'; }).length,
      escalated:   rows.filter(function(r) { return r.status === 'escalated'; }).length,
      refunded:    rows.filter(function(r) { return r.status === 'refunded'; }).length,
      addressReceivedPendingOrder: rows.filter(function(r) { return r.status === 'addr_received_pending_order'; }).length,
      needsCall:   rows.filter(function(r) { return r.needsCall; }).length,
      reimbursementPending: reimbursementPendingCount,
      addressAwaitingReply: rows.filter(function(r) { return r.inAddressPipeline && r.addrStatus === 'Requested'; }).length,
      askingAddressTotal: rows.filter(function(r) { return r.inAddressPipeline; }).length
    };

    Logger.log('[KitTracking] getKitTrackingData: ' + rows.length + ' rows, stats=' + JSON.stringify(stats));
    return { success: true, rows: rows, stats: stats };

  } catch (e) {
    Logger.log('[KitTracking] getKitTrackingData ERROR: ' + e.message);
    return { success: false, message: e.message, rows: [], stats: {} };
  }
}

// Lightweight sidebar-badge refresh — same stats as getKitTrackingData()
// but callers only need the counts, not the full row list. Used for the
// background poll that keeps the Kit Tracking sidebar badges live without
// requiring the user to open the page.
function getKitBadgeStats() {
  try {
    var full = getKitTrackingData();
    return { success: full.success, stats: full.stats || {} };
  } catch(e) {
    Logger.log('[KitTracking] getKitBadgeStats ERROR: ' + e.message);
    return { success: false, stats: {} };
  }
}

// Persist a HubSpot deal ID for a kit row so future UI renders can direct-link

// Fills the "HS Deal" id on Kit Tracking rows that do not have one yet, in a few bulk HubSpot searches (100 JLIDs each) instead of
// one slow lookup per click. Returns { success, filled: { JLID: dealId } }. Capped per call so it always finishes quickly.
function ktBackfillDealIds() {
  try {
    var sheet = _getKitSheet();
    var last = sheet.getLastRow();
    if (last < 2) return { success: true, filled: {} };
    var jl = sheet.getRange(2, KIT_COL.JLID, last - 1, 1).getValues();
    var hd = sheet.getRange(2, KIT_COL.HS_DEAL_ID, last - 1, 1).getValues();
    var need = {}, order = [];
    for (var i = 0; i < jl.length; i++) {
      var id = String(jl[i][0] || '').trim().toUpperCase();
      if (!id || String(hd[i][0] || '').trim()) continue;
      if (!need[id]) { need[id] = []; order.push(id); }
      need[id].push(i + 2);
    }
    order = order.slice(0, 300);
    if (!order.length) return { success: true, filled: {} };
    var token = PropertiesService.getScriptProperties().getProperty('HUBSPOT_API_KEY');
    var filled = {};
    for (var b = 0; b < order.length; b += 100) {
      var batch = order.slice(b, b + 100);
      var resp = monitoredFetch('https://api.hubapi.com/crm/v3/objects/deals/search', {
        method: 'post', headers: { 'Authorization': 'Bearer ' + token, 'Content-Type': 'application/json' },
        payload: JSON.stringify({ filterGroups: [{ filters: [{ propertyName: 'jetlearner_id', operator: 'IN', values: batch }] }], properties: ['jetlearner_id'], limit: 100 }),
        muteHttpExceptions: true
      });
      if (resp.getResponseCode() !== 200) { Logger.log('[ktBackfillDealIds] HTTP ' + resp.getResponseCode()); continue; }
      var data = JSON.parse(resp.getContentText());
      (data.results || []).forEach(function(d) {
        var jid = String((d.properties || {}).jetlearner_id || '').trim().toUpperCase();
        if (jid && !filled[jid]) filled[jid] = String(d.id);
      });
    }
    Object.keys(filled).forEach(function(jid) {
      (need[jid] || []).forEach(function(row) { sheet.getRange(row, KIT_COL.HS_DEAL_ID).setValue(filled[jid]); });
    });
    return { success: true, filled: filled };
  } catch (e) {
    Logger.log('[ktBackfillDealIds] ' + e.message);
    return { success: false, message: e.message, filled: {} };
  }
}

function ktSaveDealId(rowIndex, hsDealId) {
  try {
    if (!rowIndex || !hsDealId) return { success: false };
    var sheet = _getKitSheet();
    sheet.getRange(rowIndex, KIT_COL.HS_DEAL_ID).setValue(String(hsDealId));
    return { success: true };
  } catch(e) {
    return { success: false, message: e.message };
  }
}

// ─────────────────────────────────────────────────────────────────────────────
// RESEND KIT FOLLOW-UP  (manual resend from dashboard)
// ─────────────────────────────────────────────────────────────────────────────
// ─────────────────────────────────────────────────────────────────────────────
// FETCH LEARNER DETAILS FOR KIT FORM  (JLID lookup in Add Kit modal)
// ─────────────────────────────────────────────────────────────────────────────
function fetchKitLearnerDetails(jlid) {
  try {
    var hs = fetchHubspotByJlid(jlid);
    if (!hs || !hs.success) return { success: false, message: (hs && hs.message) || 'Learner not found for JLID: ' + jlid };
    var d = hs.data;

    // Check our own Kit Tracking sheet FIRST — HubSpot contact address writes
    // are permanently blocked by a portal scope restriction (confirmed via
    // diagnostics, see CHANGELOG V7.90/91), so the sheet is the real, fast,
    // accurate source now. Only fall back to a HubSpot round-trip if the
    // sheet has nothing (e.g. an address entered manually in HubSpot's own
    // UI by an ops user, which doesn't go through our token's scopes).
    var addrStr = '';
    var sheetAddrStatus = '';
    var addrReceivedAt = '';
    var kitRowIndex = _findOpenKitRowByJlid(String(jlid).trim().toUpperCase());
    if (kitRowIndex) {
      var kitSheet = _getKitSheet();
      addrStr = String(kitSheet.getRange(kitRowIndex, KIT_COL.DELIVERY_ADDRESS).getValue() || '').trim();
      sheetAddrStatus = String(kitSheet.getRange(kitRowIndex, KIT_COL.ADDR_STATUS).getValue() || '').trim();
      addrReceivedAt = _kitFormatDateTime(kitSheet.getRange(kitRowIndex, KIT_COL.ADDR_SUBMITTED_AT).getValue());
    }
    if (!addrStr && d.dealId) {
      var addrObj = _fetchContactAddress(d.dealId);
      addrStr = [addrObj.address, addrObj.city, addrObj.state, addrObj.zip, addrObj.country]
        .filter(function(p) { return p && String(p).trim(); }).join(', ');
    }
    var hasAddr = !!addrStr;

    // Check if address request already pending — sheet status takes priority
    // over the cache, since it reflects the real Received/Requested state.
    var phone       = _normalisePhone(d.parentContact || '');
    var addrPending = sheetAddrStatus
      ? (sheetAddrStatus === 'Requested')
      : (phone ? !!(CacheService.getScriptCache().get('KIT_ADDR_REQ_' + phone)) : false);

    // >1 subscription line item on the deal = renewed learner
    var lineItemCount = d.dealId ? _countDealLineItems(d.dealId) : 0;
    var isRenewed      = lineItemCount > 1;

    return {
      success:          true,
      isRenewedLearner: isRenewed,
      lineItemCount:    lineItemCount,
      learnerName:      d.learnerName      || '',
      subscription:     d.planName         || '',
      country:          d.country          || '',
      shipBlocked:      _kitCountryBlocked(d.country),   // outside our logistics — don't request an address
      clsManagerName:   d.clsManagerName   || '',
      kitCostSoFar:     d.learningKitCost  || 0,
      dealId:           d.dealId           || '',
      phone:            phone,
      deliveryAddress:  addrStr,       // existing address shown as reference only — always reconfirm
      hasAddress:       hasAddr,        // true = address exists but still needs reconfirmation
      addressPending:   addrPending,    // WATI already sent this session, awaiting new reply
      addressReceivedAt: addrReceivedAt, // when this address was actually confirmed by the parent
      addressStale:     hasAddr         // always treat existing address as potentially stale
    };
  } catch (e) {
    Logger.log('[KitTracking] fetchKitLearnerDetails ERROR: ' + e.message);
    return { success: false, message: e.message };
  }
}

// ─────────────────────────────────────────────────────────────────────────────
// ADD KIT ENTRY  (called from client Add Kit modal)
// ─────────────────────────────────────────────────────────────────────────────
function addKitEntry(data) {
  try {
    var sheet   = _getKitSheet();
    var sheetLastRow = sheet.getLastRow();

    // Find actual last data row � scan col A from bottom, skip empty/formatted rows
    var lastDataRow = 1;
    if (sheetLastRow >= 2) {
      var colA = sheet.getRange(2, 1, sheetLastRow - 1, 1).getValues();
      for (var i = colA.length - 1; i >= 0; i--) {
        if (String(colA[i][0]).trim() !== '') { lastDataRow = i + 2; break; }
      }
    }

    // Auto Sr No = highest existing Sr No + 1
    var lastSrNo = 0;
    if (sheetLastRow >= 2) {
      var srValues = sheet.getRange(2, KIT_COL.SR_NO, sheetLastRow - 1, 1).getValues();
      srValues.forEach(function(r) {
        var v = parseInt(r[0], 10);
        if (!isNaN(v) && v > lastSrNo) lastSrNo = v;
      });
    }
    var srNo = lastSrNo + 1;

    // Auto Timestamp Month from order date  e.g. "April-26"
    var MONTHS = ['January','February','March','April','May','June','July','August','September','October','November','December'];
    var SHORT_MONTHS = ['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec'];
    var tsMonth = '';
    var orderDate = null;
    if (data.orderDate) {
      // data.orderDate arrives as "YYYY-MM-DD" from HTML date input
      var parts = data.orderDate.split('-');
      if (parts.length === 3) {
        orderDate = new Date(parseInt(parts[0]), parseInt(parts[1]) - 1, parseInt(parts[2]));
        tsMonth = MONTHS[orderDate.getMonth()] + '-' + String(orderDate.getFullYear()).slice(2);
        // e.g. "April-26"
      }
    }

    // Format dates DD/MM/YYYY
    var fmtDate = function(iso) {
      if (!iso) return '';
      var p = iso.split('-');
      if (p.length !== 3) return iso;
      return p[2] + '/' + p[1] + '/' + p[0];
    };

    var jlid = String(data.jlid || '').trim();

    // Write per-column to skip col H (formulated in sheet � never overwrite)
    var writeRow = lastDataRow + 1;
    var writeMap = [
      [1,  srNo],                        // A: Sr No
      [2,  data.learnerName || ''],      // B: Learner's name
      [3,  data.kit         || ''],      // C: Kit
      [4,  data.country     || ''],      // D: Country
      [5,  data.price       || ''],      // E: Price (EUR)
      [6,  data.site        || ''],      // F: Site
      [7,  fmtDate(data.orderDate)],     // G: Date of Order
      // col 8 (H) = SKIP � formula in sheet
      [9,  fmtDate(data.eta)],           // I: ETA
      [10, fmtDate(data.deliveryDate)],  // J: Delivery Date
      [12, data.reason       || ''],     // L: Reason
      [13, data.subscription || ''],     // M: Current Subscription
      [14, data.roadmap      || ''],     // N: Roadmap
      [15, data.sentBy       || ''],     // O: Name
      [16, jlid],                        // P: JLID
      [KIT_COL.DELIVERY_ADDRESS, data.deliveryAddress || ''],  // W: Delivery Address
      [KIT_COL.ADDR_STATUS,      data.deliveryAddress ? 'Verified' : '']  // X: Addr Status
    ];
    writeMap.forEach(function(pair) {
      sheet.getRange(writeRow, pair[0]).setValue(pair[1]);
    });
    Logger.log('[KitTracking] addKitEntry: wrote to row ' + writeRow + ' sr=' + srNo);
    Logger.log('[KitTracking] addKitEntry: row added sr=' + srNo + ' learner=' + data.learnerName + ' jlid=' + jlid + ' row=' + writeRow);

    // Add Kit Entry always creates a NEW row. If the parent had already sent an address (address-first
    // row, same learner + kit, no order yet) that older row would sit in Asking Address forever,
    // still offering "Mark Order Placed" — close it now that the order exists.
    try { _kitCloseDanglingAddressRow(jlid, data.kit, writeRow); }
    catch(dce) { Logger.log('[KitTracking] addKitEntry: closing old address row failed (non-fatal): ' + dce.message); }

    // ── HubSpot updates on kit entry ──────────────────────────────────
    var price = parseFloat(data.price) || 0;
    var hsUpdated = false, hsWarning = '';
    if (!jlid) {
      hsWarning = 'No JLID — HubSpot status/cost and parent WhatsApp were skipped.';
    } else {
      try {
        var hs = fetchHubspotByJlid(jlid);
        if (!hs || !hs.success || !hs.data || !hs.data.dealId) {
          hsWarning = 'HubSpot deal not found for ' + jlid + ' — status/cost not updated.';
        }
        if (hs && hs.success && hs.data && hs.data.dealId) {
          var token    = PropertiesService.getScriptProperties().getProperty('HUBSPOT_API_KEY');
          var dealId   = hs.data.dealId;
          // Persist dealId so UI can direct-link without an async lookup
          sheet.getRange(writeRow, KIT_COL.HS_DEAL_ID).setValue(dealId);
          var kitProp  = _kitPropertyForType(data.kit || '');
          var hsProps  = {};

          // Kit status → "Sent by Us" (internal enum = "Sent")
          if (kitProp) hsProps[kitProp] = 'Sent';

          // Accumulate learning_kit_cost — fetch current value directly from deal (not search cache)
          if (price > 0) {
            var existing = _getHubSpotDealKitCost(dealId, token);
            hsProps['learning_kit_cost'] = existing + price;
            Logger.log('[KitTracking] learning_kit_cost: existing=' + existing + ' + new=' + price + ' = ' + hsProps['learning_kit_cost']);
          }

          if (!kitProp) {
            hsWarning = (hsWarning ? hsWarning + ' ' : '') + 'Kit type "' + (data.kit||'') + '" has no HubSpot status property mapped.';
          }

          // PATCH 1: kit status + cost (never blocked by subscription enum issues)
          if (Object.keys(hsProps).length > 0) {
            var patchResp = monitoredFetch('https://api.hubapi.com/crm/v3/objects/deals/' + dealId, {
              method: 'PATCH',
              headers: { 'Authorization': 'Bearer ' + token, 'Content-Type': 'application/json' },
              payload: JSON.stringify({ properties: hsProps }),
              muteHttpExceptions: true
            });
            var patchCode = patchResp.getResponseCode();
            Logger.log('[KitTracking] addKitEntry HubSpot PATCH HTTP ' + patchCode + ' props=' + JSON.stringify(hsProps));
            if (patchCode !== 200) {
              var patchErr = patchResp.getContentText();
              Logger.log('[KitTracking] addKitEntry PATCH ERROR: ' + patchErr.substring(0, 500));
              hsWarning = (hsWarning ? hsWarning + ' ' : '') + 'HubSpot update failed (HTTP ' + patchCode + '): ' + patchErr.substring(0, 200);
            } else {
              hsUpdated = true;
            }
          }

          // PATCH 2: subscription — mapped to HubSpot's internal enum values.
          // Form dropdown uses "Yearly"/"2 Yearly"/"3 Yearly"/"Half Yearly"; HS wants
          // "Annual"/"2 Years"/"3 years"/"Half-Yearly". A bad value here only skips
          // subscription, never the status/cost above.
          if (data.subscription) {
            var _SUB_HS_MAP = {
              'yearly': 'Annual', 'annual': 'Annual', '1 year': 'Annual',
              '2 yearly': '2 Years', '2 years': '2 Years',
              '3 yearly': '3 years', '3 years': '3 years',
              '4 yearly': '4 years', '4 years': '4 years',
              'half yearly': 'Half-Yearly', 'half-yearly': 'Half-Yearly',
              'quarterly': 'Quarterly', 'monthly': 'Monthly',
              'credit transfer': 'Credit Transfer'
            };
            var subKey = String(data.subscription).toLowerCase().replace(/[-_]/g, ' ').replace(/\s+/g, ' ').trim();
            var hsSub = _SUB_HS_MAP[subKey] || (String(data.subscription).indexOf('GCSE') === 0 ? data.subscription : null);
            if (hsSub) {
              var subResp = monitoredFetch('https://api.hubapi.com/crm/v3/objects/deals/' + dealId, {
                method: 'PATCH',
                headers: { 'Authorization': 'Bearer ' + token, 'Content-Type': 'application/json' },
                payload: JSON.stringify({ properties: { subscription: hsSub } }),
                muteHttpExceptions: true
              });
              Logger.log('[KitTracking] addKitEntry subscription PATCH "' + hsSub + '" HTTP ' + subResp.getResponseCode());
              if (subResp.getResponseCode() !== 200) {
                Logger.log('[KitTracking] subscription PATCH ERROR: ' + subResp.getContentText().substring(0, 300));
              }
            } else {
              Logger.log('[KitTracking] subscription "' + data.subscription + '" not mappable to HS enum — skipped.');
            }
          }
        }
      } catch (hsErr) {
        hsWarning = (hsWarning ? hsWarning + ' ' : '') + 'HubSpot update error: ' + hsErr.message;
        Logger.log('[KitTracking] HubSpot kit update ERROR (non-fatal): ' + hsErr.message);
      }
    }

    // ── Send WATI kit-sent confirmation to parent ──────────────────────────
    var watiSent = false;
    var noteSaved = false;
    if (jlid) {
      try {
        var hsKitOrder = fetchHubspotByJlid(jlid);
        if (hsKitOrder && hsKitOrder.success && hsKitOrder.data) {
          var kd = hsKitOrder.data;
          var kitPhone = _normalisePhone(kd.parentContact || '');
          var kitParentName = kd.parentName || data.learnerName || '';
          // Use address passed from UI (collected from parent or HubSpot) — only fall back to HS fetch if not provided
          var deliveryAddrStr = '';
          if (data.deliveryAddress && String(data.deliveryAddress).trim()) {
            deliveryAddrStr = 'Delivery to ' + (data.learnerName || '') + ', ' + String(data.deliveryAddress).trim();
          } else {
            var contactAddr = kd.dealId ? _fetchContactAddress(kd.dealId) : {};
            deliveryAddrStr = _buildKitAddress(data.learnerName || '', contactAddr, kd.country || data.country || '');
          }

          // Format delivery date for WATI (ETA)
          var watiDeliveryDate = data.eta || '';

          if (kitPhone) {
            try {
              sendWatiMessage(kitPhone, 'migration_kit_sent_by_us_parent_information', [
                { name: 'Parent',        value: kitParentName     },
                { name: 'Kit_name',      value: data.kit || ''    },
                { name: 'Delivery_date', value: watiDeliveryDate  },
                { name: 'Address',       value: deliveryAddrStr   }
              ]);
              watiSent = true;
              sendMakeyMaterialsList(kitPhone, kitParentName, data.learnerName || kd.learnerName, data.kit);
            } catch(we) { Logger.log('[addKitEntry] WATI error: ' + we.message); }
          }

          // Add HubSpot note
          if (kd.dealId) {
            try {
              var noteLines = [
                'Kit Order Entry',
                'Ordered: ' + (data.orderDate || ''),
                'Kit: ' + (data.kit || '') + (data.price ? ' — €' + data.price : ''),
                'ETA: ' + (data.eta || ''),
                'Reason: ' + (data.reason || ''),
                'Sent by: ' + (data.sentBy || '')
              ];
              if (data.orderNo) noteLines.push('Order No: ' + data.orderNo);
              if (data.orderLink || data.amazonLink) noteLines.push(data.orderLink || data.amazonLink);
              _addNoteToDeal(kd.dealId, noteLines.join('\n'));
              noteSaved = true;
            } catch(ne) { Logger.log('[addKitEntry] Note error: ' + ne.message); }
          }
        }
      } catch(kitE) { Logger.log('[addKitEntry] WATI/note block error: ' + kitE.message); }
    }

    if (jlid && !watiSent) {
      hsWarning = (hsWarning ? hsWarning + ' ' : '') + 'WhatsApp message to parent was not sent.';
    }

    return { success: true, srNo: srNo, watiSent: watiSent, noteSaved: noteSaved, hsUpdated: hsUpdated, warning: hsWarning || null };

  } catch (e) {
    Logger.log('[KitTracking] addKitEntry ERROR: ' + e.message);
    return { success: false, message: e.message };
  }
}

// ─────────────────────────────────────────────────────────────────────────────
// SEND FOLLOW-UP BY ROW INDEX  (manual send — handles missing JLID via auto-lookup)
// ─────────────────────────────────────────────────────────────────────────────
function sendKitFollowUpByRow(rowIndex, jlidOverride) {
  var timeline = [];
  try {
    var sheet = _getKitSheet();
    var row   = sheet.getRange(rowIndex, 1, 1, KIT_COL.PHONE_SENT_TO).getValues()[0];

    var learnerName = String(row[KIT_COL.LEARNER_NAME - 1] || '').trim();
    var kitName     = String(row[KIT_COL.KIT - 1]          || '').trim();
    var jlid        = jlidOverride || String(row[KIT_COL.JLID - 1] || '').trim();

    // Auto-find JLID if missing
    if (!jlid) {
      jlid = _findJlidByKitStatus(learnerName, kitName) || '';
      if (!jlid) return { success: false, needJlid: true, message: 'Could not auto-find JLID for "' + learnerName + '". Please enter JLID manually.', timeline: timeline };
      // Save it to sheet
      sheet.getRange(rowIndex, KIT_COL.JLID).setValue(jlid);
      Logger.log('[KitTracking] sendKitFollowUpByRow: auto-filled JLID=' + jlid + ' for row ' + rowIndex);
    }

    var hsStarted = new Date().getTime();
    var hs = fetchHubspotByJlid(jlid);
    if (!hs || !hs.success || !hs.data.parentContact) {
      _timelineAdd(timeline, 'hubspot_lookup', 'HubSpot Parent Contact Failed', 'failed', hsStarted, (hs && hs.message) || '');
      return { success: false, message: 'HubSpot lookup failed for ' + jlid + ': ' + (hs && hs.message), timeline: timeline };
    }
    _timelineAdd(timeline, 'hubspot_lookup', 'HubSpot Parent Contact Found', 'success', hsStarted, '');

    var phone      = _normalisePhone(hs.data.parentContact);
    var parentName = hs.data.parentName || hs.data && hs.data.parentName || learnerName;
    if (!phone) return { success: false, message: 'No phone number found for ' + jlid, timeline: timeline };

    var whatsappStarted = new Date().getTime();
    var watiResult = sendWatiMessage(phone, 'migration_kit_fup_sent_by_us', [
      { name: 'Parent',   value: parentName  },
      { name: 'Kit_name', value: kitName     },
      { name: 'Learner',  value: learnerName }
    ]);
    Logger.log('[KitTracking] sendKitFollowUpByRow: WATI=' + JSON.stringify(watiResult));
    _timelineAdd(timeline, 'kit_whatsapp', 'Parent WhatsApp Sent', watiResult && watiResult.success === false ? 'failed' : 'success', whatsappStarted, phone);

    var sheetStarted = new Date().getTime();
    sheet.getRange(rowIndex, KIT_COL.FOLLOWUP_SENT).setValue('TRUE');
    sheet.getRange(rowIndex, KIT_COL.FOLLOWUP_SENT_AT).setValue(new Date());
    sheet.getRange(rowIndex, KIT_COL.PHONE_SENT_TO).setValue(phone);
    _timelineAdd(timeline, 'sheet_update', 'Kit Reminder Logged', 'success', sheetStarted, '');

    return { success: true, message: 'Follow-up sent to ' + phone, jlid: jlid, timeline: timeline };
  } catch (e) {
    Logger.log('[KitTracking] sendKitFollowUpByRow ERROR: ' + e.message);
    return { success: false, message: e.message, timeline: timeline };
  }
}

// ─────────────────────────────────────────────────────────────────────────────
// RESEND KIT FOLLOW-UP  (manual resend from dashboard)
// ─────────────────────────────────────────────────────────────────────────────
function resendKitFollowUp(jlid) {
  var timeline = [];
  try {
    if (!jlid) return { success: false, message: 'No JLID provided.', timeline: timeline };
    var sheet   = _getKitSheet();
    var lastRow = sheet.getLastRow();
    if (lastRow < 2) return { success: false, message: 'Sheet empty.', timeline: timeline };

    var rows = sheet.getRange(2, 1, lastRow - 1, KIT_COL.PHONE_SENT_TO).getValues();
    var matchRow = -1;
    rows.forEach(function(r, idx) {
      if (matchRow > -1) return;
      if (String(r[KIT_COL.JLID - 1] || '').trim() === jlid) matchRow = idx + 2;
    });

    if (matchRow === -1) return { success: false, message: 'JLID not found in sheet: ' + jlid, timeline: timeline };

    var dataRow     = rows[matchRow - 2];
    var learnerName = String(dataRow[KIT_COL.LEARNER_NAME - 1] || '').trim();
    var kitName     = String(dataRow[KIT_COL.KIT - 1]          || '').trim();

    var hsStarted = new Date().getTime();
    var hs = fetchHubspotByJlid(jlid);
    if (!hs || !hs.success || !hs.data.parentContact) {
      _timelineAdd(timeline, 'hubspot_lookup', 'HubSpot Parent Contact Failed', 'failed', hsStarted, (hs && hs.message) || '');
      return { success: false, message: 'HubSpot lookup failed for ' + jlid, timeline: timeline };
    }
    _timelineAdd(timeline, 'hubspot_lookup', 'HubSpot Parent Contact Found', 'success', hsStarted, '');

    var phone      = _normalisePhone(hs.data.parentContact);
    var parentName = hs.data.parentName || learnerName || 'Parent';
    if (!phone) return { success: false, message: 'No phone found for ' + jlid, timeline: timeline };

    var whatsappStarted = new Date().getTime();
    var watiResult = sendWatiMessage(phone, 'migration_kit_fup_sent_by_us', [
      { name: 'Parent',   value: parentName  },
      { name: 'Kit_name', value: kitName     },
      { name: 'Learner',  value: learnerName }
    ]);
    Logger.log('[KitTracking] Resend result: ' + JSON.stringify(watiResult));
    _timelineAdd(timeline, 'kit_whatsapp', 'Parent WhatsApp Sent', watiResult && watiResult.success === false ? 'failed' : 'success', whatsappStarted, phone);

    // Update sheet
    var sheetStarted = new Date().getTime();
    sheet.getRange(matchRow, KIT_COL.FOLLOWUP_SENT).setValue('TRUE');
    sheet.getRange(matchRow, KIT_COL.FOLLOWUP_SENT_AT).setValue(new Date());
    sheet.getRange(matchRow, KIT_COL.PHONE_SENT_TO).setValue(phone);
    _timelineAdd(timeline, 'sheet_update', 'Kit Reminder Logged', 'success', sheetStarted, '');

    return { success: true, message: 'Follow-up resent to ' + phone, timeline: timeline };
  } catch (e) {
    Logger.log('[KitTracking] resendKitFollowUp ERROR: ' + e.message);
    return { success: false, message: e.message, timeline: timeline };
  }
}

// -----------------------------------------------------------------------------
// UPDATE KIT ROW  (manual edit from dashboard � pencil button)
// -----------------------------------------------------------------------------
function updateKitRow(data) {
  try {
    var rowIndex     = parseInt(data.rowIndex, 10);
    var jlid         = String(data.jlid         || '').trim();
    var deliveryDate = String(data.deliveryDate || '').trim();
    var newEtaIn     = String(data.eta || '').trim();   // YYYY-MM-DD, optional
    var response     = String(data.response     || '').trim();

    if (!rowIndex || rowIndex < 2) return { success: false, message: 'Invalid row index.' };

    var sheet = _getKitSheet();
    var row   = sheet.getRange(rowIndex, 1, 1, KIT_COL.PHONE_SENT_TO).getValues()[0];
    var kitName      = String(row[KIT_COL.KIT - 1]          || '').trim();
    var learnerName  = String(row[KIT_COL.LEARNER_NAME - 1] || '').trim();
    var existingJlid = String(row[KIT_COL.JLID - 1]         || '').trim();

    // Update JLID if provided and different
    if (jlid && jlid !== existingJlid) {
      sheet.getRange(rowIndex, KIT_COL.JLID).setValue(jlid);
      Logger.log('[KitTracking] updateKitRow: JLID=' + jlid + ' row=' + rowIndex);
    }
    var effectiveJlid = jlid || existingJlid;

    // Update delivery date + compute time taken
    if (deliveryDate) {
      sheet.getRange(rowIndex, KIT_COL.DELIVERY_DATE).setValue(deliveryDate);
      var orderRaw  = row[KIT_COL.DATE_OF_ORDER - 1];
      var orderDate = (orderRaw instanceof Date) ? orderRaw : _parseDMY(String(orderRaw || ''));
      var delivDate = _parseDMY(deliveryDate);
      if (orderDate && delivDate) {
        var days = Math.round((delivDate - orderDate) / 86400000);
        sheet.getRange(rowIndex, KIT_COL.TIME_TAKEN).setValue(days + ' days');
      }
      Logger.log('[KitTracking] updateKitRow: DeliveryDate=' + deliveryDate + ' row=' + rowIndex);
    }

    // Expected delivery date (ETA) edit — remember what it was so the parent/teacher messages can show old -> new
    var etaChanged = false, oldEtaStr = '';
    if (newEtaIn) {
      var oldEtaCell = row[KIT_COL.ETA - 1];
      var oldEtaD = (oldEtaCell instanceof Date) ? oldEtaCell : _parseDMY(String(oldEtaCell || ''));
      var newEtaP = newEtaIn.split('-');
      var newEtaD = new Date(parseInt(newEtaP[0], 10), parseInt(newEtaP[1], 10) - 1, parseInt(newEtaP[2], 10));
      if (!isNaN(newEtaD.getTime())) {
        oldEtaStr = oldEtaD && !isNaN(oldEtaD.getTime()) ? Utilities.formatDate(oldEtaD, Session.getScriptTimeZone(), 'yyyy-MM-dd') : '';
        if (oldEtaStr !== newEtaIn) {
          sheet.getRange(rowIndex, KIT_COL.ETA).setValue(newEtaD);
          etaChanged = true;
          Logger.log('[KitTracking] updateKitRow: ETA ' + oldEtaStr + ' -> ' + newEtaIn + ' row=' + rowIndex);
        }
      }
    }

    // Update parent response
    if (response) {
      sheet.getRange(rowIndex, KIT_COL.PARENT_RESPONSE).setValue(response);
      Logger.log('[KitTracking] updateKitRow: Response=�' + response + '� row=' + rowIndex);
    }

    var hsStatus = 'skipped';

    // Kit Received ? update HubSpot kit status
    if (response === 'Kit Received') {
      if (!effectiveJlid) {
        hsStatus = 'no_jlid';
        Logger.log('[KitTracking] updateKitRow: Kit Received but no JLID � HubSpot NOT updated.');
      } else {
        var prop = _kitPropertyForType(kitName);
        if (!prop) {
          hsStatus = 'unknown_kit';
          Logger.log('[KitTracking] updateKitRow: unknown kit type "' + kitName + '" � cannot map to HubSpot property.');
        } else {
          try {
            var hsLookup = fetchHubspotByJlid(effectiveJlid);
            if (!hsLookup || !hsLookup.success || !hsLookup.data.dealId) {
              hsStatus = 'no_deal';
              Logger.log('[KitTracking] updateKitRow: no dealId for ' + effectiveJlid);
            } else {
              var token = PropertiesService.getScriptProperties().getProperty('HUBSPOT_API_KEY');
              var url   = 'https://api.hubapi.com/crm/v3/objects/deals/' + hsLookup.data.dealId;
              var patchBody = {};
              patchBody[prop] = 'Received'; // internal enum value (label: "Received by the Parents")
              var resp = monitoredFetch(url, {
                method: 'PATCH',
                headers: { 'Authorization': 'Bearer ' + token, 'Content-Type': 'application/json' },
                payload: JSON.stringify({ properties: patchBody }),
                muteHttpExceptions: true
              });
              var code = resp.getResponseCode();
              var fullBody = resp.getContentText();
              Logger.log('[KitTracking] updateKitRow: SENDING prop="' + prop + '" value="Received" dealId=' + hsLookup.data.dealId);
              Logger.log('[KitTracking] updateKitRow: HubSpot PATCH HTTP ' + code + ' FULL_BODY=' + fullBody);
              hsStatus = (code === 200) ? 'updated' : ('http_' + code + ': ' + fullBody.substring(0, 200));
            }
          } catch (hsErr) {
            hsStatus = 'error: ' + hsErr.message;
            Logger.log('[KitTracking] updateKitRow: HubSpot error: ' + hsErr.message);
          }
        }
      }
    }

    // Not Received / Need To Check ? add HubSpot note
    if ((response === 'Not Received yet' || response === 'Need To check') && effectiveJlid) {
      try {
        var hsN = fetchHubspotByJlid(effectiveJlid);
        if (hsN && hsN.success && hsN.data.dealId) {
          _addNoteToDeal(hsN.data.dealId, '[Kit Tracking] Manual update: ' + response + ' for ' + kitName + ' � ' + learnerName);
        }
      } catch (noteErr) {
        Logger.log('[KitTracking] updateKitRow: note failed: ' + noteErr.message);
      }
    }

    // Kit Received: tell the teacher (once; same thread) — independent of whether the parent is messaged
    var teacherRes = null;
    if (response === 'Kit Received' || (deliveryDate && !response)) {
      try { teacherRes = kitTeacherNotify(rowIndex, 'delivered'); } catch (kte) { Logger.log('[KitTracking] teacher notify failed: ' + kte.message); }
    }

    // Build user-facing message
    var msg = 'Sheet updated.';
    if (response === 'Kit Received') {
      if (hsStatus === 'updated')       msg = 'Sheet updated ?  HubSpot ' + prop + ' ? Received by the Parents ?';
      else if (hsStatus === 'no_jlid')  msg = 'Sheet updated ?  HubSpot SKIPPED � JLID missing. Add JLID and save again.';
      else if (hsStatus === 'no_deal')  msg = 'Sheet updated ?  HubSpot SKIPPED � deal not found for ' + effectiveJlid;
      else if (hsStatus === 'unknown_kit') msg = 'Sheet updated ?  HubSpot SKIPPED � kit type "' + kitName + '" not mapped.';
      else                              msg = 'Sheet updated ?  HubSpot failed: ' + hsStatus;
    }

    return { success: true, message: msg, hsStatus: hsStatus, etaChanged: etaChanged, oldEta: oldEtaStr, newEta: newEtaIn, teacher: teacherRes };
  } catch (e) {
    Logger.log('[KitTracking] updateKitRow ERROR: ' + e.message);
    return { success: false, message: e.message };
  }
}

// REGISTER DAILY TRIGGER  (call once from initializeSystem or manually)
function setupKitTrackingTrigger() {
  // Remove any existing duplicate triggers first
  ScriptApp.getProjectTriggers().forEach(function(t) {
    if (t.getHandlerFunction() === 'sendKitFollowUps') {
      ScriptApp.deleteTrigger(t);
    }
  });
  ScriptApp.newTrigger('sendKitFollowUps')
    .timeBased()
    .everyDays(1)
    .atHour(8)
    .create();
  Logger.log('[KitTracking] Daily trigger registered for sendKitFollowUps at 8am.');
}

function testKaiConfirmMsg() {
  var result = sendWatiMessage('447711736472', 'kit_received_confirmation', [
    { name: 'kit',     value: 'VR Headset'   },
    { name: 'learner', value: 'Kai Thobani' }
  ]);
  Logger.log('Result: ' + JSON.stringify(result));
}


// ── addPWBEntry — called from UI "Add Entry" in Parent Will Buy mode ───────
function addPWBEntry(data) {
  try {
    var sheetId = PropertiesService.getScriptProperties().getProperty('SHEET_ID_KIT_TRACKING')
                  || '17Jsa2Kl2AkI5SgtlITYGqb-Q-PxfzkNFzzG5HwBJp_Q';
    var sheet = SpreadsheetApp.openById(sheetId).getSheetByName('Parent_will_buy');
    if (!sheet) return { success: false, message: 'Parent_will_buy sheet not found' };

    // Fetch HubSpot data for names/phone
    var learnerName = '';
    var parentName  = '';
    var phone       = '';
    try {
      var hs = fetchHubspotByJlid((data.jlid || '').trim());
      if (hs && hs.success && hs.data) {
        learnerName = hs.data.learnerName || '';
        parentName  = hs.data.parentName  || '';
        phone       = _normalisePhone(hs.data.parentContact || hs.data.phone || '');
      }
    } catch(e) { Logger.log('[addPWBEntry] HS lookup failed: ' + e.message); }

    var kit = _getKitForCourse(data.courseName || '') || '';
    var lastRow = sheet.getLastRow();
    var srNo = lastRow < 2 ? 1 : (sheet.getRange(lastRow, 1).getValue() || 0) + 1;

    var now        = new Date();
    var entryDate  = Utilities.formatDate(now, Session.getScriptTimeZone(), 'dd/MM/yyyy');
    var entryMonth = Utilities.formatDate(now, Session.getScriptTimeZone(), 'MMMM yyyy');

    sheet.appendRow([
      srNo,                      // A: Sr No
      entryDate,                 // B: Date
      entryMonth,                // C: Month
      (data.jlid || '').trim(),  // D: JLID
      learnerName,               // E: Learner Name
      parentName,                // F: Parent Name
      phone,                     // G: Parent Phone
      data.courseName || '',     // H: Course Name
      kit,                       // I: Kit
      data.courseStartDate || '',// J: Course Start Date
      data.orderLink || data.amazonLink || '', // K: Order Link
      'Pending',                 // L: Status
      '', '', '', '', '', '', '', '', // M-T: timestamps / response / escalation / interval
      data.entryBy || ''         // U: Entry By
    ]);

    // Fire initial message immediately — don't wait for 9am trigger
    try {
      var newRow    = sheet.getLastRow();
      var rowData   = sheet.getRange(newRow, 1, 1, 21).getValues()[0]; // 21 cols = A–U
      var today     = new Date(); today.setHours(0,0,0,0);
      _processPWBRow(sheet, newRow, rowData, today);
      Logger.log('[addPWBEntry] Immediate processing triggered for row ' + newRow);
    } catch(triggerErr) {
      Logger.log('[addPWBEntry] Immediate trigger failed: ' + triggerErr.message);
      // Row is saved — 9am trigger will catch it as fallback
    }

    return { success: true };
  } catch(e) {
    Logger.log('[addPWBEntry] ERROR: ' + e.message);
    return { success: false, message: e.message };
  }
}

// ── Next FUP label helper ──────────────────────────────────────────────────
function _pwbNextFupLabel(r) {
  // r = raw row array (0-indexed, 21 cols A-U)
  // PWB_COL is 1-based so subtract 1
  var interval      = Number(r[19]) || 0; // T = col 20 → index 19
  var initialSentAt = r[12]; // M = col 13 → index 12
  var fup1SentAt    = r[13]; // N
  var fup2SentAt    = r[14]; // O
  var finalSentAt   = r[15]; // P
  var status        = String(r[11] || ''); // L = col 12 → index 11

  var TERMINAL = ['Order Placed', 'Kit Received', "Parent Didn't Buy - Roadmap Changed",
                  '⚠️ CLS Notified - Awaiting Response'];
  if (TERMINAL.some(function(t){ return status.indexOf(t) > -1; })) return '—';
  if (!initialSentAt) return 'Sends tonight';

  var today = new Date(); today.setHours(0,0,0,0);

  function label(sentAt, step) {
    if (!interval) return 'Unknown interval';
    var d = new Date(sentAt); d.setHours(0,0,0,0);
    var due = new Date(d); due.setDate(due.getDate() + interval);
    var diff = Math.round((due - today) / 86400000);
    var stepLabel = step + ' in ';
    if (diff < 0)  return '🔴 ' + step + ' overdue by ' + Math.abs(diff) + 'd';
    if (diff === 0) return '🟡 ' + step + ' today';
    if (diff === 1) return '🟡 ' + step + ' tomorrow';
    return '🟢 ' + step + ' in ' + diff + 'd';
  }

  if (!fup1SentAt)  return label(initialSentAt, 'FUP 1');
  if (!fup2SentAt)  return label(fup1SentAt,    'FUP 2');
  if (!finalSentAt) return label(fup2SentAt,    'Final FUP');
  return '⏳ Awaiting reply';
}

// ── getPWBEntries — returns all rows for UI table ──────────────────────────
function getPWBEntries() {
  try {
    var sheetId = PropertiesService.getScriptProperties().getProperty('SHEET_ID_KIT_TRACKING')
                  || '17Jsa2Kl2AkI5SgtlITYGqb-Q-PxfzkNFzzG5HwBJp_Q';
    var sheet = SpreadsheetApp.openById(sheetId).getSheetByName('Parent_will_buy');
    if (!sheet) return [];
    var lastRow = sheet.getLastRow();
    if (lastRow < 2) return [];
    var rows = sheet.getRange(2, 1, lastRow - 1, 25).getValues(); // A–Y
    var tz = Session.getScriptTimeZone();
    function fmtDate(v) { return v instanceof Date ? Utilities.formatDate(v, tz, 'dd/MM/yyyy') : String(v || ''); }
    function fmtTs(v)   { return v instanceof Date ? Utilities.formatDate(v, tz, 'dd/MM/yyyy HH:mm') : String(v || ''); }
    function fmtMonth(v) {
      if (v instanceof Date) return Utilities.formatDate(v, tz, 'MMMM yyyy');
      var s = String(v || '').trim();
      // If it looks like a date string (contains timezone/GMT info), parse and reformat
      if (s && (s.indexOf('GMT') > -1 || s.indexOf(':') > -1)) {
        try { return Utilities.formatDate(new Date(s), tz, 'MMMM yyyy'); } catch(e) {}
      }
      return s;
    }

    return rows.map(function(r) {
      return {
        srNo:           r[0],
        entryDate:      fmtDate(r[1]),
        entryMonth:     fmtMonth(r[2]),
        jlid:           String(r[3]  || ''),
        learnerName:    String(r[4]  || ''),
        parentName:     String(r[5]  || ''),
        parentPhone:    String(r[6]  || ''),
        courseName:     String(r[7]  || ''),
        kit:            String(r[8]  || ''),
        courseStartDate:fmtDate(r[9]),
        amazonLink:     String(r[10] || ''),
        status:         String(r[11] || 'Pending'),
        initialSentAt:  fmtTs(r[12]),
        fup1SentAt:     fmtTs(r[13]),
        fup2SentAt:     fmtTs(r[14]),
        finalFupSentAt: fmtTs(r[15]),
        parentResponse: String(r[16] || ''),
        escalated:      String(r[17] || ''),
        escalatedAt:    fmtTs(r[18]),
        interval:       Number(r[19]) || 0,
        entryBy:        String(r[20] || ''),
        emailLog:       String(r[21] || ''),
        promisedDate:   String(r[22] || ''),
        aiIntent:       String(r[23] || ''),
        responseAt:     fmtTs(r[24]),
        nextFup:        _pwbNextFupLabel(r)
      };
    }).filter(function(r) { return r.jlid; });
  } catch(e) {
    Logger.log('[getPWBEntries] ERROR: ' + e.message);
    return [];
  }
}

// ── Manual "Follow-up" — ops-triggered reminder for a kit still waiting on
// an address, independent of the automated daily nudge cadence (that one
// only fires on its own schedule; this lets ops chase a specific parent
// right now). Sends BOTH channels every time:
//   - WhatsApp: reuses the already-approved kit_address_request_link_v2
//     template (sendKitAddressLinkWhatsApp, same one used everywhere else).
//     Deliberately NOT a new WATI template — creating one requires manual
//     approval in the WATI dashboard, which code can't do (flagging this
//     explicitly rather than assuming a name and guessing wrong, same
//     mistake this project has hit before with kit_order_placed_notice_v2).
//   - Email: our own branded HTML (no approval needed), alternating tone —
//     every other manual follow-up escalates from "Action needed" to a
//     visibly more urgent red "Still waiting" variant, driven by
//     MANUAL_REMINDER_COUNT so it's stateful across clicks, not random.
function sendKitAddressManualReminder(rowIndex) {
  if (!rowIndex) return { success: false, message: 'No rowIndex' };
  try {
    var sheet = _getKitSheet();
    var row = sheet.getRange(rowIndex, 1, 1, KIT_LAST_COL).getValues()[0];
    var addrStatus = String(row[KIT_COL.ADDR_STATUS - 1] || '').trim();
    if (addrStatus === 'Received') return { success: false, message: 'Address already received — no reminder needed.' };

    var jlid = String(row[KIT_COL.JLID - 1] || '').trim();
    var learnerName = String(row[KIT_COL.LEARNER_NAME - 1] || '').trim();
    var kitName = String(row[KIT_COL.KIT - 1] || '').trim();
    if (!jlid) return { success: false, message: 'No JLID on this row — cannot look up the parent.' };

    var hs = fetchHubspotByJlid(jlid, true);
    if (!hs || !hs.success || !hs.data) return { success: false, message: 'HubSpot lookup failed for ' + jlid + '.' };
    var d = hs.data;
    var phone = _normalisePhone(d.parentContact || '');

    var priorCount = parseInt(row[KIT_COL.MANUAL_REMINDER_COUNT - 1], 10) || 0;
    var newCount = priorCount + 1;
    var urgency = (newCount % 2 === 0) ? 'urgent' : 'normal'; // alternate every send

    var waStatus = 'not_attempted';
    if (phone) {
      try {
        sendKitAddressLinkWhatsApp(phone, d.parentName, kitName, jlid, learnerName);
        waStatus = 'sent';
      } catch(we) { waStatus = 'failed: ' + we.message; Logger.log('[KitTracking] manual reminder WA failed: ' + we.message); }
    } else {
      waStatus = 'no_phone';
    }

    var emailStatus = 'not_attempted';
    var emails = [];
    try {
      if (d.dealId) { var emailRes = getEmailsForDeal(d.dealId); if (emailRes && emailRes.all) emails = emailRes.all; }
    } catch(ee) {}
    if (!emails.length && d.parentEmail) emails = [d.parentEmail];
    if (emails.length) {
      var er = sendKitAddressReminderEmail({ jlid: jlid, learnerName: learnerName, kitName: kitName, parentName: d.parentName, parentEmail: emails }, urgency);
      emailStatus = (er && er.success) ? 'sent' : ('failed: ' + (er && er.message));
    } else {
      emailStatus = 'no_email';
    }

    sheet.getRange(rowIndex, KIT_COL.MANUAL_REMINDER_COUNT).setValue(newCount);
    sheet.getRange(rowIndex, KIT_COL.MANUAL_REMINDER_LAST_AT).setValue(new Date());

    Logger.log('[KitTracking] sendKitAddressManualReminder row=' + rowIndex + ' jlid=' + jlid + ' urgency=' + urgency + ' wa=' + waStatus + ' email=' + emailStatus);
    return { success: true, urgency: urgency, waStatus: waStatus, emailStatus: emailStatus, count: newCount };
  } catch(e) {
    Logger.log('[KitTracking] sendKitAddressManualReminder ERROR: ' + e.message);
    return { success: false, message: e.message };
  }
}

// ── Manually mark an address as received — for when ops has the address
// (phone call, email, WhatsApp reply outside the automated flow) instead of
// waiting on the parent form. `parts` is the structured breakdown the UI
// already parsed/let ops correct from the one-line paste; `rawLine` is kept
// as the flattened DELIVERY_ADDRESS string (what every other view already
// expects), while the structured parts are logged to Learner Address
// Submissions too, so the public page prefill / Order Details structured
// fields work exactly like a real parent submission would.
function markKitAddressReceivedManual(rowIndex, rawLine, parts) {
  if (!rowIndex) return { success: false, message: 'No rowIndex' };
  rawLine = String(rawLine || '').trim();
  if (!rawLine) return { success: false, message: 'Address is empty.' };
  parts = parts || {};
  try {
    var sheet = _getKitSheet();
    var row = sheet.getRange(rowIndex, 1, 1, KIT_LAST_COL).getValues()[0];
    var jlid = String(row[KIT_COL.JLID - 1] || '').trim();
    var learnerName = String(row[KIT_COL.LEARNER_NAME - 1] || '').trim();

    sheet.getRange(rowIndex, KIT_COL.DELIVERY_ADDRESS).setValue(rawLine);
    sheet.getRange(rowIndex, KIT_COL.ADDR_STATUS).setValue('Received');
    try { sheet.getRange(rowIndex, KIT_COL.NUDGE_STAGE_AT).setValue(new Date()); } catch(ne) {}
    if (parts.country)     { try { sheet.getRange(rowIndex, KIT_COL.COUNTRY).setValue(parts.country); } catch(ce) {} }
    if (parts.address)     { try { sheet.getRange(rowIndex, KIT_COL.ADDR_LINE).setValue(parts.address); } catch(ae) {} }
    if (parts.city)        { try { sheet.getRange(rowIndex, KIT_COL.ADDR_CITY).setValue(parts.city); } catch(ae) {} }
    if (parts.state)       { try { sheet.getRange(rowIndex, KIT_COL.ADDR_STATE).setValue(parts.state); } catch(ae) {} }
    if (parts.postalCode)  { try { sheet.getRange(rowIndex, KIT_COL.ADDR_POSTAL).setValue(parts.postalCode); } catch(ae) {} }
    // Cache parent contact so Order Details never calls HubSpot
    if (jlid) {
      try {
        var _hsManual = fetchHubspotByJlid(jlid, true);
        if (_hsManual && _hsManual.success && _hsManual.data) {
          if (_hsManual.data.parentName)    sheet.getRange(rowIndex, KIT_COL.PARENT_NAME).setValue(_hsManual.data.parentName);
          if (_hsManual.data.parentContact) sheet.getRange(rowIndex, KIT_COL.PARENT_PHONE).setValue(_hsManual.data.parentContact);
          if (_hsManual.data.parentEmail)   sheet.getRange(rowIndex, KIT_COL.PARENT_EMAIL).setValue(_hsManual.data.parentEmail);
        }
      } catch(_hse) { Logger.log('[KitTracking] parent contact cache failed: ' + _hse.message); }
    }

    // Log to Learner Address Submissions so structured Address/City/State/
    // Postcode are available everywhere else that reads them (Order
    // Details, the public page's own prefill on reopen).
    try {
      var logSheet = _lafGetLogSheet();
      var _manParentName  = String(sheet.getRange(rowIndex, KIT_COL.PARENT_NAME).getValue()  || '').trim();
      var _manParentPhone = String(sheet.getRange(rowIndex, KIT_COL.PARENT_PHONE).getValue() || '').trim();
      logSheet.appendRow([
        new Date(), jlid,
        _manParentName, _manParentPhone,
        learnerName, '',
        parts.address || rawLine, parts.city || '', parts.state || '', parts.postalCode || '', parts.country || '',
        '', 'manual_entry_by_ops', 'not_attempted'
      ]);
    } catch(le) { Logger.log('[KitTracking] markKitAddressReceivedManual log failed: ' + le.message); }

    Logger.log('[KitTracking] markKitAddressReceivedManual row=' + rowIndex + ' jlid=' + jlid);
    return { success: true };
  } catch(e) {
    Logger.log('[KitTracking] markKitAddressReceivedManual ERROR: ' + e.message);
    return { success: false, message: e.message };
  }
}

// ── Reject / close an address — ops refuses what the parent sent (not a real address,
// country we can't ship to, learner paused, duplicate row). Clears the bad address everywhere
// it is read from, keeps an audit note on the HubSpot deal, and optionally asks the parent
// to share it again (restarts the nudge cadence + sends the link by WhatsApp and email).
// reasonCode: invalid | country | notrequired | duplicate | other
function ktRejectAddress(rowIndex, reasonCode, note, reAsk, rejectedBy) {
  if (!rowIndex) return { success: false, message: 'No rowIndex' };
  try {
    var REASONS = {
      invalid:     'Not a valid address',
      country:     'Can\'t ship to this country',
      notrequired: 'Kit not required (learner paused / cancelled)',
      duplicate:   'Order placed separately',
      other:       'Other'
    };
    var label = REASONS[reasonCode] || 'Other';
    note = String(note || '').trim().substring(0, 300);

    var sheet = _getKitSheet();
    var row = sheet.getRange(rowIndex, 1, 1, KIT_LAST_COL).getValues()[0];
    if (String(row[KIT_COL.ORDER_PLACED - 1] || '').trim().toUpperCase() === 'TRUE') {
      return { success: false, message: 'An order is already placed on this row — there is no address to reject.' };
    }

    var jlid        = String(row[KIT_COL.JLID - 1] || '').trim().toUpperCase();
    var learnerName = String(row[KIT_COL.LEARNER_NAME - 1] || '').trim();
    var kitName     = String(row[KIT_COL.KIT - 1] || '').trim();
    var oldAddress  = String(row[KIT_COL.DELIVERY_ADDRESS - 1] || '').trim();
    var now         = new Date();
    // "Not required" and "duplicate" never go back to the parent
    var doReAsk = !!reAsk && reasonCode !== 'notrequired' && reasonCode !== 'duplicate';

    // 1. Audit trail on the deal — the rejected text is kept here, not on the row
    var noteStatus = 'skipped';
    try {
      var hs = jlid ? fetchHubspotByJlid(jlid, true) : null;
      if (hs && hs.success && hs.data && hs.data.dealId) {
        _addNoteToDeal(hs.data.dealId,
          '[Kit Address Rejected] ' + kitName + ' — ' + label + (note ? ' (' + note + ')' : '') + '\n' +
          'Rejected address: ' + (oldAddress || '—') + '\n' +
          'Parent asked to share it again: ' + (doReAsk ? 'Yes' : 'No') +
          (rejectedBy ? '\nBy: ' + rejectedBy : ''));
        noteStatus = 'added';
      } else { noteStatus = 'no_deal'; }
    } catch(ne) { noteStatus = 'failed: ' + ne.message; Logger.log('[KitTracking] ktRejectAddress note failed: ' + ne.message); }

    // 2. Clear the bad address everywhere it is read from
    [KIT_COL.DELIVERY_ADDRESS, KIT_COL.ADDR_LINE, KIT_COL.ADDR_CITY, KIT_COL.ADDR_STATE, KIT_COL.ADDR_POSTAL, KIT_COL.ADDR_SUBMITTED_AT]
      .forEach(function(c) { try { sheet.getRange(rowIndex, c).clearContent(); } catch(ce) {} });
    // The public page pre-fills from the newest submission — add an empty one so the rejected text doesn't come back
    try {
      var prev = jlid ? _getStructuredAddressForJlid(jlid) : null;
      _lafGetLogSheet().appendRow([
        now, jlid, (prev && prev.parentName) || '', (prev && prev.parentContact) || '',
        learnerName, (prev && prev.email) || '', '', '', '', '', '', '', 'address_rejected_by_ops', label
      ]);
    } catch(le) { Logger.log('[KitTracking] ktRejectAddress tombstone failed: ' + le.message); }
    try {
      var sc = CacheService.getScriptCache();
      sc.remove('kitOD_' + rowIndex);
      if (jlid) sc.remove('addrFormCtx_' + jlid);
    } catch(ke) {}

    // 3. New status (+ optional re-ask)
    var reminder = null;
    if (reasonCode === 'notrequired') {
      // Same mechanism as the existing "Not Required" button
      markKitAsRefunded(rowIndex);
    } else if (doReAsk) {
      sheet.getRange(rowIndex, KIT_COL.ADDR_STATUS).setValue('Requested');
      sheet.getRange(rowIndex, KIT_COL.ADDR_REQUESTED_AT).setValue(now);   // restart the nudge cadence
      sheet.getRange(rowIndex, KIT_COL.NUDGE_STAGE).setValue('');
      sheet.getRange(rowIndex, KIT_COL.NUDGE_STAGE_AT).setValue(now);
      reminder = sendKitAddressManualReminder(rowIndex);
      if (reminder && reminder.success) {
        sheet.getRange(rowIndex, KIT_COL.NUDGE_STAGE).setValue(reminder.emailStatus === 'sent' ? 'email_sent' : 'whatsapp_sent');
      }
    } else {
      sheet.getRange(rowIndex, KIT_COL.ADDR_STATUS).setValue((reasonCode === 'duplicate' ? 'Closed: ' : 'Rejected: ') + label);
      sheet.getRange(rowIndex, KIT_COL.NUDGE_STAGE).setValue('');
      sheet.getRange(rowIndex, KIT_COL.NUDGE_STAGE_AT).setValue(now);
    }

    Logger.log('[KitTracking] ktRejectAddress row=' + rowIndex + ' jlid=' + jlid + ' reason=' + reasonCode + ' reAsk=' + doReAsk + ' note=' + noteStatus);
    return { success: true, reAsk: doReAsk, label: label, noteStatus: noteStatus, reminder: reminder };
  } catch(e) {
    Logger.log('[KitTracking] ktRejectAddress ERROR: ' + e.message);
    return { success: false, message: e.message };
  }
}

// ── Mark kit as refunded (logistics loss) — zeros price, sets refunded flag, subtracts from HubSpot ──
function markKitAsRefunded(rowIndex, reason, who, reopen) {
  if (!rowIndex) return { success: false, message: 'No rowIndex' };
  try {
    var sheet = _getKitSheet();
    var row   = sheet.getRange(rowIndex, 1, 1, KIT_COL.REFUNDED).getValues()[0];

    var price = parseFloat(row[4]) || 0;    // col E (index 4) = price
    var jlid  = String(row[KIT_COL.JLID - 1] || '').trim(); // col P (index 15)

    // Mark refunded + zero sheet price
    sheet.getRange(rowIndex, KIT_COL.REFUNDED).setValue('TRUE');
    sheet.getRange(rowIndex, 5).setValue(0);
    Logger.log('[KitTracking] markKitAsRefunded row=' + rowIndex + ' price=' + price + ' jlid=' + jlid);

    // Subtract from HubSpot learning_kit_cost
    if (price > 0 && jlid) {
      try {
        var token = PropertiesService.getScriptProperties().getProperty('HUBSPOT_API_KEY') || '';
        if (token) {
          var hs = fetchHubspotByJlid(jlid);
          if (hs && hs.success && hs.data && hs.data.dealId) {
            var current = _getHubSpotDealKitCost(hs.data.dealId, token);
            var updated = Math.max(0, current - price);
            _patchHubSpotKitCost(hs.data.dealId, token, updated);
            Logger.log('[KitTracking] markKitAsRefunded HS: ' + current + ' - ' + price + ' = ' + updated);
          }
        }
      } catch(hsErr) { Logger.log('[KitTracking] markKitAsRefunded HS error: ' + hsErr.message); }
    }

    // Capture the cancelled order's details before anything is cleared (for the deal note)
    var oldOrderNo = '', oldOrderUrl = '', oldStore = '';
    try {
      var ex = sheet.getRange(rowIndex, KIT_COL.ORDER_STORE, 1, 3).getValues()[0];
      oldStore = String(ex[0] || '').trim(); oldOrderNo = String(ex[1] || '').trim(); oldOrderUrl = String(ex[2] || '').trim();
    } catch (xe) {}

    // trace the reason on the deal
    if (reason && jlid) {
      try {
        var hsr = fetchHubspotByJlid(jlid);
        if (hsr && hsr.success && hsr.data && hsr.data.dealId) {
          _addNoteToDeal(hsr.data.dealId, '[Kit Refund] ' + String(row[KIT_COL.KIT - 1] || 'Kit') + ' marked refunded. Reason: ' + reason + (oldOrderNo ? '. Cancelled order: ' + (oldStore ? oldStore + ' ' : '') + oldOrderNo : '') + (price > 0 ? '. Cost refunded: ' + price : '') + (reopen ? '. Returned to address-received for a new order' : '') + (who ? '. By ' + who : '') + '.');
        }
      } catch (ne) { Logger.log('[KitTracking] markKitAsRefunded note failed: ' + ne.message); }
    }

    // Full circle: cancelled order -> back to "address received, pending order" so the replacement can be placed.
    var reopened = false, addressMissing = false;
    if (reopen) {
      var C = KIT_COL;
      var blank = [C.DATE_OF_ORDER, C.ETA, C.DELIVERY_DATE, C.TIME_TAKEN, C.ORDER_PLACED, C.ORDER_PLACED_AT, C.ORDER_STORE,
        C.ORDER_TRACKING_NO, C.ORDER_TRACKING_URL, C.FOLLOWUP_SENT, C.FOLLOWUP_SENT_AT, C.FOLLOWUP2_SENT, C.FOLLOWUP2_SENT_AT,
        C.PARENT_RESPONSE, C.ESCALATED, C.ESCALATED_AT, C.REFUNDED, C.MANUAL_REMINDER_COUNT, C.MANUAL_REMINDER_LAST_AT];
      blank.forEach(function(col) { sheet.getRange(rowIndex, col).clearContent(); });
      var addrNow = String(sheet.getRange(rowIndex, KIT_COL.DELIVERY_ADDRESS).getValue() || '').trim();
      if (addrNow) { sheet.getRange(rowIndex, KIT_COL.ADDR_STATUS).setValue('Received'); }
      else { addressMissing = true; }
      reopened = true;
      Logger.log('[KitTracking] markKitAsRefunded: row ' + rowIndex + ' reopened for reorder (address ' + (addrNow ? 'kept' : 'MISSING') + ')');
    }

    var teacherRes = null;
    if (reason) {
      try { teacherRes = kitTeacherNotify(rowIndex, reopen ? 'reorder' : 'cancelled', { reason: String(reason).replace(/\s*\(do not contact parent\)\s*/i, '').replace(/\s*-\s*(reordering( new kit)?|not reordering)\s*$/i, '') }); }
      catch (kte4) { Logger.log('[KitTracking] teacher notify failed: ' + kte4.message); }
    }
    return { success: true, price: price, reopened: reopened, addressMissing: addressMissing, teacher: teacherRes };
  } catch(e) {
    Logger.log('[KitTracking] markKitAsRefunded ERROR: ' + e.message);
    return { success: false, message: e.message };
  }
}

// ── Mark a kit's order as placed (manual purchase happens outside the app) ──
// Requires the address to already be Received. Writes the existing
// DATE_OF_ORDER/ETA columns (so sendKitFollowUps() picks the row up
// unmodified) plus the new ORDER_PLACED audit trail, then sends the parent
// a "your kit is on the way" WhatsApp notice.
// payload: { orderDate, eta, store, trackingNo, trackingUrl }
function markKitOrderPlaced(rowIndex, payload) {
  if (!rowIndex) return { success: false, message: 'No rowIndex' };
  payload = payload || {};
  try {
    var sheet = _getKitSheet();
    var row = sheet.getRange(rowIndex, 1, 1, KIT_LAST_COL).getValues()[0];

    var addrStatus = String(row[KIT_COL.ADDR_STATUS - 1] || '').trim();
    if (addrStatus !== 'Received') {
      return { success: false, message: 'Address must be Received before placing the order.' };
    }

    var jlid = String(row[KIT_COL.JLID - 1] || '').trim();
    var learnerName = String(row[KIT_COL.LEARNER_NAME - 1] || '').trim();
    var kitName = String(row[KIT_COL.KIT - 1] || '').trim();
    var deliveryAddress = String(row[KIT_COL.DELIVERY_ADDRESS - 1] || '').trim();

    if (payload.orderDate) sheet.getRange(rowIndex, KIT_COL.DATE_OF_ORDER).setValue(payload.orderDate);
    if (payload.eta) sheet.getRange(rowIndex, KIT_COL.ETA).setValue(payload.eta);
    sheet.getRange(rowIndex, KIT_COL.ORDER_PLACED).setValue('TRUE');
    sheet.getRange(rowIndex, KIT_COL.ORDER_PLACED_AT).setValue(new Date());
    if (payload.store) sheet.getRange(rowIndex, KIT_COL.ORDER_STORE).setValue(payload.store);
    if (payload.trackingNo) sheet.getRange(rowIndex, KIT_COL.ORDER_TRACKING_NO).setValue(payload.trackingNo);
    if (payload.trackingUrl) sheet.getRange(rowIndex, KIT_COL.ORDER_TRACKING_URL).setValue(payload.trackingUrl);

    // Rows created via the address-first pipeline (_createBareKitRow) only
    // ever get Learner/Kit/JLID — Price/Site/Reason/Subscription/Roadmap/
    // Sent By were never captured anywhere downstream, unlike the older
    // "Add Kit Entry" flow which asks for all of them upfront. Filling them
    // in here too so the main "JetLearn Sends" table isn't permanently
    // blank for these columns on address-first orders.
    if (payload.price) sheet.getRange(rowIndex, KIT_COL.PRICE).setValue(payload.price);
    if (payload.store) sheet.getRange(rowIndex, KIT_COL.SITE).setValue(payload.store);
    if (payload.reason) sheet.getRange(rowIndex, KIT_COL.REASON).setValue(payload.reason);
    if (payload.subscription) sheet.getRange(rowIndex, KIT_COL.SUBSCRIPTION).setValue(payload.subscription);
    if (payload.roadmap) sheet.getRange(rowIndex, KIT_COL.ROADMAP).setValue(payload.roadmap);
    if (payload.sentBy) sheet.getRange(rowIndex, KIT_COL.SENT_BY).setValue(payload.sentBy);

    var hs = jlid ? fetchHubspotByJlid(jlid) : null;
    var hsData = (hs && hs.success) ? hs.data : null;

    // Country — auto-filled from HubSpot rather than asked again (ops
    // already told us the address; the country's right there in the deal).
    if (hsData && hsData.country) {
      try { sheet.getRange(rowIndex, KIT_COL.COUNTRY).setValue(hsData.country); } catch(cne) {}
    }

    // Accumulate learning_kit_cost on the deal, same as the older Add Kit
    // Entry flow does — otherwise address-first orders never show up in
    // the kit-cost total HubSpot side.
    if (payload.price && hsData && hsData.dealId) {
      try {
        var token = PropertiesService.getScriptProperties().getProperty('HUBSPOT_API_KEY');
        var existingCost = _getHubSpotDealKitCost(hsData.dealId, token);
        _patchHubSpotKitCost(hsData.dealId, token, existingCost + parseFloat(payload.price));
      } catch(pe) {
        Logger.log('[KitTracking] markKitOrderPlaced learning_kit_cost patch failed: ' + pe.message);
      }
    }

    // HubSpot deal note — always attempted, independent of the WATI send,
    // so there's a durable record even if the parent notification fails.
    var hsNoteStatus = 'not_attempted';
    try {
      if (hsData && hsData.dealId) {
        var _orderedOn = payload.orderDate || Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
        var _noteLines = ['Kit Order Entry', ''];
        _noteLines.push('Ordered: ' + _orderedOn);
        _noteLines.push('Kit: ' + kitName + (payload.price ? ' — €' + payload.price : ''));
        if (payload.eta) _noteLines.push('ETA: ' + payload.eta);
        if (payload.reason) _noteLines.push('Reason: ' + payload.reason);
        if (payload.sentBy) _noteLines.push('Sent by: ' + payload.sentBy);
        if (payload.trackingNo) _noteLines.push('Order No: ' + payload.trackingNo);
        if (payload.trackingUrl) _noteLines.push(payload.trackingUrl);
        _addNoteToDeal(hsData.dealId, _noteLines.join('\n'));
        hsNoteStatus = 'added';
      } else {
        hsNoteStatus = 'no_deal_id';
      }
    } catch(ne) {
      hsNoteStatus = 'failed: ' + ne.message;
      Logger.log('[KitTracking] markKitOrderPlaced HS note failed: ' + ne.message);
    }

    // Kit-status property patch — set to "Sent" (same as addKitEntry direct flow).
    var hsStatusStatus = 'not_attempted';
    try {
      if (jlid) {
        _updateHubspotKitStatus(jlid, kitName, 'Sent');
        hsStatusStatus = 'attempted';
      }
    } catch(se) {
      hsStatusStatus = 'failed: ' + se.message;
      Logger.log('[KitTracking] markKitOrderPlaced kit-status patch failed: ' + se.message);
    }

    // Subscription PATCH — same mapping as addKitEntry
    if (payload.subscription && hsData && hsData.dealId) {
      try {
        var _SUB_HS_MAP = {
          'yearly': 'Annual', 'annual': 'Annual', '1 year': 'Annual',
          '2 yearly': '2 Years', '2 years': '2 Years',
          '3 yearly': '3 years', '3 years': '3 years',
          '4 yearly': '4 years', '4 years': '4 years',
          'half yearly': 'Half-Yearly', 'half-yearly': 'Half-Yearly',
          'quarterly': 'Quarterly', 'monthly': 'Monthly',
          'credit transfer': 'Credit Transfer'
        };
        var _token2 = PropertiesService.getScriptProperties().getProperty('HUBSPOT_API_KEY');
        var subKey = String(payload.subscription).toLowerCase().replace(/[-_]/g, ' ').replace(/\s+/g, ' ').trim();
        var hsSub  = _SUB_HS_MAP[subKey] || (String(payload.subscription).indexOf('GCSE') === 0 ? payload.subscription : null);
        if (hsSub) {
          var subResp = monitoredFetch('https://api.hubapi.com/crm/v3/objects/deals/' + hsData.dealId, {
            method: 'PATCH',
            headers: { 'Authorization': 'Bearer ' + _token2, 'Content-Type': 'application/json' },
            payload: JSON.stringify({ properties: { subscription: hsSub } }),
            muteHttpExceptions: true
          });
          Logger.log('[KitTracking] markKitOrderPlaced subscription PATCH "' + hsSub + '" HTTP ' + subResp.getResponseCode());
        }
      } catch(subErr) {
        Logger.log('[KitTracking] markKitOrderPlaced subscription PATCH failed: ' + subErr.message);
      }
    }

    // Tell the teacher a kit has been ordered, with the expected date (CLS + TP copied; one thread per kit)
    var teacherRes = null;
    try { teacherRes = kitTeacherNotify(rowIndex, 'ordered'); } catch (kte3) { Logger.log('[KitTracking] teacher notify failed: ' + kte3.message); }

    // Notify the parent their kit is on the way. Two separate templates,
    // each doing its own job (previously the tracking link was crammed
    // into the `address` variable of the order notice as a workaround —
    // kit_tracking_link_v1 already exists and has a dedicated track_link
    // variable, same template the "Send Tracking Link" button uses via
    // sendKitTrackingLinkWhatsApp). Both attempted independently so one
    // failing doesn't block the other; failures surfaced, not swallowed.
    var waStatus = 'not_attempted';
    var waTrackStatus = 'not_attempted';
    try {
      if (hsData) {
        // EVERY number the address request went to (the sheet's "Phone Sent To"), plus the deal's primary and all its contacts.
        // Before this, the order notice and tracking link only went to the primary number, so a parent who had answered the
        // address request from a second number never heard that the kit was ordered.
        var phones = [], seenPh = {};
        var addPh = function(x) { x = _normalisePhone(String(x || '').replace(/\s*\(.*\)$/, '')); if (x && !seenPh[x]) { seenPh[x] = true; phones.push(x); } };
        String(row[KIT_COL.PHONE_SENT_TO - 1] || '').split(/[,;\s]+/).forEach(addPh);
        addPh(hsData.parentContact);
        if (hsData.dealId) {
          try { var pr = getPhoneNumbersForDeal(hsData.dealId); if (pr && pr.all) pr.all.forEach(addPh); } catch (pe) { Logger.log('[KitTracking] order notice: phones lookup failed: ' + pe.message); }
        }
        if (!phones.length) {
          waStatus = 'no_phone';
          waTrackStatus = 'no_phone';
        } else {
          var noticeOk = 0, trackOk = 0, noticeErr = [], trackErr = [];
          phones.forEach(function(ph) {
            // Named-placeholder template: param `name` must exactly match the template's variable names.
            try {
              sendWatiMessage(ph, 'kit_order_placed_notice_v2', [
                { name: 'ParentName',    value: hsData.parentName || '' },
                { name: 'kit_name',      value: kitName },
                { name: 'delivery_date', value: payload.eta || '' },
                { name: 'address',       value: deliveryAddress }
              ]);
              noticeOk++;
            } catch (ne) { noticeErr.push('..' + ph.slice(-4) + ': ' + ne.message); }
            try {
              var trackRes = sendKitTrackingLinkWhatsApp(ph, hsData.parentName, kitName, jlid, hsData.learnerName);
              if (trackRes && trackRes.success) trackOk++; else trackErr.push('..' + ph.slice(-4) + ': ' + ((trackRes && trackRes.message) || 'not sent'));
            } catch (te) { trackErr.push('..' + ph.slice(-4) + ': ' + te.message); }
          });
          waStatus = noticeOk === phones.length ? 'sent' : (noticeOk ? 'partial: sent to ' + noticeOk + ' of ' + phones.length + ' numbers (' + noticeErr.join('; ') + ')' : 'failed: ' + noticeErr.join('; '));
          waTrackStatus = trackOk === phones.length ? 'sent' : (trackOk ? 'partial: sent to ' + trackOk + ' of ' + phones.length + ' numbers (' + trackErr.join('; ') + ')' : 'failed: ' + trackErr.join('; '));
        }
      } else {
        waStatus = 'no_hubspot_data';
        waTrackStatus = 'no_hubspot_data';
      }
    } catch(we) {
      waStatus = 'failed: ' + we.message;
      Logger.log('[KitTracking] markKitOrderPlaced WATI notice failed: ' + we.message);
    }

    Logger.log('[KitTracking] Order placed for row=' + rowIndex + ' jlid=' + jlid +
      ' hsNote=' + hsNoteStatus + ' hsStatus=' + hsStatusStatus + ' wati=' + waStatus + ' waTrack=' + waTrackStatus);
    return { success: true, hsNoteStatus: hsNoteStatus, hsStatusStatus: hsStatusStatus, waStatus: waStatus, waTrackStatus: waTrackStatus, teacher: teacherRes };
  } catch(e) {
    Logger.log('[KitTracking] markKitOrderPlaced ERROR: ' + e.message);
    return { success: false, message: e.message };
  }
}

// ── "Parent Purchased (Reimburse)" — used when an address issue or local
// out-of-stock means the parent buys the kit themselves instead of JetLearn
// ordering it, and JetLearn reimburses once they share the invoice. The
// actual expense (payload.amount) lands in the SAME PRICE/SITE/SENT_BY
// columns the normal Sent-By-Us flow writes, so it shows up in existing
// expense views unchanged — the REIMBURSEMENT_* columns are purely extra
// tracking (invoice proof + pending/paid status) on top of that.
// No parent-facing WhatsApp is sent here — they already have the kit in
// hand (or are buying it themselves), there's nothing to notify them of.
function markKitReimbursement(rowIndex, payload) {
  if (!rowIndex) return { success: false, message: 'No rowIndex' };
  payload = payload || {};
  try {
    var sheet = _getKitSheet();
    var row = sheet.getRange(rowIndex, 1, 1, KIT_LAST_COL).getValues()[0];

    var addrStatus = String(row[KIT_COL.ADDR_STATUS - 1] || '').trim();
    if (addrStatus !== 'Received') {
      return { success: false, message: 'Address must be Received before recording a reimbursement.' };
    }

    var jlid = String(row[KIT_COL.JLID - 1] || '').trim();
    var kitName = String(row[KIT_COL.KIT - 1] || '').trim();

    if (payload.purchaseDate) sheet.getRange(rowIndex, KIT_COL.DATE_OF_ORDER).setValue(payload.purchaseDate);
    sheet.getRange(rowIndex, KIT_COL.ORDER_PLACED).setValue('TRUE');
    sheet.getRange(rowIndex, KIT_COL.ORDER_PLACED_AT).setValue(new Date());
    sheet.getRange(rowIndex, KIT_COL.ORDER_STORE).setValue('Parent Purchased');

    // Same columns the normal flow uses — this is what makes it show up in
    // existing expense views without any separate reporting needed.
    if (payload.amount) sheet.getRange(rowIndex, KIT_COL.PRICE).setValue(payload.amount);
    sheet.getRange(rowIndex, KIT_COL.SITE).setValue('Parent Purchased');
    if (payload.sentBy) sheet.getRange(rowIndex, KIT_COL.SENT_BY).setValue(payload.sentBy);

    var now = new Date();
    sheet.getRange(rowIndex, KIT_COL.REIMBURSEMENT).setValue('TRUE');
    if (payload.amount) sheet.getRange(rowIndex, KIT_COL.REIMBURSEMENT_AMOUNT).setValue(payload.amount);
    if (payload.invoiceLink) sheet.getRange(rowIndex, KIT_COL.REIMBURSEMENT_INVOICE_LINK).setValue(payload.invoiceLink);
    if (payload.reason) sheet.getRange(rowIndex, KIT_COL.REIMBURSEMENT_REASON).setValue(payload.reason);
    sheet.getRange(rowIndex, KIT_COL.REIMBURSEMENT_STATUS).setValue('Pending');
    sheet.getRange(rowIndex, KIT_COL.REIMBURSEMENT_REQUESTED_AT).setValue(now);

    var hs = jlid ? fetchHubspotByJlid(jlid) : null;
    var hsData = (hs && hs.success) ? hs.data : null;

    if (hsData && hsData.country) {
      try { sheet.getRange(rowIndex, KIT_COL.COUNTRY).setValue(hsData.country); } catch(cne) {}
    }

    var hsNoteStatus = 'not_attempted';
    try {
      if (hsData && hsData.dealId) {
        _addNoteToDeal(hsData.dealId,
          '[Kit Reimbursement] Parent purchased ' + kitName + ' themselves on ' + _formatDMY(new Date()) +
          (payload.reason ? ' — reason: ' + payload.reason : '') +
          (payload.amount ? '. Amount: €' + payload.amount : '') +
          (payload.invoiceLink ? '. Invoice: ' + payload.invoiceLink : '') +
          '. Reimbursement status: Pending.');
        hsNoteStatus = 'added';
      } else {
        hsNoteStatus = 'no_deal_id';
      }
    } catch(ne) {
      hsNoteStatus = 'failed: ' + ne.message;
      Logger.log('[KitTracking] markKitReimbursement HS note failed: ' + ne.message);
    }

    // Same accumulation the normal flow does — a reimbursed kit is still a
    // real cost to JetLearn.
    if (payload.amount && hsData && hsData.dealId) {
      try {
        var token = PropertiesService.getScriptProperties().getProperty('HUBSPOT_API_KEY');
        var existingCost = _getHubSpotDealKitCost(hsData.dealId, token);
        _patchHubSpotKitCost(hsData.dealId, token, existingCost + parseFloat(payload.amount));
      } catch(pe) {
        Logger.log('[KitTracking] markKitReimbursement learning_kit_cost patch failed: ' + pe.message);
      }
    }

    Logger.log('[KitTracking] Reimbursement recorded for row=' + rowIndex + ' jlid=' + jlid + ' hsNote=' + hsNoteStatus);
    return { success: true, hsNoteStatus: hsNoteStatus };
  } catch(e) {
    Logger.log('[KitTracking] markKitReimbursement ERROR: ' + e.message);
    return { success: false, message: e.message };
  }
}

// Closes out a pending reimbursement once ops has actually paid the parent
// back — flips REIMBURSEMENT_STATUS to 'Reimbursed' and stamps the date.
function markKitReimbursementPaid(rowIndex) {
  if (!rowIndex) return { success: false, message: 'No rowIndex' };
  try {
    var sheet = _getKitSheet();
    var jlid = String(sheet.getRange(rowIndex, KIT_COL.JLID).getValue() || '').trim();
    sheet.getRange(rowIndex, KIT_COL.REIMBURSEMENT_STATUS).setValue('Reimbursed');
    sheet.getRange(rowIndex, KIT_COL.REIMBURSEMENT_PAID_AT).setValue(new Date());

    try {
      var hs = jlid ? fetchHubspotByJlid(jlid) : null;
      if (hs && hs.success && hs.data && hs.data.dealId) {
        _addNoteToDeal(hs.data.dealId, '[Kit Reimbursement] Reimbursement paid on ' + _formatDMY(new Date()) + '.');
      }
    } catch(ne) {
      Logger.log('[KitTracking] markKitReimbursementPaid HS note failed: ' + ne.message);
    }

    Logger.log('[KitTracking] Reimbursement marked paid for row=' + rowIndex);
    return { success: true };
  } catch(e) {
    Logger.log('[KitTracking] markKitReimbursementPaid ERROR: ' + e.message);
    return { success: false, message: e.message };
  }
}

// ── Update PWB row status manually (Order Placed / Kit Received / Course Changed) ──
function updatePWBStatus(jlid, newStatus) {
  if (!jlid || !newStatus) return { success: false, message: 'Missing jlid or status' };
  try {
    var sheet   = _getPWBSheet();
    var lastRow = sheet.getLastRow();
    if (lastRow < 2) return { success: false, message: 'PWB sheet empty' };
    var data    = sheet.getRange(2, 1, lastRow - 1, PWB_COL.EMAIL_LOG).getValues();
    for (var i = 0; i < data.length; i++) {
      if (String(data[i][PWB_COL.JLID - 1] || '').trim() !== jlid.trim()) continue;
      var sheetRow = i + 2;
      sheet.getRange(sheetRow, PWB_COL.STATUS).setValue(newStatus);
      // Update HubSpot deal status to match
      try {
        var kitName = String(data[i][PWB_COL.KIT - 1] || '').trim();
        var hs = fetchHubspotByJlid(jlid);
        if (hs && hs.success && hs.data && hs.data.dealId && kitName) {
          var hsVal = (newStatus === 'Order Placed' || newStatus === 'Kit Received')
            ? PWB_HS_STATUSES.BOUGHT : PWB_HS_STATUSES.ROADMAP;
          _updateHubspotPWBStatus(hs.data.dealId, hsVal, kitName);
        }
      } catch(he) { Logger.log('[updatePWBStatus] HS: ' + he.message); }
      Logger.log('[updatePWBStatus] ' + jlid + ' → ' + newStatus);
      return { success: true };
    }
    return { success: false, message: 'JLID not found: ' + jlid };
  } catch(e) {
    Logger.log('[updatePWBStatus] ERROR: ' + e.message);
    return { success: false, message: e.message };
  }
}

// ─────────────────────────────────────────────────────────────────────────────
// KIT ORDER LOGGING  (called from KitOrderService after Amazon order placed)
// Appends a new row to the Kit Tracking sheet using the correct KIT_COL map.
// ─────────────────────────────────────────────────────────────────────────────

/**
 * @param {object} data  { jlid, kitName, orderDate, deliveryDate, price, orderNo, amazonLink }
 * @param {string} learnerName
 * @param {string} country  (from HubSpot contact)
 */
function logKitOrderToSheet(data, learnerName, country) {
  try {
    var sheet        = _getKitSheet();
    var sheetLastRow = sheet.getLastRow();

    // Find actual last data row — scan col A from bottom, skip empty/formatted rows
    var lastDataRow = 1;
    if (sheetLastRow >= 2) {
      var colA = sheet.getRange(2, 1, sheetLastRow - 1, 1).getValues();
      for (var i = colA.length - 1; i >= 0; i--) {
        if (String(colA[i][0]).trim() !== '') { lastDataRow = i + 2; break; }
      }
    }

    // Auto Sr No = highest existing Sr No + 1
    var lastSrNo = 0;
    if (sheetLastRow >= 2) {
      var srValues = sheet.getRange(2, KIT_COL.SR_NO, sheetLastRow - 1, 1).getValues();
      srValues.forEach(function(r) {
        var v = parseInt(r[0], 10);
        if (!isNaN(v) && v > lastSrNo) lastSrNo = v;
      });
    }
    var srNo = lastSrNo + 1;

    // Write per-column to skip col H (formula in sheet — never overwrite)
    var writeRow = lastDataRow + 1;
    var writeMap = [
      [1,  srNo],                           // A: Sr No
      [2,  learnerName || ''],              // B: Learner's name
      [3,  data.kitName    || ''],          // C: Kit
      [4,  country         || ''],          // D: Country
      [5,  data.price      || ''],          // E: Price (EUR)
      [6,  ''],                             // F: Site
      [7,  data.orderDate  || ''],          // G: Date of Order
      // col 8 (H) = SKIP — formula in sheet
      [9,  data.deliveryDate || ''],        // I: ETA
      [10, ''],                             // J: Delivery Date
      [12, ''],                             // L: Reason
      [13, ''],                             // M: Current Subscription
      [14, ''],                             // N: Roadmap
      [15, ''],                             // O: Name (Sent By)
      [16, data.jlid       || '']          // P: JLID
    ];
    writeMap.forEach(function(pair) {
      sheet.getRange(writeRow, pair[0]).setValue(pair[1]);
    });

    Logger.log('[logKitOrderToSheet] Logged kit order for ' + (data.jlid || learnerName) +
               ' row=' + writeRow);
    return true;
  } catch(e) {
    Logger.log('[logKitOrderToSheet] ERROR: ' + e.message);
    return false;
  }
}

