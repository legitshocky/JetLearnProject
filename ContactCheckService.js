// ============================================================
// CONTACT CHECK — is the WhatsApp chat link on the HubSpot deal really the chat of the number we are about to message?
// People come and leave, deals get re-pointed, numbers get edited: the deal's timelines_chat_link can end up on a different
// WATI chat than the numbers on the contacts. This reads (never writes) and reports what matches.
//   deal.timelines_chat_link  = <wati base>/teamInbox/<watiContactId>
//   WATI GET /api/v1/contact/<phone> -> { contact: { id, wAid, ... } }
// For each number on the deal's contacts we look up its WATI contact id and compare it with the id in the chat link.
// ============================================================

function _ccDigits(v) { return String(v == null ? '' : v).replace(/\D/g, ''); }

// Same phone? Compare the last 10 digits so "+91 98765 43210", "919876543210" and "09876543210" all match.
function _ccSamePhone(a, b) {
  var x = _ccDigits(a), y = _ccDigits(b);
  if (!x || !y) return false;
  var n = Math.min(10, x.length, y.length);
  return x.slice(-n) === y.slice(-n);
}

function _ccChatIdFromLink(link) {
  var m = String(link || '').match(/teamInbox\/([^\/?#\s]+)/i);
  return m ? m[1] : '';
}

function _ccWatiContactForPhone(phone) {
  try {
    var props = PropertiesService.getScriptProperties();
    var base = (props.getProperty('WATI_API_ENDPOINT') || '').trim().replace(/\/$/, '');
    var token = (props.getProperty('WATI_ACCESS_TOKEN') || '').trim();
    if (!base || !token) return { error: 'WATI is not configured' };
    if (!token.startsWith('Bearer ')) token = 'Bearer ' + token;
    var digits = _ccDigits(phone);
    var tries = [digits, '+' + digits];
    for (var i = 0; i < tries.length; i++) {
      var resp = monitoredFetch(base + '/api/v1/contact/' + encodeURIComponent(tries[i]), { method: 'get', headers: { Authorization: token }, muteHttpExceptions: true });
      if (resp.getResponseCode() !== 200) continue;
      var json = JSON.parse(resp.getContentText());
      var c = json.contact || json;
      if (c && c.id) return { id: String(c.id), wAid: c.wAid || '', name: [c.firstName, c.lastName].filter(Boolean).join(' ') || c.fullName || '' };
    }
    return { id: '' };
  } catch (e) {
    return { error: e.message };
  }
}

// Pure comparison (unit-testable): numbers = [{number,label,watiId,watiError}], dealPhone, chatLink
function _ccCompare(numbers, dealPhone, chatLink) {
  var chatId = _ccChatIdFromLink(chatLink);
  var out = { chatLink: chatLink || '', chatId: chatId, items: [], issues: [], level: 'ok' };
  var worse = function(l) { var o = { ok: 0, warn: 1, bad: 2 }; if (o[l] > o[out.level]) out.level = l; };

  if (!chatLink) { out.issues.push('The deal has no WhatsApp chat link.'); worse('warn'); }
  else if (!chatId) { out.issues.push('The chat link on the deal is not a WATI inbox link, so it cannot be checked: ' + chatLink); worse('warn'); }

  var matched = null;
  (numbers || []).forEach(function(n) {
    var it = { number: n.number, label: n.label || '', isDealPhone: _ccSamePhone(n.number, dealPhone), status: '', text: '' };
    if (n.watiError) { it.status = 'unknown'; it.text = 'Could not check WATI (' + n.watiError + ')'; }
    else if (!n.watiId) { it.status = 'nochat'; it.text = 'Not on WhatsApp/WATI yet (no chat exists)'; }
    else if (chatId && n.watiId === chatId) { it.status = 'match'; it.text = 'Chat link belongs to this number'; matched = it; }
    else if (chatId) { it.status = 'differs'; it.text = 'Has its own WATI chat, but it is NOT the chat on the deal'; }
    else { it.status = 'has-chat'; it.text = 'Has a WATI chat'; }
    out.items.push(it);
  });

  if (chatId) {
    if (!matched) {
      out.issues.push('The chat link on the deal does not belong to ANY number on this deal\'s contacts. It may be an old parent or a wrong contact.');
      worse('bad');
    } else if (dealPhone && !matched.isDealPhone) {
      out.issues.push('The chat link belongs to ' + matched.number + ' but the deal\'s phone is ' + dealPhone + '.');
      worse('warn');
    }
  }
  if (dealPhone && !(numbers || []).some(function(n) { return _ccSamePhone(n.number, dealPhone); })) {
    out.issues.push('The deal\'s phone ' + dealPhone + ' is not on any associated contact.');
    worse('warn');
  }
  return out;
}

function checkContactConsistency(jlid) {
  try {
    jlid = String(jlid || '').trim();
    if (!jlid) return { success: false, message: 'JLID needed.' };
    var token = PropertiesService.getScriptProperties().getProperty('HUBSPOT_API_KEY');
    var resp = monitoredFetch('https://api.hubapi.com/crm/v3/objects/deals/search', {
      method: 'post', headers: { Authorization: 'Bearer ' + token, 'Content-Type': 'application/json' },
      payload: JSON.stringify({ filterGroups: [{ filters: [{ propertyName: 'jetlearner_id', operator: 'EQ', value: jlid }] }],
        properties: ['timelines_chat_link', 'phone_number_deal_', 'parent_email', 'dealname'], limit: 1 }),
      muteHttpExceptions: true
    });
    if (resp.getResponseCode() !== 200) return { success: false, message: 'HubSpot error ' + resp.getResponseCode() };
    var deal = (JSON.parse(resp.getContentText()).results || [])[0];
    if (!deal) return { success: false, message: 'No deal found for ' + jlid };
    var p = deal.properties || {};

    var phones = getPhoneNumbersForDeal(deal.id) || { all: [] };
    var seen = {}, numbers = [];
    (phones.all || []).forEach(function(entry) {
      var m = String(entry).match(/^(.+?)\s*\((.+?)\)$/);
      var num = (m ? m[1] : String(entry)).trim(), label = m ? m[2] : 'Phone';
      var key = _ccDigits(num).slice(-10);
      if (!key || seen[key]) return;
      seen[key] = true;
      numbers.push({ number: num, label: label });
    });
    var dealPhone = String(p.phone_number_deal_ || '').trim();
    if (dealPhone && !seen[_ccDigits(dealPhone).slice(-10)]) numbers.push({ number: dealPhone, label: 'Deal phone' });

    numbers = numbers.slice(0, 8).map(function(n) {
      var w = _ccWatiContactForPhone(n.number);
      n.watiId = w.id || ''; n.watiError = w.error || '';
      return n;
    });
    var res = _ccCompare(numbers, dealPhone, String(p.timelines_chat_link || '').trim());
    res.success = true; res.dealId = deal.id; res.dealPhone = dealPhone;
    return res;
  } catch (e) {
    Logger.log('[checkContactConsistency] ' + e.message);
    return { success: false, message: e.message };
  }
}
