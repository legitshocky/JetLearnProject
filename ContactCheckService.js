// ============================================================
// CONTACT CHECK — is the WhatsApp chat link on the HubSpot deal really the chat of the number we are about to message?
// People come and leave, deals get re-pointed, numbers get edited: the deal's timelines_chat_link can end up on a different
// WATI chat than the numbers on the contacts. This reads (never writes) and reports what it can PROVE.
//   deal.timelines_chat_link  = <wati base>/teamInbox/<watiContactId>
//
// WATI does not always answer the same way (a contact created from an outgoing message can have no WhatsApp ID yet, so looking it
// up by number returns nothing even though the chat exists). So every number is tried several ways, and the result is only ever
// "does NOT match" when we positively know where the link points. When WATI cannot tell us, it says "could not confirm" and shows
// what each lookup returned, instead of guessing.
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

function _ccWatiConfig() {
  var props = PropertiesService.getScriptProperties();
  var base = (props.getProperty('WATI_API_ENDPOINT') || '').trim().replace(/\/$/, '');
  var token = (props.getProperty('WATI_ACCESS_TOKEN') || '').trim();
  if (!base || !token) return null;
  if (!token.startsWith('Bearer ')) token = 'Bearer ' + token;
  return { base: base, headers: { Authorization: token } };
}

function _ccGet(cfg, path) {
  try {
    var r = monitoredFetch(cfg.base + path, { method: 'get', headers: cfg.headers, muteHttpExceptions: true });
    var code = r.getResponseCode(), body = null;
    try { body = JSON.parse(r.getContentText()); } catch (e) {}
    return { code: code, body: body };
  } catch (e) { return { code: 0, body: null, error: e.message }; }
}

function _ccContactFrom(json) {
  if (!json || typeof json !== 'object') return null;
  var c = json.contact || json.data || json;
  return (c && (c.id || c.wAid || c.phone)) ? c : null;
}

// Several ways to find out what WATI knows about this number. Returns { id, hasChat, name, via[], error }.
function _ccWatiLookup(cfg, phone) {
  var digits = _ccDigits(phone), out = { id: '', hasChat: false, name: '', via: [], error: '' };
  if (!cfg) { out.error = 'WATI is not configured'; return out; }
  if (!digits) { out.error = 'No number'; return out; }

  // 1. contact by number (works when the contact has a WhatsApp ID)
  [digits, '+' + digits].some(function(p) {
    var r = _ccGet(cfg, '/api/v1/contact/' + encodeURIComponent(p));
    var c = r.code === 200 ? _ccContactFrom(r.body) : null;
    if (c && c.id) { out.id = String(c.id); out.name = c.fullName || [c.firstName, c.lastName].filter(Boolean).join(' ') || ''; out.hasChat = true; out.via.push('contact lookup: found'); return true; }
    out.via.push('contact lookup ' + p.slice(0, 3) + '...: HTTP ' + r.code + (r.code === 200 ? ' (no contact id)' : ''));
    return false;
  });

  // 2. contact list filtered by number (finds contacts that have no WhatsApp ID yet)
  if (!out.id) {
    var r2 = _ccGet(cfg, '/api/v1/getContacts?pageSize=20&pageNumber=1&phone=' + encodeURIComponent(digits));
    var list = r2.body && (r2.body.contact_list || r2.body.contacts || r2.body.items || r2.body.data) || [];
    var hit = (Array.isArray(list) ? list : []).filter(function(c) { return _ccSamePhone(c.phone || c.wAid || c.whatsappNumber || '', digits); })[0];
    if (hit && hit.id) { out.id = String(hit.id); out.name = hit.fullName || [hit.firstName, hit.lastName].filter(Boolean).join(' ') || ''; out.hasChat = true; out.via.push('contact list: found'); }
    else out.via.push('contact list: HTTP ' + r2.code + (Array.isArray(list) ? ', ' + list.length + ' returned, none with this number' : ''));
  }

  // 3. messages with this number (proves a chat exists even when the contact id is not exposed)
  if (!out.hasChat) {
    var r3 = _ccGet(cfg, '/api/v1/getMessages/' + encodeURIComponent(digits) + '?pageSize=1');
    var msgs = r3.body && r3.body.messages;
    var items = msgs && (msgs.items || (Array.isArray(msgs) ? msgs : [])) || [];
    if (r3.code === 200 && items.length) { out.hasChat = true; out.via.push('messages: chat has messages'); }
    else out.via.push('messages: HTTP ' + r3.code + (r3.code === 200 ? ', none' : ''));
  }
  return out;
}

// Where does the chat link point? WATI v3 can look a contact up by its id. Returns { phone, error }.
function _ccLinkOwner(cfg, chatId) {
  if (!cfg || !chatId) return { phone: '', via: '' };
  var r = _ccGet(cfg, '/api/ext/v3/contacts/' + encodeURIComponent(chatId));
  var c = r.code === 200 ? (r.body && (r.body.contact || r.body.data || r.body)) : null;
  var phone = c ? (c.phone || c.wAid || c.whatsappNumber || c.waId || '') : '';
  return { phone: phone ? '+' + _ccDigits(phone) : '', via: 'link owner lookup: HTTP ' + r.code + (phone ? ', found ' + _ccDigits(phone).slice(0, 3) + '...' : (r.code === 200 ? ', no number in the answer' : '')) };
}

// Pure comparison (unit-testable).
// numbers = [{ number, label, watiId, hasChat, watiError }], linkPhone = the number the chat link belongs to when WATI told us ('' otherwise)
function _ccCompare(numbers, dealPhone, chatLink, linkPhone) {
  var chatId = _ccChatIdFromLink(chatLink);
  var out = { chatLink: chatLink || '', chatId: chatId, items: [], issues: [], level: 'ok', confirmed: false };
  var worse = function(l) { var o = { ok: 0, info: 1, warn: 2, bad: 3 }; if (o[l] > o[out.level]) out.level = l; };
  var nums = numbers || [];

  nums.forEach(function(n) {
    var it = { number: n.number, label: n.label || '', isDealPhone: _ccSamePhone(n.number, dealPhone), status: '', text: '' };
    var chat = !!(n.watiId || n.hasChat);
    if (chatId && linkPhone) {
      if (_ccSamePhone(n.number, linkPhone)) { it.status = 'match'; it.text = 'The chat link on the deal is this number’s chat'; }
      else { it.status = chat ? 'differs' : 'nochat'; it.text = chat ? 'Has a chat, but it is NOT the chat on the deal' : 'No WATI chat found'; }
    } else if (chatId && n.watiId) {
      if (n.watiId === chatId) { it.status = 'match'; it.text = 'The chat link on the deal is this number’s chat'; }
      else { it.status = 'differs'; it.text = 'Has its own chat, but it is NOT the chat on the deal'; }
    } else if (chat) { it.status = 'has-chat'; it.text = 'Has a WATI chat' + (chatId ? ' (could not confirm it is the one on the deal)' : ''); }
    else if (n.watiError) { it.status = 'unknown'; it.text = 'Could not check (' + n.watiError + ')'; }
    else { it.status = 'nochat'; it.text = 'No WATI chat found'; }
    it.via = n.via || [];
    out.items.push(it);
  });

  var matched = out.items.filter(function(i) { return i.status === 'match'; })[0] || null;
  var differs = out.items.filter(function(i) { return i.status === 'differs'; });
  var unsure = out.items.filter(function(i) { return i.status === 'has-chat' || i.status === 'unknown'; });

  if (!chatLink) { out.issues.push('The deal has no WhatsApp chat link.'); worse('warn'); }
  else if (!chatId) { out.issues.push('The chat link on the deal is not a WATI inbox link, so it cannot be checked: ' + chatLink); worse('warn'); }
  else if (matched) {
    out.confirmed = true;
    if (dealPhone && !matched.isDealPhone) { out.issues.push('The chat link belongs to ' + matched.number + ' but the deal’s phone is ' + dealPhone + '.'); worse('warn'); }
  } else if (linkPhone) {
    // we KNOW where the link points and it is none of the deal's numbers
    out.issues.push('The chat link on the deal belongs to ' + linkPhone + ', which is not any of this deal’s numbers. It may be an old parent or a wrong contact.');
    out.confirmed = true; worse('bad');
  } else if (differs.length && !unsure.length) {
    out.issues.push('Every number on this deal has its own WATI chat and none of them is the chat on the deal. It may be an old parent or a wrong contact.');
    out.confirmed = true; worse('bad');
  } else if (nums.length && nums.every(function(n) { return out.items.filter(function(i) { return i.number === n.number; })[0].status === 'nochat'; })) {
    out.issues.push('WATI shows no chat for any number on this deal, but the deal has a chat link. Open the link and check which number it is.');
    worse('warn');
  } else {
    out.issues.push('Could not confirm which chat the link points to (WATI did not say). Open the link and compare the number shown there with the numbers below.');
    worse('info');
  }

  if (dealPhone && !nums.some(function(n) { return _ccSamePhone(n.number, dealPhone); })) {
    out.issues.push('The deal’s phone ' + dealPhone + ' is not on any associated contact.');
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

    var cfg = _ccWatiConfig();
    numbers = numbers.slice(0, 8).map(function(n) {
      var w = _ccWatiLookup(cfg, n.number);
      n.watiId = w.id || ''; n.hasChat = !!w.hasChat; n.watiError = w.error || ''; n.via = w.via || [];
      return n;
    });
    var chatLink = String(p.timelines_chat_link || '').trim();
    var owner = _ccLinkOwner(cfg, _ccChatIdFromLink(chatLink));
    var res = _ccCompare(numbers, dealPhone, chatLink, owner.phone);
    res.linkLookup = owner.via || '';
    res.success = true; res.dealId = deal.id; res.dealPhone = dealPhone;
    return res;
  } catch (e) {
    Logger.log('[checkContactConsistency] ' + e.message);
    return { success: false, message: e.message };
  }
}
