// Who each part of the app sends email as, set in Settings > Email senders.
// The web app runs as the person who deployed it. Gmail only lets it send as that account or as a verified "Send mail as" alias of it.
// With blocking on (the default) an email is NOT sent when its chosen address cannot be used, so nothing leaves a personal mailbox.

var EMAIL_SENDER_PROP = 'EMAIL_SENDERS';
var EMAIL_SENDER_LOG_PROP = 'EMAIL_SENDER_LOG';

// First match wins. "re" is tested against the call stack ("at functionName (FileName:line:col)")
var EMAIL_SERVICES = [
  { key: 'migration',    label: 'Migration (teacher and parent)',        re: /sendMigration|runManualMigration|\(MigrationAutomationService/ },
  { key: 'revoke',       label: 'Migration revoke',                      re: /\(MigrationRevokeService/ },
  { key: 'lateform',     label: 'Late migration form reminders',         re: /\(LateMigrationFormService/ },
  { key: 'onboarding',   label: 'Onboarding',                            re: /Onboarding/ },
  { key: 'installation', label: 'Installation (Minecraft, Roblox)',      re: /sendGenericEmail/ },
  { key: 'renewal',      label: 'Renewal and invoices',                  re: /\(InvoiceService/ },
  { key: 'certificate',  label: 'Certificates',                          re: /\(CertificateService/ },
  { key: 'giftcard',     label: 'Referral gift cards',                   re: /\(GiftCardService/ },
  { key: 'kitteacher',   label: 'Kit updates to teachers',               re: /\(KitTeacherNotifyService/ },
  { key: 'kit',          label: 'Kits (parents and logistics)',          re: /\((KitTrackingService|KitLogisticsMessages|ParentWillBuyService)|sendKit[A-Za-z]*Email/ },
  { key: 'leave',        label: 'Teacher leave',                         re: /\(TeacherLeaveService/ },
  { key: 'tpw',          label: 'TP workspace',                          re: /\(TPWorkspaceService/ },
  { key: 'accounts',     label: 'User accounts and passwords',           re: /\(UserService/ },
  { key: 'reports',      label: 'Reports and alerts',                    re: /\((ReportService|TeacherService|LearnerProgressionService|HubSpotService|EmailQueueService)/ },
  { key: 'other',        label: 'Everything else',                       re: null }
];

function _emailServiceFromStack(stack) {
  var s = String(stack || '');
  for (var i = 0; i < EMAIL_SERVICES.length; i++) if (EMAIL_SERVICES[i].re && EMAIL_SERVICES[i].re.test(s)) return EMAIL_SERVICES[i].key;
  return 'other';
}

function _emailSenderSettings() {
  var saved = {};
  try { saved = JSON.parse(PropertiesService.getScriptProperties().getProperty(EMAIL_SENDER_PROP) || '{}') || {}; } catch (e) {}
  return {
    defaultFrom: String(saved.defaultFrom || CONFIG.EMAIL.FROM || '').trim().toLowerCase(),
    services: saved.services || {},
    block: saved.block !== false
  };
}

// The account the app is running as and the addresses it may send as
function _emailAccount(fresh) {
  var cache = null, hit = null;
  try { cache = CacheService.getScriptCache(); if (!fresh) hit = cache.get('EMAIL_ACCOUNT'); } catch (e) {}
  if (hit) { try { return JSON.parse(hit); } catch (e) {} }
  var acc = { me: '', aliases: [] }, ok = true;
  try { acc.me = String(Session.getEffectiveUser().getEmail() || '').toLowerCase(); } catch (e) { ok = false; }
  try { acc.aliases = (GmailApp.getAliases() || []).map(function(a) { return String(a).toLowerCase(); }); } catch (e) { ok = false; Logger.log('[email sender] alias check failed: ' + e.message); }
  try { if (ok && cache) cache.put('EMAIL_ACCOUNT', JSON.stringify(acc), 600); } catch (e) {}
  return acc;
}

// What would happen to an email of this service. status: 'ok' | 'blocked' | 'own'
function _emailSenderPlan(key, settings, account) {
  var want = String(settings.services[key] || settings.defaultFrom || '').toLowerCase();
  var shared = String(CONFIG.EMAIL.FROM || '').toLowerCase();
  if (want && account.aliases.indexOf(want) > -1) return { want: want, status: 'ok', from: want };
  // the account itself counts only when it is the shared mailbox, never a person's own address
  if (want && want === account.me && (want === shared || !settings.block)) return { want: want, status: 'ok', from: want };
  return { want: want, status: settings.block ? 'blocked' : 'own', from: settings.block ? '' : account.me };
}

// Options for sending. Throws when the email must not go out.
function _emailSenderOptions(key) {
  key = key || _emailServiceFromStack(new Error().stack);
  var settings = _emailSenderSettings(), account = _emailAccount();
  var plan = _emailSenderPlan(key, settings, account);
  if (plan.status === 'blocked') {
    _emailSenderLog(key, plan.want, false);
    throw new Error('Email not sent: ' + (plan.want || 'the sender address') + ' is not set up as "Send mail as" on ' + (account.me || 'the app account') + ', and sending from a personal address is switched off (Settings > Email senders).');
  }
  var out = { replyTo: plan.want || CONFIG.EMAIL.FROM, key: key, sentAs: plan.from };
  if (plan.status === 'ok' && plan.from !== account.me) out.from = plan.from;
  return out;
}

function _emailSenderLog(key, from, sent) {
  try {
    var props = PropertiesService.getScriptProperties();
    var log = JSON.parse(props.getProperty(EMAIL_SENDER_LOG_PROP) || '{}') || {};
    log[key] = { at: new Date().toISOString(), from: from, sent: sent };
    props.setProperty(EMAIL_SENDER_LOG_PROP, JSON.stringify(log));
  } catch (e) {}
}

function _emailSenderAdmin(token) {
  var s = _getSession(token);
  return !!(s && (s.role === ROLES.SUPER_ADMIN || s.role === ROLES.ADMIN));
}

function getEmailSenderDashboard(token) {
  try {
    if (!_emailSenderAdmin(token)) return { success: false, message: 'Only admins can see email senders.' };
    var settings = _emailSenderSettings(), account = _emailAccount(true), log = {};
    try { log = JSON.parse(PropertiesService.getScriptProperties().getProperty(EMAIL_SENDER_LOG_PROP) || '{}') || {}; } catch (e) {}
    var choices = account.aliases.slice();
    if (account.me === String(CONFIG.EMAIL.FROM || '').toLowerCase()) choices.unshift(account.me);
    return {
      success: true, runsAs: account.me, aliases: account.aliases, choices: choices,
      defaultFrom: settings.defaultFrom, block: settings.block,
      services: EMAIL_SERVICES.map(function(s) {
        var plan = _emailSenderPlan(s.key, settings, account);
        return { key: s.key, label: s.label, chosen: String(settings.services[s.key] || ''), want: plan.want, status: plan.status, from: plan.from, last: log[s.key] || null };
      })
    };
  } catch (e) { return { success: false, message: e.message }; }
}

function saveEmailSenders(token, p) {
  try {
    if (!_emailSenderAdmin(token)) return { success: false, message: 'Only admins can change email senders.' };
    p = p || {};
    var old = _emailSenderSettings(), account = _emailAccount(true);
    var shared = String(CONFIG.EMAIL.FROM || '').toLowerCase(), bad = [];
    // only addresses Gmail will accept, the shared address (even before it is set up) or what was already saved
    var allowed = account.aliases.concat([shared, old.defaultFrom]);
    var clean = function(v, previous) {
      v = String(v || '').trim().toLowerCase();
      if (v && v !== previous && allowed.indexOf(v) < 0) bad.push(v);
      return v;
    };
    var next = { defaultFrom: clean(p.defaultFrom, old.defaultFrom) || shared, services: {}, block: p.block !== false };
    EMAIL_SERVICES.forEach(function(s) {
      var v = clean((p.services || {})[s.key], String(old.services[s.key] || ''));
      if (v) next.services[s.key] = v;
    });
    if (bad.length) return { success: false, message: 'Not saved. Not set up as "Send mail as" on ' + account.me + ': ' + bad.join(', ') };
    PropertiesService.getScriptProperties().setProperty(EMAIL_SENDER_PROP, JSON.stringify(next));
    return { success: true, message: 'Email senders saved.' };
  } catch (e) { return { success: false, message: e.message }; }
}

// Run from the Apps Script editor: says who each service sends as. Sends nothing.
function checkEmailSender() {
  var settings = _emailSenderSettings(), account = _emailAccount(true);
  var msg = 'The app runs as ' + account.me + '. "Send mail as" addresses: ' + (account.aliases.join(', ') || 'none') + '.\n'
    + EMAIL_SERVICES.map(function(s) {
        var p = _emailSenderPlan(s.key, settings, account);
        return s.label + ': ' + (p.status === 'blocked' ? 'BLOCKED (' + p.want + ' not usable)' : 'from ' + p.from);
      }).join('\n');
  Logger.log('[checkEmailSender] ' + msg);
  return { runsAs: account.me, aliases: account.aliases, message: msg };
}
