// ═══════════════════════════════════════════════════════════
// TIMEZONE → CET CONVERSION (server-side, all timezones)
// ═══════════════════════════════════════════════════════════

// Map short TZ codes + full GMT strings → IANA zone
function _tzToIana(tz) {
  if (!tz) return null;
  var t = String(tz).trim();

  // Short codes first
  var SHORT = {
    'IST':'Asia/Kolkata',   'PKT':'Asia/Karachi',    'BST':'Asia/Dhaka',
    'SLST':'Asia/Colombo',  'GST':'Asia/Dubai',      'AST':'Asia/Riyadh',
    'SGT':'Asia/Singapore', 'HKT':'Asia/Hong_Kong',  'JST':'Asia/Tokyo',
    'HKT':'Asia/Hong_Kong', 'AEST':'Australia/Sydney','ACST':'Australia/Darwin',
    'NZST':'Pacific/Auckland','EAT':'Africa/Nairobi', 'SAST':'Africa/Johannesburg',
    'UKT':'Europe/London',  'CET':'Europe/Paris',    'EET':'Europe/Helsinki',
    'EST':'America/New_York','CST':'America/Chicago', 'MST':'America/Denver',
    'PST':'America/Los_Angeles','AKST':'America/Anchorage','HST':'Pacific/Honolulu'
  };
  if (SHORT[t]) return SHORT[t];

  // Full GMT strings → check keywords
  var tl = t.toLowerCase();
  if (tl.includes('kolkata') || tl.includes('mumbai') || tl.includes('new delhi') || tl.includes('india')) return 'Asia/Kolkata';
  if (tl.includes('karachi') || tl.includes('islamabad') || tl.includes('lahore')) return 'Asia/Karachi';
  if (tl.includes('dhaka')) return 'Asia/Dhaka';
  if (tl.includes('colombo')) return 'Asia/Colombo';
  if (tl.includes('dubai') || tl.includes('abu dhabi') || tl.includes('muscat')) return 'Asia/Dubai';
  if (tl.includes('riyadh') || tl.includes('kuwait')) return 'Asia/Riyadh';
  if (tl.includes('singapore') || tl.includes('kuala lumpur')) return 'Asia/Singapore';
  if (tl.includes('hong kong')) return 'Asia/Hong_Kong';
  if (tl.includes('tokyo') || tl.includes('osaka')) return 'Asia/Tokyo';
  if (tl.includes('sydney') || tl.includes('melbourne') || tl.includes('canberra')) return 'Australia/Sydney';
  if (tl.includes('brisbane')) return 'Australia/Brisbane';
  if (tl.includes('darwin') || tl.includes('adelaide')) return 'Australia/Darwin';
  if (tl.includes('auckland') || tl.includes('wellington')) return 'Pacific/Auckland';
  if (tl.includes('nairobi')) return 'Africa/Nairobi';
  if (tl.includes('johannesburg') || tl.includes('pretoria')) return 'Africa/Johannesburg';
  if (tl.includes('london') || tl.includes('dublin') || tl.includes('edinburgh')) return 'Europe/London';
  if (tl.includes('paris') || tl.includes('berlin') || tl.includes('amsterdam') || tl.includes('rome') || tl.includes('madrid')) return 'Europe/Paris';
  if (tl.includes('helsinki') || tl.includes('athens') || tl.includes('bucharest')) return 'Europe/Helsinki';
  if (tl.includes('eastern') || tl.includes('new york') || tl.includes('toronto')) return 'America/New_York';
  if (tl.includes('central time') || tl.includes('chicago')) return 'America/Chicago';
  if (tl.includes('mountain') || tl.includes('denver')) return 'America/Denver';
  if (tl.includes('pacific') || tl.includes('los angeles')) return 'America/Los_Angeles';
  if (tl.includes('alaska')) return 'America/Anchorage';
  if (tl.includes('hawaii')) return 'Pacific/Honolulu';
  if (tl.includes('beijing') || tl.includes('shanghai')) return 'Asia/Shanghai';
  if (tl.includes('seoul')) return 'Asia/Seoul';
  if (tl.includes('bangkok') || tl.includes('jakarta')) return 'Asia/Bangkok';
  if (tl.includes('tehran')) return 'Asia/Tehran';
  if (tl.includes('kabul')) return 'Asia/Kabul';
  if (tl.includes('kathmandu')) return 'Asia/Kathmandu';
  return null;
}

// Convert "05:30 PM" in learner timezone → { time:"02:00 PM", dayShift:0/-1/+1 } in CET
// Uses Utilities.formatDate for accurate DST handling
function _convertTimeToCET(timeStr, tzStr) {
  try {
    var ianaZone = _tzToIana(tzStr);
    if (!ianaZone || ianaZone === 'Europe/Paris' || ianaZone === 'Europe/Berlin') {
      return { time: timeStr, dayShift: 0, same: true };
    }

    var match = String(timeStr || '').match(/(\d{1,2}):(\d{2})\s*(AM|PM)?/i);
    if (!match) return { time: timeStr, dayShift: 0 };

    var h = parseInt(match[1], 10);
    var m = parseInt(match[2], 10);
    var ampm = match[3] ? match[3].toUpperCase() : null;
    if (ampm === 'PM' && h < 12) h += 12;
    if (ampm === 'AM' && h === 12) h = 0;

    // Get UTC offsets of both zones (in minutes) using today's date for DST accuracy
    var now = new Date();
    function getOffsetMin(zone) {
      var s = Utilities.formatDate(now, zone, 'Z'); // e.g. "+0530"
      var p = String(s).match(/([+-])(\d{2})(\d{2})/);
      if (!p) return 0;
      return (p[1] === '+' ? 1 : -1) * (parseInt(p[2], 10) * 60 + parseInt(p[3], 10));
    }

    var learnerOff = getOffsetMin(ianaZone);
    var cetOff     = getOffsetMin('Europe/Paris');
    var diffMin    = cetOff - learnerOff;

    var totalMin = h * 60 + m + diffMin;
    var dayShift = 0;
    if (totalMin < 0)         { totalMin += 1440; dayShift = -1; }
    if (totalMin >= 1440)     { totalMin -= 1440; dayShift =  1; }

    var fh = Math.floor(totalMin / 60);
    var fm = totalMin % 60;
    var fa = fh >= 12 ? 'PM' : 'AM';
    var h12 = fh % 12 || 12;

    return {
      time:     h12 + ':' + String(fm).padStart(2,'0') + ' ' + fa,
      dayShift: dayShift,
      same:     false
    };
  } catch(e) {
    Logger.log('[_convertTimeToCET] ' + e.message);
    return { time: timeStr, dayShift: 0 };
  }
}

// Day names for day-shift calculation
var _DAYS = ['Sunday','Monday','Tuesday','Wednesday','Thursday','Friday','Saturday'];
function _shiftDay(dayStr, shift) {
  if (!shift) return dayStr;
  var idx = _DAYS.findIndex(function(d){ return d.toLowerCase() === (dayStr || '').toLowerCase(); });
  if (idx === -1) return dayStr;
  return _DAYS[(idx + shift + 7) % 7];
}

// Short timezone label from any string: "IST", "CET", "EST" etc.
function _tzShort(tz) {
  if (!tz) return '';
  var t = String(tz).trim();
  // Already a short code (2-5 uppercase letters, optional digits)
  if (/^[A-Z]{2,5}T?$/.test(t)) return t;
  var tl = t.toLowerCase();
  if (tl.includes('kolkata') || tl.includes('mumbai') || tl.includes('new delhi') || tl.includes('india') || tl.includes('bombay') || tl.includes('calcutta') || tl.includes('madras')) return 'IST';
  if (tl.includes('karachi') || tl.includes('islamabad') || tl.includes('lahore')) return 'PKT';
  if (tl.includes('dhaka')) return 'BST';
  if (tl.includes('colombo')) return 'SLST';
  if (tl.includes('dubai') || tl.includes('abu dhabi') || tl.includes('muscat')) return 'GST';
  if (tl.includes('riyadh') || tl.includes('kuwait')) return 'AST';
  if (tl.includes('singapore') || tl.includes('kuala lumpur')) return 'SGT';
  if (tl.includes('hong kong')) return 'HKT';
  if (tl.includes('tokyo') || tl.includes('osaka')) return 'JST';
  if (tl.includes('sydney') || tl.includes('melbourne') || tl.includes('canberra') || tl.includes('brisbane')) return 'AEST';
  if (tl.includes('auckland') || tl.includes('wellington')) return 'NZST';
  if (tl.includes('nairobi')) return 'EAT';
  if (tl.includes('johannesburg') || tl.includes('pretoria')) return 'SAST';
  if (tl.includes('london') || tl.includes('dublin') || tl.includes('edinburgh')) return 'GMT';
  if (tl.includes('paris') || tl.includes('berlin') || tl.includes('amsterdam') || tl.includes('rome') || tl.includes('madrid') || tl.includes('vienna') || tl.includes('stockholm') || tl.includes('brussels')) return 'CET';
  if (tl.includes('helsinki') || tl.includes('athens') || tl.includes('bucharest')) return 'EET';
  if (tl.includes('eastern') || tl.includes('new york') || tl.includes('toronto') || tl.includes('indiana')) return 'EST';
  if (tl.includes('central time') || tl.includes('chicago')) return 'CST';
  if (tl.includes('mountain') || tl.includes('denver')) return 'MST';
  if (tl.includes('pacific') || tl.includes('los angeles')) return 'PST';
  if (tl.includes('alaska')) return 'AKST';
  if (tl.includes('hawaii')) return 'HST';
  if (tl.includes('beijing') || tl.includes('shanghai')) return 'CST';
  if (tl.includes('seoul')) return 'KST';
  if (tl.includes('bangkok') || tl.includes('jakarta')) return 'ICT';
  if (tl.includes('tehran')) return 'IRST';
  if (tl.includes('kabul')) return 'AFT';
  if (tl.includes('kathmandu')) return 'NPT';
  // Last resort: extract offset e.g. "(GMT+05:30)" → "+05:30"
  var m = t.match(/GMT([+-]\d{1,2}(?::\d{2})?)/i);
  if (m) return 'UTC' + m[1];
  return t.length <= 8 ? t : 'LTZ';
}

// Enrich classSessions with CET time — call before passing data to teacher templates
function _enrichSessionsWithCET(sessions, tzStr) {
  if (!sessions || !sessions.length) return sessions;
  return sessions.map(function(s) {
    var res = _convertTimeToCET(s.time, tzStr);
    return Object.assign({}, s, {
      timeCET:  res.time,
      dayCET:   res.dayShift ? _shiftDay(s.day, res.dayShift) : s.day,
      dayShift: res.dayShift,
      sameTZ:   res.same,
      tzLabel:  _tzShort(tzStr)
    });
  });
}

function sendParentOnboardingWithInvoice(formData, attachmentsBase64) {
  Logger.log(`Starting combined parent/teacher/WhatsApp onboarding for learner: ${formData.learnerName}`);
  
  let parentTrackingId = null;
  let teacherTrackingId = null;
  let watiStatus = []; 
  let overallStatus = 'Failed';
  let logNotes = '';
  let timeline = [];

  try {
    // --- 1. VALIDATE & PREPARE DATA ---
    if (!formData.parentEmail || !isValidEmail(formData.parentEmail)) throw new Error('Parent Email is required.');
    if (!formData.teacherName) throw new Error('A teacher must be assigned.');

    // --- 2. LOOKUP TEACHER & APPLY PREFIX ---
    const teacherData = _timelineStep(timeline, 'prepare', 'Onboarding Details Prepared', function() {
      return getTeacherData();
    });
    const teacherInfo = teacherData.find(t =>
      String(t.name).trim().toLowerCase() === String(formData.teacherName).trim().toLowerCase()
    );

    if (!teacherInfo || !isValidEmail(teacherInfo.email)) {
        throw new Error(`Teacher '${formData.teacherName}' not found or has an invalid email.`);
    }

    if (teacherInfo.prefix) {
        formData.teacherName = `${teacherInfo.prefix} ${teacherInfo.name}`;
    }

    // --- 3. PROCESS ATTACHMENTS & CALCULATIONS ---
    if (!formData.zoomLink || !formData.zoomLink.startsWith('http')) {
      formData.zoomLink = `https://live.jetlearn.com/join/${cleanJlidForZoom(formData.jlid)}`;
    }

    let allAttachments = [];
    const pricingDetails = _timelineStep(timeline, 'invoice', 'Invoice Generated', function() {
      if (attachmentsBase64 && attachmentsBase64.length > 0) {
        allAttachments.push(...uploadAttachments(attachmentsBase64));
      }

      // Call InvoiceService logic (Global scope allows this)
      const details = calculateInvoicePricing(formData);
      formData.sessions = details.displayTotalSessions;

      // Generate Invoice PDF
      if (formData.generateAndAttachInvoice) {
        const validationErrors = validateInvoiceData(formData);
        if (validationErrors.length > 0) throw new Error('Invoice data is invalid: ' + validationErrors.join('; '));

        const invoiceHtml = getInvoiceHTML(formData, details);
        const pdfName = `Invoice-${formData.learnerName.replace(/\s/g, '_')}-${formData.jlid || 'NA'}.pdf`;
        const invoiceBlob = Utilities.newBlob(invoiceHtml, 'text/html').getAs(MimeType.PDF).setName(pdfName);
        allAttachments.push(invoiceBlob);
      }
      return details;
    });
    if (!formData.generateAndAttachInvoice) {
      timeline[timeline.length - 1].status = 'skipped';
      timeline[timeline.length - 1].label = 'Invoice Skipped';
    }

    // --- 4. SEND TRACKED EMAIL TO PARENT ---
    try { allAttachments.push(getAppGuidePdfBlob()); } catch (ge) { Logger.log('[Onboarding] app guide attach: ' + ge.message); }
    const parentSubject = `Welcome to JetLearn - Enrollment Details for ${formData.learnerName}`;
    const parentHtmlBody = getParentOnboardingEmailHTML(formData);
    
    // Combine primary parent email with any extra contact emails picked in the UI
    const parentEmailSet = {};
    if (formData.parentEmail) parentEmailSet[formData.parentEmail.toLowerCase()] = formData.parentEmail.trim();
    (formData.additionalParentEmails || []).forEach(e => {
      if (e && isValidEmail(e)) parentEmailSet[e.toLowerCase()] = e.trim();
    });
    const parentToAddress = Object.values(parentEmailSet).join(',');

    const parentEmailResult = _timelineStep(timeline, 'parent_email', 'Parent Email Sent', function() {
      return sendTrackedEmail({
        to: parentToAddress,
        subject: parentSubject,
        htmlBody: parentHtmlBody,
        jlid: formData.jlid,
        attachments: allAttachments
      });
    });
    parentTrackingId = parentEmailResult.trackingId;
    
    if (formData.dealId) logEmailToHubspot(formData.dealId, parentSubject, parentHtmlBody);

    // --- 5. SEND WHATSAPP SEQUENCE ---
    if (formData.sendWhatsapp) { 
        // Call WatiService logic
        watiStatus = _timelineStep(timeline, 'parent_whatsapp', 'Parent WhatsApp Sent', function() {
          return sendOnboardingWhatsAppSequence(formData);
        });
        Logger.log("WATI Onboarding Status: " + JSON.stringify(watiStatus));
    } else {
        watiStatus = ["Skipped (Checkbox unchecked)"];
        _timelineAdd(timeline, 'parent_whatsapp', 'Parent WhatsApp Skipped', 'skipped', new Date().getTime(), 'Checkbox unchecked');
    }

    // --- 6. SEND TRACKED EMAIL TO TEACHER ---
    const clsManagerEmail = findClsEmailByManagerName(formData.clsManager);
    const ccList = new Set();
    if(clsManagerEmail) ccList.add(clsManagerEmail);
    if(teacherInfo.tpManagerEmail) ccList.add(teacherInfo.tpManagerEmail);

    // Enrich sessions with CET conversion for teacher email
    formData.classSessions = _enrichSessionsWithCET(formData.classSessions || [], formData.selectedTimezone || formData.manualTimezone || formData.timezone || '');

    const teacherSubject = `New Learner Onboarded || ${formData.learnerName} (${formData.jlid || 'N/A'})`;
    const teacherHtmlBody = getOnboardingEmailHTML(formData);
    
    const teacherEmailResult = _timelineStep(timeline, 'teacher_email', 'Teacher Email Sent', function() {
      return sendTrackedEmail({
        to: teacherInfo.email,
        cc: Array.from(ccList).join(','),
        subject: teacherSubject,
        htmlBody: teacherHtmlBody,
        jlid: formData.jlid
      });
    });
    teacherTrackingId = teacherEmailResult.trackingId;

    // --- 7. FINALIZE ---
    overallStatus = 'Success';
    logNotes = `Parent Email Sent (TID: ${parentTrackingId}). Teacher Email Sent (TID: ${teacherTrackingId}). WhatsApp: [${watiStatus.join(', ')}].`;
    
    return { success: true, message: 'Onboarding emails and WhatsApp messages sent successfully.', timeline: timeline };

  } catch (error) {
    // --- UPDATED ERROR LOGGING ---
    logError('EmailService: sendParentOnboardingWithInvoice', error);
    
    logNotes = `Failed during onboarding process: ${error.message}.`;
    return { success: false, message: `Failed to complete onboarding: ${error.message}`, timeline: timeline };

  } finally {
    logAction('New Learner Onboarded', formData.jlid, formData.learnerName, '', formData.teacherName, formData.course, overallStatus, logNotes, '', formData.performedBy || '');
    try { logOnboardingBrain(formData, overallStatus === 'Success' ? 'Success' : 'Failed'); } catch (e) { Logger.log('[OnboardingBrainLog] ' + e.message); }
  }
}

// Who the app's emails come from. The web app runs as the person who deployed it, so every email leaves THEIR mailbox. Only GmailApp can
// send "as" another address, and only if that address is a verified "Send mail as" alias of that mailbox. This returns { from, replyTo } when
// CONFIG.EMAIL.FROM (hello@jet-learn.com) is usable, and just { replyTo } when it is not (the email then goes from the deploying account).
function _emailSenderOptions() {
  var want = String(CONFIG.EMAIL.FROM || '').trim();
  var out = { replyTo: want };
  if (!want) return {};
  var cache = null, key = 'EMAIL_ALIAS_OK_' + want.toLowerCase(), hit = null;
  try { cache = CacheService.getScriptCache(); hit = cache.get(key); } catch (e) {}
  var ok;
  if (hit !== null && hit !== undefined) ok = hit === '1';
  else {
    ok = false;
    try {
      var me = String(Session.getEffectiveUser().getEmail() || '').toLowerCase();
      var aliases = (GmailApp.getAliases() || []).map(function(a) { return String(a).toLowerCase(); });
      ok = me === want.toLowerCase() || aliases.indexOf(want.toLowerCase()) > -1;
    } catch (e2) { Logger.log('[email sender] alias check failed: ' + e2.message); }
    try { if (cache) cache.put(key, ok ? '1' : '0', 21600); } catch (e3) {}
  }
  if (ok) out.from = want;
  return out;
}

// Run from the Apps Script editor: says who the app's emails really come from and whether hello@ can be used. Sends nothing.
function checkEmailSender() {
  try { CacheService.getScriptCache().remove('EMAIL_ALIAS_OK_' + String(CONFIG.EMAIL.FROM || '').toLowerCase()); } catch (e) {}
  var me = '', aliases = [];
  try { me = Session.getEffectiveUser().getEmail(); } catch (e) {}
  try { aliases = GmailApp.getAliases() || []; } catch (e) {}
  var o = _emailSenderOptions();
  var msg = 'The app runs as ' + me + '. Verified "send as" aliases on that mailbox: ' + (aliases.length ? aliases.join(', ') : 'none') + '. '
    + (o.from ? 'Emails are sent FROM ' + o.from + '.' : 'Emails go FROM ' + me + ' because ' + CONFIG.EMAIL.FROM + ' is not a verified alias there (replies are still directed to ' + CONFIG.EMAIL.FROM + ').');
  Logger.log('[checkEmailSender] ' + msg);
  return { runsAs: me, aliases: aliases, from: o.from || me, usingAlias: !!o.from, message: msg };
}

// One way for the whole app to send an email, so every message behaves the same: from hello@jet-learn.com when that address is allowed on the
// sending mailbox (falls back to the mailbox the app runs as), reply-to hello@. Takes the same object MailApp.sendEmail took
// ({ to, cc, bcc, subject, htmlBody | body, name, replyTo, attachments, inlineImages }); a "from" in it is ignored on purpose.
function sendAppMail(msg) {
  msg = msg || {};
  var so = _emailSenderOptions();
  var opts = { name: msg.name || CONFIG.EMAIL.FROM_NAME };
  if (msg.htmlBody) opts.htmlBody = msg.htmlBody;
  if (msg.cc) opts.cc = msg.cc;
  if (msg.bcc) opts.bcc = msg.bcc;
  if (msg.attachments) opts.attachments = msg.attachments;
  if (msg.inlineImages) opts.inlineImages = msg.inlineImages;
  if (msg.noReply) opts.noReply = true;
  var replyTo = msg.replyTo || so.replyTo;
  if (replyTo) opts.replyTo = replyTo;
  if (so.from) opts.from = so.from;
  var plain = msg.body || (msg.htmlBody ? 'This email is best viewed in an HTML-capable mail client.' : '');
  GmailApp.sendEmail(msg.to, msg.subject || '', plain, opts);
}

function sendTrackedEmail(payload) {
  const { to, cc, subject, htmlBody, jlid, attachments } = payload;
  const trackingId = Utilities.getUuid();

  try {
    if (!to || !subject || !htmlBody) {
      throw new Error("Missing required fields: 'to', 'subject', and 'htmlBody' are mandatory.");
    }

    const webAppUrl = ScriptApp.getService().getUrl();
    const trackingPixelUrl = `${webAppUrl}?page=track&id=${trackingId}`;
    const trackingPixelImg = `<img src="${trackingPixelUrl}" width="1" height="1" style="display:none;"/>`;
    const finalHtmlBody = htmlBody.replace('</body>', `${trackingPixelImg}</body>`);

    // GmailApp (not MailApp): MailApp ignores "from", so these always left the deploying person's own address. With GmailApp the
    // email goes from hello@jet-learn.com whenever that is a verified alias, and from the deploying account otherwise.
    const mailOptions = { to: to, subject: subject, htmlBody: finalHtmlBody, name: CONFIG.EMAIL.FROM_NAME };
    if (cc) mailOptions.cc = cc;
    if (attachments) mailOptions.attachments = attachments;

    sendAppMail(mailOptions);

    logEmail({
      trackingId: trackingId,
      recipient: to,
      subject: subject,
      jlid: jlid,
      status: 'Sent',
      sentAt: new Date(),
      htmlBody: finalHtmlBody,
      attachments: attachments
    });

    Logger.log(`Successfully sent and logged tracked email to ${to} with ID ${trackingId}.`);
    return { success: true, trackingId: trackingId };

  } catch (error) {
    Logger.log(`Failed to send tracked email to ${to}. Error: ${error.message}`);
    logEmail({
      trackingId: trackingId,
      recipient: to,
      subject: `FAILED: ${subject}`,
      jlid: jlid,
      status: 'Failed',
      sentAt: new Date(),
      htmlBody: htmlBody,
      rawPayload: error.message
    });
    throw error; // Re-throw the error so the calling function knows it failed
  }
}

function sendOnboardingEmail(data, attachments = []) {
     const validation = validateInput(data, ['jlid', 'learnerName', 'teacherName', 'course', 'clsManager']);
    if (!validation.isValid) {
      throw new Error(validation.message);
    }

  try {
    const teacherData = getTeacherData();
    
    // FIXED: Case-insensitive and trimmed comparison
    const teacherInfo = teacherData.find(t => 
      String(t.name).trim().toLowerCase() === String(data.teacherName).trim().toLowerCase()
    );

    if (!teacherInfo || !isValidEmail(teacherInfo.email)) {
      throw new Error(`Teacher '${data.teacherName}' not found or has invalid email.`);
    }

    const clsManagerEmail = findClsEmailByManagerName(data.clsManager);
    const ccList = new Set();
    if(clsManagerEmail) ccList.add(clsManagerEmail);
    if(teacherInfo.tpManagerEmail) ccList.add(teacherInfo.tpManagerEmail);

    // Enrich sessions with CET conversion for teacher email
    data.classSessions = _enrichSessionsWithCET(data.classSessions, data.manualTimezone || data.timezone || '');
    const subject = `New Learner Onboarded || ${data.learnerName} (${data.jlid || 'N/A'})`;
    const htmlBody = getOnboardingEmailHTML(data);
    
    // Use the central tracked email service
    const result = sendTrackedEmail({
      to: teacherInfo.email,
      cc: Array.from(ccList).join(','),
      subject: subject,
      htmlBody: htmlBody,
      jlid: data.jlid,
      attachments: attachments
    });
    
    logAction('New Learner Onboarded', data.jlid, data.learnerName, '', data.teacherName, data.course, 'Success', `Teacher email TID: ${result.trackingId}`, '', data.performedBy || '');

    return { success: true, message: `Onboarding email sent to teacher. TID: ${result.trackingId}` };

  } catch (error) {
    Logger.log(`Error in helper sendOnboardingEmail: ${error.message}`);
    logAction('New Learner Onboarded', data.jlid, data.learnerName, '', data.teacherName, data.course, 'Failed', error.message, '', data.performedBy || '');
    throw new Error(`Failed to send teacher onboarding email: ${error.message}`);
  }
}


// ── Stopping a migration that is running ─────────────────────────────────────────────────────────────────────────
// The browser can't abort a running server call, so "Stop" sets a flag (cancelMigrationRun) and sendMigrationEmail looks at it before every
// step that touches the outside world (emails, WhatsApp, HubSpot, certificate). Steps that already ran stay done; nothing after the flag is sent.
function cancelMigrationRun(runId) {
  try {
    runId = String(runId || '').trim();
    if (!runId) return { success: false, message: 'No run id.' };
    CacheService.getScriptCache().put('MIG_CANCEL_' + runId, '1', 1800);
    Logger.log('[Migration] stop requested for run ' + runId);
    return { success: true };
  } catch (e) { return { success: false, message: e.message }; }
}

function _migStopIfCancelled(data, nextStep) {
  var id = data && data._runId ? String(data._runId) : '';
  if (!id) return;
  var hit = null;
  try { hit = CacheService.getScriptCache().get('MIG_CANCEL_' + id); } catch (e) {}
  if (hit) { var err = new Error('MIGRATION_CANCELLED'); err.nextStep = nextStep; throw err; }
}

// One button: after the migration went through, the ticket is closed the way the Close ticket button does it, but only when the same
// checks it shows are all green (messages delivered, classes booked). Otherwise nothing is closed and it says why.
function _migCloseTicketAfter(data, timeline) {
  var started = new Date().getTime();
  var out = { status: 'skipped', message: '' };
  try {
    var info = MIG_AUTO.closeInfo(data.jlid, data.migrationIntervenedBy);
    if (!info.success) { out.status = 'failed'; out.message = 'Ticket not closed: ' + (info.message || 'the ticket could not be read') + '.'; }
    else if (info.alreadyCompleted) { out.status = 'already'; out.message = 'The ticket was already Migration Completed.'; }
    else {
      var bad = (info.checks || []).filter(function(c) { return !c.ok; });
      if (bad.length) { out.status = 'skipped'; out.message = 'Ticket NOT closed yet: ' + bad.map(function(c) { return c.text; }).join('; ') + '. Fix that, then press Close ticket.'; }
      else {
        var cr = MIG_AUTO.closeTicket(data.jlid, { intervenedBy: data.migrationIntervenedBy, performedBy: data.performedBy });
        out.status = cr.success ? 'closed' : 'failed';
        out.message = cr.message || '';
      }
    }
  } catch (e) { out.status = 'failed'; out.message = 'Ticket not closed: ' + e.message; }
  _timelineAdd(timeline, 'ticket_close', 'Ticket Closed', out.status === 'closed' || out.status === 'already' ? 'success' : (out.status === 'skipped' ? 'skipped' : 'failed'), started, out.message);
  return out;
}

// The manual Submit button: the same send, with live progress for the page.
function runManualMigration(data, attachments) {
  return _progRun(data && data.jlid, function() { return sendMigrationEmail(data, attachments || []); });
}

function sendMigrationEmail(data, attachments = []) {
  const requiredFields = ['jlid', 'newTeacher', 'course', 'reasonOfMigration'];
  const validationError = validateRequiredFields(data, requiredFields);

  if (validationError) {
    Logger.log(`Migration Email Aborted: ${validationError}`);
    return { success: false, message: validationError };
  }

  let finalStatus = 'Partial Success';
  let notes = [];
  let watiSuccess = true; 
  let timeline = [];
  var practiceDoc = { status: 'skipped', detail: '', url: '' };
  const deliveries = [];
  var _dlv = function(channel, to, status, reason, who) { deliveries.push({ channel: channel, to: String(to || ''), who: who || '', status: status, reason: reason || '' }); };
  var _runId = data._runId || ('run_' + new Date().getTime());
  var _finishDeliveries = function() {
    try {
      var contacts = getWatiContactsForJlid(data.jlid);
      var _ex = { phones: [], emails: [] };
      try { _ex = getContactExclusions(data.jlid); } catch (xe) { Logger.log('[Migration] exclusions lookup failed: ' + xe.message); }
      _dlAddNotSent(deliveries, contacts, { whatsappOff: !data.sendWhatsappToParent, emailOff: !data.sendEmailToParentAlso, excludedPhones: _ex.phones, excludedEmails: _ex.emails });
    } catch (fe) { Logger.log('[Migration] delivery contact list failed: ' + fe.message); }
    _logDeliveries(data, _runId, deliveries, data.performedBy === 'MigrationAutomation' ? 'Auto' : 'Manual');
    var bad = deliveries.filter(function(d) { return d.status !== 'sent'; });
    notes.push('Delivery: ' + (deliveries.length - bad.length) + ' of ' + deliveries.length + ' recipients got it' + (bad.length ? ' | NOT: ' + bad.map(function(d) { return d.to + ' (' + d.status + (d.reason ? ': ' + d.reason : '') + ')'; }).join(', ') : ''));
  };

  try {
    _migStopIfCancelled(data, 'the practice document');
    _progNow('Moving practice document access');
    // ==========================================
    // 0. TRANSFER PRACTICE DOC ACCESS TO NEW TEACHER
    // ==========================================
    var practiceStarted = new Date().getTime();
    try {
      const pdHsResult = fetchHubspotByJlid(data.jlid);
      const existingDocLink = pdHsResult.success ? (pdHsResult.data.practiceDocumentLink || '') : '';
      practiceDoc.url = existingDocLink;
      if (!pdHsResult.success) {
        practiceDoc = { status: 'failed', detail: 'could not read the deal from HubSpot, so the practice document was not checked', url: '' };
      } else if (!existingDocLink) {
        practiceDoc = { status: 'skipped', detail: 'the deal has no practice document link, so nothing was updated', url: '' };
      } else if (!data.newTeacher) {
        practiceDoc = { status: 'failed', detail: 'no new teacher to give access to', url: existingDocLink };
      } else {
        const pdUpdateRes = _updateExistingPracticeDocTeacher(existingDocLink, data.newTeacher);
        practiceDoc = pdUpdateRes.success
          ? { status: 'success', detail: data.newTeacher + ' now has access' + (pdUpdateRes.removed.length ? '; access removed for ' + pdUpdateRes.removed.join(', ') : '; no old teacher had access') + ' (checked after the change)', url: existingDocLink }
          : { status: 'failed', detail: pdUpdateRes.error || 'the document sharing could not be updated', url: existingDocLink };
      }
      notes.push('Practice doc: ' + practiceDoc.status.toUpperCase() + ' \u2014 ' + practiceDoc.detail);
      _timelineAdd(timeline, 'practice_doc',
        practiceDoc.status === 'success' ? 'Practice Doc Access Updated' : practiceDoc.status === 'skipped' ? 'Practice Doc Not Updated (no link)' : 'Practice Doc Access NOT Updated',
        practiceDoc.status, practiceStarted, practiceDoc.status === 'success' ? '' : practiceDoc.detail, {
        'Doc Link': existingDocLink || 'None on the deal',
        'Result': practiceDoc.detail,
        'New Teacher': data.newTeacher || '\u2014'
      });
    } catch (pde) {
      Logger.log('[sendMigrationEmail] Practice doc transfer error: ' + pde.message);
      practiceDoc = { status: 'failed', detail: pde.message, url: practiceDoc.url || '' };
      notes.push('Practice doc: FAILED \u2014 ' + pde.message);
      _timelineAdd(timeline, 'practice_doc', 'Practice Doc Access NOT Updated', 'failed', practiceStarted, pde.message, { 'Error': pde.message });
    }

    _migStopIfCancelled(data, 'the teacher emails');
    _progNow('Preparing the teacher emails');
    // ==========================================
    // 1. SEND EMAILS (TEACHERS)
    // ==========================================
    if (data.sendEmailToTeacher) {
        const teacherData = getTeacherData();
        const newTeacherInfo = teacherData.find(t => String(t.name).trim().toLowerCase() === String(data.newTeacher).trim().toLowerCase());
        
        let oldTeacherInfo = null;
        if (data.oldTeacher) {
            oldTeacherInfo = teacherData.find(t => String(t.name).trim().toLowerCase() === String(data.oldTeacher).trim().toLowerCase());
        }

        // --- A. NEW TEACHER ---
        if (!newTeacherInfo || !isValidEmail(newTeacherInfo.email)) {
            throw new Error(`New teacher email invalid: ${data.newTeacher}`);
        }

        // Enrich with HubSpot learner data + future courses from ticket
        let hsLearnerData = {};
        let futureCourseLabels = [];
        let upskillGaps = [];
        try {
          const hsResult = fetchHubspotByJlid(data.jlid);
          if (hsResult.success) hsLearnerData = hsResult.data;
        } catch(he) { Logger.log('[sendMigrationEmail] HS enrich failed: ' + he.message); }
        try {
          const tcResult = fetchLatestMigrationTicket(data.jlid);
          if (tcResult.found) {
            const rp = tcResult.rawProperties || {};
            const _isNa = function(v) { var s = String(v||'').trim().toLowerCase(); return !s||s==='na'||s==='n/a'||s==='not applicable'||s==='-'; };
            const isCCTC = (data.reasonOfMigration || '').toLowerCase().indexOf('course change') !== -1; // covers CCTC + "Course change after PRM"
            // Non-CCTC: current course counts too (4 total); CCTC: current is being replaced, skip it
            if (!isCCTC && data.course && !_isNa(data.course)) futureCourseLabels.push(data.course);
            [rp.future_course_1, rp.future_course_2, rp.future_course_3].forEach(function(raw) {
              if (!raw || _isNa(raw)) return;
              try { futureCourseLabels.push(getCourseLabel(raw) || raw); } catch(e) { futureCourseLabels.push(raw); }
            });
            // Check upskill gaps for TP Manager email
            const loadResult = getTeacherSpecificLoad(data.newTeacher, true);
            const teacherCourses = (loadResult && loadResult.success) ? (loadResult.courses || []) : [];
            const upskilledNames = teacherCourses.map(c => normalizeCourseNameForMatch(c.course || ''));
            futureCourseLabels.forEach(function(label) {
              if (upskilledNames.indexOf(normalizeCourseNameForMatch(label)) === -1) upskillGaps.push(label);
            });
          }
        } catch(te) { Logger.log('[sendMigrationEmail] Ticket enrich failed: ' + te.message); }

        const enrichedData = Object.assign({}, data, {
          learnerHealth:           hsLearnerData.learnerHealth || '',
          learnerHealthReasonCode: hsLearnerData.learnerHealthReasonCode || '',
          currentSubscriptionTakenClasses: hsLearnerData.currentSubscriptionTakenClasses || '',
          moduleStartDate:         hsLearnerData.moduleStartDate || '',
          totalClassesJourney:     hsLearnerData.totalClassesJourney || '',
          practiceDocumentLink:    hsLearnerData.practiceDocumentLink || '',
          age:                     hsLearnerData.age || data.age || '',
          futureCourses:           futureCourseLabels,
          // Enrich sessions with CET conversion
          classSessions: _enrichSessionsWithCET(data.classSessions || [], data.manualTimezone || data.timezone || '')
        });

        const finalClsEmailForCC = findClsEmailByManagerName(data.clsManager);

        let newTeacherResult;
        try {
          newTeacherResult = _timelineStep(timeline, 'teacher_email', 'Teacher Email Sent', function() {
            return sendTrackedEmail({
              to: newTeacherInfo.email,
              cc: finalClsEmailForCC,
              subject: `Migration Notice - ${data.learner} Assigned`,
              htmlBody: getNewTeacherEmailHTML(enrichedData, data.newTeacherComments || ''),
              jlid: data.jlid,
              attachments: attachments
            });
          });
        } catch (nte) { _dlv('Email', newTeacherInfo.email, 'failed', nte.message, 'New teacher (' + data.newTeacher + ')'); throw nte; }
        _dlv('Email', newTeacherInfo.email, 'sent', '', 'New teacher (' + data.newTeacher + ')');
        timeline[timeline.length - 1].meta = {
          'To': newTeacherInfo.email,
          'Teacher': data.newTeacher || '—',
          'CC': finalClsEmailForCC || 'None',
          'Tracking ID': newTeacherResult.trackingId || '—'
        };
        notes.push(`Teacher Email Sent (TID: ${newTeacherResult.trackingId})`);

        // --- TP MANAGER UPSKILLING GAP EMAIL + HUBSPOT TASK ---
        if (upskillGaps.length > 0) {
          const tpEmail = newTeacherInfo.tpManagerEmail || '';
          // Email
          try {
            if (tpEmail && isValidEmail(tpEmail)) {
              sendTrackedEmail({
                to: tpEmail,
                cc: finalClsEmailForCC,
                subject: `Upskilling Required — ${data.newTeacher} assigned to ${data.learner}`,
                htmlBody: getTPUpskillEmailHTML(enrichedData, upskillGaps),
                jlid: data.jlid
              });
              notes.push(`TP Upskilling Email Sent to ${tpEmail}`);
            } else {
              notes.push('TP Upskilling Email Skipped — no TP Manager email found.');
            }
          } catch(tpe) {
            Logger.log('[sendMigrationEmail] TP upskill email failed: ' + tpe.message);
            notes.push('TP Upskilling Email Failed: ' + tpe.message);
          }
          // HubSpot Task
          try {
            const dealId = hsLearnerData.dealId || '';
            // Resolve TP Manager HubSpot owner ID by the teacher's manager name
            const tpManagerName  = newTeacherInfo.manager || '';
            const tpManagerHsId  = getHubSpotOwnerIdByName(tpManagerName) || '';
            Logger.log('[sendMigrationEmail] TP Manager: ' + tpManagerName + ' → HsId: ' + tpManagerHsId);
            createUpskillTaskOnHubSpot(
              data.jlid,
              data.newTeacher,
              data.learner,
              tpManagerHsId,
              upskillGaps,
              dealId,
              data.course || ''
            );
            notes.push('HubSpot Upskill Task Created for TP Manager: ' + (tpManagerName || 'unknown'));
          } catch(hte) {
            Logger.log('[sendMigrationEmail] HubSpot task failed: ' + hte.message);
            notes.push('HubSpot Upskill Task Failed: ' + hte.message);
          }
        }
        
        _migStopIfCancelled(data, 'the old teacher email');
        // --- B. OLD TEACHER (Moved Here to ensure it runs) ---
        if (oldTeacherInfo && isValidEmail(oldTeacherInfo.email)) {
           try {
             _timelineStep(timeline, 'old_teacher_email', 'Old Teacher Email Sent', function() {
               return sendTrackedEmail({
                to: oldTeacherInfo.email,
                cc: finalClsEmailForCC,
                subject: `${data.learner} - Migration`,
                htmlBody: getOldTeacherEmailHTML(Object.assign({}, data, { classSessions: _enrichSessionsWithCET(data.classSessions || [], data.manualTimezone || data.timezone || '') }), ''),
                jlid: data.jlid
              });
            });
            timeline[timeline.length - 1].meta = {
              'To': oldTeacherInfo.email,
              'Teacher': data.oldTeacher || '—',
              'CC': finalClsEmailForCC || 'None'
            };
            notes.push("Old Teacher Email Sent.");
            _dlv('Email', oldTeacherInfo.email, 'sent', '', 'Old teacher (' + data.oldTeacher + ')');
           } catch(e) {
             Logger.log("Old Teacher Email Failed: " + e.message);
             notes.push("Old Teacher Email Failed.");
             _dlv('Email', oldTeacherInfo.email, 'failed', e.message, 'Old teacher (' + data.oldTeacher + ')');
           }
        } else if (data.oldTeacher) {
           notes.push("Old Teacher Email Skipped (Invalid Email/Not Found).");
           _timelineAdd(timeline, 'old_teacher_email', 'Old Teacher Email Skipped', 'skipped', new Date().getTime(), 'Invalid email or teacher not found');
        }
    } else {
        notes.push("Teacher Email Skipped.");
        _timelineAdd(timeline, 'teacher_email', 'Teacher Email Skipped', 'skipped', new Date().getTime(), 'Checkbox unchecked');
    }

    // Safety Pause
    if (data.sendEmailToTeacher && data.sendWhatsappToParent) {
       Utilities.sleep(2000); 
    }

    _migStopIfCancelled(data, 'the parent WhatsApp');
    _progNow('Sending the parent WhatsApp');
    // ==========================================
    // 2. WATI WHATSAPP
    // ==========================================
    let watiErrorMessage = '';
    let watiParentEmail  = '';
    let watiSentCount    = 0;

    if (data.sendWhatsappToParent) {
      var whatsappStarted = new Date().getTime();
      try {
        // SAFE HUBSPOT FETCH
        let hsData = {};
        try {
           const hubspotResult = fetchHubspotByJlid(data.jlid);
           if (hubspotResult.success) {
               hsData = hubspotResult.data;
               watiParentEmail = hsData.parentEmail || '';
           } else {
               Logger.log("HubSpot Warning: " + hubspotResult.message);
           }
        } catch (hsError) {
           Logger.log("HubSpot Critical Failure: " + hsError.message);
        }

        let templateId = data.watiTemplateName;
        if (!templateId) {
            const templates = getTemplatesForReason(data.reasonOfMigration);
            templateId = (templates && templates.length > 0) ? templates[0].id : "migration_generic_update";
        }

        const watiParameters = getWatiParameters(templateId, data, hsData);
        const logDetail = watiParameters.map(p => `${p.name}: ${p.value}`).join(' | ');

        // Determine target phones: use explicitly selected list or fall back to auto-fetch
        let targetPhones = [];
        if (data.watiPhoneTargets && data.watiPhoneTargets.length > 0) {
          // User explicitly selected contacts from the picker
          targetPhones = data.watiPhoneTargets.filter(Boolean);
        } else if (data.manualPhone) {
          targetPhones = [data.manualPhone];
        } else if (data.noPhoneFallback) {
          throw new Error("No WhatsApp number to send to.");
        } else {
          // Auto-fetch best number
          const phone = hsData.parentContact;
          if (!phone) throw new Error("Parent phone number missing in HubSpot. No manual override provided.");
          targetPhones = [phone];
        }

        // Send to each selected target
        const failedTargets = [];
        targetPhones.forEach(function(phone) {
          try {
            const watiRes = sendWatiTemplate(phone, templateId, watiParameters, '');
            if (watiRes.success) {
              watiSentCount++;
              notes.push(`WATI Sent → ${phone} (${templateId})`);
              _dlv('WhatsApp', phone, 'sent', '', 'Parent');
            } else {
              failedTargets.push({ phone, reason: watiRes.message });
              notes.push(`WATI Failed → ${phone}: ${watiRes.message}`);
              _dlv('WhatsApp', phone, 'failed', watiRes.message, 'Parent');
            }
          } catch(we) {
            failedTargets.push({ phone, reason: we.message });
            notes.push(`WATI Error → ${phone}: ${we.message}`);
            _dlv('WhatsApp', phone, 'failed', we.message, 'Parent');
          }
        });

        var _waMeta = { 'Template': templateId || '—', 'Phone(s)': targetPhones.join(', ') || '—', 'Sent': String(watiSentCount) };
        if (failedTargets.length > 0 && watiSentCount === 0) {
          watiSuccess = false;
          watiErrorMessage = failedTargets.map(f => f.phone + ': ' + f.reason).join('; ');
          _waMeta['Failed'] = failedTargets.map(f => f.phone).join(', ');
          _timelineAdd(timeline, 'parent_whatsapp', 'Parent WhatsApp Failed', 'failed', whatsappStarted, watiErrorMessage, _waMeta);
        } else if (failedTargets.length > 0) {
          // Partial — some sent, some failed
          notes.push(`WATI Partial: ${failedTargets.length} of ${targetPhones.length} failed`);
          _waMeta['Failed'] = failedTargets.map(f => f.phone).join(', ');
          _timelineAdd(timeline, 'parent_whatsapp', 'Parent WhatsApp Sent', 'success', whatsappStarted, `${watiSentCount} sent, ${failedTargets.length} failed`, _waMeta);
        } else {
          notes.push(`WATI OK → all ${watiSentCount} sent [DATA: ${logDetail}]`);
        }

        if (!timeline.some(function(step) { return step.key === 'parent_whatsapp'; })) {
          _timelineAdd(timeline, 'parent_whatsapp', 'Parent WhatsApp Sent', 'success', whatsappStarted, `${watiSentCount} recipient(s)`, _waMeta);
        }

      } catch(e) {
        watiSuccess = false;
        watiErrorMessage = e.message.substring(0, 200);
        if (!deliveries.some(function(d) { return d.channel === 'WhatsApp'; })) _dlv('WhatsApp', '(no number reached)', 'failed', watiErrorMessage, 'Parent');
        Logger.log("WATI Block Error: " + e.message);
        notes.push("WATI Error: " + watiErrorMessage);
        _timelineAdd(timeline, 'parent_whatsapp', 'Parent WhatsApp Failed', 'failed', whatsappStarted, watiErrorMessage, { 'Error': watiErrorMessage });
      }
    } else {
        notes.push("WhatsApp Skipped.");
        _timelineAdd(timeline, 'parent_whatsapp', 'Parent WhatsApp Skipped', 'skipped', new Date().getTime(), 'Checkbox unchecked', { 'Reason': 'Checkbox unchecked' });
    }

    _migStopIfCancelled(data, 'the parent email');
    _progNow('Emailing the parent');
    // ==========================================
    // 2b. ADDITIONAL EMAIL TO PARENT (tick) — useful while WhatsApp is down
    // ==========================================
    if (data.sendEmailToParentAlso) {
      var parentEmailStarted = new Date().getTime();
      try {
        var emailRes = sendMigrationParentFallbackEmail(data.jlid, data, data.performedBy, data.parentEmailTargets || []);
        (emailRes.sentTo || data.parentEmailTargets || []).forEach(function(addr) {
          _dlv('Email', addr, emailRes.success ? 'sent' : 'failed', emailRes.success ? '' : (emailRes.message || ''), 'Parent');
        });
        if (!emailRes.success && !(emailRes.sentTo || data.parentEmailTargets || []).length) _dlv('Email', '(no parent email found)', 'failed', emailRes.message || '', 'Parent');
        if (emailRes.success) {
          notes.push('Parent Email Sent (TID: ' + emailRes.trackingId + ')');
          _timelineAdd(timeline, 'parent_email', 'Parent Email Sent', 'success', parentEmailStarted, '', {
            'To': (data.parentEmailTargets || []).join(', ') || '—',
            'Tracking ID': emailRes.trackingId || '—'
          });
        } else {
          notes.push('Parent Email Skipped: ' + emailRes.message);
          _timelineAdd(timeline, 'parent_email', 'Parent Email Skipped', 'skipped', parentEmailStarted, emailRes.message, { 'Reason': emailRes.message });
        }
      } catch(pe) {
        Logger.log('[sendMigrationEmail] Parent email failed: ' + pe.message);
        notes.push('Parent Email Failed: ' + pe.message);
        (data.parentEmailTargets || []).forEach(function(addr) { _dlv('Email', addr, 'failed', pe.message, 'Parent'); });
        _timelineAdd(timeline, 'parent_email', 'Parent Email Failed', 'failed', parentEmailStarted, pe.message, { 'Error': pe.message });
      }
    }

    // ── The new teacher's planned leave: tell the parent which class(es) are cancelled and ask for make-up preferences ──
    var jgTaskDone = false;
    if (data.leaveNotices && data.leaveNotices.length) {
      var leaveStarted = new Date().getTime();
      try {
        var leaveParent = data.parentName || '', leaveDeal = data._dealId || '';
        if (!leaveParent || !leaveDeal) { try { var hsLv = fetchHubspotByJlid(data.jlid); if (hsLv && hsLv.success) { leaveParent = leaveParent || hsLv.data.parentName || ''; leaveDeal = leaveDeal || hsLv.data.dealId || ''; } } catch (pl) {} }
        var lnRes = sendLeaveNotice({
          jlid: data.jlid, learner: data.learner, parentName: leaveParent, teacher: data.newTeacher, labels: data.leaveNotices, makeupGroups: data.leaveSlots || [], mode: data.leaveMode || 'slots',
          phones: (data.watiPhoneTargets && data.watiPhoneTargets.length) ? data.watiPhoneTargets : (data.manualPhone ? [data.manualPhone] : []),
          emails: data.parentEmailTargets || []
        });
        lnRes.deliveries.forEach(function(d) { deliveries.push(d); });
        // a task for the JetGuide to check the parent's reply and arrange the make-up
        var leaveTaskId = '';
        var jg = data.jgTask || null;   // what the form showed in the task box (on/off, title, text)
        var jgOn = jg ? !!jg.on : data.leaveTask !== false;
        if (jgOn) {
          var tk = createMakeupTask({ subject: jg && jg.subject, body: jg && jg.body, dueDays: jg && jg.dueDays, priority: jg && jg.priority, jlid: data.jlid, learner: data.learner, parentName: leaveParent, teacher: data.newTeacher, labels: data.leaveNotices, makeupText: lnRes.makeupText, dealId: leaveDeal, jetGuide: data.jetGuide || '', noAvailability: !!data.leaveNoAvail });
          leaveTaskId = tk.taskId || '';
          jgTaskDone = true;
          notes.push('JetGuide make-up task: ' + tk.message);
          _timelineAdd(timeline, 'leave_task', 'JetGuide task to arrange the make-up', tk.ok && tk.owner ? 'success' : 'failed', leaveStarted, tk.ok && tk.owner ? '' : tk.message, { 'Result': tk.message });
        }
        // remember what each parent was offered, so a tap on a button can be matched to this learner and the JetGuide's task
        try {
          if (lnRes.sentPhones && lnRes.sentPhones.length && lnRes.kind !== 'none') saveLeaveOffers({ jlid: data.jlid, learner: data.learner, teacher: data.newTeacher, phones: lnRes.sentPhones, classLabel: lnRes.classLabel, slots: lnRes.slots, kind: lnRes.kind,
            taskId: leaveTaskId, dealId: leaveDeal, jetGuide: data.jetGuide || '', parentName: leaveParent });
        } catch (loe) { Logger.log('[sendMigrationEmail] leave offer not saved: ' + loe.message); }
        var lnBad = lnRes.deliveries.filter(function(d) { return d.status !== 'sent'; }).length;
        notes.push('Leave notice (' + data.leaveNotices.join('; ') + '): ' + (lnRes.deliveries.length - lnBad) + ' of ' + lnRes.deliveries.length + ' sent');
        _timelineAdd(timeline, 'leave_notice', 'Parent told about the class(es) cancelled for leave', lnRes.deliveries.length && !lnBad ? 'success' : 'failed', leaveStarted,
          lnRes.deliveries.length ? (lnBad ? lnBad + ' not sent' : '') : 'No parent contact to send to', { 'Classes': data.leaveNotices.join('; '), 'Sent': (lnRes.deliveries.length - lnBad) + ' of ' + lnRes.deliveries.length });
      } catch (lne) {
        Logger.log('[sendMigrationEmail] leave notice failed: ' + lne.message);
        notes.push('Leave notice FAILED: ' + lne.message);
        _timelineAdd(timeline, 'leave_notice', 'Parent told about the class(es) cancelled for leave', 'failed', leaveStarted, lne.message, { 'Error': lne.message });
      }
    }

    // ── A JetGuide task the person asked for in the form's task box, when there was no leave notice to attach it to ──
    if (!jgTaskDone && data.jgTask && data.jgTask.on) {
      var jgStarted = new Date().getTime();
      try {
        var jgRes = createJetGuideTask({ jlid: data.jlid, jetGuide: data.jetGuide || '', subject: data.jgTask.subject, body: data.jgTask.body, dueDays: data.jgTask.dueDays, priority: data.jgTask.priority, performedBy: data.performedBy });
        notes.push('JetGuide task: ' + jgRes.message);
        _timelineAdd(timeline, 'jg_task', 'JetGuide task created', jgRes.success && jgRes.owner ? 'success' : 'failed', jgStarted, jgRes.success && jgRes.owner ? '' : jgRes.message, { 'Result': jgRes.message });
      } catch (jge) {
        Logger.log('[sendMigrationEmail] JetGuide task failed: ' + jge.message);
        notes.push('JetGuide task FAILED: ' + jge.message);
        _timelineAdd(timeline, 'jg_task', 'JetGuide task created', 'failed', jgStarted, jge.message, { 'Error': jge.message });
      }
    }

    // --- STATUS CHECK ---
    if (watiSuccess) {
        finalStatus = 'Success';
    } else {
        finalStatus = 'Partial Success';
    }

    _migStopIfCancelled(data, 'the upskilling note');
    // ── Write upskill note to HubSpot ticket ──────────────────────────────────
    try {
      checkAndWriteUpskillNote(data.jlid, data.newTeacher, data.confirmedFutureCourses || [], data.course || '', data.reasonOfMigration || '', data._ticketId || '');
    } catch(upErr) {
      Logger.log('[sendMigrationEmail] Upskill note failed: ' + upErr.message);
    }

    _migStopIfCancelled(data, 'the HubSpot deal update');
    _progNow('Updating the HubSpot deal');
    // ── Update deal properties: current_teacher, previous_teachers, migration_request_count ──
    // Attrition note is written inside updateMigrationDealProperties reusing the same dealId fetch.
    var _ATTRITION_REASONS = ['attrition', 'teacher on leave', 'maternity', 'higher studies', 'leave'];
    var _reason = String(data.reasonOfMigration || '').toLowerCase();
    var _isAttrition = _ATTRITION_REASONS.some(function(r) { return _reason.indexOf(r) !== -1; });
    var _attrNoteBody = _isAttrition
      ? '2 Classes Reason Attrition "' + (data.oldTeacher || 'Unknown') + '"'
      : null;
    try {
      var dealPropStart = new Date().getTime();
      var dealPropRes = updateMigrationDealProperties(data.jlid, data.oldTeacher || '', data.newTeacher || '', _attrNoteBody, data.classSessions || [], data.course || '');
      if (_attrNoteBody) {
        notes.push(dealPropRes.noteWritten ? 'Attrition note added to deal' : 'Attrition note NOT added to deal — check HubSpot note API log');
      }
      notes.push('Deal schedule/course sync: ' + ((dealPropRes.syncLog && dealPropRes.syncLog.length) ? dealPropRes.syncLog.join('; ') : 'already matched'));
      if (dealPropRes.success) {
        notes.push('Deal props updated: current_teacher, previous_teachers, migration_request_count');
        _timelineAdd(timeline, 'deal_props', 'Deal Properties Updated', 'success', dealPropStart, '', {
          'current_teacher': data.newTeacher || '—',
          'previous_teacher': data.oldTeacher || '—',
          'migration_request_count': 'Incremented by 1'
        });
      } else {
        notes.push('Deal props update failed: ' + dealPropRes.message);
        _timelineAdd(timeline, 'deal_props', 'Deal Properties Update Failed', 'failed', dealPropStart, dealPropRes.message, {
          'Error': dealPropRes.message,
          'Attempted current_teacher': data.newTeacher || '—'
        });
      }
    } catch(dpErr) {
      Logger.log('[sendMigrationEmail] Deal props update error: ' + dpErr.message);
      notes.push('Deal props update error: ' + dpErr.message);
    }

    _migStopIfCancelled(data, 'the certificate');
    _progNow('Certificate and records');
    // ── Send course completion certificate to parent ───────────────────────────
    if (data.sendCertificate && data.course) {
      var certificateStarted = new Date().getTime();
      try {
        // Fetch parent email if not already in data
        let certParentEmail = data.parentEmail || watiParentEmail || '';
        let certParentName  = data.parentName  || '';
        if (!certParentEmail) {
          try {
            const hsRes = fetchHubspotByJlid(data.jlid);
            if (hsRes.success) {
              certParentEmail = hsRes.data.parentEmail  || '';
              certParentName  = hsRes.data.parentName   || '';
            }
          } catch(hse) {}
        }

        if (certParentEmail) {
          const certResult = sendCourseCertificateEmail(
            data.jlid, data.learner,
            data.completedCourseForCert || data.course,  // always old (completed) course, not new
            certParentEmail, certParentName,
            data.performedBy || ''
          );

          if (certResult.success && certResult.skipped) {
            notes.push('Certificate Skipped — ' + certResult.message);
            _timelineAdd(timeline, 'certificate', 'Certificate Already Sent — Skipped', 'success', certificateStarted, certResult.message);
          } else if (certResult.success) {
            notes.push('Certificate Sent to ' + certParentEmail);
            _timelineAdd(timeline, 'certificate', 'Certificate Sent', 'success', certificateStarted, certParentEmail);

            // ── HubSpot note: certificate sent ─────────────────────────────
            try {
              const tcRes = fetchLatestMigrationTicket(data.jlid);
              if (tcRes.found && tcRes.ticketId) {
                const driveUrl = certResult.driveUrl ? '\nDrive URL: ' + certResult.driveUrl : '';
                const noteText = 'Certificate Sent\n'
                  + '--------------------\n'
                  + 'Learner : ' + data.learner + '\n'
                  + 'Course  : ' + data.course + '\n'
                  + 'Emailed : ' + certParentEmail + '\n'
                  + 'Sent by : ' + (data.performedBy || 'CLS') + '\n'
                  + 'Date    : ' + new Date().toDateString()
                  + driveUrl;
                addNoteToHubSpotTicket(tcRes.ticketId, noteText);
                Logger.log('[sendMigrationEmail] HubSpot cert note written to ticket ' + tcRes.ticketId);
              } else {
                Logger.log('[sendMigrationEmail] No ticket found for JLID ' + data.jlid + ' — cert note skipped');
              }
            } catch(nte) {
              Logger.log('[sendMigrationEmail] Cert HubSpot note failed: ' + nte.message);
            }
          } else {
            notes.push('Certificate Failed: ' + certResult.message);
            _timelineAdd(timeline, 'certificate', 'Certificate Failed', 'failed', certificateStarted, certResult.message);
          }
        } else {
          notes.push('Certificate Skipped — no parent email found.');
        }
      } catch(certErr) {
        Logger.log('[sendMigrationEmail] Certificate block error: ' + certErr.message);
        notes.push('Certificate Error: ' + certErr.message);
        _timelineAdd(timeline, 'certificate', 'Certificate Failed', 'failed', certificateStarted, certErr.message);
      }
    }

    _finishDeliveries();
    var ticketClose = data.closeTicket ? _migCloseTicketAfter(data, timeline) : null;
    if (watiSuccess) {
        return { success: true, message: 'Migration process completed successfully.', watiError: false, timeline: timeline, deliveries: deliveries, practiceDoc: practiceDoc, ticketClose: ticketClose };
    } else {
        return {
          success: true,
          message: 'Emails sent. WhatsApp message failed — see details below.',
          watiError: true,
          watiErrorMessage: watiErrorMessage,
          parentEmail: watiParentEmail,
          learner: data.learner || '',
          newTeacher: data.newTeacher || '',
          course: data.course || '',
          jlid: data.jlid || '',
          timeline: timeline,
          deliveries: deliveries,
          practiceDoc: practiceDoc,
          ticketClose: ticketClose
        };
    }

  } catch (error) {
    if (error && error.message === 'MIGRATION_CANCELLED') {
      var doneSteps = (timeline || []).filter(function(t) { return t && t.status === 'success'; }).map(function(t) { return t.title || t.label || t.id; }).filter(Boolean);
      finalStatus = 'Cancelled';
      notes.push('Stopped by the user before ' + (error.nextStep || 'the next step') + (doneSteps.length ? '. Already done: ' + doneSteps.join(', ') : '. Nothing had been sent yet'));
      Logger.log('[Migration] stopped by the user before ' + (error.nextStep || '?'));
      try { _finishDeliveries(); } catch (fe3) {}
      return { success: false, cancelled: true, timeline: timeline, deliveries: deliveries, practiceDoc: practiceDoc,
        message: 'Migration stopped before ' + (error.nextStep || 'the next step') + '.' + (doneSteps.length ? ' Already done: ' + doneSteps.join(', ') + '.' : ' Nothing had been sent yet.') };
    }
    Logger.log(`Error in Migration Process: ${error.message}`);
    notes.push(`Critical Error: ${error.message}`);
    try { _finishDeliveries(); } catch (fe2) {}
    return { success: false, message: `Failed: ${error.message}`, timeline: timeline, deliveries: deliveries, practiceDoc: practiceDoc };
  } finally {
    try { if (data && data._runId) CacheService.getScriptCache().remove('MIG_CANCEL_' + data._runId); } catch (ce) {}
    // Include performedBy (actual username) so Impact Score is attributed correctly
    const intervenedParts = Array.isArray(data.migrationIntervenedBy)
        ? data.migrationIntervenedBy
        : (data.migrationIntervenedBy ? [data.migrationIntervenedBy] : []);
    if (data.performedBy && intervenedParts.indexOf(data.performedBy) === -1) {
      intervenedParts.push(data.performedBy);
    }
    const intervenedStr = intervenedParts.filter(Boolean).join(', ');

    var auditStarted = new Date().getTime();
    logAction(
        'Migration Process', 
        data.jlid, 
        data.learner, 
        data.oldTeacher, 
        data.newTeacher, 
        data.course, 
        finalStatus, 
        notes.join('; '), 
        data.reasonOfMigration, 
        intervenedStr // <--- THIS WAS MISSING!
    );
    _timelineAdd(timeline, 'audit_log', 'Audit Log Updated', 'success', auditStarted, '', {
      'Performed By': data.performedBy || '—',
      'Intervened By': intervenedStr || '—',
      'Learner': data.learner || data.jlid || '—',
      'Old Teacher': data.oldTeacher || '—',
      'New Teacher': data.newTeacher || '—',
      'Reason': data.reasonOfMigration || '—'
    });
  }
}




// ─────────────────────────────────────────────────────────────────────────────
// getWatiContactsForJlid(jlid)
// Returns all phone numbers (contacts) associated with this learner's deal.
// Used by the migration form to let CLS pick which contact(s) to WhatsApp.
// ─────────────────────────────────────────────────────────────────────────────
function getWatiContactsForJlid(jlid) {
  try {
    var hsResult = fetchHubspotByJlid(jlid);
    if (!hsResult.success) return { success: false, message: hsResult.message, contacts: [], best: '', parentEmail: '' };
    var hs = hsResult.data;
    var parentEmail = hs.parentEmail || '';
    var dealId = hs.dealId || '';

    if (!dealId) {
      // No deal ID — fall back to the single phone/email on the deal
      var fallback = hs.parentContact || '';
      return {
        success: true,
        contacts: fallback ? [{ number: fallback, label: 'Deal Phone', type: 'phone' }] : [],
        best: fallback,
        parentEmail: parentEmail,
        emails: parentEmail ? [parentEmail] : []
      };
    }

    var phoneData = getPhoneNumbersForDeal(dealId);
    var contacts = (phoneData.all || []).map(function(entry) {
      // Entry format: "+91xxxx (WhatsApp)" or "+91xxxx (Mobile)" or "+91xxxx (Phone)"
      var match = String(entry).match(/^(.+?)\s*\((.+?)\)$/);
      if (match) return { number: match[1].trim(), label: match[2].trim(), type: match[2].toLowerCase() };
      return { number: String(entry).trim(), label: 'Phone', type: 'phone' };
    });

    // All emails found across associated contacts (+ deal-level parent email)
    var emailData = getEmailsForDeal(dealId);
    var emailSet = {};
    (emailData.all || []).forEach(function(e) { if (e) emailSet[e.toLowerCase()] = e.trim(); });
    if (parentEmail) emailSet[parentEmail.toLowerCase()] = parentEmail.trim();
    var emails = Object.keys(emailSet).map(function(k) { return emailSet[k]; });

    var _ex2 = getContactExclusions(jlid);
    contacts.forEach(function(c) { c.excluded = _ex2.phones.indexOf(String(c.number).replace(/\D/g, '').slice(-10)) !== -1; });
    var _exEmails = emails.filter(function(e) { return _ex2.emails.indexOf(String(e).trim().toLowerCase()) !== -1; });

    return {
      success: true,
      contacts: contacts,
      best: phoneData.best || '',
      parentEmail: parentEmail,
      emails: emails,
      excludedEmails: _exEmails
    };
  } catch(e) {
    Logger.log('[getWatiContactsForJlid] Error: ' + e.message);
    return { success: false, message: e.message, contacts: [], best: '', parentEmail: '' };
  }
}


// ─────────────────────────────────────────────────────────────────────────────
// _fetchWatiTemplateBody(templateName)
// Fetches the actual message body of a WATI template via API.
// Returns the body string with {{VariableName}} placeholders, or null on failure.
// ─────────────────────────────────────────────────────────────────────────────
function _fetchWatiTemplateBody(templateName) {
  try {
    var props = PropertiesService.getScriptProperties();
    var base  = (props.getProperty('WATI_API_ENDPOINT') || '').trim();
    var token = (props.getProperty('WATI_ACCESS_TOKEN') || '').trim();
    if (!base || !token) return null;
    if (!token.startsWith('Bearer ')) token = 'Bearer ' + token;
    if (base.endsWith('/')) base = base.slice(0, -1);

    var headers = { Authorization: token };

    // Direct lookup by name — single API call (verify name matches, WATI filter is not strict)
    var url = base + '/api/v1/getMessageTemplates?pageSize=1&templateName=' + encodeURIComponent(templateName);
    var res = monitoredFetch(url, { method: 'get', headers: headers, muteHttpExceptions: true });

    if (res.getResponseCode() === 200) {
      var data = JSON.parse(res.getContentText());
      var templates = data.messageTemplates || data.templates || data.items || data.data || [];
      if (templates.length > 0) {
        var t = templates[0];
        var returnedName = (t.elementName || t.name || '').toLowerCase();
        if (returnedName === templateName.toLowerCase()) {
          var body = t.body || t.content || null;
          if (body) return body;
        }
      }
    }

    // Fallback: paginate if direct lookup returned nothing
    var pageNumber = 1;
    while (pageNumber <= 10) {
      url = base + '/api/v1/getMessageTemplates?pageSize=200&pageNumber=' + pageNumber;
      res = monitoredFetch(url, { method: 'get', headers: headers, muteHttpExceptions: true });
      if (res.getResponseCode() !== 200) break;

      data = JSON.parse(res.getContentText());
      templates = data.messageTemplates || data.templates || data.items || data.data || [];
      if (!templates || templates.length === 0) break;

      for (var i = 0; i < templates.length; i++) {
        var t = templates[i];
        if ((t.name || t.elementName || '').toLowerCase() === templateName.toLowerCase()) {
          return t.body || t.content || null;
        }
      }

      if (templates.length < 200) break;
      pageNumber++;
    }

    return null;
  } catch(e) {
    Logger.log('[_fetchWatiTemplateBody] Error: ' + e.message);
    return null;
  }
}


// ─────────────────────────────────────────────────────────────────────────────
// _substituteWatiParams(body, params)
// Replaces {{VariableName}} and {{1}}/{{2}} positional placeholders with values.
// params = [{name, value}] array from getWatiParameters()
// ─────────────────────────────────────────────────────────────────────────────
function _substituteWatiParams(body, params) {
  var result = body;

  // Named substitution: {{Parent}}, {{Learner}}, {{new_teacher}} etc. (case-insensitive)
  params.forEach(function(p) {
    var regex = new RegExp('\\{\\{' + p.name.replace(/[.*+?^${}()|[\]\\]/g, '\\$&') + '\\}\\}', 'gi');
    result = result.replace(regex, p.value || '');
  });

  // Positional fallback: {{1}}, {{2}} ... in order of params array
  params.forEach(function(p, idx) {
    var regex = new RegExp('\\{\\{' + (idx + 1) + '\\}\\}', 'g');
    result = result.replace(regex, p.value || '');
  });

  return result;
}


// ─────────────────────────────────────────────────────────────────────────────
// sendMigrationParentFallbackEmail(jlid, migrationContext, performedBy)
// Called when WATI fails — sends parent the exact same content as the WhatsApp.
// migrationContext = full migrationData object from the form
// ─────────────────────────────────────────────────────────────────────────────
function sendMigrationParentFallbackEmail(jlid, migrationContext, performedBy, emailTargets) {
  try {
    // 1. Fetch HubSpot data for parent email + enrich params
    var hsData = {};
    var parentEmail = migrationContext.parentEmail || '';
    try {
      var hsRes = fetchHubspotByJlid(jlid);
      if (hsRes.success) {
        hsData = hsRes.data;
        if (!parentEmail || !isValidEmail(parentEmail)) parentEmail = hsData.parentEmail || '';
      }
    } catch(he) { Logger.log('[FallbackEmail] HS fetch: ' + he.message); }

    // Allow caller to override/extend recipients with explicitly picked contact emails
    var toList = (emailTargets && emailTargets.length > 0)
      ? emailTargets.filter(isValidEmail)
      : (parentEmail && isValidEmail(parentEmail) ? [parentEmail] : []);

    if (toList.length === 0) {
      return { success: false, message: 'No valid parent email found for JLID: ' + jlid };
    }
    var toAddress = toList.join(',');

    // 2. Resolve template name
    var templateId = migrationContext.watiTemplateName || '';
    if (!templateId) {
      try {
        var tpls = getTemplatesForReason(migrationContext.reasonOfMigration || '');
        templateId = (tpls && tpls.length > 0) ? tpls[0].id : 'migration_generic_update';
      } catch(e) { templateId = 'migration_generic_update'; }
    }

    // 3. Build same params WATI would have used
    var paramsList = [];
    try { paramsList = getWatiParameters(templateId, migrationContext, hsData); } catch(e) {}

    // 4. Fetch the actual template body from WATI API and substitute params
    var messageBody = null;
    try { messageBody = _fetchWatiTemplateBody(templateId); } catch(e) {}

    var learnerName = migrationContext.learner || jlid;
    var newTeacher  = migrationContext.newTeacher || '';
    var oldTeacher  = migrationContext.oldTeacher || '';
    var subject     = 'JetLearn - ' + learnerName + ' - Class Update';
    var htmlBody;

    if (messageBody) {
      // Substitute all {{params}} with real values — exact WATI content
      var filledText = _substituteWatiParams(messageBody, paramsList);
      htmlBody = getMigrationParentFallbackEmailHTML({ messageText: filledText, learnerName: learnerName });
    } else {
      // WATI API unreachable — fall back to structured summary (all key fields)
      Logger.log('[FallbackEmail] Could not fetch WATI template body, using structured fallback.');
      var paramsMap = {};
      paramsList.forEach(function(p) { paramsMap[p.name.toLowerCase()] = p.value; });
      htmlBody = getMigrationParentFallbackEmailHTML({
        messageText: null,
        learnerName:  learnerName,
        newTeacher:   paramsMap['new_teacher'] || paramsMap['teacher'] || newTeacher,
        oldTeacher:   oldTeacher,
        course:       paramsMap['course'] || paramsMap['coures_type'] || migrationContext.course || '',
        weekday:      paramsMap['weekday'] || '',
        time:         paramsMap['time'] || '',
        classLink:    paramsMap['link'] || paramsMap['meeting_link'] || migrationContext.classLink || '',
        startDate:    paramsMap['date'] || ''
      });
    }

    var sendResult = sendTrackedEmail({ to: toAddress, subject: subject, htmlBody: htmlBody, jlid: jlid });

    logAction('Migration Email Sent', jlid, learnerName, oldTeacher, newTeacher,
      migrationContext.course || '', 'Success',
      'Parent email (' + toAddress + '). TID: ' + sendResult.trackingId,
      migrationContext.reasonOfMigration || '', performedBy || '');

    return { success: true, message: 'Parent notified via email.', trackingId: sendResult.trackingId, sentTo: toList };
  } catch(e) {
    Logger.log('[sendMigrationParentFallbackEmail] Error: ' + e.message);
    return { success: false, message: e.message };
  }
}


// ─────────────────────────────────────────────────────────────────────────────
// getMigrationParentFallbackEmailHTML(ctx)
// ctx.messageText  = filled WATI template body (preferred — exact content)
// ctx.*            = structured fields used only when messageText is null
// ─────────────────────────────────────────────────────────────────────────────
// WhatsApp template text -> clean email HTML. WATI sometimes hands emoji back as U+FFFD, which showed up as "������" in the parent email:
// those are dropped (the known section lines get their icon back), links become real links, *bold* / _italic_ work, and blank lines become paragraphs.
function _waTextToHtml(text) {
  var t = String(text || '').replace(/\r\n?/g, '\n');
  t = t.replace(/[\u200B-\u200D\uFEFF]/g, '');
  // no emoji in email at all: real ones and broken ones (U+FFFD, lone surrogates) are dropped, and the line starts are tidied
  t = t.replace(/[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/g, '').replace(/[\u{1F000}-\u{1FFFF}\u{2600}-\u{27BF}\u{2B00}-\u{2BFF}\u{FE0F}\u{200D}\u{FFFD}]/gu, '').replace(/^[ \t]+/gm, '');
  t = t.replace(/^[^A-Za-z0-9\n*_]*(Class Schedule|New Teacher|New Course|Join Zoom Meeting|Meeting Link)/gim, '$1');
  t = t.replace(/�+/g, '').replace(/[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/g, '').replace(/[ \t]+\n/g, '\n');
  t = t.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
  t = t.replace(/(https?:\/\/[^\s<]+?)([.,;:!?)]*)(?=\s|$)/g, '<a href="$1" style="color:#4f46e5;font-weight:600;word-break:break-all;">$1</a>$2');
  t = t.replace(/(^|[\s(])\*([^*\n]+)\*(?=[\s).,!?:;]|$)/g, '$1<strong>$2</strong>')
       .replace(/(^|[\s(])_([^_\n]+)_(?=[\s).,!?:;]|$)/g, '$1<em>$2</em>');
  return t.split(/\n{2,}/).map(function(p) {
    p = p.trim();
    return p ? '<p style="margin:0 0 16px;font-size:15px;color:#374151;line-height:1.7;">' + p.replace(/\n/g, '<br/>') + '</p>' : '';
  }).join('');
}

function getMigrationParentFallbackEmailHTML(ctx) {
  var learner    = ctx.learnerName || 'Learner';
  var classLink  = ctx.classLink  || '';
  var newTeacher = ctx.newTeacher  || '';
  var oldTeacher = ctx.oldTeacher  || '';
  var course     = ctx.course      || '';
  var weekday    = ctx.weekday     || '';
  var time       = ctx.time        || '';
  var startDate  = ctx.startDate   || '';

  var _header = `
  <tr>
    <td style="background:linear-gradient(135deg,#1e1b5e 0%,#3d2d8e 100%);padding:0;">
      <table width="100%" cellpadding="0" cellspacing="0">
        <tr>
          <td style="padding:22px 32px 18px;">
            <div style="font-size:22px;font-weight:800;color:#ffffff;letter-spacing:-0.5px;">JetLearn</div>
            <div style="font-size:12px;color:rgba(255,255,255,0.65);margin-top:2px;letter-spacing:0.5px;">LEARNING · REIMAGINED</div>
          </td>
          <td style="padding:22px 32px 18px;text-align:right;vertical-align:middle;">
            <span style="background:rgba(255,255,255,0.15);color:#fff;font-size:11px;font-weight:600;padding:4px 10px;border-radius:20px;letter-spacing:0.3px;">Class Update</span>
          </td>
        </tr>
      </table>
    </td>
  </tr>`;

  var _footer = `
  <tr>
    <td style="background:#f8f7ff;border-top:1px solid #ede9ff;padding:20px 32px;text-align:center;">
      <p style="margin:0 0 4px;font-size:12px;color:#9ca3af;">Questions? Reply to this email or WhatsApp us anytime.</p>
      <p style="margin:0;font-size:11px;color:#c4b5fd;">© JetLearn · hello@jet-learn.com</p>
    </td>
  </tr>`;

  var _ctaBtn = classLink ? `
  <tr>
    <td style="padding:4px 32px 28px;text-align:center;">
      <a href="${classLink}" style="display:inline-block;background:linear-gradient(135deg,#1e1b5e,#3d2d8e);color:#ffffff;text-decoration:none;padding:13px 32px;border-radius:10px;font-weight:700;font-size:14px;letter-spacing:0.2px;">
        🎓 Join Class
      </a>
    </td>
  </tr>` : '';

  // ── PRIMARY PATH: exact WATI template body ───────────────────────────────
  if (ctx.messageText) {
    var bodyHtml = _waTextToHtml(ctx.messageText);

    return `<!DOCTYPE html>
<html lang="en"><head><meta charset="UTF-8"/><meta name="viewport" content="width=device-width,initial-scale=1"/>
<title>JetLearn · ${learner} · Class Update</title></head>
<body style="margin:0;padding:0;background:#f0ede8;font-family:-apple-system,BlinkMacSystemFont,'Segoe UI',Arial,sans-serif;">
<table width="100%" cellpadding="0" cellspacing="0" style="background:#f0ede8;padding:36px 16px 48px;">
<tr><td align="center">
<table width="100%" cellpadding="0" cellspacing="0" style="max-width:560px;background:#ffffff;border-radius:16px;overflow:hidden;box-shadow:0 4px 24px rgba(30,27,94,0.10);">
  ${_header}
  <tr>
    <td style="padding:32px 32px 8px;">
      ${bodyHtml}
    </td>
  </tr>
  ${_ctaBtn}
  ${_footer}
</table>
</td></tr></table>
</body></html>`;
  }

  // ── FALLBACK PATH: structured fields ─────────────────────────────────────
  var infoRows = '';
  var _row = (icon, label, val, bold) =>
    `<tr>
      <td style="padding:11px 0;border-bottom:1px solid #f3f0ff;width:36px;font-size:18px;vertical-align:middle;">${icon}</td>
      <td style="padding:11px 12px 11px 0;border-bottom:1px solid #f3f0ff;font-size:12px;color:#9ca3af;text-transform:uppercase;letter-spacing:0.5px;vertical-align:middle;width:130px;">${label}</td>
      <td style="padding:11px 0;border-bottom:1px solid #f3f0ff;font-size:14px;color:#1f2937;font-weight:${bold?'700':'500'};vertical-align:middle;">${val}</td>
    </tr>`;

  if (newTeacher) infoRows += _row('👩‍🏫', 'New Teacher', newTeacher, true);
  if (oldTeacher) infoRows += _row('🔄', 'Previous Teacher', `<span style="color:#6b7280;">${oldTeacher}</span>`, false);
  if (course)     infoRows += _row('📚', 'Course', course, false);
  if (weekday||time) infoRows += _row('📅', 'Schedule', `${weekday}${weekday&&time?' · ':''}${time}`, true);
  if (startDate)  infoRows += _row('🗓️', 'Starts From', startDate, false);
  if (classLink)  infoRows += _row('🔗', 'Class Link', `<a href="${classLink}" style="color:#4f46e5;font-weight:600;text-decoration:none;">Join Meeting →</a>`, false);

  return `<!DOCTYPE html>
<html lang="en"><head><meta charset="UTF-8"/><meta name="viewport" content="width=device-width,initial-scale=1"/>
<title>JetLearn · ${learner} · Class Update</title></head>
<body style="margin:0;padding:0;background:#f0ede8;font-family:-apple-system,BlinkMacSystemFont,'Segoe UI',Arial,sans-serif;">
<table width="100%" cellpadding="0" cellspacing="0" style="background:#f0ede8;padding:36px 16px 48px;">
<tr><td align="center">
<table width="100%" cellpadding="0" cellspacing="0" style="max-width:560px;background:#ffffff;border-radius:16px;overflow:hidden;box-shadow:0 4px 24px rgba(30,27,94,0.10);">
  ${_header}
  <tr>
    <td style="padding:28px 32px 6px;">
      <p style="margin:0 0 6px;font-size:20px;font-weight:700;color:#1e1b5e;">Class Update for ${learner}</p>
      <p style="margin:0;font-size:14px;color:#6b7280;line-height:1.6;">Here's a summary of the changes to ${learner}'s upcoming classes.</p>
    </td>
  </tr>
  <tr>
    <td style="padding:16px 32px 8px;">
      <table width="100%" cellpadding="0" cellspacing="0">${infoRows}</table>
    </td>
  </tr>
  ${_ctaBtn}
  ${_footer}
</table>
</td></tr></table>
</body></html>`;
}


function handleTrackingPixel(trackingId) {
  const transparentPngBase64 = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNkYAAAAAYAAjCB0C8AAAAASUVORK5CYII=";
  try {
    if (trackingId) {
      const sheet = getOrCreateAppDataSheet(CONFIG.APP_DATA_SHEETS.EMAIL_LOGS);
      const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
      const trackingIdCol = headers.indexOf('Tracking ID') + 1;
      const openedAtCol = headers.indexOf('Opened At') + 1;
      const statusCol = headers.indexOf('Status') + 1;

      if (trackingIdCol > 0 && openedAtCol > 0 && statusCol > 0) {
        const textFinder = sheet.createTextFinder(trackingId).matchEntireCell(true);
        const foundRange = textFinder.findNext();

        if (foundRange) {
          const row = foundRange.getRow();
          if (sheet.getRange(row, openedAtCol).isBlank()) {
            sheet.getRange(row, openedAtCol).setValue(new Date());
            const currentStatus = sheet.getRange(row, statusCol).getValue();
            if (currentStatus === 'Sent') {
              sheet.getRange(row, statusCol).setValue('Opened');
            }
          }
        }
      }
    }
  } catch (error) {
    Logger.log(`Error processing tracking pixel for ID ${trackingId}: ${error.message}`);
  }
  return ContentService.createTextOutput(Utilities.base64Decode(transparentPngBase64)).setMimeType(ContentService.MimeType.PNG);
}

function logEmail(logData) {
  try {
    const sheet = getOrCreateAppDataSheet(CONFIG.APP_DATA_SHEETS.EMAIL_LOGS);
    if (sheet.getLastRow() === 0) {
        const headers = ['Timestamp', 'Tracking ID', 'Recipient', 'Subject', 'Related JLID', 'Status', 'Sent At', 'Opened At', 'Replied At', 'HTML File URL', 'Headers (JSON)', 'Attachments (JSON)', 'Reply Content', 'Raw Payload'];
        sheet.appendRow(headers);
    }

    let htmlFileUrl = '';
    if (logData.htmlBody) {
        try {
            const now = new Date();
            const folderName = Utilities.formatDate(now, Session.getScriptTimeZone(), "yyyy-MM");
            const parentFolder = DriveApp.getFolderById(CONFIG.DRIVE_FOLDER_ID);
            let monthFolder;
            const folders = parentFolder.getFoldersByName(folderName);
            monthFolder = folders.hasNext() ? folders.next() : parentFolder.createFolder(folderName);
            
            const fileName = `email_${logData.trackingId}.html`;
            const file = monthFolder.createFile(fileName, logData.htmlBody, MimeType.HTML);
            htmlFileUrl = file.getUrl();
        } catch (e) {
            Logger.log(`Could not save email body to Drive: ${e.message}`);
            htmlFileUrl = `Error: ${e.message}`;
        }
    }

    const newRow = [
      new Date(),
      logData.trackingId || '',
      logData.recipient || '',
      logData.subject || '',
      logData.jlid || '',
      logData.status || 'Unknown',
      logData.sentAt || '',
      '', // Opened At
      '', // Replied At
      htmlFileUrl,
      logData.headers ? JSON.stringify(logData.headers) : '',
      logData.attachments ? JSON.stringify(logData.attachments.map(a => a.getName ? a.getName() : a.fileName)) : '[]',
      '', // Reply Content
      logData.rawPayload || ''
    ];
    sheet.appendRow(newRow);
  } catch (error) {
    Logger.log(`Failed to log email data. Error: ${error.message}`);
  }
}

function checkReplies() {
  Logger.log('Starting reply check job...');
  try {
    const sheet = getOrCreateAppDataSheet(CONFIG.APP_DATA_SHEETS.EMAIL_LOGS);
    const data = sheet.getDataRange().getValues();
    if (data.length < 2) return;

    const headers = data[0];
    const statusCol      = headers.indexOf('Status');
    const recipientCol   = headers.indexOf('Recipient');
    const subjectCol     = headers.indexOf('Subject');
    const sentAtCol      = headers.indexOf('Sent At');
    const timestampCol   = headers.indexOf('Timestamp');   // fallback
    const repliedAtCol   = headers.indexOf('Replied At');
    const replyContentCol = headers.indexOf('Reply Content');

    // Only check last 100 rows to avoid timeout
    const startRow = Math.max(1, data.length - 100);

    for (let i = data.length - 1; i >= startRow; i--) {
      const row = data[i];
      const currentStatus = String(row[statusCol] || '');

      if (currentStatus !== 'Sent' && currentStatus !== 'Opened') continue;

      const recipient = String(row[recipientCol] || '').trim();
      const subject   = String(row[subjectCol]   || '').trim();

      // Try 'Sent At' first, fall back to 'Timestamp'
      let sentAt = new Date(row[sentAtCol]);
      if (isNaN(sentAt.getTime())) sentAt = new Date(row[timestampCol]);
      if (isNaN(sentAt.getTime())) continue;

      if (!recipient || !subject) continue;

      // Only check emails sent in the last 30 days
      const thirtyDaysAgo = new Date();
      thirtyDaysAgo.setDate(thirtyDaysAgo.getDate() - 30);
      if (sentAt < thirtyDaysAgo) continue;

      try {
        const dateStr = Utilities.formatDate(sentAt, Session.getScriptTimeZone(), 'yyyy/MM/dd');
        const searchQuery = `subject:("${subject}") from:(${recipient}) after:${dateStr}`;
        const threads = GmailApp.search(searchQuery, 0, 1);

        if (threads.length > 0) {
          const messages = threads[0].getMessages();
          for (const message of messages) {
            const messageDate = message.getDate();
            const fromEmail   = message.getFrom();

            if (fromEmail.includes(recipient) && messageDate > sentAt) {
              sheet.getRange(i + 1, statusCol + 1).setValue('Replied');
              sheet.getRange(i + 1, repliedAtCol + 1).setValue(messageDate);
              sheet.getRange(i + 1, replyContentCol + 1).setValue(
                message.getPlainBody().substring(0, 500)
              );
              Logger.log(`Reply detected from ${recipient} for subject: ${subject}`);
              break;
            }
          }
        }
      } catch (rowError) {
        Logger.log(`Skipping row ${i} due to error: ${rowError.message}`);
        continue;
      }
    }

    Logger.log('Reply check job finished.');
  } catch (error) {
    Logger.log(`Error during reply check job: ${error.message}`);
  }
}


function getEmailActivities(params = {}) {
  Logger.log('getEmailActivities called with params: ' + JSON.stringify(params));

  try {
    const sheet = getOrCreateAppDataSheet(CONFIG.APP_DATA_SHEETS.EMAIL_LOGS);
    // Safety check for empty sheet
    if (sheet.getLastRow() < 2) {
      return { success: true, data: [], pagination: { currentPage: 1, pageSize: 25, totalItems: 0, totalPages: 0 } };
    }
    
    const allData = sheet.getDataRange().getValues();
    const headers = allData.shift(); // Remove headers
    const headerMap = headers.map(h => String(h).replace(/\s/g, '')); 

    let rows = allData;

    // Search Filter
    if (params.searchTerm) {
      const term = params.searchTerm.toLowerCase();
      rows = rows.filter(row => row.some(cell => String(cell).toLowerCase().includes(term)));
    }

    // Sort by Date (Assuming Timestamp is column 0) - Newest First
    rows.sort((a, b) => {
      // SAFE DATE PARSING
      const dateA = a[0] ? new Date(a[0]) : new Date(0); // Default to epoch if empty
      const dateB = b[0] ? new Date(b[0]) : new Date(0);
      
      // If date is invalid, treat as old
      const timeA = isNaN(dateA.getTime()) ? 0 : dateA.getTime();
      const timeB = isNaN(dateB.getTime()) ? 0 : dateB.getTime();
      
      return timeB - timeA;
    });

    // Pagination
    const page = params.page || 1;
    const pageSize = params.pageSize || 25;
    const totalItems = rows.length;
    const totalPages = Math.ceil(totalItems / pageSize);
    const startIdx = (page - 1) * pageSize;
    const paginatedRows = rows.slice(startIdx, startIdx + pageSize);

    // Map to Object and SANITIZE DATES
    const results = paginatedRows.map(row => {
      const obj = {};
      headerMap.forEach((key, index) => {
        let value = row[index];
        // CRITICAL FIX: Convert Date objects to Strings so GAS doesn't crash
        if (value instanceof Date) {
          try {
            value = value.toISOString();
          } catch(e) {
            value = 'Invalid Date';
          }
        }
        obj[key] = value;
      });
      return obj;
    });

    return {
      success: true,
      data: results,
      pagination: { currentPage: page, pageSize, totalItems, totalPages }
    };

  } catch (error) {
    Logger.log('Error in getEmailActivities: ' + error.message);
    return { success: false, message: "Server error: " + error.message };
  }
}

function getEmailLogDetails(trackingId) {
  if (!trackingId) return { success: false, message: "Invalid ID." };

  try {
    const sheet = getOrCreateAppDataSheet(CONFIG.APP_DATA_SHEETS.EMAIL_LOGS);
    const data = sheet.getDataRange().getValues();
    const headers = data[0];
    const headerMap = headers.map(h => String(h).replace(/\s/g, ''));
    
    // Find ID Column (usually 'Tracking ID' -> 'TrackingID')
    const idIndex = headerMap.indexOf('TrackingID');
    if (idIndex === -1) return { success: false, message: "Tracking ID column not found." };

    // Find Row
    const row = data.slice(1).find(r => String(r[idIndex]).trim() === String(trackingId).trim());
    
    if (!row) return { success: false, message: "Log entry not found." };

    const logObject = {};
    headerMap.forEach((key, index) => {
      let value = row[index];
      
      // CRITICAL FIX: Convert Date objects to Strings
      if (value instanceof Date) {
        value = value.toISOString();
      }
      logObject[key] = value;
    });

    // Handle HTML Content from Drive
    if (logObject['HTMLFileURL'] && String(logObject['HTMLFileURL']).includes('drive.google.com')) {
        try {
            const match = logObject['HTMLFileURL'].match(/[-\w]{25,}/);
            if (match) {
                logObject['EmailHTMLBody'] = DriveApp.getFileById(match[0]).getBlob().getDataAsString();
            }
        } catch (e) {
            logObject['EmailHTMLBody'] = "Error loading content: " + e.message;
        }
    }

    return { success: true, data: logObject };

  } catch (error) {
    Logger.log('Error in getEmailLogDetails: ' + error.message);
    return { success: false, message: error.message };
  }
}

function renderEmailPreview(emailType, formData, comments, attachmentNames) { 
  Logger.log(`renderEmailPreview called for type: ${emailType}`);
  
  try {
    // --- NEW: RENEWAL CASE ---
    if (emailType === 'Renewal') {
        const emailHtml = getRenewalEmailHTML(formData);
        const invoiceHtml = getRenewalInvoiceHTML(formData);
        
        // Combined HTML for side-by-side preview
        const combinedHtml = `
          <html>
            <head>
              <style>
                body { background-color: #eef1f5; padding: 20px; font-family: sans-serif; }
                .preview-label { background: #333; color: #fff; padding: 8px 15px; border-radius: 4px 4px 0 0; font-weight: bold; font-size: 14px; margin-top: 20px; width: fit-content; }
                .preview-card { background: white; border: 1px solid #ddd; box-shadow: 0 2px 10px rgba(0,0,0,0.1); margin-bottom: 40px; border-radius: 0 4px 4px 4px; overflow: hidden; }
              </style>
            </head>
            <body>
              <div class="preview-label"><i class="fas fa-envelope"></i> Email Body</div>
              <div class="preview-card">${emailHtml}</div>

              <div class="preview-label"><i class="fas fa-file-pdf"></i> Attached PDF Invoice</div>
              <div class="preview-card" style="padding: 20px;">
                <div style="transform: scale(0.95); transform-origin: top left; border: 1px solid #eee;">
                   ${invoiceHtml}
                </div>
              </div>
            </body>
          </html>`;
        return { success: true, html: combinedHtml, message: 'Renewal preview generated.' };
    }

    // --- EXISTING CASES (Kept exactly as they were) ---
    if (emailType === 'Invoice') {
        const validationErrors = validateInvoiceData(formData); 
        if (validationErrors.length > 0) throw new Error('Validation failed: ' + validationErrors.join(', '));
        const pricingDetailsPreview = calculateInvoicePricing(formData, true); 
        const invoiceHtml = getInvoiceHTML(formData, pricingDetailsPreview);
        return { success: true, html: invoiceHtml, message: 'Invoice preview generated.' };
    }

    let htmlBody = '';
    let previewMessage = 'Preview generated successfully.';

    if (emailType === 'Onboarding (Parent)' && formData.generateAndAttachInvoice) {
      return renderCombinedPreview(formData);
    }

    switch (emailType) {
        case 'Onboarding (Parent)':
            if (!formData.sessions) {
                try { const pricing = calculateInvoicePricing(formData, true); formData.sessions = pricing.displayTotalSessions; } catch (e) { formData.sessions = 0; }
            }
            const parentTemplate = HtmlService.createTemplateFromFile('ParentOnboardingTemplate');
            parentTemplate.data = formData; 
            htmlBody = parentTemplate.evaluate().getContent();
            break;
        case 'Minecraft Install':
            const mcTemplate = HtmlService.createTemplateFromFile('MinecraftInstallTemplate');
            mcTemplate.data = formData; mcTemplate.comments = comments;
            htmlBody = mcTemplate.evaluate().getContent();
            break;
        case 'Roblox Install':
            const rbTemplate = HtmlService.createTemplateFromFile('RobloxInstallTemplate');
            rbTemplate.data = formData; rbTemplate.comments = comments;
            htmlBody = rbTemplate.evaluate().getContent();
            break;
        default:
            throw new Error(`Unknown email type selected for preview: ${emailType}`);
    }

    let attachmentPreview = '';
    if (attachmentNames && attachmentNames.length > 0) {
        attachmentPreview = `<p style="margin-top: 20px; font-style: italic; color: #555;"><strong>Attachments:</strong> ${attachmentNames.join(', ')}</p>`;
    }
    let commentsPreview = '';
    if (comments) {
        commentsPreview = `<p style="margin-top: 10px; font-style: italic; color: #555;"><strong>Additional Comments:</strong> ${comments}</p>`;
    }

    const finalHtml = htmlBody.replace('</body>', `${commentsPreview}${attachmentPreview}</body>`);
    return { success: true, html: finalHtml, message: previewMessage };

  } catch (error) {
    Logger.log('Error in renderEmailPreview: ' + error.message);
    return { success: false, message: 'Failed to generate preview: ' + error.message };
  }
}
function getOnboardingEmailHTML(data) { 
  const template = HtmlService.createTemplateFromFile('OnboardingTemplate');
  template.data = data;
  return template.evaluate().getContent();
}

function getNewTeacherEmailHTML(data, comments) {
  const template = HtmlService.createTemplateFromFile('NewTeacherTemplate');
  template.data = data;
  template.comments = comments;
  return template.evaluate().getContent();
}

function getTPUpskillEmailHTML(data, gapCourses) {
  const template = HtmlService.createTemplateFromFile('TPUpskillTemplate');
  template.data = data;
  template.gapCourses = gapCourses;
  return template.evaluate().getContent();
}

function getOldTeacherEmailHTML(data, comments) {
  const template = HtmlService.createTemplateFromFile('OldTeacherTemplate');
  template.data = data;
  template.comments = comments;
  return template.evaluate().getContent();
}

// Tidy values for the parent onboarding email so no row is ever blank, "undefined" or a dead link.
function _poEsc(v) { return String(v == null ? '' : v).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;'); }
function _poLongDate(v) {
  if (!v) return '';
  var d = null, str = String(v).trim();
  var m = str.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
  if (m) d = new Date(Date.UTC(+m[1], +m[2] - 1, +m[3]));
  else if ((m = str.match(/^(\d{1,2})[\/\-.](\d{1,2})[\/\-.](\d{4})$/))) d = new Date(Date.UTC(+m[3], +m[2] - 1, +m[1]));
  else if (v instanceof Date) d = new Date(Date.UTC(v.getFullYear(), v.getMonth(), v.getDate()));
  else { var t = new Date(str); if (!isNaN(t.getTime())) d = new Date(Date.UTC(t.getFullYear(), t.getMonth(), t.getDate())); }
  if (!d || isNaN(d.getTime())) return str;
  var MON = ['January','February','March','April','May','June','July','August','September','October','November','December'];
  return d.getUTCDate() + ' ' + MON[d.getUTCMonth()] + ' ' + d.getUTCFullYear();
}
function _parentOnboardingView(data) {
  data = data || {};
  var n = Number(String(data.sessions == null ? '' : data.sessions).replace(/[^\d.]/g, ''));
  var sessionsText = (n > 0) ? (Math.round(n) + ' classes')
    : (data.sessions && !/^(undefined|null|nan|0)$/i.test(String(data.sessions).trim()) ? String(data.sessions) : 'As per your plan');
  var age = String(data.age == null ? '' : data.age).trim();
  var ageText = /^\d+(\.\d+)?$/.test(age) ? (age + ' years') : age;
  var slots = String(data.classTimings || '').split(/;|\n/).map(function(x) { return x.trim(); }).filter(Boolean);
  var timingsHtml = slots.length ? slots.map(_poEsc).join('<br>') : 'To be scheduled';
  var zoom = String(data.zoomLink || '').trim();
  var prac = String(data.practiceDocumentLink || '').trim();
  return {
    teacher: String(data.teacherName || '').trim() || 'To be confirmed',
    course: String(data.course || '').trim() || 'As per your plan',
    sessionsText: sessionsText,
    ageText: ageText,
    startDate: _poLongDate(data.startDate || data.startingDate) || 'To be confirmed',
    endDate: _poLongDate(data.endDate),
    timingsHtml: timingsHtml,
    firstSlot: slots.length ? slots[0] : 'Your first class',
    progressText: (n > 0) ? ('0 of ' + Math.round(n) + ' classes completed. Your journey starts here') : 'Your journey starts here',
    zoomLink: /^https?:\/\//i.test(zoom) ? zoom : '',
    practiceLink: /^https?:\/\//i.test(prac) ? prac : '',
    zoomCellHtml: /^https?:\/\//i.test(zoom)
      ? '<a href="' + _poEsc(zoom) + '" style="color: #f7d317; text-decoration: none; font-weight: 600;" class="dark-mode-yellow-link">Join Class</a>'
      : '<span style="color: #666666;" class="dark-mode-light-text">Shared before your first class</span>',
    practiceCellHtml: /^https?:\/\//i.test(prac)
      ? '<a href="' + _poEsc(prac) + '" style="color: #f7d317; text-decoration: none; font-weight: 600;" class="dark-mode-yellow-link">Download</a>'
      : '<span style="color: #666666;" class="dark-mode-light-text">Shared by your teacher</span>',
    joinBtnHtml: /^https?:\/\//i.test(zoom)
      ? '<a href="' + _poEsc(zoom) + '" style="display: block; padding: 11px 0; font-size: 14px; font-weight: 800; color: #000000; text-decoration: none;">Join Class</a>'
      : '<span style="display: block; padding: 11px 0;">Join Class</span>',
    invoiceAttached: data.generateAndAttachInvoice === true || data.generateAndAttachInvoice === 'true',
    jetGuide: String(data.jetGuideName || '').trim() || 'Team'
  };
}

function getParentOnboardingEmailHTML(data) {
  const template = HtmlService.createTemplateFromFile('ParentOnboardingTemplate');
  template.data = data;
  template.v = _parentOnboardingView(data);
  return template.evaluate().getContent();
}

function getKitAddressReminderEmailHTML(data) {
  const template = HtmlService.createTemplateFromFile('KitAddressReminderTemplate');
  template.data = data;
  return template.evaluate().getContent();
}

// Sends the branded address-reminder email to a parent who hasn't replied to
// the WhatsApp address-request link. Called from checkKitAddressNudges()
// (KitTrackingService.js) at the email-nudge stage of the tiered cadence.
// kitRow.parentEmail may be a single string OR an array of emails — sends to
// every valid, de-duped address on the deal (both guardians, additional
// emails, etc.) in one call via a comma-separated 'to' list.
// `urgency` ('normal' | 'urgent', default 'normal') swaps in a stronger
// subject/intro for manual follow-ups sent later in the cadence — no new
// WATI template needed for this since it's our own HTML email, unlike the
// WhatsApp side which stays on the already-approved template (see
// sendKitAddressManualReminder for why we didn't invent a new WATI template).
function sendKitAddressReminderEmail(kitRow, urgency) {
  try {
    var rawEmails = kitRow && kitRow.parentEmail;
    var emailList = (Array.isArray(rawEmails) ? rawEmails : [rawEmails])
      .filter(function(e) { return e && isValidEmail(e); })
      .filter(function(e, i, arr) { return arr.indexOf(e) === i; }); // de-dupe

    if (emailList.length === 0) {
      Logger.log('[KitAddrReminder] No valid parent email for ' + (kitRow && kitRow.jlid));
      return { success: false, message: 'No valid parent email.' };
    }
    var linkRes = getAddressFormLink(kitRow.jlid, kitRow.learnerName);
    var addressLink = (linkRes && linkRes.success) ? linkRes.url : '';
    if (!addressLink) return { success: false, message: 'Could not build address link.' };

    var isUrgent = urgency === 'urgent';
    var htmlBody = getKitAddressReminderEmailHTML({
      parentName: kitRow.parentName,
      learnerName: kitRow.learnerName,
      kitName: kitRow.kitName,
      addressLink: addressLink,
      urgent: isUrgent
    });

    var subject = isUrgent
      ? '⏳ Still need ' + (kitRow.learnerName || "your child") + "'s delivery address — please confirm today"
      : 'Quick favor — confirm ' + (kitRow.learnerName || 'your child') + "'s kit delivery address";

    var result = sendTrackedEmail({
      to: emailList.join(','),
      subject: subject,
      htmlBody: htmlBody,
      jlid: kitRow.jlid
    });
    Logger.log('[KitAddrReminder] Reminder email (' + (urgency||'normal') + ') sent to ' + emailList.join(',') + ' for ' + kitRow.jlid);
    return { success: true, trackingId: result.trackingId };
  } catch(e) {
    Logger.log('[KitAddrReminder] sendKitAddressReminderEmail ERROR: ' + e.message);
    return { success: false, message: e.message };
  }
}

function getKitTrackingLinkEmailHTML(data) {
  const template = HtmlService.createTemplateFromFile('KitTrackingLinkTemplate');
  template.data = data;
  return template.evaluate().getContent();
}

// Sends the branded "track your kit" email — same multi-recipient pattern as
// sendKitAddressReminderEmail (kitRow.parentEmail may be a single string or
// an array; sends one email to every valid, de-duped address).
function sendKitTrackingLinkEmail(kitRow) {
  try {
    var rawEmails = kitRow && kitRow.parentEmail;
    var emailList = (Array.isArray(rawEmails) ? rawEmails : [rawEmails])
      .filter(function(e) { return e && isValidEmail(e); })
      .filter(function(e, i, arr) { return arr.indexOf(e) === i; });

    if (emailList.length === 0) {
      Logger.log('[KitTrackLink] No valid parent email for ' + (kitRow && kitRow.jlid));
      return { success: false, message: 'No valid parent email.' };
    }

    var htmlBody = getKitTrackingLinkEmailHTML({
      parentName: kitRow.parentName,
      learnerName: kitRow.learnerName,
      kitName: kitRow.kitName,
      trackLink: kitRow.trackLink
    });

    var result = sendTrackedEmail({
      to: emailList.join(','),
      subject: 'Track ' + (kitRow.learnerName || "your child") + "'s kit delivery",
      htmlBody: htmlBody,
      jlid: kitRow.jlid
    });
    Logger.log('[KitTrackLink] Tracking email sent to ' + emailList.join(',') + ' for ' + kitRow.jlid);
    return { success: true, trackingId: result.trackingId };
  } catch(e) {
    Logger.log('[KitTrackLink] sendKitTrackingLinkEmail ERROR: ' + e.message);
    return { success: false, message: e.message };
  }
}

function getMinecraftInstallEmailHTML(data, comments) {
  const template = HtmlService.createTemplateFromFile('MinecraftInstallTemplate');
  template.data = data;
  template.comments = comments;
  return template.evaluate().getContent();
}

function getRobloxInstallEmailHTML(data, comments) {
  const template = HtmlService.createTemplateFromFile('RobloxInstallTemplate');
  template.data = data;
  template.comments = comments;
  return template.evaluate().getContent();
}

function renderCombinedPreview(formData) {
  try {
    // First, validate the data to ensure both parts can be generated.
    const validationErrors = validateInvoiceData(formData);
    if (validationErrors.length > 0) {
      throw new Error('Invoice data is invalid: ' + validationErrors.join('; '));
    }

    // Generate both HTML components.
    const pricingDetails = calculateInvoicePricing(formData, true); // true for previewOnly
    
    // FIX: Inject sessions into formData
    formData.sessions = pricingDetails.displayTotalSessions;

    const invoiceHtml = getInvoiceHTML(formData, pricingDetails);
    const emailHtml = getParentOnboardingEmailHTML(formData);

    // Create a simple wrapper HTML to display both parts, one after the other.
    const combinedHtml = `
      <html>
        <head>
          <style>
            body { 
              font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', system-ui, sans-serif; 
              background-color: #f0f2f5; 
              margin: 0; 
              padding: 20px; 
              /* START OF CORRECTION: This line fixes the text color issue */
              color: #1a1a1a !important; 
              /* END OF CORRECTION */
            }
            .preview-section { background: white; border: 1px solid #dee2e6; margin: 0 auto 20px auto; box-shadow: 0 4px 6px rgba(0,0,0,0.05); max-width: 850px; }
            .preview-header { background-color: #4a3c8a; color: white; padding: 12px 20px; font-size: 1.1em; font-weight: 600; border-bottom: 1px solid #dee2e6; }
            .preview-content { transform: scale(0.95); transform-origin: top left; padding-left: 2.5%; padding-right: 2.5%; }
          </style>
        </head>
        <body>
          <div class="preview-section">
            <div class="preview-header">Email Preview</div>
            <div class="preview-content">
              ${emailHtml}
            </div>
          </div>
          <div class="preview-section">
            <div class="preview-header">Attached Invoice Preview</div>
            <div class="preview-content">
              ${invoiceHtml}
            </div>
          </div>
        </body>
      </html>
    `;

    return { success: true, html: combinedHtml };

  } catch (error) {
    Logger.log('Error in renderCombinedPreview: ' + error.message);
    return { success: false, message: error.message };
  }
}

function uploadAttachments(base64Files) {
  if (!CONFIG.DRIVE_FOLDER_ID || CONFIG.DRIVE_FOLDER_ID === '1_exampleFolderID1234567890abcdef') {
    Logger.log("DRIVE_FOLDER_ID is not configured. Attachments will not be saved to Drive.");
    throw new Error("Drive folder ID is not configured. Please set CONFIG.DRIVE_FOLDER_ID in code.js.");
  }

  const folder = DriveApp.getFolderById(CONFIG.DRIVE_FOLDER_ID);
  const attachments = [];

  base64Files.forEach(fileData => {
    try {
      const decodedData = Utilities.base64Decode(fileData.base64Data);
      const blob = Utilities.newBlob(decodedData, fileData.mimeType, fileData.fileName);
      folder.createFile(blob); 
      attachments.push(blob); 
      Logger.log(`Uploaded attachment: ${fileData.fileName}`);
    } catch (e) {
      Logger.log(`Failed to upload or create blob for ${fileData.fileName}: ${e.message}`);
      throw new Error(`Failed to process attachment ${fileData.fileName}: ${e.message}`); 
    }
  });
  return attachments;
}

function _getBlobFromDriveFolder(folderId, fallbackName) {
  // Grabs the first file found in a Drive folder and returns its blob
  try {
    var folder = DriveApp.getFolderById(folderId);
    var files   = folder.getFiles();
    if (!files.hasNext()) {
      Logger.log('_getBlobFromDriveFolder: folder ' + folderId + ' is empty.');
      return null;
    }
    var file = files.next();
    var blob = file.getBlob();
    // Preserve original filename; fallbackName used only if Drive returns blank
    var name = file.getName() || fallbackName;
    blob.setName(name);
    Logger.log('_getBlobFromDriveFolder: attached "' + name + '" from folder ' + folderId);
    return blob;
  } catch(e) {
    Logger.log('_getBlobFromDriveFolder error (' + folderId + '): ' + e.message);
    return null;
  }
}

function _getMinecraftDefaultAttachments() {
  var blobs = [];
  var sources = [
    { folder: CONFIG.MINECRAFT_VIDEO_MAC_FOLDER, name: 'Minecraft Steps - Mac.mp4'     },
    { folder: CONFIG.MINECRAFT_VIDEO_WIN_FOLDER, name: 'Minecraft Steps - Windows.mp4' }
  ];
  sources.forEach(function(src) {
    if (!src.folder) return;
    var blob = _getBlobFromDriveFolder(src.folder, src.name);
    if (blob) blobs.push(blob);
  });
  return blobs;
}

function _getRobloxDefaultAttachments() {
  var blobs = [];
  if (!CONFIG.ROBLOX_SETUP_PDF_FOLDER) return blobs;
  var blob = _getBlobFromDriveFolder(CONFIG.ROBLOX_SETUP_PDF_FOLDER, 'Roblox Studio Setup Instructions.pdf');
  if (blob) blobs.push(blob);
  return blobs;
}

// Main address plus any typed on the page: valid ones only, no repeats
function _withExtraEmails(main, extras) {
  var seen = {};
  return [main].concat(extras || []).map(function(e) { return String(e || '').trim(); }).filter(function(e) {
    var k = e.toLowerCase();
    if (!isValidEmail(e) || seen[k]) return false;
    seen[k] = true;
    return true;
  }).join(',');
}

function sendGenericEmail(emailType, formData, recipientEmail, attachmentsBase64, comments) {
  try {
    if (!isValidEmail(recipientEmail)) throw new Error('Valid Recipient Email is required.');

    let subject = '';
    let htmlBody = '';

    switch (emailType) {
      case 'Minecraft Install':
        subject = 'Minecraft Course Download Link';
        htmlBody = getMinecraftInstallEmailHTML(formData, comments);
        break;
      case 'Roblox Install':
        subject = 'Download & Set-up for Roblox Studio';
        htmlBody = getRobloxInstallEmailHTML(formData, comments);
        break;
      default: throw new Error(`Unknown email type: ${emailType}.`);
    }

    const attachments = (attachmentsBase64 && attachmentsBase64.length > 0) ? uploadAttachments(attachmentsBase64) : [];

    // Auto-append default Drive attachments for course emails
    if (emailType === 'Minecraft Install') {
      const mcAuto = _getMinecraftDefaultAttachments();
      attachments.push(...mcAuto);
    }
    if (emailType === 'Roblox Install') {
      const rbAuto = _getRobloxDefaultAttachments();
      attachments.push(...rbAuto);
    }

    const to = _withExtraEmails(recipientEmail, formData.extraEmails);
    const result = sendTrackedEmail({ to, subject, htmlBody, jlid: formData.jlid, attachments });
    
    logAction(`Email Sent (${emailType})`, formData.jlid, formData.learnerName, '', '', formData.course, 'Success', `TID: ${result.trackingId}`, '', formData.performedBy || '');
    return { success: true, message: `${emailType} email sent successfully!` };
  } catch (error) {
    logAction(`Email Failed (${emailType})`, formData.jlid, formData.learnerName, '', '', formData.course, 'Failed', error.message);
    return { success: false, message: `Failed to send ${emailType} email: ${error.message}` };
  }
}

function testEmailConfiguration() {
  try {
    sendAppMail({
      to: CONFIG.EMAIL.MAIN_MANAGER,
      subject: 'JetLearn Migration System - Test Email',
      body: 'This is a test email from the JetLearn Migration System. If you received this, email sending is working correctly.',
      name: CONFIG.EMAIL.FROM_NAME,
      from: CONFIG.EMAIL.FROM 
    });
    return { success: true, message: 'Test email sent successfully to ' + CONFIG.EMAIL.MAIN_MANAGER };
  } catch (error) {
    Logger.log('Test email failed: ' + error.message);
    return { success: false, message: 'Test email failed: ' + error.message };
  }
}

function _parseCsvRow(line) {
  const fields = [];
  let current = '';
  let inQuotes = false;
  for (let i = 0; i < line.length; i++) {
    const ch = line[i];
    if (inQuotes) {
      if (ch === '"' && i + 1 < line.length && line[i + 1] === '"') {
        current += '"';
        i++;
      } else if (ch === '"') {
        inQuotes = false;
      } else {
        current += ch;
      }
    } else {
      if (ch === '"') {
        inQuotes = true;
      } else if (ch === ',') {
        fields.push(current);
        current = '';
      } else {
        current += ch;
      }
    }
  }
  fields.push(current);
  return fields;
}

function processBatchUpload(csvContent) {
  Logger.log('processBatchUpload called');

  const lines = csvContent.split('\n');
  if (lines.length < 2) {
    return { total: 0, success: 0, failed: 0, results: [], message: 'CSV is empty or has only headers.' };
  }

  const headers = _parseCsvRow(lines[0]).map(h => h.trim());
  const requiredHeaders = ['jlid', 'learnerName', 'oldTeacher', 'newTeacher', 'course', 'reason', 'clsManager', 'jetGuide', 'startDate', 'day', 'time'];

  const missingHeaders = requiredHeaders.filter(rh => !headers.includes(rh));
  if (missingHeaders.length > 0) {
    return { success: false, message: `Missing required CSV headers: ${missingHeaders.join(', ')}.`, total: 0, results: [] };
  }

  const results = [];
  const migrationsToProcess = [];

  for (let i = 1; i < lines.length; i++) {
    if (lines[i].trim() === '') continue;

    const row = _parseCsvRow(lines[i]);
    const migration = {};
    headers.forEach((header, index) => {
      migration[header] = row[index] ? row[index].trim() : '';
    });

    migration.classSessions = [{ day: migration.day, time: migration.time }];

    migration.migrationType = migration.migrationType || 'New Assignment';

    migrationsToProcess.push({ data: migration, originalRow: i + 1 });
  }

  if (migrationsToProcess.length === 0) {
    return { total: 0, success: 0, failed: 0, results: [], message: 'No valid migration rows found in CSV.' };
  }

  const batchResults = [];
  let successCount = 0;
  let failedCount = 0;

  migrationsToProcess.forEach(item => {
    const migrationData = item.data;
    const rowNum = item.originalRow;

    try {
      const validation = validateMigrationData(migrationData);

      if (!validation.isValid) {
        batchResults.push({
          row: rowNum,
          jlid: migrationData.jlid,
          learnerName: migrationData.learnerName,
          success: false,
          message: 'Validation failed: ' + validation.errors.join(', ')
        });
        failedCount++;
        return;
      }

      const sendResult = sendMigrationEmail(migrationData); 

      if (sendResult.success) {
        batchResults.push({
          row: rowNum,
          jlid: migrationData.jlid,
          learnerName: migrationData.learnerName,
          success: true,
          message: sendResult.message
        });
        successCount++;
      } else {
        batchResults.push({
          row: rowNum,
          jlid: migrationData.jlid,
          learnerName: migrationData.learnerName,
          success: false,
          message: sendResult.message
        });
        failedCount++;
      }

    } catch (error) {
      Logger.log(`Error processing batch row ${rowNum} for JLID ${migrationData.jlid}: ${error.message}`);
      batchResults.push({
        row: rowNum,
        jlid: migrationData.jlid,
        learnerName: migrationData.learnerName,
        success: false,
        message: 'Internal server error during processing: ' + error.message
      });
      failedCount++;
    }
  });

  logAction(
    'Batch Migration Processed',
    '', '', '', '', '',
    successCount === migrationsToProcess.length ? 'Success' :
      (failedCount === migrationsToProcess.length ? 'Failed' : 'Partial Success'),
    `Processed ${migrationsToProcess.length} migrations (${successCount} success, ${failedCount} failed)`
  );

  Logger.log('Batch migration processing completed');
  return {
    total: migrationsToProcess.length,
    success: successCount,
    failed: failedCount,
    results: batchResults
  };
}

