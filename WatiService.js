// ── Fetches ALL WATI templates, paging past the ~100-result cap seen on the
// plain (unpaginated) call. Tries pageSize/pageNumber query params (common
// WATI pattern); if the account/API doesn't honor them, a repeated
// identical page is detected and paging stops cleanly — never worse than
// the old single-page behavior, just potentially more complete.
function _watiFetchAllTemplates(apiBase, accessToken) {
  var all = [];
  var seenKeys = {};
  var pageSize = 100;

  for (var pageNumber = 1; pageNumber <= 20; pageNumber++) {
    var url = apiBase + '/api/v1/getMessageTemplates?pageSize=' + pageSize + '&pageNumber=' + pageNumber;
    var resp;
    try {
      resp = monitoredFetch(url, { method: 'get', headers: { 'Authorization': accessToken }, muteHttpExceptions: true });
    } catch(e) { break; }
    if (resp.getResponseCode() !== 200) break;

    var data;
    try { data = JSON.parse(resp.getContentText()); } catch(e) { break; }
    var pageTemplates = data.messageTemplates || data.templates || data.data || [];
    if (!pageTemplates.length) break;

    var newCount = 0;
    pageTemplates.forEach(function(t) {
      var key = t.id || ((t.elementName || t.name || '') + '|' + t.lastModified);
      if (!seenKeys[key]) { seenKeys[key] = true; all.push(t); newCount++; }
    });

    if (newCount === 0) break;          // pagination not honored — same page repeating, stop
    if (pageTemplates.length < pageSize) break; // last page (short page returned)
  }

  return all;
}

// ── DIAGNOSTIC — read-only, sends NO message. Fetches WATI's own approved
// template definitions so we can compare their exact variable count/order
// against what our code sends, without risking a real send to a real parent.
// Run from the Apps Script editor's function dropdown, then check the log.
function diagWatiKitAddressTemplates() {
  var scriptProperties = PropertiesService.getScriptProperties();
  var API_ENDPOINT_BASE = (scriptProperties.getProperty('WATI_API_ENDPOINT') || '').trim();
  var ACCESS_TOKEN = (scriptProperties.getProperty('WATI_ACCESS_TOKEN') || '').trim();
  if (!ACCESS_TOKEN.startsWith('Bearer ')) ACCESS_TOKEN = 'Bearer ' + ACCESS_TOKEN;
  if (API_ENDPOINT_BASE.endsWith('/')) API_ENDPOINT_BASE = API_ENDPOINT_BASE.slice(0, -1);

  var templates = _watiFetchAllTemplates(API_ENDPOINT_BASE, ACCESS_TOKEN);
  Logger.log('[WatiDiag] Total templates returned (all pages): ' + templates.length);

  var targets = ['kit_address_request_link', 'kit_address_reconfirm', 'kit_order_placed_notice', 'migration_address_template', 'migration_kit_fup_sent_by_us'];
  targets.forEach(function(name) {
    var match = templates.filter(function(t) {
      return (t.elementName || t.name || '').toLowerCase() === name.toLowerCase();
    });
    if (!match.length) {
      Logger.log('[WatiDiag] "' + name + '" — NOT FOUND in WATI account.');
      return;
    }
    Logger.log('[WatiDiag] "' + name + '" — FOUND: ' + JSON.stringify(match[0]));
  });
}

// ── DIAGNOSTIC — read-only, sends NO message. Searches ALL WATI templates for
// a given body substring (e.g. "hsforms" or "Kit Address") to identify which
// approved template is actually producing a given message, regardless of its
// name. Run from the Apps Script editor, then check the log.
function diagWatiFindTemplateByText(searchText) {
  searchText = (searchText || 'hsforms').toLowerCase();
  var scriptProperties = PropertiesService.getScriptProperties();
  var API_ENDPOINT_BASE = (scriptProperties.getProperty('WATI_API_ENDPOINT') || '').trim();
  var ACCESS_TOKEN = (scriptProperties.getProperty('WATI_ACCESS_TOKEN') || '').trim();
  if (!ACCESS_TOKEN.startsWith('Bearer ')) ACCESS_TOKEN = 'Bearer ' + ACCESS_TOKEN;
  if (API_ENDPOINT_BASE.endsWith('/')) API_ENDPOINT_BASE = API_ENDPOINT_BASE.slice(0, -1);

  var templates = _watiFetchAllTemplates(API_ENDPOINT_BASE, ACCESS_TOKEN);
  Logger.log('[WatiDiag] Scanning ' + templates.length + ' templates (all pages) for "' + searchText + '"...');

  var found = 0;
  templates.forEach(function(t) {
    var body = String(t.body || '').toLowerCase();
    var name = t.elementName || t.name || '';
    if (body.indexOf(searchText) > -1) {
      found++;
      Logger.log('[WatiDiag] MATCH — name="' + name + '" id=' + t.id + ' category=' + t.category
        + ' lastModified=' + t.lastModified + '\nbody=' + t.body);
    }
  });
  Logger.log('[WatiDiag] Done. ' + found + ' match(es) for "' + searchText + '".');

  // Also log every template name so we can eyeball anything address-related
  Logger.log('[WatiDiag] All template names: ' + templates.map(function(t) { return t.elementName || t.name; }).join(', '));
}

function getWatiParameters(templateName, migrationData, hubspotData) {
    let weekdayStr = "TBD";
  let timeStr = "TBD";
  if (migrationData.classSessions && migrationData.classSessions.length > 0) {
    weekdayStr = migrationData.classSessions.map(s => s.day + (typeof _everyLabel === 'function' && _everyLabel(s.every, s.repeat) ? ' (' + _everyLabel(s.every, s.repeat) + ')' : '')).join(' & ');
    const parentTimezone = migrationData.manualTimezone || hubspotData.timezone || "Europe/London";    
    timeStr = migrationData.classSessions.map(s => {
      var t = String(s.time || '').split(';')[0].trim();
      return convertCetToLocal(t, parentTimezone); // source always CET (Europe/Paris)
    }).join(' & ');
  }
  let dateStr = "TBD";
  try {
    if (migrationData.startDate) {
        const d = new Date(migrationData.startDate);
        dateStr = `${String(d.getDate()).padStart(2, '0')}/${String(d.getMonth() + 1).padStart(2, '0')}/${d.getFullYear()}`;
    }
  } catch(e) {}

  const parentName = hubspotData.parentName || "Parent";
  const learnerName = migrationData.learner || "Student";
  const teacherName = migrationData.newTeacher || "New Teacher";
  const oldTeacherName = migrationData.oldTeacher || "Previous Teacher";
  const oldTeacherPrefix = migrationData.oldTeacherPrefix || "Ms";
  const newTeacherPrefix = migrationData.newTeacherPrefix || "";
  const newTeacherFull   = (newTeacherPrefix ? newTeacherPrefix + ' ' : '') + teacherName;
  const courseName = migrationData.course || "Course";
  const classLink = migrationData.classLink || "https://live.jetlearn.com/login";
  let requiredParams = [];
  switch (templateName) {

    // ----------------------------------------------------
    // NEW: TEACHER ON LEAVES - HIGHER STUDIES
    // ----------------------------------------------------
    case "migration_teacher_on_leaves_studies":
      requiredParams = [
        { name: "Parent", value: parentName },       // {{Parent}}
        { name: "Learner", value: learnerName },     // {{Learner}}
        { name: "teacher", value: oldTeacherName },  // {{teacher}} (Old Teacher)
        { name: "new_teacher", value: newTeacherFull }, // {{new_teacher}} (New Teacher)
        { name: "Weekday", value: weekdayStr },      // {{Weekday}}
        { name: "Time", value: timeStr },            // {{Time}}
        { name: "Meeting_Link", value: classLink }   // {{Meeting_Link}}
      ];
      break;

    // ----------------------------------------------------
    // NEW: TEACHER ON LEAVES - MATERNITY
    // ----------------------------------------------------
    case "migration_teacher_on_leave_matenity":
      requiredParams = [
        { name: "name", value: parentName },         // {{name}}
        { name: "Learner", value: learnerName },     // {{Learner}}
        { name: "teacher", value: oldTeacherName },  // {{teacher}} (Old Teacher)
        { name: "new_teacher", value: newTeacherFull }, // {{new_teacher}} (New Teacher)
        { name: "Weekday", value: weekdayStr },      // {{Weekday}}
        { name: "Time", value: timeStr },            // {{Time}}
        { name: "Link", value: classLink }           // {{Link}}
      ];
      break;

    // ----------------------------------------------------
    // NEW: TEACHER ON LEAVES - MEDICAL/FAMILY (Utility)
    // ----------------------------------------------------
    case "teacher_leave_migration":
      requiredParams = [
        { name: "name", value: parentName },         // {{name}}
        { name: "Learner", value: learnerName },     // {{Learner}}
        { name: "teacher", value: oldTeacherName },  // {{teacher}} (Old Teacher)
        { name: "new_teacher", value: newTeacherFull }, // {{new_teacher}} (New Teacher)
        { name: "Weekday", value: weekdayStr },      // {{Weekday}}
        { name: "Time", value: timeStr },            // {{Time}}
        { name: "Link", value: classLink }           // {{Link}}
      ];
      break;
    
    // ----------------------------------------------------
    // 1. ATTRITION: STANDARD (Teacher Left)
    // ----------------------------------------------------
    case "migration_attrition_tr_change":
      requiredParams = [
        { name: "Parent", value: parentName },
        { name: "Teacher", value: oldTeacherName }, // "Teacher X is leaving"
        { name: "Learner", value: learnerName },
        { name: "New_Teacher", value: newTeacherFull }, // "New instructor Y"
        { name: "Weekday", value: weekdayStr },
        { name: "Time", value: timeStr },
        { name: "Link", value: classLink }
      ];
      break;

    // ----------------------------------------------------
    // 2. ATTRITION: PROMOTED (Teacher Promoted)
    // ----------------------------------------------------
    case "migration_attrition_tr_promoted_new":
      requiredParams = [
        { name: "Parent", value: parentName },
        { name: "Teacher", value: oldTeacherName }, // "Teacher X promoted"
        { name: "new_teacher", value: newTeacherFull }, // "New teacher Y" (lowercase variable in template)
        { name: "Learner", value: learnerName },
        { name: "Weekday", value: weekdayStr },
        { name: "Time", value: timeStr },
        { name: "Link", value: classLink }
      ];
      break;

    // ----------------------------------------------------
    // 3. ESCALATION
    // ----------------------------------------------------
    case "migration_escalation_on_teacher":
      requiredParams = [
        { name: "parent", value: parentName },
        { name: "teacher", value: teacherName },
        { name: "learner", value: learnerName },
        { name: "coures_type", value: courseName },
        { name: "date", value: dateStr },
        { name: "weekday", value: weekdayStr },
        { name: "time", value: timeStr },
        { name: "link", value: classLink }
      ];
      break;

    // ----------------------------------------------------
    // 4. COURSE CHANGE
    // ----------------------------------------------------
   case "course_change_teacher_change_migration":
      requiredParams = [
        { name: "parent", value: parentName },       // Screenshot shows {{parent}} (lowercase)
        { name: "Student", value: learnerName },     // Screenshot shows {{Student}} (Capitalized)
        { name: "Course", value: courseName },       // Screenshot shows {{Course}} (Capitalized)
        { name: "Teacher", value: teacherName },     // Screenshot shows {{Teacher}} (Capitalized) - WAS MISSING
        { name: "Weekday", value: weekdayStr },      // Screenshot shows {{Weekday}}
        { name: "Time", value: timeStr },            // Screenshot shows {{Time}}
        { name: "Link", value: classLink }           // Screenshot shows {{Link}}
      ];
      break;

    // ----------------------------------------------------
    // 5. BOOMERANG
    // ----------------------------------------------------
    case "migration_boomerang":
      requiredParams = [
        { name: "Parent", value: parentName },
        { name: "Learner", value: learnerName },
        { name: "Teacher", value: teacherName },     // New Teacher
        { name: "Course", value: courseName },       // Added based on screenshot
        { name: "Date", value: dateStr },
        { name: "Weekday", value: weekdayStr },      // Added based on screenshot
        { name: "Time", value: timeStr },            // Added based on screenshot
        { name: "Link", value: classLink }           // Added based on screenshot
      ];
      break;


    // ----------------------------------------------------
    // 6. SLOT CHANGE
    // ----------------------------------------------------
    case "migration_slot_change_lr_request":
      requiredParams = [
        { name: "Parent", value: parentName },
        { name: "Learner", value: learnerName },
        { name: "Teacher", value: teacherName},
        { name: "Date", value: dateStr },        // <--- CRITICAL: MUST BE HERE
        { name: "Weekday", value: weekdayStr },
        { name: "Time", value: timeStr },
        { name: "link", value: classLink }
      ];
      break;
      
    // ----------------------------------------------------
    // 7. PSW / PAUSE / OPTIMIZATION
    // ----------------------------------------------------
    case "migration_psw":
    case "migration_releasing_teacher_bandwith_":
      requiredParams = [
        { name: "Parent", value: parentName },       // {{Parent}} (Capital P)
        { name: "Learner", value: learnerName },     // {{Learner}} (Capital L)
        { name: "teacher", value: oldTeacherName },  // {{teacher}} (Old teacher)
        { name: "new_teacher", value: newTeacherFull }, // {{new_teacher}} (New teacher)
        { name: "Weekday", value: weekdayStr },      // {{Weekday}} (Capital W)
        { name: "Time", value: timeStr },            // {{Time}} (Capital T)
        { name: "Link", value: classLink }           // {{Link}} (Capital L)
      ];
      break;
      
    case "migration_link_change_infromation":
      requiredParams = [
        { name: "parent", value: parentName },
        { name: "learner", value: learnerName },
        { name: "link", value: classLink }
      ];
      break;
    //----------------------------------------------------
    // 8. COURSE CHANGE AFTER PRM
    //----------------------------------------------------
    case "migration_course_change_after_prm":
      requiredParams = [
        { name: "Parent", value: parentName },
        { name: "Learner", value: learnerName },
        { name: "Course", value: courseName},
        { name: "teacher", value: teacherName },
        { name: "Weekday", value: weekdayStr },
        { name: "date", value: dateStr },
        { name: "time", value: timeStr },
        { name: "link", value: classLink }
      ];
      break;

    //----------------------------------------------------
    // 9. TEACHER PERFORMANCE ISSUE
    //----------------------------------------------------
      
    case "migration_teacher_performance_issue":
      requiredParams = [
        { name: "Parent", value: parentName },       // Was 'parent'
        { name: "Learner", value: learnerName },     // Was 'learner'
        { name: "Teacher", value: teacherName },     // Was 'teacher'
        { name: "course_type", value: courseName },  // Kept as is, assuming template uses snake_case here?
        { name: "Date", value: dateStr },            // Was 'date'
        { name: "Weekday", value: weekdayStr },
        { name: "Time", value: timeStr },            // Was 'time'
        { name: "Link", value: classLink }           // Was 'link'
      ];
      break;

    //----------------------------------------------------
    // 10. TEACHER COMPLIANCE ISSUE
    //----------------------------------------------------

    case "migration_teacher_complieance_issue_1":
      requiredParams = [
        { name: "Parent", value: parentName },
        { name: "Learner", value: learnerName },
        { name: "Teacher", value: (oldTeacherPrefix ? oldTeacherPrefix + ' ' : '') + oldTeacherName.split(' ')[0] },
        { name: "new_teacher", value: (newTeacherPrefix ? newTeacherPrefix + ' ' : '') + teacherName.split(' ')[0] },
        { name: "Course", value: migrationData.course || '' },
        { name: "Date", value: dateStr },
        { name: "Weekday", value: weekdayStr },
        { name: "Time", value: timeStr },
        { name: "Link", value: classLink }
      ];
      break;

    //----------------------------------------------------
    // 11. TEACHER CHANGE AFTER PRM
    //----------------------------------------------------

    case "migration_teacher_change_after_prm":
      requiredParams = [
        { name: "Parent", value: parentName },       // Was 'parent'
        { name: "Learner", value: learnerName },     // Was 'learner'
        { name: "Teacher", value: teacherName },     // Was 'teacher'
        { name: "Course", value: courseName},
        { name: "Weekday", value: weekdayStr },
        { name: "Time", value: timeStr },            // Was 'time'
        { name: "Link", value: classLink }           // Was 'link'
      ];
      break;

      case "migration_teacher_affinity":
        requiredParams = [
        { name: "Parent", value: parentName },       // Was 'parent'
        { name: "learner", value: learnerName },     // Was 'learner'
        { name: "teacher", value: teacherName },     // Was 'teacher'
        { name: "Weekday", value: weekdayStr },
        { name: "Time", value: timeStr },            // Was 'time'
        { name: "Meeting_Link", value: classLink }           // Was 'link'
      ];
      break;
    // ----------------------------------------------------
    // SPECIAL LEARNING NEEDS — time and timezone are separate template fields
    // ----------------------------------------------------
    case "migration_special_needs": {
      var snTz = migrationData.manualTimezone || hubspotData.timezone || "Europe/London";
      var snSessions = migrationData.classSessions || [];
      var snTime = snSessions.length > 0
        ? snSessions.map(function(s) { return String(s.time || '').split(';')[0].trim(); }).join(' & ')
        : "TBD";
      requiredParams = [
        { name: "parent_name",  value: parentName },
        { name: "learner_name", value: learnerName },
        { name: "old_teacher",  value: oldTeacherName },
        { name: "new_teacher",  value: newTeacherFull },
        { name: "day",          value: weekdayStr },
        { name: "time",         value: snTime },
        { name: "timezone",     value: _tzLabel(snTz) || "local time" },
        { name: "link",         value: classLink }
      ];
      break;
    }

    // ----------------------------------------------------
    // 9. DEFAULT FALLBACK
    // ----------------------------------------------------
    default:
      requiredParams = [
        { name: "parent", value: parentName },
        { name: "learner", value: learnerName },
        { name: "teacher", value: teacherName },
        { name: "date", value: dateStr },
        { name: "time", value: timeStr },
        { name: "link", value: classLink }
      ];
  }

  return requiredParams;
}



function getWatiPreviewDetails(migrationData) {
  try {
    // 1. Fetch HubSpot Data
    const hubspotResult = fetchHubspotByJlid(migrationData.jlid);
    if (!hubspotResult.success) {
      throw new Error("Could not fetch HubSpot data: " + hubspotResult.message);
    }
    const hsData = hubspotResult.data;

    // 2. Determine Template ID
    let templateId = migrationData.watiTemplateName;
    if (!templateId) {
      const mapping = WATI_REASON_MAPPING[migrationData.reasonOfMigration];
      templateId = (mapping && mapping.length > 0) ? mapping[0].id : "migration_generic_update";
    }

    // 3. Calculate Local Time
    const firstSession = (migrationData.classSessions && migrationData.classSessions.length > 0) 
                         ? migrationData.classSessions[0] : { day: "TBD", time: "TBD" };
    
    const tz = migrationData.manualTimezone || hsData.timezone || "Europe/London";
    migrationData.calculatedLocalTime = convertCetToLocal(firstSession.time, tz);

    // 4. Generate Parameters
    const params = getWatiParameters(templateId, migrationData, hsData);

    // --- NEW: Generate Direct WATI Link ---
    let directLink = null;
    if (hsData.parentContact) {
        // Reuse your existing helper logic to find the link
        const linkResult = fetchWatiDirectLink(hsData.parentContact); 
        if (linkResult.success) {
            directLink = linkResult.link;
        }
    }

    return {
      success: true,
      templateName: templateId,
      parentPhone: hsData.parentContact,
      parameters: params,
      watiLink: directLink // Sending this back to frontend
    };

  } catch (e) {
    return { success: false, message: e.message };
  }
}

function normalizeReason(str) {
  if (!str) return "";
  return String(str).toLowerCase().replace(/[^a-z0-9]/g, "");
}


function getTemplatesForReason(reason) {
  // LOAD CONFIG FROM SHEET
  const dynamicMapping = getWatiConfigFromSheet(); 
  const defaultTemplates = dynamicMapping["Default"] || [];
  
  if (!reason) return defaultTemplates;

  // 1. Try Exact Match
  if (dynamicMapping[reason]) {
    return dynamicMapping[reason];
  }

  // 2. Try Normalized Match (Fuzzy)
  const targetNormalized = normalizeReason(reason);
  const configKeys = Object.keys(dynamicMapping);
  
  for (let i = 0; i < configKeys.length; i++) {
    const key = configKeys[i];
    if (normalizeReason(key) === targetNormalized) {
      return dynamicMapping[key];
    }
  }

  // 3. Fallback
  return defaultTemplates;
}


// =============================================
// ONBOARDING WHATSAPP CONFIGURATION
// =============================================
const WATI_ONBOARDING_CONFIG = {
  WELCOME_TEMPLATE_NAME: "onboarding_link", 
  REMINDER_TEMPLATE_NAME: "onboarding_reminder",
  // Sent right after the reminder. UTILITY template with the App Guide PDF as its DOCUMENT header.
  // Create it in WATI with this exact name + the text in JL_APP_TEMPLATE_TEXT (variables: parent_name, learner_name).
  APP_TEMPLATE_NAME: "jetlearn_app_onboarding_guide",
};

var JL_APP_TEMPLATE_TEXT = [
  "Hi {{parent_name}},",
  "",
  "Welcome to JetLearn! You can now manage {{learner_name}}'s classes yourself in the JetLearn App: view upcoming classes, join Zoom, reschedule or cancel, and book make-up classes.",
  "",
  "To get started:",
  "1. Open the app using the button below",
  "2. Sign in with your registered mobile number and the OTP sent by SMS",
  "3. Add it to your home screen (Android: Profile > Install App | iPhone: Share > Add to Home Screen)",
  "",
  "The attached User Guide explains how scheduling, rescheduling and make-up classes work. Your regular classes continue as scheduled.",
  "",
  "Questions? Reply here or write to hello@jet-learn.com.",
  "",
  "Team JetLearn"
].join("\n");

/**
 * Helper: Sends the 2-step Onboarding WhatsApp sequence
 */
function sendOnboardingWhatsAppSequence(data) {
  const results = [];
  
  if (!data.parentContact) return ["Skipped: No Parent Phone"];
  const phone = String(data.parentContact).replace(/\D/g, '');

  let timeSlotStr = data.classTimings || "Check Email for Schedule"; 

  // *** FIX: Format date strictly for WhatsApp here ***
  let whatsAppDate = data.startDate;
  if (typeof formatDateDDMMYYYY === 'function') {
      whatsAppDate = formatDateDDMMYYYY(data.startDate).replace(/\//g, '-');
  }
  // **************************************************

  const welcomeParams = [
    { name: "learner", value: `*${data.learnerName}*` }, 
    // Course rides inside the existing teacher variable (template text unchanged): "with Ms. *Teacher* (*Course*) begins every..."
    { name: "current_teacher", value: `*${data.teacherName}*` + ((data.course && String(data.course).trim() && !/^n\/?a$/i.test(String(data.course).trim())) ? ` (*${String(data.course).trim()}*)` : '') }, 
    { name: "timeslot", value: `*${timeSlotStr}*` }, 
    { name: "start_date", value: `*${whatsAppDate}*` }, // Use the formatted variable
    { name: "Zoom_Link", value: data.zoomLink }, 
    { name: "text", value: data.practiceDocumentLink || "Link will be shared shortly" },
    { name: "parent_email", value: `*${data.parentEmail}*` } 
  ];

  try {
    const res1 = sendWatiMessage(phone, WATI_ONBOARDING_CONFIG.WELCOME_TEMPLATE_NAME, welcomeParams);
    results.push(res1.success ? "Msg 1: Sent" : "Msg 1: Failed");
  } catch (e) {
    results.push("Msg 1 Error: " + e.message);
  }

  try {
    Utilities.sleep(1500); 
    const res2 = sendWatiMessage(phone, WATI_ONBOARDING_CONFIG.REMINDER_TEMPLATE_NAME, []);
    results.push(res2.success ? "Msg 2: Sent" : "Msg 2: Failed");
  } catch (e) {
    results.push("Msg 2 Error: " + e.message);
  }

  // Msg 3: how to use the JetLearn App for scheduling / rescheduling (never blocks the onboarding)
  try {
    Utilities.sleep(1500);
    const res3 = sendWatiMessage(phone, WATI_ONBOARDING_CONFIG.APP_TEMPLATE_NAME, [
      { name: "parent_name", value: String(data.parentName || "there").trim().split(/\s+/)[0] },
      { name: "learner_name", value: String(data.learnerName || "your child").trim() }
    ]);
    results.push(res3.success ? "Msg 3 (App): Sent" : "Msg 3 (App): Failed");
  } catch (e) {
    results.push("Msg 3 (App) Error: " + e.message);
  }

  return results;
}

/**
 * Sends the actual message to WATI
 */
function sendWatiMessage(phoneNumber, templateName, parameters) {
  const scriptProperties = PropertiesService.getScriptProperties();
  let API_ENDPOINT_BASE = (scriptProperties.getProperty('WATI_API_ENDPOINT') || "").trim();
  let ACCESS_TOKEN = (scriptProperties.getProperty('WATI_ACCESS_TOKEN') || "").trim();

  if (!API_ENDPOINT_BASE || !ACCESS_TOKEN) {
    throw new Error("WATI Configuration Error: Missing Script Properties.");
  }

  if (!ACCESS_TOKEN.startsWith("Bearer ")) ACCESS_TOKEN = "Bearer " + ACCESS_TOKEN;
  if (API_ENDPOINT_BASE.endsWith("/")) API_ENDPOINT_BASE = API_ENDPOINT_BASE.slice(0, -1);

  const cleanPhone = String(phoneNumber).replace(/\D/g, '');
  const FULL_API_ENDPOINT = `${API_ENDPOINT_BASE}/api/v1/sendTemplateMessage?whatsappNumber=${cleanPhone}`;

  // 1. Sanitize Parameters (Prevent empty strings)
  const safeParameters = parameters.map(p => ({
    name: p.name,
    value: (p.value === null || p.value === undefined || String(p.value).trim() === '') ? "N/A" : String(p.value)
  }));

  const payload = {
    "template_name": templateName,
    "broadcast_name": "JetLearn_Notification",
    "parameters": safeParameters
  };

  const options = {
    "method": "post",
    "headers": { "Authorization": ACCESS_TOKEN, "Content-Type": "application/json" },
    "payload": JSON.stringify(payload),
    "muteHttpExceptions": true
  };

  try {
    Logger.log(`[WATI] Sending to: ${cleanPhone}`);
    Logger.log(`[WATI PAYLOAD] ${JSON.stringify(payload)}`);
    
    const response = monitoredFetch(FULL_API_ENDPOINT, options);
    const responseCode = response.getResponseCode();
    const content = response.getContentText();

    // ============================================================
    // 👇 THIS IS THE CRITICAL FIX YOU MIGHT BE MISSING 👇
    // ============================================================
    if (content.trim().startsWith("<")) {
      Logger.log(`[WATI CRITICAL ERROR] Server returned HTML: \n${content}`);
      throw new Error(`WATI API returned HTML error (Code ${responseCode}). Check Executions log for details.`);
    }
    // ============================================================

    const result = JSON.parse(content);

    if (result.result === false || result.status === 'error') {
       const detail = (result.messages && result.messages.length > 0) ? result.messages[0].message : (result.info || JSON.stringify(result));
       throw new Error(`WATI Rejected: ${detail}`);
    }

    return { success: true, result: result };

  } catch (e) {
    Logger.log(`[WATI] Exception: ${e.message}`);
    throw e;
  }
}

// ── Send free-text session message (within 24hr window after parent reply) ──
function sendWatiSessionMessage(phoneNumber, messageText) {
  var scriptProperties = PropertiesService.getScriptProperties();
  var API_ENDPOINT_BASE = (scriptProperties.getProperty('WATI_API_ENDPOINT') || '').trim();
  var ACCESS_TOKEN      = (scriptProperties.getProperty('WATI_ACCESS_TOKEN')  || '').trim();

  if (!API_ENDPOINT_BASE || !ACCESS_TOKEN) {
    Logger.log('[WATI] sendWatiSessionMessage: missing config.');
    return { success: false, message: 'Missing WATI config' };
  }
  if (!ACCESS_TOKEN.startsWith('Bearer ')) ACCESS_TOKEN = 'Bearer ' + ACCESS_TOKEN;
  if (API_ENDPOINT_BASE.endsWith('/')) API_ENDPOINT_BASE = API_ENDPOINT_BASE.slice(0, -1);

  var cleanPhone = String(phoneNumber).replace(/\D/g, '');
  // WATI sendSessionMessage reads messageText from query param, not body.
  var encodedText = encodeURIComponent(String(messageText));
  var url = API_ENDPOINT_BASE + '/api/v1/sendSessionMessage/' + cleanPhone
            + '?messageText=' + encodedText;

  try {
    var resp = monitoredFetch(url, {
      method: 'post',
      headers: { 'Authorization': ACCESS_TOKEN },
      muteHttpExceptions: true
    });
    var code = resp.getResponseCode();
    var body = resp.getContentText();
    Logger.log('[WATI] sendWatiSessionMessage to ' + cleanPhone + ' → HTTP ' + code + ' | ' + body.substring(0, 300));
    if (code === 200) {
      // WATI can return 200 with result:false — check body
      try {
        var parsed = JSON.parse(body);
        if (parsed.result === false) {
          Logger.log('[WATI] sendWatiSessionMessage SOFT FAIL: ' + (parsed.info || body));
          return { success: false, message: parsed.info || 'WATI result:false' };
        }
      } catch(pe) {}
      return { success: true };
    }
    return { success: false, message: 'HTTP ' + code + ': ' + body.substring(0, 200) };
  } catch (e) {
    Logger.log('[WATI] sendWatiSessionMessage ERROR: ' + e.message);
    return { success: false, message: e.message };
  }
}

function processMigrationSubmission(data, sendEmail, sendWhatsapp) {
  const results = { email: 'Skipped', whatsapp: 'Skipped' };
  
  // Fetch HubSpot data once — reused for both email and WhatsApp paths
  var _dealData = null;
  try { _dealData = fetchHubspotByJlid(data.jlid); } catch(fe) {}

  // 1. Send Email (Teacher)
  if (sendEmail) {
     try {
       sendMigrationEmail(data);
       results.email = 'Success';
     } catch(e) {
       results.email = 'Failed: ' + e.message;
     }
  }

  // 2. Send WhatsApp (Parent)
  if (sendWhatsapp) {
    try {
      const dealData = _dealData;
      const parentPhone = dealData && dealData.data ? dealData.data.parentContact : null;
      const parentName  = dealData && dealData.data ? dealData.data.parentName    : null;
      
      if(parentPhone) {
        // Inject fetched parent data into `data` object for the generator
        data.parentPhone = parentPhone;
        data.parentName = dealData.data.parentName; 

        const watiConfig = generateWatiPreview(data);
        const watiResult = sendWatiMessage(parentPhone, watiConfig.templateName, watiConfig.parameters);
        
        results.whatsapp = watiResult.success ? 'Success' : 'Failed: ' + watiResult.message;
      } else {
        results.whatsapp = 'Failed: No Parent Phone in HubSpot';
      }
    } catch(e) {
      results.whatsapp = 'Failed: ' + e.message;
    }
  }

  // Log action to sheet
  logAction(
    'Migration', data.jlid, data.learner, data.oldTeacher, data.newTeacher, data.course, 
    'Completed', `Email: ${results.email}, WhatsApp: ${results.whatsapp}`
  );

  return { 
    success: true, 
    message: `Email: ${results.email} | WhatsApp: ${results.whatsapp}` 
  };
}

function generateWatiPreviewWrapper(data) {
  try {
    // 1. Determine the Template ID
    // If the user selected a specific template in the dropdown, use it.
    // Otherwise, default to the first template mapped to this Reason.
    let templateId = data.watiTemplateName;
    
    if (!templateId) {
        const mapping = WATI_REASON_MAPPING[data.reasonOfMigration] || WATI_REASON_MAPPING["Default"];
        templateId = mapping[0].id;
    }

    // 2. Prepare Mock HubSpot Data for Preview
    // (We might not have the full HS fetch result here, so we use placeholders or passed data)
    const mockHsData = {
        parentName: data.parentName || "Parent Name",
        // Pass other known fields if available in 'data'
    };

    // 3. Generate Parameters using the NEW central function
    const calculatedParams = getWatiParameters(templateId, data, mockHsData);

    // 4. Build HTML List
    let varsListHtml = calculatedParams.map(p => `<li><strong>{{${p.name}}}</strong>: ${p.value}</li>`).join("");

    const htmlPreview = `
      <div style="font-family: Helvetica, Arial, sans-serif; background-color: #E5DDD5; padding: 20px; border-radius: 8px;">
        <div style="background-color: white; padding: 10px 15px; border-radius: 8px; box-shadow: 0 1px 1px rgba(0,0,0,0.1); max-width: 400px;">
          <div style="color: #075E54; font-weight: bold; font-size: 13px; margin-bottom: 5px;">Template: ${templateId}</div>
          <div style="color: #333; font-size: 14px; line-height: 1.5;">
            <p><em>(Template text is stored in WATI. We will inject these values:)</em></p>
            <ul style="padding-left: 20px; margin: 5px 0;">${varsListHtml}</ul>
          </div>
        </div>
      </div>
    `;

    return {
      success: true,
      html: htmlPreview,
      templateName: templateId,
      parameters: calculatedParams
    };

  } catch (e) {
    Logger.log("Preview Error: " + e.message);
    return { success: false, message: "Preview Error: " + e.message };
  }
}


function fetchWatiDirectLink(phoneNumber) {
  const scriptProperties = PropertiesService.getScriptProperties();
  let API_ENDPOINT_BASE = (scriptProperties.getProperty('WATI_API_ENDPOINT') || "").trim();
  let ACCESS_TOKEN = (scriptProperties.getProperty('WATI_ACCESS_TOKEN') || "").trim();

  if (!API_ENDPOINT_BASE || !ACCESS_TOKEN) return { success: false, message: "Config missing" };

  if (!ACCESS_TOKEN.startsWith("Bearer ")) ACCESS_TOKEN = "Bearer " + ACCESS_TOKEN;
  if (API_ENDPOINT_BASE.endsWith("/")) API_ENDPOINT_BASE = API_ENDPOINT_BASE.slice(0, -1);

  const tenantId = API_ENDPOINT_BASE.split('/').pop();
  const cleanPhone = String(phoneNumber).replace(/\D/g, '');

  const options = {
    "headers": { "Authorization": ACCESS_TOKEN, "Content-Type": "application/json" },
    "muteHttpExceptions": true
  };

  try {
    // teamInbox chat links are keyed by conversationId (from getMessages), NOT the contact's
    // internal id/wAid. getMessages requires the FULL international phone (with country code) —
    // a bare local number (no country code) returns "Can't find Conversation".
    const phoneVariants = [cleanPhone];
    if (cleanPhone.length === 10) phoneVariants.push('91' + cleanPhone); // bare Indian local number
    if (cleanPhone.length > 10) phoneVariants.push(cleanPhone.slice(-10)); // strip a country code, just in case

    let conversationId = null;
    for (let i = 0; i < phoneVariants.length && !conversationId; i++) {
      const msgRes = monitoredFetch(`${API_ENDPOINT_BASE}/api/v1/getMessages/${encodeURIComponent(phoneVariants[i])}`, { ...options, "method": "get" });
      if (msgRes.getResponseCode() !== 200) continue;
      const mData = JSON.parse(msgRes.getContentText());
      const items = (mData.messages && mData.messages.items) || [];
      if (items.length > 0 && items[0].conversationId) {
        conversationId = items[0].conversationId;
      }
    }

    if (conversationId) {
      const directLink = `https://live.wati.io/${tenantId}/teamInbox/${conversationId}`;
      return { success: true, link: directLink };
    }

    return { success: false, message: "Could not find an existing conversation for this phone number." };

  } catch (e) {
    Logger.log("WATI Link Error: " + e.message);
    return { success: false, message: e.message };
  }
}

const WATI_REASON_MAPPING = {
  // --- ONE-TO-ONE MAPPINGS (Automatic) ---
  "Teacher on Leaves": [
    { id: "migration_teacher_on_leaves_studies", label: "Higher Studies" },
    { id: "migration_teacher_on_leave_matenity", label: "Maternity Leave" },
    { id: "teacher_leave_migration", label: "Medical/Family Emergency" }
  ],
  "Teacher Change after PRM": [
    { id: "migration_teacher_change_after_prm", label: "Teacher Change Post-PRM" }
  ],
  "Teacher change after PRM": [ // Handling case sensitivity
    { id: "migration_teacher_change_after_prm", label: "Teacher Change Post-PRM" }
  ],
  "Teacher Performance Issue": [
    { id: "migration_teacher_performance_issue", label: "Performance Issue" },
    { id: "migration_teacher_complieance_issue_1", label: "Compliance Issue" }
  ],
  "Teacher Affinity": [
    { id: "migration_teacher_affinity", label: "Teacher Affinity" }
  ],
  "Boomerang": [
    { id: "migration_boomerang", label: "Boomerang Return" }
  ],
  "Course change after PRM": [
    { id: "migration_course_change_after_prm", label: "Course Change Post-PRM" }
  ],
  "Slot change -Learner request": [
    { id: "migration_slot_change_lr_request", label: "Slot Change (Learner)" }
  ],
 "Slot change - Learner request": [
    { id: "migration_slot_change_lr_request", label: "Slot Change (Learner)" }
  ],
  "Slot change - Teacher request": [
    { id: "migration_releasing_teacher_bandwith_", label: "Teacher Bandwidth/Schedule Adjustment" }
  ],
  "Course Change Teacher Change": [
    { id: "course_change_teacher_change_migration", label: "Course & Teacher Change" }
  ],

  // --- ONE-TO-MANY (Ambiguous - User choice required) ---
  "Attrition": [
    { id: "migration_attrition_tr_change", label: "Standard Attrition" },
    { id: "migration_attrition_tr_promoted_new", label: "Teacher Promoted" }
  ],

  // --- MANY-TO-ONE (Optimization Group) ---
  "GCSE Optimization": [{ id: "migration_releasing_teacher_bandwith_", label: "Optimization / Bandwidth" }],
  "Math Optimization": [{ id: "migration_releasing_teacher_bandwith_", label: "Optimization / Bandwidth" }],
  "Paid BnR Optimization": [{ id: "migration_releasing_teacher_bandwith_", label: "Optimization / Bandwidth" }],
  "Releasing Vintage teacher bandwidth": [{ id: "migration_releasing_teacher_bandwith_", label: "Optimization / Bandwidth" }],

  // --- ESCALATIONS ---
  "Escalation on Teacher": [
    { id: "migration_escalation_on_teacher", label: "Escalation Update" }
  ],
  "Escalation on Teacher Post Migration": [
    { id: "migration_escalation_on_teacher", label: "Escalation Update" }
  ],

  // --- SPECIAL LEARNING NEEDS ---
  "Special Learning Needs": [
    { id: "migration_special_needs", label: "Special Learning Needs" }
  ],

  // --- PAUSE / PSW ---
  "Pause Request": [
    { id: "migration_psw", label: "Pause/PSW Message" }
  ],
  "PSW": [
    { id: "migration_psw", label: "Pause/PSW Message" }
  ],

  // --- FALLBACK ---
  "Default": [
    { id: "migration_generic_update", label: "Generic Update" },
    { id: "migration_link_change_infromation", label: "Link Change Only" }
  ]
};

function getWatiConfigFromSheet() {
  const cacheKey = 'WATI_CONFIG_MAP';
  
  // 1. Try global cache first (fastest)
  if (typeof _sheetDataCache !== 'undefined' && _sheetDataCache[cacheKey]) {
    return _sheetDataCache[cacheKey];
  }

  try {
    const SETTINGS_SHEET_NAME = 'Settings_Wati'; 
    // Uses your existing helper to get data
    const sheetData = _getCachedSheetData(SETTINGS_SHEET_NAME);

    // If sheet is missing or empty, fallback to hardcoded default
    if (!sheetData || sheetData.length < 2) {
      Logger.log("Settings_Wati sheet not found or empty. Using default fallback.");
      return WATI_REASON_MAPPING; 
    }

    const mapping = {};

    // 2. Loop through rows (skip header)
    for (let i = 1; i < sheetData.length; i++) {
      const row = sheetData[i];
      const reason = String(row[0]).trim();     // Col A
      const templateId = String(row[1]).trim(); // Col B
      const label = String(row[2]).trim();      // Col C

      if (reason && templateId) {
        if (!mapping[reason]) mapping[reason] = [];
        mapping[reason].push({ id: templateId, label: label || templateId });
      }
    }

    // Reasons added in code but not yet listed in the sheet still work
    if (!mapping['Special Learning Needs']) mapping['Special Learning Needs'] = WATI_REASON_MAPPING['Special Learning Needs'];

    // 3. Cache the result
    if(typeof _sheetDataCache !== 'undefined') {
        _sheetDataCache[cacheKey] = mapping;
    }
    
    return mapping;

  } catch (e) {
    Logger.log("Error loading WATI config: " + e.message);
    return WATI_REASON_MAPPING; // Emergency fallback
  }
}

function sendWatiTemplate(parentContact, templateId, params, manualOverridePhone = null) {
  // 1. Determine the target phone
  // If manual override exists, use it. Otherwise use the HubSpot contact.
  let targetPhone = manualOverridePhone || parentContact;

  if (!targetPhone) return { success: false, message: "Skipped: No Phone Number Found" };
  
  const phone = String(targetPhone).replace(/\D/g, '');
  
  try {
    const res = sendWatiMessage(phone, templateId, params);
    return { success: res.success, message: "Sent to " + phone };
  } catch (e) {
    return { success: false, message: "Error: " + e.message };
  }
}


// ═══════════════════════════════════════════════════════════
// IN-APP WATI CHAT — get messages + send from dashboard
// ═══════════════════════════════════════════════════════════

// ── Fetch last N messages for a contact (by JLID or phone) ──
// A message from the parent. WATI marks these differently depending on the API version: type 0, owner false, or status "Received".
function _watiIsIncoming(m) {
  if (!m) return false;
  if (String(m.type) === '0') return true;
  if (m.owner === false || String(m.owner).toLowerCase() === 'false') return true;
  var st = String(m.statusString || m.status || '').toLowerCase();
  return st === 'received' || st === 'incoming';
}

function getWatiChatData(identifier, context) {
  try {
    var props = PropertiesService.getScriptProperties();
    var base  = (props.getProperty('WATI_API_ENDPOINT') || '').trim().replace(/\/$/, '');
    var token = (props.getProperty('WATI_ACCESS_TOKEN')  || '').trim();
    if (!token.startsWith('Bearer ')) token = 'Bearer ' + token;
    if (!base || !token) return { success: false, error: 'WATI config missing' };

    // Resolve phone + parent name
    var phone = '', parentName = '';
    if (/^JL\d+/i.test(String(identifier || ''))) {
      var hs = fetchHubspotByJlid(identifier);
      if (hs && hs.success && hs.data) {
        phone      = String(hs.data.parentContact || '').replace(/\D/g, '');
        parentName = hs.data.parentName || '';
      }
    } else {
      phone = String(identifier || '').replace(/\D/g, '');
    }
    if (!phone) return { success: false, error: 'Phone not found for: ' + identifier };

    // Fetch messages
    var resp = monitoredFetch(base + '/api/v1/getMessages/' + phone + '?pageSize=20', {
      method: 'get', headers: { 'Authorization': token }, muteHttpExceptions: true
    });

    var messages = [], withinWindow = false, httpCode = resp.getResponseCode();
    if (httpCode === 200) {
      var data  = JSON.parse(resp.getContentText());
      var items = (data.messages && data.messages.items) ? data.messages.items : [];

      // WATI returns newest-first — reverse so oldest shows at top
      messages = items.slice().reverse().map(function(m) {
        return {
          text:      m.text || m.body || '',
          direction: _watiIsIncoming(m) ? 'in' : 'out',
          timestamp: m.created || m.timestamp || '',
          owner:     m.owner || ''
        };
      });

      // 24hr window: last incoming message within 24 hours?
      var incoming = items.filter(function(m) { return _watiIsIncoming(m); });
      if (incoming.length) {
        var lastMs = new Date(incoming[0].created || incoming[0].timestamp || 0).getTime();
        withinWindow = (Date.now() - lastMs) < 86400000;
      }
    }

    return { success: true, phone: phone, parentName: parentName, http: httpCode,
             messages: messages, withinWindow: withinWindow, context: context || 'general' };

  } catch(e) {
    Logger.log('[getWatiChatData] ERROR: ' + e.message);
    return { success: false, error: e.message };
  }
}

// ── Send WATI message: session (free-text) or template ───────
function sendWatiChat(phone, messageType, payload) {
  var cleanPhone = String(phone || '').replace(/\D/g, '');
  if (!cleanPhone) return { success: false, error: 'No phone number' };
  try {
    if (messageType === 'session') {
      var props = PropertiesService.getScriptProperties();
      var base  = (props.getProperty('WATI_API_ENDPOINT') || '').trim().replace(/\/$/, '');
      var token = (props.getProperty('WATI_ACCESS_TOKEN')  || '').trim();
      if (!token.startsWith('Bearer ')) token = 'Bearer ' + token;
      var resp = monitoredFetch(base + '/api/v1/sendSessionMessage/' + cleanPhone, {
        method:  'post',
        headers: { 'Authorization': token, 'Content-Type': 'application/json' },
        payload: JSON.stringify({ message: String(payload.message || '') }),
        muteHttpExceptions: true
      });
      var code = resp.getResponseCode();
      Logger.log('[sendWatiChat] session phone=' + cleanPhone + ' HTTP=' + code);
      if (code !== 200 && code !== 201) {
        Logger.log('[sendWatiChat] body: ' + resp.getContentText().substring(0, 300));
      }
      return { success: code === 200 || code === 201, httpCode: code };

    } else if (messageType === 'template') {
      return sendWatiMessage(cleanPhone, payload.templateName || '', payload.params || []);
    }
    return { success: false, error: 'Unknown messageType' };
  } catch(e) {
    Logger.log('[sendWatiChat] ERROR: ' + e.message);
    return { success: false, error: e.message };
  }
}

// Diagnostic: logs RAW responses from every WATI lookup endpoint for a given phone,
// so we can see exactly which field/value WATI expects for teamInbox links.
// Run from GAS editor: debugWatiContactLookup('8369118156')
function debugWatiContactLookup(phoneNumber) {
  var p = PropertiesService.getScriptProperties();
  var base = (p.getProperty('WATI_API_ENDPOINT') || '').trim().replace(/\/$/, '');
  var token = (p.getProperty('WATI_ACCESS_TOKEN') || '').trim();
  if (!token.startsWith('Bearer ')) token = 'Bearer ' + token;
  var cleanPhone = String(phoneNumber).replace(/\D/g, '');
  var opts = { headers: { Authorization: token, 'Content-Type': 'application/json' }, muteHttpExceptions: true };

  Logger.log('=== WATI_API_ENDPOINT: ' + base + ' ===');
  Logger.log('=== Testing phone: ' + cleanPhone + ' ===');

  // 1. getContacts with phone filter
  try {
    var r1 = monitoredFetch(base + '/api/v1/getContacts?pageSize=10&pageNumber=1&phone=' + encodeURIComponent(cleanPhone), Object.assign({method:'get'}, opts));
    Logger.log('--- getContacts?phone=' + cleanPhone + ' --- HTTP ' + r1.getResponseCode());
    Logger.log(r1.getContentText().substring(0, 2000));
  } catch(e) { Logger.log('getContacts error: ' + e.message); }

  // 2. getContacts unfiltered (just to see shape)
  try {
    var r2 = monitoredFetch(base + '/api/v1/getContacts?pageSize=5&pageNumber=1', Object.assign({method:'get'}, opts));
    Logger.log('--- getContacts (no filter) --- HTTP ' + r2.getResponseCode());
    Logger.log(r2.getContentText().substring(0, 1500));
  } catch(e) { Logger.log('getContacts (no filter) error: ' + e.message); }

  // 3. singular contact/{phone} — try bare number AND with 91 country code prepended
  var variantsToTry = [cleanPhone];
  if (cleanPhone.length === 10) variantsToTry.push('91' + cleanPhone);
  variantsToTry.forEach(function(v) {
    try {
      var r3 = monitoredFetch(base + '/api/v1/contact/' + encodeURIComponent(v), Object.assign({method:'get'}, opts));
      Logger.log('--- contact/' + v + ' --- HTTP ' + r3.getResponseCode());
      Logger.log(r3.getContentText().substring(0, 1500));
    } catch(e) { Logger.log('contact/' + v + ' error: ' + e.message); }
  });

  // 4. getMessages (conversation-based) — try same variants
  variantsToTry.forEach(function(v) {
    try {
      var r4 = monitoredFetch(base + '/api/v1/getMessages/' + encodeURIComponent(v), Object.assign({method:'get'}, opts));
      Logger.log('--- getMessages/' + v + ' --- HTTP ' + r4.getResponseCode());
      Logger.log(r4.getContentText().substring(0, 1500));
    } catch(e) { Logger.log('getMessages/' + v + ' error: ' + e.message); }
  });

  Logger.log('=== Compare the id/wAid values above against the WORKING dashboard URL contact id ===');
}

// Wrapper so GAS editor's Run button works (Run can't pass arguments) —
// edit the phone number below, save, then Run this one.
function runDebugWatiContactLookup() {
  debugWatiContactLookup('8369118156'); // <-- change this number if needed
}

// Tests the actual fixed fetchWatiDirectLink() — edit the number below, save, then Run.
// Check the Execution log for the resulting link.
function runTestChatLink() {
  var res = fetchWatiDirectLink('8369118156'); // <-- change this number if needed
  Logger.log(JSON.stringify(res));
}

function testWatiConnection() {
  var p = PropertiesService.getScriptProperties();
  var endpoint = (p.getProperty('WATI_API_ENDPOINT') || '').trim();
  var token = (p.getProperty('WATI_ACCESS_TOKEN') || '').trim();
  if (!token.startsWith('Bearer ')) token = 'Bearer ' + token;

  // Hit a lightweight read endpoint — no message sent
  var res = UrlFetchApp.fetch(endpoint + '/api/v1/getContacts?pageSize=1', {
    method: 'get',
    headers: { Authorization: token },
    muteHttpExceptions: true
  });

  Logger.log('HTTP Code: ' + res.getResponseCode());
  Logger.log('Body: ' + res.getContentText().substring(0, 300));
}