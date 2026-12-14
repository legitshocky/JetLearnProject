// Enhanced Migration System
// Version: V26 - Refactored Structure

// =============================================
// CONFIGURATION
// =============================================
const CONFIG = {
  MIGRATION_SHEET_ID: '1xzprj2U6NpJwoevBMvM1DVfIj76wVjAd0ZcMjVC1xMM',
  PERSONA_SHEET_ID: '1rSweVyLKEwb1xThFHMLoH4xWnrLs8wbRM_61VtRjGww',
  AUDIT_SHEET_ID:   '1iNrejNX3HA01UqYEch94HuKLQCffSPofB8KbD4D9sI4',
  APP_DATA_SHEET_ID: '1XxC8Y0sWkBqoOa0Ntw6zhd5EYXTvaTAN4XhIH1hOwDE',
  DRIVE_FOLDER_ID: '1K-Zb9BO2dm_dPg2AWTDT5t-ghkPoRNSW', 
  CLASS_SCHEDULE_CALENDAR_ID: 'hello@jet-learn.com',
  EXCHANGE_RATE_API_URL: 'https://v6.exchangerate-api.com/v6/YOUR_API_KEY/latest/EUR', // Ensure this is set if using live rates

  // Sheets that live in the main Migration Spreadsheet (stable reference data)
  SHEETS: {
    TEACHER_DATA: 'Teacher Data',
    COURSE_NAME: 'Course Name',
    USER_PROFILES: 'User Profiles',
    TEACHER_COURSES: 'Teacher Courses',
    COURSE_PROGRESS_SUMMARY: 'Course Summary',
    INVOICE_PRODUCTS: 'Invoice Products',
    TEACHER_HS_DATA: 'Teacher HS values',
    COURSE_HS_DATA: 'Course HS values',
    HS_USER_DATA: 'HS User Values',
    PERSONA_DATA: 'Main Sheet',
    ATHENA_CPRS:  'CPR',   
    ATHENA_PRMS:  'PRM' 
  },
  // Sheets that live in JetLearn App Data spreadsheet (logs that grow over time)
  APP_DATA_SHEETS: {
    AUDIT_LOG: 'Audit Log',
    USER_ACTIVITY_LOG: 'User Activity Log',
    EMAIL_LOGS: 'Email Logs',
    TASKS: 'Tasks',
    TP_NOTES: 'TP Notes',
    MIGRATION_LOG: 'Migration Log',
    ALERT_LOG: 'Alert Log',
    UPSKILL_TRACKER: 'Upskill Tracker',
    AUDIT_SUMMARY_CACHE: 'Audit Summary Cache',
    ONBOARDING_TRACKER: 'Onboarding Tracker',
    CERTIFICATE_LOG: 'Certificate Log',
    API_FAILURE_LOG: 'API Failure Log',
    API_DAILY_SUMMARY: 'API Daily Summary',
    JETGUIDE_DETAILS: 'JetGuide Details'
  },
  EMAIL: {
    FROM: 'hello@jet-learn.com',
    FROM_NAME: 'JetLearn',
    MAIN_MANAGER: 'sankalita.mitra@jet-learn.com', 
    MAIN_MANAGER_NAME: 'Sankalita Mitra',
    REPORT_RECIPIENTS: 'sourav.pal@jet-learn.com',
    AUDIT_REPORT_RECIPIENTS: 'sourav.pal@jet-learn.com'
  },
  RANGES: { 
    TEACHER_DATA: 'A2:L',
    COURSE_DATA: 'A2:A',
    PERSONA_DATA: 'A1:BR',
    TEACHER_COURSES: 'A1:ZZ',
    COURSE_PROGRESS_DATA: 'A1:L'
  },
  PAGINATION_LIMIT: 50,

  // Drive FOLDER IDs for course welcome email auto-attachments
  // Each folder contains one file — the first file in the folder is attached
  MINECRAFT_VIDEO_MAC_FOLDER: '1bFhd4ZYm1dqGiGvTbLbWTxBhAMJVXHmH',  // Minecraft Steps - Mac.mp4
  MINECRAFT_VIDEO_WIN_FOLDER: '1zvO-vKGe-ke4wPiGcCNW-QVjHXv8kO_X',  // Minecraft Steps - Windows.mp4
  ROBLOX_SETUP_PDF_FOLDER:    '1HNQ7rlryRctWj_ujCNBsCqpi-9mCQ2sT',  // Roblox Studio Setup Instructions.pdf
};

const ROLES = {
  SUPER_ADMIN: 'Super Admin',
  ADMIN: 'Admin',
  USER: 'User',
  TP_MANAGER: 'TP Manager',
  GUEST: 'Guest'
};

const PERMISSIONS = {
  [ROLES.SUPER_ADMIN]: [
    'view_dashboard', 'send_emails', 'view_audit', 'manage_users',
    'view_reports', 'use_persona_tool', 'manage_settings',
    'send_generic_emails', 'manage_invoices', 'run_audit_center',
    'manage_agentic_audit', 'use_ai_pm',
    'create_users',        // NEW
    'send_welcome_email',  // NEW
    'send_reset_email', // NEW
    'book_classes_calendar', // Calendar booking (Reserve Slot / Book Classes with New Teacher)
    'tp_workspace', 'tp_workspace_admin',
  ],
  [ROLES.ADMIN]: [
    'view_dashboard', 'send_emails', 'view_audit',
    'use_persona_tool', 'view_reports', 'send_generic_emails',
    'manage_invoices', 'run_audit_center', 'manage_settings', 'use_ai_pm',
    'tp_workspace', 'tp_workspace_admin'
  ],
  [ROLES.USER]: [
    'view_dashboard', 'send_emails', 'view_audit',
    'use_persona_tool', 'view_reports', 'send_generic_emails',
    'manage_invoices', 'run_audit_center', 'use_ai_pm'
  ],
  // TP managers: only their own teachers' Teacher Intelligence / Persona / upskilling requests (enforced in TPWorkspaceService.js)
  [ROLES.TP_MANAGER]: ['tp_workspace', 'use_persona_tool'],
  [ROLES.GUEST]: ['view_dashboard']
};

// =============================================
// CORE SYSTEM FUNCTIONS
// =============================================
function doGet(e) {
  Logger.log('doGet called with parameters: ' + JSON.stringify(e?.parameter));

  // --- Tracking Pixel Route ---
  if (e && e.parameter && e.parameter.page === 'track') {
    return handleTrackingPixel(e.parameter.id);
  }

  // --- Public JSON API for the statically-hosted Address Form (Firebase) ---
  // Lets the page served from jetlearn-kit-links.web.app fetch() learner data
  // cross-origin. Apps Script web apps allow cross-origin GET by default.
  if (e && e.parameter && e.parameter.api === 'addressFormContext') {
    var apiJlid = String(e.parameter.jlid || '').replace(/^"+|"+$/g, '').trim();
    try { recordKitAddressLinkOpen(apiJlid); } catch(oe) { Logger.log('[doGet] recordKitAddressLinkOpen failed: ' + oe.message); }
    // Cache the (slow, 2 chained HubSpot round-trips) result for 3 minutes —
    // a parent reopening the link, hitting back/forward, or a chat-app link
    // preview crawler re-fetching it all skip straight to a cache hit instead
    // of paying the HubSpot latency again.
    var cache = CacheService.getScriptCache();
    var cacheKey = 'addrFormCtx_' + apiJlid.toUpperCase();
    var cached = apiJlid ? cache.get(cacheKey) : null;
    var ctx;
    if (cached) {
      ctx = JSON.parse(cached);
    } else {
      ctx = getAddressFormContext(apiJlid);
      if (ctx && ctx.success) {
        try { cache.put(cacheKey, JSON.stringify(ctx), 21600); } catch(ce) {}
      }
    }
    return ContentService.createTextOutput(JSON.stringify(ctx)).setMimeType(ContentService.MimeType.JSON);
  }

  // --- Public JSON API for the statically-hosted Kit Tracking page (Firebase) ---
  if (e && e.parameter && e.parameter.api === 'trackContext') {
    var trackJlid = String(e.parameter.jlid || '').replace(/^"+|"+$/g, '').trim();
    var trackCtx = getKitTrackContextCached(trackJlid);
    return ContentService.createTextOutput(JSON.stringify(trackCtx)).setMimeType(ContentService.MimeType.JSON);
  }

  // --- Public JSON API for the statically-hosted "My Certificates" page (Firebase) ---
  if (e && e.parameter && e.parameter.api === 'myCertificates') {
    var certJlid = String(e.parameter.jlid || '').replace(/^"+|"+$/g, '').trim();
    var certCtx = getCertificatesForJlid(certJlid);
    return ContentService.createTextOutput(JSON.stringify(certCtx)).setMimeType(ContentService.MimeType.JSON);
  }

  // --- Teacher Portal: JSON API for CCTC migration status ---
  if (e && e.parameter && e.parameter.api === 'teacherMigrations') {
    var tmTeacher = String(e.parameter.teacher || '').trim();
    var tmData    = getTeacherCctcMigrations(tmTeacher);
    var tmOut     = ContentService.createTextOutput(JSON.stringify(tmData)).setMimeType(ContentService.MimeType.JSON);
    return tmOut;
  }

  // --- Teacher Portal: resolve email → teacher identity ---
  if (e && e.parameter && e.parameter.api === 'teacherByEmail') {
    var teEmail = String(e.parameter.email || '').trim().toLowerCase();
    return ContentService.createTextOutput(JSON.stringify(resolveTeacherByEmail(teEmail))).setMimeType(ContentService.MimeType.JSON);
  }

  // --- Teacher Portal: full dashboard (active learners + CCTC status) ---
  if (e && e.parameter && e.parameter.api === 'teacherDashboard') {
    var tdTeacher = String(e.parameter.teacher || '').trim();
    return ContentService.createTextOutput(JSON.stringify(getTeacherDashboard(tdTeacher))).setMimeType(ContentService.MimeType.JSON);
  }

  // --- Admin Portal: all CCTC migrations across all teachers ---
  if (e && e.parameter && e.parameter.api === 'adminDashboard') {
    return ContentService.createTextOutput(JSON.stringify(getAdminMigrationDashboard())).setMimeType(ContentService.MimeType.JSON);
  }

  // --- Admin Portal: resolve admin email ---
  if (e && e.parameter && e.parameter.api === 'adminByEmail') {
    var aeEmail = String(e.parameter.email || '').trim().toLowerCase();
    var isAdmin = aeEmail.endsWith('@jet-learn.com');
    if (isAdmin) return ContentService.createTextOutput(JSON.stringify({ success: true, role: 'admin', name: aeEmail.split('@')[0].replace('.', ' ').replace(/\b\w/g, function(c) { return c.toUpperCase(); }) })).setMimeType(ContentService.MimeType.JSON);
    return ContentService.createTextOutput(JSON.stringify({ success: false, message: 'Not an admin email' })).setMimeType(ContentService.MimeType.JSON);
  }

  // --- Teacher Portal: active teachers list ---
  if (e && e.parameter && e.parameter.api === 'activeTeachers') {
    try {
      var atSS   = SpreadsheetApp.openById(CONFIG.MIGRATION_SHEET_ID);
      var atSheet = atSS.getSheetByName(CONFIG.SHEETS.TEACHER_HS_DATA);
      if (!atSheet) {
        return ContentService.createTextOutput(JSON.stringify({ success: false, message: 'Sheet not found: ' + CONFIG.SHEETS.TEACHER_HS_DATA })).setMimeType(ContentService.MimeType.JSON);
      }
      var atData = atSheet.getDataRange().getValues();
      var atNames = [];
      if (atData && atData.length > 1) {
        var atHdr = atData[0].map(function(h) { return String(h).trim().toLowerCase(); });
        var nameIdx   = atHdr.indexOf('name');
        var statusIdx = atHdr.indexOf('teacher_active_status');
        for (var i = 1; i < atData.length; i++) {
          var row = atData[i];
          var status = statusIdx >= 0 ? String(row[statusIdx] || '').trim().toLowerCase() : '';
          var name   = nameIdx   >= 0 ? String(row[nameIdx]   || '').trim()               : '';
          var isActive = statusIdx < 0
            || status === 'active' || status === 'true' || status === 'yes' || status === '1';
          if (name && isActive) atNames.push(name);
        }
      }
      atNames.sort();
      return ContentService.createTextOutput(JSON.stringify({ success: true, teachers: atNames })).setMimeType(ContentService.MimeType.JSON);
    } catch(atErr) {
      return ContentService.createTextOutput(JSON.stringify({ success: false, message: atErr.message })).setMimeType(ContentService.MimeType.JSON);
    }
  }

  // --- Teacher Portal: page route ---
  if (e && e.parameter && e.parameter.page === 'teacherPortal') {
    var tpTemplate = HtmlService.createTemplateFromFile('TeacherPortal');
    tpTemplate.deploymentUrl = ScriptApp.getService().getUrl();
    try {
      var tpTeachers = getTeacherData()
        .filter(function(t) { return t.active; })
        .map(function(t) { return t.name; })
        .sort();
      tpTemplate.teachers = JSON.stringify(tpTeachers);
    } catch(tpErr) { tpTemplate.teachers = '[]'; }
    return tpTemplate.evaluate()
      .setTitle('JetLearn — Teacher Migration Portal')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }

  // --- Public Learner Address Form Route — redirect to Firebase hosted page ---
  if (e && e.parameter && e.parameter.page === 'addressForm') {
    var jlidParam = String(e.parameter.r || e.parameter.jlid || '').replace(/^"+|"+$/g, '').trim().toUpperCase();
    var nameParam  = String(e.parameter.name || '').trim();
    var firebaseUrl = 'https://jetlearn-kit-links.web.app/kit/' + encodeURIComponent(jlidParam);
    if (nameParam) firebaseUrl += '?name=' + encodeURIComponent(nameParam.split(/\s+/)[0]);
    return HtmlService.createHtmlOutput(
      '<meta http-equiv="refresh" content="0;url=' + firebaseUrl + '">' +
      '<script>location.replace(' + JSON.stringify(firebaseUrl) + ');</script>' +
      '<p>Redirecting… <a href="' + firebaseUrl + '">Click here if not redirected.</a></p>'
    ).setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }

  // --- Standard Page Serving Route ---
  // Reset Caches on new request
  if (typeof _sheetDataCache !== 'undefined') _sheetDataCache = {};
  if (typeof _spreadsheetCache !== 'undefined') _spreadsheetCache = {};

  try {
    const page = e?.parameter?.page || 'index';
    const monthParam = e?.parameter?.month || null;
    const perspectiveParam = e?.parameter?.perspective || 'All';

    if (page === 'report') {
      let reportDate;
      if (monthParam && /^\d{4}-\d{2}$/.test(monthParam)) {
          const [year, month] = monthParam.split('-').map(Number);
          reportDate = new Date(year, month - 1, 1);
      } else {
          const today = new Date();
          reportDate = new Date(today.getFullYear(), today.getMonth() - 1, 1);
      }
      const currentMonth = reportDate.getMonth();
      const currentYear = reportDate.getFullYear();
      const previousMonthDate = new Date(currentYear, currentMonth, 0);
      const previousMonth = previousMonthDate.getMonth();
      const previousMonthYear = previousMonthDate.getFullYear();

      const reportData = generateMonthlyReport(currentMonth, currentYear, perspectiveParam);
      const previousMonthReportData = generateMonthlyReport(previousMonth, previousMonthYear, perspectiveParam);
      reportData.previousMonth = previousMonthReportData;
      
      const aiInsights = getAIGeneratedInsights(reportData, previousMonthReportData);
      reportData.aiInsights = aiInsights;
      
      const template = HtmlService.createTemplateFromFile('Report');
      template.reportData = reportData;
      template.currentPerspective = perspectiveParam;

      return template.evaluate()
      .setTitle('JetLearn Operation System')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
      .setSandboxMode(HtmlService.SandboxMode.NATIVE);

        }
    
    const template = HtmlService.createTemplateFromFile('Index');
    template.resetToken = e?.parameter?.resetToken || '';

    // GAS Workspace native auth — get signed-in user's email directly
    var activeEmail = '';
    try { activeEmail = Session.getActiveUser().getEmail() || ''; } catch(ee) {}
    template.activeUserEmail = activeEmail;
    // Google's own account screen, returning to this app. Used by "Use another account" on the login page.
    var appUrl = '';
    try { appUrl = ScriptApp.getService().getUrl() || ''; } catch(ue) {}
    template.accountChooserUrl = appUrl ? 'https://accounts.google.com/AccountChooser?continue=' + encodeURIComponent(appUrl) : '';

    // Currency rates loaded async on client after page serves — do NOT block doGet
    template.currencyRatesJson = JSON.stringify(_CURRENCY_FALLBACK_RATES);

    return template.evaluate()
      .setTitle('JetLearn Operation System')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');

  } catch (error) {
    Logger.log('Error in doGet: ' + error.message);
      return HtmlService.createHtmlOutput(
            '<div style="font-family:sans-serif;padding:40px;text-align:center;">' +
            '<h2 style="color:#c0392b;">Something went wrong</h2>' +
            '<p style="color:#555;">Please try refreshing the page. If the problem persists, contact your system administrator.</p>' +
            '</div>'
    );
  }
}

// =============================================
// SYSTEM INITIALIZATION & DATA FETCHING
// =============================================

function initializeSystem() {
  Logger.log('Initializing Migration System');

  try {
    // Migration Sheet — stable reference data
    getOrCreateSheet(CONFIG.SHEETS.TEACHER_DATA);
    getOrCreateSheet(CONFIG.SHEETS.COURSE_NAME);
    getOrCreateSheet(CONFIG.SHEETS.USER_PROFILES);
    getOrCreateSheet(CONFIG.SHEETS.TEACHER_COURSES);
    getOrCreateSheet(CONFIG.SHEETS.COURSE_PROGRESS_SUMMARY);
    const invoiceProductsSheet = getOrCreateSheet(CONFIG.SHEETS.INVOICE_PRODUCTS);

    // App Data Sheet — logs that grow over time
    const auditSheet        = getOrCreateAppDataSheet(CONFIG.APP_DATA_SHEETS.AUDIT_LOG);
    const userActivitySheet = getOrCreateAppDataSheet(CONFIG.APP_DATA_SHEETS.USER_ACTIVITY_LOG);
    const tasksSheet        = getOrCreateAppDataSheet(CONFIG.APP_DATA_SHEETS.TASKS);
    const apiFailureSheet   = getOrCreateAppDataSheet(CONFIG.APP_DATA_SHEETS.API_FAILURE_LOG);
    const apiDailySummarySheet = getOrCreateAppDataSheet(CONFIG.APP_DATA_SHEETS.API_DAILY_SUMMARY);

    const userProfilesData = _getCachedSheetData(CONFIG.SHEETS.USER_PROFILES);
    if (userProfilesData.length <= 1) {
      createDefaultUsers();
    }

    if (auditSheet.getLastRow() === 0 || auditSheet.getRange('A1').isBlank()) {
      auditSheet.appendRow([
        'Timestamp', 'Action', 'JLID', 'Learner', 'Old Teacher', 'New Teacher', 'Course', 'Status', 'Notes', 'Session ID', 'Reason for Migration', 'Intervened By'
      ]);
    }

    const courseProgressSheet = _getSpreadsheet(CONFIG.MIGRATION_SHEET_ID).getSheetByName(CONFIG.SHEETS.COURSE_PROGRESS_SUMMARY);
    if (courseProgressSheet.getLastRow() === 0 || courseProgressSheet.getRange('A1').isBlank()) {
      courseProgressSheet.appendRow(['Course Name', 'Not Onboarded', '1-10%', '11-20%', '21-30%', '31-40%', '41-50%', '51-60%', '61-70%', '71-80%', '81-90%', '91-99%', '100%']);
    }

    if (userActivitySheet.getLastRow() === 0 || userActivitySheet.getRange('A1').isBlank()) {
      userActivitySheet.appendRow(['Timestamp', 'Username', 'Action', 'Details', 'UserEmail']);
    }

    if (tasksSheet.getLastRow() === 0 || tasksSheet.getRange('A1').isBlank()) {
      tasksSheet.appendRow(['Task ID', 'Created', 'Learner JLID', 'Learner Name', 'Task Description', 'Assigned To', 'Status', 'Due Date', 'Notes']);
    }

    if (invoiceProductsSheet.getLastRow() === 0 || invoiceProductsSheet.getRange('A1').isBlank()) {
        invoiceProductsSheet.appendRow(['Plan Name', 'Base Price EUR', 'Base Price GBP', 'Base Price USD', 'Base Price INR', 'Months Tenure', 'Default Sessions', 'Installment Count', 'Fixed Classes']); 
        invoiceProductsSheet.appendRow(['Credit Transfer', 0.00, 0.00, 0.00, 0, 1, 1, 1, 0]); 
        invoiceProductsSheet.appendRow(['GCSE Custom Revision', 0.00, 0.00, 0.00, 0, 1, 1, 1, 0]);
        invoiceProductsSheet.appendRow(['GCSE Programming + Algorithms', 0.00, 0.00, 0.00, 0, 1, 1, 1, 0]);
        invoiceProductsSheet.appendRow(['GCSE AC', 1788.00, 1500.00, 2000.00, 166667, 12, 1, 1, 48]); 
        invoiceProductsSheet.appendRow(['GCSE NC', 1788.00, 1500.00, 2000.00, 166667, 12, 1, 1, 48]);
        invoiceProductsSheet.appendRow(['PRM', 149.00, 125.00, 167.00, 13889, 1, 1, 1, 0]);

        invoiceProductsSheet.appendRow(['3 Years', 5364.00, 4500.00, 6000.00, 500000, 36, 1, 1, 144]); 
        invoiceProductsSheet.appendRow(['2 Years', 3576.00, 3000.00, 4000.00, 333333, 24, 1, 1, 96]); 
        invoiceProductsSheet.appendRow(['Annual', 1788.00, 1500.00, 2000.00, 166667, 12, 1, 1, 48]); 
        invoiceProductsSheet.appendRow(['Half-Yearly', 894.00, 750.00, 1000.00, 83333, 6, 1, 1, 24]); 
        invoiceProductsSheet.appendRow(['Quarterly', 447.00, 375.00, 500.00, 41667, 3, 1, 3, 12]); 
        invoiceProductsSheet.appendRow(['Monthly', 149.00, 125.00, 167.00, 13889, 1, 1, 1, 0]); 
    }

    // ── Kit Tracking daily trigger ────────────────────────────────────────
    setupKitTrackingTrigger();

    // ── Kit address auto-poll (every 30 min) ──────────────────────────────
    setupKitAddressPollTrigger();

    // ── Parent Will Buy daily trigger ─────────────────────────────────────
    setupParentWillBuyTrigger();

    // ── Email Queue daily trigger ─────────────────────────────────────────
    setupEmailQueueTrigger();

    // ── Dashboard cache warmer — every 10 minutes ─────────────────────────
    setupCacheWarmerTrigger();

    Logger.log('System initialization completed successfully');
    return { success: true, message: 'System initialized successfully' };
  } catch (error) {
    Logger.log('System initialization failed: ' + error.message);
    return { success: false, message: 'Initialization failed: ' + error.message };
  }
}

// Maps every entry in `timezones` above to an IANA tz so booking offsets can be
// computed DST-aware via _tzOffsetHours, regardless of which zone is selected.
var TIMEZONE_IANA_MAP = {
  '(GMT-12:00) International Date Line West': 'Etc/GMT+12',
  '(GMT-11:00) Coordinated Universal Time-11': 'Etc/GMT+11',
  '(GMT-10:00) Hawaii': 'Pacific/Honolulu',
  '(GMT-09:00) Alaska': 'America/Anchorage',
  '(GMT-08:00) Baja California': 'America/Tijuana',
  '(GMT-08:00) Pacific Time (US & Canada)': 'America/Los_Angeles',
  '(GMT-07:00) Arizona': 'America/Phoenix',
  '(GMT-07:00) Chihuahua, La Paz, Mazatlan': 'America/Chihuahua',
  '(GMT-07:00) Mountain Time (US & Canada)': 'America/Denver',
  '(GMT-06:00) Central America': 'America/Guatemala',
  '(GMT-06:00) Central Time (US & Canada)': 'America/Chicago',
  '(GMT-06:00) Guadalajara, Mexico City, Monterrey': 'America/Mexico_City',
  '(GMT-06:00) Saskatchewan': 'America/Regina',
  '(GMT-05:00) Bogota, Lima, Quito': 'America/Bogota',
  '(GMT-05:00) Eastern Time (US & Canada)': 'America/New_York',
  '(GMT-05:00) Indiana (East)': 'America/Indiana/Indianapolis',
  '(GMT-04:30) Caracas': 'America/Caracas',
  '(GMT-04:00) Asuncion': 'America/Asuncion',
  '(GMT-04:00) Atlantic Time (Canada)': 'America/Halifax',
  '(GMT-04:00) Cuiaba': 'America/Cuiaba',
  '(GMT-04:00) Georgetown, La Paz, Manaus, San Juan': 'America/La_Paz',
  '(GMT-04:00) Santiago': 'America/Santiago',
  '(GMT-03:30) Newfoundland': 'America/St_Johns',
  '(GMT-03:00) Brasilia': 'America/Sao_Paulo',
  '(GMT-03:00) Buenos Aires': 'America/Argentina/Buenos_Aires',
  '(GMT-03:00) Cayenne, Fortaleza': 'America/Cayenne',
  '(GMT-03:00) Greenland': 'America/Godthab',
  '(GMT-03:00) Montevideo': 'America/Montevideo',
  '(GMT-03:00) Salvador': 'America/Bahia',
  '(GMT-02:00) Coordinated Universal Time-02': 'Etc/GMT+2',
  '(GMT-01:00) Azores': 'Atlantic/Azores',
  '(GMT-01:00) Cape Verde Is.': 'Atlantic/Cape_Verde',
  '(GMT+00:00) Casablanca': 'Africa/Casablanca',
  '(GMT+00:00) Coordinated Universal Time': 'Etc/UTC',
  '(GMT+00:00) Dublin, Edinburgh, Lisbon, London': 'Europe/London',
  '(GMT+00:00) Monrovia, Reykjavik': 'Atlantic/Reykjavik',
  '(GMT+01:00) Amsterdam, Berlin, Bern, Rome, Stockholm, Vienna': 'Europe/Berlin',
  '(GMT+01:00) Belgrade, Bratislava, Budapest, Ljubljana, Prague': 'Europe/Belgrade',
  '(GMT+01:00) Brussels, Copenhagen, Madrid, Paris': 'Europe/Paris',
  '(GMT+01:00) Sarajevo, Skopje, Warsaw, Zagreb': 'Europe/Warsaw',
  '(GMT+01:00) West Central Africa': 'Africa/Lagos',
  '(GMT+01:00) Windhoek': 'Africa/Windhoek',
  '(GMT+02:00) Amman': 'Asia/Amman',
  '(GMT+02:00) Athens, Bucharest': 'Europe/Athens',
  '(GMT+02:00) Beirut': 'Asia/Beirut',
  '(GMT+02:00) Cairo': 'Africa/Cairo',
  '(GMT+02:00) Damascus': 'Asia/Damascus',
  '(GMT+02:00) E. Europe': 'Europe/Chisinau',
  '(GMT+02:00) Harare, Pretoria': 'Africa/Johannesburg',
  '(GMT+02:00) Helsinki, Kyiv, Riga, Sofia, Tallinn, Vilnius': 'Europe/Helsinki',
  '(GMT+02:00) Istanbul': 'Europe/Istanbul',
  '(GMT+02:00) Jerusalem': 'Asia/Jerusalem',
  '(GMT+02:00) Kaliningrad': 'Europe/Kaliningrad',
  '(GMT+02:00) Tripoli': 'Africa/Tripoli',
  '(GMT+03:00) Baghdad': 'Asia/Baghdad',
  '(GMT+03:00) Kuwait, Riyadh': 'Asia/Riyadh',
  '(GMT+03:00) Minsk': 'Europe/Minsk',
  '(GMT+03:00) Moscow, St. Petersburg, Volgograd': 'Europe/Moscow',
  '(GMT+03:00) Nairobi': 'Africa/Nairobi',
  '(GMT+03:30) Tehran': 'Asia/Tehran',
  '(GMT+04:00) Abu Dhabi, Muscat': 'Asia/Dubai',
  '(GMT+04:00) Baku': 'Asia/Baku',
  '(GMT+04:00) Izhevsk, Samara': 'Europe/Samara',
  '(GMT+04:00) Port Louis': 'Indian/Mauritius',
  '(GMT+04:00) Tbilisi': 'Asia/Tbilisi',
  '(GMT+04:00) Yerevan': 'Asia/Yerevan',
  '(GMT+04:30) Kabul': 'Asia/Kabul',
  '(GMT+05:00) Ashgabat, Tashkent': 'Asia/Tashkent',
  '(GMT+05:00) Ekaterinburg': 'Asia/Yekaterinburg',
  '(GMT+05:00) Islamabad, Karachi': 'Asia/Karachi',
  '(GMT+05:30) Chennai, Kolkata, Mumbai, New Delhi': 'Asia/Kolkata',
  '(GMT+05:30) Sri Jayawardenepura': 'Asia/Colombo',
  '(GMT+05:45) Kathmandu': 'Asia/Kathmandu',
  '(GMT+06:00) Astana': 'Asia/Almaty',
  '(GMT+06:00) Dhaka': 'Asia/Dhaka',
  '(GMT+06:00) Novosibirsk': 'Asia/Novosibirsk',
  '(GMT+06:30) Yangon (Rangoon)': 'Asia/Yangon',
  '(GMT+07:00) Bangkok, Hanoi, Jakarta': 'Asia/Bangkok',
  '(GMT+07:00) Krasnoyarsk': 'Asia/Krasnoyarsk',
  '(GMT+08:00) Beijing, Chongqing, Hong Kong, Urumqi': 'Asia/Shanghai',
  '(GMT+08:00) Irkutsk': 'Asia/Irkutsk',
  '(GMT+08:00) Kuala Lumpur, Singapore': 'Asia/Singapore',
  '(GMT+08:00) Perth': 'Australia/Perth',
  '(GMT+08:00) Taipei': 'Asia/Taipei',
  '(GMT+08:00) Ulaanbaatar': 'Asia/Ulaanbaatar',
  '(GMT+09:00) Osaka, Sapporo, Tokyo': 'Asia/Tokyo',
  '(GMT+09:00) Seoul': 'Asia/Seoul',
  '(GMT+09:00) Yakutsk': 'Asia/Yakutsk',
  '(GMT+09:30) Adelaide': 'Australia/Adelaide',
  '(GMT+09:30) Darwin': 'Australia/Darwin',
  '(GMT+10:00) Brisbane': 'Australia/Brisbane',
  '(GMT+10:00) Canberra, Melbourne, Sydney': 'Australia/Sydney',
  '(GMT+10:00) Guam, Port Moresby': 'Pacific/Guam',
  '(GMT+10:00) Hobart': 'Australia/Hobart',
  '(GMT+10:00) Vladivostok': 'Asia/Vladivostok',
  '(GMT+11:00) Chokurdakh': 'Asia/Srednekolymsk',
  '(GMT+11:00) Magadan': 'Asia/Magadan',
  '(GMT+11:00) Solomon Is., New Caledonia': 'Pacific/Guadalcanal',
  '(GMT+12:00) Anadyr, Petropavlovsk-Kamchatsky': 'Asia/Kamchatka',
  '(GMT+12:00) Auckland, Wellington': 'Pacific/Auckland',
  '(GMT+12:00) Coordinated Universal Time+12': 'Etc/GMT-12',
  '(GMT+12:00) Fiji': 'Pacific/Fiji',
  '(GMT+13:00) Nuku\'alofa': 'Pacific/Tongatapu',
  '(GMT+13:00) Samoa': 'Pacific/Apia'
};

// Country name (from HubSpot's `country` deal property, lowercase) → IANA timezone.
// Used ONLY as a fallback when the deal/ticket has no explicit timezone set — a best
// guess so the booking timezone isn't left blank, not a substitute for the real value.
// Large multi-zone countries (US, Canada, Russia, Australia) map to their most common
// JetLearn market zone; prefer an explicit timezone over this whenever one is available.
var COUNTRY_IANA_MAP = {
  'india': 'Asia/Kolkata',
  'sri lanka': 'Asia/Colombo',
  'pakistan': 'Asia/Karachi',
  'bangladesh': 'Asia/Dhaka',
  'nepal': 'Asia/Kathmandu',
  'uae': 'Asia/Dubai', 'united arab emirates': 'Asia/Dubai',
  'saudi arabia': 'Asia/Riyadh',
  'qatar': 'Asia/Qatar',
  'kuwait': 'Asia/Kuwait',
  'bahrain': 'Asia/Bahrain',
  'oman': 'Asia/Muscat',
  'singapore': 'Asia/Singapore',
  'malaysia': 'Asia/Kuala_Lumpur',
  'indonesia': 'Asia/Jakarta',
  'philippines': 'Asia/Manila',
  'thailand': 'Asia/Bangkok',
  'vietnam': 'Asia/Ho_Chi_Minh',
  'hong kong': 'Asia/Hong_Kong',
  'china': 'Asia/Shanghai',
  'japan': 'Asia/Tokyo',
  'south korea': 'Asia/Seoul',
  'taiwan': 'Asia/Taipei',
  'united kingdom': 'Europe/London', 'uk': 'Europe/London',
  'ireland': 'Europe/Dublin',
  'germany': 'Europe/Berlin',
  'france': 'Europe/Paris',
  'spain': 'Europe/Madrid',
  'italy': 'Europe/Rome',
  'netherlands': 'Europe/Amsterdam',
  'belgium': 'Europe/Brussels',
  'switzerland': 'Europe/Zurich',
  'austria': 'Europe/Vienna',
  'sweden': 'Europe/Stockholm',
  'norway': 'Europe/Oslo',
  'denmark': 'Europe/Copenhagen',
  'finland': 'Europe/Helsinki',
  'poland': 'Europe/Warsaw',
  'portugal': 'Europe/Lisbon',
  'turkey': 'Europe/Istanbul',
  'greece': 'Europe/Athens',
  'russia': 'Europe/Moscow',
  'egypt': 'Africa/Cairo',
  'nigeria': 'Africa/Lagos',
  'kenya': 'Africa/Nairobi',
  'south africa': 'Africa/Johannesburg',
  'united states': 'America/New_York', 'usa': 'America/New_York', 'us': 'America/New_York',
  'canada': 'America/Toronto',
  'mexico': 'America/Mexico_City',
  'brazil': 'America/Sao_Paulo',
  'argentina': 'America/Argentina/Buenos_Aires',
  'chile': 'America/Santiago',
  'colombia': 'America/Bogota',
  'peru': 'America/Lima',
  'australia': 'Australia/Sydney',
  'new zealand': 'Pacific/Auckland'
};

// Resolves a best-guess IANA timezone for a deal, preferring an explicit GMT-label
// timezone (via TIMEZONE_IANA_MAP) over a country-based fallback (via COUNTRY_IANA_MAP).
// Returns '' if neither can be resolved.
function _resolveIanaFromTimezoneOrCountry(gmtLabel, country) {
  if (gmtLabel) {
    var norm = String(gmtLabel).replace(/GMT\s*([+-])\s*(\d{1,2}):(\d{2})/, function(_, s, h, m) {
      return 'GMT' + s + (h.length < 2 ? '0' + h : h) + ':' + m;
    }).trim();
    for (var key in TIMEZONE_IANA_MAP) {
      var keyNorm = String(key).replace(/GMT\s*([+-])\s*(\d{1,2}):(\d{2})/, function(_, s, h, m) {
        return 'GMT' + s + (h.length < 2 ? '0' + h : h) + ':' + m;
      }).trim();
      if (keyNorm === norm) return TIMEZONE_IANA_MAP[key];
    }
  }
  if (country) {
    var c = String(country).toLowerCase().trim();
    if (COUNTRY_IANA_MAP[c]) return COUNTRY_IANA_MAP[c];
  }
  return '';
}

function getCommunicationPageData() {
  Logger.log('getCommunicationPageData called');
  try {
    const teachers = getActiveTeachers();
    const courses = getCourseNames();
    const tpManagers = getTPManagers();
    const invoiceProducts = getInvoiceProductsData(); // Fetch invoice products

    const allTeacherData = getTeacherData(); 
    const clsManagers = new Set(allTeacherData.map(t => String(t.clsManagerResponsible || '').trim()).filter(name => name !== ''));
    
    // NEW: Comprehensive Timezone List
    const timezones = [
      '(GMT-12:00) International Date Line West', '(GMT-11:00) Coordinated Universal Time-11', '(GMT-10:00) Hawaii', '(GMT-09:00) Alaska', 
      '(GMT-08:00) Baja California', '(GMT-08:00) Pacific Time (US & Canada)', '(GMT-07:00) Arizona', '(GMT-07:00) Chihuahua, La Paz, Mazatlan', 
      '(GMT-07:00) Mountain Time (US & Canada)', '(GMT-06:00) Central America', '(GMT-06:00) Central Time (US & Canada)', 
      '(GMT-06:00) Guadalajara, Mexico City, Monterrey', '(GMT-06:00) Saskatchewan', '(GMT-05:00) Bogota, Lima, Quito', 
      '(GMT-05:00) Eastern Time (US & Canada)', '(GMT-05:00) Indiana (East)', '(GMT-04:30) Caracas', '(GMT-04:00) Asuncion', 
      '(GMT-04:00) Atlantic Time (Canada)', '(GMT-04:00) Cuiaba', '(GMT-04:00) Georgetown, La Paz, Manaus, San Juan', '(GMT-04:00) Santiago', 
      '(GMT-03:30) Newfoundland', '(GMT-03:00) Brasilia', '(GMT-03:00) Buenos Aires', '(GMT-03:00) Cayenne, Fortaleza', '(GMT-03:00) Greenland', 
      '(GMT-03:00) Montevideo', '(GMT-03:00) Salvador', '(GMT-02:00) Coordinated Universal Time-02', '(GMT-01:00) Azores', '(GMT-01:00) Cape Verde Is.', 
      '(GMT+00:00) Casablanca', '(GMT+00:00) Coordinated Universal Time', '(GMT+00:00) Dublin, Edinburgh, Lisbon, London', 
      '(GMT+00:00) Monrovia, Reykjavik', '(GMT+01:00) Amsterdam, Berlin, Bern, Rome, Stockholm, Vienna', 
      '(GMT+01:00) Belgrade, Bratislava, Budapest, Ljubljana, Prague', '(GMT+01:00) Brussels, Copenhagen, Madrid, Paris', 
      '(GMT+01:00) Sarajevo, Skopje, Warsaw, Zagreb', '(GMT+01:00) West Central Africa', '(GMT+01:00) Windhoek', '(GMT+02:00) Amman', 
      '(GMT+02:00) Athens, Bucharest', '(GMT+02:00) Beirut', '(GMT+02:00) Cairo', '(GMT+02:00) Damascus', '(GMT+02:00) E. Europe', 
      '(GMT+02:00) Harare, Pretoria', '(GMT+02:00) Helsinki, Kyiv, Riga, Sofia, Tallinn, Vilnius', '(GMT+02:00) Istanbul', 
      '(GMT+02:00) Jerusalem', '(GMT+02:00) Kaliningrad', '(GMT+02:00) Tripoli', '(GMT+03:00) Baghdad', '(GMT+03:00) Kuwait, Riyadh', '(GMT+03:00) Minsk', 
      '(GMT+03:00) Moscow, St. Petersburg, Volgograd', '(GMT+03:00) Nairobi', '(GMT+03:30) Tehran', '(GMT+04:00) Abu Dhabi, Muscat', '(GMT+04:00) Baku', 
      '(GMT+04:00) Izhevsk, Samara', '(GMT+04:00) Port Louis', '(GMT+04:00) Tbilisi', '(GMT+04:00) Yerevan', '(GMT+04:30) Kabul', 
      '(GMT+05:00) Ashgabat, Tashkent', '(GMT+05:00) Ekaterinburg', '(GMT+05:00) Islamabad, Karachi', '(GMT+05:30) Chennai, Kolkata, Mumbai, New Delhi', 
      '(GMT+05:30) Sri Jayawardenepura', '(GMT+05:45) Kathmandu', '(GMT+06:00) Astana', '(GMT+06:00) Dhaka', '(GMT+06:00) Novosibirsk', 
      '(GMT+06:30) Yangon (Rangoon)', '(GMT+07:00) Bangkok, Hanoi, Jakarta', '(GMT+07:00) Krasnoyarsk', 
      '(GMT+08:00) Beijing, Chongqing, Hong Kong, Urumqi', '(GMT+08:00) Irkutsk', '(GMT+08:00) Kuala Lumpur, Singapore', '(GMT+08:00) Perth', 
      '(GMT+08:00) Taipei', '(GMT+08:00) Ulaanbaatar', '(GMT+09:00) Osaka, Sapporo, Tokyo', '(GMT+09:00) Seoul', '(GMT+09:00) Yakutsk', 
      '(GMT+09:30) Adelaide', '(GMT+09:30) Darwin', '(GMT+10:00) Brisbane', '(GMT+10:00) Canberra, Melbourne, Sydney', 
      '(GMT+10:00) Guam, Port Moresby', '(GMT+10:00) Hobart', '(GMT+10:00) Vladivostok', '(GMT+11:00) Chokurdakh', '(GMT+11:00) Magadan', 
      '(GMT+11:00) Solomon Is., New Caledonia', '(GMT+12:00) Anadyr, Petropavlovsk-Kamchatsky', '(GMT+12:00) Auckland, Wellington', 
      '(GMT+12:00) Coordinated Universal Time+12', '(GMT+12:00) Fiji', '(GMT+13:00) Nuku\'alofa', '(GMT+13:00) Samoa'
    ];

    return {
      success: true,
      teachers: teachers,
      courses: courses,
      tpManagers: tpManagers,
      clsManagers: Array.from(clsManagers).sort(),
      jetGuides: getJetGuideNames(),
      invoiceProducts: invoiceProducts,
      timezones: timezones,
      bookingTimezones: [
        { id: 'Pacific/Midway',         label: 'Pacific/Midway — UTC−11:00' },
        { id: 'Pacific/Honolulu',        label: 'Pacific/Honolulu — UTC−10:00 (Hawaii)' },
        { id: 'America/Anchorage',       label: 'America/Anchorage — UTC−09:00 (Alaska)' },
        { id: 'America/Los_Angeles',     label: 'America/Los_Angeles — UTC−08:00 (Pacific Time)' },
        { id: 'America/Denver',          label: 'America/Denver — UTC−07:00 (Mountain Time)' },
        { id: 'America/Phoenix',         label: 'America/Phoenix — UTC−07:00 (Arizona, no DST)' },
        { id: 'America/Chicago',         label: 'America/Chicago — UTC−06:00 (Central Time)' },
        { id: 'America/New_York',        label: 'America/New_York — UTC−05:00 (Eastern Time)' },
        { id: 'America/Halifax',         label: 'America/Halifax — UTC−04:00 (Atlantic Time)' },
        { id: 'America/St_Johns',        label: 'America/St_Johns — UTC−03:30 (Newfoundland)' },
        { id: 'America/Sao_Paulo',       label: 'America/Sao_Paulo — UTC−03:00 (Brazil)' },
        { id: 'America/Argentina/Buenos_Aires', label: 'America/Argentina/Buenos_Aires — UTC−03:00' },
        { id: 'Atlantic/Azores',         label: 'Atlantic/Azores — UTC−01:00' },
        { id: 'UTC',                     label: 'UTC — UTC+00:00' },
        { id: 'Europe/London',           label: 'Europe/London — UTC+00:00/+01:00 (UK / Ireland)' },
        { id: 'Europe/Lisbon',           label: 'Europe/Lisbon — UTC+00:00/+01:00 (Portugal)' },
        { id: 'Africa/Casablanca',       label: 'Africa/Casablanca — UTC+01:00 (Morocco)' },
        { id: 'Europe/Paris',            label: 'Europe/Paris — UTC+01:00/+02:00 (France / CET)' },
        { id: 'Europe/Berlin',           label: 'Europe/Berlin — UTC+01:00/+02:00 (Germany / CET)' },
        { id: 'Europe/Rome',             label: 'Europe/Rome — UTC+01:00/+02:00 (Italy)' },
        { id: 'Europe/Madrid',           label: 'Europe/Madrid — UTC+01:00/+02:00 (Spain)' },
        { id: 'Europe/Amsterdam',        label: 'Europe/Amsterdam — UTC+01:00/+02:00 (Netherlands)' },
        { id: 'Europe/Brussels',         label: 'Europe/Brussels — UTC+01:00/+02:00 (Belgium)' },
        { id: 'Europe/Zurich',           label: 'Europe/Zurich — UTC+01:00/+02:00 (Switzerland)' },
        { id: 'Europe/Warsaw',           label: 'Europe/Warsaw — UTC+01:00/+02:00 (Poland)' },
        { id: 'Europe/Stockholm',        label: 'Europe/Stockholm — UTC+01:00/+02:00 (Sweden)' },
        { id: 'Europe/Athens',           label: 'Europe/Athens — UTC+02:00/+03:00 (Greece)' },
        { id: 'Europe/Helsinki',         label: 'Europe/Helsinki — UTC+02:00/+03:00 (Finland)' },
        { id: 'Europe/Bucharest',        label: 'Europe/Bucharest — UTC+02:00/+03:00 (Romania)' },
        { id: 'Africa/Cairo',            label: 'Africa/Cairo — UTC+02:00 (Egypt)' },
        { id: 'Africa/Johannesburg',     label: 'Africa/Johannesburg — UTC+02:00 (South Africa)' },
        { id: 'Asia/Jerusalem',          label: 'Asia/Jerusalem — UTC+02:00/+03:00 (Israel)' },
        { id: 'Asia/Amman',              label: 'Asia/Amman — UTC+02:00/+03:00 (Jordan)' },
        { id: 'Asia/Beirut',             label: 'Asia/Beirut — UTC+02:00/+03:00 (Lebanon)' },
        { id: 'Europe/Moscow',           label: 'Europe/Moscow — UTC+03:00 (Russia / MSK)' },
        { id: 'Asia/Riyadh',             label: 'Asia/Riyadh — UTC+03:00 (Saudi Arabia)' },
        { id: 'Asia/Kuwait',             label: 'Asia/Kuwait — UTC+03:00 (Kuwait)' },
        { id: 'Africa/Nairobi',          label: 'Africa/Nairobi — UTC+03:00 (Kenya / EAT)' },
        { id: 'Asia/Tehran',             label: 'Asia/Tehran — UTC+03:30/+04:30 (Iran)' },
        { id: 'Asia/Dubai',              label: 'Asia/Dubai — UTC+04:00 (UAE / Gulf)' },
        { id: 'Asia/Muscat',             label: 'Asia/Muscat — UTC+04:00 (Oman)' },
        { id: 'Asia/Baku',               label: 'Asia/Baku — UTC+04:00 (Azerbaijan)' },
        { id: 'Asia/Kabul',              label: 'Asia/Kabul — UTC+04:30 (Afghanistan)' },
        { id: 'Asia/Karachi',            label: 'Asia/Karachi — UTC+05:00 (Pakistan / PKT)' },
        { id: 'Asia/Tashkent',           label: 'Asia/Tashkent — UTC+05:00 (Uzbekistan)' },
        { id: 'Asia/Kolkata',            label: 'Asia/Kolkata — UTC+05:30 (India / IST)' },
        { id: 'Asia/Colombo',            label: 'Asia/Colombo — UTC+05:30 (Sri Lanka)' },
        { id: 'Asia/Kathmandu',          label: 'Asia/Kathmandu — UTC+05:45 (Nepal)' },
        { id: 'Asia/Dhaka',              label: 'Asia/Dhaka — UTC+06:00 (Bangladesh)' },
        { id: 'Asia/Almaty',             label: 'Asia/Almaty — UTC+06:00 (Kazakhstan)' },
        { id: 'Asia/Yangon',             label: 'Asia/Yangon — UTC+06:30 (Myanmar)' },
        { id: 'Asia/Bangkok',            label: 'Asia/Bangkok — UTC+07:00 (Thailand / ICT)' },
        { id: 'Asia/Jakarta',            label: 'Asia/Jakarta — UTC+07:00 (Indonesia / WIB)' },
        { id: 'Asia/Singapore',          label: 'Asia/Singapore — UTC+08:00 (Singapore / SGT)' },
        { id: 'Asia/Kuala_Lumpur',       label: 'Asia/Kuala_Lumpur — UTC+08:00 (Malaysia)' },
        { id: 'Asia/Hong_Kong',          label: 'Asia/Hong_Kong — UTC+08:00 (Hong Kong)' },
        { id: 'Asia/Shanghai',           label: 'Asia/Shanghai — UTC+08:00 (China / CST)' },
        { id: 'Asia/Taipei',             label: 'Asia/Taipei — UTC+08:00 (Taiwan)' },
        { id: 'Australia/Perth',         label: 'Australia/Perth — UTC+08:00 (Western Australia)' },
        { id: 'Asia/Tokyo',              label: 'Asia/Tokyo — UTC+09:00 (Japan / JST)' },
        { id: 'Asia/Seoul',              label: 'Asia/Seoul — UTC+09:00 (South Korea / KST)' },
        { id: 'Australia/Darwin',        label: 'Australia/Darwin — UTC+09:30 (Northern Territory)' },
        { id: 'Australia/Adelaide',      label: 'Australia/Adelaide — UTC+09:30/+10:30 (South Australia)' },
        { id: 'Australia/Sydney',        label: 'Australia/Sydney — UTC+10:00/+11:00 (NSW / AEST)' },
        { id: 'Australia/Melbourne',     label: 'Australia/Melbourne — UTC+10:00/+11:00 (Victoria)' },
        { id: 'Australia/Brisbane',      label: 'Australia/Brisbane — UTC+10:00 (Queensland, no DST)' },
        { id: 'Pacific/Auckland',        label: 'Pacific/Auckland — UTC+12:00/+13:00 (New Zealand)' },
        { id: 'Pacific/Fiji',            label: 'Pacific/Fiji — UTC+12:00 (Fiji)' }
      ]
    };
  } catch (error) {
    Logger.log('Error in getCommunicationPageData: ' + error.message);
    return { success: false, message: 'Failed to load form data: ' + error.message };
  }
}

function getSystemHealth() {
  Logger.log('getSystemHealth called');

  try {
    const apiUsage = getApiUsageStats();
    const apiFailures = getApiFailureLog();
    const defaultServiceStats = {
      total: 0,
      success: 0,
      fail: 0,
      lastCallAt: '',
      lastStatus: 'unknown',
      lastResponseCode: 0,
      lastError: '',
      functions: {}
    };
    const buildServiceHealth = function(serviceName) {
      const serviceStats = (apiUsage.services && apiUsage.services[serviceName]) || defaultServiceStats;
      const currentStatus = serviceStats.lastStatus === 'fail'
        ? 'error'
        : (serviceStats.total > 0 ? 'healthy' : 'idle');
      return {
        name: serviceName,
        currentStatus: currentStatus,
        hadFailuresToday: (serviceStats.fail || 0) > 0,
        callsToday: serviceStats.total || 0,
        successToday: serviceStats.success || 0,
        failToday: serviceStats.fail || 0,
        lastCallAt: serviceStats.lastCallAt || '',
        lastResponseCode: serviceStats.lastResponseCode || 0,
        lastError: serviceStats.lastError || ''
      };
    };
    const hubspotHealth = buildServiceHealth('HubSpot');
    const health = {
      spreadsheetAccess: false,
      emailService: false,
      hubspot: hubspotHealth,
      apiMonitoring: {
        date: apiUsage.date || '',
        totalCallsToday: apiUsage.total || 0,
        successToday: apiUsage.success || 0,
        failToday: apiUsage.fail || 0,
        services: apiUsage.services || {},
        failures: apiFailures || [],
        serviceHealth: {
          HubSpot: hubspotHealth,
          WATI: buildServiceHealth('WATI'),
          Gemini: buildServiceHealth('Gemini'),
          Slack: buildServiceHealth('Slack'),
          ExchangeRate: buildServiceHealth('ExchangeRate')
        }
      },
      sheets: {
        teacherData: false,
        courseName: false,
        auditLog: false,
        userProfiles: false,
        teacherCourses: false,
        personaData: false,
        courseProgressSummary: false,
        userActivityLog: false,
        tasks: false, 
        invoiceProducts: false 
      },
      emailQuota: 'N/A', 
      lastCheck: new Date().toISOString()
    };

    try {
      const migrationSpreadsheet = _getSpreadsheet(CONFIG.MIGRATION_SHEET_ID);
      health.spreadsheetAccess = true;

      // Migration Sheet — stable reference data
      if (migrationSpreadsheet.getSheetByName(CONFIG.SHEETS.TEACHER_DATA)) health.sheets.teacherData = true;
      if (migrationSpreadsheet.getSheetByName(CONFIG.SHEETS.COURSE_NAME)) health.sheets.courseName = true;
      if (migrationSpreadsheet.getSheetByName(CONFIG.SHEETS.USER_PROFILES)) health.sheets.userProfiles = true;
      if (migrationSpreadsheet.getSheetByName(CONFIG.SHEETS.TEACHER_COURSES)) health.sheets.teacherCourses = true;
      if (migrationSpreadsheet.getSheetByName(CONFIG.SHEETS.COURSE_PROGRESS_SUMMARY)) health.sheets.courseProgressSummary = true;
      if (migrationSpreadsheet.getSheetByName(CONFIG.SHEETS.INVOICE_PRODUCTS)) health.sheets.invoiceProducts = true;
      // App Data Sheet — logs
      const appDataSpreadsheet = _getSpreadsheet(CONFIG.APP_DATA_SHEET_ID);
      if (appDataSpreadsheet && appDataSpreadsheet.getSheetByName(CONFIG.APP_DATA_SHEETS.AUDIT_LOG)) health.sheets.auditLog = true;
      if (appDataSpreadsheet && appDataSpreadsheet.getSheetByName(CONFIG.APP_DATA_SHEETS.USER_ACTIVITY_LOG)) health.sheets.userActivityLog = true;
      if (appDataSpreadsheet && appDataSpreadsheet.getSheetByName(CONFIG.APP_DATA_SHEETS.TASKS)) health.sheets.tasks = true;

      try {
        const personaSpreadsheet = _getSpreadsheet(CONFIG.PERSONA_SHEET_ID);
        health.sheets.personaData = personaSpreadsheet.getSheetByName(CONFIG.SHEETS.PERSONA_DATA) !== null;
      } catch (e) {
        Logger.log('Persona spreadsheet/sheet access failed: ' + e.message);
      }

    } catch (error) {
      Logger.log('Migration Spreadsheet access failed: ' + error.message);
    }

    try {
      const quota = MailApp.getRemainingDailyQuota();
      health.emailService = quota > 0;
      health.emailQuota = quota;
    } catch (error) {
      Logger.log('Email service check failed: ' + error.message);
    }

    return health;
  } catch (error) {
    Logger.log('System health check failed: ' + error.message);
    return { error: error.message };
  }
}
// ── JetGuide Sheet Helpers ────────────────────────────────────────────────────
function _getJetGuideRows() {
  try {
    const ss = SpreadsheetApp.openById(CONFIG.APP_DATA_SHEET_ID);
    const sheet = ss.getSheetByName(CONFIG.APP_DATA_SHEETS.JETGUIDE_DETAILS);
    if (!sheet) return [];
    const data = sheet.getDataRange().getValues();
    if (data.length < 2) return [];
    // Header: Name | Email | HubSpot ID | Active | Add to Class
    return data.slice(1).map(r => ({
      name:       String(r[0] || '').trim(),
      email:      String(r[1] || '').trim(),
      hubspotId:  String(r[2] || '').trim(),
      active:     String(r[3] || '').toLowerCase() === 'yes' || String(r[3] || '').toLowerCase() === 'true',
      addToClass: String(r[4] || '').toLowerCase() === 'yes' || String(r[4] || '').toLowerCase() === 'true'
    })).filter(r => r.name);
  } catch(e) {
    Logger.log('JetGuide sheet error: ' + e.message);
    return [];
  }
}

function getJetGuideNames() {
  const rows = _getJetGuideRows();
  const active = rows.filter(r => r.active).map(r => r.name).sort();
  return active.length ? active : ['Abhishek Nayak', 'Aishwarya Jain', 'Anamika Parmar', 'Satyam Mehra', 'Salima Chhatriwala', 'Sana Rais'];
}

function getJetGuideEmailMap() {
  const rows = _getJetGuideRows();
  const map = {};
  rows.forEach(r => { if (r.name && r.email) map[r.name] = r.email; });
  return map;
}

function getJetGuideDetails() {
  return _getJetGuideRows();
}

function saveJetGuide(data) {
  try {
    const ss = SpreadsheetApp.openById(CONFIG.APP_DATA_SHEET_ID);
    const sheet = ss.getSheetByName(CONFIG.APP_DATA_SHEETS.JETGUIDE_DETAILS);
    if (!sheet) return { success: false, message: 'JetGuide Details sheet not found.' };
    sheet.appendRow([
      data.name || '',
      data.email || '',
      data.hubspotId || '',
      data.active ? 'Yes' : 'No',
      data.addToClass ? 'Yes' : 'No'
    ]);
    return { success: true };
  } catch(e) {
    return { success: false, message: e.message };
  }
}

function updateJetGuideByIndex(rowIndex, updates) {
  try {
    const ss = SpreadsheetApp.openById(CONFIG.APP_DATA_SHEET_ID);
    const sheet = ss.getSheetByName(CONFIG.APP_DATA_SHEETS.JETGUIDE_DETAILS);
    if (!sheet) return { success: false, message: 'JetGuide Details sheet not found.' };
    const sheetRow = rowIndex + 2; // +1 for header, +1 for 1-based index
    if ('active' in updates) sheet.getRange(sheetRow, 4).setValue(updates.active ? 'Yes' : 'No');
    if ('addToClass' in updates) sheet.getRange(sheetRow, 5).setValue(updates.addToClass ? 'Yes' : 'No');
    if ('email' in updates) sheet.getRange(sheetRow, 2).setValue(updates.email);
    if ('hubspotId' in updates) sheet.getRange(sheetRow, 3).setValue(updates.hubspotId);
    return { success: true };
  } catch(e) {
    return { success: false, message: e.message };
  }
}
// ─────────────────────────────────────────────────────────────────────────────

const APP_VERSION = "11.19";

function getAppVersion() {
  return APP_VERSION;
}

// ── Keep-warm trigger — prevents GAS cold starts on the address form ──────────
// Run setupKeepWarmTrigger() ONCE in the GAS editor to activate.
function keepWarm() {
  // Lightweight ping — just enough to keep the V8 runtime alive.
  // Also pre-warms the script cache so the first real doGet is faster.
  Logger.log('[keepWarm] ping ' + new Date().toISOString());
}

// Run once in GAS editor to pre-warm cache for ALL currently pending address requests.
function prewarmAllPendingAddressLinks() {
  var sheet = _getKitSheet();
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) { Logger.log('[Prewarm] No rows.'); return; }
  var raw = sheet.getRange(2, 1, lastRow - 1, KIT_LAST_COL).getValues();
  var cache = CacheService.getScriptCache();
  var warmed = 0, skipped = 0, errors = 0;

  raw.forEach(function(r) {
    var jlid      = String(r[KIT_COL.JLID - 1]        || '').trim().toUpperCase();
    var addrStatus = String(r[KIT_COL.ADDR_STATUS - 1] || '').trim();
    var orderPlaced = String(r[KIT_COL.ORDER_PLACED - 1] || '').trim().toUpperCase() === 'TRUE';
    if (!jlid || orderPlaced) { skipped++; return; }
    if (addrStatus !== 'Requested' && addrStatus !== 'Received') { skipped++; return; }

    var cacheKey = 'addrFormCtx_' + jlid;
    if (cache.get(cacheKey)) { skipped++; return; } // already cached

    try {
      var ctx = getAddressFormContext(jlid);
      if (ctx && ctx.success) {
        cache.put(cacheKey, JSON.stringify(ctx), 21600);
        warmed++;
        Logger.log('[Prewarm] cached ' + jlid);
      } else {
        errors++;
      }
    } catch(e) {
      errors++;
      Logger.log('[Prewarm] ERROR ' + jlid + ': ' + e.message);
    }
    Utilities.sleep(300); // avoid HubSpot rate limits
  });

  Logger.log('[Prewarm] Done. warmed=' + warmed + ' skipped=' + skipped + ' errors=' + errors);
}

// Run once from GAS editor to backfill Parent Name + Contact columns (C, D)
// in the "Learner Address Submissions" sheet for rows written before v9.88.
function backfillAddressSubmissionsParentColumns() {
  var sheet = _lafGetLogSheet();
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) { Logger.log('[LAFBackfill] No rows.'); return; }
  var data = sheet.getRange(2, 1, lastRow - 1, 4).getValues(); // A:D
  var filled = 0, skipped = 0, errors = 0;

  data.forEach(function(r, i) {
    var rowIndex    = i + 2;
    var jlid        = String(r[1] || '').trim(); // col B
    var parentName  = String(r[2] || '').trim(); // col C
    var contact     = String(r[3] || '').trim(); // col D
    if (!jlid || (parentName && contact)) { skipped++; return; }

    try {
      var hs = fetchHubspotByJlid(jlid, true);
      if (hs && hs.success && hs.data) {
        if (!parentName && hs.data.parentName)    sheet.getRange(rowIndex, 3).setValue(hs.data.parentName);
        if (!contact    && hs.data.parentContact) sheet.getRange(rowIndex, 4).setValue(hs.data.parentContact);
        filled++;
        Logger.log('[LAFBackfill] filled row ' + rowIndex + ' (' + jlid + ')');
      } else {
        errors++;
        Logger.log('[LAFBackfill] no HS data for ' + jlid);
      }
    } catch(e) {
      errors++;
      Logger.log('[LAFBackfill] ERROR row ' + rowIndex + ': ' + e.message);
    }
    Utilities.sleep(300);
  });

  Logger.log('[LAFBackfill] Done. filled=' + filled + ' skipped=' + skipped + ' errors=' + errors);
  return 'filled=' + filled + ' skipped=' + skipped + ' errors=' + errors;
}

// Run once from GAS editor to write all column headers into row 1 of the Kit sheet.
function stampKitSheetHeaders() {
  var sheet = _getKitSheet();
  var headers = [
    [1,  'SR No'],
    [2,  'Learner Name'],
    [3,  'Kit'],
    [4,  'Country'],
    [5,  'Price (EUR)'],
    [6,  'Site'],
    [7,  'Date of Order'],
    [8,  ''],            // col H — unused gap
    [9,  'ETA'],
    [10, 'Delivery Date'],
    [11, 'Time Taken'],
    [12, 'Reason'],
    [13, 'Subscription'],
    [14, 'Roadmap'],
    [15, 'Sent By'],
    [16, 'JLID'],
    [17, 'Followup Sent'],
    [18, 'Followup Sent At'],
    [19, 'Parent Response'],
    [20, 'Phone Sent To'],
    [21, 'Followup 2 Sent'],
    [22, 'Followup 2 Sent At'],
    [23, 'Delivery Address'],
    [24, 'Addr Status'],
    [25, 'Escalated'],
    [26, 'Escalated At'],
    [27, 'Refunded'],
    [28, 'Addr Requested At'],
    [29, 'Module Start Date'],
    [30, 'Nudge Tier'],
    [31, 'Nudge Stage'],
    [32, 'Nudge Stage At'],
    [33, 'Order Placed'],
    [34, 'Order Placed At'],
    [35, 'Order Store'],
    [36, 'Order Tracking No'],
    [37, 'Order Tracking URL'],
    [38, 'Link Open Count'],
    [39, 'Link First Opened At'],
    [40, 'Link Last Opened At'],
    [41, 'Addr Submitted At'],
    [42, 'Reimbursement'],
    [43, 'Reimbursement Amount'],
    [44, 'Reimbursement Invoice Link'],
    [45, 'Reimbursement Reason'],
    [46, 'Reimbursement Status'],
    [47, 'Reimbursement Requested At'],
    [48, 'Reimbursement Paid At'],
    [49, 'Manual Reminder Count'],
    [50, 'Manual Reminder Last At'],
    [51, 'HS Deal ID'],
    [52, 'Parent Name'],
    [53, 'Parent Phone'],
    [54, 'Parent Email'],
    [55, 'Address Line'],
    [56, 'City'],
    [57, 'State / Region'],
    [58, 'Postal Code']
  ];
  headers.forEach(function(pair) {
    var col = pair[0], label = pair[1];
    if (label) sheet.getRange(1, col).setValue(label).setFontWeight('bold');
  });
  Logger.log('[stampKitSheetHeaders] Done — ' + headers.length + ' headers written.');
  return 'Done';
}

// Run once from GAS editor to backfill ADDR_LINE/CITY/STATE/POSTAL for all
// Received rows that existed before v9.92 (reads from Learner Address Submissions).
function backfillStructuredAddressColumns() {
  var sheet = _getKitSheet();
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) { Logger.log('[AddrBackfill] No rows.'); return; }
  var raw = sheet.getRange(2, 1, lastRow - 1, KIT_LAST_COL).getValues();
  var filled = 0, skipped = 0, errors = 0;

  raw.forEach(function(r, i) {
    var rowIndex   = i + 2;
    var jlid       = String(r[KIT_COL.JLID       - 1] || '').trim();
    var addrStatus = String(r[KIT_COL.ADDR_STATUS - 1] || '').trim();
    var addrLine   = String(r[KIT_COL.ADDR_LINE   - 1] || '').trim();
    if (!jlid || addrStatus !== 'Received') { skipped++; return; }
    if (addrLine) { skipped++; return; } // already filled

    try {
      var structured = _getStructuredAddressForJlid(jlid);
      if (structured && (structured.address || structured.city)) {
        if (structured.address)    sheet.getRange(rowIndex, KIT_COL.ADDR_LINE).setValue(structured.address);
        if (structured.city)       sheet.getRange(rowIndex, KIT_COL.ADDR_CITY).setValue(structured.city);
        if (structured.state)      sheet.getRange(rowIndex, KIT_COL.ADDR_STATE).setValue(structured.state);
        if (structured.postalCode) sheet.getRange(rowIndex, KIT_COL.ADDR_POSTAL).setValue(structured.postalCode);
        if (structured.country)    sheet.getRange(rowIndex, KIT_COL.COUNTRY).setValue(structured.country);
        filled++;
        Logger.log('[AddrBackfill] filled row ' + rowIndex + ' (' + jlid + ')');
      } else {
        skipped++;
      }
    } catch(e) {
      errors++;
      Logger.log('[AddrBackfill] ERROR row ' + rowIndex + ': ' + e.message);
    }
  });

  Logger.log('[AddrBackfill] Done. filled=' + filled + ' skipped=' + skipped + ' errors=' + errors);
  return 'filled=' + filled + ' skipped=' + skipped + ' errors=' + errors;
}

// Run once from GAS editor to backfill PARENT_NAME/PHONE/EMAIL for all rows
// that already have ADDR_STATUS=Received but were written before v9.86.
function backfillParentContactColumns() {
  var sheet = _getKitSheet();
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) { Logger.log('[Backfill] No rows.'); return; }
  var raw = sheet.getRange(2, 1, lastRow - 1, KIT_LAST_COL).getValues();
  var filled = 0, skipped = 0, errors = 0;

  raw.forEach(function(r, i) {
    var rowIndex   = i + 2;
    var jlid       = String(r[KIT_COL.JLID        - 1] || '').trim();
    var addrStatus = String(r[KIT_COL.ADDR_STATUS  - 1] || '').trim();
    var parentName = String(r[KIT_COL.PARENT_NAME  - 1] || '').trim();
    var parentPhone= String(r[KIT_COL.PARENT_PHONE - 1] || '').trim();
    // Only process Received rows missing at least one field
    if (!jlid || addrStatus !== 'Received') { skipped++; return; }
    if (parentName && parentPhone) { skipped++; return; }

    try {
      var hs = fetchHubspotByJlid(jlid, true);
      if (hs && hs.success && hs.data) {
        if (hs.data.parentName)    sheet.getRange(rowIndex, KIT_COL.PARENT_NAME).setValue(hs.data.parentName);
        if (hs.data.parentContact) sheet.getRange(rowIndex, KIT_COL.PARENT_PHONE).setValue(hs.data.parentContact);
        if (hs.data.parentEmail)   sheet.getRange(rowIndex, KIT_COL.PARENT_EMAIL).setValue(hs.data.parentEmail);
        filled++;
        Logger.log('[Backfill] filled row ' + rowIndex + ' (' + jlid + ')');
      } else {
        errors++;
        Logger.log('[Backfill] no HS data for ' + jlid);
      }
    } catch(e) {
      errors++;
      Logger.log('[Backfill] ERROR row ' + rowIndex + ' (' + jlid + '): ' + e.message);
    }
    Utilities.sleep(300); // avoid HubSpot rate limits
  });

  Logger.log('[Backfill] Done. filled=' + filled + ' skipped=' + skipped + ' errors=' + errors);
  return 'filled=' + filled + ' skipped=' + skipped + ' errors=' + errors;
}

function setupKeepWarmTrigger() {
  // Remove any existing keep-warm trigger first (idempotent).
  ScriptApp.getProjectTriggers().forEach(function(t) {
    if (t.getHandlerFunction() === 'keepWarm') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('keepWarm')
    .timeBased()
    .everyMinutes(5)
    .create();
  Logger.log('[setupKeepWarmTrigger] keepWarm trigger set to every 5 minutes.');
}

// Direct course list for Certificate Center — bypasses all caching/indirection
function getCoursesForCertificate() {
  try {
    // Source 1: Course Name sheet col A rows 2+
    var sheetData = _getCachedSheetData(CONFIG.SHEETS.COURSE_NAME);
    Logger.log('[Cert] Course Name sheet rows: ' + (sheetData ? sheetData.length : 'null'));
    if (sheetData && sheetData.length >= 2) {
      var courses = [];
      for (var i = 1; i < sheetData.length; i++) {
        var v = sheetData[i][0] ? String(sheetData[i][0]).trim() : '';
        if (v) courses.push(v);s
      }
      Logger.log('[Cert] Source 1 found ' + courses.length + ' courses. First 5: ' + JSON.stringify(courses.slice(0,5)));
      if (courses.length > 0) return { success: true, courses: courses.sort(), source: 'Course Name sheet' };
    }

    // Source 2: Teacher Courses header row cols 4+
    Logger.log('[Cert] Course Name sheet empty, trying Teacher Courses header');
    var tcData = _getCachedSheetData(CONFIG.SHEETS.TEACHER_COURSES);
    Logger.log('[Cert] Teacher Courses rows: ' + (tcData ? tcData.length : 'null'));
    if (tcData && tcData.length > 0) {
      var headerRow = tcData[0];
      for (var r = 0; r < Math.min(tcData.length, 10); r++) {
        if (String(tcData[r][0] || '').trim().toLowerCase() === 'teacher') { headerRow = tcData[r]; break; }
      }
      var fallback = [];
      for (var c = 4; c < headerRow.length; c++) {
        var n = headerRow[c] ? String(headerRow[c]).trim() : '';
        if (n) fallback.push(n);
      }
      Logger.log('[Cert] Source 2 found ' + fallback.length + ' courses. First 5: ' + JSON.stringify(fallback.slice(0,5)));
      if (fallback.length > 0) return { success: true, courses: fallback.sort(), source: 'Teacher Courses header' };
    }

    Logger.log('[Cert] All sources exhausted — both sheets appear empty');
    return { success: false, courses: [], message: 'No courses found in Course Name sheet or Teacher Courses sheet. Please add courses to the "Course Name" sheet.' };
  } catch (e) {
    Logger.log('[Cert] getCoursesForCertificate error: ' + e.message);
    return { success: false, courses: [], message: e.message };
  }
}

// ── Dashboard Cache Warmer ────────────────────────────────────────────────────
// Runs every 10 minutes via time-based trigger (set up in initializeSystem).
// Pre-computes getNewDashboardData + getActiveLearnersPerTeacher so every user
// always loads from cache (< 200ms) instead of waiting for live HubSpot calls.
function warmDashboardCache() {
  try {
    Logger.log('[CacheWarmer] Warming dashboard cache...');
    getNewDashboardData();
    Logger.log('[CacheWarmer] Dashboard cache refreshed.');
  } catch(e) {
    Logger.log('[CacheWarmer] Failed: ' + e.message);
  }
}

function setupCacheWarmerTrigger() {
  // Remove stale copies first
  ScriptApp.getProjectTriggers().forEach(function(t) {
    if (t.getHandlerFunction() === 'warmDashboardCache') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('warmDashboardCache').timeBased().everyMinutes(10).create();
  Logger.log('[CacheWarmer] Trigger created — runs every 10 minutes.');
}

function setupCheckRepliesTrigger() {
  // Delete existing triggers first to avoid duplicates
  ScriptApp.getProjectTriggers().forEach(trigger => {
    if (trigger.getHandlerFunction() === 'checkReplies') {
      ScriptApp.deleteTrigger(trigger);
    }
  });

  // Run every 2 hours
  ScriptApp.newTrigger('checkReplies')
    .timeBased()
    .everyHours(2)
    .create();

  Logger.log('checkReplies trigger set up successfully — runs every 2 hours.');
}



/**
 * ONE-TIME TEST — Run from Apps Script editor to verify HubSpot task creation.
 * Creates a test upskilling task assigned to sourav.pal@jet-learn.com on deal JL39611449152C2.
 */

function clearOldHiddenTeachers() {
  PropertiesService.getScriptProperties().deleteProperty('HIDDEN_TEACHERS');
  Logger.log('Cleared HIDDEN_TEACHERS from Script Properties');
}

// ─────────────────────────────────────────────────────────────────────────────
// ONE-TIME SETUP: Run this ONCE from the GAS editor to create the App Data spreadsheet.
// After running, copy the logged Spreadsheet ID into CONFIG.APP_DATA_SHEET_ID above.
// ─────────────────────────────────────────────────────────────────────────────
function setupAppDataSpreadsheet() {
  var ss = SpreadsheetApp.create('JetLearn App Data');

  // ── TP Notes ──────────────────────────────────────────────────────────────
  var tpNotes = ss.getActiveSheet();
  tpNotes.setName('TP Notes');
  tpNotes.appendRow(['ID', 'Teacher Name', 'TP Manager', 'Note', 'Created By', 'Created At', 'Updated At']);
  tpNotes.setFrozenRows(1);

  // ── Migration Log ─────────────────────────────────────────────────────────
  var migLog = ss.insertSheet('Migration Log');
  migLog.appendRow(['ID', 'JLID', 'Learner Name', 'Old Teacher', 'New Teacher', 'TP Manager', 'CLS Manager', 'Reason', 'Migrated By', 'Migrated At', 'HubSpot Deal ID', 'Status']);
  migLog.setFrozenRows(1);

  // ── Alert Log ─────────────────────────────────────────────────────────────
  var alertLog = ss.insertSheet('Alert Log');
  alertLog.appendRow(['ID', 'Alert Type', 'Teacher Name', 'TP Manager', 'JLID', 'Learner', 'Details', 'Sent At', 'Email Sent To']);
  alertLog.setFrozenRows(1);

  // ── Upskill Tracker ───────────────────────────────────────────────────────
  var upskill = ss.insertSheet('Upskill Tracker');
  upskill.appendRow(['ID', 'Teacher Name', 'TP Manager', 'JLID', 'Learner', 'Gap Courses', 'HubSpot Task ID', 'Status', 'Created At', 'Completed At', 'Notes']);
  upskill.setFrozenRows(1);

  // ── Audit Summary Cache ───────────────────────────────────────────────────
  var auditCache = ss.insertSheet('Audit Summary Cache');
  auditCache.appendRow(['Teacher Name', 'Audit Type', 'Latest Date', 'Latest Score', 'Latest Grade', 'Total Audits', 'Red Flag Count', 'Avg Score (All Time)', 'Last Updated']);
  auditCache.setFrozenRows(1);

  var id = ss.getId();
  Logger.log('=======================================================');
  Logger.log('JetLearn App Data spreadsheet created!');
  Logger.log('Spreadsheet ID: ' + id);
  Logger.log('URL: ' + ss.getUrl());
  Logger.log('Copy the ID above into CONFIG.APP_DATA_SHEET_ID in Code.js');
  Logger.log('=======================================================');

  // Auto-save ID to Script Properties as backup
  PropertiesService.getScriptProperties().setProperty('APP_DATA_SHEET_ID', id);

  return id;
}

// ─────────────────────────────────────────────────────────────────────
// doPost — Slack Interactivity callback handler
// Receives interactive payloads from Slack (button clicks, modal submits)
// for the CLS CCTC migration approval workflow.
//
// Deployment: Deploy this GAS project as a Web App
//   Execute as: Me | Who has access: Anyone
//   → Set the deployed /exec URL as the Interactivity Request URL in your Slack app
// ─────────────────────────────────────────────────────────────────────
function doPost(e) {
  try {
    // ── Public Address Form submit (statically-hosted page on Firebase) ──────
    // Sent as application/x-www-form-urlencoded (a "simple request") so the
    // browser skips CORS preflight, which Apps Script web apps can't answer.
    if (e && e.parameter && e.parameter.api === 'addressFormSubmit') {
      var submitRes = submitLearnerAddressForm({
        jlid: e.parameter.jlid,
        email: e.parameter.email,
        address: e.parameter.address,
        city: e.parameter.city,
        state: e.parameter.state,
        postalCode: e.parameter.postalCode,
        country: e.parameter.country
      });
      return ContentService.createTextOutput(JSON.stringify(submitRes)).setMimeType(ContentService.MimeType.JSON);
    }

    // ── HubSpot form webhook (kit address form submission) ───────────────────
    // Fires instantly when parent submits the Kit Address Form in HubSpot.
    // Payload has: { portalId, formId, submittedAt, data: [{name,value},...] }
    try {
      var hsRawBody = (e.postData && e.postData.contents) ? e.postData.contents : '';
      if (hsRawBody && hsRawBody.indexOf('{') === 0) {
        var hsFP = JSON.parse(hsRawBody);
        // HubSpot form webhook has portalId + data array (no eventType/waId)
        if (hsFP.portalId && Array.isArray(hsFP.data) && !hsFP.eventType && !hsFP.waId) {
          Logger.log('[doPost] HubSpot form webhook received. formId=' + (hsFP.formId || '') + ' fields=' + hsFP.data.length);
          try {
            _handleKitAddressFormWebhook(hsFP);
          } catch(hfErr) {
            Logger.log('[doPost] _handleKitAddressFormWebhook error: ' + hfErr.message);
          }
          return ContentService.createTextOutput('ok');
        }
      }
    } catch(hfParseErr) {
      // Not a HubSpot form payload — fall through
    }

    // ── WATI webhook (kit delivery button replies) ───────────────────────────
    // WATI does NOT send Slack's X-Slack-Signature header — handle BEFORE
    // the Slack signature check so it doesn't get rejected.
    try {
      var rawBody = (e.postData && e.postData.contents) ? e.postData.contents : '';
      if (rawBody && rawBody.indexOf('{') === 0) {
        var watiPayload = JSON.parse(rawBody);
        // WATI message webhooks always have eventType + waId
        // conversation_started fires when parent taps a template quick-reply button
        if ((watiPayload.eventType === 'message' || watiPayload.eventType === 'conversation_started') && watiPayload.waId) {
          var rawText = (watiPayload.text || '').trim();
          // WATI can deliver the same webhook more than once (retries when we answer slowly). Handle each WhatsApp message once.
          var _wMsgId = String(watiPayload.whatsappMessageId || watiPayload.id || '').trim();
          if (_wMsgId) {
            var _wSeenKey = 'WATI_MSG_' + _wMsgId;
            try {
              var _wCache = CacheService.getScriptCache();
              if (_wCache.get(_wSeenKey)) { Logger.log('[doPost] WATI duplicate delivery ignored: ' + _wMsgId); return ContentService.createTextOutput('ok'); }
              _wCache.put(_wSeenKey, '1', 21600);
            } catch (_wde) {}
          }
          var KIT_BTNS = ['Kit Received', 'Not Received yet', 'Need To check'];
          var KIT_ADDR_RECONFIRM_BTNS = ['Yes, Same Address', 'No, Need To Update'];
          var btnText  = rawText;

          // ── Replies to the "class cancelled for planned leave" make-up offer (taps on the Slot 1 / Slot 2 / Slot 3 buttons) ──
          try {
            if (handleLeaveButtonReply(watiPayload.waId, rawText)) return ContentService.createTextOutput('ok');
          } catch (leaveBtnErr) { Logger.log('[doPost] leave offer reply error: ' + leaveBtnErr.message); }

          // ── Exact button match first ─────────────────────────────────────────
          if (KIT_BTNS.indexOf(btnText) === -1 && KIT_ADDR_RECONFIRM_BTNS.indexOf(btnText) === -1 && rawText) {
            // ── Fuzzy / predictive matching ──────────────────────────────────
            var lower = rawText.toLowerCase();

            // RECEIVED signals
            var receivedWords  = ['received', 'delivered', 'got it', 'got the', 'have it',
                                  'arrived', 'yes', 'yep', 'yup', 'confirmed', 'confirm',
                                  'received it', 'kit received', 'we got', 'i got',
                                  'thank', 'thanks', 'great', 'perfect', 'awesome'];
            // NOT RECEIVED signals
            var notReceivedWords = ['not received', 'not yet', 'haven\'t', 'havent',
                                    'didn\'t', 'didnt', 'no kit', 'not delivered',
                                    'still waiting', 'not arrived', 'not got',
                                    'nothing yet', 'not here', 'not come'];
            // NEED TO CHECK signals
            var checkWords = ['check', 'not sure', 'unsure', 'maybe', 'possibly',
                              'i\'ll check', 'ill check', 'let me check', 'will check',
                              'need to check', 'checking'];

            // Check NOT RECEIVED first (more specific, avoid false positives)
            var isNotReceived = notReceivedWords.some(function(w) { return lower.indexOf(w) > -1; });
            var isCheck       = !isNotReceived && checkWords.some(function(w) { return lower.indexOf(w) > -1; });
            var isReceived    = !isNotReceived && !isCheck &&
                                receivedWords.some(function(w) { return lower.indexOf(w) > -1; });

            if (isNotReceived)   btnText = 'Not Received yet';
            else if (isCheck)    btnText = 'Need To check';
            else if (isReceived) btnText = 'Kit Received';

            if (btnText !== rawText) {
              Logger.log('[doPost] WATI fuzzy matched "' + rawText + '" → "' + btnText + '"');
            } else {
              // ── PWB fuzzy matching (runs BEFORE free-text fallback) ────────────
              var pwbLower = lower;

              // "Order Placed" signals — parent says they ordered / will order
              var isOrderPlaced = ['order placed', 'ordered', 'i ordered', 'placed the order',
                                   'placed order', 'have ordered', 'already ordered',
                                   'bought it', 'i bought', 'purchased', 'i purchased',
                                   'buying it', 'will buy', 'going to buy', 'just bought',
                                   'will be delivered', 'delivery'].some(function(w) {
                return pwbLower.indexOf(w) > -1;
              });

              // "Yet to place an order" signals — parent hasn't ordered yet
              var isYetToOrder = ['yet to', 'not yet', 'haven\'t ordered', 'havent ordered',
                                  'not ordered', 'didn\'t order', 'didnt order',
                                  'still looking', 'not placed', 'will order',
                                  'skip the course', 'skip course', 'no need',
                                  'told by jetlearn', 'jetlearn will', 'you send',
                                  'you will send', 'send me', 'send us'].some(function(w) {
                return pwbLower.indexOf(w) > -1;
              });

              if (isOrderPlaced && !isYetToOrder) {
                btnText = 'Order Placed';
                Logger.log('[doPost] WATI PWB fuzzy → "Order Placed" from: "' + rawText + '"');
              } else if (isYetToOrder) {
                btnText = 'Yet to place an order';
                Logger.log('[doPost] WATI PWB fuzzy → "Yet to place an order" from: "' + rawText + '"');
              } else {
                // ── Check for pending kit address request FIRST ─────────────
                var _kitAddrPhone = _normalisePhone(watiPayload.waId || '');
                var _kitAddrCache = _kitAddrPhone ? CacheService.getScriptCache().get('KIT_ADDR_REQ_' + _kitAddrPhone) : null;
                if (_kitAddrCache && rawText && rawText.length > 5) {
                  Logger.log('[doPost] WATI kit address reply from ' + _kitAddrPhone + ': "' + rawText + '"');
                  try {
                    handleKitAddressReply(_kitAddrPhone, rawText);
                  } catch(addrErr) {
                    Logger.log('[doPost] handleKitAddressReply error: ' + addrErr.message);
                  }
                  return ContentService.createTextOutput('ok');
                }

                // Genuinely unrecognised — free text, alert CLS
                Logger.log('[doPost] WATI free text from ' + watiPayload.waId + ': "' + rawText + '"');
                sc.put('WATI_PWB_LAST', JSON.stringify({ waId: watiPayload.waId, btnText: rawText, freeText: true }), 300);
                try {
                  ScriptApp.newTrigger('_processWatiPWBReply').timeBased().after(5000).create();
                } catch(ftErr) {
                  handleParentWillBuyReply(watiPayload.waId, rawText, true);
                }
                return ContentService.createTextOutput('ok');
              }
            }
          }

          // ── Route by button text ──────────────────────────────────────────────
          // PWB-only buttons (exclusive to Parent Will Buy flow)
          var PWB_ONLY_BTNS = ['Yet to place an order', 'Order Placed'];
          // 'Kit Received' exists in BOTH flows — fire both handlers, each checks its own sheet
          var isKitReceived = (btnText === 'Kit Received');
          var sc = CacheService.getScriptCache();

          // Parent Will Buy handler
          if (PWB_ONLY_BTNS.indexOf(btnText) > -1 || isKitReceived) {
            Logger.log('[doPost] WATI PWB reply queued: ' + btnText + ' from ' + watiPayload.waId);
            sc.put('WATI_PWB_LAST', JSON.stringify({ waId: watiPayload.waId, btnText: btnText }), 300);
            try {
              ScriptApp.newTrigger('_processWatiPWBReply').timeBased().after(5000).create();
            } catch(tePwb) {
              Logger.log('[doPost] PWB trigger failed, processing inline: ' + tePwb.message);
              handleParentWillBuyReply(watiPayload.waId, btnText);
            }
            // If PWB-only button, stop here. If 'Kit Received', fall through to also fire Kit handler.
            if (!isKitReceived) return ContentService.createTextOutput('ok');
          }

          // Kit Tracking handler ('Kit Received', 'Not Received yet', 'Need To check')
          if (KIT_BTNS.indexOf(btnText) > -1) {
            Logger.log('[doPost] WATI kit reply queued: ' + btnText + ' from ' + watiPayload.waId);
            sc.put('WATI_KIT_LAST', JSON.stringify({ waId: watiPayload.waId, btnText: btnText }), 300);
            try {
              ScriptApp.newTrigger('_processWatiKitReply').timeBased().after(5000).create();
            } catch(te) {
              Logger.log('[doPost] Kit trigger failed, processing inline: ' + te.message);
              handleKitReply(watiPayload.waId, btnText);
            }
          }

          // Kit address reconfirm handler ('Yes, Same Address' / 'No, Need To Update')
          if (KIT_ADDR_RECONFIRM_BTNS.indexOf(btnText) > -1) {
            Logger.log('[doPost] WATI address reconfirm reply: ' + btnText + ' from ' + watiPayload.waId);
            try {
              handleKitAddressReconfirmReply(watiPayload.waId, btnText);
            } catch(are) { Logger.log('[doPost] handleKitAddressReconfirmReply error: ' + are.message); }
          }
          return ContentService.createTextOutput('ok');
        }
      }
    } catch (watiErr) {
      // Not a WATI payload — fall through to Slack handling
      Logger.log('[doPost] WATI parse skipped: ' + watiErr.message);
    }

    // ── Slack interactive webhook ────────────────────────────────────────────
    // Verify this request genuinely came from Slack
    if (!_verifySlackSignature(e)) {
      return _slackAck('', false);
    }
    // Slack sends interactive payloads as application/x-www-form-urlencoded
    // with a single field called "payload" containing a URL-encoded JSON string.
    var rawPayload = '';
    if (e.parameter && e.parameter.payload) {
      rawPayload = e.parameter.payload;
    } else if (e.postData && e.postData.contents) {
      var match = e.postData.contents.match(/(?:^|&)payload=([^&]+)/);
      rawPayload = match ? decodeURIComponent(match[1]) : e.postData.contents;
    }
    if (!rawPayload) return _slackAck('', false);

    var payload = JSON.parse(rawPayload);
    Logger.log('[doPost] Slack payload type: ' + payload.type);

    // ── Allowlist: only process known Slack payload types ────────────
    var ALLOWED_TYPES = ['block_actions', 'view_submission'];
    if (ALLOWED_TYPES.indexOf(payload.type) === -1) {
      Logger.log('[doPost] Rejected unknown payload type: ' + payload.type);
      return _slackAck('', false);
    }

    // ── Block actions: button clicks ─────────────────────────────────
    if (payload.type === 'block_actions') {
      var action      = payload.actions && payload.actions[0];
      var responseUrl = payload.response_url || '';
      var triggerId   = payload.trigger_id   || '';
      var slackUser   = payload.user         || {};
      var userName    = slackUser.name || slackUser.username || slackUser.id || 'CLS Manager';
      var userId      = slackUser.id   || '';

      if (!action) return _slackAck('', false);

      if (action.action_id === 'cls_approve_migration') {
        var jlid = action.value || '';
        Logger.log('[doPost] CLS approve queued: ' + jlid + ' by ' + userName);

        // 1. Immediately replace message with "Processing" — removes buttons, gives visual feedback
        _slackUpdateMessage(responseUrl, [{
          type: 'section',
          text: { type: 'mrkdwn', text: '⏳ *Processing approval for JLID ' + jlid + '...*\nCreating HubSpot ticket. This takes ~1 minute.' }
        }], 'Processing CLS approval...');

        // 2. Store data + fire background trigger (UUID key avoids JLID collision on concurrent approvals)
        var scA = CacheService.getScriptCache();
        var aprUuid = Utilities.getUuid();
        scA.put('CLS_APR_PENDING', aprUuid, 600);  // pointer to actual data
        scA.put('CLS_APR_' + aprUuid, JSON.stringify({
          jlid: jlid, userId: userId, userName: userName, responseUrl: responseUrl
        }), 600);
        try {
          ScriptApp.getProjectTriggers().forEach(function(t) {
            if (t.getHandlerFunction() === '_processPendingCLSApproval') ScriptApp.deleteTrigger(t);
          });
          ScriptApp.newTrigger('_processPendingCLSApproval').timeBased().after(60000).create();
          Logger.log('[doPost] Approval trigger created for ' + jlid);
        } catch(te) {
          Logger.log('[doPost] Approve trigger failed, inline: ' + te.message);
          handleCLSMigrationApproval(jlid, userId, userName, responseUrl);
        }
      }
      else if (action.action_id === 'cls_decline_migration') {
        var jlid        = action.value || '';
        var learnerName = '';
        // Retrieve learner name from queue without a full getLearnerProgressions call
        try {
          var entry = _clsQueueGetEntry(jlid);
          if (entry) learnerName = String(entry.data[CLS_Q.JLID + 1] || '');
        } catch(qe) {}
        Logger.log('[doPost] CLS decline click: ' + jlid + ' by ' + userName);
        // Cache response_url + user so the modal submission can use them
        var sc = CacheService.getScriptCache();
        sc.put('CLS_RESP_' + jlid,  responseUrl,                   600);
        sc.put('CLS_USER_' + jlid,  JSON.stringify({ id: userId, name: userName }), 600);
        openSlackDeclineModal(triggerId, jlid, learnerName);
      }
    }

    // ── View submission: decline reason modal ─────────────────────────
    // Slack requires ack within 3s — we must return IMMEDIATELY.
    // Store data in cache and process via 1-min trigger (response_url valid 30 min).
    else if (payload.type === 'view_submission') {
      if (payload.view && payload.view.callback_id === 'cls_decline_reason') {
        var jlid        = payload.view.private_metadata || '';
        var stateValues = ((payload.view.state || {}).values) || {};
        var reason      = '';
        try {
          reason = stateValues['decline_reason_block']['decline_reason_input'].value || '';
        } catch(ve) {}
        var slackUser = payload.user || {};
        var userName  = slackUser.name || slackUser.username || slackUser.id || 'CLS Manager';
        var userId    = slackUser.id || '';

        // Recover response_url + user from cache (stored when decline button was clicked)
        var sc          = CacheService.getScriptCache();
        var responseUrl = sc.get('CLS_RESP_' + jlid) || '';
        var cachedUser  = sc.get('CLS_USER_' + jlid);
        if (cachedUser) {
          try {
            var cu = JSON.parse(cachedUser);
            if (!userName || userName === 'CLS Manager') userName = cu.name || cu.id || userName;
            if (!userId)                                  userId   = cu.id   || userId;
          } catch(pe) {}
        }

        // ── Store work in cache, fire trigger, return ack immediately ──
        // Processing (sheet write + Slack update) happens in _processPendingCLSDecline
        // which runs ~1 min later (response_url valid for 30 min — plenty of time).
        var pendingKey = 'CLS_DEC_PENDING';
        sc.put(pendingKey, JSON.stringify({
          jlid       : jlid,
          reason     : reason,
          userId     : userId,
          userName   : userName,
          responseUrl: responseUrl
        }), 300);

        // Create a one-shot 1-minute trigger to process the decline
        try {
          // Remove any stale same-name triggers first to avoid accumulation
          ScriptApp.getProjectTriggers().forEach(function(t) {
            if (t.getHandlerFunction() === '_processPendingCLSDecline') ScriptApp.deleteTrigger(t);
          });
          ScriptApp.newTrigger('_processPendingCLSDecline').timeBased().after(60000).create();
        } catch(te) {
          // Trigger creation failed — fall back to inline processing (may show modal error)
          Logger.log('[doPost] Trigger create failed, processing inline: ' + te.message);
          handleCLSMigrationDecline(jlid, reason, userId, userName, responseUrl);
        }

        Logger.log('[doPost] CLS decline queued for ' + jlid + ' by ' + userName);
        // Return immediately — closes modal cleanly without "trouble connecting" error
        return _slackAck('{"response_action":"clear"}', true);
      }
    }

    return _slackAck('', false);
  } catch(err) {
    Logger.log('[doPost] Error: ' + err.message);
    return _slackAck('', false);
  }
}

// ── Background processor for Slack approve button ─────────────────────
function _processPendingCLSApproval() {
  try {
    ScriptApp.getProjectTriggers().forEach(function(t) {
      if (t.getHandlerFunction() === '_processPendingCLSApproval') ScriptApp.deleteTrigger(t);
    });
  } catch(te) {}

  var sc    = CacheService.getScriptCache();
  var uuid  = sc.get('CLS_APR_PENDING');
  if (!uuid) { Logger.log('[CLS] _processPendingCLSApproval: no pending data'); return; }
  var raw   = sc.get('CLS_APR_' + uuid);
  sc.remove('CLS_APR_PENDING');
  sc.remove('CLS_APR_' + uuid);
  if (!raw) { Logger.log('[CLS] _processPendingCLSApproval: data expired for uuid ' + uuid); return; }
  var data;
  try { data = JSON.parse(raw); } catch(pe) { return; }

  Logger.log('[CLS] _processPendingCLSApproval: ' + data.jlid + ' by ' + data.userName);
  handleCLSMigrationApproval(data.jlid, data.userId, data.userName, data.responseUrl);
}

// ── Background processor for WATI kit replies ────────────────────────
// Fires ~5s after doPost returns 200 to WATI — avoids timeout failures.
function _processWatiKitReply() {
  // Self-delete this trigger first
  try {
    ScriptApp.getProjectTriggers().forEach(function(t) {
      if (t.getHandlerFunction() === '_processWatiKitReply') ScriptApp.deleteTrigger(t);
    });
  } catch(e) {}

  var sc = CacheService.getScriptCache();
  // Scan cache for any queued WATI kit replies
  // Keys are WATI_KIT_<waId> — we can't enumerate cache keys directly,
  // so we store a queue index separately.
  var queueRaw = sc.get('WATI_KIT_QUEUE');
  var queue = queueRaw ? JSON.parse(queueRaw) : [];

  // Also check if the trigger was fired for a specific waId stored as last
  var lastRaw = sc.get('WATI_KIT_LAST');
  if (lastRaw) {
    try {
      var last = JSON.parse(lastRaw);
      if (last.waId && last.btnText) {
        Logger.log('[_processWatiKitReply] Processing: ' + last.btnText + ' from ' + last.waId);
        handleKitReply(last.waId, last.btnText);
        sc.remove('WATI_KIT_LAST');
      }
    } catch(e) {
      Logger.log('[_processWatiKitReply] Parse error: ' + e.message);
    }
  }

  queue.forEach(function(item) {
    try {
      Logger.log('[_processWatiKitReply] Queue processing: ' + item.btnText + ' from ' + item.waId);
      handleKitReply(item.waId, item.btnText);
      sc.remove('WATI_KIT_' + item.waId);
    } catch(e) {
      Logger.log('[_processWatiKitReply] Error for ' + item.waId + ': ' + e.message);
    }
  });

  if (queue.length > 0) sc.remove('WATI_KIT_QUEUE');
}

// ── Background processor for WATI Parent Will Buy replies ────────────
function _processWatiPWBReply() {
  try {
    ScriptApp.getProjectTriggers().forEach(function(t) {
      if (t.getHandlerFunction() === '_processWatiPWBReply') ScriptApp.deleteTrigger(t);
    });
  } catch(e) {}

  var sc      = CacheService.getScriptCache();
  var lastRaw = sc.get('WATI_PWB_LAST');
  if (!lastRaw) return;
  try {
    var last = JSON.parse(lastRaw);
    if (last.waId && last.btnText) {
      Logger.log('[_processWatiPWBReply] Processing: ' + last.btnText + ' from ' + last.waId);
      handleParentWillBuyReply(last.waId, last.btnText, last.freeText || false);
      sc.remove('WATI_PWB_LAST');
    }
  } catch(e) {
    Logger.log('[_processWatiPWBReply] Error: ' + e.message);
  }
}

// ── Background processor for Slack decline modal submissions ──────────
// Fired ~1 min after doPost returns ack, so we're well within the 30-min response_url window.
function _processPendingCLSDecline() {
  // Self-delete this trigger first
  try {
    ScriptApp.getProjectTriggers().forEach(function(t) {
      if (t.getHandlerFunction() === '_processPendingCLSDecline') ScriptApp.deleteTrigger(t);
    });
  } catch(te) {}

  var sc  = CacheService.getScriptCache();
  var raw = sc.get('CLS_DEC_PENDING');
  if (!raw) { Logger.log('[CLS] _processPendingCLSDecline: no pending data found'); return; }
  var data;
  try { data = JSON.parse(raw); } catch(pe) { Logger.log('[CLS] _processPendingCLSDecline: bad JSON'); return; }
  sc.remove('CLS_DEC_PENDING');

  Logger.log('[CLS] _processPendingCLSDecline processing: ' + data.jlid + ' by ' + data.userName);
  handleCLSMigrationDecline(data.jlid, data.reason, data.userId, data.userName, data.responseUrl);
}

function _slackAck(body, isJson) {
  var mime = isJson
    ? ContentService.MimeType.JSON
    : ContentService.MimeType.TEXT;
  return ContentService.createTextOutput(body || '').setMimeType(mime);
}

// ── Background processor: HubSpot note + checkbox tick after bulk cert send ──
function _processPendingCertHS() {
  try {
    ScriptApp.getProjectTriggers().forEach(function(t) {
      if (t.getHandlerFunction() === '_processPendingCertHS') ScriptApp.deleteTrigger(t);
    });
  } catch(te) {}

  var sc = CacheService.getScriptCache();
  // Find any pending cert HS jobs — scan known pattern (jlid unknown here, so use a sentinel key)
  // We store by jlid — need to iterate. Use a queue key approach.
  // Queue: CERT_HS_QUEUE stores list of jlids with pending jobs
  var queueRaw = sc.get('CERT_HS_QUEUE');
  var queue = [];
  try { if (queueRaw) queue = JSON.parse(queueRaw); } catch(e) {}

  // Also check if any CERT_HS_PENDING_* was stored without queue (single send)
  // sendBulkCertificates stores jlid in CERT_HS_QUEUE
  queue.forEach(function(jlid) {
    var raw = sc.get('CERT_HS_PENDING_' + jlid);
    if (!raw) return;
    sc.remove('CERT_HS_PENDING_' + jlid);
    try {
      var d = JSON.parse(raw);
      var hsToken = PropertiesService.getScriptProperties().getProperty('HUBSPOT_API_KEY');
      if (!hsToken || !d.jlid) return;
      var dealResult = fetchHubspotByJlid(d.jlid);
      var dealId = (dealResult && dealResult.success && dealResult.data) ? dealResult.data.dealId : null;
      if (!dealId) { Logger.log('[CertHS] No dealId for ' + d.jlid); return; }
      var noteLines = ['📜 Certificates Sent', 'Learner : ' + d.learnerName + ' (' + d.jlid + ')',
        'Sent to : ' + d.parentEmail, 'Sent by : ' + (d.performedBy || 'System'), 'Courses:'];
      (d.courses || []).forEach(function(c){ noteLines.push('  • ' + c.name + ' (' + c.year + ')'); });
      // Web app "My Certificates" page (shows every cert on record for this
      // learner) instead of a raw Drive link to just this one PDF.
      noteLines.push('\n🔗 View all certificates: https://jetlearn-kit-links.web.app/certificates/' + encodeURIComponent(d.jlid));
      _certCreateDealNote(dealId, noteLines.join('\n'), hsToken);
      (d.courses || []).forEach(function(c) {
        if ((d.failed || []).indexOf(c.name) === -1) _certTickCourseSent(dealId, c.name, hsToken);
      });
      Logger.log('[CertHS] Done for ' + d.jlid);
    } catch(je) { Logger.log('[CertHS] Error for ' + jlid + ': ' + je.message); }
  });
  sc.remove('CERT_HS_QUEUE');
}

function _verifySlackSignature(e) {
  try {
    // ── GAS LIMITATION NOTE ──────────────────────────────────────────────────
    // Google Apps Script web apps do NOT expose HTTP request headers in doPost(e).
    // Slack sends its signature in HTTP headers (X-Slack-Request-Timestamp,
    // X-Slack-Signature) which GAS silently drops — they are NEVER in e.parameter
    // or e.headers. So we cannot do HMAC verification here.
    //
    // Defence strategy: verify payload structure (must parse as valid Slack JSON
    // with known type + action_id) instead of HMAC. Reject anything that doesn't
    // look like a genuine Slack interactive payload.
    // ────────────────────────────────────────────────────────────────────────

    // Must have a postData body
    if (!e.postData || !e.postData.contents) {
      Logger.log('[Slack] No postData — rejected');
      return false;
    }

    // Slack interactive payloads arrive as form-encoded with a "payload" field
    var rawBody = e.postData.contents;

    // Quick structural check: must contain "payload=" or be JSON with "type"
    var hasPayloadField = rawBody.indexOf('payload=') > -1 || rawBody.indexOf('"type"') > -1;
    if (!hasPayloadField) {
      Logger.log('[Slack] postData does not look like Slack payload — rejected');
      return false;
    }

    // Try to extract + parse the payload field
    var jsonStr = '';
    if (rawBody.indexOf('payload=') > -1) {
      var m = rawBody.match(/(?:^|&)payload=([^&]+)/);
      if (m) jsonStr = decodeURIComponent(m[1]);
    } else {
      jsonStr = rawBody;
    }
    if (!jsonStr) {
      Logger.log('[Slack] Could not extract payload JSON — rejected');
      return false;
    }

    var parsed;
    try { parsed = JSON.parse(jsonStr); } catch(pe) {
      Logger.log('[Slack] Payload JSON parse failed — rejected');
      return false;
    }

    // Must be a known Slack payload type
    var ALLOWED_TYPES = ['block_actions', 'view_submission'];
    if (ALLOWED_TYPES.indexOf(parsed.type) === -1) {
      Logger.log('[Slack] Unknown payload type "' + parsed.type + '" — rejected');
      return false;
    }

    // block_actions must have at least one action with a recognised action_id
    if (parsed.type === 'block_actions') {
      var KNOWN_ACTIONS = ['cls_approve_migration', 'cls_decline_migration'];
      var actions = parsed.actions || [];
      var hasKnownAction = actions.some(function(a) {
        return KNOWN_ACTIONS.indexOf(a.action_id) > -1;
      });
      if (!hasKnownAction) {
        Logger.log('[Slack] No recognised action_id in block_actions — rejected');
        return false;
      }
    }

    Logger.log('[Slack] Payload structure verified OK (type=' + parsed.type + ')');
    return true;

  } catch(err) {
    Logger.log('[Slack] _verifySlackSignature error: ' + err.message);
    return false;
  }
}

// ── Migration Automation Trigger Setup ───────────────────────────────────────
// Run once manually in GAS editor to install the 10-min polling trigger.
function setupMigrationAutomationTrigger() {
  // Remove any existing triggers for runMigrationAutomation
  ScriptApp.getProjectTriggers().forEach(function(t) {
    if (t.getHandlerFunction() === 'runMigrationAutomation') {
      ScriptApp.deleteTrigger(t);
    }
  });
  // Create new every-10-minute trigger
  ScriptApp.newTrigger('runMigrationAutomation')
    .timeBased()
    .everyMinutes(10)
    .create();
  Logger.log('Migration automation trigger installed: every 10 minutes');
}
