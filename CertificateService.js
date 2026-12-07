/**
 * CertificateService.js
 * ─────────────────────────────────────────────────────────────────────
 * Generates course completion certificates from a Google Slides template
 * and emails them as PDF attachments to the parent on CCTC migration.
 *
 * Template file: JetLearn - Certificate Tool
 * File ID: 1QWy_mlcsF6K56I357rwyLDEUVzfcYTLH0TyP_gs83VI
 *   Slide 1 (index 0) → Foundation courses
 *   Slide 2 (index 1) → Maths courses
 *   Slide 3 (index 2) → Pro / Advanced courses
 *
 * Page is 792x612pt (11x8.5in Letter) — this is a hard constraint: Slides
 * page size can only be set at file-creation time and there is no API to
 * change it after (confirmed via testing — SlidesApp has no setPageSize,
 * and Slides.Presentations.create()'s pageSize field is silently ignored,
 * always producing the default 720x405pt regardless of what's requested).
 * Rebuilding a same-content presentation from scratch to get a custom size
 * doesn't work for this reason — do not repeat that attempt.
 *
 * Backgrounds (2026-07-27) are Canva-designed, hosted on jetlearn's GitHub
 * Jet-learn-Images repo via jsDelivr, native 2048x1447px (1.415 ratio) —
 * wider than the fixed 792x612pt page (1.294 ratio). Applied via
 * fixCertBackgroundsCoverFit() using COVER sizing (image height = page
 * height, width scaled proportionally and overflows slightly, centered —
 * so the art is trimmed a little at the left/right edges instead of being
 * squished to fit, which was the first (bad) attempt's mistake).
 *
 * Placeholders on each slide:
 *   {{learnerName}}  — learner's first name
 *   {{courseName}}   — completed course name
 *   {{year}}         — current year (e.g. 2026)
 * ─────────────────────────────────────────────────────────────────────
 */

var CERT_TEMPLATE_ID  = '1QWy_mlcsF6K56I357rwyLDEUVzfcYTLH0TyP_gs83VI';
var CERT_SAVE_FOLDER  = '1Eaub-wn5J7yMhYrHeQCiHKOXJEKR6vFX';

// ── ONE-TIME: swap the 3 certificate slides' hand-built background art for
// the new Canva-designed backgrounds (hosted on GitHub via jsDelivr), and
// resize the page to match their native aspect ratio so nothing gets
// stretched or "boxed". Run once from the Apps Script editor's function
// dropdown, then open the Slides file (you have edit access, this session's
// browser doesn't) and eyeball each slide — {{year}} is the placeholder most
// likely to need a small manual nudge, since its new position is carried
// over proportionally from the OLD hand-drawn heading, not measured against
// the new artwork's actual "OF ACHIEVEMENT-" text directly.
function applyCanvaCertBackgrounds() {
  var IMAGE_URLS = [
    'https://cdn.jsdelivr.net/gh/legitshocky/Jet-learn-Images@main/1.png', // Slide 1 — Foundation
    'https://cdn.jsdelivr.net/gh/legitshocky/Jet-learn-Images@main/2.png', // Slide 2 — Maths
    'https://cdn.jsdelivr.net/gh/legitshocky/Jet-learn-Images@main/3.png'  // Slide 3 — Pro / Advanced
  ];
  var PT_PER_PX = 0.75; // 72pt / 96px — standard web-px-to-point conversion
  var IMG_W_PX = 2048, IMG_H_PX = 1447; // native size of the uploaded PNGs
  var TARGET_W = IMG_W_PX * PT_PER_PX;  // 1536pt
  var TARGET_H = IMG_H_PX * PT_PER_PX;  // 1085.25pt
  var PLACEHOLDER_KEYS = ['{{learnerName}}', '{{courseName}}', '{{year}}'];

  var pres = SlidesApp.openById(CERT_TEMPLATE_ID);
  var oldW = pres.getPageWidth();
  var oldH = pres.getPageHeight();
  var slides = pres.getSlides();

  if (slides.length !== IMAGE_URLS.length) {
    Logger.log('[CertSwap] Expected ' + IMAGE_URLS.length + ' slides, found ' + slides.length + ' — aborting, check the template before running again.');
    return;
  }

  // Resize the page FIRST (before touching any element), so if setPageSize
  // isn't supported/fails, we can detect that and fall back to fitting the
  // new image into the OLD page size instead of leaving elements scaled for
  // a resize that never actually happened.
  try { pres.setPageSize(TARGET_W, TARGET_H); } catch(e) {
    Logger.log('[CertSwap] setPageSize threw: ' + e.message);
  }
  var finalW = pres.getPageWidth();
  var finalH = pres.getPageHeight();
  var resized = Math.abs(finalW - TARGET_W) < 1 && Math.abs(finalH - TARGET_H) < 1;
  if (!resized) {
    Logger.log('[CertSwap] Page resize did not take (' + Math.round(finalW) + 'x' + Math.round(finalH) + ' pt) —'
      + ' falling back to fitting the new artwork into the existing page size. If you want the exact ' + (TARGET_W/72).toFixed(2)
      + 'in x ' + (TARGET_H/72).toFixed(2) + 'in canvas, resize manually via File > Page setup > Custom, then re-run this.');
  }
  var scaleX = finalW / oldW;
  var scaleY = finalH / oldH;

  slides.forEach(function(slide, idx) {
    var kept = {};
    slide.getPageElements().forEach(function(el) {
      var matchedKey = null;
      try {
        if (el.getPageElementType() === SlidesApp.PageElementType.SHAPE) {
          var txt = el.asShape().getText().asString();
          PLACEHOLDER_KEYS.forEach(function(key) { if (txt.indexOf(key) !== -1) matchedKey = key; });
        }
      } catch(e) {}

      if (matchedKey) {
        kept[matchedKey] = { left: el.getLeft(), top: el.getTop(), width: el.getWidth(), height: el.getHeight(), element: el };
      } else if (el.getPageElementType() === SlidesApp.PageElementType.GROUP) {
        // Don't blindly delete groups — a placeholder could be nested inside
        // one. Flag it and leave it alone rather than risk destroying it.
        Logger.log('[CertSwap] Slide ' + (idx + 1) + ': found a GROUP element — left untouched, check manually for leftover old artwork.');
      } else {
        try { el.remove(); } catch(e2) { Logger.log('[CertSwap] Slide ' + (idx + 1) + ': could not remove an old element: ' + e2.message); }
      }
    });

    var img = slide.insertImage(IMAGE_URLS[idx]);
    img.setLeft(0).setTop(0).setWidth(finalW).setHeight(finalH);
    img.sendToBack();

    PLACEHOLDER_KEYS.forEach(function(key) {
      var k = kept[key];
      if (!k) {
        Logger.log('[CertSwap] Slide ' + (idx + 1) + ': placeholder ' + key + ' not found — nothing to reposition, check manually.');
        return;
      }
      k.element.setLeft(k.left * scaleX);
      k.element.setTop(k.top * scaleY);
      k.element.setWidth(k.width * scaleX);
      k.element.setHeight(k.height * scaleY);
    });

    Logger.log('[CertSwap] Slide ' + (idx + 1) + ' done.');
  });

  Logger.log('[CertSwap] All slides processed. Open the Slides file and review each one — {{year}} is most likely to need a manual nudge.');
}

// ── ONE-TIME: fixes the distortion left by applyCanvaCertBackgrounds()'s
// stretch-to-exact-page-size fallback. The 2048x1447px artwork (1.415
// ratio) doesn't match the page's fixed 792x612pt ratio (1.294, and this
// CANNOT be changed — see file header), so instead of stretching the image
// to exactly 792x612 (squishing it), this scales it to COVER the page:
// height = page height, width scaled proportionally (overflows slightly),
// centered horizontally. Net effect: a small trim off the left/right edges
// of the background art, no squish/stretch distortion anywhere. Run once
// from the Apps Script editor, then re-test an actual certificate send.
function fixCertBackgroundsCoverFit() {
  var pres = SlidesApp.openById(CERT_TEMPLATE_ID);
  var pageW = pres.getPageWidth();
  var pageH = pres.getPageHeight();
  var IMG_RATIO = 2048 / 1447; // native artwork aspect ratio

  var coverW = pageH * IMG_RATIO;
  var coverH = pageH;
  var left = (pageW - coverW) / 2; // negative — centers the overflow evenly

  pres.getSlides().forEach(function(slide, idx) {
    var img = slide.getImages()[0];
    if (!img) {
      Logger.log('[CertFix] Slide ' + (idx + 1) + ': no image found — nothing to fix here.');
      return;
    }
    img.setWidth(coverW).setHeight(coverH).setLeft(left).setTop(0);
    Logger.log('[CertFix] Slide ' + (idx + 1) + ': image set to cover-fit — width=' + coverW.toFixed(1)
      + ' height=' + coverH.toFixed(1) + ' left=' + left.toFixed(1) + ' (page ' + pageW + 'x' + pageH + 'pt)');
  });

  Logger.log('[CertFix] Done. Page size is unchanged (' + pageW + 'x' + pageH + 'pt, immutable) — the artwork now covers it fully without stretching, trimmed ~'
    + Math.abs(left).toFixed(0) + 'pt off each side. Test an actual certificate send next.');
}

// ── SUPERSEDED — do not use. Attempted to create a Slides presentation at a
// custom page size to avoid the cover-fit trim above, but testing showed
// Slides.Presentations.create()'s pageSize field is silently ignored (the
// resulting file was always the default 720x405pt regardless of what was
// requested), so every element positioned/sized for the intended
// 1536x1085.25pt canvas badly overflowed the actual smaller page — this is
// what produced the badly cropped certificate PDF. Kept only as a record of
// what was tried; fixCertBackgroundsCoverFit() above is the real fix.
function rebuildCertTemplateAtCorrectSize() {
  var PT_PER_PX = 0.75;
  var TARGET_W = 2048 * PT_PER_PX; // 1536pt
  var TARGET_H = 1447 * PT_PER_PX; // 1085.25pt

  var oldPres = SlidesApp.openById(CERT_TEMPLATE_ID);
  var oldW = oldPres.getPageWidth();
  var oldH = oldPres.getPageHeight();
  var oldSlides = oldPres.getSlides();
  if (oldSlides.length !== 3) {
    Logger.log('[CertRebuild] Expected 3 slides in the source template, found ' + oldSlides.length + ' — aborting.');
    return;
  }

  var created = Slides.Presentations.create({
    title: 'JetLearn - Certificate Tool (Canva, ' + new Date().toISOString().slice(0, 10) + ')',
    pageSize: {
      width:  { magnitude: TARGET_W, unit: 'PT' },
      height: { magnitude: TARGET_H, unit: 'PT' }
    }
  });
  var newId = created.presentationId;
  var newPres = SlidesApp.openById(newId);

  var scaleX = TARGET_W / oldW;
  var scaleY = TARGET_H / oldH;

  oldSlides.forEach(function(oldSlide, idx) {
    var newSlide = newPres.appendSlide(oldSlide);
    newSlide.getPageElements().forEach(function(el) {
      el.setLeft(el.getLeft() * scaleX);
      el.setTop(el.getTop() * scaleY);
      el.setWidth(el.getWidth() * scaleX);
      el.setHeight(el.getHeight() * scaleY);
    });
    Logger.log('[CertRebuild] Slide ' + (idx + 1) + ' copied + rescaled.');
  });

  // The new presentation starts with one default blank slide before our 3
  // get appended — it's still at index 0, remove it.
  newPres.getSlides()[0].remove();

  Logger.log('[CertRebuild] Done. New presentation: https://docs.google.com/presentation/d/' + newId + '/edit');
  Logger.log('[CertRebuild] Review it, then update CERT_TEMPLATE_ID in CertificateService.js to: ' + newId);
}

// ── Resolve every contact email for a JLID's deal, not just the one passed
// in from the UI — a deal can have multiple associated contacts (both
// parents/guardians). Falls back to just the UI-supplied email if the
// HubSpot lookup fails or finds nothing extra. Returns a comma-joined
// string ready for GmailApp.sendEmail's 'to' param.
function _resolveAllCertEmails(jlid, fallbackEmail) {
  var emails = [];
  if (fallbackEmail) emails.push(String(fallbackEmail).trim());
  try {
    if (jlid) {
      var hs = fetchHubspotByJlid(jlid);
      if (hs && hs.success && hs.data && hs.data.dealId) {
        var res = getEmailsForDeal(hs.data.dealId);
        if (res && res.all) emails = emails.concat(res.all);
      }
    }
  } catch(e) {
    Logger.log('[Cert] _resolveAllCertEmails lookup failed (using fallback only): ' + e.message);
  }
  var deduped = emails.filter(function(e) { return e && isValidEmail(e); })
    .filter(function(e, i, arr) { return arr.indexOf(e) === i; });
  return deduped.length ? deduped.join(',') : fallbackEmail;
}

// Adds the emails typed on the certificates page to the ones found for the learner.
function _certWithExtras(list, extras) {
  var all = String(list || '').split(',').concat(extras || []).map(function(e) { return String(e || '').trim(); });
  var seen = {};
  return all.filter(function(e) { var k = e.toLowerCase(); if (!e || !isValidEmail(e) || seen[k]) return false; seen[k] = true; return true; }).join(',');
}

// ── HTML/PDF certificate generation — replaces the Slides-based pipeline's
// distortion/cropping problems entirely. Renders a plain HTML page at the
// artwork's true 2048x1447px size (no page-shape constraint like Slides
// has) and converts it via an external HTML-to-PDF API. Box positions/sizes
// below are EXACT values read from the working Slides template via
// diagCertShapePositions() (Dummy.js) — not estimated.
var CERT_HTML_LAYOUTS = {
  foundation: {
    bgUrl: 'https://cdn.jsdelivr.net/gh/legitshocky/Jet-learn-Images@main/1.png',
    name:   { left: 5.90,  top: 50.15, width: 92.48, height: 7.95 },
    course: { left: 5.62,  top: 64.01, width: 92.82, height: 5.38 },
    // yearLeft measured by pixel-scanning the actual PNG, tight y-band +
    // 3px-run filter to reject icon noise (two earlier looser scans gave
    // 70.98% and 75.7%, both wrong — rendered too far right in testing).
    year:   { left: 68.6,  top: 24.1,  width: 17.55, height: 5.94, size: 68 }
  },
  maths: {
    bgUrl: 'https://cdn.jsdelivr.net/gh/legitshocky/Jet-learn-Images@main/2.png',
    name:   { left: 4.57,  top: 45.87, width: 94.71, height: 7.95 },
    course: { left: 8.70,  top: 60.49, width: 85.57, height: 6.29 },
    year:   { left: 66.9,  top: 18.5,  width: 17.61, height: 5.94, size: 68 }
  },
  advanced: {
    bgUrl: 'https://cdn.jsdelivr.net/gh/legitshocky/Jet-learn-Images@main/3%20new.png',
    name:   { left: 38.00, top: 42.05, width: 65.11, height: 7.95 },
    course: { left: 39.76, top: 55.47, width: 59.68, height: 8.98 },
    year:   { left: 86.7,  top: 20.65, width: 17.64, height: 5.94, size: 68 }
  }
};

// Approximates the old Slides auto-scale-on-length behavior (see
// generateCertificatePDF below), recalibrated to the new template's larger
// px-based font sizes. Not exhaustively tested against every possible name
// length — revisit if a very long name/course is seen overflowing its box.
function _certHtmlFontSize(text, category, field) {
  var len = (text || '').length;
  if (field === 'name') {
    var nameBase = category === 'advanced' ? 68 : 78;
    if (len <= 20) return nameBase;
    if (len <= 26) return nameBase - 10;
    if (len <= 32) return nameBase - 20;
    return nameBase - 30;
  }
  var courseBase = category === 'advanced' ? 48 : 48;
  if (len <= 18) return courseBase;
  if (len <= 26) return courseBase - 5;
  if (len <= 36) return courseBase - 9;
  return courseBase - 12;
}

function getCertificatePdfHtml(learnerName, courseName, year) {
  var slideIndex = _getCertSlideIndex(courseName);
  var category = ['foundation', 'maths', 'advanced'][slideIndex];
  var layout = CERT_HTML_LAYOUTS[category];

  var data = {
    bgUrl: layout.bgUrl,
    learnerName: learnerName,
    courseName: courseName,
    year_: year,
    name: Object.assign({}, layout.name, { size: _certHtmlFontSize(learnerName, category, 'name') }),
    course: Object.assign({}, layout.course, { size: _certHtmlFontSize(courseName, category, 'course') }),
    year: layout.year
  };

  var template = HtmlService.createTemplateFromFile('CertificatePdfTemplate');
  template.data = data;
  return template.evaluate().getContent();
}

// Converts the certificate HTML to a PDF via PDFShift (pdfshift.io — free
// tier available). Requires a Script Property 'PDFSHIFT_API_KEY', set via
// the Apps Script editor's Project Settings > Script Properties (never
// paste the key into chat/code). Returns a PDF Blob at the HTML's native
// 2048x1447px size — no cropping, no distortion, true full-bleed.
// Reads every PDFSHIFT_API_KEY_N script property in order (1, 2, 3, ...)
// and returns them as an array. Falls back to the single PDFSHIFT_API_KEY
// property (pre-multi-account setup) if no numbered keys exist, so existing
// setups keep working unchanged.
function _getPdfShiftApiKeys() {
  var props = PropertiesService.getScriptProperties();
  var keys = [];
  for (var i = 1; i <= 10; i++) {
    var k = props.getProperty('PDFSHIFT_API_KEY_' + i);
    if (k) keys.push(k);
  }
  if (!keys.length) {
    var legacy = props.getProperty('PDFSHIFT_API_KEY');
    if (legacy) keys.push(legacy);
  }
  return keys;
}

function generateCertificatePdfViaHtml(learnerName, courseName, yearOverride) {
  var apiKeys = _getPdfShiftApiKeys();
  if (!apiKeys.length) throw new Error('No PDFShift API key found — set PDFSHIFT_API_KEY_1 (or PDFSHIFT_API_KEY) in Project Settings > Script Properties first.');

  var year = yearOverride ? String(yearOverride) : String(new Date().getFullYear());
  var html = getCertificatePdfHtml(learnerName, courseName, year);
  var fileName = learnerName.replace(/\s+/g, '_') + '_' + courseName.replace(/\s+/g, '_') + '_Certificate.pdf';

  var lastError = null;
  for (var i = 0; i < apiKeys.length; i++) {
    // Routed through monitoredFetch (not raw UrlFetchApp) with a distinct
    // serviceName per key ('PDFShift-Key1'/'Key2'/'Key3'/...) so the System
    // Health panel shows each account's call count separately — lets you
    // see at a glance which key is being used/exhausted.
    var response;
    try {
      response = monitoredFetch('https://api.pdfshift.io/v3/convert/pdf', {
        method: 'post',
        headers: { 'X-API-Key': apiKeys[i] },
        contentType: 'application/json',
        // 'width'/'height' aren't real PDFShift fields (confirmed via API 400
        // "Rogue field") — page size comes from the HTML's own @page rule.
        // 'delay' gives the Montserrat webfont time to finish loading before
        // the page is captured — 1500ms wasn't always enough, the year still
        // sometimes rendered in a fallback font (visibly different letterforms
        // from the heading baked into the background image). Bumped to 3000ms.
        payload: JSON.stringify({ source: html, sandbox: false, delay: 3000 }),
        muteHttpExceptions: true
      }, 'generateCertificatePdfViaHtml', 'PDFShift-Key' + (i + 1));
    } catch(fetchErr) {
      lastError = 'key #' + (i + 1) + ' threw: ' + fetchErr.message;
      Logger.log('[Cert] PDFShift ' + lastError + (i + 1 < apiKeys.length ? ' — trying next key' : ''));
      continue;
    }

    if (response.getResponseCode() === 200) {
      if (i > 0) Logger.log('[Cert] Generated using PDFShift key #' + (i + 1) + ' (earlier key(s) exhausted/failed).');
      return response.getBlob().setName(fileName).setContentType('application/pdf');
    }

    lastError = 'key #' + (i + 1) + ': (' + response.getResponseCode() + ') ' + response.getContentText();
    Logger.log('[Cert] PDFShift ' + lastError + (i + 1 < apiKeys.length ? ' — trying next key' : ''));
  }
  throw new Error('All ' + apiKeys.length + ' PDFShift key(s) failed. Last error — ' + lastError);
}

// TEST — generates one certificate per category (Foundation/Maths/Advanced)
// and saves them to CERT_SAVE_FOLDER, without sending any email. Run from
// the Apps Script editor once PDFSHIFT_API_KEY is set, then open the
// folder and check all 3 PDFs look right before wiring this into the real
// send flow.
function testGenerateCertificatePdfs() {
  var samples = [
    { name: 'Angelika Sharma', course: 'Animation with Scratch Jr' }, // → foundation
    { name: 'Rohan Mehta',     course: 'Maths Year 4' },              // → maths (confirmed tagged in Course Name sheet)
    { name: 'Dhairya Purbia',  course: 'AI-Powered Web Content Filtering Solution' } // → advanced/pro
  ];
  var folder = DriveApp.getFolderById(CERT_SAVE_FOLDER);
  samples.forEach(function(s) {
    try {
      var blob = generateCertificatePdfViaHtml(s.name, s.course);
      var file = folder.createFile(blob);
      Logger.log('[CertTest] ' + s.name + ' | ' + s.course + ' → ' + file.getUrl());
    } catch(e) {
      Logger.log('[CertTest] FAILED for ' + s.name + ': ' + e.message);
    }
  });
}

// TEST — generates just the Advanced/Pro sample (Dhairya Purbia), to check
// a single fix without burning credits on all 3 categories every time.
function testGenerateAdvancedCertificateOnly() {
  var blob = generateCertificatePdfViaHtml('Dhairya Purbia', 'AI-Powered Web Content Filtering Solution');
  var file = DriveApp.getFolderById(CERT_SAVE_FOLDER).createFile(blob);
  Logger.log('[CertTest] Dhairya Purbia → ' + file.getUrl());
}

// ── Course → slide index mapping ─────────────────────────────────────
// Reads col A (Course Name) + col C (Tagging) from the Course Name sheet.
// Tagging values: Foundation | Math | Advanced | Pro
// Cached per script execution so bulk sends only hit the sheet once.

var _certCategoryCache = null;

function _buildCertCategoryCache() {
  if (_certCategoryCache) return _certCategoryCache;
  _certCategoryCache = {};
  try {
    var data = _getCachedSheetData(CONFIG.SHEETS.COURSE_NAME);
    if (data && data.length > 1) {
      for (var i = 1; i < data.length; i++) {
        var name = String(data[i][0] || '').trim();
        var tag  = String(data[i][2] || '').trim(); // col C
        if (name && tag) _certCategoryCache[name.toLowerCase()] = tag.toLowerCase();
      }
    }
    Logger.log('[Cert] Category cache built: ' + Object.keys(_certCategoryCache).length + ' entries');
  } catch(e) {
    Logger.log('[Cert] Category cache error: ' + e.message);
  }
  return _certCategoryCache;
}

function _getCertSlideIndex(courseName) {
  if (!courseName) return 2;
  var low   = courseName.toLowerCase().trim();
  var cache = _buildCertCategoryCache();
  var tag   = cache[low] || '';

  if (tag === 'foundation') return 0;
  if (tag === 'math')       return 1;
  // Advanced and Pro both use slide 3
  if (tag === 'advanced' || tag === 'pro') return 2;

  // Fallback if course not in sheet yet
  Logger.log('[Cert] Course not in category sheet, using fallback: ' + courseName);
  if (/\bmath/i.test(low)) return 1;
  return 2;
}

// ── Populate col C of Course Name sheet with category ────────────────
function updateCourseCategories() {
  try {
    var ss    = _getSpreadsheet(CONFIG.MIGRATION_SHEET_ID);
    var sheet = ss.getSheetByName(CONFIG.SHEETS.COURSE_NAME);
    if (!sheet) throw new Error('Course Name sheet not found');

    var lastRow = sheet.getLastRow();
    if (lastRow < 2) { Logger.log('[updateCourseCategories] No data rows'); return; }

    sheet.getRange(1, 3).setValue('Category');

    var courseCol  = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
    var categories = courseCol.map(function(row) {
      var name = String(row[0] || '').trim();
      if (!name) return [''];
      var idx = _getCertSlideIndex(name);
      var label = idx === 0 ? 'Foundation' : idx === 1 ? 'Math'
                : /^advanced\b/i.test(name) ? 'Advanced' : 'Pro';
      return [label];
    });

    sheet.getRange(2, 3, categories.length, 1).setValues(categories);
    Logger.log('[updateCourseCategories] Updated ' + categories.length + ' rows');
    return { success: true, updated: categories.length };
  } catch(e) {
    Logger.log('[updateCourseCategories] Error: ' + e.message);
    return { success: false, message: e.message };
  }
}

// ── Certificate Log ──────────────────────────────────────────────────
/**
 * Writes one row to the "Certificate Log" tab in JetLearn App Data.
 * Creates the sheet with headers if it doesn't exist yet.
 */
function _logCertificate(jlid, learnerName, courseName, year, parentEmail, sentBy, driveUrl, status, notes) {
  try {
    var HEADERS = [
      'Timestamp', 'JLID', 'Learner Name', 'Course', 'Year',
      'Parent Email', 'Sent By', 'Status', 'Drive URL', 'Notes'
    ];
    var sheet = getOrCreateAppDataSheet(CONFIG.APP_DATA_SHEETS.CERTIFICATE_LOG);

    // Write headers if sheet is brand new (only 1 row max or empty)
    if (sheet.getLastRow() === 0) {
      sheet.appendRow(HEADERS);
      // Format header row
      var hRange = sheet.getRange(1, 1, 1, HEADERS.length);
      hRange.setFontWeight('bold').setBackground('#6366f1').setFontColor('#ffffff');
      sheet.setFrozenRows(1);
      sheet.setColumnWidth(1, 160);  // Timestamp
      sheet.setColumnWidth(2, 140);  // JLID
      sheet.setColumnWidth(3, 160);  // Learner Name
      sheet.setColumnWidth(4, 200);  // Course
      sheet.setColumnWidth(5, 60);   // Year
      sheet.setColumnWidth(6, 220);  // Parent Email
      sheet.setColumnWidth(7, 180);  // Sent By
      sheet.setColumnWidth(8, 80);   // Status
      sheet.setColumnWidth(9, 280);  // Drive URL
      sheet.setColumnWidth(10, 200); // Notes
    }

    sheet.appendRow([
      new Date(),
      jlid        || '',
      learnerName || '',
      courseName  || '',
      year        || '',
      parentEmail || '',
      sentBy      || '',
      status      || 'Sent',
      driveUrl    || '',
      notes       || ''
    ]);
    SpreadsheetApp.flush();
    try { _clearAppDataCache(CONFIG.APP_DATA_SHEETS.CERTIFICATE_LOG); } catch(e) {}
  } catch(e) {
    Logger.log('[Cert] _logCertificate error: ' + e.message);
  }
}

// ── Get Certificate Log (for live log on dashboard) ──────────────────
/**
 * Returns last N rows from Certificate Log sheet.
 * Groups by date so UI can show "Today", "Yesterday", etc.
 */
function getCertificateLog(limit) {
  try {
    limit = limit || 50;
    var sheet = getOrCreateAppDataSheet(CONFIG.APP_DATA_SHEETS.CERTIFICATE_LOG);
    var lastRow = sheet.getLastRow();
    if (lastRow < 2) return { success: true, rows: [], todayCount: 0 };

    var startRow = Math.max(2, lastRow - limit + 1);
    var numRows  = lastRow - startRow + 1;
    var data     = sheet.getRange(startRow, 1, numRows, 10).getValues();

    var today = new Date();
    today.setHours(0, 0, 0, 0);
    var todayCount = 0;

    // Reverse so newest first
    var rows = data.reverse().map(function(r) {
      var ts = r[0] ? new Date(r[0]) : null;
      var isToday = ts && ts >= today;
      if (isToday) todayCount++;
      return {
        timestamp:   ts ? Utilities.formatDate(ts, Session.getScriptTimeZone(), 'dd MMM yyyy HH:mm') : '',
        jlid:        String(r[1] || ''),
        learnerName: String(r[2] || ''),
        course:      String(r[3] || ''),
        year:        String(r[4] || ''),
        parentEmail: String(r[5] || ''),
        sentBy:      String(r[6] || ''),
        status:      String(r[7] || 'Sent'),
        driveUrl:    String(r[8] || ''),
        notes:       String(r[9] || ''),
        isToday:     isToday
      };
    });

    return { success: true, rows: rows, todayCount: todayCount };
  } catch(e) {
    Logger.log('[Cert] getCertificateLog error: ' + e.message);
    return { success: false, message: e.message, rows: [], todayCount: 0 };
  }
}

// ── Public "My Certificates" page context ─────────────────────────────
// Returns every certificate on record for a JLID (a learner who's completed
// multiple courses gets one row per certificate) — newest first. Backs the
// public jetlearn-kit-links.web.app/certificates/{JLID} page, same pattern
// as getKitTrackContext() in KitTrackingService.js.
function getCertificatesForJlid(jlid) {
  try {
    jlid = String(jlid || '').replace(/^"+|"+$/g, '').trim().toUpperCase();
    if (!jlid) return { success: false, message: 'Missing learner reference in this link.' };

    var sheet = getOrCreateAppDataSheet(CONFIG.APP_DATA_SHEETS.CERTIFICATE_LOG);
    var lastRow = sheet.getLastRow();
    if (lastRow < 2) return { success: false, message: 'No certificates found for this link.' };

    var data = sheet.getRange(2, 1, lastRow - 1, 10).getValues();
    var learnerName = '';
    var certs = [];
    var seenCourse = {};
    // newest first, so when the same course appears twice (an older duplicate) only the latest is shown
    data.slice().reverse().forEach(function(r) {
      if (String(r[1] || '').trim().toUpperCase() !== jlid) return;
      var st = String(r[7] || '').trim().toLowerCase();
      if (st && st !== 'sent') return;
      var ck = normalizeCourseNameForMatch(r[3]);
      if (seenCourse[ck]) return;
      seenCourse[ck] = true;
      learnerName = String(r[2] || '').trim() || learnerName;
      var ts = r[0] ? new Date(r[0]) : null;
      certs.push({
        course: String(r[3] || '').trim(),
        year: String(r[4] || '').trim(),
        driveUrl: String(r[8] || '').trim(),
        timestamp: ts ? Utilities.formatDate(ts, Session.getScriptTimeZone(), 'MMM d, yyyy') : '',
        sortTs: ts ? ts.getTime() : 0
      });
    });

    if (!certs.length) return { success: false, message: 'We could not find any certificates for this link. Please contact JetLearn support.' };
    certs.sort(function(a, b) { return b.sortTs - a.sortTs; });
    certs.forEach(function(c) { delete c.sortTs; });

    return { success: true, jlid: jlid, learnerName: learnerName, certificates: certs };
  } catch(e) {
    Logger.log('[Cert] getCertificatesForJlid ERROR: ' + e.message);
    return { success: false, message: 'Something went wrong loading this page. Please contact JetLearn support.' };
  }
}

// ── Verify placeholders exist on all 3 slides (run once to check) ────
function verifyCertificateTemplate() {
  try {
    var pres   = SlidesApp.openById(CERT_TEMPLATE_ID);
    var slides = pres.getSlides();
    Logger.log('Total slides: ' + slides.length);

    var REQUIRED = ['{{learnerName}}', '{{courseName}}', '{{year}}'];
    var slideLabels = ['Foundation', 'Maths', 'Pro/Advanced'];

    slides.forEach(function(slide, idx) {
      Logger.log('\n── Slide ' + (idx + 1) + ' (' + (slideLabels[idx] || 'Extra') + ') ──');
      var shapes = slide.getShapes();
      var allText = '';
      shapes.forEach(function(shape) {
        try {
          var t = shape.getText().asString();
          if (t.trim()) {
            Logger.log('  Shape: "' + t.trim().substring(0, 80) + '"');
            allText += t;
          }
        } catch(e) {}
      });
      REQUIRED.forEach(function(ph) {
        var found = allText.indexOf(ph) > -1;
        Logger.log('  ' + ph + ' → ' + (found ? '✅ FOUND' : '❌ MISSING'));
      });
    });

    Logger.log('\n✅ Verification complete. Fix any MISSING placeholders before generating certificates.');
  } catch(e) {
    Logger.log('❌ Error: ' + e.message);
    Logger.log('Check that the script has access to the Slides file (share with the script owner email).');
  }
}

// ── Core: generate certificate PDF blob ──────────────────────────────
/**
 * @param {string} learnerName   - Full learner name
 * @param {string} courseName    - Course just completed
 * @param {number|string} [yearOverride] - Optional year (default: current year)
 * @returns {Blob} PDF blob, or null on error
 */
function generateCertificatePDF(learnerName, courseName, yearOverride) {
  var tempPresId = null;
  try {
    var year       = yearOverride ? String(yearOverride) : String(new Date().getFullYear());
    var slideIndex = _getCertSlideIndex(courseName);

    Logger.log('[Cert] Generating certificate: ' + learnerName + ' | ' + courseName + ' | slide ' + (slideIndex + 1));

    // 1. Open source template — get the target slide
    var srcPres  = SlidesApp.openById(CERT_TEMPLATE_ID);
    var srcSlide = srcPres.getSlides()[slideIndex];
    if (!srcSlide) throw new Error('Slide index ' + slideIndex + ' not found in template');

    // 2. Copy the ENTIRE template (preserves page dimensions / custom size)
    //    then remove every slide except the one we need
    //    Drive API can be flaky — retry up to 3 times
    var tempFile = null;
    var copyErr  = null;
    for (var attempt = 0; attempt < 3; attempt++) {
      try {
        if (attempt > 0) Utilities.sleep(2000);
        tempFile = DriveApp.getFileById(CERT_TEMPLATE_ID).makeCopy('_cert_temp_' + Date.now());
        copyErr  = null;
        break;
      } catch(ce) {
        copyErr = ce;
        Logger.log('[Cert] makeCopy attempt ' + (attempt + 1) + ' failed: ' + ce.message);
      }
    }
    if (!tempFile) throw new Error('Drive copy failed after 3 attempts: ' + (copyErr ? copyErr.message : 'unknown'));
    tempPresId   = tempFile.getId();
    var tempPres = SlidesApp.openById(tempPresId);

    // Keep only the target slide — delete all others
    var allSlides = tempPres.getSlides();
    for (var s = allSlides.length - 1; s >= 0; s--) {
      if (s !== slideIndex) allSlides[s].remove();
    }
    var pastedSlide = tempPres.getSlides()[0];

    // 3. Replace placeholders — preserves all existing font/size/color
    pastedSlide.replaceAllText('{{learnerName}}', learnerName);
    pastedSlide.replaceAllText('{{courseName}}',  courseName);
    pastedSlide.replaceAllText('{{year}}',        year);

    // 4. Auto-scale font size to prevent wrapping on long names
    var shapes = pastedSlide.getShapes();
    shapes.forEach(function(shape) {
      try {
        var txt = shape.getText().asString().trim();

        if (txt === learnerName) {
          // Learner name: scale down for long names
          var nameSize = learnerName.length <= 14 ? 36
                       : learnerName.length <= 20 ? 32
                       : learnerName.length <= 26 ? 28
                       : 24;
          shape.getText().getTextStyle().setFontSize(nameSize);
        }

        if (txt === courseName) {
          // Course name: scale down for very long course names
          var courseSize = courseName.length <= 18 ? 28
                         : courseName.length <= 26 ? 24
                         : courseName.length <= 36 ? 20
                         : 16;
          shape.getText().getTextStyle().setFontSize(courseSize);
        }
      } catch(se) {}
    });

    tempPres.saveAndClose();

    // 4. Export as PDF via DriveApp.getAs() — avoids UrlFetch bandwidth quota
    var fileName = learnerName.replace(/\s+/g, '_') + '_' + courseName.replace(/\s+/g, '_') + '_Certificate.pdf';
    var pdfBlob  = DriveApp.getFileById(tempPresId).getAs('application/pdf').setName(fileName);

    // Save to Drive folder
    var savedFile = null;
    var driveUrl  = null;
    try {
      var folder   = DriveApp.getFolderById(CERT_SAVE_FOLDER);
      savedFile    = folder.createFile(pdfBlob);
      savedFile.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
      driveUrl     = 'https://drive.google.com/file/d/' + savedFile.getId() + '/view';
      Logger.log('[Cert] Saved to Drive: ' + driveUrl);
    } catch(fe) {
      Logger.log('[Cert] Drive save warning (non-fatal): ' + fe.message);
    }

    Logger.log('[Cert] PDF generated: ' + fileName + ' (' + pdfBlob.getBytes().length + ' bytes)');

    // Return blob + metadata
    pdfBlob._driveUrl  = driveUrl;
    pdfBlob._savedFile = savedFile;
    return pdfBlob;

  } catch(e) {
    Logger.log('[Cert] generateCertificatePDF ERROR for "' + courseName + '": ' + e.message);
    // Re-throw so caller can surface actual error message (not just null)
    throw new Error(e.message);
  } finally {
    // Always clean up temp presentation
    if (tempPresId) {
      try { DriveApp.getFileById(tempPresId).setTrashed(true); } catch(ce) {}
    }
  }
}

// ── Send certificate email to parent ─────────────────────────────────
/**
 * Called from migration flow when CCTC is confirmed.
 * @param {string} jlid
 * @param {string} learnerName
 * @param {string} courseName       - Course being completed (triggers cert)
 * @param {string} parentEmail
 * @param {string} parentName
 * @param {string} performedBy      - CLS user email for audit log
 * @returns {{ success: boolean, message: string }}
 */
// Has this learner already been sent this course's certificate? Looks in the Certificate Log (Status = Sent). Returns { on, driveUrl } or null.
// Matches by JLID (or, when the row has none, by learner name) and by course name (spelling differences ignored).
function _certAlreadySent(jlid, learnerName, courseName) {
  try {
    var sheet = getOrCreateAppDataSheet(CONFIG.APP_DATA_SHEETS.CERTIFICATE_LOG);
    var last = sheet.getLastRow();
    if (last < 2) return null;
    var want = normalizeCourseNameForMatch(courseName);
    var wantAlt = want;
    try { wantAlt = normalizeCourseNameForMatch(canonicalCourseName(courseName)); } catch (e) {}
    var id = String(jlid || '').trim().toUpperCase();
    var nm = String(learnerName || '').trim().toLowerCase().replace(/\s+/g, ' ');
    var rows = sheet.getRange(2, 1, last - 1, 10).getValues();
    for (var i = rows.length - 1; i >= 0; i--) {
      var r = rows[i];
      var st = String(r[7] || '').trim().toLowerCase();
      if (st && st !== 'sent') continue;
      var rid = String(r[1] || '').trim().toUpperCase();
      var same = id ? rid === id : (nm && String(r[2] || '').trim().toLowerCase().replace(/\s+/g, ' ') === nm);
      if (!same) continue;
      var rc = normalizeCourseNameForMatch(r[3]);
      var rcAlt = rc;
      try { rcAlt = normalizeCourseNameForMatch(canonicalCourseName(String(r[3]))); } catch (e2) {}
      if (rc === want || rc === wantAlt || rcAlt === want || rcAlt === wantAlt) {
        var d = r[0] instanceof Date ? r[0] : new Date(r[0]);
        return { on: isNaN(d.getTime()) ? '' : Utilities.formatDate(d, Session.getScriptTimeZone(), 'd MMM yyyy'), driveUrl: String(r[8] || '') };
      }
    }
  } catch (e) { Logger.log('[Cert] _certAlreadySent: ' + e.message); }
  return null;
}

function sendCourseCertificateEmail(jlid, learnerName, courseName, parentEmail, parentName, performedBy) {
  try {
    if (!parentEmail) return { success: false, message: 'No parent email.' };

    // Already sent (e.g. the learner was migrated twice)? Do not send, log or note it a second time.
    var prev = _certAlreadySent(jlid, learnerName, courseName);
    if (prev) {
      Logger.log('[Cert] Skipped — ' + courseName + ' certificate for ' + jlid + ' was already sent on ' + prev.on);
      return { success: true, skipped: true, message: 'Certificate for ' + courseName + ' was already sent' + (prev.on ? ' on ' + prev.on : '') + ' — not sent again.', driveUrl: prev.driveUrl || null };
    }

    Logger.log('[Cert] sendCourseCertificateEmail: ' + jlid + ' | ' + courseName + ' → ' + parentEmail);

    // 1. Generate PDF
    var pdfBlob = generateCertificatePDF(learnerName, courseName);
    if (!pdfBlob) return { success: false, message: 'Certificate PDF generation failed.' };

    // 2. Build email
    var year    = new Date().getFullYear();
    var subject = 'JetLearn - ' + learnerName + ' has completed ' + courseName + ' - Certificate Enclosed';

    // ── Course row ────────────────────────────────────────────────────────────
    var courseRowHtml = '<tr>'
      + '<td style="padding-top:13px;padding-bottom:13px;padding-left:20px;padding-right:10px;">'
      +   '<table role="presentation" cellpadding="0" cellspacing="0" border="0">'
      +     '<tr>'
      +       '<td width="24" valign="middle" style="padding-right:10px;">'
      +         '<span style="display:block;width:22px;height:22px;background-color:#ecfdf5;border:1.5px solid #6ee7b7;'
      +               'border-radius:6px;text-align:center;font-size:12px;line-height:20px;color:#059669;font-family:Arial;">&#10003;</span>'
      +       '</td>'
      +       '<td valign="middle" style="color:#1a1560;font-size:13.5px;font-weight:700;font-family:Arial,Helvetica,sans-serif;">'
      +         courseName
      +       '</td>'
      +     '</tr>'
      +   '</table>'
      + '</td>'
      + '<td style="padding-top:13px;padding-bottom:13px;padding-left:10px;padding-right:20px;'
      +       'color:#f97316;font-size:13px;font-weight:800;font-family:Arial,Helvetica,sans-serif;'
      +       'white-space:nowrap;width:60px;">'
      +   year
      + '</td>'
      + '</tr>';

    // ── HTML body (same template as sendBulkCertificates, single-course variant) ──
    var htmlBody =
      '<table role="presentation" cellpadding="0" cellspacing="0" border="0" width="100%" style="background-color:#eeeef6;padding-top:24px;padding-bottom:24px;">'
    + '<tr><td align="center" valign="top" style="padding-left:12px;padding-right:12px;">'

    // Card
    + '<table role="presentation" cellpadding="0" cellspacing="0" border="0" width="100%" style="max-width:580px;background-color:#ffffff;border-radius:16px;border:1px solid #ddd9f5;">'

    // Header
    + '<tr><td align="center" valign="top" style="background-color:#1a1560;border-radius:16px 16px 0 0;padding-top:36px;padding-bottom:32px;padding-left:40px;padding-right:40px;">'
    +   '<img src="https://cdn.jsdelivr.net/gh/legitshocky/Jet-learn-Images@main/Logo.png" alt="JetLearn" width="140" style="display:block;margin-left:auto;margin-right:auto;margin-bottom:20px;border:0;outline:none;text-decoration:none;max-width:140px;height:auto;">'
    +   '<table role="presentation" cellpadding="0" cellspacing="0" border="0" style="margin-left:auto;margin-right:auto;margin-bottom:16px;">'
    +     '<tr><td style="background-color:#f97316;border-radius:100px;padding-top:5px;padding-bottom:5px;padding-left:16px;padding-right:16px;">'
    +       '<span style="color:#ffffff;font-size:11px;font-weight:700;font-family:Arial,Helvetica,sans-serif;letter-spacing:0.8px;text-transform:uppercase;white-space:nowrap;">&#127881; Certificate of Achievement</span>'
    +     '</td></tr>'
    +   '</table>'
    +   '<h1 style="color:#ffffff;font-size:24px;font-weight:800;line-height:1.3;margin-top:0;margin-bottom:8px;font-family:Arial,Helvetica,sans-serif;text-align:center;">' + learnerName + ' Did It!</h1>'
    +   '<p style="color:#c7d2fe;font-size:13px;font-weight:400;line-height:1.5;margin-top:0;margin-bottom:0;font-family:Arial,Helvetica,sans-serif;text-align:center;">World\'s Top Rated AI, Coding &amp; STEM Academy for Kids</p>'
    + '</td></tr>'

    // Orange bar
    + '<tr><td style="height:4px;background-color:#f97316;font-size:0;line-height:0;">&nbsp;</td></tr>'

    // Hero banner
    + '<tr><td style="background-color:#fff7ed;border-bottom:1px solid #fed7aa;padding-top:20px;padding-bottom:20px;padding-left:32px;padding-right:32px;">'
    +   '<table role="presentation" cellpadding="0" cellspacing="0" border="0" width="100%"><tr>'
    +     '<td width="52" valign="middle" style="font-size:40px;line-height:1;padding-right:14px;">&#127942;</td>'
    +     '<td valign="middle">'
    +       '<p style="color:#f97316;font-size:14px;margin-top:0;margin-bottom:4px;font-family:Arial,Helvetica,sans-serif;">&#9733;&#9733;&#9733;&#9733;&#9733;</p>'
    +       '<p style="color:#92400e;font-size:13px;font-weight:600;line-height:1.6;margin-top:0;margin-bottom:0;font-family:Arial,Helvetica,sans-serif;"><span style="color:#7c2d12;font-weight:700;">' + learnerName + '</span> has earned a certificate!</p>'
    +     '</td>'
    +   '</tr></table>'
    + '</td></tr>'

    // Body
    + '<tr><td style="background-color:#ffffff;padding-top:36px;padding-bottom:36px;padding-left:40px;padding-right:40px;">'
    +   '<p style="color:#111827;font-size:15px;font-weight:700;line-height:1.5;margin-top:0;margin-bottom:14px;font-family:Arial,Helvetica,sans-serif;">Dear ' + (parentName || 'Parent') + ',</p>'
    +   '<p style="color:#4b5563;font-size:14px;font-weight:400;line-height:1.85;margin-top:0;margin-bottom:24px;font-family:Arial,Helvetica,sans-serif;">We are absolutely thrilled to share that <span style="color:#1a1560;font-weight:700;">' + learnerName + '</span> has successfully completed the <span style="color:#1a1560;font-weight:700;">' + courseName + '</span> course at JetLearn. The certificate is attached &#8212; a milestone worth celebrating!</p>'

    // Cert table card
    +   '<table role="presentation" cellpadding="0" cellspacing="0" border="0" width="100%" style="border-radius:14px;border:1.5px solid #ddd9f5;margin-bottom:24px;">'
    +     '<tr><td colspan="2" style="background-color:#1a1560;border-radius:14px 14px 0 0;padding-top:13px;padding-bottom:13px;padding-left:20px;padding-right:20px;">'
    +       '<table role="presentation" cellpadding="0" cellspacing="0" border="0" width="100%"><tr>'
    +         '<td style="color:#c7d2fe;font-size:11px;font-weight:700;font-family:Arial,Helvetica,sans-serif;letter-spacing:0.7px;text-transform:uppercase;">Certificate Earned</td>'
    +         '<td align="right"><span style="background-color:#f97316;color:#ffffff;font-size:11px;font-weight:700;font-family:Arial,Helvetica,sans-serif;padding-top:3px;padding-bottom:3px;padding-left:12px;padding-right:12px;border-radius:100px;">1 Course</span></td>'
    +       '</tr></table>'
    +     '</td></tr>'
    +     '<tr style="background-color:#f8f7ff;">'
    +       '<td style="padding-top:9px;padding-bottom:9px;padding-left:20px;padding-right:10px;font-size:11px;font-weight:700;color:#9ca3af;font-family:Arial,Helvetica,sans-serif;letter-spacing:0.7px;text-transform:uppercase;border-bottom:1px solid #f0eeff;">COURSE</td>'
    +       '<td style="padding-top:9px;padding-bottom:9px;padding-left:10px;padding-right:20px;font-size:11px;font-weight:700;color:#9ca3af;font-family:Arial,Helvetica,sans-serif;letter-spacing:0.7px;text-transform:uppercase;border-bottom:1px solid #f0eeff;white-space:nowrap;width:60px;">YEAR</td>'
    +     '</tr>'
    +     courseRowHtml
    +   '</table>'

    // Callout
    +   '<table role="presentation" cellpadding="0" cellspacing="0" border="0" width="100%" style="background-color:#fff7ed;border:1.5px solid #fed7aa;border-radius:14px;margin-bottom:24px;">'
    +     '<tr><td style="padding-top:18px;padding-bottom:18px;padding-left:20px;padding-right:20px;">'
    +       '<table role="presentation" cellpadding="0" cellspacing="0" border="0" width="100%"><tr>'
    +         '<td width="42" valign="top" style="padding-right:14px;">'
    +           '<span style="display:block;width:38px;height:38px;background-color:#f97316;border-radius:10px;text-align:center;font-size:20px;line-height:38px;">&#11088;</span>'
    +         '</td>'
    +         '<td valign="middle" style="color:#92400e;font-size:13.5px;font-weight:500;line-height:1.75;font-family:Arial,Helvetica,sans-serif;">'
    +           'We encourage you to save and share <span style="color:#7c2d12;font-weight:700;">' + learnerName + '\'s certificate</span> &#8212; it is proof of curiosity, persistence, and a love for learning that will carry them far.'
    +         '</td>'
    +       '</tr></table>'
    +     '</td></tr>'
    +   '</table>'

    // View all certificates CTA
    +   '<table role="presentation" cellpadding="0" cellspacing="0" border="0" width="100%" style="margin-bottom:24px;"><tr><td align="center">'
    +     '<a href="https://jetlearn-kit-links.web.app/certificates/' + encodeURIComponent(jlid || '') + '" style="display:inline-block;background-color:#1a1560;color:#ffffff;font-size:13.5px;font-weight:700;font-family:Arial,Helvetica,sans-serif;text-decoration:none;padding-top:12px;padding-bottom:12px;padding-left:28px;padding-right:28px;border-radius:100px;">View All ' + learnerName + '\'s Certificates &#8594;</a>'
    +   '</td></tr></table>'

    // Closing
    +   '<p style="color:#4b5563;font-size:14px;font-weight:400;line-height:1.85;margin-top:0;margin-bottom:28px;font-family:Arial,Helvetica,sans-serif;">Thank you for trusting JetLearn with <span style="color:#1a1560;font-weight:700;">' + learnerName + '\'s</span> education. We are excited to see what they build next!</p>'

    // Divider
    +   '<table role="presentation" cellpadding="0" cellspacing="0" border="0" width="100%" style="margin-bottom:20px;"><tr><td style="height:1px;background-color:#f0eeff;font-size:0;line-height:0;">&nbsp;</td></tr></table>'

    // Sign-off
    +   '<p style="color:#6b7280;font-size:14px;font-weight:400;margin-top:0;margin-bottom:4px;font-family:Arial,Helvetica,sans-serif;">Warm regards,</p>'
    +   '<p style="color:#1a1560;font-size:18px;font-weight:800;margin-top:0;margin-bottom:4px;font-family:Arial,Helvetica,sans-serif;">Team JetLearn &#9889;</p>'
    +   '<p style="color:#9ca3af;font-size:12px;font-weight:400;margin-top:0;margin-bottom:0;font-family:Arial,Helvetica,sans-serif;">World\'s Top Rated AI, Coding &amp; STEM Academy for Kids</p>'
    + '</td></tr>'

    // Footer
    + '<tr><td style="background-color:#f5f3ff;border-top:1px solid #ddd9f5;border-radius:0 0 16px 16px;padding-top:16px;padding-bottom:16px;padding-left:40px;padding-right:40px;text-align:center;">'
    +   '<p style="color:#9ca3af;font-size:12px;font-weight:400;margin-top:0;margin-bottom:0;font-family:Arial,Helvetica,sans-serif;line-height:1.6;">'
    +     'JetLearn &nbsp;&middot;&nbsp; hello@jet-learn.com &nbsp;&middot;&nbsp; '
    +     '<a href="https://jet-learn.com" style="color:#6366f1;text-decoration:none;font-weight:600;">jet-learn.com</a>'
    +   '</p>'
    + '</td></tr>'

    + '</table>'
    + '</td></tr></table>';

    // 3. Send — to every contact email on the deal, not just the one passed in
    GmailApp.sendEmail(_resolveAllCertEmails(jlid, parentEmail), subject, '', {
      htmlBody   : htmlBody,
      attachments: [pdfBlob],
      name       : 'JetLearn',
      from       : 'hello@jet-learn.com',
      replyTo    : 'hello@jet-learn.com'
    });

    // 4. Audit log
    try {
      logAction(
        'Certificate Sent',
        jlid,
        learnerName + ' completed ' + courseName + '. Certificate emailed to ' + parentEmail,
        '',
        performedBy || ''
      );
    } catch(ae) {}

    // Log to Certificate Log sheet
    _logCertificate(
      jlid, learnerName, courseName, new Date().getFullYear(),
      parentEmail, performedBy,
      pdfBlob._driveUrl || '',
      'Sent', 'Single certificate — CCTC migration'
    );

    // Also log to Audit Log
    try {
      logAction('Certificate Sent', jlid,
        learnerName, '', '', courseName, 'Success',
        'Certificate emailed to ' + parentEmail, 'Course Completion', performedBy);
    } catch(ae) {}

    Logger.log('[Cert] Certificate sent to ' + parentEmail);

    // 5. HubSpot: note on deal + tick checkbox — via background trigger (avoids timeout)
    try {
      if (jlid) {
        var sc2 = CacheService.getScriptCache();
        var singlePayload = { jlid: jlid, learnerName: learnerName, parentEmail: parentEmail,
          performedBy: performedBy || '', driveUrl: pdfBlob._driveUrl || '',
          courses: [{ name: courseName, year: new Date().getFullYear() }], failed: [] };
        sc2.put('CERT_HS_PENDING_' + jlid, JSON.stringify(singlePayload), 600);
        var qRaw2 = sc2.get('CERT_HS_QUEUE');
        var q2 = []; try { if (qRaw2) q2 = JSON.parse(qRaw2); } catch(e) {}
        if (q2.indexOf(jlid) === -1) q2.push(jlid);
        sc2.put('CERT_HS_QUEUE', JSON.stringify(q2), 600);
        ScriptApp.getProjectTriggers().forEach(function(t) {
          if (t.getHandlerFunction() === '_processPendingCertHS') ScriptApp.deleteTrigger(t);
        });
        ScriptApp.newTrigger('_processPendingCertHS').timeBased().after(5000).create();
      }
    } catch(hse) {
      Logger.log('[Cert] Single cert HS trigger (non-fatal): ' + hse.message);
    }

    return {
      success  : true,
      message  : 'Certificate sent to ' + parentEmail,
      driveUrl : pdfBlob._driveUrl  || null,
      driveFile: pdfBlob._savedFile || null
    };

  } catch(e) {
    Logger.log('[Cert] sendCourseCertificateEmail error: ' + e.message);
    return { success: false, message: e.message };
  }
}

// ── Re-send certificate from log (uses existing Drive file if available) ──
function resendCertificate(jlid, learnerName, courseName, parentEmail, parentName, performedBy, existingDriveUrl) {
  try {
    if (!parentEmail) return { success: false, message: 'No parent email.' };

    var pdfBlob;
    if (existingDriveUrl) {
      // Re-use existing Drive file — extract file ID and fetch as blob
      try {
        var match = existingDriveUrl.match(/\/d\/([a-zA-Z0-9_-]+)\//);
        if (match) {
          var file = DriveApp.getFileById(match[1]);
          pdfBlob = file.getBlob().setName(learnerName + ' - ' + courseName + ' Certificate.pdf');
          pdfBlob._driveUrl = existingDriveUrl;
        }
      } catch(fe) {
        Logger.log('[Cert] Re-use Drive file failed, regenerating: ' + fe.message);
      }
    }
    // Fall back to regenerating if Drive file not available
    if (!pdfBlob) {
      pdfBlob = generateCertificatePDF(learnerName, courseName);
      if (!pdfBlob) return { success: false, message: 'Certificate PDF generation failed.' };
    }

    var year    = new Date().getFullYear();
    var subject = 'JetLearn - ' + learnerName + ' has completed ' + courseName + ' - Certificate Enclosed';
    // Web app "My Certificates" page — shows every cert on record for this
    // learner (not just this one), inline preview + share buttons, instead
    // of a raw Drive link to a single PDF.
    var myCertsUrl = jlid ? 'https://jetlearn-kit-links.web.app/certificates/' + encodeURIComponent(jlid) : '';
    GmailApp.sendEmail(_resolveAllCertEmails(jlid, parentEmail), subject, '', {
      htmlBody   : '<p>Dear ' + (parentName || 'Parent') + ',</p><p>Please find attached the certificate for <b>' + learnerName + '</b> completing <b>' + courseName + '</b>.</p>' + (myCertsUrl ? '<p>You can also view all of ' + learnerName + '\'s certificates online: <a href="' + myCertsUrl + '">View Certificates</a></p>' : '') + '<p>Team JetLearn</p>',
      attachments: [pdfBlob],
      name       : 'JetLearn',
      from       : 'hello@jet-learn.com',
      replyTo    : 'hello@jet-learn.com'
    });

    _logCertificate(jlid, learnerName, courseName, year, parentEmail, performedBy, pdfBlob._driveUrl || '', 'Re-sent', 'Resent from dashboard');

    // HubSpot note
    try {
      var token = PropertiesService.getScriptProperties().getProperty('HUBSPOT_API_KEY');
      if (token && jlid) {
        var dr = fetchHubspotByJlid(jlid);
        if (dr && dr.success && dr.data && dr.data.dealId) {
          var noteLines = ['📜 Certificate Re-sent', 'Learner : ' + learnerName + ' (' + jlid + ')',
            'Sent to : ' + parentEmail, 'Sent by : ' + (performedBy || 'System'),
            'Course  : ' + courseName];
          if (myCertsUrl) noteLines.push('\n🔗 View all certificates: ' + myCertsUrl);
          _certCreateDealNote(dr.data.dealId, noteLines.join('\n'), token);
        }
      }
    } catch(he) { Logger.log('[Cert] Resend HS note (non-fatal): ' + he.message); }

    return { success: true, message: 'Certificate re-sent to ' + parentEmail, driveUrl: pdfBlob._driveUrl || null };
  } catch(e) {
    Logger.log('[Cert] resendCertificate error: ' + e.message);
    return { success: false, message: e.message };
  }
}

// ── HubSpot: create a note engagement on a deal ──────────────────────
// Uses legacy engagements v1 API — simpler, reliable, no association type guessing.
function _certCreateDealNote(dealId, noteBody, token) {
  try {
    // CRM v3 Notes API — associates directly with deal only (not tickets)
    var payload = {
      properties: {
        hs_note_body : noteBody,
        hs_timestamp : String(new Date().getTime())
      },
      associations: [{
        to   : { id: Number(dealId) },
        types: [{ associationCategory: 'HUBSPOT_DEFINED', associationTypeId: 214 }]
      }]
    };
    var resp = monitoredFetch('https://api.hubapi.com/crm/v3/objects/notes', {
      method: 'post',
      headers: { 'Authorization': 'Bearer ' + token, 'Content-Type': 'application/json' },
      payload: JSON.stringify(payload),
      muteHttpExceptions: true
    });
    Logger.log('[Cert] Deal note (v3) → ' + resp.getResponseCode() + ' ' + resp.getContentText().substring(0, 200));
  } catch(e) {
    Logger.log('[Cert] _certCreateDealNote error: ' + e.message);
  }
}

// ── HubSpot: tick course_completion_certificates_sent_to_the_parent ──
function _certTickCourseSent(dealId, courseName, token) {
  try {
    var PROP = 'course_completion_certificates_sent_to_the_parent';

    // 1. Fetch current ticked values
    var getResp = monitoredFetch(
      'https://api.hubapi.com/crm/v3/objects/deals/' + dealId + '?properties=' + PROP,
      { headers: { 'Authorization': 'Bearer ' + token }, muteHttpExceptions: true }
    );
    var currentVal = '';
    if (getResp.getResponseCode() === 200) {
      try { currentVal = JSON.parse(getResp.getContentText()).properties[PROP] || ''; } catch(pe) {}
    }

    // 2. Find matching option value from HubSpot property definition
    var optionVal = courseName; // fallback: raw name
    try {
      var propResp = monitoredFetch(
        'https://api.hubapi.com/crm/v3/properties/deals/' + PROP,
        { headers: { 'Authorization': 'Bearer ' + token }, muteHttpExceptions: true }
      );
      if (propResp.getResponseCode() === 200) {
        var options = JSON.parse(propResp.getContentText()).options || [];
        var norm = function(s){ return String(s).toLowerCase().replace(/[^a-z0-9]/g, ''); };
        var cn = norm(courseName);
        // Exact value match → label match → substring match
        var matched = '';
        for (var i = 0; i < options.length; i++) {
          if (norm(options[i].value) === cn) { matched = options[i].value; break; }
        }
        if (!matched) {
          for (var i = 0; i < options.length; i++) {
            if (norm(options[i].label) === cn) { matched = options[i].value; break; }
          }
        }
        if (!matched) {
          var bestLen = 0;
          options.forEach(function(o) {
            var ol = norm(o.label);
            if ((cn.indexOf(ol) > -1 || ol.indexOf(cn) > -1) && ol.length > bestLen) {
              matched = o.value; bestLen = ol.length;
            }
          });
        }
        if (matched) optionVal = matched;
      }
    } catch(oe) { Logger.log('[Cert] option fetch warn: ' + oe.message); }

    // 3. Append to existing semicolon-separated list (no duplicates)
    var existing = currentVal ? currentVal.split(';').map(function(s){ return s.trim(); }).filter(Boolean) : [];
    if (existing.indexOf(optionVal) === -1) existing.push(optionVal);
    var newVal = existing.join(';');

    // 4. PATCH deal
    var patchResp = monitoredFetch('https://api.hubapi.com/crm/v3/objects/deals/' + dealId, {
      method: 'patch',
      headers: { 'Authorization': 'Bearer ' + token, 'Content-Type': 'application/json' },
      payload: JSON.stringify({ properties: { [PROP]: newVal } }),
      muteHttpExceptions: true
    });
    Logger.log('[Cert] Tick cert checkbox → ' + patchResp.getResponseCode() + ' val=' + newVal);
  } catch(e) {
    Logger.log('[Cert] _certTickCourseSent error: ' + e.message);
  }
}

// ── Get completed course history for a learner (from CPRS) ───────────
/**
 * Reads Athena CPRS sheet and returns distinct courses the learner has
 * sessions in, sorted by first session date. Each entry includes the
 * inferred completion year so CLS can override before bulk-sending.
 *
 * @param {string} jlid
 * @returns {{ success:boolean, courses:[{course,firstDate,lastDate,year,sessionsDone}], learnerName:string }}
 */
function getLearnerCourseHistory(query) {
  try {
    if (!query) return { success: false, message: 'JLID or name required.' };
    var cprsMap = _buildCPRSMap();

    // Find by JLID or by name (partial match)
    var jlid = query.trim();
    var rows = cprsMap[jlid] || [];

    if (!rows.length) {
      // Try name search — find JLID whose learner name contains query
      var qLow = query.toLowerCase();
      var prmsMap = _buildPRMSMap();
      Object.keys(prmsMap).forEach(function(k) {
        if (!rows.length) {
          var nm = (prmsMap[k].learnerName || '').toLowerCase();
          if (nm.indexOf(qLow) > -1) { jlid = k; rows = cprsMap[k] || []; }
        }
      });
    }
    if (!rows.length) return { success: false, message: 'No CPRS data found for ' + jlid };

    // Group by course name
    var courseMap = {};
    rows.forEach(function(r) {
      if (!r.course) return;
      var key = r.course.trim();
      if (!courseMap[key]) courseMap[key] = { sessions: [], happened: 0 };
      if (r.date) courseMap[key].sessions.push(r.date);
      if (r.happened) courseMap[key].happened++;
    });

    // Build sorted list
    var list = Object.keys(courseMap).map(function(courseName) {
      var dates = courseMap[courseName].sessions
        .filter(function(d){ return d instanceof Date && !isNaN(d); })
        .sort(function(a,b){ return a - b; });
      var firstDate = dates.length ? dates[0]           : null;
      var lastDate  = dates.length ? dates[dates.length-1] : null;
      var year      = lastDate ? lastDate.getFullYear() : new Date().getFullYear();
      return {
        course      : courseName,
        firstDate   : firstDate ? firstDate.toISOString().split('T')[0] : '',
        lastDate    : lastDate  ? lastDate.toISOString().split('T')[0]  : '',
        year        : year,
        sessionsDone: courseMap[courseName].happened
      };
    }).filter(function(c){ return c.sessionsDone > 0; })
      .sort(function(a,b){ return (a.firstDate || '') < (b.firstDate || '') ? -1 : 1; });

    // Learner name from first row
    var learnerName = '';
    try {
      var prmsMap = _buildPRMSMap();
      if (prmsMap[jlid]) learnerName = prmsMap[jlid].learnerName || '';
    } catch(e) {}

    return { success: true, courses: list, learnerName: learnerName, jlid: jlid };
  } catch(e) {
    Logger.log('[Cert] getLearnerCourseHistory error: ' + e.message);
    return { success: false, message: e.message };
  }
}

// ── Pool-based bulk PDF generation ───────────────────────────────────
/**
 * Generates N certificate PDFs using 3 shared pool copies (one per slide type).
 * Only 3 makeCopy calls regardless of how many certs — eliminates Drive rate limits.
 *
 * @param {string} learnerName
 * @param {Array<{name:string, year:number}>} courses
 * @returns {Array<{name, year, blob, driveUrl, error}>}
 */
function _generateBulkCertPDFs(learnerName, courses) {
  var SLIDE_NAMES = ['Foundation', 'Maths', 'Pro'];
  var poolIds     = {};   // slideIndex → fileId
  var origSizes   = {};   // 'si:placeholder' → fontSize (for reset)

  try {
    // ── Step 1: Read original font sizes from template (once) ──────────
    try {
      var tmpl = SlidesApp.openById(CERT_TEMPLATE_ID);
      [0, 1, 2].forEach(function(si) {
        var slide = tmpl.getSlides()[si];
        if (!slide) return;
        slide.getShapes().forEach(function(shape) {
          try {
            var txt = shape.getText().asString().trim();
            if (txt === '{{learnerName}}' || txt === '{{courseName}}' || txt === '{{year}}') {
              var sz = shape.getText().getTextStyle().getFontSize();
              if (sz) origSizes[si + ':' + txt] = sz;
            }
          } catch(e) {}
        });
      });
    } catch(re) {
      Logger.log('[Cert] origSizes read warn: ' + re.message);
    }

    // ── Step 2: Make 3 slim pool copies (one per slide type), with retry ─
    [0, 1, 2].forEach(function(si) {
      for (var a = 0; a < 4; a++) {
        try {
          if (a > 0) Utilities.sleep(3000);
          var copy  = DriveApp.getFileById(CERT_TEMPLATE_ID).makeCopy('_cert_pool_' + SLIDE_NAMES[si]);
          var pres  = SlidesApp.openById(copy.getId());
          var slides = pres.getSlides();
          for (var s = slides.length - 1; s >= 0; s--) {
            if (s !== si) slides[s].remove();
          }
          pres.saveAndClose();
          poolIds[si] = copy.getId();
          Logger.log('[Cert] Pool ready: ' + SLIDE_NAMES[si] + ' (' + copy.getId() + ')');
          break;
        } catch(ce) {
          Logger.log('[Cert] Pool ' + SLIDE_NAMES[si] + ' attempt ' + (a + 1) + ': ' + ce.message);
          if (a === 3) Logger.log('[Cert] Pool ' + SLIDE_NAMES[si] + ' UNAVAILABLE after 4 attempts');
        }
      }
    });

    // ── Step 3: Generate each cert using its pool copy ──────────────────
    var results = [];

    courses.forEach(function(c, idx) {
      if (idx > 0) Utilities.sleep(1500);
      var result = { name: c.name, year: c.year, blob: null, driveUrl: null, error: null };

      try {
        var si     = _getCertSlideIndex(c.name);
        var poolId = poolIds[si];
        if (!poolId) throw new Error('Pool unavailable for slide type ' + SLIDE_NAMES[si]);

        var year     = c.year ? String(c.year) : String(new Date().getFullYear());
        var fileName = learnerName.replace(/\s+/g,'_') + '_' + c.name.replace(/\s+/g,'_') + '_Certificate.pdf';
        Logger.log('[Cert] → ' + c.name + ' (' + year + ') pool=' + SLIDE_NAMES[si]);

        // Open pool, fill
        var pres  = SlidesApp.openById(poolId);
        var slide = pres.getSlides()[0];
        slide.replaceAllText('{{learnerName}}', learnerName);
        slide.replaceAllText('{{courseName}}',  c.name);
        slide.replaceAllText('{{year}}',        year);

        // Font scaling
        slide.getShapes().forEach(function(shape) {
          try {
            var txt = shape.getText().asString().trim();
            if (txt === learnerName) {
              var ns = learnerName.length <= 14 ? 36 : learnerName.length <= 20 ? 32 :
                       learnerName.length <= 26 ? 28 : 24;
              shape.getText().getTextStyle().setFontSize(ns);
            }
            if (txt === c.name) {
              var cs = c.name.length <= 18 ? 28 : c.name.length <= 26 ? 24 :
                       c.name.length <= 36 ? 20 : 16;
              shape.getText().getTextStyle().setFontSize(cs);
            }
          } catch(se) {}
        });
        pres.saveAndClose();

        // Export PDF — retry up to 3 times
        var blob = null;
        for (var pa = 0; pa < 3; pa++) {
          try {
            if (pa > 0) Utilities.sleep(3000);
            blob = DriveApp.getFileById(poolId).getAs('application/pdf').setName(fileName);
            break;
          } catch(pe) {
            Logger.log('[Cert] getAs attempt ' + (pa+1) + ' "' + c.name + '": ' + pe.message);
            if (pa === 2) throw pe;
          }
        }

        // Save to Drive folder
        try {
          var saved = DriveApp.getFolderById(CERT_SAVE_FOLDER).createFile(blob);
          saved.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
          result.driveUrl = 'https://drive.google.com/file/d/' + saved.getId() + '/view';
          blob._driveUrl  = result.driveUrl;
        } catch(fe) {
          Logger.log('[Cert] Drive folder save (non-fatal): ' + fe.message);
        }

        result.blob = blob;
        Logger.log('[Cert] ✅ ' + c.name);

        // Reset pool slide for next reuse
        var presR  = SlidesApp.openById(poolId);
        var slideR = presR.getSlides()[0];
        slideR.replaceAllText(learnerName, '{{learnerName}}');
        slideR.replaceAllText(c.name,      '{{courseName}}');
        slideR.replaceAllText(year,        '{{year}}');
        // Restore original font sizes
        slideR.getShapes().forEach(function(shape) {
          try {
            var txt = shape.getText().asString().trim();
            var origSz = origSizes[si + ':' + txt];
            if (origSz) shape.getText().getTextStyle().setFontSize(origSz);
          } catch(se) {}
        });
        presR.saveAndClose();

      } catch(e) {
        result.error = e.message;
        Logger.log('[Cert] ❌ "' + c.name + '": ' + e.message);
      }

      results.push(result);
    });

    return results;

  } finally {
    // Always trash pool copies
    Object.keys(poolIds).forEach(function(si) {
      try { DriveApp.getFileById(poolIds[si]).setTrashed(true); } catch(e) {}
    });
    Logger.log('[Cert] Pool copies cleaned up');
  }
}

// ── Send multiple certificates in one email ───────────────────────────
/**
 * @param {object} data
 *   jlid, learnerName, parentEmail, parentName, performedBy
 *   courses: [{ name:string, year:number }]
 * @returns {{ success:boolean, sent:number, failed:string[], message:string }}
 */
function sendBulkCertificates(data) {
  try {
    var jlid        = data.jlid        || '';
    var learnerName = data.learnerName  || '';
    var parentEmail = data.parentEmail  || '';
    var parentName  = data.parentName   || 'Parent';
    var performedBy = data.performedBy  || '';
    var courses     = data.courses      || [];

    if (!parentEmail) return { success: false, message: 'No parent email.' };
    if (!courses.length) return { success: false, message: 'No courses selected.' };

    // Skip certificates this learner has already been sent (unless the caller explicitly forces a re-send)
    var alreadySent = [];
    if (!data.force) {
      courses = courses.filter(function(c) {
        var prev = _certAlreadySent(jlid, learnerName, c.name);
        if (prev) { alreadySent.push(c.name + (prev.on ? ' (sent ' + prev.on + ')' : '')); return false; }
        return true;
      });
      if (!courses.length) {
        return { success: true, skipped: true, alreadySent: alreadySent, message: 'Nothing sent — these certificates were already sent: ' + alreadySent.join(', ') + '.' };
      }
    }

    // ── Generate all PDFs via pool approach (3 makeCopy calls max) ─────
    var results  = _generateBulkCertPDFs(learnerName, courses);
    var blobs    = [];
    var failed   = [];
    var sentList = [];

    results.forEach(function(r) {
      if (r.blob) {
        blobs.push(r.blob);
        sentList.push(r.name + ' (' + r.year + ')');
      } else {
        failed.push(r.name + (r.error ? ' [' + r.error + ']' : ''));
      }
    });

    if (!blobs.length) return { success: false, message: 'All PDF generations failed.', failed: failed };

    var isBulk  = courses.length > 1;
    var subject = isBulk
      ? 'JetLearn - ' + learnerName + ' - Course Completion Certificates (' + courses.length + ' courses)'
      : 'JetLearn - ' + learnerName + ' has completed ' + courses[0].name + ' - Certificate Enclosed';

    // ── Course rows (table-safe, fully inline) ────────────────────────────────
    var courseRowsHtml = sentList.map(function(n, i) {
      var courseName   = n.split(' (')[0];
      var year         = n.match(/\((\d+)\)/)[1];
      var isLast       = i === sentList.length - 1;
      var rowBorder    = isLast ? '' : 'border-bottom:1px solid #f8f7ff;';
      return '<tr>'
        + '<td style="padding-top:13px;padding-bottom:13px;padding-left:20px;padding-right:10px;' + rowBorder + '">'
        +   '<table role="presentation" cellpadding="0" cellspacing="0" border="0">'
        +     '<tr>'
        +       '<td width="24" valign="middle" style="padding-right:10px;">'
        +         '<span style="display:block;width:22px;height:22px;background-color:#ecfdf5;border:1.5px solid #6ee7b7;'
        +               'border-radius:6px;text-align:center;font-size:12px;line-height:20px;color:#059669;font-family:Arial;">&#10003;</span>'
        +       '</td>'
        +       '<td valign="middle" style="color:#1a1560;font-size:13.5px;font-weight:700;font-family:Arial,Helvetica,sans-serif;">'
        +         courseName
        +       '</td>'
        +     '</tr>'
        +   '</table>'
        + '</td>'
        + '<td style="padding-top:13px;padding-bottom:13px;padding-left:10px;padding-right:20px;'
        +       'color:#f97316;font-size:13px;font-weight:800;font-family:Arial,Helvetica,sans-serif;'
        +       'white-space:nowrap;width:60px;' + rowBorder + '">'
        +   year
        + '</td>'
        + '</tr>';
    }).join('');

    // ── HTML body ─────────────────────────────────────────────────────────────
    var certCountLabel = isBulk ? courses.length + ' Courses' : '1 Course';
    var heroText = isBulk
      ? 'A big achievement deserves a big celebration.<br><span style="color:#7c2d12;font-weight:700;">' + learnerName + '</span> has earned ' + courses.length + ' certificates!'
      : '<span style="color:#7c2d12;font-weight:700;">' + learnerName + '</span> has earned a certificate!';
    var introText = isBulk
      ? 'We are absolutely thrilled to share that <span style="color:#1a1560;font-weight:700;">' + learnerName + '</span> has successfully completed the following courses at JetLearn. Each certificate is attached as a separate PDF &#8212; a milestone worth celebrating!'
      : 'We are absolutely thrilled to share that <span style="color:#1a1560;font-weight:700;">' + learnerName + '</span> has successfully completed the <span style="color:#1a1560;font-weight:700;">' + courses[0].name + '</span> course at JetLearn. The certificate is attached &#8212; a milestone worth celebrating!';

    var htmlBody =
      '<table role="presentation" cellpadding="0" cellspacing="0" border="0" width="100%" style="background-color:#eeeef6;padding-top:24px;padding-bottom:24px;">'
    + '<tr><td align="center" valign="top" style="padding-left:12px;padding-right:12px;">'

    // Card
    + '<table role="presentation" cellpadding="0" cellspacing="0" border="0" width="100%" style="max-width:580px;background-color:#ffffff;border-radius:16px;border:1px solid #ddd9f5;">'

    // Header
    + '<tr><td align="center" valign="top" style="background-color:#1a1560;border-radius:16px 16px 0 0;padding-top:36px;padding-bottom:32px;padding-left:40px;padding-right:40px;">'
    +   '<img src="https://cdn.jsdelivr.net/gh/legitshocky/Jet-learn-Images@main/Logo.png" alt="JetLearn" width="140" style="display:block;margin-left:auto;margin-right:auto;margin-bottom:20px;border:0;outline:none;text-decoration:none;max-width:140px;height:auto;">'
    +   '<table role="presentation" cellpadding="0" cellspacing="0" border="0" style="margin-left:auto;margin-right:auto;margin-bottom:16px;">'
    +     '<tr><td style="background-color:#f97316;border-radius:100px;padding-top:5px;padding-bottom:5px;padding-left:16px;padding-right:16px;">'
    +       '<span style="color:#ffffff;font-size:11px;font-weight:700;font-family:Arial,Helvetica,sans-serif;letter-spacing:0.8px;text-transform:uppercase;white-space:nowrap;">&#127881; Certificate of Achievement</span>'
    +     '</td></tr>'
    +   '</table>'
    +   '<h1 style="color:#ffffff;font-size:24px;font-weight:800;line-height:1.3;margin-top:0;margin-bottom:8px;font-family:Arial,Helvetica,sans-serif;text-align:center;">'
    +     (isBulk ? 'Celebrating ' + learnerName + '\'s Success!' : learnerName + ' Did It!')
    +   '</h1>'
    +   '<p style="color:#c7d2fe;font-size:13px;font-weight:400;line-height:1.5;margin-top:0;margin-bottom:0;font-family:Arial,Helvetica,sans-serif;text-align:center;">World\'s Top Rated AI, Coding &amp; STEM Academy for Kids</p>'
    + '</td></tr>'

    // Orange bar
    + '<tr><td style="height:4px;background-color:#f97316;font-size:0;line-height:0;">&nbsp;</td></tr>'

    // Hero banner
    + '<tr><td style="background-color:#fff7ed;border-bottom:1px solid #fed7aa;padding-top:20px;padding-bottom:20px;padding-left:32px;padding-right:32px;">'
    +   '<table role="presentation" cellpadding="0" cellspacing="0" border="0" width="100%"><tr>'
    +     '<td width="52" valign="middle" style="font-size:40px;line-height:1;padding-right:14px;">&#127942;</td>'
    +     '<td valign="middle">'
    +       '<p style="color:#f97316;font-size:14px;margin-top:0;margin-bottom:4px;font-family:Arial,Helvetica,sans-serif;">&#9733;&#9733;&#9733;&#9733;&#9733;</p>'
    +       '<p style="color:#92400e;font-size:13px;font-weight:600;line-height:1.6;margin-top:0;margin-bottom:0;font-family:Arial,Helvetica,sans-serif;">' + heroText + '</p>'
    +     '</td>'
    +   '</tr></table>'
    + '</td></tr>'

    // Body
    + '<tr><td style="background-color:#ffffff;padding-top:36px;padding-bottom:36px;padding-left:40px;padding-right:40px;">'
    +   '<p style="color:#111827;font-size:15px;font-weight:700;line-height:1.5;margin-top:0;margin-bottom:14px;font-family:Arial,Helvetica,sans-serif;">Dear ' + (parentName || 'Parent') + ',</p>'
    +   '<p style="color:#4b5563;font-size:14px;font-weight:400;line-height:1.85;margin-top:0;margin-bottom:24px;font-family:Arial,Helvetica,sans-serif;">' + introText + '</p>'

    // Cert table card
    +   '<table role="presentation" cellpadding="0" cellspacing="0" border="0" width="100%" style="border-radius:14px;border:1.5px solid #ddd9f5;margin-bottom:24px;">'
    +     '<tr><td colspan="2" style="background-color:#1a1560;border-radius:14px 14px 0 0;padding-top:13px;padding-bottom:13px;padding-left:20px;padding-right:20px;">'
    +       '<table role="presentation" cellpadding="0" cellspacing="0" border="0" width="100%"><tr>'
    +         '<td style="color:#c7d2fe;font-size:11px;font-weight:700;font-family:Arial,Helvetica,sans-serif;letter-spacing:0.7px;text-transform:uppercase;">Certificates Earned</td>'
    +         '<td align="right"><span style="background-color:#f97316;color:#ffffff;font-size:11px;font-weight:700;font-family:Arial,Helvetica,sans-serif;padding-top:3px;padding-bottom:3px;padding-left:12px;padding-right:12px;border-radius:100px;">' + certCountLabel + '</span></td>'
    +       '</tr></table>'
    +     '</td></tr>'
    +     '<tr style="background-color:#f8f7ff;">'
    +       '<td style="padding-top:9px;padding-bottom:9px;padding-left:20px;padding-right:10px;font-size:11px;font-weight:700;color:#9ca3af;font-family:Arial,Helvetica,sans-serif;letter-spacing:0.7px;text-transform:uppercase;border-bottom:1px solid #f0eeff;">COURSE</td>'
    +       '<td style="padding-top:9px;padding-bottom:9px;padding-left:10px;padding-right:20px;font-size:11px;font-weight:700;color:#9ca3af;font-family:Arial,Helvetica,sans-serif;letter-spacing:0.7px;text-transform:uppercase;border-bottom:1px solid #f0eeff;white-space:nowrap;width:60px;">YEAR</td>'
    +     '</tr>'
    +     courseRowsHtml
    +   '</table>'

    // Callout
    +   '<table role="presentation" cellpadding="0" cellspacing="0" border="0" width="100%" style="background-color:#fff7ed;border:1.5px solid #fed7aa;border-radius:14px;margin-bottom:24px;">'
    +     '<tr><td style="padding-top:18px;padding-bottom:18px;padding-left:20px;padding-right:20px;">'
    +       '<table role="presentation" cellpadding="0" cellspacing="0" border="0" width="100%"><tr>'
    +         '<td width="42" valign="top" style="padding-right:14px;">'
    +           '<span style="display:block;width:38px;height:38px;background-color:#f97316;border-radius:10px;text-align:center;font-size:20px;line-height:38px;">&#11088;</span>'
    +         '</td>'
    +         '<td valign="middle" style="color:#92400e;font-size:13.5px;font-weight:500;line-height:1.75;font-family:Arial,Helvetica,sans-serif;">'
    +           'We encourage you to save and share <span style="color:#7c2d12;font-weight:700;">' + learnerName + '\'s certificates</span> &#8212; they are proof of curiosity, persistence, and a love for learning that will carry them far.'
    +         '</td>'
    +       '</tr></table>'
    +     '</td></tr>'
    +   '</table>'

    // View all certificates CTA
    +   '<table role="presentation" cellpadding="0" cellspacing="0" border="0" width="100%" style="margin-bottom:24px;"><tr><td align="center">'
    +     '<a href="https://jetlearn-kit-links.web.app/certificates/' + encodeURIComponent(jlid || '') + '" style="display:inline-block;background-color:#1a1560;color:#ffffff;font-size:13.5px;font-weight:700;font-family:Arial,Helvetica,sans-serif;text-decoration:none;padding-top:12px;padding-bottom:12px;padding-left:28px;padding-right:28px;border-radius:100px;">View All ' + learnerName + '\'s Certificates &#8594;</a>'
    +   '</td></tr></table>'

    // Closing
    +   '<p style="color:#4b5563;font-size:14px;font-weight:400;line-height:1.85;margin-top:0;margin-bottom:28px;font-family:Arial,Helvetica,sans-serif;">Thank you for trusting JetLearn with <span style="color:#1a1560;font-weight:700;">' + learnerName + '\'s</span> education. We are excited to see what they build next!</p>'

    // Divider
    +   '<table role="presentation" cellpadding="0" cellspacing="0" border="0" width="100%" style="margin-bottom:20px;"><tr><td style="height:1px;background-color:#f0eeff;font-size:0;line-height:0;">&nbsp;</td></tr></table>'

    // Sign-off
    +   '<p style="color:#6b7280;font-size:14px;font-weight:400;margin-top:0;margin-bottom:4px;font-family:Arial,Helvetica,sans-serif;">Warm regards,</p>'
    +   '<p style="color:#1a1560;font-size:18px;font-weight:800;margin-top:0;margin-bottom:4px;font-family:Arial,Helvetica,sans-serif;">Team JetLearn &#9889;</p>'
    +   '<p style="color:#9ca3af;font-size:12px;font-weight:400;margin-top:0;margin-bottom:0;font-family:Arial,Helvetica,sans-serif;">World\'s Top Rated AI, Coding &amp; STEM Academy for Kids</p>'
    + '</td></tr>'

    // Footer
    + '<tr><td style="background-color:#f5f3ff;border-top:1px solid #ddd9f5;border-radius:0 0 16px 16px;padding-top:16px;padding-bottom:16px;padding-left:40px;padding-right:40px;text-align:center;">'
    +   '<p style="color:#9ca3af;font-size:12px;font-weight:400;margin-top:0;margin-bottom:0;font-family:Arial,Helvetica,sans-serif;line-height:1.6;">'
    +     'JetLearn &nbsp;&middot;&nbsp; hello@jet-learn.com &nbsp;&middot;&nbsp; '
    +     '<a href="https://jet-learn.com" style="color:#6366f1;text-decoration:none;font-weight:600;">jet-learn.com</a>'
    +   '</p>'
    + '</td></tr>'

    + '</table>'
    + '</td></tr></table>';

    // ── Send — to every contact email on the deal, not just the one passed in ──
    GmailApp.sendEmail(_certWithExtras(_resolveAllCertEmails(jlid, parentEmail), data.extraEmails), subject, '', {
      htmlBody   : htmlBody,
      attachments: blobs,
      name       : 'JetLearn',
      from       : 'hello@jet-learn.com',
      replyTo    : 'hello@jet-learn.com'
    });

    // ── Log each cert (use results array for accurate status + driveUrl) ─────
    results.forEach(function(r) {
      _logCertificate(
        jlid, learnerName, r.name, r.year,
        parentEmail, performedBy,
        r.driveUrl || '',
        r.blob ? 'Sent' : 'Failed',
        r.blob ? ('Bulk send — ' + blobs.length + ' certificate(s)') : ('Failed: ' + (r.error || 'unknown'))
      );
    });

    // ── Audit log ─────────────────────────────────────────────────────────────
    try {
      logAction('Bulk Certificates Sent', jlid, learnerName, '', '',
        sentList.join(', '), 'Success',
        blobs.length + ' cert(s) emailed to ' + parentEmail,
        'Bulk Certificate Request', performedBy);
    } catch(ae) {}

    Logger.log('[Cert] Bulk: ' + blobs.length + ' certs sent to ' + parentEmail);

    // ── HubSpot: note + checkbox tick — fire via 1-min trigger to avoid timeout ──
    try {
      if (jlid) {
        var sc3 = CacheService.getScriptCache();
        // Strip error detail from failed names before storing in HS payload
        var failedNames = failed.map(function(f){ return f.replace(/\s*\[.*\]$/, ''); });
        var firstDriveUrl = (blobs[0] && blobs[0]._driveUrl) ? blobs[0]._driveUrl : '';
        var certPayload = { jlid: jlid, learnerName: learnerName, parentEmail: parentEmail,
                            performedBy: performedBy || '', driveUrl: firstDriveUrl,
                            courses: courses, failed: failedNames };
        sc3.put('CERT_HS_PENDING_' + jlid, JSON.stringify(certPayload), 600);
        // Queue: append jlid so trigger knows which keys to process
        var qRaw = sc3.get('CERT_HS_QUEUE');
        var q = []; try { if (qRaw) q = JSON.parse(qRaw); } catch(e) {}
        if (q.indexOf(jlid) === -1) q.push(jlid);
        sc3.put('CERT_HS_QUEUE', JSON.stringify(q), 600);
        ScriptApp.getProjectTriggers().forEach(function(t) {
          if (t.getHandlerFunction() === '_processPendingCertHS') ScriptApp.deleteTrigger(t);
        });
        ScriptApp.newTrigger('_processPendingCertHS').timeBased().after(5000).create();
      }
    } catch(hse2) {
      Logger.log('[Cert] Bulk HS trigger setup (non-fatal): ' + hse2.message);
    }

    return {
      success : true,
      sent    : blobs.length,
      failed  : failed,
      message : blobs.length + ' certificate(s) sent to ' + parentEmail
        + (failed.length ? '. Failed: ' + failed.join(', ') : '')
    };

  } catch(e) {
    Logger.log('[Cert] sendBulkCertificates error: ' + e.message);
    return { success: false, message: e.message };
  }
}

// ── Resend failed certificates from log ──────────────────────────────
/**
 * Called from the Certificate Log "Resend Selected" button.
 * @param {Array<{jlid, learnerName, course, year, parentEmail, sentBy}>} items
 * @returns {{ success:boolean, message:string }}
 */
function resendFailedCertificates(items) {
  try {
    if (!items || !items.length) return { success: false, message: 'No items to resend.' };

    // Group by learner+email (multiple learners could be selected)
    var groups = {};
    items.forEach(function(item) {
      var key = (item.jlid || item.learnerName) + '||' + item.parentEmail;
      if (!groups[key]) {
        groups[key] = {
          jlid       : item.jlid        || '',
          learnerName: item.learnerName  || '',
          parentEmail: item.parentEmail  || '',
          parentName : 'Parent',
          performedBy: item.sentBy       || '',
          courses    : []
        };
      }
      groups[key].courses.push({ name: item.course, year: item.year || new Date().getFullYear() });
    });

    var totalSent   = 0;
    var totalFailed = [];
    var messages    = [];

    Object.keys(groups).forEach(function(key) {
      var g = groups[key];
      Logger.log('[Cert] Resending ' + g.courses.length + ' cert(s) for ' + g.learnerName);
      var result = sendBulkCertificates(g);
      if (result.success) {
        totalSent += result.sent || 0;
        if (result.failed && result.failed.length) {
          result.failed.forEach(function(f){ totalFailed.push(f); });
        }
        messages.push(g.learnerName + ': ' + (result.sent || 0) + ' sent');
      } else {
        totalFailed.push(g.learnerName + ': ' + (result.message || 'failed'));
        messages.push(g.learnerName + ': failed — ' + result.message);
      }
    });

    var msg = totalSent + ' certificate(s) resent.'
      + (totalFailed.length ? ' Failed: ' + totalFailed.join(', ') : '');

    return {
      success: totalSent > 0 || totalFailed.length === 0,
      sent   : totalSent,
      failed : totalFailed,
      message: msg
    };

  } catch(e) {
    Logger.log('[Cert] resendFailedCertificates error: ' + e.message);
    return { success: false, message: e.message };
  }
}

// ── Quick test (run from editor) ──────────────────────────────────────
function testCertificateGeneration() {
  var tests = [
    { learner: 'Ahaan Padia',  course: 'Animation with Scratch Jr',   expected: 'Slide 1 (Foundation)' },
    { learner: 'Riya Sharma',  course: 'Maths Year 4',                expected: 'Slide 2 (Maths)'      },
    { learner: 'Arjun Mehta', course: 'Python Game Developer',        expected: 'Slide 3 (Pro)'        }
  ];

  tests.forEach(function(t) {
    Logger.log('\n── Test: ' + t.learner + ' | ' + t.course + ' (expect: ' + t.expected + ')');
    var idx = _getCertSlideIndex(t.course);
    Logger.log('   Slide index: ' + idx + ' → ' + ['Foundation','Maths','Pro/Advanced'][idx]);

    var pdf = generateCertificatePDF(t.learner, t.course);
    if (pdf) {
      Logger.log('   ✅ PDF generated: ' + pdf.getName() + ' (' + Math.round(pdf.getBytes().length / 1024) + ' KB)');
      Logger.log('   📁 Drive URL: ' + (pdf._driveUrl || '(not saved)'));
    } else {
      Logger.log('   ❌ PDF generation failed');
    }
  });
}
