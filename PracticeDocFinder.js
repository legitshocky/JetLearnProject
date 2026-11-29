// ============================================================
// PRACTICE DOC FINDER — Operations page → "Practice Doc" tab
// Enter a JLID: finds the learner's practice document (the link on the HubSpot deal, else a document with that JLID in the
// practice-doc folder / Drive) or creates it, then reports who has access. Everything is checked after it is done.
// ============================================================

function _pdAllTeacherEmails() {
  var out = {};
  try {
    var td = _getCachedSheetData(CONFIG.SHEETS.TEACHER_DATA);
    for (var i = 1; i < td.length; i++) { var e = String(td[i][8] || '').trim().toLowerCase(); if (e) out[e] = true; }
  } catch (e) { Logger.log('[PracticeDoc] teacher emails: ' + e.message); }
  return out;
}

function _pdFileFromUrl(url) {
  var m = String(url || '').match(/\/d\/([a-zA-Z0-9_-]+)/);
  if (!m) return { error: 'The link on the deal is not a Google Doc link' };
  try {
    var f = DriveApp.getFileById(m[1]);
    if (f.isTrashed()) return { error: 'The document the deal links to is in the bin' };
    return { file: f };
  } catch (e) { return { error: 'The link on the deal does not open (' + e.message + ')' }; }
}

function _pdFindInDrive(jlid) {
  var q = "title contains '" + jlid + "' and trashed = false and mimeType = 'application/vnd.google-apps.document'";
  var folderId = PropertiesService.getScriptProperties().getProperty('PRACTICE_DOC_FOLDER_ID') || PD_FOLDER_ID;
  var found = [];
  var collect = function(it) {
    while (it.hasNext() && found.length < 6) {
      var f = it.next();
      if (!found.some(function(x) { return x.getId() === f.getId(); })) found.push(f);
    }
  };
  try { collect(DriveApp.getFolderById(folderId).searchFiles(q)); } catch (e) { Logger.log('[PracticeDoc] folder search: ' + e.message); }
  if (!found.length) { try { collect(DriveApp.searchFiles(q)); } catch (e2) { Logger.log('[PracticeDoc] drive search: ' + e2.message); } }
  found.sort(function(a, b) { return b.getLastUpdated().getTime() - a.getLastUpdated().getTime(); });
  return found;
}

// Read-only: who can open this document?
function _pdInspect(file, teacherEmail, parentEmail) {
  var teachers = _pdAllTeacherEmails();
  var tLow = String(teacherEmail || '').toLowerCase(), pLow = String(parentEmail || '').toLowerCase(), sLow = PD_SUPPORT_EMAIL.toLowerCase();
  var owner = '';
  try { owner = file.getOwner() ? file.getOwner().getEmail().toLowerCase() : ''; } catch (e) {}
  var editors = file.getEditors().map(function(u) { return u.getEmail().toLowerCase(); });
  var viewers = file.getViewers().map(function(u) { return u.getEmail().toLowerCase(); });
  var all = editors.concat(viewers, owner ? [owner] : []);
  var old = [];
  all.forEach(function(e) { if (teachers[e] && e !== tLow && e !== sLow && old.indexOf(e) === -1) old.push(e); });
  return {
    editors: editors, viewers: viewers, owner: owner,
    teacherEmail: teacherEmail || '',
    teacherHasAccess: !!tLow && (editors.indexOf(tLow) !== -1 || owner === tLow),
    parentHasAccess: !!pLow && (viewers.indexOf(pLow) !== -1 || editors.indexOf(pLow) !== -1),
    supportHasAccess: editors.indexOf(sLow) !== -1 || owner === sLow,
    oldTeachers: old
  };
}

// opts: { createIfMissing (default true), shareWithParent (default true) }
function practiceDocFindOrCreate(jlid, opts) {
  opts = opts || {};
  var createIfMissing = opts.createIfMissing !== false, shareParent = opts.shareWithParent !== false;
  var out = { success: false, jlid: String(jlid || '').trim(), notes: [] };
  try {
    jlid = out.jlid;
    if (!/^JL\d+[A-Za-z0-9]*$/i.test(jlid)) { out.message = 'Enter a learner ID like JL39611449152C2.'; return out; }
    var res = fetchHubspotByJlid(jlid, true);
    if (!res || !res.success || !res.data) { out.message = 'No HubSpot deal found for ' + jlid + '.'; return out; }
    var d = res.data;
    var teacherName = String(d.currentTeacher || '').replace(/^TJL\d+\s*-\s*/i, '').trim();
    var teacherEmail = teacherName ? _pdTeacherEmail(teacherName) : '';
    out.learner = d.learnerName || '';
    out.teacher = teacherName;
    out.teacherEmail = teacherEmail;
    out.parentEmail = d.parentEmail || '';
    out.dealId = d.dealId || '';
    if (!teacherName) out.notes.push('The deal has no current teacher, so no teacher is given access.');
    else if (!teacherEmail) out.notes.push('The teacher (' + teacherName + ') has no email in the teacher sheet, so they cannot be given access.');

    var dealUrl = String(d.practiceDocumentLink || '').trim() || _pdFetchExistingDocUrl(d.dealId);
    var file = null;
    out.source = '';
    if (dealUrl) {
      var chk = _pdFileFromUrl(dealUrl);
      if (chk.file) { file = chk.file; out.source = 'deal'; }
      else out.notes.push(chk.error + ': ' + dealUrl);
    }
    if (!file) {
      var hits = _pdFindInDrive(jlid);
      if (hits.length) {
        file = hits[0];
        out.source = 'drive';
        out.notes.push('The deal has ' + (dealUrl ? 'a broken' : 'no') + ' practice document link, but this document with the learner ID exists in Drive.');
      }
    } else {
      var others = _pdFindInDrive(jlid).filter(function(f) { return f.getId() !== file.getId(); });
      if (others.length) out.notes.push('Another document with this learner ID also exists: ' + others[0].getUrl());
    }

    if (file) {
      out.status = 'found';
      out.url = file.getUrl();
      out.name = file.getName();
      // a document found in Drive but not linked on the deal: link it (and say if that did not work)
      if (out.source === 'drive' && d.dealId) {
        var okP = _obcPatchDeal(d.dealId, { learner_practice_document_link: out.url });
        out.hubspotLinked = !!okP;
        out.notes.push(okP ? 'The link was added to the HubSpot deal.' : 'The link could NOT be added to the HubSpot deal - add it by hand.');
      } else if (out.source === 'deal') {
        out.hubspotLinked = true;
      }
    } else if (createIfMissing) {
      var created = createPracticeDoc(jlid, d.learnerName || jlid, teacherName, shareParent ? d.parentEmail : '');
      if (!created.success) { out.status = 'error'; out.message = 'Could not create the document: ' + created.error; return out; }
      out.status = 'created';
      out.url = created.url;
      out.name = created.name;
      out.source = 'new';
      var okN = d.dealId ? _obcPatchDeal(d.dealId, { learner_practice_document_link: created.url }) : false;
      out.hubspotLinked = !!okN;
      out.notes.push(okN ? 'The link was saved on the HubSpot deal.'
        : (d.dealId ? 'The link could NOT be saved on the HubSpot deal - add it by hand.' : 'No deal id, so the link was not saved on HubSpot.'));
      file = DriveApp.getFileById(created.url.match(/\/d\/([a-zA-Z0-9_-]+)/)[1]);
    } else {
      out.status = 'not-found';
      out.success = true;
      out.message = 'No practice document found for ' + jlid + '.';
      return out;
    }

    out.access = _pdInspect(file, teacherEmail, d.parentEmail);
    out.success = true;
    return out;
  } catch (e) {
    Logger.log('[practiceDocFindOrCreate] ' + e.message);
    out.message = e.message;
    out.success = false;
    return out;
  }
}

// Gives the deal's current teacher access and removes old teachers, then reports what the document really looks like.
function practiceDocFixAccess(jlid) {
  var cur = practiceDocFindOrCreate(jlid, { createIfMissing: false });
  if (!cur.success || cur.status !== 'found') return cur;
  var r = _updateExistingPracticeDocTeacher(cur.url, cur.teacher);
  var fresh = practiceDocFindOrCreate(jlid, { createIfMissing: false });
  fresh.fix = { success: !!r.success, error: r.error || '', removed: r.removed || [] };
  return fresh;
}
