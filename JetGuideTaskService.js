// ============================================================
// JETGUIDE TASK — create a HubSpot task for a learner's JetGuide from the migration form, on demand
// (the make-up task that goes out with the leave notice is separate: createMakeupTask in TeacherLeaveService.js)
// ============================================================

// opts: { jlid, jetGuide, subject, body, dueDays (0-30, default 2), priority (HIGH|MEDIUM|LOW, default HIGH), performedBy }
function createJetGuideTask(opts) {
  opts = opts || {};
  var out = { success: false, message: '', taskId: '', owner: '' };
  try {
    var jlid = String(opts.jlid || '').trim();
    var subject = String(opts.subject || '').trim().slice(0, 250);
    var body = String(opts.body || '').trim().slice(0, 4000);
    if (!/^JL\d+[A-Za-z0-9]*$/i.test(jlid)) { out.message = 'Load a learner (JLID) first.'; return out; }
    if (!subject) { out.message = 'Give the task a title.'; return out; }
    var due = parseInt(opts.dueDays, 10);
    if (isNaN(due) || due < 0 || due > 30) due = 2;
    var priority = ['HIGH', 'MEDIUM', 'LOW'].indexOf(String(opts.priority || '').toUpperCase()) !== -1 ? String(opts.priority).toUpperCase() : 'HIGH';

    var token = PropertiesService.getScriptProperties().getProperty('HUBSPOT_API_KEY');
    if (!token) { out.message = 'No HubSpot token.'; return out; }
    var res = fetchHubspotByJlid(jlid, true);
    if (!res || !res.success || !res.data || !res.data.dealId) { out.message = 'No HubSpot deal found for ' + jlid + ', so the task has nothing to attach to.'; return out; }
    var dealId = res.data.dealId;

    var guide = null;
    try { guide = (_getJetGuideRows() || []).filter(function(r) { return r.name.toLowerCase() === String(opts.jetGuide || '').trim().toLowerCase(); })[0] || null; } catch (e1) {}
    var ownerId = guide && guide.hubspotId ? guide.hubspotId : '';
    if (!ownerId && opts.jetGuide) { try { ownerId = getHubSpotOwnerIdByName(opts.jetGuide) || ''; } catch (e2) {} }

    var dueAt = new Date(); dueAt.setDate(dueAt.getDate() + due);
    var payload = { properties: { hs_task_subject: subject, hs_task_body: body, hs_task_status: 'NOT_STARTED', hs_task_priority: priority, hs_task_type: 'TODO', hs_timestamp: dueAt.getTime() },
      associations: [{ to: { id: String(dealId) }, types: [{ associationCategory: 'HUBSPOT_DEFINED', associationTypeId: 216 }] }] };
    if (ownerId) payload.properties.hubspot_owner_id = String(ownerId);
    var resp = monitoredFetch('https://api.hubapi.com/crm/v3/objects/tasks', { method: 'post', headers: { Authorization: 'Bearer ' + token, 'Content-Type': 'application/json' }, payload: JSON.stringify(payload), muteHttpExceptions: true });
    var code = resp.getResponseCode();
    if (code !== 201 && code !== 200) { out.message = 'HubSpot would not create the task (HTTP ' + code + ').'; return out; }

    out.success = true;
    out.taskId = (JSON.parse(resp.getContentText()) || {}).id || '';
    out.owner = ownerId ? (opts.jetGuide || ownerId) : '';
    out.dueDate = Utilities.formatDate(dueAt, 'Europe/Paris', 'd MMM yyyy');
    out.link = 'https://app.hubspot.com/contacts/7729491/deal/' + dealId;
    out.message = ownerId ? 'Task created for ' + (opts.jetGuide || 'the JetGuide') + ', due ' + out.dueDate + '.'
      : 'Task created and linked to the deal, but NOT assigned: no HubSpot user was found for JetGuide "' + (opts.jetGuide || '') + '".';
    try { logAction('JetGuide Task Created', jlid, res.data.learnerName || '', '', '', '', 'Success', subject + ' | ' + (out.owner || 'unassigned'), '', opts.performedBy || ''); } catch (le) {}
    return out;
  } catch (e) {
    Logger.log('[createJetGuideTask] ' + e.message);
    out.message = 'Could not create the task: ' + e.message;
    return out;
  }
}
