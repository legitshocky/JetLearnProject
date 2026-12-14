// Quick fit check for a teacher the operator already has in mind:
// upskilling on the chosen courses, earlier history with this learner, and escalations.
// Read only: nothing is written to HubSpot or any sheet. A null section means "could not check".
function getTeacherFitCheck(jlid, teacherName, courses) {
  try {
    jlid = String(jlid || '').trim().toUpperCase();
    if (!String(teacherName || '').trim()) return { success: false, message: 'Pick a teacher first.' };

    var same = function(name) {
      var n = String(name || '').trim();
      try { n = resolveTeacherName(n) || n; } catch (e) {}
      return n.trim().toLowerCase();
    };
    var teacher = String(teacherName).trim();
    try { teacher = resolveTeacherName(teacher) || teacher; } catch (e) {}
    var key = teacher.trim().toLowerCase();
    var out = { success: true, teacher: teacher, courses: null, history: null, escalations: null };

    var load = getTeacherSpecificLoad(teacher, true);
    if (load && load.success) {
      out.courses = (courses || []).filter(String).map(function(label) {
        var want = normalizeCourseNameForMatch(label);
        var hit = (load.courses || []).filter(function(c) { return normalizeCourseNameForMatch(c.course) === want; })[0];
        var pct = hit ? _upskillPct(hit.proficiency) : 0;
        return { course: label, pct: pct, tier: _upskillTier(pct) };
      });
    }

    if (jlid) {
      var h = getComprehensiveLearnerHistory(jlid);
      if (h && h.success && h.migrationTimeline) {
        var moves = h.migrationTimeline.filter(function(m) { return same(m.fromTeacher) === key || same(m.toTeacher) === key; });
        out.history = {
          isCurrent: same(h.learnerProfile && h.learnerProfile.currentTeacher) === key,
          moves: moves.map(function(m) {
            return { date: m.date ? String(m.date).slice(0, 10) : '', from: m.fromTeacher, to: m.toTeacher, reason: m.reason, stage: m.stage };
          })
        };
      }
    }

    var esc = getTeacherEscalationHistory(teacher);
    if (esc && esc.success) {
      var tickets = esc.tickets || [];
      var brief = function(t) { return { date: t.triggeredDate, reason: t.reason, learner: t.learnerName, status: t.status }; };
      out.escalations = {
        total: esc.totalCount || 0,
        recent: tickets.slice(0, 3).map(brief),
        thisLearner: tickets.filter(function(t) { return String(t.learnerUid || '').trim().toUpperCase() === jlid; }).map(brief)
      };
    }
    return out;
  } catch (e) {
    Logger.log('[getTeacherFitCheck] ' + e.message);
    return { success: false, message: e.message };
  }
}
