// ═══════════════════════════════════════════════════════════════
// IDEAFORM DESIGN STUDIO — Apps Script Final
// Sheet structure verified against IDS_Productivity_System_2.xlsx
// Backend only — browser files (auth.js, *.html) are excluded via .claspignore.
// ═══════════════════════════════════════════════════════════════

var SHEET_ID          = '1PH1nJoPmQWS9wixuhw9B7oo0jIkhJw13htzbzlBWffk';  // Productivity sheet

// Google display name → TEAM tab name mapping
// Add any name mismatches here
var NAME_MAP = {
  'Astha Agrawal'   : 'Astha Inani',
  'Devenjana Patel' : 'Simi',
};

function resolveName(googleName) {
  var n = String(googleName||'').trim();
  return NAME_MAP[n] || n;
}

// ── Visit/Meeting type helpers ────────────────────────────────
var VISIT_TYPES_ARCH = ['Site Visit (Architecture)', 'Site Visit (Interiors)'];
var VISIT_TYPES_MTG  = ['Client Meeting (Regular)', 'Client Meeting'];

function isVisitTask(taskType) {
  var t = String(taskType||'').trim();
  return VISIT_TYPES_ARCH.indexOf(t) > -1 || VISIT_TYPES_MTG.indexOf(t) > -1 ||
         t === 'Site Visit' || t === 'Meeting' ||
         t === 'Material Selection';   // CRM/field-work meeting/visit tasks
}

// Senior staff whose weekly target implies more than 8 pts/day (the standard
// junior daily rate — 48/week ÷ 6) are expected to produce proportionally
// more per hour. Design task points already reflect that through the higher
// target itself, but visit/meeting points never did — pure hours × rate, same
// for everyone. This scales visit/meeting points by dailyTarget/8 for anyone
// above that baseline (2026-08 decision), read live from the TEAM tab so it
// tracks whoever actually has an elevated target rather than a hardcoded
// name list. Returns 1.0 (no change) for anyone at or below 8/day.
function seniorityMultiplier(member) {
  if (!member) return 1.0;
  var sheet = db().getSheetByName(TEAM_TAB);
  if (!sheet) return 1.0;
  var rows = sheet.getDataRange().getValues();
  for (var i = 1; i < rows.length; i++) {
    if (String(rows[i][0]||'').trim() === member) {
      var weekly = parseFloat(rows[i][2]) || 0; // C WeeklyTarget
      var daily  = weekly / 6;                  // Week = Mon-Sat, 6 days
      return daily > 8 ? daily / 8 : 1.0;
    }
  }
  return 1.0;
}

// Look up a project's discipline multiplier by name or ID (col E, VLOOKUP-
// resolved). Defaults to 1.0 if not found — same fallback used everywhere
// else a project multiplier is read.
function getProjectMultiplier(projectNameOrId) {
  var p = String(projectNameOrId||'').trim();
  if (!p) return 1.0;
  var projSheet = db().getSheetByName(PROJECTS_TAB);
  if (!projSheet) return 1.0;
  var pRows = projSheet.getDataRange().getValues();
  for (var i = 1; i < pRows.length; i++) {
    if (String(pRows[i][1]||'').trim() === p || String(pRows[i][0]||'').trim() === p) {
      return parseFloat(pRows[i][4]) || 1.0;
    }
  }
  return 1.0;
}

// member/projectMult are optional — every pre-existing call site that omits
// them gets the exact same result as before (seniorityMultiplier(undefined)
// = 1.0, which also forces the project multiplier off). The project
// multiplier only ever stacks on top of an actual seniority bump (sm > 1) —
// per the 2026-08 decision, it does NOT start applying to everyone else's
// visit/meeting points, only to the senior cohort this was built for.
// 2026-11-23 (Siddharth): site visits and meetings are hours × rate ×
// seniority ONLY — the project multiplier no longer applies to them (it
// stacked on top for the senior cohort from 2026-08). projectMult is kept in
// the signature so existing callers don't change, but it is ignored.
function calcVisitPts(taskType, hours, member, projectMult) {
  var t = String(taskType||'').trim(), tl = t.toLowerCase();
  var h = parseFloat(hours) || 0;
  var rate = 0;
  // Site Visit + Material Selection = ×2/hr; Meeting (incl. Client Meeting
  // Regular/Special) = ×1/hr
  if (VISIT_TYPES_ARCH.indexOf(t) > -1 || t === 'Site Visit' || t === 'Material Selection' || tl.indexOf('site visit') > -1) rate = 2;
  else if (VISIT_TYPES_MTG.indexOf(t)  > -1 || t === 'Meeting' || tl.indexOf('meeting') > -1) rate = 1;
  else return 0;
  var sm = seniorityMultiplier(member);
  return Math.round(h * rate * sm * 10) / 10;
}

// Standard length of an ASSIGNED visit/meeting (2026-11-23, Siddharth): a
// client meeting is planned as 1 hour, a site visit as 2 hours. The task is
// created with those hours × rate × the assignee's seniority as its points;
// when it's marked Done the real hours logged replace them.
function standardVisitHours(taskType) {
  var tl = String(taskType||'').toLowerCase();
  if (tl.indexOf('site visit') > -1 || tl.indexOf('material selection') > -1) return 2;
  if (tl.indexOf('meeting') > -1) return 1;
  return 0;
}

// Which rate-family a visit/meeting task type belongs to — 'site' (×2/hr) or
// 'meeting' (×1/hr), or null if it's not a visit-type task at all. Used to
// match a Field-Work-logged visit ('Site Visit', a generic label) back to
// its pre-scheduled counterpart (syncVisitSchedule creates the discipline-
// specific 'Site Visit (Architecture)'/'Site Visit (Interiors)') — the two
// spellings mean the same real-world visit but never string-match exactly.
// Groups a raw Stage/TaskType string into a coarse category for the
// strengths/delays breakdown in getMemberReview — e.g. "3D Modelling —
// Interior per Room" and "3D Modelling — Exterior Elevation per Facade"
// both roll up to "3D Modelling", so the breakdown reads as a handful of
// real skill areas rather than one row per exact stage label.
function taskTypeCategory(taskType) {
  var t = String(taskType||'').trim();
  if (/^3D Modelling/.test(t))      return '3D Modelling';
  if (/^3D Rendering/.test(t))      return '3D Rendering';
  if (/^ID Working Drawing/.test(t)) return 'ID Working Drawings';
  if (/^ID Concept/.test(t))        return 'ID Concept / Furniture Layout';
  if (/^ID Design/.test(t))         return 'ID Design';
  if (/^Structural/.test(t))        return 'Structural';
  if (/^Working Drawing/.test(t))   return 'Working Drawing (Arch)';
  if (/^Concept \/ Schematic/.test(t)) return 'Concept / Schematic';
  if (/^Coordination/.test(t))      return 'Coordination';
  if (/^Site Issue/.test(t))        return 'Site Issue';
  if (/^Procurement/.test(t))       return 'Procurement';
  if (/^Electrical/.test(t))        return 'Electrical';
  if (/^Plumbing/.test(t))          return 'Plumbing';
  if (visitFamily(t))               return 'Site Visit / Meeting';
  return t || 'Other';
}

function visitFamily(taskType) {
  var t = String(taskType||'').trim();
  if (VISIT_TYPES_ARCH.indexOf(t) > -1 || t === 'Site Visit' || t === 'Material Selection') return 'site';
  if (VISIT_TYPES_MTG.indexOf(t)  > -1 || t === 'Meeting') return 'meeting';
  return null;
}
// Placeholder points for a visit/meeting task at ASSIGNMENT time, before
// anyone has logged real hours (2026-09, explicit request). Visit/meeting
// tasks are normally created at 0 pts with a comment like "updated when
// hours entered" -- correct once someone actually reports it, but a 0-pt
// task doesn't show up meaningfully on the dashboard/workload heatmap in
// the meantime, so a newly-assigned site visit or meeting looked invisible
// even though it's real, real work someone owes. This default gets fully
// overwritten by the real hours × rate calculation the moment the assignee
// reports it (same code path as always -- see updateTaskStatusesFromDPR /
// createDoneTask's visit-pts recalculation) -- it's only ever the number
// shown before that happens.
// 2026-11-23: standard hours (site visit 2 h, meeting 1 h) × rate × the
// assignee's seniority — was a flat 3 / 1 for everyone.
function defaultVisitPts(taskType, member) {
  return calcVisitPts(taskType, standardVisitHours(taskType), member);
}

// Aman's Client Satisfaction /MAX (2026-08 explicit rule) — count of
// FEEDBACK entries he recorded this week (any project), not an averaged
// rating: 0 for none, half marks for exactly one, full marks for two or
// more. Replaces the old averaged-rating version — Aman's driver is
// whether he's actually collecting feedback, not the scores themselves.
function feedbackCountScore(mon, sat, MAX) {
  var sheet = db().getSheetByName(FEEDBACK_TAB);
  if (!sheet || sheet.getLastRow() < 2) return 0;
  var rows = sheet.getDataRange().getValues();
  var count = 0;
  for (var i = 1; i < rows.length; i++) {
    var date = cellDate(rows[i][2]); // C Date Recorded
    if (date && date >= mon && date <= sat) count++;
  }
  if (count <= 0) return 0;
  if (count === 1) return Math.round(MAX/2 * 10) / 10;
  return MAX;
}

// Deepak's Client Satisfaction /MAX (2026-08 explicit rule) — full marks
// if every one of his active sites has a Site Visit log (MEETING_LOG,
// type='Site Visit') generated this week, −2 per site missing one, floored
// at 0. Replaces the old averaged-FEEDBACK-rating version — for Deepak the
// signal is whether the site visit got documented at all, not a rating.
function siteVisitLogScore(activeProjects, mon, sat, MAX) {
  var sheet = db().getSheetByName(MEETING_LOG_TAB);
  var loggedSet = {};
  if (sheet && sheet.getLastRow() > 1) {
    var rows = sheet.getDataRange().getValues();
    for (var i = 1; i < rows.length; i++) {
      var date = cellDate(rows[i][1]);           // B Date
      if (!date || date < mon || date > sat) continue;
      if (String(rows[i][3]||'').trim() !== 'Site Visit') continue; // D Type
      var project = String(rows[i][4]||'').trim(); // E Project
      if (project) loggedSet[project] = true;
    }
  }
  var missing = 0;
  (activeProjects || []).forEach(function(p) { if (!loggedSet[String(p||'').trim()]) missing++; });
  return Math.max(0, MAX - missing * 2);
}

// Append one or more rows to FIELD_WORK (start/end per engagement). Points
// already flow through the Done-visit-task path; this row store feeds the
// attendance import (Part B): first start → last end = the member's field-day
// window. No approval gate — field work counts immediately (the site-visit
// hours themselves are the evidence; nothing to approve).
function fieldWorkSheet(){
  return getOrCreate(FIELD_WORK_TAB, function(sh){
    sh.getRange(1,1,1,12).setValues([['FW ID','Date','Member','Email','Type','Project','Start','End','Engaged Hrs','Notes','Source','Approved']]);
    sh.setFrozenRows(1);
  });
}
function appendFieldWorkRows(entries){
  if (!entries || !entries.length) return;
  var sheet = fieldWorkSheet();
  var stamp = new Date().getTime();
  var rows = entries.map(function(e, n){
    return ['FW-'+stamp+'-'+n, e.date, e.member||'', e.email||'',
      String(e.type||''), String(e.project||''), String(e.start||''), String(e.end||''),
      parseFloat(e.hours)||0, String(e.notes||''), e.source||'self', 'Approved'];
  });
  // newest on top: insert under the header, then reset the inherited header formatting
  sheet.insertRowsBefore(2, rows.length);
  sheet.getRange(2, 1, rows.length, sheet.getMaxColumns()).setBackground('#FFFFFF').setFontColor('#000000').setFontWeight('normal').setFontStyle('normal');
  sheet.getRange(2, 1, rows.length, 12).setValues(rows);
}
// CRM (Aman) "Field work today" — same shape as DPR's, but CRM's main payload
// (submitAmanCRM) doesn't carry the DPR-specific Timestamp/Member fields, so
// this takes member/email/date directly and also creates the points-bearing
// Done tasks (DPR does this client-side via 'Done Tasks'; CRM has no
// equivalent bulk path).
function submitFieldWorkBatch(data) {
  var member = data.member || '', email = data.email || '', date = data.date || dateStr();
  var items = data.items || [];
  if (!items.length) return {status:'ok', count:0};
  appendFieldWorkRows(items.map(function(it){
    return {date:date, member:member, email:email, type:it.type, project:it.project,
      start:it.start, end:it.end, hours:it.hours, notes:it.notes, source:'self'};
  }));
  var created = 0;
  items.forEach(function(it){
    try {
      createDoneTask({taskType:it.type, area:'', drawing:'', units:1, basePts:0,
        project:it.project, member:member, discipline:'', date:date, visitHours:it.hours});
      created++;
    } catch(e) { Logger.log('field-work batch done-task error: ' + e); }
  });
  return {status:'ok', count:items.length, tasksCreated:created};
}

// DPR "Field work today" — a batch of engagements in one submission.
function writeFieldWork(data) {
  var raw = data['Field Work']; if (!raw) return;
  var items; try { items = JSON.parse(raw); } catch(e) { return; }
  if (!items || !items.length) return;
  // 'Report Date' lets someone filling this late for an earlier day (a site
  // visit/meeting that actually happened yesterday, say) date the work
  // correctly -- falls back to submission time for older clients that don't
  // send it.
  var date = data['Report Date'] || dateStr(data['Timestamp']);
  var member = data['Member'] || '', email = data['Member Email'] || '';
  appendFieldWorkRows(items.map(function(it){
    return {date:date, member:member, email:email, type:it.type, project:it.project,
      start:it.start, end:it.end, hours:it.hours, notes:it.notes, source:'self'};
  }));
}

// ════════════════════════════════════════════════════════════════
// Attendance Import (Part B) — Paytime biometric import + late-arrival
// context (replaces WhatsApp) + Field Work, all reviewed and DECIDED in
// attendance-import.html. ATTENDANCE is the single source of truth: every
// row already carries its final Status/Late/LateApproved/Undertime/Overtime
// — decided once at import time, not recomputed on every read.
// ════════════════════════════════════════════════════════════════
var ATTENDANCE_COLS = ['Date','Member','Email','First In','Last Out','Total Hrs',
  'Status','Late','Late Approved','Undertime','Overtime','Field Hours','Source','Imported At'];

// Client (attendance-import.html) has already classified each row — computed
// Status (Present/Half-day/Absent), Late/LateApproved, Undertime/Overtime
// (day-unit formula), and merged in any Field Work hours. This just upserts
// the finished row by Member+Date so re-importing a correction overwrites
// rather than duplicates.
// Past weeks' bulk attendance is cached 6 h (getBulkAttendance route). The
// cache key carries this version, bumped on every import — otherwise a
// correction to an earlier week (leave marked, late approved) stayed
// invisible on the weekly report for up to 6 hours (found 2026-10-12).
// Bump whenever weekly-scoring logic changes so cached past-week stats are
// recomputed immediately after the deploy.
var REPORT_LOGIC_VER = '2026-10-15';
function attendanceCacheVersion(){ return PropertiesService.getScriptProperties().getProperty('ATT_CACHE_VER') || '0'; }
function bumpAttendanceCacheVersion(){ try { PropertiesService.getScriptProperties().setProperty('ATT_CACHE_VER', String(Date.now())); } catch (e) {} }
function importAttendance(data) {
  var rows = data.rows;
  if (!rows || !rows.length) return {status:'error', message:'no rows'};
  var sheet = getOrCreate(ATTENDANCE_TAB, function(sh){
    sh.getRange(1,1,1,ATTENDANCE_COLS.length).setValues([ATTENDANCE_COLS]);
    sh.setFrozenRows(1);
  });
  var existing = sheet.getLastRow() > 1 ? sheet.getRange(2,1,sheet.getLastRow()-1,2).getValues() : [];
  var keyRow = {};   // 'date|member' → sheet row number
  for (var i=0; i<existing.length; i++){
    // cellDate(), not String(): the Date col is plain-string-written but
    // Sheets can auto-convert a "YYYY-MM-DD"-looking string into a real
    // Date-typed cell, same as the time-cell issue elsewhere in this file —
    // String()'ing that back produces a full date string that never
    // matches the freshly-computed key, so every re-import silently
    // appends a duplicate row instead of updating the existing one.
    keyRow[cellDate(existing[i][0])+'|'+String(existing[i][1]).trim().toLowerCase()] = i+2;
  }
  var now = new Date();
  var appended = 0, updated = 0;
  rows.forEach(function(r){
    var date = String(r.date||'').trim(), member = String(r.member||'').trim();
    if (!date || !member) return;
    var key = date+'|'+member.toLowerCase();
    var vals = [date, member, String(r.email||''), String(r.firstIn||''), String(r.lastOut||''),
      parseFloat(r.totalHrs)||0, String(r.status||'Present'), !!r.late, !!r.lateApproved,
      parseFloat(r.undertime)||0, parseFloat(r.overtime)||0, parseFloat(r.fieldHours)||0,
      'Paytime', now];
    if (keyRow[key]){ sheet.getRange(keyRow[key],1,1,vals.length).setValues([vals]); updated++; }
    else { sheet.appendRow(vals); appended++; }
  });
  bumpAttendanceCacheVersion();   // corrections to an already-closed week must show on the report immediately
  return {status:'ok', appended:appended, updated:updated};
}

// Self-submitted context from the "Arrived on time? → No" follow-up in
// DPR/DPER/CRM — did they inform us before 9 AM, and what time did they say
// they punched in. Pure log, no approval workflow of its own: the actual
// decision (excuse the lateness, or treat the day as absent) is made once,
// per real calendar day, when Siddharth reviews the Paytime import — see
// importAttendance / attendance-import.html. Not manager-only: self-submit.
function submitLateRequest(data) {
  var member = String(data.member||'').trim(), date = String(data.date||'').trim();
  if (!member || !date) return {status:'error', message:'member and date required'};
  var sheet = getOrCreate(LATE_REQ_TAB, function(sh){
    sh.getRange(1,1,1,8).setValues([['ID','Date','Member','Email','Informed Before 9','Reported Punch In','Reason','Submitted At']]);
    sh.setFrozenRows(1);
  });
  var id = 'LR-'+new Date().getTime();
  sheet.appendRow([id, date, member, String(data.email||''),
    data.informedBefore9 === 'Yes' ? 'Yes' : 'No', String(data.reportedPunchIn||''),
    String(data.reason||''), new Date()]);
  return {status:'ok', id:id};
}
// Context rows for the import tool to match against real biometric days —
// optionally scoped to a date range (import usually covers one month).
function getLateRequests(fromStr, toStr) {
  var sheet = db().getSheetByName(LATE_REQ_TAB);
  if (!sheet || sheet.getLastRow() < 2) return {requests:[]};
  var rows = sheet.getDataRange().getValues(), out=[];
  for (var i=1; i<rows.length; i++){
    var d = cellDate(rows[i][1]);
    if (fromStr && d < fromStr) continue;
    if (toStr   && d > toStr)   continue;
    out.push({row:i+1, id:String(rows[i][0]||''), date:d, member:String(rows[i][2]||''),
      informedBefore9:String(rows[i][4]||''), reportedPunchIn:String(rows[i][5]||''),
      reason:String(rows[i][6]||''), submittedAt:cellDate(rows[i][7])});
  }
  return {requests:out};
}

// FIELD_WORK entries across all members for a date range — used by the
// attendance import to merge site-visit/meeting/material-selection hours
// into that day's Total Hrs (site visits especially: the biometric alone
// rarely captures travel time or a day spent entirely off-site).
function getFieldWorkForRange(fromStr, toStr) {
  var sheet = db().getSheetByName(FIELD_WORK_TAB);
  if (!sheet || sheet.getLastRow() < 2) return {entries:[]};
  var rows = sheet.getDataRange().getValues(), out=[];
  for (var i=1; i<rows.length; i++){
    var d = cellDate(rows[i][1]);
    if (fromStr && d < fromStr) continue;
    if (toStr   && d > toStr)   continue;
    out.push({date:d, member:String(rows[i][2]||''), type:String(rows[i][4]||''),
      project:String(rows[i][5]||''), start:cellTime(rows[i][6]), end:cellTime(rows[i][7]),
      hours:parseFloat(rows[i][8])||0, notes:String(rows[i][9]||'')});
  }
  return {entries:out};
}

// ── Manual DPR-gap backfill (one-off, Siddharth-reviewed corrections) ──
// updates: mark an existing not-yet-Done row Done+approved (matches the
//   first unresolved member+project+taskType row, same semantics as
//   updateTaskStatusesFromDPR — pass one entry per row you need touched,
//   e.g. twice for two identical Ajay Chordia rows).
// creates: append a brand-new Done+approved row (project may be free text
//   not present in PROJECTS — multiplier then defaults to 1.0, matching
//   how createSelfAssignedTask/createDoneTask already behave).
function backfillDPRTasks(updates, creates) {
  var sheet = getOrCreate(ASSIGN_TAB, writeAssignHeaders);
  var today = dateStr();
  var results = {updated: 0, created: 0, details: []};

  (updates || []).forEach(function(u) {
    var rows = sheet.getDataRange().getValues();
    for (var i = 1; i < rows.length; i++) {
      var rM = String(rows[i][3] || '').trim();
      var rP = String(rows[i][2] || '').trim();
      var rT = String(rows[i][4] || '').trim();
      var rS = String(rows[i][13] || '').trim();
      if (rM !== u.member || rP !== u.project || rT !== u.taskType) continue;
      if (rS === 'Done' || rS === 'Parked' || rS === 'Reassigned') continue;
      var doneDate = u.doneDate || today;
      sheet.getRange(i+1, 14).setValue('Done');       // N SelfStatus
      sheet.getRange(i+1, 15).setValue(doneDate);      // O SelfStatusDate
      sheet.getRange(i+1, 16).setValue(doneDate);      // P ActualCompletionDate
      sheet.getRange(i+1, 17).setValue('Yes');         // Q LeadApproved
      sheet.getRange(i+1, 18).setValue('Auto-approved (DPR backfill)'); // R ApprovedBy
      sheet.getRange(i+1, 19).setValue(today);         // S ApprovalDate
      results.updated++;
      results.details.push({mode:'update', member:u.member, project:u.project, taskType:u.taskType, doneDate:doneDate});
      break;
    }
  });

  var projSheet = db().getSheetByName(PROJECTS_TAB);
  var projMap = {};
  if (projSheet) {
    var pRows = projSheet.getDataRange().getValues();
    for (var pi = 1; pi < pRows.length; pi++) {
      var pn = String(pRows[pi][1]||'').trim();
      if (pn) projMap[pn] = {disc:String(pRows[pi][3]||''), mult:parseFloat(pRows[pi][4])||1.0};
    }
  }
  var newRows = [];
  (creates || []).forEach(function(c) {
    var pd = projMap[c.project] || {disc:'', mult:1.0};
    var doneDate = c.doneDate || today;
    var newId = 'T-' + Utilities.getUuid().substring(0,8).toUpperCase();
    var units, basePts, mult, weightedPts;
    // Visit/meeting types are hours × rate, same as createDoneTask/
    // backfillFieldWorkPoints — the project multiplier does not apply.
    if (isVisitTask(c.taskType) && c.visitHours) {
      units = 1; basePts = parseFloat(c.visitHours) || 0; mult = 1;
      weightedPts = calcVisitPts(c.taskType, c.visitHours);
    } else {
      units = parseFloat(c.units) || 1;
      basePts = parseFloat(c.basePts) || 0;
      mult = pd.mult;
      weightedPts = Math.round(basePts * mult * units * 10) / 10;
    }
    newRows.push([
      newId, '', c.project, c.member, c.taskType, mult, basePts, units, weightedPts,
      doneDate, doneDate, '', '', 'Done', doneDate, doneDate,
      'Yes', 'Auto-approved (DPR backfill)', today,
      '', 'Unplanned task — backfilled from DPR deliverables text, reviewed & approved by Siddharth', c.member, 'Medium',
    ]);
    results.created++;
    results.details.push({mode:'create', member:c.member, project:c.project, taskType:c.taskType, units:units, pts:weightedPts, doneDate:doneDate});
  });
  if (newRows.length) sheet.getRange(sheet.getLastRow()+1, 1, newRows.length, 23).setValues(newRows);

  return results;
}

// One-off correction: the first backfillDPRTasks run (before this fix) wrote
// Notes without the 'Unplanned task' marker, so Planning silently counted
// those self-reported-after-the-fact rows as "planned" — inflating Planning
// scores for everyone that batch touched. Finds rows tagged
// 'Auto-approved (DPR backfill)' whose Notes start with 'Backfilled from DPR'
// but don't already say 'Unplanned task', and prepends the marker in place.
function fixBackfillUnplannedTag() {
  var sheet = db().getSheetByName(ASSIGN_TAB);
  if (!sheet || sheet.getLastRow() < 2) return {status:'ok', fixed:0};
  var rows = sheet.getDataRange().getValues();
  var fixed = [];
  for (var i = 1; i < rows.length; i++) {
    var approvedBy = String(rows[i][17]||'').trim();   // R
    var notes      = String(rows[i][20]||'').trim();   // U
    if (approvedBy !== 'Auto-approved (DPR backfill)') continue;
    if (notes.indexOf('Unplanned task') === 0) continue;
    if (notes.indexOf('Backfilled from DPR') !== 0) continue;
    var newNotes = 'Unplanned task — ' + notes.charAt(0).toLowerCase() + notes.slice(1);
    sheet.getRange(i+1, 21).setValue(newNotes);  // U
    fixed.push({member:String(rows[i][3]||''), project:String(rows[i][2]||''), taskType:String(rows[i][4]||'')});
  }
  return {status:'ok', fixed: fixed.length, details: fixed};
}

// ── Confidential compensation/role reviews (grade, increment recommendation,
// strengths/weaknesses narrative) — never baked into a static HTML file, since
// that would be readable by anyone with the URL regardless of the client-side
// auth gate. Stored server-side instead; both routes are MANAGER_ONLY, so the
// real protection is verifyIdToken + isManager(), the same boundary every
// other manager-only route already relies on. The confidential-review HTML
// pages should be a thin shell that fetches this at load time — no numbers,
// grades, or reasoning text hardcoded in the page source itself.
var CONFIDENTIAL_REVIEWS_TAB = 'CONFIDENTIAL_REVIEWS';
function saveConfidentialReview(member, payload, savedBy) {
  member = String(member||'').trim();
  if (!member) return {status:'error', message:'member required'};
  var sheet = getOrCreate(CONFIDENTIAL_REVIEWS_TAB, function(sh){
    sh.getRange(1,1,1,4).setValues([['Member','PayloadJSON','SavedAt','SavedBy']]);
    sh.setFrozenRows(1);
  });
  var rows = sheet.getLastRow() > 1 ? sheet.getRange(2,1,sheet.getLastRow()-1,1).getValues() : [];
  var rowIdx = -1;
  for (var i=0;i<rows.length;i++){ if (String(rows[i][0]||'').trim() === member) { rowIdx = i+2; break; } }
  var vals = [member, JSON.stringify(payload||{}), new Date(), savedBy||''];
  if (rowIdx > -1) sheet.getRange(rowIdx,1,1,4).setValues([vals]);
  else sheet.appendRow(vals);
  return {status:'ok'};
}
function getConfidentialReview(member) {
  member = String(member||'').trim();
  var sheet = db().getSheetByName(CONFIDENTIAL_REVIEWS_TAB);
  if (!sheet || sheet.getLastRow() < 2) return {status:'error', message:'not found'};
  var rows = sheet.getDataRange().getValues();
  for (var i=1;i<rows.length;i++){
    if (String(rows[i][0]||'').trim() === member) {
      try { return {status:'ok', member:member, payload: JSON.parse(rows[i][1]||'{}'), savedAt: rows[i][2], savedBy: rows[i][3]}; }
      catch(e){ return {status:'error', message:'corrupt payload'}; }
    }
  }
  return {status:'error', message:'not found'};
}

// ── Read-only audit: what DPR submissions say vs what actually landed in
// TASK_ASSIGNMENTS, for a date range. Diagnostic only — no writes. Lets us
// spot free-text "Deliverables" that never became a scored task row.
function getDPRAudit(fromStr, toStr) {
  var s = db();
  var out = {};

  var sum = s.getSheetByName(SUMMARY_TAB);
  if (sum && sum.getLastRow() > 1) {
    var sr = sum.getDataRange().getValues();
    for (var i=1; i<sr.length; i++){
      var d = cellDate(sr[i][0]);
      if (fromStr && d < fromStr) continue;
      if (toStr   && d > toStr)   continue;
      var member = String(sr[i][2]||'').trim();
      if (!member) continue;
      if (!out[member]) out[member] = {dprSubmissions:[], taskRows:[]};
      out[member].dprSubmissions.push({
        date: d, time: String(sr[i][1]||''), arrivedOnTime: String(sr[i][4]||''),
        deliverables: String(sr[i][5]||''), blockers: String(sr[i][6]||''),
      });
    }
  }

  var asSheet = s.getSheetByName(ASSIGN_TAB);
  if (asSheet && asSheet.getLastRow() > 1) {
    var ar = asSheet.getDataRange().getValues();
    var headers = ar[0].map(function(h){ return String(h||'').trim(); });
    var is23 = headers.length >= 23 || headers.indexOf('Actual Completion Date') > -1;
    var C_ADT = is23 ? 15 : -1, C_LAPPR = is23 ? 16 : 15, C_NOTES = is23 ? 20 : 19, C_BY = is23 ? 21 : 20;
    for (var j=1; j<ar.length; j++){
      var row = ar[j];
      var assignedDate = cellDate(row[9]);
      var statusDate    = cellDate(row[14]);
      var actualDate    = C_ADT > -1 ? cellDate(row[C_ADT]) : '';
      var touchDate = actualDate || statusDate || assignedDate;
      if (fromStr && touchDate < fromStr) continue;
      if (toStr   && touchDate > toStr)   continue;
      var member = String(row[3]||'').trim();
      if (!member) continue;
      if (!out[member]) out[member] = {dprSubmissions:[], taskRows:[]};
      out[member].taskRows.push({
        project: String(row[2]||''), taskType: String(row[4]||''),
        assignedDate: assignedDate, statusDate: statusDate, actualDate: actualDate,
        selfStatus: String(row[13]||''), weightedPts: parseFloat(row[8])||0,
        leadApproved: String(row[C_LAPPR]||''), notes: String(row[C_NOTES]||''),
        assignedBy: String(row[C_BY]||''),
      });
    }
  }

  return out;
}

// ── Approved Paid Leaves (manual, per member per month — tied to Siddharth's
// own leave-balance ledger, not derivable from any attendance data) and the
// shared company Holiday date list. Both feed the real Total Salary Days
// formula (verified against the live payroll spreadsheet):
//   Total Working Days = ROUND((PresentDays + NetOT) × 2) / 2
//   Absentism = MAX(0, CalendarDays − Sundays − Holidays − Leaves − WorkingDays)
//   Total Salary Days = ROUND((CalendarDays − Absentism) × 2) / 2
function saveMonthlyAdjustments(month, adjustments) {
  if (!month || !adjustments || !adjustments.length) return {status:'error', message:'month and adjustments required'};
  var sheet = getOrCreate(MONTHLY_ADJ_TAB, function(sh){
    sh.getRange(1,1,1,4).setValues([['Month','Member','Approved Leaves','Imported At']]);
    sh.setFrozenRows(1);
  });
  var existing = sheet.getLastRow() > 1 ? sheet.getRange(2,1,sheet.getLastRow()-1,2).getValues() : [];
  var keyRow = {};
  for (var i=0; i<existing.length; i++){
    keyRow[String(existing[i][0]).trim()+'|'+String(existing[i][1]).trim().toLowerCase()] = i+2;
  }
  var now = new Date();
  adjustments.forEach(function(a){
    var member = String(a.member||'').trim(); if (!member) return;
    var key = month+'|'+member.toLowerCase();
    var vals = [month, member, parseFloat(a.approvedLeaves)||0, now];
    if (keyRow[key]) sheet.getRange(keyRow[key],1,1,4).setValues([vals]);
    else sheet.appendRow(vals);
  });
  return {status:'ok'};
}
function getMonthlyAdjustments(month) {
  var sheet = db().getSheetByName(MONTHLY_ADJ_TAB);
  if (!sheet || sheet.getLastRow() < 2) return {adjustments:[]};
  var rows = sheet.getDataRange().getValues(), out=[];
  for (var i=1; i<rows.length; i++){
    if (month && String(rows[i][0]||'').trim() !== month) continue;
    out.push({month:String(rows[i][0]||''), member:String(rows[i][1]||''), approvedLeaves:parseFloat(rows[i][2])||0});
  }
  return {adjustments:out};
}
function saveHolidays(dates) {
  if (!dates || !dates.length) return {status:'ok', added:0};
  var sheet = getOrCreate(HOLIDAYS_TAB, function(sh){
    sh.getRange(1,1,1,2).setValues([['Date','Note']]);
    sh.setFrozenRows(1);
  });
  var existing = sheet.getLastRow() > 1 ? sheet.getRange(2,1,sheet.getLastRow()-1,1).getValues().map(function(r){ return String(r[0]).trim(); }) : [];
  var added = 0;
  dates.forEach(function(d){
    var date = typeof d === 'string' ? d : String(d.date||'');
    if (!date || existing.indexOf(date) > -1) return;
    sheet.appendRow([date, typeof d === 'object' ? String(d.note||'') : '']);
    existing.push(date); added++;
  });
  return {status:'ok', added:added};
}
function getHolidays(fromStr, toStr) {
  var sheet = db().getSheetByName(HOLIDAYS_TAB);
  if (!sheet || sheet.getLastRow() < 2) return {dates:[]};
  var rows = sheet.getDataRange().getValues(), out=[];
  for (var i=1; i<rows.length; i++){
    var d = cellDate(rows[i][0]); if (!d) continue;
    if (fromStr && d < fromStr) continue;
    if (toStr   && d > toStr)   continue;
    out.push(d);
  }
  return {dates:out};
}

// `upperBoundDate` strictly before today means the requested range is a
// closed week — data.js's cachedSafeRespond is safe to use for it (see call
// sites in weeklyreport.html's report endpoints below). The currently-open
// week must never be cached this way, since that's exactly the one being
// actively edited (imports, approvals, DPR filing) and needs to stay fresh.
function isPastDate(d) { return !!d && d < dateStr(); }

// One member's attendance, already decided at import time — straight read
// from ATTENDANCE plus the monthly OT/UT rollup. Undertime/overtime are
// fractions of an 8-hour day (e.g. 15 min short = 0.03125), matching the
// live payroll spreadsheet's own formula (verified byte-exact against real
// month-end totals for two employees before this was built).
//
// "Total Working Days" (present + net OT, rounded to the nearest half-day) is
// a different number from "Total Salary Days" (calendar days in the month
// minus Absentism, where Absentism itself is a residual: calendar days minus
// Sundays minus Holidays minus Approved Leaves minus Total Working Days).
// Salary Days only makes sense for a FULL calendar month — this function
// computes it in addition to the simple range summary when from/to exactly
// spans one month (the normal case: attendance-import.html always imports a
// month at a time). For any other range (e.g. a multi-week performance
// review window) only the simple present/absent/UT/OT rollup applies.
function getMemberAttendance(member, fromStr, toStr) {
  member = String(member||'').trim();
  if (!member) return {error:'no member'};
  var s = db();
  var from = fromStr || dateStr(mondayOf(new Date()));
  var to   = toStr   || dateStr();

  var days = [];
  var aSheet = s.getSheetByName(ATTENDANCE_TAB);
  if (aSheet && aSheet.getLastRow() > 1){
    var ar = aSheet.getDataRange().getValues();
    for (var i=1; i<ar.length; i++){
      if (String(ar[i][1]||'').trim().toLowerCase() !== member.toLowerCase()) continue;
      var d = cellDate(ar[i][0]); if (!d || d<from || d>to) continue;
      days.push({
        date:d, firstIn:cellTime(ar[i][3]), lastOut:cellTime(ar[i][4]), hrs:parseFloat(ar[i][5])||0,
        status:String(ar[i][6]||''), late:!!ar[i][7], lateApproved:!!ar[i][8],
        undertime:parseFloat(ar[i][9])||0, overtime:parseFloat(ar[i][10])||0, fieldHours:parseFloat(ar[i][11])||0,
      });
    }
  }
  days.sort(function(a,b){ return a.date.localeCompare(b.date); });

  var present  = days.filter(function(x){ return x.status !== 'Absent' && x.status !== 'Holiday'; });
  // Separate from `present` above (which still feeds totalWorkingDays / the
  // verified monthly salary-days formula, untouched here) — avgHrs should
  // reflect only days actually worked, so an approved-Leave day (0 hrs)
  // doesn't drag the average down like an extra short day would.
  var presentForAvg = present.filter(function(x){ return x.status !== 'Leave'; });
  var absent   = days.filter(function(x){ return x.status === 'Absent'; });
  var halfDays = days.filter(function(x){ return x.status === 'Half-day'; });
  var lateApproved = days.filter(function(x){ return x.late && x.lateApproved; });
  var totalUT  = days.reduce(function(s2,x){ return s2+x.undertime; }, 0);
  var totalOT  = days.reduce(function(s2,x){ return s2+x.overtime; }, 0);
  var netOT    = Math.round((totalOT-totalUT)*10000)/10000;
  var avgHrs   = presentForAvg.length ? presentForAvg.reduce(function(s2,x){return s2+x.hrs;},0)/presentForAvg.length : 0;
  var totalWorkingDays = Math.round((present.length+netOT)*2)/2;

  var summary = {
    present:present.length, absent:absent.length, halfDays:halfDays.length,
    lateApproved:lateApproved.length, avgHrs:Math.round(avgHrs*100)/100,
    totalUT:Math.round(totalUT*10000)/10000, totalOT:Math.round(totalOT*10000)/10000, netOT:netOT,
    totalWorkingDays:totalWorkingDays,
  };

  // Exact Total Salary Days — only when [from,to] is exactly one calendar month.
  var mMatch = from.match(/^(\d{4})-(\d{2})-01$/);
  if (mMatch){
    var year=+mMatch[1], mon=+mMatch[2];
    var daysInMonth = new Date(year, mon, 0).getDate();
    var lastDay = year+'-'+String(mon).padStart(2,'0')+'-'+String(daysInMonth).padStart(2,'0');
    if (to === lastDay){
      var sundayCount=0;
      for (var dd=1; dd<=daysInMonth; dd++){ if (new Date(year, mon-1, dd).getDay()===0) sundayCount++; }
      var monthKey = mMatch[1]+'-'+mMatch[2];
      var adjRows = getMonthlyAdjustments(monthKey).adjustments || [];
      var adj = adjRows.find(function(a){ return a.member.toLowerCase()===member.toLowerCase(); });
      var approvedLeaves = adj ? adj.approvedLeaves : 0;
      var holidayDates = (getHolidays(from, to).dates || []).length;
      var absentism = Math.max(0, daysInMonth - sundayCount - holidayDates - approvedLeaves - totalWorkingDays);
      var salaryDays = Math.round((daysInMonth - absentism)*2)/2;
      summary.calendarDays=daysInMonth; summary.sundays=sundayCount; summary.holidays=holidayDates;
      summary.approvedLeaves=approvedLeaves; summary.absentism=Math.round(absentism*100)/100; summary.salaryDays=salaryDays;
    }
  }

  return {member:member, from:from, to:to, days:days, summary:summary};
}

// getBulkAttendance — one ATTENDANCE sheet read for every member at once,
// grouped by name → {days:[...]} in the same per-day shape getMemberAttendance
// returns. Built for weeklyreport.html's bio loader and 5-week trend, which
// used to call getMemberAttendance once PER MEMBER (11 requests for the
// current week, ~50+ for the 5-week trend) — each a full round trip into
// Apps Script's per-user concurrent-execution queue, so most of that fan-out
// either queued for a long time or silently dropped (caught client-side,
// leaving that member's attendance blank). One bulk read replaces all of it.
function getBulkAttendance(from, to) {
  var s = db();
  var out = {};
  var aSheet = s.getSheetByName(ATTENDANCE_TAB);
  if (!aSheet || aSheet.getLastRow() <= 1) return out;
  var ar = aSheet.getDataRange().getValues();
  for (var i = 1; i < ar.length; i++) {
    var d = cellDate(ar[i][0]);
    if (!d || d < from || d > to) continue;
    var member = String(ar[i][1]||'').trim();
    if (!member) continue;
    if (!out[member]) out[member] = { days: [] };
    out[member].days.push({
      date:d, firstIn:cellTime(ar[i][3]), lastOut:cellTime(ar[i][4]), hrs:parseFloat(ar[i][5])||0,
      status:String(ar[i][6]||''), late:!!ar[i][7], lateApproved:!!ar[i][8],
      undertime:parseFloat(ar[i][9])||0, overtime:parseFloat(ar[i][10])||0, fieldHours:parseFloat(ar[i][11])||0,
    });
  }
  Object.keys(out).forEach(function(m){ out[m].days.sort(function(a,b){ return a.date.localeCompare(b.date); }); });
  return out;
}

// Real biometric presence/lateness for one member over a week, from
// ATTENDANCE_TAB (Attendance Import v2) -- the actual Paytime import, not a
// proxy. 2026-09 fix: getDeepakWeeklyStats/getAmanWeeklyStats's own
// "Biometric" sections never read this tab -- they counted DAILY_SUMMARY
// rows (a DPR/DPER/CRM *form submission* timestamp) as a stand-in for
// "was present," explicitly commented "(same as team)" even though the
// team's real weekly report gets its biometric from getBulkAttendance/
// ATTENDANCE_TAB via weeklyreport.html, not from DAILY_SUMMARY. That proxy
// happened to look right as long as the person also filed their form every
// day, but breaks completely the moment they don't: confirmed live for a
// week where Deepak had 6/6 real biometric present days (with site-visit
// field hours) but 0 DAILY_SUMMARY rows (no DPER form filed that week) --
// his old daysPresent/absentDays came out 0/6, which would have zeroed his
// Punctuality and Hours scores despite him demonstrably being on-site and
// working every day. Use this everywhere "biometric presence for one
// member" is needed instead of re-reading DAILY_SUMMARY.
function getMemberBiometric(member, mon, sat, thresholdOverride) {
  var m = String(member||'').trim().toLowerCase();
  var thr = thresholdOverride || '09:10';
  var sheet = db().getSheetByName(ATTENDANCE_TAB);
  var daysPresent = 0, lateCount = 0, totalHrs = 0;
  if (sheet && sheet.getLastRow() > 1) {
    var rows = sheet.getDataRange().getValues();
    for (var i = 1; i < rows.length; i++) {
      var rDate = cellDate(rows[i][0]);
      var rName = String(rows[i][1]||'').trim().toLowerCase();
      if (rName !== m) continue;
      if (!rDate || rDate < mon || rDate > sat) continue;
      var status = String(rows[i][6]||'').trim();
      if (status === 'Absent') continue;
      daysPresent++;
      totalHrs += (parseFloat(rows[i][5])||0) + (parseFloat(rows[i][11])||0); // TotalHrs + FieldHours
      var late = !!rows[i][7], lateApproved = !!rows[i][8];
      if (late && !lateApproved) lateCount++;
    }
  }
  return { daysPresent: daysPresent, lateCount: lateCount, absentDays: 6 - daysPresent, totalHrs: Math.round(totalHrs*100)/100 };
}

// Write a completed "Site Visit" / "Meeting" task to TASK_ASSIGNMENTS for the DPER
// lead (Deepak), so the visit carries points and feeds Task Completion. Points use
// the DPR rule (Site Visit ×2/hr, Meeting ×1/hr). Done, but LeadApproved is left
// Pending like every other self-logged task — it must clear approval.html same
// as tasks/issues, not skip review just because it came from DPER.
function createDperVisitTask(data, taskType, hours, pts) {
  var aSheet = getOrCreate(ASSIGN_TAB, writeAssignHeaders);
  var day    = data.date || dateStr();
  var lead   = data.lead || 'Deepak Soni';
  var h      = parseFloat(hours) || 0;
  var taskId = (taskType === 'Meeting' ? 'MT-' : 'SV-') + Date.now();
  var desc   = taskType + ' · ' + h + ' hr' + (h === 1 ? '' : 's');
  aSheet.appendRow([
    taskId, '', data.project || '', lead, taskType, 1, pts, 1, pts,
    day, day,
    desc,                        // L Description
    '',                          // M Drawing
    'Done', day, day,            // N SelfStatus, O SelfStatusDate, P ActualCompletion
    'Pending', '', '',           // Q LeadApproved, R ApprovedBy, S ApprovalDate
    '',                          // T RevisionTag
    '[DPER ' + taskType + ' · ' + h + 'h]',  // U Notes
    lead, 'Medium'               // V AssignedBy, W Priority
  ]);
  return { taskId: taskId, pts: pts };
}

// TASK_TAB / TASK_LOG removed — all tasks now in TASK_ASSIGNMENTS
var SUMMARY_TAB   = 'DAILY_SUMMARY';
var CONFIG_TAB    = 'CONFIG';
var PROJECTS_TAB  = 'PROJECTS';
var ASSIGN_TAB    = 'TASK_ASSIGNMENTS';
var BLOCK_LOG_TAB = 'BLOCK_LOG';   // audit of every block raised + lead disposition
var TEAM_TAB      = 'TEAM';
// TASK_ASSIGNMENTS appended block-workflow columns (1-indexed): X=24 prior status,
// Y=25 original deadline, Z=26 disposition (Pending/Rescheduled/Parked/Parked (Stalled)/Cancelled/Reassigned/Rejected),
// AA=27 park reason (free text for manual parks; auto-set for stalled). Added beyond the 23
// core cols, so existing index reads are unaffected. Review date lives in BLOCK_LOG.
var COL_BLK_PRIOR=24, COL_BLK_ORIGDL=25, COL_BLK_DISPO=26, COL_PARK_REASON=27;  // X,Y,Z,AA
var COL_DELAY_REASON=28;  // AB — why an overdue task is late (captured once, not re-prompted)
var COL_HOURS_TAKEN=29;   // AC — hours the assignee says it took to complete (2026-08, self-reported,
                           // shown in the approval queue so a lead can revise points if the hours don't
                           // match the effort a task's points imply). For visit/meeting tasks this is
                           // just the same hours that already drive points (hours × rate) — not a
                           // separate figure — for everything else it's new, there was no time tracking
                           // at all before this.
function writeHoursTaken(sheet, row, hours) {
  if (hours == null || hours === '' || isNaN(parseFloat(hours))) return;
  ensureCols(sheet, COL_HOURS_TAKEN);
  if (!String(sheet.getRange(1, COL_HOURS_TAKEN).getValue()||'').trim()) {
    sheet.getRange(1, COL_HOURS_TAKEN).setValue('Hours Taken');
  }
  sheet.getRange(row, COL_HOURS_TAKEN).setValue(parseFloat(hours));
}
var COL_SUBMITTED_AT=30;  // AD — the REAL moment this row was marked Done (2026-08). Distinct
                           // from SelfStatusDate/ActualCompletionDate, which both honor a backdated
                           // "Report Date" for late-filed self-logged work (site visits especially) --
                           // so a visit reported for 3 days ago and one actually submitted 3 days late
                           // look identical in every other date column. This one never backdates,
                           // letting a lead in approval.html compare "reported for" vs "actually
                           // submitted" and catch a mismatch, which is the whole point of tracking it.
function stampSubmittedAt(sheet, row) {
  ensureCols(sheet, COL_SUBMITTED_AT);
  if (!String(sheet.getRange(1, COL_SUBMITTED_AT).getValue()||'').trim()) {
    sheet.getRange(1, COL_SUBMITTED_AT).setValue('Submitted At');
  }
  sheet.getRange(row, COL_SUBMITTED_AT).setValue(dateStr() + ' ' + new Date().toTimeString().substring(0,5));
}

// ── Closed tasks leave the approval queue (2026-12-30, Siddharth) ───────
// A cancelled or reassigned task needs no approval, so Lead Approved goes to
// 'Yes' and the same work never shows as pending under two people. This earns
// NO points: every score path requires SelfStatus 'Done' as well as 'Yes'.
// An app park is temporary (it can be un-parked), so it is not closed, except
// when its note says the task was reassigned to someone else.
function isClosedTask(selfStatus, dispo, notes) {
  var st = String(selfStatus||'').trim(), z = String(dispo||'').trim();
  if (st === 'Reassigned' || st === 'Work Not Done' || st === 'Cancelled') return true;
  if (st === 'Blocked' && z === 'Cancelled') return true;
  return st === 'Parked' && /reassigned to /i.test(String(notes||''));
}
function closeApproval(sheet, row, why) {
  sheet.getRange(row, 17, 1, 3).setValues([['Yes', 'Auto (' + why + ')', dateStr()]]); // Q R S
}
// Catches rows closed outside the app (typed in the sheet, or by a connector).
// Caller must hold the lock.
// firstRow: sheet row of rows[0]; left out = whole tab, header included.
function closeApprovalsSweep(sheet, rows, firstRow) {
  var n = 0, base = firstRow || 1;
  for (var i = firstRow ? 0 : 1; i < rows.length; i++) {
    var r = rows[i];
    if (!String(r[0]||'').trim() || String(r[16]||'').trim() === 'Yes') continue;
    if (!isClosedTask(r[13], r[COL_BLK_DISPO-1], r[20])) continue;
    closeApproval(sheet, base+i, String(r[13]).trim() === 'Blocked' || String(r[13]).trim() === 'Cancelled' ? 'cancelled' : 'reassigned');
    n++;
  }
  return n;
}

// ── Safety net for direct edits on TASK_ASSIGNMENTS ─────────────────────
// A bare edit typed straight into the sheet (reassigning by overwriting
// AssignedTo, or flipping SelfStatus to Done) skips all of reassignTask's/
// createDoneTask's logic — no reassign audit trail, no reliability
// accounting, and worst case a completed+approved task's points silently
// jump to whoever the cell now says, stealing the original assignee's
// earned history.
//
// This script is STANDALONE (its scriptId differs from SHEET_ID — it reaches
// the sheet via SpreadsheetApp.openById, not container binding), so a plain
// function named `onEdit` would NOT auto-install as Apps Script's usual
// "simple trigger" — that only works for scripts bound to the spreadsheet
// via Extensions > Apps Script from inside the sheet itself. Run
// setupTaskAssignmentEditGuard() ONCE from the Apps Script editor (select it
// in the function dropdown → Run) to register this as an INSTALLABLE trigger
// instead — that's a one-time action requiring the account owner's manual
// authorization; a web app request can't create triggers on its own.
// Either way, it fires ONLY for a human editing the sheet directly — never
// for this script's own SpreadsheetApp writes (createDoneTask, assignTasks,
// etc.), so it can't interfere with any normal form submission.
function setupTaskAssignmentEditGuard() {
  ScriptApp.getProjectTriggers().forEach(function(t) {
    if (t.getHandlerFunction() === 'onEdit') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('onEdit')
    .forSpreadsheet(SpreadsheetApp.openById(SHEET_ID))
    .onEdit()
    .create();
  Logger.log('TASK_ASSIGNMENTS edit guard installed.');
}
function onEdit(e) {
  try {
    if (!e || !e.range) return;
    var sheet = e.range.getSheet();
    if (sheet.getName() !== ASSIGN_TAB) return;
    if (e.range.getNumRows() !== 1 || e.range.getNumColumns() !== 1) return; // skip multi-cell paste/edits
    var row = e.range.getRow();
    if (row === 1) return; // header
    var col = e.range.getColumn();

    // Column D (4) = AssignedTo — the reassignment case.
    if (col === 4) {
      var oldVal = String(e.oldValue || '').trim();
      var newVal = String(e.value || '').trim();
      if (!oldVal || !newVal || oldVal === newVal) return;

      var r = sheet.getRange(row, 1, 1, 23).getValues()[0];
      var selfStatus   = String(r[13] || '').trim(); // N
      var leadApproved = String(r[16] || '').trim(); // Q

      if (selfStatus === 'Done' && leadApproved === 'Yes') {
        // Points already locked in for the original person — undo the raw
        // edit so their earned record stays intact, and spin off a real
        // new task for the new assignee instead (Not Started, no points
        // yet) so the reassignment still happens, just safely.
        sheet.getRange(row, 4).setValue(oldVal);
        var newId = 'T-' + Utilities.getUuid().substring(0, 8).toUpperCase();
        var newRow = r.slice();
        newRow[0]  = newId;
        newRow[3]  = newVal;
        newRow[13] = 'Not Started';
        newRow[14] = '';
        newRow[15] = '';
        newRow[16] = 'Pending';
        newRow[17] = '';
        newRow[18] = '';
        newRow[20] = 'Reassigned via sheet edit — original completion by ' + oldVal + ' preserved';
        newRow[21] = 'Sheet edit';
        sheet.appendRow(newRow);
      } else if (selfStatus === 'Done') {
        // Done but not yet approved — no points locked in yet. Reset so
        // the new assignee doesn't inherit undeserved credit for work
        // someone else actually did.
        sheet.getRange(row, 14).setValue('Not Started'); // N
        sheet.getRange(row, 15).setValue('');             // O
        sheet.getRange(row, 16).setValue('');             // P
      }
      // Open task (Not Started/In Progress/etc.): a plain reassignment by
      // edit is harmless as-is — nothing to protect yet.
      return;
    }

    // Column N (14) = SelfStatus — auto-stamp the completion date if
    // someone flips a task to Done by hand and leaves it blank, since
    // SelfStatusDate is the sole source of truth for which week it scores in.
    if (col === 14) {
      var newStatus = String(e.value || '').trim();
      if (newStatus === 'Done') {
        var dateCell = sheet.getRange(row, 15);
        if (!String(dateCell.getValue() || '').trim()) dateCell.setValue(dateStr());
      }
    }
  } catch (err) {
    Logger.log('onEdit guard error: ' + err);
  }
}
var BILL_REQ_TAB  = 'BILL_REQUESTS';  // billables raised on DPR → approved → CRM raise-bill task
// Only Siddharth may park tasks directly from the dashboard (EPIC I).
var DIRECTOR_EMAILS = { 'sidinani14@gmail.com':1, 'siddharth@ideaform.in':1 };
// Approval form + weekly report are restricted to Siddharth & Astha only.
var MANAGER_EMAILS = { 'sidinani14@gmail.com':1, 'siddharth@ideaform.in':1, 'astha@ideaform.in':1, 'astha.uch@gmail.com':1 };
// Siddharth & Astha don't fill DPR/DPER/CRM and aren't scored team members —
// excluded from the dashboard/heatmap and weekly scoring (2026-07-21). Any
// task assigned to them (e.g. createSiddharthTask's "Pending Discussion"
// items) surfaces instead on approval.html via getDirectorPendingItems,
// with no approval gate — see completeDirectorItem.
var DIRECTOR_NAMES = { 'Siddharth Inani':1, 'Astha Inani':1 };
function isManager(email){ return !!MANAGER_EMAILS[String(email||'').toLowerCase()]; }

// ════════════════════════════════════════════════════════════════
// NOTIFICATIONS (2026-09) — one central send point so a future WhatsApp
// channel is a single function swap, not a rebuild of every call site.
// Email today, via MailApp -- the same mechanism already used by
// notifyMissedVisits. A notification is a courtesy, never something that
// should break the actual submission it's attached to: every call site
// wraps this in try/catch and swallows failures silently (logged only).
// ════════════════════════════════════════════════════════════════
function getTeamEmailMap() {
  var map = {};
  var tSheet = db().getSheetByName(TEAM_TAB);
  if (tSheet && tSheet.getLastRow() > 1) {
    var rows = tSheet.getDataRange().getValues();
    for (var i = 1; i < rows.length; i++) {
      var name  = String(rows[i][0] || '').trim();  // A Name
      var email = String(rows[i][4] || '').trim();   // E Email
      if (name && email) map[name] = email;
    }
  }
  return map;
}
// Directors aren't in the TEAM tab (excluded from scoring/dashboard), so
// they need their own lookup — each has two addresses on file; mailed to
// both since which one gets checked varies day to day.
var DIRECTOR_RECIPIENT_EMAILS = {
  'Siddharth Inani': ['sidinani14@gmail.com', 'siddharth@ideaform.in'],
  'Astha Inani':      ['astha@ideaform.in', 'astha.uch@gmail.com'],
};
function notifyMember(name, subject, lines) {
  try {
    var to = DIRECTOR_RECIPIENT_EMAILS[name]
      ? DIRECTOR_RECIPIENT_EMAILS[name].join(',')
      : getTeamEmailMap()[name];
    if (!to) { Logger.log('notifyMember: no email on file for ' + name); return; }
    var body = (lines || []).filter(function(l){ return l; }).join('\n');
    MailApp.sendEmail({ to: to, subject: '[IDS] ' + subject, body: body });
  } catch (e) { Logger.log('notifyMember failed for ' + name + ': ' + e); }
}
// taskList: [{taskType, description, targetDate}, ...] — one email per
// project+assignee "block", not one per task, so a bulk-planning session
// assigning 8 tasks to one person sends one email, not 8.
function notifyTaskAssigned(member, project, taskList) {
  if (!member || !taskList || !taskList.length) return;
  var lines = taskList.map(function(t) {
    var desc = t.description || t.area || '';
    return '• ' + (t.taskType || 'Task') + (desc ? ' — ' + desc : '') +
           ' (deadline: ' + (t.targetDate || 'none set') + ')';
  });
  var subject = taskList.length === 1
    ? 'New task — ' + (taskList[0].taskType || 'Task') + ' (' + project + ')'
    : taskList.length + ' new tasks — ' + project;
  notifyMember(member, subject, ['Project: ' + project, ''].concat(lines));
}
// Confirmation that a form/log was actually recorded server-side -- distinct
// from the browser's own success screen, which can't prove the write landed
// (the whole point, given this session's earlier "submission looked fine but
// nothing saved" incidents).
function notifySubmissionRecorded(member, formLabel, forDate, summaryLines) {
  if (!member) return;
  notifyMember(member, formLabel + ' recorded — ' + forDate,
    [formLabel + ' for ' + forDate + ' was recorded.', ''].concat(summaryLines || []));
}

// Private Siddharth <-> Astha task note (2026-09): email only, no persistence
// by design — not written to any sheet, not tracked/completable in-app.
// Restricted to the two directors messaging each other; who's sending is
// derived from their verified authEmail (not a client-supplied field), so
// this can't be spoofed to send "from" the other director.
function sendPrivateDirectorNote(data, authEmail) {
  var email = String(authEmail || '').toLowerCase();
  var senderName = DIRECTOR_RECIPIENT_EMAILS['Siddharth Inani'].indexOf(email) > -1 ? 'Siddharth Inani'
                  : DIRECTOR_RECIPIENT_EMAILS['Astha Inani'].indexOf(email) > -1 ? 'Astha Inani'
                  : null;
  if (!senderName) return {status:'error', code:'forbidden', message:'Restricted to Siddharth & Astha.'};
  var recipientName = senderName === 'Siddharth Inani' ? 'Astha Inani' : 'Siddharth Inani';
  var subjectLine = String(data.subject || '').trim() || 'A task for you';
  var body = [
    'From ' + senderName + ':',
    data.project  ? 'Project: '  + data.project  : '',
    data.deadline ? 'Deadline: ' + data.deadline : '',
    '',
    String(data.description || '').trim(),
  ].filter(function(l){ return l !== ''; }).join('\n');
  try {
    MailApp.sendEmail({
      to: DIRECTOR_RECIPIENT_EMAILS[recipientName].join(','),
      subject: '[IDS] ' + subjectLine,
      body: body,
      replyTo: email,
    });
  } catch (e) { return {status:'error', message:String(e)}; }
  return {status:'ok', to:recipientName};
}
// Actions used ONLY by the approval form / weekly report (verified not shared
// with the dashboard) — callable by managers only.
var MANAGER_ONLY = { getWeeklyStats:1, getDeepakWeeklyStats:1, getAmanWeeklyStats:1, getDperProjectFreshness:1,
  getOpenActionItems:1, assignDecisionLogItem:1, setDecisionLogStatus:1,
  getPendingTasks:1, getBlockRequests:1, getMeetingApprovals:1, getBillRequests:1,
  submitApprovals:1, approveMeetingLog:1, disposeBillRequest:1, getBillRequestsWithBilling:1, getWeeklyProjectDigest:1, getAllMeetingLogs:1, getMeetingLogForEdit:1,
  getMemberReview:1, importAttendance:1, getLateRequests:1, getMemberAttendance:1, getBulkAttendance:1, getFieldWorkForRange:1,
  saveMonthlyAdjustments:1, getMonthlyAdjustments:1, saveHolidays:1, getHolidays:1,
  getDirectorPendingItems:1, completeDirectorItem:1, regenerateProjectPDF:1, undeleteMeetingLog:1,
  backfillFieldWorkPoints:1, getDPRAudit:1, backfillDPRTasks:1, fixBackfillUnplannedTag:1,
  saveConfidentialReview:1, getConfidentialReview:1, getSocialMediaLog:1, debugCleanupFieldWork:1,
  debugMemberWeek:1, debugListTriggers:1, getMeetingLogGaps:1 };
// EPIC K — unified Site Visit / Meeting log → AI-polished → lead-approved cumulative client PDF
var MEETING_LOG_TAB  = 'MEETING_LOG';   // one row per visit/meeting
var DECISION_LOG_TAB = 'DECISION_LOG';  // one row per action item
// Col J (TaskID) added 2026-09 for cross-project Open Action Items tracking —
// blank on old rows and on items that never got a task (Client/Contractor/
// Other, or an IDS item logged without an owner); migrateDecisionLogColumns
// backfills just the header on sheets created before this existed.
var DECISION_LOG_HEADERS = ['Item ID','Log ID','Project','Date','Category','Owner','Task','Deadline','Status','TaskID'];
var FIELD_WORK_TAB   = 'FIELD_WORK';    // one row per field engagement (visit/meeting/material selection) with start/end → feeds attendance (Part B)
var ATTENDANCE_TAB   = 'ATTENDANCE';    // biometric (Paytime) import — one row per member+date, upserted on re-import
var LATE_REQ_TAB      = 'LATE_REQUESTS'; // self-reported "running late, approved" — replaces the WhatsApp workflow
var MONTHLY_ADJ_TAB   = 'MONTHLY_ADJUSTMENTS'; // per member per month: Approved Paid Leaves (manual, tied to Siddharth's own leave ledger)
var HOLIDAYS_TAB      = 'HOLIDAYS';      // shared company holiday date list
var LOGS_ROOT_FOLDER = 'IDS Logs';      // Drive root for per-project report folders
function ensureCols(sheet, n){ var m=sheet.getMaxColumns(); if (m < n) sheet.insertColumnsAfter(m, n-m); }
// Insert a new data row at the TOP (row 2, just under the header) so the latest
// entries are visible without scrolling. Use for human-reviewed log tabs only —
// NOT for tabs whose automation reads the just-written row via getLastRow().
// Resolve the sheet row a browser-supplied row number refers to, checked by
// record ID (col A). Rows shift when tabs prepend new entries or get re-sorted,
// so a row number the page loaded a minute ago can now point at a different
// record. If the ID still sits at that row, use it; otherwise find the ID;
// if not found, return 0 (caller refuses). No ID sent (old cached page) →
// the raw row, as before.
function rowForId(sheet, row, id){
  row = parseInt(row, 10) || 0;
  id = String(id || '').trim();
  if (!id) return row;
  var last = sheet.getLastRow();
  if (row >= 2 && row <= last && String(sheet.getRange(row, 1).getValue() || '').trim() === id) return row;
  if (last < 2) return 0;
  var ids = sheet.getRange(2, 1, last - 1, 1).getValues();
  for (var i = 0; i < ids.length; i++) if (String(ids[i][0] || '').trim() === id) return i + 2;
  return 0;
}
function prependRow(sheet, values){
  ensureCols(sheet, values.length);
  sheet.insertRowBefore(2);
  var rng = sheet.getRange(2, 1, 1, sheet.getMaxColumns());
  // a freshly-inserted row inherits the header row's formatting — reset to plain
  rng.setBackground('#FFFFFF').setFontColor('#000000').setFontWeight('normal').setFontStyle('normal');
  sheet.getRange(2, 1, 1, values.length).setValues([values]);
  return 2;
}
// Normalise a name/client for de-dup: lowercase, punctuation→space, collapse spaces.
function normName(s){ return String(s||'').toLowerCase().replace(/[^a-z0-9]+/g,' ').trim().replace(/\s+/g,' '); }

// True if writing `value` into `cell` won't violate its data-validation rule.
// Handles inline lists (VALUE_IN_LIST) and list-from-range (VALUE_IN_RANGE).
// No rule → allowed. Any rule type we can't positively verify → skip (return
// false), so a write can never reach flush with an unverified value.
function cellAccepts(cell, value){
  var dv = cell.getDataValidation();
  if (!dv) return true;
  var t = dv.getCriteriaType(), v = String(value).toLowerCase().trim();
  if (t === SpreadsheetApp.DataValidationCriteria.VALUE_IN_LIST){
    var list = dv.getCriteriaValues()[0] || [];
    return list.map(function(s){ return String(s).toLowerCase().trim(); }).indexOf(v) !== -1;
  }
  if (t === SpreadsheetApp.DataValidationCriteria.VALUE_IN_RANGE){
    var rng = dv.getCriteriaValues()[0];
    if (!rng || !rng.getValues) return false;
    var flat = [];
    rng.getValues().forEach(function(row){ row.forEach(function(c){
      var s = String(c).toLowerCase().trim(); if (s) flat.push(s);
    }); });
    return flat.indexOf(v) !== -1;
  }
  return false;
}
function writeBlockLogHeaders(sheet){
  var h=['Block ID','Task ID','Assign Row','Member','Project','Task Type','Raised Date',
         'Reason','Prior Status','Original Deadline','Disposition','Reviewed By','Review Date','Note'];
  sheet.getRange(1,1,1,h.length).setValues([h]).setBackground('#8B2020').setFontColor('#FFF').setFontWeight('bold');
  sheet.setFrozenRows(1);
}
var EXCLUDED_MEMBERS = ['Simi', 'Khushi Agrawal', 'Aashi Agrawal', 'Achal Rathore', 'Deepak Soni', 'Aaditya Koshti'];  // departed — hidden from all forms & dashboards, no sign-in (Deepak Soni left 2026-11; Aaditya Koshti inactive 2026-12)
// Joiners who start filing on a set day (Siddharth, 2026-11-23): until then
// they're treated exactly like EXCLUDED_MEMBERS — no sign-in, not on any
// form/roster, never chased by reminders. From that day they're a normal
// member; getWeeklyStats / weeklyreport.html don't score the week they start in.
var MEMBER_START_DATES = { 'Khushi Gupta': '2026-12-05' };
function isExcludedMember(name) {
  var n = String(name||'').trim();
  if (EXCLUDED_MEMBERS.indexOf(n) !== -1) return true;
  var sd = MEMBER_START_DATES[n];
  return !!sd && localDayNow() < sd;
}
var APPROVAL_FORM_URL = 'https://team.ideaformdesignstudio.com/approval.html';
var DAYS_BEFORE_ARCH  = 90;

// ── Helpers ───────────────────────────────────────────────────
function respond(obj) {
  var output = ContentService.createTextOutput(JSON.stringify(obj));
  output.setMimeType(ContentService.MimeType.JSON);
  return output;
}

// CORS-safe respond — use this for doGet/doPost
function respondCORS(obj) {
  var output = ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
  return output;
}

function safeRespond(fn) {
  try { return respond(fn()); }
  catch(e) { return respond({error: e.toString()}); }
}

// Short-lived server-side cache for expensive, non-user-specific read
// endpoints (whole-team task list, project/member lists) hit by every
// dashboard/form load across the whole team. Apps Script's daily execution
// quota is shared across every action on this script -- on a personal Gmail
// account (not Workspace) that quota is tight, and when several people load
// a dashboard around the same moment that used to mean N nearly-simultaneous
// full sheet reads, each burning real runtime and each independently paying
// the auth-check cost. Collapsing them into one computation per cache window
// is exactly the kind of burst-flattening that reduces the odds of the
// script tipping into a quota-exceeded HTML error page (2026-08).
// Deliberately short (seconds, not minutes) -- freshness matters more than
// squeezing out every possible cache hit; this is about flattening bursts
// of near-simultaneous requests, not serving stale dashboards.
function cachedSafeRespond(key, ttlSeconds, fn) {
  var cache = CacheService.getScriptCache();
  var hit = cache.get(key);
  if (hit) return respondRaw(hit);
  var json;
  try { json = JSON.stringify(fn()); }
  catch (e) { return respond({error: e.toString()}); }
  try { cache.put(key, json, ttlSeconds); } catch (e) {} // >100KB or similar -- skip caching, still serve fresh
  return respondRaw(json);
}
function respondRaw(jsonString) {
  var output = ContentService.createTextOutput(jsonString);
  output.setMimeType(ContentService.MimeType.JSON);
  return output;
}

function db() { return SpreadsheetApp.openById(SHEET_ID); }

function getOrCreate(name, hFn) {
  var s = db().getSheetByName(name);
  if (!s) { s = db().insertSheet(name); if (hFn) hFn(s); }
  else if (s.getLastRow() === 0 && hFn) hFn(s);
  return s;
}

function dateStr(d) {
  return (d ? new Date(d) : new Date()).toISOString().substring(0, 10);
}

// Serialize sheet-mutating actions so concurrent/bulk submissions can't lose
// rows (Apps Script can run doPost calls in parallel; unguarded appendRow +
// getLastRow races drop writes, and createDoneTask's scan-then-update-in-place
// pattern is not safe without one). Flush inside the lock so writes commit
// before the lock is released.
// 2026-08 fix: this used to proceed UNLOCKED if waitLock() timed out ("Proceeds
// even if the lock can't be acquired in time") -- under real contention (e.g.
// several team members submitting DPR near the 7:30 deadline at once) that
// silently ran concurrent writes against the same rows with no protection at
// all, which is very likely why some task submissions went missing without
// any error ever showing. Now it throws instead, so the caller's error
// surfaces to the client (who can retry) rather than a write silently racing.
function withLock(fn) {
  var lock = LockService.getScriptLock();
  // waitLock() has no meaningful return value on success -- it either
  // returns (acquired) or throws (timed out). Don't rely on the return value.
  var got = false;
  try { lock.waitLock(30000); got = true; } catch (e) { got = false; }
  if (!got) throw new Error('Server busy — could not save right now. Please try again in a few seconds.');
  try { return fn(); }
  finally { try { SpreadsheetApp.flush(); } catch (e) {} try { lock.releaseLock(); } catch (e) {} }
}

// Convert a sheet cell value (Date object or string) to YYYY-MM-DD
// Google Sheets stores dates as Date objects - toISOString() shifts timezone
function cellDate(v) {
  if (!v) return '';
  if (v instanceof Date) {
    var y = v.getFullYear();
    var m = String(v.getMonth()+1).padStart(2,'0');
    var d = String(v.getDate()).padStart(2,'0');
    return y+'-'+m+'-'+d;
  }
  // Already a string - take first 10 chars
  return String(v).substring(0,10);
}
// A plain "HH:MM" string written into a cell (e.g. FIELD_WORK Start/End,
// ATTENDANCE First In/Last Out) gets silently auto-detected by Sheets as a
// TIME value — getValues() then hands it back as a JS Date on the 1899-12-30
// serial epoch. Naively String()'ing that Date produces its full toString()
// ("Sat Dec 30 1899 20:21:10 GMT+0521 ...") instead of a time. Format it back.
function cellTime(v) {
  if (!v) return '';
  if (v instanceof Date) {
    // NOT v.getHours()/getMinutes() (local): those apply Asia/Kolkata's
    // historical tzdata for the cell's underlying 1899-12-30 epoch date
    // (pre-1906 LMT, +5:21:10, not modern IST), shifting every time by
    // ~9 minutes. A TIME-only Sheets cell carries no timezone of its own —
    // it's a bare fraction of a day — so Apps Script's serial-to-Date
    // conversion just maps that fraction directly onto UTC, with NO offset
    // applied at all. Confirmed via a live debug read: writing "09:04"
    // produces a Date whose UTC instant is exactly 1899-12-30T09:04:00Z —
    // so the UTC fields ARE the intended wall-clock time already, verbatim.
    var h = String(v.getUTCHours()).padStart(2,'0');
    var mi = String(v.getUTCMinutes()).padStart(2,'0');
    return h+':'+mi;
  }
  return String(v);
}

function nowStr() {
  return new Date().toLocaleString('en-IN', {
    day:'2-digit', month:'short', year:'numeric',
    hour:'2-digit', minute:'2-digit', hour12:true
  });
}

function mondayOf(date) {
  var d = new Date(date), day = d.getDay();
  d.setDate(d.getDate() + (day === 0 ? -6 : 1 - day));
  d.setHours(0, 0, 0, 0);
  return d;
}

function fmtDateRange(d1, d2) {
  var MONTHS = ['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec'];
  function p(d){ var x=String(d||'').split('-'); return {m:parseInt(x[1]||1)-1,day:parseInt(x[2]||1)}; }
  var a=p(d1), b=p(d2);
  if (a.m===b.m) return a.day+'–'+b.day+' '+MONTHS[b.m];
  return a.day+' '+MONTHS[a.m]+' – '+b.day+' '+MONTHS[b.m];
}

var DOW_NAMES = ['Sunday','Monday','Tuesday','Wednesday','Thursday','Friday','Saturday'];
function dowName(d) {
  if (!d) return '';
  var dt = new Date(d+'T00:00:00');
  return DOW_NAMES[dt.getDay()];
}

// ════════════════════════════════════════════════════════════════
// ROUTING
// ════════════════════════════════════════════════════════════════

// Handle CORS preflight requests
function doOptions(e) {
  return ContentService.createTextOutput('')
    .setMimeType(ContentService.MimeType.JSON);
}

// ════════════════════════════════════════════════════════════════
// ACCESS CONTROL — every request must carry a Google ID token from an
// allowlisted Ideaform account. Verified via Google's tokeninfo endpoint
// (audience must match our OAuth client + email on the team list).
// ════════════════════════════════════════════════════════════════
var AUTH_CLIENT_ID = '48052407111-mantkqn708ejp5otfc34nch2ngl8o9ot.apps.googleusercontent.com';
var AUTH_ALLOWED = {
  'himanshu.malviya@ideaform.in':1,   // Achal Rathore + Aashi Agrawal (resigned), Deepak Soni (left 2026-11), Aaditya Koshti (inactive 2026-12) removed
  'poorvi.goyal@ideaform.in':1, 'sahil.maurya@ideaform.in':1,
  'aman.raghuwanshi@ideaform.in':1, 'bhavesh.bhagwat@ideaform.in':1,
  'siddharth@ideaform.in':1, 'sidinani14@gmail.com':1, 'astha@ideaform.in':1, 'astha.uch@gmail.com':1
};
// Single source of truth for access = the TEAM tab's Email column (active rows)
// UNIONED with the hardcoded directors list (fallback so a sheet read failure
// can never lock everyone out). Cached 5 min. Add someone to TEAM → they get in.
// ── Freelance architects (2026-10-06) ─────────────────────────────
// External freelancers working on some projects: no DPR, no dashboard, no
// scoring — only the Site Visit / MoM log (+ My Logs) and a quick client-
// connection entry, for the projects assigned to them.
// Source of truth (per Siddharth, 2026-10-06 — NO separate tab):
//   • TEAM tab: Role (col B) = "Freelancer", Email (col E) = the Google
//     account they sign in with, Active (col F) not "No".
//   • PROJECTS tab: their projects = rows where they're the Project Lead
//     (col F) or listed in Team Members (col G, comma-separated).
// Because they live on TEAM, every TEAM reader that means "the studio team"
// must skip them — see isFreelancerRole() in getLists / getWeeklyStats.
// Access is enforced server-side: a freelancer's request is only accepted
// for FREELANCER_ACTIONS, and project-scoped actions are checked against
// their projects. Their logs publish to the client PDF directly (2026-10-06
// decision) — Siddharth gets an email for each — and IDS action items they
// name DO create team tasks.
function isFreelancerRole(role){ return /freelanc/i.test(String(role||'')); }
// email → {name, projects:[...]}. Cached 5 min (same as the allowlist), so
// role / project-lead changes take effect within 5 minutes.
function getFreelancers(){
  var cache = CacheService.getScriptCache();
  var c = cache.get('freelancers_v2');
  if (c) { try { return JSON.parse(c); } catch (e) {} }
  var out = {};
  try {
    var byName = freelancerRecords();
    for (var k in byName) if (byName[k].email) out[byName[k].email] = { name: byName[k].name, projects: byName[k].projects };
    cache.put('freelancers_v2', JSON.stringify(out), 300);
  } catch (e) { logTransientAuth('freelancer-read-error', String(e), e && e.stack); }
  return out;
}
// lower-cased name → {name, email, projects} for every active Role=Freelancer
// row, including ones with no email yet (those can't sign in).
function freelancerRecords(){
    var t = db().getSheetByName(TEAM_TAB);
    var tr = t ? t.getDataRange().getValues() : [];
    var byName = {};
    for (var i = 1; i < tr.length; i++) {
      var name = String(tr[i][0]||'').trim(), email = String(tr[i][4]||'').trim().toLowerCase();
      if (!name || !isFreelancerRole(tr[i][1]) || String(tr[i][5]||'').trim().toLowerCase() === 'no') continue;
      byName[name.toLowerCase()] = { name: name, email: email, projects: [] };
    }
    var p = db().getSheetByName(PROJECTS_TAB);
    var pr = p ? p.getDataRange().getValues() : [];
    for (var j = 1; j < pr.length; j++) {
      var pname = String(pr[j][1]||'').trim(); if (!pname) continue;
      var people = [String(pr[j][5]||'')].concat(String(pr[j][6]||'').split(','))
        .map(function(x){ return x.trim().toLowerCase(); }).filter(Boolean);
      people.forEach(function(who){ if (byName[who] && byName[who].projects.indexOf(pname) === -1) byName[who].projects.push(pname); });
    }
    return byName;
}
// A freelancer = Role "Freelancer" on TEAM (and not a manager).
function freelancerFor(authEmail){
  var e = String(authEmail||'').trim().toLowerCase();
  if (!e) return null;
  var pv = getFreelancerPreview();
  if (pv && pv.email === e) {
    var rec = freelancerRecords()[String(pv.as||'').toLowerCase()];
    if (rec) return { name: rec.name, projects: rec.projects, preview: true };
  }
  if (isManager(e)) return null;
  return getFreelancers()[e] || null;
}
// "See what a freelancer sees" (2026-10-06): a director can temporarily make
// one of THEIR OWN accounts behave exactly like a given freelancer — same
// server gate, same redirect, same screens — for a limited time. Writes are
// refused in preview (freelancerGate), so nothing is saved under the
// freelancer's name. Stored in Script Property FREELANCER_PREVIEW
// {email, as, until}; expires on its own.
var FREELANCER_PREVIEW_EMAILS = { 'astha.uch@gmail.com':1, 'astha@ideaform.in':1, 'siddharth@ideaform.in':1, 'sidinani14@gmail.com':1 };
function getFreelancerPreview(){
  try {
    var raw = PropertiesService.getScriptProperties().getProperty('FREELANCER_PREVIEW');
    if (!raw) return null;
    var pv = JSON.parse(raw);
    return (pv && pv.until > Date.now()) ? pv : null;
  } catch (e) { return null; }
}
function setFreelancerPreview(email, asName, hours){
  email = String(email||'').trim().toLowerCase();
  if (!FREELANCER_PREVIEW_EMAILS[email]) return { status:'error', message:'Preview can only be turned on for Siddharth’s or Astha’s own accounts.' };
  var rec = freelancerRecords()[String(asName||'').trim().toLowerCase()];
  if (!rec) return { status:'error', message:'No active freelancer named "' + asName + '" on the TEAM tab.' };
  var until = Date.now() + Math.min(Math.max(parseFloat(hours)||2, 0.25), 8) * 3600000;
  PropertiesService.getScriptProperties().setProperty('FREELANCER_PREVIEW', JSON.stringify({ email: email, as: rec.name, until: until }));
  return { status:'ok', email: email, as: rec.name, projects: rec.projects, until: new Date(until).toISOString() };
}
function freelancerHasProject(f, project){
  var p = String(project||'').trim().toLowerCase();
  return !!p && (f.projects||[]).some(function(x){ return x.toLowerCase() === p; });
}
var FREELANCER_ACTIONS = { checkAccess:1, getLists:1, getMyRole:1,
  submitMeetingLog:1, uploadMeetingPhoto:1, finalizeMeetingLog:1, deleteMeetingLog:1,
  getMyMeetingLogs:1, getMyMeetingLogForEdit:1, finalizeMyMeetingLog:1, getMeetingLogPhotoThumbs:1,
  savePlanDraft:1, getPlanDraft:1, logFreelancerConnection:1, getMyConnections:1 };
// null = allowed; otherwise the refusal to send back.
function freelancerGate(authEmail, action, data){
  var f = freelancerFor(authEmail);
  if (!f) return null;
  if (!FREELANCER_ACTIONS[action||''])
    return { status:'error', code:'freelancer_forbidden', message:'This page isn’t available for freelancer accounts.' };
  var PREVIEW_WRITES = { submitMeetingLog:1, uploadMeetingPhoto:1, finalizeMeetingLog:1, finalizeMyMeetingLog:1, deleteMeetingLog:1, logFreelancerConnection:1, savePlanDraft:1 };
  if (f.preview && PREVIEW_WRITES[action])
    return { status:'error', code:'preview', message:'Freelancer preview — nothing is saved. (Turn preview off to work normally.)' };
  var proj = data && data.project;
  if ((action === 'submitMeetingLog' || action === 'uploadMeetingPhoto' || action === 'logFreelancerConnection') && !freelancerHasProject(f, proj))
    return { status:'error', code:'forbidden', message:'You can only log for projects assigned to you: ' + (f.projects.join(', ') || 'none yet — ask Siddharth') + '.' };
  return null;
}
// getLists, trimmed for a freelancer: only their projects, team names (for
// attendee ticks / IDS action owners) but no emails or targets.
function getListsForFreelancer(f){
  var full = getLists();
  return { team: full.team || [], emails: [], allMembers: [], targets: {}, freelancers: full.freelancers || [],
    projects: (full.projects||[]).filter(function(p){ return freelancerHasProject(f, p.name); }),
    me: { name: f.name, role: 'freelancer', projects: f.projects, preview: !!f.preview } };
}
function logFreelancerConnection(data, f){
  var type = String(data.type||'').trim();
  var ok = { 'Call':1, 'WhatsApp':1, 'Meeting':1, 'Site Visit':1, 'Email':1 };
  if (!ok[type]) return { status:'error', message:'Pick how you connected (call, WhatsApp, meeting, site visit or email).' };
  var notes = String(data.notes||'').trim();
  if (!notes) return { status:'error', message:'Add a line about what was discussed.' };
  var n = withLock(function(){
    return appendConnections(f.name, dateStr(data.date||''), [{ project: String(data.project).trim(), type: type, notes: notes }], 'FL-' + Utilities.getUuid().slice(0,8));
  });
  return { status:'ok', written:n };
}
function getMyConnections(f){
  var sh = db().getSheetByName(CRM_LOG_TAB);
  if (!sh || sh.getLastRow() < 2) return { connections: [] };
  var rows = sh.getDataRange().getValues(), out = [];
  for (var i = 1; i < rows.length && out.length < 15; i++) {
    if (String(rows[i][3]||'').trim() !== f.name || String(rows[i][4]||'') !== 'Client Connection') continue;
    out.push({ date: cellDate(rows[i][2]), type: String(rows[i][5]||''), project: String(rows[i][6]||''), notes: String(rows[i][7]||'') });
  }
  return { connections: out };
}

function getAllowedEmails() {
  var cache = CacheService.getScriptCache();
  var cached = cache.get('allowed_emails');
  _ALLOW_READ_OK = true;
  if (cached && cached.charAt(0) === '!') { _ALLOW_READ_OK = false; cached = cached.slice(1); }   // failed-read fallback, see below
  if (cached) { try { return JSON.parse(cached); } catch (e) {} }
  var set = {};
  for (var k in AUTH_ALLOWED) set[k] = 1;            // directors fallback
  // Same anti-pattern as the 2026-08 tokeninfo-transient fix, just in the
  // TEAM-tab read instead: if this throws (a passing Apps Script quota/
  // read hiccup -- documented risk on this account's tier), the old code
  // silently caught it and cached the directors-only fallback for the FULL
  // 5 minutes, hard-"access denied"-ing every non-director team member for
  // up to 5 min on a blip that had nothing to do with their own account.
  // Track whether the read actually succeeded and only cache the full 5
  // min when it did; a failed read gets a 15s cache instead, so it
  // self-heals almost immediately like the tokeninfo-transient path does.
  var readOk = false;
  try {
    var tSheet = db().getSheetByName(TEAM_TAB);       // TEAM cols: …Email(E,4) Active(F,5)
    if (tSheet && tSheet.getLastRow() > 1) {
      var rows = tSheet.getDataRange().getValues();
      for (var i = 1; i < rows.length; i++) {
        var email  = String(rows[i][4] || '').trim().toLowerCase();
        var active = String(rows[i][5] || '').trim().toLowerCase();
        // Departed members (EXCLUDED_MEMBERS) lose sign-in access too, even if
        // their TEAM row was never set Active = No.
        if (email && active !== 'no' && !isExcludedMember(rows[i][0])) set[email] = 1;
      }
    }
    // (Freelancers are TEAM rows too, so they're in here — what they can
    // then DO is limited by freelancerGate() on every request.)
    readOk = true;
  } catch (e) { logTransientAuth('team-read-error', String(e), e && e.stack); }
  _ALLOW_READ_OK = readOk;
  cache.put('allowed_emails', (readOk ? '' : '!') + JSON.stringify(set), readOk ? 300 : 15);
  return set;
}
// false when the allowlist in hand is only the directors-only fallback from
// a failed TEAM read — verifyIdToken then must not treat "not in the list"
// as a real (5-min cached) denial.
var _ALLOW_READ_OK = true;
// Returns the verified allowlisted email, or null. Caches results (token is
// short-lived) to avoid an external fetch on every single API call.
// 2026-08 fix (v1): a transient failure reaching Google's tokeninfo endpoint
// was being cached as a hard denial for 5 minutes -- one blip on a token then
// meant "access denied" on that token for 5 min regardless of real
// authorization. Fixed by not caching transient failures at all.
// 2026-08 fix (v2, same day): that overcorrected -- with NO negative cache at
// all, a real slowdown on Google's tokeninfo endpoint (which did happen,
// causing every form/dashboard to hang/fail site-wide) meant every single
// request independently paid the full slow-external-call cost with nothing
// short-circuiting repeat attempts. Now a transient failure IS cached, but
// only for 20 seconds -- long enough that a burst of concurrent requests
// during a real hiccup fails fast instead of each hanging, short enough that
// it recovers almost immediately once the hiccup clears (vs. the old 5 min
// hard-denial bug this whole fix started from).
// This execution's own verdict, read by respondUnauthorized(). It used to
// re-read the verdict from the SHARED cache instead, which raced: when a
// page fires several requests at once, request A's tokeninfo blip wrote
// '-transient', request B's success then overwrote the same key with the
// email, and A — now seeing no '-transient' — answered code 'unauthorized',
// which auth.js turns into the full "access denied, sign in again" gate.
// (Reproduced live 2026-09-29: a finalize got 'unauthorized' while a read
// sent at the same moment, same token, succeeded.)
var _AUTH_VERDICT = '';
function verifyIdToken(token) {
  _AUTH_VERDICT = '';
  if (String(token||'').indexOf(SESSION_PREFIX) === 0) return verifySessionToken(token);
  var email = verifyIdTokenOnce(token);
  // One quick retry on a transient tokeninfo failure before giving up —
  // most blips clear within a second, and each failure costs the user a
  // visible error.
  if (!email && _AUTH_VERDICT === 'transient') { Utilities.sleep(500); _AUTH_VERDICT = ''; email = verifyIdTokenOnce(token); }
  return email;
}
// ── App session tokens (2026-10-01) ─────────────────────────────
// Google ID tokens live ~1 hour, and auth.js renewed them by asking Google
// to silently re-sign the user in. That silent renewal fails outright for
// anyone with more than one Google account in the browser, or during
// Google's prompt cool-down — and auth.js then showed the "Access denied —
// your sign-in has expired" gate, mid-form, every ~hour (reported by
// Aaditya + Poorvi on every form). Now one verified Google sign-in buys a
// 12-hour app session (same window auth.js already used), signed here with
// an HMAC secret; verifying it needs no Google round trip at all. Still
// re-checked against the live team list on every request, so removing
// someone from TEAM revokes access within the allowlist's 5-min cache.
var SESSION_PREFIX = 'ids1.';
var SESSION_MS = 12 * 60 * 60 * 1000;
function getSessionSecret(){
  var props = PropertiesService.getScriptProperties();
  var s = props.getProperty('SESSION_SECRET');
  if (s) return s;
  var lock = LockService.getScriptLock();
  try { lock.waitLock(10000); } catch (e) {}
  try {
    s = props.getProperty('SESSION_SECRET');   // another execution may have just made it
    if (!s) { s = Utilities.getUuid() + Utilities.getUuid(); props.setProperty('SESSION_SECRET', s); }
  } finally { try { lock.releaseLock(); } catch (e) {} }
  return s;
}
function signSession(payloadB64){
  return Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(SESSION_PREFIX + payloadB64, getSessionSecret())).replace(/=+$/,'');
}
function issueSessionToken(authEmail, viaToken){
  // Only a real Google sign-in can start a session — a session can't renew
  // itself, so access still ends 12h after the last actual Google sign-in.
  if (String(viaToken||'').indexOf(SESSION_PREFIX) === 0) return { status:'error', message:'Session must start from a Google sign-in.' };
  var exp = Date.now() + SESSION_MS;
  var payloadB64 = Utilities.base64EncodeWebSafe(JSON.stringify({ e: String(authEmail||'').toLowerCase(), x: exp })).replace(/=+$/,'');
  return { status:'ok', session: SESSION_PREFIX + payloadB64 + '.' + signSession(payloadB64), exp: exp, email: String(authEmail||'').toLowerCase(),
           role: freelancerFor(authEmail) ? 'freelancer' : 'team' };
}
function sessionDebug(reason, extra){
  try {
    var fp = Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, getSessionSecret())).slice(0,8);
    CacheService.getScriptCache().put('last_session_debug', JSON.stringify({ at:new Date().toISOString(), reason:reason, secretFp:fp, extra:extra||'' }), 1800);
  } catch (e) {}
}
function verifySessionToken(token){
  try {
    var parts = String(token).slice(SESSION_PREFIX.length).split('.');
    if (parts.length !== 2) { sessionDebug('parts', parts.length); _AUTH_VERDICT = 'denied'; return null; }
    if (signSession(parts[0]) !== parts[1]) { sessionDebug('sig', parts[1].slice(0,6) + ' vs ' + signSession(parts[0]).slice(0,6)); _AUTH_VERDICT = 'denied'; return null; }
    var b64 = parts[0] + '==='.slice((parts[0].length + 3) % 4);
    var p = JSON.parse(Utilities.newBlob(Utilities.base64DecodeWebSafe(b64)).getDataAsString());
    if (!p || !p.e || !(p.x > Date.now())) { sessionDebug('expired-or-bad', JSON.stringify(p)); _AUTH_VERDICT = 'denied'; return null; }
    var allow = getAllowedEmails();
    if (!allow[p.e]) {
      sessionDebug('not-allowed', p.e + ' readOk=' + _ALLOW_READ_OK);
      if (!_ALLOW_READ_OK) { _AUTH_VERDICT = 'transient'; return null; }
      _AUTH_VERDICT = 'denied'; return null;
    }
    return p.e;
  } catch (e) {
    logTransientAuth('session-verify-exception', String(e), e && e.stack);
    _AUTH_VERDICT = 'transient'; return null;
  }
}
function verifyIdTokenOnce(token) {
  if (!token) return null;
  var cache = CacheService.getScriptCache();
  var key = 'auth_' + Utilities.base64EncodeWebSafe(
              Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, token));
  var cached = cache.get(key);
  // '-denied' is a confident negative verdict -- safe to trust for its TTL.
  // '-transient' is NOT: it only exists so respondUnauthorized() (called
  // right after this, same request) can tell the client "retry me" instead
  // of "you're locked out". Trusting it on a LATER request too meant a
  // user's very next retry -- the thing the message told them to do --
  // short-circuited straight back to the same stale failure without ever
  // re-checking tokeninfo, for up to 20s. A single real blip looked like a
  // stuck, unfixable error. Every request now gets a fresh tokeninfo check.
  if (cached === '-denied') { _AUTH_VERDICT = 'denied'; return null; }
  if (cached && cached !== '-transient') return cached;
  try {
    var resp = UrlFetchApp.fetch(
      'https://oauth2.googleapis.com/tokeninfo?id_token=' + encodeURIComponent(token),
      { muteHttpExceptions: true });
    // Non-200 here means Google's tokeninfo endpoint hiccupped, not that the
    // token is bad -- tag it '-transient' (distinct from a real '-denied')
    // so respondUnauthorized() can tell the client this wasn't a genuine
    // denial and the frontend gate doesn't nuke a perfectly valid session
    // over a passing network blip.
    if (resp.getResponseCode() !== 200) {
      logTransientAuth('non200', resp.getResponseCode(), resp.getContentText());
      _AUTH_VERDICT = 'transient'; cache.put(key, '-transient', 20); return null;
    }
    var info;
    try { info = JSON.parse(resp.getContentText()); } catch (parseErr) {
      logTransientAuth('parse-error', String(parseErr), resp.getContentText());
      _AUTH_VERDICT = 'transient'; cache.put(key, '-transient', 20); return null;
    }
    // A genuine denial requires tokeninfo to have actually told us WHO this
    // is (real aud + email) and that identity failing the checks below. A
    // 200 with neither field present isn't tokeninfo saying "this token is
    // bad" -- it's tokeninfo itself returning something malformed (Google's
    // endpoint glitching without dropping to a non-200 status), which the
    // resp.getResponseCode() check above can't catch. Treating that as a
    // confident 5-minute denial was the same false-lockout bug as the
    // non-200 case, just via a different-shaped failure.
    if (!info || (!info.aud && !info.email)) {
      logTransientAuth('malformed-200', JSON.stringify(info), resp.getContentText());
      _AUTH_VERDICT = 'transient'; cache.put(key, '-transient', 20); return null;
    }
    var email = String(info.email || '').toLowerCase();
    var audMatch = info.aud === AUTH_CLIENT_ID;
    var emailVerifiedOk = String(info.email_verified) !== 'false';
    var inAllow = !!getAllowedEmails()[email];
    var ok = audMatch && emailVerifiedOk && inAllow;
    if (!ok && audMatch && emailVerifiedOk && !inAllow && !_ALLOW_READ_OK) {
      logTransientAuth('allowlist-read-failed', email, '');
      _AUTH_VERDICT = 'transient'; cache.put(key, '-transient', 20); return null;
    }
    if (!ok) {
      // TEMP debug (2026-08): a well-formed 200 response is still producing a
      // real denial for accounts confirmed to be on the allowlist -- logging
      // exactly which check failed and Google's raw aud/email so the next
      // occurrence is diagnosable via getLastDenialDebug instead of needing
      // to catch a live token at the exact moment it happens.
      try {
        CacheService.getScriptCache().put('last_denial_debug', JSON.stringify({
          at: new Date().toISOString(), email: email, aud: info.aud, audExpected: AUTH_CLIENT_ID,
          audMatch: audMatch, emailVerified: info.email_verified, emailVerifiedOk: emailVerifiedOk,
          inAllow: inAllow, rawKeys: Object.keys(info)
        }), 1800);
      } catch (logErr) {}
      _AUTH_VERDICT = 'denied'; cache.put(key, '-denied', 300); return null;
    }
    // 55 min -- close to the token's own ~1hr lifetime (small buffer so a
    // cached verdict never outlives the token itself). Was 30 min; stretched
    // to roughly halve how often each person's session re-hits the tokeninfo
    // endpoint, one of several changes (2026-08) aimed at reducing total
    // script executions/runtime after the script started intermittently
    // hitting Apps Script's daily quota under this account's tier.
    cache.put(key, email, 3300);
    return email;
  } catch (err) {
    logTransientAuth('exception', String(err), err && err.stack);
    _AUTH_VERDICT = 'transient'; try { cache.put(key, '-transient', 20); } catch(e2){} return null;
  }
}
// TEMP debug (2026-08): the transient path swallows non-200/malformed/exception
// tokeninfo failures on purpose (see comments above), but that means a genuinely
// PERSISTENT failure -- not a one-off blip -- looks identical to the user
// ("Temporary issue... please retry", never clearing up). This records the last
// occurrence's actual cause so it's diagnosable via getLastTransientDebug instead
// of guessing between non-200 config drift / Google API response shape changes /
// getAllowedEmails() sheet-read exceptions (which land here via the outer catch too).
function logTransientAuth(reason, detail, raw) {
  try {
    CacheService.getScriptCache().put('last_transient_debug', JSON.stringify({
      at: new Date().toISOString(), reason: reason,
      detail: String(detail || '').slice(0, 500),
      raw: String(raw || '').slice(0, 500)
    }), 1800);
  } catch (e) {}
}
function isTransientAuthFailure(token) {
  if (!token) return false;
  try {
    var cache = CacheService.getScriptCache();
    var key = 'auth_' + Utilities.base64EncodeWebSafe(
                Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, token));
    return cache.get(key) === '-transient';
  } catch (e) { return false; }
}
function respondUnauthorized(token) {
  // A transient tokeninfo hiccup gets its own 'code' so auth.js's fetch
  // patch (which only nukes the session on code==='unauthorized') leaves a
  // genuinely-valid session alone and just lets that one call fail/retry.
  if (_AUTH_VERDICT === 'transient' || (!_AUTH_VERDICT && isTransientAuthFailure(token))) {
    return respond({ status: 'error', code: 'transient',
                     message: 'Temporary issue verifying sign-in -- please retry.' });
  }
  return respond({ status: 'error', code: 'unauthorized',
                   message: 'Sign in with an authorized Ideaform team account.' });
}
// ── ONE-TIME SETUP ──────────────────────────────────────────────
// Run this ONCE from the Apps Script editor (select authorizeNow → Run) and
// click "Allow" to grant the external-request permission the access check uses.
// Safe to run; it only pings Google's token-info endpoint. After it succeeds,
// the backend access gate can be deployed.
function authorizeNow() {
  var r = UrlFetchApp.fetch('https://oauth2.googleapis.com/tokeninfo?id_token=ping',
                            { muteHttpExceptions: true });
  Logger.log('External-request permission granted. tokeninfo HTTP ' + r.getResponseCode());
  return r.getResponseCode();
}
// NOTIFICATIONS (2026-09) — run this ONCE from the editor (select
// authorizeMail -> Run, approve the "Send email as you" consent screen) so
// the web app (deployed executeAs: USER_DEPLOYING) can actually call
// MailApp.sendEmail. appsscript.json already lists the send_mail scope, but
// adding a scope to the manifest doesn't retroactively re-consent an
// existing deployment's stored grant -- the web app and any time-driven
// triggers each need their own authorization, and until this runs once,
// every notifyMember()/sendPrivateDirectorNote() call fails with
// "You do not have permission to call MailApp.sendEmail." Sends a real
// (harmless) email to yourself so success is unambiguous.
function authorizeMail() {
  var me = Session.getActiveUser().getEmail() || Session.getEffectiveUser().getEmail();
  MailApp.sendEmail({ to: me, subject: '[IDS] Mail authorization OK',
    body: 'If you got this, MailApp is authorized for the web app — task/form notifications will now send.' });
  Logger.log('Mail authorization granted, test email sent to ' + me);
  return me;
}
// EPIC K — run ONCE from the editor (select authorizeEpicK → Run, approve the
// Drive + external-request consent screen) so the Meeting Log can write to Drive
// and call the Anthropic API. Also reports whether the API key is set.
function authorizeEpicK() {
  var folder = (function(){ var it=DriveApp.getFoldersByName(LOGS_ROOT_FOLDER); return it.hasNext()?it.next():DriveApp.createFolder(LOGS_ROOT_FOLDER); })();
  UrlFetchApp.fetch('https://api.anthropic.com/v1/models', { muteHttpExceptions:true, headers:{'anthropic-version':'2023-06-01'} });
  var hasKey = !!PropertiesService.getScriptProperties().getProperty('ANTHROPIC_API_KEY');
  Logger.log('EPIC K authorized. Drive folder "'+LOGS_ROOT_FOLDER+'" ready: '+folder.getId()+'. ANTHROPIC_API_KEY set: '+hasKey);
  return { driveFolderId: folder.getId(), anthropicKeySet: hasKey };
}

function doGet(e) {
  // Handle CORS preflight — Apps Script handles this automatically
  // but we ensure JSON content type is always set
  var p = e && e.parameter ? e.parameter : {};
  // Pre-gate scope diagnostic (no sensitive data) — confirms the external_request
  // OAuth scope is authorized before we rely on token verification.
  if (p.action === 'authDiag') {
    try {
      var rr = UrlFetchApp.fetch('https://oauth2.googleapis.com/tokeninfo?id_token=ping', {muteHttpExceptions:true});
      return respond({ok:true, scope:'authorized', code:rr.getResponseCode()});
    } catch (er) { return respond({ok:false, scope:'NOT-authorized', error:String(er)}); }
  }
  // Pre-gate diagnostic: explains exactly why a real token is accepted/rejected.
  if (p.action === 'whoami') {
    var tk = p.idToken || '';
    var out = { hasToken: !!tk };
    if (!tk) return respond(out);
    try {
      var wr = UrlFetchApp.fetch('https://oauth2.googleapis.com/tokeninfo?id_token=' + encodeURIComponent(tk), {muteHttpExceptions:true});
      out.tokeninfoHttp = wr.getResponseCode();
      var wi = {}; try { wi = JSON.parse(wr.getContentText()); } catch (e) { out.parseError = true; }
      var em = String(wi.email || '').toLowerCase();
      var allow = getAllowedEmails();
      out.email = em;
      out.aud = wi.aud;
      out.audExpected = AUTH_CLIENT_ID;
      out.audMatch = wi.aud === AUTH_CLIENT_ID;
      out.emailVerified = wi.email_verified;
      out.inAllowlist = !!allow[em];
      out.allowedCount = Object.keys(allow).length;
      out.wouldPass = out.audMatch && (String(wi.email_verified) !== 'false') && out.inAllowlist;
    } catch (e) { out.error = String(e); }
    return respond(out);
  }
  var authEmail = verifyIdToken(p.idToken);
  if (!authEmail) return respondUnauthorized(p.idToken);
  var action = p.action || '', member = p.member || '';
  var flRefusal = freelancerGate(authEmail, action, p);
  if (flRefusal) return respond(flRefusal);
  var flUser = freelancerFor(authEmail);
  if (flUser && action === 'getLists') return safeRespond(function(){ return getListsForFreelancer(flUser); });
  if (MANAGER_ONLY[action] && !isManager(authEmail))
    return respond({ status:'error', code:'forbidden', message:'Restricted to Siddharth & Astha.' });
  // Lightweight access check used by the sign-in gate (auth.js)
  if (action === 'checkAccess') return respond({ allowed: true, email: authEmail });
  if (action === 'getLists')              return cachedSafeRespond('c_getLists', 30, getLists);
  if (action === 'getConfig')             return cachedSafeRespond('c_getConfig', 20, readConfig);
  if (action === 'getPendingTasks')       return cachedSafeRespond('c_getPendingTasks', 15, getPendingTasks);
  if (action === 'getAllTasks')           return cachedSafeRespond('c_getAllTasks', 30, getAllTasks);
  if (action === 'getOpenTasksForMember')    return safeRespond(function() { return getOpenTasksForMember(member); });
  if (action === 'getNotifications')         return safeRespond(function() { return getNotificationsForMember(member); });
  if (action === 'getWeeklyStats')           return safeRespond(function() { return getWeeklyStats(p.weekStart||''); });
  if (action === 'getMemberReview')          return safeRespond(function() { return getMemberReview(p.member||'', p.from||'', p.to||''); });
  if (action === 'getMemberAttendance')      return safeRespond(function() { return getMemberAttendance(p.member||'', p.from||'', p.to||''); });
  if (action === 'getLateRequests')          return safeRespond(function() { return getLateRequests(p.from||'', p.to||''); });
  if (action === 'getFieldWorkForRange')     return safeRespond(function() { return getFieldWorkForRange(p.from||'', p.to||''); });
  if (action === 'getMonthlyAdjustments')    return safeRespond(function() { return getMonthlyAdjustments(p.month||''); });
  if (action === 'getHolidays')              return safeRespond(function() { return getHolidays(p.from||'', p.to||''); });
  if (action === 'getProjectStats')          return safeRespond(getProjectStats);
  if (action === 'getDeepakVisitSummary')    return safeRespond(function() { return getDeepakVisitSummary(p.weekStart||''); });
  if (action === 'getCalendarData')          return safeRespond(getCalendarData);
  if (action === 'getDeepakWeeklyStats')     return safeRespond(function(){ return getDeepakWeeklyStats(p.weekStart||''); });
  if (action === 'getDperProjectFreshness')  return safeRespond(getDperProjectFreshness);
  if (action === 'getOpenActionItems')       return safeRespond(getOpenActionItems);
  if (action === 'getAmanWeeklyStats')       return safeRespond(function(){ return getAmanWeeklyStats(p.weekStart||''); });
  if (action === 'getLeadsAnalytics')        return safeRespond(function(){ return getLeadsAnalytics(p.month||''); });
  if (action === 'getFeedbackAnalytics')     return safeRespond(function(){ return getFeedbackAnalytics(p.month||''); });
  if (action === 'getBlockersThisWeek')      return safeRespond(getBlockersThisWeek);
  if (action === 'getBlockRequests')         return cachedSafeRespond('c_getBlockRequests', 15, getBlockRequests);
  if (action === 'getBillRequests')          return cachedSafeRespond('c_getBillRequests', 15, getBillRequests);
  if (action === 'getMeetingApprovals')      return cachedSafeRespond('c_getMeetingApprovals', 15, getMeetingApprovals);
  if (action === 'getMeetingTimeline')       return safeRespond(function(){ return getMeetingTimeline(p.project||''); });
  if (action === 'reconcileStalled')         return safeRespond(reconcileStalledParks);
  if (action === 'syncVisitSchedule')        return safeRespond(function(){ syncVisitSchedule(); return {status:'ok'}; });
  if (action === 'debugVisitPlanner')        return safeRespond(debugVisitPlanner);
  if (action === 'backfillVisitDefaultPts')  { if (!isManager(authEmail)) return respond({status:'error',code:'forbidden',message:'Restricted to Siddharth & Astha.'}); return safeRespond(backfillVisitDefaultPts); }
  if (action === 'getPlanDraftForMember')    { if (!isManager(authEmail)) return respond({status:'error',code:'forbidden',message:'Restricted to Siddharth & Astha.'}); return safeRespond(function(){ return getPlanDraftForMember(p.email||'', p.formType||''); }); }
  if (action === 'getLastPushVisitTasksTrace') return safeRespond(getLastPushVisitTasksTrace);
  if (action === 'debugRawTaskRows')         return safeRespond(function(){ return debugRawTaskRows(p.project||''); });
  if (action === 'debugMemberWeek')          return safeRespond(function(){ return debugMemberWeek(p.member||'', p.mon||'', p.sat||''); });
  if (action === 'debugListTriggers')        return safeRespond(function(){ return ScriptApp.getProjectTriggers().map(function(t){ return {handler:t.getHandlerFunction(), type:String(t.getEventType()), source:String(t.getTriggerSource())}; }); });
  if (action === 'getProjectsHealth')        return safeRespond(getProjectsHealth);
  if (action === 'getWeeklyProjectDigest')   return safeRespond(function(){ return getWeeklyProjectDigest(p.weekStart||''); });
  if (action === 'getAllMeetingLogs')        return safeRespond(getAllMeetingLogs);
  if (action === 'getProjectDetail')         return safeRespond(function(){ return getProjectDetail(p.project||''); });
  if (action === 'getWeeklyDiag')            return safeRespond(function(){ return getWeeklyDiag(p.weekStart||''); });
  if (action === 'getMeetingLogGaps')        return safeRespond(function(){ return getMeetingLogGaps(p.weekStart||''); });
  if (action === 'getOpenLeads')             return safeRespond(function(){ return getOpenLeads(p.member||''); });
  if (action === 'getProjectWeeklyReport')   return safeRespond(function(){ return getProjectWeeklyReport(p.project||'', p.weekStart||''); });
  if (action === 'get3MData')                return safeRespond(function(){ return get3MData(p.project||'', p.weekStart||''); });
  if (action === 'mergeCrmLog')              return safeRespond(mergeCrmLogTabs);
  if (action === 'testSiddharth')            return respond(testCreateSiddharthTask());
  return respond({status: 'IDS DPR live'});
}

// ── DPR reminders (2026-10-07) ──────────────────────────────────────
// 7 pm: email every active team member who hasn't filed today's report yet
//       (DPR — or DPER/CRM for Deepak/Aman, which also write DAILY_SUMMARY).
// 12:30 pm: one email to Siddharth listing who didn't file the previous working
//       day (after the 12 noon catch-up window closes — 2026-10-15; was 10 am).
//       Sundays and HOLIDAYS-tab dates are skipped. Freelancers,
//       directors and departed members aren't in getLists().team, so they're
//       never chased. Installed by setupDprReminderTriggers().
function filedOn(dayStr){
  var sh = db().getSheetByName(SUMMARY_TAB), filed = {};
  if (!sh || sh.getLastRow() < 2) return filed;
  var rows = sh.getRange(2, 1, Math.min(sh.getLastRow()-1, 600), 3).getValues();   // newest rows are on top
  rows.forEach(function(r){ if (cellDate(r[0]) === dayStr) filed[String(r[2]||'').trim().toLowerCase()] = true; });
  return filed;
}
function isWorkingDay(dayStr){
  if (new Date(dayStr + 'T12:00:00').getDay() === 0) return false;
  return (getHolidays(dayStr, dayStr).dates || []).length === 0;
}
function membersWhoMissed(dayStr){
  var filed = filedOn(dayStr);
  return (getLists().team || []).filter(function(n){ return n && !DIRECTOR_NAMES[n] && !filed[n.toLowerCase()]; });
}
function dprEveningReminder(){
  try {
    var today = dateStr();
    if (!isWorkingDay(today)) return;
    membersWhoMissed(today).forEach(function(n){
      var form = n === 'Deepak Soni' ? 'DPER' : (/^aman /i.test(n) ? 'CRM report' : 'DPR');
      notifyMember(n, 'Reminder: today’s ' + form + ' isn’t filed yet', [
        'Hi ' + n.split(' ')[0] + ',',
        '',
        'Your ' + form + ' for today (' + today + ') hasn’t been submitted yet.',
        'Please file it tonight. If you forget, you can still file it tomorrow until 12 noon — after that it counts as missed.',
        '',
        'https://team.ideaformdesignstudio.com/' + (form === 'DPER' ? 'DPER.html' : form === 'CRM report' ? 'CRM.html' : 'dpr.html')
      ]);
    });
  } catch (e) { Logger.log('dprEveningReminder failed: ' + e); }
}
function dprMissedDigest(){
  try {
    var d = addDaysToStr(dateStr(), -1);
    for (var k = 0; k < 7 && !isWorkingDay(d); k++) d = addDaysToStr(d, -1);   // Monday → Saturday, skip holidays
    var missed = membersWhoMissed(d);
    // tidy dedupe keys from dailyFormOpened older than a week
    try {
      var props = PropertiesService.getScriptProperties(), all = props.getKeys(), cutoff = addDaysToStr(dateStr(), -7);
      all.forEach(function(key){ var m = key.match(/^missedopen_(\d{4}-\d{2}-\d{2})_/); if (m && m[1] < cutoff) props.deleteProperty(key); });
    } catch (ce) {}
    var dow = ['Sun','Mon','Tue','Wed','Thu','Fri','Sat'][new Date(d + 'T12:00:00').getDay()];
    notifyMember('Siddharth Inani', missed.length ? ('DPR missed on ' + dow + ' ' + d + ' — ' + missed.length + ' ' + (missed.length === 1 ? 'person' : 'people')) : ('Everyone filed their DPR on ' + dow + ' ' + d), missed.length
      ? ['Not filed for ' + dow + ' ' + d + ' (the 12 noon catch-up window has closed — counts as missed):', ''].concat(missed.map(function(n){ return '• ' + n; }))
      : ['All active team members filed on ' + dow + ' ' + d + '.']);
  } catch (e) { Logger.log('dprMissedDigest failed: ' + e); }
}
// Real-time heads-up (2026-10-07, Siddharth): when someone who did NOT file
// the previous working day opens their DPR / DPER / CRM form the next day,
// email Siddharth so he can ask what happened. Since 2026-10-15 yesterday's
// report can still be filed until 12 noon, so this only fires between 12 noon
// and 5 pm, once that window has closed. One email per person per missed day
// (Script Property dedupe key, cleaned up by dprMissedDigest). People who did
// file never trigger anything.
function dailyFormOpened(authEmail, form, dryRun){
  try {
    var name = memberNameForAuth(authEmail);
    if (!name || DIRECTOR_NAMES[name]) return { status:'ok', notified:false };
    if ((getLists().team || []).indexOf(name) === -1) return { status:'ok', notified:false };
    var tz = Session.getScriptTimeZone(), now = new Date();
    var mins = parseInt(Utilities.formatDate(now, tz, 'H'), 10) * 60 + parseInt(Utilities.formatDate(now, tz, 'm'), 10);
    if (mins < DAILY_FORM_GRACE_HOUR * 60 || mins >= 17 * 60) return { status:'ok', notified:false };
    var today = dateStr(), prev = addDaysToStr(today, -1);
    for (var k = 0; k < 7 && !isWorkingDay(prev); k++) prev = addDaysToStr(prev, -1);
    if (filedOn(prev)[name.toLowerCase()]) return { status:'ok', notified:false };
    var props = PropertiesService.getScriptProperties(), key = 'missedopen_' + prev + '_' + name;
    if (props.getProperty(key)) return { status:'ok', notified:false, already:true };
    if (!dryRun) props.setProperty(key, '1');
    var dow = function(d){ return ['Sun','Mon','Tue','Wed','Thu','Fri','Sat'][new Date(d + 'T12:00:00').getDay()]; };
    var formName = String(form || 'DPR').toUpperCase() === 'CRM' ? 'CRM report' : (String(form || 'DPR').toUpperCase() === 'DPER' ? 'DPER' : 'DPR');
    var filedToday = !!filedOn(today)[name.toLowerCase()];
    var subj = name + ' opened the ' + formName + ' — missed ' + dow(prev) + ' ' + prev;
    var lines = [
      name + ' opened the ' + formName + ' at ' + Utilities.formatDate(now, tz, 'h:mm a') + ' today (' + dow(today) + ' ' + today + ').',
      'They did NOT file their ' + formName + ' for ' + dow(prev) + ' ' + prev + ' — that day is now locked and counts as missed.',
      filedToday ? 'They have already filed today’s report.' : 'They haven’t filed today’s report yet.',
      '',
      'You may want to check with them what happened / whether they have a query.'
    ];
    if (dryRun) return { status:'ok', wouldNotify:true, subject: subj, lines: lines };
    notifyMember('Siddharth Inani', subj, lines);
    return { status:'ok', notified:true };
  } catch (e) { Logger.log('dailyFormOpened failed: ' + e); return { status:'ok', notified:false }; }
}
function setupDprReminderTriggers(){
  ScriptApp.getProjectTriggers().forEach(function(t){
    var h = t.getHandlerFunction();
    if (h === 'dprEveningReminder' || h === 'dprMissedDigest') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('dprEveningReminder').timeBased().everyDays(1).atHour(19).nearMinute(0).create();
  ScriptApp.newTrigger('dprMissedDigest').timeBased().everyDays(1).atHour(12).nearMinute(30).create();
  return { status:'ok', triggers: ScriptApp.getProjectTriggers().map(function(t){ return t.getHandlerFunction(); }) };
}

// ── TASK_ASSIGNMENTS layout guard (2026-10-13) ───────────────────────
// Every task read/write in this file uses fixed column positions. When the
// Drawing Name column was deleted from the sheet (12 Oct), every later column
// moved left and the app silently misread approvals/statuses and wrote ~200
// rows into the wrong cells. Now: if the header no longer matches the layout
// the code expects, task-related requests are refused with a clear message
// and Siddharth is emailed (at most hourly). Column M is kept, hidden, as
// "Drawing (unused — hidden)" — don't delete or insert columns in this tab.
function taskLayoutOk(){
  var cache = CacheService.getScriptCache(), c = cache.get('task_layout_ok');
  if (c) return c === '1';
  var ok = true;
  try {
    var h = db().getSheetByName(ASSIGN_TAB).getRange(1, 1, 1, 17).getValues()[0].map(function(x){ return String(x||'').trim(); });
    ok = /task\s*id/i.test(h[0]) && /self\s*status$/i.test(h[13]) && /lead\s*approved/i.test(h[16]) && /deadline/i.test(h[10]);
  } catch (e) { ok = true; }   // can't read -> don't block on a transient error
  cache.put('task_layout_ok', ok ? '1' : '0', ok ? 300 : 60);
  if (!ok && !cache.get('task_layout_mailed')) {
    cache.put('task_layout_mailed', '1', 3600);
    try { notifyMember('Siddharth Inani', 'URGENT: TASK_ASSIGNMENTS columns changed — task features paused', [
      'The column headers in the TASK_ASSIGNMENTS tab no longer match what the app expects',
      '(K = Deadline, N = Self Status, Q = Lead Approved). A column was probably inserted or deleted.',
      'DPR / task / approval requests are being refused so nothing is written into the wrong cells.',
      'Undo the column change (or ask Claude to adapt the code) and it resumes automatically within a minute.' ]); } catch (e) {}
  }
  return ok;
}
var TASK_LAYOUT_ACTIONS = { getAllTasks:1, getOpenTasksForMember:1, getPendingTasks:1, submitApprovals:1, assignTasks:1,
  bulkAssignTasks:1, createSelfTask:1, createDoneTask:1, reassignTask:1, parkTask:1, unparkTask:1, disposeBlock:1,
  updateTaskStatuses:1, submitDPER:1, submitAmanCRM:1, submitMeetingLog:1, submitFieldWorkBatch:1, completeDirectorItem:1 };

// ── Which day a daily report is for (2026-10-07, revised 2026-10-15) ──
// DPR, DPER and CRM used to accept any backdated "Report Date", which is what
// let people file a week's worth on Saturday or Monday morning and spread it
// back over the week. 2026-10-07: today only. 2026-10-15 (Siddharth): people
// were missing whole days simply because they forgot in the evening, so the
// PREVIOUS working day's report can still be filed until 12 noon (IST). The
// page asks for the day (data.reportDay / 'Report Date' / date); anything
// other than today — or yesterday before noon — is stamped as today. Site
// visit / meeting logs (meetlog) are NOT covered — logging an earlier visit
// there stays allowed.
// Dates are computed in the script's time zone (IST) here, not with
// dateStr() (UTC), so the noon cut-off and "yesterday" are the team's own.
var DAILY_FORM_GRACE_HOUR = 12;
var DAILY_FORM_ACTIONS = { createDoneTask:1, logConnections:1, submitBillables:1, updateTaskStatuses:1,
  submitDPER:1, submitAmanCRM:1, submitFieldWorkBatch:1, submitDailySummary:1 };
function localDayNow(){ return Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd'); }
function localHourNow(){ return parseInt(Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'H'), 10); }
function prevWorkingDay(dayStr){
  var d = addDaysToStr(dayStr, -1);
  for (var k = 0; k < 7 && !isWorkingDay(d); k++) d = addDaysToStr(d, -1);
  return d;
}
function catchUpWindowOpen(){ return localHourNow() < DAILY_FORM_GRACE_HOUR; }
function allowedReportDay(requested){
  var today = localDayNow(), r = String(requested || '').trim().substring(0, 10);
  if (r && r !== today && catchUpWindowOpen() && r === prevWorkingDay(today)) return r;
  return today;
}
// A Timestamp whose dateStr() (UTC date) is exactly `day` — everything
// downstream (DAILY_SUMMARY col A, task status dates) derives the day from it.
function timestampForDay(day){
  var nowIso = new Date().toISOString();
  return nowIso.substring(0, 10) === day ? nowIso : (day + 'T12:00:00.000Z');
}
// ── Self-reports are filed under the TEAM-tab name (2026-11-26) ──────────
// Forms sent the member name the PAGE worked out — CRM.html falls back to the
// Google profile name when the sign-in email isn't in its own hardcoded map —
// so the same person could be written as two slightly different names
// ("Aman Raghuwanshi" twice on the dashboard). For the person's own reports,
// the name is now always the TEAM-tab name of the verified sign-in email.
// Directors (who may file on someone's behalf) are left alone.
var SELF_REPORT_ACTIONS = { submitAmanCRM:1, submitFieldWorkBatch:1, logConnections:1, submitBillables:1,
  submitLateRequest:1, updateTaskStatuses:1, createDoneTask:1, createSelfTask:1, submitSocialMediaLog:1 };
function canonicaliseSelfReportName(data, authEmail){
  if (!data || (data.action && !SELF_REPORT_ACTIONS[data.action])) return;
  var name = nameForEmail(authEmail);
  if (!name || DIRECTOR_NAMES[name]) return;
  if (!data.action) {                                           // dpr.html main submission
    data['Member'] = name;
    ['Assigned Statuses','Done Tasks','Ongoing Tasks'].forEach(function(k){
      if (!data[k]) return;
      try {
        var arr = typeof data[k] === 'string' ? JSON.parse(data[k]) : data[k];
        (arr || []).forEach(function(t){ if (t && typeof t === 'object' && t.member !== undefined) t.member = name; });
        data[k] = typeof data[k] === 'string' ? JSON.stringify(arr) : arr;
      } catch (e) {}
    });
    return;
  }
  if (data.member !== undefined) data.member = name;
  if (data.action === 'updateTaskStatuses') (data.statuses || []).forEach(function(s){ if (s) s.member = name; });
}

// Merge name variants into the TEAM-tab spelling (2026-11-26) — a cell is
// rewritten only when it differs from a TEAM name by case / spacing /
// punctuation alone ("aman  raghuwanshi" → "Aman Raghuwanshi"). Comma lists
// (multi-assignee, meeting attendees) are handled per name. Names that merely
// look similar (different letters) are only REPORTED, never changed.
// Dry run unless apply.
function mergeNameVariants(apply) {
  var s = db(), key = function(n){ return String(n||'').toLowerCase().replace(/[^a-z]/g, ''); };
  var team = s.getSheetByName(TEAM_TAB).getDataRange().getValues().slice(1)
    .map(function(r){ return String(r[0]||'').trim(); }).filter(Boolean);
  var canon = {}; team.forEach(function(n){ canon[key(n)] = n; });
  var firstNames = {}; team.forEach(function(n){ firstNames[key(n.split(' ')[0])] = true; });
  var TARGETS = [ [ASSIGN_TAB,4,true], [SUMMARY_TAB,3,false], [CRM_LOG_TAB,4,false], [FIELD_WORK_TAB,3,false],
    [LATE_REQ_TAB,3,false], ['SOCIAL_MEDIA_LOG',3,false], [DPR_SUBS_TAB,2,false], [BLOCK_LOG_TAB,4,false],
    [LEADS_TAB,7,false], [LEADS_TAB,10,false], [MEETING_LOG_TAB,6,false], [MEETING_LOG_TAB,7,true],
    [BILL_REQ_TAB,3,false], [ATTENDANCE_TAB,2,false] ];
  var changes = [], lookalikes = {};
  function fix(v, isList){
    var parts = isList ? String(v||'').split(',') : [String(v||'')], changed = false;
    var out = parts.map(function(p, idx){
      var t = p.trim(); if (!t) return p;
      var c = canon[key(t)];
      if (c && c !== p.trim()) { changed = true; return (idx > 0 ? ' ' : '') + c; }
      if (!c && firstNames[key(t.split(' ')[0])] && t.indexOf('(') === -1) lookalikes[t] = (lookalikes[t] || 0) + 1;
      return p;
    });
    return changed ? out.join(',') : null;
  }
  var summary = {};
  function run(){
    TARGETS.forEach(function(tg){
      var sh = s.getSheetByName(tg[0]); if (!sh || sh.getLastRow() < 2 || sh.getLastColumn() < tg[1]) return;
      var rng = sh.getRange(2, tg[1], sh.getLastRow()-1, 1), vals = rng.getValues(), any = false;
      vals.forEach(function(v, i){
        var nv = fix(v[0], tg[2]); if (nv === null) return;
        changes.push(tg[0] + ' row ' + (i+2) + ': "' + v[0] + '" → "' + nv + '"');
        var sk = tg[0] + ' col ' + tg[1] + ' | "' + v[0] + '" → "' + nv + '"';
        summary[sk] = (summary[sk] || 0) + 1;
        vals[i][0] = nv; any = true;
      });
      if (apply && any) rng.setValues(vals);   // one write per column
    });
  }
  if (apply) withLock(run); else run();
  if (apply) { try { var c = CacheService.getScriptCache(); c.remove('c_getAllTasks'); c.remove('c_getLists'); } catch (e) {} }
  return { status:'ok', applied: !!apply, changed: changes.length, summary: summary, changes: changes.slice(0, 300),
    lookalikesNotMerged: Object.keys(lookalikes).map(function(n){ return n + ' (' + lookalikes[n] + ')'; }) };
}

function lockDailyFormDates(data){
  if (!data) return;
  if (!data.action) {                          // dpr.html main submission
    var day = allowedReportDay(data.reportDay || data['Report Date']);
    data._filedAt = new Date().toISOString();  // the real moment, for DAILY_SUMMARY's Time column
    data._lateFiled = day !== localDayNow();
    data['Timestamp'] = timestampForDay(day);
    data['Report Date'] = day;
    ['Done Tasks','Ongoing Tasks'].forEach(function(k){
      if (!data[k]) return;
      try {
        var arr = typeof data[k] === 'string' ? JSON.parse(data[k]) : data[k];
        (arr||[]).forEach(function(t){ if (t && typeof t === 'object') t.date = day; });
        data[k] = typeof data[k] === 'string' ? JSON.stringify(arr) : arr;
      } catch (e) {}
    });
    return;
  }
  if (!DAILY_FORM_ACTIONS[data.action]) return;
  var d2 = allowedReportDay(data.reportDay || data.date);
  data.date = d2;
  if (data['Timestamp']) data['Timestamp'] = timestampForDay(d2);
}

// What the daily-form pages need to offer the right day: today, the previous
// working day while the noon window is open, whether each is already filed,
// and (DPR only) whether a filed report can still be corrected.
function getDailyFormStatus(authEmail, form){
  var today = localDayNow(), prev = prevWorkingDay(today), open = catchUpWindowOpen();
  var out = { status:'ok', today:today, prev:prev, windowOpen:open, graceHour:DAILY_FORM_GRACE_HOUR, filed:{}, edit:{} };
  var name = memberNameForAuth(authEmail);
  if (!name) return out;
  var key = name.toLowerCase(), fToday = filedOn(today), fPrev = filedOn(prev);
  out.member = name;
  out.filed[today] = !!fToday[key];
  out.filed[prev]  = !!fPrev[key];
  if (String(form || 'DPR').toUpperCase() === 'DPR') {
    [today, prev].forEach(function(d){
      if (!out.filed[d]) return;
      var rec = dprSubmissionRecord(name, d);
      var inWindow = d === today || open;
      out.edit[d] = !rec ? { canEdit:false, reason:'no_record' }
        : { canEdit: inWindow && rec.editsUsed < DPR_MAX_EDITS && !!rec.undo, reason: !inWindow ? 'closed' : rec.editsUsed >= DPR_MAX_EDITS ? 'used' : (!rec.undo ? 'too_big' : ''),
            submittedAt: rec.submittedAt, editedAt: rec.editedAt, editsUsed: rec.editsUsed };
    });
  }
  return out;
}

// ── Correcting a submitted DPR (2026-10-15, Siddharth) ──────────────────
// Once per report, while it can still be filed (same day, or the next day
// until 12 noon), someone can reopen their submitted DPR with everything
// they entered, fix it and resubmit. The resubmission REPLACES the original:
// inside one lock the original's effects are undone (task rows it changed
// are restored to how they were before, task rows it created are voided,
// its DAILY_SUMMARY / FIELD_WORK / connection / late-arrival rows removed,
// its billable requests withdrawn) and the corrected report is applied as
// normal. TASK_ASSIGNMENTS rows are never deleted — approvals, blocks and
// other actions address them by row number — a voided row is marked
// 'Reassigned' (hidden and excluded everywhere, the same as a reassigned
// original) with LeadApproved 'No' and a note. If a lead has already
// approved/rejected anything from the original, it can't be corrected (the
// person is told to ask their lead) — nothing is changed in that case.
// What's needed to do this is kept per member+day in DPR_SUBMISSIONS: the
// form as filled (to reopen it) and the undo record (row snapshots + ids).
var DPR_SUBS_TAB = 'DPR_SUBMISSIONS';
var DPR_MAX_EDITS = 1;
var DPR_SUBS_HEADERS = ['Day','Member','Email','Submitted At','Edited At','Edits Used','Form (JSON)','Undo (JSON)'];
// TASK_ASSIGNMENTS columns a DPR can change on an existing row: G H I M N O P
// Q U, block X Y Z, hours AC, submitted-at AD (1-based).
var DPR_UNDO_COLS = [7,8,9,13,14,15,16,17,21,24,25,26,29,30];
var _DPR_UNDO = null;   // set only while a DPR submission is being applied
function dprUndoSnap(sheet, row){
  if (!_DPR_UNDO) return;
  try {
    var width = Math.min(30, sheet.getMaxColumns());
    var v = sheet.getRange(row, 1, 1, width).getValues()[0];
    var id = String(v[0] || '').trim();
    if (!id || _DPR_UNDO.snap[id] || _DPR_UNDO.created.indexOf(id) > -1) return;
    var snap = {};
    DPR_UNDO_COLS.forEach(function(c){
      if (c > width) return;
      var x = v[c-1];
      snap[c] = (x instanceof Date) ? ((c === 30) ? Utilities.formatDate(x, Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm') : cellDate(x)) : x;
    });
    _DPR_UNDO.snap[id] = snap;
  } catch (e) { _DPR_UNDO.broken = true; Logger.log('dprUndoSnap failed: ' + e); }
}
function dprUndoCreated(id){ if (_DPR_UNDO && id) _DPR_UNDO.created.push(String(id)); }
function dprUndoBlock(id){ if (_DPR_UNDO && id) _DPR_UNDO.blocks.push(String(id)); }

function dprSubsSheet(){
  return getOrCreate(DPR_SUBS_TAB, function(sh){
    sh.getRange(1, 1, 1, DPR_SUBS_HEADERS.length).setValues([DPR_SUBS_HEADERS]).setFontWeight('bold');
    sh.setFrozenRows(1);
  });
}
function dprSubmissionRecord(member, day){
  var sh = db().getSheetByName(DPR_SUBS_TAB);
  if (!sh || sh.getLastRow() < 2) return null;
  var rows = sh.getRange(2, 1, sh.getLastRow()-1, DPR_SUBS_HEADERS.length).getValues();
  var m = String(member || '').trim().toLowerCase();
  for (var i = rows.length - 1; i >= 0; i--) {
    if (cellDate(rows[i][0]) === day && String(rows[i][1]||'').trim().toLowerCase() === m) {
      var undo = null, form = null;
      try { undo = rows[i][7] ? JSON.parse(rows[i][7]) : null; } catch (e) {}
      try { form = rows[i][6] ? JSON.parse(rows[i][6]) : null; } catch (e) {}
      return { row: i + 2, day: day, member: String(rows[i][1]||''), email: String(rows[i][2]||'').toLowerCase(),
        submittedAt: String(rows[i][3]||''), editedAt: String(rows[i][4]||''), editsUsed: parseInt(rows[i][5], 10) || 0,
        form: form, undo: undo };
    }
  }
  return null;
}
function saveDprSubmissionRecord(member, email, day, formJson, undo, prev){
  var sh = dprSubsSheet();
  var tz = Session.getScriptTimeZone(), nowS = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm');
  var undoJson = undo && !undo.broken ? JSON.stringify({ snap: undo.snap, created: undo.created, blocks: undo.blocks }) : '';
  if (undoJson.length > 49000) undoJson = '';          // too big for one cell — this report just can't be corrected
  if (String(formJson||'').length > 49000) { formJson = ''; undoJson = ''; }
  var vals = [day, member, String(email||'').toLowerCase(), prev ? prev.submittedAt : nowS, prev ? nowS : '',
    prev ? prev.editsUsed + 1 : 0, formJson || '', undoJson];
  if (prev) sh.getRange(prev.row, 1, 1, vals.length).setValues([vals]);
  else sh.appendRow(vals);
}

// Undo everything a recorded DPR submission wrote. Returns {status:'ok'} or
// {status:'error', code:'reviewed'} without touching anything if a lead has
// already acted on any task it changed or created.
function undoDprSubmission(rec){
  var undo = rec.undo || {}, member = rec.member, day = rec.day;
  var snaps = undo.snap || {}, created = undo.created || [];
  var aSheet = db().getSheetByName(ASSIGN_TAB);
  var width = Math.min(30, aSheet.getMaxColumns());
  var ids = Object.keys(snaps).concat(created);
  var found = {};
  if (ids.length && aSheet.getLastRow() > 1) {
    var colA = aSheet.getRange(2, 1, aSheet.getLastRow()-1, 1).getValues();
    var want = {}; ids.forEach(function(id){ want[id] = true; });
    for (var i = 0; i < colA.length; i++) { var id = String(colA[i][0]||'').trim(); if (want[id] && !found[id]) found[id] = { row: i + 2 }; }
    // 1) refuse if a lead has already acted on anything this DPR touched
    for (var fid in found) {
      var v = aSheet.getRange(found[fid].row, 1, 1, width).getValues()[0];
      found[fid].v = v;
      var q = String(v[16]||'').trim(), z = String(v[25]||'').trim(), s = snaps[fid];
      if (q === 'Yes') return { status:'error', code:'reviewed', taskId: fid };
      if (q === 'No' && !(s && String(s[17]||'').trim() === 'No')) return { status:'error', code:'reviewed', taskId: fid };
      if (s && z && z !== 'Pending' && z !== String(s[26]||'').trim()) return { status:'error', code:'reviewed', taskId: fid };
    }
  }
  // 2) restore changed rows, void created rows
  Object.keys(snaps).forEach(function(id){
    var f = found[id]; if (!f) return;
    var arr = f.v.slice();
    Object.keys(snaps[id]).forEach(function(c){ var ci = parseInt(c, 10); if (ci <= width) arr[ci-1] = snaps[id][c]; });
    aSheet.getRange(f.row, 1, 1, width).setValues([arr]);
  });
  created.forEach(function(id){
    var f = found[id]; if (!f) return;
    var arr = f.v.slice();
    arr[13] = 'Reassigned';                                     // N — hidden/excluded everywhere
    arr[16] = 'No';                                             // Q — never counts as output
    arr[20] = '[Removed — ' + day + ' DPR corrected] ' + String(arr[20]||'');
    aSheet.getRange(f.row, 1, 1, width).setValues([arr]);
  });
  (undo.blocks || []).forEach(function(id){ try { updateBlockLog(id, 'Withdrawn', member, dateStr(), 'DPR corrected'); } catch (e) {} });

  var mKey = String(member||'').trim().toLowerCase();
  function deleteRowsWhere(sheet, nCols, test){
    if (!sheet || sheet.getLastRow() < 2) return 0;
    var rows = sheet.getRange(2, 1, sheet.getLastRow()-1, nCols).getValues(), del = [];
    rows.forEach(function(r, i){ if (test(r)) del.push(i + 2); });
    for (var k = del.length - 1; k >= 0; k--) sheet.deleteRow(del[k]);
    return del.length;
  }
  var s = db();
  // DAILY_SUMMARY: A Date · C Member
  deleteRowsWhere(s.getSheetByName(SUMMARY_TAB), 3, function(r){ return cellDate(r[0]) === day && String(r[2]||'').trim().toLowerCase() === mKey; });
  // FIELD_WORK: B Date · C Member · K Source
  deleteRowsWhere(s.getSheetByName(FIELD_WORK_TAB), 11, function(r){ return cellDate(r[1]) === day && String(r[2]||'').trim().toLowerCase() === mKey && String(r[10]||'self') === 'self'; });
  // CRM_LOG connections logged from the DPR (no submission id): B SubID · C Date · D Member · E Type
  deleteRowsWhere(s.getSheetByName(CRM_LOG_TAB), 5, function(r){ return !String(r[1]||'').trim() && cellDate(r[2]) === day && String(r[3]||'').trim().toLowerCase() === mKey && String(r[4]||'') === 'Client Connection'; });
  // LATE_REQUESTS: B Date · C Member
  deleteRowsWhere(s.getSheetByName(LATE_REQ_TAB), 3, function(r){ return cellDate(r[1]) === day && String(r[2]||'').trim().toLowerCase() === mKey; });
  // BILL_REQUESTS still pending → withdrawn (rows are addressed by number — never deleted)
  var br = s.getSheetByName(BILL_REQ_TAB);
  if (br && br.getLastRow() > 1) {
    var bRows = br.getRange(2, 1, br.getLastRow()-1, 7).getValues();
    bRows.forEach(function(r, i){
      if (cellDate(r[1]) === day && String(r[2]||'').trim().toLowerCase() === mKey && String(r[6]||'').trim() === 'Pending') {
        br.getRange(i + 2, 7).setValue('Withdrawn');
        br.getRange(i + 2, 11).setValue('DPR corrected');
      }
    });
    try { var bc = CacheService.getScriptCache(); bc.remove('c_getBillRequests'); bc.remove('c_getBillRequestsWithBilling'); } catch (e) {}
  }
  return { status:'ok' };
}

// Reopen a submitted DPR for correction: the form as it was filled, plus the
// person's task list as it was BEFORE that submission (so Section 2 shows the
// tasks the way they were when the report was first filled in).
function getDprForEdit(authEmail, day){
  var name = memberNameForAuth(authEmail);
  if (!name) return { status:'error', message:'Not signed in as a team member.' };
  var today = localDayNow();
  if (!(day === today || (day === prevWorkingDay(today) && catchUpWindowOpen())))
    return { status:'error', code:'closed', message:'This report can no longer be corrected.' };
  var rec = dprSubmissionRecord(name, day);
  if (!rec) return { status:'error', code:'no_record', message:'This report was filed before corrections were possible, so it can’t be reopened.' };
  if (rec.editsUsed >= DPR_MAX_EDITS) return { status:'error', code:'used', message:'This report has already been corrected once.' };
  if (!rec.undo || !rec.form) return { status:'error', code:'too_big', message:'This report is too large to reopen automatically — ask Siddharth to correct it.' };
  // Same "has a lead acted?" check the real correction does, so nobody fills the form in for nothing.
  var patch = {};
  var aSheet = db().getSheetByName(ASSIGN_TAB), width = Math.min(30, aSheet.getMaxColumns());
  var rows = aSheet.getRange(1, 1, aSheet.getLastRow(), width).getValues();
  for (var i = 1; i < rows.length; i++) {
    var id = String(rows[i][0]||'').trim(), s = rec.undo.snap[id], isNew = rec.undo.created.indexOf(id) > -1;
    if (!s && !isNew) continue;
    var q = String(rows[i][16]||'').trim(), z = String(rows[i][25]||'').trim();
    if (q === 'Yes' || (q === 'No' && !(s && String(s[17]||'').trim() === 'No')) || (s && z && z !== 'Pending' && z !== String(s[26]||'').trim()))
      return { status:'error', code:'reviewed', message:'Your lead has already reviewed part of this report, so it can’t be corrected here — please tell your lead what needs fixing.' };
    patch[id] = isNew ? { 14:'Reassigned' } : s;
  }
  var open = getOpenTasksForMember(name, patch);
  return { status:'ok', day: day, form: rec.form, tasks: open.tasks || [], submittedAt: rec.submittedAt };
}

function doPost(e) {
  try {
    var raw  = e && e.postData ? e.postData.contents : '';
    var data = JSON.parse(raw);
    var authEmail = verifyIdToken(data.idToken);
    if (!authEmail) return respondUnauthorized(data.idToken);
    if (data.action === 'startSession') return respond(issueSessionToken(authEmail, data.idToken));
    var flRefusalP = freelancerGate(authEmail, data.action, data);
    if (flRefusalP) return respond(flRefusalP);
    lockDailyFormDates(data);
    canonicaliseSelfReportName(data, authEmail);
    if ((!data.action || TASK_LAYOUT_ACTIONS[data.action]) && !taskLayoutOk())
      return respond({ status:'error', code:'layout_changed', message:'The task sheet\u2019s columns were changed, so task features are paused to protect your data. Siddharth has been notified \u2014 please try again later.' });
    var flUserP = freelancerFor(authEmail);
    if (flUserP) {
      // Never trust the page for who is logging: always the freelancer's own name.
      if (data.action === 'submitMeetingLog') data.loggedBy = flUserP.name;
      if (data.action === 'getLists')               return respond(getListsForFreelancer(flUserP));
      if (data.action === 'logFreelancerConnection') return respond(logFreelancerConnection(data, flUserP));
      if (data.action === 'getMyConnections')       return respond(getMyConnections(flUserP));
    }
    if (data.action === 'setFreelancerPreview' || data.action === 'clearFreelancerPreview') {
      if (!isDirector(authEmail) && !isManager(authEmail)) return respond({ status:'error', code:'forbidden', message:'Restricted to Siddharth & Astha.' });
      if (data.action === 'clearFreelancerPreview') { PropertiesService.getScriptProperties().deleteProperty('FREELANCER_PREVIEW'); return respond({ status:'ok', cleared:true }); }
      return respond(setFreelancerPreview(data.email, data.as, data.hours));
    }
    if (data.action === 'getMyRole') return respond({ role: flUserP ? 'freelancer' : (isManager(authEmail) ? 'manager' : 'team'),
      name: flUserP ? flUserP.name : (memberNameForAuth(authEmail) || ''), projects: flUserP ? flUserP.projects : null });
    if (MANAGER_ONLY[data.action] && !isManager(authEmail))
      return respond({ status:'error', code:'forbidden', message:'Restricted to Siddharth & Astha.' });
    Logger.log('doPost action: ' + data.action + ' | raw: ' + raw.substring(0,100));

    // GET-style actions sent via POST to bypass CORS
    if (data.action === 'getAllTasks')         return cachedSafeRespond('c_getAllTasks', 30, getAllTasks);
    if (data.action === 'getLists')            return cachedSafeRespond('c_getLists', 30, getLists);
    if (data.action === 'getConfig')           return cachedSafeRespond('c_getConfig', 20, readConfig);
    if (data.action === 'getPendingTasks')     return cachedSafeRespond('c_getPendingTasks', 15, getPendingTasks);
    if (data.action === 'getOpenTasksForMember') return respond(getOpenTasksForMember(data.member||''));
    if (data.action === 'getNotifications')    return respond(getNotificationsForMember(data.member||''));
    if (data.action === 'getWeeklyStats') {
      var wsSat = addDaysToStr(data.weekStart||'', 5);
      return isPastDate(wsSat)
        // 15 min (was 6 h) + REPORT_LOGIC_VER in the key: approvals, block
        // decisions and scoring fixes for a past week used to stay invisible
        // on its report for up to 6 hours (found 2026-10-12).
        ? cachedSafeRespond('wr_ws_' + REPORT_LOGIC_VER + '_' + attendanceCacheVersion() + '_' + (data.weekStart||''), 900, function(){ return getWeeklyStats(data.weekStart||''); })
        : respond(getWeeklyStats(data.weekStart||''));
    }
    if (data.action === 'getMemberReview')        return respond(getMemberReview(data.member||'', data.from||'', data.to||''));
    if (data.action === 'getVisitPlannerForMember') return respond(getVisitPlannerForMember(data.member||''));
    if (data.action === 'debugTaskRows') return respond(debugTaskRows(data.member||'', data.from||'', data.to||''));
    if (data.action === 'debugRawTaskRows') return respond(debugRawTaskRows(data.project||''));
    if (data.action === 'debugTeamRow') {   // manager-only, read-only: one TEAM row as stored (incl. excluded / not-yet-started members)
      if (!isManager(authEmail)) return respond({status:'error',code:'forbidden'});
      var tr0 = db().getSheetByName(TEAM_TAB).getDataRange().getValues(), want0 = String(data.name||'').trim().toLowerCase(), hit0 = [];
      for (var t0 = 1; t0 < tr0.length; t0++) if (String(tr0[t0][0]||'').trim().toLowerCase().indexOf(want0) > -1)
        hit0.push({ row:t0+1, name:tr0[t0][0], role:tr0[t0][1], weeklyTarget:tr0[t0][2], email:tr0[t0][4], active:tr0[t0][5], excludedNow:isExcludedMember(tr0[t0][0]), startDate:MEMBER_START_DATES[String(tr0[t0][0]).trim()]||'' });
      return respond({status:'ok', rows:hit0});
    }
    if (data.action === 'debugDprSubmissions') {   // manager-only, read-only: a member's DPR_SUBMISSIONS records (what each DPR touched, and the rows' state just before)
      if (!isManager(authEmail)) return respond({status:'error',code:'forbidden'});
      var dsSh = db().getSheetByName(DPR_SUBS_TAB), dsOut = [];
      if (dsSh && dsSh.getLastRow() > 1) dsSh.getRange(2, 1, dsSh.getLastRow()-1, DPR_SUBS_HEADERS.length).getValues().forEach(function(r){
        if (String(r[1]||'').trim().toLowerCase() !== String(data.member||'').trim().toLowerCase()) return;
        var u = {}; try { u = JSON.parse(r[7] || '{}'); } catch (e) {}
        var f = {}; try { f = JSON.parse(r[6] || '{}'); } catch (e) {}
        dsOut.push({ day: cellDate(r[0]), submittedAt: String(r[3]), editedAt: String(r[4]), edits: r[5],
          touched: Object.keys(u.snap || {}).map(function(id){ var sn = u.snap[id]; return id + ' before: N=' + sn[14] + ' P=' + sn[16] + ' Q=' + sn[17] + ' AD=' + sn[30]; }),
          created: u.created || [], formAssigned: (f.assigned || []).map(function(a){ return a.key + '=' + a.status; }) });
      });
      return respond({ status:'ok', records: dsOut });
    }
    if (data.action === 'mergeNameVariants') { if (!isManager(authEmail)) return respond({status:'error',code:'forbidden'}); return respond(mergeNameVariants(data.apply === true)); }
    if (data.action === 'testCrmActivityPoints') {   // manager-only, writes nothing: what a CRM payload would score
      if (!isManager(authEmail)) return respond({status:'error',code:'forbidden'});
      var tp = data.payload || {};
      return respond({ status:'ok', rows: writeCrmActivityPoints('Aman Raghuwanshi', dateStr(), tp.contacts||[], tp.newLeads||[], tp.leadMoves||[], tp.finance||{}, tp.activities||{}, tp.newIssues||[], true) });
    }
    if (data.action === 'restampOpenVisitTaskPts') { if (!isManager(authEmail)) return respond({status:'error',code:'forbidden'}); return respond(withLock(restampOpenVisitTaskPts)); }
    if (data.action === 'rebuildVisitPlanner') { if (!isManager(authEmail)) return respond({status:'error',code:'forbidden'}); return respond(rebuildVisitPlanner(data.apply === true, { evidenceFor: data.evidenceFor || '', fromLogsOnly: data.fromLogsOnly === true, hOnly: data.hOnly === true })); }
    if (data.action === 'debugTaskRowRaw') { if (!isManager(authEmail)) return respond({status:'error',code:'forbidden'}); return respond(debugTaskRowRaw(data.taskId||'')); }
    if (data.action === 'debugMemberWeek') return respond(debugMemberWeek(data.member||'', data.mon||'', data.sat||''));
    if (data.action === 'getMemberExtras') return respond(getMemberExtras(data.member||'', data.from||'', data.to||''));
    // Manager-only: is a specific email in the TEAM tab allowlist right now?
    // For chasing down a real "access denied" report without that person's
    // own ID token to run through whoami.
    if (data.action === 'getLastDenialDebug') {
      if (!isManager(authEmail)) return respond({ status:'error', code:'forbidden', message:'Restricted to Siddharth & Astha.' });
      var dbg = CacheService.getScriptCache().get('last_denial_debug');
      return respond({ debug: dbg ? JSON.parse(dbg) : null });
    }
    if (data.action === 'getLastSessionDebug') {
      if (!isManager(authEmail)) return respond({ status:'error', code:'forbidden', message:'Restricted to Siddharth & Astha.' });
      return respond({ debug: CacheService.getScriptCache().get('last_session_debug') });
    }
    if (data.action === 'getLastTransientDebug') {
      if (!isManager(authEmail)) return respond({ status:'error', code:'forbidden', message:'Restricted to Siddharth & Astha.' });
      var tdbg = CacheService.getScriptCache().get('last_transient_debug');
      return respond({ debug: tdbg ? JSON.parse(tdbg) : null });
    }
    if (data.action === 'checkEmailAllowed') {
      if (!isManager(authEmail)) return respond({ status:'error', code:'forbidden', message:'Restricted to Siddharth & Astha.' });
      var checkEmail = String(data.email || '').trim().toLowerCase();
      var allowSet = getAllowedEmails();
      var tSheetDiag = db().getSheetByName(TEAM_TAB);
      var teamRowsDiag = tSheetDiag ? tSheetDiag.getDataRange().getValues() : [];
      var teamEmails = [];
      for (var ti2 = 1; ti2 < teamRowsDiag.length; ti2++) {
        teamEmails.push({ name: String(teamRowsDiag[ti2][0]||''), email: String(teamRowsDiag[ti2][4]||''), active: String(teamRowsDiag[ti2][5]||'') });
      }
      return respond({ checkEmail: checkEmail, inAllowlist: !!allowSet[checkEmail], allowlistSize: Object.keys(allowSet).length, teamRows: teamEmails });
    }
    if (data.action === 'getMemberAttendance')    return respond(getMemberAttendance(data.member||'', data.from||'', data.to||''));
    if (data.action === 'getBulkAttendance') {
      return isPastDate(data.to||'')
        ? cachedSafeRespond('wr_bulk_' + attendanceCacheVersion() + '_' + (data.from||'')+'_'+(data.to||''), 21600, function(){ return getBulkAttendance(data.from||'', data.to||''); })
        : respond(getBulkAttendance(data.from||'', data.to||''));
    }
    if (data.action === 'importAttendance')       return respond(importAttendance(data));
    if (data.action === 'submitLateRequest')      return respond(submitLateRequest(data));
    if (data.action === 'getLateRequests')        return respond(getLateRequests(data.from||'', data.to||''));
    if (data.action === 'getFieldWorkForRange')   return respond(getFieldWorkForRange(data.from||'', data.to||''));
    if (data.action === 'getDPRAudit')            return respond(getDPRAudit(data.from||'', data.to||''));
    if (data.action === 'debugCleanupFieldWork') {
      var cfSheet = db().getSheetByName(FIELD_WORK_TAB);
      var cfRows = cfSheet.getDataRange().getValues();
      var cfDeleted = [];
      for (var cfI = cfRows.length - 1; cfI >= 1; cfI--) {
        if (String(cfRows[cfI][2]||'').trim() === String(data.member||'')) {
          cfDeleted.push(String(cfRows[cfI][0]||''));
          cfSheet.deleteRow(cfI+1);
        }
      }
      return respond({status:'ok', deleted: cfDeleted});
    }
    if (data.action === 'backfillDPRTasks')       return respond(withLock(function(){ return backfillDPRTasks(data.updates||[], data.creates||[]); }));
    if (data.action === 'fixBackfillUnplannedTag') return respond(withLock(function(){ return fixBackfillUnplannedTag(); }));
    if (data.action === 'saveConfidentialReview')  return respond(withLock(function(){ return saveConfidentialReview(data.member||'', data.payload||{}, authEmail); }));
    if (data.action === 'getConfidentialReview')   return respond(getConfidentialReview(data.member||''));
    if (data.action === 'saveMonthlyAdjustments') return respond(saveMonthlyAdjustments(data.month||'', data.adjustments||[]));
    if (data.action === 'getMonthlyAdjustments')  return respond(getMonthlyAdjustments(data.month||''));
    if (data.action === 'saveHolidays')           return respond(saveHolidays(data.dates||[]));
    if (data.action === 'getHolidays')            return respond(getHolidays(data.from||'', data.to||''));
    if (data.action === 'getDirectorPendingItems') return cachedSafeRespond('c_getDirectorPendingItems', 15, getDirectorPendingItems);
    if (data.action === 'completeDirectorItem')   return respond(completeDirectorItem(data, authEmail));
    if (data.action === 'submitDelayReason')      return respond(submitDelayReason(data));
    // 2026-08 fix: this used to call writeDailySummary() unlocked — the main
    // DPR handler wraps the same function in withLock (2026-08 reliability
    // fix) since prependRow isn't atomic, but this standalone route (used by
    // DPER/CRM) never got the same protection, so a submission landing near
    // another write to SUMMARY_TAB could silently lose the row with zero
    // error surfaced (the caller's fire-and-forget fetch never even checked
    // the response). Root-caused Deepak's DPR Consistency showing 0 days
    // filed via DAILY_SUMMARY despite 4 real DPER submissions that week.
    if (data.action === 'submitDailySummary')     { withLock(function(){ writeDailySummary(data); }); return respond({status:'ok'}); }
    if (data.action === 'submitFieldWorkBatch')   return respond(withLock(function(){ return submitFieldWorkBatch(data); }));
    if (data.action === 'getDeepakWeeklyStats') {
      var dwsSat = addDaysToStr(data.weekStart||'', 5);
      return isPastDate(dwsSat)
        ? cachedSafeRespond('wr_dws_'+(data.weekStart||''), 21600, function(){ return getDeepakWeeklyStats(data.weekStart||''); })
        : respond(getDeepakWeeklyStats(data.weekStart||''));
    }
    if (data.action === 'getDperProjectFreshness') return respond(getDperProjectFreshness());
    if (data.action === 'getOpenActionItems')      return respond(getOpenActionItems());
    if (data.action === 'assignDecisionLogItem')   return respond(withLock(function(){ return assignDecisionLogItem(data, authEmail); }));
    if (data.action === 'setDecisionLogStatus')    return respond(setDecisionLogStatus(data));
    if (data.action === 'getAmanWeeklyStats') {
      var awsSat = addDaysToStr(data.weekStart||'', 5);
      return isPastDate(awsSat)
        ? cachedSafeRespond('wr_aws_'+(data.weekStart||''), 21600, function(){ return getAmanWeeklyStats(data.weekStart||''); })
        : respond(getAmanWeeklyStats(data.weekStart||''));
    }
    // Manual catch-up for VISIT_PLANNER col H -- covers any visit/meeting
    // logged before the 2026-09 instant-update fix (or through some future
    // path that isn't hooked yet), without needing to touch TASK_ASSIGNMENTS.
    if (data.action === 'backfillVisitPlannerLastDate') {
      if (!isManager(authEmail)) return respond({status:'error',code:'forbidden',message:'Restricted to Siddharth & Astha.'});
      updateVisitPlannerLastVisitDate(data.project||'', data.taskType||'', data.date||'');
      return respond({status:'ok'});
    }
    if (data.action === 'auditVisitPlannerColH') {
      if (!isManager(authEmail)) return respond({status:'error',code:'forbidden',message:'Restricted to Siddharth & Astha.'});
      return respond(auditVisitPlannerColH(!!data.apply));
    }
    // Manual completion-date correction for specific rows -- e.g. a member
    // files a big backdated catch-up in one sitting and the real work
    // happened in an earlier week than the (necessarily real-submission-time)
    // completion date the anti-gaming policy stamped on it. Narrow and
    // explicit on purpose: every row must already be Done+Approved for the
    // stated member, or it's skipped rather than silently touched.
    if (data.action === 'correctTaskCompletionDates') {
      if (!isManager(authEmail)) return respond({status:'error',code:'forbidden',message:'Restricted to Siddharth & Astha.'});
      var cctSheet = db().getSheetByName(ASSIGN_TAB);
      var cctRows = (data.rows||[]);
      var cctNewDate = String(data.newDate||'').trim();
      var cctMember = String(data.member||'').trim();
      var cctResults = [];
      if (!cctNewDate || !cctMember || !cctRows.length) return respond({status:'error', message:'member, newDate, rows[] required'});
      cctRows.forEach(function(rowNum){
        var r = parseInt(rowNum, 10);
        if (!r || r < 2) { cctResults.push({row:rowNum, ok:false, reason:'invalid row'}); return; }
        var vals = cctSheet.getRange(r, 1, 1, 23).getValues()[0];
        var assignedTo = String(vals[3]||'').trim();
        var selfStatus = String(vals[13]||'').trim();
        var approved = String(vals[16]||'').trim();
        // allowPending: also fix rows still awaiting approval (never Rejected) --
        // e.g. visits filed late for a week that are being re-dated into it before approval.
        var cctApprovedOk = approved === 'Yes' || (data.allowPending === true && approved === 'Pending');
        if (assignedTo !== cctMember || selfStatus !== 'Done' || !cctApprovedOk) {
          cctResults.push({row:r, ok:false, reason:'not Done+Approved for '+cctMember+' (found: '+assignedTo+'/'+selfStatus+'/'+approved+')'});
          return;
        }
        cctSheet.getRange(r, 15).setValue(cctNewDate); // O SelfStatusDate
        cctSheet.getRange(r, 16).setValue(cctNewDate); // P ActualCompletionDate
        cctResults.push({row:r, ok:true, project:String(vals[2]||''), taskType:String(vals[4]||'')});
      });
      return respond({status:'ok', results:cctResults});
    }
    // Re-dates specific SITE_EXECUTION (DPER) rows filed on the wrong day --
    // e.g. a Monday filing that actually reports the previous week. Every row
    // must currently carry the stated oldDate and the stated lead, or it's skipped.
    if (data.action === 'correctSiteExecDates') {
      if (!isManager(authEmail)) return respond({status:'error',code:'forbidden',message:'Restricted to Siddharth & Astha.'});
      var cseSheet = db().getSheetByName(SITE_EXEC_TAB);
      var cseOld = String(data.oldDate||'').trim(), cseNew = String(data.newDate||'').trim();
      var cseLead = String(data.lead||'').trim().toLowerCase();
      var cseRows = data.rows||[], cseRes = [];
      if (!cseSheet || !cseOld || !cseNew || !cseLead || !cseRows.length) return respond({status:'error', message:'rows[], oldDate, newDate, lead required'});
      cseRows.forEach(function(rn){
        var r = parseInt(rn, 10);
        if (!r || r < 2) { cseRes.push({row:rn, ok:false, reason:'invalid row'}); return; }
        var v = cseSheet.getRange(r, 1, 1, 5).getValues()[0];
        var d0 = cellDate(v[1]), lead0 = String(v[4]||'').trim().toLowerCase();
        if (d0 !== cseOld || lead0.indexOf(cseLead) === -1) { cseRes.push({row:r, ok:false, reason:'found '+d0+' / '+lead0}); return; }
        cseSheet.getRange(r, 2).setValue(cseNew);
        cseRes.push({row:r, ok:true, project:String(v[3]||'')});
      });
      return respond({status:'ok', results:cseRes});
    }
    if (data.action === 'setTeamWeeklyTarget') {
      if (!isManager(authEmail)) return respond({status:'error',code:'forbidden',message:'Restricted to Siddharth & Astha.'});
      var stwtRes = setTeamWeeklyTarget(data.member||'', data.target);
      try { CacheService.getScriptCache().remove('c_getLists'); } catch(e) {}
      return respond(stwtRes);
    }
    if (data.action === 'clearWeeklyCache') {
      if (!isManager(authEmail)) return respond({status:'error',code:'forbidden',message:'Restricted to Siddharth & Astha.'});
      var cwcWeek = data.weekStart || '';
      var cwc = CacheService.getScriptCache();
      ['wr_ws_','wr_dws_','wr_aws_'].forEach(function(pfx){ cwc.remove(pfx+cwcWeek); });
      return respond({status:'ok', cleared:['wr_ws_'+cwcWeek,'wr_dws_'+cwcWeek,'wr_aws_'+cwcWeek]});
    }
    if (data.action === 'getLeadsAnalytics')      return respond(getLeadsAnalytics(data.month||''));
    if (data.action === 'getFeedbackAnalytics')   return respond(getFeedbackAnalytics(data.month||''));
    if (data.action === 'getBlockersThisWeek')    return respond(getBlockersThisWeek());
    if (data.action === 'getBlockRequests')       return cachedSafeRespond('c_getBlockRequests', 15, getBlockRequests);
    if (data.action === 'getProjectsHealth')      return respond(getProjectsHealth());
    if (data.action === 'getWeeklyProjectDigest') return respond(getWeeklyProjectDigest(data.weekStart||''));
    if (data.action === 'getMeetingLogGaps')      return respond(getMeetingLogGaps(data.weekStart||''));
    if (data.action === 'getWeeklyDiag')          return respond(getWeeklyDiag(data.weekStart||''));
    if (data.action === 'getAllMeetingLogs')      return respond(getAllMeetingLogs(!!data.includeDeleted));
    if (data.action === 'getMeetingLogForEdit')   return respond(getMeetingLogForEdit(data.logId||''));
    if (data.action === 'undeleteMeetingLog')     return respond(undeleteMeetingLog(data, authEmail));
    if (data.action === 'regenerateProjectPDF') {
      var rgProject = String(data.project||'').trim();
      if (!rgProject) return respond({status:'error', message:'No project given'});
      var rgPdf = safeGenerateProjectReportPDF(rgProject, authEmail);
      if (rgPdf && rgPdf.fileId) return respond({status:'ok', pdfUrl:rgPdf.url, pdfId:rgPdf.fileId});
      var rgMsg = (rgPdf && rgPdf.error) ? String(rgPdf.error) : 'No shareable (Final/Approved) logs found for this project';
      return respond({status:'error', message: rgMsg});
    }
    if (data.action === 'getProjectDetail')       return respond(getProjectDetail(data.project||''));
    if (data.action === 'disposeBlock')           return respond(disposeBlock(data));
    if (data.action === 'parkTask')               return respond(parkTask(data, authEmail));
    if (data.action === 'unparkTask')             return respond(unparkTask(data, authEmail));
    if (data.action === 'reconcileStalled')       return respond(reconcileStalledParks());
    if (data.action === 'syncVisitSchedule')      return respond((function(){ syncVisitSchedule(); return {status:'ok'}; })());
    if (data.action === 'debugVisitPlanner')      return respond(debugVisitPlanner());
    if (data.action === 'getLastPushVisitTasksTrace') return respond(getLastPushVisitTasksTrace());
    if (data.action === 'debugListTriggers')      return respond(ScriptApp.getProjectTriggers().map(function(t){ return {handler:t.getHandlerFunction(), type:String(t.getEventType()), source:String(t.getTriggerSource())}; }));
    if (data.action === 'dailyFormOpened')  return respond(dailyFormOpened(authEmail, data.form||'DPR'));
    if (data.action === 'getDailyFormStatus') return respond(getDailyFormStatus(authEmail, data.form||'DPR'));
    if (data.action === 'getDprForEdit')    return respond(getDprForEdit(authEmail, String(data.day||'')));
    if (data.action === 'testDailyFormOpened') { if (!isManager(authEmail)) return respond({status:'error',code:'forbidden'}); return respond(dailyFormOpened(data.email||'', data.form||'DPR', true)); }
    if (data.action === 'setupDprReminderTriggers') { if (!isManager(authEmail)) return respond({status:'error',code:'forbidden',message:'Restricted to Siddharth & Astha.'}); return respond(setupDprReminderTriggers()); }
    if (data.action === 'previewDprMissed') { if (!isManager(authEmail)) return respond({status:'error',code:'forbidden'}); return respond({ today: dateStr(), notYetToday: membersWhoMissed(dateStr()), yesterday: membersWhoMissed(addDaysToStr(dateStr(), -1)) }); }
    if (data.action === 'setupMondayTrigger')     { if (!isManager(authEmail)) return respond({status:'error',code:'forbidden',message:'Restricted to Siddharth & Astha.'}); setupMondayTrigger(); return respond({status:'ok'}); }
    if (data.action === 'deleteTriggersByHandler') { if (!isManager(authEmail)) return respond({status:'error',code:'forbidden',message:'Restricted to Siddharth & Astha.'}); return respond(deleteTriggersByHandler(data.handlerName||'')); }
    if (data.action === 'getBillRequests')        return cachedSafeRespond('c_getBillRequests', 15, getBillRequests);
    if (data.action === 'disposeBillRequest')     return respond(disposeBillRequest(data));
    if (data.action === 'getApprovedBillRequests') return respond(getApprovedBillRequests());
    if (data.action === 'getBillRequestsWithBilling') return cachedSafeRespond('c_getBillRequestsWithBilling', 15, getBillRequestsWithBilling);
    if (data.action === 'getProjectStats')        return respond(getProjectStats());
    if (data.action === 'getDeepakVisitSummary')  return respond(getDeepakVisitSummary(data.weekStart||''));
    if (data.action === 'getSiteIssues')       return respond(getSiteIssues(data.project||''));
    if (data.action === 'resolveIssue')        return respond(resolveIssue(data.issueId||''));
    if (data.action === 'getSiteExecution')    return respond(getSiteExecutionSummary(data.project||''));
    if (data.action === 'submitDPER')          return respond(withLock(function(){ return handleDPERSubmission(data); }));
    if (data.action === 'correctSiteExecution') return respond(correctSiteExecution(data));
    if (data.action === 'backfillFieldWorkPoints') return respond(withLock(function(){ return backfillFieldWorkPoints(data.from||'', data.to||''); }));
    if (data.action === 'getCalendarData')     return respond(getCalendarData());
    if (data.action === 'getDeepakIssues')     return respond(getIssuesByReporter(data.lead||'Deepak Soni', true));
    if (data.action === 'getAmanIssues')       return respond(getIssuesByReporter(data.member||'Aman Raghuwanshi', false));
    if (data.action === 'updateIssueStatus')   return respond(updateIssueStatus(data.issueId||'', data.status||'', data.targetDate||''));
    if (data.action === 'updateTaskStatuses')  {
      var utsResult = withLock(function(){ return updateTaskStatusesFromDPR(data.statuses||[], data.date||''); });
      return respond((utsResult && utsResult.errors && utsResult.errors.length)
        ? {status:'partial', updated:utsResult.updated, errors:utsResult.errors}
        : {status:'ok'});
    }
    if (data.action === 'submitAmanCRM')       return respond(withLock(function(){ return submitAmanCRM(data); }));
    if (data.action === 'logConnections')      return respond(logConnections(data));
    if (data.action === 'submitBillables')     return respond(submitBillables(data));
    if (data.action === 'submitSocialMediaLog') return respond(withLock(function(){ return submitSocialMediaLog(data); }));
    if (data.action === 'getSocialMediaLog')    return respond(getSocialMediaLog(data.member||'', data.from||'', data.to||''));
    if (data.action === 'uploadMeetingPhoto')  return respond(uploadMeetingPhoto(data));
    if (data.action === 'submitMeetingLog')    return respond(submitMeetingLog(data, authEmail));
    if (data.action === 'getMeetingApprovals') return cachedSafeRespond('c_getMeetingApprovals', 15, getMeetingApprovals);
    if (data.action === 'approveMeetingLog')   return respond(approveMeetingLog(data, authEmail));
    if (data.action === 'finalizeMeetingLog')  return respond(finalizeMeetingLog(data, authEmail));
    if (data.action === 'getMyMeetingLogs')        return respond(getMyMeetingLogs(authEmail));
    if (data.action === 'getMyMeetingLogForEdit')  return respond(getMyMeetingLogForEdit(data.logId||'', authEmail));
    if (data.action === 'finalizeMyMeetingLog')    return respond(finalizeMyMeetingLog(data, authEmail));
    if (data.action === 'getMeetingLogPhotoThumbs') return respond(getMeetingLogPhotoThumbs(data.logId||'', authEmail));
    if (data.action === 'deleteMeetingLog')    return respond(deleteMeetingLog(data, authEmail));
    if (data.action === 'getMeetingTimeline')  return respond(getMeetingTimeline(data.project||''));
    if (data.action === 'getRecentLeads')      return respond(getRecentLeads(data.date||''));
    if (data.action === 'getOpenLeads')        return respond(getOpenLeads(data.member||''));
    if (data.action === 'getProjectWeeklyReport') return respond(getProjectWeeklyReport(data.project||'', data.weekStart||''));
    if (data.action === 'get3MData')           return respond(get3MData(data.project||'', data.weekStart||''));
    if (data.action === 'savePlanDraft')       return respond(savePlanDraft(authEmail, data.draft||'', data.formType||''));
    if (data.action === 'getPlanDraft')        return respond(getPlanDraft(authEmail, data.formType||''));
    if (data.action === 'generate3MMessage')   return respond(generate3MMessage(data, authEmail));

    // Form submission actions
    if (data.action === 'submitApprovals')   return respond(submitApprovals(data));
    if (data.action === 'reassignTask')      return respond(withLock(function(){ return reassignTask(data); }));
    if (data.action === 'assignTasks')       return respond(withLock(function(){ return assignTasks(data); }));
    if (data.action === 'bulkAssignTasks')   return respond(withLock(function(){ return bulkAssignTasks(data, authEmail); }));
    if (data.action === 'markNotifSeen')     return respond(markNotificationSeen(data));
    if (data.action === 'createSelfTask')    return respond(withLock(function(){ return createSelfAssignedTask(data); }));
    if (data.action === 'createDoneTask')    return respond(withLock(function(){ return createDoneTask(data); }));
    if (data.action === 'createSiddharthTask') return respond(createSiddharthTask(data));
    if (data.action === 'sendPrivateDirectorNote') return respond(sendPrivateDirectorNote(data, authEmail));
    // Default: DPR submission — dpr.html's main submit is the only caller and
    // sends NO action. Anything else reaching here (a typo, or a stale cached
    // page calling a since-removed action) used to be silently written as a
    // blank DPR row into DAILY_SUMMARY (found 2026-09-29).
    if (data.action) return respond({ status:'error', code:'unknown_action', message:'Unknown action: ' + String(data.action).slice(0,60) });
    var cfg = readConfig();
    var vPts = {};
    (cfg.visits || []).forEach(function(v) { vPts[v.duration] = v.pts; });
    // TASK_LOG no longer used for new tasks — Section 3 Done tasks
    // go to TASK_ASSIGNMENTS via createDoneTask action from DPR form
    // writeTaskLog kept for backward compat but not called for new submissions

    // 2026-08 fix: this whole batch used to run unlocked, with each step's
    // errors only Logger.log'd — a single bad item (a stale task match, a
    // malformed entry) could throw and silently abort every task/status still
    // left in that submission, while the client was always told 'ok'. Now the
    // whole batch is one locked, atomic write (safe against a concurrent
    // submission from someone else), each item is caught individually so one
    // bad entry doesn't take the rest down with it, and any real failures are
    // returned to the client instead of being invisible.
    var submissionErrors = [];
    // Correcting an already-submitted report (2026-10-15) — see undoDprSubmission.
    var reportDay = data['Report Date'];
    var subMember = String(data['Member']||'').trim();
    var formJson = typeof data._formState === 'string' ? data._formState : (data._formState ? JSON.stringify(data._formState) : '');
    var editRefusal = null;
    withLock(function(){
      var prevRec = dprSubmissionRecord(subMember, reportDay);
      if (data._isEdit) {
        if (data._editDay && data._editDay !== reportDay) { editRefusal = { code:'closed', message:'The time to correct this report has passed (12 noon).' }; return; }
        if (!prevRec || !prevRec.undo) { editRefusal = { code:'no_record', message:'This report can’t be reopened for correction.' }; return; }
        if (prevRec.email && prevRec.email !== String(authEmail||'').toLowerCase()) { editRefusal = { code:'forbidden', message:'You can only correct your own report.' }; return; }
        if (prevRec.editsUsed >= DPR_MAX_EDITS) { editRefusal = { code:'used', message:'This report has already been corrected once.' }; return; }
        var u = undoDprSubmission(prevRec);
        if (u.status !== 'ok') { editRefusal = { code:'reviewed', message:'Your lead has already reviewed part of this report, so it can’t be corrected here — please tell your lead what needs fixing.' }; return; }
      }
      _DPR_UNDO = { snap:{}, created:[], blocks:[] };
      try {
      writeDailySummary(data);

      // Update assigned task statuses + write both date columns
      if (data['Assigned Statuses']) {
        try {
          var st = JSON.parse(data['Assigned Statuses']);
          var utsResult = updateTaskStatusesFromDPR(st, dateStr(data['Timestamp']));
          if (utsResult && utsResult.errors) submissionErrors = submissionErrors.concat(utsResult.errors);
        } catch(err) { Logger.log('Status update error: ' + err); submissionErrors.push('status update: ' + err); }
      }

      // Section 3 done tasks → TASK_ASSIGNMENTS (replaces TASK_LOG)
      if (data['Done Tasks']) {
        try {
          var doneTasks = JSON.parse(data['Done Tasks']);
          var doneOk = 0;
          doneTasks.forEach(function(t) {
            try { createDoneTask(t); doneOk++; }
            catch(err) { Logger.log('Done task error (' + (t.taskType||'') + '): ' + err); submissionErrors.push('task ' + (t.taskType||'') + ' — ' + (t.project||'') + ': ' + err); }
          });
          Logger.log('Created ' + doneOk + '/' + doneTasks.length + ' done tasks in TASK_ASSIGNMENTS');
        } catch(err) { Logger.log('Done tasks error: ' + err); submissionErrors.push('done tasks: ' + err); }
      }

      // Field work today (start/end per visit/meeting/material selection) → FIELD_WORK
      // (points already carried by the Done visit tasks above; this feeds attendance)
      try { writeFieldWork(data); } catch(err) { Logger.log('Field work error: ' + err); submissionErrors.push('field work: ' + err); }

      // Section 3 ongoing tasks → self-assigned, deadline = tomorrow
      if (data['Ongoing Tasks']) {
        try {
          var ongoing = JSON.parse(data['Ongoing Tasks']);
          var ongoingOk = 0;
          ongoing.forEach(function(t) {
            try { createSelfAssignedTask(t); ongoingOk++; }
            catch(err) { Logger.log('Ongoing task error (' + (t.taskType||'') + '): ' + err); submissionErrors.push('ongoing ' + (t.taskType||'') + ' — ' + (t.project||'') + ': ' + err); }
          });
          Logger.log('Created ' + ongoingOk + '/' + ongoing.length + ' self-assigned ongoing tasks');
        } catch(err) { Logger.log('Ongoing tasks error: ' + err); submissionErrors.push('ongoing tasks: ' + err); }
      }
      } finally {
        var undoRec = _DPR_UNDO; _DPR_UNDO = null;
        // A second plain filing for the same day (an old cached page) keeps the
        // first record — only a real correction replaces it.
        try { if (data._isEdit || !prevRec) saveDprSubmissionRecord(subMember, authEmail, reportDay, formJson, undoRec, data._isEdit ? prevRec : null); }
        catch (recErr) { Logger.log('DPR submission record error: ' + recErr); }
      }
    });
    if (editRefusal) return respond({ status:'error', code: editRefusal.code, message: editRefusal.message });

    notifySubmissionRecorded(data['Member'], data._isEdit ? 'DPR (corrected)' : 'DPR', data['Report Date'] || dateStr(), [
      'Weighted pts: ' + (data['Total Weighted Pts']||0),
      'Task units: ' + (data['Total Task Units']||0),
      'Projects touched: ' + (data['Projects Count']||0),
    ]);
    return respond(submissionErrors.length
      ? {status:'partial', message:'Some items did not save — see errors.', errors: submissionErrors}
      : {status: 'ok'});
  } catch(err) {
    return respond({status: 'error', message: err.toString()});
  }
}

// Manager-only: correct a team member's WeeklyTarget (TEAM tab col C) — this
// has always been hand-edited directly in the sheet; added as a callable
// action (2026-09) so a correction can be made and confirmed in the same
// flow as the report that surfaced it, instead of switching to Sheets.
function setTeamWeeklyTarget(member, target) {
  var m = String(member||'').trim();
  var t = parseFloat(target);
  if (!m || isNaN(t)) return {status:'error', message:'member and numeric target required'};
  var sheet = db().getSheetByName(TEAM_TAB);
  if (!sheet) return {status:'error', message:'TEAM tab not found'};
  var rows = sheet.getDataRange().getValues();
  for (var i = 1; i < rows.length; i++) {
    if (String(rows[i][0]||'').trim() === m) {
      var prev = rows[i][2];
      sheet.getRange(i+1, 3).setValue(t);
      return {status:'ok', member:m, previous: prev, newTarget: t, row: i+1};
    }
  }
  return {status:'error', message:'Member not found in TEAM tab: '+m};
}

// ════════════════════════════════════════════════════════════════
// getLists — team from TEAM tab, projects from PROJECTS tab
//
// TEAM tab cols: Team(A) Role(B) WeeklyTarget(C) DailyTarget(D) Email(E) Active(F)
// PROJECTS tab cols: ID(A) Name(B) Stage(C) Discipline(D) Multiplier(E) Lead(F)
//   Team(G) %Complete(H) OpenTasks(I) DelayedTasks(J) RAGStatus(K) Status(L) Notes(M)
// ════════════════════════════════════════════════════════════════
function getLists() {
  var s = db();

  // Team — two lists:
  // team = Active = Yes only (for DPR form member selector)
  // allMembers = everyone (for Task Assignment form assignee dropdowns)
  var tSheet = s.getSheetByName(TEAM_TAB);
  var team = [], emails = [], allMembers = [], allEmails = [], targets = {}, freelancers = [], roles = {};
  if (tSheet) {
    var tRows = tSheet.getDataRange().getValues();
    for (var i = 1; i < tRows.length; i++) {
      var name   = String(tRows[i][0] || '').trim();
      var email  = String(tRows[i][4] || '').trim();
      var active = String(tRows[i][5] || '').trim().toLowerCase();
      var wtgt   = parseFloat(tRows[i][2]) || 0;   // C WeeklyTarget
      if (!name) continue;
      // Departed — removed from all forms & dashboards
      if (EXCLUDED_MEMBERS.indexOf(name) !== -1) continue;
      // Not started yet (MEMBER_START_DATES): can already be assigned work and
      // shows on the dashboard (allMembers / targets / roles), but isn't on the
      // DPR team list — no sign-in, reminders or scoring until the start date.
      var notStarted = isExcludedMember(name);
      // Freelance architects (Role = Freelancer) are not studio team: kept out
      // of DPR / Plan Tasks / dashboard / attendance / weekly-report rosters.
      // Listed separately so the meeting log can still tick them as attendees.
      if (isFreelancerRole(tRows[i][1])) { if (active !== 'no') freelancers.push(name); continue; }
      // All members regardless of active status
      allMembers.push(name);
      roles[name] = String(tRows[i][1] || '').trim();   // B Role — lets reports pick up new joiners automatically
      allEmails.push(email);
      if (wtgt > 0) targets[name] = wtgt;
      // Active only — for DPR form
      if (active !== 'no' && !notStarted) { team.push(name); emails.push(email); }
    }
  }

  // Projects — read name, discipline, multiplier
  // Multiplier col E contains a VLOOKUP formula; read computed value
  var pSheet = s.getSheetByName(PROJECTS_TAB);
  var projects = [];
  if (pSheet) {
    var pRows = pSheet.getDataRange().getValues();
    for (var j = 1; j < pRows.length; j++) {
      var pId   = String(pRows[j][0] || '').trim();  // A
      var pName = String(pRows[j][1] || '').trim();  // B
      var pDisc = String(pRows[j][3] || '').trim();  // D
      var pMult = parseFloat(pRows[j][4]) || 1.0;    // E (formula resolves to number)
      var pStat = String(pRows[j][2]  || '').trim(); // C Status (Ongoing/On Hold/Completed)
      if (pName) {
        var pLead = String(pRows[j][5] || '').trim(); // F Lead
        projects.push({ id:pId, name:pName, discipline:pDisc,
                        multiplier:pMult, status:pStat, lead:pLead });
      }
    }
  }

  return { team:team, emails:emails, allMembers:allMembers, projects:projects, targets:targets, freelancers:freelancers, roles:roles, startDates:MEMBER_START_DATES };
}

// ════════════════════════════════════════════════════════════════
// readConfig — reads all CONFIG tables
//
// CONFIG column positions (verified):
//   A,B,C  = Stage Weights (name, pts, category)
//   E,F    = Discipline Multipliers
//   H-K    = Stage % Weights (not used in script yet)
//   M,N    = Visit / Meeting Points
//   P,Q    = Scoring Weights + Revision Penalties
//   S,T,U  = Approval Leads
// ════════════════════════════════════════════════════════════════
function readConfig() {
  var sheet = db().getSheetByName(CONFIG_TAB);
  if (!sheet) return {error: 'CONFIG not found'};
  var rows = sheet.getDataRange().getValues();

  var stages = [], discs = [], visits = [], leads = [];
  var sw = {points:35, ontime:25, dpr:20, attendance:10, quality:10};
  var rp = {internal:1.5, client:0.75};
  var taskGroups = [];   // [{name, tasks:[labels]}] — from the — SECTION — headers in col A
  var curGroup = null;

  var SKIP_A = ['STAGE WEIGHTS','TASK / STAGE TYPE','TOTAL',''];
  var SKIP_E = ['DISCIPLINE MULTIPLIERS','DISCIPLINE & SCALE',''];
  var SKIP_M = ['VISIT / MEETING POINTS','DURATION',''];
  var SKIP_P = ['SCORING WEIGHTS','METRIC','TOTAL','REVISION PENALTIES','REVISION TYPE',''];
  var SKIP_S = ['APPROVAL LEADS','NAME',''];

  for (var i = 0; i < rows.length; i++) {
    var r  = rows[i];
    var a  = String(r[0]  || '').trim();
    var b  = r[1];
    var c  = String(r[2]  || '').trim();
    var e  = String(r[4]  || '').trim();
    var f  = String(r[5]  || '').replace('x','').trim();
    var m  = String(r[12] || '').trim();
    var n  = r[13];
    var p  = String(r[15] || '').trim();
    var q  = r[16];
    var sv = String(r[18] || '').trim();
    var tv = String(r[19] || '').trim();
    var uv = String(r[20] || '').trim();

    // Section header (— ARCHITECTURE —, — TOWNSHIP —, …) → starts a task-category group
    if (a.startsWith('—') && !a.startsWith('←')) {
      var gname = a.replace(/[—–-]/g, '').trim();
      if (gname && isNaN(parseFloat(gname))) { curGroup = {name: gname, tasks: []}; taskGroups.push(curGroup); }
    }

    if (a && SKIP_A.indexOf(a.toUpperCase()) === -1 && !a.startsWith('—') &&
        !a.startsWith('←') && !isNaN(parseFloat(b))) {
      stages.push({label:a, pts:parseFloat(b), category:c});
      if (curGroup) curGroup.tasks.push(a);
    }

    if (e && SKIP_E.indexOf(e.toUpperCase()) === -1 &&
        !e.startsWith('←') && !isNaN(parseFloat(f)))
      discs.push({label:e, multiplier:parseFloat(f)});

    if (m && SKIP_M.indexOf(m.toUpperCase()) === -1 &&
        !m.startsWith('←') && !isNaN(parseFloat(n)))
      visits.push({duration:m, pts:parseFloat(n)});

    if (p && SKIP_P.indexOf(p.toUpperCase()) === -1 &&
        !p.startsWith('←') && !isNaN(parseFloat(q))) {
      var pL = p.toLowerCase();
      // Scoring weights stored as decimals (0.35) — convert to %
      if      (pL.includes('points'))     sw.points     = parseFloat(q) <= 1 ? parseFloat(q)*100 : parseFloat(q);
      else if (pL.includes('on-time'))    sw.ontime     = parseFloat(q) <= 1 ? parseFloat(q)*100 : parseFloat(q);
      else if (pL.includes('dpr'))        sw.dpr        = parseFloat(q) <= 1 ? parseFloat(q)*100 : parseFloat(q);
      else if (pL.includes('attendance')) sw.attendance = parseFloat(q) <= 1 ? parseFloat(q)*100 : parseFloat(q);
      else if (pL.includes('quality'))    sw.quality    = parseFloat(q) <= 1 ? parseFloat(q)*100 : parseFloat(q);
      else if (pL.includes('internal'))   rp.internal   = parseFloat(q);
      else if (pL.includes('client'))     rp.client     = parseFloat(q);
    }

    if (sv && SKIP_S.indexOf(sv.toUpperCase()) === -1 &&
        !sv.startsWith('←') && tv) {
      leads.push({name:sv, email:tv, scope:uv || 'All projects'});
      Logger.log('Lead found: ' + sv + ' / ' + tv);
    }
  }

  // ── Payment stages (EPIC H) — CONFIG cols V(21)=Discipline, W(22)=Milestone ──
  // Under a "PAYMENT STAGES" marker. Tolerate blank spacer rows between
  // disciplines; skip the marker + the "Discipline"/"Milestone" header row.
  var paymentStages = {}, paymentDisciplines = [];
  for (var pj = 0; pj < rows.length; pj++) {
    var disc = String(rows[pj][21] || '').trim();   // col V
    var mile = String(rows[pj][22] || '').trim();   // col W
    if (!disc || !mile) continue;
    var dU = disc.toUpperCase();
    if (dU === 'PAYMENT STAGES' || dU === 'DISCIPLINE') continue;  // marker / header
    if (!paymentStages[disc]) { paymentStages[disc] = []; paymentDisciplines.push(disc); }
    paymentStages[disc].push(mile);
  }

  Logger.log('readConfig: found ' + leads.length + ' leads: ' + leads.map(function(l){return l.name;}).join(', '));
  return {stages:stages, disciplines:discs, visits:visits,
          leads:leads, scoringWeights:sw, revPenalties:rp, taskGroups:taskGroups,
          paymentStages:paymentStages, paymentDisciplines:paymentDisciplines};
}

// writeTaskLog and writeTaskLogHeaders removed — TASK_LOG tab is obsolete.
// All tasks (planned + unplanned) now written to TASK_ASSIGNMENTS.

// ════════════════════════════════════════════════════════════════
// DAILY SUMMARY
// Cols: A:Date B:Member C:E-mail D:Arrived on Time
//       E:Full List of Deliverables F:Anything Blocking G:Mood (1–5)
// ════════════════════════════════════════════════════════════════
function writeDailySummary(data) {
  var sheet = getOrCreate(SUMMARY_TAB, writeSummaryHeaders);
  // Time in HH:MM 24-hour format — the real filing moment (_filedAt) when the
  // report is for an earlier day (filed the next morning), marked "+1d".
  var ts    = data._filedAt ? new Date(data._filedAt) : (data['Timestamp'] ? new Date(data['Timestamp']) : new Date());
  var hh    = String(ts.getHours()).padStart(2,'0');
  var mm    = String(ts.getMinutes()).padStart(2,'0');
  var timeStr = hh + ':' + mm + (data._lateFiled ? ' (+1d)' : '');
  prependRow(sheet, [
    dateStr(data['Timestamp']),  // A Date
    timeStr,                      // B Time (HH:MM 24h)
    data['Member']            || '',  // C Member
    data['Member Email']      || '',  // D Email
    data['Arrived on Time']   || '',  // E Arrived on Time
    data['Deliverables List'] || '',  // F Deliverables
    data['Blockers']          || '',  // G Blockers
    data['Mood Score']        || '',  // H Mood
  ]);
}

function writeSummaryHeaders(s) {
  var h = ['Date','Time','Member','E-mail','Arrived on Time',
           'Full List of Deliverables','Anything Blocking','Mood (1–5)'];
  var r = s.getRange(1, 1, 1, h.length);
  r.setValues([h]);
  r.setBackground('#1F3A5F'); r.setFontColor('#FFFFFF');
  r.setFontWeight('bold'); r.setFontSize(10);
  s.setFrozenRows(1);
  [90,70,140,180,110,420,300,80]
    .forEach(function(w, i) { s.setColumnWidth(i+1, w); });
}

// ════════════════════════════════════════════════════════════════
// TASK ASSIGNMENTS — write from Task Assignment form
//
// TASK_ASSIGNMENTS cols (23 total — col P inserted for Actual Completion Date):
// A:TaskID B:ProjectID C:ProjectName D:AssignedTo E:Stage F:Discipline
// G:StageBasePts H:DiscMultiplier I:WeightedPoints J:AssignedDate K:Deadline
// L:Area M:DrawingName N:SelfStatus O:SelfStatusDate P:ActualCompletionDate
// Q:LeadApproved R:ApprovedBy S:ApprovalDate T:RevisionTag U:Notes
// V:AssignedBy W:Priority
// ════════════════════════════════════════════════════════════════
function assignTasks(data) {
  var sheet = getOrCreate(ASSIGN_TAB, writeAssignHeaders);
  var tasks = data.tasks || [];
  if (!tasks.length) return {status:'ok', written:0};
  var today = dateStr();
  var stalledSet = stalledProjectSet();
  var isStalled  = !!stalledSet[String(data.project||'').trim().toLowerCase()];

  // Write ALL rows in a single setValues call — far faster and atomic than
  // appendRow-per-task, which flushes each row and fails/drops rows on larger
  // bulk submissions. 27 cols wide (through the block-workflow columns).
  ensureCols(sheet, COL_PARK_REASON);
  var W = COL_PARK_REASON;   // 27
  var rows = tasks.map(function(t) {
    var tUnits    = parseFloat(t.units) || 1;
    var tWeighted = Math.round((t.basePts||0) * (data.multiplier||1) * tUnits * 10) / 10;
    var r = [];
    for (var c = 0; c < W; c++) r.push('');
    r[0]  = 'T-' + Utilities.getUuid().substring(0,8).toUpperCase(); // A TaskID
    r[1]  = data.projectId  || '';                 // B
    r[2]  = data.project    || '';                 // C
    r[3]  = data.assignedTo || '';                 // D
    r[4]  = t.taskType      || '';                 // E
    r[5]  = data.multiplier || 1;                  // F
    r[6]  = t.basePts       || 0;                  // G
    r[7]  = tUnits;                                // H
    r[8]  = tWeighted;                             // I
    r[9]  = data.dateAssigned || today;            // J
    r[10] = t.targetDate    || '';                 // K Deadline
    r[11] = t.description || t.area || '';          // L Description
    r[12] = t.drawing       || '';                 // M
    r[13] = 'Not Started';                         // N SelfStatus
    r[16] = 'Pending';                             // Q LeadApproved
    r[20] = t.notes         || '';                 // U
    r[21] = data.assignedBy || '';                 // V
    r[22] = t.priority      || 'Medium';           // W
    if (isStalled) {                               // auto-park on stalled projects
      r[13] = 'Parked';                            // N
      r[COL_BLK_PRIOR-1]  = 'Not Started';         // X
      r[COL_BLK_ORIGDL-1] = t.targetDate || '';    // Y
      r[10] = '';                                  // K no deadline while parked
      r[COL_BLK_DISPO-1]  = 'Parked (Stalled)';    // Z
      r[COL_PARK_REASON-1]= 'Project stalled — no client response'; // AA
    }
    return r;
  });
  sheet.getRange(sheet.getLastRow()+1, 1, rows.length, W).setValues(rows);
  if (!isStalled) notifyTaskAssigned(data.assignedTo, data.project, tasks);
  return {status:'ok', written:rows.length};
}

// Bulk task creation — one call covers multiple project+person blocks (Monday planning form).
// data.blocks = [{projectId,project,assignedTo,multiplier,tasks:[...]}, ...]
function bulkAssignTasks(data, authEmail) {
  var blocks = data.blocks || [];
  var total = 0, errors = [];
  var assignedBy = data.assignedBy || '';
  var dateAssigned = data.dateAssigned || dateStr();
  for (var i = 0; i < blocks.length; i++) {
    var block = blocks[i];
    block.assignedBy = assignedBy;
    block.dateAssigned = dateAssigned;
    var r = assignTasks(block);
    if (r && r.status === 'ok') total += r.written || 0;
    else errors.push(r && r.message ? r.message : 'error for '+(block.project||''));
  }
  return { status: errors.length ? 'partial' : 'ok', written: total, errors: errors };
}

function writeAssignHeaders(s) {
  var h = ['Task ID','Project ID','Project Name','Assigned To','Stage','Disc. Multiplier',
           'Stage Base Pts','Units','Weighted Points','Assigned Date','Deadline',
           'Description','Drawing Name','Self Status','Self Done Date','Actual Completion Date',
           'Lead Approved','Approved By','Approval Date','Revision Tag','Notes','Assigned by','Priority'];
  var r = s.getRange(1, 1, 1, h.length);
  r.setValues([h]);
  r.setBackground('#1F3A5F'); r.setFontColor('#FFFFFF');
  r.setFontWeight('bold'); r.setFontSize(10);
  s.setFrozenRows(1);
  [90,80,180,140,220,180,90,90,90,100,90,120,160,100,100,100,120,100,90,200,120,80]
    .forEach(function(w, i) { s.setColumnWidth(i+1, w); });
}

// ════════════════════════════════════════════════════════════════
// GET ALL TASKS — for dashboard
// ════════════════════════════════════════════════════════════════
// patch (optional): { taskId: { 1-based col: value } } applied to a COPY of
// those rows before anything is computed — getDprForEdit uses it to show the
// task list as it was before a DPR submission, without changing the sheet.
function getAllTasks(patch) {
  var sheet = db().getSheetByName(ASSIGN_TAB);
  if (!sheet) return {tasks:[]};
  var rows = sheet.getDataRange().getValues();
  if (patch) rows = rows.map(function(r, i){
    var p = i > 0 && patch[String(r[0]||'').trim()];
    if (!p) return r;
    var c2 = r.slice(); Object.keys(p).forEach(function(c){ c2[parseInt(c,10)-1] = p[c]; }); return c2;
  });
  var tasks = [], today = dateStr();

  // Build project → discipline text map from PROJECTS tab (col B=Name, col D=Discipline)
  var projSheet = db().getSheetByName(PROJECTS_TAB);
  var discMap = {};
  if (projSheet) {
    var pRows = projSheet.getDataRange().getValues();
    for (var pi = 1; pi < pRows.length; pi++) {
      var pn = String(pRows[pi][1]||'').trim();
      var pd = String(pRows[pi][3]||'').trim();
      if (pn) discMap[pn] = pd;
    }
  }

  // Auto-detect column structure based on header row
  // 22-col (old): LeadApproved=P(15) RevTag=S(18) Notes=T(19) AssignedBy=U(20) Priority=V(21)
  // 23-col (new): LeadApproved=Q(16) RevTag=T(19) Notes=U(20) AssignedBy=V(21) Priority=W(22)
  var headers = rows[0] ? rows[0].map(function(h){ return String(h||'').trim(); }) : [];
  var numCols = headers.length;
  var is23col = numCols >= 23 ||
    headers.indexOf('Actual Completion Date') > -1 ||
    (headers[15] && String(headers[15]).toLowerCase().includes('actual'));

  var COL_SELFSTATUS = 13;   // N — same in both
  var COL_TARGET     = 10;   // K — same in both
  var COL_AREA       = 11;   // L — same in both
  var COL_DRAWING    = 12;   // M — same in both
  var COL_STATUSDATE = 14;   // O — same in both (SelfStatusDate or SelfDoneDate)
  var COL_ACTUALDATE = is23col ? 15 : -1;  // P — only in 23-col
  var COL_LEADAPPR   = is23col ? 16 : 15;  // Q(16) new, P(15) old
  var COL_APPROVEDBY = is23col ? 17 : 16;  // R(17) new, Q(16) old
  var COL_REVTAG     = is23col ? 19 : 18;  // T(19) new, S(18) old
  var COL_NOTES      = is23col ? 20 : 19;  // U(20) new, T(19) old
  var COL_ASSIGNEDBY = is23col ? 21 : 20;  // V(21) new, U(20) old
  var COL_PRIORITY   = is23col ? 22 : 21;  // W(22) new, V(21) old

  for (var i = 1; i < rows.length; i++) {
    var r = rows[i];
    // Siddharth/Astha aren't scored team members — their items (e.g. Pending
    // Discussion) surface on approval.html instead, not the dashboard.
    if (DIRECTOR_NAMES[String(r[3]||'').trim()]) continue;
    var selfStatus   = String(r[COL_SELFSTATUS] || 'Not Started').trim();
    var leadApproved = String(r[COL_LEADAPPR]   || 'Pending').trim();
    var target       = cellDate(r[COL_TARGET]);
    var revTag       = String(r[COL_REVTAG] || '').trim();

    // Monday of current week — for completed task weekly filter
    var monOfWeek = cellDate(mondayOf(new Date()));

    var status = 'Upcoming';
    var blockDispo = String(r[COL_BLK_DISPO-1] || '').trim();   // Z disposition
    // Fallback: if SelfStatus column reads blank but the disposition column says Parked,
    // the sheet columns M/N may be swapped — treat as Parked to avoid showing in Upcoming
    if ((selfStatus === 'Not Started' || selfStatus === '') && blockDispo === 'Parked') {
      selfStatus = 'Parked';
    }
    if (selfStatus === 'Work Not Done') {
      status = 'Work Not Done';  // lead closed it off the assignee (reassigned) — penalty applies
    }
    else if (selfStatus === 'Reassigned') {
      status = 'Hidden';         // original row of an approved-block reassignment — drop it
    }
    else if (selfStatus === 'Parked') {
      status = 'Parked';         // lead parked it — no deadline, off the workload map
    }
    else if (selfStatus === 'Blocked') {
      status = 'Blocked';        // pending lead approval (or kept as a cancelled record)
    }
    else if (selfStatus === 'Done') {
      if      (leadApproved === 'Yes') {
        // Completed — only show if completed this week (Mon onwards).
        // When was it done? Prefer actual completion, then self-done date, then
        // approval date. If NONE is recorded, treat it as an old task (Hidden) —
        // never default to today, or every dateless approved task shows forever.
        // Some old rows have a non-ISO ActualCompletionDate (e.g. "Wed May 13" —
        // a stringified JS Date from a since-removed code path). String-compared
        // against "YYYY-MM-DD", that garbage sorts AFTER any real recent date
        // (letters > digits), so those tasks looked freshly completed forever.
        // Only trust a value that's actually YYYY-MM-DD; otherwise fall through.
        var validIso = function(s){ return /^\d{4}-\d{2}-\d{2}$/.test(s) ? s : ''; };
        var doneOn = validIso(COL_ACTUALDATE > -1 ? cellDate(r[COL_ACTUALDATE]) : '') ||
                     validIso(cellDate(r[COL_STATUSDATE])) ||
                     validIso(cellDate(r[is23col ? 18 : 17]));   // S — approval date
        status = (doneOn && doneOn >= monOfWeek) ? 'Completed' : 'Hidden';
      }
      else if (leadApproved === 'No')      status = 'Rejected';
      else                                  status = 'Approval Pending'; // Pending
    }
    else if (revTag && selfStatus !== 'Done') status = 'Revision Required';
    // Overdue wins over "In Progress" — a task the member marked Ongoing past
    // its deadline is still Delayed, not hidden as merely in-progress.
    else if (target && target < today)        status = 'Delayed';
    else if (selfStatus === 'In Progress')    status = 'Ongoing';

    if (status === 'Hidden') continue; // last week's completed tasks

    var proj = String(r[2] || '');
    tasks.push({
      row              : i+1,
      taskId           : String(r[0]  || ''),
      projectId        : String(r[1]  || ''),
      project          : proj,
      assignedTo       : String(r[3]  || ''),
      taskType         : String(r[4]  || ''),
      multiplier       : parseFloat(r[5]) || 1,       // F Disc. Multiplier (number)
      basePts          : parseFloat(r[6]) || 0,       // G Stage Base Pts
      units            : parseFloat(r[7]) || 1,       // H Units
      weightedPts      : parseFloat(r[8]) || 0,       // I Weighted Pts
      discipline       : discMap[proj]   || '',       // lookup from PROJECTS tab
      dateAssigned     : cellDate(r[9]),
      targetDate       : target,
      area             : String(r[COL_AREA]       || ''),
      drawing          : String(r[COL_DRAWING]    || ''),
      selfStatus       : selfStatus,
      selfStatusDate   : cellDate(r[COL_STATUSDATE]),
      actualCompletion : COL_ACTUALDATE > -1 ? cellDate(r[COL_ACTUALDATE]) : '',
      leadApproved     : leadApproved,
      approvedBy       : String(r[COL_APPROVEDBY] || ''),
      revisionTag      : revTag,
      notes            : String(r[COL_NOTES]      || ''),
      assignedBy       : String(r[COL_ASSIGNEDBY] || ''),
      priority         : String(r[COL_PRIORITY]   || 'Medium'),
      status           : status,
      approvalDate     : cellDate(r[is23col ? 18 : 17]),
      isRejected       : leadApproved === 'No',
      rejectionNote    : leadApproved === 'No' ? String(r[COL_NOTES]||'').trim() : '',
      blockDisposition : blockDispo,                  // ''|Pending|Cancelled|Parked|Parked (Stalled)|…
      parkReason       : String(r[COL_PARK_REASON-1] || ''),   // AA — why parked
      blockedDate      : (status === 'Blocked' || status === 'Parked') ? cellDate(r[COL_STATUSDATE]) : '',
      delayReason      : String(r[COL_DELAY_REASON-1] || ''),  // AB — captured once, frontend stops prompting once set
    });
  }
  return {tasks:tasks};
}

// ════════════════════════════════════════════════════════════════
// GET OPEN TASKS FOR MEMBER — for DPR form section 2
// Returns Upcoming + Ongoing + Delayed + Revision Required
// ════════════════════════════════════════════════════════════════
function getOpenTasksForMember(member, patch) {
  var resolved = resolveName(member);
  var all      = getAllTasks(patch);
  var allTasks = all.tasks || [];

  // Debug: log all unique assignees in the sheet
  var allAssignees = {};
  allTasks.forEach(function(t) {
    allAssignees[t.assignedTo] = (allAssignees[t.assignedTo]||0) + 1;
  });
  Logger.log('getOpenTasksForMember called: google="'+member+'" resolved="'+resolved+'"');
  Logger.log('Total tasks from getAllTasks: '+allTasks.length);

  // Show first few tasks with their assignedTo and status for debugging
  var sample = allTasks.slice(0,5).map(function(t){
    return t.assignedTo+'|'+t.status;
  });
  Logger.log('Sample tasks (assignedTo|status): '+JSON.stringify(sample));

  // Show tasks assigned to resolved name
  var myTasks = allTasks.filter(function(t){
    return String(t.assignedTo||'').split(',').map(function(a){return a.trim();}).indexOf(resolved) > -1;
  });
  Logger.log('Tasks with assignedTo="'+resolved+'": '+myTasks.length);
  var myStatuses = myTasks.map(function(t){ return t.status; });
  Logger.log('Their statuses: '+JSON.stringify(myStatuses));

  var yesterday3 = addDaysToStr(dateStr(), -1);
  var tasks = myTasks.filter(function(t) {
    if (['Upcoming','Ongoing','Delayed','Revision Required','Approval Pending'].indexOf(t.status) > -1) return true;
    // Show rejected tasks for last 24h only
    if (t.status === 'Rejected' && t.approvalDate && t.approvalDate >= yesterday3) return true;
    return false;
  });

  Logger.log('Open tasks after status filter: '+tasks.length);
  return {
    tasks: tasks,
    debug: {
      googleName   : member,
      resolvedName : resolved,
      totalTasks   : allTasks.length,
      myTasks      : myTasks.length,
      myStatuses   : myStatuses,
      matchedTasks : tasks.length,
      sampleAssignees: allTasks.slice(0,5).map(function(t){return t.assignedTo;}),
    }
  };
}

// Capture why an overdue task is late — keyed by taskId (unique) rather than
// the fuzzy member+project+type match used for status updates, so it works
// regardless of whether the status itself changed this submission. Written
// once; getAllTasks returns it back so the form stops prompting for it.
function submitDelayReason(data) {
  var sheet = db().getSheetByName(ASSIGN_TAB);
  if (!sheet) return {status:'error', message:'TASK_ASSIGNMENTS not found'};
  var taskId = String(data.taskId||'').trim();
  var reason = String(data.reason||'').trim();
  if (!taskId || !reason) return {status:'error', message:'Missing taskId or reason'};
  var rows = sheet.getDataRange().getValues();
  for (var i = 1; i < rows.length; i++) {
    if (String(rows[i][0]||'').trim() === taskId) {
      ensureCols(sheet, COL_DELAY_REASON);
      sheet.getRange(i+1, COL_DELAY_REASON).setValue(reason);
      return {status:'ok'};
    }
  }
  return {status:'error', message:'Task not found'};
}

// ════════════════════════════════════════════════════════════════
// UPDATE TASK STATUSES FROM DPR — 5-point match
// member + project + taskType + area + drawing
// TASK_ASSIGNMENTS: SelfStatus=N(14 1-idx), SelfDoneDate=O(15)
// ════════════════════════════════════════════════════════════════
// Returns {updated, errors} — one bad status entry (a stale row index, an
// unexpected value) used to throw and silently abort every status update
// still left in the batch, with the caller only logging it server-side and
// telling the client 'ok' regardless. Each entry is now isolated so one
// failure doesn't take the rest of the day's task updates down with it.
function updateTaskStatusesFromDPR(statuses, submissionDate) {
  var sheet = db().getSheetByName(ASSIGN_TAB);
  if (!sheet || !statuses || !statuses.length) return {updated:0, errors:[]};
  var rows = sheet.getDataRange().getValues();
  var now  = submissionDate || dateStr();
  var errors = [], updated = 0;

  statuses.forEach(function(a) {
   try {
    if (!a.taskType || !a.project || !a.member) return;
    var newStatus = '';
    if      (a.status === 'Done')    newStatus = 'Done';
    else if (a.status === 'Ongoing') newStatus = 'In Progress';
    else if (a.status === 'Blocked') newStatus = 'Blocked';
    // 'Not Started' (or unrecognized) leaves newStatus blank — a corrected
    // units/drawing/note can still be saved even when the status itself
    // hasn't changed: the assigned scope was wrong, not the progress.
    var hasCorrection = (a.units && a.units > 0) || (a.newDrawing && a.newDrawing.trim()) || (a.note && a.note.trim());
    if (!newStatus && !hasCorrection) return;

    // Match by Task ID when the page sends it (2026-10-15). Matching only on
    // member + project + type + description used to land on the WRONG row
    // whenever a project had several tasks of one type (repeated scheduled
    // visits with no description, say) — often an old hidden Reassigned /
    // Parked / already-Blocked row — so the task actually on screen never
    // changed: it kept reappearing in the DPR and its block never reached
    // the approval form. It also never matched a task assigned to two people
    // ("A, B"), since AssignedTo had to equal the name exactly.
    var wantId = String(a.taskId || '').trim();
    var isMine = function(cell){ return String(cell||'').split(',').map(function(x){ return x.trim(); }).indexOf(a.member) > -1; };
    for (var i = 1; i < rows.length; i++) {
      var rM = String(rows[i][3]  || '').trim(); // D AssignedTo
      var rP = String(rows[i][2]  || '').trim(); // C ProjectName
      var rT = String(rows[i][4]  || '').trim(); // E Stage
      var rA = String(rows[i][11] || '').trim(); // L Area
      var rD = String(rows[i][12] || '').trim(); // M DrawingName
      var rS = String(rows[i][13] || '').trim(); // N SelfStatus

      var match = wantId
        ? (String(rows[i][0]||'').trim() === wantId && isMine(rM) && rS !== 'Done')
        : (isMine(rM) && rP === a.project && rT === a.taskType &&
           (!a.area    || !rA || rA === a.area) &&
           (!a.drawing || !rD || rD === a.drawing) &&
           ['Done','Reassigned','Parked','Work Not Done','Blocked'].indexOf(rS) === -1 && rS.indexOf('Parked') !== 0);

      if (match) {
        var taskType = rT; // E
        dprUndoSnap(sheet, i+1);   // no-op unless a DPR submission is being applied

        // ── Corrections: the assigned scope was slightly off (unit count,
        // drawing/type) — editable independent of status, since catching
        // this shouldn't require re-marking progress. Units recompute
        // WeightedPts the same way assignment does (basePts × mult × units);
        // skipped for visit tasks, whose points come from hours × rate instead.
        if (a.units && a.units > 0 && !isVisitTask(taskType)) {
          var curUnits = parseFloat(rows[i][7]) || 1; // H
          if (Math.abs(a.units - curUnits) > 0.001) {
            var basePts     = parseFloat(rows[i][6]) || 0; // G
            var mult        = parseFloat(rows[i][5]) || 1; // F
            var newWeighted = Math.round(basePts * mult * a.units * 10) / 10;
            sheet.getRange(i+1, 8).setValue(a.units);     // H Units
            sheet.getRange(i+1, 9).setValue(newWeighted); // I WeightedPts
            Logger.log('Units corrected: '+a.member+' / '+a.taskType+' '+curUnits+' -> '+a.units+' ('+newWeighted+'pts)');
          }
        }
        if (a.newDrawing && a.newDrawing.trim() && a.newDrawing.trim() !== rD) {
          sheet.getRange(i+1, 13).setValue(a.newDrawing.trim()); // M DrawingName
          Logger.log('Drawing corrected: '+a.member+' / '+a.taskType+' -> '+a.newDrawing.trim());
        }

        // ── Block raised: snapshot prior state + log it (don't re-snapshot if already pending) ──
        if (newStatus === 'Blocked' && String(rows[i][COL_BLK_DISPO-1]||'').trim() !== 'Pending') {
          ensureCols(sheet, COL_BLK_DISPO);
          var priorStatus  = rS || 'Not Started';
          var origDeadline = cellDate(rows[i][10]); // K Deadline (keeps running until approved)
          sheet.getRange(i+1, COL_BLK_PRIOR ).setValue(priorStatus);
          sheet.getRange(i+1, COL_BLK_ORIGDL).setValue(origDeadline);
          sheet.getRange(i+1, COL_BLK_DISPO ).setValue('Pending');
          logBlockRaised(String(rows[i][0]||''), i+1, a.member, a.project, a.taskType, now, a.note||'', priorStatus, origDeadline);
          dprUndoBlock(String(rows[i][0]||''));
        }

        if (newStatus) {
          sheet.getRange(i+1, 14).setValue(newStatus); // N SelfStatus
          sheet.getRange(i+1, 15).setValue(now);       // O SelfStatusDate always

          if (newStatus === 'Done') {
            // P ActualCompletionDate
            var actualDate = a.actualCompletionDate || now;
            sheet.getRange(i+1, 16).setValue(actualDate);
            // Re-enter the approval queue (clears a prior rejection so redone work
            // returns to 'Approval Pending' instead of staying rejected)
            sheet.getRange(i+1, 17).setValue('Pending'); // Q LeadApproved

            // If visit/meeting task — overwrite WeightedPoints (col I) with hours-based pts
            if (isVisitTask(taskType) && a.visitHours) {
              var rowMult = parseFloat(rows[i][5]) || 1; // F — project multiplier stored at assignment
              var visitPts = calcVisitPts(taskType, a.visitHours, a.member, rowMult);
              if (visitPts > 0) {
                sheet.getRange(i+1, 9).setValue(visitPts);  // I WeightedPoints
                sheet.getRange(i+1, 7).setValue(a.visitHours); // G StageBasePts = hours
                Logger.log('Visit pts updated: ' + taskType + ' ' + a.visitHours + 'h = ' + visitPts + 'pts');
              }
            }
            // Hours it took to complete — visit tasks already have this via
            // visitHours (the same figure that drives their points); anything
            // else only has it if the assignee typed it in.
            var doneHoursTaken = (a.hoursTaken != null && a.hoursTaken !== '')
              ? a.hoursTaken
              : (isVisitTask(taskType) ? a.visitHours : null);
            writeHoursTaken(sheet, i+1, doneHoursTaken);
            stampSubmittedAt(sheet, i+1);
            // VISIT_PLANNER col H updates the moment this pre-scheduled
            // visit/meeting is marked Done via DPR, not when it's later
            // approved — same reasoning as createDoneTask/handleDPERSubmission.
            if (isVisitTask(taskType)) {
              try { updateVisitPlannerLastVisitDate(a.project, taskType, actualDate); } catch(vpErr) { Logger.log('VISIT_PLANNER col H update error (status): ' + vpErr); }
            }
          }
        }

        // Note
        if (a.note) {
          var existNote = String(sheet.getRange(i+1, 21).getValue() || '').trim(); // U Notes
          var newNote   = now + ': ' + a.note;
          sheet.getRange(i+1, 21).setValue(existNote ? existNote + ' | ' + newNote : newNote);
        }
        Logger.log('Task updated: ' + a.member + ' / ' + a.taskType + (newStatus ? (' -> ' + newStatus) : ' (correction only)'));
        updated++;
        break;
      }
    }
   } catch (err) {
     Logger.log('Status update error (' + a.member + ' / ' + a.taskType + '): ' + err);
     errors.push((a.taskType||'task') + ' — ' + (a.project||'') + ': ' + err);
   }
  });
  return {updated: updated, errors: errors};
}

// ════════════════════════════════════════════════════════════════
// GET PENDING TASKS — for approval form
// TASK_LOG cols: SubID(A=0) Date(B=1) Member(C=2) Project(D=3) Disc(E=4)
//   TaskType(F=5) Area(G=6) Drawing(H=7) Units(I=8) Pts(J=9)
//   LeadApproved(K=10) ApprovedBy(L=11) ReviewedOn(M=12) Notes(N=13)
// ════════════════════════════════════════════════════════════════
function getPendingTasks() {
  var tasks = [];

  // ── TASK_ASSIGNMENTS — only source: assigned tasks marked Done, not yet approved ──
  // TASK_LOG removed — obsolete. All tasks are now in TASK_ASSIGNMENTS.
  // and marked Done via DPR Section 2. Need separate approval.
  // TASK_ASSIGNMENTS cols (23 total after col P insertion):
  //   TaskID(A=0) ProjectID(B=1) Project(C=2) AssignedTo(D=3)
  //   Stage(E=4) Multiplier(F=5) BasePts(G=6) Units(H=7) WeightedPts(I=8)
  //   AssignedDate(J=9) Deadline(K=10) Area(L=11) Drawing(M=12)
  //   SelfStatus(N=13) SelfStatusDate(O=14) ActualCompletionDate(P=15)
  //   LeadApproved(Q=16) ApprovedBy(R=17) ApprovalDate(S=18)
  //   RevisionTag(T=19) Notes(U=20) AssignedBy(V=21) Priority(W=22)
  // (Discipline isn't stored per-row — F is the numeric discipline multiplier;
  // the display text comes from a PROJECTS-tab lookup, same as getAllTasks.)
  var discMap = {};
  var projSheet = db().getSheetByName(PROJECTS_TAB);
  if (projSheet) {
    var pRows = projSheet.getDataRange().getValues();
    for (var pi = 1; pi < pRows.length; pi++) {
      var pn = String(pRows[pi][1] || '').trim();
      var pd = String(pRows[pi][3] || '').trim();
      if (pn) discMap[pn] = pd;
    }
  }
  var asSheet = db().getSheetByName(ASSIGN_TAB);
  if (asSheet) {
    var asRows = asSheet.getDataRange().getValues();
    // Auto-detect column structure (same logic as getAllTasks)
    var asHeaders = asRows[0] ? asRows[0].map(function(h){ return String(h||'').trim(); }) : [];
    var asIs23 = asHeaders.length >= 23 || asHeaders.indexOf('Actual Completion Date') > -1;
    var AS_LEADAPPR = asIs23 ? 16 : 15; // Q(16) new, P(15) old
    var AS_ACTUALDT = asIs23 ? 15 : -1;
    var AS_REVTAG   = asIs23 ? 19 : 18;
    var AS_NOTES    = asIs23 ? 20 : 19;

    for (var j = 1; j < asRows.length; j++) {
      var selfStatus   = String(asRows[j][13]          || '').trim(); // N always
      var leadApproved = String(asRows[j][AS_LEADAPPR]  || '').trim();
      // Show all Done tasks not yet approved or rejected (blank or Pending)
      if (selfStatus !== 'Done') continue;
      if (leadApproved === 'Yes' || leadApproved === 'No') continue;
      var doneDate = (AS_ACTUALDT > -1 ? cellDate(asRows[j][AS_ACTUALDT]) : '') ||
                     cellDate(asRows[j][14]) || dateStr(); // P or O
      tasks.push({
        row          : j + 1,
        source       : 'TASK_ASSIGNMENTS',
        subId        : String(asRows[j][0]  || ''), // A TaskID
        date         : doneDate,
        member       : String(asRows[j][3]  || ''), // D AssignedTo
        project      : String(asRows[j][2]  || ''), // C Project
        discipline   : discMap[String(asRows[j][2] || '').trim()] || '', // PROJECTS-tab lookup
        taskType     : String(asRows[j][4]  || ''), // E Stage
        area         : String(asRows[j][11] || ''), // L Area
        drawing      : String(asRows[j][12] || ''), // M Drawing
        units        : parseFloat(asRows[j][7]) || 1, // H Units
        pts          : parseFloat(asRows[j][8]) || 0, // I WeightedPts
        hoursTaken   : asRows[j][COL_HOURS_TAKEN-1] != null ? (parseFloat(asRows[j][COL_HOURS_TAKEN-1]) || null) : null, // AC
        submittedAt  : String(asRows[j][COL_SUBMITTED_AT-1] || ''), // AD — real "marked Done" moment, never backdated
        taskAssignRow: j + 1,
        revisionTag  : String(asRows[j][AS_REVTAG] || ''),
        notes        : String(asRows[j][AS_NOTES]  || ''),
      });
    }
  }


  return {tasks: tasks};
}
// findTaskAssignRow removed — was only used by TASK_LOG approval path (now obsolete)

// ════════════════════════════════════════════════════════════════
// BLOCK WORKFLOW — a Blocked task is a request the lead approves/rejects.
// ════════════════════════════════════════════════════════════════
function logBlockRaised(taskId, assignRow, member, project, taskType, raisedDate, reason, priorStatus, origDeadline){
  var sheet = getOrCreate(BLOCK_LOG_TAB, writeBlockLogHeaders);
  prependRow(sheet, [ nextId(sheet,'BLK-'), taskId, assignRow, member, project, taskType,
    raisedDate, reason||'', priorStatus||'', origDeadline||'', 'Pending', '', '', '' ]);
}
function updateBlockLog(taskId, dispoLabel, reviewedBy, reviewDate, note){
  var sheet = db().getSheetByName(BLOCK_LOG_TAB);
  if (!sheet || sheet.getLastRow() < 2) return;
  var rows = sheet.getDataRange().getValues();
  for (var i = 1; i < rows.length; i++){   // most-recent pending row for this task (newest rows are on top)
    if (String(rows[i][1]||'') === taskId && String(rows[i][10]||'').trim() === 'Pending'){
      sheet.getRange(i+1,11).setValue(dispoLabel);
      sheet.getRange(i+1,12).setValue(reviewedBy||'');
      sheet.getRange(i+1,13).setValue(reviewDate||'');
      sheet.getRange(i+1,14).setValue(note||'');
      break;
    }
  }
}
// Tasks awaiting a lead's block decision — for the approval form
function getBlockRequests(){
  var sheet = db().getSheetByName(ASSIGN_TAB);
  if (!sheet || sheet.getLastRow() < 2) return {requests:[]};
  var rows = sheet.getDataRange().getValues();
  var out = [];
  for (var i = 1; i < rows.length; i++){
    if (String(rows[i][13]||'').trim() !== 'Blocked') continue;
    if (String(rows[i][COL_BLK_DISPO-1]||'').trim() !== 'Pending') continue;
    out.push({
      row:i+1, taskId:String(rows[i][0]||''), member:String(rows[i][3]||''),
      project:String(rows[i][2]||''), taskType:String(rows[i][4]||''),
      area:String(rows[i][11]||''), drawing:String(rows[i][12]||''),
      weightedPts:parseFloat(rows[i][8])||0,
      priorStatus:String(rows[i][COL_BLK_PRIOR-1]||''),
      origDeadline:cellDate(rows[i][COL_BLK_ORIGDL-1]),
      deadline:cellDate(rows[i][10]),
      raisedDate:cellDate(rows[i][14]),
      reason:latestNoteText(rows[i][20])
    });
  }
  return {requests:out};
}
// Lead disposition of a block: reschedule | park | cancel | reassign | reject
function disposeBlock(data){
  var sheet = db().getSheetByName(ASSIGN_TAB);
  if (!sheet) return {status:'error', message:'TASK_ASSIGNMENTS not found'};
  var row = rowForId(sheet, data.row, data.taskId);
  if (!row) return {status:'error', message:'task not found — reload the page'};
  ensureCols(sheet, COL_BLK_DISPO);
  var r = sheet.getRange(row,1,1,Math.max(sheet.getLastColumn(),COL_BLK_DISPO)).getValues()[0];
  var st = String(r[13]||'').trim(), dp = String(r[COL_BLK_DISPO-1]||'').trim();
  // Accept a pending block, OR a parked task being reassigned from the dashboard
  if (!((st === 'Blocked' && dp === 'Pending') || st === 'Parked'))
    return {status:'error', message:'not a pending block or parked task'};
  var dispo = String(data.disposition||'').trim();
  var reviewedBy = data.reviewedBy || '';
  var today = dateStr();
  var priorStatus  = String(r[COL_BLK_PRIOR-1]||'').trim() || 'In Progress';
  var origDeadline = cellDate(r[COL_BLK_ORIGDL-1]);
  var label, note = data.note || '';

  if (dispo === 'reschedule'){
    sheet.getRange(row,14).setValue(priorStatus);
    sheet.getRange(row,11).setValue(data.newDeadline || origDeadline);
    sheet.getRange(row,COL_BLK_DISPO).setValue('Rescheduled'); label='Rescheduled';
  } else if (dispo === 'park'){
    sheet.getRange(row,14).setValue('Parked');
    sheet.getRange(row,11).setValue('');                        // no deadline
    sheet.getRange(row,COL_BLK_DISPO).setValue('Parked'); label='Parked';
  } else if (dispo === 'cancel'){
    sheet.getRange(row,14).setValue('Blocked');                 // keep as record
    sheet.getRange(row,COL_BLK_DISPO).setValue('Cancelled'); label='Cancelled';
    closeApproval(sheet, row, 'cancelled');
  } else if (dispo === 'reassign'){
    if (!data.newAssignee) return {status:'error', message:'newAssignee required'};
    sheet.getRange(row,14).setValue('Reassigned');              // original released (no penalty)
    sheet.getRange(row,COL_BLK_DISPO).setValue('Reassigned'); label='Reassigned';
    closeApproval(sheet, row, 'reassigned');
    var n = r.slice(0,23);
    n[0]=nextId(sheet,'T-'); n[3]=data.newAssignee; n[9]=today;
    n[10]=data.newDeadline || origDeadline; n[13]='Not Started';
    n[14]=''; n[15]=''; n[16]='Pending'; n[17]=''; n[18]=''; n[19]='';
    n[20]='Reassigned from '+String(r[3]||'')+' (approved block)'; n[21]=reviewedBy+' (block reassign)';
    sheet.appendRow(n);
  } else if (dispo === 'reject'){
    sheet.getRange(row,14).setValue(priorStatus);
    sheet.getRange(row,11).setValue(origDeadline);              // original deadline stands
    sheet.getRange(row,COL_BLK_DISPO).setValue('Rejected'); label='Rejected';
  } else {
    return {status:'error', message:'unknown disposition: '+dispo};
  }
  if (note){
    var ex = String(sheet.getRange(row,21).getValue()||'').trim();
    sheet.getRange(row,21).setValue(ex ? ex+' | '+today+' (lead): '+note : today+' (lead): '+note);
  }
  updateBlockLog(String(r[0]||''), label, reviewedBy, today, note);
  try { CacheService.getScriptCache().remove('c_getBlockRequests'); } catch(e) {}
  return {status:'ok', disposition:label};
}
// Reliability penalty: rejected blocks this week, per member (−1 each)
// weekMon/weekSat: the report's week. It used to always use the CURRENT week,
// so viewing an older week's report applied whatever was rejected this week.
function rejectedBlocksThisWeek(name, weekMon, weekSat){
  var sheet = db().getSheetByName(BLOCK_LOG_TAB);
  if (!sheet || sheet.getLastRow() < 2) return 0;
  var mon = weekMon || dateStr(mondayOf(new Date()));
  var sun = new Date(mon + 'T00:00:00'); sun.setDate(sun.getDate()+6);
  var sunStr = weekSat ? addDaysToStr(weekSat, 1) : dateStr(sun);
  var rows = sheet.getDataRange().getValues(), c = 0;
  for (var i = 1; i < rows.length; i++){
    if (String(rows[i][3]||'').trim() !== name) continue;
    if (String(rows[i][10]||'').trim() !== 'Rejected') continue;
    var rd = dateStr(rows[i][12]);
    if (rd >= mon && rd <= sunStr) c++;
  }
  return c;
}
// Per-member block stats for a given week (for the weekly scorecard line).
// Counts only member-RAISED blocks (Pending → a real disposition); direct
// dashboard parks (logged as "Parked (Direct)") and stalled auto-parks are
// excluded so they don't inflate someone's "blocks raised".
function blockStatsForWeek(name, mon, sat){
  var out = {raised:0, approved:0, rejected:0, pending:0};
  var sheet = db().getSheetByName(BLOCK_LOG_TAB);
  if (!sheet || sheet.getLastRow() < 2) return out;
  var APPROVED = {'Rescheduled':1,'Reassigned':1,'Parked':1,'Cancelled':1};
  var rows = sheet.getDataRange().getValues();
  for (var i = 1; i < rows.length; i++){
    if (String(rows[i][3]||'').trim() !== name) continue;     // Member
    var rd = cellDate(rows[i][6]);                            // Raised Date
    if (!rd || rd < mon || rd > sat) continue;
    var dispo = String(rows[i][10]||'').trim();               // Disposition
    if (dispo === '' || dispo === 'Pending'){ out.raised++; out.pending++; }
    else if (dispo === 'Rejected'){ out.raised++; out.rejected++; }
    else if (APPROVED[dispo]){ out.raised++; out.approved++; }
    // else: "Parked (Direct)" / other non-member-raised audit rows → skip
  }
  return out;
}

// ════════════════════════════════════════════════════════════════
// EPIC I — Park / un-park a task directly from the dashboard (Siddharth only).
// Mirrors the approval-form park, but needs no prior Block. Snapshots the
// prior status + deadline (X/Y), sets status Parked (N) with no deadline (K),
// disposition Parked (Z) and a free-text reason (AA), and audits to BLOCK_LOG.
// ════════════════════════════════════════════════════════════════
function isDirector(email){ return !!DIRECTOR_EMAILS[String(email||'').toLowerCase()]; }

function parkTask(data, authEmail){
  if (!isDirector(authEmail)) return {status:'error', code:'forbidden', message:'Only Siddharth can park tasks.'};
  var sheet = db().getSheetByName(ASSIGN_TAB);
  if (!sheet) return {status:'error', message:'TASK_ASSIGNMENTS not found'};
  var row = rowForId(sheet, data.row, data.taskId);
  if (!row) return {status:'error', message:'task not found — reload the page'};
  ensureCols(sheet, COL_PARK_REASON);
  var r = sheet.getRange(row,1,1,Math.max(sheet.getLastColumn(),COL_PARK_REASON)).getValues()[0];
  var st = String(r[13]||'').trim();
  if (st === 'Parked') return {status:'ok', already:true};
  if (['Done','Reassigned','Work Not Done'].indexOf(st) > -1)
    return {status:'error', message:'cannot park a '+st.toLowerCase()+' task'};
  var today = dateStr();
  if (!String(r[COL_BLK_PRIOR-1]||'').trim()){
    sheet.getRange(row, COL_BLK_PRIOR ).setValue(st || 'In Progress');
    sheet.getRange(row, COL_BLK_ORIGDL).setValue(cellDate(r[10]) || '');
  }
  sheet.getRange(row,14).setValue('Parked');                       // N selfStatus
  sheet.getRange(row,11).setValue('');                             // K no deadline
  sheet.getRange(row,COL_BLK_DISPO).setValue('Parked');            // Z disposition
  sheet.getRange(row,COL_PARK_REASON).setValue(data.reason || ''); // AA reason
  var lg = getOrCreate(BLOCK_LOG_TAB, writeBlockLogHeaders);
  prependRow(lg, [ nextId(lg,'BLK-'), String(r[0]||''), row, String(r[3]||''),
    String(r[2]||''), String(r[4]||''), today, data.reason||'',
    String(r[COL_BLK_PRIOR-1]||st||''), cellDate(r[COL_BLK_ORIGDL-1])||'',
    'Parked (Direct)', data.by||authEmail, today, data.reason||'' ]);
  return {status:'ok'};
}

function unparkTask(data, authEmail){
  if (!isDirector(authEmail)) return {status:'error', code:'forbidden', message:'Only Siddharth can un-park tasks.'};
  var sheet = db().getSheetByName(ASSIGN_TAB);
  if (!sheet) return {status:'error', message:'TASK_ASSIGNMENTS not found'};
  var row = rowForId(sheet, data.row, data.taskId);
  if (!row) return {status:'error', message:'task not found — reload the page'};
  ensureCols(sheet, COL_PARK_REASON);
  var r = sheet.getRange(row,1,1,Math.max(sheet.getLastColumn(),COL_PARK_REASON)).getValues()[0];
  if (String(r[13]||'').trim() !== 'Parked') return {status:'error', message:'not parked'};
  var prior = String(r[COL_BLK_PRIOR-1]||'').trim() || 'In Progress';
  sheet.getRange(row,14).setValue(prior);                          // N restore
  sheet.getRange(row,11).setValue(cellDate(r[COL_BLK_ORIGDL-1])||''); // K restore deadline
  sheet.getRange(row,COL_BLK_DISPO).setValue('');                  // Z clear
  sheet.getRange(row,COL_PARK_REASON).setValue('');                // AA clear
  sheet.getRange(row,COL_BLK_PRIOR).setValue('');
  sheet.getRange(row,COL_BLK_ORIGDL).setValue('');
  return {status:'ok', restoredTo:prior};
}

// ════════════════════════════════════════════════════════════════
// EPIC J — "Stalled" project stage. Stalled = paused, no client response.
// Open tasks on a stalled project are auto-parked with disposition
// "Parked (Stalled)"; when the project un-stalls, only those revive.
// ════════════════════════════════════════════════════════════════
function stalledProjectSet(){
  var set = {};
  var pSheet = db().getSheetByName(PROJECTS_TAB);
  if (pSheet && pSheet.getLastRow() > 1){
    var pr = pSheet.getDataRange().getValues();
    for (var i=1;i<pr.length;i++){
      if (String(pr[i][2]||'').trim().toLowerCase() === 'stalled'){
        var nm = String(pr[i][1]||'').trim().toLowerCase();
        if (nm) set[nm] = 1;
      }
    }
  }
  return set;
}
// Park a just-appended task row if its project is currently stalled.
function parkRowIfStalled(sheet, projectName, stalledSet){
  if (!projectName) return false;
  var set = stalledSet || stalledProjectSet();
  if (!set[String(projectName).trim().toLowerCase()]) return false;
  var row = sheet.getLastRow();
  ensureCols(sheet, COL_PARK_REASON);
  var prior = String(sheet.getRange(row,14).getValue()||'').trim() || 'Not Started';
  if (prior === 'Parked') return false;
  sheet.getRange(row,COL_BLK_PRIOR ).setValue(prior);
  sheet.getRange(row,COL_BLK_ORIGDL).setValue(cellDate(sheet.getRange(row,11).getValue())||'');
  sheet.getRange(row,14).setValue('Parked');
  sheet.getRange(row,11).setValue('');
  sheet.getRange(row,COL_BLK_DISPO).setValue('Parked (Stalled)');
  sheet.getRange(row,COL_PARK_REASON).setValue('Project stalled — no client response');
  return true;
}
// Reconcile every task against the current stalled-project list (park new,
// revive un-stalled). Runs from the Monday trigger + callable on demand.
// 2026-09 fix: this writes to TASK_ASSIGNMENTS row-by-row and used to run
// completely unlocked -- including from onProjectsStageEdit, an installable
// trigger that fires on every real edit to PROJECTS' Stage column. On an
// active day that trigger can fire several times in under a minute (real
// usage, not a bug) -- each unlocked run racing whatever else happened to be
// mid-write to the SAME sheet (e.g. pushVisitTasks' own withLock'd appendRow
// calls) and silently discarding them, with neither side throwing an error.
// Confirmed live: pushVisitTasks reached its append line for a real new
// VISIT_PLANNER entry, "succeeded" with no exception, yet the row never
// existed on read-back -- exactly this class of silent clobber. Wrapping
// the whole reconcile in the SAME withLock used elsewhere for
// TASK_ASSIGNMENTS writes makes the two mutually exclusive instead of racing.
function reconcileStalledParks(){
  return withLock(reconcileStalledParksLocked);
}
function reconcileStalledParksLocked(){
  var sheet = db().getSheetByName(ASSIGN_TAB);
  if (!sheet || sheet.getLastRow() < 2) return {status:'ok', parked:0, unparked:0};
  ensureCols(sheet, COL_PARK_REASON);
  var stalled = stalledProjectSet();
  var rows = sheet.getDataRange().getValues();
  var parked=0, unparked=0;
  var closed = closeApprovalsSweep(sheet, rows);
  var SKIP = ['Done','Reassigned','Work Not Done'];
  for (var i=1;i<rows.length;i++){
    var r = rows[i];
    var proj  = String(r[2]||'').trim().toLowerCase();
    var st    = String(r[13]||'').trim();
    var dispo = String(r[COL_BLK_DISPO-1]||'').trim();
    var isStalled = !!stalled[proj];
    if (isStalled && st !== 'Parked' && SKIP.indexOf(st) === -1){
      if (!String(r[COL_BLK_PRIOR-1]||'').trim()){
        sheet.getRange(i+1,COL_BLK_PRIOR ).setValue(st || 'In Progress');
        sheet.getRange(i+1,COL_BLK_ORIGDL).setValue(cellDate(r[10])||'');
      }
      sheet.getRange(i+1,14).setValue('Parked');
      sheet.getRange(i+1,11).setValue('');
      sheet.getRange(i+1,COL_BLK_DISPO).setValue('Parked (Stalled)');
      sheet.getRange(i+1,COL_PARK_REASON).setValue('Project stalled — no client response');
      parked++;
    } else if (!isStalled && st === 'Parked' && dispo === 'Parked (Stalled)'){
      var prior = String(r[COL_BLK_PRIOR-1]||'').trim() || 'In Progress';
      sheet.getRange(i+1,14).setValue(prior);
      sheet.getRange(i+1,11).setValue(cellDate(r[COL_BLK_ORIGDL-1])||'');
      sheet.getRange(i+1,COL_BLK_DISPO).setValue('');
      sheet.getRange(i+1,COL_PARK_REASON).setValue('');
      sheet.getRange(i+1,COL_BLK_PRIOR).setValue('');
      sheet.getRange(i+1,COL_BLK_ORIGDL).setValue('');
      unparked++;
    }
  }
  return {status:'ok', parked:parked, unparked:unparked, closed:closed};
}

// Installable onEdit handler — fires the instant a PROJECTS stage cell (col C)
// is edited, so setting a project to "Stalled" auto-parks its tasks immediately
// (no wait for the Monday sync). Reconcile is idempotent; wrapped so an edit
// never fails. (This is a standalone script, so the trigger must be installed
// once via setupStalledTrigger() — a simple onEdit would not fire here.)
function onProjectsStageEdit(e){
  try {
    if (!e || !e.range) return;
    // TASK_ASSIGNMENTS: a status typed by hand (cancelled / reassigned) also
    // closes its approval. This trigger is the one installed on the sheet.
    if (e.range.getSheet().getName() === ASSIGN_TAB) {
      var c1 = e.range.getColumn(), c2 = c1 + e.range.getNumColumns() - 1;
      var hit = function(c){ return c1 <= c && c <= c2; };
      if (!hit(14) && !hit(21) && !hit(COL_BLK_DISPO)) return;   // N status, U notes, Z disposition
      withLock(function(){
        var sh = e.range.getSheet(), from = Math.max(2, e.range.getRow()), to = Math.min(sh.getLastRow(), e.range.getRow() + e.range.getNumRows() - 1);
        if (to >= from) closeApprovalsSweep(sh, sh.getRange(from, 1, to - from + 1, COL_BLK_DISPO).getValues(), from);
      });
      return;
    }
    if (e.range.getSheet().getName() !== PROJECTS_TAB) return;
    if (e.range.getColumn() !== 3) return;     // col C = Stage
    reconcileStalledParks();
  } catch (err) { /* never block the user's edit */ }
}
// Run ONCE from the Apps Script editor (select setupStalledTrigger → Run) to
// install the edit trigger. Removes any prior copy so it's safe to re-run.
function setupStalledTrigger(){
  ScriptApp.getProjectTriggers().forEach(function(t){
    if (t.getHandlerFunction() === 'onProjectsStageEdit') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('onProjectsStageEdit')
    .forSpreadsheet(SHEET_ID).onEdit().create();
  return 'onProjectsStageEdit trigger installed for PROJECTS edits.';
}

// ════════════════════════════════════════════════════════════════
// EPIC G — shared connection logger. DPR + DPER call this once to append
// client connections to CRM_LOG (same schema as the CRM form). The author
// is the signed-in DPR/DPER member. Visibility-only — does not score.
// ════════════════════════════════════════════════════════════════
function appendConnections(member, day, connections, subId){
  if (!member || !connections || !connections.length) return 0;
  var logSheet = getOrCreate(CRM_LOG_TAB, writeCrmLogHeaders);
  var n = 0;
  connections.forEach(function(c){
    if (!c || (!c.project && !c.type && !c.notes)) return;
    prependRow(logSheet, [ nextId(logSheet,'LOG-'), subId||'', day, member,
      'Client Connection', c.type||'', c.project||'', c.notes||'' ]);
    n++;
  });
  return n;
}
function logConnections(data){
  var conns = data.connections;
  if (typeof conns === 'string'){ try { conns = JSON.parse(conns); } catch(e){ conns = []; } }
  var n = appendConnections(data.member||'', dateStr(data.date||''), conns||[]);
  return {status:'ok', written:n};
}

// ════════════════════════════════════════════════════════════════
// Social Media Manager — daily log, filled alongside DPR (separate
// submission, not merged into DAILY_SUMMARY). Not yet wired into scoring —
// this is a content/activity log first; a points formula can be added once
// there's a few weeks of real data to calibrate against, same as every
// other role's scoring evolved after its capture existed first.
// SOCIAL_MEDIA_LOG cols: LogID · Date · Member · Email · Type
//   (Content|Documentation|Idea|Blocker) · Platform · Content Type ·
//   Project · Title/Caption · Link · Status · Notes
// ════════════════════════════════════════════════════════════════
var SOCIAL_MEDIA_TAB = 'SOCIAL_MEDIA_LOG';
function writeSocialMediaHeaders(sheet){
  var h = ['Log ID','Date','Member','Email','Type','Platform','Content Type',
           'Project','Title / Caption','Link','Status','Hours','Notes','Linked Task ID'];
  sheet.getRange(1,1,1,h.length).setValues([h]).setBackground('#1F3A5F').setFontColor('#FFF').setFontWeight('bold');
  sheet.setFrozenRows(1);
}

// Flat points per published content item -- deliberately NOT multiplied by
// the project's discipline multiplier (a Reel about a luxury project isn't
// worth more than one about a small commercial job, unlike design-stage
// task points). Only 'Published' content earns points; Scheduled/Draft stay
// visible-only in the log until she comes back and logs the published one.
var SM_CONTENT_PTS = { 'Reel':2.0, 'Video':2.5, 'Carousel':1.5, 'Blog':2.0, 'Post':1.0, 'Story':0.5 };

// Content items are never pre-assigned, so (unlike createDoneTask's design-
// task path) there's nothing to match against -- always a brand-new row,
// always sent for approval (LeadApproved 'Pending'), never auto-approved.
function logSocialMediaContentTask(member, project, contentType, pts, title, notes){
  var sheet = getOrCreate(ASSIGN_TAB, writeAssignHeaders);
  var today = dateStr();
  var newId = 'T-' + Utilities.getUuid().substring(0,8).toUpperCase();
  sheet.appendRow([
    newId, '', project || '', member, 'Social Media — ' + (contentType || 'Content'),
    1, pts, 1, pts,                          // F mult=1 (flat) · G basePts · H units=1 · I weightedPts
    today, today,                            // J AssignedDate · K Deadline
    title || '', '',                         // L Area(title/caption) · M Drawing
    'Done', today, today,                    // N SelfStatus · O SelfStatusDate · P ActualCompletionDate
    'Pending', '', '',                       // Q LeadApproved · R ApprovedBy · S ApprovalDate
    '',                                      // T RevisionTag
    notes || 'Unplanned task — Social Media content', // U Notes
    member, 'Medium',                        // V AssignedBy · W Priority
  ]);
  return { status:'ok', taskId:newId };
}

function submitSocialMediaLog(data){
  var sheet = getOrCreate(SOCIAL_MEDIA_TAB, writeSocialMediaHeaders);
  var member = data.member || '', email = data.email || '', day = dateStr(data.date||'');
  var n = 0;
  function parseArr(x){ if (typeof x === 'string'){ try { return JSON.parse(x)||[]; } catch(e){ return []; } } return x||[]; }

  parseArr(data.content).forEach(function(c){
    if (!c || (!c.platform && !c.title && !c.project)) return;
    var taskId = '';
    if (String(c.status||'').trim() === 'Published'){
      var pts = SM_CONTENT_PTS.hasOwnProperty(c.contentType) ? SM_CONTENT_PTS[c.contentType] : 1.0;
      var r = logSocialMediaContentTask(member, c.project||'', c.contentType||'', pts, c.title||'',
        'Unplanned task — Social Media: ' + (c.platform||'') + ' ' + (c.contentType||'') + (c.link ? ' — '+c.link : ''));
      taskId = r.taskId;
    }
    prependRow(sheet, [ nextId(sheet,'SM-'), day, member, email, 'Content',
      c.platform||'', c.contentType||'', c.project||'', c.title||'', c.link||'', c.status||'Published', '', '', taskId ]);
    n++;
  });

  parseArr(data.documentation).forEach(function(doc){
    if (!doc || (!doc.project && !doc.notes)) return;
    var hrs = parseFloat(doc.hours) || 0;
    var taskId = '';
    // Documentation shoots aren't scored on their own -- they're a site visit,
    // same hours x2/hr pipeline (calcVisitPts) as every other logged visit.
    if (hrs > 0){
      var r = createDoneTask({ member: member, project: doc.project||'', taskType: 'Site Visit',
        visitHours: hrs, date: day,
        notes: 'Unplanned task — Social Media documentation shoot' + (doc.shootType ? ' (' + doc.shootType + ')' : '') });
      taskId = r.taskId || '';
    }
    prependRow(sheet, [ nextId(sheet,'SM-'), day, member, email, 'Documentation',
      '', doc.shootType||'', doc.project||'', '', '', '', hrs||'', doc.notes||'', taskId ]);
    n++;
  });

  if (data.ideas && String(data.ideas).trim()){
    prependRow(sheet, [ nextId(sheet,'SM-'), day, member, email, 'Idea', '', '', '', '', '', '', '', String(data.ideas).trim(), '' ]);
    n++;
  }
  if (data.blockers && String(data.blockers).trim()){
    prependRow(sheet, [ nextId(sheet,'SM-'), day, member, email, 'Blocker', '', '', '', '', '', '', '', String(data.blockers).trim(), '' ]);
    n++;
  }
  return {status:'ok', written:n};
}
function getSocialMediaLog(member, fromStr, toStr){
  var sheet = db().getSheetByName(SOCIAL_MEDIA_TAB);
  if (!sheet || sheet.getLastRow() < 2) return {entries:[]};
  var rows = sheet.getDataRange().getValues(), out = [];
  for (var i=1;i<rows.length;i++){
    var d = cellDate(rows[i][1]);
    if (fromStr && d < fromStr) continue;
    if (toStr   && d > toStr)   continue;
    if (member && String(rows[i][2]||'').trim() !== member) continue;
    out.push({ logId:String(rows[i][0]||''), date:d, member:String(rows[i][2]||''),
      type:String(rows[i][4]||''), platform:String(rows[i][5]||''), contentType:String(rows[i][6]||''),
      project:String(rows[i][7]||''), title:String(rows[i][8]||''), link:String(rows[i][9]||''),
      status:String(rows[i][10]||''), hours:parseFloat(rows[i][11])||0, notes:String(rows[i][12]||''),
      taskId:String(rows[i][13]||'') });
  }
  return {entries:out};
}

// ════════════════════════════════════════════════════════════════
// EPIC H — billables raised on DPR → BILL_REQUESTS (Pending) → approval
// panel approves → 0-pt "Raise Bill" CRM task. No points / no SLA on that
// task (billing timing is outside CRM's control), so it is created with
// no deadline and 0 weighted pts → never counts as delayed or in output.
// ════════════════════════════════════════════════════════════════
function writeBillReqHeaders(sheet){
  var h = ['Request ID','Date','Raised By','Project','Discipline','Stage',
           'Status','Approved By','Approval Date','Task ID','Note','Bill ID'];
  sheet.getRange(1,1,1,h.length).setValues([h]).setBackground('#1F3A5F').setFontColor('#FFF').setFontWeight('bold');
  sheet.setFrozenRows(1);
}
function submitBillables(data){
  var bills = data.billables;
  if (typeof bills === 'string'){ try { bills = JSON.parse(bills); } catch(e){ bills = []; } }
  if (!bills || !bills.length) return {status:'ok', written:0};
  var sheet = getOrCreate(BILL_REQ_TAB, writeBillReqHeaders);
  var member = data.member || '', today = dateStr(data.date||''), n = 0;
  bills.forEach(function(b){
    if (!b || !b.project || !b.stage) return;
    sheet.appendRow([ nextId(sheet,'BR-'), today, member, b.project,
      b.discipline||'', b.stage, 'Pending', '', '', '', '' ]);
    n++;
  });
  return {status:'ok', written:n};
}
function getBillRequests(){
  var sheet = db().getSheetByName(BILL_REQ_TAB);
  if (!sheet || sheet.getLastRow() < 2) return {requests:[]};
  var rows = sheet.getDataRange().getValues(), out = [];
  for (var i=1;i<rows.length;i++){
    if (String(rows[i][6]||'').trim() !== 'Pending') continue;
    out.push({ row:i+1, reqId:String(rows[i][0]||''), date:cellDate(rows[i][1]),
      raisedBy:String(rows[i][2]||''), project:String(rows[i][3]||''),
      discipline:String(rows[i][4]||''), stage:String(rows[i][5]||'') });
  }
  return {requests:out};
}
function disposeBillRequest(data){
  var sheet = db().getSheetByName(BILL_REQ_TAB);
  if (!sheet) return {status:'error', message:'BILL_REQUESTS not found'};
  var row = parseInt(data.row,10);
  if (!row) return {status:'error', message:'no row'};
  var r = sheet.getRange(row,1,1,11).getValues()[0];
  if (String(r[6]||'').trim() !== 'Pending') return {status:'error', message:'already '+String(r[6]||'')};
  var today = dateStr(), action = String(data.disposition||'').trim();
  if (action === 'reject'){
    sheet.getRange(row,7).setValue('Rejected');
    sheet.getRange(row,8).setValue(data.reviewedBy||'');
    sheet.getRange(row,9).setValue(today);
    if (data.note) sheet.getRange(row,11).setValue(data.note);
    try { var bc1=CacheService.getScriptCache(); bc1.remove('c_getBillRequests'); bc1.remove('c_getBillRequestsWithBilling'); } catch(e) {}
    return {status:'ok', disposition:'Rejected'};
  }
  if (action === 'approve'){
    var aSheet = getOrCreate(ASSIGN_TAB, writeAssignHeaders);
    var taskId = 'T-' + Utilities.getUuid().substring(0,8).toUpperCase();
    var note = 'Raise bill — ' + String(r[4]||'') + ' · ' + String(r[5]||'');
    aSheet.appendRow([ taskId, '', String(r[3]||''), 'Aman Raghuwanshi', 'Raise Bill',
      1, 0, 1, 0, today, '', '', '', 'Not Started', '', '', 'Pending', '', '', '',
      note, (data.reviewedBy||'') + ' (bill approval)', 'Medium' ]);
    parkRowIfStalled(aSheet, String(r[3]||''));
    sheet.getRange(row,7).setValue('Approved');
    sheet.getRange(row,8).setValue(data.reviewedBy||'');
    sheet.getRange(row,9).setValue(today);
    sheet.getRange(row,10).setValue(taskId);
    try { var bc2=CacheService.getScriptCache(); bc2.remove('c_getBillRequests'); bc2.remove('c_getBillRequestsWithBilling'); bc2.remove('c_getPendingTasks'); } catch(e) {}
    return {status:'ok', disposition:'Approved', taskId:taskId};
  }
  return {status:'error', message:'unknown disposition: '+action};
}

// Col L (Bill ID) was added 2026-09 to an already-live sheet — make sure it
// exists (header + column) whether the tab was created before or after
// that change, so setting/reading col 12 never silently lands past the
// sheet's actual width or under a blank header.
function ensureBillReqBillIdCol(sheet){
  ensureCols(sheet, 12);
  if (!String(sheet.getRange(1,12).getValue()||'').trim()){
    sheet.getRange(1,12).setValue('Bill ID').setBackground('#1F3A5F').setFontColor('#FFF').setFontWeight('bold');
  }
}

// Approved-but-not-yet-raised requests, for CRM.html's "Fulfills request"
// picker when Aman raises a bill — lets writeBilling() link the two records
// exactly instead of the two tabs only ever sharing a project name.
function getApprovedBillRequests(){
  var sheet = db().getSheetByName(BILL_REQ_TAB);
  if (!sheet || sheet.getLastRow() < 2) return {requests:[]};
  ensureBillReqBillIdCol(sheet);
  var rows = sheet.getDataRange().getValues(), out = [];
  for (var i=1;i<rows.length;i++){
    if (String(rows[i][6]||'').trim() !== 'Approved') continue;
    if (String(rows[i][11]||'').trim()) continue; // already linked to a raised bill
    out.push({ reqId:String(rows[i][0]||''), project:String(rows[i][3]||''),
      discipline:String(rows[i][4]||''), stage:String(rows[i][5]||'') });
  }
  return {requests:out};
}

// Full lifecycle of every bill request — Pending/Approved/Rejected, and for
// ones that have been raised, the actual invoice/amount/payment status
// joined in from BILLING via the linked Bill ID. This is the combined view:
// "did the bill we approved actually get raised" in one place, manager-only.
function getBillRequestsWithBilling(){
  var s = db();
  var reqSheet = s.getSheetByName(BILL_REQ_TAB);
  if (!reqSheet || reqSheet.getLastRow() < 2) return {requests:[]};
  ensureBillReqBillIdCol(reqSheet);
  var billSheet = s.getSheetByName(BILLING_TAB);
  var billByI = {};
  if (billSheet && billSheet.getLastRow() >= 2){
    var bRows = billSheet.getDataRange().getValues();
    for (var bi=1; bi<bRows.length; bi++){
      billByI[String(bRows[bi][0]||'')] = { invoice:String(bRows[bi][1]||''),
        amount:parseFloat(bRows[bi][4])||0, received:parseFloat(bRows[bi][5])||0,
        status:String(bRows[bi][8]||'') };
    }
  }
  var rows = reqSheet.getDataRange().getValues(), out = [];
  for (var i=1;i<rows.length;i++){
    var reqId = String(rows[i][0]||'');
    if (!reqId) continue;
    var billId = String(rows[i][11]||'');
    out.push({
      row:i+1, reqId:reqId, date:cellDate(rows[i][1]), raisedBy:String(rows[i][2]||''),
      project:String(rows[i][3]||''), discipline:String(rows[i][4]||''), stage:String(rows[i][5]||''),
      status:String(rows[i][6]||''), approvedBy:String(rows[i][7]||''), approvalDate:cellDate(rows[i][8]),
      billId:billId, billing: billId ? (billByI[billId]||null) : null,
    });
  }
  out.sort(function(a,b){ return b.date.localeCompare(a.date); });
  return {requests:out};
}

// ════════════════════════════════════════════════════════════════
// EPIC K — Site Visit / Meeting Log → AI polish → lead approval → cumulative client PDF
// ════════════════════════════════════════════════════════════════
function writeMeetingLogHeaders(sheet){
  var h=['Log ID','Date','Time','Type','Project','Logged By','Team Attendees','Client Attendees',
         'Purpose','Body (raw)','Body (polished)','Duration (hrs)','Drive Folder','Photo IDs',
         'Video Links','Status','Approved By','Approval Date','What Changed','Report PDF ID',
         'Frozen Snapshot','Lead Reviewed','End Time','Submitted By (email)','Client Submit ID'];
  sheet.getRange(1,1,1,h.length).setValues([h]).setBackground('#1F3A5F').setFontColor('#FFF').setFontWeight('bold');
  sheet.setFrozenRows(1);
}
// Cols X/Y added 2026-09 on an existing sheet — label them if missing.
function ensureMeetingLogExtraHeaders(sheet){
  try {
    ensureCols(sheet, 25);
    var hv = sheet.getRange(1, 24, 1, 2).getValues()[0];
    if (!hv[0]) sheet.getRange(1, 24).setValue('Submitted By (email)');
    if (!hv[1]) sheet.getRange(1, 25).setValue('Client Submit ID');
  } catch (e) {}
}
function findMeetingLogBySubmitId(sheet, submitId){
  if (!submitId || sheet.getLastRow() < 2 || sheet.getLastColumn() < 25) return '';
  var ids = sheet.getRange(2, 1, sheet.getLastRow()-1, 1).getValues();
  var keys = sheet.getRange(2, 25, sheet.getLastRow()-1, 1).getValues();
  for (var i = 0; i < keys.length; i++) if (String(keys[i][0]||'').trim() === submitId) return String(ids[i][0]||'');
  return '';
}
// Same response shape submitMeetingLog returns, rebuilt from the saved row —
// used when a retried submit turns out to be a duplicate of one already saved.
function meetingLogSubmitResult(logId, duplicate){
  var ed = getMeetingLogForEdit(logId);
  if (ed.status !== 'ok') return { status:'ok', logId:logId, duplicate:!!duplicate, bodyPolished:'', items:[] };
  return { status:'ok', logId:logId, duplicate:!!duplicate, polished:true, bodyPolished: ed.body,
    items: (ed.items||[]).map(function(it){ return { id:it.id, cat:it.cat, owner:it.owner, text:it.text }; }) };
}
// Verified sign-in email → the person's name as used in "Logged By".
// Directors aren't guaranteed a TEAM-tab row, hence the fallback map.
var DIRECTOR_NAME_BY_EMAIL = { 'sidinani14@gmail.com':'Siddharth Inani', 'siddharth@ideaform.in':'Siddharth Inani',
  'astha@ideaform.in':'Astha Inani', 'astha.uch@gmail.com':'Astha Inani' };
function memberNameForAuth(authEmail){
  var e = String(authEmail||'').trim().toLowerCase();
  if (!e) return '';
  return nameForEmail(e) || DIRECTOR_NAME_BY_EMAIL[e] || ((getFreelancers()[e]||{}).name) || '';
}
// Who may view/edit/finalize a meeting log: managers (Logs Manager), the person
// who actually submitted it (col X, from the verified token), or — for logs
// saved before col X existed — the person named in Logged By, resolved from the
// verified sign-in, never from anything the browser sends.
function canEditMeetingLog(row, authEmail){
  if (isManager(authEmail)) return true;
  var e = String(authEmail||'').trim().toLowerCase();
  if (!e) return false;
  if (String(row[23]||'').trim().toLowerCase() === e) return true;
  var me = memberNameForAuth(e);
  return !!me && String(row[5]||'').trim().toLowerCase() === me.toLowerCase();
}

// Cross-check a logged visit/meeting's date+time against what the same
// person filed in their own DPR/DPER/CRM Field Work Today for that project
// (FIELD_WORK: A FW-ID B Date C Member D Email E Type F Project G Start
// H End). 2026-08: lets a reviewer catch a mismatched date or time between
// the two independent records before approving. Tolerance is generous
// (45 min) since these are two different people typing free-hand into two
// different forms about the same real event, not a system copying itself.
var VISIT_TIMING_TOLERANCE_MIN = 45;
function checkVisitTimingMatch(member, project, date, time, endTime){
  if (!member || !project || !date) return {checked:false};
  var sheet = db().getSheetByName(FIELD_WORK_TAB);
  if (!sheet || sheet.getLastRow() < 2) return {checked:true, matched:false, reason:'No Field Work entry found for this member/project/date'};
  var rows = sheet.getDataRange().getValues();
  var toMin = function(hhmm){ var m=/^(\d{1,2}):(\d{2})/.exec(String(hhmm||'')); return m ? (parseInt(m[1],10)*60+parseInt(m[2],10)) : null; };
  var best = null;
  for (var i=1;i<rows.length;i++){
    var fwDate = cellDate(rows[i][1]);
    var fwMember = String(rows[i][2]||'').trim();
    var fwProject = String(rows[i][5]||'').trim();
    if (fwDate !== date || fwMember !== member || fwProject.toLowerCase() !== project.toLowerCase()) continue;
    best = { start:cellTime(rows[i][6]), end:cellTime(rows[i][7]) };
    break; // first match is enough — flag hunts for ANY corroborating entry, not the best one
  }
  if (!best) return {checked:true, matched:false, reason:'No Field Work entry found for '+member+' / '+project+' on '+date};
  var logStart = toMin(time), logEnd = toMin(endTime);
  var fwStart  = toMin(best.start), fwEnd = toMin(best.end);
  var diffs = [];
  if (logStart != null && fwStart != null && Math.abs(logStart-fwStart) > VISIT_TIMING_TOLERANCE_MIN) diffs.push('start '+time+' vs Field Work '+best.start);
  if (logEnd   != null && fwEnd   != null && Math.abs(logEnd-fwEnd)     > VISIT_TIMING_TOLERANCE_MIN) diffs.push('end '+endTime+' vs Field Work '+best.end);
  if (diffs.length) return {checked:true, matched:false, reason:'Timing differs — '+diffs.join('; '), fieldWorkStart:best.start, fieldWorkEnd:best.end};
  return {checked:true, matched:true, fieldWorkStart:best.start, fieldWorkEnd:best.end};
}
function writeDecisionLogHeaders(sheet){
  sheet.getRange(1,1,1,DECISION_LOG_HEADERS.length).setValues([DECISION_LOG_HEADERS])
    .setBackground('#1F3A5F').setFontColor('#FFF').setFontWeight('bold');
  sheet.setFrozenRows(1);
}
function migrateDecisionLogColumns(sheet){
  if (!sheet) return;
  var lastCol = sheet.getLastColumn();
  if (lastCol >= DECISION_LOG_HEADERS.length) return;
  var have = lastCol > 0
    ? sheet.getRange(1,1,1,lastCol).getValues()[0].map(function(x){ return String(x||'').trim(); })
    : [];
  for (var c = 0; c < DECISION_LOG_HEADERS.length; c++) {
    if (have[c] !== DECISION_LOG_HEADERS[c]) {
      sheet.getRange(1, c+1).setValue(DECISION_LOG_HEADERS[c])
        .setBackground('#1F3A5F').setFontColor('#FFFFFF').setFontWeight('bold');
    }
  }
}

// AI polish via Claude Haiku 4.5. Returns {body, items:{id:text}, whatChanged} or null
// (null → caller falls back to the raw text). Key in Script Properties; never in code.
function aiPolishLog(payload){
  var key = PropertiesService.getScriptProperties().getProperty('ANTHROPIC_API_KEY');
  if (!key) return null;
  var sys = "You are an editor for Ideaform Design Studio (architecture & interiors). Rewrite the provided "
    + "site-visit / meeting notes into clear, professional, courteous, client-ready English. ONLY improve tone, "
    + "grammar, clarity and structure. NEVER add, remove or change facts, numbers, measurements, names, dates, "
    + "deadlines or technical content. Format the minutes/observations as concise discrete POINTS — one point per "
    + "line, separated by a single newline, with NO leading numbers or bullets (the report numbers them). Keep it "
    + "concise. Return STRICT JSON only — no prose, no markdown fences.";
  var items = payload.items || [];
  var userText = 'Return JSON exactly in this shape: '
    + '{"body":"<polished minutes/observations as separate points, ONE per line, no numbering or bullets>","items":{"<id>":"<polished item text>"},'
    + '"whatChanged":"<one or two neutral sentences on how decisions changed versus the earlier open items below, or an empty string>"}.'
    + '\n\nNOTES:\n' + (payload.body || '(none)')
    + '\n\nACTION ITEMS (id: text):\n' + items.map(function(it){ return it.id+': '+it.text; }).join('\n')
    + (payload.prevContext ? '\n\nEARLIER OPEN DECISIONS (context for whatChanged only — do not rewrite these):\n'+payload.prevContext : '');
  try {
    var resp = UrlFetchApp.fetch('https://api.anthropic.com/v1/messages', {
      method:'post', contentType:'application/json', muteHttpExceptions:true,
      headers:{ 'x-api-key':key, 'anthropic-version':'2023-06-01' },
      payload: JSON.stringify({ model:'claude-haiku-4-5', max_tokens:1500, system:sys,
                                messages:[{ role:'user', content:userText }] })
    });
    if (resp.getResponseCode() !== 200){ Logger.log('aiPolish HTTP '+resp.getResponseCode()+': '+resp.getContentText().substring(0,200)); return null; }
    var d = JSON.parse(resp.getContentText());
    if (d.stop_reason === 'refusal') return null;
    var txt=''; (d.content||[]).forEach(function(b){ if(b.type==='text') txt+=b.text; });
    var m = txt.match(/\{[\s\S]*\}/); if(!m) return null;
    return JSON.parse(m[0]);
  } catch(e){ Logger.log('aiPolish error: '+e); return null; }
}

// Drive: per-project / per-date folder under "IDS Logs". Cached by ID for
// 30 min -- a single log's photos are uploaded one call per photo (see
// uploadMeetingPhoto), and every call resolves the SAME project+date folder,
// so without this every extra photo paid for the full 3-level Drive
// name-search again (root -> project -> date, up to 3 real Drive round
// trips each) even though nothing about the folder had changed. Confirmed
// live: a single-photo upload was taking ~12s end to end from this alone,
// on top of whatever the account's own quota throttling adds (2026-09,
// see the "access denied"/quota notes elsewhere in this file) -- more than
// enough for a real multi-photo site-visit log on a shaky site connection
// to time out or drop mid-upload, reported as photos failing to upload/edit.
function meetingDriveFolder(project, day){
  var cache = CacheService.getScriptCache();
  var key = 'mdf_' + Utilities.base64EncodeWebSafe(Utilities.computeDigest(
    Utilities.DigestAlgorithm.MD5, (project||'Unfiled')+'|'+(day||dateStr())));
  var cachedId = cache.get(key);
  if (cachedId) {
    try { return DriveApp.getFolderById(cachedId); }
    catch (e) { /* folder deleted/moved since caching -- fall through and re-resolve */ }
  }
  var root, it = DriveApp.getFoldersByName(LOGS_ROOT_FOLDER);
  root = it.hasNext() ? it.next() : DriveApp.createFolder(LOGS_ROOT_FOLDER);
  function child(parent, name){ var c=parent.getFoldersByName(name); return c.hasNext()?c.next():parent.createFolder(name); }
  var folder = child(child(root, project||'Unfiled'), day||dateStr());
  try { cache.put(key, folder.getId(), 1800); } catch (e) {} // best-effort; a cache failure just means no speedup, not a broken upload
  return folder;
}
// Upload one base64 image to the visit's Drive folder. Called once per photo.
function uploadMeetingPhoto(data){
  try {
    // Server-side twin of meetlog.html's checks: images only, ≤ ~6MB. The page
    // already filters, but a PDF/video slipping through used to land in Drive
    // and then break the PDF report's inline <img>.
    var mime = String(data.mime||'image/jpeg').toLowerCase();
    if (mime.indexOf('image/') !== 0) return { status:'error', message:'Only image files can be uploaded as photos.' };
    var b64 = String(data.dataUrl||'').replace(/^data:[^,]*,/,'');
    if (!b64) return { status:'error', message:'Empty photo.' };
    if (b64.length * 3 / 4 > 6.5 * 1024 * 1024) return { status:'error', message:'Photo is larger than 6 MB.' };
    var folder = meetingDriveFolder(data.project||'', dateStr(data.date||''));
    var blob = Utilities.newBlob(Utilities.base64Decode(b64), mime, data.name||('photo-'+Date.now()+'.jpg'));
    var f = folder.createFile(blob);
    return { status:'ok', fileId:f.getId(), folderId:folder.getId() };
  } catch(e){ return { status:'error', message:String(e) }; }
}

// Main submission. Writes MEETING_LOG (raw + AI-polished), DECISION_LOG items, creates
// IDS-team tasks, registers a CRM_LOG connection, leaves it "Pending" lead approval.
function submitMeetingLog(data, authEmail){
  var s = db();
  var logSheet = getOrCreate(MEETING_LOG_TAB, writeMeetingLogHeaders);
  var decSheet = getOrCreate(DECISION_LOG_TAB, writeDecisionLogHeaders);
  ensureMeetingLogExtraHeaders(logSheet);
  var day = dateStr(data.date || '');
  var project = String(data.project || '').trim();
  var loggedBy = String(data.loggedBy || '').trim();
  var type = (data.type === 'Site Visit') ? 'Site Visit' : 'Meeting';
  // Idempotency: the page sends one clientSubmitId per form. A retry after a
  // network error (the write landed but the response never made it back --
  // plausible given the multi-second AI polish below) used to create a second
  // copy of the same log; now it just gets the first one back.
  var clientSubmitId = String(data.clientSubmitId || '').trim();
  var dupId = clientSubmitId ? findMeetingLogBySubmitId(logSheet, clientSubmitId) : '';
  if (dupId) return meetingLogSubmitResult(dupId, true);

  // Action plans: data.actions = {Client:[{owner,text,deadline}], IDS:[...], Contractor:[...], Other:[...]}
  var actions = data.actions || {};
  var flat = [];   // {cat, owner, text, deadline, itemId}
  ['Client','IDS','Contractor','Other'].forEach(function(cat){
    (actions[cat]||[]).forEach(function(it){
      var t = String(it.text||'').trim(); if(!t) return;
      // Unique per item — nextId() would return the SAME id for each (rows aren't
      // appended until later), which collapsed every action item to one text.
      flat.push({ cat:cat, owner:String(it.owner||'').trim(), text:t, deadline:String(it.deadline||'').trim(),
                  itemId: 'DEC-'+Utilities.getUuid().substring(0,8).toUpperCase() });
    });
  });

  // AI polish (raw kept; polished used for the client report). Falls back to raw if no key / failure.
  var bodyRaw = String(data.body || '').trim();
  var prev = openDecisionsText(project);
  var polished = aiPolishLog({ body:bodyRaw, items:flat.map(function(f){return {id:f.itemId, text:f.text};}), prevContext:prev });
  var bodyPolished = (polished && polished.body) ? polished.body : bodyRaw;
  var whatChanged  = (polished && polished.whatChanged) ? polished.whatChanged : '';
  if (polished && polished.items){ flat.forEach(function(f){ if(polished.items[f.itemId]) f.textPolished = polished.items[f.itemId]; }); }

  // Photos already uploaded via uploadMeetingPhoto → data.photoIds; folder id passed through
  var photoIds = (data.photoIds||[]).join(',');
  var folderId = data.folderId || '';
  var videoLinks = (data.videoLinks||[]).join(' | ');

  // The log ID used to be picked at the very top of this function and only
  // written here, after the multi-second AI polish above, with no lock -- two
  // people submitting at the same time both got the same "next" ML- number,
  // and every later lookup by logId (edit/finalize/delete) only ever found the
  // first of them. ID assignment + every write that references it now happens
  // in one locked block, after the slow external call.
  var logId;
  var dupInLock = withLock(function(){
    // Live-tested 2026-09-29: two concurrent submits of the same form BOTH got
    // past the sheet-based checks below and wrote two rows with the same
    // ML-id — the second execution's sheet read didn't reflect the first's
    // just-flushed row. So the lock also keeps its own record, in
    // Cache/Properties (consistent across executions), of submit keys and
    // the last id handed out; the sheet scan stays as the long-term fallback.
    var sc = CacheService.getScriptCache(), props = PropertiesService.getScriptProperties();
    if (clientSubmitId) {
      var k = sc.get('mlsub_'+clientSubmitId); if (k) return k;
      var d2 = findMeetingLogBySubmitId(logSheet, clientSubmitId); if (d2) return d2;
    }
    logId = nextId(logSheet, 'ML-');
    var n = parseInt(logId.replace('ML-',''),10) || 0, lastN = parseInt(props.getProperty('ML_LAST_ID_NUM')||'0',10) || 0;
    if (n <= lastN) { n = lastN + 1; logId = 'ML-' + String(n).padStart(3,'0'); }
    props.setProperty('ML_LAST_ID_NUM', String(n));
  prependRow(logSheet, [ logId, day, String(data.time||''), type, project, loggedBy,
    (data.teamAttendees||[]).join(', '), String(data.clientAttendees||''),
    (data.purpose||[]).join(', '), bodyRaw, bodyPolished, String(data.duration||''),
    folderId, photoIds, videoLinks, 'Draft', '', '', whatChanged, '', '', '',
    String(data.endTime||''),
    String(authEmail||'').toLowerCase(),   // X — submitter's verified email (ownership)
    clientSubmitId ]);                      // Y — idempotency key
  if (clientSubmitId) sc.put('mlsub_'+clientSubmitId, logId, 21600);   // only once the row exists

  // Decision items → DECISION_LOG (store polished text where available); IDS items → tasks
  var aSheet = getOrCreate(ASSIGN_TAB, writeAssignHeaders);
  migrateDecisionLogColumns(decSheet);
  flat.forEach(function(f){
    var autoTaskId = '';
    if (f.cat === 'IDS' && f.owner && !data.skipTasks){
      var assignee = resolveAssignee(f.owner, project) || f.owner;
      autoTaskId = 'T-'+Utilities.getUuid().substring(0,8).toUpperCase();
      aSheet.appendRow([ autoTaskId, '', project, assignee, 'MoM Action', 1, 1, 1, 1, day,
        f.deadline || addDaysToStr(day,3),
        f.textPolished||f.text,                    // L Description (action item text)
        '', 'Not Started', '', '', 'Pending', '', '', '',
        '[From '+type+' '+day+']' + (f.deadline ? '' : ' [auto deadline]'),   // U Notes (source metadata; auto = not counted for reliability)
        loggedBy+' (MoM)', 'Medium' ]);
      parkRowIfStalled(aSheet, project);
    }
    prependRow(decSheet, [ f.itemId, logId, project, day, f.cat, f.owner, f.textPolished||f.text, f.deadline, 'Open', autoTaskId ]);
  });

  // Register as a client connection so it shows on the projects dashboard
  appendConnections(loggedBy, day, [{ project:project, type:type, notes:'Logged '+type+(data.clientAttendees?(' with '+data.clientAttendees):'') }], logId);
    return '';
  });
  if (dupInLock) return meetingLogSubmitResult(dupInLock, true);

  // VISIT_PLANNER col H updates the moment this log is submitted -- meetlog.html
  // is a third real path a site visit/meeting gets recorded through (alongside
  // DPR Field Work and DPER), and unlike those two it doesn't even create a
  // Done visit-type task for the visit itself (only IDS-owned action items
  // become tasks) -- so without this hook, a meeting logged only here never
  // touched col H at all, silently, no matter what.
  try { updateVisitPlannerLastVisitDate(project, type, day); } catch(vpErr) { Logger.log('VISIT_PLANNER col H update error (meetlog): ' + vpErr); }

  // Return the AI-polished content so the author can review/edit it before the
  // shareable PDF is generated (Option A — review-then-generate).
  return { status:'ok', logId:logId, polished: !!polished, bodyPolished: bodyPolished,
    items: flat.map(function(f){ return { id:f.itemId, cat:f.cat, owner:f.owner, text:(f.textPolished||f.text) }; }) };
}

// Finalize an entry after the author has reviewed/edited the polished text:
// apply edits, freeze the immutable snapshot, mark Final, regenerate the
// cumulative PDF, and return its link so the team can share immediately.
// The cumulative PDF is rebuilt from EVERY finalized entry for the project
// (all past text + all embedded photos) on every finalize/approve/delete —
// as a project accumulates logs and photos over time this HTML can get large
// enough that Utilities.Blob.getAs('application/pdf') throws (a known Apps
// Script limit, not something we control). Wrapped so that failure never
// blocks the actual finalize/approve/delete — the log itself still saves —
// it just comes back without a fresh PDF, with the real error logged.
function safeGenerateProjectReportPDF(project, callerEmail){
  try {
    return generateProjectReportPDF(project, callerEmail);
  } catch(err) {
    Logger.log('PDF generation failed for project "' + project + '": ' + err);
    return { fileId:null, url:null, error: String(err) };
  }
}

function finalizeMeetingLog(data, authEmail){
  var s = db();
  var logSheet = s.getSheetByName(MEETING_LOG_TAB);
  var decSheet = s.getSheetByName(DECISION_LOG_TAB);
  if (!logSheet) return {status:'error', message:'MEETING_LOG not found'};
  var logId = String(data.logId||'').trim();
  if (!logId) return {status:'error', message:'no logId'};
  var rows = logSheet.getDataRange().getValues(), rIdx=-1;
  for (var i=1;i<rows.length;i++){ if(String(rows[i][0]||'')===logId){ rIdx=i; break; } }
  if (rIdx<0) return {status:'error', message:'log not found'};
  // A deleted log used to be silently resurrected to 'Final' (and back into
  // the client PDF) by any finalize call — e.g. a second tab still sitting on
  // the review screen. Restore it from Logs Manager first instead.
  if (String(rows[rIdx][15]||'').trim() === 'Deleted')
    return {status:'error', message:'This log was deleted. Restore it from Logs Manager before editing it.'};
  // Had no ownership check at all: any signed-in user could rewrite any log by ID.
  if (!canEditMeetingLog(rows[rIdx], authEmail))
    return {status:'error', code:'forbidden', message:'You can only edit logs you submitted.'};
  var rowNum = rIdx+1;

  // apply edited body
  if (typeof data.bodyPolished === 'string') logSheet.getRange(rowNum,11).setValue(data.bodyPolished);
  // apply edited attendees / purpose / photos (so a missed detail can be added
  // on the review screen without re-filling the whole form)
  function csv(v){ return Array.isArray(v) ? v.join(', ') : String(v||''); }
  if (data.teamAttendees   != null) logSheet.getRange(rowNum,7 ).setValue(csv(data.teamAttendees));
  if (data.clientAttendees != null) logSheet.getRange(rowNum,8 ).setValue(String(data.clientAttendees||''));
  if (data.purpose         != null) logSheet.getRange(rowNum,9 ).setValue(csv(data.purpose));
  if (data.photoIds        != null) logSheet.getRange(rowNum,14).setValue(Array.isArray(data.photoIds)?data.photoIds.join(','):String(data.photoIds||''));
  // apply edited action-item texts — only this log's own items (edits is keyed
  // by item ID from the client, so it was otherwise able to touch any log's
  // items). Clearing an item's text removes it (status 'Deleted', which the
  // report, the edit screen and Follow-ups all skip); before, a blank edit was
  // silently ignored and the item stayed in the client PDF with no way out.
  // ('Removed' — see isDeadDecision.)
  var edits = data.items || {};
  if (decSheet && decSheet.getLastRow()>1){
    var dr = decSheet.getDataRange().getValues();
    for (var j=1;j<dr.length;j++){
      if (String(dr[j][1]||'') !== logId) continue;
      var id=String(dr[j][0]||'');
      if (edits[id]==null) continue;
      var newTxt = String(edits[id]).trim();
      if (newTxt) decSheet.getRange(j+1,7).setValue(newTxt);
      else decSheet.getRange(j+1,9).setValue('Removed');   // not 'Deleted' — undeleting the whole log must not bring these back
    }
  }

  // build the entry from current (edited) values, freeze its text snapshot
  var purposeVal = (data.purpose!=null) ? csv(data.purpose) : String(rows[rIdx][8]||'');
  var entry = {
    logId:logId, date:cellDate(rows[rIdx][1]), type:String(rows[rIdx][3]||''),
    purpose:purposeVal, body:String(data.bodyPolished!=null?data.bodyPolished:rows[rIdx][10]||'') };
  var snapshot = buildEntryBodyHTML(entry, decisionsForLog(logId, edits));
  logSheet.getRange(rowNum,21).setValue(snapshot);   // U frozen snapshot
  logSheet.getRange(rowNum,16).setValue('Final');    // P status → shareable
  logSheet.getRange(rowNum,17).setValue(authEmail||''); logSheet.getRange(rowNum,18).setValue(dateStr());

  var project = String(rows[rIdx][4]||'').trim();
  var pdf = safeGenerateProjectReportPDF(project, authEmail);
  if (pdf && pdf.fileId) logSheet.getRange(rowNum,20).setValue(pdf.fileId);
  // Freelancer logs go straight into the client PDF (2026-10-06 decision), so
  // Siddharth hears about every one. Flush first — never call MailApp
  // between a Sheets write and its flush (see CLAUDE.md, visit planner).
  var fl = freelancerFor(authEmail);
  if (fl) {
    try { SpreadsheetApp.flush(); } catch (fe) {}
    notifyMember('Siddharth Inani', 'Freelancer log published — ' + project + ' (' + fl.name + ')', [
      fl.name + ' published a ' + String(rows[rIdx][3]||'log').toLowerCase() + ' for ' + project + ' dated ' + cellDate(rows[rIdx][1]) + '.',
      'Log ID: ' + logId,
      pdf && pdf.url ? 'Updated client PDF: ' + pdf.url : 'PDF regeneration: ' + (pdf && pdf.error ? 'failed — check Logs Manager' : 'ok'),
      'Review or edit it in Logs Manager.'
    ]);
  }
  return { status:'ok', logId:logId, pdfUrl: pdf && pdf.url, pdfId: pdf && pdf.fileId,
           pdfError: pdf && pdf.error ? 'Log saved, but the PDF could not be regenerated — tell Siddharth so he can check the project\'s log history.' : null };
}

// DECISION_LOG status that means "not part of the log any more": 'Deleted'
// (its whole log was deleted — undeleteMeetingLog brings these back) or
// 'Removed' (cleared individually on the review screen — stays gone).
function isDeadDecision(status){ var s=String(status||'').trim(); return s==='Deleted' || s==='Removed'; }

// Current decision items for a log (id/cat/owner/text), applying any pending edits.
function decisionsForLog(logId, edits){
  var sheet = db().getSheetByName(DECISION_LOG_TAB);
  var by={Client:[],IDS:[],Contractor:[],Other:[]};
  if (!sheet || sheet.getLastRow()<2) return by;
  edits = edits||{};
  var rows = sheet.getDataRange().getValues();
  for (var i=1;i<rows.length;i++){ if(String(rows[i][1]||'')!==logId) continue;
    if (isDeadDecision(rows[i][8])) continue;
    var id=String(rows[i][0]||''), cat=String(rows[i][4]||'Other');
    if (edits[id]!=null && !String(edits[id]).trim()) continue;   // cleared on the review screen = removed
    (by[cat]||by.Other).push({ owner:String(rows[i][5]||''), text:(edits[id]!=null)?String(edits[id]).trim():String(rows[i][6]||'') });
  }
  return by;
}

// Concatenated open decisions for a project (feeds AI "what changed" + report continuity)
function openDecisionsText(project){
  var sheet = db().getSheetByName(DECISION_LOG_TAB);
  if (!sheet || sheet.getLastRow()<2) return '';
  var rows = sheet.getDataRange().getValues(), out=[], pl=String(project||'').toLowerCase();
  for (var i=1;i<rows.length;i++){
    if (String(rows[i][2]||'').toLowerCase() !== pl) continue;
    if (String(rows[i][8]||'').trim() !== 'Open') continue;
    out.push('- ['+String(rows[i][4]||'')+'] '+String(rows[i][6]||'')+(rows[i][7]?(' (due '+cellDate(rows[i][7])+')'):''));
  }
  return out.slice(0, 30).join('\n');   // newest rows are on top → keep the 30 most recent
}

// Cross-project view of every DECISION_LOG item not yet Done — Client/
// Contractor/Other items and owner-less IDS items never got a task at
// logging time (only 'IDS'+owner did, in submitMeetingLog), so until now
// they only ever surfaced per-project via getProjectDetail. This is the
// single place to see everything still open across every project.
function getOpenActionItems(){
  var sheet = db().getSheetByName(DECISION_LOG_TAB);
  if (!sheet || sheet.getLastRow() < 2) return { items: [] };
  migrateDecisionLogColumns(sheet);
  var rows = sheet.getRange(2, 1, sheet.getLastRow()-1, DECISION_LOG_HEADERS.length).getValues();
  var items = [];
  for (var i = 0; i < rows.length; i++) {
    var r = rows[i];
    var status = String(r[8]||'').trim() || 'Open';
    // 'Deleted' = its whole meeting log was deleted (deleteMeetingLog soft-
    // deletes the items with it) -- not an open item, just a removed one.
    if (status === 'Done' || status === 'Removed' || status === 'Deleted') continue;
    items.push({
      itemId: String(r[0]||''), logId: String(r[1]||''), project: String(r[2]||''),
      date: cellDate(r[3]), category: String(r[4]||''), owner: String(r[5]||''),
      task: String(r[6]||''), deadline: String(r[7]||''), status: status,
      taskId: String(r[9]||''),
    });
  }
  items.sort(function(a, b){ return (b.date||'').localeCompare(a.date||''); });
  return { items: items };
}

// Late owner-assignment: an item that had no owner (or wasn't IDS category,
// so never got a task) can be assigned a real task now, from the cross-
// project view above. Refuses to double-assign a row that already has a
// TaskID. Mirrors submitMeetingLog's own auto-task shape exactly (same
// 'MoM Action' 1-pt convention) so it scores/approves identically.
function assignDecisionLogItem(data, authEmail){
  var sheet = db().getSheetByName(DECISION_LOG_TAB);
  if (!sheet) return { status:'error', message:'DECISION_LOG not found' };
  migrateDecisionLogColumns(sheet);
  var itemId = String(data.itemId||'').trim();
  var owner  = String(data.owner||'').trim();
  var deadline = String(data.deadline||'').trim();
  if (!itemId || !owner) return { status:'error', message:'itemId and owner required' };
  var rows = sheet.getDataRange().getValues();
  var rIdx = -1;
  for (var i = 1; i < rows.length; i++) { if (String(rows[i][0]||'') === itemId) { rIdx = i; break; } }
  if (rIdx < 0) return { status:'error', message:'item not found' };
  var r = rows[rIdx];
  if (String(r[9]||'').trim()) return { status:'error', message:'already assigned (Task '+r[9]+')' };
  var project = String(r[2]||'').trim();
  var day = cellDate(r[3]) || dateStr();
  var taskText = String(r[6]||'');
  var assignee = resolveAssignee(owner, project) || owner;
  var taskId = 'T-'+Utilities.getUuid().substring(0,8).toUpperCase();
  var aSheet = getOrCreate(ASSIGN_TAB, writeAssignHeaders);
  aSheet.appendRow([ taskId, '', project, assignee, 'MoM Action', 1, 1, 1, 1, day,
    deadline || addDaysToStr(day, 3), taskText, '', 'Not Started', '', '', 'Pending', '', '', '',
    '[Late-assigned from Open Action Items]' + (deadline ? '' : ' [auto deadline]'), (authEmail||'')+' (late-assign)', 'Medium' ]);
  parkRowIfStalled(aSheet, project);
  sheet.getRange(rIdx+1, 6).setValue(owner);
  if (deadline) sheet.getRange(rIdx+1, 8).setValue(deadline);
  sheet.getRange(rIdx+1, 10).setValue(taskId);
  return { status:'ok', taskId: taskId };
}

// Manual status control for items that don't need/get a task (Client/
// Contractor/Other, or an IDS item the team decided not to formally
// assign) — the only way those were ever closed out before was silently
// never, since nothing else in this codebase writes to DECISION_LOG col I.
function setDecisionLogStatus(data){
  var sheet = db().getSheetByName(DECISION_LOG_TAB);
  if (!sheet) return { status:'error', message:'DECISION_LOG not found' };
  var itemId = String(data.itemId||'').trim();
  var newStatus = String(data.status||'').trim();
  var valid = { Open:1, Done:1, Revised:1, Carried:1 };
  if (!itemId || !valid[newStatus]) return { status:'error', message:'itemId and a valid status required' };
  var rows = sheet.getDataRange().getValues();
  for (var i = 1; i < rows.length; i++) {
    if (String(rows[i][0]||'') === itemId) {
      sheet.getRange(i+1, 9).setValue(newStatus);
      return { status:'ok' };
    }
  }
  return { status:'error', message:'item not found' };
}

// Pending lead approvals — for the approval form
function getMeetingApprovals(){
  var sheet = db().getSheetByName(MEETING_LOG_TAB);
  if (!sheet || sheet.getLastRow()<2) return {logs:[]};
  var rows = sheet.getDataRange().getValues(), out=[];
  for (var i=1;i<rows.length;i++){
    if (String(rows[i][15]||'').trim() !== 'Pending') continue;
    var logDate = cellDate(rows[i][1]);
    var logTime = cellTime(rows[i][2]);
    var logProject = String(rows[i][4]||'');
    var logBy = String(rows[i][5]||'');
    var logEndTime = cellTime(rows[i][22]);
    var timing = checkVisitTimingMatch(logBy, logProject, logDate, logTime, logEndTime);
    out.push({ row:i+1, logId:String(rows[i][0]||''), date:logDate, type:String(rows[i][3]||''),
      project:logProject, loggedBy:logBy, team:String(rows[i][6]||''),
      clients:String(rows[i][7]||''), purpose:String(rows[i][8]||''),
      bodyRaw:String(rows[i][9]||''), bodyPolished:String(rows[i][10]||''), whatChanged:String(rows[i][18]||''),
      time:logTime, endTime:logEndTime, timingCheck:timing });
  }
  return {logs:out};
}

// Lead approves (optionally edits the polished text), then the cumulative PDF is generated.
function approveMeetingLog(data, authEmail){
  var sheet = db().getSheetByName(MEETING_LOG_TAB);
  if (!sheet) return {status:'error', message:'MEETING_LOG not found'};
  var row = rowForId(sheet, data.row, data.logId); if(!row) return {status:'error', message:'log not found — reload the page'};
  var today = dateStr();
  if (data.disposition === 'reject'){
    sheet.getRange(row,16).setValue('Rejected'); sheet.getRange(row,17).setValue(data.reviewedBy||authEmail||''); sheet.getRange(row,18).setValue(today);
    try { CacheService.getScriptCache().remove('c_getMeetingApprovals'); } catch(e) {}
    return {status:'ok', disposition:'Rejected'};
  }
  if (typeof data.bodyPolished === 'string' && data.bodyPolished.trim()) sheet.getRange(row,11).setValue(data.bodyPolished);
  sheet.getRange(row,16).setValue('Approved'); sheet.getRange(row,17).setValue(data.reviewedBy||authEmail||''); sheet.getRange(row,18).setValue(today);
  var project = String(sheet.getRange(row,5).getValue()||'').trim();
  var pdf = safeGenerateProjectReportPDF(project, authEmail);
  if (pdf && pdf.fileId) sheet.getRange(row,20).setValue(pdf.fileId);
  try { CacheService.getScriptCache().remove('c_getMeetingApprovals'); } catch(e) {}
  return {status:'ok', disposition:'Approved', pdfUrl: pdf && pdf.url, pdfId: pdf && pdf.fileId,
          pdfError: pdf && pdf.error ? 'Log approved, but the PDF could not be regenerated — check the project\'s log history.' : null };
}

// ── Frozen-snapshot helpers (shared by finalize + report) ────────────────────
function mlEsc(t){ return String(t==null?'':t).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;'); }
function mlBodyPoints(t){ return String(t||'').split(/\r?\n/).map(function(l){
    return l.replace(/^\s*(?:\d+[.)]|[-•*])\s*/,'').trim(); }).filter(Boolean); }
function mlPlanBlock(title,arr){ if(!arr||!arr.length) return '';
  return '<div class="ap"><div class="ap-t">'+title+'</div><ol>'+arr.map(function(x){
    return '<li>'+(x.owner?'<b>'+mlEsc(x.owner)+':</b> ':'')+mlEsc(x.text)+'</li>'; }).join('')+'</ol></div>'; }
// The immutable body of one entry: purpose + numbered minutes/observations +
// action plans (NO status, NO dates). Header/badge/images are added by the report.
function buildEntryBodyHTML(e, decsBy){
  var pts=mlBodyPoints(e.body);
  var head=(e.type==='Site Visit')?'Key Observations / Issues':'Minutes of Meeting';
  var bodyHtml = pts.length ? '<div class="bh">'+head+'</div><ol class="body">'+pts.map(function(p){return '<li>'+mlEsc(p)+'</li>';}).join('')+'</ol>' : '';
  return (e.purpose?'<div class="meta">Purpose: '+mlEsc(e.purpose)+'</div>':'')
    + bodyHtml
    + mlPlanBlock('Action Plan — Client', decsBy.Client) + mlPlanBlock('Action Plan — IDS Team', decsBy.IDS)
    + mlPlanBlock('Action Plan — Contractors', decsBy.Contractor) + mlPlanBlock('Action Plan — Other', decsBy.Other);
}

// Build the cumulative, newest-first client PDF for a project: cover index of all
// visits/meetings (date + attendees) + each finalized entry, photos inlined as base64.
function generateProjectReportPDF(project, callerEmail){
  var sheet = db().getSheetByName(MEETING_LOG_TAB);
  if (!sheet || sheet.getLastRow()<2) return null;
  var rows = sheet.getDataRange().getValues(), pl=String(project||'').toLowerCase();
  var decSheet = db().getSheetByName(DECISION_LOG_TAB);
  var decRows = decSheet ? decSheet.getDataRange().getValues() : [];
  var entries=[];
  for (var i=1;i<rows.length;i++){
    if (String(rows[i][4]||'').toLowerCase() !== pl) continue;
    var st = String(rows[i][15]||'').trim();
    if (st !== 'Final' && st !== 'Approved') continue;   // shareable entries only
    entries.push({
      logId:String(rows[i][0]||''), date:cellDate(rows[i][1]), type:String(rows[i][3]||''),
      time:cellTime(rows[i][2]), endTime:cellTime(rows[i][22]),
      team:String(rows[i][6]||''), clients:String(rows[i][7]||''), purpose:String(rows[i][8]||''),
      body:String(rows[i][10]||''), photoIds:String(rows[i][13]||''), videos:String(rows[i][14]||''),
      snapshot:String(rows[i][20]||'') });   // U — frozen text snapshot (immutable history)
  }
  if (!entries.length) return null;
  entries.sort(function(a,b){ return a.date < b.date ? 1 : (a.date > b.date ? -1 : 0); }); // newest first

  function esc(t){ return mlEsc(t); }
  function decsFor(logId){
    var by={Client:[],IDS:[],Contractor:[],Other:[]};
    for (var j=1;j<decRows.length;j++){ if(String(decRows[j][1]||'')!==logId) continue;
      if (isDeadDecision(decRows[j][8])) continue;
      var cat=String(decRows[j][4]||'Other'); (by[cat]||by.Other).push({owner:String(decRows[j][5]||''),text:String(decRows[j][6]||'')}); }
    return by;
  }

  // A long-running project's index can grow past what fits below the cover
  // branding on one A4 page -- the whole block used to just get pushed to the
  // bottom of the cover page via .idxwrap{margin-top:auto} regardless of its
  // own height, so once it grew past the remaining space it silently spilled
  // into (or got cut across) the page-2 boundary instead of a clean break
  // (found via Abhay Nagar's log, 9 entries deep with long attendee lists).
  // Rather than try to predict exact print-engine line wrapping, this counts
  // an estimated wrapped-line total for the Attendees column (its narrowest,
  // most variable content) and once that crosses a conservative single-page
  // budget, promotes the WHOLE index to its own dedicated page instead of
  // letting part of it ride along with the cover.
  var IDX_CHARS_PER_LINE = 46; // rough fit for the Attendees column at this font/width
  var IDX_MAX_LINES_ON_COVER = 14; // conservative budget for the space left below the cover branding
  var idxEstLines = entries.reduce(function(sum, e){
    var att = [e.team, e.clients].filter(Boolean).join(', ') || '—';
    return sum + Math.max(1, Math.ceil(att.length / IDX_CHARS_PER_LINE));
  }, 0);
  var indexOwnPage = idxEstLines > IDX_MAX_LINES_ON_COVER;

  // Estimate each entry's START page: cover = page 1 always; the index adds a
  // page of its own only when it didn't fit on the cover; then per entry 1
  // text page + ceil(images/2) image pages (2 photos per A4 page).
  var running = indexOwnPage ? 3 : 2;
  entries.forEach(function(e){
    e.imgIds=e.photoIds.split(',').map(function(s){return s.trim();}).filter(Boolean);
    e.startPage=running; running += 1 + Math.ceil(e.imgIds.length/2);
  });

  // cover index — Date · Type · Attendees · Page (page LAST)
  var index = entries.map(function(e){ return '<tr><td>'+esc(e.date)+'</td><td>'+esc(e.type)+'</td><td>'
      +esc([e.team,e.clients].filter(Boolean).join(', ')||'—')+'</td><td class="pg">'+e.startPage+'</td></tr>'; }).join('');

  // Full-resolution phone photos (often several MB each) blow up the embedded
  // base64 HTML enough that Apps Script's getAs('application/pdf') fails
  // outright with a generic "Conversion ... failed" — no size/row it points
  // to, just a hard stop. meetlog.html now compresses new uploads before they
  // ever reach Drive, but older photos already stored at full size still need
  // handling here: for anything over this raw-byte ceiling, try Drive's
  // thumbnail endpoint (a real compressed re-encode, not a guess) and embed
  // that instead; only fall back to a plain Drive link if even the thumbnail
  // fetch fails, so the report always generates either way. (2026-07-21)
  var MAX_INLINE_IMAGE_BYTES = 3.5 * 1024 * 1024;
  function fetchDriveThumbnail(fileId){
    try {
      var resp = UrlFetchApp.fetch('https://drive.google.com/thumbnail?id='+fileId+'&sz=w1600', {muteHttpExceptions:true});
      if (resp.getResponseCode() !== 200) return null;
      var blob = resp.getBlob();
      if (String(blob.getContentType()||'').indexOf('image/') !== 0) return null;
      return blob;
    } catch(te) { return null; }
  }
  var sections = entries.map(function(e,idx){
    var d=decsFor(e.logId);
    var imgPages='';
    for (var k=0;k<e.imgIds.length;k+=2){
      var pair='';
      [e.imgIds[k], e.imgIds[k+1]].forEach(function(id){ if(!id) return;
        try{
          var f=DriveApp.getFileById(id); var b=f.getBlob();
          var bytes=b.getBytes();
          if (bytes.length > MAX_INLINE_IMAGE_BYTES) {
            var thumb = fetchDriveThumbnail(id);
            if (thumb) {
              pair += '<img src="data:'+thumb.getContentType()+';base64,'+Utilities.base64Encode(thumb.getBytes())+'">';
            } else {
              pair += '<div class="imgtoolarge">Photo too large to embed &mdash; <a href="'+f.getUrl()+'">view full size in Drive</a></div>';
            }
          } else {
            pair += '<img src="data:'+b.getContentType()+';base64,'+Utilities.base64Encode(bytes)+'">';
          }
        }catch(er){} });
      if (pair) imgPages += '<div class="imgpage">'+pair+'</div>';
    }
    // Frozen snapshot = the entry's immutable text (built at finalize). Older
    // entries are reproduced exactly as shared; only the header/badge/images are
    // positional. Fallback to a live build for any legacy entry without a snapshot.
    var bodyHtml = e.snapshot || buildEntryBodyHTML(e, d);
    return '<div class="sec'+(idx>0?' brk':'')+'">'
      + '<div class="sh">'+esc(e.type)+' &mdash; '+esc(e.date)+(idx===0?' <span class="latest">Latest</span>':'')+'</div>'
      + bodyHtml
      + (e.videos?'<div class="vids"><b>Videos:</b> '+e.videos.split('|').map(function(v){v=v.trim();return v?'<a href="'+esc(v)+'">'+esc(v)+'</a>':'';}).join(' &nbsp; ')+'</div>':'')
      + imgPages
      + '</div>';
  }).join('');

  var logoImg = (typeof IDS_LOGO_B64!=='undefined' && IDS_LOGO_B64)
    ? '<img class="logo" src="'+IDS_LOGO_B64+'">'
    : '<div class="logotext"><span style="color:#4D4D4F">IDEA</span><span style="color:#F2A03D">FORM</span></div>';

  var html = '<!DOCTYPE html><html><head><meta charset="utf-8"><style>'
    + 'body{font-family:Georgia,\'Times New Roman\',serif;color:#2A2A2A;margin:0;padding:34px 40px;font-size:13px;line-height:1.6}'
    + '.cover{min-height:980px;display:flex;flex-direction:column;text-align:center;page-break-after:always}'
    + '.logo{max-width:300px;max-height:120px;margin:46px auto 0;display:block}'
    + '.logotext{font-family:Arial,sans-serif;font-size:40px;font-weight:700;letter-spacing:8px;margin-top:64px}'
    + '.rule{height:2px;background:#F2A03D;width:70px;margin:30px auto}'
    + '.cv-lbl{font-size:13px;letter-spacing:4px;color:#9E9B94;text-transform:uppercase;margin-top:30px}'
    + '.cv-proj{font-size:30px;color:#3F3F41;margin-top:12px}'
    + '.cv-title{font-size:22px;color:#E08A1E;font-style:italic;margin-top:26px}'
    + '.idxwrap{margin-top:auto}'
    + '.idxpage{page-break-before:always;page-break-after:always;padding-top:26px}'
    + '.idx-h{font-size:13px;letter-spacing:3px;color:#4D4D4F;text-transform:uppercase;border-bottom:1.5px solid #F2A03D;padding-bottom:6px;text-align:left}'
    + 'table.idx{width:100%;border-collapse:collapse;font-size:12.5px}'
    + 'table.idx th{background:#4D4D4F;color:#fff;text-align:left;padding:7px 9px;font-weight:normal}'
    + 'table.idx th.pg,table.idx td.pg{text-align:center;width:48px}'
    + 'table.idx td{border-bottom:1px solid #E7E3DA;padding:7px 9px;text-align:left;vertical-align:top}'
    + '.sec{padding-top:6px}.brk{page-break-before:always}'
    + '.sh{font-size:18px;font-weight:bold;color:#4D4D4F;border-bottom:2px solid #F2A03D;padding-bottom:5px;margin-bottom:8px}'
    + '.latest{font-size:11px;background:#F2A03D;color:#fff;padding:2px 8px;border-radius:9px;vertical-align:middle;font-family:Arial,sans-serif}'
    + '.meta{font-size:12px;color:#6B6860;margin-bottom:10px}'
    + '.bh{font-size:15px;font-weight:bold;color:#4D4D4F;margin:12px 0 4px}'
    + 'ol.body{margin:4px 0 8px;padding-left:24px;font-size:13px;line-height:1.65}ol.body li{margin-bottom:4px}'
    + '.ap{margin:10px 0}.ap-t{font-size:12px;font-weight:bold;color:#E08A1E;text-transform:uppercase;letter-spacing:.5px}'
    + '.ap ol{margin:4px 0 0;padding-left:24px;font-size:13px;line-height:1.6}.ap li{margin-bottom:3px}.st{color:#3B6D11;font-size:11px}'
    + '.imgpage{page-break-before:always;text-align:center}'
    + '.imgpage img{display:block;width:100%;max-height:430px;object-fit:contain;margin:0 auto 16px;border:1px solid #E2DFD8}'
    + '.imgtoolarge{padding:60px 20px;color:#9E9B94;font-size:13px;font-style:italic}.imgtoolarge a{color:#E08A1E}'
    + '.vids{font-size:12px;margin-top:8px}'
    + '.foot{margin-top:22px;border-top:1px solid #E7E3DA;padding-top:7px;font-size:10px;color:#9E9B94;text-align:center}'
    + '</style></head><body>'
    + '<div class="cover">'+logoImg
    + '<div class="rule"></div>'
    + '<div class="cv-lbl">Project</div><div class="cv-proj">'+esc(project)+'</div>'
    + '<div class="cv-title">Meeting &amp; Site Visit Logs</div>'
    // A short index still rides along at the bottom of the cover page as
    // before; once it's grown too long to fit there (indexOwnPage), it gets
    // promoted to its own dedicated page instead of being cut across the
    // cover/next-page boundary — see the indexOwnPage comment above.
    + (indexOwnPage ? '' : '<div class="idxwrap"><div class="idx-h">Index of logs</div>'
        + '<table class="idx"><tr><th>Date</th><th>Type</th><th>Attendees</th><th class="pg">Page</th></tr>'+index+'</table></div>')
    + '</div>'
    + (indexOwnPage ? '<div class="idxpage"><div class="idx-h">Index of logs</div>'
        + '<table class="idx"><tr><th>Date</th><th>Type</th><th>Attendees</th><th class="pg">Page</th></tr>'+index+'</table></div>' : '')
    + sections
    + '<div class="foot">All action plans are subject to follow-up and verification. For clarifications, please contact the project manager. &copy; Ideaform Design Studio &middot; Confidential</div>'
    + '</body></html>';

  var pdf = Utilities.newBlob(html, 'text/html', project+' — IDS Log.html').getAs('application/pdf')
            .setName(project+' — Meeting & Site Visit Log.pdf');
  var folder, it = DriveApp.getFoldersByName(LOGS_ROOT_FOLDER);
  var root = it.hasNext()?it.next():DriveApp.createFolder(LOGS_ROOT_FOLDER);
  var pc = root.getFoldersByName(project||'Unfiled'); folder = pc.hasNext()?pc.next():root.createFolder(project||'Unfiled');
  // stable filename → each submission cleanly REPLACES the single cumulative PDF
  var old = folder.getFilesByName(pdf.getName()); while(old.hasNext()){ old.next().setTrashed(true); }
  var saved = folder.createFile(pdf);
  if (callerEmail) { try { saved.addEditor(callerEmail); } catch(e) {} }
  // Point EVERY shareable entry of this project at the freshly-generated PDF, so
  // an older entry's saved link never opens a stale copy (e.g. one that still
  // contains logs deleted since). createFile makes a new fileId each time.
  // Re-read the sheet fresh here rather than reusing the `rows` snapshot from
  // the top of this function — MEETING_LOG uses prependRow, so any submission
  // elsewhere WHILE this ran (photo fetch + PDF conversion can take a while)
  // shifts every existing row down by one; writing back by the original row
  // INDEX would then silently land on the wrong row. Match by Log ID instead.
  var fid = saved.getId();
  var wroteBack = 0;
  var wantIds = {}; entries.forEach(function(e){ wantIds[e.logId] = true; });
  var freshRows = sheet.getDataRange().getValues();
  for (var pi = 1; pi < freshRows.length; pi++) {
    if (!wantIds[String(freshRows[pi][0]||'')]) continue;
    try { sheet.getRange(pi+1, 20).setValue(fid); wroteBack++; }
    catch(e) { Logger.log('PDF write-back failed for row '+(pi+1)+' ('+project+'): '+e); }
  }
  if (!wroteBack) Logger.log('PDF generated for "'+project+'" (file '+fid+') but no MEETING_LOG row was updated with it — the shareable entries may have moved/been deleted mid-generation.');
  return { fileId:saved.getId(), url:saved.getUrl() };
}

// ════════════════════════════════════════════════════════════════
// 3M MESSAGE — Monday Morning Message generator
// ════════════════════════════════════════════════════════════════

// Assemble all auto-generated sections for a project's 3M message.
function get3MData(project, weekStart) {
  var s = db();
  var pj = String(project||'').trim(), pjl = pj.toLowerCase();
  var mon = weekStart || dateStr(mondayOf(new Date()));
  var sat = addDaysToStr(mon, 5);
  var lastMon = addDaysToStr(mon, -7);
  var lastSat = addDaysToStr(mon, -2);

  var out = {
    project: pj, weekStart: mon,
    weekRange: fmtDateRange(lastMon, lastSat),
    stage: '', client: '',
    lastWeekDone: [],
    deliverables: [],
    siteActivities: [],
    meetings: [],
    openIssues: []
  };

  var pSheet = s.getSheetByName(PROJECTS_TAB);
  if (pSheet && pSheet.getLastRow() > 1) {
    var pr = pSheet.getDataRange().getValues();
    for (var pi = 1; pi < pr.length; pi++) {
      if (String(pr[pi][1]||'').trim().toLowerCase() !== pjl) continue;
      out.stage  = String(pr[pi][2]||'').trim();
      out.client = String(pr[pi][6]||'').trim();
      break;
    }
  }

  var aSheet = s.getSheetByName(ASSIGN_TAB);
  if (aSheet && aSheet.getLastRow() > 1) {
    var ar = aSheet.getDataRange().getValues();
    for (var j = 1; j < ar.length; j++) {
      if (String(ar[j][2]||'').trim().toLowerCase() !== pjl) continue;
      var ss   = String(ar[j][13]||'').trim();
      var ssd  = cellDate(ar[j][14]);
      var dl   = cellDate(ar[j][10]);
      var tt   = String(ar[j][4]||'');
      var who  = String(ar[j][3]||'');
      var area  = String(ar[j][11]||'');
      var draw  = String(ar[j][12]||'');
      var desc  = area ? (draw ? area + ' — ' + draw : area) : draw;
      var tnotes = String(ar[j][20]||'');
      var dsp  = String(ar[j][COL_BLK_DISPO-1]||'').trim();
      if (dsp === 'Parked' || dsp === 'Parked (Stalled)') continue;
      if (ss === 'Reassigned') continue;

      if (ss === 'Done' && ssd >= lastMon && ssd <= lastSat) {
        out.lastWeekDone.push({ taskType: tt, description: desc, notes: tnotes, who: who });
      } else if (ss !== 'Done' && dl >= mon && dl <= sat) {
        if (isVisitTask(tt)) {
          out.siteActivities.push({ day: dowName(dl), date: dl, task: tt, who: who });
        } else {
          out.deliverables.push({ day: dowName(dl), date: dl, taskType: tt, description: desc, notes: tnotes, who: who });
        }
      }
    }
    out.deliverables.sort(function(a,b){ return a.date.localeCompare(b.date); });
    out.siteActivities.sort(function(a,b){ return a.date.localeCompare(b.date); });
  }

  var mlSheet = s.getSheetByName(MEETING_LOG_TAB);
  if (mlSheet && mlSheet.getLastRow() > 1) {
    var mr = mlSheet.getDataRange().getValues();
    for (var m = 1; m < mr.length; m++) {
      if (String(mr[m][4]||'').trim().toLowerCase() !== pjl) continue;
      var md = cellDate(mr[m][1]);
      if (md < mon || md > sat) continue;
      if (String(mr[m][15]||'').trim() === 'Deleted') continue;
      out.meetings.push({ day: dowName(md), date: md, type: String(mr[m][3]||''), purpose: String(mr[m][8]||'') });
    }
  }

  var iSheet = s.getSheetByName(SITE_ISSUES_TAB);
  if (iSheet && iSheet.getLastRow() > 1) {
    var ir = iSheet.getDataRange().getValues();
    for (var k = 1; k < ir.length; k++) {
      if (String(ir[k][3]||'').trim().toLowerCase() !== pjl) continue;
      if (String(ir[k][10]||'').trim() === 'Resolved') continue;
      out.openIssues.push(String(ir[k][6]||''));
    }
  }

  return out;
}

// Build and AI-polish the full 3M message text.
// data: { project, weekStart, stage, progressPct, clientActions:[{text,deadline,note}], importantNotes }
function generate3MMessage(data, authEmail) {
  var report = get3MData(data.project||'', data.weekStart||'');
  var stage   = String(data.stage   || report.stage || '').trim();
  var pct     = String(data.progressPct || '').trim();
  var actions = data.clientActions || [];
  var notes   = String(data.importantNotes || '').trim();
  var SEP     = '━━━━━━━━━━━━━━';

  var lines = [];
  lines.push('Good Morning.');
  lines.push('');
  lines.push("Here’s your weekly project update for " + report.weekRange + '.');
  lines.push('');
  lines.push(SEP);
  lines.push('✅ PROJECT STATUS');
  lines.push('');
  if (stage)  lines.push('Stage : ' + stage);
  if (pct)    lines.push('Overall Progress : ' + pct + '%');
  lines.push('');
  if (report.lastWeekDone.length) {
    lines.push('Last Week Completed');
    report.lastWeekDone.forEach(function(t){
      lines.push('* ' + t.taskType + (t.description ? ' — ' + t.description : ''));
      if (t.notes) lines.push('  ↳ ' + t.notes);
    });
  } else {
    lines.push('No completed items recorded for last week.');
  }

  if (report.deliverables.length) {
    lines.push(''); lines.push(SEP);
    lines.push('🏛 IDS Deliverables');
    report.deliverables.forEach(function(d){
      lines.push(''); lines.push('* ' + d.taskType + (d.description ? ' — ' + d.description : ''));
      lines.push('  (' + d.day + ')');
      if (d.notes) lines.push('  ↳ ' + d.notes);
    });
  }

  if (actions.length) {
    lines.push(''); lines.push(SEP);
    lines.push('👤 Client Action Required');
    actions.forEach(function(ca, i){
      if (!String(ca.text||'').trim()) return;
      lines.push(''); lines.push((i+1) + '.');
      lines.push(ca.text);
      if (ca.deadline) lines.push('Before ' + ca.deadline);
      if (ca.note)     lines.push(ca.note);
    });
  }

  if (report.siteActivities.length) {
    lines.push(''); lines.push(SEP);
    lines.push('👷 Site Activities');
    report.siteActivities.forEach(function(v){
      lines.push(''); lines.push(v.day);
      lines.push(v.task + (v.who ? ' — ' + v.who : ''));
    });
  }

  if (report.meetings.length) {
    lines.push(''); lines.push(SEP);
    lines.push('📅 Meetings');
    report.meetings.forEach(function(m){
      lines.push(''); lines.push(m.day);
      lines.push(m.type + (m.purpose ? '\n' + m.purpose : ''));
    });
  }

  if (notes) {
    lines.push(''); lines.push(SEP);
    lines.push('⚠ Important Notes');
    lines.push(notes);
  }

  lines.push(''); lines.push(SEP);
  lines.push('Thank you.');
  lines.push('We look forward to another productive week.');

  var rawText = lines.join('\n');

  var key = PropertiesService.getScriptProperties().getProperty('ANTHROPIC_API_KEY');
  if (!key) return { status:'ok', message: rawText, polished: false };

  try {
    var prompt = 'You are polishing a Monday morning WhatsApp project update sent by Ideaform Design Studio to their client. '
      + 'Keep every piece of information, all dates, names, and the structure exactly as-is. '
      + 'Only improve the tone — make it warm, professional, and confident. '
      + 'Do not add or remove sections. Return only the message text, no extra commentary.\n\n'
      + rawText;
    var resp = UrlFetchApp.fetch('https://api.anthropic.com/v1/messages', {
      method: 'POST',
      headers: { 'x-api-key': key, 'anthropic-version': '2023-06-01', 'content-type': 'application/json' },
      payload: JSON.stringify({ model:'claude-haiku-4-5-20251001', max_tokens:1500,
        messages:[{ role:'user', content:prompt }] }),
      muteHttpExceptions: true
    });
    var json = JSON.parse(resp.getContentText());
    if (json.content && json.content[0] && json.content[0].text) {
      return { status:'ok', message: json.content[0].text, polished: true };
    }
  } catch(e) { Logger.log('3M AI polish error: '+e); }

  return { status:'ok', message: rawText, polished: false };
}

// Per-project meeting timeline for the projects dashboard drawer
function getMeetingTimeline(project){
  var sheet = db().getSheetByName(MEETING_LOG_TAB);
  if (!sheet || sheet.getLastRow()<2) return {meetings:[]};
  var rows = sheet.getDataRange().getValues(), pl=String(project||'').toLowerCase(), out=[];
  for (var i=1;i<rows.length;i++){ if(String(rows[i][4]||'').toLowerCase()!==pl) continue;
    if(String(rows[i][15]||'').trim()==='Deleted') continue;   // hide deleted logs
    out.push({ logId:String(rows[i][0]||''), date:cellDate(rows[i][1]), type:String(rows[i][3]||''), loggedBy:String(rows[i][5]||''),
      clients:String(rows[i][7]||''), status:String(rows[i][15]||''), approved:String(rows[i][15]||''),
      pdfId:String(rows[i][19]||'') }); }
  out.sort(function(a,b){ return a.date<b.date?1:(a.date>b.date?-1:0); });
  return {meetings:out};
}

// Delete an incorrect log (Siddharth only): mark it Deleted (excluded from the
// report + timeline), void its action items, and regenerate the cumulative PDF.
// Map a signed-in email → TEAM member name (so an author can manage their own logs).
function nameForEmail(email){
  email=String(email||'').toLowerCase(); if(!email) return '';
  var t=db().getSheetByName(TEAM_TAB); if(!t||t.getLastRow()<2) return '';
  var r=t.getDataRange().getValues();
  for(var i=1;i<r.length;i++){ if(String(r[i][4]||'').trim().toLowerCase()===email) return String(r[i][0]||'').trim(); }
  return '';
}
function deleteMeetingLog(data, authEmail){
  var s=db(), sheet=s.getSheetByName(MEETING_LOG_TAB);
  if(!sheet) return {status:'error', message:'MEETING_LOG not found'};
  var logId=String(data.logId||'').trim(); if(!logId) return {status:'error', message:'no logId'};
  var rows=sheet.getDataRange().getValues(), rIdx=-1;
  for(var i=1;i<rows.length;i++){ if(String(rows[i][0]||'')===logId){ rIdx=i; break; } }
  if(rIdx<0) return {status:'error', message:'log not found'};
  // The author of the log, or a director, may delete it.
  // (Also the account that actually submitted it — col X — e.g. Aman logging
  // a meeting "by" Siddharth could otherwise not delete his own mistake.)
  var e=String(authEmail||'').trim().toLowerCase(), me=memberNameForAuth(e);
  var loggedBy=String(rows[rIdx][5]||'').trim();
  var isAuthor = (!!e && String(rows[rIdx][23]||'').trim().toLowerCase()===e) || (!!me && me.toLowerCase()===loggedBy.toLowerCase());
  if(!isDirector(authEmail) && !isAuthor)
    return {status:'error', code:'forbidden', message:'Only the author or Siddharth can delete this log.'};
  if(String(rows[rIdx][15]||'').trim()==='Deleted') return {status:'ok', alreadyDeleted:true};
  var project=String(rows[rIdx][4]||'').trim();
  sheet.getRange(rIdx+1,16).setValue('Deleted');
  var dec=s.getSheetByName(DECISION_LOG_TAB);
  if(dec && dec.getLastRow()>1){ var dr=dec.getDataRange().getValues();
    // Leave 'Removed' items alone — overwriting them with 'Deleted' made an
    // undelete bring back items cleared on the review screen (live-tested).
    for(var j=1;j<dr.length;j++){ if(String(dr[j][1]||'')===logId && !isDeadDecision(dr[j][8])) dec.getRange(j+1,9).setValue('Deleted'); } }
  // remove this log's auto-created CRM connection (Submission ID = the logId)
  var crm=s.getSheetByName(CRM_LOG_TAB);
  if(crm && crm.getLastRow()>1){ var cr=crm.getDataRange().getValues();
    for(var k=cr.length-1;k>=1;k--){ if(String(cr[k][1]||'').trim()===logId) crm.deleteRow(k+1); } }
  var pdf=safeGenerateProjectReportPDF(project, authEmail);
  return {status:'ok', pdfUrl: pdf && pdf.url, pdfId: pdf && pdf.fileId,
          pdfError: pdf && pdf.error ? 'Log deleted, but the PDF could not be regenerated — check the project\'s log history.' : null };
}

// Meeting/site-visit logs (managers only) — for the Logs Manager. Deleted
// ones are hidden by default; pass includeDeleted to also see them (so a
// mistaken delete can be found and restored via undeleteMeetingLog).
function getAllMeetingLogs(includeDeleted){
  var sheet=db().getSheetByName(MEETING_LOG_TAB);
  if(!sheet || sheet.getLastRow()<2) return {logs:[]};
  var rows=sheet.getDataRange().getValues(), out=[];
  var fl=getFreelancers(), flNames={};
  for(var fe in fl) flNames[fl[fe].name.toLowerCase()]=1;
  for(var i=1;i<rows.length;i++){
    var st=String(rows[i][15]||'').trim();
    if(st==='Deleted' && !includeDeleted) continue;
    var by=String(rows[i][5]||''), subBy=String(rows[i][23]||'').trim().toLowerCase();
    out.push({ logId:String(rows[i][0]||''), date:cellDate(rows[i][1]), type:String(rows[i][3]||''),
      project:String(rows[i][4]||''), loggedBy:by, clients:String(rows[i][7]||''),
      status:st, pdfId:String(rows[i][19]||''),
      byFreelancer: !!(flNames[by.trim().toLowerCase()] || (subBy && fl[subBy])) }); }
  out.sort(function(a,b){ return (b.date||'').localeCompare(a.date||''); });
  return {logs:out};
}

// Undo a deleteMeetingLog. The row itself is only ever soft-deleted (status
// flipped to 'Deleted', nothing erased) so the log/action-items are always
// recoverable — except its CRM_LOG connection row, which delete DOES hard-
// remove, so this re-creates that one from the log's own data. Restores to
// 'Draft' rather than whatever it was before (that prior status isn't kept
// anywhere) — safe default that forces a review via the Edit flow rather
// than silently reappearing as an already-shared client PDF.
function undeleteMeetingLog(data, authEmail){
  var s = db(), sheet = s.getSheetByName(MEETING_LOG_TAB);
  if (!sheet) return {status:'error', message:'MEETING_LOG not found'};
  var logId = String(data.logId||'').trim();
  if (!logId) return {status:'error', message:'No logId given'};
  var rows = sheet.getDataRange().getValues(), rIdx = -1;
  for (var i=1; i<rows.length; i++){ if (String(rows[i][0]||'').trim()===logId){ rIdx=i; break; } }
  if (rIdx<0) return {status:'error', message:'Log not found'};
  if (String(rows[rIdx][15]||'').trim() !== 'Deleted') return {status:'error', message:'This log is not deleted'};
  sheet.getRange(rIdx+1, 16).setValue('Draft');
  var project = String(rows[rIdx][4]||'').trim();
  var loggedBy = String(rows[rIdx][5]||'').trim();
  var type = String(rows[rIdx][3]||'').trim();
  var day = cellDate(rows[rIdx][1]);
  var clientAttendees = String(rows[rIdx][7]||'').trim();
  var dec = s.getSheetByName(DECISION_LOG_TAB);
  if (dec && dec.getLastRow() > 1) {
    var dr = dec.getDataRange().getValues();
    for (var j=1; j<dr.length; j++){
      if (String(dr[j][1]||'').trim()===logId && String(dr[j][8]||'').trim()==='Deleted') dec.getRange(j+1,9).setValue('Open');
    }
  }
  try {
    appendConnections(loggedBy, day, [{ project:project, type:type,
      notes:'Logged '+type+(clientAttendees?(' with '+clientAttendees):'') }], logId);
  } catch(e) { Logger.log('undeleteMeetingLog: could not recreate CRM_LOG row for '+logId+': '+e); }
  return {status:'ok'};
}

// Full data for one log, to resume editing it in meetlog.html (e.g. a Draft
// that never got finalized, or any log needing a photo/text fix) instead of
// re-filling the whole form from scratch. Manager-only, matches Logs Manager.
function getMeetingLogForEdit(logId){
  logId = String(logId||'').trim();
  if (!logId) return {status:'error', message:'No logId given'};
  var sheet = db().getSheetByName(MEETING_LOG_TAB);
  if (!sheet) return {status:'error', message:'MEETING_LOG not found'};
  var rows = sheet.getDataRange().getValues();
  for (var i = 1; i < rows.length; i++) {
    if (String(rows[i][0]||'').trim() !== logId) continue;
    if (String(rows[i][15]||'').trim() === 'Deleted') return {status:'error', message:'This log was deleted'};
    var items = [];
    var decSheet = db().getSheetByName(DECISION_LOG_TAB);
    if (decSheet && decSheet.getLastRow() > 1) {
      var dr = decSheet.getDataRange().getValues();
      for (var j = 1; j < dr.length; j++) {
        if (String(dr[j][1]||'').trim() !== logId) continue;
        if (isDeadDecision(dr[j][8])) continue;
        items.push({ id:String(dr[j][0]||''), cat:String(dr[j][4]||''), owner:String(dr[j][5]||''), text:String(dr[j][6]||'') });
      }
    }
    var splitCsv = function(s){ return String(s||'').split(',').map(function(x){return x.trim();}).filter(Boolean); };
    return {
      status: 'ok',
      logId: logId,
      project: String(rows[i][4]||''),
      date: cellDate(rows[i][1]),
      type: String(rows[i][3]||''),
      body: String(rows[i][10]||'') || String(rows[i][9]||''),  // polished, fallback to raw
      items: items,
      teamAttendees: splitCsv(rows[i][6]),
      clientAttendees: String(rows[i][7]||''),
      purpose: splitCsv(rows[i][8]),
      photoIds: splitCsv(rows[i][13]),
      folderId: String(rows[i][12]||''),
    };
  }
  return {status:'error', message:'Log not found'};
}

// Thumbnails for a reopened log's existing photos. The review screen used to
// show "photo 1, photo 2…" with no image when reopened from My Logs / Logs
// Manager (the browser can't read Drive files itself), so nobody could tell
// which photo they were removing. Same ownership rule as editing.
function getMeetingLogPhotoThumbs(logId, authEmail){
  logId = String(logId||'').trim();
  var sheet = db().getSheetByName(MEETING_LOG_TAB);
  if (!sheet || !logId) return {status:'error', message:'Log not found'};
  var rows = sheet.getDataRange().getValues(), row = null;
  for (var i=1;i<rows.length;i++){ if(String(rows[i][0]||'').trim()===logId){ row=rows[i]; break; } }
  if (!row) return {status:'error', message:'Log not found'};
  if (!canEditMeetingLog(row, authEmail)) return {status:'error', code:'forbidden', message:'That log belongs to someone else.'};
  var ids = String(row[13]||'').split(',').map(function(x){return x.trim();}).filter(Boolean);
  var thumbs = {};
  ids.forEach(function(id){
    try {
      var f = DriveApp.getFileById(id);
      var t = f.getThumbnail();
      if (!t) { var b = f.getBlob(); if (b.getBytes().length < 1.5*1024*1024) t = b; }
      if (t) thumbs[id] = 'data:' + (t.getContentType()||'image/jpeg') + ';base64,' + Utilities.base64Encode(t.getBytes());
    } catch(e) {}
  });
  return {status:'ok', thumbs: thumbs};
}

// ── Team-facing "My Logs" (2026-09) — logs.html (Logs Manager) is director-
// only by design (it can delete anything, sees the whole team). A regular
// team member had NO way to check whether their own submission is Draft
// (submitted but never finished the review-then-publish step -- see
// logs.html's pdfCell comment), Final (published), or check its status at
// all, short of asking Siddharth/Astha to look it up. These three give a
// member the same visibility + edit ability, scoped to logs they authored.
// 2026-09 security fix: all three used to trust a `member` name sent by the
// browser — taken from meetlog.html's freely-editable "Logged by" dropdown —
// so anyone could list, open and republish a colleague's logs just by picking
// their name. Identity now comes only from the verified sign-in (authEmail).
function getMyMeetingLogs(authEmail){
  var e = String(authEmail||'').trim().toLowerCase();
  var m = memberNameForAuth(e);
  var sheet = db().getSheetByName(MEETING_LOG_TAB);
  if (!sheet || sheet.getLastRow() < 2 || (!m && !e)) return {member:m, logs:[]};
  var rows = sheet.getDataRange().getValues();
  var out = [];
  for (var i=1;i<rows.length;i++){
    var mineByName = !!m && String(rows[i][5]||'').trim().toLowerCase() === m.toLowerCase();
    var mineBySubmit = !!e && String(rows[i][23]||'').trim().toLowerCase() === e;
    if (!mineByName && !mineBySubmit) continue;
    var status = String(rows[i][15]||'').trim() || 'Draft';
    if (status === 'Deleted') continue;
    out.push({
      logId: String(rows[i][0]||''), date: cellDate(rows[i][1]), type: String(rows[i][3]||''),
      project: String(rows[i][4]||''), status: status, clients: String(rows[i][7]||''),
      pdfId: String(rows[i][19]||''),
    });
  }
  out.sort(function(a,b){ return (b.date||'').localeCompare(a.date||''); });
  return {member: m, logs: out};
}
// Same shape as (manager-only) getMeetingLogForEdit, but only for the log's
// own author -- logIds are sequential/guessable, so this needs its own
// ownership check rather than just being thrown open to any signed-in user.
function getMyMeetingLogForEdit(logId, authEmail){
  var sheet = db().getSheetByName(MEETING_LOG_TAB);
  if (!sheet) return {status:'error', message:'MEETING_LOG not found'};
  var id = String(logId||'').trim();
  var rows = sheet.getDataRange().getValues();
  var row = null;
  for (var i=1;i<rows.length;i++){ if(String(rows[i][0]||'').trim()===id){ row=rows[i]; break; } }
  if (!row) return {status:'error', message:'Log not found'};
  if (String(row[15]||'').trim() === 'Deleted') return {status:'error', message:'This log was deleted.'};
  if (!canEditMeetingLog(row, authEmail))
    return {status:'error', code:'forbidden', message:'That log belongs to someone else.'};
  return getMeetingLogForEdit(id);
}
// Same ownership check, then defers to the existing finalizeMeetingLog.
// Editing an already-Final/Approved (published) log IS allowed (2026-09
// decision, see CLAUDE.md "My Logs") -- but it emails Siddharth + Astha
// the moment it happens, so a correction to a client-facing record is
// never silent.
function finalizeMyMeetingLog(data, authEmail){
  var sheet = db().getSheetByName(MEETING_LOG_TAB);
  if (!sheet) return {status:'error', message:'MEETING_LOG not found'};
  var logId = String(data.logId||'').trim();
  var rows = sheet.getDataRange().getValues();
  var row = null;
  for (var i=1;i<rows.length;i++){ if(String(rows[i][0]||'').trim()===logId){ row=rows[i]; break; } }
  if (!row) return {status:'error', message:'Log not found'};
  if (!canEditMeetingLog(row, authEmail))
    return {status:'error', code:'forbidden', message:'That log belongs to someone else.'};
  var priorStatus = String(row[15]||'').trim(), project = String(row[4]||'').trim();
  var member = memberNameForAuth(authEmail) || String(authEmail||'');
  var result = finalizeMeetingLog(data, authEmail);
  // 2026-09 (explicit request): editing an ALREADY-PUBLISHED log is allowed
  // (was blocked outright before) -- self-service, no approval wait -- but
  // since it silently changes a record that may already be in a client's
  // hands, Siddharth/Astha get an email the moment it happens, so a
  // correction is never invisible even though it's not gated.
  if (result && result.status === 'ok' && (priorStatus === 'Final' || priorStatus === 'Approved')) {
    notifyMember('Siddharth Inani', 'Published log edited — ' + project, [
      member + ' edited an already-published ' + priorStatus.toLowerCase() + ' log for ' + project + '.',
      'Log ID: ' + logId,
      result.pdfUrl ? 'Updated PDF: ' + result.pdfUrl : 'PDF regeneration: ' + (result.pdfError ? 'failed — check Logs Manager' : 'ok'),
    ]);
    notifyMember('Astha Inani', 'Published log edited — ' + project, [
      member + ' edited an already-published ' + priorStatus.toLowerCase() + ' log for ' + project + '.',
      'Log ID: ' + logId,
      result.pdfUrl ? 'Updated PDF: ' + result.pdfUrl : 'PDF regeneration: ' + (result.pdfError ? 'failed — check Logs Manager' : 'ok'),
    ]);
  }
  return result;
}

// ════════════════════════════════════════════════════════════════
// SUBMIT APPROVALS
// TASK_LOG: LeadApproved=K(11) ApprovedBy=L(12) ReviewedOn=M(13) Notes=N(14)
// TASK_ASSIGNMENTS: LeadApproved=P(16) ApprovedBy=Q(17) ApprovalDate=R(18)
//   SelfStatus=N(14) SelfDoneDate=O(15) RevisionTag=S(19) Notes=T(20)
// ════════════════════════════════════════════════════════════════
// ════════════════════════════════════════════════════════════════
// reassignTask — lead marks a delayed task "Work Not Done" off the
// original assignee (the −2 reliability penalty sticks to them) and
// re-creates it fresh for a new assignee at full points.
// ════════════════════════════════════════════════════════════════
function reassignTask(data) {
  var sheet = db().getSheetByName(ASSIGN_TAB);
  if (!sheet) return {status:'error', message:'TASK_ASSIGNMENTS not found'};
  var row = rowForId(sheet, data.row, data.taskId);
  if (!row || row < 2) return {status:'error', message:'task not found — reload the page'};
  var newAssignee = String(data.newAssignee||'').trim();
  if (!newAssignee) return {status:'error', message:'No new assignee'};
  var leadName = String(data.leadName||'lead').trim();
  var today = dateStr();
  // noFault: reassigned before the task was ever overdue/delayed (workload
  // rebalancing, wrong person assigned, someone's on leave, etc.) -- the
  // original assignee did nothing wrong, so this must NOT carry the same
  // −2 Reliability hit as a lead closing off actually-late work. 'Reassigned'
  // is already a recognized terminal status excluded from the Work Not Done
  // penalty tally everywhere that tally is computed.
  var noFault = !!data.noFault;

  var lastCol = sheet.getLastColumn();
  var orig = sheet.getRange(row, 1, 1, lastCol).getValues()[0];
  var origAssignee = String(orig[3]||'').trim();
  var tag = noFault ? '' : ' (delay)';

  // 1. Close the original off the assignee (penalty stays with them, unless noFault)
  sheet.getRange(row, 14).setValue(noFault ? 'Reassigned' : 'Work Not Done');  // N SelfStatus
  var existNotes = String(orig[20]||'').trim();        // U Notes
  sheet.getRange(row, 21).setValue(
    (existNotes ? existNotes + ' | ' : '') +
    'Reassigned to ' + newAssignee + ' by ' + leadName + ' on ' + today + tag);

  closeApproval(sheet, row, 'reassigned');

  // 2. Fresh copy for the new assignee at full points
  var newId = 'T-' + Utilities.getUuid().substring(0,8).toUpperCase();
  var n = orig.slice();
  n[0]  = newId;            // A TaskID
  n[3]  = newAssignee;      // D AssignedTo
  n[9]  = today;            // J AssignedDate (K Deadline kept from original)
  n[13] = 'Not Started';    // N SelfStatus
  n[14] = '';               // O SelfStatusDate
  if (n.length > 15) n[15] = ''; // P ActualCompletion
  n[16] = 'Pending';        // Q LeadApproved
  n[17] = '';               // R ApprovedBy
  n[18] = '';               // S ApprovalDate
  n[19] = '';               // T RevisionTag
  n[20] = 'Reassigned from ' + origAssignee + tag; // U Notes
  n[21] = leadName + ' (reassigned)'; // V AssignedBy
  sheet.appendRow(n);

  Logger.log('Reassigned row '+row+' from '+origAssignee+' → '+newAssignee+' ('+newId+')'+(noFault?' [no-fault]':' [penalty]'));
  return {status:'ok', newTaskId:newId, original:origAssignee, newAssignee:newAssignee};
}

function submitApprovals(data) {
  var s        = db();
  var taskAssn = s.getSheetByName(ASSIGN_TAB);

  var approvals = data.approvals || [];
  var approved = 0, rejected = 0;
  var now = nowStr(), today = dateStr();

  approvals.forEach(function(a) {
    var row    = parseInt(a.row);
    if (!row || row < 2) return;

    // ── Update TASK_ASSIGNMENTS ───────────────────────────────
    // source is always TASK_ASSIGNMENTS (TASK_LOG removed)
    var ar = row;

    if (taskAssn && ar >= 2) {
      // Auto-detect column structure for write-back
      var apprHeaders = taskAssn.getRange(1,1,1,taskAssn.getLastColumn()).getValues()[0];
      var apprIs23 = apprHeaders.length >= 23 || apprHeaders.indexOf('Actual Completion Date') > -1;
      var WR_LEADAPPR = apprIs23 ? 17 : 16; // 1-indexed: Q=17 new, P=16 old
      var WR_APPBY    = apprIs23 ? 18 : 17;
      var WR_APPDTCOL = apprIs23 ? 19 : 18;
      var WR_SELFSTAT = 14; // N always 1-indexed=14
      var WR_STATUSDT = 15; // O always 1-indexed=15
      var WR_ACTUALDT = apprIs23 ? 16 : -1; // P only in 23-col, 1-indexed=16
      var WR_REVTAG   = apprIs23 ? 20 : 19;
      var WR_NOTES    = apprIs23 ? 21 : 20;

      taskAssn.getRange(ar, WR_LEADAPPR).setValue(a.decision === 'Yes' ? 'Yes' : 'No');
      taskAssn.getRange(ar, WR_APPBY).setValue(a.leadName);
      taskAssn.getRange(ar, WR_APPDTCOL).setValue(today);

      // If lead corrected task type or points — update task row
      if (a.correctedTaskType && a.correctedTaskType !== '') {
        taskAssn.getRange(ar, 5).setValue(a.correctedTaskType);  // E Stage (same in both)
      }
      if (a.correctedPts && parseFloat(a.correctedPts) > 0) {
        taskAssn.getRange(ar, 9).setValue(parseFloat(a.correctedPts)); // I WeightedPoints
      }

      if (a.decision === 'No') {
        // Rejection — reopen task + auto-increment revision tag
        taskAssn.getRange(ar, WR_SELFSTAT).setValue('In Progress');
        taskAssn.getRange(ar, WR_STATUSDT).setValue('');
        if (WR_ACTUALDT > 0) taskAssn.getRange(ar, WR_ACTUALDT).setValue('');
        var existing = String(taskAssn.getRange(ar, WR_REVTAG).getValue() || '').trim();
        var revNum   = existing ? parseInt(existing.replace('R','')) + 1 : 1;
        taskAssn.getRange(ar, WR_REVTAG).setValue('R' + revNum);
        var existNotes = String(taskAssn.getRange(ar, WR_NOTES).getValue() || '').trim();
        taskAssn.getRange(ar, WR_NOTES).setValue(
          (existNotes ? existNotes + ' | ' : '') +
          'Rejected ' + today + (a.note ? ' — ' + a.note : '')
        );
        // Write notification to NOTIFICATIONS tab
        var notifData = {
          project          : a.project      || String(taskAssn.getRange(ar, 3).getValue()||''),
          taskType         : a.taskType     || String(taskAssn.getRange(ar, 5).getValue()||''),
          correctedTaskType: a.correctedTaskType || '',
          originalPts      : taskAssn.getRange(ar, 9).getValue() || 0,
          correctedPts     : a.correctedPts || '',
          note             : a.note         || '',
          leadName         : a.leadName     || '',
        };
        var memberName = String(taskAssn.getRange(ar, 4).getValue()||'');
        // Notification removed — rejections shown in DPR form directly
      } else if (a.decision === 'Yes') {
        // Approved -- if this is a visit/meeting task, sync VISIT_PLANNER
        // col H (Last Site Visit Date) to the date the visit actually
        // happened (ActualCompletionDate, falling back to SelfStatusDate).
        var apprTaskType = a.taskType || String(taskAssn.getRange(ar, 5).getValue()||'');
        if (isVisitTask(apprTaskType)) {
          var apprProject = a.project || String(taskAssn.getRange(ar, 3).getValue()||'');
          var visitDate = (WR_ACTUALDT > 0 ? cellDate(taskAssn.getRange(ar, WR_ACTUALDT).getValue()) : '') ||
                           cellDate(taskAssn.getRange(ar, WR_STATUSDT).getValue()) || today;
          updateVisitPlannerLastVisitDate(apprProject, apprTaskType, visitDate);
        }
      }
    }
    if (a.decision === 'Yes') approved++; else rejected++;
  });

  // ── Resolve linked SITE_ISSUES when task approved ──────────
  if (approved > 0) {
    var issSheet = db().getSheetByName(SITE_ISSUES_TAB);
    if (issSheet && issSheet.getLastRow() > 1) {
      var issRows = issSheet.getDataRange().getValues();
      for (var ii=1; ii<issRows.length; ii++) {
        var issTaskId = String(issRows[ii][11]||'').trim(); // L TaskID
        var issStatus = String(issRows[ii][10]||'').trim(); // K Status
        if (!issTaskId || issStatus === 'Resolved') continue;
        approvals.forEach(function(a) {
          if (a.taskId === issTaskId && a.decision === 'Yes') {
            issSheet.getRange(ii+1, 11).setValue('Resolved');
            issSheet.getRange(ii+1, 14).setValue(dateStr());
            Logger.log('SITE_ISSUES resolved: ' + issTaskId);
          }
        });
      }
    }
  }

  try { CacheService.getScriptCache().remove('c_getPendingTasks'); } catch(e) {}
  return {status:'ok', approved:approved, rejected:rejected};
}


// ════════════════════════════════════════════════════════════════
// VISIT PLANNER SYSTEM
// Tabs: VISIT_PLANNER, VISIT_SCHEDULE, PROJECT_HEALTH
//
// VISIT_PLANNER (you fill once):
//   Project(A) VisitType(B) Assignee(C) Frequency(D)
//   FixedDay(E) FixedTime(F) Active(G) Notes(H)
//
// VISIT_SCHEDULE (script writes daily):
//   Project(A) VisitType(B) Assignee(C) LastVisitDate(D)
//   LastVisitBy(E) NextVisitDate(F) Status(G) TaskID(H)
//   DaysUntil(I) Priority(J)
//
// PROJECT_HEALTH (script writes daily):
//   Project(A) Lead(B) ActiveVisitTypes(C)
//   LastSiteVisitArch(D) DaysSinceArch(E)
//   LastSiteVisitID(F) DaysSinceID(G)
//   LastClientMeeting(H) DaysSinceMeeting(I)
//   TotalVisitsMonth(J) TotalMeetingsMonth(K)
//   NextPlannedVisit(L) NextPlannedMeeting(M)
//   MissedVisits30Days(N)
//   ArchHealth(O) IDHealth(P) MeetingHealth(Q) OverallHealth(R)
// ════════════════════════════════════════════════════════════════

var PLANNER_TAB      = 'VISIT_PLANNER';
var SITE_EXEC_TAB    = 'SITE_EXECUTION';
var SITE_ISSUES_TAB  = 'SITE_ISSUES';

var VISIT_FREQ_DAYS = {'Weekly':7,'Fortnightly':14,'Monthly':30};
var DAY_INDEX = {
  'Sunday':0,'Monday':1,'Tuesday':2,'Wednesday':3,
  'Thursday':4,'Friday':5,'Saturday':6
};

// Visit type constants — must match CONFIG and DPR dropdown exactly
var VT_ARCH    = 'Site Visit (Architecture)';
var VT_ID      = 'Site Visit (Interiors)';
var VT_MEETING = 'Client Meeting (Regular)';
var VT_SPECIAL = 'Client Meeting (Special)';

// ── Low-level helpers ─────────────────────────────────────────
function isVisitType(taskType) {
  var t = String(taskType||'').toLowerCase();
  return t.includes('site visit') || t.includes('client meeting');
}

function normaliseVisitType(taskType) {
  var t = String(taskType||'').toLowerCase();
  if (t.includes('architecture'))     return VT_ARCH;
  if (t.includes('interior'))         return VT_ID;
  if (t.includes('special'))          return VT_SPECIAL;
  if (t.includes('client meeting'))   return VT_MEETING;
  if (t.includes('site visit'))       return VT_ARCH; // default site visit to arch
  return null;
}

function addDaysToStr(dateStr, days) {
  if (!dateStr) return '';
  var d = new Date(dateStr);
  if (isNaN(d.getTime())) return '';
  d.setDate(d.getDate() + days);
  return cellDate(d);
}

function daysDiff(fromStr, toStr) {
  if (!fromStr || !toStr) return null;
  var a = new Date(fromStr), b = new Date(toStr);
  if (isNaN(a)||isNaN(b)) return null;
  return Math.round((b-a)/86400000);
}

function todayStr() { return cellDate(new Date()); }

function nextOccurrenceOfDay(dayName) {
  var target = DAY_INDEX[dayName];
  if (target === undefined) return '';
  var d = new Date(); d.setHours(0,0,0,0);
  var diff = (target - d.getDay() + 7) % 7;
  if (diff === 0) diff = 7;
  d.setDate(d.getDate() + diff);
  return cellDate(d);
}

function getOrMakeTab(name, setupFn) {
  var s = db(), sheet = s.getSheetByName(name);
  if (!sheet) { sheet = s.insertSheet(name); if (setupFn) setupFn(sheet); }
  return sheet;
}

function styleHeader(range) {
  range.setBackground('#1F3A5F').setFontColor('#FFFFFF')
       .setFontWeight('bold').setFontSize(10);
  return range;
}

function altRow(sheet, row, cols) {
  var bg = (row % 2 === 0) ? '#F9F8F5' : '#FFFFFF';
  sheet.getRange(row, 1, 1, cols).setBackground(bg).setFontSize(10);
}

// ── Tab setup ─────────────────────────────────────────────────
function setupPlannerTab(sheet) {
  sheet.getRange(1,1).setValue(
    'VISIT PLANNER — Add one row per project per visit type. ' +
    'Script reads this daily to generate schedule and tasks.')
    .setFontWeight('bold').setFontSize(11).setFontColor('#1F3A5F');
  sheet.getRange(1,1,1,8).merge();
  var h = ['Project','Visit Type','Assignee','Frequency',
           'Fixed Day','Fixed Time','Active','Last Site Visit Date','Notes'];
  var hr = sheet.getRange(2,1,1,h.length);
  hr.setValues([h]); styleHeader(hr); sheet.setFrozenRows(2);
  sheet.getRange(3,1).setValue(
    'Visit Types: Site Visit (Architecture) | Site Visit (Interiors) | ' +
    'Client Meeting (Regular)    Frequency: Weekly | Fortnightly | Monthly | None    ' +
    'Col H: Fill last actual visit date for history before system go-live')
    .setFontColor('#888888').setFontStyle('italic').setFontSize(9);
  sheet.getRange(3,1,1,9).merge();
  [200,180,140,100,100,90,70,130,220]
    .forEach(function(w,i){ sheet.setColumnWidth(i+1,w); });
  sheet.setRowHeight(1,28); sheet.setRowHeight(3,20);
}

// ── Load VISIT_PLANNER cadence ────────────────────────────────
function loadCadence(planSheet) {
  var rows = planSheet.getLastRow() > 3
    ? planSheet.getRange(4,1,planSheet.getLastRow()-3,9).getValues()
    : [];
  var cadence = []; // array of cadence entries
  var colIisNext = /next/i.test(String(planSheet.getRange(2, 9).getValue()||''));
  rows.forEach(function(r) {
    var proj   = String(r[0]||'').trim();
    var vType  = String(r[1]||'').trim();
    var active = String(r[6]||'Yes').trim().toLowerCase();
    if (!proj || !vType || active === 'no') return;
    cadence.push({
      project      : proj,
      visitType    : vType,
      assignee     : String(r[2]||'').trim(),
      frequency    : String(r[3]||'').trim(),
      fixedDay     : String(r[4]||'').trim(),
      fixedTime    : String(r[5]||'').trim(),
      // Col G = Active (already checked above)
      manualLastDate: cellDate(r[7]),        // H Last Site Visit Date (manual history)
      // Col I was Notes; since 2026-11 it's "Next Site Visit Date", written by
      // writeNextVisitDates() — so it is no longer copied into task notes.
      notes        : colIisNext ? '' : String(r[8]||'').trim(),
    });
  });
  return cadence;
}

// Real VISIT_PLANNER rows for one assignee — used by member-specific visit
// cadence reporting so it matches the actual planner (project/frequency),
// not a hardcoded guess list.
// TEMP diagnostic (2026-08): tracking down a getWeeklyStats vs getMemberReview
// mismatch — dumps raw TASK_ASSIGNMENTS rows for one member whose done-date
// falls in a range, with the exact columns both scoring functions read.
function debugTaskRows(member, from, to) {
  var s = db();
  var asSheet = s.getSheetByName(ASSIGN_TAB);
  var asRows = asSheet ? asSheet.getDataRange().getValues() : [];
  var asHeaders = asRows[0] ? asRows[0].map(function(h){ return String(h||'').trim(); }) : [];
  var is23 = asHeaders.length >= 23 || asHeaders.indexOf('Actual Completion Date') > -1;
  var C_LAPPR = is23 ? 16 : 15, C_SDT = 14, C_ADT = is23 ? 15 : -1, C_DL = 10, C_NOTES = is23 ? 20 : 19;
  var out = [];
  var m = String(member||'').trim();
  for (var i = 1; i < asRows.length; i++) {
    var r = asRows[i];
    if (String(r[3]||'').trim() !== m) continue;
    var doneDate = (C_ADT > -1 ? cellDate(r[C_ADT]) : '') || cellDate(r[C_SDT]);
    if (!doneDate || doneDate < from || doneDate > to) continue;
    out.push({
      row: i+1, project: String(r[2]||'').trim(), taskType: String(r[4]||'').trim(),
      selfStatus: String(r[13]||'').trim(), leadApproved: String(r[C_LAPPR]||'').trim(),
      selfStatusDateRaw: String(r[C_SDT]||''), actualCompletionDateRaw: C_ADT>-1?String(r[C_ADT]||''):'(n/a col)',
      doneDate: doneDate, deadline: cellDate(r[C_DL]), pts: parseFloat(r[8])||0,
      notes: String(r[C_NOTES]||'').slice(0,60), is23: is23, headerCount: asHeaders.length,
    });
  }
  return out;
}
// Extra DPR-adjacent context for a member-review report: daily mood/blockers
// (DAILY_SUMMARY), billables raised (BILL_REQUESTS), and client feedback
// (FEEDBACK, filtered to the member's own project list) over a date range.
function getMemberExtras(member, fromStr, toStr) {
  var m = String(member || '').trim();
  var from = fromStr || '', to = toStr || '';
  var s = db();
  var out = { mood: [], billables: [], feedback: [] };

  var sumSheet = s.getSheetByName(SUMMARY_TAB);
  if (sumSheet && sumSheet.getLastRow() > 1) {
    var sr = sumSheet.getDataRange().getValues();
    for (var i = 1; i < sr.length; i++) {
      if (String(sr[i][2] || '').trim() !== m) continue;
      var d = cellDate(sr[i][0]);
      if (d < from || d > to) continue;
      out.mood.push({ date: d, moodScore: String(sr[i][7] || ''), blockers: String(sr[i][6] || '').trim() });
    }
  }

  var billSheet = s.getSheetByName(BILL_REQ_TAB);
  if (billSheet && billSheet.getLastRow() > 1) {
    var br = billSheet.getDataRange().getValues();
    for (var j = 1; j < br.length; j++) {
      if (String(br[j][2] || '').trim() !== m) continue;
      var bd = cellDate(br[j][1]);
      if (bd < from || bd > to) continue;
      out.billables.push({ date: bd, project: String(br[j][3] || '').trim(), discipline: String(br[j][4] || '').trim(),
        stage: String(br[j][5] || '').trim(), status: String(br[j][6] || '').trim() });
    }
  }

  // Feedback: FEEDBACK isn't member-attributed, so surface it only for
  // projects that appear in this member's own TASK_ASSIGNMENTS rows in range.
  var asSheet = s.getSheetByName(ASSIGN_TAB);
  var memberProjects = {};
  if (asSheet) {
    var asRows = asSheet.getDataRange().getValues();
    for (var k = 1; k < asRows.length; k++) {
      if (String(asRows[k][3] || '').trim() === m) memberProjects[String(asRows[k][2] || '').trim()] = true;
    }
  }
  var fbSheet = s.getSheetByName(FEEDBACK_TAB);
  if (fbSheet && fbSheet.getLastRow() > 1) {
    var fr = fbSheet.getDataRange().getValues();
    for (var f = 1; f < fr.length; f++) {
      var proj = String(fr[f][4] || '').trim();
      if (!memberProjects[proj]) continue;
      var fd = cellDate(fr[f][2]);
      if (fd < from || fd > to) continue;
      out.feedback.push({
        date: fd, project: proj, overallSatisfaction: fr[f][6], designFunctionality: fr[f][8],
        communication: fr[f][9], problemResolution: fr[f][10], responsiveness: fr[f][11],
        qualityOfWork: fr[f][12], professionalism: fr[f][13], nps: fr[f][15],
        comments: String(fr[f][16] || '').trim(), appraisalOfPerson: String(fr[f][17] || '').trim(),
        referrals: String(fr[f][18] || '').trim(),
      });
    }
  }
  return out;
}
function getVisitPlannerForMember(member) {
  var s = db();
  var planSheet = s.getSheetByName(PLANNER_TAB);
  if (!planSheet) return [];
  var cadence = loadCadence(planSheet);
  var m = String(member || '').trim().toLowerCase();
  return cadence.filter(function(c) { return c.assignee.toLowerCase() === m; });
}

// A Done visit/meeting task counts as a visit that actually happened unless
// it's a director's (Siddharth/Astha) item closed from the approval page with
// no hours logged — that's clearing the task, not visiting (2026-11-23).
function isRealVisitRecord(r) {
  var who = String(r[3]||'').trim();
  if (!DIRECTOR_NAMES[who]) return true;
  return (parseFloat(r[COL_HOURS_TAKEN-1]) || 0) > 0 || !!String(r[COL_SUBMITTED_AT-1]||'').trim();
}

// ── Load visit history from TASK_LOG ─────────────────────────
// Returns: {project: {visitType: [{date, member, pts}]}}
function loadVisitHistory() {
  // Read from TASK_ASSIGNMENTS — approved Done visit tasks only.
  // 2026-08: briefly relaxed to count Pending (not-yet-approved) visits too,
  // so the planner wouldn't go blind during approval lag -- reverted per
  // explicit instruction: "future last visit date should be picked from
  // form logs which are approved visits only." Trust approved records only;
  // approve promptly so the schedule stays accurate.
  var sheet = db().getSheetByName(ASSIGN_TAB);
  var history = {};
  if (!sheet) return history;
  var rows = sheet.getDataRange().getValues();
  var headers = rows[0] ? rows[0].map(function(h){ return String(h||'').trim(); }) : [];
  var is23 = headers.length >= 23;

  for (var i = 1; i < rows.length; i++) {
    var r        = rows[i];
    var proj     = String(r[2]||'').trim();  // C ProjectName
    var tType    = String(r[4]||'').trim();  // E TaskType
    var member   = String(r[3]||'').trim();  // D AssignedTo
    var pts      = parseFloat(r[8])||0;      // I WeightedPts
    var selfStat = String(r[13]||'').trim(); // N SelfStatus
    var approved = String(r[is23?16:15]||'').trim(); // Q LeadApproved
    if (!proj || !isVisitType(tType)) continue;
    if (selfStat !== 'Done' || approved !== 'Yes') continue;
    if (!isRealVisitRecord(r)) continue;
    var dStr = cellDate(r[15]) || cellDate(r[14]) || cellDate(r[is23?18:17]) || '';
    if (!dStr) continue;
    var vType = normaliseVisitType(tType) || tType;
    if (!history[proj]) history[proj] = {};
    if (!history[proj][vType]) history[proj][vType] = [];
    history[proj][vType].push({date:dStr, member:member, pts:pts});
  }
  Object.keys(history).forEach(function(p) {
    Object.keys(history[p]).forEach(function(vt) {
      history[p][vt].sort(function(a,b){ return b.date.localeCompare(a.date); });
    });
  });
  Logger.log('loadVisitHistory: '+Object.keys(history).length+' projects with history');
  return history;
}

// ── Load open visit tasks from TASK_ASSIGNMENTS ───────────────
// Returns: {project+type key: {taskId, deadline}}
function loadOpenVisitTasks() {
  var sheet = db().getSheetByName(ASSIGN_TAB);
  var open  = {};
  if (!sheet) return open;
  var rows = sheet.getDataRange().getValues();
  // Auto-detect 22-col vs 23-col (ActualCompletionDate at P inserts before LeadApproved)
  var headers = rows[0] ? rows[0].map(function(h){ return String(h||'').trim(); }) : [];
  var is23    = headers.length >= 23 || headers.indexOf('Actual Completion Date') > -1;
  var COL_LAPPR = is23 ? 16 : 15; // Q(16) new / P(15) old

  for (var i = 1; i < rows.length; i++) {
    var r       = rows[i];
    var taskId  = String(r[0]||'').trim();           // A
    var proj    = String(r[2]||'').trim();           // C
    var tType   = String(r[4]||'').trim();           // E
    var deadline= cellDate(r[10]);                   // K
    var status  = String(r[13]||'').trim();          // N SelfStatus
    var appr    = String(r[COL_LAPPR]||'').trim();   // Q LeadApproved
    if (!proj || !deadline || !isVisitType(tType)) continue;
    // Completed — skip. Done-but-awaiting-approval counts as done too
    // (2026-11-23): it used to stay "open" and pin the cadence to the old
    // deadline until a lead approved it, so approval lag delayed the next
    // visit. A rejected visit is reopened (SelfStatus back to In Progress),
    // so it is still caught as open.
    if (status === 'Done') continue;
    // Voided / reassigned / parked / closed-off rows aren't open (2026-11-23) —
    // they used to block the cadence forever (Priority 1 in calcNextVisitDate).
    if (status === 'Reassigned' || status === 'Work Not Done' || status.indexOf('Parked') === 0) continue;
    if (status === 'Blocked' && String(r[COL_BLK_DISPO-1]||'').trim() === 'Cancelled') continue;
    // Use raw task type as key — consistent with pushVisitTasks
    var assigneeVal = String(r[3]||'').trim(); // D AssignedTo
    var key     = proj + '||' + tType + '||' + assigneeVal;
    var keyBase = proj + '||' + tType;
    if (!open[keyBase]) open[keyBase] = {taskId:taskId, deadline:deadline, assignee:assigneeVal};
    if (!open[key] || deadline < open[key].deadline) {
      open[key] = {taskId:taskId, deadline:deadline, row:i+1};
    }
  }
  return open;
}

// ── Calculate next visit date for one cadence entry ───────────
// Shared "what was the last visit" resolver — prefers real approved system
// history, falls back to the manually-entered date in VISIT_PLANNER col H
// (used for pre-system-history records, per the tab's own instructions:
// "Fill last actual visit date for history before system go-live").
// 2026-08 bug: buildVisitSchedule already did this fallback correctly, but
// pushVisitTasks and flagMissedVisits didn't -- they only checked approved
// history and defaulted to '' otherwise, so ANY project whose last visit was
// only ever recorded manually (true for virtually every row right after
// VISIT_PLANNER was freshly filled in, since nothing has an approved system
// record yet) got treated as "no visits yet" and scheduled from today+
// frequency instead of manualDate+frequency. For Monthly/Fortnightly cadences
// that pushed the computed date past this week's threshold, so no task ever
// got created for it -- the reason several planned visits appeared to be
// silently skipped after the plan was corrected.
function getEffectiveLastVisitDate(entry, history) {
  var hist = (history[entry.project]||{})[entry.visitType]||[];
  var lastVisit = hist.length > 0 ? hist[0].date : '';
  // 2026-11-23: the LATER of approved history and col H. Col H is rebuilt from
  // every log (DPR tasks + Site Visit / MoM log, see rebuildVisitPlanner) and
  // kept current by updateVisitPlannerLastVisitDate, so it is often newer
  // than the approved-only history (approval lag); preferring the older
  // approved date scheduled visits that had in fact just happened.
  var manual = entry.manualLastDate || '';
  return lastVisit > manual ? lastVisit : manual;
}

// "Tuesday" / "Tue" / "tues" → 0..6 (Sunday 0), or -1.
function dayIndexOf(dayName) {
  var k = String(dayName||'').trim().toLowerCase().slice(0, 3);
  var m = { sun:0, mon:1, tue:2, wed:3, thu:4, fri:5, sat:6 };
  return m.hasOwnProperty(k) ? m[k] : -1;
}
// The given weekday in the Monday–Sunday week containing dayStr.
function weekdayInWeekOf(dayStr, idx) {
  var d = new Date(dayStr + 'T12:00:00');
  var dow = d.getDay(), toMon = dow === 0 ? -6 : 1 - dow;
  var off = idx === 0 ? 6 : idx - 1;
  d.setDate(d.getDate() + toMon + off);
  return cellDate(d);
}

// Keeps VISIT_PLANNER col H (manual "Last Site Visit Date") in sync the
// moment a visit/meeting task is logged, instead of only ever being updated
// by hand. Scheduling itself doesn't strictly depend on this (it already
// prefers real approved history via loadVisitHistory/getEffectiveLastVisitDate
// above) -- this is so the sheet itself is trustworthy to read directly, per
// explicit request (2026-09). Only moves the date FORWARD (never overwrites a
// newer manual/approved date with an older one) and matches project+visitType
// only (not assignee -- "last visit" is per project+type, a VISIT_PLANNER row
// can list several assignees in col C).
//
// 2026-09 fix: was exact-canonical-match only (normaliseVisitType), which
// silently did nothing for the generic labels DPR Field Work and meetlog.html
// actually send ("Site Visit", "Meeting" -- no discipline). Confirmed live:
// a real "Site Visit" logged for a project whose only VISIT_PLANNER row is
// "Site Visit (Architecture)" should have matched (generic defaults to Arch)
// but a *different* real case -- a project's only entry being
// "Site Visit (Interiors)" -- would have silently missed forever, no error,
// nothing to notice. Now tries the exact match first (precise when the
// logged type IS discipline-specific), and if nothing matched, falls back to
// ANY row for that project in the same rate family (site vs meeting, via
// visitFamily -- the same helper createDoneTask already uses to reconcile
// these exact two label shapes). Family fallback can update more than one
// row if a project genuinely has both an Architecture and an Interiors entry
// and the log was generic -- an occasional too-broad update is a far smaller
// problem than the silent no-op this replaces.
function updateVisitPlannerLastVisitDate(project, taskType, visitDateStr) {
  if (!project || !visitDateStr) return;
  var canon = normaliseVisitType(taskType);
  var fam = visitFamily(taskType);
  if (!canon && !fam) return; // not a visit/meeting task type at all
  var sheet = db().getSheetByName(PLANNER_TAB);
  if (!sheet || sheet.getLastRow() <= 3) return;
  var rows = sheet.getRange(4, 1, sheet.getLastRow()-3, 8).getValues();

  function applyTo(i) {
    var curH = cellDate(rows[i][7]);
    if (!curH || visitDateStr > curH) sheet.getRange(4+i, 8).setValue(visitDateStr);
  }

  var matched = false;
  if (canon) {
    for (var i = 0; i < rows.length; i++) {
      if (String(rows[i][0]||'').trim() !== project) continue;
      if (normaliseVisitType(rows[i][1]) !== canon) continue;
      applyTo(i); matched = true;
    }
  }
  if (!matched && fam) {
    for (var j = 0; j < rows.length; j++) {
      if (String(rows[j][0]||'').trim() !== project) continue;
      if (visitFamily(rows[j][1]) !== fam) continue;
      applyTo(j);
    }
  }
}

function calcNextVisitDate(entry, lastVisitDate, openTasks) {
  // Check open task for this specific assignee first, then any assignee
  var assigneeStr = String(entry.assignee||'').split(',')[0].trim();
  // Keys use raw visitType — consistent with loadOpenVisitTasks
  var key     = entry.project + '||' + entry.visitType + '||' + assigneeStr;
  var keyAny  = entry.project + '||' + entry.visitType;

  // Priority 1: existing open task in TASK_ASSIGNMENTS
  var openKey = openTasks[key] ? key : (openTasks[keyAny] ? keyAny : null);
  if (openKey) return {
    date   : openTasks[openKey].deadline,
    taskId : openTasks[openKey].taskId,
    source : 'task',
  };

  var freq    = entry.frequency;
  var freqDays= VISIT_FREQ_DAYS[freq];
  var today   = todayStr();

  // Priority 2: Weekly with fixed day → always next occurrence of that day
  if (freq === 'Weekly' && entry.fixedDay) {
    return {date: nextOccurrenceOfDay(entry.fixedDay), taskId:'', source:'cadence'};
  }

  // Priority 2b (2026-11-23, Siddharth): Fortnightly WITH a fixed day = that
  // weekday every alternate week, counted from the last time it happened:
  // the fixed day in the week two weeks after the last visit/meeting. If that
  // has already passed (missed), it's due on the next fixed day from today
  // (catch up this week) and the rhythm restarts from whenever it's done.
  // No history yet → the next fixed day from today.
  var fIdx = dayIndexOf(entry.fixedDay);
  if (freq === 'Fortnightly' && fIdx > -1) {
    var nextFixed = weekdayInWeekOf(today, fIdx);
    if (nextFixed < today) nextFixed = addDaysToStr(nextFixed, 7);
    var due = lastVisitDate ? weekdayInWeekOf(addDaysToStr(lastVisitDate, 14), fIdx) : nextFixed;
    if (due < today) due = nextFixed;
    return {date: due, taskId:'', source:'cadence'};
  }

  // Priority 3: Interval-based → last actual visit + frequency
  if (freqDays && lastVisitDate) {
    return {date: addDaysToStr(lastVisitDate, freqDays), taskId:'', source:'cadence'};
  }

  // Priority 4: No visits yet → start from today + frequency
  if (freqDays) {
    return {date: addDaysToStr(today, freqDays), taskId:'', source:'cadence'};
  }

  return {date:'', taskId:'', source:'none'};
}

// ── Push visit tasks to TASK_ASSIGNMENTS (3 days before) ──────
function pushVisitTasks(cadence, history, openTasks) {
  var asSheet  = getOrMakeTab(ASSIGN_TAB, writeAssignHeaders);
  var projSheet= db().getSheetByName(PROJECTS_TAB);
  var teamSheet= db().getSheetByName(TEAM_TAB);
  var today    = todayStr();
  // Assign through end of current week (Saturday) so full week visible on Monday
  var todayDate = new Date();
  var dow       = todayDate.getDay(); // 0=Sun,1=Mon...6=Sat
  var daysToSat = dow === 0 ? 6 : 6 - dow; // days until Saturday
  var threshold = addDaysToStr(today, daysToSat);
  var pushed   = 0;

  // Build project → discipline/multiplier map
  var projMap = {};
  if (projSheet) {
    var pRows = projSheet.getDataRange().getValues();
    for (var pi=1; pi<pRows.length; pi++) {
      var pn = String(pRows[pi][1]||'').trim();
      if (pn) projMap[pn] = {disc:String(pRows[pi][3]||''), mult:parseFloat(pRows[pi][4])||1.0};
    }
  }

  // Build name → email map for notifications
  var emailMap = {};
  if (teamSheet) {
    var tRows = teamSheet.getDataRange().getValues();
    for (var ti=1; ti<tRows.length; ti++) {
      var tn = String(tRows[ti][0]||'').trim();
      var te = String(tRows[ti][4]||'').trim();
      if (tn && te) emailMap[tn] = te;
    }
  }

  // TEMP trace (2026-09): investigating cadence entries that pass every
  // calcNextVisitDate check yet never land in TASK_ASSIGNMENTS. Records
  // every push/skip decision this actual run makes -- not a parallel
  // re-implementation like debugVisitPlanner, the real thing -- so
  // getLastPushVisitTasksTrace can show exactly what happened, not what
  // should have happened.
  var trace = [];
  // Notification emails are queued here and sent in ONE separate pass AFTER
  // every appendRow below and its trailing SpreadsheetApp.flush() -- 2026-09
  // fix. Confirmed live (A/B, same real cadence data, twice): with
  // sendVisitNotification firing inline right after each appendRow, 0/18
  // pushes persisted; with it removed from the loop, 18/18 persisted. The
  // exact mechanism is still unclear (a MailApp call -- especially one
  // failing on a pending auth grant -- interleaved with a not-yet-flushed
  // Spreadsheet write appears able to make Apps Script silently drop the
  // write), but the fix holds regardless of mechanism: never call MailApp
  // while a Sheets write from the same loop hasn't been flushed yet.
  var pendingNotifications = [];
  cadence.forEach(function(entry) {
    var lastDate = getEffectiveLastVisitDate(entry, history);
    var hist     = (history[entry.project]||{})[entry.visitType]||[];
    var nextInfo = calcNextVisitDate(entry, lastDate, openTasks);
    var nextDate = nextInfo.date;

    if (!nextDate) { trace.push({project:entry.project, visitType:entry.visitType, skip:'no nextDate'}); return; }
    if (nextDate > threshold) { trace.push({project:entry.project, visitType:entry.visitType, nextDate:nextDate, skip:'after threshold '+threshold}); return; }

    var isOverdue = nextDate < today;
    // An overdue visit is assigned for THIS week (due Saturday) instead of a
    // deadline that has already passed — it used to show as Delayed from the
    // moment it was created (2026-11-23). The note keeps the original due date.
    var dueDate   = isOverdue ? threshold : nextDate;
    var pd        = projMap[entry.project] || {disc:'',mult:1.0};

    // Split comma-separated assignees and create one task per person
    var rawAssignees = String(entry.assignee||'');
    var parts        = rawAssignees.split(',');
    var ai;
    for (ai = 0; ai < parts.length; ai++) {
      var assignee = parts[ai].trim();
      if (!assignee) { trace.push({project:entry.project, visitType:entry.visitType, part:parts[ai], skip:'blank assignee after trim'}); continue; }

      // Per-assignee dedup key
      var key = entry.project + '||' + entry.visitType + '||' + assignee;
      if (openTasks[key]) { trace.push({project:entry.project, visitType:entry.visitType, assignee:assignee, nextDate:nextDate, skip:'openTasks blocked', blockedBy:openTasks[key]}); continue; }
      trace.push({project:entry.project, visitType:entry.visitType, assignee:assignee, nextDate:nextDate, action:'WILL PUSH'});

      var newId   = 'T-'+Utilities.getUuid().substring(0,8).toUpperCase();
      var isVisit = VISIT_TYPES_ARCH.indexOf(entry.visitType) > -1 ||
                    (entry.visitType||'').toLowerCase().indexOf('site visit') > -1;
      // Standard 2 h site visit / 1 h meeting × rate × this assignee's
      // seniority (2026-11-23); replaced by real hours when marked Done.
      var defPts  = defaultVisitPts(entry.visitType, assignee);
      asSheet.appendRow([
        newId,                    // A TaskID
        '',                       // B ProjectID
        entry.project,            // C ProjectName
        assignee,                 // D AssignedTo
        entry.visitType,          // E Stage/TaskType
        1,                        // F Multiplier — not used for visits/meetings (hours × rate × seniority)
        standardVisitHours(entry.visitType), // G = planned hours (real hours replace it when Done)
        1,                        // H Units (always 1 visit unit)
        defPts,                   // I Weighted Pts = planned hours × rate × seniority
        today,                    // J AssignedDate
        dueDate,                  // K Deadline
        '',                       // L Area
        '',                       // M Drawing
        'Not Started',            // N SelfStatus
        '',                       // O SelfStatusDate
        '',                       // P ActualCompletionDate
        'Pending',                // Q LeadApproved
        '',                       // R ApprovedBy
        '',                       // S ApprovalDate
        '',                       // T RevisionTag
        (isOverdue ? 'OVERDUE — was due ' + nextDate + '. ' : '') + (entry.notes||''), // U Notes
        'Auto-scheduled',         // V AssignedBy
        isOverdue ? 'High' : 'Medium', // W Priority
      ]);
      trace[trace.length-1].taskId = newId;
      // Record it as open so flagMissedVisits (same run, same openTasks map)
      // doesn't add a duplicate "MISSED VISIT" task for it (2026-11-23).
      openTasks[key] = {taskId:newId, deadline:dueDate};
      if (!openTasks[entry.project + '||' + entry.visitType]) openTasks[entry.project + '||' + entry.visitType] = {taskId:newId, deadline:dueDate, assignee:assignee};

      pushed++;
      Logger.log('Visit task: '+entry.project+' / '+entry.visitType+' / '+assignee+' due '+nextDate);

      if (emailMap[assignee]) {
        pendingNotifications.push({entry:entry, nextDate:nextDate, hist:hist, isOverdue:isOverdue, email:emailMap[assignee]});
      }
    } // end for assignees
  }); // end cadence.forEach

  // All Sheets writes are done and flushed -- safe to start making MailApp
  // calls now. Each is still individually try/caught inside
  // sendVisitNotification, so one bad address can't skip the rest.
  if (pendingNotifications.length) {
    try { SpreadsheetApp.flush(); } catch (e) {}
    pendingNotifications.forEach(function(n) {
      sendVisitNotification(n.entry, n.nextDate, n.hist, n.isOverdue, n.email);
    });
  }

  Logger.log('Pushed '+pushed+' visit tasks');
  try { CacheService.getScriptCache().put('last_push_visit_trace', JSON.stringify(trace), 1800); } catch (e) {}
  return pushed;
}
function getLastPushVisitTasksTrace() {
  var t = CacheService.getScriptCache().get('last_push_visit_trace');
  return { trace: t ? JSON.parse(t) : null };
}
// TEMP diagnostic (2026-09): raw TASK_ASSIGNMENTS rows for one project, no
// getAllTasks-style status/date derivation in the way -- is the row actually
// in the sheet at all, or does it only look that way in a computed view.
// TEMPORARY diagnostic (2026-09) — dumps raw DAILY_SUMMARY, SITE_EXECUTION and
// TASK_ASSIGNMENTS rows for one member, to explain report numbers that look
// surprising (output vs DPR mismatch, missing DPER days, etc). Remove after use.
function debugMemberWeek(member, mon, sat) {
  var s = db();
  var nameLower = String(member||'').trim().toLowerCase();
  var out = { member: member, mon: mon, sat: sat };

  var sumSheet = s.getSheetByName(SUMMARY_TAB);
  out.dailySummaryRows = [];
  if (sumSheet && sumSheet.getLastRow() > 1) {
    var sRows = sumSheet.getDataRange().getValues();
    for (var i = 1; i < sRows.length; i++) {
      var rName = String(sRows[i][2]||'').trim();
      if (rName.toLowerCase() !== nameLower) continue;
      out.dailySummaryRows.push({ row:i+1, date:String(sRows[i][0]), time:sRows[i][1], name:rName, email:sRows[i][3] });
    }
  }

  var exSheet = s.getSheetByName(SITE_EXEC_TAB);
  out.siteExecRows = [];
  if (exSheet && exSheet.getLastRow() > 1) {
    var eRows = exSheet.getDataRange().getValues();
    for (var j = 1; j < eRows.length; j++) {
      var lead = String(eRows[j][4]||'').trim();
      if (lead.toLowerCase().indexOf(nameLower.split(' ')[0]) === -1) continue;
      out.siteExecRows.push({ row:j+1, date:String(eRows[j][1]), time:String(eRows[j][2]||''),
        project:eRows[j][3], lead:lead, visitDone:eRows[j][5], clientUpdated:eRows[j][17] });
    }
  }

  // MEETING_LOG entries of type "Site Visit" this member logged or attended
  // (a DPER site visit auto-publishes one of these too — cross-check the two).
  var mlSheet = s.getSheetByName(MEETING_LOG_TAB);
  out.meetingLogRows = [];
  if (mlSheet && mlSheet.getLastRow() > 1) {
    var mRows = mlSheet.getDataRange().getValues();
    for (var m = 1; m < mRows.length; m++) {
      if (String(mRows[m][15]||'').trim() === 'Deleted') continue;
      var mType = String(mRows[m][3]||'').trim();
      if (mType.toLowerCase().indexOf('site visit') === -1) continue;
      var who = (String(mRows[m][5]||'')+','+String(mRows[m][6]||'')).toLowerCase();
      if (who.indexOf(nameLower.split(' ')[0]) === -1) continue;
      out.meetingLogRows.push({ row:m+1, date:String(mRows[m][1]), time:String(mRows[m][2]||''),
        project:mRows[m][4], loggedBy:mRows[m][5], team:mRows[m][6], durationHrs:mRows[m][11],
        status:mRows[m][15] });
    }
  }

  var asSheet = s.getSheetByName(ASSIGN_TAB);
  out.taskRows = [];
  if (asSheet && asSheet.getLastRow() > 1) {
    var aRows = asSheet.getDataRange().getValues();
    var aHdrs = aRows[0] ? aRows[0].map(function(h){ return String(h||'').trim(); }) : [];
    var is23  = aHdrs.length >= 23 || aHdrs.indexOf('Actual Completion Date') > -1;
    var C_ACT = is23 ? 15 : -1, C_STAT = 14, C_APPR = is23 ? 16 : 15, C_NOTES = is23 ? 20 : 19;
    for (var k = 1; k < aRows.length; k++) {
      var to = String(aRows[k][3]||'').trim();
      if (to.toLowerCase() !== nameLower) continue;
      var doneDate = (C_ACT > -1 ? cellDate(aRows[k][C_ACT]) : '') || cellDate(aRows[k][C_STAT]);
      var appr = String(aRows[k][C_APPR]||'').trim();
      var selfStatus = String(aRows[k][13]||'').trim();
      out.taskRows.push({ row:k+1, project:aRows[k][2], taskType:aRows[k][4], pts:aRows[k][8],
        assignedDate:String(aRows[k][9]), deadline:String(aRows[k][10]), selfStatus:selfStatus,
        doneDate:doneDate, leadApproved:appr, notes:String(aRows[k][C_NOTES]||'') });
    }
  }

  return out;
}

// Every cell of one TASK_ASSIGNMENTS row, labelled by column letter + header
// (manager diagnostic) — for spotting column-shifted rows.
function debugTaskRowRaw(taskId) {
  var sheet = db().getSheetByName(ASSIGN_TAB);
  if (!sheet) return { error: 'no sheet' };
  var rows = sheet.getDataRange().getValues(), hdr = rows[0];
  for (var i = 1; i < rows.length; i++) {
    if (String(rows[i][0]||'').trim() !== String(taskId||'').trim()) continue;
    var out = {};
    rows[i].forEach(function(v, c){ var L = c < 26 ? String.fromCharCode(65+c) : 'A'+String.fromCharCode(65+c-26); out[L+' '+String(hdr[c]||'').slice(0,18)] = v instanceof Date ? cellDate(v) : String(v); });
    return { row: i+1, cells: out };
  }
  return { error: 'not found' };
}
function debugRawTaskRows(project) {
  var sheet = db().getSheetByName(ASSIGN_TAB);
  if (!sheet) return { rowCount: 0, rows: [] };
  var rows = sheet.getDataRange().getValues();
  var out = [];
  for (var i = 1; i < rows.length; i++) {
    if (String(rows[i][2]||'').trim() !== project) continue;
    out.push({ row:i+1, taskId:rows[i][0], assignedTo:rows[i][3], taskType:rows[i][4],
      assignedDate:String(rows[i][9]), deadline:String(rows[i][10]), selfStatus:rows[i][13],
      assignedBy:rows[i][21] });
  }
  return { sheetLastRow: sheet.getLastRow(), rowCount: out.length, rows: out };
}

// ── Flag missed visits in VISIT_SCHEDULE ─────────────────────
// Returns the list of missed entries (2026-08: previously only Logger.log'd,
// invisible to anyone not reading Apps Script execution logs -- now returned
// so syncVisitSchedule can email a digest to the owner/managers).
function flagMissedVisits(cadence, history, openTasks) {
  var asSheet = db().getSheetByName(ASSIGN_TAB);
  var today   = todayStr();
  var missed  = 0;
  var missedList = [];

  cadence.forEach(function(entry) {
    var key      = entry.project + '||' + entry.visitType;
    var freqDays = VISIT_FREQ_DAYS[entry.frequency] || 14;
    var lastDate = getEffectiveLastVisitDate(entry, history);
    var nextInfo = calcNextVisitDate(entry, lastDate, openTasks);
    var nextDate = nextInfo.date;
    if (!nextDate) return;

    // Missed = next date passed by more than 1 full frequency cycle
    var daysOverdue = daysDiff(nextDate, today);
    if (!daysOverdue || daysOverdue <= freqDays) return;

    missed++;
    missedList.push({ project:entry.project, visitType:entry.visitType, assignee:entry.assignee,
      dueDate:nextDate, daysOverdue:daysOverdue, frequency:entry.frequency });
    Logger.log('MISSED: '+entry.project+' / '+entry.visitType+
               ' was due '+nextDate+', '+daysOverdue+'d overdue');

    // Create overdue task if no open task exists
    if (!openTasks[key] && asSheet) {
      var pd    = {};
      var proj2 = db().getSheetByName(PROJECTS_TAB);
      if (proj2) {
        var pRows = proj2.getDataRange().getValues();
        for (var pi=1; pi<pRows.length; pi++) {
          if (String(pRows[pi][1]||'').trim()===entry.project) {
            pd={disc:String(pRows[pi][3]||''),mult:parseFloat(pRows[pi][4])||1.0};
            break;
          }
        }
      }
      var newId='T-'+Utilities.getUuid().substring(0,8).toUpperCase();
      asSheet.appendRow([
        newId,                    // A TaskID
        '',                       // B ProjectID
        entry.project,            // C ProjectName
        entry.assignee,           // D AssignedTo
        entry.visitType,          // E Stage/TaskType
        1,                        // F Multiplier — not used for visits/meetings
        standardVisitHours(entry.visitType), // G = planned hours (2026-11-23)
        1,                        // H Units (always 1 visit unit)
        defaultVisitPts(entry.visitType, String(entry.assignee||'').split(',')[0].trim()), // I planned hours × rate × seniority
        today,                    // J AssignedDate
        today,                    // K Deadline = today (overdue)
        '',                       // L Area
        '',                       // M Drawing
        'Not Started',            // N SelfStatus
        '',                       // O SelfStatusDate
        '',                       // P ActualCompletionDate
        'Pending',                // Q LeadApproved
        '',                       // R ApprovedBy
        '',                       // S ApprovalDate
        '',                       // T RevisionTag
        'MISSED VISIT — was due '+nextDate+'. '+(entry.notes||''), // U Notes
        'Auto-scheduled',         // V AssignedBy
        'High',                   // W Priority
      ]);
    }
  });

  Logger.log('Missed visits flagged: '+missed);
  return missedList;
}

// ── Assigned visit/meeting tasks sitting incomplete 48h+ past their
// deadline (2026-09, explicit request) ─────────────────────────────
// Distinct from flagMissedVisits above: that one is about the CADENCE never
// getting a task pushed at all (fires only after a full frequency cycle,
// e.g. a week+). This is about a task that WAS pushed/assigned and is just
// sitting un-actioned -- the assignee never marked it Done. Runs every
// syncVisitSchedule pass (daily); not deduped, so it repeats daily for as
// long as a task stays overdue, same as notifyMissedVisits below -- once
// it's marked Done it drops out on the very next run.
// Team visit emails are OFF (2026-12-30, Siddharth): no task reminders to the
// team until tasks and deadlines are cleaned up. Set to true to resume. The
// digests to Siddharth/Astha are not affected.
var TEAM_VISIT_EMAILS_ON = false;
function checkOverdueAssignedVisits(){
  var sheet = db().getSheetByName(ASSIGN_TAB);
  if (!sheet || sheet.getLastRow() < 2) return [];
  var rows = sheet.getDataRange().getValues();
  var today = todayStr();
  var teamSheet = db().getSheetByName(TEAM_TAB);
  var emailMap = {};
  if (teamSheet) {
    var tRows = teamSheet.getDataRange().getValues();
    for (var ti=1; ti<tRows.length; ti++) {
      var tn = String(tRows[ti][0]||'').trim(), te = String(tRows[ti][4]||'').trim();
      if (tn && te) emailMap[tn] = te;
    }
  }
  var overdue = [];
  for (var i = 1; i < rows.length; i++) {
    var r = rows[i];
    var taskType = String(r[4]||'').trim();
    if (!isVisitTask(taskType)) continue;
    var selfStatus = String(r[13]||'').trim();
    if (selfStatus === 'Done') continue; // completed (even if not yet approved) -- not what this checks
    var disposition = String(r[COL_BLK_DISPO-1]||'').trim();
    if (disposition) continue; // Parked/Reassigned/Cancelled/etc — no longer actively pending
    var deadline = cellDate(r[10]); // K
    if (!deadline) continue;
    var daysOver = daysDiff(deadline, today);
    if (daysOver == null || daysOver < 2) continue; // < 48h
    var member = String(r[3]||'').trim();
    overdue.push({ row:i+1, taskId:String(r[0]||''), project:String(r[2]||'').trim(), taskType:taskType,
      member:member, deadline:deadline, daysOverdue:daysOver, email:emailMap[member]||'' });
  }
  if (!overdue.length) return overdue;

  // Per-assignee reminder — group by member so one person doesn't get 3
  // separate emails for 3 overdue visits.
  var byMember = {};
  overdue.forEach(function(o){ (byMember[o.member]=byMember[o.member]||[]).push(o); });
  Object.keys(byMember).forEach(function(member){
    var email = byMember[member][0].email;
    if (!email || !TEAM_VISIT_EMAILS_ON) return;
    var items = byMember[member];
    var rowsHtml = items.map(function(o){
      return '<tr><td style="padding:6px 8px;border-bottom:1px solid #E2DFD8">'+mlEsc(o.project)+'</td>'
        + '<td style="padding:6px 8px;border-bottom:1px solid #E2DFD8">'+mlEsc(o.taskType)+'</td>'
        + '<td style="padding:6px 8px;border-bottom:1px solid #E2DFD8;color:#8B2020;font-weight:bold">'+mlEsc(o.deadline)+' ('+o.daysOverdue+'d overdue)</td></tr>';
    }).join('');
    var body = '<div style="font-family:Arial,sans-serif;max-width:520px;margin:0 auto">'
      + '<div style="background:#8B2020;padding:16px 22px;border-radius:8px 8px 0 0">'
      + '<p style="color:#fff;font-size:15px;font-weight:bold;margin:0">⚠ '+items.length+' visit/meeting task'+(items.length===1?'':'s')+' not marked done</p>'
      + '<p style="color:rgba(255,255,255,.7);font-size:11px;margin:4px 0 0">Ideaform Design Studio</p></div>'
      + '<div style="background:#fff;padding:16px 22px;border:1px solid #E2DFD8;border-top:none;border-radius:0 0 8px 8px">'
      + '<table style="width:100%;border-collapse:collapse;font-size:12.5px">'
      + '<tr style="text-align:left;color:#6B6860;font-size:10.5px;text-transform:uppercase"><th style="padding:6px 8px">Project</th><th style="padding:6px 8px">Type</th><th style="padding:6px 8px">Was due</th></tr>'
      + rowsHtml + '</table>'
      + '<p style="font-size:11px;color:#9E9B94;margin:16px 0 0">Mark these done in your DPR form once completed, so they can be reviewed and scored.</p>'
      + '</div></div>';
    try {
      MailApp.sendEmail(email, '[IDS] '+items.length+' visit/meeting task'+(items.length===1?'':'s')+' overdue 48h+', '', {htmlBody:body});
    } catch(e) { Logger.log('checkOverdueAssignedVisits reminder failed for '+member+': '+e); }
  });

  // Manager digest — same list, one email.
  var mgRows = overdue.map(function(o){
    return '<tr><td style="padding:6px 8px;border-bottom:1px solid #E2DFD8">'+mlEsc(o.member)+'</td>'
      + '<td style="padding:6px 8px;border-bottom:1px solid #E2DFD8">'+mlEsc(o.project)+'</td>'
      + '<td style="padding:6px 8px;border-bottom:1px solid #E2DFD8">'+mlEsc(o.taskType)+'</td>'
      + '<td style="padding:6px 8px;border-bottom:1px solid #E2DFD8;color:#8B2020;font-weight:bold">'+mlEsc(o.deadline)+' ('+o.daysOverdue+'d overdue)</td></tr>';
  }).join('');
  var mgBody = '<div style="font-family:Arial,sans-serif;max-width:600px;margin:0 auto">'
    + '<div style="background:#8B2020;padding:16px 22px;border-radius:8px 8px 0 0">'
    + '<p style="color:#fff;font-size:15px;font-weight:bold;margin:0">⚠ '+overdue.length+' visit/meeting task'+(overdue.length===1?'':'s')+' overdue 48h+</p>'
    + '<p style="color:rgba(255,255,255,.7);font-size:11px;margin:4px 0 0">Ideaform Design Studio — assigned but not marked done</p></div>'
    + '<div style="background:#fff;padding:16px 22px;border:1px solid #E2DFD8;border-top:none;border-radius:0 0 8px 8px">'
    + '<table style="width:100%;border-collapse:collapse;font-size:12.5px">'
    + '<tr style="text-align:left;color:#6B6860;font-size:10.5px;text-transform:uppercase"><th style="padding:6px 8px">Member</th><th style="padding:6px 8px">Project</th><th style="padding:6px 8px">Type</th><th style="padding:6px 8px">Was due</th></tr>'
    + mgRows + '</table></div></div>';
  try {
    var recipients = Object.keys(MANAGER_EMAILS).filter(function(e){ return e.indexOf('@ideaform.in')>-1 || e==='sidinani14@gmail.com' || e==='astha.uch@gmail.com'; });
    MailApp.sendEmail({ to: recipients.join(','), subject: '[IDS] '+overdue.length+' visit/meeting task'+(overdue.length===1?'':'s')+' overdue 48h+', htmlBody: mgBody });
  } catch(e) { Logger.log('checkOverdueAssignedVisits manager digest failed: '+e); }

  return overdue;
}

// One digest email to Siddharth/Astha listing every missed visit — sent by
// syncVisitSchedule (daily 7 AM trigger) whenever the list is non-empty.
// Only fires when there's something to report; no email on a clean day.
function notifyMissedVisits(missedList){
  if (!missedList || !missedList.length) return;
  var rows = missedList.map(function(m){
    return '<tr><td style="padding:6px 8px;border-bottom:1px solid #E2DFD8">'+mlEsc(m.project)+'</td>'
      + '<td style="padding:6px 8px;border-bottom:1px solid #E2DFD8">'+mlEsc(m.visitType)+'</td>'
      + '<td style="padding:6px 8px;border-bottom:1px solid #E2DFD8">'+mlEsc(m.assignee)+'</td>'
      + '<td style="padding:6px 8px;border-bottom:1px solid #E2DFD8;color:#8B2020;font-weight:bold">'+mlEsc(m.dueDate)+' ('+m.daysOverdue+'d overdue)</td></tr>';
  }).join('');
  var body = '<div style="font-family:Arial,sans-serif;max-width:600px;margin:0 auto">'
    + '<div style="background:#8B2020;padding:16px 22px;border-radius:8px 8px 0 0">'
    + '<p style="color:#fff;font-size:15px;font-weight:bold;margin:0">⚠ '+missedList.length+' Missed Site Visit'+(missedList.length===1?'':'s')+'</p>'
    + '<p style="color:rgba(255,255,255,.7);font-size:11px;margin:4px 0 0">Ideaform Design Studio — Visit Schedule</p></div>'
    + '<div style="background:#fff;padding:16px 22px;border:1px solid #E2DFD8;border-top:none;border-radius:0 0 8px 8px">'
    + '<table style="width:100%;border-collapse:collapse;font-size:12.5px">'
    + '<tr style="text-align:left;color:#6B6860;font-size:10.5px;text-transform:uppercase"><th style="padding:6px 8px">Project</th><th style="padding:6px 8px">Type</th><th style="padding:6px 8px">Assignee</th><th style="padding:6px 8px">Was due</th></tr>'
    + rows + '</table>'
    + '<p style="font-size:11px;color:#9E9B94;margin:16px 0 0">An overdue task has been auto-created for each of these in the Task Dashboard, flagged High priority.</p>'
    + '</div></div>';
  var recipients = Object.keys(MANAGER_EMAILS).filter(function(e){ return e.indexOf('@ideaform.in')>-1 || e==='sidinani14@gmail.com' || e==='astha.uch@gmail.com'; });
  try {
    MailApp.sendEmail({ to: recipients.join(','), subject: '[IDS] '+missedList.length+' missed site visit'+(missedList.length===1?'':'s'), htmlBody: body });
    Logger.log('Missed-visit digest sent to: '+recipients.join(','));
  } catch(e) { Logger.log('Missed-visit digest failed: '+e); }
}

// ── Send email notification to assignee ───────────────────────
function sendVisitNotification(entry, nextDate, hist, isOverdue, email) {
  if (!TEAM_VISIT_EMAILS_ON) return;
  var lastVisit  = hist.length>0 ? hist[0] : null;
  var lastDateStr= lastVisit ? lastVisit.date+' — '+lastVisit.member : 'No previous visit on record';
  var daysSinceLast = lastVisit ? daysDiff(lastVisit.date, todayStr()) : null;

  var subject = '[IDS] '+(isOverdue?'OVERDUE: ':'')+
    entry.visitType+' due — '+entry.project+' — '+nextDate;

  var body = '<div style="font-family:Arial,sans-serif;max-width:520px;margin:0 auto">';
  body += '<div style="background:#1F3A5F;padding:18px 24px;border-radius:8px 8px 0 0">';
  body += '<p style="color:#fff;font-size:15px;font-weight:bold;margin:0">Ideaform Design Studio</p>';
  body += '<p style="color:rgba(255,255,255,.55);font-size:11px;margin:4px 0 0">Visit Reminder</p>';
  body += '</div>';
  body += '<div style="background:#fff;padding:20px 24px;border:1px solid #E2DFD8;border-top:none;border-radius:0 0 8px 8px">';
  if (isOverdue) {
    body += '<div style="background:#FDEAEA;border:1px solid #f0a0a0;border-radius:6px;padding:10px 14px;margin-bottom:16px">';
    body += '<p style="color:#8B2020;font-weight:bold;margin:0">⚠ OVERDUE VISIT</p></div>';
  }
  body += '<table style="width:100%;border-collapse:collapse;font-size:13px">';
  var rows2 = [
    ['Project',      entry.project],
    ['Visit type',   entry.visitType],
    ['Due date',     nextDate+(entry.fixedTime?' at '+entry.fixedTime:'')],
    ['Assigned to',  entry.assignee],
    ['Frequency',    entry.frequency],
    ['Last visit',   lastDateStr+(daysSinceLast!==null?' ('+daysSinceLast+' days ago)':'')],
  ];
  if (entry.notes) rows2.push(['Notes', entry.notes]);
  rows2.forEach(function(rv) {
    body += '<tr><td style="padding:7px 0;color:#6B6860;width:110px">'+rv[0]+'</td>';
    body += '<td style="padding:7px 0;font-weight:500;color:#1A1917">'+rv[1]+'</td></tr>';
  });
  body += '</table>';
  body += '<p style="font-size:11px;color:#9E9B94;margin:20px 0 0">Mark this visit done in your DPR form when completed. Points are calculated based on visit duration.</p>';
  body += '</div></div>';

  try {
    MailApp.sendEmail(email, subject, '', {htmlBody:body});
    Logger.log('Email sent to '+entry.assignee+' ('+email+')');
  } catch(e) {
    Logger.log('Email failed for '+entry.assignee+': '+e);
  }
}

// ONE-OFF (2026-09): backfills the default visit/meeting placeholder points
// (defaultVisitPts) onto tasks that were auto-created BEFORE that default
// existed, so they don't stay stuck showing 0 on the dashboard/heatmap
// until someone happens to log hours. Only touches 'Not Started' rows
// (never anything with real progress or a resolution) whose current
// weighted points are still exactly 0 -- a task that already has real
// hours-based points, or a manually-corrected value, is left alone.
function backfillVisitDefaultPts(){
  var sheet = db().getSheetByName(ASSIGN_TAB);
  if (!sheet || sheet.getLastRow() < 2) return {status:'ok', updated:0};
  var rows = sheet.getDataRange().getValues();
  var updated = 0, details = [];
  for (var i = 1; i < rows.length; i++) {
    var r = rows[i];
    var taskType = String(r[4]||'').trim();
    var fam = visitFamily(taskType);
    if (!fam) continue;
    var selfStatus = String(r[13]||'').trim();
    if (selfStatus !== 'Not Started') continue;
    var curPts = parseFloat(r[8]) || 0;
    if (curPts !== 0) continue;
    var defPts = defaultVisitPts(taskType, String(r[3]||'').trim());
    sheet.getRange(i+1, 7).setValue(defPts); // G Stage Base Pts
    sheet.getRange(i+1, 9).setValue(defPts); // I Weighted Pts
    updated++;
    details.push({row:i+1, project:String(r[2]||''), taskType:taskType, assignedTo:String(r[3]||''), newPts:defPts});
  }
  return {status:'ok', updated:updated, details:details};
}

// ONE-OFF (2026-08): VISIT_PLANNER was just corrected (project names, team,
// frequency, days, last-visit dates) after being wrong for a while. Every
// visit task auto-created off the OLD plan is now stale AND actively blocks
// the corrected plan from taking effect: calcNextVisitDate's Priority 1
// treats any existing open task as "already scheduled" and just echoes its
// old deadline, so pushVisitTasks would silently do nothing for any
// project+type+assignee that still has a stale task sitting open.
// Deletes ONLY visit-type tasks with SelfStatus 'Not Started' (never
// touched) or blank — anything with real progress (In Progress, Blocked)
// or a resolution (Done, Parked, Reassigned, Work Not Done) is left
// completely alone, so no completed/approved work and no in-progress work
// can ever be removed by this. Then re-runs the full sync so
// VISIT_SCHEDULE and freshly pushed tasks reflect the corrected plan,
// including due dates in the past (which show as Delayed, as intended).
// Run ONCE from the Apps Script editor (select this function → Run) — not
// wired to any web-app route, so the team can't trigger it by accident.
function cleanupPendingVisitTasksAndResync(){
  var sheet = db().getSheetByName(ASSIGN_TAB);
  if (!sheet) return {status:'error', message:'TASK_ASSIGNMENTS not found'};
  var rows = sheet.getDataRange().getValues();
  var toDelete = [];   // 1-indexed sheet row numbers
  var removed  = [];   // audit trail — logged AND returned before anything is deleted
  for (var i = 1; i < rows.length; i++){
    var r = rows[i];
    var taskType   = String(r[4]||'').trim();
    var selfStatus = String(r[13]||'').trim();
    if (!isVisitTask(taskType)) continue;
    if (selfStatus !== 'Not Started' && selfStatus !== '') continue;
    toDelete.push(i+1);
    removed.push({ row:i+1, taskId:String(r[0]||''), project:String(r[2]||''),
      assignee:String(r[3]||''), taskType:taskType, deadline:cellDate(r[10]) });
  }
  Logger.log('cleanupPendingVisitTasksAndResync: about to remove '+removed.length+' stale pending visit tasks:');
  Logger.log(JSON.stringify(removed, null, 2));

  // Delete bottom-to-top so earlier row numbers in toDelete stay valid.
  toDelete.sort(function(a,b){ return b-a; });
  toDelete.forEach(function(r){ sheet.deleteRow(r); });

  syncVisitSchedule();

  Logger.log('cleanupPendingVisitTasksAndResync complete: removed '+removed.length+', schedule resynced.');
  return { status:'ok', removedCount:removed.length, removed:removed };
}

// TEMP diagnostic (2026-09): why did newly-added VISIT_PLANNER rows not push
// a TASK_ASSIGNMENTS task after a sync? Shows exactly what loadCadence()
// picked up and what calcNextVisitDate() computed for each entry, plus the
// threshold pushVisitTasks() checks against -- lets you tell "not due until
// later" (correct, no bug) apart from "silently dropped" (a real bug) at a
// glance instead of guessing from the sheet UI.
function debugVisitPlanner() {
  var planSheet = getOrMakeTab(PLANNER_TAB, setupPlannerTab);
  var cadence   = loadCadence(planSheet);
  var history   = loadVisitHistory();
  var openTasks = loadOpenVisitTasks();
  var today     = todayStr();
  var todayDate = new Date();
  var dow       = todayDate.getDay();
  var daysToSat = dow === 0 ? 6 : 6 - dow;
  var threshold = addDaysToStr(today, daysToSat);

  var rows = cadence.map(function(entry) {
    var lastDate = getEffectiveLastVisitDate(entry, history);
    var nextInfo = calcNextVisitDate(entry, lastDate, openTasks);
    var willPush = !!nextInfo.date && nextInfo.date <= threshold;
    return {
      project: entry.project, visitType: entry.visitType, assignee: entry.assignee,
      frequency: entry.frequency, fixedDay: entry.fixedDay, manualLastDate: entry.manualLastDate,
      effectiveLastDate: lastDate, computedNextDate: nextInfo.date, nextDateSource: nextInfo.source,
      wouldPushThisSync: willPush,
      reasonSkipped: nextInfo.date ? (willPush ? '' : 'next date ' + nextInfo.date + ' is after this week\'s threshold (' + threshold + ')')
                                    : 'no computable next date (no frequency match / no last-visit history)',
    };
  });
  return { today: today, threshold: threshold, cadenceCount: cadence.length, rows: rows };
}

// 2026-09: syncVisitSchedule is the trigger handler itself (fires directly
// off the time-driven trigger, nothing else wraps it). Before this fix, an
// uncaught exception anywhere inside it -- most plausibly withLock() timing
// out under contention, since 2026-08 made that throw instead of silently
// proceeding unprotected -- aborted the whole run with zero visible symptom
// to the team: no tasks pushed, no missed-visit digest, nothing but Apps
// Script's own default failure notification (easy to miss, and depends on
// the owner's notification settings). This is very likely why a Monday's
// visits/meetings sometimes never got assigned at all with no one noticing
// until the week was half over. Now the whole body is one try/catch that
// guarantees a visible email to managers on failure, same delivery path as
// every other digest in this file.
function syncVisitSchedule() {
  try {
    syncVisitScheduleInner();
  } catch (err) {
    Logger.log('syncVisitSchedule FAILED: ' + err + (err && err.stack ? '\n'+err.stack : ''));
    try {
      var recipients = Object.keys(MANAGER_EMAILS).filter(function(e){ return e.indexOf('@ideaform.in')>-1 || e==='sidinani14@gmail.com' || e==='astha.uch@gmail.com'; });
      MailApp.sendEmail({ to: recipients.join(','), subject: '[IDS] Visit schedule sync FAILED',
        htmlBody: '<p style="font-family:Arial,sans-serif;font-size:13px">Today\'s automatic site visit/meeting scheduling run failed and did NOT push this week\'s tasks. '
          + 'Error: <code>' + mlEsc(String(err)) + '</code></p>'
          + '<p style="font-family:Arial,sans-serif;font-size:12px;color:#6B6860">Fix from the Apps Script editor, then run <code>syncVisitSchedule</code> manually (or use the manager-only "syncVisitSchedule" action) to catch up.</p>' });
    } catch (e2) { Logger.log('syncVisitSchedule failure-notification also failed: ' + e2); }
  }
}

function syncVisitScheduleInner() {
  Logger.log('=== syncVisitSchedule: '+new Date().toISOString()+' ===');

  // Reconcile stalled-project parks every run (park new, revive un-stalled).
  try { var rc = reconcileStalledParks(); Logger.log('reconcileStalledParks: '+JSON.stringify(rc)); }
  catch(e){ Logger.log('reconcileStalledParks error: '+e); }

  var planSheet = getOrMakeTab(PLANNER_TAB, setupPlannerTab);

  // 1. Load all data
  var cadence   = loadCadence(planSheet);
  var history   = loadVisitHistory();
  var openTasks = loadOpenVisitTasks();

  Logger.log('Cadence entries: '+cadence.length);

  if (cadence.length === 0) {
    Logger.log('No active cadence rows in VISIT_PLANNER — add projects to get started');
    return;
  }

  // VISIT_SCHEDULE removed (2026-09) — it was a fully-derived status board
  // (next date/overdue/days-overdue/linked task) that nothing in the app
  // ever displayed, plus a col-F manual-override that nobody used either
  // (confirmed: dropped by explicit choice, not just unused-so-far). Every
  // number it used to compute is derived straight from VISIT_PLANNER +
  // visit history below — removing the tab changes no scheduling behavior.

  // 2+3. Push tasks for visits due within 3 days + flag missed visits/create
  // overdue tasks — both append rows to TASK_ASSIGNMENTS via plain appendRow.
  // 2026-08 fix: this ran unlocked (syncVisitSchedule fires from a daily 7am
  // trigger, and was also run manually mid-week), while every doPost form
  // handler that also appends to TASK_ASSIGNMENTS (createDoneTask, Field Work,
  // Done Tasks) goes through withLock. appendRow is NOT atomic (it reads
  // last-row then writes) — an unlocked appendRow racing a locked one can
  // land on the same row and silently clobber it with no error either side.
  // This is very likely why several team members' self-logged site
  // visits/meetings never reached TASK_ASSIGNMENTS despite the form
  // reporting success. Wrapping the writes here in the same lock that form
  // submissions use makes them mutually exclusive again.
  var missedList = [];
  withLock(function(){
    pushVisitTasks(cadence, history, openTasks);
    missedList = flagMissedVisits(cadence, history, openTasks);
  });
  try { writeNextVisitDates(planSheet); } catch(e) { Logger.log('writeNextVisitDates error: '+e); }
  try { notifyMissedVisits(missedList); } catch(e) { Logger.log('notifyMissedVisits error: '+e); }
  try { checkOverdueAssignedVisits(); } catch(e) { Logger.log('checkOverdueAssignedVisits error: '+e); }

  Logger.log('=== syncVisitSchedule complete ===');
}

// VISIT_PLANNER col I "Next Site Visit Date" (added by Siddharth, 2026-11):
// the date the scheduler has the next visit/meeting down for — the open
// task's deadline if one exists, else the cadence date. Inactive rows blank.
// Only runs when the col I header says "Next…", so an old Notes column is
// never overwritten.
function writeNextVisitDates(planSheet) {
  if (!planSheet || planSheet.getLastRow() < 4) return;
  if (!/next/i.test(String(planSheet.getRange(2, 9).getValue()||''))) return;
  var history = loadVisitHistory(), openTasks = loadOpenVisitTasks();
  var rows = planSheet.getRange(4, 1, planSheet.getLastRow()-3, 8).getValues();
  var vals = rows.map(function(r){
    var proj = String(r[0]||'').trim(), vt = String(r[1]||'').trim();
    if (!proj || !vt || String(r[6]||'Yes').trim().toLowerCase() === 'no') return [''];
    var entry = { project:proj, visitType:vt, assignee:String(r[2]||'').trim(), frequency:String(r[3]||'').trim(),
      fixedDay:String(r[4]||'').trim(), manualLastDate:cellDate(r[7]) };
    return [calcNextVisitDate(entry, getEffectiveLastVisitDate(entry, history), openTasks).date || ''];
  });
  planSheet.getRange(4, 9, vals.length, 1).setValues(vals);
}

// One-off (2026-11-23): give already-assigned, not-yet-started visit/meeting
// tasks the new planned points (2 h site visit / 1 h meeting × rate × the
// assignee's seniority, no project multiplier). Only Not Started rows —
// anything with progress or reported hours is left alone.
function restampOpenVisitTaskPts() {
  var sheet = db().getSheetByName(ASSIGN_TAB), rows = sheet.getDataRange().getValues(), out = [];
  for (var i = 1; i < rows.length; i++) {
    var r = rows[i], type = String(r[4]||'').trim(), st = String(r[13]||'').trim();
    if (!visitFamily(type) && !isVisitType(type)) continue;
    if (st !== 'Not Started' && st !== '') continue;
    var hrs = standardVisitHours(type), who = String(r[3]||'').trim();
    if (!hrs || !who) continue;
    var pts = defaultVisitPts(type, who);
    if ((parseFloat(r[8])||0) === pts && (parseFloat(r[6])||0) === hrs && (parseFloat(r[5])||0) === 1) continue;
    sheet.getRange(i+1, 6, 1, 4).setValues([[1, hrs, 1, pts]]);   // F mult · G hours · H units · I pts
    out.push(String(r[0]) + ' · ' + r[2] + ' · ' + type + ' · ' + who + ' · ' + (parseFloat(r[8])||0) + ' → ' + pts);
  }
  try { CacheService.getScriptCache().remove('c_getAllTasks'); } catch (e) {}
  return { status:'ok', updated: out.length, rows: out };
}

// ── Rebuild VISIT_PLANNER "Last Site Visit Date" from the real logs ──────
// (2026-11-23, Siddharth, after reworking the planner.) For every planner
// row, col H = the latest date that project had a site visit (Site Visit
// rows) or client meeting (Client Meeting rows), from:
//   • TASK_ASSIGNMENTS visit/meeting tasks marked Done (DPR / DPER / CRM —
//     approved or awaiting approval; rejected ones don't count),
//   • MEETING_LOG (Site Visit / MoM log), any status except deleted,
//   • SITE_EXECUTION (DPER) rows with Site Visit Done = Yes.
// A log that names a discipline (Architecture / Interiors) only counts for
// that row; a generic "Site Visit" / "Meeting" counts for every site / meeting
// row of the project. Dry run by default; apply = write col H, void the old
// Not-Started auto-scheduled visit tasks (they'd otherwise pin the old dates
// — calcNextVisitDate Priority 1) and run the scheduler.
function rebuildVisitPlanner(apply, opts) {
  opts = opts || {};
  var s = db(), today = todayStr();
  var plan = s.getSheetByName(PLANNER_TAB);
  if (!plan || plan.getLastRow() < 4) return { status:'error', message:'VISIT_PLANNER has no rows' };
  var header = plan.getRange(2, 1, 1, 9).getValues()[0].map(function(x){ return String(x||'').trim(); });
  var pRows = plan.getRange(4, 1, plan.getLastRow()-3, 9).getValues();
  var norm = function(x){ return String(x||'').trim().toLowerCase().replace(/\s+/g, ' '); };
  var specific = function(t){ t = String(t||'').toLowerCase();
    return t.indexOf('architecture') > -1 ? VT_ARCH : t.indexOf('interior') > -1 ? VT_ID : ''; };
  var familyOf = function(t){ t = String(t||'').toLowerCase();
    if (t.indexOf('site visit') > -1) return 'site';
    if (t.indexOf('meeting') > -1) return 'meeting';
    return ''; };

  var ev = {};   // project(lower) → [{fam, spec, date, src}]
  function add(project, type, date, src){
    var fam = familyOf(type); if (!fam || !date || date > today) return;
    var k = norm(project); if (!k) return;
    (ev[k] = ev[k] || []).push({ fam: fam, spec: specific(type), date: date, src: src });
  }
  var a = s.getSheetByName(ASSIGN_TAB).getDataRange().getValues();
  for (var i = 1; i < a.length; i++) {
    var st = String(a[i][13]||'').trim(), q = String(a[i][16]||'').trim();
    if (st !== 'Done' || q === 'No') continue;
    if (!isRealVisitRecord(a[i])) continue;
    add(a[i][2], a[i][4], cellDate(a[i][15]) || cellDate(a[i][14]), 'task ' + a[i][0] + ' · ' + a[i][4] + ' · ' + a[i][3]);
  }
  var ml = s.getSheetByName(MEETING_LOG_TAB);
  if (ml && ml.getLastRow() > 1) ml.getRange(2, 1, ml.getLastRow()-1, 16).getValues().forEach(function(r){
    if (/delet/i.test(String(r[15]||''))) return;
    add(r[4], r[3], cellDate(r[1]), 'log ' + r[0] + ' · ' + r[3] + ' · ' + r[5]);
  });
  var se = s.getSheetByName(SITE_EXEC_TAB);
  if (se && se.getLastRow() > 1) se.getRange(2, 1, se.getLastRow()-1, 6).getValues().forEach(function(r){
    if (String(r[5]||'').trim().toLowerCase() !== 'yes') return;
    add(r[3], 'Site Visit', cellDate(r[1]), 'DPER ' + r[0] + ' · ' + r[4]);
  });

  if (opts && opts.evidenceFor) {   // read-only: every log found for one project
    var evk = norm(opts.evidenceFor);
    return { status:'ok', project: opts.evidenceFor, evidence: (ev[evk] || []).slice().sort(function(x, y){ return y.date.localeCompare(x.date); }) };
  }
  var out = [], writes = [];
  pRows.forEach(function(r, idx){
    var project = String(r[0]||'').trim(), vType = String(r[1]||'').trim();
    if (!project || !vType) return;
    var fam = familyOf(vType), spec = specific(vType);
    var best = null;
    (ev[norm(project)] || []).forEach(function(e){
      if (e.fam !== fam) return;
      if (spec && e.spec && e.spec !== spec) return;   // other discipline's visit
      if (!best || e.date > best.date) best = e;
    });
    var oldH = cellDate(r[7]);
    // Never move col H backwards — a later date already there was entered by
    // hand for a visit that never got logged.
    // fromLogsOnly (2026-11-23): col H = the latest real log, even if that is
    // earlier than what's there (a wrong date had crept in).
    var newH = best ? ((opts.fromLogsOnly || best.date > oldH) ? best.date : oldH) : oldH;
    if (newH !== oldH) writes.push({ row: idx + 4, date: newH });
    var entry = { project: project, visitType: vType, assignee: String(r[2]||'').trim(), frequency: String(r[3]||'').trim(),
      fixedDay: String(r[4]||'').trim(), fixedTime: String(r[5]||'').trim(), manualLastDate: newH, notes: String(r[8]||'').trim() };
    var active = String(r[6]||'Yes').trim().toLowerCase() !== 'no';
    out.push({ row: idx + 4, project: project, visitType: vType, assignee: entry.assignee, frequency: entry.frequency,
      fixedDay: entry.fixedDay, active: active, oldH: oldH, newH: newH, colI: cellDate(r[8]),
      source: best ? (newH === best.date ? best.src : 'kept ' + oldH + ' (latest log ' + best.date + ')') : (oldH ? 'kept (no log found)' : 'none found'),
      next: active ? calcNextVisitDate(entry, newH, {}).date : '' });
  });

  if (!apply) {
    var wouldVoid = [];
    for (var v = 1; v < a.length; v++) {
      var stv = String(a[v][13]||'').trim();
      if (String(a[v][21]||'').trim() === 'Auto-scheduled' && isVisitType(a[v][4]) && (stv === 'Not Started' || stv === ''))
        wouldVoid.push(String(a[v][0]) + ' · ' + a[v][2] + ' · ' + a[v][4] + ' · ' + a[v][3] + ' · due ' + cellDate(a[v][10]));
    }
    return { status:'ok', dryRun:true, header: header, rows: out, writes: writes, wouldVoid: wouldVoid };
  }

  var voided = [];
  if (opts.hOnly) {   // just correct col H, keep existing tasks, then schedule
    withLock(function(){ writes.forEach(function(w){ plan.getRange(w.row, 8).setValue(w.date); }); SpreadsheetApp.flush(); });
    syncVisitScheduleInner();
    try { CacheService.getScriptCache().remove('c_getAllTasks'); } catch (e) {}
    return { status:'ok', applied:true, hOnly:true, colHUpdated: writes.length, rows: out };
  }
  withLock(function(){
    writes.forEach(function(w){ plan.getRange(w.row, 8).setValue(w.date); });
    var sh = s.getSheetByName(ASSIGN_TAB), rows = sh.getDataRange().getValues();
    for (var j = 1; j < rows.length; j++) {
      var st2 = String(rows[j][13]||'').trim();
      if (String(rows[j][21]||'').trim() !== 'Auto-scheduled' || !isVisitType(rows[j][4])) continue;
      if (st2 !== 'Not Started' && st2 !== '') continue;
      sh.getRange(j+1, 14).setValue('Reassigned');      // N — hidden & excluded everywhere
      sh.getRange(j+1, 17).setValue('No');              // Q
      sh.getRange(j+1, 21).setValue('[Replaced — visit planner rebuilt ' + today + '] ' + String(rows[j][20]||''));
      voided.push(String(rows[j][0]) + ' ' + rows[j][2] + ' · ' + rows[j][4] + ' · ' + rows[j][3] + ' · due ' + cellDate(rows[j][10]));
    }
    SpreadsheetApp.flush();
  });
  syncVisitScheduleInner();
  try { CacheService.getScriptCache().remove('c_getAllTasks'); } catch (e) {}
  return { status:'ok', applied:true, colHUpdated: writes.length, voided: voided, rows: out };
}

// ════════════════════════════════════════════════════════════════
// TRIGGER TO ADD:
// syncVisitSchedule → Time-driven → Day timer → 7am–8am daily
//
// TO RUN MANUALLY:
// Select syncVisitSchedule in function dropdown → Run
// Check Execution log — tabs created/updated within 30 seconds
//
// HOW TO SET UP VISIT_PLANNER:
// 1. Run syncVisitSchedule once → VISIT_PLANNER tab created
// 2. Add one row per project per visit type starting row 4:
//    Col A: Project name (must match PROJECTS tab exactly)
//    Col B: Visit Type (Site Visit (Architecture) | Site Visit (Interiors) | Client Meeting (Regular))
//    Col C: Assignee (must match TEAM tab exactly)
//    Col D: Frequency (Weekly | Fortnightly | Monthly)
//    Col E: Fixed Day (Monday-Saturday — only needed for Weekly)
//    Col F: Fixed Time (e.g. 11:00 AM — for client meetings)
//    Col G: Active (Yes / No)
//    Col H: Notes
// 3. Run syncVisitSchedule again → VISIT_SCHEDULE and PROJECT_HEALTH populated
// ════════════════════════════════════════════════════════════════

// ════════════════════════════════════════════════════════════════
// NOTIFICATIONS SYSTEM
// Tab: NOTIFICATIONS
// Written when lead rejects or corrects a task
// Read by DPR form on member select — shown in Section 0
//
// Cols: NotifID(A) Member(B) Project(C) TaskType(D) TaskTypeCorrected(E)
//   PtsOriginal(F) PtsCorrected(G) RejectionNote(H) LeadName(I)
//   Date(J) Seen(K) Source(L) TaskRow(M)
// ════════════════════════════════════════════════════════════════

var NOTIF_TAB = 'NOTIFICATIONS';

// writeNotification (2026-09) — removed. Rejections are now shown inline
// in the DPR form instead of through this tab (see submitApprovals), so
// nothing ever calls this anymore; getNotificationsForMember below always
// returns empty as a result. Kept the read/dismiss path (still called from
// dpr.html) rather than touch the frontend too — safe either way since it
// just resolves to an empty list.

// GET notifications for a member — called from DPR form
function getNotificationsForMember(member) {
  member = resolveName(member);
  var sheet = db().getSheetByName(NOTIF_TAB);
  if (!sheet || sheet.getLastRow() < 2) return {notifications:[]};
  var rows  = sheet.getDataRange().getValues();
  var notifs= [];
  for (var i=1; i<rows.length; i++) {
    var rMember = String(rows[i][1]||'').trim();
    var seen    = String(rows[i][10]||'').trim().toLowerCase();
    if (rMember === member && seen !== 'yes') {
      notifs.push({
        row              : i+1,
        notifId          : String(rows[i][0]||''),
        member           : rMember,
        project          : String(rows[i][2]||''),
        taskType         : String(rows[i][3]||''),
        taskTypeCorrected: String(rows[i][4]||''),
        ptsOriginal      : rows[i][5]||'',
        ptsCorrected     : rows[i][6]||'',
        note             : String(rows[i][7]||''),
        leadName         : String(rows[i][8]||''),
        date             : String(rows[i][9]||'').substring(0,10),
        seen             : seen,
        source           : String(rows[i][11]||''),
      });
    }
  }
  return {notifications: notifs};
}

// Mark notification as seen — called from DPR form
function markNotificationSeen(data) {
  var sheet = db().getSheetByName(NOTIF_TAB);
  if (!sheet) return {status:'error'};
  var rows  = data.rows || [];
  rows.forEach(function(row) {
    var r = parseInt(row);
    if (r >= 2) sheet.getRange(r, 11).setValue('Yes'); // K Seen
  });
  return {status:'ok', marked: rows.length};
}


// Backfill: FIELD_WORK entries in a date range that never got a matching
// visit/meeting row in TASK_ASSIGNMENTS (the label-mismatch bug fixed
// above in createDoneTask, or a submission that silently failed) — create
// one now, points via calcVisitPts(hours), and auto-approve it immediately
// rather than leaving it in the normal approval.html queue. Skips any
// FIELD_WORK entry that already has a same-day, same-family, same-project
// row for that member in ANY status (including Done) — so re-running this
// is safe and never double-counts.
// One sheet read, one bulk append — createDoneTask itself does a fresh
// full-sheet read+possible-write per call, which is fine for a single live
// submission but far too slow (and timed out in practice) run 60+ times in
// a loop here. Duplicates its point-calc logic inline instead.
function backfillFieldWorkPoints(from, to) {
  var entries = (getFieldWorkForRange(from, to) || {}).entries || [];
  if (!entries.length) return {status:'ok', processed:0, created:0, details:[]};

  var sheet = getOrCreate(ASSIGN_TAB, writeAssignHeaders);
  var rows  = sheet.getLastRow() > 1 ? sheet.getDataRange().getValues() : [];

  // Project discipline/multiplier lookup, built once.
  var projMap = {};
  var projSheet = db().getSheetByName(PROJECTS_TAB);
  if (projSheet) {
    var pRows = projSheet.getDataRange().getValues();
    for (var pi = 1; pi < pRows.length; pi++) {
      var pn = String(pRows[pi][1]||'').trim() || String(pRows[pi][0]||'').trim();
      if (pn) projMap[pn] = {disc:String(pRows[pi][3]||''), mult:parseFloat(pRows[pi][4])||1.0};
    }
  }

  // In-memory index of existing rows (member|project|family → list of AssignedDates)
  // — checked against, and extended as new rows are queued, so two FIELD_WORK
  // entries for the same visit within this same run don't double-create.
  var existing = {};
  for (var i = 1; i < rows.length; i++) {
    var fam0 = visitFamily(String(rows[i][4]||'').trim());
    if (!fam0) continue;
    var key0 = String(rows[i][3]||'').trim()+'|'+String(rows[i][2]||'').trim()+'|'+fam0;
    (existing[key0] = existing[key0]||[]).push(cellDate(rows[i][9]));
  }
  function hasMatch(member, project, fam, date) {
    var list = existing[member+'|'+project+'|'+fam] || [];
    for (var k = 0; k < list.length; k++) {
      if (list[k] && Math.abs(new Date(list[k]) - new Date(date)) <= 2*86400000) return true;
    }
    return false;
  }

  var today = dateStr();
  var newRows = [], details = [];
  entries.forEach(function(e) {
    var fam = visitFamily(e.type);
    if (!fam) return; // not a visit/meeting/material-selection entry — skip
    if (hasMatch(e.member, e.project, fam, e.date)) {
      details.push({member:e.member, project:e.project, type:e.type, date:e.date, skipped:'already has a matching task'});
      return;
    }
    var pd = projMap[e.project] || {disc:'', mult:1.0};
    var weightedPts = calcVisitPts(e.type, e.hours);
    var newId = 'T-'+Utilities.getUuid().substring(0,8).toUpperCase();
    newRows.push([
      newId, '', e.project, e.member, e.type, pd.mult, parseFloat(e.hours)||0, 1, weightedPts,
      e.date, e.date,                              // J AssignedDate, K Deadline
      '', '',                                       // L Area, M Drawing
      'Done', today, e.date,                        // N SelfStatus, O SelfStatusDate, P ActualCompletionDate
      'Yes', 'Auto-approved (Field Work backfill)', today, // Q LeadApproved, R ApprovedBy, S ApprovalDate
      // No pre-scheduled task matched this visit, so — same as any other
      // self-logged field work — it counts as "Unplanned task" for Planning.
      '', 'Unplanned task — Field Work backfill, auto-approved', e.member, 'Medium',
    ]);
    details.push({member:e.member, project:e.project, type:e.type, date:e.date, hours:e.hours, pts:weightedPts, taskId:newId});
    var key = e.member+'|'+e.project+'|'+fam;
    (existing[key] = existing[key]||[]).push(e.date);
  });

  if (newRows.length) sheet.getRange(sheet.getLastRow()+1, 1, newRows.length, 23).setValues(newRows);

  return {status:'ok', processed: entries.length, created: newRows.length, details: details};
}

// ── Section 3 Done task → TASK_ASSIGNMENTS (replaces TASK_LOG) ───────────
function createDoneTask(data) {
  var sheet   = getOrCreate(ASSIGN_TAB, writeAssignHeaders);
  var s       = db();
  var today   = dateStr();
  var now     = new Date().toTimeString().substring(0,5); // HH:MM

  // Get project discipline + multiplier
  var projSheet = s.getSheetByName(PROJECTS_TAB);
  var disc = '', mult = 1.0;
  if (projSheet) {
    var pRows = projSheet.getDataRange().getValues();
    for (var i=1; i<pRows.length; i++) {
      if (String(pRows[i][1]||'').trim() === data.project ||
          String(pRows[i][0]||'').trim() === data.project) {
        disc = String(pRows[i][3]||'').trim();
        mult = parseFloat(pRows[i][4]) || 1.0;
        break;
      }
    }
  }

  // Calculate points — visit tasks use hours×rate, others use basePts×mult×units
  var basePts = parseFloat(data.basePts) || 0;
  var units   = parseFloat(data.units)   || 1;
  var weightedPts;
  if (isVisitTask(data.taskType) && data.visitHours) {
    weightedPts = calcVisitPts(data.taskType, data.visitHours, data.member||'', mult);
    basePts     = parseFloat(data.visitHours) || basePts;
    units       = 1; // visits always 1 unit
  } else {
    weightedPts = Math.round(basePts * mult * units * 10) / 10;
  }

  var member = data.member || '';
  // Visit/meeting tasks already carry real hours via visitHours (that's what
  // drives their points) — treat that as Hours Taken automatically unless an
  // explicit hoursTaken was sent, so visit tasks don't need a duplicate field.
  var hoursTaken = (data.hoursTaken != null && data.hoursTaken !== '')
    ? data.hoursTaken
    : (isVisitTask(data.taskType) ? data.visitHours : null);

  // Before creating a new row, check if there's an existing pre-assigned task
  // for this member + project + taskType that hasn't been done yet.
  // If found, update it in place instead of creating a duplicate "ghost" row
  // (the old ghost pattern left assigned tasks stuck at Not Started → Delayed).
  // Visit/meeting types match by RATE FAMILY, not exact label: Field Work
  // (Section 4) logs the generic 'Site Visit'/'Meeting', but syncVisitSchedule
  // pre-schedules the discipline-specific 'Site Visit (Architecture)'/
  // '(Interiors)'/'Client Meeting' — same real-world visit, different label,
  // so an exact-string match here always missed and left the original task
  // orphaned (stuck Delayed, 0 pts, dinging Reliability) while a duplicate
  // Done row silently absorbed the real points from Field Work.
  var incomingFamily = visitFamily(data.taskType);
  var rows = sheet.getDataRange().getValues();
  var matchRow = -1;
  for (var j = 1; j < rows.length; j++) {
    var rM  = String(rows[j][3]  || '').trim();  // D AssignedTo
    var rP  = String(rows[j][2]  || '').trim();  // C ProjectName
    var rT  = String(rows[j][4]  || '').trim();  // E Stage/TaskType
    var rS  = String(rows[j][13] || '').trim();  // N SelfStatus
    var rA  = String(rows[j][11] || '').trim();  // L Area
    var rD  = String(rows[j][12] || '').trim();  // M Drawing
    var typeMatches = rT === (data.taskType||'') ||
                       (incomingFamily && incomingFamily === visitFamily(rT));
    if (rM !== member || rP !== (data.project||'') || !typeMatches) continue;
    if (rS === 'Done' || rS === 'Parked' || rS === 'Reassigned') continue; // already resolved
    // Area/drawing: only require match if BOTH sides have a value
    if (data.area    && rA && rA !== data.area)    continue;
    if (data.drawing && rD && rD !== data.drawing) continue;
    matchRow = j + 1; // 1-indexed sheet row
    break;
  }

  if (matchRow > -1) {
    // Update the existing assigned task row in place
    // data.date carries a backdated "Report Date" for work logged late (a
    // site visit/meeting that actually happened on an earlier day) -- used
    // for SelfStatusDate too, not just AssignedDate, so weekly scoring
    // buckets the points into the week the work actually happened in.
    var effDate = data.date || today;
    var actualDate = data.actualCompletionDate || effDate;
    dprUndoSnap(sheet, matchRow);   // no-op unless a DPR submission is being applied
    sheet.getRange(matchRow, 9 ).setValue(weightedPts); // I WeightedPts (recalc with current mult)
    sheet.getRange(matchRow, 14).setValue('Done');       // N SelfStatus
    sheet.getRange(matchRow, 15).setValue(effDate);      // O SelfStatusDate
    sheet.getRange(matchRow, 16).setValue(actualDate);   // P ActualCompletionDate
    sheet.getRange(matchRow, 17).setValue('Pending');    // Q LeadApproved (reset for re-approval)
    writeHoursTaken(sheet, matchRow, hoursTaken);
    stampSubmittedAt(sheet, matchRow);
    var existingId = String(rows[matchRow-1][0]||'');
    Logger.log('Done task updated existing: '+member+' / '+data.taskType+' row '+matchRow+' ('+existingId+')');
    // VISIT_PLANNER col H updates the moment a visit/meeting is logged Done,
    // not when it's later approved -- see the matching comment in
    // handleDPERSubmission for why (scoring stays approval-gated; this only
    // feeds the next-visit-date fallback, so a lagging approval can't cause
    // a duplicate visit to get scheduled for something that already happened).
    if (isVisitTask(data.taskType) && data.project) {
      try { updateVisitPlannerLastVisitDate(data.project, data.taskType, effDate); } catch(vpErr) { Logger.log('VISIT_PLANNER col H update error: ' + vpErr); }
    }
    return {status:'ok', taskId:existingId, updated:true};
  }

  // No matching pre-assigned task — create a new self-logged row
  var newId = 'T-'+Utilities.getUuid().substring(0,8).toUpperCase();
  // data.date carries a backdated "Report Date" for work logged late -- drives
  // every date column here (not just AssignedDate), so a site visit/meeting
  // filed a day or two late still lands in the correct week for scoring.
  var effDate = data.date || today;

  sheet.appendRow([
    newId,
    '',
    data.project      || '',   // C ProjectName
    member,                    // D AssignedTo (self)
    data.taskType     || '',   // E Stage
    mult,                      // F Disc. Multiplier (number)
    basePts,                   // G Stage Base Pts
    units,                     // H Units
    weightedPts,               // I Weighted Pts = F × G × H
    effDate,                   // J AssignedDate
    effDate,                   // K Deadline = same day (Done same day)
    data.area         || '',   // L Area
    data.drawing      || '',   // M Drawing
    'Done',                    // N SelfStatus
    effDate,                   // O SelfStatusDate
    effDate,                   // P ActualCompletionDate
    'Pending',                 // Q LeadApproved
    '',                        // R ApprovedBy
    '',                        // S ApprovalDate
    '',                        // T RevisionTag
    data.notes || 'Unplanned task — self logged via DPR', // U Notes
    member,                    // V AssignedBy (self)
    'Medium',                  // W Priority
  ]);
  writeHoursTaken(sheet, sheet.getLastRow(), hoursTaken);
  stampSubmittedAt(sheet, sheet.getLastRow());
  dprUndoCreated(newId);

  if (isVisitTask(data.taskType) && data.project) {
    try { updateVisitPlannerLastVisitDate(data.project, data.taskType, effDate); } catch(vpErr) { Logger.log('VISIT_PLANNER col H update error: ' + vpErr); }
  }

  Logger.log('Done task created (new): '+member+' / '+data.taskType+' = '+weightedPts+'pts → '+newId);
  return {status:'ok', taskId:newId};
}

// Handle self-created unplanned ongoing task — write to TASK_ASSIGNMENTS
function createSelfAssignedTask(data) {
  var sheet    = getOrCreate(ASSIGN_TAB, writeAssignHeaders);
  var tomorrow = addDaysToStr(dateStr(), 1);
  // Self-logged ongoing work: the person sets their own expected completion
  // date (2026-10-12) and reliability judges them against THAT — the old
  // automatic next-day deadline penalised every multi-day task (e.g. a 3D
  // model logged as ongoing) the moment it ran past one day. Must be today
  // or later and within 60 days; anything else falls back to tomorrow.
  var target = String(data.targetDate || '').trim();
  var deadline = (/^\d{4}-\d{2}-\d{2}$/.test(target) && target >= dateStr() && target <= addDaysToStr(dateStr(), 60)) ? target : tomorrow;
  var s        = db();

  // Get project discipline + multiplier
  var projSheet = s.getSheetByName(PROJECTS_TAB);
  var disc = '', mult = 1.0;
  if (projSheet) {
    var pRows = projSheet.getDataRange().getValues();
    for (var i=1; i<pRows.length; i++) {
      if (String(pRows[i][1]||'').trim() === data.project) {
        disc = String(pRows[i][3]||'').trim();
        mult = parseFloat(pRows[i][4]) || 1.0;
        break;
      }
    }
  }

  var basePts    = parseFloat(data.basePts)  || 0;
  var units      = parseFloat(data.units)    || 1;
  var weightedPts= parseFloat((basePts * mult * units).toFixed(2));
  var newId = 'T-'+Utilities.getUuid().substring(0,8).toUpperCase();

  sheet.appendRow([
    newId,
    '',
    data.project      || '',   // C
    data.member       || '',   // D AssignedTo (self)
    data.taskType     || '',   // E Stage
    mult,                      // F Disc. Multiplier (number)
    basePts,                   // G Stage Base Pts
    units,                     // H Units
    weightedPts,               // I Weighted Pts = F × G × H
    data.date         || dateStr(), // J AssignedDate
    deadline,                  // K Deadline = their expected completion date (default tomorrow)
    data.area         || '',   // L Area
    data.drawing      || '',   // M Drawing
    'In Progress',             // N SelfStatus
    dateStr(),                 // O SelfStatusDate
    '',                        // P ActualCompletionDate
    'Pending',                 // Q LeadApproved
    '',                        // R ApprovedBy
    '',                        // S ApprovalDate
    '',                        // T RevisionTag
    'Unplanned — self assigned via DPR' + (deadline === target ? '' : ' [auto deadline]'), // U Notes (auto = not counted for reliability)
    data.member       || '',   // V AssignedBy (self)
    'Medium',                  // W Priority
  ]);
  dprUndoCreated(newId);
  parkRowIfStalled(sheet, data.project || '');  // stalled project → auto-park

  Logger.log('Self-assigned task created: '+data.member+' / '+data.taskType+' → '+newId);
  return {status:'ok', taskId:newId};
}

function createSiddharthTask(data) {
  Logger.log('createSiddharthTask called: project=' + data.project + ' desc=' + data.description);
  var sheet    = getOrCreate(ASSIGN_TAB, writeAssignHeaders);
  var today    = dateStr();
  var deadline = addDaysToStr(today, 1); // Next day deadline
  var s        = db();

  // Get project discipline + multiplier from PROJECTS sheet
  var mult = 1.0;
  var projSheet = s.getSheetByName(PROJECTS_TAB);
  if (projSheet) {
    var pRows = projSheet.getDataRange().getValues();
    for (var i=1; i<pRows.length; i++) {
      if (String(pRows[i][1]||'').trim() === data.project ||
          String(pRows[i][0]||'').trim() === data.project) {
        mult = parseFloat(pRows[i][4]) || 1.0;
        break;
      }
    }
  }

  var newId = 'T-'+Utilities.getUuid().substring(0,8).toUpperCase();
  var basePts = 0; // Pending discussion items don't have points yet
  var weightedPts = 0;

  sheet.appendRow([
    newId,                       // A TaskID
    '',                          // B ProjectID
    data.project      || '',     // C ProjectName
    'Siddharth Inani',           // D AssignedTo
    'Pending Discussion',        // E Stage/TaskType
    mult,                        // F Disc. Multiplier
    basePts,                     // G Stage Base Pts
    1,                           // H Units
    weightedPts,                 // I Weighted Pts
    data.date || today,          // J AssignedDate
    deadline,                    // K Deadline
    '',                          // L Area
    '',                          // M DrawingName
    'Not Started',               // N SelfStatus
    '',                          // O SelfStatusDate
    '',                          // P ActualCompletionDate
    'Pending',                   // Q LeadApproved
    '',                          // R ApprovedBy
    '',                          // S ApprovalDate
    '',                          // T RevisionTag
    data.description || '',      // U Notes (the pending discussion items)
    data.assignedBy || 'Deepak Soni', // V AssignedBy
    'High',                      // W Priority
  ]);

  notifyTaskAssigned('Siddharth Inani', data.project, [{taskType:'Pending Discussion', description:data.description||'', targetDate:deadline}]);

  Logger.log('Siddharth task created for '+data.project+': '+newId);
  return {status:'ok', taskId:newId};
}

// Open items assigned to Siddharth/Astha (e.g. "Pending Discussion" from
// createSiddharthTask) — surfaced on approval.html since they don't fill a
// daily form themselves and would otherwise never see these. Manager-only.
function getDirectorPendingItems() {
  var sheet = db().getSheetByName(ASSIGN_TAB);
  if (!sheet || sheet.getLastRow() < 2) return {items: []};
  var rows = sheet.getDataRange().getValues();
  var items = [];
  for (var i = 1; i < rows.length; i++) {
    var r = rows[i];
    var who = String(r[3] || '').trim();
    if (!DIRECTOR_NAMES[who]) continue;
    var status = String(r[13] || '').trim();
    if (status === 'Done' || status === 'Parked' || status === 'Reassigned') continue;
    items.push({
      row         : i + 1,
      taskId      : String(r[0]  || ''),
      member      : who,
      project     : String(r[2]  || ''),
      taskType    : String(r[4]  || ''),
      description : String(r[11] || ''),
      assignedDate: cellDate(r[9]),
      deadline    : cellDate(r[10]),
      notes       : String(r[20] || ''),
    });
  }
  items.sort(function(a,b){ return (a.deadline||'').localeCompare(b.deadline||''); });
  return {items: items};
}

// Mark a director pending item complete — no approval workflow (they ARE
// the approvers); LeadApproved is set straight to 'Yes' so it doesn't sit
// in anyone's queue. Optional remarks appended to the Notes column.
function completeDirectorItem(data, authEmail) {
  var sheet = db().getSheetByName(ASSIGN_TAB);
  if (!sheet) return {status:'error', message:'TASK_ASSIGNMENTS not found'};
  var row = rowForId(sheet, data.row, data.taskId);
  if (!row || row < 2) return {status:'error', message:'task not found — reload the page'};
  var who = String(sheet.getRange(row, 4).getValue() || '').trim();
  if (!DIRECTOR_NAMES[who]) return {status:'error', message:'Not a director item'};
  var today = dateStr();
  var remarks = String(data.remarks || '').trim();
  sheet.getRange(row, 14).setValue('Done');   // N SelfStatus
  sheet.getRange(row, 15).setValue(today);    // O SelfStatusDate
  sheet.getRange(row, 16).setValue(today);    // P ActualCompletionDate
  sheet.getRange(row, 17).setValue('Yes');    // Q LeadApproved — no approval needed
  sheet.getRange(row, 18).setValue(who);      // R ApprovedBy (self)
  sheet.getRange(row, 19).setValue(today);    // S ApprovalDate
  if (remarks) {
    var existing = String(sheet.getRange(row, 21).getValue() || '').trim(); // U Notes
    sheet.getRange(row, 21).setValue(existing ? existing + ' | ' + remarks : remarks);
  }
  // 2026-11-23: closing a director's item is NOT evidence a visit happened
  // (Siddharth clears auto-scheduled visit tasks from here without visiting —
  // it pushed Simrol Resort's "last site visit" to the day he cleared it), so
  // it no longer updates VISIT_PLANNER col H. See isRealVisitRecord().
  Logger.log('Director item completed: row ' + row + ' (' + who + ') by ' + authEmail);
  try { CacheService.getScriptCache().remove('c_getDirectorPendingItems'); } catch(e) {}
  return {status:'ok'};
}

// ════════════════════════════════════════════════════════════════
// getWeeklyStatsForReport — called by weekly report HTML
// Returns per-member stats for a given week (Mon-Sat)
// action=getWeeklyStats&weekStart=2026-05-11
// ════════════════════════════════════════════════════════════════
// ── Reliability counts only deadlines someone actually set (2026-10-15) ──
// A late task costs Reliability only if its deadline was chosen by a lead
// (assigned with a date) or by the person themselves (ongoing work's expected
// completion date). Dates the system filled in on its own don't count:
//   • visit tasks from the visit schedule (AssignedBy 'Auto-scheduled');
//   • meeting / site-visit-log action items logged without a deadline (the
//     task got +3 days) — DECISION_LOG has the deadline blank for those;
//   • DPER/CRM site issues raised without a target date (+2 days);
//   • self-logged ongoing work from before 2026-10-12 (automatic next day).
// New rows of those kinds carry '[auto deadline]' in Notes. The tasks still
// show as overdue on the dashboard — they just don't cost points.
function autoDeadlineTaskIds(){
  var ids = {};
  try {
    var sh = db().getSheetByName(DECISION_LOG_TAB);
    if (sh && sh.getLastRow() > 1 && sh.getLastColumn() >= 10) {
      sh.getRange(2, 1, sh.getLastRow()-1, 10).getValues().forEach(function(r){
        var tid = String(r[9]||'').trim();
        if (tid && !cellDate(r[7])) ids[tid] = true;          // H Deadline blank → default was used
      });
    }
  } catch (e) { Logger.log('autoDeadlineTaskIds: ' + e); }
  return ids;
}
function hasAgreedDeadline(r, autoIds){
  var notes = String(r[20]||''), type = String(r[4]||'').trim();
  if (String(r[21]||'').trim() === 'Auto-scheduled') return false;
  if (notes.indexOf('[auto deadline]') > -1) return false;
  if (autoIds && autoIds[String(r[0]||'').trim()]) return false;
  var j = cellDate(r[9]), k = cellDate(r[10]);
  if (notes.indexOf('Unplanned — self assigned') === 0 && j < '2026-10-12' && k === addDaysToStr(j, 1)) return false;
  if ((notes.indexOf('[DPER: ') === 0 || notes.indexOf('[CRM: ') === 0) &&
      (type.indexOf('Site Issue') === 0 || type === 'Design Deliverable — CRM') && k === addDaysToStr(j, 2)) return false;
  return true;
}

function getWeeklyStats(weekStart) {
  var s   = db();
  var mon = weekStart || dateStr(mondayOf(new Date()));
  var sat = addDaysToStr(mon, 5);
  var sun = addDaysToStr(mon, 6);   // the Sunday right after this week's Saturday
  // doneUpper extends a few days past Saturday (a short grace window for
  // late lead-approval), but ONLY while we're still within that window —
  // once we're well past it, fall back to sat with no extension at all.
  // Gating on "is this literally today's calendar week" (an earlier version
  // of this fix) was wrong: it broke Output for a week that just ended a
  // few days ago (e.g. viewing Mon-Sat's report on the following Wednesday)
  // since that week is no longer "today's" week but still deserves the
  // grace period. Gating on recency via graceEnd instead handles both: the
  // just-concluded week still gets its grace window, while a week from a
  // month ago (the 5-week trend's historical queries) is long past its
  // window and stays strictly bounded to its own Saturday.
  //
  var today    = dateStr();
  var graceEnd = addDaysToStr(sat, 3);
  var doneUpper = (today <= sat) ? sat : (today <= graceEnd ? today : sat);
  // 2026-08 fix: completion/Output counting used to stop dead at `sat`, so
  // anyone who completed/self-logged a task on the Sunday right after
  // Saturday (the work week is Mon-Sat, but self-logged "Unplanned Work"
  // isn't bound by that) had those points counted in NEITHER this week nor
  // the next — silently dropped from every weekly Output total.
  // getMemberReview's separate weekly-trend bucketing (monday() of the
  // done-date) already attributed a trailing Sunday to the week that just
  // ended, so this was also a live discrepancy between the two, not just
  // missing points. outputUpper guarantees a trailing Sunday always folds
  // into the week that just ended, matching that attribution — used ONLY
  // for the completed-task/Output loops below, deliberately NOT for the
  // Reliability lateRefDate judgment further down, which is a different
  // question (has a task's deadline passed) that this fix has no bearing on.
  var outputUpper = doneUpper > sun ? doneUpper : sun;

  var asSheet  = s.getSheetByName(ASSIGN_TAB);
  var sumSheet = s.getSheetByName(SUMMARY_TAB);
  var tSheet   = s.getSheetByName(TEAM_TAB);
  if (!tSheet) return {error:'TEAM tab not found'};

  var asRows  = asSheet  ? asSheet.getDataRange().getValues()  : [];
  var sumRows = sumSheet ? sumSheet.getDataRange().getValues() : [];
  var tRows   = tSheet.getDataRange().getValues();

  // Auto-detect column structure
  var asHeaders   = asRows[0] ? asRows[0].map(function(h){ return String(h||'').trim(); }) : [];
  var is23        = asHeaders.length >= 23 || asHeaders.indexOf('Actual Completion Date') > -1;
  var COL_LEADAPPR= is23 ? 16 : 15;
  var COL_STATUSDT= 14;
  var COL_ACTUALDT= is23 ? 15 : -1; // P ActualCompletionDate (23-col only)
  var COL_DEADLINE= 10;
  var COL_REVTAG  = is23 ? 19 : 18;
  var COL_ASSIGNDT= 9;
  var COL_NOTES   = is23 ? 20 : 19;

  var results = [];
  var autoDlIds = autoDeadlineTaskIds();

  for (var ti = 1; ti < tRows.length; ti++) {
    var name   = String(tRows[ti][0] || '').trim();
    var role   = String(tRows[ti][1] || '').trim();
    var wkTgt  = parseFloat(tRows[ti][2]) || 50;
    var active = String(tRows[ti][5] || '').trim().toLowerCase();
    if (!name || active === 'no' || DIRECTOR_NAMES[name] || isExcludedMember(name)) continue;
    if (MEMBER_START_DATES[name] && MEMBER_START_DATES[name] > mon) continue;   // started mid-week or later — the week they start in isn't scored
    if (isFreelancerRole(role)) continue;   // freelance architects aren't scored (no DPR / targets)

    // Tasks assigned this week (AssignedDate in Mon-Sat)
    var tasksAssigned = 0, assignedPts = 0;
    asRows.forEach(function(r, i) {
      if (i === 0) return;
      var aDate = cellDate(r[COL_ASSIGNDT]);
      if (String(r[3]||'').trim() === name && aDate >= mon && aDate <= sat) {
        tasksAssigned++;
        assignedPts += parseFloat(r[8]) || 0;
      }
    });

    // Tasks completed this week — SOURCE A: TASK_ASSIGNMENTS (assigned tasks)
    var completedOnTime = 0, completedLate = 0;
    var completedTasks = [];

    asRows.forEach(function(r, i) {
      if (i === 0) return;
      var doneDate   = (COL_ACTUALDT > -1 ? cellDate(r[COL_ACTUALDT]) : '') || cellDate(r[COL_STATUSDT]);
      var isApproved = String(r[COL_LEADAPPR]||'').trim() === 'Yes';
      if (String(r[3]||'').trim() === name &&
          String(r[13]||'').trim() === 'Done' &&
          isApproved &&
          doneDate >= mon && doneDate <= outputUpper) {
        // Unplanned/self-logged work (createDoneTask stamps Deadline = same
        // day as completion) can never be "late" by construction — an
        // on-time flag there is meaningless, not an accomplishment. Only
        // count/flag on-time-ness for tasks that were actually pre-assigned
        // with a real deadline.
        var isUnplanned = String(r[COL_NOTES]||'').indexOf('Unplanned task') > -1;
        var deadline = cellDate(r[COL_DEADLINE]);
        var onTime   = isUnplanned ? null : (deadline && doneDate <= deadline);
        if (onTime === true) completedOnTime++; else if (onTime === false) completedLate++;
        completedTasks.push({
          project  : String(r[2]  ||'').trim(),
          taskType : String(r[4]  ||'').trim(),
          area     : String(r[11] ||'').trim(),
          drawing  : String(r[12] ||'').trim(),
          doneDate : doneDate,
          deadline : deadline || '',
          pts      : parseFloat(r[8]) || 0,
          onTime   : onTime,
          source   : 'assigned',
        });
      }
    });

    // SOURCE B: TASK_LOG (unplanned DPR work — also approved)
    // TASK_LOG: Date=B(1) Member=C(2) Project=D(3) Disc=E(4) TaskType=F(5)
    //   Area=G(6) Drawing=H(7) Pts=J(9) LeadApproved=K(10)
    // TASK_LOG source removed

    // Sort by project then done date
    completedTasks.sort(function(a,b){
      return a.project.localeCompare(b.project) || a.doneDate.localeCompare(b.doneDate);
    });

    // Approved pts this week (ActualCompletion → SelfStatusDate filter).
    // Also splits out unplannedPts — tasks self-logged via "Unplanned Work"
    // (createDoneTask stamps Deadline = same day as completion, so they can
    // never be late by construction — a real planning-avoidance loophole).
    // plannedPts (approvedPts − unplannedPts) feeds the Planning score below.
    var approvedPts = 0, unplannedPts = 0;
    asRows.forEach(function(r, i) {
      if (i === 0) return;
      var doneDate = (COL_ACTUALDT > -1 ? cellDate(r[COL_ACTUALDT]) : '') || cellDate(r[COL_STATUSDT]);
      if (String(r[3]||'').trim() === name &&
          String(r[13]||'').trim() === 'Done' &&   // closed (cancelled/reassigned) rows are 'Yes' too, with no points
          String(r[COL_LEADAPPR]||'').trim() === 'Yes' &&
          doneDate >= mon && doneDate <= outputUpper) {
        var pts = parseFloat(r[8]) || 0;
        approvedPts += pts;
        if (String(r[COL_NOTES]||'').indexOf('Unplanned task') > -1) unplannedPts += pts;
      }
    });
    var plannedPts = Math.round((approvedPts - unplannedPts) * 100) / 100;

    // DPR days filed this week
    // DAILY_SUMMARY cols: Date=A(0) Time=B(1) Member=C(2) Email=D(3) ArrivedOnTime=E(4)
    // DISTINCT days (2026-10-07): this used to count rows, so several catch-up
    // DPRs filed on one day (seen live: 4 on a Saturday, 6 on a Monday
    // morning) earned several days of consistency credit — rewarding the very
    // weekend batching it should discourage.
    var dprDaySet = {};
    sumRows.forEach(function(r, i) {
      if (i === 0) return;
      var rDate = cellDate(r[0]); // col A = Date
      var rName = String(r[2]||'').trim(); // col C = Member name
      if (rName === name && rDate >= mon && rDate <= sat)
        dprDaySet[rDate] = true;
    });
    var dprDays = Object.keys(dprDaySet).length;

    // Reliability — delays this week. Late (deadline in week, passed, not done
    // on time) = −1; "Work Not Done" (reassigned by a lead) = −2.
    // "Passed" is judged as of the week's own Saturday for a historical
    // week, not today — otherwise a task whose deadline fell in some old
    // week keeps getting freshly judged "still not done" every time that
    // week's report is looked up later, drifting Reliability down over
    // time for a week that's long since closed out.
    var lateCount = 0, wndCount = 0;
    var lateRefDate = doneUpper;
    asRows.forEach(function(r, i) {
      if (i === 0) return;
      if (String(r[3]||'').trim() !== name) return;
      var dl = cellDate(r[COL_DEADLINE]);
      if (!dl || dl < mon || dl > sat) return;       // deadline must fall in this week
      var selfStat = String(r[13]||'').trim();         // N SelfStatus
      if (selfStat === 'Work Not Done') { wndCount++; return; }
      if (dl >= lateRefDate) return;                    // not due yet (as of this week's own end) — not late
      // A block request still awaiting the lead's decision pauses the clock
      // (Siddharth, 2026-10-12). Rejecting it restores the original deadline,
      // so the task then counts late as normal (plus −1 for the rejected block).
      var blkDispo = String(r[COL_BLK_DISPO-1]||'').trim();
      if (selfStat === 'Blocked' && blkDispo === 'Pending') return;
      // Approved blocks release the task without penalty, same as everywhere
      // else in the app: a block approved as Cancelled (task stays 'Blocked'
      // as a record), or Reassigned/Parked. These were still counted late.
      if ((selfStat === 'Blocked' && blkDispo === 'Cancelled') || selfStat === 'Reassigned' || selfStat === 'Parked' || selfStat.indexOf('Parked') === 0) return;
      // Only deadlines someone actually set count (2026-10-15) — see hasAgreedDeadline.
      if (!hasAgreedDeadline(r, autoDlIds)) return;
      var doneDate = (COL_ACTUALDT > -1 ? cellDate(r[COL_ACTUALDT]) : '') || cellDate(r[COL_STATUSDT]);
      var onTime   = String(r[COL_LEADAPPR]||'').trim() === 'Yes' && doneDate && doneDate <= dl;
      if (!onTime) lateCount++;
    });
    var rejBlk = rejectedBlocksThisWeek(name, mon, sat);   // −1 each (gaming a block), in THIS report's week
    var reliabilityPenalty = lateCount * 1 + wndCount * 2 + rejBlk * 1;

    results.push({
      name           : name,
      role           : role,
      weeklyTarget   : wkTgt,
      tasksAssigned  : tasksAssigned,
      assignedPts    : Math.round(assignedPts * 10) / 10,
      completedOnTime: completedOnTime,
      completedLate  : completedLate,
      approvedPts    : Math.round(approvedPts * 10) / 10,
      unplannedPts   : Math.round(unplannedPts * 10) / 10,
      plannedPts     : plannedPts,
      dprDays        : dprDays,
      lateCount      : lateCount,
      workNotDone    : wndCount,
      rejectedBlocks : rejBlk,
      blockStats     : blockStatsForWeek(name, mon, sat),
      reliabilityPenalty: reliabilityPenalty,
      completedTasks : completedTasks,
    });
  }

  return {stats: results, weekStart: mon, weekEnd: sat};
}

// ════════════════════════════════════════════════════════════════
// getMemberReview — one member across a date range, for the individual
// performance-review report. Weekly trend (output/on-time/delayed/DPR/
// reliability) + project-wise rollup + site-visit dates + every-15-day
// visit audit + client-communication counts. Manager-only.
// ════════════════════════════════════════════════════════════════
function getMemberReview(name, fromStr, toStr) {
  name = String(name || '').trim();
  if (!name) return {error: 'no member'};
  var s = db();
  var from = fromStr || dateStr(mondayOf(new Date()));
  var to   = toStr   || dateStr();
  var today = dateStr();

  var asSheet = s.getSheetByName(ASSIGN_TAB);
  var asRows  = asSheet ? asSheet.getDataRange().getValues() : [];
  var asHeaders = asRows[0] ? asRows[0].map(function(h){ return String(h||'').trim(); }) : [];
  var is23  = asHeaders.length >= 23 || asHeaders.indexOf('Actual Completion Date') > -1;
  var C_LAPPR = is23 ? 16 : 15, C_SDT = 14, C_ADT = is23 ? 15 : -1, C_DL = 10;

  function monday(ds){ var d=new Date(ds+'T00:00:00Z'); var wd=(d.getUTCDay()+6)%7; d.setUTCDate(d.getUTCDate()-wd); return d.toISOString().slice(0,10); }
  var weeks = {};
  function wk(ds){ var k=monday(ds); if(!weeks[k]) weeks[k]={week:k, approvedPts:0, plannedPts:0, unplannedPts:0,
    onTime:0, delayed:0, plannedTasks:0, unplannedTasks:0, dprDays:0, dprSubs:0, relLate:0, relWnd:0}; return weeks[k]; }
  var projects = {};
  function proj(p){ if(!projects[p]) projects[p]={project:p, tasks:0, pts:0, plannedPts:0, unplannedPts:0,
    onTime:0, delayed:0, visits:[], comms:0}; return projects[p]; }
  var byType = {};
  function typeAgg(c){ if(!byType[c]) byType[c]={category:c, tasks:0, pts:0, onTime:0, delayed:0, unplannedPts:0}; return byType[c]; }
  var visitDates = {};
  function addVisit(p, d){ if(!p||!d) return; if(!visitDates[p]) visitDates[p]=[]; visitDates[p].push(d); }
  // Only a real SITE VISIT counts toward the 15-day cadence — meetings and
  // material selections happen in office and do not qualify.
  function isSiteVisitOnly(t){ var x=String(t||'').trim();
    return x==='Site Visit' || VISIT_TYPES_ARCH.indexOf(x)>-1; }

  var lateDetail = [], overdueOpen = [];
  var tot = {plannedTasks:0, unplannedTasks:0, plannedPts:0, unplannedPts:0, plannedOnTime:0, plannedDelayed:0};

  // TASK_ASSIGNMENTS — completed/approved output + reliability, one pass
  for (var i=1; i<asRows.length; i++){
    var r = asRows[i];
    if (String(r[3]||'').trim() !== name) continue;
    var tt = String(r[4]||'').trim();
    var pname = String(r[2]||'').trim();
    var pts = parseFloat(r[8]) || 0;
    var appr = String(r[C_LAPPR]||'').trim() === 'Yes';
    var done = String(r[13]||'').trim() === 'Done';
    var doneDate = (C_ADT>-1 ? cellDate(r[C_ADT]) : '') || cellDate(r[C_SDT]);
    var dl = cellDate(r[C_DL]);
    // Unplanned = self-logged through the DPR (createDoneTask stamps the note and
    // sets Deadline = completion date, which would otherwise always read "on time").
    var notes = String(r[20]||'').trim();
    var by    = String(r[21]||'').trim();
    var unplanned = notes.indexOf('Unplanned task') === 0 ||
                    (by === name && dl && doneDate && dl === doneDate);

    if (done && appr && doneDate >= from && doneDate <= to){
      var w = wk(doneDate); w.approvedPts += pts;
      var pr = proj(pname); pr.tasks++; pr.pts += pts;
      var ta = typeAgg(taskTypeCategory(tt)); ta.tasks++; ta.pts += pts;
      if (unplanned){
        w.unplannedPts += pts; w.unplannedTasks++; pr.unplannedPts += pts;
        tot.unplannedTasks++; tot.unplannedPts += pts;
        ta.unplannedPts += pts;
      } else {
        var onT = dl && doneDate <= dl;
        w.plannedPts += pts; w.plannedTasks++; pr.plannedPts += pts;
        tot.plannedTasks++; tot.plannedPts += pts;
        if (onT){ w.onTime++; pr.onTime++; tot.plannedOnTime++; ta.onTime++; }
        else {
          w.delayed++; pr.delayed++; tot.plannedDelayed++; ta.delayed++;
          if (dl) lateDetail.push({project:pname, task:tt, deadline:dl, doneDate:doneDate,
            daysLate: Math.round((new Date(doneDate+'T00:00:00Z')-new Date(dl+'T00:00:00Z'))/86400000)});
        }
      }
      if (isSiteVisitOnly(tt)) addVisit(pname, doneDate);
    }
    // still open past its deadline
    if (!done && dl && dl < today && dl >= from){
      overdueOpen.push({project:pname, task:tt, deadline:dl,
        daysOverdue: Math.round((new Date(today+'T00:00:00Z')-new Date(dl+'T00:00:00Z'))/86400000)});
    }
    if (dl && dl >= from && dl <= to){
      var self = String(r[13]||'').trim();
      if (self === 'Work Not Done') { wk(dl).relWnd++; }
      else if (dl < today){ var ot2 = appr && doneDate && doneDate <= dl; if(!ot2) wk(dl).relLate++; }
    }
  }
  lateDetail.sort(function(a,b){ return b.daysLate - a.daysLate; });
  overdueOpen.sort(function(a,b){ return b.daysOverdue - a.daysOverdue; });

  // DPR — count DISTINCT days (not submissions). Every DPR is stamped with the
  // submission date, so batch-filing several reports in one sitting would
  // otherwise read as several "DPR days".
  var dprByDate = {};
  var sum = s.getSheetByName(SUMMARY_TAB);
  if (sum){ var sr = sum.getDataRange().getValues();
    for (var j=1; j<sr.length; j++){ if(String(sr[j][2]||'').trim()!==name) continue;
      var d=cellDate(sr[j][0]); if(d<from || d>to) continue;
      if(!dprByDate[d]) dprByDate[d]=[];
      dprByDate[d].push(String(sr[j][1]||''));   // B = submission time HH:MM
      wk(d).dprSubs++;
    } }
  Object.keys(dprByDate).forEach(function(d){ wk(d).dprDays++; });   // 1 per distinct day
  var dprDistinct = Object.keys(dprByDate).length;
  var dprSubs = 0, batchDays = [];
  Object.keys(dprByDate).sort().forEach(function(d){
    var t = dprByDate[d]; dprSubs += t.length;
    if (t.length > 1) batchDays.push({date:d, count:t.length, times:t});
  });

  // Site visits from MEETING_LOG — Site Visit type only (member attended/logged)
  var ml = s.getSheetByName(MEETING_LOG_TAB);
  if (ml){ var mr = ml.getDataRange().getValues(); var nl = name.toLowerCase();
    for (var k=1; k<mr.length; k++){ if(String(mr[k][15]||'').trim()==='Deleted') continue;
      if (String(mr[k][3]||'').trim() !== 'Site Visit') continue;   // exclude in-office meetings
      var who = (String(mr[k][6]||'')+','+String(mr[k][5]||'')).toLowerCase();
      if (who.indexOf(nl) === -1) continue;
      var md = cellDate(mr[k][1]); if(md<from || md>to) continue;
      addVisit(String(mr[k][4]||'').trim(), md);
    } }

  // Communication from CRM_LOG (rows the member logged)
  var cl = s.getSheetByName(CRM_LOG_TAB);
  if (cl){ var cr = cl.getDataRange().getValues();
    for (var m=1; m<cr.length; m++){ if(String(cr[m][3]||'').trim()!==name) continue; var cd=cellDate(cr[m][2]); if(cd<from||cd>to) continue;
      var cp=String(cr[m][6]||'').trim(); if(cp) proj(cp).comms++; } }

  // fold de-duped visit dates into projects
  Object.keys(visitDates).forEach(function(pn){
    var seen={}, uniq=[]; visitDates[pn].sort().forEach(function(d){ if(!seen[d]){seen[d]=1;uniq.push(d);} });
    proj(pn).visits = uniq; visitDates[pn]=uniq;
  });

  // every-15-day visit audit for the scheduled projects
  var SCHED = ['Amit Maheshwari','Tarun Maheshwari','Simrol Resort','Venkatesh Mandir','BBM Mhow','BBM 140'];
  function dayGap(a,b){ return Math.round((new Date(b+'T00:00:00Z') - new Date(a+'T00:00:00Z'))/86400000); }
  var totalDays = dayGap(from, to) + 1;
  var audit = SCHED.map(function(pn){
    var v = (visitDates[pn]||[]).slice().sort();
    var gaps = [], prev = from;
    v.forEach(function(d){ if(dayGap(prev,d)>15) gaps.push({from:prev, to:d, days:dayGap(prev,d)}); prev=d; });
    if (dayGap(prev,to)>15) gaps.push({from:prev, to:to, days:dayGap(prev,to)});
    return {project:pn, visits:v, count:v.length, expected:Math.floor(totalDays/15), missedGaps:gaps};
  });

  return {
    member:name, from:from, to:to,
    weeks:    Object.keys(weeks).sort().map(function(k){ return weeks[k]; }),
    projects: Object.keys(projects).sort().map(function(k){ return projects[k]; }),
    byTaskType: Object.keys(byType).map(function(k){ return byType[k]; }).sort(function(a,b){ return b.pts-a.pts; }),
    visitAudit: audit,
    totals: tot,                       // planned vs unplanned tasks + pts, planned on-time/delayed
    lateDetail: lateDetail.slice(0,25), // planned tasks finished after deadline, worst first
    overdueOpen: overdueOpen.slice(0,25),
    dpr: { distinctDays: dprDistinct, submissions: dprSubs, batchDays: batchDays }
  };
}

// ════════════════════════════════════════════════════════════════
// getProjectStats — for projects dashboard
// Returns per-project task stats, team members
// ════════════════════════════════════════════════════════════════
function getProjectStats() {
  var s         = db();
  var asSheet   = s.getSheetByName(ASSIGN_TAB);
  var projSheet = s.getSheetByName(PROJECTS_TAB);
  var teamSheet = s.getSheetByName(TEAM_TAB);

  if (!asSheet || !projSheet) return {projects:[]};

  var asRows   = asSheet.getDataRange().getValues();
  var projRows = projSheet.getDataRange().getValues();
  var teamRows = teamSheet ? teamSheet.getDataRange().getValues() : [];

  // Auto-detect columns
  var headers  = asRows[0] ? asRows[0].map(function(h){return String(h||'').trim();}) : [];
  var is23     = headers.length >= 23 || headers.indexOf('Actual Completion Date') > -1;
  var COL_LAPPR= is23 ? 16 : 15;
  var COL_SSTAT    = 13;
  var COL_SDATE    = 14;  // O SelfStatusDate
  var COL_ACTUALDT = is23 ? 15 : -1; // P ActualCompletionDate
  var COL_DEAD     = 10;

  var today = dateStr();

  // Build project map from PROJECTS tab
  // Cols: ProjectID(A) Name(B) Status(C) Discipline(D) Multiplier(E) Lead(F)
  var projMap = {};
  for (var pi = 1; pi < projRows.length; pi++) {
    var pid  = String(projRows[pi][0]||'').trim();
    var pname= String(projRows[pi][1]||'').trim();
    if (!pname) continue;
    projMap[pname] = {
      id        : pid,
      name      : pname,
      status    : String(projRows[pi][2]||'').trim(),
      discipline: String(projRows[pi][3]||'').trim(),
      lead      : String(projRows[pi][5]||'').trim(),
    };
  }

  // Build task stats per project
  var stats = {}; // key = project name
  for (var ai = 1; ai < asRows.length; ai++) {
    var r       = asRows[ai];
    var proj    = String(r[2]||'').trim();
    var assignee= String(r[3]||'').trim();
    var taskType= String(r[4]||'').trim();
    var area    = String(r[11]||'').trim();
    var drawing = String(r[12]||'').trim();
    var sStatus = String(r[COL_SSTAT]||'').trim();
    var lApproved=String(r[COL_LAPPR]||'').trim();
    var deadline= cellDate(r[COL_DEAD]);
    var sDate   = (COL_ACTUALDT > -1 ? cellDate(r[COL_ACTUALDT]) : '') || cellDate(r[COL_SDATE]);
    var pts     = parseFloat(r[8])||0;
    var priority= String(r[22]||'').trim();

    if (!proj) continue;

    if (!stats[proj]) {
      stats[proj] = {
        name           : proj,
        tasks          : [],
        totalTasks     : 0,
        completedTasks : 0,
        onTimeTasks    : 0,
        lateTasks      : 0,
        inProgressTasks: 0,
        notStartedTasks: 0,
        delayedTasks   : 0,
        approvalPending: 0,
        revisionTasks  : 0,
        totalPts       : 0,
        approvedPts    : 0,
        pendingPts     : 0,
        members        : {},
      };
    }

    var st = stats[proj];
    st.totalTasks++;
    st.totalPts += pts;

    // Determine display status
    var dispStatus;
    if (sStatus === 'Done' && lApproved === 'Yes') {
      dispStatus = 'Completed';
      st.completedTasks++;
      st.approvedPts += pts;
      if (deadline && sDate && sDate <= deadline) st.onTimeTasks++;
      else if (deadline && sDate) st.lateTasks++;
    } else if (sStatus === 'Done' && lApproved !== 'Yes' && lApproved !== 'No') {
      dispStatus = 'Approval Pending';
      st.approvalPending++;
      st.pendingPts += pts;
    } else if (sStatus === 'Done' && lApproved === 'No') {
      dispStatus = 'Revision Required';
      st.revisionTasks++;
    } else if (sStatus === 'In Progress') {
      dispStatus = 'In Progress';
      st.inProgressTasks++;
      st.pendingPts += pts;
      if (deadline && deadline < today) { dispStatus = 'Delayed'; st.delayedTasks++; }
    } else if (deadline && deadline < today && sStatus !== 'Done') {
      dispStatus = 'Delayed';
      st.delayedTasks++;
      st.pendingPts += pts;
    } else {
      dispStatus = 'Not Started';
      st.notStartedTasks++;
      st.pendingPts += pts;
    }

    // Add task to list
    st.tasks.push({
      taskId  : String(r[0]||''),
      taskType: taskType,
      area    : area,
      drawing : drawing,
      assignee: assignee,
      deadline: deadline,
      status  : dispStatus,
      pts     : pts,
      priority: priority,
    });

    // Track members
    assignee.split(',').map(function(a){return a.trim();}).forEach(function(a){
      if (a && a !== 'Unassigned') st.members[a] = (st.members[a]||0) + 1;
    });
  }

  // Combine and return
  var result = [];
  Object.keys(stats).forEach(function(pname) {
    var st   = stats[pname];
    var info = projMap[pname] || {};
    result.push({
      name           : pname,
      projectId      : info.id      || '',
      status         : info.status  || 'Ongoing',
      discipline     : info.discipline || '',
      lead           : info.lead    || '',
      totalTasks     : st.totalTasks,
      completedTasks : st.completedTasks,
      onTimeTasks    : st.onTimeTasks,
      lateTasks      : st.lateTasks,
      inProgressTasks: st.inProgressTasks,
      notStartedTasks: st.notStartedTasks,
      delayedTasks   : st.delayedTasks,
      approvalPending: st.approvalPending,
      revisionTasks  : st.revisionTasks,
      totalPts       : Math.round(st.totalPts  * 10) / 10,
      approvedPts    : Math.round(st.approvedPts * 10) / 10,
      pendingPts     : Math.round(st.pendingPts * 10) / 10,
      completionPct  : st.totalTasks > 0 ? Math.round(st.completedTasks/st.totalTasks*100) : 0,
      onTimePct      : (st.completedTasks+st.lateTasks) > 0
                        ? Math.round(st.onTimeTasks/(st.completedTasks+st.lateTasks)*100) : 0,
      members        : Object.keys(st.members),
      tasks          : st.tasks,
    });
  });

  // Sort by delayed first, then in progress, then name
  result.sort(function(a,b){
    if (a.delayedTasks > 0 && b.delayedTasks === 0) return -1;
    if (b.delayedTasks > 0 && a.delayedTasks === 0) return 1;
    return a.name.localeCompare(b.name);
  });

  return {projects: result};
}

// ════════════════════════════════════════════════════════════════
// getCalendarData — for projects dashboard calendar view
// Returns visit/meeting blocks for the current week
// ════════════════════════════════════════════════════════════════
function getCalendarData() {
  var s       = db();
  var asSheet = s.getSheetByName(ASSIGN_TAB);
  if (!asSheet) return {events:[]};

  var rows    = asSheet.getDataRange().getValues();
  var headers = rows[0] ? rows[0].map(function(h){return String(h||'').trim();}) : [];
  var is23    = headers.length >= 23 || headers.indexOf('Actual Completion Date') > -1;
  var COL_LAPPR = is23 ? 16 : 15;

  var today   = dateStr();
  var mon     = mondayOf(new Date());
  var monStr  = dateStr(mon);
  var sunStr  = addDaysToStr(monStr, 6);
  var events  = [];

  for (var i = 1; i < rows.length; i++) {
    var r        = rows[i];
    var taskType = String(r[4]||'').trim();
    if (!isVisitTask(taskType)) continue;

    var assignee = String(r[3]||'').trim();
    var project  = String(r[2]||'').trim();
    var deadline = cellDate(r[10]);
    var timeStr  = String(r[12]||'').trim(); // M = planned time HH:MM
    var sStatus  = String(r[13]||'').trim();
    var lApproved= String(r[COL_LAPPR]||'').trim();
    var pts      = parseFloat(r[8])||0;

    if (!deadline || deadline < monStr || deadline > sunStr) continue;
    if (sStatus === 'Done' && lApproved === 'Yes') continue; // already completed

    // Parse time — default 10:00 if missing
    var hour = 10, minute = 0;
    if (timeStr && timeStr.indexOf(':') > -1) {
      var parts = timeStr.split(':');
      hour   = parseInt(parts[0]) || 10;
      minute = parseInt(parts[1]) || 0;
    }

    // Duration: Site Visit = 2 hours, Client Meeting = 1 hour
    var duration = (VISIT_TYPES_ARCH.indexOf(taskType) > -1) ? 2 : 1;

    events.push({
      project : project,
      taskType: taskType,
      assignee: assignee,
      date    : deadline,
      hour    : hour,
      minute  : minute,
      duration: duration,
      status  : sStatus,
      pts     : pts,
    });
  }

  return {events: events};
}


// ── handleDPERSubmission — main DPER submission handler ───────
function handleDPERSubmission(data) {
  try {
    var subId     = writeSiteExecution(data);
    var issues    = [];
    try { issues = data.issues ? JSON.parse(data.issues) : []; } catch(e){}
    writeSiteIssues(subId, data.date||dateStr(), data.project||'',
                    issues, data.onTrack||'Yes');

    // Create Siddharth task if pending discussion text was entered at project level
    Logger.log('siddharthPending received: [' + data.siddharthPending + '] for project: ' + data.project);
    var sidPending = data.siddharthPending ? String(data.siddharthPending).trim() : '';
    var siddharthTaskId = null;
    var siddharthError  = null;
    if (sidPending) {
      try {
        var taskResult = createSiddharthTask({
          project    : data.project   || '',
          description: sidPending,
          assignedBy : data.lead      || 'Deepak Soni',
          date       : data.date      || dateStr(),
        });
        siddharthTaskId = taskResult.taskId || null;
        Logger.log('Siddharth task created: ' + JSON.stringify(taskResult));
      } catch(sidErr) {
        siddharthError = String(sidErr);
        Logger.log('ERROR in createSiddharthTask: ' + siddharthError);
      }
    }

    // Site Visit / Meeting / Material Selection → a completed, points-bearing
    // task for the lead (Deepak). Points use the SAME rule as DPR visit scoring:
    // Site Visit + Material Selection ×2/hr, Meeting ×1/hr.
    // (No client Site Visit Log is created here — that is handled separately.)
    var visitTaskId  = null;
    var visitPts     = 0;
    try {
      var vtype = String(data.visitType || '').trim();
      var vhrs  = parseFloat(data.visitHours || 0) || 0;
      if ((vtype === 'Site Visit' || vtype === 'Meeting' || vtype === 'Material Selection') && vhrs > 0) {
        visitPts = calcVisitPts(vtype, vhrs, data.lead||'', getProjectMultiplier(data.project||''));
        var vt = createDperVisitTask(data, vtype, vhrs, visitPts);
        visitTaskId = vt.taskId;
        // VISIT_PLANNER col H updates the moment the visit is logged, not
        // when it's later approved (2026-09, explicit request) -- this task
        // is created Pending, and if approval lags past Monday's sync, the
        // scheduler would otherwise fall back to a stale col H (since
        // loadVisitHistory only counts approved visits) and could push a
        // redundant visit for a project someone already, genuinely, visited.
        // Scoring/points stay approval-gated as before; this only feeds the
        // scheduling fallback, which is exactly what col H is used for.
        try { updateVisitPlannerLastVisitDate(data.project||'', vtype, data.date||dateStr()); } catch(vpErr) { Logger.log('VISIT_PLANNER col H update error (DPER): ' + vpErr); }
        // Start/end also feeds FIELD_WORK → attendance import (Part B).
        if (data.visitStart && data.visitEnd) {
          try { appendFieldWorkRows([{date:data.date||dateStr(), member:data.lead||'', email:'',
            type:vtype, project:data.project||'', start:data.visitStart, end:data.visitEnd, hours:vhrs,
            notes:'', source:'self'}]); } catch(fwErr) { Logger.log('DPER field-work error: ' + fwErr); }
        }
      }
    } catch (vErr) { Logger.log('DPER visit-task error: ' + vErr); }

    Logger.log('DPER submitted: ' + subId + ' / ' + (data.project||''));
    notifySubmissionRecorded(data.lead, 'DPER — ' + (data.project||''), data.date || dateStr(), [
      'On track: ' + (data.onTrack||'—'),
      issues.length ? 'Issues logged: ' + issues.length : '',
      visitPts ? 'Visit points: ' + visitPts : '',
    ]);
    return {
      status           : 'ok',
      subId            : subId,
      visitTaskId      : visitTaskId,
      visitPts         : visitPts,
      siddharthTaskId  : siddharthTaskId,
      siddharthError   : siddharthError,
    };
  } catch(err) {
    Logger.log('DPER error: ' + String(err));
    return {status:'error', message:String(err)};
  }
}

// ════════════════════════════════════════════════════════════════
// SITE EXECUTION — DPER Form functions
// ════════════════════════════════════════════════════════════════

function writeSiteExecutionHeaders(sheet) {
  var h = ['Submission ID','Date','Time','Project Name','Execution Lead',
    'Site Visit Done','Current Stage','Works Completed Today',
    '% Works Completed as per Plan','% Overall Project Completion',
    'Work Planned for Tomorrow','On Track Status','Delay/Risk Reason',
    'Idle Time Observed','Idle Time Reason','Materials Required (3-5 days)',
    'Material Delays Impacting Work','Client Updated Today',
    'Client Concerns/Inputs','Blocking Tomorrow',
    'Decisions Pending from Siddharth','Additional Remarks'];
  sheet.getRange(1,1,1,h.length).setValues([h])
    .setBackground('#1F3A5F').setFontColor('#FFFFFF')
    .setFontWeight('bold').setFontSize(10);
  sheet.setFrozenRows(1);
  var widths=[160,100,80,200,160,100,220,280,100,100,280,120,220,100,180,220,220,100,220,220,220,220];
  widths.forEach(function(w,i){ sheet.setColumnWidth(i+1,w); });
}


function writeSiteIssuesHeaders(sheet) {
  var h = ['Issue ID','Submission ID','Date','Project Name','Issue #',
    'Issue Type','Description','Assigned To','Priority (1=Low 3=High)',
    'Target Date','Status','Task ID (TASK_ASSIGNMENTS)',
    'Resolution Notes','Resolved Date','Reported By'];
  sheet.getRange(1,1,1,h.length).setValues([h])
    .setBackground('#8B2020').setFontColor('#FFFFFF')
    .setFontWeight('bold').setFontSize(10);
  sheet.setFrozenRows(1);
  var widths=[140,140,100,200,70,160,340,160,120,110,120,180,220,110,160];
  widths.forEach(function(w,i){ sheet.setColumnWidth(i+1,w); });
}

// ── Generate sequential ID ─────────────────────────────────
function nextId(sheet, prefix) {
  var last = sheet.getLastRow();
  if (last < 2) return prefix + '001';
  var vals = sheet.getRange(2,1,last-1,1).getValues();
  var nums = vals.map(function(r){
    var n = parseInt(String(r[0]).replace(prefix,''));
    return isNaN(n) ? 0 : n;
  });
  var max = nums.reduce(function(a,b){ return Math.max(a,b); }, 0);
  return prefix + String(max+1).padStart(3,'0');
}

// ── writeSiteExecution ─────────────────────────────────────
function writeSiteExecution(data) {
  var sheet = getOrCreate(SITE_EXEC_TAB, writeSiteExecutionHeaders);
  var subId = nextId(sheet, 'SE-');
  var today = dateStr();
  var now   = new Date().toTimeString().substring(0,5);

  prependRow(sheet, [
    subId,
    data.date         || today,
    data.time         || now,
    data.project      || '',
    data.lead         || '',
    data.siteVisit    || 'No',
    data.stage        || '',
    data.worksToday   || '',
    data.pctPlan      || 0,
    data.pctOverall   || 0,
    data.workTomorrow || '',
    data.onTrack      || 'Yes',
    data.delayReason  || '',
    data.idleTime     || 'No',
    data.idleReason   || '',
    data.materials    || '',
    data.materialDelays|| '',
    data.clientUpdated|| 'No',
    data.clientConcerns|| '',
    data.blocking          || '',
    data.siddharthPending  || '',   // col U: Decisions Pending from Siddharth
    data.remarks           || '',
  ]);
  return subId;
}

// Backfill a SITE_EXECUTION row for a date+project that was genuinely
// visited but never logged (or logged wrong) — e.g. a real site visit that
// missed the DPER form that day. Minimal fields only; everything else the
// row would normally carry (stage, works today, %complete, etc.) is left
// blank since this is a correction of the visit/client-update flags only,
// not a full report. Creates a new SITE_EXECUTION row via writeSiteExecution
// — there's no existing row to match against for a day nothing was filed.
function correctSiteExecution(data) {
  if (!data.date || !data.project || !data.lead) return {status:'error', message:'date, project, and lead are required'};
  var subId = writeSiteExecution({
    date: data.date, project: data.project, lead: data.lead,
    siteVisit: data.siteVisit || 'No', clientUpdated: data.clientUpdated || 'No',
    remarks: data.remarks || 'Backfilled correction',
  });
  return {status:'ok', subId: subId};
}

// ── writeSiteIssues ────────────────────────────────────────
function writeSiteIssues(subId, date, project, issues, onTrack, reportedBy) {
  if (!issues || issues.length === 0) return [];
  var sheet  = getOrCreate(SITE_ISSUES_TAB, writeSiteIssuesHeaders);
  var asSheet= db().getSheetByName(ASSIGN_TAB);
  var taskIds= [];
  var reporter = reportedBy || 'Deepak Soni';

  issues.forEach(function(iss, idx) {
    var issId  = nextId(sheet, 'ISS-');
    var taskId = '';
    var issProject = iss.project || project;  // each issue carries its own project (CRM); DPER uses shared param
    iss.reportedBy = iss.reportedBy || reporter;  // so createIssueTask can self-assign when unassigned

    // Auto-create task in TASK_ASSIGNMENTS — createIssueTask decides whether
    // an unassigned/non-Design issue actually qualifies (self-assign case).
    if (asSheet && iss.description) {
      taskId = createIssueTask(iss, issProject, date, onTrack);
    }

    prependRow(sheet, [
      issId,
      subId,
      date,
      issProject,
      idx + 1,
      iss.issueType    || '',
      iss.description  || '',
      iss.assignedTo   || '',
      iss.priority     || 2,
      iss.targetDate   || '',
      'Open',
      taskId,
      '',
      '',
      iss.reportedBy   || reporter,  // col O: Reported By
    ]);
    taskIds.push(taskId);
  });
  return taskIds;
}

// ── createIssueTask ────────────────────────────────────────
function getProjectLead(projectName) {
  // Look up project lead from PROJECTS tab col F (index 5)
  var projSheet = db().getSheetByName(PROJECTS_TAB);
  if (!projSheet) return '';
  var rows = projSheet.getDataRange().getValues();
  for (var i=1; i<rows.length; i++) {
    var pName = String(rows[i][1]||'').trim(); // col B = project name
    if (pName === projectName) return String(rows[i][5]||'').trim(); // col F = lead
  }
  return '';
}

// Generic role names that should be replaced with actual person
var GENERIC_ROLES = ['Design Lead','Execution Lead','Client','Contractor',
                     'Vendor','PMC','MEP','Issue resolved',''];

function resolveAssignee(assignedTo, projectName) {
  var name = String(assignedTo||'').trim();
  // If it's a generic role or blank — use project lead from col F
  if (GENERIC_ROLES.indexOf(name) > -1) {
    return getProjectLead(projectName) || name;
  }
  return name; // Manual selection from Deepak — use as-is
}

function createIssueTask(iss, project, date, onTrack) {
  var explicit = String(iss.assignedTo||'').trim();
  // Nothing named, or a generic external-party placeholder ('Vendor','PMC',...)
  // — self-assign to whoever reported it (Deepak on DPER, Aman on CRM) rather
  // than falling back to the project lead, so nothing they flag on their own
  // form silently disappears unassigned. A real team member picked in the
  // Assign To selector always gets a task too, regardless of issue type —
  // previously only Design/Deliverable issues did this, silently dropping
  // any explicit tag on a Procurement/Contractor/Client/Site Condition issue
  // (2026-08 fix: DPER/CRM's own Assign To picker offers every issue type,
  // so tagging someone must actually create their task).
  var selfAssign = !explicit || GENERIC_ROLES.indexOf(explicit) > -1;

  var sheet = db().getSheetByName(ASSIGN_TAB);
  if (!sheet) return '';
  var newId = 'T-' + Utilities.getUuid().substring(0,8).toUpperCase();
  var today = dateStr();

  var assignee = selfAssign ? (iss.reportedBy || 'Deepak Soni') : explicit;
  if (!assignee) {
    Logger.log('No assignee found for issue in project: ' + project);
    return '';
  }

  var priority = 'Medium'; // Default — site issues are medium priority
  if (onTrack === 'At Risk' || onTrack === 'Delayed') priority = 'High';

  var srcLabel = (iss.reportedBy === 'Aman Raghuwanshi') ? 'CRM' : 'DPER';
  var taskType = (iss.kind === 'Deliverable') ? 'Design Deliverable — CRM'
               : 'Site Issue — ' + (iss.issueType || 'General');
  var description = iss.description || '';
  var metaNotes   = '[' + srcLabel + ': ' + project + ', ' + date + ']' + (iss.targetDate ? '' : ' [auto deadline]');

  sheet.appendRow([
    newId,                    // A TaskID
    '',                       // B ProjectID
    project,                  // C ProjectName
    assignee,                 // D AssignedTo
    taskType,                 // E Stage
    1,                        // F Disc. Multiplier (1.0 for issues)
    1,                        // G Stage Base Pts (1pt per issue)
    1,                        // H Units
    1,                        // I Weighted Pts = 1 × 1 × 1
    today,                    // J AssignedDate
    iss.targetDate || addDaysToStr(today,2), // K Deadline
    description,              // L Description (was Area)
    '',                       // M Drawing (unused for auto-tasks)
    'Not Started',            // N SelfStatus
    '',                       // O SelfStatusDate
    '',                       // P ActualCompletionDate
    'Pending',                // Q LeadApproved
    '',                       // R ApprovedBy
    '',                       // S ApprovalDate
    '',                       // T RevisionTag
    metaNotes,                // U Notes (source metadata only)
    srcLabel + ' — ' + (iss.reportedBy||'Execution Lead'), // V AssignedBy
    priority,                 // W Priority
  ]);
  parkRowIfStalled(sheet, project || '');  // stalled project → auto-park
  notifyTaskAssigned(assignee, project, [{taskType: taskType, description: description, targetDate: iss.targetDate || addDaysToStr(today,2)}]);

  Logger.log('Issue task created: ' + newId + ' → ' + assignee + ' / ' + taskType);
  return newId;
}

// ── writeSiteDecisions ─────────────────────────────────────
function writeSiteDecisions(subId, date, project, decisions, onTrack, lead) {
  if (!decisions || decisions.length === 0) return;
  var sheet  = db().getSheetByName(ASSIGN_TAB);
  if (!sheet) return;
  var today  = dateStr();
  var priority = (onTrack === 'At Risk' || onTrack === 'Delayed') ? 'High' : 'Medium';

  decisions.forEach(function(dec) {
    if (!dec.description) return;
    var newId = 'T-' + Utilities.getUuid().substring(0,8).toUpperCase();
    sheet.appendRow([
      newId,
      '',
      project,
      'Siddharth Inani',
      'Decision Pending',
      1,             // F Disc. Multiplier
      0,             // G Stage Base Pts
      1,             // H Units
      0,             // I Weighted Pts (0 — decisions are tracking tasks, not scored)
      today,
      addDaysToStr(today, 1), // Deadline = tomorrow (site is waiting)
      '',
      '',
      'Not Started',
      '', '',
      'Pending',
      '', '', '',
      dec.description + ' [From DPER: ' + project + ', ' + date + ', Lead: ' + lead + ']',
      lead,
      priority,
    ]);
    Logger.log('Decision task created for Siddharth: ' + newId);
  });
}

// ── getSiteIssues — for projects dashboard ─────────────────
function getSiteIssues(project) {
  var sheet = db().getSheetByName(SITE_ISSUES_TAB);
  if (!sheet) return {issues:[]};
  var rows  = sheet.getDataRange().getValues();
  var issues= [];
  for (var i=1; i<rows.length; i++) {
    var r    = rows[i];
    var proj = String(r[3]||'').trim();
    if (project && proj !== project) continue;
    var issStatus  = String(r[10]||'').trim();
    var resolvedDt = String(r[13]||'').substring(0,10); // N Resolved Date
    var sevenDaysAgo = addDaysToStr(dateStr(), -7);
    // Skip resolved issues older than 7 days
    if (issStatus === 'Resolved' && resolvedDt < sevenDaysAgo) continue;
    issues.push({
      issueId   : String(r[0]||''),
      subId     : String(r[1]||''),
      date      : String(r[2]||'').substring(0,10),
      project   : proj,
      issueNum  : r[4]||1,
      issueType : String(r[5]||''),
      description:String(r[6]||''),
      assignedTo: String(r[7]||''),
      priority  : r[8]||2,
      targetDate: String(r[9]||''),
      status    : String(r[10]||''),
      taskId    : String(r[11]||''),
    });
  }
  return {issues: issues};
}

// ════════════════════════════════════════════════════════════════
// getBlockersThisWeek — everything blocking work right now, collected from
// all three forms, for the current week (Mon–Sun):
//   • Tasks explicitly marked "Blocked" in the DPR (active, any date)
//   • DPR daily "Anything blocking you?"  (DAILY_SUMMARY col G)
//   • DPER "Blocking Tomorrow"            (SITE_EXECUTION col T)
// ════════════════════════════════════════════════════════════════
function latestNoteText(n) {
  if (!n) return '';
  var last = String(n).split('|').pop().trim();
  return last.replace(/^\d{4}-\d{2}-\d{2}:\s*/, '');
}
function getBlockersThisWeek() {
  var s = db();
  var mon = mondayOf(new Date());
  var monStr = dateStr(mon);
  var sun = new Date(mon); sun.setDate(sun.getDate() + 6);
  var sunStr = dateStr(sun);
  function inWeek(d) { return d && d >= monStr && d <= sunStr; }
  var out = [];

  // 1. Explicitly blocked TASKS (active until unblocked)
  var aSheet = s.getSheetByName(ASSIGN_TAB);
  if (aSheet && aSheet.getLastRow() > 1) {
    var ar = aSheet.getDataRange().getValues();
    for (var i = 1; i < ar.length; i++) {
      if (String(ar[i][13] || '').trim() === 'Blocked') {       // N SelfStatus
        out.push({ type:'Task', who:String(ar[i][3]||''), project:String(ar[i][2]||''),
          detail:String(ar[i][4]||''), reason:latestNoteText(ar[i][20]) || 'No reason given',
          date:dateStr(ar[i][14]) });                            // O SelfStatusDate
      }
    }
  }
  // 2. DPR daily blockers this week
  var dSheet = s.getSheetByName(SUMMARY_TAB);
  if (dSheet && dSheet.getLastRow() > 1) {
    var dr = dSheet.getDataRange().getValues();
    for (var j = 1; j < dr.length; j++) {
      var bl = String(dr[j][6] || '').trim();                    // G Anything Blocking
      var dt = dateStr(dr[j][0]);                                // A Date
      if (bl && inWeek(dt)) out.push({ type:'Daily', who:String(dr[j][2]||''), project:'',
        detail:'Daily report', reason:bl, date:dt });
    }
  }
  // 3. DPER site blockers this week
  var eSheet = s.getSheetByName(SITE_EXEC_TAB);
  if (eSheet && eSheet.getLastRow() > 1) {
    var er = eSheet.getDataRange().getValues();
    for (var k = 1; k < er.length; k++) {
      var sb = String(er[k][19] || '').trim();                   // T Blocking Tomorrow
      var edt = dateStr(er[k][1]);                               // B Date
      if (sb && inWeek(edt)) out.push({ type:'Site', who:String(er[k][4]||''),
        project:String(er[k][3]||''), detail:'Site execution', reason:sb, date:edt });
    }
  }
  out.sort(function(a, b){ return String(b.date||'').localeCompare(String(a.date||'')); });
  return { weekStart:monStr, weekEnd:sunStr, count:out.length, blockers:out };
}

// ════════════════════════════════════════════════════════════════
// PROJECTS HEALTH — "which projects need attention today" (EPIC B)
// Stages (PROJECTS col C): Briefing · Arch Design · Arch WDs · Civil Execution ·
//   Interior Design · Interior WDs · Interiors Execution · Finishing/Handover ·
//   On hold · New Lead · Completed · Dead
// No money amounts are returned — bill STATUS + dates only.
// ════════════════════════════════════════════════════════════════
var DESIGN_STAGES = ['Briefing','Arch Design','Arch WDs','Interior Design','Interior WDs'];
function pjDaysAgo(d, today){ return d ? Math.round((new Date(today)-new Date(d))/86400000) : 9999; }
function engagementOverdue(stage, p, today){
  if (stage === 'Civil Execution')      return pjDaysAgo(p.lastVisit, today) > 15;
  if (stage === 'Interiors Execution')  return pjDaysAgo(p.lastVisit, today) > 7;
  if (stage === 'Finishing/Handover')   return pjDaysAgo(p.lastConn,  today) > 15;
  if (DESIGN_STAGES.indexOf(stage) > -1){
    var last = [p.lastConn, p.lastVisit, p.lastMeeting].filter(Boolean).sort().pop() || '';
    return pjDaysAgo(last, today) > 7;
  }
  return false;
}
function getProjectsHealth(){
  var s = db(), today = dateStr();
  var mon = dateStr(mondayOf(new Date())), sun = addDaysToStr(mon, 6);

  var pSheet = s.getSheetByName(PROJECTS_TAB);
  var pr = pSheet ? pSheet.getDataRange().getValues() : [[]];
  var P = {}, order = [];
  for (var i=1;i<pr.length;i++){
    var name = String(pr[i][1]||'').trim(); if(!name) continue;
    var key = name.toLowerCase();
    P[key] = { name:name, stage:String(pr[i][2]||'').trim(), discipline:String(pr[i][3]||''),
      lead:String(pr[i][5]||''), client:String(pr[i][6]||''),
      openTasks:0, tasksThisWeek:0, delayedTasks:0, openIssues:0,
      lastTask:'', lastVisit:'', lastConn:'', lastMeeting:'', connBy:'',
      lastBillRaised:'', lastPayCleared:'', billOverdue:false, dperPct:'' };
    order.push(key);
  }
  function newer(o,f,d){ if(d && o[f] < d) o[f]=d; }

  var aSheet = s.getSheetByName(ASSIGN_TAB);
  if(aSheet){ var ar=aSheet.getDataRange().getValues();
    for(var j=1;j<ar.length;j++){ var pk=String(ar[j][2]||'').trim().toLowerCase(); if(!P[pk])continue;
      var ss=String(ar[j][13]||'').trim(), ssd=cellDate(ar[j][14]), td=cellDate(ar[j][10]);
      var dispo=String(ar[j][COL_BLK_DISPO-1]||'').trim();
      if(ssd) newer(P[pk],'lastTask',ssd);
      var inactive=(ss==='Blocked'&&dispo==='Cancelled')||ss==='Parked'||ss==='Reassigned'||ss==='Work Not Done';
      if(ss!=='Done' && !inactive){ P[pk].openTasks++; if(td && td<today) P[pk].delayedTasks++; }
      if(ssd>=mon && ssd<=sun) P[pk].tasksThisWeek++;
    }
  }
  var iSheet=s.getSheetByName(SITE_ISSUES_TAB);
  if(iSheet){ var ir=iSheet.getDataRange().getValues();
    for(var k=1;k<ir.length;k++){ var pk=String(ir[k][3]||'').trim().toLowerCase(); if(!P[pk])continue;
      if(String(ir[k][10]||'').trim()!=='Resolved') P[pk].openIssues++; }
  }
  var cSheet=s.getSheetByName(CRM_LOG_TAB);
  if(cSheet){ var cr=cSheet.getDataRange().getValues();
    for(var m=1;m<cr.length;m++){ var pk=String(cr[m][6]||'').trim().toLowerCase(); if(!P[pk])continue;
      if(String(cr[m][4]||'').trim()!=='Client Connection') continue;
      var cd=cellDate(cr[m][2]), typ=String(cr[m][5]||'');
      if(cd && cd>P[pk].lastConn){ P[pk].lastConn=cd; P[pk].connBy=String(cr[m][3]||''); }
      if(/meet|visit/i.test(typ)) newer(P[pk],'lastMeeting',cd);
    }
  }
  var eSheet=s.getSheetByName(SITE_EXEC_TAB);
  if(eSheet){ var er=eSheet.getDataRange().getValues();
    for(var n=1;n<er.length;n++){ var pk=String(er[n][3]||'').trim().toLowerCase(); if(!P[pk])continue;
      var ed=cellDate(er[n][1]); if(ed) newer(P[pk],'lastVisit',ed);
      var pct=String(er[n][9]||'').trim(); if(pct) P[pk].dperPct=pct; }
  }
  var bSheet=s.getSheetByName(BILLING_TAB);
  if(bSheet){ var br=bSheet.getDataRange().getValues();
    for(var q=1;q<br.length;q++){ var pk=String(br[q][2]||'').trim().toLowerCase(); if(!P[pk])continue;
      var bd=cellDate(br[q][3]), rd=cellDate(br[q][6]);
      var amt=parseFloat(br[q][4])||0, rec=parseFloat(br[q][5])||0, st=String(br[q][8]||'').trim().toLowerCase();
      if(bd) newer(P[pk],'lastBillRaised',bd);
      if(rd) newer(P[pk],'lastPayCleared',rd);
      var unpaid = rec < amt && !/clear|paid|received|complete/.test(st);
      if(unpaid && bd && pjDaysAgo(bd,today)>30) P[pk].billOverdue=true;
    }
  }

  var cards=[], newLeadKeys=[];
  order.forEach(function(key){
    var p=P[key]; if(p.stage==='Dead') return;
    if(p.stage==='New Lead'){ newLeadKeys.push(p); return; }
    var la=[p.lastTask,p.lastVisit,p.lastConn].filter(Boolean).sort().pop()||'';
    p.lastActivity=la; p.lastActivityDays = la?pjDaysAgo(la,today):null;
    p.stalled = p.stage==='Stalled';
    var inactive = p.stage==='On hold'||p.stage==='Completed'||p.stalled;
    p.neglected = !inactive && (!la || pjDaysAgo(la,today)>7);
    p.engagementOverdue = inactive ? false : engagementOverdue(p.stage, p, today);
    p.paymentOverdue = p.billOverdue;
    p.behind = p.delayedTasks>0;
    var rag='green';
    if(inactive) rag='grey';
    else if(p.billOverdue || p.engagementOverdue || (la && pjDaysAgo(la,today)>14)) rag='red';
    else if(p.neglected || p.behind || p.openIssues>0) rag='amber';
    p.rag=rag;
    p.billStatus = p.billOverdue ? 'overdue'
      : (p.lastPayCleared && (!p.lastBillRaised || p.lastPayCleared>=p.lastBillRaised) ? 'cleared'
      : (p.lastBillRaised ? 'due' : '—'));
    cards.push(p);
  });
  var rank={red:0,amber:1,green:2,grey:3};
  cards.sort(function(a,b){ return (rank[a.rag]-rank[b.rag]) || (b.openIssues-a.openIssues) ||
    ((b.lastActivityDays||0)-(a.lastActivityDays||0)); });

  // New Leads pipeline — status/last-connection from LEADS, joined by client/project name
  var leadIdx={};
  var lSheet=s.getSheetByName(LEADS_TAB);
  if(lSheet){ var lr=lSheet.getDataRange().getValues();
    for(var x=1;x<lr.length;x++){ var nm=String(lr[x][1]||'').trim().toLowerCase(); if(!nm)continue;
      leadIdx[nm]={ status:String(lr[x][5]||''), lastContacted:cellDate(lr[x][8]), by:String(lr[x][6]||'') }; }
  }
  var newLeads = newLeadKeys.map(function(p){
    var L = leadIdx[p.name.toLowerCase()] || leadIdx[(p.client||'').toLowerCase()] || {};
    return { project:p.name, status:L.status||'—', lastConnection:L.lastContacted||p.lastConn||'',
      connBy:L.by||p.connBy||'', tasks:p.openTasks };
  });

  return { today:today, weekStart:mon, projects:cards, newLeads:newLeads, counts:{
      total:cards.length,
      neglected:cards.filter(c=>c.neglected).length,
      paymentOverdue:cards.filter(c=>c.paymentOverdue).length,
      engagementOverdue:cards.filter(c=>c.engagementOverdue).length,
      behind:cards.filter(c=>c.behind).length }};
}

// Per-project drawer detail
function getProjectDetail(project){
  var s=db(), pj=String(project||'').trim(), pjl=pj.toLowerCase(), today=dateStr();
  var mon=dateStr(mondayOf(new Date())), sun=addDaysToStr(mon,6);
  var out={ project:pj, openIssues:[], actionItems:[], tasks:[], siteVisits:[], connections:[],
    otherActivities:[], billables:[], lastBillRaised:'', lastPayCleared:'', dperPct:'' };

  // Action items raised in meeting / site-visit logs (DECISION_LOG) — shown under Issues.
  var dlSheet=s.getSheetByName(DECISION_LOG_TAB);
  if(dlSheet && dlSheet.getLastRow()>1){ var dl=dlSheet.getDataRange().getValues();
    for(var di=1;di<dl.length;di++){ if(String(dl[di][2]||'').trim().toLowerCase()!==pjl)continue;
      if(isDeadDecision(dl[di][8]))continue;   // items of deleted logs / removed on review
      out.actionItems.push({ category:String(dl[di][4]||''), owner:String(dl[di][5]||''),
        text:String(dl[di][6]||''), date:cellDate(dl[di][3]), status:String(dl[di][8]||'Open') }); }
    out.actionItems.sort((a,b)=>(b.date||'').localeCompare(a.date||''));
  }

  var iSheet=s.getSheetByName(SITE_ISSUES_TAB);
  if(iSheet){ var ir=iSheet.getDataRange().getValues();
    for(var k=1;k<ir.length;k++){ if(String(ir[k][3]||'').trim().toLowerCase()!==pjl)continue;
      var st=String(ir[k][10]||'').trim(); if(st==='Resolved')continue;
      out.openIssues.push({ desc:String(ir[k][6]||''), type:String(ir[k][5]||''), status:st,
        assignedTo:String(ir[k][7]||''), targetDate:cellDate(ir[k][9]), date:cellDate(ir[k][2]) }); }
    var iord={Open:0,Escalated:1}; out.openIssues.sort((a,b)=>(iord[a.status]??2)-(iord[b.status]??2));
  }
  var aSheet=s.getSheetByName(ASSIGN_TAB);
  if(aSheet){ var ar=aSheet.getDataRange().getValues();
    for(var j=1;j<ar.length;j++){ if(String(ar[j][2]||'').trim().toLowerCase()!==pjl)continue;
      var ss=String(ar[j][13]||'').trim(), ssd=cellDate(ar[j][14]), tt=String(ar[j][4]||'');
      var dispo=String(ar[j][COL_BLK_DISPO-1]||'').trim();
      if((ss==='Blocked'&&dispo==='Cancelled')||ss==='Reassigned') continue; // exclude approved-blocked
      var done = ss==='Done';
      if(done && !(ssd>=mon && ssd<=sun)) continue;  // only this week's done
      // visit task → hours from col G when done
      if(isVisitTask(tt) && done){ out.siteVisits.push({ who:String(ar[j][3]||''), hours:parseFloat(ar[j][6])||'', date:ssd, type:tt }); }
      out.tasks.push({ taskType:tt, assignedTo:String(ar[j][3]||''), selfStatus:ss, date:ssd, deadline:cellDate(ar[j][10]) });
    }
  }
  var eSheet=s.getSheetByName(SITE_EXEC_TAB);
  if(eSheet){ var er=eSheet.getDataRange().getValues();
    for(var n=1;n<er.length;n++){ if(String(er[n][3]||'').trim().toLowerCase()!==pjl)continue;
      var ed=cellDate(er[n][1]); out.siteVisits.push({ who:String(er[n][4]||''), hours:'', date:ed, type:'Site report (DPER)' });
      var pct=String(er[n][9]||'').trim(); if(pct) out.dperPct=pct; }
  }
  out.siteVisits.sort((a,b)=>(b.date||'').localeCompare(a.date||''));
  var cSheet=s.getSheetByName(CRM_LOG_TAB);
  if(cSheet){ var cr=cSheet.getDataRange().getValues();
    for(var m=1;m<cr.length;m++){ if(String(cr[m][6]||'').trim().toLowerCase()!==pjl)continue;
      var cat=String(cr[m][4]||'').trim();
      var rec={ date:cellDate(cr[m][2]), by:String(cr[m][3]||''), type:String(cr[m][5]||''), notes:String(cr[m][7]||'') };
      if(cat==='Client Connection') out.connections.push(rec);
      else out.otherActivities.push(rec); }   // Vendor / Site issues / TnCP / BNI etc.
    out.connections.sort((a,b)=>(b.date||'').localeCompare(a.date||''));
    out.otherActivities.sort((a,b)=>(b.date||'').localeCompare(a.date||''));
  }
  var bSheet=s.getSheetByName(BILLING_TAB);
  if(bSheet){ var br=bSheet.getDataRange().getValues();
    for(var q=1;q<br.length;q++){ if(String(br[q][2]||'').trim().toLowerCase()!==pjl)continue;
      var bd=cellDate(br[q][3]), rd=cellDate(br[q][6]);
      if(bd && bd>out.lastBillRaised) out.lastBillRaised=bd;
      if(rd && rd>out.lastPayCleared) out.lastPayCleared=rd; }
  }
  // Billables raised on DPR (BILL_REQUESTS) — stage + status only, NO amounts.
  var brq=s.getSheetByName(BILL_REQ_TAB);
  if(brq && brq.getLastRow()>1){ var qr=brq.getDataRange().getValues();
    for(var bi=1;bi<qr.length;bi++){ if(String(qr[bi][3]||'').trim().toLowerCase()!==pjl)continue;
      out.billables.push({ date:cellDate(qr[bi][1]), raisedBy:String(qr[bi][2]||''),
        discipline:String(qr[bi][4]||''), stage:String(qr[bi][5]||''), status:String(qr[bi][6]||'') }); }
    out.billables.sort((a,b)=>(b.date||'').localeCompare(a.date||''));
  }
  return out;
}

// ════════════════════════════════════════════════════════════════
// getProjectWeeklyReport — weekly drill-down for the projects dashboard
// ════════════════════════════════════════════════════════════════
function getProjectWeeklyReport(project, weekStart) {
  var s = db();
  var pj = String(project||'').trim(), pjl = pj.toLowerCase();
  var today = dateStr();
  var mon   = weekStart || dateStr(mondayOf(new Date()));
  var sat   = addDaysToStr(mon, 5);
  var lastMon = addDaysToStr(mon, -7);
  var lastSat = addDaysToStr(mon, -2);

  var out = {
    project: pj, weekStart: mon,
    lastWeekRange: fmtDateRange(lastMon, lastSat),
    thisWeekRange: fmtDateRange(mon, sat),
    lastWeekDone: [],
    inProgress: [],
    delayed: [],
    nextWeekTasks: [],
    openIssues: [],
    lastVisitDate: '', lastVisitBy: ''
  };

  var aSheet = s.getSheetByName(ASSIGN_TAB);
  if (aSheet && aSheet.getLastRow() > 1) {
    var ar = aSheet.getDataRange().getValues();
    for (var j = 1; j < ar.length; j++) {
      if (String(ar[j][2]||'').trim().toLowerCase() !== pjl) continue;
      var ss   = String(ar[j][13]||'').trim();
      var ssd  = cellDate(ar[j][14]);
      var dl   = cellDate(ar[j][10]);
      var tt   = String(ar[j][4]||'');
      var who  = String(ar[j][3]||'');
      var area  = String(ar[j][11]||'');
      var draw  = String(ar[j][12]||'');
      var notes = String(ar[j][20]||'');
      var description = area ? (draw ? area + ' — ' + draw : area) : draw;
      var dsp  = String(ar[j][COL_BLK_DISPO-1]||'').trim();
      if (dsp === 'Parked' || dsp === 'Parked (Stalled)') continue;
      if (ss === 'Reassigned') continue;

      var task = { taskType:tt, assignedTo:who, description:description, notes:notes, deadline:dl, selfStatus:ss };

      if (ss === 'Done') {
        if (ssd >= lastMon && ssd <= lastSat) out.lastWeekDone.push(task);
      } else if (dl && dl < today) {
        out.delayed.push(task);
      } else if (dl >= mon && dl <= sat) {
        out.nextWeekTasks.push(task);
      } else {
        out.inProgress.push(task);
      }
    }
  }

  // Last visit — scan SITE_EXECUTION and done visit tasks historically
  var eSheet = s.getSheetByName(SITE_EXEC_TAB);
  if (eSheet && eSheet.getLastRow() > 1) {
    var er = eSheet.getDataRange().getValues();
    for (var n = 1; n < er.length; n++) {
      if (String(er[n][3]||'').trim().toLowerCase() !== pjl) continue;
      var vd = cellDate(er[n][1]);
      if (vd && vd > out.lastVisitDate) { out.lastVisitDate = vd; out.lastVisitBy = String(er[n][4]||''); }
    }
  }
  if (aSheet && aSheet.getLastRow() > 1) {
    var ar2 = aSheet.getDataRange().getValues();
    for (var k = 1; k < ar2.length; k++) {
      if (String(ar2[k][2]||'').trim().toLowerCase() !== pjl) continue;
      if (!isVisitTask(String(ar2[k][4]||''))) continue;
      if (String(ar2[k][13]||'').trim() !== 'Done') continue;
      var vssd = cellDate(ar2[k][14]);
      if (vssd && vssd > out.lastVisitDate) { out.lastVisitDate = vssd; out.lastVisitBy = String(ar2[k][3]||''); }
    }
  }

  var iSheet = s.getSheetByName(SITE_ISSUES_TAB);
  if (iSheet && iSheet.getLastRow() > 1) {
    var ir = iSheet.getDataRange().getValues();
    for (var m = 1; m < ir.length; m++) {
      if (String(ir[m][3]||'').trim().toLowerCase() !== pjl) continue;
      var ist = String(ir[m][10]||'').trim();
      if (ist === 'Resolved') continue;
      out.openIssues.push({ desc:String(ir[m][6]||''), status:ist,
        assignedTo:String(ir[m][7]||''), targetDate:cellDate(ir[m][9]) });
    }
  }

  return out;
}

// Form drafts — one per user+form (keyed by verified email, optionally
// namespaced by formType), so an unsubmitted form survives a failed submit
// or an interrupted session, even across devices. 'tasks' (Bulk Task
// Planning, the original caller) keeps the bare-email key it always used —
// changing that would orphan any draft already sitting in the sheet under
// the old key. Every other form gets its own email|formType key so they
// don't collide with each other or with tasks.
function draftKey(email, formType){
  var e = String(email||'').trim().toLowerCase();
  var f = String(formType||'tasks').trim().toLowerCase();
  return f === 'tasks' ? e : e + '|' + f;
}
// Plan Tasks drafts — one per user (keyed by verified email), so an
// unsubmitted bulk plan survives a failed submit even across devices.
function savePlanDraft(email, draft, formType){
  var sh = getOrCreate('PLAN_DRAFTS', function(s){ s.appendRow(['Email','Draft','Updated']); });
  var key = draftKey(email, formType);
  var val = String(draft||'').slice(0, 48000);
  var rows = sh.getDataRange().getValues();
  for (var i=1;i<rows.length;i++){
    if (String(rows[i][0]||'').toLowerCase()===key){ sh.getRange(i+1,2,1,2).setValues([[val, new Date()]]); return {status:'ok'}; }
  }
  sh.appendRow([key, val, new Date()]);
  return {status:'ok'};
}
function getPlanDraft(email, formType){
  var sh = db().getSheetByName('PLAN_DRAFTS'); if(!sh) return {draft:''};
  var key = draftKey(email, formType);
  var rows = sh.getDataRange().getValues();
  for (var i=1;i<rows.length;i++){
    if (String(rows[i][0]||'').toLowerCase()===key)
      return {draft:String(rows[i][1]||''), updated: rows[i][2]? new Date(rows[i][2]).getTime() : 0};
  }
  return {draft:''};
}
// Manager-only recovery tool (2026-09): a team member's own getPlanDraft
// only ever returns THEIR OWN draft (keyed off their verified authEmail),
// by design -- there was no way for a lead to check whether someone else's
// failed submission left an unsent draft sitting server-side. Same lookup,
// just parameterized by whatever email/formType the manager asks for.
function getPlanDraftForMember(email, formType){
  return getPlanDraft(email, formType);
}

// ════════════════════════════════════════════════════════════════
// getWeeklyProjectDigest — per-project weekly summary (managers only).
// Buckets every source by project for the Mon–Sat week. "Active" = at least
// one item this week (its own page); the rest are listed name/stage/last-seen.
// NO money amounts — billing shows events only.
// ════════════════════════════════════════════════════════════════
function getWeeklyProjectDigest(weekStart){
  var s=db();
  var mon=weekStart||dateStr(mondayOf(new Date())), sat=addDaysToStr(mon,5);
  function inWk(d){ return d && d>=mon && d<=sat; }
  var P={}, order=[];
  var pSheet=s.getSheetByName(PROJECTS_TAB);
  if(pSheet){ var pr=pSheet.getDataRange().getValues();
    for(var i=1;i<pr.length;i++){ var nm=String(pr[i][1]||'').trim(); if(!nm) continue; var k=nm.toLowerCase();
      if(!P[k]){ P[k]={name:nm, stage:String(pr[i][2]||'').trim(), lastActivity:'',
        meetings:[], tasksDone:[], connections:[], others:[], billing:[], visits:[], actions:[], issues:[], progress:[]}; order.push(k); } }
  }
  function touch(k,d){ if(P[k]&&d&&(!P[k].lastActivity||d>P[k].lastActivity)) P[k].lastActivity=d; }

  var ml=s.getSheetByName(MEETING_LOG_TAB);
  if(ml){ var mr=ml.getDataRange().getValues();
    for(var i=1;i<mr.length;i++){ if(String(mr[i][15]||'').trim()==='Deleted')continue;
      var k=String(mr[i][4]||'').trim().toLowerCase(); if(!P[k])continue; var d=cellDate(mr[i][1]); touch(k,d);
      if(inWk(d)) P[k].meetings.push({date:d, type:String(mr[i][3]||''), hours:parseFloat(mr[i][11])||0, who:[String(mr[i][6]||''),String(mr[i][7]||'')].filter(Boolean).join(', ')}); } }
  var a=s.getSheetByName(ASSIGN_TAB);
  var visitHrs={};   // project|date → hours (from Site Visit/Meeting tasks) for the visit lines
  if(a){ var ar=a.getDataRange().getValues();
    for(var i=1;i<ar.length;i++){ var k=String(ar[i][2]||'').trim().toLowerCase(); if(!P[k])continue;
      var tt=String(ar[i][4]||'').trim();
      var isVM=(tt==='Site Visit'||tt==='Meeting'||tt==='Material Selection');
      var ss=String(ar[i][13]||'').trim(), sd=cellDate(ar[i][14]); touch(k,sd);
      if(isVM){ var wp=parseFloat(ar[i][8])||0; var hrs=(tt==='Site Visit'||tt==='Material Selection')?wp/2:wp; var vd=cellDate(ar[i][9])||sd; if(hrs>0) visitHrs[k+'|'+vd]=(visitHrs[k+'|'+vd]||0)+Math.round(hrs*10)/10; }
      // De-dupe: visit/meeting tasks show under "Site visits", not "Tasks completed"
      if(ss==='Done'&&inWk(sd)&&!isVM) P[k].tasksDone.push({date:sd, who:String(ar[i][3]||''), task:tt, desc:[String(ar[i][11]||''),String(ar[i][12]||'')].filter(Boolean).join(' · ')}); } }
  var c=s.getSheetByName(CRM_LOG_TAB);
  if(c){ var cr=c.getDataRange().getValues();
    for(var i=1;i<cr.length;i++){ var k=String(cr[i][6]||'').trim().toLowerCase(); if(!P[k])continue;
      var d=cellDate(cr[i][2]); touch(k,d); if(!inWk(d))continue; var rec={date:d, by:String(cr[i][3]||''), type:String(cr[i][5]||''), notes:String(cr[i][7]||'')};
      if(String(cr[i][4]||'').trim()==='Client Connection') P[k].connections.push(rec); else P[k].others.push(rec); } }
  var b=s.getSheetByName(BILLING_TAB);
  if(b){ var br=b.getDataRange().getValues();
    for(var i=1;i<br.length;i++){ var k=String(br[i][2]||'').trim().toLowerCase(); if(!P[k])continue;
      var bd=cellDate(br[i][3]), rd=cellDate(br[i][6]); touch(k,bd); touch(k,rd);
      if(inWk(bd)) P[k].billing.push({date:bd, event:'Bill raised'});
      if(inWk(rd)) P[k].billing.push({date:rd, event:'Payment received'}); } }
  var brq=s.getSheetByName(BILL_REQ_TAB);
  if(brq){ var qr=brq.getDataRange().getValues();
    for(var i=1;i<qr.length;i++){ var k=String(qr[i][3]||'').trim().toLowerCase(); if(!P[k])continue;
      var d=cellDate(qr[i][1]); touch(k,d); if(inWk(d)) P[k].billing.push({date:d, event:'Billable reached — '+String(qr[i][4]||'')+' · '+String(qr[i][5]||'')}); } }
  var e=s.getSheetByName(SITE_EXEC_TAB);
  if(e){ var er=e.getDataRange().getValues();
    for(var i=1;i<er.length;i++){ var k=String(er[i][3]||'').trim().toLowerCase(); if(!P[k])continue;
      var d=cellDate(er[i][1]); touch(k,d);
      if(!inWk(d)) continue;
      // Only rows where a site visit was actually done (col F) count as a visit —
      // a daily project report alone is not a visit. Attach measured hours.
      if(String(er[i][5]||'').trim().toLowerCase()==='yes')
        P[k].visits.push({date:d, who:String(er[i][4]||''), hours:visitHrs[k+'|'+d]||0});
      // Site-progress narrative (Works Completed Today, col H)
      var works=String(er[i][7]||'').trim();
      if(works) P[k].progress.push({date:d, text:works}); } }
  var dl=s.getSheetByName(DECISION_LOG_TAB);
  if(dl){ var dr=dl.getDataRange().getValues();
    for(var i=1;i<dr.length;i++){ if(isDeadDecision(dr[i][8]))continue;
      var k=String(dr[i][2]||'').trim().toLowerCase(); if(!P[k])continue; var d=cellDate(dr[i][3]); touch(k,d);
      if(inWk(d)) P[k].actions.push({date:d, cat:String(dr[i][4]||''), owner:String(dr[i][5]||''), text:String(dr[i][6]||'')}); } }
  var iss=s.getSheetByName(SITE_ISSUES_TAB);
  if(iss){ var ir=iss.getDataRange().getValues();
    for(var i=1;i<ir.length;i++){ var k=String(ir[i][3]||'').trim().toLowerCase(); if(!P[k])continue;
      var d=cellDate(ir[i][2]); touch(k,d); if(inWk(d)) P[k].issues.push({date:d, desc:String(ir[i][6]||''), status:String(ir[i][10]||'')}); } }

  function cnt(p){ return p.meetings.length+p.tasksDone.length+p.connections.length+p.others.length+p.billing.length+p.visits.length+p.actions.length+p.issues.length; }
  var active=[], inactive=[];
  order.forEach(function(k){ var p=P[k]; if(p.stage==='Dead') return;
    if(cnt(p)>0) active.push(p); else inactive.push({name:p.name, stage:p.stage||'—', lastActivity:p.lastActivity||''}); });
  active.sort(function(x,y){ return cnt(y)-cnt(x); });
  inactive.sort(function(x,y){ return (x.lastActivity||'').localeCompare(y.lastActivity||''); });

  // ── Contacted vs not-contacted (client-facing projects only) — same
  // "ongoing" definition getAmanWeeklyStats uses for Client Connection
  // Coverage, so this partition lines up with his actual score instead of
  // inventing a second rule. "Contacted" = at least one CRM_LOG Client
  // Connection row this week, from ANY team member (not just Aman) — the
  // digest already collects that into p.connections above.
  var EXCL_STAGE = ['completed','closed','dead','cancelled','proposal','new lead','hold','on hold','finishing','handover','stalled'];
  function isExcludedStage(stat){ stat=String(stat||'').toLowerCase();
    for (var ei=0; ei<EXCL_STAGE.length; ei++){ if (stat.indexOf(EXCL_STAGE[ei])>-1) return true; } return false; }
  var contacted=[], notContacted=[];
  order.forEach(function(k){
    var p=P[k];
    if (isExcludedStage(p.stage)) return;
    if (p.connections.length>0){
      var byWho=[];
      p.connections.forEach(function(c){ if(c.by && byWho.indexOf(c.by)===-1) byWho.push(c.by); });
      contacted.push({name:p.name, stage:p.stage||'—', count:p.connections.length,
        lastContact:p.connections.reduce(function(m,c){ return c.date>m?c.date:m; },''), by:byWho.join(', ')});
    } else {
      notContacted.push({name:p.name, stage:p.stage||'—', lastActivity:p.lastActivity||''});
    }
  });
  contacted.sort(function(x,y){ return y.count-x.count; });
  notContacted.sort(function(x,y){ return (x.lastActivity||'').localeCompare(y.lastActivity||''); });

  // ── New leads this week — LEADS col H (Lead Creation Date) ──────────
  var newLeads=[];
  var lSheet=s.getSheetByName(LEADS_TAB);
  if (lSheet && lSheet.getLastRow()>1){
    var lr=lSheet.getDataRange().getValues();
    for (var li=1; li<lr.length; li++){
      var cdate=String(lr[li][7]||'').substring(0,10);
      if (!cdate || cdate<mon || cdate>sat) continue;
      newLeads.push({ name:String(lr[li][1]||''), source:String(lr[li][13]||''),
        status:String(lr[li][5]||''), contactedBy:String(lr[li][6]||''), date:cdate });
    }
  }
  newLeads.sort(function(x,y){ return x.date.localeCompare(y.date); });

  return {weekStart:mon, weekEnd:sat, active:active, inactive:inactive,
    contacted:contacted, notContacted:notContacted, newLeads:newLeads,
    counts:{active:active.length, inactive:inactive.length, contacted:contacted.length,
      notContacted:notContacted.length, newLeads:newLeads.length}};
}

// ── getSiteExecutionSummary — per project ──────────────────
function getSiteExecutionSummary(project) {
  var sheet = db().getSheetByName(SITE_EXEC_TAB);
  if (!sheet || sheet.getLastRow() < 2) return {entries:[]};
  var rows  = sheet.getDataRange().getValues();
  var entries = [];
  for (var i=1; i<rows.length; i++) {
    var r    = rows[i];
    var proj = String(r[3]||'').trim();
    if (project && proj !== project) continue;
    entries.push({
      subId      : String(r[0]||''),
      date       : String(r[1]||'').substring(0,10), // B=date
      project    : proj,
      lead       : String(r[4]||''),
      siteVisit  : String(r[5]||''),
      stage      : String(r[6]||''),
      worksToday : String(r[7]||''),
      pctPlan    : r[8]||0,
      pctOverall : r[9]||0,
      onTrack    : String(r[11]||''),
      delayReason: String(r[12]||''),
      blocking   : String(r[19]||''),
    });
  }
  // Return last 30 entries sorted recent first
  entries.sort(function(a,b){ return b.date.localeCompare(a.date); });
  return {entries: entries.slice(0,30)};
}

// ── migrateDPERData — run once from editor ─────────────────
// migrateDPERData removed — migration complete

// ── resolveIssue — called from Projects Dashboard ─────────
function resolveIssue(issueId) {
  var sheet = db().getSheetByName(SITE_ISSUES_TAB);
  if (!sheet) return {status:'error', message:'SITE_ISSUES tab not found'};
  var rows  = sheet.getDataRange().getValues();
  for (var i=1; i<rows.length; i++) {
    if (String(rows[i][0]||'').trim() === issueId) {
      sheet.getRange(i+1, 11).setValue('Resolved'); // K Status
      sheet.getRange(i+1, 14).setValue(dateStr());  // N Resolved Date
      Logger.log('Issue resolved manually: ' + issueId);
      return {status:'ok', issueId:issueId, resolvedDate:dateStr()};
    }
  }
  return {status:'error', message:'Issue not found: ' + issueId};
}

// ════════════════════════════════════════════════════════════════
// TRIGGER SETUP — run once manually from Apps Script editor
// ════════════════════════════════════════════════════════════════

// Run this ONCE manually to set up the Monday 8AM trigger
// 2026-09: was Monday-only. Switched to daily so a single failed run (see
// syncVisitSchedule's new try/catch above) self-heals the very next morning
// instead of leaving that week's visits/meetings unassigned for a full
// week with no one noticing -- pushVisitTasks/flagMissedVisits are both
// idempotent (Priority 1 in calcNextVisitDate treats any already-open task
// as already-scheduled), so a daily rerun is safe: it never re-pushes or
// re-emails a task that already exists, it only catches what Monday missed.
// Under normal conditions this still means "assigned by Monday morning"
// exactly as before, since every VISIT_PLANNER entry due that week becomes
// due on Monday's run same as always -- the other 6 days are a safety net,
// not a behavior change to when things normally get pushed.
// Generic manager-only cleanup for a ghost trigger -- a trigger installed
// against a function that's since been renamed/removed, which just fails
// silently (well, not silently -- it emails the script owner a failure
// notice) every time it fires. 2026-09: found `sendDailyApprovalEmail`
// firing daily at 8pm and failing every time, because the function it
// called was deleted (collateral damage from the TEAM_SCORECARD removal
// commit, which also swept up this unrelated daily-digest feature and its
// helpers). Same shape of bug as the `runVisitScheduler` ghost trigger
// setupMondayTrigger already cleans up below -- generalized here so the
// next one of these doesn't need its own bespoke cleanup function.
function deleteTriggersByHandler(handlerName) {
  var name = String(handlerName||'').trim();
  if (!name) return {status:'error', message:'handlerName required'};
  var triggers = ScriptApp.getProjectTriggers();
  var deleted = [];
  triggers.forEach(function(t) {
    if (t.getHandlerFunction() === name) {
      ScriptApp.deleteTrigger(t);
      deleted.push(name);
    }
  });
  return {status:'ok', deletedCount: deleted.length};
}

function setupMondayTrigger() {
  // Delete existing visit scheduling triggers, including the stale
  // 'runVisitScheduler' name from a pre-rename version of this project —
  // that trigger was never removed and has been firing weekly against a
  // function that no longer exists (mail: "Script function not found:
  // runVisitScheduler", every Monday ~8:15 AM).
  var triggers = ScriptApp.getProjectTriggers();
  triggers.forEach(function(t) {
    if (t.getHandlerFunction() === 'syncVisitSchedule' ||
        t.getHandlerFunction() === 'pushVisitTasks' ||
        t.getHandlerFunction() === 'runVisitScheduler') {
      ScriptApp.deleteTrigger(t);
      Logger.log('Deleted trigger: ' + t.getHandlerFunction());
    }
  });

  // Create new daily 7-8AM trigger (was Monday-only — see comment above)
  ScriptApp.newTrigger('syncVisitSchedule')
    .timeBased()
    .everyDays(1)
    .atHour(7)
    .create();

  Logger.log('Daily 7AM trigger created for syncVisitSchedule');
}

// ════════════════════════════════════════════════════════════════
// getDeepakVisitSummary — weekly site visit coverage for Deepak
// Returns per-project visit status for the current or given week
// Sources: VISIT_PLANNER (assigned projects) + SITE_EXECUTION (DPER)
//          + TASK_ASSIGNMENTS (completed visit tasks)
// ════════════════════════════════════════════════════════════════
function getDeepakVisitSummary(weekStart) {
  var mon = weekStart || dateStr(mondayOf(new Date()));
  var sat = addDaysToStr(mon, 5);
  var today = dateStr();

  // ── 1. Deepak's assigned projects from VISIT_PLANNER ─────────
  var planSheet = db().getSheetByName(PLANNER_TAB);
  var assignedProjects = []; // projects Deepak is supposed to visit weekly
  if (planSheet && planSheet.getLastRow() > 3) {
    var pRows = planSheet.getRange(4, 1, planSheet.getLastRow()-3, 9).getValues();
    pRows.forEach(function(r) {
      var proj     = String(r[0]||'').trim();
      var active   = String(r[6]||'Yes').trim().toLowerCase();
      var assignee = String(r[2]||'').trim();
      if (!proj || active === 'no') return;
      var assignees = assignee.split(',').map(function(a){ return a.trim(); });
      if (assignees.indexOf('Deepak Soni') > -1 &&
          assignedProjects.indexOf(proj) === -1) {
        assignedProjects.push(proj);
      }
    });
  }

  // ── 2. Visits recorded via DPER (SITE_EXECUTION) ─────────────
  // Cols: B=Date(1) D=ProjectName(3) E=Lead(4) F=SiteVisitDone(5)
  var execSheet = db().getSheetByName(SITE_EXEC_TAB);
  var visitMap = {}; // project → [{date, siteVisit, source}]
  if (execSheet && execSheet.getLastRow() > 1) {
    var eRows = execSheet.getDataRange().getValues();
    for (var i = 1; i < eRows.length; i++) {
      var eDate    = cellDate(eRows[i][1]);               // B Date
      var eProj    = String(eRows[i][3]||'').trim();      // D ProjectName
      var eLead    = String(eRows[i][4]||'').trim();      // E Lead
      var eVisited = String(eRows[i][5]||'').trim();      // F SiteVisitDone
      if (eLead !== 'Deepak Soni') continue;
      if (!eDate || eDate < mon || eDate > sat) continue;
      if (!visitMap[eProj]) visitMap[eProj] = [];
      visitMap[eProj].push({date:eDate, siteVisit:eVisited, source:'DPER'});
    }
  }

  // ── 3. Completed visit tasks in TASK_ASSIGNMENTS ──────────────
  var asSheet = db().getSheetByName(ASSIGN_TAB);
  if (asSheet) {
    var asRows  = asSheet.getDataRange().getValues();
    var aHdrs   = asRows[0] ? asRows[0].map(function(h){return String(h||'').trim();}) : [];
    var aIs23   = aHdrs.length >= 23 || aHdrs.indexOf('Actual Completion Date') > -1;
    var A_ACTDT = aIs23 ? 15 : -1;
    var A_STATDT= 14;

    for (var j = 1; j < asRows.length; j++) {
      var ar = asRows[j];
      if (String(ar[3]||'').trim() !== 'Deepak Soni') continue;
      if (!isVisitTask(String(ar[4]||'').trim())) continue;
      if (String(ar[13]||'').trim() !== 'Done') continue;
      var doneDate = (A_ACTDT > -1 ? cellDate(ar[A_ACTDT]) : '') || cellDate(ar[A_STATDT]);
      if (!doneDate || doneDate < mon || doneDate > sat) continue;
      var aProj = String(ar[2]||'').trim();
      if (!visitMap[aProj]) visitMap[aProj] = [];
      visitMap[aProj].push({date:doneDate, siteVisit:'Yes', source:'task'});
    }
  }

  // ── 4. Build per-project result ───────────────────────────────
  var projects = assignedProjects.map(function(proj) {
    var visits     = visitMap[proj] || [];
    var siteVisits = visits.filter(function(v){ return v.siteVisit==='Yes'; });
    var dperDays   = visits.filter(function(v){ return v.source==='DPER'; }).length;
    return {
      project    : proj,
      visited    : siteVisits.length > 0,
      visitDates : siteVisits.map(function(v){ return v.date; }).filter(function(d,i,a){ return a.indexOf(d)===i; }).sort(),
      dperDays   : dperDays,
      unplanned  : false,
    };
  });

  // Also surface unplanned projects visited this week
  Object.keys(visitMap).forEach(function(proj) {
    if (assignedProjects.indexOf(proj) > -1) return;
    var sv = visitMap[proj].filter(function(v){ return v.siteVisit==='Yes'; });
    if (sv.length > 0) {
      projects.push({
        project    : proj,
        visited    : true,
        visitDates : sv.map(function(v){ return v.date; }).filter(function(d,i,a){ return a.indexOf(d)===i; }).sort(),
        dperDays   : visitMap[proj].filter(function(v){ return v.source==='DPER'; }).length,
        unplanned  : true,
      });
    }
  });

  var visited = projects.filter(function(p){ return p.visited; }).length;
  var total   = assignedProjects.length;

  return {
    weekStart   : mon,
    weekEnd     : sat,
    projects    : projects,
    visitedCount: visited,
    totalCount  : total,
    coveragePct : total > 0 ? Math.round(visited / total * 100) : 0,
  };
}

// ════════════════════════════════════════════════════════════════
// getDeepakWeeklyStats — Deepak Soni weekly scorecard
// action=getDeepakWeeklyStats&weekStart=2026-06-01
//
// Scoring (total /100):
//   Site Visits      /20 — active sites visited ≥1× / total sites
//   Client Comm      /10 — active sites with clientUpdated=Yes ≥1× / total
//   Task Completion  /20 — (assigned TO him + assigned BY him to team)
//                          tasks completed on time this week / total due
//   DPER Consistency /15 — days with ≥1 DPER submission / 6 × 15
//   Punctuality      /20 — same base as team (biometric)
//   Hours            /15 — same base as team (biometric)
// ════════════════════════════════════════════════════════════════
// Scans ALL columns of CONFIG for the "DEEPAK ACTIVE PROJECTS" header (it
// lives in col T, not col A), then reads names down that same column until
// blank. Shared by getDeepakWeeklyStats, getDperProjectFreshness, getWeeklyDiag.
function getDeepakActiveProjectsList() {
  var configSheet = db().getSheetByName(CONFIG_TAB);
  var activeProjects = [];
  if (!configSheet) return activeProjects;
  var cRows = configSheet.getDataRange().getValues();
  var hdrRow = -1, hdrCol = -1;
  for (var hr = 0; hr < cRows.length && hdrRow === -1; hr++) {
    for (var hc = 0; hc < cRows[hr].length; hc++) {
      if (String(cRows[hr][hc] || '').trim().toUpperCase() === 'DEEPAK ACTIVE PROJECTS') {
        hdrRow = hr; hdrCol = hc; break;
      }
    }
  }
  if (hdrRow > -1) {
    for (var ci = hdrRow + 1; ci < cRows.length; ci++) {
      var cell = String((cRows[ci] || [])[hdrCol] || '').trim();
      if (!cell) break;
      activeProjects.push(cell);
    }
  }
  return activeProjects;
}

// Per-project "last DPER update" freshness -- an at-a-glance view of which
// of Deepak's active projects haven't had a SITE_EXECUTION entry in a
// while, the same idea as VISIT_PLANNER col H but for his daily site
// reports. Sorted worst-first (never-updated, then oldest last-update).
function getDperProjectFreshness() {
  var activeProjects = getDeepakActiveProjectsList();
  var lastDate = {};
  var execSheet = db().getSheetByName(SITE_EXEC_TAB);
  if (execSheet && execSheet.getLastRow() > 1) {
    var eRows = execSheet.getDataRange().getValues();
    for (var i = 1; i < eRows.length; i++) {
      var eLead = String(eRows[i][4] || '').trim().toLowerCase();
      if (eLead.indexOf('deepak') === -1) continue;
      var eDate = cellDate(eRows[i][1]);
      var eProj = String(eRows[i][3] || '').trim();
      if (!eDate || !eProj) continue;
      var k = eProj.toLowerCase();
      if (!lastDate[k] || eDate > lastDate[k]) lastDate[k] = eDate;
    }
  }
  var today = todayStr();
  var rows = activeProjects.map(function(proj){
    var d = lastDate[proj.toLowerCase()] || '';
    return { project: proj, lastUpdate: d || null, daysSince: d ? diffDays(d, today) : null };
  });
  rows.sort(function(a, b){
    if (a.daysSince === null && b.daysSince === null) return 0;
    if (a.daysSince === null) return -1;
    if (b.daysSince === null) return 1;
    return b.daysSince - a.daysSince;
  });
  return { today: today, rows: rows };
}

function getDeepakWeeklyStats(weekStart) {
  var s   = db();
  var mon = weekStart || dateStr(mondayOf(new Date()));
  var sat = addDaysToStr(mon, 5);
  // Same bounded-grace fix as getWeeklyStats: extend past Saturday only
  // while still within a few days of it; once well past that window,
  // fall back to sat so old historical queries don't leak later approvals.
  var today0    = dateStr();
  var graceEnd0 = addDaysToStr(sat, 3);
  var sun0 = addDaysToStr(mon, 6);
  var rawUpper0 = (today0 <= sat) ? sat : (today0 <= graceEnd0 ? today0 : sat);
  // Same Sunday-completion fix as getWeeklyStats (2026-08): a task
  // completed on the Sunday right after Saturday was previously counted in
  // neither this week nor the next.
  var doneUpper0 = rawUpper0 > sun0 ? rawUpper0 : sun0;

  // ── 1. Read active projects from CONFIG tab ───────────────
  var activeProjects = getDeepakActiveProjectsList();
  var totalSites = activeProjects.length;

  // ── 2. Scan SITE_EXECUTION for this week ─────────────────
  // Cols: B=Date(1) D=ProjectName(3) E=Lead(4) F=SiteVisitDone(5) R=ClientUpdated(17)
  var visitedSet = {};   // project → true if visited ≥1
  var clientSet  = {};   // project → true if clientUpdated=Yes ≥1
  var dperDaysSet= {};   // date → true (days on which ≥1 DPER was submitted)
  var projectDays= {};   // project → set of dates (for per-project DPER days)

  var execSheet = s.getSheetByName(SITE_EXEC_TAB);
  if (execSheet && execSheet.getLastRow() > 1) {
    var eRows = execSheet.getDataRange().getValues();
    for (var i = 1; i < eRows.length; i++) {
      var eDate   = cellDate(eRows[i][1]);
      var eProj   = String(eRows[i][3] || '').trim().toLowerCase();
      var eLead   = String(eRows[i][4] || '').trim().toLowerCase();
      var eVisit  = String(eRows[i][5] || '').trim().toLowerCase();
      var eClient = String(eRows[i][17]|| '').trim().toLowerCase();
      if (eLead.indexOf('deepak') === -1) continue;   // tolerate "Deepak"/"Deepak Soni"/case
      if (!eDate || eDate < mon || eDate > sat) continue;

      dperDaysSet[eDate] = true;
      if (!projectDays[eProj]) projectDays[eProj] = {};
      projectDays[eProj][eDate] = true;
      if (eVisit  === 'yes') visitedSet[eProj] = true;
      if (eClient === 'yes') clientSet[eProj]  = true;
    }
  }

  // ── 3. Per-project breakdown (match CONFIG names case-insensitively) ──
  var perProject = activeProjects.map(function(proj) {
    var k = proj.toLowerCase();
    return {
      project       : proj,
      visited       : !!visitedSet[k],
      clientUpdated : !!clientSet[k],
      dperDays      : projectDays[k] ? Object.keys(projectDays[k]).length : 0,
    };
  });

  var visitedCount = perProject.filter(function(p){ return p.visited; }).length;
  var clientCount  = perProject.filter(function(p){ return p.clientUpdated; }).length;
  var dperDaysCount= Object.keys(dperDaysSet).length; // unique days with ≥1 submission

  // ── 4. Task Completion from TASK_ASSIGNMENTS ─────────────
  // Pool: tasks assigned TO Deepak OR assigned BY Deepak to others
  // Assigned this week: AssignedDate in Mon–Sat
  // Completed same week: Done + LeadApproved=Yes + doneDate in Mon–Sat
  var asSheet = s.getSheetByName(ASSIGN_TAB);
  var tasksAssignedThisWeek = 0, tasksCompletedThisWeek = 0;
  var tasksAssignedPts = 0, tasksCompletedPts = 0;   // points-weighted, for Task Completion
  var unplannedPts = 0;   // slice of tasksCompletedPts that was self-logged "Unplanned Work"
  // Output (2026-08) is Deepak's OWN completed+approved points only -- work he
  // delegated to a teammate is that teammate's output, not his (it's already
  // in tasksCompletedPts above for the old mixed Task Completion pool, but
  // double-crediting it here too would inflate his personal Output).
  var deepakOwnCompletedPts = 0;
  var taskDetails = [];
  var dLate = 0, dWnd = 0;   // reliability: late/overdue and Work-Not-Done tasks
  // "How Deepak spent his week" — activity breakdown from his own tasks
  var act = { visitCount:0, visitHours:0, visitPts:0, meetCount:0, meetHours:0,
              meetPts:0, workCount:0, workPts:0, outCount:0, outPts:0 };

  if (asSheet && asSheet.getLastRow() > 1) {
    var asRows   = asSheet.getDataRange().getValues();
    var asHdrs   = asRows[0] ? asRows[0].map(function(h){ return String(h||'').trim(); }) : [];
    var is23     = asHdrs.length >= 23 || asHdrs.indexOf('Actual Completion Date') > -1;
    var COL_ACTDT  = is23 ? 15 : -1;
    var COL_STATDT = 14;
    var COL_LEADAP = is23 ? 16 : 15;
    var COL_ASSIGNDT = 9; // col J AssignedDate
    var COL_NOTES_D  = is23 ? 20 : 19;

    for (var j = 1; j < asRows.length; j++) {
      var ar         = asRows[j];
      var assignedTo = String(ar[3]  || '').trim();
      var assignedBy = String(ar[21] || '').trim(); // col V AssignedBy
      var assignedDt = cellDate(ar[COL_ASSIGNDT]);
      var doneDate   = (COL_ACTDT > -1 ? cellDate(ar[COL_ACTDT]) : '') || cellDate(ar[COL_STATDT]);
      var isApproved = String(ar[COL_LEADAP] || '').trim() === 'Yes';
      var selfStatus = String(ar[13] || '').trim();

      // Pool: assigned TO Deepak, OR assigned BY Deepak to someone else
      var inPool = (assignedTo === 'Deepak Soni') ||
                   (assignedBy === 'Deepak Soni' && assignedTo !== 'Deepak Soni');
      if (!inPool) continue;

      // Must have been assigned this week
      if (!assignedDt || assignedDt < mon || assignedDt > sat) continue;
      tasksAssignedThisWeek++;

      // Activity breakdown (regardless of approval) — how Deepak spent his week
      var wpts = parseFloat(ar[8]) || 0;      // I Weighted Pts
      var tt   = String(ar[4] || '').trim();  // E Stage/TaskType
      tasksAssignedPts += wpts;
      if (assignedTo === 'Deepak Soni') {
        if (tt === 'Site Visit')   { act.visitCount++; act.visitHours += wpts/2; act.visitPts += wpts; }
        else if (tt === 'Meeting') { act.meetCount++;  act.meetHours  += wpts;   act.meetPts  += wpts; }
        else                       { act.workCount++;  act.workPts    += wpts; }
      } else {                                 // assigned BY Deepak to a teammate
        act.outCount++; act.outPts += wpts;
      }

      // Completed within the same week
      if (selfStatus === 'Done' && isApproved && doneDate && doneDate >= mon && doneDate <= doneUpper0) {
        tasksCompletedThisWeek++;
        tasksCompletedPts += wpts;
        if (assignedTo === 'Deepak Soni') deepakOwnCompletedPts += wpts;
        if (String(ar[COL_NOTES_D]||'').indexOf('Unplanned task') > -1) unplannedPts += wpts;
        taskDetails.push({
          project   : String(ar[2] || '').trim(),
          taskType  : String(ar[4] || '').trim(),
          assignedTo: assignedTo,
          assignedDt: assignedDt,
          doneDate  : doneDate,
        });
      }
    }

    // Reliability — Deepak's OWN tasks with a deadline in this week (same rule
    // as the team): late/overdue = −1, "Work Not Done" (reassigned) = −2.
    var nowD = dateStr(), dAutoIds = autoDeadlineTaskIds();
    for (var k = 1; k < asRows.length; k++) {
      var rr = asRows[k];
      if (String(rr[3] || '').trim() !== 'Deepak Soni') continue;
      var dl = cellDate(rr[10]); // K Deadline
      if (!dl || dl < mon || dl > sat) continue;
      var ss = String(rr[13] || '').trim();
      if (ss === 'Work Not Done') { dWnd++; continue; }
      if (dl >= nowD) continue;                       // not yet due — not late
      // Same exemptions as the team (2026-10-15): pending block pauses the
      // clock, approved blocks release the task, and only deadlines someone
      // actually set count.
      var dBlk = String(rr[COL_BLK_DISPO-1] || '').trim();
      if (ss === 'Blocked' && (dBlk === 'Pending' || dBlk === 'Cancelled')) continue;
      if (ss === 'Reassigned' || ss.indexOf('Parked') === 0) continue;
      if (!hasAgreedDeadline(rr, dAutoIds)) continue;
      var dd = (COL_ACTDT > -1 ? cellDate(rr[COL_ACTDT]) : '') || cellDate(rr[COL_STATDT]);
      var ot = String(rr[COL_LEADAP] || '').trim() === 'Yes' && dd && dd <= dl;
      if (!ot) dLate++;
    }
  }

  // ── 4b. Issues reported this week (SITE_ISSUES, col O = Reported By) ──
  // Flagging site problems for design/CRM to resolve is core execution-lead
  // work that previously earned zero credit anywhere in this score.
  var issuesReportedCount = 0;
  var siSheet = s.getSheetByName(SITE_ISSUES_TAB);
  if (siSheet && siSheet.getLastRow() > 1) {
    var siRows = siSheet.getDataRange().getValues();
    for (var sii = 1; sii < siRows.length; sii++) {
      var siDate = cellDate(siRows[sii][2]);         // C Date
      var siBy   = String(siRows[sii][14]||'').trim(); // O Reported By
      if (siBy !== 'Deepak Soni') continue;
      if (!siDate || siDate < mon || siDate > sat) continue;
      issuesReportedCount++;
    }
  }

  // ── 5. Biometric — real ATTENDANCE_TAB import, not a DAILY_SUMMARY
  // submission-timestamp proxy (2026-09 fix, see getMemberBiometric) ──
  var bio = getMemberBiometric('Deepak Soni', mon, sat, '09:10');
  var daysPresent = bio.daysPresent, lateCount = bio.lateCount, absentDays = bio.absentDays;

  // Weekly target — TEAM tab col C, live (same source every team member's
  // Output reads). 2026-08: confirmed 72/wk for Deepak, not the old
  // hardcoded 30 -- also why his visit/meeting points already carry the
  // senior multiplier (72/6=12/day > 8 triggers calcVisitPts's 1.5x, applied
  // before points ever reach this sum).
  var deepakTarget = 50;
  var teamSheetD = s.getSheetByName(TEAM_TAB);
  if (teamSheetD) {
    var teamRowsD = teamSheetD.getDataRange().getValues();
    for (var tdi = 1; tdi < teamRowsD.length; tdi++) {
      if (String(teamRowsD[tdi][0]||'').trim() === 'Deepak Soni') {
        deepakTarget = parseFloat(teamRowsD[tdi][2]) || 50;
        break;
      }
    }
  }

  // ── 6. Score calculation ──────────────────────────────────
  // 2026-08: Site Visits (/17.5, coverage — visited each site ≥1x) and Task
  // Completion (/17.5, ratio of completed÷assigned pts) replaced with a
  // single Output component, same points-over-target mechanism every team
  // member's Output uses — measures how much he actually produced, not just
  // whether he showed up / finished what was handed to him. Client
  // Communication and Issue Reporting are untouched.
  var CLIENT_MAX = 10, ISSUE_MAX = 5, OUTPUT_MAX = 35;
  var ISSUE_TARGET_COUNT = 3; // issues reported /week for full marks — tune after a few weeks

  // Output /35 — Deepak's own completed+approved points (visits, meetings,
  // any other assigned/self-logged work) ÷ weekly target × 35.
  var s_output = deepakTarget > 0
    ? Math.min(OUTPUT_MAX, Math.round(deepakOwnCompletedPts / deepakTarget * OUTPUT_MAX * 10) / 10)
    : 0;

  // Client Communication /10
  var s_client = totalSites > 0
    ? Math.round(clientCount / totalSites * CLIENT_MAX * 10) / 10 : 0;

  // Issue Reporting /5 — always active (there's always an opportunity to
  // flag a site problem), so a quiet week naturally scores low rather than
  // being excluded like Lead/Revenue can be for Aman.
  var s_issues = Math.round(Math.min(ISSUE_MAX, issuesReportedCount / ISSUE_TARGET_COUNT * ISSUE_MAX) * 10) / 10;

  // DPER Consistency /15 — days with ≥1 submission / 6 (mirrors team DPR formula)
  var s_dper   = Math.min(15, Math.round(dperDaysCount / 6 * 15 * 10) / 10);

  // Punctuality /10 (was /15), Hours /7 (was /10) — rescaled to fund Client
  // Satisfaction below. No Planning score: unlike team members, Deepak's
  // work is reactive site execution (visits/issues as they come up), not
  // pre-assigned deadline tasks — there's nothing meaningful to call
  // "planned ahead" vs "unplanned" here, so he's excluded from Planning
  // entirely. Client Satisfaction fills that slot instead so his table row
  // is shaped like everyone else's.
  var punctBase   = Math.max(0, 15 - lateCount * 2 - absentDays * 2);
  var s_punct     = Math.round(Math.min(15, punctBase) / 15 * 10 * 10) / 10;

  var hrsBase  = Math.max(0, Math.round((daysPresent / 6 * 10 - absentDays * 1.5) * 10) / 10);
  var s_hrs    = Math.round(Math.min(10, hrsBase) / 10 * 7 * 10) / 10;

  // Client Satisfaction /8 — see siteVisitLogScore(): full marks if every
  // active site has a Site Visit log this week, -2 per site missing one.
  var s_client_sat = siteVisitLogScore(activeProjects, mon, sat, 8);

  // Reliability /10 — −1 per late/overdue task, −2 per Work Not Done
  var reliabilityPenalty = dLate * 1 + dWnd * 2;
  var s_reliability = Math.max(0, Math.round((10 - reliabilityPenalty) * 10) / 10);

  var total = Math.round((s_output + s_client + s_issues + s_dper + s_punct + s_hrs + s_client_sat + s_reliability) * 10) / 10;

  act.visitHours = Math.round(act.visitHours * 10) / 10;
  act.meetHours  = Math.round(act.meetHours * 10) / 10;
  act.visitPts   = Math.round(act.visitPts * 10) / 10;
  act.meetPts    = Math.round(act.meetPts * 10) / 10;
  act.workPts    = Math.round(act.workPts * 10) / 10;
  act.outPts     = Math.round(act.outPts * 10) / 10;
  act.totalHours = Math.round((act.visitHours + act.meetHours) * 10) / 10;

  return {
    weekStart      : mon,
    weekEnd        : sat,
    activity       : act,
    totalSites     : totalSites,
    visitedCount   : visitedCount,
    clientCount    : clientCount,
    dperDaysCount  : dperDaysCount,
    daysPresent    : daysPresent,
    lateCount      : lateCount,
    absentDays     : absentDays,
    tasksAssigned  : tasksAssignedThisWeek,
    tasksCompleted : tasksCompletedThisWeek,
    tasksAssignedPts  : Math.round(tasksAssignedPts*10)/10,
    tasksCompletedPts : Math.round(tasksCompletedPts*10)/10,
    deepakOwnCompletedPts : Math.round(deepakOwnCompletedPts*10)/10,
    weeklyTarget   : deepakTarget,
    unplannedPts   : Math.round(unplannedPts*10)/10,
    plannedPts     : Math.round((tasksCompletedPts-unplannedPts)*10)/10,
    tasksActive    : tasksAssignedThisWeek > 0,
    taskDetails    : taskDetails,
    perProject     : perProject,
    lateTaskCount  : dLate,
    workNotDone    : dWnd,
    reliabilityPenalty : reliabilityPenalty,
    issuesReportedCount : issuesReportedCount,
    issueTarget         : ISSUE_TARGET_COUNT,
    scores: {
      s_output : s_output,
      s_client : s_client,
      s_issues : s_issues,
      s_dper   : s_dper,
      s_punct  : s_punct,
      s_hrs    : s_hrs,
      s_client_sat : s_client_sat,
      s_reliability : s_reliability,
      total    : total,
    },
  };
}

// ════════════════════════════════════════════════════════════════
// getAmanWeeklyStats — CRM (Aman) weekly scorecard /100
//   Output /50:
//     Client Connection Coverage /20 — ongoing projects connected ÷ total
//     Lead Management            /15 — leads 24hr-contacted ÷ new leads
//     Revenue Collection         /15 — min(collected÷billsRaised, 70%)/70%
//   DPR Consistency  /15 — distinct CRM_LOG submission days ÷ 6
//   Punctuality      /20 — biometric (same base as team)
//   Hours            /15 — biometric (same base as team)
// ════════════════════════════════════════════════════════════════
function getAmanWeeklyStats(weekStart, member) {
  var s   = db();
  var mon = weekStart || dateStr(mondayOf(new Date()));
  var sat = addDaysToStr(mon, 5);
  var who = member || 'Aman Raghuwanshi';
  var whoLC = who.toLowerCase();   // CRM_LOG stores "aman raghuwanshi" (lowercase) — match case-insensitively
  var COLLECTION_TARGET = 0.70;  // 70% of bills raised cleared = full marks

  // ── 1. Ongoing projects (denominator) — active design/WD/execution stages only ──
  // Excludes New Lead, On hold, Completed, Dead (and legacy closed/cancelled/proposal).
  var EXCL = ['completed','closed','dead','cancelled','proposal','new lead','hold','on hold','finishing','handover','stalled'];
  function isExcluded(stat){
    stat = String(stat||'').toLowerCase();
    for (var i=0;i<EXCL.length;i++){ if (stat.indexOf(EXCL[i]) > -1) return true; }
    return false;
  }
  var ongoing = [];
  var projSheet = s.getSheetByName(PROJECTS_TAB);
  if (projSheet) {
    var pRows = projSheet.getDataRange().getValues();
    for (var pi = 1; pi < pRows.length; pi++) {
      var pName = String(pRows[pi][1]||'').trim();
      if (!pName || isExcluded(pRows[pi][2])) continue;
      ongoing.push(pName);
    }
  }
  var totalOngoing = ongoing.length;

  // ── 2a. DPR days — distinct days Aman filed a CRM report (CRM_LOG, by member) ──
  // (AMAN_DAILY is deprecated — merged into CRM_LOG.)
  var dprDaysSet = {};     // date → true
  var dLogSheet = s.getSheetByName(CRM_LOG_TAB);
  if (dLogSheet && dLogSheet.getLastRow() > 1) {
    var dRows = dLogSheet.getDataRange().getValues();
    for (var di = 1; di < dRows.length; di++) {
      var dDate = cellDate(dRows[di][2]);          // C Date
      var dMem  = String(dRows[di][3]||'').trim().toLowerCase(); // D Member
      if (dMem !== whoLC) continue;
      if (!dDate || dDate < mon || dDate > sat) continue;
      dprDaysSet[dDate] = true;
    }
  }

  // ── 2b. Client connections this week — CRM_LOG (Category = Client Connection) ──
  // Also tallies 'Other Activity' rows (Vendor/TnCP/Site Issues/BNI coordination)
  // this same week — logged just as often as client connections but previously
  // scored nowhere at all.
  var connected = {};      // project lower → true
  var visitsDone = 0, meetingsDone = 0;  // derived from contact type
  var otherActivityCount = 0;
  var logSheet = s.getSheetByName(CRM_LOG_TAB);
  if (logSheet && logSheet.getLastRow() > 1) {
    var cRows = logSheet.getDataRange().getValues();
    for (var ci = 1; ci < cRows.length; ci++) {
      var cDate = cellDate(cRows[ci][2]);          // C Date
      var cMem  = String(cRows[ci][3]||'').trim().toLowerCase(); // D Member
      var cCat  = String(cRows[ci][4]||'').trim(); // E Category
      if (cMem !== whoLC) continue;
      if (!cDate || cDate < mon || cDate > sat) continue;
      if (cCat === 'Other Activity') { otherActivityCount++; continue; }
      if (cCat !== 'Client Connection') continue;
      var pr = String(cRows[ci][6]||'').trim();    // G Project
      if (pr) connected[pr.toLowerCase()] = true;
      var ty = String(cRows[ci][5]||'');           // F Type / Activity
      if (ty.indexOf('Site Visit') > -1)   visitsDone++;
      else if (ty.indexOf('Meeting') > -1) meetingsDone++;
    }
  }

  // Design issues/deliverables Aman wrote up for the team this week — the other
  // half of "coordination overhead" alongside Other Activity above.
  var issuesAuthoredCount = 0;
  var siSheet = s.getSheetByName(SITE_ISSUES_TAB);
  if (siSheet && siSheet.getLastRow() > 1) {
    var siRows = siSheet.getDataRange().getValues();
    for (var sii = 1; sii < siRows.length; sii++) {
      var siDate = cellDate(siRows[sii][2]);         // C Date
      var siBy   = String(siRows[sii][14]||'').trim().toLowerCase(); // O Reported By
      if (siBy !== whoLC) continue;
      if (!siDate || siDate < mon || siDate > sat) continue;
      issuesAuthoredCount++;
    }
  }

  // A meeting / site visit logged by CRM this week also counts as a connection
  var asSheet = s.getSheetByName(ASSIGN_TAB);
  if (asSheet && asSheet.getLastRow() > 1) {
    var aRows = asSheet.getDataRange().getValues();
    for (var ai = 1; ai < aRows.length; ai++) {
      var aType = String(aRows[ai][4]  || '').trim();   // E Type
      var aProj = String(aRows[ai][2]  || '').trim();   // C ProjectName
      var aBy   = String(aRows[ai][21] || '').trim();   // V AssignedBy
      var aDate = cellDate(aRows[ai][9]);               // J AssignedDate
      if (aBy.indexOf('CRM') !== 0) continue;           // created via CRM form
      if (aType !== 'Meeting' && aType !== 'Site Visit') continue;
      if (!aDate || aDate < mon || aDate > sat) continue;
      if (aProj) connected[aProj.toLowerCase()] = true;
    }
  }

  // A monthly client feedback collected this week also counts as a connection
  // (and separately earns its own Feedback Collected score below — a full
  // 19-field questionnaire is real work, not just "one more touch").
  var feedbackCount = 0;
  var fbSheet = s.getSheetByName(FEEDBACK_TAB);
  if (fbSheet && fbSheet.getLastRow() > 1) {
    var fRows = fbSheet.getDataRange().getValues();
    for (var fi = 1; fi < fRows.length; fi++) {
      var fDate = cellDate(fRows[fi][2]);               // C Date Recorded
      var fProj = String(fRows[fi][4] || '').trim();    // E Project
      if (String(fRows[fi][3]||'').trim().toLowerCase() !== whoLC) continue; // D Recorded By
      if (!fDate || fDate < mon || fDate > sat) continue;
      feedbackCount++;
      if (fProj) connected[fProj.toLowerCase()] = true;
    }
  }

  var perProject = ongoing.map(function(p){
    return { project:p, connected: !!connected[p.toLowerCase()] };
  });
  var connectedCount = perProject.filter(function(p){ return p.connected; }).length;
  var dprDaysCount   = Object.keys(dprDaysSet).length;

  // ── 3. Lead pipeline (LEADS) ──
  // Score = open leads worked this week ÷ leads that needed attention.
  // "needed attention" = open leads (Not Contacted / Contacted over call)
  // plus any lead touched this week (Last Contacted in week). Untouched open
  // leads drag the score down; if no leads need attention at all → N/A.
  var OPEN_LEAD = ['', 'Not Contacted', 'Contacted over call'];
  var leadWorked = 0, leadOpenUntouched = 0;
  var leadsThisWeek = 0, leads24 = 0;   // kept for display only
  var leadSlaMissed = 0;                // reliability: 24hr first-contact misses
  var nowD = dateStr();
  var leadsSheet = s.getSheetByName(LEADS_TAB);
  if (leadsSheet && leadsSheet.getLastRow() > 1) {
    var lRows = leadsSheet.getDataRange().getValues();
    for (var li = 1; li < lRows.length; li++) {
      var lStatus  = String(lRows[li][5] || '').trim();   // F Lead Status
      var lLast    = cellDate(lRows[li][8]);              // I Last Contacted
      var lCreated = cellDate(lRows[li][7]);              // H Lead Creation Date
      var isOpen   = OPEN_LEAD.indexOf(lStatus) > -1;
      var touched  = lLast && lLast >= mon && lLast <= sat;
      if (touched) leadWorked++;
      else if (isOpen) leadOpenUntouched++;
      if (lCreated && lCreated >= mon && lCreated <= sat) {
        leadsThisWeek++;
        var m24 = String(lRows[li][12]||'').trim();        // M 24hr Contact Done
        if (m24 === 'Yes') leads24++;
        else if (m24 === 'No') leadSlaMissed++;            // explicitly missed
        else if (lCreated < nowD) leadSlaMissed++;         // Pending/blank past the 24h window
      }
    }
  }
  var leadBase = leadWorked + leadOpenUntouched;

  // ── 4. Collection vs total outstanding (BILLING, cumulative) ──
  // Collection rate = total collected ÷ total billed (all time). Old unpaid
  // bills lower it — no free marks for a quiet week. Nothing billed → N/A.
  var totalBilled = 0, totalCollected = 0;
  var billSheet = s.getSheetByName(BILLING_TAB);
  if (billSheet && billSheet.getLastRow() > 1) {
    var bRows = billSheet.getDataRange().getValues();
    for (var bi = 1; bi < bRows.length; bi++) {
      totalBilled    += parseFloat(bRows[bi][4]) || 0;   // E Bill Amount
      totalCollected += parseFloat(bRows[bi][5]) || 0;   // F Amount Received
    }
  }

  // ── 5. Biometric — real ATTENDANCE_TAB import, not a DAILY_SUMMARY
  // submission-timestamp proxy (2026-09 fix, see getMemberBiometric) ──
  var bio = getMemberBiometric(who, mon, sat, '09:10');
  var daysPresent = bio.daysPresent, lateCount = bio.lateCount, absentDays = bio.absentDays;

  // ── 5b. Planned vs unplanned points (TASK_ASSIGNMENTS, assigned to Aman) ──
  // Same definition as the team/Deepak formulas: approved-this-week points
  // split by whether the task was self-logged "Unplanned Work" (which can
  // never be late by construction) vs actually planned ahead.
  var amanApprovedPts = 0, amanUnplannedPts = 0;
  var asSheet2 = s.getSheetByName(ASSIGN_TAB);
  if (asSheet2 && asSheet2.getLastRow() > 1) {
    var as2Rows = asSheet2.getDataRange().getValues();
    var as2Hdrs = as2Rows[0] ? as2Rows[0].map(function(h){ return String(h||'').trim(); }) : [];
    var is23b   = as2Hdrs.length >= 23 || as2Hdrs.indexOf('Actual Completion Date') > -1;
    var COL_ACTDT2  = is23b ? 15 : -1;
    var COL_STATDT2 = 14;
    var COL_LEADAP2 = is23b ? 16 : 15;
    var COL_NOTES2  = is23b ? 20 : 19;
    for (var ji = 1; ji < as2Rows.length; ji++) {
      var ar2 = as2Rows[ji];
      if (String(ar2[3]||'').trim().toLowerCase() !== whoLC) continue;
      var doneDate2 = (COL_ACTDT2 > -1 ? cellDate(ar2[COL_ACTDT2]) : '') || cellDate(ar2[COL_STATDT2]);
      if (String(ar2[13]||'').trim() !== 'Done') continue;   // closed (cancelled/reassigned) rows are 'Yes' too, with no points
      if (String(ar2[COL_LEADAP2]||'').trim() !== 'Yes' || !doneDate2 || doneDate2 < mon || doneDate2 > sat) continue;
      var pts2 = parseFloat(ar2[8]) || 0;
      amanApprovedPts += pts2;
      if (String(ar2[COL_NOTES2]||'').indexOf('Unplanned task') > -1) amanUnplannedPts += pts2;
    }
  }
  var amanPlannedPts = Math.round((amanApprovedPts - amanUnplannedPts) * 100) / 100;

  // ── 6. Scores ──
  function r1(n){ return Math.round(n*10)/10; }

  // Output /50 components. Client Coverage/Lead Mgmt/Revenue Collection were
  // already computed pre-2026-08 but Lead+Revenue were silently discarded —
  // Output was 100% client-coverage over a 47-project denominator, so a lot
  // of Aman's real weekly work (lead follow-up, billing collection, vendor/
  // TnCP/BNI coordination, feedback collection) scored zero regardless of
  // volume. Rebalanced across 5 components, rescaled over whichever are
  // "active" this week (mirrors the existing N/A-exclusion pattern below).
  var CLIENT_MAX = 20, LEAD_MAX = 10, REV_MAX = 8, COORD_MAX = 7, FEEDBACK_MAX = 5; // sums to 50
  var COORD_TARGET_COUNT    = 6;  // Other Activity + issues authored, /week, for full marks
  var FEEDBACK_TARGET_COUNT = 3;  // feedback forms collected /week, for full marks

  var clientActive = totalOngoing > 0;
  var leadActive   = leadBase > 0;
  var revActive    = totalBilled > 0;

  var s_client = clientActive ? r1(connectedCount/totalOngoing*CLIENT_MAX) : 0;
  var s_lead   = leadActive   ? r1(leadWorked/leadBase*LEAD_MAX) : 0;
  var collRatio= revActive    ? totalCollected/totalBilled : null;
  var s_rev    = revActive
                 ? r1(Math.min(collRatio, COLLECTION_TARGET)/COLLECTION_TARGET*REV_MAX) : 0;
  var coordCount = otherActivityCount + issuesAuthoredCount;
  var s_coord  = r1(Math.min(COORD_MAX, coordCount/COORD_TARGET_COUNT*COORD_MAX));
  var s_feedback = r1(Math.min(FEEDBACK_MAX, feedbackCount/FEEDBACK_TARGET_COUNT*FEEDBACK_MAX));

  // Coordination Activity and Feedback Collected are always "active" (there's
  // always an opportunity to log them, unlike leads/billing which can be
  // genuinely absent some weeks) — a quiet week on either naturally scores low
  // rather than being excluded from the rescale.
  var outParts = [
    {max:CLIENT_MAX,   val:s_client,   active:clientActive},
    {max:LEAD_MAX,     val:s_lead,     active:leadActive},
    {max:REV_MAX,      val:s_rev,      active:revActive},
    {max:COORD_MAX,    val:s_coord,    active:true},
    // Monthly Client Feedback was removed from the CRM form (2026-10-16), so
    // it can't be earned any more — excluded; Output rescales over the rest.
    {max:FEEDBACK_MAX, val:s_feedback, active:false},
  ];
  var activeMax = outParts.reduce(function(s2,p){ return s2 + (p.active?p.max:0); }, 0);
  var activeVal = outParts.reduce(function(s2,p){ return s2 + (p.active?p.val:0); }, 0);
  var output = activeMax > 0 ? r1(activeVal/activeMax*50) : 50;
  var missedProjects = perProject.filter(function(p){ return !p.connected; }).map(function(p){ return p.project; });

  var s_dpr    = Math.min(15, r1(dprDaysCount/6*15));
  // Punctuality /10 (was /15), Hours /7 (was /10) — rescaled to fund Client
  // Satisfaction below. No Planning score: Aman's work is reactive client/CRM
  // activity (calls, site issues, follow-ups as they arise), not pre-assigned
  // deadline tasks — excluded from Planning entirely, same reasoning as Deepak.
  // Client Satisfaction fills that slot instead so his table row is shaped
  // like everyone else's.
  var punctBase= Math.max(0, 15 - lateCount*2 - absentDays*2);
  var s_punct  = r1(Math.min(15, punctBase) / 15 * 10);
  var hrsBase  = Math.max(0, r1(daysPresent/6*10 - absentDays*1.5));
  var s_hrs    = r1(Math.min(10, hrsBase) / 10 * 7);

  // Client Satisfaction /8 — see feedbackCountScore(): 0 for no feedback
  // collected this week, half marks for one, full marks for two or more.
  var s_client_sat = feedbackCountScore(mon, sat, 8);

  // Reliability /10 — 24hr lead first-contact SLA: −1 per missed lead
  var reliabilityPenalty = leadSlaMissed * 1;
  var s_reliability = Math.max(0, r1(10 - reliabilityPenalty));

  // 2026-10-16: feedback collection left the CRM form, so Client Satisfaction
  // (feedback-count based) is no longer part of the total — same as the
  // weekly report already computes it: Punctuality /15 and Hours /10 again.
  s_punct = r1(Math.min(15, punctBase));
  s_hrs   = r1(Math.min(10, hrsBase));
  var total    = r1(output + s_dpr + s_punct + s_hrs + s_reliability);

  return {
    member        : who,
    weekStart     : mon,
    weekEnd       : sat,
    totalOngoing  : totalOngoing,
    connectedCount: connectedCount,
    visitsDone    : visitsDone,
    meetingsDone  : meetingsDone,
    leadsThisWeek : leadsThisWeek,
    leads24       : leads24,
    leadSlaMissed : leadSlaMissed,
    leadWorked    : leadWorked,
    leadBase      : leadBase,
    collectionPct : (collRatio === null) ? null : Math.round(collRatio*100),
    collectionTarget: COLLECTION_TARGET*100,
    clientActive  : clientActive,
    leadActive    : leadActive,
    revActive     : revActive,
    otherActivityCount : otherActivityCount,
    issuesAuthoredCount: issuesAuthoredCount,
    coordCount    : coordCount,
    coordTarget   : COORD_TARGET_COUNT,
    feedbackCount : feedbackCount,
    feedbackTarget: FEEDBACK_TARGET_COUNT,
    dprDaysCount  : dprDaysCount,
    daysPresent   : daysPresent,
    lateCount     : lateCount,
    absentDays    : absentDays,
    reliabilityPenalty : reliabilityPenalty,
    perProject    : perProject,
    missedProjects: missedProjects,
    amanApprovedPts: Math.round(amanApprovedPts*10)/10,
    amanUnplannedPts: Math.round(amanUnplannedPts*10)/10,
    amanPlannedPts: amanPlannedPts,
    scores: {
      s_client : s_client,
      s_lead   : s_lead,
      s_rev    : s_rev,
      s_coord  : s_coord,
      s_feedback : s_feedback,
      output   : output,
      s_dpr    : s_dpr,
      s_punct  : s_punct,
      s_hrs    : s_hrs,
      s_client_sat : s_client_sat,
      s_reliability : s_reliability,
      total    : total,
    },
  };
}

// Cross-checks EVERY VISIT_PLANNER row's col H against the real evidence in
// TASK_ASSIGNMENTS (any Done visit-type task, approved or not -- see
// updateVisitPlannerLastVisitDate's 2026-09 log-time-not-approval-time
// change) and MEETING_LOG (any non-deleted entry), using the exact same
// canon-then-family matching updateVisitPlannerLastVisitDate itself uses --
// so this reports precisely what the live hooks would have written, not a
// separate/looser approximation. Built 2026-09 after several real visits
// (Bhandari Furnitures, Multani Jewellers, Harsh Gupta) turned out to
// predate the col-H instant-update fix, same root cause as the Abhay Dhoot/
// Vishal Gautam cases already found -- rather than chase these one at a
// time as they get reported, this finds every project where col H is
// behind the real record, in one pass. Pass apply=true to actually write
// the corrected dates (still only ever moves col H forward); apply=false
// (or omitted) just reports what's stale without touching the sheet.
function auditVisitPlannerColH(apply){
  var s = db();
  var planSheet = s.getSheetByName(PLANNER_TAB);
  if (!planSheet || planSheet.getLastRow() <= 3) return {status:'ok', checked:0, stale:[]};
  var planRows = planSheet.getRange(4, 1, planSheet.getLastRow()-3, 8).getValues();

  // Real visit evidence, keyed by project (lowercased) -> array of {date, canon, fam}
  var evidence = {};
  function addEvidence(project, typeStr, dateStr2){
    if (!project || !dateStr2) return;
    var key = project.trim().toLowerCase();
    (evidence[key] = evidence[key] || []).push({
      date: dateStr2, canon: normaliseVisitType(typeStr), fam: visitFamily(typeStr)
    });
  }

  var asSheet = s.getSheetByName(ASSIGN_TAB);
  if (asSheet && asSheet.getLastRow() > 1) {
    var aRows = asSheet.getDataRange().getValues();
    var aHdrs = aRows[0] ? aRows[0].map(function(h){ return String(h||'').trim(); }) : [];
    var is23  = aHdrs.length >= 23 || aHdrs.indexOf('Actual Completion Date') > -1;
    var C_ACT = is23 ? 15 : -1;
    for (var i = 1; i < aRows.length; i++) {
      var r = aRows[i];
      var taskType = String(r[4]||'').trim();
      if (!isVisitTask(taskType)) continue;
      if (String(r[13]||'').trim() !== 'Done') continue; // logged, regardless of approval
      var d = (C_ACT > -1 ? cellDate(r[C_ACT]) : '') || cellDate(r[14]);
      addEvidence(String(r[2]||''), taskType, d);
    }
  }

  var mlSheet = s.getSheetByName(MEETING_LOG_TAB);
  if (mlSheet && mlSheet.getLastRow() > 1) {
    var mRows = mlSheet.getDataRange().getValues();
    for (var m = 1; m < mRows.length; m++) {
      if (String(mRows[m][15]||'').trim() === 'Deleted') continue;
      addEvidence(String(mRows[m][4]||''), String(mRows[m][3]||''), cellDate(mRows[m][1]));
    }
  }

  var stale = [];
  for (var p = 0; p < planRows.length; p++) {
    var project = String(planRows[p][0]||'').trim();
    var visitType = String(planRows[p][1]||'').trim();
    if (!project || !visitType) continue;
    var curH = cellDate(planRows[p][7]);
    var canon = normaliseVisitType(visitType);
    var fam = visitFamily(visitType);
    var ev = evidence[project.toLowerCase()] || [];
    // Same precedence as updateVisitPlannerLastVisitDate: exact canon match
    // preferred; only fall back to family-wide evidence if nothing exact
    // matched this row specifically.
    var exact = ev.filter(function(e){ return canon && e.canon === canon; });
    var pool = exact.length ? exact : ev.filter(function(e){ return fam && e.fam === fam; });
    var maxDate = pool.reduce(function(mx, e){ return (!mx || e.date > mx) ? e.date : mx; }, '');
    if (maxDate && (!curH || maxDate > curH)) {
      stale.push({ project:project, visitType:visitType, row:4+p, currentColH:curH||'(blank)', realLastVisit:maxDate });
      if (apply) planSheet.getRange(4+p, 8).setValue(maxDate);
    }
  }
  return { status:'ok', checked: planRows.length, staleCount: stale.length, applied: !!apply, stale: stale };
}

// ════════════════════════════════════════════════════════════════
// getWeeklyDiag — read-only dump of what the Deepak/Aman weekly functions see,
// for debugging a "showing 0" week. action=getWeeklyDiag&weekStart=YYYY-MM-DD
// ════════════════════════════════════════════════════════════════
// Approved visit/meeting TASK_ASSIGNMENTS rows in a week that have no
// matching MEETING_LOG entry (2026-09, explicit request). A task earning
// visit/meeting points only requires the assignee to mark it Done + get it
// approved -- it does NOT require them to also fill out the structured
// meetlog.html log (the only path that auto-creates one is a DPER site
// visit, which auto-publishes via skipTasks=true). So it's real and
// possible for someone to earn visit points on an approved task with no
// underlying log a client/manager could ever read. Matches on project
// (case-insensitive) + date within 1 day + assignee's first name appearing
// in the log's loggedBy or team field -- the same fuzzy-match approach
// debugMemberWeek already uses for this exact cross-reference, since
// TASK_ASSIGNMENTS AssignedTo and MEETING_LOG loggedBy/team are free text
// that don't share a hard key.
function getMeetingLogGaps(weekStart){
  var mon = weekStart || dateStr(mondayOf(new Date()));
  var sat = addDaysToStr(mon, 5);
  var s = db();

  var mlSheet = s.getSheetByName(MEETING_LOG_TAB);
  var logs = [];
  if (mlSheet && mlSheet.getLastRow() > 1) {
    var mRows = mlSheet.getDataRange().getValues();
    for (var m = 1; m < mRows.length; m++) {
      if (String(mRows[m][15]||'').trim() === 'Deleted') continue;
      logs.push({
        date: cellDate(mRows[m][1]), project: String(mRows[m][4]||'').trim().toLowerCase(),
        loggedBy: String(mRows[m][5]||'').toLowerCase(), team: String(mRows[m][6]||'').toLowerCase(),
      });
    }
  }
  function hasMatchingLog(project, dateStr2, member){
    var p = String(project||'').trim().toLowerCase();
    var nameLower = String(member||'').trim().toLowerCase();
    var firstName = nameLower.split(' ')[0];
    for (var i = 0; i < logs.length; i++){
      if (logs[i].project !== p) continue;
      if (Math.abs(daysDiff(logs[i].date, dateStr2)) > 1) continue;
      if (logs[i].loggedBy.indexOf(firstName) === -1 && logs[i].team.indexOf(firstName) === -1) continue;
      return true;
    }
    return false;
  }

  var gaps = [];
  var asSheet = s.getSheetByName(ASSIGN_TAB);
  if (asSheet && asSheet.getLastRow() > 1) {
    var aRows = asSheet.getDataRange().getValues();
    var aHdrs = aRows[0] ? aRows[0].map(function(h){ return String(h||'').trim(); }) : [];
    var is23  = aHdrs.length >= 23 || aHdrs.indexOf('Actual Completion Date') > -1;
    var C_ACT = is23 ? 15 : -1, C_APPR = is23 ? 16 : 15;
    for (var i = 1; i < aRows.length; i++) {
      var r = aRows[i];
      var taskType = String(r[4]||'').trim();
      if (!isVisitTask(taskType)) continue;
      var selfStatus = String(r[13]||'').trim();
      var approved = String(r[C_APPR]||'').trim();
      if (selfStatus !== 'Done' || approved !== 'Yes') continue;
      var doneDate = (C_ACT > -1 ? cellDate(r[C_ACT]) : '') || cellDate(r[14]);
      if (!doneDate || doneDate < mon || doneDate > sat) continue;
      var project = String(r[2]||'').trim();
      var member = String(r[3]||'').trim();
      if (hasMatchingLog(project, doneDate, member)) continue;
      gaps.push({ taskId: String(r[0]||''), member: member, project: project, taskType: taskType,
        date: doneDate, pts: parseFloat(r[8])||0, row: i+1 });
    }
  }
  return { week:[mon,sat], gaps: gaps };
}

function getWeeklyDiag(weekStart){
  var s = db();
  var mon = weekStart || dateStr(mondayOf(new Date()));
  var sat = addDaysToStr(mon, 5);
  var out = { week:[mon,sat], deepak:{}, aman:{} };

  // Deepak active projects — scan ALL columns of CONFIG for the header
  var cfg = s.getSheetByName(CONFIG_TAB), active = [], hdrAt = null;
  if (cfg){ var cr=cfg.getDataRange().getValues();
    found: for (var i=0;i<cr.length;i++){ for (var cj=0;cj<cr[i].length;cj++){
      if (String(cr[i][cj]||'').trim().toUpperCase()==='DEEPAK ACTIVE PROJECTS'){
        hdrAt = {row:i+1, col:cj+1};
        for (var rr=i+1;rr<cr.length;rr++){ var v=String(cr[rr][cj]||'').trim(); if(!v) break; active.push(v); }
        break found;
      } } } }
  out.deepak.headerFoundAt = hdrAt;
  out.deepak.activeProjects = active;
  var ex = s.getSheetByName(SITE_EXEC_TAB), erows = [];
  if (ex){ var er=ex.getDataRange().getValues();
    for (var j=1;j<er.length;j++){ var d=cellDate(er[j][1]); if(!d||d<mon||d>sat) continue;
      erows.push({date:d, project:String(er[j][3]||''), lead:String(er[j][4]||''), visit:String(er[j][5]||''), client:String(er[j][17]||'')}); } }
  out.deepak.execRowsThisWeek = erows;

  // Aman — show ALL CRM_LOG rows this week (raw member values), plus his daily
  // check-in rows from DAILY_SUMMARY (AMAN_DAILY merged in here, 2026-07-21).
  var lg = s.getSheetByName(CRM_LOG_TAB), conns = [];
  if (lg){ var lr=lg.getDataRange().getValues();
    for (var m=1;m<lr.length;m++){ var dt=cellDate(lr[m][2]); if(!dt||dt<mon||dt>sat) continue;
      conns.push({date:dt, member:String(lr[m][3]||''), category:String(lr[m][4]||''),
        type:String(lr[m][5]||''), project:String(lr[m][6]||''), notes:String(lr[m][7]||'')}); } }
  out.aman.crmLogThisWeek = conns;

  // Feedback, billing activity, and issues authored — same week, Aman only (assessment aid).
  var fb = s.getSheetByName(FEEDBACK_TAB), fbRows = [];
  if (fb && fb.getLastRow()>1){ var frr=fb.getDataRange().getValues();
    for (var f=1;f<frr.length;f++){ var fd=cellDate(frr[f][2]); if(!fd||fd<mon||fd>sat) continue;
      if (String(frr[f][3]||'').trim() !== 'Aman Raghuwanshi') continue;
      fbRows.push({date:fd, project:String(frr[f][4]||''), satisfaction:frr[f][6]}); } }
  out.aman.feedbackThisWeek = fbRows;

  var bl = s.getSheetByName(BILLING_TAB), blRows = [];
  if (bl && bl.getLastRow()>1){ var brr=bl.getDataRange().getValues();
    for (var b=1;b<brr.length;b++){
      var billDate=cellDate(brr[b][3]), recvDate=cellDate(brr[b][6]), fuDate=cellDate(brr[b][7]);
      var touched = (billDate&&billDate>=mon&&billDate<=sat) || (recvDate&&recvDate>=mon&&recvDate<=sat) || (fuDate&&fuDate>=mon&&fuDate<=sat);
      if (!touched) continue;
      blRows.push({project:String(brr[b][2]||''), billDate:billDate, recvDate:recvDate, fuDate:fuDate, amount:brr[b][4], received:brr[b][5]}); }}
  out.aman.billingActivityThisWeek = blRows;

  var si = s.getSheetByName(SITE_ISSUES_TAB), siRows = [];
  if (si && si.getLastRow()>1){ var srr=si.getDataRange().getValues();
    for (var si_i=1; si_i<srr.length; si_i++){ var sd=cellDate(srr[si_i][2]); if(!sd||sd<mon||sd>sat) continue;
      if (String(srr[si_i][14]||'').trim() !== 'Aman Raghuwanshi') continue;
      siRows.push({date:sd, project:String(srr[si_i][3]||''), kind:String(srr[si_i][5]||'')}); }}
  out.aman.issuesAuthoredThisWeek = siRows;
  var ad = s.getSheetByName(SUMMARY_TAB), adr = [];
  if (ad){ var arr=ad.getDataRange().getValues();
    for (var a=1;a<arr.length;a++){ var dd=cellDate(arr[a][0]); if(!dd||dd<mon||dd>sat) continue;
      if (String(arr[a][2]||'').trim() !== 'Aman Raghuwanshi') continue;
      adr.push({date:dd, member:String(arr[a][2]||'')}); } }
  out.aman.amanDailyThisWeek = adr;
  var pj = s.getSheetByName(PROJECTS_TAB), proj = [];
  if (pj){ var pr=pj.getDataRange().getValues();
    for (var k=1;k<pr.length;k++){ var nm=String(pr[k][1]||'').trim(); if(!nm) continue;
      proj.push({name:nm, stage:String(pr[k][2]||'')}); } }
  out.aman.projects = proj;
  return out;
}

// ════════════════════════════════════════════════════════════════
// AMAN CRM — Sheet tabs + header writers
// ════════════════════════════════════════════════════════════════
var LEADS_TAB      = 'LEADS';
var FEEDBACK_TAB   = 'FEEDBACK';
var BILLING_TAB    = 'BILLING';
var CRM_LOG_TAB    = 'CRM_LOG';   // client connections + other activities (one row each)

function writeCrmLogHeaders(sheet) {
  // Combined client connections + other activities, one row per entry.
  var h = ['Log ID','Submission ID','Date','Member','Category','Type / Activity','Project','Notes / Discussion'];
  sheet.getRange(1,1,1,h.length).setValues([h])
    .setBackground('#005F73').setFontColor('#FFFFFF')
    .setFontWeight('bold').setFontSize(10);
  sheet.setFrozenRows(1);
  var widths=[120,130,100,150,150,180,200,340];
  widths.forEach(function(w,i){ sheet.setColumnWidth(i+1,w); });
}

function writeBillingHeaders(sheet) {
  var h = [
    'Bill ID','Invoice No.','Project','Bill Date','Bill Amount (Rs)',
    'Amount Received (Rs)','Received Date','Last Follow-up Date',
    'Status','Submission ID',
  ];
  sheet.getRange(1,1,1,h.length).setValues([h])
    .setBackground('#7A5000').setFontColor('#FFFFFF')
    .setFontWeight('bold').setFontSize(10);
  sheet.setFrozenRows(1);
  var widths=[120,130,200,110,140,150,130,150,110,130];
  widths.forEach(function(w,i){ sheet.setColumnWidth(i+1,w); });
}

function writeFeedbackHeaders(sheet) {
  // Mirrors the Monthly Feedback Google Form
  var h = [
    'Feedback ID','Submission ID','Date Recorded','Recorded By',
    'Project / Client','Date of Visit/Meeting',
    'Overall Satisfaction (1-10)','Agenda Communicated',
    'Design & Functionality (1-5)','Communication (1-5)',
    'Problem Resolution (1-5)','Responsiveness (1-5)',
    'Quality of Work (1-5)','Professionalism (1-5)',
    'Meeting On Time','Recommend / NPS (1-10)',
    'Additional Comments','Appraisal of Person','Referrals',
  ];
  sheet.getRange(1,1,1,h.length).setValues([h])
    .setBackground('#6A1B9A').setFontColor('#FFFFFF')
    .setFontWeight('bold').setFontSize(10);
  sheet.setFrozenRows(1);
  var widths=[120,130,120,150,200,140,110,120,130,120,130,120,120,120,110,130,300,220,260];
  widths.forEach(function(w,i){ sheet.setColumnWidth(i+1,w); });
}

var LEADS_HEADERS = [
  'Lead ID','Client Name','Contact No.','Referred By',
  'Validation Check','Lead Status','Contacted By',
  'Lead Creation Date','Last Contacted','Lead Manager',
  'Remarks','Lost Reasons','24hr Contact Done',
  'Lead Source','Briefing Date','Proposal Date',
  // ── Lead-timing expansion (2026-08) — deliberately narrow: the goal is
  // "is the funnel moving on time", not a full CRM intake. Started as a
  // 17-field rich lead-tracking set (project type, budget, qualification,
  // fee, etc.) per an initial spec; trimmed to just these 3 after review —
  // everything else was business/qualification detail that doesn't measure
  // funnel timing. Reuses A-P above wherever a timing field already existed
  // (Lead Status, Proposal Date, Lost Reasons) rather than duplicating it.
  'First Response At','Meeting Scheduled Date','Follow-Up Log',
];
// fieldKey (frontend) -> 1-indexed LEADS column. Used by both new-lead
// writes and the open-lead partial-update path so every writable field
// is defined once, not hand-wired per call site.
var LEADS_FIELD_COLS = {
  leadStatus:6, lostReasons:12,
  firstResponseAt:17, meetingDate:18, followUpLog:19,
};
function writeLeadsHeaders(sheet) {
  // Matches LMS structure from IDS Google Form (+ source & SLA dates)
  var h = LEADS_HEADERS;
  sheet.getRange(1,1,1,h.length).setValues([h])
    .setBackground('#1565C0').setFontColor('#FFFFFF')
    .setFontWeight('bold').setFontSize(10);
  sheet.setFrozenRows(1);
  var widths=[120,200,140,200,120,200,160,130,130,160,300,200,130,150,120,120,
              150,160,260];
  widths.forEach(function(w,i){ sheet.setColumnWidth(i+1,w); });
}

// ONE-TIME cleanup (2026-08, already run): the lead-tracking expansion
// briefly shipped as a 17-field set (LEADS_HEADERS reaching col AG) before
// being trimmed back to 3 timing fields (col S) same day, per review. No
// real data was ever written into those extra columns (caught before
// general use) -- this wiped the leftover header text so the sheet
// wouldn't show field names that no longer mean anything. Not wired to
// any route (was, briefly, to run it once via a live session -- removed
// after); re-run from the Apps Script editor if ever needed again, safe
// either way (no-ops once the trailing columns are already blank).
function cleanupLeadsStaleColumns() {
  var sheet = db().getSheetByName(LEADS_TAB);
  if (!sheet) return 'no LEADS tab';
  var lastCol = sheet.getLastColumn();
  if (lastCol <= LEADS_HEADERS.length) return 'nothing to clean';
  var extra = lastCol - LEADS_HEADERS.length;
  var rng = sheet.getRange(1, LEADS_HEADERS.length + 1, 1, extra);
  rng.clearContent().setBackground(null).setFontColor(null).setFontWeight('normal');
  return 'cleared ' + extra + ' stale column(s)';
}
// Non-destructive: adds the new N/O/P headers to an existing LEADS tab.
function migrateLeadsColumns(sheet) {
  if (!sheet) return;
  var lastCol = sheet.getLastColumn();
  if (lastCol >= LEADS_HEADERS.length) return;  // already migrated
  var have = lastCol > 0
    ? sheet.getRange(1,1,1,lastCol).getValues()[0].map(function(x){ return String(x||'').trim(); })
    : [];
  for (var c = 0; c < LEADS_HEADERS.length; c++) {
    if (have[c] !== LEADS_HEADERS[c]) {
      sheet.getRange(1, c+1).setValue(LEADS_HEADERS[c])
        .setBackground('#1565C0').setFontColor('#FFFFFF').setFontWeight('bold').setFontSize(10);
    }
  }
}
// Writes any of `fields`' keys that are in LEADS_FIELD_COLS to their column
// on the given 1-based row. Unknown keys and blank/undefined values are
// skipped (a partial update from the Open Leads panel only sends what the
// user actually touched -- an empty string here should not stomp existing data).
function applyLeadFieldUpdates(sheet, rowNum, fields) {
  if (!fields) return;
  Object.keys(fields).forEach(function(k) {
    var col = LEADS_FIELD_COLS[k];
    if (!col) return;
    var v = fields[k];
    if (v === undefined || v === null) return;
    sheet.getRange(rowNum, col).setValue(v);
  });
}
// Elapsed-time SLA read for the "First response" clock -- 12h target, 48h
// hard breach. `created` may be a bare date (old rows, pre-timestamp) or a
// 'YYYY-MM-DD HH:MM' timestamp; treated as start-of-day when no time part.
function leadResponseSla(created, firstResponseAt) {
  if (!created) return null;
  var createdMs = new Date(String(created).length > 10 ? created : created + ' 00:00').getTime();
  if (isNaN(createdMs)) return null;
  var responded = !!String(firstResponseAt||'').trim();
  var refMs = responded ? new Date(firstResponseAt).getTime() : Date.now();
  if (responded && isNaN(refMs)) return null;
  var hrs = (refMs - createdMs) / 3600000;
  if (responded) {
    if (hrs <= 12) return {tone:'good',  text:'Responded in ' + Math.round(hrs) + 'h'};
    if (hrs <= 48) return {tone:'warn',  text:'Responded late (' + Math.round(hrs) + 'h)'};
    return {tone:'bad', text:'Responded very late (' + Math.round(hrs) + 'h)'};
  }
  if (hrs <= 12) return {tone:'pending', text:'Awaiting first response (' + Math.round(hrs) + 'h)'};
  if (hrs <= 48) return {tone:'warn', text:'Past 12h, no response yet (' + Math.round(hrs) + 'h)'};
  return {tone:'bad', text:'Breaching 48h SLA, no response (' + Math.round(hrs) + 'h)'};
}

// ════════════════════════════════════════════════════════════════
// getLeadsAnalytics — funnel, conversion, sources, lost reasons & SLA
// action=getLeadsAnalytics&month=2026-06  (month optional → current)
// Goal: never miss a lead (24h/48h SLA radar) + raise conversion rate.
// ════════════════════════════════════════════════════════════════
var MONTH_NAMES = ['January','February','March','April','May','June',
                   'July','August','September','October','November','December'];
function diffDays(a, b){ // a,b = 'YYYY-MM-DD' strings
  if (!a || !b) return null;
  return Math.round((new Date(b).getTime() - new Date(a).getTime()) / 86400000);
}
function getLeadsAnalytics(month) {
  var sheet = db().getSheetByName(LEADS_TAB);
  if (!sheet) return {error:'LEADS tab not found'};
  migrateLeadsColumns(sheet);

  var today = dateStr();
  var curMonth = month && /^\d{4}-\d{2}$/.test(month) ? month : today.substring(0,7);
  var yy = parseInt(curMonth.substring(0,4),10), mm = parseInt(curMonth.substring(5,7),10);
  var monthLabel = MONTH_NAMES[mm-1] + ' ' + yy;

  var rows = sheet.getLastRow() > 1 ? sheet.getDataRange().getValues() : [[]];

  // Accumulators
  var monthLeads = [];      // leads created in the selected month
  var bySource = {}, byManager = {}, lostByReason = {};
  var funnel = {contacted:0, briefing:0, proposal:0, converted:0, lost:0, invalid:0};
  var sla24 = {met:0, missed:0, pending:0};
  var sla48 = {met:0, late:0, breaching:0, pending:0};
  var needsAttention = [];
  var trend = {}; // 'YYYY-MM' → {created, converted}

  // Last 6 months keys
  var trendKeys = [];
  for (var k = 5; k >= 0; k--) {
    var d = new Date(yy, mm-1-k, 1);
    var key = d.getFullYear() + '-' + ('0'+(d.getMonth()+1)).slice(-2);
    trendKeys.push(key);
    trend[key] = {label: MONTH_NAMES[d.getMonth()].substring(0,3)+' '+String(d.getFullYear()).substring(2),
                  month:key, created:0, converted:0};
  }

  for (var i = 1; i < rows.length; i++) {
    var r = rows[i];
    if (!String(r[0]||'').trim() && !String(r[1]||'').trim()) continue;
    var name    = String(r[1]||'').trim();
    var status  = String(r[5]||'').trim();
    var manager = String(r[9]||'').trim() || 'Unassigned';
    var lostRsn = String(r[11]||'').trim() || 'Unspecified';
    var c24     = String(r[12]||'').trim();
    var source  = String(r[13]||'').trim() || 'Unspecified';
    var created = cellDate(r[7]);
    var briefing= cellDate(r[14]);
    var proposal= cellDate(r[15]);
    var isInvalid = status === 'Invalid' || String(r[4]||'').trim() === 'Invalid';

    // 6-month trend
    if (created) {
      var cm = created.substring(0,7);
      if (trend[cm]) { trend[cm].created++; if (status === 'Lead Converted') trend[cm].converted++; }
    }

    // ── Needs-attention radar (ALL open leads, any month) ──
    var ageC = created ? diffDays(created, today) : null;
    if (!isInvalid && status !== 'Lost' && status !== 'Lead Converted') {
      if (status === 'Not Contacted' && c24 !== 'Yes' && created && created < today) {
        needsAttention.push({leadId:String(r[0]||''), name:name, manager:manager,
          issue:'No first contact', ageDays:ageC, status:status, sla:'24h'});
      } else if (briefing && !proposal) {
        var ageB = diffDays(briefing, today);
        if (ageB !== null && ageB > 2) needsAttention.push({leadId:String(r[0]||''), name:name,
          manager:manager, issue:'Briefing '+ageB+'d ago, no proposal', ageDays:ageB, status:status, sla:'48h'});
      }
    }

    // ── Per-month metrics ──
    if (created && created.substring(0,7) === curMonth) {
      monthLeads.push(r);
      bySource[source]   = (bySource[source]||0)+1;
      byManager[manager] = (byManager[manager]||0)+1;

      if (isInvalid) funnel.invalid++;
      else {
        if (status === 'Lost') { funnel.lost++; lostByReason[lostRsn] = (lostByReason[lostRsn]||0)+1; }
        if (['Contacted over call','Briefing Meeting Done','Design Proposal Shared','Fee Proposal Shared','Lead Converted'].indexOf(status) > -1) funnel.contacted++;
        if (leadReachedBriefing(status) || briefing) funnel.briefing++;
        if (leadReachedProposal(status) || proposal) funnel.proposal++;
        if (status === 'Lead Converted') funnel.converted++;
      }

      // 24h SLA
      if (c24 === 'Yes') sla24.met++;
      else if (c24 === 'No') sla24.missed++;
      else if (created < today) sla24.missed++;   // Pending past the window
      else sla24.pending++;

      // 48h proposal SLA (only leads that had a briefing)
      if (briefing) {
        if (proposal) { (diffDays(briefing, proposal) <= 2) ? sla48.met++ : sla48.late++; }
        else if (diffDays(briefing, today) > 2) sla48.breaching++;
        else sla48.pending++;
      }
    }
  }

  var totalMonth = monthLeads.length;
  var validMonth = totalMonth - funnel.invalid;
  var conversionRate = validMonth > 0 ? Math.round(funnel.converted / validMonth * 1000)/10 : 0;

  needsAttention.sort(function(a,b){ return (b.ageDays||0) - (a.ageDays||0); });
  var trendArr = trendKeys.map(function(key){
    var t = trend[key];
    t.rate = t.created > 0 ? Math.round(t.converted / t.created * 1000)/10 : 0;
    return t;
  });

  function toArr(obj){ return Object.keys(obj).map(function(k){ return {label:k, count:obj[k]}; })
                              .sort(function(a,b){ return b.count - a.count; }); }

  return {
    month: curMonth, monthLabel: monthLabel,
    totalLeads: totalMonth, validLeads: validMonth,
    conversionRate: conversionRate,
    funnel: funnel,
    bySource: toArr(bySource),
    byManager: toArr(byManager),
    lostByReason: toArr(lostByReason),
    sla24: sla24, sla48: sla48,
    needsAttention: needsAttention,
    needsAttentionCount: needsAttention.length,
    trend: trendArr,
  };
}

// ════════════════════════════════════════════════════════════════
// getFeedbackAnalytics — client satisfaction / NPS dashboard
// action=getFeedbackAnalytics&month=2026-06  (month=''/'all' → all-time)
// FEEDBACK cols (0-idx): C(2) DateRecorded, E(4) Project, G(6) Satisfaction
// 1-10, H(7) AgendaCommunicated, I-N(8-13) per-metric /5, O(14) OnTime,
// P(15) Recommend/NPS 1-10, Q(16) Comments, R(17) Appraisal, S(18) Referrals
// ════════════════════════════════════════════════════════════════
function getFeedbackAnalytics(month) {
  var sheet = db().getSheetByName(FEEDBACK_TAB);   // may not exist yet — no feedback submitted = empty state, not an error

  var allTime = !month || month === 'all';
  var curMonth = !allTime && /^\d{4}-\d{2}$/.test(month) ? month : '';
  var monthLabel = allTime ? 'All Time' : (function(){
    var yy = parseInt(curMonth.substring(0,4),10), mm = parseInt(curMonth.substring(5,7),10);
    return MONTH_NAMES[mm-1] + ' ' + yy;
  })();

  var rows = (sheet && sheet.getLastRow() > 1) ? sheet.getDataRange().getValues() : [];
  var METRIC_COLS = [
    {key:'design',          label:'Design & Functionality', col:8},
    {key:'communication',   label:'Communication',          col:9},
    {key:'problemRes',      label:'Problem Resolution',     col:10},
    {key:'responsiveness',  label:'Responsiveness',         col:11},
    {key:'qualityOfWork',   label:'Quality of Work',        col:12},
    {key:'professionalism', label:'Professionalism',        col:13},
  ];

  var inScope = [];
  for (var i = 1; i < rows.length; i++) {
    var r = rows[i];
    var date = cellDate(r[2]);
    var project = String(r[4]||'').trim();
    if (!date && !project) continue;
    if (curMonth && date.substring(0,7) !== curMonth) continue;
    inScope.push({
      date: date, recordedBy: String(r[3]||'').trim(), project: project || '(no project)',
      satisfaction: parseFloat(r[6]) || null,
      agenda: String(r[7]||'').trim(),
      metrics: METRIC_COLS.reduce(function(o,m){ o[m.key] = parseFloat(r[m.col])||null; return o; }, {}),
      onTime: String(r[14]||'').trim(),
      recommend: parseFloat(r[15]) || null,
      comments: String(r[16]||'').trim(),
      appraisal: String(r[17]||'').trim(),
      referrals: String(r[18]||'').trim(),
    });
  }

  function avg(vals){ var v=vals.filter(function(x){return x!=null;}); return v.length? Math.round(v.reduce(function(s,x){return s+x;},0)/v.length*10)/10 : null; }
  function pctYes(vals){ var v=vals.filter(function(x){return x==='Yes'||x==='No';}); var y=v.filter(function(x){return x==='Yes';}).length; return v.length? Math.round(y/v.length*1000)/10 : null; }

  var satisfactionVals = inScope.map(function(f){return f.satisfaction;});
  var recommendVals    = inScope.map(function(f){return f.recommend;});
  var promoters  = inScope.filter(function(f){ return f.recommend!=null && f.recommend>=9; }).length;
  var passives   = inScope.filter(function(f){ return f.recommend!=null && f.recommend>=7 && f.recommend<9; }).length;
  var detractors = inScope.filter(function(f){ return f.recommend!=null && f.recommend<7; }).length;
  var npsBase = promoters+passives+detractors;
  var nps = npsBase>0 ? Math.round((promoters-detractors)/npsBase*1000)/10 : null;

  var metricAvgs = METRIC_COLS.map(function(m){
    return {key:m.key, label:m.label, avg: avg(inScope.map(function(f){return f.metrics[m.key];}))};
  });

  // ── By project (lowest satisfaction first — needs attention) ──
  var byProjectMap = {};
  inScope.forEach(function(f){
    if (!byProjectMap[f.project]) byProjectMap[f.project] = {project:f.project, entries:[]};
    byProjectMap[f.project].entries.push(f);
  });
  var byProject = Object.keys(byProjectMap).map(function(p){
    var g = byProjectMap[p];
    return {
      project: p, count: g.entries.length,
      avgSatisfaction: avg(g.entries.map(function(f){return f.satisfaction;})),
      avgRecommend: avg(g.entries.map(function(f){return f.recommend;})),
      lastDate: g.entries.reduce(function(m,f){return f.date>m?f.date:m;}, ''),
    };
  }).sort(function(a,b){
    var av=a.avgSatisfaction==null?99:a.avgSatisfaction, bv=b.avgSatisfaction==null?99:b.avgSatisfaction;
    return av-bv;
  });

  // ── 6-month trend (independent of month filter — always recent 6 real months) ──
  var today = dateStr();
  var trend = {}, trendKeys = [];
  var tYY = parseInt(today.substring(0,4),10), tMM = parseInt(today.substring(5,7),10);
  for (var k = 5; k >= 0; k--) {
    var d = new Date(tYY, tMM-1-k, 1);
    var key = d.getFullYear() + '-' + ('0'+(d.getMonth()+1)).slice(-2);
    trendKeys.push(key);
    trend[key] = {label: MONTH_NAMES[d.getMonth()].substring(0,3)+' '+String(d.getFullYear()).substring(2), month:key, count:0, satisfactionSum:0, satisfactionN:0};
  }
  for (var j = 1; j < rows.length; j++) {
    var tr = rows[j];
    var tDate = cellDate(tr[2]);
    if (!tDate) continue;
    var tKey = tDate.substring(0,7);
    if (!trend[tKey]) continue;
    trend[tKey].count++;
    var tSat = parseFloat(tr[6]);
    if (tSat) { trend[tKey].satisfactionSum += tSat; trend[tKey].satisfactionN++; }
  }
  var trendArr = trendKeys.map(function(key){
    var t = trend[key];
    return {label:t.label, month:t.month, count:t.count,
      avgSatisfaction: t.satisfactionN>0 ? Math.round(t.satisfactionSum/t.satisfactionN*10)/10 : null};
  });

  // ── Needs follow-up: detractors (recommend<=6) or low satisfaction (<=6) ──
  var needsFollowUp = inScope.filter(function(f){
    return (f.recommend!=null && f.recommend<=6) || (f.satisfaction!=null && f.satisfaction<=6);
  }).sort(function(a,b){ return (a.date<b.date)?1:-1; });

  // ── Recent comments feed (has actual text) ──
  var recent = inScope.filter(function(f){ return f.comments || f.appraisal || f.referrals; })
    .sort(function(a,b){ return (a.date<b.date)?1:-1; }).slice(0,15);

  return {
    month: allTime?'all':curMonth, monthLabel: monthLabel, allTime: allTime,
    responses: inScope.length,
    avgSatisfaction: avg(satisfactionVals),
    avgRecommend: avg(recommendVals),
    nps: nps, promoters: promoters, passives: passives, detractors: detractors,
    agendaRate: pctYes(inScope.map(function(f){return f.agenda;})),
    onTimeRate: pctYes(inScope.map(function(f){return f.onTime;})),
    metrics: metricAvgs,
    byProject: byProject,
    trend: trendArr,
    needsFollowUp: needsFollowUp,
    needsFollowUpCount: needsFollowUp.length,
    recent: recent,
  };
}

// ════════════════════════════════════════════════════════════════
// getIssuesByReporter — used by both Deepak DPER and Aman CRM forms
// Reads SITE_ISSUES col O (index 14) for Reported By
// ════════════════════════════════════════════════════════════════
function getIssuesByReporter(member, useFallback) {
  var sheet = db().getSheetByName(SITE_ISSUES_TAB);
  if (!sheet) return {issues:[]};
  var rows = sheet.getDataRange().getValues();
  var issues = [];
  var sevenAgo = addDaysToStr(dateStr(), -7);

  for (var i = 1; i < rows.length; i++) {
    var r          = rows[i];
    var reportedBy = String(r[14] || '').trim();  // col O (0-indexed 14)
    var assignedTo = String(r[7] || '').trim();

    // Strict match on Reported By. The assignedTo fallback is ONLY used for
    // Deepak's legacy DPER rows that predate the "Reported By" column (blank col O).
    // CRM (Aman) passes useFallback=false so it never picks up DPER-sourced issues.
    var isMatch    = (reportedBy === member) ||
                     (useFallback && reportedBy === '' && assignedTo === member);
    if (member && !isMatch) continue;

    var issStatus  = String(r[10] || '').trim();
    var resolvedDt = String(r[13] || '').substring(0, 10);
    // Blocked / Void / Invalid / Cancelled issues are erased from the open list
    if (['Blocked','Void','Invalid','Cancelled'].indexOf(issStatus) > -1) continue;
    if (issStatus === 'Resolved' && resolvedDt < sevenAgo) continue;

    issues.push({
      issueId    : String(r[0]  || ''),
      date       : String(r[2]  || '').substring(0, 10),
      project    : String(r[3]  || ''),
      issueType  : String(r[5]  || ''),
      description: String(r[6]  || ''),
      assignedTo : assignedTo,
      priority   : r[8]  || 2,
      targetDate : String(r[9]  || ''),
      status     : issStatus,
      reportedBy : reportedBy,
    });
  }
  return {issues: issues};
}

// ════════════════════════════════════════════════════════════════
// updateIssueStatus — called from DPER & CRM forms for issue actions
// ════════════════════════════════════════════════════════════════
function updateIssueStatus(issueId, status, targetDate) {
  var sheet = db().getSheetByName(SITE_ISSUES_TAB);
  if (!sheet) return {status:'error', message:'SITE_ISSUES not found'};
  var rows = sheet.getDataRange().getValues();
  for (var i = 1; i < rows.length; i++) {
    if (String(rows[i][0] || '').trim() !== issueId) continue;
    sheet.getRange(i+1, 11).setValue(status);                          // K Status
    if (targetDate) sheet.getRange(i+1, 10).setValue(targetDate);      // J Target Date
    if (status === 'Resolved') sheet.getRange(i+1, 14).setValue(dateStr()); // N Resolved Date
    Logger.log('Issue updated: ' + issueId + ' → ' + status);
    return {status:'ok', issueId:issueId};
  }
  return {status:'error', message:'Issue not found: ' + issueId};
}

// ════════════════════════════════════════════════════════════════
// getRecentLeads — returns leads added on a given date with
// 24hr contact still pending (col M = 'Pending')
// ════════════════════════════════════════════════════════════════
function getRecentLeads(date) {
  var targetDate = date || addDaysToStr(dateStr(), -1);
  var sheet = db().getSheetByName(LEADS_TAB);
  if (!sheet || sheet.getLastRow() < 2) return {leads:[]};
  var rows = sheet.getDataRange().getValues();
  var leads = [];
  for (var i = 1; i < rows.length; i++) {
    var r = rows[i];
    var rowDate   = String(r[7]  || '').substring(0, 10); // H Lead Creation Date
    var contact24 = String(r[12] || '').trim();            // M 24hr Contact Done
    if (rowDate !== targetDate) continue;
    if (contact24 !== 'Pending') continue;
    leads.push({
      leadId     : String(r[0] || ''),
      clientName : String(r[1] || ''),
      contactNo  : String(r[2] || ''),
      referredBy : String(r[3] || ''),
      leadStatus : String(r[5] || ''),
      leadManager: String(r[9] || ''),
      date       : rowDate,
      rowNum     : i + 1,
    });
  }
  return {leads: leads};
}

// ════════════════════════════════════════════════════════════════
// getOpenLeads — every lead still "in play": shown in the CRM form's
// "Open Leads" panel and kept editable until it's Won (Lead Converted),
// Lost, Invalid or Dormant. Broadened (2026-08) from just the first two
// pipeline stages -- a lead mid-pipeline (briefing done, proposal shared)
// still needs its rich field set filled in over time, not just an early
// status decision.
// ════════════════════════════════════════════════════════════════
var LEAD_TERMINAL_STATUSES = ['Lead Converted', 'Lost', 'Invalid', 'Dormant'];
function getOpenLeads(member) {
  var sheet = db().getSheetByName(LEADS_TAB);
  if (!sheet || sheet.getLastRow() < 2) return {leads:[]};
  migrateLeadsColumns(sheet);
  var rows = sheet.getDataRange().getValues();
  var leads = [];
  for (var i = 1; i < rows.length; i++) {
    var r = rows[i];
    var status = String(r[5] || '').trim();   // F Lead Status
    if (LEAD_TERMINAL_STATUSES.indexOf(status) > -1) continue;
    var created = String(r[7] || '');          // H Lead Creation Date (+time)
    var firstResponseAt = String(r[16] || ''); // Q
    // Pre-dates this field: a lead already past "Not Contacted" with no Q
    // stamp was still genuinely contacted -- fall back to Last Contacted
    // (col I) so its SLA badge doesn't read "no response" for old data.
    // Approximate only (date, no time) -- never written back to col Q.
    var slaResponseAt = firstResponseAt;
    if (!slaResponseAt && status !== 'Not Contacted') slaResponseAt = String(r[8] || '');
    leads.push({
      leadId     : String(r[0] || ''),
      clientName : String(r[1] || ''),
      contactNo  : String(r[2] || ''),
      referredBy : String(r[3] || ''),
      leadStatus : status || 'Not Contacted',
      leadManager: String(r[9] || ''),
      lostReasons: String(r[11]|| ''),
      date       : created.substring(0, 10),  // H Lead Creation Date
      rowNum     : i + 1,
      firstResponseAt: firstResponseAt,
      meetingDate    : String(r[17]||''),
      followUpLog    : (function(){ try { return JSON.parse(r[18]||'[]'); } catch(e){ return []; } })(),
      sla: leadResponseSla(created, slaResponseAt),
    });
  }
  return {leads: leads};
}

// ════════════════════════════════════════════════════════════════
// submitAmanCRM — main CRM daily form submission handler
// Writes: AMAN_DAILY row, LEADS rows (new), LEADS updates (followups),
//         SITE_ISSUES rows (new issues)
// ════════════════════════════════════════════════════════════════
function submitAmanCRM(data) {
  try {
    // `today` here honors the CRM form's editable Report Date -- legitimate
    // for backdating late-filed WORK (a lead/issue/bill logged for a day or
    // two ago), same as DPR/DPER's Report Date field. `realToday` is the
    // actual day this form was submitted and must NEVER backdate -- used
    // only for the attendance/check-in row (DAILY_SUMMARY), which drives
    // Punctuality/DPR-Consistency scoring. Using the backdatable `today` for
    // that row (the bug, until now) meant backdating a report to log a late
    // site visit silently also backdated that day's attendance, with today's
    // own attendance never recorded at all -- dpr.html's writeDailySummary
    // already gets this right via the Timestamp, not the Report Date.
    var today     = data.date || dateStr();
    var realToday = dateStr();
    var member  = data.member || 'Aman Raghuwanshi';
    var now     = data.time  || new Date().toTimeString().substring(0, 5);

    // ── Parse JSON fields ──────────────────────────────────────
    var newLeads    = [];
    var leadFollows = [];
    var contacts    = [];
    var agendas     = [];
    var finance     = {};
    var activities  = {};
    var newIssues   = [];
    var feedback    = [];
    var newProjects = [];
    try { newLeads    = JSON.parse(data.newLeads     || '[]'); } catch(e){}
    try { leadFollows = JSON.parse(data.leadFollowups|| '[]'); } catch(e){}
    try { contacts    = JSON.parse(data.contacts     || '[]'); } catch(e){}
    try { agendas     = JSON.parse(data.agendas      || '[]'); } catch(e){}
    try { finance     = JSON.parse(data.finance      || '{}'); } catch(e){}
    try { activities  = JSON.parse(data.activities    || '{}'); } catch(e){}
    try { newIssues   = JSON.parse(data.newIssues    || '[]'); } catch(e){}
    try { feedback    = JSON.parse(data.feedback     || '[]'); } catch(e){}
    try { newProjects = JSON.parse(data.newProjects  || '[]'); } catch(e){}

    // ── 0. Create any new projects CRM added (PROJECTS tab) ───
    if (newProjects.length > 0) createCrmProjects(newProjects);

    // Tag each issue with the reporter so SITE_ISSUES col O is correct
    newIssues.forEach(function(iss){ iss.reportedBy = iss.reportedBy || member; });

    var vendor    = activities.vendor     || {on:'No', entries:[]};
    var siteIss   = activities.siteIssues || {on:'No', entries:[]};
    var tncp      = activities.tncp       || {on:'No', entries:[]};
    var bni       = activities.bni        || {on:'No', entries:[]};

    // ── 1. Daily check-in — AMAN_DAILY merged into DAILY_SUMMARY (2026-07-21),
    // same shape DPR writes. The old Vendor/SiteIssues/TnCP/BNI Yes/No flags
    // aren't reproduced here — they're already fully captured as real entries
    // in CRM_LOG below (Category='Other Activity'), so nothing is lost, just
    // no longer duplicated as a redundant boolean index. ──
    var subId = 'CRM-' + Utilities.getUuid().substring(0,8).toUpperCase();
    var summarySheet = getOrCreate(SUMMARY_TAB, writeSummaryHeaders);
    prependRow(summarySheet, [ realToday, now, member, data.email || '', data.arrivedOnTime || '', '', '', data.mood || '' ]);   // H Mood (2026-10-16)
    Logger.log('DAILY_SUMMARY written for Aman: ' + subId);

    // ── 1a. Client connections + activities → CRM_LOG (one row each) ──
    var logSheet = getOrCreate(CRM_LOG_TAB, writeCrmLogHeaders);
    contacts.forEach(function(c) {
      if (!c.project && !c.type && !c.notes) return;
      logSheet.appendRow([
        nextId(logSheet, 'LOG-'), subId, today, member,
        'Client Connection', c.type || '', c.project || '', c.notes || '',
      ]);
    });
    function writeActRows(label, act) {
      (act.entries || []).forEach(function(e) {
        if (!e.project && !e.notes) return;
        prependRow(logSheet, [ nextId(logSheet, 'LOG-'), subId, today, member, 'Other Activity', label, e.project || '', e.notes || '' ]);
      });
    }
    if (vendor.on  === 'Yes') writeActRows('Vendor Coordination', vendor);
    if (siteIss.on === 'Yes') writeActRows('Site Issues Addressed', siteIss);
    if (tncp.on    === 'Yes') writeActRows('TnCP Coordination', tncp);
    if (bni.on     === 'Yes') prependRow(logSheet, [ nextId(logSheet, 'LOG-'), subId, today, member, 'Other Activity', 'BNI Activity', '', '' ]);

    // ── 2. Write new leads to LEADS sheet ─────────────────────
    var leadsSheet = getOrCreate(LEADS_TAB, writeLeadsHeaders);
    migrateLeadsColumns(leadsSheet);
    newLeads.forEach(function(lead) {
      if (!lead.clientName) return;
      var leadId = nextId(leadsSheet, 'LEAD-');
      var st = lead.leadStatus || 'Not Contacted';
      var contactedNow = st !== 'Not Contacted';
      prependRow(leadsSheet, [
        leadId,
        lead.clientName  || '',
        lead.contactNo   || '',
        lead.referredBy  || '',
        lead.validation  || 'Not checked',
        st,
        member,                    // Contacted By = Aman
        today + ' ' + now,         // Lead Creation Date (+time -- feeds the 12h/48h SLA clock; every
                                    // reader keys off substring(0,10) so the date-only comparisons
                                    // used elsewhere are unaffected)
        contactedNow ? today : '', // Last Contacted
        lead.leadManager || '',
        lead.remarks     || '',
        lead.lostReasons || '',
        contactedNow ? 'Yes' : 'Pending',  // 24hr Contact Done
        lead.leadSource  || '',                       // N Lead Source
        leadReachedBriefing(st) ? today : '',         // O Briefing Date
        leadReachedProposal(st) ? today : '',         // P Proposal Date
        contactedNow ? (lead.firstResponseAt || (today+' '+now)) : '',  // Q First Response At
        lead.meetingDate    || '',
        lead.followUpLog    || '',
      ]);
      // Promote serious leads (briefing done or further) to PROJECTS tab
      if (isPromoteLeadStage(st)) promoteLeadToProject(lead.clientName, member);
    });
    Logger.log('Leads written: ' + newLeads.length);

    // ── 3. Apply edits to existing open leads (Open Leads panel) ──
    // Each entry sends only the fields the user actually touched, written
    // generically via LEADS_FIELD_COLS; a status change carries the same
    // special-case side effects (Last Contacted / 24hr flag / SLA date
    // stamps / PROJECTS promotion) the old narrow follow-up flow had.
    var crmLeadMoves = [];   // {client, from, to} — for CRM activity points
    if (leadFollows.length > 0) {
      var leadsData = leadsSheet.getDataRange().getValues();
      leadFollows.forEach(function(f) {
        if (!f.leadId) return;
        for (var i = 1; i < leadsData.length; i++) {
          if (String(leadsData[i][0] || '') !== f.leadId) continue;
          var rowNum = i + 1;
          var fields = f.fields || {};
          var newStatus = fields.leadStatus;
          if (newStatus !== undefined) {
            crmLeadMoves.push({ client: String(leadsData[i][1]||''), from: String(leadsData[i][5]||'').trim(), to: String(newStatus||'').trim() });
            leadsSheet.getRange(rowNum, 13).setValue('Yes'); // M 24hr Contact Done
            leadsSheet.getRange(rowNum, 9).setValue(today);  // I Last Contacted
            if (!String(leadsData[i][16]||'').trim())        // Q First Response At (first time only)
              leadsSheet.getRange(rowNum, 17).setValue(today + ' ' + now);
            if (leadReachedBriefing(newStatus) && !String(leadsData[i][14]||'').trim())
              leadsSheet.getRange(rowNum, 15).setValue(today);  // O Briefing Date (SLA)
            if (leadReachedProposal(newStatus) && !String(leadsData[i][15]||'').trim())
              leadsSheet.getRange(rowNum, 16).setValue(today);  // P Proposal Date (SLA)
            if (isPromoteLeadStage(newStatus)) promoteLeadToProject(String(leadsData[i][1]||''), member);
          }
          applyLeadFieldUpdates(leadsSheet, rowNum, fields);
          break;
        }
      });
    }

    // ── 4. New issues vs design deliverables ──────────────────
    // Issues → SITE_ISSUES (show in CRM open-issues panel).
    // Deliverables → TASK_ASSIGNMENTS only (NOT the open-issues panel).
    if (newIssues.length > 0) {
      var realIssues = [], deliverables = [];
      newIssues.forEach(function(iss){
        if (iss.kind === 'Deliverable') deliverables.push(iss); else realIssues.push(iss);
      });
      if (realIssues.length) writeSiteIssues(subId, today, '', realIssues, 'Yes', member);
      var asD = db().getSheetByName(ASSIGN_TAB);
      if (asD) deliverables.forEach(function(d){
        if (d.assignedTo && d.description) createIssueTask(d, d.project || '', today, 'Yes');
      });
    }

    // ── 5. Write monthly client feedback to FEEDBACK ──────────
    if (feedback.length > 0) {
      var fbSheet = getOrCreate(FEEDBACK_TAB, writeFeedbackHeaders);
      feedback.forEach(function(f) {
        if (!f.project && !f.comments && !f.overall) return;
        var fbId = nextId(fbSheet, 'FB-');
        fbSheet.appendRow([
          fbId, subId, today, member,
          f.project        || '',
          f.visitDate      || '',
          f.overall        || '',
          f.agenda         || '',
          f.design         || '',
          f.communication  || '',
          f.problemRes     || '',
          f.responsiveness || '',
          f.qualityOfWork  || '',
          f.professionalism|| '',
          f.duration       || '',
          f.recommend      || '',
          f.comments       || '',
          f.appraisal      || '',
          f.referrals      || '',
        ]);
      });
      Logger.log('Feedback written: ' + feedback.length);
    }

    // ── 6. Update BILLING tab (bills, payments, follow-ups) ───
    writeBilling(subId, today, finance);

    // ── 7. Auto-create Site Visit / Meeting tasks for attendees ──
    createMeetingTasks(agendas, member, today);

    // ── 8. CRM activity points (2026-11-25, Siddharth) ──
    try { writeCrmActivityPoints(member, today, contacts, newLeads, crmLeadMoves, finance, activities, newIssues); }
    catch (cpErr) { Logger.log('CRM activity points error: ' + cpErr); }

    notifySubmissionRecorded(member, 'CRM Daily Report', realToday, [
      newLeads.length ? 'New leads: ' + newLeads.length : '',
      contacts.length ? 'Client connections: ' + contacts.length : '',
      newIssues.length ? 'Issues/deliverables: ' + newIssues.length : '',
    ]);
    Logger.log('submitAmanCRM complete: ' + subId);
    return {status:'ok', subId:subId};

  } catch(err) {
    Logger.log('submitAmanCRM error: ' + String(err));
    return {status:'error', message:String(err)};
  }
}

// ── CRM activity points (2026-11-25, Siddharth: "Option A, count all without
// approval") ─────────────────────────────────────────────────────────────
// CRM work (calls, leads, bills, payments, coordination) never produced
// tasks, so Aman's dashboard showed ~0 points against his 72 target. Each
// CRM report now adds one Done + auto-approved TASK_ASSIGNMENTS row per
// activity type (units = how many, pts = units × value), dated the report
// day, project "CRM activity", AssignedBy = the member. Flat values — no
// seniority or project multiplier. Site visits / meetings are NOT here: they
// already score as hours × rate × seniority through Field Work. Not part of
// Aman's weekly scorecard formula (that stays coverage / leads / collection).
var CRM_ACTIVITY_PTS = {
  connection: 0.5,   // call / WhatsApp / email (meeting & site-visit connections score via field-work hours)
  newLead: 1,
  briefing: 2, proposal: 3, converted: 5,   // a lead moving forward TO this stage
  bill: 1, payment: 2, followup: 0.5,      // follow-up = per project chased
  coordination: 1,   // vendor / site issue / TnCP entry
  bni: 1,
  issue: 0.5         // issue or design deliverable raised
};
var CRM_STAGE_RANK = { 'Not Contacted':0, 'Contacted over call':1, 'Briefing Meeting Done':2, 'Design Proposal Shared':3, 'Fee Proposal Shared':3, 'Lead Converted':4 };
function crmStagePts(status) {
  var r = CRM_STAGE_RANK[String(status||'').trim()];
  return r === 4 ? CRM_ACTIVITY_PTS.converted : r === 3 ? CRM_ACTIVITY_PTS.proposal : r === 2 ? CRM_ACTIVITY_PTS.briefing : 0;
}
function writeCrmActivityPoints(member, day, contacts, newLeads, leadMoves, finance, activities, newIssues, dryRun) {
  var items = [];   // {type, count, unit, detail[]}
  function add(type, unit, list) { list = (list || []).filter(Boolean); if (list.length) items.push({ type: type, unit: unit, count: list.length, detail: list }); }

  add('CRM — Client connections', CRM_ACTIVITY_PTS.connection, (contacts || []).filter(function(c){
    var t = String(c.type||'').toLowerCase();
    return (c.project || c.notes) && t.indexOf('meeting') === -1 && t.indexOf('site') === -1;
  }).map(function(c){ return (c.project || '—') + ' (' + (c.type || 'contact') + ')'; }));

  add('CRM — New leads', CRM_ACTIVITY_PTS.newLead, (newLeads || []).filter(function(l){ return l.clientName; }).map(function(l){ return l.clientName; }));
  var stageList = { 2: [], 3: [], 4: [] };
  (newLeads || []).forEach(function(l){ var r = CRM_STAGE_RANK[String(l.leadStatus||'').trim()] || 0; if (l.clientName && r >= 2) stageList[r].push(l.clientName); });
  (leadMoves || []).forEach(function(m){
    var to = CRM_STAGE_RANK[m.to] || 0, from = CRM_STAGE_RANK[m.from] || 0;
    if (to >= 2 && to > from) stageList[to].push(m.client);
  });
  add('CRM — Lead to Briefing Done', CRM_ACTIVITY_PTS.briefing, stageList[2]);
  add('CRM — Lead to Proposal shared', CRM_ACTIVITY_PTS.proposal, stageList[3]);
  add('CRM — Lead converted', CRM_ACTIVITY_PTS.converted, stageList[4]);

  finance = finance || {};
  add('CRM — Bills raised', CRM_ACTIVITY_PTS.bill, (finance.bills || []).map(function(b){ return (b.project || '—') + (b.amount ? ' ₹' + b.amount : ''); }));
  add('CRM — Payments received', CRM_ACTIVITY_PTS.payment, (finance.payments || []).map(function(p){ return (p.project || '—') + (p.amount ? ' ₹' + p.amount : ''); }));
  add('CRM — Payment follow-ups', CRM_ACTIVITY_PTS.followup, finance.followupProjects || []);

  activities = activities || {};
  var coord = [];
  [['vendor','Vendor'], ['siteIssues','Site issue'], ['tncp','TnCP']].forEach(function(p){
    var a = activities[p[0]] || {};
    if (a.on === 'Yes') (a.entries || []).forEach(function(e){ if (e.project || e.notes) coord.push(p[1] + ': ' + (e.project || '—')); });
  });
  add('CRM — Coordination', CRM_ACTIVITY_PTS.coordination, coord);
  if ((activities.bni || {}).on === 'Yes') add('CRM — BNI activity', CRM_ACTIVITY_PTS.bni, ['BNI']);
  add('CRM — Issues / deliverables raised', CRM_ACTIVITY_PTS.issue, (newIssues || []).filter(function(i){ return i.description; }).map(function(i){ return (i.project || '—') + ' (' + (i.kind || 'Issue') + ')'; }));

  if (!items.length) return 0;
  var stamp = dateStr();
  var rows = items.map(function(it){
    var pts = Math.round(it.count * it.unit * 10) / 10;
    return [ 'T-' + Utilities.getUuid().substring(0,8).toUpperCase(), '', 'CRM activity', member, it.type,
      1, it.unit, it.count, pts,                 // F mult · G pts per item · H count · I pts
      day, day,                                  // J AssignedDate · K Deadline
      it.detail.join(', ').slice(0, 450), '',    // L what it covered · M
      'Done', day, day,                          // N · O · P
      'Yes', 'Auto (CRM activity)', stamp, '',   // Q LeadApproved · R · S · T
      '[CRM activity points] ' + it.count + ' × ' + it.unit, member, 'Medium' ];
  });
  if (dryRun) return rows.map(function(r){ return r[4] + ' | ' + r[7] + ' × ' + r[6] + ' = ' + r[8] + ' | ' + r[11]; });
  var sheet = getOrCreate(ASSIGN_TAB, writeAssignHeaders);
  sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);
  try { CacheService.getScriptCache().remove('c_getAllTasks'); } catch (e) {}
  return rows.length;
}

// ════════════════════════════════════════════════════════════════
// Lead → Project promotion. Once a lead reaches "Briefing Meeting Done"
// or a further stage, add it to the PROJECTS tab as a "New Lead" so it
// enters the pipeline. De-duplicated by project name.
//   PROJECTS cols: A ID, B Name, C Status, D Discipline, E Multiplier, F Lead
// ════════════════════════════════════════════════════════════════
var CRM_PROMOTE_STAGES = ['Briefing Meeting Done','Design Proposal Shared',
                          'Fee Proposal Shared','Lead Converted'];
function isPromoteLeadStage(status) {
  return CRM_PROMOTE_STAGES.indexOf(String(status||'').trim()) > -1;
}
// SLA stage helpers — a briefing is "done" at briefing or any later stage;
// a proposal is "shared" at proposal stages or conversion.
var LEAD_BRIEFING_STAGES = ['Briefing Meeting Done','Design Proposal Shared','Fee Proposal Shared','Lead Converted'];
var LEAD_PROPOSAL_STAGES = ['Design Proposal Shared','Fee Proposal Shared','Lead Converted'];
function leadReachedBriefing(status){ return LEAD_BRIEFING_STAGES.indexOf(String(status||'').trim()) > -1; }
function leadReachedProposal(status){ return LEAD_PROPOSAL_STAGES.indexOf(String(status||'').trim()) > -1; }
// CRM adds projects not yet in the PROJECTS tab (name + type + stage + client).
// Persists them so Aman can raise issues/deliverables without Siddharth's help.
//   PROJECTS cols: A ID, B Name, C Status(stage), D Discipline(type), E Mult, F Lead, G Client
// Returns the 1-based sheet row of the last row that has a project ID in col A.
function lastProjRowNum(rows) {
  var last = 1;
  for (var i = 1; i < rows.length; i++) { if (String(rows[i][0]||'').trim()) last = i + 1; }
  return last;
}

function createCrmProjects(list) {
  if (!list || !list.length) return;
  var projSheet = db().getSheetByName(PROJECTS_TAB);
  if (!projSheet) return;
  // Build discipline → multiplier map from CONFIG (authoritative source)
  var discMult = {};
  try { (readConfig().disciplines||[]).forEach(function(d){ if(d.label) discMult[d.label.toLowerCase()]=d.multiplier||1; }); } catch(e){}
  var rows = projSheet.getDataRange().getValues();
  // Ensure a "Client" header exists in col G
  if (rows.length && String(rows[0][6]||'').trim() === '') projSheet.getRange(1,7).setValue('Client');
  // Index existing projects by normalised NAME and normalised CLIENT.
  var existing = {};
  for (var i = 1; i < rows.length; i++) {
    var en = normName(rows[i][1]); if (en) existing[en] = true;
    var ec = normName(rows[i][6]); if (ec) existing[ec] = true;
  }
  var insertAt = lastProjRowNum(rows); // 1-based row of last project; new row goes after it
  list.forEach(function(np){
    var nm = String(np.name||'').trim(); if (!nm) return;
    var n = normName(nm), c = normName(np.client);
    if (existing[n] || (c && existing[c])) { Logger.log('CRM project skipped (duplicate): ' + nm); return; }
    var pid = nextId(projSheet, 'CP-');
    var mult = discMult[(np.type||'').toLowerCase()] || parseFloat(np.multiplier) || 1;
    projSheet.insertRowAfter(insertAt);
    projSheet.getRange(insertAt + 1, 1, 1, 7).setValues(
      [[ pid, nm, np.stage || 'Ongoing', np.type || '', mult, np.lead || '', np.client || '' ]]);
    insertAt++;
    existing[n] = true; if (c) existing[c] = true;
    Logger.log('CRM added project: ' + nm + ' (' + pid + ')');
  });
}

function promoteLeadToProject(clientName, member) {
  var nm = String(clientName||'').trim();
  if (!nm) return false;
  var projSheet = db().getSheetByName(PROJECTS_TAB);
  if (!projSheet) return false;
  var rows = projSheet.getDataRange().getValues();
  var key  = normName(nm);
  for (var i = 1; i < rows.length; i++) {
    if (normName(rows[i][1]) === key || normName(rows[i][6]) === key) return false;
  }
  var pid = nextId(projSheet, 'NL-');
  var insertAt = lastProjRowNum(rows);
  projSheet.insertRowAfter(insertAt);
  projSheet.getRange(insertAt + 1, 1, 1, 7).setValues([[ pid, nm, 'New Lead', '', 1, '', '' ]]);
  Logger.log('Lead promoted to PROJECTS: ' + nm + ' (' + pid + ')');
  return true;
}

// ════════════════════════════════════════════════════════════════
// writeBilling — BILLING tab. Payments match a bill by INVOICE NO. first,
// else fall back to the oldest unpaid bill of the same project. Follow-up
// dates stamped on unpaid bills of the followed-up projects.
//   Cols: A BillID, B InvoiceNo, C Project, D BillDate, E BillAmt,
//         F AmtRecd, G RecdDate, H LastFollowup, I Status, J SubmissionID
// ════════════════════════════════════════════════════════════════
function writeBilling(subId, today, finance) {
  finance = finance || {};
  var bills      = finance.bills || [];
  var payments   = (finance.paymentReceived === 'Yes') ? (finance.payments || []) : [];
  var fupProj    = (finance.followupsDone === 'Yes')   ? (finance.followupProjects || []) : [];
  if (finance.billsRaised !== 'Yes') bills = [];

  if (!bills.length && !payments.length && !fupProj.length) return;

  var sheet = getOrCreate(BILLING_TAB, writeBillingHeaders);

  // 1) Append a row for each bill raised today
  bills.forEach(function(b) {
    if (!b.project && !b.amount && !b.invoice) return;
    var billId = nextId(sheet, 'BILL-');
    prependRow(sheet, [
      billId, b.invoice || '', b.project || '', today, parseFloat(b.amount) || 0,
      '', '', '', 'Pending', subId,
    ]);
    // Optional link back to the BILL_REQUESTS row this bill fulfills — set
    // when Aman picked one in the "Fulfills request" dropdown. Marks that
    // request Raised and stamps this bill's own ID onto it, so the combined
    // view (getBillRequestsWithBilling) can join the two records exactly
    // instead of only ever matching by project name.
    if (b.reqId) {
      try {
        var reqSheet = db().getSheetByName(BILL_REQ_TAB);
        if (reqSheet) {
          ensureBillReqBillIdCol(reqSheet);
          var reqRows = reqSheet.getDataRange().getValues();
          for (var ri=1; ri<reqRows.length; ri++){
            if (String(reqRows[ri][0]||'') !== String(b.reqId)) continue;
            reqSheet.getRange(ri+1,7).setValue('Raised');
            reqSheet.getRange(ri+1,12).setValue(billId);
            break;
          }
        }
      } catch(e){ Logger.log('Bill request link error: '+e); }
    }
  });

  // Re-read after appends so matching sees today's bills too
  var data = sheet.getDataRange().getValues();  // row0 = header
  function norm(s){ return String(s||'').trim().toLowerCase(); }

  // 2) Attach each payment — match by Invoice No. first, else oldest unpaid of project
  payments.forEach(function(p) {
    var amt = parseFloat(p.amount) || 0;
    if (!p.project && !amt && !p.invoice) return;
    var targetRow = -1;
    if (p.invoice) {                                          // (a) exact invoice match
      for (var i = 1; i < data.length; i++) {
        if (norm(data[i][1]) !== norm(p.invoice)) continue;   // B Invoice No.
        if (String(data[i][8]) === 'Paid') continue;          // I Status
        targetRow = i; break;
      }
    }
    if (targetRow < 0) {                                       // (b) oldest unpaid of project
      for (var j = 1; j < data.length; j++) {
        if (norm(data[j][2]) !== norm(p.project)) continue;   // C Project
        if (String(data[j][8]) === 'Paid') continue;          // I Status
        targetRow = j; break;
      }
    }
    if (targetRow > -1) {
      var billAmt  = parseFloat(data[targetRow][4]) || 0;     // E Bill Amount
      var already  = parseFloat(data[targetRow][5]) || 0;     // F Amount Received
      var recd     = already + amt;
      var status   = (billAmt > 0 && recd >= billAmt) ? 'Paid' : 'Partial';
      sheet.getRange(targetRow+1, 6).setValue(recd);          // F Amount Received
      sheet.getRange(targetRow+1, 7).setValue(today);         // G Received Date
      sheet.getRange(targetRow+1, 9).setValue(status);        // I Status
      data[targetRow][5] = recd; data[targetRow][8] = status;
    } else {
      // Payment with no matching bill (no invoice match, no unpaid bill on
      // record for the project) — record as its own row. Bill Date used to
      // be left blank here since no actual bill exists for this row -- but
      // an empty date read as "forgot to fill it in" rather than "this is a
      // standalone payment," so it now takes the date this payment was
      // punched into CRM (same as every real bill's date already does) —
      // Status makes clear it's a payment-only row regardless.
      var pid = nextId(sheet, 'BILL-');
      prependRow(sheet, [ pid, p.invoice || '', p.project || '', today, '', amt, today, '', 'Payment (no bill)', subId ]);
    }
  });

  // 3) Stamp last follow-up date on unpaid bills of followed-up projects
  if (fupProj.length) {
    data = sheet.getDataRange().getValues();
    fupProj.forEach(function(proj) {
      for (var i = 1; i < data.length; i++) {
        if (norm(data[i][2]) !== norm(proj)) continue;        // C Project
        if (String(data[i][8]) === 'Paid') continue;          // I Status
        sheet.getRange(i+1, 8).setValue(today);               // H Last Follow-up Date
      }
    });
  }
  Logger.log('BILLING updated — bills:'+bills.length+' payments:'+payments.length+' followups:'+fupProj.length);
}

// ════════════════════════════════════════════════════════════════
// createMeetingTasks — for each tomorrow's meeting/site-visit agenda,
// create a TASK_ASSIGNMENTS row for every team-member attendee.
// Default = 1 weighted point; overwritten later when the member logs
// hours in their DPR (weekly scoring recalculates points = hours).
// ════════════════════════════════════════════════════════════════
function createMeetingTasks(agendas, member, today) {
  if (!agendas || !agendas.length) return;
  var sheet = db().getSheetByName(ASSIGN_TAB);
  if (!sheet) return;
  var count = 0;
  agendas.forEach(function(ag) {
    var attendees = ag.teamAttendees || [];
    if (!attendees.length) return;
    var type = (ag.type === 'Site Visit') ? 'Site Visit' : 'Meeting';
    attendees.forEach(function(person) {
      if (!person) return;
      var newId = 'T-' + Utilities.getUuid().substring(0,8).toUpperCase();
      var description = (ag.agenda || ag.purpose || type) +
                        (ag.time ? ' @ ' + ag.time : '') +
                        (ag.project ? ' — ' + ag.project : '');
      var metaNotes = '[Auto: pts = hours logged in DPR × rate × seniority — Site Visit ×2/hr, Meeting ×1/hr]';
      var defPts = defaultVisitPts(type, person);   // planned 2 h visit / 1 h meeting × seniority
      sheet.appendRow([
        newId,                        // A TaskID
        '',                           // B ProjectID
        ag.project || '',             // C ProjectName
        person,                       // D AssignedTo
        type,                         // E Stage/Type
        1,                            // F Disc Multiplier
        standardVisitHours(type),     // G = planned hours (real hours replace it when Done)
        1,                            // H Units
        defPts,                       // I Weighted Pts = planned hours × rate × seniority
        today,                        // J AssignedDate
        ag.date || today,             // K Deadline (meeting/visit date)
        description,                  // L Description (agenda/purpose)
        '',                           // M Drawing (unused)
        'Not Started',                // N SelfStatus
        '', '',                       // O SelfStatusDate, P ActualCompletion
        'Pending',                    // Q LeadApproved
        '', '', '',                   // R ApprovedBy, S ApprovalDate, T RevisionTag
        metaNotes,                    // U Notes (auto-pts metadata)
        'CRM — ' + member,            // V AssignedBy
        'Medium',                     // W Priority
      ]);
      notifyTaskAssigned(person, ag.project || '', [{taskType: type, description: (ag.agenda || ag.purpose || ''), targetDate: ag.date || today}]);
      count++;
    });
  });
  Logger.log('Meeting/visit tasks created: ' + count);
}
