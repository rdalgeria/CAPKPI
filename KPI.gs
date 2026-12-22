/**
 * Team KPI — KPI calculation engine.
 *
 * What it does
 *   Calculates one KPI_Results row per active team member for a chosen
 *   Evaluation_Periods record, using the six weighted dimensions in Settings:
 *
 *     Task Completion  (SET001)  completed task weight / all task weight
 *     Timeliness       (SET002)  on-time completed task weight / dated completed weight
 *     Quality          (SET003)  verified evidence / (verified + rejected evidence)
 *     Attendance       (SET004)  (Present + Excused) / (Present + Excused + Absent)
 *     Collaboration    (SET005)  Peer_Evaluation scores where Criterion has "collab"
 *     Communication    (SET006)  Peer_Evaluation scores where Criterion has "communi"
 *
 * Rules
 *   - Missing data is never counted as zero. A dimension with no records stays blank.
 *   - Overall_Score is the weighted average of the available dimensions only.
 *   - If Data_Completeness is below Settings SET017 (default 0.6), or no dimension
 *     has data, the status is "Insufficient Data" and Overall_Score stays blank.
 *   - Revised_Deadline replaces Deadline when present (approved extension).
 *   - Excused absences and cancelled meetings are not penalized.
 *   - A member with several functional roles is still scored once per period.
 *   - Existing KPI_Results rows are updated in place. Reviewer fields are kept.
 */

var KPI_TABLE = 'KPI_Results';
var KPI_STATUS_INSUFFICIENT = 'Insufficient Data';

var KPI_DIMENSIONS = [
  { key: 'Task Completion', header: 'Task_Completion_Score', weightSetting: 'SET001', defaultWeight: 0.25 },
  { key: 'Timeliness', header: 'Timeliness_Score', weightSetting: 'SET002', defaultWeight: 0.20 },
  { key: 'Quality', header: 'Quality_Score', weightSetting: 'SET003', defaultWeight: 0.20 },
  { key: 'Attendance', header: 'Attendance_Score', weightSetting: 'SET004', defaultWeight: 0.15 },
  { key: 'Collaboration', header: 'Collaboration_Score', weightSetting: 'SET005', defaultWeight: 0.10 },
  { key: 'Communication', header: 'Communication_Score', weightSetting: 'SET006', defaultWeight: 0.10 }
];

/* ------------------------------------------------------------------ */
/* Menu entry points                                                   */
/* ------------------------------------------------------------------ */

function promptCalculateKpi() {
  var ui = SpreadsheetApp.getUi();
  try {
    var data = readTable_('Evaluation_Periods');
    if (!data.rows.length) {
      ui.alert('Team KPI', 'No evaluation periods yet. Add one in Evaluation_Periods first.', ui.ButtonSet.OK);
      return;
    }
    var c = indexHeaders_(data.headers);
    var list = data.rows.map(function (r) {
      return value_(r, c.Period_ID) + ' | ' + (value_(r, c.Evaluation_Type) || value_(r, c.Period_Name)) +
        ' | ' + value_(r, c.Start_Date) + ' to ' + value_(r, c.End_Date);
    }).join('\n');

    var res = ui.prompt('Calculate KPI',
      'Available periods:\n' + list + '\n\nEnter the Period_ID to calculate:',
      ui.ButtonSet.OK_CANCEL);
    if (res.getSelectedButton() !== ui.Button.OK) return;

    var summary = calculateKpiForPeriod(res.getResponseText().trim());
    ui.alert('Team KPI', summary.message, ui.ButtonSet.OK);
  } catch (e) {
    ui.alert('Team KPI', e.message, ui.ButtonSet.OK);
  }
}

function calculateAllPeriods() {
  var ui = SpreadsheetApp.getUi();
  try {
    var periods = readTable_('Evaluation_Periods');
    var idCol = periods.headers.indexOf('Period_ID');
    if (!periods.rows.length) {
      ui.alert('Team KPI', 'No evaluation periods yet.', ui.ButtonSet.OK);
      return;
    }
    var messages = [];
    periods.rows.forEach(function (r) {
      var id = value_(r, idCol);
      if (!id) return;
      try {
        messages.push(calculateKpiForPeriod(id).message);
      } catch (e) {
        messages.push('Period ' + id + ': ' + e.message);
      }
    });
    ui.alert('Team KPI', messages.join('\n\n'), ui.ButtonSet.OK);
  } catch (e) {
    ui.alert('Team KPI', e.message, ui.ButtonSet.OK);
  }
}

/* ------------------------------------------------------------------ */
/* Core calculation                                                    */
/* ------------------------------------------------------------------ */

function calculateKpiForPeriod(periodId) {
  periodId = String(periodId || '').trim();
  var ctx = buildKpiContext_(periodId);
  var written = 0;
  var insufficient = 0;

  ctx.members.forEach(function (m) {
    var calc = computeMemberKpi_(ctx, m.memberId);
    saveKpiResult_(ctx, m.memberId, calc);
    written++;
    if (calc.status === KPI_STATUS_INSUFFICIENT) insufficient++;
  });

  audit_(KPI_TABLE, 'CALCULATE', periodId, '',
    'Period ' + periodId + ': ' + written + ' member result(s) written.', '');

  return {
    periodId: periodId,
    teamId: ctx.teamId,
    members: written,
    insufficient: insufficient,
    message: 'Period ' + periodId + ' (team ' + ctx.teamId + '): ' + written + ' member(s) calculated.\n' +
      'Scored: ' + (written - insufficient) + '. Insufficient Data: ' + insufficient + '.'
  };
}

function buildKpiContext_(periodId) {
  var periods = readTable_('Evaluation_Periods');
  var pc = indexHeaders_(periods.headers);
  var period = null;
  periods.rows.forEach(function (r) {
    if (value_(r, pc.Period_ID) === periodId) period = r;
  });
  if (!period) throw new Error('Period_ID not found: ' + periodId);

  var teamId = value_(period, pc.Team_ID);
  var start = parseDate_(value_(period, pc.Start_Date));
  var end = parseDate_(value_(period, pc.End_Date));
  if (!teamId) throw new Error('Period ' + periodId + ' has no Team_ID.');
  if (!start || !end) throw new Error('Period ' + periodId + ' needs a Start_Date and an End_Date.');

  // Settings as a simple ID -> value map.
  var settings = {};
  var settingsTable = readTable_('Settings');
  var sc = indexHeaders_(settingsTable.headers);
  settingsTable.rows.forEach(function (r) {
    settings[value_(r, sc.Setting_ID)] = value_(r, sc.Setting_Value);
  });

  // Member names.
  var org = readTable_('Organization');
  var oc = indexHeaders_(org.headers);
  var names = {};
  org.rows.forEach(function (r) {
    names[value_(r, oc.Member_ID)] = value_(r, oc.Full_Name);
  });

  // Members of this team (active membership only, listed once).
  var tm = readTable_('Team_Members');
  var tc = indexHeaders_(tm.headers);
  var memberIds = [];
  tm.rows.forEach(function (r) {
    if (value_(r, tc.Team_ID) !== teamId) return;
    if (value_(r, tc.Membership_Status) === 'Inactive') return;
    var id = value_(r, tc.Member_ID);
    if (id && memberIds.indexOf(id) === -1) memberIds.push(id);
  });
  var members = memberIds.map(function (id) {
    return { memberId: id, name: names[id] || id };
  });

  var tasks = readTable_('Tasks');
  var evidence = readTable_('Evidence');
  var meetings = readTable_('Meetings');
  var attendance = readTable_('Attendance');
  var peer = readTable_('Peer_Evaluation');

  return {
    periodId: periodId,
    teamId: teamId,
    start: start,
    end: end,
    settings: settings,
    members: members,
    tasks: tasks,
    evidence: evidence,
    meetings: meetings,
    attendance: attendance,
    peer: peer,
    taskCols: indexHeaders_(tasks.headers),
    evidenceCols: indexHeaders_(evidence.headers),
    meetingCols: indexHeaders_(meetings.headers),
    attendanceCols: indexHeaders_(attendance.headers),
    peerCols: indexHeaders_(peer.headers)
  };
}

function computeMemberKpi_(ctx, memberId) {
  // Weights.
  var weights = {};
  var totalWeight = 0;
  KPI_DIMENSIONS.forEach(function (d) {
    var w = num_(ctx.settings[d.weightSetting], d.defaultWeight);
    if (w < 0) w = 0;
    weights[d.header] = w;
    totalWeight += w;
  });
  if (totalWeight <= 0) throw new Error('KPI weights in Settings must be greater than zero.');

  var defaultTaskWeight = num_(ctx.settings.SET016, 1);
  if (defaultTaskWeight <= 0) defaultTaskWeight = 1;
  var peerMax = num_(ctx.settings.SET020, 5);
  if (peerMax <= 0) peerMax = 5;
  var minCompleteness = num_(ctx.settings.SET017, 0.6);
  var greenMin = num_(ctx.settings.SET007, 85);
  var yellowMin = num_(ctx.settings.SET008, 60);

  // --- 1. Tasks of this member in this team for this period -------------
  var tc = ctx.taskCols;
  var myTasks = ctx.tasks.rows.filter(function (r) {
    if (value_(r, tc.Assigned_Member_ID) !== memberId) return false;
    var taskTeam = value_(r, tc.Team_ID);
    if (taskTeam && taskTeam !== ctx.teamId) return false;
    var status = value_(r, tc.Task_Status);
    if (status === 'Cancelled') return false;
    var assigned = parseDate_(value_(r, tc.Date_Assigned)) ||
      parseDate_(value_(r, tc.Start_Date)) ||
      parseDate_(value_(r, tc.Deadline));
    var completed = parseDate_(value_(r, tc.Completion_Date));
    if (assigned && assigned > ctx.end) return false;                          // not assigned yet in this period
    if (status === 'Completed' && completed && completed < ctx.start) return false; // finished before period
    return true;
  });

  var totalTaskWeight = 0;
  var doneTaskWeight = 0;
  var datedDoneWeight = 0;
  var onTimeWeight = 0;

  myTasks.forEach(function (r) {
    var weight = num_(value_(r, tc.Task_Weight), defaultTaskWeight);
    if (weight <= 0) weight = defaultTaskWeight;
    totalTaskWeight += weight;
    if (value_(r, tc.Task_Status) === 'Completed') {
      doneTaskWeight += weight;
      var completed = parseDate_(value_(r, tc.Completion_Date));
      var deadline = parseDate_(value_(r, tc.Revised_Deadline)) || parseDate_(value_(r, tc.Deadline));
      if (completed && deadline) {
        datedDoneWeight += weight;
        if (completed <= deadline) onTimeWeight += weight;
      }
    }
  });

  var taskCompletion = totalTaskWeight > 0 ? (doneTaskWeight / totalTaskWeight) * 100 : null;
  var timeliness = datedDoneWeight > 0 ? (onTimeWeight / datedDoneWeight) * 100 : null;

  // --- 2. Quality from verified evidence --------------------------------
  var taskIds = {};
  myTasks.forEach(function (r) {
    var id = value_(r, tc.Task_ID);
    if (id) taskIds[id] = true;
  });

  var ec = ctx.evidenceCols;
  var verified = 0;
  var rejected = 0;
  ctx.evidence.rows.forEach(function (r) {
    if (!taskIds[value_(r, ec.Task_ID)]) return;
    var st = value_(r, ec.Verification_Status).toLowerCase();
    if (['verified', 'approved', 'passed', 'accepted', 'valid'].indexOf(st) !== -1) verified++;
    else if (['rejected', 'invalid', 'failed', 'not verified', 'needs revision', 'for revision', 'disapproved'].indexOf(st) !== -1) rejected++;
    // Pending or blank evidence is not counted yet.
  });
  var quality = (verified + rejected) > 0 ? (verified / (verified + rejected)) * 100 : null;

  // --- 3. Attendance from meetings in this period ------------------------
  var mc = ctx.meetingCols;
  var meetingIds = {};
  ctx.meetings.rows.forEach(function (r) {
    var mTeam = value_(r, mc.Team_ID);
    if (mTeam && mTeam !== ctx.teamId) return;
    if (value_(r, mc.Meeting_Status).toLowerCase().indexOf('cancel') !== -1) return;
    var mDate = parseDate_(value_(r, mc.Meeting_Date));
    if (mDate && (mDate < ctx.start || mDate > ctx.end)) return;
    var id = value_(r, mc.Meeting_ID);
    if (id) meetingIds[id] = true;
  });

  var ac = ctx.attendanceCols;
  var present = 0;
  var excused = 0;
  var absent = 0;
  ctx.attendance.rows.forEach(function (r) {
    if (value_(r, ac.Member_ID) !== memberId) return;
    if (!meetingIds[value_(r, ac.Meeting_ID)]) return;
    var st = value_(r, ac.Attendance_Status).toLowerCase();
    if (st === 'present') present++;
    else if (st === 'excused') excused++;
    else if (st === 'absent') absent++;
  });
  var attendanceTotal = present + excused + absent;
  var attendance = attendanceTotal > 0 ? ((present + excused) / attendanceTotal) * 100 : null;

  // --- 4. Collaboration and Communication from peer evaluation -----------
  var pe = ctx.peerCols;
  var collabScores = [];
  var commScores = [];
  ctx.peer.rows.forEach(function (r) {
    if (value_(r, pe.Evaluated_Member_ID) !== memberId) return;
    if (value_(r, pe.Period_ID) !== ctx.periodId) return;
    var raw = num_(value_(r, pe.Score), NaN);
    if (isNaN(raw)) return;
    var score = raw <= peerMax ? (raw / peerMax) * 100 : Math.min(raw, 100);
    var criterion = value_(r, pe.Criterion).toLowerCase();
    if (criterion.indexOf('collab') !== -1) collabScores.push(score);
    else if (criterion.indexOf('communi') !== -1) commScores.push(score);
  });
  var collaboration = average_(collabScores);
  var communication = average_(commScores);

  // --- 5. Combine with weights; missing data is not zero -----------------
  var scores = {
    Task_Completion_Score: taskCompletion,
    Timeliness_Score: timeliness,
    Quality_Score: quality,
    Attendance_Score: attendance,
    Collaboration_Score: collaboration,
    Communication_Score: communication
  };

  var availableWeight = 0;
  var weightedSum = 0;
  var missing = [];
  KPI_DIMENSIONS.forEach(function (d) {
    var s = scores[d.header];
    if (s === null || s === undefined || isNaN(s)) {
      missing.push(d.key);
      return;
    }
    availableWeight += weights[d.header];
    weightedSum += weights[d.header] * Math.max(0, Math.min(100, s));
  });

  var completeness = availableWeight / totalWeight;
  var overall = null;
  var status = KPI_STATUS_INSUFFICIENT;

  if (availableWeight > 0 && completeness >= minCompleteness) {
    overall = round2_(weightedSum / availableWeight);
    if (overall >= greenMin) status = 'Performing Well';
    else if (overall >= yellowMin) status = 'Needs Improvement';
    else status = 'Needs Attention';
  }

  return {
    scores: scores,
    missing: missing,
    completeness: round2_(completeness),
    overall: overall,
    status: status
  };
}

/* ------------------------------------------------------------------ */
/* Save to KPI_Results                                                 */
/* ------------------------------------------------------------------ */

function saveKpiResult_(ctx, memberId, calc) {
  var sheet = getSheet_(KPI_TABLE);
  var headers = getHeaders_(sheet);
  var col = indexHeaders_(headers);
  var lastRow = sheet.getLastRow();

  // Look for an existing row for this team + member + period.
  var existingRow = 0;
  var existingValues = null;
  if (lastRow > 1) {
    var all = sheet.getRange(2, 1, lastRow - 1, headers.length).getValues();
    for (var i = 0; i < all.length; i++) {
      var r = all[i];
      if (String(r[col.Team_ID] || '').trim() === ctx.teamId &&
          String(r[col.Member_ID] || '').trim() === memberId &&
          String(r[col.Period_ID] || '').trim() === ctx.periodId) {
        existingRow = i + 2;
        existingValues = r;
        break;
      }
    }
  }

  var today = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  var updates = {};
  updates.Team_ID = ctx.teamId;
  updates.Member_ID = memberId;
  updates.Period_ID = ctx.periodId;
  KPI_DIMENSIONS.forEach(function (d) {
    var s = calc.scores[d.header];
    updates[d.header] = (s === null || s === undefined || isNaN(s)) ? '' : round2_(s);
  });
  updates.Overall_Score = calc.overall === null ? '' : calc.overall;
  updates.Performance_Status = calc.status;
  updates.Data_Completeness = calc.completeness;
  updates.Calculated_Date = today;

  var note = calc.missing.length
    ? 'Auto-calculated. Missing: ' + calc.missing.join(', ') + '.'
    : 'Auto-calculated. All six dimensions have data.';

  if (existingRow) {
    var rowValues = headers.map(function (h, idx) {
      if (updates[h] !== undefined) return updates[h];
      return existingValues[idx];
    });
    // Keep manual review fields. Set the auto note only when no reviewer is recorded.
    if (col.Follow_Up_Status !== undefined && !String(rowValues[col.Follow_Up_Status] || '').trim()) {
      rowValues[col.Follow_Up_Status] = 'Open';
    }
    if (!String(rowValues[col.Reviewed_By] || '').trim() && col.Review_Notes !== undefined) {
      rowValues[col.Review_Notes] = note;
    }
    sheet.getRange(existingRow, 1, 1, headers.length).setValues([rowValues]);
  } else {
    var newRow = headers.map(function (h) {
      return updates[h] !== undefined ? updates[h] : '';
    });
    newRow[col.KPI_Result_ID] = nextId_(KPI_TABLE, sheet, headers);
    if (col.Follow_Up_Status !== undefined) newRow[col.Follow_Up_Status] = 'Open';
    if (col.Reviewed_By !== undefined) newRow[col.Reviewed_By] = '';
    if (col.Review_Notes !== undefined) newRow[col.Review_Notes] = note;
    sheet.appendRow(newRow);
  }
}

/* ------------------------------------------------------------------ */
/* Small helpers (KPI file)                                            */
/* ------------------------------------------------------------------ */

function indexHeaders_(headers) {
  var map = {};
  headers.forEach(function (h, i) { if (h) map[h] = i; });
  return map;
}

function value_(row, idx) {
  if (idx === undefined || idx === null || idx === -1) return '';
  var v = row[idx];
  return v == null ? '' : String(v).trim();
}

function num_(value, fallback) {
  if (value === '' || value == null) return fallback;
  var n = Number(String(value).replace(/,/g, '').trim());
  return isNaN(n) ? fallback : n;
}

function parseDate_(text) {
  text = String(text || '').trim();
  if (!text) return null;
  var m = /^(\d{4})-(\d{1,2})-(\d{1,2})/.exec(text);
  if (m) return new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
  m = /^(\d{1,2})\/(\d{1,2})\/(\d{4})/.exec(text);
  if (m) return new Date(Number(m[3]), Number(m[1]) - 1, Number(m[2]));
  var d = new Date(text);
  return isNaN(d.getTime()) ? null : d;
}

function average_(list) {
  if (!list || !list.length) return null;
  var sum = 0;
  list.forEach(function (n) { sum += n; });
  return sum / list.length;
}

function round2_(n) {
  return Math.round(n * 100) / 100;
}
