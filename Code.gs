/**
 * Team KPI — Apps Script backend.
 *
 * Setup:
 *   1. Open the Team KPI spreadsheet.
 *   2. Extensions > Apps Script.
 *   3. Paste this file into Code.gs (or add it as a new .gs file).
 *   4. Add an HTML file named "Panel" and paste Panel.html into it.
 *   5. Save, then reload the spreadsheet. A "Team KPI" menu appears.
 *
 * Menu features:
 *   - Manager panel: list, add, edit and delete records in every table.
 *   - Auto ID generation per table (for example TSK001, MTG001).
 *   - Audit log entries for every create, update and delete.
 *   - Task role-eligibility check (Settings SET018 Strict Role Eligibility).
 *   - Dropdown suggestions taken from Settings (SET010 to SET015).
 *   - Workbook validation (duplicate IDs, broken references, ineligible tasks).
 */

var APP_TITLE = 'Team KPI';
var DASHBOARD_SHEET = 'Dashboard';
var AUDIT_SHEET = 'Audit_Log';

// Display columns filled by formulas. The panel shows them as read only.
var READONLY_HEADERS = {
  Organization: ['Position', 'Access'],
  Member_Roles: ['Member', 'Role'],
  Tasks: ['Assigned Member', 'Role', 'Department'],
  Evidence: ['Task', 'Member', 'Verified By'],
  KPI_Results: [
    'Task_Completion_Score', 'Timeliness_Score', 'Quality_Score', 'Attendance_Score',
    'Collaboration_Score', 'Communication_Score', 'Overall_Score', 'Performance_Status',
    'Data_Completeness', 'Calculated_Date'
  ]
};

var MEMBER_REF_HEADERS = [
  'Member_ID', 'Assigned_Member_ID', 'Team_Leader_ID',
  'Evaluator_Member_ID', 'Evaluated_Member_ID', 'Verified_By', 'User_Member_ID',
  'Follow_Up_Owner'
];

var LOOKUP_REF_TYPES = {
  Role_ID: 'ROLE',
  Position_ID: 'POSITION',
  Access_Role_ID: 'ACCESS_ROLE'
};

var SIMPLE_REF_HEADERS = {
  Team_ID: { sheet: 'Teams', value: 'Team_ID', label: 'Team_Name' },
  Project_ID: { sheet: 'Projects', value: 'Project_ID', label: 'Project_Name' },
  Period_ID: { sheet: 'Evaluation_Periods', value: 'Period_ID', label: 'Period_Name' },
  Task_ID: { sheet: 'Tasks', value: 'Task_ID', label: 'Task_Title' },
  Meeting_ID: { sheet: 'Meetings', value: 'Meeting_ID', label: 'Meeting_Title' },
  Milestone_ID: { sheet: 'Milestones', value: 'Milestone_ID', label: 'Milestone_Name' }
};

var ID_PREFIX = {
  Projects: 'PRJ',
  Teams: 'T',
  Organization: 'M',
  Positions: 'POS',
  Access_Roles: 'ACCESS',
  Roles: 'ROLE',
  Member_Roles: 'MR',
  Team_Members: 'TM',
  Role_Task_Library: 'TPL',
  Milestones: 'MS',
  Deliverables: 'DEL',
  Tasks: 'TSK',
  Progress: 'PRG',
  Evidence: 'EV',
  Meetings: 'MTG',
  Attendance: 'ATT',
  Evaluation_Periods: 'PER',
  Peer_Evaluation: 'PE',
  KPI_Results: 'KPI',
  Reports: 'RPT',
  Settings: 'SET',
  Audit_Log: 'LOG'
};

/* ------------------------------------------------------------------ */
/* Menu                                                                */
/* ------------------------------------------------------------------ */

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Team KPI')
    .addItem('Open manager panel', 'showPanel')
    .addItem('Go to Dashboard', 'showDashboard')
    .addSeparator()
    .addItem('Calculate KPI for a period', 'promptCalculateKpi')
    .addItem('Calculate KPI for all periods', 'calculateAllPeriods')
    .addSeparator()
    .addItem('Simplify workbook layout', 'streamlineWorkbook')
    .addItem('Show all hidden tabs', 'showAllSheets')
    .addSeparator()
    .addItem('Validate workbook', 'validateWorkbook')
    .addItem('About Team KPI', 'showAbout')
    .addToUi();
}

function showPanel() {
  var html = HtmlService.createHtmlOutputFromFile('Panel')
    .setTitle(APP_TITLE + ' — Manager Panel')
    .setWidth(420);
  SpreadsheetApp.getUi().showSidebar(html);
}

function showDashboard() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(DASHBOARD_SHEET);
  if (sheet) sheet.activate();
}

function showAbout() {
  SpreadsheetApp.getUi().alert(
    APP_TITLE + '\n\n' +
    'Use the manager panel to add, edit and delete records in every table.\n' +
    'All changes are written to the Audit_Log sheet.\n\n' +
    'Tasks follow the role eligibility rule in Settings (SET018).'
  );
}

// Web app entry point. Deploy this script as a web app to get a URL
// that can be used in a Dashboard hyperlink button.
function doGet(e) {
  return HtmlService.createHtmlOutputFromFile('Panel')
    .setTitle(APP_TITLE + ' — Manager Panel')
    .setWidth(420);
}

/* ------------------------------------------------------------------ */
/* Data access                                                         */
/* ------------------------------------------------------------------ */

function getTableNames_() {
  return SpreadsheetApp.getActiveSpreadsheet()
    .getSheets()
    .filter(function (s) { return s.getName() !== DASHBOARD_SHEET && s.getName() !== 'Dashboard_Data'; })
    .map(function (s) { return s.getName(); });
}

function getTableData(name) {
  if (name === DASHBOARD_SHEET) {
    throw new Error('The Dashboard is read only.');
  }
  var sheet = getSheet_(name);
  var headers = getHeaders_(sheet);
  var lastRow = getLastDataRow_(sheet);
  var rows = [];

  if (lastRow > 1) {
    var values = sheet.getRange(2, 1, lastRow - 1, headers.length).getValues();
    for (var i = 0; i < values.length; i++) {
      var row = values[i].map(toText_);
      var hasData = row.some(function (v) { return v !== ''; });
      if (hasData) {
        rows.push({ rowNumber: i + 2, values: row });
      }
    }
  }

  return {
    name: name,
    headers: headers,
    fields: buildFields_(name, headers),
    rows: rows
  };
}

function getInitialState() {
  var sheet = SpreadsheetApp.getActiveSheet();
  var tables = getTableNames_();
  var active = sheet.getName();
  var table = tables.indexOf(active) !== -1 ? active : 'Tasks';
  var row = sheet.getActiveRange() ? sheet.getActiveRange().getRow() : 0;
  return {
    tables: tables, table: table, row: row,
    memberNames: nameMap_('Organization', 'Member_ID', 'Full_Name'),
    periodNames: nameMap_('Evaluation_Periods', 'Period_ID', 'Period_Name')
  };
}

function nameMap_(tableName, idHeader, labelHeader) {
  var map = {};
  try {
    var data = readTable_(tableName);
    var idCol = data.headers.indexOf(idHeader);
    var labelCol = data.headers.indexOf(labelHeader);
    if (idCol === -1 || labelCol === -1) return map;
    data.rows.forEach(function (r) {
      if (r[idCol]) map[r[idCol]] = r[labelCol] || r[idCol];
    });
  } catch (e) { /* source table not available */ }
  return map;
}

function addRecord(name, input) {
  assertEditable_(name);
  if (name === 'KPI_Results') {
    throw new Error('KPI Results are created by Calculate KPI. Edit the follow-up fields only.');
  }
  var sheet = getSheet_(name);
  var headers = getHeaders_(sheet);
  var values = normalizeInput_(headers, input);
  values[0] = nextId_(name, sheet, headers, name === 'Lookups' ? values[1] : '');
  checkTaskEligibility_(name, headers, values);

  // Write only editable cells so display formulas stay intact.
  var targetRow = getLastDataRow_(sheet) + 1;
  sheet.getRange(targetRow, 1).setValue(fromText_(values[0]));
  for (var i = 1; i < headers.length; i++) {
    if (isReadonlyHeader_(name, headers[i])) continue;
    sheet.getRange(targetRow, i + 1).setValue(fromText_(values[i]));
  }

  audit_(name, 'CREATE', values[0], '', JSON.stringify(recordObject_(headers, values)), '');
  return getTableData(name);
}

function updateRecord(name, rowNumber, input) {
  assertEditable_(name);
  var sheet = getSheet_(name);
  var headers = getHeaders_(sheet);
  var range = sheet.getRange(rowNumber, 1, 1, headers.length);
  var previous = range.getValues()[0].map(toText_);
  input = input || {};

  // Keep the primary key and every display formula column unchanged.
  var values = headers.map(function (h, i) {
    if (i === 0) return previous[0];
    if (isReadonlyHeader_(name, h)) return previous[i];
    if (input[h] === undefined) return previous[i];
    return String(input[h] == null ? '' : input[h]).trim();
  });
  checkTaskEligibility_(name, headers, values);

  for (var j = 1; j < headers.length; j++) {
    if (isReadonlyHeader_(name, headers[j])) continue;
    if (input[headers[j]] === undefined) continue;
    sheet.getRange(rowNumber, j + 1).setValue(fromText_(values[j]));
  }

  audit_(name, 'UPDATE', previous[0], JSON.stringify(recordObject_(headers, previous)), JSON.stringify(recordObject_(headers, values)), '');
  return getTableData(name);
}

function deleteRecord(name, rowNumber) {
  assertEditable_(name);
  if (name === AUDIT_SHEET) {
    throw new Error('Audit log records cannot be deleted.');
  }
  var sheet = getSheet_(name);
  var headers = getHeaders_(sheet);
  var previous = sheet.getRange(rowNumber, 1, 1, headers.length).getValues()[0].map(toText_);
  if (previous.every(function (v) { return v === ''; })) {
    throw new Error('The selected row is empty.');
  }

  sheet.deleteRow(rowNumber);
  audit_(name, 'DELETE', previous[0], JSON.stringify(recordObject_(headers, previous)), '', '');
  return getTableData(name);
}

/* ------------------------------------------------------------------ */
/* Validation                                                          */
/* ------------------------------------------------------------------ */

function checkTaskEligibility_(name, headers, values) {
  if (name !== 'Tasks') return;
  var strict = getSetting_('SET018');
  if (String(strict).toUpperCase() !== 'TRUE') return;

  var roleCol = headers.indexOf('Role_ID');
  var memberCol = headers.indexOf('Assigned_Member_ID');
  if (roleCol === -1 || memberCol === -1) return;

  var roleId = values[roleCol];
  var memberId = values[memberCol];
  if (!roleId || !memberId) return;

  var roles = readTable_('Member_Roles');
  var memberColIdx = roles.headers.indexOf('Member_ID');
  var roleColIdx = roles.headers.indexOf('Role_ID');
  var statusColIdx = roles.headers.indexOf('Status');

  var ok = roles.rows.some(function (r) {
    return r[memberColIdx] === memberId &&
      r[roleColIdx] === roleId &&
      (!statusColIdx || r[statusColIdx] !== 'Inactive');
  });

  if (!ok) {
    throw new Error(
      'Role eligibility failed: ' + memberId + ' does not have active role ' + roleId +
      ' in Member_Roles. Assign the role first or choose an eligible member.'
    );
  }
}

function validateWorkbook() {
  var report = [];
  var tables = getTableNames_();
  var sheet = SpreadsheetApp.getActiveSpreadsheet();

  // 1. Duplicate primary keys.
  tables.forEach(function (name) {
    var data = readTable_(name);
    var seen = {};
    data.rows.forEach(function (row) {
      var id = row[0];
      if (!id) return;
      if (seen[id]) {
        report.push('Duplicate ID ' + id + ' in ' + name);
      }
      seen[id] = true;
    });
  });

  // 2. Broken foreign-key references.
  var fkChecks = [
    ['Organization', 'Position_ID', 'Positions'],
    ['Organization', 'Access_Role_ID', 'Access_Roles'],
    ['Member_Roles', 'Member_ID', 'Organization'],
    ['Member_Roles', 'Role_ID', 'Roles'],
    ['Team_Members', 'Team_ID', 'Teams'],
    ['Team_Members', 'Member_ID', 'Organization'],
    ['Teams', 'Project_ID', 'Projects'],
    ['Tasks', 'Team_ID', 'Teams'],
    ['Tasks', 'Role_ID', 'Roles'],
    ['Tasks', 'Assigned_Member_ID', 'Organization'],
    ['Progress', 'Task_ID', 'Tasks'],
    ['Progress', 'Member_ID', 'Organization'],
    ['Evidence', 'Task_ID', 'Tasks'],
    ['Meetings', 'Team_ID', 'Teams'],
    ['Attendance', 'Meeting_ID', 'Meetings'],
    ['Attendance', 'Member_ID', 'Organization'],
    ['Deliverables', 'Team_ID', 'Teams'],
    ['Milestones', 'Team_ID', 'Teams'],
    ['Evaluation_Periods', 'Team_ID', 'Teams'],
    ['Peer_Evaluation', 'Period_ID', 'Evaluation_Periods'],
    ['Peer_Evaluation', 'Evaluator_Member_ID', 'Organization'],
    ['Peer_Evaluation', 'Evaluated_Member_ID', 'Organization'],
    ['KPI_Results', 'Member_ID', 'Organization'],
    ['KPI_Results', 'Period_ID', 'Evaluation_Periods']
  ];

  var ids = {};
  tables.forEach(function (name) {
    ids[name] = readTable_(name).rows.reduce(function (acc, row) {
      if (row[0]) acc[row[0]] = true;
      return acc;
    }, {});
  });

  // After streamlineWorkbook(), Positions, Roles and Access_Roles live in Lookups.
  if (sheet.getSheetByName('Lookups')) {
    var lk = readTable_('Lookups');
    var lkTypeCol = lk.headers.indexOf('Lookup_Type');
    ids.Positions = {};
    ids.Roles = {};
    ids.Access_Roles = {};
    lk.rows.forEach(function (row) {
      var type = lkTypeCol === -1 ? '' : row[lkTypeCol];
      var target = type === 'POSITION' ? 'Positions' : (type === 'ROLE' ? 'Roles' : (type === 'ACCESS_ROLE' ? 'Access_Roles' : ''));
      if (target) ids[target][row[0]] = true;
    });
  }

  fkChecks.forEach(function (check) {
    if (!ids[check[2]]) return;
    var data;
    try { data = readTable_(check[0]); } catch (e) { return; }
    var col = data.headers.indexOf(check[1]);
    if (col === -1) return;
    data.rows.forEach(function (row) {
      var ref = row[col];
      if (ref && !ids[check[2]][ref]) {
        report.push(check[0] + ' row ' + (data.rows.indexOf(row) + 2) + ': ' + check[1] + ' "' + ref + '" is not in ' + check[2]);
      }
    });
  });

  // 3. Tasks that break the strict role eligibility rule.
  var strict = String(getSetting_('SET018')).toUpperCase() === 'TRUE';
  if (strict) {
    try {
      var tasks = readTable_('Tasks');
      var roleCol = tasks.headers.indexOf('Role_ID');
      var memberCol = tasks.headers.indexOf('Assigned_Member_ID');
      if (roleCol !== -1 && memberCol !== -1) {
        tasks.rows.forEach(function (row) {
          if (!row[roleCol] || !row[memberCol]) return;
          try {
            checkTaskEligibility_('Tasks', tasks.headers, row);
          } catch (e) {
            report.push('Tasks ' + row[0] + ': ' + e.message);
          }
        });
      }
    } catch (e) { /* Tasks sheet not readable */ }
  }

  var ui = SpreadsheetApp.getUi();
  if (!report.length) {
    ui.alert(APP_TITLE, 'Validation passed. No duplicate IDs, broken references, or ineligible tasks found.', ui.ButtonSet.OK);
  } else {
    var text = report.slice(0, 25).join('\n');
    if (report.length > 25) text += '\n... and ' + (report.length - 25) + ' more.';
    ui.alert(APP_TITLE + ' — Validation found ' + report.length + ' issue(s)', text, ui.ButtonSet.OK);
  }
}

/* ------------------------------------------------------------------ */
/* Helpers                                                             */
/* ------------------------------------------------------------------ */

function getSheet_(name) {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
  if (!sheet) throw new Error('Sheet not found: ' + name);
  return sheet;
}

function assertEditable_(name) {
  if (name === DASHBOARD_SHEET) throw new Error('The Dashboard is read only.');
  getSheet_(name);
}

function getHeaders_(sheet) {
  var lastCol = Math.max(sheet.getLastColumn(), 1);
  var headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(function (h) {
    return String(h).trim();
  });
  while (headers.length && headers[headers.length - 1] === '') headers.pop();
  return headers;
}

function getLastDataRow_(sheet) {
  var max = sheet.getMaxRows();
  var ids = sheet.getRange(1, 1, max, 1).getValues();
  for (var i = max - 1; i >= 1; i--) {
    if (String(ids[i][0]).trim() !== '') return i + 1;
  }
  return 1;
}

function isReadonlyHeader_(tableName, header) {
  var list = READONLY_HEADERS[tableName] || [];
  return list.indexOf(header) !== -1;
}

function readTable_(name) {
  var sheet = getSheet_(name);
  var headers = getHeaders_(sheet);
  var lastRow = getLastDataRow_(sheet);
  var rows = [];
  if (lastRow > 1) {
    sheet.getRange(2, 1, lastRow - 1, headers.length).getValues().forEach(function (r) {
      var row = r.map(toText_);
      if (row.some(function (v) { return v !== ''; })) rows.push(row);
    });
  }
  return { headers: headers, rows: rows };
}

function getReferenceOptions_(tableName, headers) {
  var result = {};
  var cache = {};
  headers.forEach(function (h) {
    if (!h || isReadonlyHeader_(tableName, h)) return;
    var list = buildReferenceList_(h, cache);
    if (list && list.length) result[h] = list;
  });
  return result;
}

function buildReferenceList_(header, cache) {
  if (MEMBER_REF_HEADERS.indexOf(header) !== -1) {
    return readReferenceList_('Organization', 'Member_ID', 'Full_Name', '', '', cache);
  }
  if (LOOKUP_REF_TYPES[header]) {
    return readLookupReferenceList_(LOOKUP_REF_TYPES[header], cache);
  }
  var spec = SIMPLE_REF_HEADERS[header];
  if (spec) return readReferenceList_(spec.sheet, spec.value, spec.label, '', '', cache);
  return null;
}

function readLookupReferenceList_(type, cache) {
  // Same rule as the sheet dropdowns: only active lookups are offered.
  var key = 'Lookups|' + type + '|Active';
  if (cache[key]) return cache[key];
  var list = [];
  try {
    var data = readTable_('Lookups');
    var idCol = data.headers.indexOf('Lookup_ID');
    var nameCol = data.headers.indexOf('Lookup_Name');
    var typeCol = data.headers.indexOf('Lookup_Type');
    var statusCol = data.headers.indexOf('Status');
    if (idCol === -1) { cache[key] = list; return list; }
    data.rows.forEach(function (row) {
      var id = row[idCol] || '';
      if (!id) return;
      if (typeCol !== -1 && row[typeCol] !== type) return;
      if (statusCol !== -1 && String(row[statusCol]).toLowerCase() === 'inactive') return;
      list.push({ value: id, label: (nameCol !== -1 && row[nameCol]) ? row[nameCol] : id });
    });
  } catch (e) { /* source table not available */ }
  cache[key] = list;
  return list;
}

function readReferenceList_(name, valueHeader, labelHeader, filterHeader, filterValue, cache) {
  var key = name + '|' + filterValue;
  if (cache[key]) return cache[key];
  var list = [];
  try {
    var data = readTable_(name);
    var vi = data.headers.indexOf(valueHeader);
    var li = data.headers.indexOf(labelHeader);
    var fi = filterHeader ? data.headers.indexOf(filterHeader) : -1;
    if (vi === -1) { cache[key] = list; return list; }
    data.rows.forEach(function (row) {
      var value = row[vi] || '';
      if (!value) return;
      if (fi !== -1 && filterValue && row[fi] !== filterValue) return;
      var label = (li !== -1 && row[li]) ? row[li] : value;
      list.push({ value: value, label: label });
    });
  } catch (e) { /* source table not available */ }
  cache[key] = list;
  return list;
}

function buildFields_(tableName, headers) {
  var lists = getSettingLists_();
  var refs = getReferenceOptions_(tableName, headers);
  var options = {
    Task_Status: lists.SET010,
    Priority: lists.SET011,
    Default_Priority: lists.SET011,
    Attendance_Status: lists.SET012,
    Punctuality_Status: lists.SET013,
    Evaluation_Type: lists.SET014,
    Member_Status: lists.SET015,
    Membership_Status: lists.SET015,
    Period_Status: ['Planned', 'Open', 'Closed'],
    Follow_Up_Status: ['Open', 'In progress', 'Done'],
    Verification_Status: ['Pending', 'Verified', 'Needs Revision', 'Rejected'],
    Progress_Status: ['Not Started', 'In Progress', 'Blocked', 'Submitted', 'Completed'],
    Project_Status: ['Planned', 'Active', 'Completed', 'On Hold', 'Cancelled'],
    Team_Status: ['Active', 'Inactive', 'Completed'],
    Milestone_Status: ['Not Started', 'In Progress', 'Completed', 'Delayed', 'Cancelled'],
    Deliverable_Status: ['Not Started', 'In Progress', 'Submitted', 'Completed', 'Cancelled'],
    Meeting_Status: ['Scheduled', 'Completed', 'Cancelled'],
    Status: ['Active', 'Inactive'],
    Lookup_Type: ['POSITION', 'ROLE', 'ACCESS_ROLE'],
    Department: [
      'Research and Data department',
      'Developer/Programmer department',
      'Quality Assurance department',
      'Management department',
      'Administration department'
    ]
  };
  return headers.map(function (h, i) {
    return {
      name: h,
      options: options[h] || null,
      refOptions: refs[h] || null,
      readonly: i === 0 || isReadonlyHeader_(tableName, h)
    };
  });
}

function getSetting_(id) {
  var data = readTable_('Settings');
  var idCol = data.headers.indexOf('Setting_ID');
  var valCol = data.headers.indexOf('Setting_Value');
  for (var i = 0; i < data.rows.length; i++) {
    if (data.rows[i][idCol] === id) return data.rows[i][valCol];
  }
  return '';
}

function getSettingLists_() {
  var result = {};
  try {
    var data = readTable_('Settings');
    var idCol = data.headers.indexOf('Setting_ID');
    var valCol = data.headers.indexOf('Setting_Value');
    var typeCol = data.headers.indexOf('Data_Type');
    data.rows.forEach(function (row) {
      if (typeCol !== -1 && row[typeCol] === 'List') {
        result[row[idCol]] = row[valCol].split(',').map(function (s) { return s.trim(); }).filter(function (s) { return s; });
      }
    });
  } catch (e) { /* Settings not available */ }
  return result;
}

function normalizeInput_(headers, input) {
  input = input || {};
  return headers.map(function (h) {
    var v = input[h];
    return v == null ? '' : String(v).trim();
  });
}

function recordObject_(headers, values) {
  var obj = {};
  headers.forEach(function (h, i) { if (h) obj[h] = values[i] || ''; });
  return obj;
}

function nextId_(name, sheet, headers, typeValue) {
  var prefix = ID_PREFIX[name] ||
    String(headers[0] || 'REC').replace(/[^A-Za-z]/g, '').slice(0, 3).toUpperCase() || 'REC';
  if (name === 'Lookups') {
    // Use the same ID pattern per lookup type: POS###, ROLE###, ACCESS###.
    prefix = typeValue === 'ROLE' ? 'ROLE' : (typeValue === 'ACCESS_ROLE' ? 'ACCESS' : 'POS');
  }
  var lastRow = getLastDataRow_(sheet);
  var max = 0;
  if (lastRow > 1) {
    var col = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
    var re = new RegExp('^' + prefix + '(\\d+)$');
    col.forEach(function (r) {
      var m = re.exec(String(r[0]).trim());
      if (m) max = Math.max(max, parseInt(m[1], 10));
    });
  }
  var next = String(max + 1);
  while (next.length < 3) next = '0' + next;
  return prefix + next;
}

function audit_(recordType, action, recordId, previousValue, newValue, reason) {
  if (recordType === AUDIT_SHEET) return;
  try {
    var sheet = getSheet_(AUDIT_SHEET);
    var headers = getHeaders_(sheet);
    var row = headers.map(function () { return ''; });
    var idx = {};
    headers.forEach(function (h, i) { idx[h] = i; });

    var stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');
    set_(row, idx, 'Log_ID', nextId_(AUDIT_SHEET, sheet, headers));
    set_(row, idx, 'User_Member_ID', '');
    set_(row, idx, 'Action_Type', action);
    set_(row, idx, 'Record_Type', recordType);
    set_(row, idx, 'Record_ID', recordId);
    set_(row, idx, 'Action_Timestamp', stamp);
    set_(row, idx, 'Previous_Value', truncate_(previousValue, 45000));
    set_(row, idx, 'New_Value', truncate_(newValue, 45000));
    set_(row, idx, 'Reason_or_Notes', reason || '');
    sheet.appendRow(row);
  } catch (e) {
    // Never block a record change because the audit write failed.
  }
}

function set_(row, idx, header, value) {
  if (idx[header] !== undefined) row[idx[header]] = value;
}

function truncate_(text, max) {
  text = text || '';
  return text.length > max ? text.slice(0, max) : text;
}

function toText_(value) {
  if (value instanceof Date) {
    return Utilities.formatDate(value, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }
  return value == null ? '' : String(value);
}

function fromText_(value) {
  return value;
}
