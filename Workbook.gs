/**
 * Team KPI — Workbook streamlining.
 *
 * Menu: Team KPI > Simplify workbook layout
 *       Team KPI > Show all hidden tabs
 *
 * What "Simplify workbook layout" does (asks for confirmation first):
 *   1. Merges Positions, Roles and Access_Roles into one Lookups tab.
 *      Old rows are copied, then the three source tabs are removed.
 *      Dropdown lists are rebuilt from Lookups.
 *   2. Removes the Reports tab when it has no data (reports are generated).
 *   3. Shows the working tabs, colours them and hides technical tabs.
 *      Hidden tabs stay fully usable through the Manager Panel.
 *   4. "Show all hidden tabs" makes every tab visible again.
 *
 * Record data is never deleted. Only empty or merged lookup tabs are removed.
 */

var VISIBLE_ORDER = [
  'Dashboard', 'Organization', 'Member_Roles',
  'Tasks', 'Evidence'
];

function streamlineWorkbook() {
  var ui = SpreadsheetApp.getUi();
  var ss = SpreadsheetApp.getActiveSpreadsheet();

  var answer = ui.alert('Simplify workbook',
    'This will:\n' +
    '1. Merge Positions, Roles and Access_Roles into one Lookups tab.\n' +
    '2. Remove the Reports tab if it is empty.\n' +
    '3. Colour and order the working tabs.\n' +
    '4. Hide technical tabs. You can show them again with "Show all hidden tabs".\n\n' +
    'No record data is deleted. Continue?',
    ui.ButtonSet.YES_NO);
  if (answer !== ui.Button.YES) return;

  var notes = [];
  try {
    notes.push(mergeLookupTabs_(ss));
  } catch (e) {
    notes.push('Lookup merge failed: ' + e.message);
  }
  try {
    notes.push(removeEmptyReports_(ss));
  } catch (e) {
    notes.push('Reports step failed: ' + e.message);
  }
  try {
    notes.push(tidyTabs_(ss));
  } catch (e) {
    notes.push('Layout step failed: ' + e.message);
  }

  ui.alert('Team KPI', notes.join('\n'), ui.ButtonSet.OK);
}

function showAllSheets() {
  SpreadsheetApp.getActiveSpreadsheet().getSheets().forEach(function (sheet) {
    sheet.showSheet();
  });
  SpreadsheetApp.getUi().alert('Team KPI', 'All tabs are visible again.', SpreadsheetApp.getUi().ButtonSet.OK);
}

/* ------------------------------------------------------------------ */
/* Steps                                                               */
/* ------------------------------------------------------------------ */

function mergeLookupTabs_(ss) {
  if (ss.getSheetByName('Lookups')) {
    return 'Lookups tab already exists. Nothing merged.';
  }

  var sources = [
    { name: 'Positions', type: 'POSITION' },
    { name: 'Roles', type: 'ROLE' },
    { name: 'Access_Roles', type: 'ACCESS_ROLE' }
  ];

  var rows = [['Lookup_ID', 'Lookup_Type', 'Lookup_Name', 'Lookup_Description', 'Status']];
  var found = [];

  sources.forEach(function (src) {
    var sheet = ss.getSheetByName(src.name);
    if (!sheet) return;
    found.push(src.name);
    var data = readTable_(src.name);
    var c = indexHeaders_(data.headers);
    data.rows.forEach(function (r) {
      var name = value_(r, c.Position_Name) || value_(r, c.Role_Name) || value_(r, c.Access_Role_Name);
      var desc = value_(r, c.Description);
      if (src.type === 'ACCESS_ROLE') desc = value_(r, c.Permission_Scope) || desc;
      rows.push([value_(r, 0), src.type, name, desc, value_(r, c.Status)]);
    });
  });

  if (!found.length) return 'No lookup tabs to merge.';

  var sheet = ss.insertSheet('Lookups', 1);
  sheet.getRange(1, 1, rows.length, rows[0].length).setValues(rows);
  sheet.getRange(1, 1, 1, rows[0].length)
    .setFontWeight('bold')
    .setBackground('#1f1f1f')
    .setFontColor('#d4af37');
  sheet.setFrozenRows(1);

  rewireLookupValidation_(ss);

  found.forEach(function (name) {
    var s = ss.getSheetByName(name);
    if (s) ss.deleteSheet(s);
  });

  return 'Merged ' + found.join(', ') + ' into Lookups.';
}

function rewireLookupValidation_(ss) {
  var data = readTable_('Lookups');
  var c = indexHeaders_(data.headers);
  var byType = { POSITION: [], ROLE: [], ACCESS_ROLE: [] };
  data.rows.forEach(function (r) {
    var type = value_(r, c.Lookup_Type);
    // Inactive lookups stay out of the dropdowns.
    if (String(value_(r, c.Status)).toLowerCase() === 'inactive') return;
    if (byType[type]) byType[type].push(value_(r, c.Lookup_ID));
  });

  var targets = [
    ['Organization', 'Position_ID', 'POSITION'],
    ['Organization', 'Access_Role_ID', 'ACCESS_ROLE'],
    ['Member_Roles', 'Role_ID', 'ROLE'],
    ['Role_Task_Library', 'Role_ID', 'ROLE'],
    ['Tasks', 'Role_ID', 'ROLE']
  ];

  targets.forEach(function (t) {
    var sheet = ss.getSheetByName(t[0]);
    if (!sheet) return;
    var table = readTable_(t[0]);
    var col = table.headers.indexOf(t[1]);
    if (col === -1) return;
    var list = byType[t[2]];
    if (!list || !list.length) return;
    var rule = SpreadsheetApp.newDataValidation()
      .requireValueInList(list, true)
      .setAllowInvalid(true)
      .build();
    var rows = Math.max(sheet.getMaxRows() - 1, 1);
    sheet.getRange(2, col + 1, rows, 1).setDataValidation(rule);
  });
}

function removeEmptyReports_(ss) {
  var sheet = ss.getSheetByName('Reports');
  if (!sheet) return 'Reports tab already removed.';
  if (sheet.getLastRow() > 1) return 'Reports has data. The tab was kept.';
  ss.deleteSheet(sheet);
  return 'Removed the empty Reports tab.';
}

function tidyTabs_(ss) {
  var order = 0;

  VISIBLE_ORDER.forEach(function (name) {
    var sheet = ss.getSheetByName(name);
    if (!sheet) return;
    sheet.showSheet();
    if (name === 'Dashboard') sheet.setTabColor('#1f1f1f');
    else if (name === 'KPI_Results') sheet.setTabColor('#2f6f4f');
    else sheet.setTabColor('#c9a227');
    if (sheet.getFrozenRows() === 0) sheet.setFrozenRows(1);
    sheet.setIndex(++order);
  });

  var hiddenCount = 0;
  ss.getSheets().forEach(function (sheet) {
    var name = sheet.getName();
    if (VISIBLE_ORDER.indexOf(name) !== -1) return;
    sheet.setTabColor('#9ca3af');
    sheet.hideSheet();
    sheet.setIndex(++order);
    hiddenCount++;
  });

  return 'Layout updated: ' + (ss.getSheets().filter(function (s) {
    return VISIBLE_ORDER.indexOf(s.getName()) !== -1;
  }).length) + ' visible tabs, ' + hiddenCount + ' hidden tabs.';
}
