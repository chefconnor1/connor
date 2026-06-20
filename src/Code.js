const CONFIG = {
  sheets: {
    dashboard: 'Dashboard',
    goals: 'Goals',
    milestones: 'Milestones',
    weeklyCheckins: 'Weekly Check-ins',
    dailyActions: 'Daily Actions',
  },
  statuses: ['Not started', 'On track', 'At risk', 'Blocked', 'Complete'],
  priorities: ['High', 'Medium', 'Low'],
  confidenceScores: ['1', '2', '3', '4', '5'],
};

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Goal Setting')
    .addItem('Build / refresh workbook', 'setupGoalSettingWorkbook')
    .addSeparator()
    .addItem('Add weekly check-in row', 'addWeeklyCheckinRow')
    .addToUi();
}

function setupGoalSettingWorkbook() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  buildGoalSettingWorkbook_(spreadsheet);
  SpreadsheetApp.getUi().alert('Goal-setting workbook is ready.');
}

function setupGoalSettingWorkbookById(spreadsheetId) {
  if (!spreadsheetId) {
    throw new Error('A spreadsheet ID is required.');
  }

  const spreadsheet = SpreadsheetApp.openById(spreadsheetId);
  buildGoalSettingWorkbook_(spreadsheet);
  return `Goal-setting workbook is ready: ${spreadsheet.getName()}`;
}

function buildGoalSettingWorkbook_(spreadsheet) {
  buildGoalsSheet_(spreadsheet);
  buildMilestonesSheet_(spreadsheet);
  buildWeeklyCheckinsSheet_(spreadsheet);
  buildDailyActionsSheet_(spreadsheet);
  buildDashboardSheet_(spreadsheet);

  spreadsheet.setActiveSheet(spreadsheet.getSheetByName(CONFIG.sheets.dashboard));
}

function addWeeklyCheckinRow() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = getOrCreateSheet_(spreadsheet, CONFIG.sheets.weeklyCheckins);

  if (sheet.getLastRow() === 0) {
    buildWeeklyCheckinsSheet_(spreadsheet);
  }

  const nextRow = Math.max(sheet.getLastRow() + 1, 2);
  sheet.getRange(nextRow, 1, 1, 7).setValues([[
    new Date(),
    '',
    '',
    '',
    '',
    '',
    '',
  ]]);
  sheet.getRange(nextRow, 1).setNumberFormat('mmm d, yyyy');
  sheet.getRange(nextRow, 6).setDataValidation(createDropdown_(CONFIG.confidenceScores));
  sheet.getRange(nextRow, 1, 1, 7).setBorder(true, true, true, true, true, true, '#d9ead3', SpreadsheetApp.BorderStyle.SOLID);
}

function buildDashboardSheet_(spreadsheet) {
  const sheet = resetSheet_(spreadsheet, CONFIG.sheets.dashboard);

  sheet.getRange('A1:F1').merge().setValue('Goal Setting Dashboard');
  sheet.getRange('A1')
    .setFontSize(20)
    .setFontWeight('bold')
    .setFontColor('#ffffff')
    .setBackground('#274e13')
    .setHorizontalAlignment('center');

  const summaryRows = [
    ['Planning period', '=TEXT(TODAY(),"mmmm yyyy")', '', 'Focus question', 'What would make this period successful?', ''],
    ['Active goals', '=COUNTIF(Goals!F2:F,"<>Complete")', '', 'Review cadence', 'Weekly', ''],
    ['Completed goals', '=COUNTIF(Goals!F2:F,"Complete")', '', 'Next review', '=TODAY()+7-WEEKDAY(TODAY(),2)', ''],
    ['Average progress', '=IFERROR(AVERAGE(Goals!G2:G),0)', '', 'Top priority', '=IFERROR(INDEX(FILTER(Goals!B2:B,Goals!A2:A="Career"),1),"Choose one goal")', ''],
  ];
  sheet.getRange(3, 1, summaryRows.length, summaryRows[0].length).setValues(summaryRows);
  sheet.getRange('B6').setNumberFormat('0%');
  sheet.getRange('E5').setNumberFormat('mmm d, yyyy');

  sheet.getRange(9, 1, 1, 6).setValues([['Area', 'Goal', 'Status', 'Progress', 'Next action', 'Target date']]);
  sheet.getRange('A10').setFormula('=IFERROR(FILTER({Goals!A2:A,Goals!B2:B,Goals!F2:F,Goals!G2:G,Goals!H2:H,Goals!E2:E},Goals!B2:B<>""),"Add goals on the Goals tab")');

  sheet.getRange('A3:F6').setBorder(true, true, true, true, true, true, '#b6d7a8', SpreadsheetApp.BorderStyle.SOLID);
  sheet.getRange('A3:A6').setFontWeight('bold').setBackground('#d9ead3');
  sheet.getRange('D3:D6').setFontWeight('bold').setBackground('#d9ead3');
  sheet.getRange('A9:F9').setFontWeight('bold').setBackground('#93c47d').setFontColor('#ffffff');
  sheet.getRange('A10:F100').setWrap(true).setVerticalAlignment('top');
  sheet.setFrozenRows(1);
  setColumnWidths_(sheet, [150, 260, 120, 100, 260, 120]);
}

function buildGoalsSheet_(spreadsheet) {
  const sheet = resetSheet_(spreadsheet, CONFIG.sheets.goals);
  const rows = [
    ['Area', 'Goal', 'Why it matters', 'Success metric', 'Target date', 'Status', 'Progress %', 'Next action', 'Owner', 'Notes'],
    ['Career', 'Define one measurable career growth goal', 'Clarifies where to focus effort', 'A concrete outcome is written and tracked weekly', '', 'Not started', 0, 'Write the desired outcome in one sentence', '', ''],
    ['Health', 'Choose a sustainable wellness habit', 'Protects energy for other goals', 'Habit completed at least 4 times per week', '', 'Not started', 0, 'Pick the smallest daily version of the habit', '', ''],
    ['Finance', 'Set a savings or debt-reduction target', 'Creates accountability around money choices', 'Monthly target is met', '', 'Not started', 0, 'Add the current baseline and target number', '', ''],
    ['Relationships', 'Plan one recurring connection ritual', 'Keeps important relationships intentional', 'Ritual happens on the chosen cadence', '', 'Not started', 0, 'Choose the person or group and cadence', '', ''],
  ];

  sheet.getRange(1, 1, rows.length, rows[0].length).setValues(rows);
  sheet.getRange('A1:J1').setFontWeight('bold').setBackground('#274e13').setFontColor('#ffffff');
  sheet.getRange('A2:J100').setWrap(true).setVerticalAlignment('top');
  sheet.getRange('E2:E100').setNumberFormat('mmm d, yyyy');
  sheet.getRange('G2:G100').setNumberFormat('0%');
  sheet.getRange('F2:F100').setDataValidation(createDropdown_(CONFIG.statuses));
  sheet.getRange('A1:J100').setBorder(true, true, true, true, true, true, '#d9ead3', SpreadsheetApp.BorderStyle.SOLID);
  sheet.setFrozenRows(1);
  setColumnWidths_(sheet, [130, 280, 260, 230, 120, 120, 100, 260, 120, 260]);
}

function buildMilestonesSheet_(spreadsheet) {
  const sheet = resetSheet_(spreadsheet, CONFIG.sheets.milestones);
  const rows = [
    ['Goal', 'Milestone', 'Due date', 'Status', 'Dependency / blocker', 'Notes'],
    ['Define one measurable career growth goal', 'Document the baseline', '', 'Not started', '', ''],
    ['Define one measurable career growth goal', 'Choose the first milestone metric', '', 'Not started', '', ''],
  ];

  sheet.getRange(1, 1, rows.length, rows[0].length).setValues(rows);
  sheet.getRange('A1:F1').setFontWeight('bold').setBackground('#38761d').setFontColor('#ffffff');
  sheet.getRange('C2:C100').setNumberFormat('mmm d, yyyy');
  sheet.getRange('D2:D100').setDataValidation(createDropdown_(CONFIG.statuses));
  sheet.getRange('A1:F100').setWrap(true).setVerticalAlignment('top');
  sheet.getRange('A1:F100').setBorder(true, true, true, true, true, true, '#d9ead3', SpreadsheetApp.BorderStyle.SOLID);
  sheet.setFrozenRows(1);
  setColumnWidths_(sheet, [280, 280, 120, 120, 240, 260]);
}

function buildWeeklyCheckinsSheet_(spreadsheet) {
  const sheet = resetSheet_(spreadsheet, CONFIG.sheets.weeklyCheckins);
  const rows = [
    ['Week of', 'Wins', 'Lessons learned', 'Blockers', 'Next week focus', 'Confidence (1-5)', 'Notes'],
    [new Date(), 'Add one win from this week', 'What changed?', 'What needs help?', 'Pick one focus for next week', '3', ''],
  ];

  sheet.getRange(1, 1, rows.length, rows[0].length).setValues(rows);
  sheet.getRange('A1:G1').setFontWeight('bold').setBackground('#6aa84f').setFontColor('#ffffff');
  sheet.getRange('A2:A100').setNumberFormat('mmm d, yyyy');
  sheet.getRange('F2:F100').setDataValidation(createDropdown_(CONFIG.confidenceScores));
  sheet.getRange('A1:G100').setWrap(true).setVerticalAlignment('top');
  sheet.getRange('A1:G100').setBorder(true, true, true, true, true, true, '#d9ead3', SpreadsheetApp.BorderStyle.SOLID);
  sheet.setFrozenRows(1);
  setColumnWidths_(sheet, [120, 260, 260, 260, 260, 140, 260]);
}

function buildDailyActionsSheet_(spreadsheet) {
  const sheet = resetSheet_(spreadsheet, CONFIG.sheets.dailyActions);
  const rows = [
    ['Date', 'Goal', 'Action', 'Priority', 'Done?', 'Notes'],
    [new Date(), 'Define one measurable career growth goal', 'Spend 15 minutes writing the outcome', 'High', false, ''],
  ];

  sheet.getRange(1, 1, rows.length, rows[0].length).setValues(rows);
  sheet.getRange('A1:F1').setFontWeight('bold').setBackground('#93c47d').setFontColor('#ffffff');
  sheet.getRange('A2:A100').setNumberFormat('mmm d, yyyy');
  sheet.getRange('D2:D100').setDataValidation(createDropdown_(CONFIG.priorities));
  sheet.getRange('E2:E100').insertCheckboxes();
  sheet.getRange('A1:F100').setWrap(true).setVerticalAlignment('top');
  sheet.getRange('A1:F100').setBorder(true, true, true, true, true, true, '#d9ead3', SpreadsheetApp.BorderStyle.SOLID);
  sheet.setFrozenRows(1);
  setColumnWidths_(sheet, [120, 280, 320, 100, 80, 260]);
}

function resetSheet_(spreadsheet, sheetName) {
  const sheet = getOrCreateSheet_(spreadsheet, sheetName);
  sheet.getRange(1, 1, sheet.getMaxRows(), sheet.getMaxColumns()).breakApart();
  sheet.clear();
  sheet.clearConditionalFormatRules();
  return sheet;
}

function getOrCreateSheet_(spreadsheet, sheetName) {
  return spreadsheet.getSheetByName(sheetName) || spreadsheet.insertSheet(sheetName);
}

function createDropdown_(values) {
  return SpreadsheetApp.newDataValidation()
    .requireValueInList(values, true)
    .setAllowInvalid(false)
    .build();
}

function setColumnWidths_(sheet, widths) {
  widths.forEach((width, index) => {
    sheet.setColumnWidth(index + 1, width);
  });
}
