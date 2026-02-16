/**
 * Sheet I/O — read preferences and write results using batch operations.
 */

/**
 * Read preferences from the "Preferences" sheet.
 * @param {Spreadsheet} ss  The active spreadsheet.
 * @returns {Object} { names: string[], prefs: string[][] }
 */
function readPreferences(ss) {
  var sheet = ss.getSheetByName('Preferences');
  if (!sheet) {
    return { names: [], prefs: [] };
  }

  var data = sheet.getDataRange().getValues();
  if (data.length <= 1) {
    return { names: [], prefs: [] }; // header only or empty
  }

  var names = [];
  var prefs = [];

  for (var i = 1; i < data.length; i++) {
    var row = data[i];
    var name = String(row[0]).trim();
    if (name === '') continue; // skip empty rows

    names.push(name);
    prefs.push(row.slice(1));
  }

  return { names: names, prefs: prefs };
}

/**
 * Write a successful matching to the "Results" sheet.
 * @param {Spreadsheet} ss
 * @param {string[][]} matching  Array of [person, partner] pairs.
 * @param {string[]} participants  All participant names.
 */
function writeMatching(ss, matching, participants) {
  var resultsSs = getResultsSpreadsheet_();
  var sheet = getOrCreateSheet(resultsSs, 'Results');
  sheet.clear();

  var rows = [['Person', 'Matched With', 'Status']];

  for (var i = 0; i < matching.length; i++) {
    rows.push([matching[i][0], matching[i][1], 'Stable']);
    rows.push([matching[i][1], matching[i][0], 'Stable']);
  }

  // Sort by person name for consistent output
  var dataRows = rows.slice(1);
  dataRows.sort(function(a, b) { return a[0].localeCompare(b[0]); });
  rows = [rows[0]].concat(dataRows);

  // Metadata rows
  rows.push(['', '', '']);
  rows.push(['Run at', new Date().toLocaleString(), '']);
  rows.push(['Participants', participants.length, '']);

  sheet.getRange(1, 1, rows.length, 3).setValues(rows);

  // Format header
  var headerRange = sheet.getRange(1, 1, 1, 3);
  headerRange.setFontWeight('bold');
}

/**
 * Write "no stable matching" message to the "Results" sheet.
 * @param {Spreadsheet} ss
 * @param {string[]} participants
 */
function writeNoMatching(ss, participants) {
  var resultsSs = getResultsSpreadsheet_();
  var sheet = getOrCreateSheet(resultsSs, 'Results');
  sheet.clear();

  var rows = [
    ['Person', 'Matched With', 'Status'],
    ['No stable matching exists.', '', ''],
    ['', '', ''],
    ['Run at', new Date().toLocaleString(), ''],
    ['Participants', participants.length, '']
  ];

  sheet.getRange(1, 1, rows.length, 3).setValues(rows);
  sheet.getRange(1, 1, 1, 3).setFontWeight('bold');
  sheet.getRange(2, 1).setFontColor('#cc0000');
}

/**
 * Write validation errors to the "Results" sheet.
 * @param {Spreadsheet} ss
 * @param {string[]} errors
 */
function writeErrors(ss, errors) {
  var resultsSs = getResultsSpreadsheet_();
  var sheet = getOrCreateSheet(resultsSs, 'Results');
  sheet.clear();

  var rows = [['Validation Errors', '', '']];
  for (var i = 0; i < errors.length; i++) {
    rows.push([errors[i], '', '']);
  }
  rows.push(['', '', '']);
  rows.push(['Run at', new Date().toLocaleString(), '']);

  sheet.getRange(1, 1, rows.length, 3).setValues(rows);
  sheet.getRange(1, 1, 1, 1).setFontWeight('bold');
  sheet.getRange(2, 1, errors.length, 1).setFontColor('#cc0000');
}

/**
 * Get an existing sheet by name, or create it.
 * @param {Spreadsheet} ss
 * @param {string} name
 * @returns {Sheet}
 */
function getOrCreateSheet(ss, name) {
  var sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
  }
  return sheet;
}

/**
 * Get or create the separate results spreadsheet.
 * Stored in ScriptProperties as RESULTS_SS_ID.
 * @returns {Spreadsheet}
 */
function getResultsSpreadsheet_() {
  var props = PropertiesService.getScriptProperties();
  var ssId = props.getProperty('RESULTS_SS_ID');

  if (ssId) {
    try {
      return SpreadsheetApp.openById(ssId);
    } catch (e) {
      // Spreadsheet was deleted — create a new one
    }
  }

  var resultsSs = SpreadsheetApp.create('MATS10 Matching');
  props.setProperty('RESULTS_SS_ID', resultsSs.getId());

  // Make publicly viewable
  DriveApp.getFileById(resultsSs.getId()).setSharing(
    DriveApp.Access.ANYONE, DriveApp.Permission.VIEW
  );

  return resultsSs;
}
