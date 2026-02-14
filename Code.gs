/**
 * Entry points — menu, auto-run on edit, orchestration.
 */

/**
 * Add custom menu when the spreadsheet opens.
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Roommate Matching')
    .addItem('Run Matching', 'runMatching')
    .addSeparator()
    .addItem('Load Example Data (6 people)', 'setupExampleData')
    .addItem('Rebuild Dropdowns', 'rebuildDropdowns')
    .addToUi();
}

/**
 * Auto-run matching when the Preferences sheet is edited.
 * Simple trigger — limited permissions but sufficient for sheet-bound scripts.
 */
function onEdit(e) {
  if (!e || !e.range) return;
  var sheet = e.range.getSheet();
  if (sheet.getName() !== 'Preferences') return;
  if (e.range.getRow() < 2) return; // ignore header edits

  runMatching();
}

/**
 * Main orchestrator: read → validate → solve → write results.
 */
function runMatching() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();

  try {
    // 1. Read preferences
    var input = readPreferences(ss);

    // 2. Validate
    var validation = validateInput(input);
    if (validation.errors.length > 0) {
      console.error('Validation errors: ' + JSON.stringify(validation.errors));
      writeErrors(ss, validation.errors);
      return;
    }

    // 3. Run Irving's algorithm
    var matching = irvingStableRoommates(validation.prefLists);

    // 4. Write results
    if (matching === null) {
      console.log('No stable matching exists.');
      writeNoMatching(ss, validation.participants);
    } else {
      console.log('Stable matching found: ' + JSON.stringify(matching));
      writeMatching(ss, matching, validation.participants);
    }
  } catch (err) {
    console.error('Internal error: ' + err.message);
    var errorSheet = getOrCreateSheet(ss, 'Results');
    errorSheet.clear();
    var rows = [
      ['Error', '', ''],
      ['Internal error: ' + err.message, '', ''],
      ['', '', ''],
      ['Run at', new Date().toLocaleString(), '']
    ];
    errorSheet.getRange(1, 1, rows.length, 3).setValues(rows);
    errorSheet.getRange(1, 1, 1, 1).setFontWeight('bold');
    errorSheet.getRange(2, 1).setFontColor('#cc0000');
  }
}

/**
 * Populate sheets with 6-person example data (Irving's paper) and run matching.
 */
function setupExampleData() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();

  var names = ['Alice', 'Bob', 'Carol', 'Dave', 'Eve', 'Frank'];

  // Preferences (Irving's 1985 paper mapping: Alice=1, Bob=2, Carol=3, Dave=4, Eve=5, Frank=6)
  var prefs = [
    ['Alice', 'Carol', 'Dave', 'Bob', 'Frank', 'Eve'],
    ['Bob',   'Frank', 'Eve',  'Dave', 'Alice', 'Carol'],
    ['Carol', 'Bob',   'Dave', 'Eve',  'Alice', 'Frank'],
    ['Dave',  'Eve',   'Bob',  'Carol','Frank', 'Alice'],
    ['Eve',   'Carol', 'Bob',  'Frank','Alice', 'Dave'],
    ['Frank', 'Eve',   'Alice','Carol','Dave',  'Bob']
  ];

  // 1. Participants sheet
  var partSheet = getOrCreateSheet(ss, 'Participants');
  partSheet.clear();
  var partRows = [['Participant']];
  for (var i = 0; i < names.length; i++) {
    partRows.push([names[i]]);
  }
  partSheet.getRange(1, 1, partRows.length, 1).setValues(partRows);
  partSheet.getRange(1, 1, 1, 1).setFontWeight('bold');

  // 2. Preferences sheet
  var prefSheet = getOrCreateSheet(ss, 'Preferences');
  prefSheet.clear();

  var header = ['Person'];
  for (var r = 1; r < names.length; r++) {
    header.push('Preference ' + r);
  }
  var rows = [header];
  for (var j = 0; j < prefs.length; j++) {
    rows.push(prefs[j]);
  }
  prefSheet.getRange(1, 1, rows.length, header.length).setValues(rows);
  prefSheet.getRange(1, 1, 1, header.length).setFontWeight('bold');

  // 3. Add dropdowns + coloring
  applyDropdowns_(ss, prefSheet, names);

  // 4. Run matching
  runMatching();

  // Activate Preferences sheet
  ss.setActiveSheet(prefSheet);
}

/**
 * Rebuild dropdowns on the Preferences sheet based on the current Participants list.
 * Call this after editing the Participants sheet.
 */
function rebuildDropdowns() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var partSheet = ss.getSheetByName('Participants');
  if (!partSheet) {
    SpreadsheetApp.getUi().alert('No "Participants" sheet found. Add participants there first.');
    return;
  }

  var data = partSheet.getDataRange().getValues();
  var names = [];
  for (var i = 1; i < data.length; i++) {
    var name = String(data[i][0]).trim();
    if (name !== '') names.push(name);
  }

  if (names.length === 0) {
    SpreadsheetApp.getUi().alert('No participants found on the Participants sheet.');
    return;
  }

  var prefSheet = ss.getSheetByName('Preferences');
  if (!prefSheet) {
    // Create Preferences sheet with header
    prefSheet = getOrCreateSheet(ss, 'Preferences');
    var header = ['Person'];
    for (var r = 1; r < names.length; r++) {
      header.push('Preference ' + r);
    }
    prefSheet.getRange(1, 1, 1, header.length).setValues([header]);
    prefSheet.getRange(1, 1, 1, header.length).setFontWeight('bold');

    // Pre-fill Person column
    var personCol = [];
    for (var j = 0; j < names.length; j++) {
      personCol.push([names[j]]);
    }
    prefSheet.getRange(2, 1, names.length, 1).setValues(personCol);
  }

  applyDropdowns_(ss, prefSheet, names);
  SpreadsheetApp.getUi().alert('Dropdowns rebuilt for ' + names.length + ' participants.');
}

/**
 * Apply data-validation dropdowns and color coding to the preference columns.
 * Column A (Person) gets a dropdown with a distinct background.
 * Columns B+ get dropdowns with a gradient from green (most preferred) to light gray.
 */
function applyDropdowns_(ss, prefSheet, names) {
  var n = names.length;
  var numPrefs = n - 1;
  var numRows = n;

  var rule = SpreadsheetApp.newDataValidation()
    .requireValueInList(names, true)
    .setAllowInvalid(false)
    .build();

  // Column A: Person dropdown — light blue
  if (numRows > 0) {
    var personRange = prefSheet.getRange(2, 1, numRows, 1);
    personRange.setDataValidation(rule);
    personRange.setBackground('#d0e0f0');
  }

  // Columns B+: Preference dropdowns
  if (numRows > 0 && numPrefs > 0) {
    prefSheet.getRange(2, 2, numRows, numPrefs).setDataValidation(rule);
  }

  // Header row styling
  prefSheet.getRange(1, 1, 1, 1 + numPrefs).setBackground('#4472c4');
  prefSheet.getRange(1, 1, 1, 1 + numPrefs).setFontColor('#ffffff');
}
