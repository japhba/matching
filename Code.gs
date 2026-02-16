/**
 * Entry points — menu and orchestration.
 */

/**
 * Add custom menu when the spreadsheet opens.
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Teaming Up')
    .addItem('Generate / Update Form', 'generateForm')
    .addItem('Run Matching', 'runMatching')
    .addSeparator()
    .addItem('Show Form URL', 'showFormUrl')
    .addItem('View Submission Status', 'showSubmissionStatus')
    .addSeparator()
    .addItem('Load Example Data', 'setupExampleData')
    .addToUi();
}

/**
 * Main orchestrator: read form responses → filter → validate → solve → write results.
 */
function runMatching() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();

  try {
    // 1. Read form responses (deduplicated by latest submission)
    var input = readFormResponses_(ss);

    // 2. Filter to only submitters (remove non-submitters from pref lists)
    input = filterToSubmitters_(input);

    // 3. Validate
    var validation = validateInput(input);
    if (validation.errors.length > 0) {
      console.error('Validation errors: ' + JSON.stringify(validation.errors));
      writeErrors(ss, validation.errors);
      return;
    }

    // 4. Run Irving's algorithm
    var matching = irvingStableRoommates(validation.prefLists);

    // 5. Write results
    if (matching === null) {
      console.log('No stable matching exists.');
      writeNoMatching(ss, validation.participants);
    } else {
      console.log('Stable matching found: ' + JSON.stringify(matching));
      writeMatching(ss, matching, validation.participants);
    }
  } catch (err) {
    console.error('Internal error: ' + err.message);
    var resultsSs = getResultsSpreadsheet_();
    var errorSheet = getOrCreateSheet(resultsSs, 'Results');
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
 * Populate sheets with 6-person example data and run matching.
 * Writes directly to a simulated responses sheet + Participants sheet.
 */
function setupExampleData() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var props = PropertiesService.getScriptProperties();

  var names = ['Alice', 'Bob', 'Carol', 'Dave', 'Eve', 'Frank'];

  // Preferences (Irving's 1985 paper mapping)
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

  // 2. Simulated responses sheet (mimics form response format)
  var responsesSheetName = 'Form Responses (Example)';
  var respSheet = getOrCreateSheet(ss, responsesSheetName);
  respSheet.clear();

  var header = ['Timestamp', 'Your Name'];
  for (var r = 1; r < names.length; r++) {
    header.push('Preference ' + r);
  }

  var rows = [header];
  var now = new Date();
  for (var j = 0; j < prefs.length; j++) {
    var row = [new Date(now.getTime() + j * 1000)]; // stagger timestamps
    row.push(prefs[j][0]); // "Your Name"
    for (var k = 1; k < prefs[j].length; k++) {
      row.push(prefs[j][k]); // preferences
    }
    rows.push(row);
  }
  respSheet.getRange(1, 1, rows.length, header.length).setValues(rows);
  respSheet.getRange(1, 1, 1, header.length).setFontWeight('bold');

  // Point ScriptProperties at this example sheet
  props.setProperty('RESPONSES_SHEET', responsesSheetName);

  // 3. Run matching
  runMatching();

  // Open results spreadsheet so the user can see output
  var resultsSs = getResultsSpreadsheet_();
  SpreadsheetApp.getUi().alert(
    'Example data loaded and matching complete.\n\n' +
    'Results are in a separate spreadsheet:\n' + resultsSs.getUrl()
  );
}

