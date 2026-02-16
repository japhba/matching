/**
 * Form I/O — create Google Form for preference submission, read responses.
 */

/**
 * Generate (or regenerate) a Google Form with preference dropdowns.
 * Stores form ID and responses sheet name in ScriptProperties.
 */
function generateForm() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var ui = SpreadsheetApp.getUi();
  var names = readParticipantNames_(ss);

  if (names.length === 0) {
    ui.alert('No participants found on the Participants sheet.\n\nAdd names to column A first.');
    return;
  }

  if (names.length < 2) {
    ui.alert('Need at least 2 participants to create a form.');
    return;
  }

  // Warn if regenerating (existing responses will be lost)
  var props = PropertiesService.getScriptProperties();
  var existingFormId = props.getProperty('FORM_ID');
  if (existingFormId) {
    var confirm = ui.alert(
      'Regenerate Form?',
      'This will delete the existing form and all its responses.\n\nContinue?',
      ui.ButtonSet.YES_NO
    );
    if (confirm !== ui.Button.YES) return;
    deleteExistingForm_(ss, props);
  }

  // Create new form
  var form = FormApp.create('Teaming Up — Preferences');
  var MAX_PREFS = 10;

  form.setDescription(
    'Rank your top ' + MAX_PREFS + ' preferred partners in order.\n' +
    'Each dropdown should contain a different person (no repeats).\n' +
    'You can edit your response after submitting.'
  );
  form.setCollectEmail(true);
  form.setLimitOneResponsePerUser(true);
  form.setAllowResponseEdits(true);
  form.setDestination(FormApp.DestinationType.SPREADSHEET, ss.getId());

  // "Your Name" — multiple choice with "Other" so unlisted people can type in
  form.addMultipleChoiceItem()
    .setTitle('Your Name')
    .setChoiceValues(names)
    .showOtherOption(true)
    .setRequired(true);

  // Preference dropdowns (capped at MAX_PREFS)
  var numPrefs = Math.min(names.length - 1, MAX_PREFS);
  for (var i = 1; i <= numPrefs; i++) {
    form.addListItem()
      .setTitle('Preference ' + i)
      .setChoiceValues(names)
      .setRequired(false);
  }

  // Store form ID
  props.setProperty('FORM_ID', form.getId());

  // Wait for responses sheet to appear, then protect and hide it
  SpreadsheetApp.flush();
  Utilities.sleep(2000);
  protectResponsesSheet_(ss, props);

  // Install form submit trigger
  installFormSubmitTrigger_(form);

  // Pre-create results spreadsheet (publicly viewable)
  var resultsSs = getResultsSpreadsheet_();

  // Set form confirmation message with link to results
  form.setConfirmationMessage(
    'Thanks for submitting! Your preferences have been recorded.\n\n' +
    'View the matching results here:\n' + resultsSs.getUrl()
  );

  // Show URL to admin
  ui.alert(
    'Form Created',
    'Share this URL with participants:\n\n' +
    form.getPublishedUrl() +
    '\n\nResults spreadsheet (public):\n' + resultsSs.getUrl(),
    ui.ButtonSet.OK
  );
}

/**
 * Install an onFormSubmit trigger that runs matching after each submission.
 */
function installFormSubmitTrigger_(form) {
  // Remove any existing form submit triggers for this project
  var triggers = ScriptApp.getProjectTriggers();
  for (var i = 0; i < triggers.length; i++) {
    if (triggers[i].getEventType() === ScriptApp.EventType.ON_FORM_SUBMIT) {
      ScriptApp.deleteTrigger(triggers[i]);
    }
  }

  // Install new trigger on the spreadsheet (form responses arrive as spreadsheet events)
  ScriptApp.newTrigger('handleFormSubmit')
    .forSpreadsheet(SpreadsheetApp.getActiveSpreadsheet())
    .onFormSubmit()
    .create();
}

/**
 * Trigger handler: runs matching after each form submission.
 */
function handleFormSubmit(e) {
  runMatching();
}

/**
 * Delete existing form and its responses sheet.
 */
function deleteExistingForm_(ss, props) {
  var formId = props.getProperty('FORM_ID');
  if (formId) {
    try {
      DriveApp.getFileById(formId).setTrashed(true);
    } catch (e) {
      // Form may already be deleted
    }
  }

  // Remove form submit triggers
  var triggers = ScriptApp.getProjectTriggers();
  for (var i = 0; i < triggers.length; i++) {
    if (triggers[i].getEventType() === ScriptApp.EventType.ON_FORM_SUBMIT) {
      ScriptApp.deleteTrigger(triggers[i]);
    }
  }

  // Unlink form from responses sheet, then delete it
  var responsesSheetName = props.getProperty('RESPONSES_SHEET');
  if (responsesSheetName) {
    var respSheet = ss.getSheetByName(responsesSheetName);
    if (respSheet) {
      try {
        var formUrl = respSheet.getFormUrl();
        if (formUrl) {
          FormApp.openByUrl(formUrl).removeDestination();
        }
      } catch (e) {
        // Form already deleted or unlinked
      }
      ss.deleteSheet(respSheet);
    }
  }

  props.deleteProperty('FORM_ID');
  props.deleteProperty('RESPONSES_SHEET');
}

/**
 * Find the auto-created form responses sheet, protect and hide it.
 * Stores the sheet name in ScriptProperties.
 */
function protectResponsesSheet_(ss, props) {
  // The form-linked responses sheet is the one linked to a form
  var sheets = ss.getSheets();
  for (var i = 0; i < sheets.length; i++) {
    try {
      var url = sheets[i].getFormUrl();
      if (url) {
        var sheetName = sheets[i].getName();
        props.setProperty('RESPONSES_SHEET', sheetName);

        // Protect the sheet — only the script owner can edit
        var protection = sheets[i].protect().setDescription('Form responses — do not edit');
        protection.setWarningOnly(true);

        // Hide it so participants don't peek
        sheets[i].hideSheet();
        return;
      }
    } catch (e) {
      // Sheet not linked to a form — skip
    }
  }
}

/**
 * Show the form URL to the admin.
 */
function showFormUrl() {
  var ui = SpreadsheetApp.getUi();
  var props = PropertiesService.getScriptProperties();
  var formId = props.getProperty('FORM_ID');

  if (!formId) {
    ui.alert('No form has been generated yet.\n\nUse "Generate / Update Form" first.');
    return;
  }

  try {
    var form = FormApp.openById(formId);
    ui.alert(
      'Form URL',
      'Share with participants:\n\n' + form.getPublishedUrl() +
      '\n\nEdit URL:\n' + form.getEditUrl(),
      ui.ButtonSet.OK
    );
  } catch (e) {
    ui.alert('Could not open form. It may have been deleted.\n\nGenerate a new form.');
    props.deleteProperty('FORM_ID');
  }
}

/**
 * Show who has submitted and who hasn't.
 */
function showSubmissionStatus() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var ui = SpreadsheetApp.getUi();
  var names = readParticipantNames_(ss);

  if (names.length === 0) {
    ui.alert('No participants found on the Participants sheet.');
    return;
  }

  var responses = readFormResponses_(ss);
  var submitted = {};
  for (var i = 0; i < responses.names.length; i++) {
    submitted[responses.names[i].toLowerCase()] = true;
  }

  var done = [];
  var missing = [];
  for (var j = 0; j < names.length; j++) {
    if (submitted[names[j].toLowerCase()]) {
      done.push(names[j]);
    } else {
      missing.push(names[j]);
    }
  }

  var msg = 'Submitted (' + done.length + '/' + names.length + '):\n';
  msg += done.length > 0 ? done.join(', ') : '(none)';
  msg += '\n\nMissing (' + missing.length + '):\n';
  msg += missing.length > 0 ? missing.join(', ') : '(none)';

  ui.alert('Submission Status', msg, ui.ButtonSet.OK);
}

/**
 * Read participant names from the Participants sheet, column A.
 * @param {Spreadsheet} ss
 * @returns {string[]}
 */
function readParticipantNames_(ss) {
  var sheet = ss.getSheetByName('Participants');
  if (!sheet) return [];

  var data = sheet.getDataRange().getValues();
  var names = [];
  for (var i = 1; i < data.length; i++) {
    var name = String(data[i][0]).trim();
    if (name !== '') names.push(name);
  }
  return names;
}

/**
 * Read form responses from the linked responses sheet.
 * Deduplicates by latest timestamp (last submission wins).
 * @param {Spreadsheet} ss
 * @returns {Object} { names: string[], prefs: string[][] }
 */
function readFormResponses_(ss) {
  var props = PropertiesService.getScriptProperties();
  var sheetName = props.getProperty('RESPONSES_SHEET');

  if (!sheetName) {
    return { names: [], prefs: [] };
  }

  var sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    return { names: [], prefs: [] };
  }

  var data = sheet.getDataRange().getValues();
  if (data.length <= 1) {
    return { names: [], prefs: [] }; // header only
  }

  // Columns: Timestamp | [Email Address] | Your Name | Preference 1 | ...
  // Find "Your Name" column dynamically (email column may or may not be present)
  var header = data[0];
  var nameCol = -1;
  for (var h = 0; h < header.length; h++) {
    if (String(header[h]).trim() === 'Your Name') {
      nameCol = h;
      break;
    }
  }
  if (nameCol === -1) {
    return { names: [], prefs: [] };
  }

  // Deduplicate: keep latest submission per person (latest row wins since rows are chronological)
  var latestByName = {}; // lowercase name -> { name, prefs }

  for (var i = 1; i < data.length; i++) {
    var row = data[i];
    var personName = String(row[nameCol]).trim();
    if (personName === '') continue;

    var prefList = [];
    for (var j = nameCol + 1; j < row.length; j++) {
      var val = String(row[j]).trim();
      if (val !== '') prefList.push(val);
    }

    // Latest row overwrites earlier submissions
    latestByName[personName.toLowerCase()] = {
      name: personName,
      prefs: prefList
    };
  }

  var names = [];
  var prefs = [];
  var keys = Object.keys(latestByName);
  for (var k = 0; k < keys.length; k++) {
    var entry = latestByName[keys[k]];
    names.push(entry.name);
    prefs.push(entry.prefs);
  }

  return { names: names, prefs: prefs };
}

/**
 * Filter input to active submitters only.
 * - Excludes anyone with zero preferences (opted out)
 * - Removes non-active submitters from everyone's preference lists
 * @param {Object} input  { names: string[], prefs: string[][] }
 * @returns {Object} { names: string[], prefs: string[][] }
 */
function filterToSubmitters_(input) {
  // First pass: identify active submitters (have at least one preference)
  var activeSet = {};
  for (var i = 0; i < input.names.length; i++) {
    if (input.prefs[i].length > 0) {
      activeSet[input.names[i].toLowerCase()] = input.names[i];
    }
  }

  // Second pass: keep only active submitters, filter their prefs to active-only
  var names = [];
  var prefs = [];

  for (var j = 0; j < input.names.length; j++) {
    if (!activeSet[input.names[j].toLowerCase()]) continue; // opted out

    names.push(input.names[j]);
    var filtered = [];
    for (var k = 0; k < input.prefs[j].length; k++) {
      var pref = input.prefs[j][k];
      if (activeSet[pref.toLowerCase()]) {
        filtered.push(activeSet[pref.toLowerCase()]);
      }
    }
    prefs.push(filtered);
  }

  return { names: names, prefs: prefs };
}
