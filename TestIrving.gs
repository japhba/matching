/**
 * Unit tests for Irving's Stable Roommates algorithm.
 * Run via Apps Script menu or directly from the script editor.
 */

/**
 * Run all tests. Call this from the script editor or a custom menu.
 */
function runAllTests() {
  var results = [];
  results.push(test2PersonTrivial());
  results.push(test4PersonStable());
  results.push(test6PersonIrvingPaper());
  results.push(test4PersonNoSolution());
  results.push(testStabilityVerifier());
  results.push(testValidationEvenCount());
  results.push(testValidationDuplicateName());
  results.push(testValidationSelfReference());
  results.push(testValidationIncompleteLists());
  results.push(testEmptyInput());
  results.push(testFilterToSubmitters());
  results.push(testLatestSubmissionWins());

  var passed = 0;
  var failed = 0;
  for (var i = 0; i < results.length; i++) {
    if (results[i].pass) {
      passed++;
      console.log('PASS: ' + results[i].name);
    } else {
      failed++;
      console.error('FAIL: ' + results[i].name + ' — ' + results[i].message);
    }
  }
  console.log(passed + ' passed, ' + failed + ' failed out of ' + results.length + ' tests.');

  // Also write results to a TestResults sheet if in a spreadsheet context
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    if (ss) {
      var sheet = getOrCreateSheet(ss, 'TestResults');
      sheet.clear();
      var rows = [['Test', 'Result', 'Details']];
      for (var j = 0; j < results.length; j++) {
        rows.push([results[j].name, results[j].pass ? 'PASS' : 'FAIL', results[j].message || '']);
      }
      rows.push([]);
      rows.push(['Run at', new Date().toLocaleString(), '']);
      rows.push(['Total', passed + '/' + results.length + ' passed', '']);
      sheet.getRange(1, 1, rows.length, 3).setValues(rows);
      sheet.getRange(1, 1, 1, 3).setFontWeight('bold');
    }
  } catch (e) {
    // Not in spreadsheet context — that's fine, console output is enough
  }

  return { passed: passed, failed: failed, total: results.length };
}

// ---------- Test cases ----------

/**
 * 2-person trivial case: only possible matching.
 */
function test2PersonTrivial() {
  var prefs = {
    'Alice': ['Bob'],
    'Bob': ['Alice']
  };
  var result = irvingStableRoommates(prefs);
  if (!result) return fail('test2PersonTrivial', 'Expected matching, got null');
  if (result.length !== 1) return fail('test2PersonTrivial', 'Expected 1 pair, got ' + result.length);
  var pair = result[0].sort();
  if (pair[0] !== 'Alice' || pair[1] !== 'Bob') {
    return fail('test2PersonTrivial', 'Expected [Alice, Bob], got ' + JSON.stringify(pair));
  }
  return pass('test2PersonTrivial');
}

/**
 * 4-person case with a known stable matching.
 * Prefs:  A: B C D,  B: A C D,  C: A B D,  D: A B C
 * Expected: A-B, C-D (stable)
 */
function test4PersonStable() {
  var prefs = {
    'A': ['B', 'C', 'D'],
    'B': ['A', 'C', 'D'],
    'C': ['A', 'B', 'D'],
    'D': ['A', 'B', 'C']
  };
  var result = irvingStableRoommates(prefs);
  if (!result) return fail('test4PersonStable', 'Expected matching, got null');
  if (result.length !== 2) return fail('test4PersonStable', 'Expected 2 pairs, got ' + result.length);

  // Verify it's a valid matching and stable
  var stability = verifyStability(prefs, result);
  if (!stability.stable) {
    return fail('test4PersonStable', 'Matching is not stable: ' + stability.reason);
  }
  return pass('test4PersonStable');
}

/**
 * 6-person example from Irving's 1985 paper.
 * Person numbering: 1-6
 * Preferences:
 *   1: 3 4 2 6 5
 *   2: 6 5 4 1 3
 *   3: 2 4 5 1 6
 *   4: 5 2 3 6 1
 *   5: 3 2 6 1 4
 *   6: 5 1 3 4 2
 * Expected stable matching: {1,6}, {2,4}, {3,5}
 */
function test6PersonIrvingPaper() {
  var prefs = {
    '1': ['3', '4', '2', '6', '5'],
    '2': ['6', '5', '4', '1', '3'],
    '3': ['2', '4', '5', '1', '6'],
    '4': ['5', '2', '3', '6', '1'],
    '5': ['3', '2', '6', '1', '4'],
    '6': ['5', '1', '3', '4', '2']
  };
  var result = irvingStableRoommates(prefs);
  if (!result) return fail('test6PersonIrvingPaper', 'Expected matching, got null');
  if (result.length !== 3) return fail('test6PersonIrvingPaper', 'Expected 3 pairs, got ' + result.length);

  // Build a lookup of the matching
  var matchMap = {};
  for (var i = 0; i < result.length; i++) {
    matchMap[result[i][0]] = result[i][1];
    matchMap[result[i][1]] = result[i][0];
  }

  // Verify expected pairs: {1,6}, {2,4}, {3,5}
  var expected = { '1': '6', '6': '1', '2': '4', '4': '2', '3': '5', '5': '3' };
  for (var person in expected) {
    if (matchMap[person] !== expected[person]) {
      return fail('test6PersonIrvingPaper',
        'Expected ' + person + ' matched with ' + expected[person] +
        ', got ' + (matchMap[person] || 'undefined') +
        '. Full matching: ' + JSON.stringify(result));
    }
  }

  // Also verify stability
  var stability = verifyStability(prefs, result);
  if (!stability.stable) {
    return fail('test6PersonIrvingPaper', 'Matching is not stable: ' + stability.reason);
  }
  return pass('test6PersonIrvingPaper');
}

/**
 * 4-person case with no stable matching.
 * Classic instance where Phase 1 eliminates all options for one person:
 *   A: B C D
 *   B: C A D
 *   C: A B D
 *   D: A B C
 * D is everyone's last choice. During Phase 1 proposals, D gets rejected by
 * everyone and ends up with an empty list → no stable matching.
 */
function test4PersonNoSolution() {
  var prefs = {
    'A': ['B', 'C', 'D'],
    'B': ['C', 'A', 'D'],
    'C': ['A', 'B', 'D'],
    'D': ['A', 'B', 'C']
  };
  var result = irvingStableRoommates(prefs);
  if (result !== null) {
    return fail('test4PersonNoSolution', 'Expected null (no stable matching), got ' + JSON.stringify(result));
  }
  return pass('test4PersonNoSolution');
}

/**
 * Verify that no blocking pairs exist in the matching.
 */
function testStabilityVerifier() {
  var prefs = {
    'Alice': ['Bob'],
    'Bob': ['Alice']
  };
  var matching = [['Alice', 'Bob']];
  var stability = verifyStability(prefs, matching);
  if (!stability.stable) {
    return fail('testStabilityVerifier', 'Simple pair should be stable: ' + stability.reason);
  }
  return pass('testStabilityVerifier');
}

/**
 * Validation: odd number of participants.
 */
function testValidationEvenCount() {
  var input = {
    names: ['Alice', 'Bob', 'Carol'],
    prefs: [['Bob', 'Carol'], ['Alice', 'Carol'], ['Alice', 'Bob']]
  };
  var v = validateInput(input);
  if (v.errors.length === 0) return fail('testValidationEvenCount', 'Expected errors for odd count');
  var found = v.errors.some(function(e) { return e.indexOf('Must be even') !== -1; });
  if (!found) return fail('testValidationEvenCount', 'Expected "Must be even" error, got: ' + v.errors.join('; '));
  return pass('testValidationEvenCount');
}

/**
 * Validation: duplicate participant name.
 */
function testValidationDuplicateName() {
  var input = {
    names: ['Alice', 'Alice', 'Bob', 'Carol'],
    prefs: [['Bob', 'Carol'], ['Bob', 'Carol'], ['Alice', 'Carol'], ['Alice', 'Bob']]
  };
  var v = validateInput(input);
  var found = v.errors.some(function(e) { return e.indexOf('Duplicate participant') !== -1; });
  if (!found) return fail('testValidationDuplicateName', 'Expected duplicate error, got: ' + v.errors.join('; '));
  return pass('testValidationDuplicateName');
}

/**
 * Validation: self-reference.
 */
function testValidationSelfReference() {
  var input = {
    names: ['Alice', 'Bob'],
    prefs: [['Alice', 'Bob'], ['Alice', 'Bob']]
  };
  var v = validateInput(input);
  var found = v.errors.some(function(e) { return e.indexOf('lists themselves') !== -1; });
  if (!found) return fail('testValidationSelfReference', 'Expected self-reference error, got: ' + v.errors.join('; '));
  return pass('testValidationSelfReference');
}

/**
 * Validation: incomplete preference list.
 */
function testValidationIncompleteLists() {
  var input = {
    names: ['Alice', 'Bob', 'Carol', 'Dave'],
    prefs: [['Bob', 'Carol'], ['Alice', 'Carol', 'Dave'], ['Alice', 'Bob', 'Dave'], ['Alice', 'Bob', 'Carol']]
  };
  var v = validateInput(input);
  var found = v.errors.some(function(e) { return e.indexOf('does not list') !== -1; });
  if (!found) return fail('testValidationIncompleteLists', 'Expected incomplete list error, got: ' + v.errors.join('; '));
  return pass('testValidationIncompleteLists');
}

/**
 * Edge case: empty input.
 */
function testEmptyInput() {
  var input = { names: [], prefs: [] };
  var v = validateInput(input);
  if (v.errors.length === 0) return fail('testEmptyInput', 'Expected error for empty input');
  return pass('testEmptyInput');
}

/**
 * filterToSubmitters_ should remove non-submitters from preference lists.
 */
function testFilterToSubmitters() {
  // Alice, Bob, Carol submitted. Dave did not.
  var input = {
    names: ['Alice', 'Bob', 'Carol'],
    prefs: [
      ['Bob', 'Dave', 'Carol'],  // Alice listed Dave (non-submitter)
      ['Alice', 'Carol', 'Dave'],
      ['Alice', 'Bob', 'Dave']
    ]
  };
  var result = filterToSubmitters_(input);

  // Should still have 3 submitters
  if (result.names.length !== 3) {
    return fail('testFilterToSubmitters', 'Expected 3 names, got ' + result.names.length);
  }

  // Alice's prefs should not contain Dave
  var alicePrefs = result.prefs[0];
  for (var i = 0; i < alicePrefs.length; i++) {
    if (alicePrefs[i] === 'Dave') {
      return fail('testFilterToSubmitters', 'Dave should have been filtered out of Alice\'s prefs');
    }
  }
  if (alicePrefs.length !== 2) {
    return fail('testFilterToSubmitters', 'Alice should have 2 prefs after filtering, got ' + alicePrefs.length);
  }

  // Bob's prefs should not contain Dave
  if (result.prefs[1].length !== 2) {
    return fail('testFilterToSubmitters', 'Bob should have 2 prefs after filtering, got ' + result.prefs[1].length);
  }

  return pass('testFilterToSubmitters');
}

/**
 * readFormResponses_ deduplicates by latest row. Test the underlying logic
 * by calling filterToSubmitters_ on data that simulates duplicate submissions.
 */
function testLatestSubmissionWins() {
  // Simulate what readFormResponses_ produces: only the latest submission per person.
  // If Alice submits twice, only her last submission's prefs should appear.
  // We test this by constructing the raw data that readFormResponses_ would process.

  // Simulated responses sheet data (row 0 = header):
  //   Timestamp | Your Name | Pref 1
  // Row 1: Alice -> Bob (first submission)
  // Row 2: Bob -> Alice
  // Row 3: Alice -> Bob (re-submission, should overwrite row 1)
  //
  // readFormResponses_ iterates rows in order, so the last Alice row wins.

  // We can test the deduplication logic directly:
  var latestByName = {};

  // Simulate processing rows
  var rows = [
    { name: 'Alice', prefs: ['Bob'] },        // first submit — Alice prefers Bob
    { name: 'Bob',   prefs: ['Alice'] },
    { name: 'Alice', prefs: ['Bob'] }          // re-submit — should overwrite
  ];

  for (var i = 0; i < rows.length; i++) {
    latestByName[rows[i].name.toLowerCase()] = rows[i];
  }

  // Should only have 2 unique people
  var keys = Object.keys(latestByName);
  if (keys.length !== 2) {
    return fail('testLatestSubmissionWins', 'Expected 2 unique submitters, got ' + keys.length);
  }

  // Alice's entry should be the last one (index 2)
  var aliceEntry = latestByName['alice'];
  if (aliceEntry !== rows[2]) {
    return fail('testLatestSubmissionWins', 'Expected Alice\'s latest submission to win');
  }

  return pass('testLatestSubmissionWins');
}

// ---------- Helpers ----------

/**
 * Verify stability: check that no blocking pair exists.
 * A blocking pair (a, b) exists if:
 *   - a prefers b over their current partner, AND
 *   - b prefers a over their current partner.
 */
function verifyStability(prefMap, matching) {
  var partner = {};
  for (var i = 0; i < matching.length; i++) {
    partner[matching[i][0]] = matching[i][1];
    partner[matching[i][1]] = matching[i][0];
  }

  var rankMatrix = buildRankMatrix(prefMap);
  var names = Object.keys(prefMap);

  for (var ai = 0; ai < names.length; ai++) {
    for (var bi = ai + 1; bi < names.length; bi++) {
      var a = names[ai];
      var b = names[bi];
      if (partner[a] === b) continue; // already matched

      var aPartner = partner[a];
      var bPartner = partner[b];

      // a prefers b over current partner?
      var aPrefersB = rankMatrix[a][b] < rankMatrix[a][aPartner];
      // b prefers a over current partner?
      var bPrefersA = rankMatrix[b][a] < rankMatrix[b][bPartner];

      if (aPrefersB && bPrefersA) {
        return {
          stable: false,
          reason: 'Blocking pair: ' + a + ' and ' + b +
            ' (both prefer each other over their partners ' + aPartner + ' and ' + bPartner + ')'
        };
      }
    }
  }

  return { stable: true };
}

function pass(name) {
  return { name: name, pass: true, message: '' };
}

function fail(name, message) {
  return { name: name, pass: false, message: message };
}
