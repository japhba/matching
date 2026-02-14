/**
 * Input validation for roommate matching preferences.
 */

/**
 * Validate the raw input from the Preferences sheet.
 * @param {Object} input  { names: string[], prefs: string[][] }
 *   names = column A values (trimmed), prefs[i] = columns B+ for row i
 * @returns {Object} { errors: string[], participants: string[], prefLists: Object<string, string[]> }
 *   If errors is non-empty, prefLists may be incomplete.
 */
function validateInput(input) {
  const errors = [];
  const names = input.names;
  const prefs = input.prefs;

  if (names.length === 0) {
    errors.push('No participants found on the Preferences sheet.');
    return { errors: errors, participants: [], prefLists: {} };
  }

  // Normalize: trim whitespace, build a case-insensitive lookup that preserves original case
  const normalized = [];       // trimmed names in original order
  const lowerToOriginal = {};  // lowercase -> first-seen original
  const duplicateNames = [];

  for (let i = 0; i < names.length; i++) {
    const trimmed = String(names[i]).trim();
    if (trimmed === '') continue;
    const lower = trimmed.toLowerCase();
    if (lowerToOriginal[lower] !== undefined) {
      duplicateNames.push(trimmed);
    } else {
      lowerToOriginal[lower] = trimmed;
    }
    normalized.push(trimmed);
  }

  // Report duplicate names (critical — short-circuit)
  if (duplicateNames.length > 0) {
    for (const dup of duplicateNames) {
      errors.push('Duplicate participant: ' + dup);
    }
    return { errors: errors, participants: normalized, prefLists: {} };
  }

  const participants = normalized;
  const n = participants.length;

  // Check even count (critical — short-circuit)
  if (n % 2 !== 0) {
    errors.push('Found ' + n + ' participants. Must be even.');
    return { errors: errors, participants: participants, prefLists: {} };
  }

  // Build a set of valid participant names (lowercase)
  const validSet = {};
  for (const p of participants) {
    validSet[p.toLowerCase()] = p;
  }

  // Validate each participant's preference list
  const prefLists = {};

  for (let i = 0; i < participants.length; i++) {
    const person = participants[i];
    const personLower = person.toLowerCase();
    const rawPrefs = prefs[i] || [];

    // Clean preference list: trim, filter blanks
    const cleanPrefs = [];
    for (let j = 0; j < rawPrefs.length; j++) {
      const val = String(rawPrefs[j]).trim();
      if (val !== '') cleanPrefs.push(val);
    }

    // Check for self-reference
    const seenLower = {};
    const resolvedPrefs = [];

    for (const pref of cleanPrefs) {
      const prefLower = pref.toLowerCase();

      if (prefLower === personLower) {
        errors.push(person + ' lists themselves.');
        continue;
      }

      if (!validSet[prefLower]) {
        errors.push(person + ' lists unknown person: ' + pref);
        continue;
      }

      if (seenLower[prefLower]) {
        errors.push(person + ' lists ' + validSet[prefLower] + ' more than once.');
        continue;
      }

      seenLower[prefLower] = true;
      resolvedPrefs.push(validSet[prefLower]); // use canonical name
    }

    // Check completeness: must list every other participant
    for (const other of participants) {
      if (other.toLowerCase() === personLower) continue;
      if (!seenLower[other.toLowerCase()]) {
        errors.push(person + ' does not list ' + other + '.');
      }
    }

    prefLists[person] = resolvedPrefs;
  }

  return { errors: errors, participants: participants, prefLists: prefLists };
}
