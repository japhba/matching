/**
 * Irving's Stable Roommates Algorithm
 * Pure functions — no Sheets API dependency.
 */

/**
 * Solve the stable roommates problem.
 * @param {Object<string, string[]>} prefMap  { name: [ranked preferences] }
 * @returns {string[][]|null} Array of [person, partner] pairs, or null if no stable matching exists.
 */
function irvingStableRoommates(prefMap) {
  const names = Object.keys(prefMap);
  if (names.length === 0) return [];
  if (names.length % 2 !== 0) return null;

  // Build mutable working copies
  const prefLists = {};
  for (const name of names) {
    prefLists[name] = prefMap[name].slice();
  }
  const rankMatrix = buildRankMatrix(prefMap);

  // Phase 1: proposal round
  const p1 = phase1(prefLists, rankMatrix);
  if (!p1) return null;

  // Phase 2: rotation elimination
  return phase2(prefLists);
}

/**
 * Build O(1) rank lookup: rankMatrix[a][b] = position of b in a's original list (0-indexed).
 */
function buildRankMatrix(prefMap) {
  const matrix = {};
  for (const name of Object.keys(prefMap)) {
    matrix[name] = {};
    const list = prefMap[name];
    for (let i = 0; i < list.length; i++) {
      matrix[name][list[i]] = i;
    }
  }
  return matrix;
}

/**
 * Phase 1: Gale-Shapley-like proposals.
 * Each free person proposes to their top remaining choice.
 * Returns reduced prefLists or null if no stable matching possible.
 */
function phase1(prefLists, rankMatrix) {
  const names = Object.keys(prefLists);
  const current = {}; // current[q] = who is holding q (q has tentatively accepted current[q])

  // Everyone starts free
  const free = names.slice();

  while (free.length > 0) {
    const p = free.pop();

    if (prefLists[p].length === 0) return null; // no one left to propose to

    const q = prefLists[p][0]; // propose to top choice

    if (current[q] !== undefined) {
      const oldP = current[q];
      // q compares: keep whichever they prefer (lower rank = more preferred)
      if (rankMatrix[q][p] < rankMatrix[q][oldP]) {
        // q prefers p over oldP — reject oldP
        current[q] = p;
        removePair(prefLists, oldP, q);
        free.push(oldP);
      } else {
        // q prefers oldP — reject p
        removePair(prefLists, p, q);
        free.push(p);
      }
    } else {
      current[q] = p;
    }
  }

  // Phase 1 tail-pruning: for each person q held by p,
  // remove everyone that q ranks worse than p (after p on q's list), symmetrically.
  for (const q of names) {
    const p = current[q];
    if (p === undefined) continue;
    const pIdx = prefLists[q].indexOf(p);
    if (pIdx === -1) continue;
    // Remove everyone after p on q's list
    const toRemove = prefLists[q].slice(pIdx + 1);
    for (const r of toRemove) {
      removePair(prefLists, q, r);
    }
  }

  // Check: if any list is empty, no stable matching
  for (const name of names) {
    if (prefLists[name].length === 0) return null;
  }

  return prefLists;
}

/**
 * Phase 2: Rotation elimination.
 * Repeatedly find and eliminate rotations until all lists have length 1,
 * or determine no stable matching exists.
 */
function phase2(prefLists) {
  const MAX_ITERATIONS = 10000;
  for (let iter = 0; iter < MAX_ITERATIONS; iter++) {
    // Check termination conditions
    let allSingle = true;
    let anyEmpty = false;
    for (const name of Object.keys(prefLists)) {
      const len = prefLists[name].length;
      if (len === 0) { anyEmpty = true; break; }
      if (len > 1) { allSingle = false; }
    }

    if (anyEmpty) return null;
    if (allSingle) return buildMatching(prefLists);

    // Find and eliminate a rotation
    const rotation = findRotation(prefLists);
    if (!rotation) return null;
    eliminateRotation(prefLists, rotation);
  }
  return null; // safety: should not reach here for reasonable inputs
}

/**
 * Find a rotation (all-or-nothing cycle) in the current reduced preference lists.
 * Returns array of [p_i, q_i] pairs forming the rotation, or null if none found.
 */
function findRotation(prefLists) {
  // Start with any person whose list has length >= 2
  let p0 = null;
  for (const name of Object.keys(prefLists)) {
    if (prefLists[name].length >= 2) {
      p0 = name;
      break;
    }
  }
  if (p0 === null) return null;

  const pSeq = [p0];
  const qSeq = [];
  const visited = {};

  let p = p0;
  while (true) {
    const q = prefLists[p][1]; // second on p's list
    qSeq.push(q);

    const nextP = prefLists[q][prefLists[q].length - 1]; // last on q's list
    visited[p] = pSeq.length - 1;

    if (visited[nextP] !== undefined) {
      // Found the cycle — extract it
      const startIdx = visited[nextP];
      const rotP = pSeq.slice(startIdx);
      const rotQ = qSeq.slice(startIdx);
      return rotP.map((pi, i) => [pi, rotQ[i]]);
    }

    pSeq.push(nextP);
    p = nextP;
  }
}

/**
 * Eliminate a rotation from the preference lists.
 * For each (p_i, q_i) in the rotation:
 *   - Remove pair (q_i, p_{i+1})  [where indices wrap cyclically]
 *   - Then remove everyone after p_{i+1} on q_i's list (and symmetrically)
 * This is equivalent to: each q_i rejects their current last choice (p_{i+1 mod k}).
 */
function eliminateRotation(prefLists, rotation) {
  const k = rotation.length;
  // For each i, the "reject" pair is (q_i, p_{(i+1) mod k})
  // But the standard elimination is:
  // For each i: remove from q_i's list everyone from p_{(i+1) mod k} to end (inclusive), symmetrically.
  for (let i = 0; i < k; i++) {
    const qi = rotation[i][1];
    const pNext = rotation[(i + 1) % k][0];

    const idx = prefLists[qi].indexOf(pNext);
    if (idx === -1) continue;

    // Remove pNext and everyone after pNext on qi's list
    const toRemove = prefLists[qi].slice(idx);
    for (const r of toRemove) {
      removePair(prefLists, qi, r);
    }
  }
}

/**
 * Symmetrically remove b from a's list and a from b's list.
 */
function removePair(prefLists, a, b) {
  const idxB = prefLists[a].indexOf(b);
  if (idxB !== -1) prefLists[a].splice(idxB, 1);

  const idxA = prefLists[b].indexOf(a);
  if (idxA !== -1) prefLists[b].splice(idxA, 1);
}

/**
 * Extract matching from preference lists where every list has exactly one element.
 * Returns array of [person, partner] pairs (each pair listed once).
 */
function buildMatching(prefLists) {
  const matching = [];
  const matched = new Set();
  for (const name of Object.keys(prefLists)) {
    if (matched.has(name)) continue;
    const partner = prefLists[name][0];
    matching.push([name, partner]);
    matched.add(name);
    matched.add(partner);
  }
  return matching;
}
