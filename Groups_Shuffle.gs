/**
 * Assign groups where:
 * - Select the lowest 40 scores
 * - Make 8 groups A–H (5 students each)
 * - A–D = Non-AI; E–H = AI
 * - No Role column
 * - Colorize rows by Group (A–H), distinct colors
 */
function assignGroups() {
  const SOURCE_SHEET_CANDIDATES = ["Form Responses 1", "Responses", "Sheet1"];
  const OUTPUT_SHEET_NAME = "Group Assignment";
  const PRIMARY_COUNT = 40; // total students
  const GROUPS = ["A","B","C","D","E","F","G","H"];
  const SCORE_HEADERS = ["score", "marks", "total", "points"];
  const EMAIL_HEADERS = ["email address", "email"];
  const TIME_HEADERS  = ["timestamp", "time", "submitted at"];

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const source = findSourceSheet_(ss, SOURCE_SHEET_CANDIDATES);
  if (!source) throw new Error("Could not find a responses sheet (e.g., 'Form Responses 1').");

  const values = source.getDataRange().getValues();
  if (values.length < 2) throw new Error("No response rows found.");

  const header = values[0].map(h => String(h || "").trim());
  const rows = values.slice(1);

  const idxScore = findHeaderIndex_(header, SCORE_HEADERS);
  const idxEmail = findHeaderIndex_(header, EMAIL_HEADERS);
  const idxTime  = findHeaderIndex_(header, TIME_HEADERS, true);
  if (idxScore === -1) throw new Error("Score column not found.");
  if (idxEmail === -1) throw new Error("Email column not found.");

  const recs = rows.map((r, i) => ({
    _row: i + 2,
    email: String(r[idxEmail] || "").trim(),
    score: parseScore_(r[idxScore]),
    time: idxTime >= 0 ? r[idxTime] : null
  })).filter(x => !isNaN(x.score) && x.email);

  if (recs.length < PRIMARY_COUNT)
    throw new Error(`Need at least ${PRIMARY_COUNT} scored responses (got ${recs.length}).`);
  if (PRIMARY_COUNT % GROUPS.length !== 0)
    throw new Error(`PRIMARY_COUNT (${PRIMARY_COUNT}) must be divisible by number of groups (${GROUPS.length}).`);

  // Sort ascending by score; ties → earliest time
  recs.sort((a, b) => {
    if (a.score !== b.score) return a.score - b.score;
    const ta = a.time instanceof Date ? a.time.getTime() : Number.MAX_SAFE_INTEGER;
    const tb = b.time instanceof Date ? b.time.getTime() : Number.MAX_SAFE_INTEGER;
    return ta - tb;
  });

  // Select lowest 40 and assign to groups A–H (round-robin)
  const selected = recs.slice(0, PRIMARY_COUNT);
  selected.forEach((r, i) => {
    const g = GROUPS[i % GROUPS.length];
    r.group = g;
    r.cohort = cohortOf_(g); // A–D = Non-AI, E–H = AI
    r.rank = i + 1;
  });

  // Output to new/clean sheet
  const out = getOrCreateSheet_(ss, OUTPUT_SHEET_NAME);
  out.clear();

  const outHeader = ["Rank", "Email", "Score", "Group", "Cohort"];
  out.getRange(1, 1, 1, outHeader.length).setValues([outHeader]).setFontWeight("bold");

  const rowsOut = selected
    .sort((a, b) => {
      if (a.group !== b.group) return a.group.localeCompare(b.group);
      return a.rank - b.rank;
    })
    .map(r => [r.rank, r.email, r.score, r.group, r.cohort]);

  out.getRange(2, 1, rowsOut.length, outHeader.length).setValues(rowsOut);
  out.setFrozenRows(1);

  // Remove any existing filter to avoid "already has a filter" errors, then create a fresh one
  removeFilter_(out);
  out.getRange(1, 1, rowsOut.length + 1, outHeader.length).createFilter();

  autoResize_(out, outHeader.length);
  addGroupColors_(out, rowsOut.length);

  SpreadsheetApp.getActive().toast("Group Assignment (A–H, 5 per group) generated with group colors!");
}

/* ---------- Helpers ---------- */
function findSourceSheet_(ss, candidates) {
  for (const name of candidates) {
    const sh = ss.getSheetByName(name);
    if (sh) return sh;
  }
  const all = ss.getSheets();
  return all.find(s => /response/i.test(s.getName())) || all[0] || null;
}

function findHeaderIndex_(headerRow, candidates, allowMissing = false) {
  const lowered = headerRow.map(h => String(h).trim().toLowerCase());
  for (const cand of candidates) {
    const idx = lowered.indexOf(cand.toLowerCase());
    if (idx !== -1) return idx;
  }
  return allowMissing ? -1 : -1;
}

function parseScore_(val) {
  if (typeof val === "number") return val;
  const s = String(val || "").trim();
  if (!s) return NaN;
  const frac = s.match(/^(\d+(?:\.\d+)?)\s*\/\s*(\d+(?:\.\d+)?)$/);
  if (frac) return parseFloat(frac[1]);
  const perc = s.match(/^(\d+(?:\.\d+)?)\s*%$/);
  if (perc) return parseFloat(perc[1]);
  const num = parseFloat(s.replace(/[^\d.]/g, ""));
  return isNaN(num) ? NaN : num;
}

function getOrCreateSheet_(ss, name) {
  return ss.getSheetByName(name) || ss.insertSheet(name);
}

function autoResize_(sheet, colCount) {
  for (let c = 1; c <= colCount; c++) {
    try { sheet.autoResizeColumn(c); } catch(e) {}
  }
}

// A–D Non-AI; E–H AI
function cohortOf_(g) {
  const nonAI = new Set(["A","B","C","D"]);
  return nonAI.has(g) ? "Non-AI" : "AI";
}

/**
 * Remove any existing filter on the given sheet.
 */
function removeFilter_(sheet) {
  const f = sheet.getFilter();
  if (f) {
    try { f.remove(); } catch (e) {}
  }
}

/**
 * Colorizes each group's rows with a distinct pastel background.
 * Uses custom formulas anchored to the Group column (column D).
 */
function addGroupColors_(sheet, len) {
  if (len <= 0) return;

  // Data range: rows 2..(1+len), columns A..E
  const rng = sheet.getRange(2, 1, len, 5);

  // Pastel palette per group (A–H)
  const palette = {
    "A": "#FDE2E2", // soft red
    "B": "#FFE5CC", // soft orange
    "C": "#FFF7CC", // soft yellow
    "D": "#E7F4E4", // soft green
    "E": "#E0F7F7", // soft teal
    "F": "#E3F0FF", // soft blue
    "G": "#EFE3FF", // soft purple
    "H": "#FFE3F0"  // soft pink
  };

  // Build conditional formatting rules: formula checks Group column (D)
  const rules = [];
  const groupColLetter = "D"; // 4th column corresponds to "Group"

  Object.keys(palette).forEach(g => {
    const rule = SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied(`=$${groupColLetter}2="${g}"`)
      .setBackground(palette[g])
      .setRanges([rng])
      .build();
    rules.push(rule);
  });

  // Apply rules (replace existing to avoid stacking duplicates)
  sheet.setConditionalFormatRules(rules);
}
