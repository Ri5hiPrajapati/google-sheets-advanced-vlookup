/*************************************************************
 * ADVANCED VLOOKUP AUTOMATION — dynamic adjacent columns
 *
 * LAYOUT (for N adjacent columns):
 *   A            = Match 1            (source key, you type/paste)
 *   B .. (N+1)   = Adjucent 1..N      (source values, you paste)
 *   (N+2)        = Match 2            (search key, you type/paste)
 *   (N+3)..(2N+2)= Adjucent output    (script fills via lookup)
 *   Default N = 5.  Total width = 2N+2.
 *
 * HOW N IS DECIDED (no hidden state — the header row IS the source of truth):
 *   - Paste a SOURCE block starting in column A2: N becomes (paste width − 1).
 *       i.e. column A = Match 1 key, the rest = adjacent data.
 *       e.g. paste A2:G... (7 wide) -> N = 6.
 *   - Or set it manually via the menu: Vlookup Tools > Set adjacent columns (N).
 *   - Then paste/type your Match 2 search keys into the Match 2 column.
 *
 * ONE-TIME SETUP:
 *   New Sheet > Extensions > Apps Script > paste this > Run > setupSheet > authorize.
 *
 * NOTE: If you mean "a 6-wide paste = 6 adjacent columns" (column A counted as
 *       data), change ONE line in onEdit:  n = width - 1;  ->  n = width;
 *************************************************************/

const CONFIG = {
  FILE_NAME: "Advanced Vlookup Automation with multiple adjacent columns",
  MAIN_SHEET: "Sheet3",
  SCRATCH_SHEETS: ["Sheet2", "Sheet9", "Sheet1", "rough work1", "Rough with formula", "Rough work2"],
  DEFAULT_ADJ: 5,   // default number of adjacent columns
  MAX_ADJ: 26       // sanity cap
};

/*================= N HELPERS (read from header row) =================*/

/** Builds the header array for a given N. */
function buildHeaders(n) {
  const h = ["Match 1"];
  for (let i = 1; i <= n; i++) h.push("Adjucent column " + i);
  h.push("Match 2");
  for (let i = 1; i <= n; i++) h.push("Adjucent column " + i + " output");
  return h; // length = 2n + 2
}

/** Reads current N back from the header row (counts "...output" headers). */
function getAdjN(sheet) {
  const lastCol = sheet.getLastColumn();
  if (lastCol < 2) return CONFIG.DEFAULT_ADJ;
  const row1 = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  const outputs = row1.filter(h => typeof h === "string" && /output\s*$/i.test(h)).length;
  return outputs >= 1 ? outputs : CONFIG.DEFAULT_ADJ;
}

function clampN(n) {
  return Math.max(1, Math.min(CONFIG.MAX_ADJ, Math.floor(n)));
}

/*================= SETUP / MENU =================*/

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("Vlookup Tools")
    .addItem("Initialize / Set up sheet", "setupSheet")
    .addItem("Set adjacent columns (N)...", "setAdjacentColumnsDialog")
    .addItem("Refresh now", "refreshNow")
    .addToUi();
}

/** One-time bootstrap: rename file, build tabs in order, lay out Sheet3 at default N. */
function setupSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  ss.rename(CONFIG.FILE_NAME);
  ensureSheetStructure(ss);

  const main = ss.getSheetByName(CONFIG.MAIN_SHEET);
  ss.setActiveSheet(main);
  processMain(main, CONFIG.DEFAULT_ADJ);

  ss.toast('Set up "' + CONFIG.FILE_NAME + '". Adjacent columns: ' + CONFIG.DEFAULT_ADJ + '.', "Ready", 6);
  Logger.log("setupSheet complete.");
}

/** Manual override of N via a prompt. */
function setAdjacentColumnsDialog() {
  const ui = SpreadsheetApp.getUi();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(CONFIG.MAIN_SHEET);
  if (!sheet) { ui.alert(CONFIG.MAIN_SHEET + " not found. Run setup first."); return; }

  const cur = getAdjN(sheet);
  const resp = ui.prompt("Adjacent columns",
    "Current: " + cur + ". Enter a number 1-" + CONFIG.MAX_ADJ + ":", ui.ButtonSet.OK_CANCEL);
  if (resp.getSelectedButton() !== ui.Button.OK) return;

  const v = parseInt(resp.getResponseText(), 10);
  if (isNaN(v) || v < 1 || v > CONFIG.MAX_ADJ) { ui.alert("Invalid number."); return; }

  processMain(sheet, clampN(v));
  ss.toast("Adjacent columns set to " + clampN(v) + ".", "OK", 5);
}

function refreshNow() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.MAIN_SHEET);
  if (sheet) processMain(sheet, getAdjN(sheet));
}

/** Ensures MAIN_SHEET + each SCRATCH_SHEET exists, in listed order. */
function ensureSheetStructure(ss) {
  const order = [CONFIG.MAIN_SHEET].concat(CONFIG.SCRATCH_SHEETS);
  for (let i = 0; i < order.length; i++) {
    const name = order[i];
    let sh = ss.getSheetByName(name);
    if (!sh) ss.insertSheet(name, i);
    else { ss.setActiveSheet(sh); ss.moveActiveSheet(i + 1); }
  }
}

/*================= AUTOMATION TRIGGER =================*/

function onEdit(e) {
  if (!e) { Logger.log("onEdit without event object."); return; }
  const sheet = e.range.getSheet();
  if (sheet.getName() !== CONFIG.MAIN_SHEET) return;

  let n = getAdjN(sheet);

  // A SOURCE paste starting in column A redefines N (= width - 1).
  // Guard against select-all-delete: only when the range actually has content
  // and the width is within sane bounds.
  const col = e.range.getColumn();
  const width = e.range.getWidth();
  if (col === 1 && width >= 2 && width <= CONFIG.MAX_ADJ + 1 && rangeHasContent(e.range)) {
    n = clampN(width - 1);   // <-- change to `n = clampN(width);` if column A counts as data
  }

  processMain(sheet, n);
}

function rangeHasContent(range) {
  return range.getValues().some(row => row.some(c => c !== "" && c !== null));
}

/*================= MAIN PIPELINE =================*/

function processMain(sheet, n) {
  n = clampN(n);
  ensureHeaders(sheet, n);
  clearOutput(sheet, n);
  performLookup(sheet, n);
  formatSheet(sheet);

  // If only the header row exists, fit all layout columns to data.
  if (sheet.getLastRow() <= 1) {
    sheet.autoResizeColumns(1, 2 * n + 2);
    Logger.log("Blank sheet: layout columns resized to fit.");
  }
  Logger.log("Main pipeline complete (N=" + n + ").");
}

/** Writes the header row for N and clears any orphan headers to the right. */
function ensureHeaders(sheet, n) {
  const headers = buildHeaders(n);
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  const lastCol = sheet.getLastColumn();
  if (lastCol > headers.length) {
    sheet.getRange(1, headers.length + 1, 1, lastCol - headers.length).clearContent();
  }
  Logger.log("Headers set for N=" + n + " (width " + headers.length + ").");
}

/** Clears the output columns (N+3 .. 2N+2) below the header row. */
function clearOutput(sheet, n) {
  const headerRows = 1;
  const lastRow = sheet.getLastRow();
  const outStart = n + 3;
  if (lastRow > headerRows) {
    sheet.getRange(headerRows + 1, outStart, lastRow - headerRows, n).clearContent();
    Logger.log("Cleared output cols " + outStart + ".." + (2 * n + 2) + ".");
  }
}

/**
 * Cleaned, case-insensitive lookup: Match 2 (col N+2) against Match 1 (col A),
 * outputting adjacent values (cols 2..N+1) into output cols (N+3..2N+2).
 * Duplicate Match 1 keys: FIRST occurrence wins, with a toast warning.
 */
function performLookup(sheet, n) {
  const headerRows = 1;
  const lastRow = sheet.getLastRow();
  if (lastRow < headerRows + 1) { Logger.log("No data below header."); return; }
  const numRows = lastRow - headerRows;

  const keyData    = sheet.getRange(headerRows + 1, 1,     numRows, 1).getDisplayValues(); // A
  const valuesData = sheet.getRange(headerRows + 1, 2,     numRows, n).getDisplayValues(); // 2..N+1
  const searchData = sheet.getRange(headerRows + 1, n + 2, numRows, 1).getDisplayValues(); // N+2

  const lookupMap = new Map();
  const dupSeen = new Map(); // keyLower -> { count, sample }
  for (let i = 0; i < keyData.length; i++) {
    const key = keyData[i][0];
    if (!key) continue;
    const cleaned = cleanName(key);
    if (!cleaned) continue;
    const keyLower = cleaned.toLowerCase();
    if (lookupMap.has(keyLower)) {
      const prev = dupSeen.get(keyLower);
      if (prev) prev.count++; else dupSeen.set(keyLower, { count: 2, sample: key });
    } else {
      lookupMap.set(keyLower, valuesData[i]); // keep first row
    }
  }
  Logger.log("Lookup map: " + lookupMap.size + " unique keys.");

  if (dupSeen.size > 0) {
    const sample = Array.from(dupSeen.values()).slice(0, 3).map(d => d.sample).join(", ");
    SpreadsheetApp.getActiveSpreadsheet().toast(
      dupSeen.size + ' duplicate key(s) in "Match 1". First occurrence used. e.g.: ' + sample,
      "Duplicate keys", 8);
  }

  const out = [];
  for (let i = 0; i < searchData.length; i++) {
    const blank = new Array(n).fill("");
    const sv = searchData[i][0];
    if (!sv) { out.push(blank); continue; }
    const cleaned = cleanName(sv);
    if (!cleaned) { out.push(blank); continue; }
    const svLower = cleaned.toLowerCase();
    out.push(lookupMap.has(svLower) ? lookupMap.get(svLower) : blank);
  }

  if (out.length > 0) {
    sheet.getRange(headerRows + 1, n + 3, out.length, n).setValues(out);
    Logger.log("Lookup written to cols " + (n + 3) + ".." + (2 * n + 2) + ".");
  }
}

/*================= NAME CLEANING =================*/

function cleanName(name) {
  if (name === null || typeof name === "undefined") return "";
  const nameStr = typeof name !== "string" ? String(name) : name;
  return nameStr
    .replace(/^(Mr|Mrs|Ms|Miss|Dr|Prof|Sir|Madam|Lord|Lady)\.?\s*/i, "")
    .replace(/[^\p{L}\p{N}\s]/gu, "")
    .replace(/\s+/g, " ")
    .trim();
}

/*================= FORMATTING (data-range aware, unchanged logic) =================*/

function formatSheet(sheet) {
  const headerRows = 1;
  let lastColumn = sheet.getLastColumn();
  const maxRows = sheet.getMaxRows();

  if (maxRows > headerRows && lastColumn > 0) {
    sheet.getRange(headerRows + 1, 1, maxRows - headerRows, lastColumn)
      .clear({ formatOnly: true, contentsOnly: false });
  }

  SpreadsheetApp.flush();
  const dataRange = sheet.getDataRange();
  const currentLastColumn = dataRange.getLastColumn();
  const currentLastRow = dataRange.getLastRow();
  lastColumn = Math.max(lastColumn, currentLastColumn);

  if (currentLastRow === 0 || currentLastColumn === 0) {
    Logger.log("Sheet empty after processing. Skipping formatting.");
    return;
  }

  sheet.getRange(1, 1, currentLastRow, currentLastColumn)
    .setFontFamily("Times New Roman")
    .setFontSize(12)
    .setVerticalAlignment("center")
    .setHorizontalAlignment("center")
    .setFontColor("black")
    .setBackground(null);

  const data = sheet.getRange(1, 1, currentLastRow, currentLastColumn).getValues();
  let lastDataRow = 0;
  for (let i = data.length - 1; i >= 0; i--) {
    if (data[i].some(cell => cell !== null && cell !== "")) { lastDataRow = i + 1; break; }
  }
  if (lastDataRow === 0) { Logger.log("No data rows. Skipping borders."); return; }

  const borderStyle = SpreadsheetApp.BorderStyle.SOLID_THIN;
  const borderColor = "#000000";

  if (maxRows > 0 && currentLastColumn > 0) {
    sheet.getRange(1, 1, maxRows, currentLastColumn).setBorder(null, null, null, null, null, null);
  }
  sheet.getRange(1, 1, headerRows, currentLastColumn)
    .setBorder(true, true, true, true, true, true, borderColor, borderStyle);

  if (lastDataRow > headerRows) {
    sheet.getRange(headerRows + 1, 1, lastDataRow - headerRows, currentLastColumn)
      .setBorder(true, true, true, true, true, true, borderColor, borderStyle);
  }
  Logger.log("Formatting done up to row " + lastDataRow + ".");
}
