/**
 * Highlight Duplicate Values
 * Google Sheets Automation Toolkit — FREE EDITION — Script 09 of 14
 * ------------------------------------------------------------------
 * PURPOSE: Highlight cells in the selected column whose value appears more than once.
 *
 * INSTALL (3 steps):
 *   1. In your spreadsheet: Extensions > Apps Script.
 *   2. Delete the default code, paste this whole file, and save.
 *   3. Reload the spreadsheet — a "Toolkit" menu appears (or run the
 *      main function once from the editor).
 *
 * AUTHORIZATION: The first run asks you to authorize the scopes this
 * script needs (spreadsheets, and Drive/Gmail only where stated).
 * This is a standard Google prompt for your own script running in
 * your own account. No data leaves your Google account.
 *
 * CONFIG: Edit the CONFIG block below before first use.
 * LICENSE: MIT (free edition). This is 1 of 3 free scripts; the full
 * toolkit has 14: https://buy.stripe.com/eVq6oGaA141D7xd0BkbAs05
 */
const HL_CONFIG = { columnIndex: 1, color: '#f4cccc', hasHeader: true }; // 1-based column on the active sheet

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Toolkit')
    .addItem('Highlight duplicates', 'highlightDuplicates')
    .addItem('Clear highlight', 'clearHighlight')
    .addToUi();
}

function highlightDuplicates() {
  const sh = SpreadsheetApp.getActiveSheet();
  const startRow = HL_CONFIG.hasHeader ? 2 : 1;
  const lastRow = sh.getLastRow();
  if (lastRow < startRow) return;
  const range = sh.getRange(startRow, HL_CONFIG.columnIndex, lastRow - startRow + 1, 1);
  const values = range.getValues(), counts = {};
  values.forEach(function(r){ const k = String(r[0]); counts[k] = (counts[k] || 0) + 1; });
  const colors = values.map(function(r){ return [counts[String(r[0])] > 1 && String(r[0]) !== '' ? HL_CONFIG.color : null]; });
  range.setBackgrounds(colors);
}

function clearHighlight() {
  const sh = SpreadsheetApp.getActiveSheet();
  sh.getRange(1, HL_CONFIG.columnIndex, sh.getLastRow(), 1).setBackground(null);
}
