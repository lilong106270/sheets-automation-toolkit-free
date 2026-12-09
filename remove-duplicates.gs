/**
 * Remove Duplicate Rows
 * Google Sheets Automation Toolkit — FREE EDITION — Script 03 of 14
 * ------------------------------------------------------------------
 * PURPOSE: Delete duplicate rows in the active sheet, keeping the first occurrence. Optional key columns.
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
const DEDUPE_CONFIG = { hasHeader: true, keyColumns: [] }; // empty = compare whole row

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Toolkit')
    .addItem('Remove duplicates (active sheet)', 'removeDuplicates')
    .addToUi();
}

function removeDuplicates() {
  const sh = SpreadsheetApp.getActiveSheet();
  const range = sh.getDataRange();
  const values = range.getValues();
  const start = DEDUPE_CONFIG.hasHeader ? 1 : 0;
  const seen = {}, out = [];
  if (DEDUPE_CONFIG.hasHeader && values.length) out.push(values[0]);
  for (let i = start; i < values.length; i++) {
    const row = values[i];
    const keyRow = DEDUPE_CONFIG.keyColumns.length ? DEDUPE_CONFIG.keyColumns.map(function(c){ return row[c]; }) : row;
    const key = keyRow.map(function(v){ return String(v); }).join('\u0001');
    if (!seen[key]) { seen[key] = true; out.push(row); }
  }
  range.clearContent();
  if (out.length) sh.getRange(1, 1, out.length, out[0].length).setValues(out);
  SpreadsheetApp.getUi().alert('Removed ' + (values.length - out.length) + ' duplicate row(s).');
}
