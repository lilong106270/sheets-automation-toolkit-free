/**
 * Clean Data: Trim, Whitespace & Case
 * Google Sheets Automation Toolkit — FREE EDITION — Script 04 of 14
 * ------------------------------------------------------------------
 * PURPOSE: Trim spaces, collapse repeated whitespace, and normalize case (lower/UPPER/Proper) for a selected range.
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
const CLEAN_CONFIG = { mode: 'proper' }; // 'lower' | 'upper' | 'proper' | 'trimOnly'

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Toolkit')
    .addItem('Clean selected range', 'cleanSelectedRange')
    .addToUi();
}

function properCase_(s) {
  return s.toLowerCase().replace(/(^|\s)\S/g, function(m){ return m.toUpperCase(); });
}

function cleanSelectedRange() {
  const range = SpreadsheetApp.getActiveRange();
  const values = range.getValues().map(function(row) {
    return row.map(function(c) {
      if (typeof c !== 'string') return c;
      let s = c.replace(/\s+/g, ' ').trim();
      if (CLEAN_CONFIG.mode === 'lower') s = s.toLowerCase();
      if (CLEAN_CONFIG.mode === 'upper') s = s.toUpperCase();
      if (CLEAN_CONFIG.mode === 'proper') s = properCase_(s);
      return s;
    });
  });
  range.setValues(values);
}
