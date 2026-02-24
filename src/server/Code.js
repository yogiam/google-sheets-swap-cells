'use strict';

/**
 * Runs when the spreadsheet is opened.
 * Registers the add-on menu under Extensions > Swap Cells.
 *
 * @param {Object} e - The open event (may be undefined in dev/test mode)
 */
function onOpen(e) {
  SpreadsheetApp.getUi()
    .createAddonMenu()
    .addItem('Swap Cells', 'swapCellsFromMenu')
    .addItem('Swap Rows', 'swapRowsFromMenu')
    .addItem('Swap Columns', 'swapColumnsFromMenu')
    .addSeparator()
    .addItem('Open Sidebar', 'openSidebar')
    .addToUi();
}

/**
 * Runs when the add-on is installed.
 * Calls onOpen so the menu is available immediately without a page reload.
 *
 * @param {Object} e - The install event
 */
function onInstall(e) {
  onOpen(e);
}

/**
 * Opens the Swap Cells sidebar panel.
 */
function openSidebar() {
  var html = HtmlService.createHtmlOutputFromFile('client/sidebar')
    .setTitle('Swap Cells')
    .setWidth(300);
  SpreadsheetApp.getUi().showSidebar(html);
}

/**
 * Menu wrapper for swapCells.
 * Shows an alert dialog if validation fails (menus have no status area).
 */
function swapCellsFromMenu() {
  var result = swapCells();
  if (result.error) {
    SpreadsheetApp.getUi().alert('Swap Cells', result.error, SpreadsheetApp.getUi().ButtonSet.OK);
  }
}

/**
 * Menu wrapper for swapRows.
 */
function swapRowsFromMenu() {
  var result = swapRows();
  if (result.error) {
    SpreadsheetApp.getUi().alert('Swap Rows', result.error, SpreadsheetApp.getUi().ButtonSet.OK);
  }
}

/**
 * Menu wrapper for swapColumns.
 */
function swapColumnsFromMenu() {
  var result = swapColumns();
  if (result.error) {
    SpreadsheetApp.getUi().alert('Swap Columns', result.error, SpreadsheetApp.getUi().ButtonSet.OK);
  }
}
