'use strict';

/**
 * Returns a sorted array of unique row numbers covered by the given ranges.
 * Works with real Apps Script Range objects or mock objects in tests.
 *
 * @param {Array<{getRow: Function, getNumRows: Function}>} ranges
 * @returns {number[]}
 */
function getUniqueRows(ranges) {
  var rowSet = new Set();

  for (var i = 0; i < ranges.length; i++) {
    var startRow = ranges[i].getRow();
    var numRows = ranges[i].getNumRows();

    for (var r = 0; r < numRows; r++) {
      rowSet.add(startRow + r);
    }
  }

  return Array.from(rowSet).sort(function(a, b) { return a - b; });
}

/**
 * Returns a sorted array of unique column numbers covered by the given ranges.
 * Works with real Apps Script Range objects or mock objects in tests.
 *
 * @param {Array<{getColumn: Function, getNumColumns: Function}>} ranges
 * @returns {number[]}
 */
function getUniqueColumns(ranges) {
  var colSet = new Set();

  for (var i = 0; i < ranges.length; i++) {
    var startCol = ranges[i].getColumn();
    var numCols = ranges[i].getNumColumns();

    for (var c = 0; c < numCols; c++) {
      colSet.add(startCol + c);
    }
  }

  return Array.from(colSet).sort(function(a, b) { return a - b; });
}

/**
 * Flattens an array of Range objects into individual single-cell Range objects.
 * Used by swapCells to count and access each selected cell individually.
 *
 * @param {GoogleAppsScript.Spreadsheet.Sheet} sheet
 * @param {GoogleAppsScript.Spreadsheet.Range[]} ranges
 * @returns {GoogleAppsScript.Spreadsheet.Range[]}
 */
function flattenToCells(sheet, ranges) {
  var cells = [];

  for (var i = 0; i < ranges.length; i++) {
    var startRow = ranges[i].getRow();
    var startCol = ranges[i].getColumn();
    var numRows = ranges[i].getNumRows();
    var numCols = ranges[i].getNumColumns();

    for (var r = 0; r < numRows; r++) {
      for (var c = 0; c < numCols; c++) {
        cells.push(sheet.getRange(startRow + r, startCol + c));
      }
    }
  }

  return cells;
}

/**
 * Swaps the values of exactly two selected cells.
 * Supports contiguous (drag) and non-contiguous (Ctrl+click) selections.
 *
 * @returns {{ success: string } | { error: string }}
 */
function swapCells() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  var rangeList = sheet.getActiveRangeList();

  if (!rangeList) {
    return { error: 'No cells selected.' };
  }

  var cells = flattenToCells(sheet, rangeList.getRanges());

  if (cells.length !== 2) {
    return { error: 'Select exactly 2 cells. You selected ' + cells.length + '.' };
  }

  var temp = cells[0].getValues();
  cells[0].setValues(cells[1].getValues());
  cells[1].setValues(temp);

  return { success: 'Cells swapped.' };
}

/**
 * Swaps the values of exactly two selected rows.
 * The selection can touch either row (or both) in any columns.
 * Only values are swapped — formatting is left unchanged.
 *
 * @returns {{ success: string } | { error: string }}
 */
function swapRows() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  var rangeList = sheet.getActiveRangeList();

  if (!rangeList) {
    return { error: 'No cells selected.' };
  }

  var uniqueRows = getUniqueRows(rangeList.getRanges());

  if (uniqueRows.length !== 2) {
    return { error: 'Select cells in exactly 2 rows. You selected ' + uniqueRows.length + ' row(s).' };
  }

  var lastCol = sheet.getLastColumn();

  if (lastCol === 0) {
    return { error: 'The sheet is empty.' };
  }

  var rowA = sheet.getRange(uniqueRows[0], 1, 1, lastCol);
  var rowB = sheet.getRange(uniqueRows[1], 1, 1, lastCol);

  var temp = rowA.getValues();
  rowA.setValues(rowB.getValues());
  rowB.setValues(temp);

  return { success: 'Rows ' + uniqueRows[0] + ' and ' + uniqueRows[1] + ' swapped.' };
}

/**
 * Swaps the values of exactly two selected columns.
 * The selection can touch either column (or both) in any rows.
 * Only values are swapped — formatting is left unchanged.
 *
 * @returns {{ success: string } | { error: string }}
 */
function swapColumns() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  var rangeList = sheet.getActiveRangeList();

  if (!rangeList) {
    return { error: 'No cells selected.' };
  }

  var uniqueCols = getUniqueColumns(rangeList.getRanges());

  if (uniqueCols.length !== 2) {
    return { error: 'Select cells in exactly 2 columns. You selected ' + uniqueCols.length + ' column(s).' };
  }

  var lastRow = sheet.getLastRow();

  if (lastRow === 0) {
    return { error: 'The sheet is empty.' };
  }

  var colA = sheet.getRange(1, uniqueCols[0], lastRow, 1);
  var colB = sheet.getRange(1, uniqueCols[1], lastRow, 1);

  var temp = colA.getValues();
  colA.setValues(colB.getValues());
  colB.setValues(temp);

  return { success: 'Columns ' + uniqueCols[0] + ' and ' + uniqueCols[1] + ' swapped.' };
}

// Export pure helpers for Node.js unit testing.
// This block does not execute inside Apps Script (no `module` global there).
if (typeof module !== 'undefined') {
  module.exports = { getUniqueRows, getUniqueColumns };
}
