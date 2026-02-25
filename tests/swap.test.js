'use strict';

const { assert } = require('chai');
const { getUniqueRows, getUniqueColumns } = require('../src/server/swap');

/**
 * Creates a lightweight mock of an Apps Script Range object.
 * Only implements the methods used by getUniqueRows / getUniqueColumns.
 */
function makeRange(startRow, startCol, numRows, numCols) {
  return {
    getRow: function() { return startRow; },
    getColumn: function() { return startCol; },
    getNumRows: function() { return numRows; },
    getNumColumns: function() { return numCols; },
  };
}

describe('getUniqueRows', function() {
  it('returns the single row from a one-cell range', function() {
    const ranges = [makeRange(3, 1, 1, 1)];
    assert.deepEqual(getUniqueRows(ranges), [3]);
  });

  it('returns all rows spanned by a multi-row range', function() {
    const ranges = [makeRange(2, 1, 3, 1)]; // rows 2, 3, 4
    assert.deepEqual(getUniqueRows(ranges), [2, 3, 4]);
  });

  it('returns unique sorted rows from non-contiguous ranges', function() {
    const ranges = [makeRange(1, 1, 1, 1), makeRange(5, 1, 1, 1)];
    assert.deepEqual(getUniqueRows(ranges), [1, 5]);
  });

  it('deduplicates rows that appear in multiple ranges', function() {
    // Two ranges in the same row (different columns)
    const ranges = [makeRange(3, 1, 1, 1), makeRange(3, 4, 1, 1)];
    assert.deepEqual(getUniqueRows(ranges), [3]);
  });

  it('returns rows in ascending order', function() {
    const ranges = [makeRange(10, 1, 1, 1), makeRange(2, 1, 1, 1)];
    assert.deepEqual(getUniqueRows(ranges), [2, 10]);
  });
});

describe('getUniqueColumns', function() {
  it('returns the single column from a one-cell range', function() {
    const ranges = [makeRange(1, 4, 1, 1)];
    assert.deepEqual(getUniqueColumns(ranges), [4]);
  });

  it('returns all columns spanned by a multi-column range', function() {
    const ranges = [makeRange(1, 2, 1, 3)]; // cols 2, 3, 4
    assert.deepEqual(getUniqueColumns(ranges), [2, 3, 4]);
  });

  it('returns unique sorted columns from non-contiguous ranges', function() {
    const ranges = [makeRange(1, 1, 1, 1), makeRange(1, 5, 1, 1)];
    assert.deepEqual(getUniqueColumns(ranges), [1, 5]);
  });

  it('deduplicates columns that appear in multiple ranges', function() {
    // Two ranges in the same column (different rows)
    const ranges = [makeRange(1, 3, 1, 1), makeRange(7, 3, 1, 1)];
    assert.deepEqual(getUniqueColumns(ranges), [3]);
  });

  it('returns columns in ascending order', function() {
    const ranges = [makeRange(1, 8, 1, 1), makeRange(1, 2, 1, 1)];
    assert.deepEqual(getUniqueColumns(ranges), [2, 8]);
  });
});

describe('getUniqueRows with empty input', function() {
  it('returns an empty array when given no ranges', function() {
    assert.deepEqual(getUniqueRows([]), []);
  });
});

describe('getUniqueColumns with empty input', function() {
  it('returns an empty array when given no ranges', function() {
    assert.deepEqual(getUniqueColumns([]), []);
  });
});
