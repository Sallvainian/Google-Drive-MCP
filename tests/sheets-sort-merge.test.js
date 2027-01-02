// tests/sheets-sort-merge.test.js
// Sorting, find and replace, and merging spreadsheet cells without losing values.
import { fake, loadServer } from './fake-google-helpers.js';
import assert from 'node:assert';
import { beforeEach, describe, it } from 'node:test';

const SHEETS = { sheets: [{ properties: { sheetId: 0, title: 'Main' } }, { properties: { sheetId: 7, title: 'Notes' } }] };
const get = fake(SHEETS);
const batchUpdate = fake();
const readValues = fake();
const { tools, call } = await loadServer({
  sheets: { spreadsheets: { get, batchUpdate, values: { batchGetByDataFilter: readValues } } },
});
const sent = () => batchUpdate.requests().map((request) => request.requestBody.requests);

beforeEach(() => {
  for (const fn of [get, batchUpdate, readValues]) fn.reset();
});

it('the four tools are in the default sheets group', () => {
  for (const name of ['sortRange', 'findReplace', 'mergeCells', 'unmergeCells']) assert.ok(tools.has(name), name);
});

describe('sortRange', () => {
  const sort = (args) => call('sortRange', { spreadsheetId: 's', range: 'Notes!B2:D9', ...args });

  it('sorts by column letters counted from column A', async () => {
    const out = await sort({ sortBy: [{ column: 'c', descending: true }, { column: 'B' }] });
    assert.deepStrictEqual(sent(), [[{ sortRange: {
      range: { sheetId: 7, startRowIndex: 1, endRowIndex: 9, startColumnIndex: 1, endColumnIndex: 4 },
      sortSpecs: [{ dimensionIndex: 2, sortOrder: 'DESCENDING' }, { dimensionIndex: 1, sortOrder: 'ASCENDING' }],
    } }]]);
    assert.equal(out, 'Sorted Notes!B2:D9 by C descending, then B ascending.');
  });

  it('refuses a column outside the range', async () => {
    for (const column of ['A', 'E']) {
      await assert.rejects(sort({ sortBy: [{ column }] }), /is outside Notes!B2:D9\. Nothing was sorted/);
    }
    assert.equal(sent().length, 0);
  });

  it('reports a refusal by Google', async () => {
    batchUpdate.fail(403);
    await assert.rejects(sort({ sortBy: [{ column: 'B' }] }), /Permission denied/);
  });
});

describe('findReplace', () => {
  const replace = (args) => call('findReplace', { spreadsheetId: 's', find: 'a', replacement: '', ...args });

  it('sends one scope and the chosen options', async () => {
    batchUpdate.answer({ replies: [{ findReplace: { occurrencesChanged: 5, valuesChanged: 2, formulasChanged: 1, sheetsChanged: 1 } }] });
    assert.equal(await replace({ range: 'Notes!A1:B2', matchCase: true, includeFormulas: true }), 'Replaced 5 occurrence(s) in 3 cell(s) on 1 sheet(s).');
    await replace({ sheetName: 'Main' });
    await replace({ allSheets: true });
    assert.deepStrictEqual(sent().map(([request]) => request.findReplace), [
      { find: 'a', replacement: '', matchCase: true, includeFormulas: true,
        range: { sheetId: 7, startRowIndex: 0, endRowIndex: 2, startColumnIndex: 0, endColumnIndex: 2 } },
      { find: 'a', replacement: '', sheetId: 0 },
      { find: 'a', replacement: '', allSheets: true },
    ]);
  });

  it('refuses to guess the scope', async () => {
    for (const scope of [{}, { allSheets: false }, { range: 'A1', allSheets: true }, { range: 'A1', sheetName: 'Main' }]) {
      await assert.rejects(replace(scope), /exactly one of range, sheetName or allSheets/);
    }
    assert.equal(sent().length, 0);
  });

  it('says when nothing matched', async () => {
    batchUpdate.answer({ replies: [{ findReplace: {} }] });
    assert.match(await replace({ allSheets: true }), /No matches for "a"\. Nothing was changed/);
  });
});

describe('mergeCells', () => {
  const merge = (args) => call('mergeCells', { spreadsheetId: 's', range: 'Notes!B2:D3', ...args });
  const values = (...rows) => readValues.answer({ valueRanges: [{ valueRange: { values: rows } }] });
  const gridRange = { sheetId: 7, startRowIndex: 1, endRowIndex: 3, startColumnIndex: 1, endColumnIndex: 4 };

  it('merges when only the top-left cell has a value, after checking that exact range as formulas', async () => {
    values(['Title', '', ''], []);
    assert.equal(await merge(), 'Merged Notes!B2:D3.');
    assert.deepStrictEqual(readValues.requests(), [
      { spreadsheetId: 's', requestBody: { dataFilters: [{ gridRange }], valueRenderOption: 'FORMULA' } },
    ]);
    assert.deepStrictEqual(sent(), [[{ mergeCells: { range: gridRange, mergeType: 'MERGE_ALL' } }]]);
  });

  it('refuses and names the cells that would be lost', async () => {
    values(['Title', '', 0], ['', false]);
    await assert.rejects(merge(), /discard the contents of 2 cell\(s\): D2, C3\. Nothing was merged/);
    values(['', '=IF(A1,"x","")']);
    await assert.rejects(merge(), /1 cell\(s\): C2/);
    assert.equal(sent().length, 0);
  });

  it('merges over values only with allowDataLoss, and says how many were lost', async () => {
    values(['Title', 'x'], ['y']);
    assert.equal(await merge({ allowDataLoss: true }), 'Merged Notes!B2:D3. Only one value is kept, so check the result: up to 2 cell(s) lost their contents.');
    assert.equal(sent().length, 1);
  });

  it('keeps the first cell of each row or column for those merge types', async () => {
    values(['a'], ['b']);
    await merge({ mergeType: 'MERGE_ROWS' });
    await assert.rejects(merge({ mergeType: 'MERGE_COLUMNS' }), /1 cell\(s\): B3/);
    values(['a', 'b', 'c']);
    await merge({ mergeType: 'MERGE_COLUMNS' });
    await assert.rejects(merge({ mergeType: 'MERGE_ROWS' }), /2 cell\(s\): C2, D2/);
    assert.deepStrictEqual(sent().map(([request]) => request.mergeCells.mergeType), ['MERGE_ROWS', 'MERGE_COLUMNS']);
  });

  it('merges nothing when the check itself fails', async () => {
    readValues.fail(500, 'down');
    await assert.rejects(merge({ allowDataLoss: true }), /nothing was merged: down/);
    assert.equal(sent().length, 0);
  });
});

describe('unmergeCells', () => {
  it('sends the range, on the first sheet by default', async () => {
    await call('unmergeCells', { spreadsheetId: 's', range: 'A1:B1' });
    assert.deepStrictEqual(sent(), [[{ unmergeCells: {
      range: { sheetId: 0, startRowIndex: 0, endRowIndex: 1, startColumnIndex: 0, endColumnIndex: 2 },
    } }]]);
  });

  it('refuses an unknown sheet', async () => {
    await assert.rejects(call('unmergeCells', { spreadsheetId: 's', range: 'Gone!A1:B1' }), /Sheet "Gone" not found/);
    assert.equal(sent().length, 0);
  });
});
