// tests/docs-comments-headers-merge.test.js
// Pinned comments, headers, footers, footnotes, and merging table cells.
import { fake, loadServer } from './fake-google-helpers.js';
import assert from 'node:assert';
import { beforeEach, describe, it } from 'node:test';

const get = fake();
const batchUpdate = fake();
const { tools, call } = await loadServer({ docs: { documents: { get, batchUpdate } } });

const bodies = () => batchUpdate.requests().map((request) => request.requestBody);
const sent = () => bodies().map((body) => body.requests);
const SUGGEST = { writeMode: 'SUGGEST' };

beforeEach(() => {
  get.reset();
  batchUpdate.reset();
  batchUpdate.answer({ commentUpdateState: 'ALL_SAVED' });
});

describe('addComment', () => {
  const comment = { documentId: 'd', startIndex: 5, endIndex: 9, commentText: 'Check this' };
  const saved = (commentUpdateState = 'ALL_SAVED') => batchUpdate.answer({
    commentUpdateState,
    replies: [{ insertComment: { commentThread: { commentId: 'c1', plainTextQuote: 'word' } } }],
  });

  it('pins the comment to the exact range through the Docs API, never as a suggestion', async () => {
    saved();
    const result = await call('addComment', comment);
    assert.deepStrictEqual(bodies(), [
      { requests: [{ insertComment: { content: 'Check this', range: { startIndex: 5, endIndex: 9 } } }] },
    ]);
    assert.equal(result, 'Comment added successfully. Comment ID: c1\nPinned to: "word"');
    assert.equal('suggest' in tools.get('addComment').parameters.shape, false);
  });

  it('passes the tab and the assignee', async () => {
    saved();
    get.answer({ tabs: [{ tabProperties: { tabId: 't1' }, documentTab: { body: {} } }] });
    await call('addComment', { ...comment, tabId: 't1', assigneeEmailAddress: 'a@example.com' });
    assert.deepStrictEqual(sent()[0][0].insertComment, {
      content: 'Check this',
      range: { startIndex: 5, endIndex: 9, tabId: 't1' },
      assigneeEmailAddress: 'a@example.com',
    });
  });

  it('writes nothing for an unknown tab', async () => {
    get.answer({ tabs: [{ tabProperties: { tabId: 't1' }, documentTab: { body: {} } }] });
    await assert.rejects(call('addComment', { ...comment, tabId: 'nope' }), /Tab with ID "nope" not found/);
    assert.equal(sent().length, 0);
  });

  it('fails when Google does not confirm that the comment was saved', async () => {
    saved('ALL_FAILED_UNKNOWN_REASON');
    await assert.rejects(call('addComment', comment), /did not confirm.*ALL_FAILED_UNKNOWN_REASON/);
  });
});

describe('setHeaderOrFooter', () => {
  const paragraph = (endIndex, ...elements) => ({ endIndex, paragraph: { elements } });
  const run = (content) => ({ textRun: { content } });
  const withHeader = (...content) => get.answer({ documentStyle: { defaultHeaderId: 'h1' }, headers: { h1: { content } } });
  const set = (args = {}) => call('setHeaderOrFooter', { documentId: 'd', type: 'header', text: 'New', ...args });

  it('creates a missing header, then writes into the ID Google returns, both as suggestions', async () => {
    batchUpdate.answer(({ requestBody }) => ({
      commentUpdateState: 'ALL_SAVED',
      replies: [requestBody.requests[0].createHeader ? { createHeader: { headerId: 'h9' } } : {}],
    }));
    assert.match(await set(), /^Added a header\.[\s\S]*Saved as suggestions/);
    assert.deepStrictEqual(bodies(), [
      { requests: [{ createHeader: { type: 'DEFAULT' } }], writeControl: SUGGEST },
      { requests: [{ insertText: { endOfSegmentLocation: { segmentId: 'h9' }, text: 'New' } }], writeControl: SUGGEST },
    ]);
    assert.equal(get.requests()[0].suggestionsViewMode, 'SUGGESTIONS_INLINE');
  });

  it('creates a footer in a named tab', async () => {
    get.answer({ tabs: [{ tabProperties: { tabId: 't1' }, documentTab: { documentStyle: { defaultHeaderId: 'h1' } } }] });
    batchUpdate.answer({ commentUpdateState: 'ALL_SAVED', replies: [{ createFooter: { footerId: 'f1' } }] });
    await set({ type: 'footer', tabId: 't1', suggest: false });
    assert.deepStrictEqual(bodies(), [
      { requests: [{ createFooter: { type: 'DEFAULT', sectionBreakLocation: { index: 0, tabId: 't1' } } }] },
      { requests: [{ insertText: { endOfSegmentLocation: { segmentId: 'f1', tabId: 't1' }, text: 'New' } }] },
    ]);
  });

  it('refuses to touch existing text until told to replace or append', async () => {
    withHeader(paragraph(9, run('Old text'), { inlineObjectElement: {} }));
    await assert.rejects(set(), /already has a header: "Old text" and 1 item\(s\) that are not text.*Nothing was changed/);
    assert.equal(sent().length, 0);
  });

  it('replaces all the text except the last newline', async () => {
    withHeader(paragraph(4, run('Old\n')), paragraph(9, run('line\n')));
    assert.match(await set({ mode: 'replace' }), /^Replaced the header\. It was: "Old\nline"/);
    assert.deepStrictEqual(sent(), [[
      { deleteContentRange: { range: { startIndex: 0, endIndex: 8, segmentId: 'h1' } } },
      { insertText: { location: { index: 0, segmentId: 'h1' }, text: 'New' } },
    ]]);
  });

  it('appends on a new line and deletes nothing', async () => {
    withHeader(paragraph(5, run('Old\n')));
    await set({ mode: 'append' });
    assert.deepStrictEqual(sent(), [[{ insertText: { endOfSegmentLocation: { segmentId: 'h1' }, text: '\nNew' } }]]);
  });

  it('fills an existing empty header without creating another', async () => {
    withHeader(paragraph(1, run('\n')));
    await set();
    assert.deepStrictEqual(sent(), [[{ insertText: { endOfSegmentLocation: { segmentId: 'h1' }, text: 'New' } }]]);
  });

  it('reuses a header that is still a pending suggestion', async () => {
    get.answer({
      suggestedDocumentStyleChanges: { s1: { documentStyle: { defaultHeaderId: 'h5' } } },
      headers: { h5: { content: [paragraph(5, run('Old\n'))] } },
    });
    await assert.rejects(set(), /already has a header/);
    assert.equal(sent().length, 0);
  });

  it('says so when the header was added but its text was not', async () => {
    batchUpdate.answer(({ requestBody }) => {
      if (requestBody.requests[0].insertText) throw Object.assign(new Error('boom'), { code: 500 });
      return { commentUpdateState: 'ALL_SAVED', replies: [{ createHeader: { headerId: 'h9' } }] };
    });
    await assert.rejects(set(), /An empty header was added, but its text was not: .*boom/);
  });

  it('warns about a separate first page header and a pageless Doc', async () => {
    get.answer({
      documentStyle: { defaultHeaderId: 'h1', useFirstPageHeaderFooter: true, documentFormat: { documentMode: 'PAGELESS' } },
      headers: { h1: { content: [paragraph(1, run('\n'))] } },
    });
    assert.match(await set(), /first page has its own header.*pageless/);
  });
});

describe('insertFootnote', () => {
  it('creates the mark, then writes the note after the space Google puts there', async () => {
    batchUpdate.answer({ commentUpdateState: 'ALL_SAVED', replies: [{ createFootnote: { footnoteId: 'n1' } }] });
    await call('insertFootnote', { documentId: 'd', index: 12, text: 'See p. 4' });
    assert.deepStrictEqual(bodies(), [
      { requests: [{ createFootnote: { location: { index: 12 } } }], writeControl: SUGGEST },
      { requests: [{ insertText: { endOfSegmentLocation: { segmentId: 'n1' }, text: 'See p. 4' } }], writeControl: SUGGEST },
    ]);
  });

  it('reports a mark whose note could not be written', async () => {
    await assert.rejects(
      call('insertFootnote', { documentId: 'd', index: 12, text: 'x' }),
      /An empty footnote was added, but its text was not: Google returned no ID/
    );
    assert.equal(sent().length, 1);
  });
});

describe('mergeDocTableCells and unmergeDocTableCells', () => {
  // The first row is already merged, so it lists one cell although the table has three columns.
  const row = (cells) => ({ tableCells: Array.from({ length: cells }, () => ({ startIndex: 1 })) });
  const body = { content: [{ startIndex: 7, endIndex: 40, table: { rows: 2, columns: 3, tableRows: [row(1), row(1)] } }] };
  const block = { documentId: 'd', tableId: 'table:body:0', rowStart: 0, rowEnd: 1, columnStart: 1, columnEnd: 2 };
  const tableRange = {
    tableCellLocation: { tableStartLocation: { index: 7 }, rowIndex: 0, columnIndex: 1 }, rowSpan: 2, columnSpan: 2,
  };

  it('send the same table range, as suggestions, from positions that count suggestions', async () => {
    get.answer({ body });
    await call('mergeDocTableCells', block);
    await call('unmergeDocTableCells', { ...block, suggest: false });
    assert.deepStrictEqual(bodies(), [
      { requests: [{ mergeTableCells: { tableRange } }], writeControl: SUGGEST },
      { requests: [{ unmergeTableCells: { tableRange } }] },
    ]);
    for (const request of get.requests()) assert.equal(request.suggestionsViewMode, 'SUGGESTIONS_INLINE');
  });

  it('put the tab in the table location', async () => {
    get.answer({ tabs: [{ tabProperties: { tabId: 't1' }, documentTab: { body } }] });
    await call('mergeDocTableCells', { ...block, tableId: 'table:t1:0', tabId: 't1' });
    assert.deepStrictEqual(
      sent()[0][0].mergeTableCells.tableRange.tableCellLocation.tableStartLocation,
      { index: 7, tabId: 't1' }
    );
  });

  it('refuse an unknown table and cells outside the table', async () => {
    get.answer({ body });
    await assert.rejects(call('mergeDocTableCells', { ...block, tableId: 'table:body:4' }), /not found/);
    await assert.rejects(call('mergeDocTableCells', { ...block, rowEnd: 2 }), /rowEnd 2 exceeds table row count 2/);
    await assert.rejects(call('unmergeDocTableCells', { ...block, columnEnd: 3 }), /columnEnd 3 exceeds table column count 3/);
    assert.throws(() => tools.get('mergeDocTableCells').parameters.parse({ ...block, rowStart: 1, rowEnd: 0 }), /rowEnd/);
    assert.equal(sent().length, 0);
  });
});
