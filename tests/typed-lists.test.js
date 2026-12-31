// tests/typed-lists.test.js
// fixListFormatting: which typed lines count as a list, and the edits sent for them.
import { buildTypedListRequests, detectAndFormatLists, findTypedLists } from '../dist/googleDocsApiHelpers.js';
import { runSuggesting } from '../dist/suggestions.js';
import { UserError } from 'fastmcp';
import assert from 'node:assert';
import { describe, it, mock } from 'node:test';

// Lays paragraphs out one after another from index 1, as the Docs API does.
function body(...lines) {
  let index = 1;
  return lines.map((line) => {
    const { text, ...paragraph } = typeof line === 'string' ? { text: line } : line;
    const startIndex = index;
    index += text.length + 1;
    return { startIndex, endIndex: index, paragraph: { elements: [{ startIndex, textRun: { content: `${text}\n` } }], ...paragraph } };
  });
}
const found = (...lines) => findTypedLists(body(...lines)).map((l) => [l.kind, l.items.map((i) => [i.level, i.text])]);

describe('findTypedLists', () => {
  it('finds bulleted and numbered lists and separates them', () => {
    assert.deepStrictEqual(found('Intro', '- a', '- b', '1. one', '2) two', 'End'), [
      ['bulleted', [[0, 'a'], [0, 'b']]],
      ['numbered', [[0, 'one'], [0, 'two']]],
    ]);
  });

  it('leaves unclear lines alone', () => {
    for (const lines of [
      ['- only one line'],
      ['5 - 3 is two', '-5 degrees', '**bold** text'],
      ['2. starts at two', '3. three'],
      ['1. one', '3. skips two'],
      ['1. one', 'text between', '2. two'],
      ['2019. a year', '2020. another'],
    ]) assert.deepStrictEqual(found(...lines), [], lines.join(' / '));
  });

  it('skips headings, real list items and lists already suggested', () => {
    for (const extra of [
      { paragraphStyle: { namedStyleType: 'HEADING_1' } },
      { bullet: { listId: 'x' } },
      { suggestedBulletChanges: { s1: {} } },
    ]) assert.deepStrictEqual(found({ text: '1. a', ...extra }, { text: '2. b', ...extra }), []);
    const pending = body('- a', '- b');
    for (const p of pending) p.paragraph.elements[0].textRun.suggestedDeletionIds = ['s1'];
    assert.deepStrictEqual(findTypedLists(pending), []);
  });

  it('reads nesting from spaces or tabs and carries numbering on after it', () => {
    assert.deepStrictEqual(found('1. a', '    - x', '\t- y', '2. b'), [
      ['numbered', [[0, 'a'], [1, 'x'], [1, 'y'], [0, 'b']]],
    ]);
  });

  it('keeps right-aligned numbers at one level', () => {
    const lines = Array.from({ length: 10 }, (_, i) => `${String(i + 1).padStart(2)}. n`);
    assert.deepStrictEqual(found(...lines)[0][1].map(([level]) => level), Array(10).fill(0));
  });

  it('respects the range and looks inside table cells', () => {
    const content = body('- a', '- b', 'x', '- c', '- d');
    assert.equal(findTypedLists(content, content[3].startIndex).length, 1);
    assert.equal(findTypedLists([{ table: { tableRows: [{ tableCells: [{ content: body('- a', '- b') }] }] } }]).length, 1);
  });
});

describe('buildTypedListRequests', () => {
  // "- a\n" is 1..5, "  - b\n" is 5..11.
  const lists = findTypedLists(body('- a', '  - b'));
  const edits = [
    { deleteContentRange: { range: { startIndex: 5, endIndex: 9 } } },
    { insertText: { location: { index: 5 }, text: '\t' } },
    { deleteContentRange: { range: { startIndex: 1, endIndex: 3 } } },
  ];
  const bullets = (endIndex) => ({ createParagraphBullets: { range: { startIndex: 1, endIndex }, bulletPreset: 'BULLET_DISC_CIRCLE_SQUARE' } });

  it('edits from the end and shortens the bullet range for direct deletes', () => {
    assert.deepStrictEqual(buildTypedListRequests(lists, false), [...edits, bullets(5)]);
  });

  it('keeps the longer range when deletes are only suggested', () => {
    assert.deepStrictEqual(buildTypedListRequests(lists, true), [...edits, bullets(11)]);
  });

  it('handles the last list first and puts tabId on every location', () => {
    const requests = buildTypedListRequests(findTypedLists(body('- a', '- b', 'x', '1. c', '2. d')), false, 't1');
    const presets = requests.filter((r) => r.createParagraphBullets).map((r) => r.createParagraphBullets.bulletPreset);
    assert.deepStrictEqual(presets, ['NUMBERED_DECIMAL_ALPHA_ROMAN', 'BULLET_DISC_CIRCLE_SQUARE']);
    for (const r of requests) assert.equal((r.deleteContentRange ?? r.createParagraphBullets).range.tabId, 't1');
  });
});

describe('detectAndFormatLists', () => {
  const docsWith = (data) => ({
    documents: {
      get: mock.fn(async () => ({ data })),
      batchUpdate: mock.fn(async () => ({ data: { commentUpdateState: 'ALL_SAVED' } })),
    },
  });
  const sent = (docs) => docs.documents.batchUpdate.mock.calls.map((c) => c.arguments[0].requestBody);

  it('reads with pending suggestions counted and pins the revision', async () => {
    const docs = docsWith({ revisionId: 'rev1', body: { content: body('- a', '- b') } });
    assert.equal((await detectAndFormatLists(docs, 'd')).length, 1);
    assert.equal(docs.documents.get.mock.calls[0].arguments[0].suggestionsViewMode, 'SUGGESTIONS_INLINE');
    assert.deepStrictEqual(sent(docs)[0].writeControl, { requiredRevisionId: 'rev1' });
    await runSuggesting(async () => String((await detectAndFormatLists(docs, 'd')).length));
    assert.deepStrictEqual(sent(docs)[1].writeControl, { requiredRevisionId: 'rev1', writeMode: 'SUGGEST' });
  });

  it('writes nothing when there is no typed list', async () => {
    const docs = docsWith({ revisionId: 'rev1', body: { content: body('text') } });
    assert.deepStrictEqual(await detectAndFormatLists(docs, 'd'), []);
    assert.equal(sent(docs).length, 0);
  });

  it('works in a tab and rejects an unknown one', async () => {
    const docs = docsWith({ revisionId: 'rev1', tabs: [{ tabProperties: { tabId: 't1' }, documentTab: { body: { content: body('- a', '- b') } } }] });
    assert.equal((await detectAndFormatLists(docs, 'd', { tabId: 't1' })).length, 1);
    await assert.rejects(detectAndFormatLists(docs, 'd', { tabId: 'nope' }), UserError);
  });
});
