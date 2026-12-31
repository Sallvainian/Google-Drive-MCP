// tests/suggestions.test.js
// Suggested edits: the default, the opt-out, and that no batch of a split write turns live.
import { SUGGESTABLE_TOOLS } from '../dist/suggestions.js';
import { FastMCP } from 'fastmcp';
import { google } from 'googleapis';
import assert from 'node:assert';
import { registerHooks } from 'node:module';
import { dirname, join } from 'node:path';
import { beforeEach, describe, it, mock } from 'node:test';
import { fileURLToPath, pathToFileURL } from 'node:url';

const saved = { data: { commentUpdateState: 'ALL_SAVED', writeControl: { requiredRevisionId: 'rev2' } } };
const get = mock.fn();
const batchUpdate = mock.fn();
google.docs = () => ({ documents: { get, batchUpdate } });
for (const api of ['drive', 'sheets', 'slides', 'gmail']) google[api] = () => ({});

const tools = new Map();
const originalAddTool = FastMCP.prototype.addTool;
FastMCP.prototype.addTool = function addTool(tool) {
  tools.set(tool.name, tool);
  return originalAddTool.call(this, tool);
};

const repoRoot = join(dirname(fileURLToPath(import.meta.url)), '..');
const authUrl = pathToFileURL(join(repoRoot, 'scripts', 'stub-authorize.js')).href;
const transportUrl = `data:text/javascript;charset=utf-8,${encodeURIComponent(
  'export function createBearerAuthenticate(){return async()=>({authenticated:true});} export async function startConfiguredTransport(){}'
)}`;
registerHooks({
  resolve(specifier, context, nextResolve) {
    const fromServer = (context.parentURL || '').endsWith('/dist/server.js');
    if (fromServer && specifier === './auth.js') return { shortCircuit: true, url: authUrl };
    if (fromServer && specifier === './mcpTransport.js') return { shortCircuit: true, url: transportUrl };
    return nextResolve(specifier, context);
  },
});
process.env.MCP_TRANSPORT = 'httpStream';
delete process.env.MCP_HTTP_TOKEN;
process.env.MCP_TOOL_GROUPS = 'all';
await import('../dist/server.js');

const log = { info() {}, warn() {}, error() {}, debug() {} };
// Parse first, as FastMCP does, so defaults such as suggest: true apply.
const call = (name, args) => tools.get(name).execute(tools.get(name).parameters.parse(args), { log });

const bodies = () => batchUpdate.mock.calls.map((c) => c.arguments[0].requestBody);

beforeEach(() => {
  get.mock.resetCalls();
  batchUpdate.mock.resetCalls();
  get.mock.mockImplementation(async () => ({
    data: { revisionId: 'rev1', body: { content: [{ startIndex: 1, endIndex: 20, paragraph: { elements: [] } }] } },
  }));
  batchUpdate.mock.mockImplementation(async () => saved);
});

describe('suggest parameter', () => {
  it('is on every listed tool, defaults to true, and is absent from direct-only tools', () => {
    for (const name of SUGGESTABLE_TOOLS) {
      assert.ok(tools.has(name), `${name} is not a tool`);
      assert.ok('suggest' in tools.get(name).parameters.shape, `${name} lacks suggest`);
    }
    for (const name of ['addTab', 'renameTab', 'updateTableColumnWidth', 'cloneTable', 'createDocument', 'createFormattedDocument']) {
      assert.equal('suggest' in tools.get(name).parameters.shape, false, name);
    }
  });

  it('writes suggestions by default and says they are not applied yet', async () => {
    const result = await call('insertText', { documentId: 'd', textToInsert: 'hi', index: 1 });
    assert.deepStrictEqual(bodies()[0].writeControl, { writeMode: 'SUGGEST' });
    assert.match(result, /Saved as suggestions, not applied/);
  });

  it('edits directly when suggest is false', async () => {
    const result = await call('insertText', { documentId: 'd', textToInsert: 'hi', index: 1, suggest: false });
    assert.equal('writeControl' in bodies()[0], false);
    assert.equal(result.includes('suggestion'), false);
  });

  it('keeps SUGGEST on every batch of a write over 50 requests', async () => {
    const operations = Array.from({ length: 120 }, (_, i) => ({
      target: { startIndex: i + 1, endIndex: i + 2 },
      style: { bold: true },
    }));
    await call('batchApplyTextStyle', { documentId: 'd', operations });
    assert.equal(bodies().length, 3);
    for (const body of bodies()) assert.equal(body.writeControl.writeMode, 'SUGGEST');
    assert.equal(bodies()[1].writeControl.requiredRevisionId, 'rev2');
  });

  it('keeps the revision check together with SUGGEST', async () => {
    await call('replaceDocumentContent', { documentId: 'd', content: [{ type: 'normal', text: 'x' }] });
    assert.deepStrictEqual(bodies()[0].writeControl, { requiredRevisionId: 'rev1', writeMode: 'SUGGEST' });
  });

  it('warns when any batch is not confirmed as saved', async () => {
    batchUpdate.mock.mockImplementation(async () => ({ data: {} }));
    const result = await call('insertText', { documentId: 'd', textToInsert: 'hi', index: 1 });
    assert.match(result, /WARNING: Google did not confirm/);
  });

  it('does not claim deleted content when a later suggested batch fails', async () => {
    batchUpdate.mock.mockImplementation(async () => {
      if (batchUpdate.mock.calls.length >= 1) throw Object.assign(new Error('boom'), { code: 500 });
      return saved;
    });
    const content = Array.from({ length: 60 }, () => ({ type: 'normal', text: 'x' }));
    await assert.rejects(call('replaceDocumentContent', { documentId: 'd', content }), (error) => {
      assert.match(error.message, /already saved as suggestions/);
      assert.equal(error.message.includes('already deleted'), false);
      return true;
    });
  });

  it('skips the live clean-up when replacing a document as suggestions', async () => {
    await call('replaceDocumentWithMarkdown', { documentId: 'd', markdown: 'Hello' });
    for (const body of bodies()) {
      assert.equal(body.writeControl.writeMode, 'SUGGEST');
      assert.equal(body.requests.some((r) => r.deleteParagraphBullets), false);
    }
  });
});

describe('positions while suggestions are pending', () => {
  it('json reads count suggestions, normal reads hide them', async () => {
    const mode = () => get.mock.calls.at(-1).arguments[0].suggestionsViewMode;
    await call('readGoogleDoc', { documentId: 'd', format: 'json' });
    assert.equal(mode(), 'SUGGESTIONS_INLINE');
    await call('readGoogleDoc', { documentId: 'd', format: 'markdown' });
    assert.equal(mode(), 'PREVIEW_WITHOUT_SUGGESTIONS');
    await call('appendToGoogleDoc', { documentId: 'd', textToAppend: 'x' });
    assert.equal(mode(), 'SUGGESTIONS_INLINE');
  });

  it('showSuggestions marks added and removed text', async () => {
    get.mock.mockImplementation(async () => ({
      data: { body: { content: [{ paragraph: { elements: [
        { textRun: { content: 'old', suggestedDeletionIds: ['s1'] } },
        { textRun: { content: 'new', suggestedInsertionIds: ['s1'] } },
        { textRun: { content: ' end\n' } },
      ] } }] } },
    }));
    for (const format of ['markdown', 'text']) {
      const text = await call('readGoogleDoc', { documentId: 'd', format, showSuggestions: true });
      assert.ok(text.includes('{--old--}{++new++} end'), text);
    }
  });
});

describe('listSuggestions and manageSuggestions', () => {
  const thread = (id, status = 'OPEN') => ({ suggestionId: id, status, summaryText: 'Add: "x"', headPost: { author: { displayName: 'Sam' } } });

  it('lists only open suggestions', async () => {
    get.mock.mockImplementation(async () => ({ data: { suggestions: [thread('a'), thread('b', 'ACCEPTED')] } }));
    const out = JSON.parse(await call('listSuggestions', { documentId: 'd' }));
    assert.deepStrictEqual(out, { suggestions: [{ id: 'a', summary: 'Add: "x"', author: 'Sam' }], total: 1 });
  });

  it('accepts directly, not as a suggestion, and checks that it closed', async () => {
    get.mock.mockImplementation(async () => ({ data: { suggestions: [] } }));
    assert.match(await call('manageSuggestions', { documentId: 'd', action: 'accept', suggestionIds: ['a'] }), /accept applied to 1/);
    assert.deepStrictEqual(bodies()[0], { requests: [{ acceptSuggestion: { suggestionId: 'a' } }] });
    get.mock.mockImplementation(async () => ({ data: { suggestions: [thread('a')] } }));
    await assert.rejects(call('manageSuggestions', { documentId: 'd', action: 'reject', suggestionIds: ['a'] }), /still open: a/);
  });
});
