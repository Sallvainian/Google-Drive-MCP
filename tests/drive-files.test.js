// tests/drive-files.test.js
// PDF export, in-place replacement, upload conversion, dropdowns and newest-first lists.
import { FastMCP } from 'fastmcp';
import { google } from 'googleapis';
import assert from 'node:assert';
import { mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { registerHooks } from 'node:module';
import { tmpdir } from 'node:os';
import { dirname, join } from 'node:path';
import { after, beforeEach, describe, it, mock } from 'node:test';
import { fileURLToPath, pathToFileURL } from 'node:url';

const m = Object.fromEntries(
  ['docsGet', 'filesGet', 'filesList', 'filesCreate', 'filesUpdate', 'filesExport', 'docsBatch', 'repliesCreate', 'sheetsGet', 'sheetsBatch'].map((name) => [name, mock.fn()])
);
google.docs = () => ({ documents: { get: m.docsGet, batchUpdate: m.docsBatch } });
google.slides = () => ({});
google.gmail = () => ({});
google.sheets = () => ({ spreadsheets: { get: m.sheetsGet, batchUpdate: m.sheetsBatch } });
// Reads each upload to its end, as Google does, and records the text as `sentText`.
const receive = (fn) => async (params) => {
  const chunks = await params.media.body.toArray();
  return fn({ ...params, sentText: Buffer.concat(chunks.map((chunk) => Buffer.from(chunk))).toString() });
};
google.drive = () => ({
  files: { get: m.filesGet, list: m.filesList, create: receive(m.filesCreate), update: receive(m.filesUpdate), export: m.filesExport },
  replies: { create: m.repliesCreate },
});

const tools = new Map();
const originalAddTool = FastMCP.prototype.addTool;
FastMCP.prototype.addTool = function addTool(tool) {
  tools.set(tool.name, tool);
  return originalAddTool.call(this, tool);
};

const repoRoot = join(dirname(fileURLToPath(import.meta.url)), '..');
const authUrl = `data:text/javascript;charset=utf-8,${encodeURIComponent(
  'export async function authorize(){return {getAccessToken:async()=>({token:"test-token"})};}'
)}`;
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
delete process.env.MCP_TOOL_GROUPS;
await import(pathToFileURL(join(repoRoot, 'dist', 'server.js')).href);

const log = { info() {}, warn() {}, error() {}, debug() {} };
const call = (name, args) => tools.get(name).execute(tools.get(name).parameters.parse(args), { log });
const lastArg = (fn) => fn.mock.calls.at(-1).arguments[0];
const count = (fn) => fn.mock.calls.length;

const dir = mkdtempSync(join(tmpdir(), 'drive-files-'));
after(() => rmSync(dir, { recursive: true, force: true }));
const local = (name, content = 'NEW') => {
  const path = join(dir, name);
  writeFileSync(path, content);
  return path;
};

// A zip whose parts are stored unpacked, which is enough for a .docx that is only inspected.
function zip(files) {
  const local = [];
  const central = [];
  let offset = 0;
  for (const [name, content] of Object.entries(files)) {
    const data = Buffer.from(content);
    const shared = Buffer.alloc(26);
    shared.writeUInt32LE(data.length, 14);
    shared.writeUInt32LE(data.length, 18);
    shared.writeUInt16LE(name.length, 22);
    const place = Buffer.alloc(14);
    place.writeUInt32LE(offset, 10);
    local.push(Buffer.from('PK\x03\x04'), shared, Buffer.from(name), data);
    central.push(Buffer.from('PK\x01\x02\x14\x00'), shared, place, Buffer.from(name));
    offset += 30 + name.length + data.length;
  }
  const directory = Buffer.concat(central);
  const end = Buffer.alloc(22);
  end.write('PK\x05\x06', 'latin1');
  end.writeUInt16LE(central.length / 4, 10);
  end.writeUInt32LE(directory.length, 12);
  end.writeUInt32LE(offset, 16);
  return Buffer.concat([...local, directory, end]);
}

const DOC = 'application/vnd.google-apps.document';
const FOLDER = 'application/vnd.google-apps.folder';
const DOCX = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';

beforeEach(() => {
  for (const fn of Object.values(m)) {
    fn.mock.resetCalls();
    fn.mock.mockImplementation(async () => ({ data: {} }));
  }
});

describe('exportDocToPdf', () => {
  let files;
  let pdfs;
  let suggestions;

  beforeEach(() => {
    files = {
      doc: { id: 'doc', name: "Unit 1's Plan", mimeType: DOC, parents: ['home'] },
      home: { id: 'home', name: 'Lessons', mimeType: FOLDER },
      other: { id: 'other', name: 'Shared', mimeType: FOLDER },
    };
    pdfs = [];
    suggestions = [];
    m.filesGet.mock.mockImplementation(async ({ fileId }) => ({ data: files[fileId] }));
    m.filesList.mock.mockImplementation(async () => ({ data: { files: pdfs } }));
    m.docsGet.mock.mockImplementation(async () => ({ data: { suggestions } }));
    m.filesExport.mock.mockImplementation(async () => ({ data: Buffer.from('%PDF-1.4 body') }));
    m.filesCreate.mock.mockImplementation(async () => ({ data: { id: 'new', name: 'n.pdf', webViewLink: 'link-new' } }));
    m.filesUpdate.mock.mockImplementation(async () => ({ data: { id: 'old', name: 'n.pdf', webViewLink: 'link-old' } }));
  });

  it('creates a PDF named after the Doc in the Doc\'s folder', async () => {
    const result = JSON.parse(await call('exportDocToPdf', { documentId: 'doc' }));
    const sent = lastArg(m.filesCreate);
    assert.deepStrictEqual(sent.requestBody, { name: "Unit 1's Plan.pdf", mimeType: 'application/pdf', parents: ['home'] });
    assert.equal(sent.sentText, '%PDF-1.4 body');
    assert.match(lastArg(m.filesList).q, /name='Unit 1\\'s Plan\.pdf' and 'home' in parents and mimeType='application\/pdf' and trashed=false/);
    assert.deepStrictEqual(result, { action: 'created', fileId: 'new', name: 'n.pdf', folder: 'Lessons', link: 'link-new' });
  });

  it('uses the given folder and name', async () => {
    await call('exportDocToPdf', { documentId: 'doc', parentFolderId: 'other', fileName: 'Final.PDF' });
    assert.equal(lastArg(m.filesCreate).requestBody.name, 'Final.PDF');
    assert.deepStrictEqual(lastArg(m.filesCreate).requestBody.parents, ['other']);
    assert.match(lastArg(m.filesList).q, /'other' in parents/);
    assert.equal(lastArg(m.filesList).includeItemsFromAllDrives, true);
  });

  it('updates the single match in place and ignores names that differ in case', async () => {
    pdfs = [{ id: 'old', name: "Unit 1's Plan.pdf" }, { id: 'x', name: "UNIT 1'S PLAN.pdf" }];
    const result = JSON.parse(await call('exportDocToPdf', { documentId: 'doc' }));
    assert.equal(lastArg(m.filesUpdate).fileId, 'old');
    assert.equal(lastArg(m.filesUpdate).requestBody, undefined);
    assert.equal(count(m.filesCreate), 0);
    assert.equal(result.action, 'replaced');
  });

  it('stops and lists several matches, including ones on a later page', async () => {
    const name = "Unit 1's Plan.pdf";
    m.filesList.mock.mockImplementation(async ({ pageToken }) => ({
      data: pageToken ? { files: [{ id: 'two', name }] } : { files: [{ id: 'one', name }], nextPageToken: 'p2' },
    }));
    await assert.rejects(call('exportDocToPdf', { documentId: 'doc' }), /2 PDFs named[\s\S]*- one[\s\S]*- two/);
    assert.equal(count(m.filesCreate) + count(m.filesUpdate) + count(m.filesExport), 0);
  });

  it('warns about pending suggestions, or when they cannot be checked', async () => {
    suggestions = [{ suggestionId: 'a', status: 'OPEN' }, { suggestionId: 'b', status: 'ACCEPTED' }];
    assert.match(JSON.parse(await call('exportDocToPdf', { documentId: 'doc' })).warning, /1 pending suggestion.*show in the PDF/);
    m.docsGet.mock.mockImplementation(async () => { throw new Error('quota'); });
    assert.match(JSON.parse(await call('exportDocToPdf', { documentId: 'doc' })).warning, /Could not check.*quota/);
  });

  it('refuses other file types, a non-folder target and a Doc with no visible folder', async () => {
    files.doc.mimeType = DOCX;
    await assert.rejects(call('exportDocToPdf', { documentId: 'doc' }), /not a Google Doc/);
    files.doc.mimeType = DOC;
    await assert.rejects(call('exportDocToPdf', { documentId: 'doc', parentFolderId: 'doc' }), /not a folder/);
    delete files.doc.parents;
    await assert.rejects(call('exportDocToPdf', { documentId: 'doc' }), /Pass parentFolderId/);
    assert.equal(count(m.filesCreate), 0);
  });

  it('uses the web export for large Docs, but never saves a non-PDF answer', async (t) => {
    pdfs = [{ id: 'old', name: "Unit 1's Plan.pdf" }];
    m.filesExport.mock.mockImplementation(async () => { throw Object.assign(new Error('too large'), { code: 403 }); });
    let body = '%PDF-1.7 large';
    const fetchMock = t.mock.method(globalThis, 'fetch', async () => new Response(body));
    await call('exportDocToPdf', { documentId: 'doc' });
    assert.equal(fetchMock.mock.calls[0].arguments[0], 'https://docs.google.com/document/d/doc/export?format=pdf');
    assert.equal(lastArg(m.filesUpdate).sentText, '%PDF-1.7 large');
    body = '<html>Sign in</html>';
    await assert.rejects(call('exportDocToPdf', { documentId: 'doc' }), /did not return a PDF/);
    assert.equal(count(m.filesUpdate), 1);
  });
});

describe('replaceFileContent', () => {
  const target = (mimeType, name) =>
    m.filesGet.mock.mockImplementation(async () => ({ data: { id: 'f', name, mimeType } }));

  it('sends only new content, so name, folder and sharing stay', async () => {
    target('application/pdf', 'syllabus');
    m.filesUpdate.mock.mockImplementation(async () => ({ data: { id: 'f', name: 'syllabus' } }));
    const result = JSON.parse(await call('replaceFileContent', { fileId: 'f', localFilePath: local('v2.pdf') }));
    const sent = lastArg(m.filesUpdate);
    assert.equal(sent.fileId, 'f');
    assert.equal(sent.requestBody, undefined);
    assert.equal(sent.media.mimeType, 'application/pdf');
    assert.equal(sent.sentText, 'NEW');
    assert.equal(result.id, 'f');
  });

  it('falls back to the extension when Drive has a generic or variant type', async () => {
    target('application/octet-stream', 'data.bin');
    await call('replaceFileContent', { fileId: 'f', localFilePath: local('new.BIN') });
    target('text/x-markdown', 'notes.md');
    await call('replaceFileContent', { fileId: 'f', localFilePath: local('n.md') });
    assert.equal(lastArg(m.filesUpdate).media.mimeType, 'text/x-markdown');
    assert.equal(count(m.filesUpdate), 2);
  });

  // What documents.get returns: threads are listed whether or not they still have text ("live").
  const docState = ({ tabs = 1, suggestions = [], comments = [] } = {}) => ({
    data: {
      tabs: Array.from({ length: tabs }, (_, i) => ({
        tabProperties: { tabId: `t.${i}` },
        documentTab: {
          body: { content: [{ paragraph: { elements: [{ textRun: { content: 'x', suggestedInsertionIds: suggestions.filter((s) => s.live).map((s) => s.id) } }] } }] },
          commentAnchors: Object.fromEntries(comments.filter((c) => c.live).map((c) => [c.anchor, {}])),
        },
      })),
      suggestions: suggestions.map((s) => ({ status: s.status ?? 'OPEN', suggestionId: s.id })),
      comments: comments.map((c) => ({ status: c.status ?? 'OPEN', commentId: c.id, anchorId: c.anchor })),
    },
  });
  const reviewedDocx = ({ changes = 1, threads = 1 } = {}) =>
    zip({
      'word/document.xml': `<w:body>${'<w:ins w:id="1"><w:r/></w:ins>'.repeat(changes)}<w:insideH/></w:body>`,
      'word/comments.xml': `<w:comments>${'<w:comment w:id="0"/>'.repeat(threads)}<w:comment w:id="9"></w:comment></w:comments>`,
      'word/commentsExtended.xml': '<w15:commentEx w15:paraId="2" w15:paraIdParent="1"/>',
    });
  const replaceDoc = (content) => call('replaceFileContent', { fileId: 'f', localFilePath: local('r.docx', content) });

  it('replaces a Google Doc from a .docx, which Drive converts', async () => {
    target(DOC, 'Resume');
    // Threads whose text is gone are still listed as open; they are not a reason to stop.
    m.docsGet.mock.mockImplementation(async () =>
      docState({ suggestions: [{ id: 'stale' }], comments: [{ id: 'c0', anchor: 'kix.old' }] })
    );
    m.filesUpdate.mock.mockImplementation(async () => ({ data: { id: 'f', mimeType: DOC } }));
    const result = JSON.parse(await call('replaceFileContent', { fileId: 'f', localFilePath: local('Resume.DOCX') }));
    const sent = lastArg(m.filesUpdate);
    assert.equal(sent.fileId, 'f');
    assert.equal(sent.requestBody, undefined);
    assert.equal(sent.media.mimeType, DOCX);
    assert.equal(sent.sentText, 'NEW');
    assert.deepStrictEqual(result, { id: 'f', mimeType: DOC });
    assert.equal(count(m.docsBatch) + count(m.repliesCreate), 0);
  });

  it('keeps suggestions and pinned comments the .docx carries, and closes the old threads', async () => {
    target(DOC, 'Resume');
    let replaced = false;
    m.docsGet.mock.mockImplementation(async () =>
      replaced
        ? docState({
            suggestions: [{ id: 's1', status: 'REJECTED' }, { id: 'new-s', live: true }],
            // The old imported comment shares its anchor ID with the new copy.
            comments: [{ id: 'c1', anchor: 'kix.cmt0', status: 'RESOLVED', live: true }, { id: 'new-c', anchor: 'kix.cmt0', live: true }],
          })
        : docState({ suggestions: [{ id: 's1', live: true }, { id: 'stale' }], comments: [{ id: 'c1', anchor: 'kix.cmt0', live: true }] })
    );
    m.filesUpdate.mock.mockImplementation(async () => {
      replaced = true;
      return { data: { id: 'f' } };
    });
    const result = JSON.parse(await replaceDoc(reviewedDocx()));
    assert.deepStrictEqual(lastArg(m.docsBatch).requestBody.requests, [{ rejectSuggestion: { suggestionId: 's1' } }]);
    assert.equal(count(m.repliesCreate), 1);
    assert.equal(lastArg(m.repliesCreate).commentId, 'c1');
    assert.deepStrictEqual(lastArg(m.repliesCreate).requestBody, { action: 'resolve' });
    assert.match(result.note, /^Before: 1 pending suggestion\(s\), 1 open pinned comment\(s\)\. Now: 1 and 1, as copies/);
  });

  it('warns when the copies did not arrive', async () => {
    target(DOC, 'Resume');
    let replaced = false;
    m.docsGet.mock.mockImplementation(async () => (replaced ? docState() : docState({ suggestions: [{ id: 's1', live: true }] })));
    m.filesUpdate.mock.mockImplementation(async () => {
      replaced = true;
      return { data: { id: 'f' } };
    });
    const result = JSON.parse(await replaceDoc(reviewedDocx()));
    assert.match(result.note, /^WARNING: some were lost\. Before: 1 pending suggestion\(s\).*Now: 0 and 0.*version history/);
  });

  it('refuses to replace a Doc that would lose tabs, suggestions or pinned comments', async () => {
    target(DOC, 'Resume');
    m.docsGet.mock.mockImplementation(async () => docState({ tabs: 2 }));
    await assert.rejects(replaceDoc(reviewedDocx()), /would discard its 2 tabs.*Nothing was changed/);

    m.docsGet.mock.mockImplementation(async () => docState({ suggestions: [{ id: 's1', live: true }, { id: 's2', live: true }] }));
    await assert.rejects(replaceDoc(reviewedDocx({ changes: 0 })), /2 pending suggestion\(s\) \(the \.docx carries 0 tracked change/);
    await assert.rejects(replaceDoc(reviewedDocx({ changes: 1 })), /2 pending suggestion\(s\) \(the \.docx carries 1 tracked change/);
    await assert.rejects(replaceDoc('not a zip'), /Cannot read .*r\.docx as a \.docx: it is not a Word file\. Nothing was changed/);

    m.docsGet.mock.mockImplementation(async () =>
      docState({ comments: [{ id: 'c1', anchor: 'kix.1', live: true }, { id: 'c2', anchor: 'kix.2', live: true }] })
    );
    await assert.rejects(replaceDoc(reviewedDocx({ threads: 1 })), /2 open pinned comment\(s\) \(the \.docx carries 1\)/);

    m.docsGet.mock.mockImplementation(async () => { throw new Error('quota'); });
    await assert.rejects(replaceDoc(reviewedDocx()), /quota/);
    assert.equal(count(m.filesUpdate) + count(m.docsBatch) + count(m.repliesCreate), 0);
  });

  it('refuses Google files, different types and missing or non-file paths', async () => {
    target(DOC, 'Plan');
    await assert.rejects(call('replaceFileContent', { fileId: 'f', localFilePath: local('a.pdf') }), /only be replaced from a \.docx/);
    target('application/vnd.google-apps.spreadsheet', 'Budget');
    await assert.rejects(call('replaceFileContent', { fileId: 'f', localFilePath: local('a.xlsx') }), /is a Google file/);
    target('application/pdf', 'a.pdf');
    await assert.rejects(call('replaceFileContent', { fileId: 'f', localFilePath: local('b.docx') }), /File types differ/);
    target(DOCX, 'odd.pdf');
    await assert.rejects(call('replaceFileContent', { fileId: 'f', localFilePath: local('c.pdf') }), /File types differ/);
    target('application/octet-stream', 'noext');
    await assert.rejects(call('replaceFileContent', { fileId: 'f', localFilePath: local('noext') }), /File types differ/);
    await assert.rejects(call('replaceFileContent', { fileId: 'f', localFilePath: join(dir, 'gone.pdf') }), /File not found/);
    await assert.rejects(call('replaceFileContent', { fileId: 'f', localFilePath: dir }), /File not found/);
    assert.equal(count(m.filesUpdate), 0);
  });
});

describe('uploadFile convertToGoogleFormat', () => {
  const upload = (name, extra = {}) => call('uploadFile', { localFilePath: local(name), convertToGoogleFormat: true, ...extra });

  it('converts each supported type and drops only its own extension', async () => {
    for (const [name, type, source, title] of [
      ['Quiz 1.2.docx', 'document', DOCX, 'Quiz 1.2'],
      ['Grades.XLSX', 'spreadsheet', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', 'Grades'],
      ['Roster.csv', 'spreadsheet', 'text/csv', 'Roster'],
      ['Deck.pptx', 'presentation', 'application/vnd.openxmlformats-officedocument.presentationml.presentation', 'Deck'],
    ]) {
      const text = await upload(name);
      assert.deepStrictEqual(lastArg(m.filesCreate).requestBody, { name: title, mimeType: `application/vnd.google-apps.${type}` });
      assert.equal(lastArg(m.filesCreate).media.mimeType, source);
      assert.match(text, /converted to a Google/);
      assert.equal(text.includes('undefined bytes'), false);
    }
    await upload('Quiz.docx', { fileName: 'Unit 1.5' });
    assert.equal(lastArg(m.filesCreate).requestBody.name, 'Unit 1.5');
  });

  it('refuses types that cannot be converted, without uploading', async () => {
    await assert.rejects(upload('photo.png'), /Cannot convert \.png files.*\.docx, \.xlsx, \.csv, \.pptx/);
    await assert.rejects(upload('README'), /no extension/);
    assert.equal(count(m.filesCreate), 0);
  });

  it('uploads unchanged by default', async () => {
    await call('uploadFile', { localFilePath: local('Quiz.docx') });
    assert.deepStrictEqual(lastArg(m.filesCreate).requestBody, { name: 'Quiz.docx' });
  });
});

describe('setDropdownValidation', () => {
  beforeEach(() => {
    m.sheetsGet.mock.mockImplementation(async () => ({ data: { sheets: [{ properties: { sheetId: 7, title: 'Notes' } }] } }));
  });
  const sent = () => lastArg(m.sheetsBatch).requestBody.requests[0].setDataValidation;

  it('sets a strict list on the range, and removes it when no values are given', async () => {
    await call('setDropdownValidation', { spreadsheetId: 's', range: 'Notes!B2:B4', values: ['Yes', 'No'] });
    assert.deepStrictEqual(sent().range, { sheetId: 7, startRowIndex: 1, endRowIndex: 4, startColumnIndex: 1, endColumnIndex: 2 });
    assert.deepStrictEqual(sent().rule.condition, { type: 'ONE_OF_LIST', values: [{ userEnteredValue: 'Yes' }, { userEnteredValue: 'No' }] });
    assert.equal(sent().rule.strict, true);
    assert.match(await call('setDropdownValidation', { spreadsheetId: 's', range: 'Notes!B2:B4' }), /removed/);
    assert.equal(sent().rule, undefined);
  });
});

describe('Docs, Sheets and Slides lists', () => {
  it('sort newest first by default, and names A to Z', async () => {
    for (const name of ['listGoogleDocs', 'listGoogleSheets', 'listGoogleSlides']) {
      await call(name, {});
      assert.equal(lastArg(m.filesList).orderBy, 'modifiedTime desc', name);
      await call(name, { orderBy: 'createdTime' });
      assert.equal(lastArg(m.filesList).orderBy, 'createdTime desc', name);
      await call(name, { orderBy: 'name' });
      assert.equal(lastArg(m.filesList).orderBy, 'name', name);
    }
  });
});
