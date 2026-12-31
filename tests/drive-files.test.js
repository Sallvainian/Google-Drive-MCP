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
  ['docsGet', 'filesGet', 'filesList', 'filesCreate', 'filesUpdate', 'filesExport', 'sheetsGet', 'sheetsBatch'].map((name) => [name, mock.fn()])
);
google.docs = () => ({ documents: { get: m.docsGet } });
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

  it('refuses Google files, different types and missing or non-file paths', async () => {
    target(DOC, 'Plan');
    await assert.rejects(call('replaceFileContent', { fileId: 'f', localFilePath: local('a.docx') }), /is a Google file/);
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
