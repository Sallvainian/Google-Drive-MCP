// tests/slides-media.test.js
// Slide pictures, videos, and charts from a Google Sheet.
import { fake, loadServer } from './fake-google-helpers.js';
import assert from 'node:assert';
import fs from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { afterEach, beforeEach, describe, it, mock } from 'node:test';

const getThumbnail = fake();
const batchUpdate = fake();
const getSpreadsheet = fake();
const { call } = await loadServer({
  slides: { presentations: { batchUpdate, pages: { getThumbnail } } },
  sheets: { spreadsheets: { get: getSpreadsheet } },
});
const sent = () => batchUpdate.requests().map((request) => request.requestBody.requests);

beforeEach(() => {
  for (const fn of [getThumbnail, batchUpdate, getSpreadsheet]) fn.reset();
});

describe('getSlideThumbnail', () => {
  const PNG = Buffer.from('\x89PNG\r\n\x1a\nimage', 'latin1');
  let dir;
  let fetchMock;
  const save = (args) => call('getSlideThumbnail', { presentationId: 'p', pageObjectId: 'g1:a', savePath: dir, ...args });

  beforeEach(() => {
    dir = fs.mkdtempSync(join(tmpdir(), 'slides-media-'));
    fetchMock = mock.method(globalThis, 'fetch', async () => new Response(PNG));
    getThumbnail.answer({ contentUrl: 'https://lh3.googleusercontent.com/secret', width: 1600, height: 900 });
  });
  afterEach(() => {
    fetchMock.mock.restore();
    fs.rmSync(dir, { recursive: true, force: true });
  });

  it('asks for a PNG, saves it, and returns the path but not the private address', async () => {
    const out = await save();
    assert.deepStrictEqual(getThumbnail.requests(), [{
      presentationId: 'p', pageObjectId: 'g1:a',
      'thumbnailProperties.mimeType': 'PNG', 'thumbnailProperties.thumbnailSize': 'LARGE',
    }]);
    assert.deepStrictEqual(fetchMock.mock.calls[0].arguments, ['https://lh3.googleusercontent.com/secret']);
    const savedTo = join(dir, 'slide_g1_a.png');
    assert.deepStrictEqual(JSON.parse(out), { savedTo, width: 1600, height: 900 });
    assert.deepStrictEqual(fs.readFileSync(savedTo), PNG);
  });

  it('applies the download path checks before asking Google', async () => {
    fs.writeFileSync(join(dir, 'a.png'), 'KEEP');
    fs.symlinkSync(join(dir, 'a.png'), join(dir, 'link.png'));
    await assert.rejects(save({ filename: 'a' }), /already exists/);
    await assert.rejects(save({ filename: 'link.png', overwrite: true }), /symlink/);
    await assert.rejects(save({ savePath: join(dir, 'missing') }), /Directory not found/);
    assert.equal(getThumbnail.requests().length, 0);
    assert.equal(fs.readFileSync(join(dir, 'a.png'), 'utf8'), 'KEEP');
    await save({ filename: '../a.png', overwrite: true, size: 'SMALL' });
    assert.deepStrictEqual(fs.readFileSync(join(dir, 'a.png')), PNG);
    assert.equal(getThumbnail.requests()[0]['thumbnailProperties.thumbnailSize'], 'SMALL');
  });

  it('saves nothing when the answer is not a picture or the slide is missing', async () => {
    fetchMock.mock.mockImplementation(async () => new Response('<html>', { status: 403 }));
    await assert.rejects(save(), /did not return a picture \(status 403\)/);
    getThumbnail.fail(404);
    await assert.rejects(save(), /Slide not found/);
    assert.deepStrictEqual(fs.readdirSync(dir), []);
  });
});

const box = { x: 10, y: 20, width: 300, height: 200 };
const elementProperties = {
  pageObjectId: 'g1',
  size: { width: { magnitude: 3810000, unit: 'EMU' }, height: { magnitude: 2540000, unit: 'EMU' } },
  transform: { scaleX: 1, scaleY: 1, shearX: 0, shearY: 0, translateX: 127000, translateY: 254000, unit: 'EMU' },
};

describe('addVideo', () => {
  const add = (video) => call('addVideo', { presentationId: 'p', pageObjectId: 'g1', video, ...box });
  const DRIVE_ID = '1xCgQLFTJi5_Xl8DgW_lcUYq5e-q6Hi5Q';

  it('sends createVideo with position and size in points', async () => {
    const { objectId } = JSON.parse(await add('https://www.youtube.com/watch?v=7U3axjORYZ0&t=5'));
    assert.deepStrictEqual(sent(), [[{ createVideo: { objectId, source: 'YOUTUBE', id: '7U3axjORYZ0', elementProperties } }]]);
  });

  it('understands the usual YouTube and Drive links and bare IDs', async () => {
    const youtube = ['https://youtu.be/7U3axjORYZ0?t=1', 'https://m.youtube.com/shorts/7U3axjORYZ0', 'https://www.youtube.com/embed/7U3axjORYZ0', '7U3axjORYZ0'];
    const drive = [`https://drive.google.com/file/d/${DRIVE_ID}/view?usp=sharing`, `https://drive.google.com/open?id=${DRIVE_ID}`, DRIVE_ID];
    for (const video of [...youtube, ...drive]) await add(video);
    assert.deepStrictEqual(sent().map(([{ createVideo }]) => `${createVideo.source} ${createVideo.id}`), [
      ...youtube.map(() => 'YOUTUBE 7U3axjORYZ0'), ...drive.map(() => `DRIVE ${DRIVE_ID}`),
    ]);
  });

  it('refuses anything else', async () => {
    for (const video of ['https://vimeo.com/123456789', 'https://youtube.com.example.net/watch?v=7U3axjORYZ0', 'https://www.youtube.com/@channel', 'my video']) {
      await assert.rejects(add(video), /Not a YouTube or Google Drive video/, video);
    }
    assert.equal(sent().length, 0);
  });
});

describe('addSheetsChart', () => {
  const add = (args) => call('addSheetsChart', { presentationId: 'p', pageObjectId: 'g1', spreadsheetId: 's', ...box, ...args });
  const chart = (chartId, title) => ({ chartId, spec: { title } });

  it('uses the only chart, unlinked by default', async () => {
    getSpreadsheet.answer({ sheets: [{ properties: { title: 'A' } }, { properties: { title: 'B' }, charts: [chart(42, 'Sales')] }] });
    const { objectId, chartId } = JSON.parse(await add());
    assert.equal(chartId, 42);
    assert.deepStrictEqual(getSpreadsheet.requests(), [{ spreadsheetId: 's', fields: 'sheets(properties(title),charts(chartId,spec(title)))' }]);
    assert.deepStrictEqual(sent(), [[{ createSheetsChart: {
      objectId, spreadsheetId: 's', chartId: 42, linkingMode: 'NOT_LINKED_IMAGE', elementProperties,
    } }]]);
  });

  it('lists title and ID when there are several, and adds nothing', async () => {
    getSpreadsheet.answer({ sheets: [
      { properties: { title: 'A' }, charts: [chart(1, 'Sales'), chart(2)] }, { properties: { title: 'B' }, charts: [chart(3, 'Costs')] },
    ] });
    await assert.rejects(add(), (error) => {
      assert.equal(error.message, 'This spreadsheet has 3 charts. Pass one as chartId:\n- 1: Sales (sheet "A")\n- 2: (no title) (sheet "A")\n- 3: Costs (sheet "B")');
      return true;
    });
    assert.equal(sent().length, 0);
  });

  it('reports a spreadsheet with no charts', async () => {
    getSpreadsheet.answer({ sheets: [{ properties: { title: 'A' } }] });
    await assert.rejects(add(), /has no charts/);
  });

  it('uses a given chart ID, even 0, without reading the spreadsheet', async () => {
    await add({ chartId: 0, linked: true });
    assert.equal(getSpreadsheet.requests().length, 0);
    assert.equal(sent()[0][0].createSheetsChart.chartId, 0);
    assert.equal(sent()[0][0].createSheetsChart.linkingMode, 'LINKED');
  });
});
