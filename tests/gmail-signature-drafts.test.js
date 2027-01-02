// tests/gmail-signature-drafts.test.js
// Adding the Gmail signature, and changing one part of a draft while keeping the rest.
import { fake, loadServer } from './fake-google-helpers.js';
import assert from 'node:assert';
import fs from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { beforeEach, describe, it } from 'node:test';

const names = ['sendAs', 'send', 'getMessage', 'createDraft', 'getDraft', 'updateDraft'];
const m = Object.fromEntries(names.map((name) => [name, fake()]));
const { tools, call } = await loadServer({ gmail: { users: {
  settings: { sendAs: { list: m.sendAs } },
  messages: { send: m.send, get: m.getMessage },
  drafts: { create: m.createDraft, get: m.getDraft, update: m.updateDraft },
} } });

beforeEach(() => {
  for (const name of names) m[name].reset();
});

/** Splits an email into its top headers and its parts, with each part's text decoded. */
function parseEmail(raw) {
  const split = (text) => {
    if (text.startsWith('\r\n')) return ['', text.slice(2)];
    const at = text.indexOf('\r\n\r\n');
    return [text.slice(0, at), text.slice(at + 4)];
  };
  const parts = [];
  const visit = (text) => {
    const [head, body] = split(text);
    const boundary = head.match(/^Content-Type: multipart\/[^\r\n]*boundary="([^"]+)"/im)?.[1];
    if (boundary) {
      assert.ok(body.trimEnd().endsWith(`--${boundary}--`), 'multipart is closed');
      for (const section of `\r\n${body}`.split(`\r\n--${boundary}`).slice(1, -1)) visit(section.replace(/^\r\n/, ''));
      return;
    }
    const isBase64 = /^Content-Transfer-Encoding: base64/im.test(head);
    parts.push({ head, text: Buffer.from(body, isBase64 ? 'base64' : 'latin1').toString('utf8').trimEnd() });
  };
  visit(raw);
  const find = (type) => parts.filter((part) => part.head.includes(`Content-Type: ${type}`)).map((part) => part.text);
  return { headers: split(raw)[0], parts, plain: find('text/plain'), html: find('text/html') };
}
const decode = (raw) => Buffer.from(raw, 'base64url').toString('latin1');

describe('includeSignature', () => {
  const SIGNATURE = '<div><b>Sam</b> &amp; Co</div>';
  const BLOCK = `<div><br>-- <br></div><div class="gmail_signature" data-smartmail="gmail_signature">${SIGNATURE}</div>`;
  const email = { to: ['a@example.com'], subject: 'Hi', body: 'Line 1\n2 < 3' };
  const sentEmail = () => parseEmail(decode(m.send.requests().at(-1).requestBody.raw));
  const aliases = (signature) => m.sendAs.answer({ sendAs: [
    { sendAsEmail: 'main@example.com', isPrimary: true, signature: 'WRONG' },
    { sendAsEmail: 'work@example.com', isDefault: true, signature },
  ] });
  beforeEach(() => aliases(SIGNATURE));

  it('is off by default and then reads no settings and changes nothing', async () => {
    const out = JSON.parse(await call('send_email', email));
    assert.equal(m.sendAs.requests().length, 0);
    assert.equal(decode(m.send.requests()[0].requestBody.raw).split('\r\n\r\n')[1], email.body);
    assert.equal('signature' in out, false);
    for (const name of ['send_email', 'draft_email', 'reply_to_email', 'forward_email']) {
      assert.equal(tools.get(name).parameters.shape.includeSignature.parse(undefined), false, name);
    }
  });

  it('gives a plain-text email a plain and an HTML version, from the default sender', async () => {
    const out = JSON.parse(await call('send_email', { ...email, includeSignature: true }));
    assert.deepStrictEqual(m.sendAs.requests(), [{ userId: 'me' }]);
    assert.equal(out.signature, 'added');
    assert.deepStrictEqual(sentEmail().plain, ['Line 1\n2 < 3\n\n-- \nSam & Co']);
    assert.deepStrictEqual(sentEmail().html, [`<div>Line 1<br>\r\n2 &lt; 3</div>${BLOCK}`]);
  });

  it('keeps an HTML email as HTML and puts the signature inside the page', async () => {
    await call('send_email', { ...email, body: '<html><body><p>Hi</p></body></html>', mimeType: 'text/html', includeSignature: true });
    assert.deepStrictEqual(sentEmail().html, [`<html><body><p>Hi</p>${BLOCK}</body></html>`]);
    assert.deepStrictEqual(sentEmail().plain, []);
  });

  it('works with attachments and on drafts', async () => {
    const dir = fs.mkdtempSync(join(tmpdir(), 'gmail-signature-'));
    fs.writeFileSync(join(dir, 'a.txt'), 'FILE');
    try {
      const out = JSON.parse(await call('draft_email', { ...email, attachments: [join(dir, 'a.txt')], includeSignature: true }));
      const draft = parseEmail(decode(m.createDraft.requests()[0].requestBody.message.raw));
      assert.equal(out.signature, 'added');
      assert.equal(draft.parts.length, 3);
      assert.ok(draft.html[0].includes(BLOCK));
      assert.equal(draft.parts[2].text, 'FILE');
    } finally {
      fs.rmSync(dir, { recursive: true, force: true });
    }
  });

  it('goes under the reply', async () => {
    m.getMessage.answer({ threadId: 't', payload: { headers: [{ name: 'From', value: 'b@example.com' }, { name: 'Subject', value: 'Q' }] } });
    await call('reply_to_email', { messageId: 'x', body: 'Yes', includeSignature: true });
    assert.deepStrictEqual(sentEmail().plain, ['Yes\n\n-- \nSam & Co']);
  });

  it('goes between the note and the forwarded message', async () => {
    m.getMessage.answer({ payload: {
      mimeType: 'text/plain', body: { data: Buffer.from('Original').toString('base64url') },
      headers: [{ name: 'From', value: 'b@example.com' }, { name: 'Subject', value: 'Q' }, { name: 'To', value: 'me@example.com' }, { name: 'Date', value: 'Mon' }],
    } });
    const forwarded = '---------- Forwarded message ---------\nFrom: b@example.com\nDate: Mon\nSubject: Q\nTo: me@example.com\n\nOriginal';
    const forward = (args) => call('forward_email', { messageId: 'x', to: ['c@example.com'], ...args });
    await forward({ additionalMessage: 'FYI' });
    assert.deepStrictEqual(sentEmail().plain, [`FYI\n\n${forwarded}`]);
    await forward();
    assert.deepStrictEqual(sentEmail().plain, [forwarded]);
    await forward({ additionalMessage: 'FYI', includeSignature: true });
    assert.deepStrictEqual(sentEmail().plain, [`FYI\n\n-- \nSam & Co\n\n${forwarded}`]);
    assert.ok(sentEmail().html[0].startsWith(`<div>FYI</div>${BLOCK}<br><div>---------- Forwarded`));
  });

  it('sends without one, and says so, when no signature is set', async () => {
    for (const empty of ['', '<div><br></div>']) {
      aliases(empty);
      const out = JSON.parse(await call('send_email', { ...email, includeSignature: true }));
      assert.equal(out.signature, 'No Gmail signature is set for work@example.com, so none was added.');
      assert.deepStrictEqual([sentEmail().plain, sentEmail().html], [[email.body], []]);
    }
  });

  it('sends nothing when the signature cannot be read', async () => {
    m.sendAs.fail(500, 'down');
    await assert.rejects(call('send_email', { ...email, includeSignature: true }), /so the email was not created: down/);
    assert.equal(m.send.requests().length, 0);
  });
});

describe('update_draft', () => {
  // The layout Gmail uses for a formatted reply with an inline picture and an attached file.
  const PARTS = [
    '--mix', 'Content-Type: multipart/related; boundary="rel"', '',
    '--rel', 'Content-Type: multipart/alternative; boundary="alt"', '',
    '--alt', 'Content-Type: text/plain; charset="UTF-8"', 'Content-Transfer-Encoding: quoted-printable', '', 'Old caf=C3=A9', '',
    '--alt', 'Content-Type: text/html; charset="UTF-8"', '', '<b>Old</b> \xe9 <img src="cid:ii_1">', '',
    '--alt--', '',
    '--rel', 'Content-Type: image/png; name="logo.png"', 'Content-Disposition: inline; filename="logo.png"',
    'Content-Transfer-Encoding: base64', 'Content-ID: <ii_1>', '', 'TE9HTw==',
    '--rel--', '',
    '--mix', 'Content-Type: application/pdf; name="plan.pdf"', 'Content-Disposition: attachment; filename="plan.pdf"',
    'Content-Transfer-Encoding: base64', 'Content-ID: <f_1>', '', 'UERGREFUQQ==',
    '--mix--',
  ].join('\r\n');
  const HEADERS = [
    'MIME-Version: 1.0', 'Date: Thu, 1 Jan 2026 00:00:00 +0000', 'Message-ID: <old@mail>', 'In-Reply-To: <2@x>',
    'References: <1@x>\r\n <2@x>', 'Subject: =?UTF-8?B?SMOp?=', 'From: Sam Alias <alias@example.com>',
    'To: "Last, First" <a@example.com>', 'Cc: c@example.com', 'Bcc: secret@example.com',
  ];
  const draft = (raw) => m.getDraft.answer({ id: 'dr', message: { id: 'm1', threadId: 'th', raw: Buffer.from(raw, 'latin1').toString('base64url') } });
  const update = async (args) => JSON.parse(await call('update_draft', { draftId: 'dr', ...args }));
  const saved = () => decode(m.updateDraft.requests().at(-1).requestBody.message.raw);
  const headerLines = () => parseEmail(saved()).headers.split(/\r\n(?! )/).sort();
  const without = (...prefixes) => HEADERS.filter((line) => !prefixes.some((prefix) => line.startsWith(prefix)));
  const MIXED = 'Content-Type: multipart/mixed; boundary="mix"';

  beforeEach(() => {
    draft([...HEADERS, MIXED, '', PARTS].join('\r\n'));
    m.updateDraft.answer({ id: 'dr', message: { id: 'm2', threadId: 'th' } });
  });

  it('changes only the subject: every other header and every byte of the body stay', async () => {
    const out = await update({ subject: 'Né' });
    assert.deepStrictEqual(m.getDraft.requests(), [{ userId: 'me', id: 'dr', format: 'raw' }]);
    assert.equal(m.updateDraft.requests()[0].requestBody.message.threadId, 'th');
    assert.equal(saved().slice(saved().indexOf('\r\n\r\n') + 4), PARTS);
    assert.deepStrictEqual(headerLines(), [...without('Subject', 'Date', 'Message-ID'), MIXED, 'Subject: =?UTF-8?B?TsOp?='].sort());
    assert.deepStrictEqual(out, { success: true, draftId: 'dr', messageId: 'm2', threadId: 'th', attachmentsCount: 1 });
  });

  it('replaces to, and clears cc and bcc only when given an empty list', async () => {
    await update({ to: ['x@example.com', 'y@example.com'] });
    assert.ok(headerLines().includes('To: x@example.com, y@example.com'));
    assert.ok(headerLines().includes('Cc: c@example.com') && headerLines().includes('Bcc: secret@example.com'));
    await update({ cc: [], bcc: [] });
    assert.deepStrictEqual(headerLines(), [...without('Cc', 'Bcc', 'Date', 'Message-ID'), MIXED].sort());
  });

  it('rebuilds the HTML version from a new body, so both say the same, and keeps the file', async () => {
    const out = await update({ body: 'New é\n<ok>' });
    const email = parseEmail(saved());
    assert.deepStrictEqual(email.plain, ['New é\n<ok>']);
    assert.deepStrictEqual(email.html, ['<div>New é<br>\r\n&lt;ok&gt;</div>']);
    assert.equal(saved().includes('Old'), false);
    assert.deepStrictEqual(email.parts.map((part) => part.text).slice(2), ['PDFDATA']);
    assert.match(out.bodyNote, /HTML version was rebuilt from body/);
    assert.deepStrictEqual(out.inlineImagesRemoved, ['logo.png']);
    assert.equal(out.attachmentsCount, 1);
    assert.ok(headerLines().includes('To: "Last, First" <a@example.com>'));
  });

  it('rebuilds the plain version from a new htmlBody and keeps a picture it still shows', async () => {
    const html = '<p>New <b>bold</b></p><img src="cid:ii_1">';
    const out = await update({ htmlBody: html });
    const email = parseEmail(saved());
    assert.deepStrictEqual([email.plain, email.html], [['New bold'], [html]]);
    assert.deepStrictEqual(email.parts.slice(2).map((part) => part.text), ['LOGO', 'PDFDATA']);
    assert.match(out.bodyNote, /plain-text version was rebuilt/);
    assert.equal('inlineImagesRemoved' in out, false);
  });

  it('uses both versions when both are given, and reads body as HTML with text/html', async () => {
    const out = await update({ body: 'Plain', htmlBody: '<i>Rich</i>' });
    assert.deepStrictEqual([parseEmail(saved()).plain, parseEmail(saved()).html], [['Plain'], ['<i>Rich</i>']]);
    assert.equal('bodyNote' in out, false);
    await update({ body: '<i>Rich</i>', mimeType: 'text/html' });
    assert.deepStrictEqual([parseEmail(saved()).plain, parseEmail(saved()).html], [['Rich'], ['<i>Rich</i>']]);
  });

  it('keeps a plain-text draft plain', async () => {
    draft('To: a@example.com\r\nContent-Type: text/plain; charset="UTF-8"\r\n\r\nOld');
    const out = await update({ body: 'New' });
    assert.deepStrictEqual([parseEmail(saved()).plain, parseEmail(saved()).html], [['New'], []]);
    assert.equal('bodyNote' in out, false);
    assert.match(saved(), /^To: a@example\.com\r\n/);
  });

  it('adds and removes files without touching the text', async () => {
    const dir = fs.mkdtempSync(join(tmpdir(), 'gmail-draft-'));
    fs.writeFileSync(join(dir, 'new.txt'), 'NEW');
    try {
      assert.equal((await update({ attachments: [join(dir, 'new.txt')] })).attachmentsCount, 2);
      assert.deepStrictEqual(parseEmail(saved()).parts.slice(2).map((part) => part.text), ['LOGO', 'PDFDATA', 'NEW']);
      assert.equal((await update({ attachments: [join(dir, 'new.txt')], keepAttachments: false })).attachmentsCount, 1);
      assert.deepStrictEqual(parseEmail(saved()).parts.slice(2).map((part) => part.text), ['LOGO', 'NEW']);
      assert.ok(saved().includes('Old caf=C3=A9') && saved().includes('<b>Old</b> \xe9'));
      await assert.rejects(update({ attachments: [join(dir, 'gone.txt')] }), /Failed to read attachment/);
      assert.equal(m.updateDraft.requests().length, 2);
      draft('To: a@example.com\r\n\r\nOld');
      await update({ attachments: [join(dir, 'new.txt')] });
      assert.deepStrictEqual(parseEmail(saved()).parts.map((part) => part.text), ['Old', 'NEW']);
    } finally {
      fs.rmSync(dir, { recursive: true, force: true });
    }
  });

  it('changes nothing when there is nothing to change or the draft cannot be read safely', async () => {
    await assert.rejects(update({}), /Nothing to change/);
    await assert.rejects(update({ subject: 'a\r\nBcc: evil@example.com' }), /must not contain CR or LF/);
    draft([MIXED, '', PARTS.replace('--mix--', '')].join('\r\n'));
    await assert.rejects(update({ body: 'New' }), /cannot be edited here\. It was not changed/);
    m.getDraft.answer({ id: 'dr', message: { id: 'm1' } });
    await assert.rejects(update({ subject: 'x' }), /Could not read draft dr; it was not changed/);
    m.getDraft.fail(404);
    await assert.rejects(update({ subject: 'x' }), /Draft not found/);
    assert.equal(m.updateDraft.requests().length, 0);
  });
});
