// tests/markdown-links.test.js
import { convertMarkdownToRequests } from '../dist/markdown-transformer/markdownToDocs.js';
import assert from 'node:assert';
import { describe, it } from 'node:test';

describe('links in markdown written to a Doc', () => {
  it('links addresses with and without https://, and email addresses', () => {
    const urls = convertMarkdownToRequests('https://a.com/x www.example.com example.org me@example.com [t](https://b.com)', 1)
      .map((request) => request.updateTextStyle?.textStyle?.link?.url)
      .filter(Boolean);
    assert.deepStrictEqual(urls, [
      'https://a.com/x',
      'http://www.example.com',
      'http://example.org',
      'mailto:me@example.com',
      'https://b.com',
    ]);
  });
});
