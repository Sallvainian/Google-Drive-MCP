// tests/sign-in.test.js
// A failed or slow sign-in must not stop the server or start a second sign-in.
import { spawn } from 'node:child_process';
import { FastMCP } from 'fastmcp';
import { google } from 'googleapis';
import assert from 'node:assert';
import { registerHooks } from 'node:module';
import { dirname, join } from 'node:path';
import { describe, it } from 'node:test';
import { fileURLToPath, pathToFileURL } from 'node:url';

let attempts = 0;
let settle;
globalThis.__testAuthorize = () => {
  attempts++;
  return new Promise((resolve, reject) => { settle = { resolve, reject }; });
};
google.docs = () => ({ documents: { get: async () => ({ data: { suggestions: [] } }) } });
for (const api of ['drive', 'sheets', 'slides', 'gmail']) google[api] = () => ({});

const tools = new Map();
const originalAddTool = FastMCP.prototype.addTool;
FastMCP.prototype.addTool = function addTool(tool) {
  tools.set(tool.name, tool);
  return originalAddTool.call(this, tool);
};

const repoRoot = join(dirname(fileURLToPath(import.meta.url)), '..');
const authUrl = `data:text/javascript,${encodeURIComponent('export const authorize = () => globalThis.__testAuthorize();')}`;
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
await import('../dist/server.js');

const log = { info() {}, warn() {}, error() {}, debug() {} };
// Parse first, as FastMCP does, so defaults such as suggest: true apply.
const call = (name, args) => tools.get(name).execute(tools.get(name).parameters.parse(args), { log });

describe('shared sign-in', () => {
  it('uses one attempt for startup and tool calls, reports the reason, then retries', async () => {
    const pending = [1, 2].map(() => call('listSuggestions', { documentId: 'd' }));
    assert.equal(attempts, 1);
    settle.reject(new Error('Account mismatch: wrong account'));
    for (const result of await Promise.allSettled(pending)) {
      assert.equal(result.status, 'rejected');
      assert.match(result.reason.message, /Google sign-in failed: Account mismatch: wrong account/);
    }
    const retry = call('listSuggestions', { documentId: 'd' });
    assert.equal(attempts, 2);
    settle.resolve({});
    assert.equal(JSON.parse(await retry).total, 0);
  });
});

describe('server without login files', () => {
  it('stays up, lists tools, and explains the problem on a tool call', { timeout: 60000 }, async () => {
    const env = { ...process.env, MCP_TRANSPORT: 'stdio', TOKEN_PATH: join(repoRoot, 'no-token.json'), CREDENTIALS_PATH: join(repoRoot, 'no-credentials.json') };
    for (const key of ['GOOGLE_CLIENT_ID', 'GOOGLE_CLIENT_SECRET', 'GOOGLE_REFRESH_TOKEN', 'SERVICE_ACCOUNT_PATH', 'MCP_TOOL_GROUPS']) delete env[key];
    const child = spawn(process.execPath, [join(repoRoot, 'dist', 'server.js')], { env, stdio: ['pipe', 'pipe', 'ignore'] });
    try {
      const waiting = new Map();
      let buffer = '';
      child.stdout.on('data', (chunk) => {
        buffer += chunk;
        const lines = buffer.split('\n');
        buffer = lines.pop();
        for (const line of lines.filter(Boolean)) {
          const message = JSON.parse(line);
          waiting.get(message.id)?.(message.result);
        }
      });
      const send = (message) => child.stdin.write(`${JSON.stringify({ jsonrpc: '2.0', ...message })}\n`);
      const request = (id, method, params) => new Promise((resolve) => { waiting.set(id, resolve); send({ id, method, params }); });
      await request(1, 'initialize', { protocolVersion: '2025-06-18', capabilities: {}, clientInfo: { name: 't', version: '1' } });
      send({ method: 'notifications/initialized' });
      assert.ok((await request(2, 'tools/list', {})).tools.length > 100);
      const result = await request(3, 'tools/call', { name: 'listSuggestions', arguments: { documentId: 'd' } });
      assert.equal(result.isError, true);
      assert.match(result.content[0].text, /Google sign-in failed: .*no-credentials\.json/);
      assert.equal(child.exitCode, null);
    } finally {
      child.kill('SIGKILL');
    }
  });
});
