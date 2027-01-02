// tests/fake-google-helpers.js
//
// Loads dist/server.js in this process with fake Google clients, so a test can call a tool
// and read the exact request it would have sent.
import { FastMCP } from 'fastmcp';
import { google } from 'googleapis';
import { registerHooks } from 'node:module';
import { dirname, join } from 'node:path';
import { mock } from 'node:test';
import { fileURLToPath, pathToFileURL } from 'node:url';

const log = { info() {}, warn() {}, error() {}, debug() {} };

/** clients: { docs, drive, sheets, slides, gmail }, each a fake API client; any may be left out. */
export async function loadServer(clients) {
  for (const api of ['docs', 'drive', 'sheets', 'slides', 'gmail']) google[api] = () => clients[api] ?? {};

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

  return {
    tools,
    // Parse first, as FastMCP does, so defaults such as suggest: true apply.
    call: (name, args) => tools.get(name).execute(tools.get(name).parameters.parse(args), { log }),
  };
}

/** A fake API method that answers with data, or runs a function of the request. */
export function fake(answer = {}) {
  const fn = mock.fn();
  fn.answer = (next) => fn.mock.mockImplementation(async (...args) => ({
    data: typeof next === 'function' ? await next(...args) : next,
  }));
  fn.fail = (code, message = 'refused') => fn.mock.mockImplementation(async () => {
    throw Object.assign(new Error(message), { code });
  });
  fn.requests = () => fn.mock.calls.map((call) => call.arguments[0]);
  fn.reset = () => {
    fn.mock.resetCalls();
    fn.answer(answer);
  };
  fn.reset();
  return fn;
}
