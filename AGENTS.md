<!-- Verified 2026-12-31 against 60679dd. -->

## Google-Drive-MCP

FastMCP server over five Google Workspace APIs (Docs, Sheets, Slides, Drive, Gmail).
TypeScript ESM on npm, no framework beyond FastMCP.

## Policy

- Never commit `credentials.json` or `token.json` — OAuth secrets, gitignored at `.gitignore:6-7`.
- `.claude/skills/` is gitignored (vendor BMAD install). `.claude/` config stays
  tracked. `.agents/`, `.codex/`, `.cursor/` and `_bmad/` stay
  ignored. `_bmad-output/` is gitignored in full; bmad-loop copies it into
  worktrees via `scm.worktree_seed`. Keep it local: specs index unfixed
  findings by file and line, and this repo is public.
- Never delete the files in `docs/`: they are not documentation. GitHub Pages publishes
  that folder as the live privacy, terms and Google verification pages for OAuth.

## Where things are

- All tools register in `src/server.ts` via `server.addTool`, grouped by API (Docs,
  Sheets, Slides, Drive, Gmail) plus opt-in `sheets-advanced` and `docs-chips`.
  Grouping is `currentToolGroup` around `addTool` (`src/toolGroups.ts`). Add a new
  tool in its API section; do not introduce a `src/tools/` tree.
- Helper modules: `googleDocsApiHelpers.ts`, `googleSheetsApiHelpers.ts`,
  `googleSlidesApiHelpers.ts`, `googleDriveApiHelpers.ts`, `googleGmailApiHelpers.ts`,
  plus `gmailLabelManager.ts`, `gmailFilterManager.ts`, `markdown-transformer/`,
  `suggestions.ts` and `mcpTransport.ts`. Helpers that call an API take the typed client as first parameter.
- Auth, token handling and account pinning: `src/auth.ts`.
- Reusable Zod schemas: `src/types.ts`; one-off tool schemas stay inline in `server.ts`.

## Running and verifying

- Tests import from `dist/`, which is gitignored. Use `npm test`: its `pretest` hook runs
  `tsc` first. `node --test tests/*.test.js` skips that, so run `npm run build` before it.
  Avoid `node --test tests/` (the directory): it works on Node 26 but fails with
  MODULE_NOT_FOUND on Node 24.
- No linter or formatter is configured. Do not add one uninvited; there is no `lint` script.
- `tsconfig.json` covers `src/**/*` only — `tests/` is never typechecked.
- CI (`.github/workflows/ci.yml`) runs build, tests and the token-cost gate on pull
  requests only. A direct push to `main` runs none of them, so first run `npm test` and
  the gate (tiktoken comes from `uv`; system Python may lack it):
  ```sh
  D=$(mktemp -d) && node scripts/capture-tools-list.mjs $D/list.json &&
  uv run --with tiktoken python scripts/measure-token-cost.py $D/list.json $D/report.json &&
  node scripts/check-token-budget.js $D/report.json
  ```
- The two Claude workflows only invoke `anthropics/claude-code-action@v1` after
  `npm ci`; they are not the gate.
- Node 22 is the supported minimum (`engines` in `package.json`, matching README).
  Development and all three Node workflows use Node 26, pinned in `.mise.toml` and the
  workflow files. There is no `.nvmrc`.

## Conventions that differ from defaults

- Relative imports carry `.js` even when the source is `.ts` — NodeNext requires it:
  `import { authorize } from './auth.js'`.
- Every tool's `execute` returns a `string`. Format structured data as readable text or
  JSON; never return an object.
- Throw `UserError` (FastMCP) for anything the model should see; plain `Error` only for
  internal faults.
- Google clients initialize lazily via `getDocsClient()`, `getDriveClient()` and siblings —
  never at module load. `MCP_TOOL_GROUPS` is parsed at module load: unset or empty is
  the default five groups (docs, drive, sheets, slides, gmail), not `all`; unknown
  names log `FATAL: Invalid MCP_TOOL_GROUPS` and `process.exit(1)` before auth.
- `authorize()` returns `OAuth2Client | JWT`. `SERVICE_ACCOUNT_PATH` selects the JWT
  path; otherwise OAuth. Both types are passed as `auth` to the Google clients.
- Index bases differ per API: Docs content indices are 1-based, Sheets `GridRange` is
  0-based, Slides positions are in points (72pt = 1 inch). When a tool parameter
  states a different base (Docs table row/col are 0-based), match that parameter.
- Indentation in `src/server.ts` is mixed (column 0, two-space, four-space). Match the
  surrounding block; do not reformat a file you are editing.

## Known pitfalls

- Never add `console.log()` in `src/` — stdout carries the MCP protocol on the default
  stdio transport (`src/mcpTransport.ts:59-61`). Use `console.error()`. 26 calls already
  violate this in `googleDocsApiHelpers.ts` and `googleSlidesApiHelpers.ts` and the
  client tolerates them today; treat them as debt, not as the local style.
- Adding, removing or regrouping a tool breaks hard-coded tool counts and name lists in
  `ci.yml` and in `tools-list-order`, `tool-groups` and `mcp-transport` under `tests/`.
  Update them in the same commit. Do not regenerate `scripts/tools-list-2026-09-14.json`:
  CI checks its exact totals.
- If tool descriptions push the total over the token cap, you may raise
  `total_growth_pct` in `token-budget.json` without asking. Update the values pinned in
  `tests/token-cost.test.js` too, and report the old and new cap.
- Batch updates over 50 requests are split and executed sequentially, and document
  indices shift between batches (`executeBatchUpdate` in `googleDocsApiHelpers.ts`). Build
  requests against the document state that batch will actually see, not the original.
  Inside a single Docs batch, order index-shifting edits from the end of the document
  to the beginning (the `mergedListRanges` sort in `markdown-transformer/markdownToDocs.ts`); the API
  applies requests in array order.
- Tools that edit an existing Doc write suggestions by default. `SUGGESTABLE_TOOLS` in
  `suggestions.ts` adds the `suggest` parameter, and `executeBatchUpdate` adds `writeMode`
  to every batch. Add a new Doc-editing tool to that set and write through
  `executeBatchUpdate`; a direct `docs.documents.batchUpdate` call bypasses it.
- Positions used for a Doc edit must come from a `SUGGESTIONS_INLINE` read
  (`SUGGESTIONS_VIEW_MODE`). `PREVIEW_WITHOUT_SUGGESTIONS` leaves pending suggestions out
  of the count, so the edit lands in the wrong place.
- The transport starts before sign-in, so a tool cannot assume `authClient` is set: get
  clients through `getDocsClient()` and siblings. Startup and tool calls share one
  sign-in attempt (`startGoogleClientInitialization`) because the OAuth callback uses a
  fixed port.
- After adding an OAuth scope, delete the token file (`TOKEN_PATH`, default `token.json`)
  and re-authenticate — the old token lacks the new scope and fails confusingly.
- Do not restructure `src/auth.ts` to hard-fail on a bad `GOOGLE_REFRESH_TOKEN`. It falls
  through to `token.json` only for the recoverable errors listed at `auth.ts:77-83`
  (`invalid_grant`, `invalid_client`, expired, revoked) and throws on anything else
  (`:135`); an account mismatch on the env-var client skips `token.json` and goes
  straight to interactive OAuth (`:124-126`). All three paths are deliberate.
- Do not bypass `enforceRequiredAccount()`. When `REQUIRED_ACCOUNT_EMAIL` is set it pins
  the instance to one account and seeds `login_hint` (`auth.ts:360-362`); it runs at two
  sites, and `auth.ts:397-400` fires before the token is written, which is what stops a
  wrong-account login from ever reaching `token.json`. It is what keeps the Personal
  and Work instances apart.
- Do not add competing `uncaughtException`/`unhandledRejection` handlers, or duplicate
  `installTokenRefreshListener()` (registered at `auth.ts:117,153,396`). The handlers
  exit deliberately in three cases — dead stdio (EPIPE/EBADF) and a rejection storm of
  10 within 60s (the `process.on` handlers in `server.ts`). Those exits are not bugs.
- `downloadFile` retries through `exportViaWebUrl()` on any 403 from `files.export`
  (its `exportError.code === 403` branch). That covers Drive's ~10MB export ceiling, but it is a
  status-code branch, not a size check, so a genuine permission-denied takes the same
  path. Do not add export paths that skip the fallback.
- `addCommentHelper` is dead code that throws `NotImplementedError`. The `addComment` tool
  works — it uses `insertComment` in `googleDocsApiHelpers.ts`, a Docs API request.
- `fixListFormatting` converts only clear cases on purpose: two or more marked lines in a
  row, numbers counting up from 1. Do not loosen `findTypedLists` to catch single lines.
- Omitted `tabId` still reads and writes `document.body`, not the first document tab,
  even where some tool descriptions say "first tab". Do not implement a first-tab
  fallback as if the description were the contract. `replaceAllText` without `tabId`
  is whole-document on purpose.
- Only the Docs API can pin a comment to text. A comment created through the Drive API
  lands in "All Comments" and is not visibly anchored in the Docs UI.
