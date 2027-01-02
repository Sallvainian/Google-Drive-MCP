// src/server.ts
import { FastMCP, UserError } from 'fastmcp';
import { z } from 'zod';
import { google, docs_v1, drive_v3, sheets_v4, slides_v1, gmail_v1 } from 'googleapis';
import { authorize } from './auth.js';
import { OAuth2Client } from 'google-auth-library';

// Import types and helpers
import {
DocumentIdParameter,
RangeParameters,
OptionalRangeParameters,
TextFindParameter,
TextStyleParameters,
TextStyleArgs,
ParagraphStyleParameters,
ParagraphStyleArgs,
ApplyTextStyleToolParameters, ApplyTextStyleToolArgs,
BatchApplyTextStyleToolParameters, BatchApplyTextStyleToolArgs,
CompactTextStyleParameters,
ApplyParagraphStyleToolParameters, ApplyParagraphStyleToolArgs,
validateHexColor,
hexToRgbColor,
NotImplementedError,
MarkdownConversionError,
// Gmail types
MessageIdParameter,
ThreadIdParameter,
DraftIdParameter,
LabelIdParameter,
FilterIdParameter,
EmailRecipientsParameter,
EmailContentParameter,
EmailAttachmentsParameter,
GmailSearchParameter,
CreateLabelParameter,
UpdateLabelParameter,
ModifyLabelsParameter,
BatchModifyLabelsParameter,
CreateFilterParameter,
FilterTemplateParameter,
DownloadAttachmentParameter,
BatchTrashParameter,
SendEmailParameter,
DraftEmailParameter,
EmailSignatureParameter,
LabelVisibilityParameter,
} from './types.js';
import * as GDocsHelpers from './googleDocsApiHelpers.js';
import * as SheetsHelpers from './googleSheetsApiHelpers.js';
import * as SlidesHelpers from './googleSlidesApiHelpers.js';
import * as DriveHelpers from './googleDriveApiHelpers.js';
import * as GmailHelpers from './googleGmailApiHelpers.js';
import * as LabelManager from './gmailLabelManager.js';
import * as FilterManager from './gmailFilterManager.js';
import * as McpTransport from './mcpTransport.js';
import { parseEnabledToolGroups, type ToolGroup } from './toolGroups.js';
import * as Suggestions from './suggestions.js';
import { insertMarkdown, formatInsertResult } from './markdown-transformer/index.js';

let authClient: OAuth2Client | null = null;
let googleDocs: docs_v1.Docs | null = null;
let googleDrive: drive_v3.Drive | null = null;
let googleSheets: sheets_v4.Sheets | null = null;
let googleSlides: slides_v1.Slides | null = null;
let googleGmail: gmail_v1.Gmail | null = null;

// --- Initialization ---
// Startup and tool calls share one sign-in attempt, so two browser sign-ins never
// compete for the OAuth callback port.
let pendingInitialization: ReturnType<typeof createGoogleClients> | null = null;
const SIGN_IN_WAIT_MS = 30_000;

function startGoogleClientInitialization() {
  pendingInitialization ??= createGoogleClients().finally(() => {
    pendingInitialization = null;
  });
  return pendingInitialization;
}

/** Used by tools: waits for sign-in, but not for the five minutes a browser sign-in may take. */
async function initializeGoogleClient() {
  let timer: NodeJS.Timeout | undefined;
  const timeout = new Promise<never>((_resolve, reject) => {
    timer = setTimeout(() => {
      reject(new UserError('Google sign-in is still waiting. Finish the sign-in in the browser window on this computer, then try again.'));
    }, SIGN_IN_WAIT_MS);
  });
  try {
    return await Promise.race([startGoogleClientInitialization(), timeout]);
  } finally {
    clearTimeout(timer);
  }
}

async function createGoogleClients() {
if (googleDocs && googleDrive && googleSheets && googleSlides && googleGmail) return { authClient, googleDocs, googleDrive, googleSheets, googleSlides, googleGmail };
if (!authClient) { // Check authClient instead of googleDocs to allow re-attempt
try {
console.error("Attempting to authorize Google API client...");
const client = await authorize();
authClient = client; // Assign client here
googleDocs = google.docs({ version: 'v1', auth: authClient });
googleDrive = google.drive({ version: 'v3', auth: authClient });
googleSheets = google.sheets({ version: 'v4', auth: authClient });
googleSlides = google.slides({ version: 'v1', auth: authClient });
googleGmail = google.gmail({ version: 'v1', auth: authClient });
console.error("Google API client authorized successfully.");
} catch (error) {
console.error("FATAL: Failed to initialize Google API client.");
authClient = null; // Reset on failure
googleDocs = null;
googleDrive = null;
googleSheets = null;
googleSlides = null;
googleGmail = null;
// The server keeps running; each tool call reports this and the next one retries.
const reason = error instanceof Error ? error.message : String(error);
throw new UserError(`Google sign-in failed: ${reason}`);
}
}
// Ensure googleDocs, googleDrive, googleSheets, googleSlides, and googleGmail are set if authClient is valid
if (authClient && !googleDocs) {
googleDocs = google.docs({ version: 'v1', auth: authClient });
}
if (authClient && !googleDrive) {
googleDrive = google.drive({ version: 'v3', auth: authClient });
}
if (authClient && !googleSheets) {
googleSheets = google.sheets({ version: 'v4', auth: authClient });
}
if (authClient && !googleSlides) {
googleSlides = google.slides({ version: 'v1', auth: authClient });
}
if (authClient && !googleGmail) {
googleGmail = google.gmail({ version: 'v1', auth: authClient });
}

if (!googleDocs || !googleDrive || !googleSheets || !googleSlides || !googleGmail) {
throw new Error("Google Docs, Drive, Sheets, Slides, and Gmail clients could not be initialized.");
}

return { authClient, googleDocs, googleDrive, googleSheets, googleSlides, googleGmail };
}

// Set up process-level unhandled error/rejection handlers to prevent crashes
process.on('uncaughtException', (error: NodeJS.ErrnoException) => {
  // Broken stdio pipe = parent died; nothing recoverable, exit cleanly so we don't orphan
  if (error.code === 'EPIPE' || error.code === 'EBADF') {
    console.error('Fatal stdio error, exiting:', error.code);
    process.exit(0);
  }
  console.error('Uncaught Exception:', error);
  // Don't exit on transient errors (timeouts mid-tool-call) — keep server alive
});

// Unhandled-rejection policy:
//   1. Broken stdio (EPIPE/EBADF) = parent dead → exit (parity with uncaughtException).
//   2. Rejection storm (>=10 in 60s) = systemic failure → exit so supervisor restarts with fresh state.
//   3. Otherwise log the full stack + counter context and continue (keeps the safety net for
//      transient googleapis hiccups during tool calls without silently masking real bugs).
const REJECTION_LIMIT = 10;
const REJECTION_WINDOW_MS = 60_000;
let rejectionCount = 0;
let rejectionWindowStart = Date.now();

process.on('unhandledRejection', (reason: unknown) => {
  const code = (reason as NodeJS.ErrnoException | undefined)?.code;
  if (code === 'EPIPE' || code === 'EBADF') {
    console.error('Fatal stdio error in promise rejection, exiting:', code);
    process.exit(0);
  }

  const now = Date.now();
  if (now - rejectionWindowStart > REJECTION_WINDOW_MS) {
    rejectionCount = 0;
    rejectionWindowStart = now;
  }
  rejectionCount++;

  const detail = reason instanceof Error ? (reason.stack ?? reason.message) : String(reason);
  console.error(
    `Unhandled Promise Rejection [${rejectionCount}/${REJECTION_LIMIT} in ${REJECTION_WINDOW_MS / 1000}s]:`,
    detail
  );

  if (rejectionCount >= REJECTION_LIMIT) {
    console.error(
      `FATAL: ${REJECTION_LIMIT} unhandled rejections within ${REJECTION_WINDOW_MS / 1000}s — exiting for clean restart`
    );
    process.exit(1);
  }
});

const server = new FastMCP({
  name: 'Ultimate Google Docs & Sheets MCP Server',
  version: '1.0.0',
  ...(process.env.MCP_HTTP_TOKEN
    ? { authenticate: McpTransport.createBearerAuthenticate(process.env.MCP_HTTP_TOKEN) }
    : {}),
});

let enabledToolGroups: ToolGroup[];
try {
  enabledToolGroups = parseEnabledToolGroups();
} catch (error: unknown) {
  const message = error instanceof Error ? error.message : String(error);
  console.error(`FATAL: Invalid MCP_TOOL_GROUPS: ${message}`);
  process.exit(1);
}
console.error(`Registered tool groups: ${enabledToolGroups.join(', ')}`);

const enabledToolGroupSet = new Set<ToolGroup>(enabledToolGroups);
let currentToolGroup: ToolGroup = 'docs';
const originalAddTool = server.addTool.bind(server);
server.addTool = ((tool: Parameters<FastMCP['addTool']>[0]) => {
  if (enabledToolGroupSet.has(currentToolGroup)) {
    originalAddTool(Suggestions.SUGGESTABLE_TOOLS.has(tool.name) ? Suggestions.withSuggestMode(tool) : tool);
  }
}) as typeof server.addTool;

// --- Helper to get Docs client within tools ---
async function getDocsClient() {
const { googleDocs: docs } = await initializeGoogleClient();
if (!docs) {
throw new UserError("Google Docs client is not initialized. Authentication might have failed during startup or lost connection.");
}
return docs;
}

// --- Helper to get Drive client within tools ---
async function getDriveClient() {
const { googleDrive: drive } = await initializeGoogleClient();
if (!drive) {
throw new UserError("Google Drive client is not initialized. Authentication might have failed during startup or lost connection.");
}
return drive;
}

// --- Helper to get Sheets client within tools ---
async function getSheetsClient() {
const { googleSheets: sheets } = await initializeGoogleClient();
if (!sheets) {
throw new UserError("Google Sheets client is not initialized. Authentication might have failed during startup or lost connection.");
}
return sheets;
}

// --- Helper to get Slides client within tools ---
async function getSlidesClient() {
const { googleSlides: slides } = await initializeGoogleClient();
if (!slides) {
throw new UserError("Google Slides client is not initialized. Authentication might have failed during startup or lost connection.");
}
return slides;
}

// --- Helper to get Gmail client within tools ---
async function getGmailClient() {
const { googleGmail: gmail } = await initializeGoogleClient();
if (!gmail) {
throw new UserError("Gmail client is not initialized. Authentication might have failed during startup or lost connection.");
}
return gmail;
}

// === TOOL DEFINITIONS ===

// --- Foundational Tools ---

server.addTool({
name: 'readGoogleDoc',
description: 'Reads the content of a specific Google Document, optionally returning structured data.',
parameters: DocumentIdParameter.extend({
format: z.enum(['text', 'json', 'markdown']).optional().default('markdown')
.describe("Output format: 'markdown' (default, preserves table structure), 'text' (plain text, no structure), 'json' (raw API structure, verbose)."),
maxLength: z.number().optional().describe('Maximum character limit for text output. If not specified, returns full document content. Use this to limit very large documents.'),
tabId: z.string().optional().describe('The ID of the specific tab to read. If not specified, reads the first tab (or legacy document.body for documents without tabs).'),
showSuggestions: z.boolean().optional().default(false).describe("Show pending suggestions as {++added++} and {--removed--}. 'json' always includes them, so its indexes are safe for edits.")
}),
execute: async (args, { log }) => {
const docs = await getDocsClient();
log.info(`Reading Google Doc: ${args.documentId}, Format: ${args.format}${args.tabId ? `, Tab: ${args.tabId}` : ''}`);

    try {
        // Determine if we need tabs content
        const needsTabsContent = !!args.tabId;

        const fields = args.format === 'json' || args.format === 'markdown'
            ? '*' // Get everything for structure analysis
            : 'body(content(paragraph(elements(textRun(content,suggestedInsertionIds,suggestedDeletionIds)))))'; // Just text content

        const res = await docs.documents.get({
            documentId: args.documentId,
            includeTabsContent: needsTabsContent,
            suggestionsViewMode: args.showSuggestions || args.format === 'json' ? 'SUGGESTIONS_INLINE' : 'PREVIEW_WITHOUT_SUGGESTIONS',
            fields: needsTabsContent ? GDocsHelpers.TAB_READ_CONTENT_FIELDS : fields,
        });
        log.info(`Fetched doc: ${args.documentId}${args.tabId ? ` (tab: ${args.tabId})` : ''}`);

        // If tabId is specified, find the specific tab
        let contentSource: any;
        let targetTab: any;
        if (args.tabId) {
            targetTab = GDocsHelpers.findTabById(res.data, args.tabId);
            if (!targetTab) {
                throw new UserError(`Tab with ID "${args.tabId}" not found in document.`);
            }
            if (!targetTab.documentTab) {
                throw new UserError(`Tab "${args.tabId}" does not have content (may not be a document tab).`);
            }
            contentSource = { body: targetTab.documentTab.body };
            log.info(`Using content from tab: ${targetTab.tabProperties?.title || 'Untitled'}`);
        } else {
            // Use the document body (backward compatible)
            contentSource = res.data;
        }

        if (args.format === 'json') {
            const jsonContent = JSON.stringify(contentSource, null, 2);
            // Apply length limit to JSON if specified
            if (args.maxLength && jsonContent.length > args.maxLength) {
                return jsonContent.substring(0, args.maxLength) + `\n... [JSON truncated: ${jsonContent.length} total chars]`;
            }
            return jsonContent;
        }

        if (args.format === 'markdown') {
            const markdownContent = GDocsHelpers.convertDocsJsonToMarkdown(args.tabId
                ? GDocsHelpers.markdownContentSourceFromDocumentTab(targetTab.documentTab, res.data.lists)
                : contentSource);
            const totalLength = markdownContent.length;
            log.info(`Generated markdown: ${totalLength} characters`);

            // Apply length limit to markdown if specified
            if (args.maxLength && totalLength > args.maxLength) {
                const truncatedContent = markdownContent.substring(0, args.maxLength);
                return `${truncatedContent}\n\n... [Markdown truncated to ${args.maxLength} chars of ${totalLength} total. Use maxLength parameter to adjust limit or remove it to get full content.]`;
            }

            return markdownContent;
        }

        // Default: Text format - extract all text content
        let textContent = '';
        let elementCount = 0;

        // Process all content elements from contentSource
        contentSource.body?.content?.forEach((element: any) => {
            elementCount++;

            // Handle paragraphs
            if (element.paragraph?.elements) {
                element.paragraph.elements.forEach((pe: any) => {
                    if (pe.textRun?.content) {
                        textContent += Suggestions.markSuggestedText(pe.textRun.content, pe.textRun);
                    }
                });
            }

            // Handle tables
            if (element.table?.tableRows) {
                element.table.tableRows.forEach((row: any) => {
                    row.tableCells?.forEach((cell: any) => {
                        cell.content?.forEach((cellElement: any) => {
                            cellElement.paragraph?.elements?.forEach((pe: any) => {
                                if (pe.textRun?.content) {
                                    textContent += Suggestions.markSuggestedText(pe.textRun.content, pe.textRun);
                                }
                            });
                        });
                    });
                });
            }
        });

        if (!textContent.trim()) return "Document found, but appears empty.";

        const totalLength = textContent.length;
        log.info(`Document contains ${totalLength} characters across ${elementCount} elements`);
        log.info(`maxLength parameter: ${args.maxLength || 'not specified'}`);

        // Apply length limit only if specified
        if (args.maxLength && totalLength > args.maxLength) {
            const truncatedContent = textContent.substring(0, args.maxLength);
            log.info(`Truncating content from ${totalLength} to ${args.maxLength} characters`);
            return `Content (truncated to ${args.maxLength} chars of ${totalLength} total):\n---\n${truncatedContent}\n\n... [Document continues for ${totalLength - args.maxLength} more characters. Use maxLength parameter to adjust limit or remove it to get full content.]`;
        }

        // Return full content
        const fullResponse = `Content (${totalLength} characters):\n---\n${textContent}`;
        const responseLength = fullResponse.length;
        log.info(`Returning full content: ${responseLength} characters in response (${totalLength} content + ${responseLength - totalLength} metadata)`);

        return fullResponse;

    } catch (error: any) {
         log.error(`Error reading doc ${args.documentId}: ${error.message || error}`);
         log.error(`Error details: ${JSON.stringify(error.response?.data || error)}`);
         // Handle errors thrown by helpers or API directly
         if (error instanceof UserError) throw error;
         if (error instanceof NotImplementedError) throw error;
         // Generic fallback for API errors not caught by helpers
          if (error.code === 404) throw new UserError(`Doc not found (ID: ${args.documentId}).`);
          if (error.code === 403) throw new UserError(`Permission denied for doc (ID: ${args.documentId}).`);
         // Extract detailed error information from Google API response
         const errorDetails = error.response?.data?.error?.message || error.message || 'Unknown error';
         const errorCode = error.response?.data?.error?.code || error.code;
         throw new UserError(`Failed to read doc: ${errorDetails}${errorCode ? ` (Code: ${errorCode})` : ''}`);
    }

},
});

server.addTool({
name: 'listDocumentTabs',
description: 'Lists all tabs in a Google Document, including their hierarchy, IDs, and structure.',
parameters: DocumentIdParameter.extend({
  includeContent: z.boolean().optional().default(false)
    .describe('Whether to include a content summary for each tab (character count).')
}),
execute: async (args, { log }) => {
  const docs = await getDocsClient();
  log.info(`Listing tabs for document: ${args.documentId}`);

  try {
    // Get document with tabs structure
    const res = await docs.documents.get({
      documentId: args.documentId,
      includeTabsContent: true,
      suggestionsViewMode: 'PREVIEW_WITHOUT_SUGGESTIONS',
      fields: args.includeContent
        ? GDocsHelpers.TAB_LIST_WITH_CONTENT_FIELDS
        : GDocsHelpers.TAB_LIST_FIELDS
    });

    const docTitle = res.data.title || 'Untitled Document';

    // Get all tabs in a flat list with hierarchy info
    const allTabs = GDocsHelpers.getAllTabs(res.data);

    if (allTabs.length === 0) {
      // Shouldn't happen with new structure, but handle edge case
      return `Document "${docTitle}" appears to have no tabs (unexpected).`;
    }

    // Check if it's a single-tab or multi-tab document
    const isSingleTab = allTabs.length === 1;

    // Format the output
    let result = `**Document:** "${docTitle}"\n`;
    result += `**Total tabs:** ${allTabs.length}`;
    result += isSingleTab ? ' (single-tab document)\n\n' : '\n\n';

    if (!isSingleTab) {
      result += `**Tab Structure:**\n`;
      result += `${'─'.repeat(50)}\n\n`;
    }

    allTabs.forEach((tab: GDocsHelpers.TabWithLevel, index: number) => {
      const level = tab.level;
      const tabProperties = tab.tabProperties || {};
      const indent = '  '.repeat(level);

      // For single tab documents, show simplified info
      if (isSingleTab) {
        result += `**Default Tab:**\n`;
        result += `- Tab ID: ${tabProperties.tabId || 'Unknown'}\n`;
        result += `- Title: ${tabProperties.title || '(Untitled)'}\n`;
      } else {
        // For multi-tab documents, show hierarchy
        const prefix = level > 0 ? '└─ ' : '';
        result += `${indent}${prefix}**Tab ${index + 1}:** "${tabProperties.title || 'Untitled Tab'}"\n`;
        result += `${indent}   - ID: ${tabProperties.tabId || 'Unknown'}\n`;
        result += `${indent}   - Index: ${tabProperties.index !== undefined ? tabProperties.index : 'N/A'}\n`;

        if (tabProperties.parentTabId) {
          result += `${indent}   - Parent Tab ID: ${tabProperties.parentTabId}\n`;
        }
      }

      // Optionally include content summary from last element's endIndex
      // (the content mask only fetches endIndex, not textRun.content).
      if (args.includeContent && tab.documentTab) {
        const bodyContent = tab.documentTab.body?.content;
        const lastEndIndex = bodyContent?.[bodyContent.length - 1]?.endIndex;
        const textLength = lastEndIndex && lastEndIndex > 0 ? lastEndIndex - 1 : 0;
        const contentInfo = textLength > 0
          ? `${textLength.toLocaleString()} characters`
          : 'Empty';
        result += `${indent}   - Content: ${contentInfo}\n`;
      }

      if (!isSingleTab) {
        result += '\n';
      }
    });

    // Add usage hint for multi-tab documents
    if (!isSingleTab) {
      result += `\n💡 **Tip:** Use tab IDs with other tools to target specific tabs.`;
    }

    return result;

  } catch (error: any) {
    log.error(`Error listing tabs for doc ${args.documentId}: ${error.message || error}`);
    if (error.code === 404) throw new UserError(`Document not found (ID: ${args.documentId}).`);
    if (error.code === 403) throw new UserError(`Permission denied for document (ID: ${args.documentId}).`);
    throw new UserError(`Failed to list tabs: ${error.message || 'Unknown error'}`);
  }
}
});

server.addTool({
name: 'addTab',
description: 'Adds a new tab to a Google Document. Optionally set title, position, parent tab, and icon emoji.',
parameters: DocumentIdParameter.extend({
  title: z.string().min(1).optional().describe('Tab title. Omitted: Google Docs assigns a default name.'),
  parentTabId: z.string().min(1).optional().describe('Parent tab ID to nest under. Omitted: root-level tab.'),
  index: z.number().int().min(0).optional().describe('Zero-based position among sibling tabs. Omitted: added at the end.'),
  iconEmoji: z.string().min(1).optional().describe('Emoji for the tab icon.'),
}),
execute: async (args, { log }) => {
  const docs = await getDocsClient();
  log.info(`Adding new tab to doc ${args.documentId}`);
  try {
    if (args.parentTabId) {
      await GDocsHelpers.getDocumentTab(docs, args.documentId, args.parentTabId);
    }

    const tabProperties: docs_v1.Schema$TabProperties = {};
    if (args.title !== undefined) tabProperties.title = args.title;
    if (args.parentTabId !== undefined) tabProperties.parentTabId = args.parentTabId;
    if (args.index !== undefined) tabProperties.index = args.index;
    if (args.iconEmoji !== undefined) tabProperties.iconEmoji = args.iconEmoji;

    const result = await GDocsHelpers.executeBatchUpdate(docs, args.documentId, [
      { addDocumentTab: { tabProperties } },
    ]);
    const newTabProps = result.replies?.[0]?.addDocumentTab?.tabProperties;
    if (!newTabProps?.tabId) {
      return 'Tab created successfully, but could not retrieve the new tab details.';
    }
    return JSON.stringify({
      message: `Successfully added new tab "${newTabProps.title || '(untitled)'}"`,
      tabId: newTabProps.tabId,
      title: newTabProps.title,
      index: newTabProps.index,
      parentTabId: newTabProps.parentTabId,
      nestingLevel: newTabProps.nestingLevel,
    });
  } catch (error: any) {
    log.error(`Error adding tab to doc ${args.documentId}: ${error.message || error}`);
    if (error instanceof UserError) throw error;
    throw new UserError(`Failed to add tab: ${error.message || 'Unknown error'}`);
  }
}
});

server.addTool({
name: 'renameTab',
description: 'Renames a tab in a Google Document. Use listDocumentTabs to get tab IDs.',
parameters: DocumentIdParameter.extend({
  tabId: z.string().min(1).describe('The ID of the tab to rename. Use listDocumentTabs to get tab IDs.'),
  newTitle: z.string().min(1).describe('The new title for the tab.'),
}),
execute: async (args, { log }) => {
  const docs = await getDocsClient();
  log.info(`Renaming tab ${args.tabId} to "${args.newTitle}" in doc ${args.documentId}`);
  try {
    await GDocsHelpers.getDocumentTab(docs, args.documentId, args.tabId);
    await GDocsHelpers.executeBatchUpdate(docs, args.documentId, [
      {
        updateDocumentTabProperties: {
          tabProperties: { tabId: args.tabId, title: args.newTitle },
          fields: 'title',
        },
      },
    ]);
    return `Successfully renamed tab "${args.tabId}" to "${args.newTitle}".`;
  } catch (error: any) {
    log.error(`Error renaming tab in doc ${args.documentId}: ${error.message || error}`);
    if (error instanceof UserError) throw error;
    throw new UserError(`Failed to rename tab: ${error.message || 'Unknown error'}`);
  }
}
});

server.addTool({
name: 'appendToGoogleDoc',
description: 'Appends text to the very end of a specific Google Document or tab.',
parameters: DocumentIdParameter.extend({
textToAppend: z.string().min(1).describe('The text to add to the end.'),
addNewlineIfNeeded: z.boolean().optional().default(true).describe("Automatically add a newline before the appended text if the doc doesn't end with one."),
tabId: z.string().optional().describe('The ID of the specific tab to append to. If not specified, appends to the first tab (or legacy document.body for documents without tabs).')
}),
execute: async (args, { log }) => {
const docs = await getDocsClient();
log.info(`Appending to Google Doc: ${args.documentId}${args.tabId ? ` (tab: ${args.tabId})` : ''}`);

    try {
        let endIndex = 1;
        let bodyContent: any;

        if (args.tabId) {
            const targetTab = await GDocsHelpers.getDocumentTab(
                docs,
                args.documentId,
                args.tabId,
                GDocsHelpers.TAB_BODY_END_DOCUMENT_TAB_FIELDS
            );
            bodyContent = targetTab.documentTab?.body?.content;
        } else {
            const docInfo = await docs.documents.get({
                documentId: args.documentId,
                suggestionsViewMode: GDocsHelpers.SUGGESTIONS_VIEW_MODE,
                fields: 'body(content(endIndex)),documentStyle(pageSize)'
            });
            bodyContent = docInfo.data.body?.content;
        }

        if (bodyContent) {
            const lastElement = bodyContent[bodyContent.length - 1];
            if (lastElement?.endIndex) {
                endIndex = lastElement.endIndex - 1; // Insert *before* the final newline of the doc typically
            }
        }

        // Simpler approach: Always assume insertion is needed unless explicitly told not to add newline
        const textToInsert = (args.addNewlineIfNeeded && endIndex > 1 ? '\n' : '') + args.textToAppend;

        if (!textToInsert) return "Nothing to append.";

        const location: any = { index: endIndex };
        if (args.tabId) {
            location.tabId = args.tabId;
        }

        const request: docs_v1.Schema$Request = { insertText: { location, text: textToInsert } };
        await GDocsHelpers.executeBatchUpdate(docs, args.documentId, [request]);

        log.info(`Successfully appended to doc: ${args.documentId}${args.tabId ? ` (tab: ${args.tabId})` : ''}`);
        return `Successfully appended text to ${args.tabId ? `tab ${args.tabId} in ` : ''}document ${args.documentId}.`;
    } catch (error: any) {
         log.error(`Error appending to doc ${args.documentId}: ${error.message || error}`);
         if (error instanceof UserError) throw error;
         if (error instanceof NotImplementedError) throw error;
         throw new UserError(`Failed to append to doc: ${error.message || 'Unknown error'}`);
    }

},
});

server.addTool({
name: 'replaceDocumentWithMarkdown',
description: 'Replace a Doc or tab body with markdown.',
parameters: z.object({
documentId: z.string().describe('Document ID.'),
markdown: z.string().min(1).max(500000).describe('Markdown.'),
preserveTitle: z.boolean().optional().default(false),
tabId: z.string().optional().describe('Tab ID.'),
firstHeadingAsTitle: z.boolean().optional().default(true),
}),
execute: async (args, { log }) => {
const docs = await getDocsClient();
log.info(`Replacing doc ${args.documentId} with markdown (${args.markdown.length} chars)${args.tabId ? ` in tab ${args.tabId}` : ''}`);

try {
    const doc = await docs.documents.get({
        documentId: args.documentId,
        suggestionsViewMode: GDocsHelpers.SUGGESTIONS_VIEW_MODE,
        fields: GDocsHelpers.buildDocumentGetFields(
            'body(content(startIndex,endIndex,paragraph))',
            args.tabId
        ),
    });

    let startIndex = 1;
    let bodyContent: any;

    if (args.tabId) {
        const targetTab = GDocsHelpers.findTabById(doc.data, args.tabId);
        if (!targetTab) {
            throw new UserError(`Tab with ID "${args.tabId}" not found in document.`);
        }
        if (!targetTab.documentTab) {
            throw new UserError(`Tab "${args.tabId}" does not have content (may not be a document tab).`);
        }
        bodyContent = targetTab.documentTab.body?.content;
    } else {
        bodyContent = doc.data.body?.content;
    }

    if (!bodyContent) {
        throw new UserError('No content found in document/tab');
    }

    let endIndex = bodyContent[bodyContent.length - 1].endIndex! - 1;

    if (args.preserveTitle) {
        for (const element of bodyContent) {
            if (element.paragraph && element.endIndex) {
                startIndex = element.endIndex;
                break;
            }
        }
    }

    if (endIndex > startIndex) {
        const deleteRange: any = { startIndex, endIndex };
        if (args.tabId) {
            deleteRange.tabId = args.tabId;
        }
        log.info(`Deleting content from index ${startIndex} to ${endIndex}`);
        await GDocsHelpers.executeBatchUpdate(docs, args.documentId, [
            { deleteContentRange: { range: deleteRange } },
        ]);
    }

    // A suggested delete leaves the old text in place, so there is no leftover paragraph to clean.
    if (endIndex > startIndex && !Suggestions.isSuggesting()) {
        const docAfterDelete = await docs.documents.get({
            documentId: args.documentId,
            suggestionsViewMode: GDocsHelpers.SUGGESTIONS_VIEW_MODE,
            fields: args.tabId ? GDocsHelpers.TAB_BODY_RANGE_FIELDS : 'body(content(startIndex,endIndex))',
        });

        let survivorContent: any;
        if (args.tabId) {
            const tab = GDocsHelpers.findTabById(docAfterDelete.data, args.tabId);
            survivorContent = tab?.documentTab?.body?.content;
        } else {
            survivorContent = docAfterDelete.data.body?.content;
        }
        const survivorEnd = survivorContent
            ? survivorContent[survivorContent.length - 1].endIndex!
            : startIndex + 1;

        const survivorRange: any = { startIndex, endIndex: survivorEnd };
        if (args.tabId) {
            survivorRange.tabId = args.tabId;
        }

        const cleanupRequests: any[] = [
            { deleteParagraphBullets: { range: survivorRange } },
            {
                updateTextStyle: {
                    range: survivorRange,
                    textStyle: {
                        underline: false,
                        bold: false,
                        italic: false,
                        strikethrough: false,
                        foregroundColor: {},
                        backgroundColor: {},
                    },
                    fields: 'underline,bold,italic,strikethrough,foregroundColor,backgroundColor',
                },
            },
        ];

        try {
            await GDocsHelpers.executeBatchUpdate(docs, args.documentId, cleanupRequests);
            log.info(`Cleaned surviving paragraph (bullets + text style) at range ${startIndex}-${survivorEnd}`);
        } catch (e: any) {
            log.info(`Survivor cleanup skipped: ${e.message}`);
        }
    }

    const result = await insertMarkdown(docs, args.documentId, args.markdown, {
        startIndex,
        tabId: args.tabId,
        firstHeadingAsTitle: args.firstHeadingAsTitle ?? true,
    });

    const debugSummary = formatInsertResult(result);
    log.info(debugSummary);
    return `Successfully replaced document content with ${args.markdown.length} characters of markdown.\n\n${debugSummary}`;
} catch (error: any) {
    log.error(`Error replacing document with markdown: ${error.message}`);
    if (error instanceof UserError) throw error;
    if (error instanceof MarkdownConversionError) {
        throw new UserError(error.message);
    }
    throw new UserError(`Failed to apply markdown: ${error.message || 'Unknown error'}`);
}
}
});

server.addTool({
name: 'appendMarkdownToGoogleDoc',
description: 'Append markdown to a Doc or tab.',
parameters: z.object({
documentId: z.string().describe('Document ID.'),
markdown: z.string().min(1).max(500000).describe('Markdown.'),
addNewlineIfNeeded: z.boolean().optional().default(true),
tabId: z.string().optional().describe('Tab ID.'),
firstHeadingAsTitle: z.boolean().optional().default(false),
}),
execute: async (args, { log }) => {
const docs = await getDocsClient();
log.info(`Appending markdown to doc ${args.documentId} (${args.markdown.length} chars)${args.tabId ? ` in tab ${args.tabId}` : ''}`);

try {
    const doc = await docs.documents.get({
        documentId: args.documentId,
        suggestionsViewMode: GDocsHelpers.SUGGESTIONS_VIEW_MODE,
        fields: args.tabId ? GDocsHelpers.TAB_BODY_END_INDEX_FIELDS : 'body(content(endIndex))',
    });

    let bodyContent: any;

    if (args.tabId) {
        const targetTab = GDocsHelpers.findTabById(doc.data, args.tabId);
        if (!targetTab) {
            throw new UserError(`Tab with ID "${args.tabId}" not found in document.`);
        }
        if (!targetTab.documentTab) {
            throw new UserError(`Tab "${args.tabId}" does not have content (may not be a document tab).`);
        }
        bodyContent = targetTab.documentTab.body?.content;
    } else {
        bodyContent = doc.data.body?.content;
    }

    if (!bodyContent) {
        throw new UserError('No content found in document/tab');
    }

    let startIndex = bodyContent[bodyContent.length - 1].endIndex! - 1;
    log.info(`Document end index: ${startIndex}`);

    if (args.addNewlineIfNeeded && startIndex > 1) {
        const location: any = { index: startIndex };
        if (args.tabId) {
            location.tabId = args.tabId;
        }
        await GDocsHelpers.executeBatchUpdate(docs, args.documentId, [
            { insertText: { location, text: '\n\n' } },
        ]);
        startIndex += 2;
        log.info(`Added spacing, new start index: ${startIndex}`);
    }

    const result = await insertMarkdown(docs, args.documentId, args.markdown, {
        startIndex,
        tabId: args.tabId,
        firstHeadingAsTitle: args.firstHeadingAsTitle,
    });

    const debugSummary = formatInsertResult(result);
    log.info(debugSummary);
    return `Successfully appended ${args.markdown.length} characters of markdown.\n\n${debugSummary}`;
} catch (error: any) {
    log.error(`Error appending markdown: ${error.message}`);
    if (error instanceof UserError) throw error;
    if (error instanceof MarkdownConversionError) {
        throw new UserError(error.message);
    }
    throw new UserError(`Failed to append markdown: ${error.message}`);
}
}
});

server.addTool({
name: 'replaceRangeWithMarkdown',
description: 'Replace a Doc or tab range with markdown.',
parameters: z.object({
documentId: z.string().describe('Document ID.'),
startIndex: z.number().int().min(1).describe('Start index.'),
endIndex: z.number().int().min(1).describe('End index.'),
markdown: z.string().min(1).max(500000).describe('Markdown.'),
tabId: z.string().optional().describe('Tab ID.'),
}).refine((data) => data.endIndex > data.startIndex, {
message: 'endIndex must be greater than startIndex',
path: ['endIndex'],
}),
execute: async (args, { log }) => {
const docs = await getDocsClient();
log.info(`Replacing range ${args.startIndex}-${args.endIndex} in doc ${args.documentId} with markdown (${args.markdown.length} chars)${args.tabId ? ` in tab ${args.tabId}` : ''}`);

try {
    if (args.endIndex <= args.startIndex) {
        throw new UserError('endIndex must be greater than startIndex');
    }

    if (args.tabId) {
        const doc = await docs.documents.get({
            documentId: args.documentId,
            suggestionsViewMode: GDocsHelpers.SUGGESTIONS_VIEW_MODE,
            fields: GDocsHelpers.TAB_VERIFY_FIELDS,
        });
        const targetTab = GDocsHelpers.findTabById(doc.data, args.tabId);
        if (!targetTab) {
            throw new UserError(`Tab with ID "${args.tabId}" not found in document.`);
        }
        if (!targetTab.documentTab) {
            throw new UserError(`Tab "${args.tabId}" does not have content (may not be a document tab).`);
        }
    }

    const deleteRange: any = {
        startIndex: args.startIndex,
        endIndex: args.endIndex,
    };
    if (args.tabId) {
        deleteRange.tabId = args.tabId;
    }

    log.info(`Deleting content from index ${args.startIndex} to ${args.endIndex}`);
    await GDocsHelpers.executeBatchUpdate(docs, args.documentId, [
        { deleteContentRange: { range: deleteRange } },
    ]);

    const result = await insertMarkdown(docs, args.documentId, args.markdown, {
        startIndex: args.startIndex,
        tabId: args.tabId,
    });

    const debugSummary = formatInsertResult(result);
    log.info(debugSummary);
    return `Successfully replaced range ${args.startIndex}-${args.endIndex} with ${args.markdown.length} characters of markdown.\n\n${debugSummary}`;
} catch (error: any) {
    log.error(`Error replacing range with markdown: ${error.message}`);
    if (error instanceof UserError) throw error;
    if (error instanceof MarkdownConversionError) {
        throw new UserError(error.message);
    }
    throw new UserError(`Failed to replace range with markdown: ${error.message || 'Unknown error'}`);
}
}
});

server.addTool({
name: 'insertText',
description: 'Inserts text at a specific index within the document body or a specific tab.',
parameters: DocumentIdParameter.extend({
textToInsert: z.string().min(1).describe('The text to insert.'),
index: z.number().int().min(1).describe('The index (1-based) where the text should be inserted.'),
tabId: z.string().optional().describe('The ID of the specific tab to insert into. If not specified, inserts into the first tab (or legacy document.body for documents without tabs).')
}),

execute: async (args, { log }) => {
const docs = await getDocsClient();
log.info(`Inserting text in doc ${args.documentId} at index ${args.index}${args.tabId ? ` (tab: ${args.tabId})` : ''}`);
try {
    if (args.tabId) {
        await GDocsHelpers.getDocumentTab(docs, args.documentId, args.tabId);

        // Insert with tabId
        const location: any = { index: args.index, tabId: args.tabId };
        const request: docs_v1.Schema$Request = { insertText: { location, text: args.textToInsert } };
        await GDocsHelpers.executeBatchUpdate(docs, args.documentId, [request]);
    } else {
        // Use existing helper for backward compatibility
        await GDocsHelpers.insertText(docs, args.documentId, args.textToInsert, args.index);
    }
    return `Successfully inserted text at index ${args.index}${args.tabId ? ` in tab ${args.tabId}` : ''}.`;
} catch (error: any) {
log.error(`Error inserting text in doc ${args.documentId}: ${error.message || error}`);
if (error instanceof UserError) throw error;
throw new UserError(`Failed to insert text: ${error.message || 'Unknown error'}`);
}
}
});

server.addTool({
name: 'replaceAllText',
description: 'Finds and replaces all occurrences of a text string in a Google Document. Useful for adapting templates or bulk text changes.',
parameters: z.object({
  documentId: z.string().describe('The ID of the Google Document.'),
  findText: z.string().min(1).describe('The text to find.'),
  replaceText: z.string().describe('The replacement text.'),
  matchCase: z.boolean().optional().default(true).describe('Whether the search should be case-sensitive.'),
  tabId: z.string().min(1).optional().describe('Limit replacement to this tab. Omit to replace across the whole document.'),
}),
execute: async (args, { log }) => {
  const docs = await getDocsClient();
  log.info(`Replacing all "${args.findText}" with "${args.replaceText}" in doc ${args.documentId}${args.tabId ? ` (tab: ${args.tabId})` : ''}`);
  try {
    if (args.tabId) {
      await GDocsHelpers.getDocumentTab(docs, args.documentId, args.tabId);
    }
    const request: docs_v1.Schema$Request = {
      replaceAllText: {
        containsText: {
          text: args.findText,
          matchCase: args.matchCase,
        },
        replaceText: args.replaceText,
        ...(args.tabId ? { tabsCriteria: { tabIds: [args.tabId] } } : {}),
      },
    };
    const result = await GDocsHelpers.executeBatchUpdate(docs, args.documentId, [request]);
    const occurrences = result.replies?.[0]?.replaceAllText?.occurrencesChanged || 0;
    return `Replaced ${occurrences} occurrence(s) of "${args.findText}" with "${args.replaceText}".`;
  } catch (error: any) {
    log.error(`Error replacing text in doc ${args.documentId}: ${error.message || error}`);
    if (error instanceof UserError) throw error;
    throw new UserError(`Failed to replace text: ${error.message || 'Unknown error'}`);
  }
}
});

server.addTool({
name: 'deleteRange',
description: 'Deletes content within a specified range (start index inclusive, end index exclusive) from the document or a specific tab.',
parameters: DocumentIdParameter.extend({
  startIndex: z.number().int().min(1).describe('The starting index of the text range (inclusive, starts from 1).'),
  endIndex: z.number().int().min(1).describe('The ending index of the text range (exclusive).'),
  tabId: z.string().optional().describe('The ID of the specific tab to delete from. If not specified, deletes from the first tab (or legacy document.body for documents without tabs).')
}).refine(data => data.endIndex > data.startIndex, {
  message: "endIndex must be greater than startIndex",
  path: ["endIndex"],
}),
execute: async (args, { log }) => {
const docs = await getDocsClient();
log.info(`Deleting range ${args.startIndex}-${args.endIndex} in doc ${args.documentId}${args.tabId ? ` (tab: ${args.tabId})` : ''}`);
if (args.endIndex <= args.startIndex) {
throw new UserError("End index must be greater than start index for deletion.");
}
try {
    if (args.tabId) {
        await GDocsHelpers.getDocumentTab(docs, args.documentId, args.tabId);
    }

    const range: any = { startIndex: args.startIndex, endIndex: args.endIndex };
    if (args.tabId) {
        range.tabId = args.tabId;
    }

    const request: docs_v1.Schema$Request = {
        deleteContentRange: { range }
    };
    await GDocsHelpers.executeBatchUpdate(docs, args.documentId, [request]);
    return `Successfully deleted content in range ${args.startIndex}-${args.endIndex}${args.tabId ? ` in tab ${args.tabId}` : ''}.`;
} catch (error: any) {
    log.error(`Error deleting range in doc ${args.documentId}: ${error.message || error}`);
    if (error instanceof UserError) throw error;
    throw new UserError(`Failed to delete range: ${error.message || 'Unknown error'}`);
}
}
});

// --- Advanced Formatting & Styling Tools ---

server.addTool({
name: 'applyTextStyle',
description: 'Applies character-level formatting (bold, color, font, etc.) to a specific range or found text.',
parameters: ApplyTextStyleToolParameters,
execute: async (args: ApplyTextStyleToolArgs, { log }) => {
const docs = await getDocsClient();
let { startIndex, endIndex } = args.target as any; // Will be updated if target is text

        log.info(`Applying text style in doc ${args.documentId}. Target: ${JSON.stringify(args.target)}, Style: ${JSON.stringify(args.style)}`);

        try {
            // Determine target range
            if ('textToFind' in args.target) {
                const range = await GDocsHelpers.findTextRange(docs, args.documentId, args.target.textToFind, args.target.matchInstance);
                if (!range) {
                    throw new UserError(`Could not find instance ${args.target.matchInstance} of text "${args.target.textToFind}".`);
                }
                startIndex = range.startIndex;
                endIndex = range.endIndex;
                log.info(`Found text "${args.target.textToFind}" (instance ${args.target.matchInstance}) at range ${startIndex}-${endIndex}`);
            }

            if (startIndex === undefined || endIndex === undefined) {
                 throw new UserError("Target range could not be determined.");
            }
             if (endIndex <= startIndex) {
                 throw new UserError("End index must be greater than start index for styling.");
            }

            // Build the request
            const requestInfo = GDocsHelpers.buildUpdateTextStyleRequest(startIndex, endIndex, args.style);
            if (!requestInfo) {
                 return "No valid text styling options were provided.";
            }

            await GDocsHelpers.executeBatchUpdate(docs, args.documentId, [requestInfo.request]);
            return `Successfully applied text style (${requestInfo.fields.join(', ')}) to range ${startIndex}-${endIndex}.`;

        } catch (error: any) {
            log.error(`Error applying text style in doc ${args.documentId}: ${error.message || error}`);
            if (error instanceof UserError) throw error;
            if (error instanceof NotImplementedError) throw error; // Should not happen here
            throw new UserError(`Failed to apply text style: ${error.message || 'Unknown error'}`);
        }
    }

});

server.addTool({
name: 'modifyText',
description: 'Insert, replace, and/or format text in one operation. Target by range, found text, or insertion index.',
parameters: DocumentIdParameter.extend({
  target: z.union([
    z.object({
      startIndex: z.number().int().min(1),
      endIndex: z.number().int().min(1),
    }).refine((d) => d.endIndex > d.startIndex, { message: 'endIndex must be greater than startIndex', path: ['endIndex'] }),
    z.object({
      textToFind: z.string().min(1),
      matchInstance: z.number().int().min(1).optional().default(1),
    }),
    z.object({
      insertionIndex: z.number().int().min(1),
    }),
  ]),
  text: z.string().optional(),
  style: CompactTextStyleParameters.optional(),
  tabId: z.string().min(1).optional(),
})
  .refine((args) => args.text !== undefined || args.style !== undefined, {
    message: 'At least one of text or style must be provided.',
  })
  .refine(
    (args) => {
      if ('insertionIndex' in args.target && args.text === undefined) return false;
      return true;
    },
    { message: 'text is required when using insertionIndex target (no existing range to format).' }
  ),
execute: async (args, { log }) => {
  const docs = await getDocsClient();
  log.info(`modifyText on doc ${args.documentId}`);
  try {
    if (args.tabId) {
      await GDocsHelpers.getDocumentTab(docs, args.documentId, args.tabId);
    }
    let startIndex: number;
    let endIndex: number | undefined;
    if ('insertionIndex' in args.target) {
      startIndex = args.target.insertionIndex;
      endIndex = undefined;
    } else if ('textToFind' in args.target) {
      const range = await GDocsHelpers.findTextRange(
        docs,
        args.documentId,
        args.target.textToFind,
        args.target.matchInstance,
        args.tabId
      );
      if (!range) {
        throw new UserError(
          `Could not find instance ${args.target.matchInstance ?? 1} of text "${args.target.textToFind}"${args.tabId ? ` in tab ${args.tabId}` : ''}.`
        );
      }
      startIndex = range.startIndex;
      endIndex = range.endIndex;
    } else {
      startIndex = (args.target as { startIndex: number; endIndex: number }).startIndex;
      endIndex = (args.target as { startIndex: number; endIndex: number }).endIndex;
    }
    if (startIndex < 1) startIndex = 1;
    const requests = GDocsHelpers.buildModifyTextRequests({
      startIndex,
      endIndex,
      text: args.text,
      style: args.style,
      tabId: args.tabId,
    });
    if (requests.length === 0) {
      return 'No operations to perform.';
    }
    await GDocsHelpers.executeBatchUpdate(docs, args.documentId, requests);
    const actions: string[] = [];
    if (endIndex !== undefined && args.text !== undefined) actions.push('replaced text');
    else if (args.text !== undefined) actions.push('inserted text');
    if (args.style) actions.push('applied formatting');
    return `Successfully ${actions.join(' and ')} at range ${startIndex}-${endIndex ?? startIndex + (args.text?.length ?? 0)}${args.tabId ? ` in tab ${args.tabId}` : ''}.`;
  } catch (error: any) {
    log.error(`Error in modifyText for doc ${args.documentId}: ${error.message || error}`);
    if (error instanceof UserError) throw error;
    throw new UserError(`Failed to modify text: ${error.message || 'Unknown error'}`);
  }
}
});

server.addTool({
name: 'batchApplyTextStyle',
description: 'Applies text style to many ranges in one call. Unresolved textToFind targets are skipped.',
parameters: BatchApplyTextStyleToolParameters,
execute: async (args: BatchApplyTextStyleToolArgs, { log }) => {
  const docs = await getDocsClient();
  log.info(`Batch-applying text style in doc ${args.documentId}. Operations: ${args.operations.length}`);
  if (args.tabId) {
    await GDocsHelpers.getDocumentTab(docs, args.documentId, args.tabId);
  }
  const requests: docs_v1.Schema$Request[] = [];
  const skipped: { index: number; reason: string }[] = [];
  const fieldsSeen = new Set<string>();
  for (let i = 0; i < args.operations.length; i++) {
    const op = args.operations[i];
    let startIndex: number | undefined;
    let endIndex: number | undefined;
    try {
      if ('textToFind' in op.target) {
        const range = await GDocsHelpers.findTextRange(
          docs,
          args.documentId,
          op.target.textToFind,
          op.target.matchInstance,
          args.tabId
        );
        if (!range) {
          skipped.push({
            index: i,
            reason: `Could not find instance ${op.target.matchInstance} of text "${op.target.textToFind}".`,
          });
          continue;
        }
        startIndex = range.startIndex;
        endIndex = range.endIndex;
      } else {
        startIndex = op.target.startIndex;
        endIndex = op.target.endIndex;
      }
      if (startIndex === undefined || endIndex === undefined || endIndex <= startIndex) {
        skipped.push({ index: i, reason: 'Target range could not be determined.' });
        continue;
      }
      const requestInfo = GDocsHelpers.buildUpdateTextStyleRequest(
        startIndex,
        endIndex,
        op.style,
        args.tabId
      );
      if (!requestInfo) {
        skipped.push({ index: i, reason: 'No valid text styling options were provided.' });
        continue;
      }
      requests.push(requestInfo.request);
      requestInfo.fields.forEach((f) => fieldsSeen.add(f));
    } catch (error: any) {
      skipped.push({ index: i, reason: error.message || 'Unknown error resolving target.' });
    }
  }
  if (requests.length === 0) {
    throw new UserError(`No operations could be applied. Skipped: ${JSON.stringify(skipped)}`);
  }
  try {
    await GDocsHelpers.executeBatchUpdate(docs, args.documentId, requests);
  } catch (error: any) {
    throw new UserError(`Failed to batch apply text style: ${error.message || error}`);
  }
  const apiCalls = Math.ceil(requests.length / 50);
  const summary =
    `Applied ${requests.length}/${args.operations.length} text style operation(s) ` +
    `(${Array.from(fieldsSeen).join(', ')}) to doc ${args.documentId} in ${apiCalls} Docs API call(s).`;
  if (skipped.length > 0) {
    return `${summary} Skipped ${skipped.length}: ${JSON.stringify(skipped)}`;
  }
  return summary;
}
});

server.addTool({
name: 'applyParagraphStyle',
description: 'Applies paragraph-level formatting (alignment, spacing, named styles like Heading 1) to the paragraph(s) containing specific text, an index, or a range.',
parameters: ApplyParagraphStyleToolParameters,
execute: async (args: ApplyParagraphStyleToolArgs, { log }) => {
const docs = await getDocsClient();
let startIndex: number | undefined;
let endIndex: number | undefined;

        log.info(`Applying paragraph style to document ${args.documentId}`);
        log.info(`Style options: ${JSON.stringify(args.style)}`);
        log.info(`Target specification: ${JSON.stringify(args.target)}`);

        try {
            // STEP 1: Determine the target paragraph's range based on the targeting method
            if ('textToFind' in args.target) {
                // Find the text first
                log.info(`Finding text "${args.target.textToFind}" (instance ${args.target.matchInstance || 1})`);
                const textRange = await GDocsHelpers.findTextRange(
                    docs,
                    args.documentId,
                    args.target.textToFind,
                    args.target.matchInstance || 1
                );

                if (!textRange) {
                    throw new UserError(`Could not find "${args.target.textToFind}" in the document.`);
                }

                log.info(`Found text at range ${textRange.startIndex}-${textRange.endIndex}, now locating containing paragraph`);

                // Then find the paragraph containing this text
                const paragraphRange = await GDocsHelpers.getParagraphRange(
                    docs,
                    args.documentId,
                    textRange.startIndex
                );

                if (!paragraphRange) {
                    throw new UserError(`Found the text but could not determine the paragraph boundaries.`);
                }

                startIndex = paragraphRange.startIndex;
                endIndex = paragraphRange.endIndex;
                log.info(`Text is contained within paragraph at range ${startIndex}-${endIndex}`);

            } else if ('indexWithinParagraph' in args.target) {
                // Find paragraph containing the specified index
                log.info(`Finding paragraph containing index ${args.target.indexWithinParagraph}`);
                const paragraphRange = await GDocsHelpers.getParagraphRange(
                    docs,
                    args.documentId,
                    args.target.indexWithinParagraph
                );

                if (!paragraphRange) {
                    throw new UserError(`Could not find paragraph containing index ${args.target.indexWithinParagraph}.`);
                }

                startIndex = paragraphRange.startIndex;
                endIndex = paragraphRange.endIndex;
                log.info(`Located paragraph at range ${startIndex}-${endIndex}`);

            } else if ('startIndex' in args.target && 'endIndex' in args.target) {
                // Use directly provided range
                startIndex = args.target.startIndex;
                endIndex = args.target.endIndex;
                log.info(`Using provided paragraph range ${startIndex}-${endIndex}`);
            }

            // Verify that we have a valid range
            if (startIndex === undefined || endIndex === undefined) {
                throw new UserError("Could not determine target paragraph range from the provided information.");
            }

            if (endIndex <= startIndex) {
                throw new UserError(`Invalid paragraph range: end index (${endIndex}) must be greater than start index (${startIndex}).`);
            }

            // STEP 2: Build and apply the paragraph style request
            log.info(`Building paragraph style request for range ${startIndex}-${endIndex}`);
            const requestInfo = GDocsHelpers.buildUpdateParagraphStyleRequest(startIndex, endIndex, args.style);

            if (!requestInfo) {
                return "No valid paragraph styling options were provided.";
            }

            log.info(`Applying styles: ${requestInfo.fields.join(', ')}`);
            await GDocsHelpers.executeBatchUpdate(docs, args.documentId, [requestInfo.request]);

            return `Successfully applied paragraph styles (${requestInfo.fields.join(', ')}) to the paragraph.`;

        } catch (error: any) {
            // Detailed error logging
            log.error(`Error applying paragraph style in doc ${args.documentId}:`);
            log.error(error.stack || error.message || error);

            if (error instanceof UserError) throw error;
            if (error instanceof NotImplementedError) throw error;

            // Provide a more helpful error message
            throw new UserError(`Failed to apply paragraph style: ${error.message || 'Unknown error'}`);
        }
    }
});

// --- Structure & Content Tools ---

server.addTool({
name: 'insertTable',
description: 'Inserts a new table with the specified dimensions at a given index.',
parameters: DocumentIdParameter.extend({
rows: z.number().int().min(1).describe('Number of rows for the new table.'),
columns: z.number().int().min(1).describe('Number of columns for the new table.'),
index: z.number().int().min(1).describe('The index (1-based) where the table should be inserted.'),
}),
execute: async (args, { log }) => {
const docs = await getDocsClient();
log.info(`Inserting ${args.rows}x${args.columns} table in doc ${args.documentId} at index ${args.index}`);
try {
await GDocsHelpers.createTable(docs, args.documentId, args.rows, args.columns, args.index);
// The API response contains info about the created table, but might be too complex to return here.
return `Successfully inserted a ${args.rows}x${args.columns} table at index ${args.index}.`;
} catch (error: any) {
log.error(`Error inserting table in doc ${args.documentId}: ${error.message || error}`);
if (error instanceof UserError) throw error;
throw new UserError(`Failed to insert table: ${error.message || 'Unknown error'}`);
}
}
});

server.addTool({
name: 'insertTableWithData',
description: 'Inserts a table pre-populated with a 2D string array. Optionally bolds the first row as a header.',
parameters: DocumentIdParameter.extend({
  data: z.array(z.array(z.string()).max(50)).min(1).max(200),
  index: z.number().int().min(1),
  hasHeaderRow: z.boolean().optional().default(false),
  tabId: z.string().min(1).optional(),
}),
execute: async (args, { log }) => {
  const docs = await getDocsClient();
  const numRows = args.data.length;
  const numCols = args.data.reduce((max, row) => Math.max(max, row.length), 0);
  log.info(`Inserting ${numRows}x${numCols} table with data in doc ${args.documentId} at index ${args.index}`);
  try {
    if (args.tabId) {
      await GDocsHelpers.getDocumentTab(docs, args.documentId, args.tabId);
    }
    const requests = GDocsHelpers.buildInsertTableWithDataRequests(
      args.data,
      args.index,
      args.hasHeaderRow ?? false,
      args.tabId
    );
    await GDocsHelpers.executeBatchUpdate(docs, args.documentId, requests);
    return (
      `Successfully inserted a ${numRows}x${numCols} table with data at index ${args.index}` +
      `${args.tabId ? ` in tab ${args.tabId}` : ''}. ` +
      `${args.hasHeaderRow ? 'Header row bolded. ' : ''}`
    );
  } catch (error: any) {
    log.error(`Error inserting table with data in doc ${args.documentId}: ${error.message || error}`);
    if (error instanceof UserError) throw error;
    throw new UserError(`Failed to insert table with data: ${error.message || 'Unknown error'}`);
  }
}
});

server.addTool({
name: 'listDocumentTables',
description: 'Lists tables with stable IDs (table:body:N or table:<tabId>:N), ranges, and dimensions.',
parameters: DocumentIdParameter.extend({
  tabId: z.string().min(1).optional(),
}),
execute: async (args, { log }) => {
  const docs = await getDocsClient();
  log.info(`Listing document tables for ${args.documentId}${args.tabId ? ` (tab: ${args.tabId})` : ''}`);
  try {
    let doc: docs_v1.Schema$Document;
    if (args.tabId) {
      const tab = await GDocsHelpers.getDocumentTab(
        docs,
        args.documentId,
        args.tabId,
        `documentTab(${GDocsHelpers.TABLE_CONTENT_BASIC_BODY_FIELDS})`
      );
      doc = { tabs: [tab] };
    } else {
      const res = await docs.documents.get({
        documentId: args.documentId,
        fields: GDocsHelpers.TABLE_CONTENT_BASIC_BODY_FIELDS,
      });
      doc = res.data;
    }
    const tables = GDocsHelpers.extractDocumentTables(doc, args.tabId).map((table) => ({
      tableId: table.tableId,
      startIndex: table.startIndex,
      endIndex: table.endIndex,
      rowCount: table.rowCount,
      columnCount: table.columnCount,
    }));
    return JSON.stringify({ tables }, null, 2);
  } catch (error: any) {
    log.error(`Error listing tables for doc ${args.documentId}: ${error.message || error}`);
    if (error instanceof UserError) throw error;
    if (error.code === 404) throw new UserError(`Document not found (ID: ${args.documentId}).`);
    if (error.code === 403) throw new UserError(`Permission denied for document (ID: ${args.documentId}).`);
    throw new UserError(`Failed to list document tables: ${error.message || 'Unknown error'}`);
  }
}
});

server.addTool({
name: 'cloneTable',
description: 'Clones a source Docs table into a target document, copying text and optional styles.',
parameters: DocumentIdParameter.extend({
  sourceDocumentId: z.string().min(1),
  sourceTableId: z.string().min(1),
  index: z.number().int().min(1),
  sourceTabId: z.string().min(1).optional(),
  targetTabId: z.string().min(1).optional(),
  copyColumnWidths: z.boolean().optional().default(true),
  copyRowStyles: z.boolean().optional().default(true),
  copyCellStyles: z.boolean().optional().default(true),
  copyPinnedHeaderRows: z.boolean().optional().default(true),
  copyHeaderBold: z.boolean().optional().default(true),
}),
execute: async (args, { log }) => {
  const docs = await getDocsClient();
  const copyColumnWidths = args.copyColumnWidths ?? true;
  const copyRowStyles = args.copyRowStyles ?? true;
  const copyCellStyles = args.copyCellStyles ?? true;
  const copyPinnedHeaderRows = args.copyPinnedHeaderRows ?? true;
  const copyHeaderBold = args.copyHeaderBold ?? true;
  log.info(`Cloning table ${args.sourceTableId} from ${args.sourceDocumentId} into ${args.documentId} at index ${args.index}`);
  try {
    let sourceDoc: docs_v1.Schema$Document;
    if (args.sourceTabId) {
      const sourceTab = await GDocsHelpers.getDocumentTab(
        docs,
        args.sourceDocumentId,
        args.sourceTabId,
        `documentTab(${GDocsHelpers.CLONE_TABLE_SOURCE_BODY_FIELDS})`
      );
      sourceDoc = { tabs: [sourceTab] };
    } else {
      const sourceRes = await docs.documents.get({
        documentId: args.sourceDocumentId,
        fields: GDocsHelpers.CLONE_TABLE_SOURCE_BODY_FIELDS,
      });
      sourceDoc = sourceRes.data;
    }
    const snapshot = GDocsHelpers.extractTableSnapshot(sourceDoc, args.sourceTableId, args.sourceTabId);
    if (!snapshot) {
      throw new UserError(
        `Source table "${args.sourceTableId}" was not found in source document ${args.sourceDocumentId}.`
      );
    }
    if (snapshot.rowCount === 0 || snapshot.columnCount === 0) {
      throw new UserError(`Source table "${args.sourceTableId}" is empty and cannot be cloned.`);
    }
    if (args.targetTabId) {
      await GDocsHelpers.getDocumentTab(docs, args.documentId, args.targetTabId);
    }
    const insertRequests = GDocsHelpers.buildInsertTableWithDataRequests(
      snapshot.data,
      args.index,
      false,
      args.targetTabId
    );
    await GDocsHelpers.executeBatchUpdate(docs, args.documentId, insertRequests);

    let targetDoc: docs_v1.Schema$Document;
    if (args.targetTabId) {
      const targetTab = await GDocsHelpers.getDocumentTab(
        docs,
        args.documentId,
        args.targetTabId,
        `documentTab(${GDocsHelpers.CLONE_TABLE_TARGET_BODY_FIELDS})`
      );
      targetDoc = { tabs: [targetTab] };
    } else {
      const targetRes = await docs.documents.get({
        documentId: args.documentId,
        fields: GDocsHelpers.CLONE_TABLE_TARGET_BODY_FIELDS,
      });
      targetDoc = targetRes.data;
    }
    const targetTable = GDocsHelpers.extractDocumentTables(targetDoc, args.targetTabId)
      .filter(
        (table) =>
          table.startIndex != null &&
          table.startIndex >= args.index &&
          table.rowCount === snapshot.rowCount &&
          table.columnCount === snapshot.columnCount
      )
      .sort(
        (a, b) =>
          (a.startIndex ?? Number.MAX_SAFE_INTEGER) - (b.startIndex ?? Number.MAX_SAFE_INTEGER)
      )[0];
    if (!targetTable || targetTable.startIndex == null) {
      throw new UserError(
        'Cloned target table was inserted, but could not be re-located safely for style copying.'
      );
    }
    const styleRequests: docs_v1.Schema$Request[] = [];
    if (copyColumnWidths) {
      for (const columnStyle of snapshot.columnStyles) {
        if (columnStyle.widthType !== 'FIXED_WIDTH' || !columnStyle.widthPt) continue;
        styleRequests.push(
          GDocsHelpers.buildTableColumnWidthRequest(
            targetTable.startIndex,
            [columnStyle.columnIndex],
            columnStyle.widthPt,
            args.targetTabId
          )
        );
      }
    }
    if (copyRowStyles) {
      for (const rowStyle of snapshot.rowStyles) {
        const request = GDocsHelpers.buildTableRowStyleRequest(
          targetTable.startIndex,
          [rowStyle.rowIndex],
          rowStyle.minRowHeightPt,
          rowStyle.preventOverflow,
          args.targetTabId
        );
        if (request) styleRequests.push(request);
      }
    }
    if (copyPinnedHeaderRows && snapshot.pinnedHeaderRowsCount > 0) {
      styleRequests.push(
        GDocsHelpers.buildPinTableHeaderRowsRequest(
          targetTable.startIndex,
          snapshot.pinnedHeaderRowsCount,
          args.targetTabId
        )
      );
    }
    if (copyCellStyles) {
      for (const cellStyle of snapshot.cellStyles) {
        const requestInfo = GDocsHelpers.buildTableCellStyleRequest(
          targetTable.startIndex,
          cellStyle.rowIndex,
          cellStyle.columnIndex,
          {
            backgroundColor: cellStyle.backgroundColor,
            contentAlignment: cellStyle.contentAlignment ?? undefined,
            paddingTopPt: cellStyle.paddingTopPt,
            paddingBottomPt: cellStyle.paddingBottomPt,
            paddingLeftPt: cellStyle.paddingLeftPt,
            paddingRightPt: cellStyle.paddingRightPt,
            borderTop: cellStyle.borderTop,
            borderBottom: cellStyle.borderBottom,
            borderLeft: cellStyle.borderLeft,
            borderRight: cellStyle.borderRight,
          },
          args.targetTabId
        );
        if (requestInfo) styleRequests.push(requestInfo.request);
      }
    }
    if (copyHeaderBold) {
      for (const cellStyle of snapshot.cellStyles) {
        if (!cellStyle.hasBoldText) continue;
        const targetCell = targetTable.cells.find(
          (cell) =>
            cell.rowIndex === cellStyle.rowIndex && cell.columnIndex === cellStyle.columnIndex
        );
        if (!targetCell?.contentStartIndex) continue;
        const targetText = snapshot.data[cellStyle.rowIndex]?.[cellStyle.columnIndex] ?? '';
        if (!targetText) continue;
        const requestInfo = GDocsHelpers.buildUpdateTextStyleRequest(
          targetCell.contentStartIndex,
          targetCell.contentStartIndex + targetText.length,
          { bold: true },
          args.targetTabId
        );
        if (requestInfo) styleRequests.push(requestInfo.request);
      }
    }
    if (styleRequests.length > 0) {
      await GDocsHelpers.executeBatchUpdate(docs, args.documentId, styleRequests);
    }
    return `Successfully cloned ${args.sourceTableId} into ${args.documentId} at index ${args.index}.`;
  } catch (error: any) {
    log.error(`Error cloning table ${args.sourceTableId} from ${args.sourceDocumentId}: ${error.message || error}`);
    if (error instanceof UserError) throw error;
    throw new UserError(`Failed to clone table: ${error.message || 'Unknown error'}`);
  }
}
});

server.addTool({
name: 'replaceTableRowData',
description: 'Replaces the plain-text contents of one row in an existing Docs table.',
parameters: DocumentIdParameter.extend({
  tableId: z.string().min(1),
  rowIndex: z.number().int().min(0),
  values: z.array(z.string()).max(50),
  tabId: z.string().min(1).optional(),
}),
execute: async (args, { log }) => {
  const docs = await getDocsClient();
  log.info(`Replacing row ${args.rowIndex} in ${args.tableId} for doc ${args.documentId}`);
  try {
    let doc: docs_v1.Schema$Document;
    if (args.tabId) {
      const tab = await GDocsHelpers.getDocumentTab(
        docs,
        args.documentId,
        args.tabId,
        `documentTab(${GDocsHelpers.TABLE_CONTENT_INDEXED_BODY_FIELDS})`
      );
      doc = { tabs: [tab] };
    } else {
      const res = await docs.documents.get({
        documentId: args.documentId,
        fields: GDocsHelpers.TABLE_CONTENT_INDEXED_BODY_FIELDS,
      });
      doc = res.data;
    }
    const table = GDocsHelpers.getTableById(doc, args.tableId, args.tabId);
    if (!table) {
      throw new UserError(`Table "${args.tableId}" not found in document.`);
    }
    await GDocsHelpers.replaceTableRowData(
      docs,
      args.documentId,
      table,
      args.rowIndex,
      args.values,
      args.tabId
    );
    return `Successfully replaced row ${args.rowIndex} in table ${args.tableId}.`;
  } catch (error: any) {
    log.error(`Error replacing row ${args.rowIndex} in ${args.tableId}: ${error.message || error}`);
    if (error instanceof UserError) throw error;
    if (error.code === 404) throw new UserError(`Document not found (ID: ${args.documentId}).`);
    if (error.code === 403) throw new UserError(`Permission denied for document (ID: ${args.documentId}).`);
    throw new UserError(`Failed to replace table row data: ${error.message || 'Unknown error'}`);
  }
}
});

server.addTool({
name: 'updateTableBorders',
description: 'Applies top/bottom/left/right border styles to a Docs table cell range.',
parameters: DocumentIdParameter.extend({
  tableId: z.string().min(1),
  rowStart: z.number().int().min(0),
  rowEnd: z.number().int().min(0),
  columnStart: z.number().int().min(0),
  columnEnd: z.number().int().min(0),
  top: z.object({
    color: z.string().refine(validateHexColor).optional(),
    widthPt: z.number().min(0).optional(),
    dashStyle: z.enum(['SOLID', 'DASHED', 'DOTTED']).optional(),
  }).optional(),
  bottom: z.object({
    color: z.string().refine(validateHexColor).optional(),
    widthPt: z.number().min(0).optional(),
    dashStyle: z.enum(['SOLID', 'DASHED', 'DOTTED']).optional(),
  }).optional(),
  left: z.object({
    color: z.string().refine(validateHexColor).optional(),
    widthPt: z.number().min(0).optional(),
    dashStyle: z.enum(['SOLID', 'DASHED', 'DOTTED']).optional(),
  }).optional(),
  right: z.object({
    color: z.string().refine(validateHexColor).optional(),
    widthPt: z.number().min(0).optional(),
    dashStyle: z.enum(['SOLID', 'DASHED', 'DOTTED']).optional(),
  }).optional(),
  tabId: z.string().min(1).optional(),
})
  .refine((data) => data.rowEnd >= data.rowStart, {
    message: 'rowEnd must be greater than or equal to rowStart',
    path: ['rowEnd'],
  })
  .refine((data) => data.columnEnd >= data.columnStart, {
    message: 'columnEnd must be greater than or equal to columnStart',
    path: ['columnEnd'],
  }),
execute: async (args, { log }) => {
  const docs = await getDocsClient();
  log.info(`Updating table borders in ${args.tableId} for doc ${args.documentId}`);
  try {
    let doc: docs_v1.Schema$Document;
    if (args.tabId) {
      const tab = await GDocsHelpers.getDocumentTab(
        docs,
        args.documentId,
        args.tabId,
        `documentTab(${GDocsHelpers.TABLE_INDEX_BODY_FIELDS})`
      );
      doc = { tabs: [tab] };
    } else {
      const res = await docs.documents.get({
        documentId: args.documentId,
        fields: GDocsHelpers.TABLE_INDEX_BODY_FIELDS,
      });
      doc = res.data;
    }
    const table = GDocsHelpers.getTableById(doc, args.tableId, args.tabId);
    if (!table) throw new UserError(`Table "${args.tableId}" not found in document.`);
    if (table.startIndex == null) {
      throw new UserError(`Table "${args.tableId}" does not expose a valid table start index.`);
    }
    if (args.rowEnd >= table.rowCount) {
      throw new UserError(`rowEnd ${args.rowEnd} exceeds table row count ${table.rowCount}.`);
    }
    if (args.columnEnd >= table.columnCount) {
      throw new UserError(`columnEnd ${args.columnEnd} exceeds table column count ${table.columnCount}.`);
    }
    const defaultColor = hexToRgbColor('#000000')!;
    const makeBorder = (side?: { color?: string; widthPt?: number; dashStyle?: 'SOLID' | 'DASHED' | 'DOTTED' }) =>
      side
        ? GDocsHelpers.buildTableBorder(
            hexToRgbColor(side.color ?? '#000000') ?? defaultColor,
            side.widthPt ?? 1,
            side.dashStyle ?? 'SOLID'
          )
        : undefined;
    const requestInfo = GDocsHelpers.buildTableCellStyleRequest(
      table.startIndex,
      args.rowStart,
      args.columnStart,
      {
        rowSpan: args.rowEnd - args.rowStart + 1,
        columnSpan: args.columnEnd - args.columnStart + 1,
        borderTop: makeBorder(args.top),
        borderBottom: makeBorder(args.bottom),
        borderLeft: makeBorder(args.left),
        borderRight: makeBorder(args.right),
      },
      args.tabId
    );
    if (!requestInfo) {
      throw new UserError('No border style options were provided.');
    }
    await GDocsHelpers.executeBatchUpdate(docs, args.documentId, [requestInfo.request]);
    return `Successfully updated table borders (${requestInfo.fields.join(', ')}) for ${args.tableId}.`;
  } catch (error: any) {
    log.error(`Error updating table borders for ${args.tableId}: ${error.message || error}`);
    if (error instanceof UserError) throw error;
    throw new UserError(`Failed to update table borders: ${error.message || 'Unknown error'}`);
  }
}
});

server.addTool({
name: 'updateTableColumnWidth',
description: 'Sets fixed widths for one or more columns in an existing Docs table.',
parameters: DocumentIdParameter.extend({
  tableId: z.string().min(1),
  columnIndices: z.array(z.number().int().min(0)).min(1),
  widthPt: z.number().min(1),
  tabId: z.string().min(1).optional(),
}),
execute: async (args, { log }) => {
  const docs = await getDocsClient();
  log.info(`Updating table column widths in ${args.tableId} for doc ${args.documentId}`);
  try {
    let doc: docs_v1.Schema$Document;
    if (args.tabId) {
      const tab = await GDocsHelpers.getDocumentTab(
        docs,
        args.documentId,
        args.tabId,
        `documentTab(${GDocsHelpers.TABLE_INDEX_BODY_FIELDS})`
      );
      doc = { tabs: [tab] };
    } else {
      const res = await docs.documents.get({
        documentId: args.documentId,
        fields: GDocsHelpers.TABLE_INDEX_BODY_FIELDS,
      });
      doc = res.data;
    }
    const table = GDocsHelpers.getTableById(doc, args.tableId, args.tabId);
    if (!table) throw new UserError(`Table "${args.tableId}" not found in document.`);
    if (table.startIndex == null) {
      throw new UserError(`Table "${args.tableId}" does not expose a valid table start index.`);
    }
    if (args.columnIndices.some((index) => index >= table.columnCount)) {
      throw new UserError(
        `One or more column indices exceed table ${args.tableId} column count ${table.columnCount}.`
      );
    }
    const request = GDocsHelpers.buildTableColumnWidthRequest(
      table.startIndex,
      args.columnIndices,
      args.widthPt,
      args.tabId
    );
    await GDocsHelpers.executeBatchUpdate(docs, args.documentId, [request]);
    return `Successfully updated width for ${args.columnIndices.length} column(s) in ${args.tableId}.`;
  } catch (error: any) {
    log.error(`Error updating column widths for ${args.tableId}: ${error.message || error}`);
    if (error instanceof UserError) throw error;
    throw new UserError(`Failed to update table column width: ${error.message || 'Unknown error'}`);
  }
}
});

server.addTool({
name: 'updateTableRowStyle',
description: 'Applies min row height, overflow, and optional pinned header rows to a Docs table.',
parameters: DocumentIdParameter.extend({
  tableId: z.string().min(1),
  rowIndices: z.array(z.number().int().min(0)).min(1),
  minRowHeightPt: z.number().min(0).optional(),
  preventOverflow: z.boolean().optional(),
  pinnedHeaderRowsCount: z.number().int().min(0).optional(),
  tabId: z.string().min(1).optional(),
}).refine(
  (data) =>
    data.minRowHeightPt !== undefined ||
    data.preventOverflow !== undefined ||
    data.pinnedHeaderRowsCount !== undefined,
  { message: 'At least one row style option must be provided.' }
),
execute: async (args, { log }) => {
  const docs = await getDocsClient();
  log.info(`Updating table row style in ${args.tableId} for doc ${args.documentId}`);
  try {
    let doc: docs_v1.Schema$Document;
    if (args.tabId) {
      const tab = await GDocsHelpers.getDocumentTab(
        docs,
        args.documentId,
        args.tabId,
        `documentTab(${GDocsHelpers.TABLE_INDEX_BODY_FIELDS})`
      );
      doc = { tabs: [tab] };
    } else {
      const res = await docs.documents.get({
        documentId: args.documentId,
        fields: GDocsHelpers.TABLE_INDEX_BODY_FIELDS,
      });
      doc = res.data;
    }
    const table = GDocsHelpers.getTableById(doc, args.tableId, args.tabId);
    if (!table) throw new UserError(`Table "${args.tableId}" not found in document.`);
    if (table.startIndex == null) {
      throw new UserError(`Table "${args.tableId}" does not expose a valid table start index.`);
    }
    if (args.rowIndices.some((index) => index >= table.rowCount)) {
      throw new UserError(
        `One or more row indices exceed table ${args.tableId} row count ${table.rowCount}.`
      );
    }
    if (args.pinnedHeaderRowsCount !== undefined && args.pinnedHeaderRowsCount > table.rowCount) {
      throw new UserError(
        `pinnedHeaderRowsCount ${args.pinnedHeaderRowsCount} exceeds table row count ${table.rowCount}.`
      );
    }
    const requests: docs_v1.Schema$Request[] = [];
    const styleRequest = GDocsHelpers.buildTableRowStyleRequest(
      table.startIndex,
      args.rowIndices,
      args.minRowHeightPt,
      args.preventOverflow,
      args.tabId
    );
    if (styleRequest) requests.push(styleRequest);
    if (args.pinnedHeaderRowsCount !== undefined) {
      requests.push(
        GDocsHelpers.buildPinTableHeaderRowsRequest(
          table.startIndex,
          args.pinnedHeaderRowsCount,
          args.tabId
        )
      );
    }
    if (requests.length === 0) {
      throw new UserError('No row style requests were generated.');
    }
    await GDocsHelpers.executeBatchUpdate(docs, args.documentId, requests);
    return `Successfully updated row style for ${args.tableId}.`;
  } catch (error: any) {
    log.error(`Error updating table row style for ${args.tableId}: ${error.message || error}`);
    if (error instanceof UserError) throw error;
    throw new UserError(`Failed to update table row style: ${error.message || 'Unknown error'}`);
  }
}
});

server.addTool({
name: 'updateTableCellStyle',
description: 'Applies cell background, alignment, and padding to a Docs table range.',
parameters: DocumentIdParameter.extend({
  tableId: z.string().min(1),
  rowStart: z.number().int().min(0),
  rowEnd: z.number().int().min(0),
  columnStart: z.number().int().min(0),
  columnEnd: z.number().int().min(0),
  backgroundColor: z.string().refine(validateHexColor).optional(),
  contentAlignment: z.enum(['TOP', 'MIDDLE', 'BOTTOM']).optional(),
  paddingTopPt: z.number().min(0).optional(),
  paddingBottomPt: z.number().min(0).optional(),
  paddingLeftPt: z.number().min(0).optional(),
  paddingRightPt: z.number().min(0).optional(),
  tabId: z.string().min(1).optional(),
})
  .refine((data) => data.rowEnd >= data.rowStart, {
    message: 'rowEnd must be greater than or equal to rowStart',
    path: ['rowEnd'],
  })
  .refine((data) => data.columnEnd >= data.columnStart, {
    message: 'columnEnd must be greater than or equal to columnStart',
    path: ['columnEnd'],
  }),
execute: async (args, { log }) => {
  const docs = await getDocsClient();
  log.info(`Updating table cell style in ${args.tableId} for doc ${args.documentId}`);
  try {
    let doc: docs_v1.Schema$Document;
    if (args.tabId) {
      const tab = await GDocsHelpers.getDocumentTab(
        docs,
        args.documentId,
        args.tabId,
        `documentTab(${GDocsHelpers.TABLE_INDEX_BODY_FIELDS})`
      );
      doc = { tabs: [tab] };
    } else {
      const res = await docs.documents.get({
        documentId: args.documentId,
        fields: GDocsHelpers.TABLE_INDEX_BODY_FIELDS,
      });
      doc = res.data;
    }
    const table = GDocsHelpers.getTableById(doc, args.tableId, args.tabId);
    if (!table) throw new UserError(`Table "${args.tableId}" not found in document.`);
    if (table.startIndex == null) {
      throw new UserError(`Table "${args.tableId}" does not expose a valid table start index.`);
    }
    if (args.rowEnd >= table.rowCount) {
      throw new UserError(`rowEnd ${args.rowEnd} exceeds table row count ${table.rowCount}.`);
    }
    if (args.columnEnd >= table.columnCount) {
      throw new UserError(`columnEnd ${args.columnEnd} exceeds table column count ${table.columnCount}.`);
    }
    const requestInfo = GDocsHelpers.buildTableCellStyleRequest(
      table.startIndex,
      args.rowStart,
      args.columnStart,
      {
        rowSpan: args.rowEnd - args.rowStart + 1,
        columnSpan: args.columnEnd - args.columnStart + 1,
        backgroundColor: args.backgroundColor ? (hexToRgbColor(args.backgroundColor) ?? undefined) : undefined,
        contentAlignment: args.contentAlignment,
        paddingTopPt: args.paddingTopPt,
        paddingBottomPt: args.paddingBottomPt,
        paddingLeftPt: args.paddingLeftPt,
        paddingRightPt: args.paddingRightPt,
      },
      args.tabId
    );
    if (!requestInfo) {
      throw new UserError('No table cell style options were provided.');
    }
    await GDocsHelpers.executeBatchUpdate(docs, args.documentId, [requestInfo.request]);
    return `Successfully updated table cell style (${requestInfo.fields.join(', ')}) for ${args.tableId}.`;
  } catch (error: any) {
    log.error(`Error updating table cell style for ${args.tableId}: ${error.message || error}`);
    if (error instanceof UserError) throw error;
    throw new UserError(`Failed to update table cell style: ${error.message || 'Unknown error'}`);
  }
}
});

server.addTool({
name: 'editTableCell',
description: 'Edits the content and/or basic style of a specific table cell. Provide either tableStartIndex OR searchText to locate the table. Use headerText to target the cell directly below a named header cell (the easiest option for template-style tables).',
parameters: DocumentIdParameter.extend({
tableStartIndex: z.number().int().min(1).optional().describe("The starting index of the TABLE element itself. Optional if searchText or headerText is provided."),
searchText: z.string().optional().describe("Text to search for in any table cell to auto-locate the table. Use this instead of tableStartIndex when you don't know the index."),
headerText: z.string().optional().describe("Text of the header cell. The tool will automatically edit the content cell directly below it. Overrides rowIndex/columnIndex."),
rowIndex: z.number().int().min(0).optional().describe("Row index (0-based). Not required when headerText is provided."),
columnIndex: z.number().int().min(0).optional().describe("Column index (0-based). Not required when headerText is provided."),
textContent: z.string().optional().describe("Optional: New text content for the cell. Replaces existing content."),
textStyle: TextStyleParameters.optional().describe("Optional: Text styles to apply."),
paragraphStyle: ParagraphStyleParameters.optional().describe("Optional: Paragraph styles (like alignment) to apply."),
}),
execute: async (args, { log }) => {
        const docs = await getDocsClient();

        let tableStartIndex = args.tableStartIndex;
        let rowIndex = args.rowIndex ?? 0;
        let columnIndex = args.columnIndex ?? 0;

        if (args.headerText) {
            const found = await GDocsHelpers.findCellBelowHeader(docs, args.documentId, args.headerText);
            if (found === null) {
                throw new UserError(`No header cell found containing text: "${args.headerText}"`);
            }
            tableStartIndex = found.tableStartIndex;
            rowIndex = found.rowIndex;
            columnIndex = found.columnIndex;
            log.info(`Found content cell below header "${args.headerText}": table=${tableStartIndex}, row=${rowIndex}, col=${columnIndex}`);
        } else if (tableStartIndex === undefined) {
            if (!args.searchText) {
                throw new UserError("Provide one of: headerText, searchText, or tableStartIndex.");
            }
            const found = await GDocsHelpers.findTableStartIndexByText(docs, args.documentId, args.searchText);
            if (found === null) {
                throw new UserError(`No table found containing text: "${args.searchText}"`);
            }
            tableStartIndex = found;
            log.info(`Found table via searchText "${args.searchText}" at index ${tableStartIndex}`);
        }

        if (args.rowIndex !== undefined) rowIndex = args.rowIndex;
        if (args.columnIndex !== undefined) columnIndex = args.columnIndex;

        log.info(`Editing cell (${rowIndex}, ${columnIndex}) in table starting at ${tableStartIndex}, doc ${args.documentId}`);

        try {
            // Step 1: Get cell range
            const cellRange = await GDocsHelpers.getTableCellRange(
                docs, args.documentId, tableStartIndex!, rowIndex, columnIndex
            );

            if (!cellRange) {
                throw new UserError(`Could not find cell at row ${rowIndex}, column ${columnIndex}`);
            }

            const requests: docs_v1.Schema$Request[] = [];
            let newTextEndIndex = cellRange.contentStartIndex;

            // Step 2: Replace content if provided
            if (args.textContent !== undefined) {
                // Delete existing content (if any exists beyond the start)
                if (cellRange.contentEndIndex > cellRange.contentStartIndex) {
                    requests.push({
                        deleteContentRange: {
                            range: {
                                startIndex: cellRange.contentStartIndex,
                                endIndex: cellRange.contentEndIndex
                            }
                        }
                    });
                }
                // Insert new text
                if (args.textContent.length > 0) {
                    requests.push({
                        insertText: {
                            location: { index: cellRange.contentStartIndex },
                            text: args.textContent
                        }
                    });
                    newTextEndIndex = cellRange.contentStartIndex + args.textContent.length;
                }
            } else {
                newTextEndIndex = cellRange.contentEndIndex;
            }

            // Step 3: Apply text style
            if (args.textStyle && newTextEndIndex > cellRange.contentStartIndex) {
                const styleReq = GDocsHelpers.buildUpdateTextStyleRequest(
                    cellRange.contentStartIndex, newTextEndIndex, args.textStyle
                );
                if (styleReq) requests.push(styleReq.request);
            }

            // Step 4: Apply paragraph style
            if (args.paragraphStyle && newTextEndIndex > cellRange.contentStartIndex) {
                const paraReq = GDocsHelpers.buildUpdateParagraphStyleRequest(
                    cellRange.contentStartIndex, newTextEndIndex, args.paragraphStyle
                );
                if (paraReq) requests.push(paraReq.request);
            }

            // Step 5: Execute batch
            if (requests.length === 0) {
                return "No changes specified for the cell.";
            }

            await GDocsHelpers.executeBatchUpdate(docs, args.documentId, requests);
            return `Successfully edited cell (${rowIndex}, ${columnIndex}).`;
        } catch (error: any) {
            log.error(`Error editing cell (${rowIndex}, ${columnIndex}): ${error.message || error}`);
            if (error instanceof UserError) throw error;
            throw new UserError(`Failed to edit table cell: ${error.message || 'Unknown error'}`);
        }
    }
});

server.addTool({
name: 'insertDocTableRow',
description: 'Inserts a new row into a table in a Google Document. Requires the table start index (use readGoogleDoc with format: json to find it).',
parameters: z.object({
  documentId: z.string().describe('The ID of the Google Document.'),
  tableStartIndex: z.number().int().min(0).describe('Start index of the table in the document. Use readGoogleDoc with format: json to find this.'),
  rowIndex: z.number().int().min(0).describe('0-based row index. The new row will be inserted relative to this row.'),
  insertAbove: z.boolean().optional().default(false).describe('If true, insert above the specified row instead of below.'),
}),
execute: async (args, { log }) => {
  const docs = await getDocsClient();
  log.info(`Inserting table row ${args.insertAbove ? 'above' : 'below'} row ${args.rowIndex} in table at index ${args.tableStartIndex}, doc ${args.documentId}`);
  try {
    const request: docs_v1.Schema$Request = {
      insertTableRow: {
        tableCellLocation: {
          tableStartLocation: { index: args.tableStartIndex },
          rowIndex: args.rowIndex,
          columnIndex: 0,
        },
        insertBelow: !args.insertAbove,
      },
    };
    await GDocsHelpers.executeBatchUpdate(docs, args.documentId, [request]);
    return `Successfully inserted row ${args.insertAbove ? 'above' : 'below'} row ${args.rowIndex}.`;
  } catch (error: any) {
    log.error(`Error inserting table row: ${error.message || error}`);
    if (error instanceof UserError) throw error;
    throw new UserError(`Failed to insert table row: ${error.message || 'Unknown error'}`);
  }
}
});

server.addTool({
name: 'deleteDocTableRow',
description: 'Deletes a row from a table in a Google Document. Requires the table start index (use readGoogleDoc with format: json to find it).',
parameters: z.object({
  documentId: z.string().describe('The ID of the Google Document.'),
  tableStartIndex: z.number().int().min(0).describe('Start index of the table in the document.'),
  rowIndex: z.number().int().min(0).describe('0-based index of the row to delete.'),
}),
execute: async (args, { log }) => {
  const docs = await getDocsClient();
  log.info(`Deleting table row ${args.rowIndex} in table at index ${args.tableStartIndex}, doc ${args.documentId}`);
  try {
    const request: docs_v1.Schema$Request = {
      deleteTableRow: {
        tableCellLocation: {
          tableStartLocation: { index: args.tableStartIndex },
          rowIndex: args.rowIndex,
          columnIndex: 0,
        },
      },
    };
    await GDocsHelpers.executeBatchUpdate(docs, args.documentId, [request]);
    return `Successfully deleted row ${args.rowIndex}.`;
  } catch (error: any) {
    log.error(`Error deleting table row: ${error.message || error}`);
    if (error instanceof UserError) throw error;
    throw new UserError(`Failed to delete table row: ${error.message || 'Unknown error'}`);
  }
}
});

const docTableRangeParameters = DocumentIdParameter.extend({
  tableId: z.string().min(1).describe('From listDocumentTables.'),
  rowStart: z.number().int().min(0),
  rowEnd: z.number().int().min(0).describe('Inclusive.'),
  columnStart: z.number().int().min(0),
  columnEnd: z.number().int().min(0).describe('Inclusive.'),
  tabId: z.string().min(1).optional(),
})
  .refine((data) => data.rowEnd >= data.rowStart, {
    message: 'rowEnd must be greater than or equal to rowStart',
    path: ['rowEnd'],
  })
  .refine((data) => data.columnEnd >= data.columnStart, {
    message: 'columnEnd must be greater than or equal to columnStart',
    path: ['columnEnd'],
  });

server.addTool({
name: 'mergeDocTableCells',
description: 'Merges a block of cells in a Docs table. Text from every cell is kept, joined in the first one.',
parameters: docTableRangeParameters,
execute: async (args, { log }) => {
  const docs = await getDocsClient();
  log.info(`Merging cells in ${args.tableId} for doc ${args.documentId}`);
  try {
    const tableRange = await GDocsHelpers.resolveTableRange(docs, args.documentId, args);
    await GDocsHelpers.executeBatchUpdate(docs, args.documentId, [{ mergeTableCells: { tableRange } }]);
    return `Merged rows ${args.rowStart}-${args.rowEnd}, columns ${args.columnStart}-${args.columnEnd} of ${args.tableId}.`;
  } catch (error: any) {
    log.error(`Error merging table cells: ${error.message || error}`);
    if (error instanceof UserError) throw error;
    throw new UserError(`Failed to merge table cells: ${error.message || 'Unknown error'}`);
  }
}
});

server.addTool({
name: 'unmergeDocTableCells',
description: 'Splits merged cells in a Docs table back into single cells. The text stays in the first one.',
parameters: docTableRangeParameters,
execute: async (args, { log }) => {
  const docs = await getDocsClient();
  log.info(`Unmerging cells in ${args.tableId} for doc ${args.documentId}`);
  try {
    const tableRange = await GDocsHelpers.resolveTableRange(docs, args.documentId, args);
    await GDocsHelpers.executeBatchUpdate(docs, args.documentId, [{ unmergeTableCells: { tableRange } }]);
    return `Unmerged any merged cells in rows ${args.rowStart}-${args.rowEnd}, columns ${args.columnStart}-${args.columnEnd} of ${args.tableId}.`;
  } catch (error: any) {
    log.error(`Error unmerging table cells: ${error.message || error}`);
    if (error instanceof UserError) throw error;
    throw new UserError(`Failed to unmerge table cells: ${error.message || 'Unknown error'}`);
  }
}
});

server.addTool({
name: 'insertPageBreak',
description: 'Inserts a page break at the specified index.',
parameters: DocumentIdParameter.extend({
index: z.number().int().min(1).describe('The index (1-based) where the page break should be inserted.'),
}),
execute: async (args, { log }) => {
const docs = await getDocsClient();
log.info(`Inserting page break in doc ${args.documentId} at index ${args.index}`);
try {
const request: docs_v1.Schema$Request = {
insertPageBreak: {
location: { index: args.index }
}
};
await GDocsHelpers.executeBatchUpdate(docs, args.documentId, [request]);
return `Successfully inserted page break at index ${args.index}.`;
} catch (error: any) {
log.error(`Error inserting page break in doc ${args.documentId}: ${error.message || error}`);
if (error instanceof UserError) throw error;
throw new UserError(`Failed to insert page break: ${error.message || 'Unknown error'}`);
}
}
});

server.addTool({
name: 'insertSectionBreak',
description: 'Inserts a NEXT_PAGE or CONTINUOUS section break at a character index.',
parameters: DocumentIdParameter.extend({
  index: z.number().int().min(1),
  sectionType: z.enum(['NEXT_PAGE', 'CONTINUOUS']).default('NEXT_PAGE'),
  tabId: z.string().min(1).optional(),
}),
execute: async (args, { log }) => {
  const docs = await getDocsClient();
  log.info(`Inserting ${args.sectionType} section break in doc ${args.documentId} at index ${args.index}`);
  try {
    if (args.tabId) {
      await GDocsHelpers.getDocumentTab(docs, args.documentId, args.tabId);
    }
    const request = GDocsHelpers.buildInsertSectionBreakRequest({
      index: args.index,
      sectionType: args.sectionType,
      tabId: args.tabId,
    });
    await GDocsHelpers.executeBatchUpdate(docs, args.documentId, [request]);
    return `Successfully inserted ${args.sectionType} section break at index ${args.index}${args.tabId ? ` in tab ${args.tabId}` : ''}.`;
  } catch (error: any) {
    log.error(`Error inserting section break in doc ${args.documentId}: ${error.message || error}`);
    if (error instanceof UserError) throw error;
    throw new UserError(`Failed to insert section break: ${error.message || 'Unknown error'}`);
  }
}
});

server.addTool({
name: 'updateSectionStyle',
description: 'Updates section style (orientation, margins, type, page numbering) for a character range.',
parameters: DocumentIdParameter.extend({
  startIndex: z.number().int().min(1),
  endIndex: z.number().int().min(1),
  flipPageOrientation: z.boolean().optional(),
  sectionType: z.enum(['SECTION_TYPE_UNSPECIFIED', 'CONTINUOUS', 'NEXT_PAGE']).optional(),
  marginTop: z.number().nonnegative().optional(),
  marginBottom: z.number().nonnegative().optional(),
  marginLeft: z.number().nonnegative().optional(),
  marginRight: z.number().nonnegative().optional(),
  pageNumberStart: z.number().int().min(1).optional(),
  tabId: z.string().min(1).optional(),
}).refine((data) => data.endIndex > data.startIndex, {
  message: 'endIndex must be greater than startIndex',
  path: ['endIndex'],
}),
execute: async (args, { log }) => {
  const docs = await getDocsClient();
  log.info(`Updating section style in doc ${args.documentId} for range ${args.startIndex}-${args.endIndex}`);
  try {
    if (args.tabId) {
      await GDocsHelpers.getDocumentTab(docs, args.documentId, args.tabId);
    }
    const built = GDocsHelpers.buildUpdateSectionStyleRequest({
      startIndex: args.startIndex,
      endIndex: args.endIndex,
      flipPageOrientation: args.flipPageOrientation,
      sectionType: args.sectionType,
      marginTop: args.marginTop,
      marginBottom: args.marginBottom,
      marginLeft: args.marginLeft,
      marginRight: args.marginRight,
      pageNumberStart: args.pageNumberStart,
      tabId: args.tabId,
    });
    if (!built) {
      throw new UserError(
        'No section style options were provided. Set at least one of: flipPageOrientation, sectionType, marginTop, marginBottom, marginLeft, marginRight, pageNumberStart.'
      );
    }
    await GDocsHelpers.executeBatchUpdate(docs, args.documentId, [built.request]);
    return `Successfully updated section style (${built.fields.join(', ')}) for range ${args.startIndex}-${args.endIndex}${args.tabId ? ` in tab ${args.tabId}` : ''}.`;
  } catch (error: any) {
    log.error(`Error updating section style in doc ${args.documentId}: ${error.message || error}`);
    if (error instanceof UserError) throw error;
    throw new UserError(`Failed to update section style: ${error.message || 'Unknown error'}`);
  }
}
});

server.addTool({
name: 'setHeaderOrFooter',
description: 'Sets the text of a Doc\'s default header or footer, creating it if needed.',
parameters: DocumentIdParameter.extend({
  type: z.enum(['header', 'footer']),
  text: z.string().min(1),
  mode: z.enum(['replace', 'append']).optional().describe('Required if it already has text. append adds a line below.'),
  tabId: z.string().min(1).optional(),
}),
execute: async (args, { log }) => {
  const docs = await getDocsClient();
  log.info(`Setting ${args.type} in doc ${args.documentId}${args.mode ? ` (${args.mode})` : ''}`);
  try {
    return await GDocsHelpers.setHeaderOrFooter(docs, args.documentId, args);
  } catch (error: any) {
    log.error(`Error setting ${args.type} in doc ${args.documentId}: ${error.message || error}`);
    if (error instanceof UserError) throw error;
    throw new UserError(`Failed to set ${args.type}: ${error.message || 'Unknown error'}`);
  }
}
});

server.addTool({
name: 'insertFootnote',
description: 'Inserts a numbered footnote mark at an index in a Doc\'s body text, with the note at the page bottom.',
parameters: DocumentIdParameter.extend({
  index: z.number().int().min(1).describe('Where the mark goes (1-based).'),
  text: z.string().min(1).describe('The note.'),
  tabId: z.string().min(1).optional(),
}),
execute: async (args, { log }) => {
  const docs = await getDocsClient();
  log.info(`Inserting footnote in doc ${args.documentId} at index ${args.index}`);
  try {
    await GDocsHelpers.insertFootnote(docs, args.documentId, args);
    return `Inserted a footnote at index ${args.index}.`;
  } catch (error: any) {
    log.error(`Error inserting footnote in doc ${args.documentId}: ${error.message || error}`);
    if (error instanceof UserError) throw error;
    throw new UserError(`Failed to insert footnote: ${error.message || 'Unknown error'}`);
  }
}
});

// --- Image Insertion Tools ---

server.addTool({
name: 'insertImageFromUrl',
description: 'Inserts an inline image into a Google Document from a publicly accessible URL.',
parameters: DocumentIdParameter.extend({
imageUrl: z.string().url().describe('Publicly accessible URL to the image (must be http:// or https://).'),
index: z.number().int().min(1).describe('The index (1-based) where the image should be inserted.'),
width: z.number().min(1).optional().describe('Optional: Width of the image in points.'),
height: z.number().min(1).optional().describe('Optional: Height of the image in points.'),
}),
execute: async (args, { log }) => {
const docs = await getDocsClient();
log.info(`Inserting image from URL ${args.imageUrl} at index ${args.index} in doc ${args.documentId}`);

try {
await GDocsHelpers.insertInlineImage(
docs,
args.documentId,
args.imageUrl,
args.index,
args.width,
args.height
);

let sizeInfo = '';
if (args.width && args.height) {
sizeInfo = ` with size ${args.width}x${args.height}pt`;
}

return `Successfully inserted image from URL at index ${args.index}${sizeInfo}.`;
} catch (error: any) {
log.error(`Error inserting image in doc ${args.documentId}: ${error.message || error}`);
if (error instanceof UserError) throw error;
throw new UserError(`Failed to insert image: ${error.message || 'Unknown error'}`);
}
}
});

server.addTool({
name: 'insertLocalImage',
description: 'Uploads a local image file to Google Drive and inserts it into a Google Document. The image will be uploaded to the same folder as the document (or optionally to a specified folder). Temporarily grants anyone/reader (anyone-with-link) so Docs can fetch the image, then revokes that grant after insert.',
parameters: DocumentIdParameter.extend({
localImagePath: z.string().describe('Absolute path to the local image file (supports .jpg, .jpeg, .png, .gif, .bmp, .webp, .svg).'),
index: z.number().int().min(1).describe('The index (1-based) where the image should be inserted in the document.'),
width: z.number().min(1).optional().describe('Optional: Width of the image in points.'),
height: z.number().min(1).optional().describe('Optional: Height of the image in points.'),
uploadToSameFolder: z.boolean().optional().default(true).describe('If true, uploads the image to the same folder as the document. If false, uploads to Drive root.'),
}),
execute: async (args, { log }) => {
const docs = await getDocsClient();
const drive = await getDriveClient();
log.info(`Uploading local image ${args.localImagePath} and inserting at index ${args.index} in doc ${args.documentId}`);

try {
// Get the document's parent folder if requested
let parentFolderId: string | undefined;
if (args.uploadToSameFolder) {
try {
const docInfo = await drive.files.get({
fileId: args.documentId,
fields: 'parents',
supportsAllDrives: true
});
if (docInfo.data.parents && docInfo.data.parents.length > 0) {
parentFolderId = docInfo.data.parents[0];
log.info(`Will upload image to document's parent folder: ${parentFolderId}`);
}
} catch (folderError) {
log.warn(`Could not determine document's parent folder, using Drive root: ${folderError}`);
}
}

log.info(`Uploading image to Drive...`);
const uploaded = await GDocsHelpers.insertLocalImageFromPath(
docs,
drive,
args.localImagePath,
args.documentId,
args.index,
args.width,
args.height,
parentFolderId
);
log.info(`Image uploaded and inserted; temporary anyone/reader grant revoked`);

let sizeInfo = '';
if (args.width && args.height) {
sizeInfo = ` with size ${args.width}x${args.height}pt`;
}

return `Successfully uploaded image to Drive as file ${uploaded.fileId} and inserted it at index ${args.index}${sizeInfo}. The temporary anyone/reader grant was revoked.`;
} catch (error: any) {
log.error(`Error uploading/inserting local image in doc ${args.documentId}: ${error.message || error}`);
if (error instanceof UserError) throw error;
throw new UserError(`Failed to upload/insert local image: ${error.message || 'Unknown error'}`);
}
}
});

// --- Typed List Conversion ---

server.addTool({
name: 'fixListFormatting',
description: 'Turns lists typed by hand (lines starting with -, *, • or 1. 2. 3.) into real Google Docs lists, keeping the text and its formatting. Needs two or more such lines in a row.',
parameters: DocumentIdParameter.extend({
range: OptionalRangeParameters.optional().describe('Only fix lists in this range.'),
tabId: z.string().optional().describe('Tab ID.'),
}),
execute: async (args, { log }) => {
const docs = await getDocsClient();
log.info(`fixListFormatting in doc ${args.documentId}${args.tabId ? ` (tab: ${args.tabId})` : ''}. Range: ${JSON.stringify(args.range)}`);
try {
const lists = await GDocsHelpers.detectAndFormatLists(docs, args.documentId, { ...args.range, tabId: args.tabId });
if (lists.length === 0) {
return 'No typed lists found, so nothing was changed. A list needs two or more lines in a row that start with -, * or •, or are numbered 1, 2, 3.';
}
const summary = lists.map((list) => `- ${list.kind}, ${list.items.length} items, starting "${list.items[0].text.slice(0, 60)}"`);
return `Converted ${lists.length} typed list${lists.length === 1 ? '' : 's'}:\n${summary.join('\n')}`;
} catch (error: any) {
log.error(`Error fixing list formatting in doc ${args.documentId}: ${error.message || error}`);
if (error instanceof UserError) throw error;
throw new UserError(`Failed to fix list formatting: ${error.message || 'Unknown error'}`);
}
}
});

// === COMMENT TOOLS ===

server.addTool({
  name: 'listComments',
  description: 'Lists all comments in a Google Document.',
  parameters: DocumentIdParameter,
  execute: async (args, { log }) => {
    log.info(`Listing comments for document ${args.documentId}`);
    const docsClient = await getDocsClient();
    const driveClient = await getDriveClient();

    try {
      // First get the document to have context
      const doc = await docsClient.documents.get({ documentId: args.documentId });

      // Use Drive API v3 with proper fields to get quoted content
      const drive = await getDriveClient();
      const response = await drive.comments.list({
        fileId: args.documentId,
        fields: 'comments(id,content,quotedFileContent,author,createdTime,resolved)',
        pageSize: 100
      });

      const comments = response.data.comments || [];

      if (comments.length === 0) {
        return 'No comments found in this document.';
      }

      // Format comments for display
      const formattedComments = comments.map((comment: any, index: number) => {
        const replies = comment.replies?.length || 0;
        const status = comment.resolved ? ' [RESOLVED]' : '';
        const author = comment.author?.displayName || 'Unknown';
        const date = comment.createdTime ? new Date(comment.createdTime).toLocaleDateString() : 'Unknown date';

        // Get the actual quoted text content
        const quotedText = comment.quotedFileContent?.value || 'No quoted text';
        const anchor = quotedText !== 'No quoted text' ? ` (anchored to: "${quotedText.substring(0, 100)}${quotedText.length > 100 ? '...' : ''}")` : '';

        let result = `\n${index + 1}. **${author}** (${date})${status}${anchor}\n   ${comment.content}`;

        if (replies > 0) {
          result += `\n   └─ ${replies} ${replies === 1 ? 'reply' : 'replies'}`;
        }

        result += `\n   Comment ID: ${comment.id}`;

        return result;
      }).join('\n');

      return `Found ${comments.length} comment${comments.length === 1 ? '' : 's'}:\n${formattedComments}`;

    } catch (error: any) {
      log.error(`Error listing comments: ${error.message || error}`);
      throw new UserError(`Failed to list comments: ${error.message || 'Unknown error'}`);
    }
  }
});

server.addTool({
  name: 'getComment',
  description: 'Gets a comment and its replies from a Doc or spreadsheet (pass either ID as documentId).',
  parameters: DocumentIdParameter.extend({
    commentId: z.string().describe('The ID of the comment to retrieve')
  }),
  execute: async (args, { log }) => {
    log.info(`Getting comment ${args.commentId} from document ${args.documentId}`);

    try {
      const drive = await getDriveClient();
      const response = await drive.comments.get({
        fileId: args.documentId,
        commentId: args.commentId,
        fields: 'id,content,quotedFileContent,author,createdTime,resolved,replies(id,content,author,createdTime)'
      });

      const comment = response.data;
      const author = comment.author?.displayName || 'Unknown';
      const date = comment.createdTime ? new Date(comment.createdTime).toLocaleDateString() : 'Unknown date';
      const status = comment.resolved ? ' [RESOLVED]' : '';
      const quotedText = comment.quotedFileContent?.value || 'No quoted text';
      const anchor = quotedText !== 'No quoted text' ? `\nAnchored to: "${quotedText}"` : '';

      let result = `**${author}** (${date})${status}${anchor}\n${comment.content}`;

      // Add replies if any
      if (comment.replies && comment.replies.length > 0) {
        result += '\n\n**Replies:**';
        comment.replies.forEach((reply: any, index: number) => {
          const replyAuthor = reply.author?.displayName || 'Unknown';
          const replyDate = reply.createdTime ? new Date(reply.createdTime).toLocaleDateString() : 'Unknown date';
          result += `\n${index + 1}. **${replyAuthor}** (${replyDate})\n   ${reply.content}`;
        });
      }

      return result;

    } catch (error: any) {
      log.error(`Error getting comment: ${error.message || error}`);
      throw new UserError(`Failed to get comment: ${error.message || 'Unknown error'}`);
    }
  }
});

server.addTool({
  name: 'addComment',
  description: 'Adds a comment pinned to an exact text range in a Doc.',
  parameters: DocumentIdParameter.extend({
    startIndex: z.number().int().min(1).describe('The starting index of the text range (inclusive, starts from 1).'),
    endIndex: z.number().int().min(1).describe('The ending index of the text range (exclusive).'),
    commentText: z.string().min(1).max(2048).describe('The content of the comment.'),
    tabId: z.string().min(1).optional(),
    assigneeEmailAddress: z.string().email().optional().describe('Assigns the comment to this person.'),
  }).refine(data => data.endIndex > data.startIndex, {
    message: 'endIndex must be greater than startIndex',
    path: ['endIndex'],
  }),
  execute: async (args, { log }) => {
    log.info(`Adding comment to range ${args.startIndex}-${args.endIndex} in doc ${args.documentId}`);

    try {
      const docs = await getDocsClient();
      const { commentId, quote } = await GDocsHelpers.insertComment(docs, args.documentId, {
        content: args.commentText,
        startIndex: args.startIndex,
        endIndex: args.endIndex,
        tabId: args.tabId,
        assigneeEmailAddress: args.assigneeEmailAddress,
      });

      return `Comment added successfully. Comment ID: ${commentId}${quote ? `\nPinned to: "${quote}"` : ''}`;

    } catch (error: any) {
      log.error(`Error adding comment: ${error.message || error}`);
      if (error instanceof UserError) throw error;
      throw new UserError(`Failed to add comment: ${error.message || 'Unknown error'}`);
    }
  }
});

server.addTool({
  name: 'replyToComment',
  description: 'Replies to a comment in a Doc or spreadsheet (pass either ID as documentId).',
  parameters: DocumentIdParameter.extend({
    commentId: z.string().describe('The ID of the comment to reply to'),
    replyText: z.string().min(1).describe('The content of the reply')
  }),
  execute: async (args, { log }) => {
    log.info(`Adding reply to comment ${args.commentId} in doc ${args.documentId}`);

    try {
      const drive = await getDriveClient();

      const response = await drive.replies.create({
        fileId: args.documentId,
        commentId: args.commentId,
        fields: 'id,content,author,createdTime',
        requestBody: {
          content: args.replyText
        }
      });

      return `Reply added successfully. Reply ID: ${response.data.id}`;

    } catch (error: any) {
      log.error(`Error adding reply: ${error.message || error}`);
      throw new UserError(`Failed to add reply: ${error.message || 'Unknown error'}`);
    }
  }
});

server.addTool({
  name: 'resolveComment',
  description: 'Marks a comment as resolved in a Doc or spreadsheet (pass either ID as documentId).',
  parameters: DocumentIdParameter.extend({
    commentId: z.string().describe('The ID of the comment to resolve')
  }),
  execute: async (args, { log }) => {
    log.info(`Resolving comment ${args.commentId} in doc ${args.documentId}`);

    try {
      const drive = await getDriveClient();

      // Comment.resolved is read-only; a reply with action 'resolve' is what resolves the thread.
      await drive.replies.create({
        fileId: args.documentId,
        commentId: args.commentId,
        fields: 'id,action',
        requestBody: { action: 'resolve' },
      });

      const verifyComment = await drive.comments.get({
        fileId: args.documentId,
        commentId: args.commentId,
        fields: 'resolved',
      });

      if (!verifyComment.data.resolved) {
        throw new UserError(`Google accepted the request but comment ${args.commentId} is still open.`);
      }
      return `Comment ${args.commentId} has been marked as resolved.`;

    } catch (error: any) {
      log.error(`Error resolving comment: ${error.message || error}`);
      if (error instanceof UserError) throw error;
      const errorDetails = error.response?.data?.error?.message || error.message || 'Unknown error';
      const errorCode = error.response?.data?.error?.code;
      throw new UserError(`Failed to resolve comment: ${errorDetails}${errorCode ? ` (Code: ${errorCode})` : ''}`);
    }
  }
});

server.addTool({
  name: 'deleteComment',
  description: 'Deletes a comment from a Doc or spreadsheet (pass either ID as documentId).',
  parameters: DocumentIdParameter.extend({
    commentId: z.string().describe('The ID of the comment to delete')
  }),
  execute: async (args, { log }) => {
    log.info(`Deleting comment ${args.commentId} from doc ${args.documentId}`);

    try {
      const drive = await getDriveClient();

      await drive.comments.delete({
        fileId: args.documentId,
        commentId: args.commentId
      });

      return `Comment ${args.commentId} has been deleted.`;

    } catch (error: any) {
      log.error(`Error deleting comment: ${error.message || error}`);
      throw new UserError(`Failed to delete comment: ${error.message || 'Unknown error'}`);
    }
  }
});

server.addTool({
name: 'listSuggestions',
description: 'Lists pending suggested edits in a Doc, with the IDs manageSuggestions needs.',
parameters: DocumentIdParameter,
execute: async (args, { log }) => {
  const docs = await getDocsClient();
  log.info(`Listing suggestions in doc ${args.documentId}`);
  try {
    const suggestions = await Suggestions.fetchPendingSuggestions(docs, args.documentId);
    return JSON.stringify({ suggestions, total: suggestions.length }, null, 2);
  } catch (error: any) {
    log.error(`Error listing suggestions: ${error.message || error}`);
    if (error instanceof UserError) throw error;
    if (error.code === 404) throw new UserError(`Document not found (ID: ${args.documentId}).`);
    if (error.code === 403) throw new UserError(`Permission denied for document (ID: ${args.documentId}).`);
    throw new UserError(`Failed to list suggestions: ${error.message || 'Unknown error'}`);
  }
}
});

server.addTool({
name: 'manageSuggestions',
description: 'Accepts, rejects or deletes suggested edits in a Doc. Use only for suggestions the user has decided on.',
parameters: DocumentIdParameter.extend({
  action: z.enum(['accept', 'reject', 'delete']).describe("'delete' works only on your own suggestions."),
  suggestionIds: z.array(z.string().min(1)).min(1).describe('IDs from listSuggestions.'),
}),
execute: async (args, { log }) => {
  const docs = await getDocsClient();
  log.info(`${args.action} ${args.suggestionIds.length} suggestion(s) in doc ${args.documentId}`);
  try {
    const requests = Suggestions.buildSuggestionRequests(args.action, args.suggestionIds);
    await GDocsHelpers.executeBatchUpdate(docs, args.documentId, requests);
    const open = new Set((await Suggestions.fetchPendingSuggestions(docs, args.documentId)).map((s) => s.id));
    const stillOpen = args.suggestionIds.filter((id) => open.has(id));
    if (stillOpen.length > 0) {
      throw new UserError(`Google accepted the request, but these suggestions are still open: ${stillOpen.join(', ')}`);
    }
    return `Done: ${args.action} applied to ${args.suggestionIds.length} suggestion(s).`;
  } catch (error: any) {
    log.error(`Error managing suggestions: ${error.message || error}`);
    if (error instanceof UserError) throw error;
    throw new UserError(`Failed to ${args.action} suggestions: ${error.message || 'Unknown error'}`);
  }
}
});

server.addTool({
name: 'findElement',
description: 'Locates elements in a Google Document. With textQuery, returns the document index range (startIndex/endIndex) of every non-overlapping occurrence of the text — use each as a range for deleteRange or the text-styling tools, or its startIndex as an insertText location. With elementType "paragraph", "heading" or "table", lists those elements with their ranges and a text preview; headings include their style (TITLE, HEADING_1...). Limitations: searches the first tab only (on multi-tab documents, tabs 2+ are not searched); paragraph listing covers top-level body paragraphs only, not paragraphs inside table cells (textQuery does search inside cells, but only one level deep — text in a table nested inside a table cell is not searched). At least one of textQuery or elementType is required.',
parameters: DocumentIdParameter.extend({
textQuery: z.string().min(1).optional().describe('Exact text to locate. Returns one result per occurrence with its document index range.'),
elementType: z.enum(['paragraph', 'heading', 'table', 'list', 'image']).optional().describe('List structural elements of this type. "list" and "image" are rejected.'),
}),
execute: async (args, { log }) => {
const docs = await getDocsClient();
log.info(`findElement in doc ${args.documentId}: textQuery=${args.textQuery ?? 'none'}, elementType=${args.elementType ?? 'none'}`);

try {
const found = await GDocsHelpers.findElements(docs, args.documentId, {
textQuery: args.textQuery,
elementType: args.elementType,
});

if (found.length === 0) {
return `No matching elements found (textQuery=${args.textQuery ?? 'none'}, elementType=${args.elementType ?? 'none'}).`;
}

return JSON.stringify({ count: found.length, elements: found }, null, 2);
} catch (error: any) {
log.error(`Error in findElement for doc ${args.documentId}: ${error.message || error}`);
if (error instanceof UserError) throw error;
throw new UserError(`Failed to find elements: ${error.message || 'Unknown error'}`);
}
}
});

// --- Preserve the existing formatMatchingText tool for backward compatibility ---
server.addTool({
name: 'formatMatchingText',
description: 'Finds specific text within a Google Document and applies character formatting (bold, italics, color, etc.) to the specified instance.',
parameters: z.object({
  documentId: z.string().describe('The ID of the Google Document.'),
  textToFind: z.string().min(1).describe('The exact text string to find and format.'),
  matchInstance: z.number().int().min(1).optional().default(1).describe('Which instance of the text to format (1st, 2nd, etc.). Defaults to 1.'),
  // Re-use optional Formatting Parameters (SHARED)
  bold: z.boolean().optional().describe('Apply bold formatting.'),
  italic: z.boolean().optional().describe('Apply italic formatting.'),
  underline: z.boolean().optional().describe('Apply underline formatting.'),
  strikethrough: z.boolean().optional().describe('Apply strikethrough formatting.'),
  fontSize: z.number().min(1).optional().describe('Set font size (in points, e.g., 12).'),
  fontFamily: z.string().optional().describe('Set font family (e.g., "Arial", "Times New Roman").'),
  foregroundColor: z.string()
    .refine((color) => /^#?([0-9A-Fa-f]{3}|[0-9A-Fa-f]{6})$/.test(color), {
      message: "Invalid hex color format (e.g., #FF0000 or #F00)"
    })
    .optional()
    .describe('Set text color using hex format (e.g., "#FF0000").'),
  backgroundColor: z.string()
    .refine((color) => /^#?([0-9A-Fa-f]{3}|[0-9A-Fa-f]{6})$/.test(color), {
      message: "Invalid hex color format (e.g., #00FF00 or #0F0)"
    })
    .optional()
    .describe('Set text background color using hex format (e.g., "#FFFF00").'),
  linkUrl: z.string().url().optional().describe('Make the text a hyperlink pointing to this URL.')
})
.refine(data => Object.keys(data).some(key => !['documentId', 'textToFind', 'matchInstance'].includes(key) && data[key as keyof typeof data] !== undefined), {
    message: "At least one formatting option (bold, italic, fontSize, etc.) must be provided."
}),
execute: async (args, { log }) => {
  // Adapt to use the new applyTextStyle implementation under the hood
  const docs = await getDocsClient();
  log.info(`Using formatMatchingText (legacy) for doc ${args.documentId}, target: "${args.textToFind}" (instance ${args.matchInstance})`);

  try {
    // Extract the style parameters
    const styleParams: TextStyleArgs = {};
    if (args.bold !== undefined) styleParams.bold = args.bold;
    if (args.italic !== undefined) styleParams.italic = args.italic;
    if (args.underline !== undefined) styleParams.underline = args.underline;
    if (args.strikethrough !== undefined) styleParams.strikethrough = args.strikethrough;
    if (args.fontSize !== undefined) styleParams.fontSize = args.fontSize;
    if (args.fontFamily !== undefined) styleParams.fontFamily = args.fontFamily;
    if (args.foregroundColor !== undefined) styleParams.foregroundColor = args.foregroundColor;
    if (args.backgroundColor !== undefined) styleParams.backgroundColor = args.backgroundColor;
    if (args.linkUrl !== undefined) styleParams.linkUrl = args.linkUrl;

    // Find the text range
    const range = await GDocsHelpers.findTextRange(docs, args.documentId, args.textToFind, args.matchInstance);
    if (!range) {
      throw new UserError(`Could not find instance ${args.matchInstance} of text "${args.textToFind}".`);
    }

    // Build and execute the request
    const requestInfo = GDocsHelpers.buildUpdateTextStyleRequest(range.startIndex, range.endIndex, styleParams);
    if (!requestInfo) {
      return "No valid text styling options were provided.";
    }

    await GDocsHelpers.executeBatchUpdate(docs, args.documentId, [requestInfo.request]);
    return `Successfully applied formatting to instance ${args.matchInstance} of "${args.textToFind}".`;
  } catch (error: any) {
    log.error(`Error in formatMatchingText for doc ${args.documentId}: ${error.message || error}`);
    if (error instanceof UserError) throw error;
    throw new UserError(`Failed to format text: ${error.message || 'Unknown error'}`);
  }
}
});

currentToolGroup = 'docs-chips';

server.addTool({
name: 'insertDateChip',
description: 'Inserts a Google Docs date smart chip at a paragraph index.',
parameters: DocumentIdParameter.extend({
  index: z.number().int().min(1).describe('1-based index within an existing paragraph.'),
  date: z.string().min(1).describe('Date/time parseable by JavaScript Date.'),
  timeZoneId: z.string().optional().describe('Optional IANA time zone, e.g. "Asia/Tokyo".'),
  locale: z.string().optional().describe('Optional locale, e.g. "en".'),
  dateFormat: z.enum([
    'DATE_FORMAT_UNSPECIFIED',
    'DATE_FORMAT_MONTH_DAY_ABBREVIATED',
    'DATE_FORMAT_MONTH_DAY_FULL',
    'DATE_FORMAT_MONTH_DAY_YEAR_ABBREVIATED',
    'DATE_FORMAT_ISO8601',
  ]).optional().describe('How the date portion should be displayed.'),
  timeFormat: z.enum([
    'TIME_FORMAT_UNSPECIFIED',
    'TIME_FORMAT_DISABLED',
    'TIME_FORMAT_HOUR_MINUTE',
    'TIME_FORMAT_HOUR_MINUTE_TIMEZONE',
  ]).optional().describe('How the time portion should be displayed.'),
  tabId: z.string().min(1).optional().describe('Tab ID. Omit for document.body.'),
}),
execute: async (args, { log }) => {
  const docs = await getDocsClient();
  log.info(`Inserting date chip into ${args.documentId} at index ${args.index}`);
  try {
    if (args.tabId) {
      await GDocsHelpers.getDocumentTab(docs, args.documentId, args.tabId);
    }
    const parsed = new Date(args.date);
    if (Number.isNaN(parsed.getTime())) {
      throw new UserError(`Invalid date/time value: "${args.date}"`);
    }
    const location: docs_v1.Schema$Location = { index: args.index };
    if (args.tabId) location.tabId = args.tabId;
    const request = {
      insertDate: {
        location,
        dateElementProperties: {
          timestamp: parsed.toISOString(),
          timeZoneId: args.timeZoneId,
          locale: args.locale,
          dateFormat: args.dateFormat,
          timeFormat: args.timeFormat,
        },
      },
    } as docs_v1.Schema$Request;
    await GDocsHelpers.executeBatchUpdate(docs, args.documentId, [request]);
    return `Successfully inserted a date chip at index ${args.index}${args.tabId ? ` in tab ${args.tabId}` : ''}.`;
  } catch (error: any) {
    log.error(`Error inserting date chip into doc ${args.documentId}: ${error.message || error}`);
    if (error instanceof UserError) throw error;
    throw new UserError(`Failed to insert date chip: ${error.message || 'Unknown error'}`);
  }
}
});

server.addTool({
name: 'insertPerson',
description: 'Inserts a Google Docs person smart chip using an email address.',
parameters: DocumentIdParameter.extend({
  index: z.number().int().min(1).describe('1-based index within an existing paragraph.'),
  email: z.string().email().describe('Email address linked to the person chip.'),
  name: z.string().optional().describe('Optional display name hint.'),
  tabId: z.string().min(1).optional().describe('Tab ID. Omit for document.body.'),
}),
execute: async (args, { log }) => {
  const docs = await getDocsClient();
  log.info(`Inserting person chip into ${args.documentId} at index ${args.index}`);
  try {
    if (args.tabId) {
      await GDocsHelpers.getDocumentTab(docs, args.documentId, args.tabId);
    }
    const location: docs_v1.Schema$Location = { index: args.index };
    if (args.tabId) location.tabId = args.tabId;
    const request: docs_v1.Schema$Request = {
      insertPerson: {
        location,
        personProperties: {
          email: args.email,
          name: args.name,
        },
      },
    };
    await GDocsHelpers.executeBatchUpdate(docs, args.documentId, [request]);
    return `Successfully inserted a person chip at index ${args.index}${args.tabId ? ` in tab ${args.tabId}` : ''}.`;
  } catch (error: any) {
    log.error(`Error inserting person chip into doc ${args.documentId}: ${error.message || error}`);
    if (error instanceof UserError) throw error;
    throw new UserError(`Failed to insert person chip: ${error.message || 'Unknown error'}`);
  }
}
});

server.addTool({
name: 'insertRichLink',
description: 'Inserts a Google Docs rich-link smart chip for a Google resource URI.',
parameters: DocumentIdParameter.extend({
  index: z.number().int().min(1).describe('1-based index within an existing paragraph.'),
  uri: z.string().url().describe('URI of the Google resource.'),
  mimeType: z.string().optional().describe('Optional MIME type of the linked resource.'),
  title: z.string().optional().describe('Optional title hint.'),
  tabId: z.string().min(1).optional().describe('Tab ID. Omit for document.body.'),
}),
execute: async (args, { log }) => {
  const docs = await getDocsClient();
  log.info(`Inserting rich link into ${args.documentId} at index ${args.index}`);
  try {
    if (args.tabId) {
      await GDocsHelpers.getDocumentTab(docs, args.documentId, args.tabId);
    }
    const location: docs_v1.Schema$Location = { index: args.index };
    if (args.tabId) location.tabId = args.tabId;
    const request = {
      insertRichLink: {
        location,
        richLinkProperties: {
          uri: args.uri,
          mimeType: args.mimeType,
          title: args.title,
        },
      },
    } as docs_v1.Schema$Request;
    await GDocsHelpers.executeBatchUpdate(docs, args.documentId, [request]);
    return `Successfully inserted a rich link at index ${args.index}${args.tabId ? ` in tab ${args.tabId}` : ''}.`;
  } catch (error: any) {
    log.error(`Error inserting rich link into doc ${args.documentId}: ${error.message || error}`);
    if (error instanceof UserError) throw error;
    throw new UserError(`Failed to insert rich link: ${error.message || 'Unknown error'}`);
  }
}
});

// === GOOGLE DRIVE TOOLS ===
currentToolGroup = 'drive';

server.addTool({
name: 'listGoogleDocs',
description: 'Lists Google Documents from your Google Drive with optional filtering. Supports searching by name, content, or both.',
parameters: z.object({
  maxResults: z.number().int().min(1).max(100).optional().default(20).describe('Maximum number of documents to return (1-100).'),
  query: z.string().optional().describe('Search query to filter documents by name or content.'),
  searchIn: z.enum(['name', 'content', 'both']).optional().default('name').describe('Where to search when query is provided: document name, content, or both. Note: content/both searches cannot be sorted.'),
  orderBy: z.enum(['name', 'modifiedTime', 'createdTime']).optional().default('modifiedTime').describe('Sort order: name A-Z, dates newest first. Ignored when searchIn is "content" or "both" (Google API limitation).'),
}),
execute: async (args, { log }) => {
const drive = await getDriveClient();
log.info(`Listing Google Docs. Query: ${args.query || 'none'}, SearchIn: ${args.searchIn}, Max: ${args.maxResults}, Order: ${args.orderBy}`);

try {
  // Build the query string for Google Drive API
  let queryString = "mimeType='application/vnd.google-apps.document' and trashed=false";
  if (args.query) {
    if (args.searchIn === 'name') {
      queryString += ` and name contains ${DriveHelpers.driveQueryQuoted(args.query)}`;
    } else if (args.searchIn === 'content') {
      queryString += ` and fullText contains ${DriveHelpers.driveQueryQuoted(args.query)}`;
    } else { // both
      queryString += ` and (name contains ${DriveHelpers.driveQueryQuoted(args.query)} or fullText contains ${DriveHelpers.driveQueryQuoted(args.query)})`;
    }
  }

  // Drop orderBy when using fullText (Google Drive API returns 403 otherwise)
  const usesFullText = args.query && (args.searchIn === 'content' || args.searchIn === 'both');

  const response = await drive.files.list({
    q: queryString,
    pageSize: args.maxResults,
    ...(usesFullText ? {} : { orderBy: args.orderBy === 'name' ? 'name' : `${args.orderBy} desc` }),
    fields: 'files(id,name,modifiedTime,createdTime,size,webViewLink,owners(displayName,emailAddress))',
    supportsAllDrives: true,
    includeItemsFromAllDrives: true,
  });

  const files = response.data.files || [];

  if (files.length === 0) {
    return "No Google Docs found matching your criteria.";
  }

  let result = `Found ${files.length} Google Document(s):\n\n`;
  files.forEach((file, index) => {
    const modifiedDate = file.modifiedTime ? new Date(file.modifiedTime).toLocaleDateString() : 'Unknown';
    const owner = file.owners?.[0]?.displayName;
    result += `${index + 1}. **${file.name}**\n`;
    result += `   ID: ${file.id}\n`;
    result += `   Modified: ${modifiedDate}\n`;
    if (owner) {
      result += `   Owner: ${owner}\n`;
    }
    result += `   Link: ${file.webViewLink}\n\n`;
  });

  return result;
} catch (error: any) {
  log.error(`Error listing Google Docs: ${error.message || error}`);
  if (error.code === 403) {
    // Check if it's an API limitation vs permission error
    const msg = error.message?.toLowerCase() || '';
    if (msg.includes('sorting') || msg.includes('fulltext')) {
      throw new UserError("Google Drive API doesn't support sorting with full-text search. Try searching by name only.");
    }
    throw new UserError("Permission denied. Make sure you have granted Google Drive access to the application.");
  }
  throw new UserError(`Failed to list documents: ${error.message || 'Unknown error'}`);
}
}
});

server.addTool({
name: 'searchGoogleDocs',
description: 'Searches for Google Documents by name, content, or other criteria.',
parameters: z.object({
  searchQuery: z.string().min(1).describe('Search term to find in document names or content.'),
  searchIn: z.enum(['name', 'content', 'both']).optional().default('both').describe('Where to search: document names, content, or both.'),
  maxResults: z.number().int().min(1).max(50).optional().default(10).describe('Maximum number of results to return.'),
  modifiedAfter: z.string().optional().describe('Only return documents modified after this date (ISO 8601 format, e.g., "2024-01-01").'),
}),
execute: async (args, { log }) => {
const drive = await getDriveClient();
log.info(`Searching Google Docs for: "${args.searchQuery}" in ${args.searchIn}`);

try {
  let queryString = "mimeType='application/vnd.google-apps.document' and trashed=false";

  // Add search criteria
  if (args.searchIn === 'name') {
    queryString += ` and name contains ${DriveHelpers.driveQueryQuoted(args.searchQuery)}`;
  } else if (args.searchIn === 'content') {
    queryString += ` and fullText contains ${DriveHelpers.driveQueryQuoted(args.searchQuery)}`;
  } else {
    queryString += ` and (name contains ${DriveHelpers.driveQueryQuoted(args.searchQuery)} or fullText contains ${DriveHelpers.driveQueryQuoted(args.searchQuery)})`;
  }

  // Add date filter if provided
  if (args.modifiedAfter) {
    queryString += ` and modifiedTime > ${DriveHelpers.driveQueryQuoted(args.modifiedAfter)}`;
  }

  // fullText search doesn't support orderBy - only apply sorting for name-only search
  const usesFullText = args.searchIn === 'content' || args.searchIn === 'both';

  const response = await drive.files.list({
    q: queryString,
    pageSize: args.maxResults,
    ...(usesFullText ? {} : { orderBy: 'modifiedTime desc' }),
    fields: 'files(id,name,modifiedTime,createdTime,webViewLink,owners(displayName),parents)',
    supportsAllDrives: true,
    includeItemsFromAllDrives: true,
  });

  const files = response.data.files || [];

  if (files.length === 0) {
    return `No Google Docs found containing "${args.searchQuery}".`;
  }

  let result = `Found ${files.length} document(s) matching "${args.searchQuery}":\n\n`;
  files.forEach((file, index) => {
    const modifiedDate = file.modifiedTime ? new Date(file.modifiedTime).toLocaleDateString() : 'Unknown';
    const owner = file.owners?.[0]?.displayName;
    result += `${index + 1}. **${file.name}**\n`;
    result += `   ID: ${file.id}\n`;
    result += `   Modified: ${modifiedDate}\n`;
    if (owner) {
      result += `   Owner: ${owner}\n`;
    }
    result += `   Link: ${file.webViewLink}\n\n`;
  });

  return result;
} catch (error: any) {
  log.error(`Error searching Google Docs: ${error.message || error}`);
  if (error.code === 403) {
    // Check if it's an API limitation vs permission error
    const msg = error.message?.toLowerCase() || '';
    if (msg.includes('sorting') || msg.includes('fulltext')) {
      throw new UserError("Google Drive API doesn't support sorting with full-text search. Results will be returned without specific ordering.");
    }
    throw new UserError("Permission denied. Make sure you have granted Google Drive access to the application.");
  }
  throw new UserError(`Failed to search documents: ${error.message || 'Unknown error'}`);
}
}
});

const DRIVE_MIME_TYPE_SHORTCUTS: Record<string, string> = {
  document: 'application/vnd.google-apps.document',
  spreadsheet: 'application/vnd.google-apps.spreadsheet',
  presentation: 'application/vnd.google-apps.presentation',
  folder: 'application/vnd.google-apps.folder',
  form: 'application/vnd.google-apps.form',
  pdf: 'application/pdf',
  zip: 'application/zip',
};

server.addTool({
name: 'listDriveFiles',
description: 'Lists any Drive file type with optional MIME, folder, ownership, and sort filters.',
parameters: z.object({
  maxResults: z.number().int().min(1).max(100).optional().default(20),
  mimeType: z.string().optional(),
  folderId: z.string().optional(),
  orderBy: z.enum(['name', 'modifiedTime', 'createdTime', 'quotaBytesUsed']).optional().default('modifiedTime'),
  sortDirection: z.enum(['asc', 'desc']).optional().default('desc'),
  ownedByMe: z.boolean().optional(),
  sharedWithMe: z.boolean().optional(),
  modifiedAfter: z.string().optional(),
}),
execute: async (args, { log }) => {
  if (args.ownedByMe && args.sharedWithMe) {
    throw new UserError('ownedByMe and sharedWithMe cannot both be true.');
  }
  const drive = await getDriveClient();
  log.info(`Listing Drive files. mimeType=${args.mimeType || 'any'}, folder=${args.folderId || 'all'}`);
  try {
    const conditions: string[] = ['trashed=false'];
    if (args.mimeType) {
      const resolved = DRIVE_MIME_TYPE_SHORTCUTS[args.mimeType] ?? args.mimeType;
      conditions.push(`mimeType=${DriveHelpers.driveQueryQuoted(resolved)}`);
    }
    if (args.folderId) {
      conditions.push(`${DriveHelpers.driveQueryQuoted(args.folderId)} in parents`);
    }
    if (args.ownedByMe) {
      conditions.push(`'me' in owners`);
    } else if (args.sharedWithMe) {
      conditions.push(`sharedWithMe=true`);
    }
    if (args.modifiedAfter) {
      const cutoff = new Date(args.modifiedAfter).toISOString();
      conditions.push(`modifiedTime > ${DriveHelpers.driveQueryQuoted(cutoff)}`);
    }
    const queryString = conditions.join(' and ');
    const orderByParam = args.sortDirection === 'desc' ? `${args.orderBy} desc` : args.orderBy;
    const response = await drive.files.list({
      q: queryString,
      pageSize: args.maxResults,
      orderBy: orderByParam,
      fields: 'files(id,name,mimeType,size,modifiedTime,createdTime,webViewLink,owners(displayName,emailAddress))',
      supportsAllDrives: true,
      includeItemsFromAllDrives: true,
    });
    const files = (response.data.files || []).map((file) => ({
      id: file.id,
      name: file.name,
      mimeType: file.mimeType,
      size: file.size != null ? Number(file.size) : null,
      modifiedTime: file.modifiedTime,
      createdTime: file.createdTime,
      owner: file.owners?.[0]?.displayName || null,
      url: file.webViewLink,
    }));
    return JSON.stringify({ files, total: files.length }, null, 2);
  } catch (error: any) {
    log.error(`Error listing Drive files: ${error.message || error}`);
    if (error.code === 403) {
      throw new UserError('Permission denied. Make sure you have granted Google Drive access to the application.');
    }
    throw new UserError(`Failed to list files: ${error.message || 'Unknown error'}`);
  }
}
});

server.addTool({
name: 'searchDriveFiles',
description: 'Searches all Drive file types by name and/or content, with optional MIME and folder filters.',
parameters: z.object({
  query: z.string().min(1),
  searchIn: z.enum(['name', 'content', 'both']).optional().default('both'),
  mimeType: z.string().optional(),
  folderId: z.string().optional(),
  maxResults: z.number().int().min(1).max(100).optional().default(10),
  modifiedAfter: z.string().optional(),
  pageToken: z.string().optional(),
}),
execute: async (args, { log }) => {
  const drive = await getDriveClient();
  log.info(`Searching Drive files for: "${args.query}" in ${args.searchIn}`);
  try {
    const conditions: string[] = ['trashed=false'];
    if (args.searchIn === 'name') {
      conditions.push(`name contains ${DriveHelpers.driveQueryQuoted(args.query)}`);
    } else if (args.searchIn === 'content') {
      conditions.push(`fullText contains ${DriveHelpers.driveQueryQuoted(args.query)}`);
    } else {
      conditions.push(
        `(name contains ${DriveHelpers.driveQueryQuoted(args.query)} or fullText contains ${DriveHelpers.driveQueryQuoted(args.query)})`
      );
    }
    if (args.mimeType) {
      const resolved = DRIVE_MIME_TYPE_SHORTCUTS[args.mimeType] ?? args.mimeType;
      conditions.push(`mimeType=${DriveHelpers.driveQueryQuoted(resolved)}`);
    }
    if (args.folderId) {
      conditions.push(`${DriveHelpers.driveQueryQuoted(args.folderId)} in ancestors`);
    }
    if (args.modifiedAfter) {
      const cutoff = new Date(args.modifiedAfter).toISOString();
      conditions.push(`modifiedTime > ${DriveHelpers.driveQueryQuoted(cutoff)}`);
    }
    const queryString = conditions.join(' and ');
    const includesFullText = args.searchIn !== 'name';
    const response = await drive.files.list({
      q: queryString,
      pageSize: args.maxResults,
      ...(includesFullText ? {} : { orderBy: 'modifiedTime desc' }),
      pageToken: args.pageToken,
      fields: 'nextPageToken,files(id,name,mimeType,size,modifiedTime,createdTime,webViewLink,owners(displayName,emailAddress),parents)',
      supportsAllDrives: true,
      includeItemsFromAllDrives: true,
    });
    const files = (response.data.files || []).map((file) => ({
      id: file.id,
      name: file.name,
      mimeType: file.mimeType,
      size: file.size != null ? Number(file.size) : null,
      modifiedTime: file.modifiedTime,
      createdTime: file.createdTime,
      owner: file.owners?.[0]?.displayName || null,
      url: file.webViewLink,
    }));
    const result: Record<string, unknown> = { files, total: files.length };
    if (response.data.nextPageToken) {
      result.nextPageToken = response.data.nextPageToken;
      result.hasMore = true;
    } else {
      result.hasMore = false;
    }
    return JSON.stringify(result, null, 2);
  } catch (error: any) {
    log.error(`Error searching Drive files: ${error.message || error}`);
    if (error.code === 403) {
      throw new UserError('Permission denied. Make sure you have granted Google Drive access to the application.');
    }
    throw new UserError(`Failed to search files: ${error.message || 'Unknown error'}`);
  }
}
});

server.addTool({
name: 'getRecentGoogleDocs',
description: 'Gets the most recently modified Google Documents.',
parameters: z.object({
  maxResults: z.number().int().min(1).max(50).optional().default(10).describe('Maximum number of recent documents to return.'),
  daysBack: z.number().int().min(1).max(365).optional().default(30).describe('Only show documents modified within this many days.'),
}),
execute: async (args, { log }) => {
const drive = await getDriveClient();
log.info(`Getting recent Google Docs: ${args.maxResults} results, ${args.daysBack} days back`);

try {
  const cutoffDate = new Date();
  cutoffDate.setDate(cutoffDate.getDate() - args.daysBack);
  const cutoffDateStr = cutoffDate.toISOString();

  const queryString = `mimeType='application/vnd.google-apps.document' and trashed=false and modifiedTime > ${DriveHelpers.driveQueryQuoted(cutoffDateStr)}`;

  const response = await drive.files.list({
    q: queryString,
    pageSize: args.maxResults,
    orderBy: 'modifiedTime desc',
    fields: 'files(id,name,modifiedTime,createdTime,webViewLink,owners(displayName),lastModifyingUser(displayName))',
    supportsAllDrives: true,
    includeItemsFromAllDrives: true,
  });

  const files = response.data.files || [];

  if (files.length === 0) {
    return `No Google Docs found that were modified in the last ${args.daysBack} days.`;
  }

  let result = `${files.length} recently modified Google Document(s) (last ${args.daysBack} days):\n\n`;
  files.forEach((file, index) => {
    const modifiedDate = file.modifiedTime ? new Date(file.modifiedTime).toLocaleString() : 'Unknown';
    const lastModifier = file.lastModifyingUser?.displayName || 'Unknown';
    const owner = file.owners?.[0]?.displayName;

    result += `${index + 1}. **${file.name}**\n`;
    result += `   ID: ${file.id}\n`;
    result += `   Last Modified: ${modifiedDate} by ${lastModifier}\n`;
    if (owner) {
      result += `   Owner: ${owner}\n`;
    }
    result += `   Link: ${file.webViewLink}\n\n`;
  });

  return result;
} catch (error: any) {
  log.error(`Error getting recent Google Docs: ${error.message || error}`);
  if (error.code === 403) throw new UserError("Permission denied. Make sure you have granted Google Drive access to the application.");
  throw new UserError(`Failed to get recent documents: ${error.message || 'Unknown error'}`);
}
}
});

server.addTool({
name: 'getDocumentInfo',
description: 'Gets detailed information about a specific Google Document.',
parameters: DocumentIdParameter,
execute: async (args, { log }) => {
const drive = await getDriveClient();
log.info(`Getting info for document: ${args.documentId}`);

try {
  const response = await drive.files.get({
    fileId: args.documentId,
    // Note: 'permissions' and 'alternateLink' fields removed - they cause
    // "Invalid field selection" errors for Google Docs files
    fields: 'id,name,description,mimeType,size,createdTime,modifiedTime,webViewLink,owners(displayName,emailAddress),lastModifyingUser(displayName,emailAddress),shared,parents,version',
    supportsAllDrives: true,
  });

  const file = response.data;

  if (!file) {
    throw new UserError(`Document with ID ${args.documentId} not found.`);
  }

  const createdDate = file.createdTime ? new Date(file.createdTime).toLocaleString() : 'Unknown';
  const modifiedDate = file.modifiedTime ? new Date(file.modifiedTime).toLocaleString() : 'Unknown';
  const owner = file.owners?.[0];
  const lastModifier = file.lastModifyingUser;

  let result = `**Document Information:**\n\n`;
  result += `**Name:** ${file.name}\n`;
  result += `**ID:** ${file.id}\n`;
  result += `**Type:** Google Document\n`;
  result += `**Created:** ${createdDate}\n`;
  result += `**Last Modified:** ${modifiedDate}\n`;

  if (owner) {
    result += `**Owner:** ${owner.displayName} (${owner.emailAddress})\n`;
  }

  if (lastModifier) {
    result += `**Last Modified By:** ${lastModifier.displayName} (${lastModifier.emailAddress})\n`;
  }

  result += `**Shared:** ${file.shared ? 'Yes' : 'No'}\n`;
  result += `**View Link:** ${file.webViewLink}\n`;

  if (file.description) {
    result += `**Description:** ${file.description}\n`;
  }

  return result;
} catch (error: any) {
  log.error(`Error getting document info: ${error.message || error}`);
  if (error.code === 404) throw new UserError(`Document not found (ID: ${args.documentId}).`);
  if (error.code === 403) throw new UserError("Permission denied. Make sure you have access to this document.");
  throw new UserError(`Failed to get document info: ${error.message || 'Unknown error'}`);
}
}
});

// === GOOGLE DRIVE FILE MANAGEMENT TOOLS ===

// --- Folder Management Tools ---

server.addTool({
name: 'createFolder',
description: 'Creates a new folder in Google Drive.',
parameters: z.object({
  name: z.string().min(1).describe('Name for the new folder.'),
  parentFolderId: z.string().optional().describe('Parent folder ID. If not provided, creates folder in Drive root.'),
}),
execute: async (args, { log }) => {
const drive = await getDriveClient();
log.info(`Creating folder "${args.name}" ${args.parentFolderId ? `in parent ${args.parentFolderId}` : 'in root'}`);

try {
  const folderMetadata: drive_v3.Schema$File = {
    name: args.name,
    mimeType: 'application/vnd.google-apps.folder',
  };

  if (args.parentFolderId) {
    folderMetadata.parents = [args.parentFolderId];
  }

  const response = await drive.files.create({
    requestBody: folderMetadata,
    fields: 'id,name,parents,webViewLink',
    supportsAllDrives: true,
  });

  const folder = response.data;
  return `Successfully created folder "${folder.name}" (ID: ${folder.id})\nLink: ${folder.webViewLink}`;
} catch (error: any) {
  log.error(`Error creating folder: ${error.message || error}`);
  if (error.code === 404) throw new UserError("Parent folder not found. Check the parent folder ID.");
  if (error.code === 403) throw new UserError("Permission denied. Make sure you have write access to the parent folder.");
  throw new UserError(`Failed to create folder: ${error.message || 'Unknown error'}`);
}
}
});

server.addTool({
name: 'listFolderContents',
description: 'Lists the contents of a specific folder in Google Drive.',
parameters: z.object({
  folderId: z.string().describe('ID of the folder to list contents of. Use "root" for the root Drive folder.'),
  includeSubfolders: z.boolean().optional().default(true).describe('Whether to include subfolders in results.'),
  includeFiles: z.boolean().optional().default(true).describe('Whether to include files in results.'),
  maxResults: z.number().int().min(1).max(100).optional().default(50).describe('Maximum number of items to return.'),
}),
execute: async (args, { log }) => {
const drive = await getDriveClient();
log.info(`Listing contents of folder: ${args.folderId}`);

try {
  let queryString = `${DriveHelpers.driveQueryQuoted(args.folderId)} in parents and trashed=false`;

  // Filter by type if specified
  if (!args.includeSubfolders && !args.includeFiles) {
    throw new UserError("At least one of includeSubfolders or includeFiles must be true.");
  }

  if (!args.includeSubfolders) {
    queryString += ` and mimeType!='application/vnd.google-apps.folder'`;
  } else if (!args.includeFiles) {
    queryString += ` and mimeType='application/vnd.google-apps.folder'`;
  }

  const response = await drive.files.list({
    q: queryString,
    pageSize: args.maxResults,
    orderBy: 'folder,name',
    fields: 'files(id,name,mimeType,size,modifiedTime,webViewLink,owners(displayName))',
    supportsAllDrives: true,
    includeItemsFromAllDrives: true,
  });

  const items = response.data.files || [];

  if (items.length === 0) {
    return "The folder is empty or you don't have permission to view its contents.";
  }

  let result = `Contents of folder (${items.length} item${items.length !== 1 ? 's' : ''}):\n\n`;

  // Separate folders and files
  const folders = items.filter(item => item.mimeType === 'application/vnd.google-apps.folder');
  const files = items.filter(item => item.mimeType !== 'application/vnd.google-apps.folder');

  // List folders first
  if (folders.length > 0 && args.includeSubfolders) {
    result += `**Folders (${folders.length}):**\n`;
    folders.forEach(folder => {
      result += `📁 ${folder.name} (ID: ${folder.id})\n`;
    });
    result += '\n';
  }

  // Then list files
  if (files.length > 0 && args.includeFiles) {
    result += `**Files (${files.length}):\n`;
    files.forEach(file => {
      const fileType = file.mimeType === 'application/vnd.google-apps.document' ? '📄' :
                      file.mimeType === 'application/vnd.google-apps.spreadsheet' ? '📊' :
                      file.mimeType === 'application/vnd.google-apps.presentation' ? '📈' : '📎';
      const modifiedDate = file.modifiedTime ? new Date(file.modifiedTime).toLocaleDateString() : 'Unknown';
      const owner = file.owners?.[0]?.displayName;

      result += `${fileType} ${file.name}\n`;
      result += `   ID: ${file.id}\n`;
      result += `   Modified: ${modifiedDate}${owner ? ` by ${owner}` : ''}\n`;
      result += `   Link: ${file.webViewLink}\n\n`;
    });
  }

  return result;
} catch (error: any) {
  log.error(`Error listing folder contents: ${error.message || error}`);
  if (error.code === 404) throw new UserError("Folder not found. Check the folder ID.");
  if (error.code === 403) throw new UserError("Permission denied. Make sure you have access to this folder.");
  throw new UserError(`Failed to list folder contents: ${error.message || 'Unknown error'}`);
}
}
});

server.addTool({
name: 'listAllFolders',
description: 'Recursively lists all folders in Google Drive as a tree structure. Only returns folders, not files.',
parameters: z.object({
  folderId: z.string().optional().default('root').describe('ID of the folder to start from. Defaults to "root".'),
  maxDepth: z.number().int().min(1).max(10).optional().default(5).describe('Maximum depth to traverse (1-10). Defaults to 5.'),
}),
execute: async (args, { log }) => {
const drive = await getDriveClient();
log.info(`Listing all folders recursively from: ${args.folderId} with max depth: ${args.maxDepth}`);

interface FolderNode {
  id: string;
  name: string;
  children: FolderNode[];
}

async function getFoldersInFolder(parentId: string): Promise<FolderNode[]> {
  const response = await drive.files.list({
    q: `${DriveHelpers.driveQueryQuoted(parentId)} in parents and mimeType='application/vnd.google-apps.folder' and trashed=false`,
    pageSize: 100,
    orderBy: 'name',
    fields: 'files(id,name)',
    supportsAllDrives: true,
    includeItemsFromAllDrives: true,
  });

  return (response.data.files || []).map(f => ({
    id: f.id!,
    name: f.name!,
    children: [],
  }));
}

async function buildTree(folderId: string, currentDepth: number): Promise<FolderNode[]> {
  if (currentDepth > args.maxDepth) {
    return [];
  }

  const folders = await getFoldersInFolder(folderId);

  for (const folder of folders) {
    folder.children = await buildTree(folder.id, currentDepth + 1);
  }

  return folders;
}

function renderTree(nodes: FolderNode[], prefix: string = '', isLast: boolean[] = []): string {
  let result = '';

  nodes.forEach((node, index) => {
    const isLastNode = index === nodes.length - 1;
    const connector = isLastNode ? '└── ' : '├── ';
    const childPrefix = isLastNode ? '    ' : '│   ';

    // Build the prefix based on parent levels
    let linePrefix = '';
    for (let i = 0; i < isLast.length; i++) {
      linePrefix += isLast[i] ? '    ' : '│   ';
    }

    result += `${linePrefix}${connector}📁 ${node.name} (${node.id})\n`;

    if (node.children.length > 0) {
      result += renderTree(node.children, prefix + childPrefix, [...isLast, isLastNode]);
    }
  });

  return result;
}

function countFolders(nodes: FolderNode[]): number {
  return nodes.reduce((count, node) => count + 1 + countFolders(node.children), 0);
}

try {
  // Get the root folder name if not "root"
  let rootName = 'My Drive';
  if (args.folderId !== 'root') {
    const rootFolder = await drive.files.get({
      fileId: args.folderId,
      fields: 'name',
      supportsAllDrives: true,
    });
    rootName = rootFolder.data.name || 'Unknown Folder';
  }

  const tree = await buildTree(args.folderId, 1);
  const totalFolders = countFolders(tree);

  if (tree.length === 0) {
    return `📁 ${rootName}\n   (no subfolders found)`;
  }

  let result = `📁 ${rootName}\n`;
  result += renderTree(tree);
  result += `\n---\nTotal: ${totalFolders} folder${totalFolders !== 1 ? 's' : ''} (max depth: ${args.maxDepth})`;

  return result;
} catch (error: any) {
  log.error(`Error listing folders recursively: ${error.message || error}`);
  if (error.code === 404) throw new UserError("Folder not found. Check the folder ID.");
  if (error.code === 403) throw new UserError("Permission denied. Make sure you have access to this folder.");
  throw new UserError(`Failed to list folders: ${error.message || 'Unknown error'}`);
}
}
});

server.addTool({
name: 'getFolderInfo',
description: 'Gets detailed information about a specific folder in Google Drive.',
parameters: z.object({
  folderId: z.string().describe('ID of the folder to get information about.'),
}),
execute: async (args, { log }) => {
const drive = await getDriveClient();
log.info(`Getting folder info: ${args.folderId}`);

try {
  const response = await drive.files.get({
    fileId: args.folderId,
    fields: 'id,name,description,mimeType,createdTime,modifiedTime,webViewLink,owners(displayName,emailAddress),lastModifyingUser(displayName),shared,parents',
    supportsAllDrives: true,
  });

  const folder = response.data;

  if (folder.mimeType !== 'application/vnd.google-apps.folder') {
    throw new UserError("The specified ID does not belong to a folder.");
  }

  const createdDate = folder.createdTime ? new Date(folder.createdTime).toLocaleString() : 'Unknown';
  const modifiedDate = folder.modifiedTime ? new Date(folder.modifiedTime).toLocaleString() : 'Unknown';
  const owner = folder.owners?.[0];
  const lastModifier = folder.lastModifyingUser;

  let result = `**Folder Information:**\n\n`;
  result += `**Name:** ${folder.name}\n`;
  result += `**ID:** ${folder.id}\n`;
  result += `**Created:** ${createdDate}\n`;
  result += `**Last Modified:** ${modifiedDate}\n`;

  if (owner) {
    result += `**Owner:** ${owner.displayName} (${owner.emailAddress})\n`;
  }

  if (lastModifier) {
    result += `**Last Modified By:** ${lastModifier.displayName}\n`;
  }

  result += `**Shared:** ${folder.shared ? 'Yes' : 'No'}\n`;
  result += `**View Link:** ${folder.webViewLink}\n`;

  if (folder.description) {
    result += `**Description:** ${folder.description}\n`;
  }

  if (folder.parents && folder.parents.length > 0) {
    result += `**Parent Folder ID:** ${folder.parents[0]}\n`;
  }

  return result;
} catch (error: any) {
  log.error(`Error getting folder info: ${error.message || error}`);
  if (error.code === 404) throw new UserError(`Folder not found (ID: ${args.folderId}).`);
  if (error.code === 403) throw new UserError("Permission denied. Make sure you have access to this folder.");
  throw new UserError(`Failed to get folder info: ${error.message || 'Unknown error'}`);
}
}
});

// --- File Operation Tools ---

server.addTool({
name: 'moveFile',
description: 'Moves a file or folder to a different location in Google Drive.',
parameters: z.object({
  fileId: z.string().describe('ID of the file or folder to move.'),
  newParentId: z.string().describe('ID of the destination folder. Use "root" for Drive root.'),
  removeFromAllParents: z.boolean().optional().default(false).describe('If true, removes from all current parents. If false, adds to new parent while keeping existing parents.'),
}),
execute: async (args, { log }) => {
const drive = await getDriveClient();
log.info(`Moving file ${args.fileId} to folder ${args.newParentId}`);

try {
  // First get the current parents
  const fileInfo = await drive.files.get({
    fileId: args.fileId,
    fields: 'name,parents',
    supportsAllDrives: true,
  });

  const fileName = fileInfo.data.name;
  const currentParents = fileInfo.data.parents || [];

  let updateParams: any = {
    fileId: args.fileId,
    addParents: args.newParentId,
    fields: 'id,name,parents',
    supportsAllDrives: true,
  };

  if (args.removeFromAllParents && currentParents.length > 0) {
    updateParams.removeParents = currentParents.join(',');
  }

  const response = await drive.files.update(updateParams);

  const action = args.removeFromAllParents ? 'moved' : 'copied';
  return `Successfully ${action} "${fileName}" to new location.\nFile ID: ${response.data.id}`;
} catch (error: any) {
  log.error(`Error moving file: ${error.message || error}`);
  if (error.code === 404) throw new UserError("File or destination folder not found. Check the IDs.");
  if (error.code === 403) throw new UserError("Permission denied. Make sure you have write access to both source and destination.");
  throw new UserError(`Failed to move file: ${error.message || 'Unknown error'}`);
}
}
});

server.addTool({
name: 'copyFile',
description: 'Creates a copy of a Google Drive file or document.',
parameters: z.object({
  fileId: z.string().describe('ID of the file to copy.'),
  newName: z.string().optional().describe('Name for the copied file. If not provided, will use "Copy of [original name]".'),
  parentFolderId: z.string().optional().describe('ID of folder where copy should be placed. If not provided, places in same location as original.'),
}),
execute: async (args, { log }) => {
const drive = await getDriveClient();
log.info(`Copying file ${args.fileId} ${args.newName ? `as "${args.newName}"` : ''}`);

try {
  // Get original file info
  const originalFile = await drive.files.get({
    fileId: args.fileId,
    fields: 'name,parents',
    supportsAllDrives: true,
  });

  const copyMetadata: drive_v3.Schema$File = {
    name: args.newName || `Copy of ${originalFile.data.name}`,
  };

  if (args.parentFolderId) {
    copyMetadata.parents = [args.parentFolderId];
  } else if (originalFile.data.parents) {
    copyMetadata.parents = originalFile.data.parents;
  }

  const response = await drive.files.copy({
    fileId: args.fileId,
    requestBody: copyMetadata,
    fields: 'id,name,webViewLink',
    supportsAllDrives: true,
  });

  const copiedFile = response.data;
  return `Successfully created copy "${copiedFile.name}" (ID: ${copiedFile.id})\nLink: ${copiedFile.webViewLink}`;
} catch (error: any) {
  log.error(`Error copying file: ${error.message || error}`);
  if (error.code === 404) throw new UserError("Original file or destination folder not found. Check the IDs.");
  if (error.code === 403) throw new UserError("Permission denied. Make sure you have read access to the original file and write access to the destination.");
  throw new UserError(`Failed to copy file: ${error.message || 'Unknown error'}`);
}
}
});

server.addTool({
name: 'renameFile',
description: 'Renames a file or folder in Google Drive.',
parameters: z.object({
  fileId: z.string().describe('ID of the file or folder to rename.'),
  newName: z.string().min(1).describe('New name for the file or folder.'),
}),
execute: async (args, { log }) => {
const drive = await getDriveClient();
log.info(`Renaming file ${args.fileId} to "${args.newName}"`);

try {
  const response = await drive.files.update({
    fileId: args.fileId,
    requestBody: {
      name: args.newName,
    },
    fields: 'id,name,webViewLink',
    supportsAllDrives: true,
  });

  const file = response.data;
  return `Successfully renamed to "${file.name}" (ID: ${file.id})\nLink: ${file.webViewLink}`;
} catch (error: any) {
  log.error(`Error renaming file: ${error.message || error}`);
  if (error.code === 404) throw new UserError("File not found. Check the file ID.");
  if (error.code === 403) throw new UserError("Permission denied. Make sure you have write access to this file.");
  throw new UserError(`Failed to rename file: ${error.message || 'Unknown error'}`);
}
}
});

server.addTool({
name: 'deleteFile',
description: 'Moves a Google Drive file or folder to the trash, where it can be restored.',
parameters: z.object({
  fileId: z.string().describe('ID of the file or folder to delete.'),
}),
execute: async (args, { log }) => {
const drive = await getDriveClient();
log.info(`Moving file ${args.fileId} to trash`);

try {
  // Get file info before deletion
  const fileInfo = await drive.files.get({
    fileId: args.fileId,
    fields: 'name,mimeType',
    supportsAllDrives: true,
  });

  const fileName = fileInfo.data.name;
  const isFolder = fileInfo.data.mimeType === 'application/vnd.google-apps.folder';

  await drive.files.update({
    fileId: args.fileId,
    requestBody: {
      trashed: true,
    },
    supportsAllDrives: true,
  });
  return `Moved ${isFolder ? 'folder' : 'file'} "${fileName}" to trash. It can be restored from the trash.`;
} catch (error: any) {
  log.error(`Error deleting file: ${error.message || error}`);
  if (error.code === 404) throw new UserError("File not found. Check the file ID.");
  if (error.code === 403) throw new UserError("Permission denied. Make sure you have delete access to this file.");
  throw new UserError(`Failed to delete file: ${error.message || 'Unknown error'}`);
}
}
});

server.addTool({
name: 'uploadFile',
description: 'Uploads a local file (PDF, DOCX, images, etc.) to a Google Drive folder. Returns the file ID and web view link.',
parameters: z.object({
  localFilePath: z.string().describe('Absolute path to the local file to upload.'),
  parentFolderId: z.string().optional().describe('ID of the Drive folder to upload into. If not provided, uploads to Drive root.'),
  fileName: z.string().optional().describe('Optional custom name for the file in Drive. If not provided, uses the local file name.'),
  convertToGoogleFormat: z.boolean().optional().default(false).describe('Convert .docx to a Doc, .xlsx/.csv to a Sheet, .pptx to Slides.'),
}),
execute: async (args, { log }) => {
const drive = await getDriveClient();
const fs = await import('fs');
const path = await import('path');

log.info(`Uploading local file ${args.localFilePath} to Drive`);

if (!fs.existsSync(args.localFilePath)) {
  throw new UserError(`File not found: ${args.localFilePath}`);
}

const fileName = args.fileName || path.basename(args.localFilePath);
const ext = path.extname(args.localFilePath).toLowerCase();

const mimeType = DriveHelpers.UPLOAD_MIME_TYPES[ext] || 'application/octet-stream';
const conversion = args.convertToGoogleFormat ? DriveHelpers.googleConversionFor(args.localFilePath, fileName) : null;

try {
  const fileMetadata: drive_v3.Schema$File = conversion
    ? { name: conversion.name, mimeType: conversion.mimeType }
    : { name: fileName };

  if (args.parentFolderId) {
    fileMetadata.parents = [args.parentFolderId];
  }

  const media = {
    mimeType: mimeType,
    body: fs.createReadStream(args.localFilePath),
  };

  const response = await drive.files.create({
    requestBody: fileMetadata,
    media: media,
    fields: 'id,name,webViewLink,size',
    supportsAllDrives: true,
  });

  const file = response.data;
  if (conversion) {
    return `Successfully uploaded and converted to a ${conversion.label}: "${file.name}" (ID: ${file.id})\nLink: ${file.webViewLink}`;
  }
  return `Successfully uploaded "${file.name}" (ID: ${file.id})\nLink: ${file.webViewLink}\nSize: ${file.size} bytes`;
} catch (error: any) {
  log.error(`Error uploading file: ${error.message || error}`);
  if (error.code === 404) throw new UserError("Parent folder not found. Check the folder ID.");
  if (error.code === 403) throw new UserError("Permission denied. Make sure you have write access to the destination folder.");
  throw new UserError(`Failed to upload file: ${error.message || 'Unknown error'}`);
}
}
});

server.addTool({
name: 'replaceFileContent',
description: 'Replaces a Drive file\'s content from a local file of the same type, keeping its ID, link, name, folder and sharing. A Google Doc takes a .docx, which can carry formatting the Docs tools cannot set, such as tab stops. Download the Doc as .docx and edit that file, so its pending suggestions and pinned comments come back as copies. Old content stays in version history. Not for Sheets, Slides or Docs with several tabs.',
parameters: z.object({
  fileId: z.string(),
  localFilePath: z.string().describe('Absolute path.'),
}),
execute: async (args, { log }) => {
  const drive = await getDriveClient();
  const docs = await getDocsClient();
  log.info(`Replacing content of ${args.fileId}`);
  try {
    return JSON.stringify(await DriveHelpers.replaceFileContent(drive, docs, args.fileId, args.localFilePath), null, 2);
  } catch (error: any) {
    log.error(`Error replacing file content: ${error.message || error}`);
    if (error instanceof UserError) throw error;
    if (error.code === 404) throw new UserError('File not found. Check the file ID.');
    if (error.code === 403) throw new UserError('Permission denied. Make sure you have write access to this file.');
    throw new UserError(`Failed to replace file content: ${error.message || 'Unknown error'}`);
  }
}
});

async function exportViaWebUrl(fileId: string, mimeType: string, exportFormat?: string): Promise<Buffer> {
  // Determine the web export format string from exportFormat or default
  let webFormat: string | undefined;
  if (exportFormat && exportFormat !== 'default') {
    webFormat = exportFormat;
  }

  let url: string;
  if (mimeType === 'application/vnd.google-apps.document') {
    url = `https://docs.google.com/document/d/${fileId}/export?format=${webFormat || 'docx'}`;
  } else if (mimeType === 'application/vnd.google-apps.spreadsheet') {
    url = `https://docs.google.com/spreadsheets/d/${fileId}/export?format=${webFormat || 'xlsx'}`;
  } else if (mimeType === 'application/vnd.google-apps.presentation') {
    const fmt = webFormat || 'pptx';
    url = `https://docs.google.com/presentation/d/${fileId}/export/${fmt}`;
  } else if (mimeType === 'application/vnd.google-apps.drawing') {
    url = `https://docs.google.com/drawings/d/${fileId}/export?format=${webFormat || 'pdf'}`;
  } else {
    throw new UserError(`No web export URL for MIME type: ${mimeType}`);
  }
  return fetchExport(url);
}

/** Downloads a Google export link, which needs the sign-in token. */
async function fetchExport(url: string): Promise<Buffer> {
  const tokenResponse = await authClient!.getAccessToken();
  const accessToken = tokenResponse.token;
  if (!accessToken) throw new UserError('Failed to obtain access token for large file export.');

  const response = await fetch(url, {
    headers: { Authorization: `Bearer ${accessToken}` },
    redirect: 'follow',
  });

  if (!response.ok) {
    if (response.status === 403) throw new UserError('Permission denied. Check file access.');
    throw new UserError(`Web export failed: ${response.statusText} (${response.status})`);
  }

  return Buffer.from(await response.arrayBuffer());
}

server.addTool({
name: 'downloadFile',
description: 'Downloads a file from Google Drive to the local filesystem. For Google Docs/Sheets/Slides (native Google formats), exports them to appropriate Office formats (docx, xlsx, pptx) by default. Use exportFormat to choose a different format like PDF. For regular uploaded files (PDF, images, etc.), downloads them directly.',
parameters: z.object({
  fileId: z.string().describe('Google Drive file ID to download.'),
  savePath: z.string().describe('Absolute path to the local directory where the file should be saved.'),
  filename: z.string().optional().describe('Optional override for the filename. If not provided, uses the original file name from Drive.'),
  overwrite: z.boolean().optional().default(false).describe('Replace an existing file at the destination. Defaults to false.'),
  exportFormat: z.enum(['default', 'pdf', 'docx', 'xlsx', 'csv', 'pptx', 'txt']).optional().default('default')
    .describe('Export format for Google-native files. "default" uses docx/xlsx/pptx. For Google Docs: pdf, docx, txt. For Sheets: pdf, xlsx, csv. For Slides: pdf, pptx.'),
}),
execute: async (args, { log }) => {
const drive = await getDriveClient();
const fs = await import('fs');

log.info(`Downloading file ${args.fileId} to ${args.savePath}`);

// Validate that savePath directory exists
if (!fs.existsSync(args.savePath)) {
  throw new UserError(`Directory not found: ${args.savePath}. Please create the directory first.`);
}

const stat = fs.statSync(args.savePath);
if (!stat.isDirectory()) {
  throw new UserError(`savePath must be a directory, not a file: ${args.savePath}`);
}

try {
  // Get file metadata to determine type and name
  const fileInfo = await drive.files.get({
    fileId: args.fileId,
    fields: 'id,name,mimeType,size',
    supportsAllDrives: true,
  });

  const fileMimeType = fileInfo.data.mimeType || '';
  const originalName = fileInfo.data.name || 'untitled';

  // Map of Google native MIME types to default export formats
  const googleExportMap: { [key: string]: { mimeType: string; extension: string } } = {
    'application/vnd.google-apps.document': {
      mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
      extension: '.docx',
    },
    'application/vnd.google-apps.spreadsheet': {
      mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      extension: '.xlsx',
    },
    'application/vnd.google-apps.presentation': {
      mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
      extension: '.pptx',
    },
    'application/vnd.google-apps.drawing': {
      mimeType: 'application/pdf',
      extension: '.pdf',
    },
  };

  // Format-to-MIME map for custom export formats
  const formatMimeMap: { [key: string]: { mimeType: string; extension: string } } = {
    pdf: { mimeType: 'application/pdf', extension: '.pdf' },
    docx: { mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document', extension: '.docx' },
    xlsx: { mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', extension: '.xlsx' },
    csv: { mimeType: 'text/csv', extension: '.csv' },
    pptx: { mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation', extension: '.pptx' },
    txt: { mimeType: 'text/plain', extension: '.txt' },
  };

  // Valid export formats per Google native type
  const validFormats: { [key: string]: string[] } = {
    'application/vnd.google-apps.document': ['pdf', 'docx', 'txt'],
    'application/vnd.google-apps.spreadsheet': ['pdf', 'xlsx', 'csv'],
    'application/vnd.google-apps.presentation': ['pdf', 'pptx'],
    'application/vnd.google-apps.drawing': ['pdf'],
  };

  const isGoogleNative = fileMimeType in googleExportMap;
  let finalFilename: string;
  let localFilePath: string;

  if (isGoogleNative) {
    // Determine export config: use custom format or default
    let exportConfig: { mimeType: string; extension: string };

    if (args.exportFormat && args.exportFormat !== 'default') {
      // Validate format is compatible with file type
      const allowed = validFormats[fileMimeType];
      if (allowed && !allowed.includes(args.exportFormat)) {
        throw new UserError(`Format "${args.exportFormat}" is not valid for this file type. Valid formats: ${allowed.join(', ')}`);
      }
      exportConfig = formatMimeMap[args.exportFormat];
    } else {
      exportConfig = googleExportMap[fileMimeType];
    }

    // Determine filename: use override or original name + appropriate extension
    if (args.filename) {
      finalFilename = args.filename;
      // Add extension if not already present
      if (!finalFilename.toLowerCase().endsWith(exportConfig.extension)) {
        finalFilename += exportConfig.extension;
      }
    } else {
      finalFilename = originalName + exportConfig.extension;
    }

    localFilePath = GmailHelpers.resolveSafeDownloadPath(args.savePath, finalFilename, args.overwrite);

    log.info(`Exporting Google native file as ${exportConfig.extension} to ${localFilePath}`);

    let buffer: Buffer;
    try {
      const response = await drive.files.export({
        fileId: args.fileId,
        mimeType: exportConfig.mimeType,
      }, {
        responseType: 'arraybuffer',
      });
      buffer = Buffer.from(response.data as ArrayBuffer);
    } catch (exportError: any) {
      if (exportError.code === 403) {
        // File exceeds 10MB API export limit — fall back to web URL export
        log.info(`File too large for API export (>10MB), falling back to web URL export`);
        buffer = await exportViaWebUrl(args.fileId, fileMimeType, args.exportFormat);
      } else {
        throw exportError;
      }
    }

    GmailHelpers.assertDestinationNotSymlink(localFilePath);
    fs.writeFileSync(localFilePath, buffer);
    return `Successfully downloaded "${originalName}" (exported as ${exportConfig.extension})\nSaved to: ${localFilePath}\nSize: ${buffer.length} bytes`;
  } else {
    // For regular files, download directly
    if (args.filename) {
      finalFilename = args.filename;
    } else {
      finalFilename = originalName;
    }

    localFilePath = GmailHelpers.resolveSafeDownloadPath(args.savePath, finalFilename, args.overwrite);

    log.info(`Downloading regular file to ${localFilePath}`);

    const response = await drive.files.get({
      fileId: args.fileId,
      alt: 'media',
      supportsAllDrives: true,
    }, {
      responseType: 'arraybuffer',
    });

    const buffer = Buffer.from(response.data as ArrayBuffer);
    GmailHelpers.assertDestinationNotSymlink(localFilePath);
    fs.writeFileSync(localFilePath, buffer);

    return `Successfully downloaded "${originalName}"\nSaved to: ${localFilePath}\nSize: ${buffer.length} bytes`;
  }
} catch (error: any) {
  log.error(`Error downloading file: ${error.message || error}`);
  if (error instanceof UserError) throw error;
  if (error.code === 404) throw new UserError("File not found. Check the file ID.");
  if (error.code === 403) throw new UserError("Permission denied or file too large to export (>10MB via API). Check file access permissions.");
  if (error.code === 'ENOSPC') throw new UserError("No space left on device. Free up disk space and try again.");
  if (error.code === 'EACCES') throw new UserError(`Permission denied writing to: ${args.savePath}. Check directory permissions.`);
  throw new UserError(`Failed to download file: ${error.message || 'Unknown error'}`);
}
}
});

server.addTool({
name: 'listFileVersions',
description: 'Lists older versions of a Drive file, newest first. Download one with downloadFileVersion.',
parameters: z.object({
  fileId: z.string(),
  maxResults: z.number().int().min(1).max(1000).optional().default(50),
}),
execute: async (args, { log }) => {
  const drive = await getDriveClient();
  log.info(`Listing versions of ${args.fileId}`);
  try {
    return JSON.stringify(await DriveHelpers.listFileVersions(drive, args.fileId, args.maxResults ?? 50), null, 2);
  } catch (error: any) {
    log.error(`Error listing file versions: ${error.message || error}`);
    if (error instanceof UserError) throw error;
    if (error.code === 404) throw new UserError('File not found. Check the file ID.');
    if (error.code === 403) throw new UserError('Permission denied. Seeing older versions needs edit access to the file.');
    throw new UserError(`Failed to list file versions: ${error.message || 'Unknown error'}`);
  }
}
});

server.addTool({
name: 'downloadFileVersion',
description: 'Saves one older version of a Drive file to a local folder. The file in Drive does not change.',
parameters: z.object({
  fileId: z.string(),
  versionId: z.string().describe('From listFileVersions.'),
  savePath: z.string().describe('Absolute path of an existing local folder.'),
  filename: z.string().optional().describe('Defaults to the file name plus the version date.'),
  overwrite: z.boolean().optional().default(false),
  exportFormat: z.enum(['pdf', 'docx', 'xlsx', 'csv', 'pptx', 'txt']).optional()
    .describe('Google files only. Defaults to docx, xlsx or pptx.'),
}),
execute: async (args, { log }) => {
  const drive = await getDriveClient();
  log.info(`Downloading version ${args.versionId} of ${args.fileId} to ${args.savePath}`);
  try {
    return await DriveHelpers.downloadFileVersion(drive, args, fetchExport);
  } catch (error: any) {
    log.error(`Error downloading file version: ${error.message || error}`);
    if (error instanceof UserError) throw error;
    if (error.code === 404) throw new UserError('File or version not found. Check both IDs.');
    if (error.code === 403) throw new UserError('Permission denied. Older versions need edit access to the file.');
    if (error.code === 'ENOSPC') throw new UserError('No space left on device. Free up disk space and try again.');
    if (error.code === 'EACCES') throw new UserError(`Permission denied writing to: ${args.savePath}. Check directory permissions.`);
    throw new UserError(`Failed to download file version: ${error.message || 'Unknown error'}`);
  }
}
});

server.addTool({
name: 'exportDocToPdf',
description: 'Saves a Google Doc as a PDF in Drive. A PDF of the same name in the folder is updated in place, keeping its link.',
parameters: z.object({
  documentId: z.string(),
  parentFolderId: z.string().optional().describe('Defaults to the Doc\'s folder.'),
  fileName: z.string().optional().describe('Defaults to the Doc\'s name.'),
}),
execute: async (args, { log }) => {
  const drive = await getDriveClient();
  const docs = await getDocsClient();
  log.info(`Exporting Doc ${args.documentId} to PDF`);
  try {
    const result = await DriveHelpers.exportDocToPdf(drive, docs, args, (id, mimeType) => exportViaWebUrl(id, mimeType, 'pdf'));
    return JSON.stringify(result, null, 2);
  } catch (error: any) {
    log.error(`Error exporting Doc to PDF: ${error.message || error}`);
    if (error instanceof UserError) throw error;
    if (error.code === 404) throw new UserError('Doc or folder not found. Check the IDs.');
    if (error.code === 403) throw new UserError('Permission denied. You need read access to the Doc and write access to the folder or existing PDF.');
    throw new UserError(`Failed to export Doc to PDF: ${error.message || 'Unknown error'}`);
  }
}
});

// --- Plain-text File Tools ---

server.addTool({
name: 'createMarkdownFile',
description: 'Creates a plain .md file in Drive, kept as raw markdown (not a Google Doc).',
parameters: z.object({
  name: z.string().min(1).describe('File name; .md is added if missing.'),
  content: z.string().describe('Markdown source.'),
  parentFolderId: z.string().optional().describe('Defaults to the Drive root.'),
}),
execute: async (args, { log }) => {
  const drive = await getDriveClient();
  log.info(`Creating markdown file "${args.name}"`);
  try {
    return JSON.stringify(await DriveHelpers.createMarkdownFile(drive, args.name, args.content, args.parentFolderId), null, 2);
  } catch (error: any) {
    log.error(`Error creating markdown file: ${error.message || error}`);
    if (error instanceof UserError) throw error;
    if (error.code === 404) throw new UserError('Parent folder not found. Check the folder ID.');
    throw new UserError(`Failed to create markdown file: ${error.message || 'Unknown error'}`);
  }
}
});

server.addTool({
name: 'readMarkdownFile',
description: 'Reads a .md or other plain-text file in Drive. For Google Docs use readGoogleDoc.',
parameters: z.object({
  fileId: z.string(),
  maxLength: z.number().int().min(1).optional().default(100000),
}),
execute: async (args, { log }) => {
  const drive = await getDriveClient();
  log.info(`Reading text file ${args.fileId}`);
  try {
    const { file, content } = await DriveHelpers.readTextFile(drive, args.fileId);
    const limit = args.maxLength ?? 100000;
    const note = content.length > limit ? `\n\n[Truncated: ${limit} of ${content.length} characters shown.]` : '';
    return `${file.name} (${content.length} characters):\n---\n${content.slice(0, limit)}${note}`;
  } catch (error: any) {
    log.error(`Error reading text file: ${error.message || error}`);
    if (error instanceof UserError) throw error;
    if (error.code === 404) throw new UserError('File not found. Check the file ID.');
    throw new UserError(`Failed to read file: ${error.message || 'Unknown error'}`);
  }
}
});

server.addTool({
name: 'updateMarkdownFile',
description: 'Replaces or appends to a .md or other plain-text file in Drive. Changes apply immediately.',
parameters: z.object({
  fileId: z.string(),
  content: z.string().describe('The full new content, or the text to add when append is true.'),
  append: z.boolean().optional().default(false),
}),
execute: async (args, { log }) => {
  const drive = await getDriveClient();
  log.info(`Updating text file ${args.fileId}${args.append ? ' (append)' : ''}`);
  try {
    return JSON.stringify(await DriveHelpers.updateTextFile(drive, args.fileId, args.content, !!args.append), null, 2);
  } catch (error: any) {
    log.error(`Error updating text file: ${error.message || error}`);
    if (error instanceof UserError) throw error;
    if (error.code === 404) throw new UserError('File not found. Check the file ID.');
    throw new UserError(`Failed to update file: ${error.message || 'Unknown error'}`);
  }
}
});

// --- PDF and Word Text ---

server.addTool({
name: 'readPdfOrDocx',
description: 'Reads the text of a PDF or Word (.docx) file in Drive without saving it. Up to 20 MB; scanned pages have no text.',
parameters: z.object({
  fileId: z.string(),
  maxLength: z.number().int().min(1).optional().default(100000),
}),
execute: async (args, { log }) => {
  const drive = await getDriveClient();
  log.info(`Reading text of ${args.fileId}`);
  try {
    const { name, text, problem } = await DriveHelpers.readPdfOrDocx(drive, args.fileId);
    if (problem) return problem;
    const limit = args.maxLength ?? 100000;
    const note = text.length > limit ? `\n\n[Truncated: ${limit} of ${text.length} characters shown.]` : '';
    return `${name} (${text.length} characters):\n${GmailHelpers.wrapUntrustedContent(text.slice(0, limit))}${note}`;
  } catch (error: any) {
    log.error(`Error reading file text: ${error.message || error}`);
    if (error instanceof UserError) throw error;
    if (error.code === 404) throw new UserError('File not found. Check the file ID.');
    if (error.code === 403) throw new UserError('Permission denied. Make sure you can download this file.');
    throw new UserError(`Failed to read file text: ${error.message || 'Unknown error'}`);
  }
}
});

// --- File Sharing Tools ---

server.addTool({
name: 'shareFile',
description: 'Shares a Google Drive file with a specific user by email address.',
parameters: z.object({
  fileId: z.string().describe('Google Drive file ID to share.'),
  email: z.string().email().describe('Email address to share with.'),
  role: z.enum(['reader', 'commenter', 'writer']).describe('Permission level.'),
  sendNotification: z.boolean().optional().default(true).describe('Send email notification to the recipient.'),
  message: z.string().optional().describe('Optional message to include in the notification email.'),
}),
execute: async (args, { log }) => {
  const drive = await getDriveClient();
  log.info(`Sharing file ${args.fileId} with ${args.email} as ${args.role}`);
  try {
    await drive.permissions.create({
      fileId: args.fileId,
      requestBody: {
        type: 'user',
        role: args.role,
        emailAddress: args.email,
      },
      sendNotificationEmail: args.sendNotification,
      emailMessage: args.message,
      supportsAllDrives: true,
    });
    return `Successfully shared file with ${args.email} (role: ${args.role}).`;
  } catch (error: any) {
    log.error(`Error sharing file: ${error.message || error}`);
    if (error.code === 404) throw new UserError("File not found. Check the file ID.");
    if (error.code === 403) throw new UserError("Permission denied. You may not have sharing rights for this file.");
    throw new UserError(`Failed to share file: ${error.message || 'Unknown error'}`);
  }
}
});

server.addTool({
name: 'makeFilePublic',
description: 'Makes a Google Drive file publicly accessible via link.',
parameters: z.object({
  fileId: z.string().describe('Google Drive file ID to make public.'),
  role: z.enum(['reader', 'commenter']).optional().default('reader').describe('Public permission level.'),
}),
execute: async (args, { log }) => {
  const drive = await getDriveClient();
  log.info(`Making file ${args.fileId} public as ${args.role}`);
  try {
    await drive.permissions.create({
      fileId: args.fileId,
      requestBody: {
        type: 'anyone',
        role: args.role,
      },
      supportsAllDrives: true,
    });
    // Get the file's web view link
    const fileInfo = await drive.files.get({
      fileId: args.fileId,
      fields: 'webViewLink',
      supportsAllDrives: true,
    });
    return `File is now publicly accessible (role: ${args.role}).\nPublic link: ${fileInfo.data.webViewLink}`;
  } catch (error: any) {
    log.error(`Error making file public: ${error.message || error}`);
    if (error.code === 404) throw new UserError("File not found. Check the file ID.");
    if (error.code === 403) throw new UserError("Permission denied. You may not have sharing rights for this file.");
    throw new UserError(`Failed to make file public: ${error.message || 'Unknown error'}`);
  }
}
});

server.addTool({
name: 'listFilePermissions',
description: 'Lists all permissions (sharing settings) for a Google Drive file.',
parameters: z.object({
  fileId: z.string().describe('Google Drive file ID to check permissions for.'),
}),
execute: async (args, { log }) => {
  const drive = await getDriveClient();
  log.info(`Listing permissions for file ${args.fileId}`);
  try {
    const permissions = await DriveHelpers.listAllFilePermissions(drive, args.fileId);
    return DriveHelpers.formatFilePermissions(permissions);
  } catch (error: any) {
    log.error(`Error listing permissions: ${error.message || error}`);
    if (error.code === 404) throw new UserError("File not found. Check the file ID.");
    if (error.code === 403) throw new UserError("Permission denied. You may not have access to view permissions for this file.");
    throw new UserError(`Failed to list permissions: ${error.message || 'Unknown error'}`);
  }
}
});

// --- Document Creation Tools ---

server.addTool({
name: 'createDocument',
description: 'Creates a new Google Document.',
parameters: z.object({
  title: z.string().min(1).describe('Title for the new document.'),
  parentFolderId: z.string().optional().describe('ID of folder where document should be created. If not provided, creates in Drive root.'),
  initialContent: z.string().optional().describe('Initial text content to add to the document.'),
}),
execute: async (args, { log }) => {
const drive = await getDriveClient();
log.info(`Creating new document "${args.title}"`);

try {
  const documentMetadata: drive_v3.Schema$File = {
    name: args.title,
    mimeType: 'application/vnd.google-apps.document',
  };

  if (args.parentFolderId) {
    documentMetadata.parents = [args.parentFolderId];
  }

  const response = await drive.files.create({
    requestBody: documentMetadata,
    fields: 'id,name,webViewLink',
    supportsAllDrives: true,
  });

  const document = response.data;
  let result = `Successfully created document "${document.name}" (ID: ${document.id})\nView Link: ${document.webViewLink}`;

  // Add initial content if provided
  if (args.initialContent) {
    try {
      const docs = await getDocsClient();
      await docs.documents.batchUpdate({
        documentId: document.id!,
        requestBody: {
          requests: [{
            insertText: {
              location: { index: 1 },
              text: args.initialContent,
            },
          }],
        },
      });
      result += `\n\nInitial content added to document.`;
    } catch (contentError: any) {
      const detail = contentError?.message || String(contentError);
      log.error(`Document created but failed to add initial content: ${detail}`);
      throw new UserError(
        `Document "${document.name}" was created (id: ${document.id}, url: ${document.webViewLink}) ` +
          `but inserting the initial content FAILED, so it is currently EMPTY. ` +
          `Append the content to this existing document (do not create a new one). ` +
          `Underlying error: ${detail}`
      );
    }
  }

  return result;
} catch (error: any) {
  if (error instanceof UserError) throw error;
  log.error(`Error creating document: ${error.message || error}`);
  if (error.code === 404) throw new UserError("Parent folder not found. Check the folder ID.");
  if (error.code === 403) throw new UserError("Permission denied. Make sure you have write access to the destination folder.");
  throw new UserError(`Failed to create document: ${error.message || 'Unknown error'}`);
}
}
});

server.addTool({
name: 'createFromTemplate',
description: 'Creates a new Google Document from an existing document template.',
parameters: z.object({
  templateId: z.string().describe('ID of the template document to copy from.'),
  newTitle: z.string().min(1).describe('Title for the new document.'),
  parentFolderId: z.string().optional().describe('ID of folder where document should be created. If not provided, creates in Drive root.'),
  replacements: z.record(z.string(), z.string()).nullable().optional().describe('Key-value pairs for text replacements in the template (e.g., {"{{NAME}}": "John Doe", "{{DATE}}": "2024-01-01"}).'),
}),
execute: async (args, { log }) => {
const drive = await getDriveClient();
log.info(`Creating document from template ${args.templateId} with title "${args.newTitle}"`);

try {
  // First copy the template
  const copyMetadata: drive_v3.Schema$File = {
    name: args.newTitle,
  };

  if (args.parentFolderId) {
    copyMetadata.parents = [args.parentFolderId];
  }

  const response = await drive.files.copy({
    fileId: args.templateId,
    requestBody: copyMetadata,
    fields: 'id,name,webViewLink',
    supportsAllDrives: true,
  });

  const document = response.data;
  let result = `Successfully created document "${document.name}" from template (ID: ${document.id})\nView Link: ${document.webViewLink}`;

  // Apply text replacements if provided
  if (args.replacements && Object.keys(args.replacements).length > 0) {
    try {
      const docs = await getDocsClient();
      const requests: docs_v1.Schema$Request[] = [];

      // Create replace requests for each replacement
      for (const [searchText, replaceText] of Object.entries(args.replacements)) {
        requests.push({
          replaceAllText: {
            containsText: {
              text: searchText,
              matchCase: false,
            },
            replaceText: replaceText,
          },
        });
      }

      if (requests.length > 0) {
        await docs.documents.batchUpdate({
          documentId: document.id!,
          requestBody: { requests },
        });

        const replacementCount = Object.keys(args.replacements).length;
        result += `\n\nApplied ${replacementCount} text replacement${replacementCount !== 1 ? 's' : ''} to the document.`;
      }
    } catch (replacementError: any) {
      log.warn(`Document created but failed to apply replacements: ${replacementError.message}`);
      result += `\n\nDocument created but failed to apply text replacements. You can make changes manually.`;
    }
  }

  return result;
} catch (error: any) {
  log.error(`Error creating document from template: ${error.message || error}`);
  if (error.code === 404) throw new UserError("Template document or parent folder not found. Check the IDs.");
  if (error.code === 403) throw new UserError("Permission denied. Make sure you have read access to the template and write access to the destination folder.");
  throw new UserError(`Failed to create document from template: ${error.message || 'Unknown error'}`);
}
}
});

// === GOOGLE SHEETS TOOLS ===
currentToolGroup = 'sheets';

server.addTool({
name: 'readSpreadsheet',
description: 'Reads data from a specific range in a Google Spreadsheet.',
parameters: z.object({
  spreadsheetId: z.string().describe('The ID of the Google Spreadsheet (from the URL).'),
  range: z.string().describe('A1 notation range to read (e.g., "A1:B10" or "Sheet1!A1:B10").'),
  valueRenderOption: z.enum(['FORMATTED_VALUE', 'UNFORMATTED_VALUE', 'FORMULA']).optional().default('FORMATTED_VALUE')
    .describe('How values should be rendered in the output.'),
}),
execute: async (args, { log }) => {
  const sheets = await getSheetsClient();
  log.info(`Reading spreadsheet ${args.spreadsheetId}, range: ${args.range}`);

  try {
    const response = await SheetsHelpers.readRange(sheets, args.spreadsheetId, args.range);
    const values = response.values || [];

    if (values.length === 0) {
      return `Range ${args.range} is empty or does not exist.`;
    }

    // Format as a readable table
    let result = `**Spreadsheet Range:** ${args.range}\n\n`;
    values.forEach((row, index) => {
      result += `Row ${index + 1}: ${JSON.stringify(row)}\n`;
    });

    return result;
  } catch (error: any) {
    log.error(`Error reading spreadsheet ${args.spreadsheetId}: ${error.message || error}`);
    if (error instanceof UserError) throw error;
    throw new UserError(`Failed to read spreadsheet: ${error.message || 'Unknown error'}`);
  }
}
});

server.addTool({
name: 'writeSpreadsheet',
description: 'Writes data to a specific range in a Google Spreadsheet. Overwrites existing data in the range.',
parameters: z.object({
  spreadsheetId: z.string().describe('The ID of the Google Spreadsheet (from the URL).'),
  range: z.string().describe('A1 notation range to write to (e.g., "A1:B2" or "Sheet1!A1:B2").'),
  values: z.array(z.array(z.any())).describe('2D array of values to write. Each inner array represents a row.'),
  valueInputOption: z.enum(['RAW', 'USER_ENTERED']).optional().default('USER_ENTERED')
    .describe('How input data should be interpreted. RAW: values are stored as-is. USER_ENTERED: values are parsed as if typed by a user.'),
}),
execute: async (args, { log }) => {
  const sheets = await getSheetsClient();
  log.info(`Writing to spreadsheet ${args.spreadsheetId}, range: ${args.range}`);

  try {
    const response = await SheetsHelpers.writeRange(
      sheets,
      args.spreadsheetId,
      args.range,
      args.values,
      args.valueInputOption
    );

    const updatedCells = response.updatedCells || 0;
    const updatedRows = response.updatedRows || 0;
    const updatedColumns = response.updatedColumns || 0;

    return `Successfully wrote ${updatedCells} cells (${updatedRows} rows, ${updatedColumns} columns) to range ${args.range}.`;
  } catch (error: any) {
    log.error(`Error writing to spreadsheet ${args.spreadsheetId}: ${error.message || error}`);
    if (error instanceof UserError) throw error;
    throw new UserError(`Failed to write to spreadsheet: ${error.message || 'Unknown error'}`);
  }
}
});

server.addTool({
name: 'appendSpreadsheetRows',
description: 'Appends rows of data to the end of a sheet in a Google Spreadsheet.',
parameters: z.object({
  spreadsheetId: z.string().describe('The ID of the Google Spreadsheet (from the URL).'),
  range: z.string().describe('A1 notation range indicating where to append (e.g., "A1" or "Sheet1!A1"). Data will be appended starting from this range.'),
  values: z.array(z.array(z.any())).describe('2D array of values to append. Each inner array represents a row.'),
  valueInputOption: z.enum(['RAW', 'USER_ENTERED']).optional().default('USER_ENTERED')
    .describe('How input data should be interpreted. RAW: values are stored as-is. USER_ENTERED: values are parsed as if typed by a user.'),
}),
execute: async (args, { log }) => {
  const sheets = await getSheetsClient();
  log.info(`Appending rows to spreadsheet ${args.spreadsheetId}, starting at: ${args.range}`);

  try {
    const response = await SheetsHelpers.appendValues(
      sheets,
      args.spreadsheetId,
      args.range,
      args.values,
      args.valueInputOption
    );

    const updatedCells = response.updates?.updatedCells || 0;
    const updatedRows = response.updates?.updatedRows || 0;
    const updatedRange = response.updates?.updatedRange || args.range;

    return `Successfully appended ${updatedRows} row(s) (${updatedCells} cells) to spreadsheet. Updated range: ${updatedRange}`;
  } catch (error: any) {
    log.error(`Error appending to spreadsheet ${args.spreadsheetId}: ${error.message || error}`);
    if (error instanceof UserError) throw error;
    throw new UserError(`Failed to append to spreadsheet: ${error.message || 'Unknown error'}`);
  }
}
});

server.addTool({
name: 'clearSpreadsheetRange',
description: 'Clears all values from a specific range in a Google Spreadsheet.',
parameters: z.object({
  spreadsheetId: z.string().describe('The ID of the Google Spreadsheet (from the URL).'),
  range: z.string().describe('A1 notation range to clear (e.g., "A1:B10" or "Sheet1!A1:B10").'),
}),
execute: async (args, { log }) => {
  const sheets = await getSheetsClient();
  log.info(`Clearing range ${args.range} in spreadsheet ${args.spreadsheetId}`);

  try {
    const response = await SheetsHelpers.clearRange(sheets, args.spreadsheetId, args.range);
    const clearedRange = response.clearedRange || args.range;

    return `Successfully cleared range ${clearedRange}.`;
  } catch (error: any) {
    log.error(`Error clearing range in spreadsheet ${args.spreadsheetId}: ${error.message || error}`);
    if (error instanceof UserError) throw error;
    throw new UserError(`Failed to clear range: ${error.message || 'Unknown error'}`);
  }
}
});

server.addTool({
name: 'getSpreadsheetInfo',
description: 'Gets detailed information about a Google Spreadsheet including all sheets/tabs.',
parameters: z.object({
  spreadsheetId: z.string().describe('The ID of the Google Spreadsheet (from the URL).'),
}),
execute: async (args, { log }) => {
  const sheets = await getSheetsClient();
  log.info(`Getting info for spreadsheet: ${args.spreadsheetId}`);

  try {
    const metadata = await SheetsHelpers.getSpreadsheetMetadata(sheets, args.spreadsheetId);

    let result = `**Spreadsheet Information:**\n\n`;
    result += `**Title:** ${metadata.properties?.title || 'Untitled'}\n`;
    result += `**ID:** ${metadata.spreadsheetId}\n`;
    result += `**URL:** https://docs.google.com/spreadsheets/d/${metadata.spreadsheetId}\n\n`;

    const sheetList = metadata.sheets || [];
    result += `**Sheets (${sheetList.length}):**\n`;
    sheetList.forEach((sheet, index) => {
      const props = sheet.properties;
      result += `${index + 1}. **${props?.title || 'Untitled'}**\n`;
      result += `   - Sheet ID: ${props?.sheetId}\n`;
      result += `   - Grid: ${props?.gridProperties?.rowCount || 0} rows × ${props?.gridProperties?.columnCount || 0} columns\n`;
      if (props?.hidden) {
        result += `   - Status: Hidden\n`;
      }
      result += `\n`;
    });

    return result;
  } catch (error: any) {
    log.error(`Error getting spreadsheet info ${args.spreadsheetId}: ${error.message || error}`);
    if (error instanceof UserError) throw error;
    throw new UserError(`Failed to get spreadsheet info: ${error.message || 'Unknown error'}`);
  }
}
});

server.addTool({
name: 'addSpreadsheetSheet',
description: 'Adds a new sheet/tab to an existing Google Spreadsheet.',
parameters: z.object({
  spreadsheetId: z.string().describe('The ID of the Google Spreadsheet (from the URL).'),
  sheetTitle: z.string().min(1).describe('Title for the new sheet/tab.'),
}),
execute: async (args, { log }) => {
  const sheets = await getSheetsClient();
  log.info(`Adding sheet "${args.sheetTitle}" to spreadsheet ${args.spreadsheetId}`);

  try {
    const response = await SheetsHelpers.addSheet(sheets, args.spreadsheetId, args.sheetTitle);
    const addedSheet = response.replies?.[0]?.addSheet?.properties;

    if (!addedSheet) {
      throw new UserError('Failed to add sheet - no sheet properties returned.');
    }

    return `Successfully added sheet "${addedSheet.title}" (Sheet ID: ${addedSheet.sheetId}) to spreadsheet.`;
  } catch (error: any) {
    log.error(`Error adding sheet to spreadsheet ${args.spreadsheetId}: ${error.message || error}`);
    if (error instanceof UserError) throw error;
    throw new UserError(`Failed to add sheet: ${error.message || 'Unknown error'}`);
  }
}
});

server.addTool({
name: 'formatSpreadsheetCells',
description: 'Formats cells in a Google Spreadsheet range (background color, text color, bold, italic, font size, alignment, wrap, number format).',
parameters: z.object({
  spreadsheetId: z.string().describe('The ID of the Google Spreadsheet.'),
  range: z.string().describe('Cell range in A1 notation (e.g., "A1:B5" or "Sheet1!A1:C3").'),
  backgroundColor: z.string().optional().describe('Background color as hex string (e.g., "#FF0000").'),
  foregroundColor: z.string().optional().describe('Text color as hex string (e.g., "#000000").'),
  bold: z.boolean().optional().describe('Whether to bold the text.'),
  italic: z.boolean().optional().describe('Whether to italicize the text.'),
  fontSize: z.number().optional().describe('Font size in points.'),
  horizontalAlignment: z.enum(['LEFT', 'CENTER', 'RIGHT']).optional().describe('Horizontal text alignment.'),
  verticalAlignment: z.enum(['TOP', 'MIDDLE', 'BOTTOM']).optional().describe('Vertical text alignment.'),
  wrapStrategy: z.enum(['OVERFLOW_CELL', 'CLIP', 'WRAP']).optional(),
  numberFormat: z.object({
    type: z.enum(['TEXT', 'NUMBER', 'PERCENT', 'CURRENCY', 'DATE', 'TIME', 'DATE_TIME', 'SCIENTIFIC']),
    pattern: z.string().optional(),
  }).optional(),
}),
execute: async (args, { log }) => {
  const sheets = await getSheetsClient();
  log.info(`Formatting cells ${args.range} in spreadsheet ${args.spreadsheetId}`);
  try {
    const format: Parameters<typeof SheetsHelpers.formatCells>[3] = {};

    if (args.backgroundColor) {
      const rgb = SheetsHelpers.hexToRgb(args.backgroundColor);
      if (!rgb) throw new UserError(`Invalid background color hex: ${args.backgroundColor}`);
      format.backgroundColor = rgb;
    }

    const textFormat: NonNullable<typeof format.textFormat> = {};
    let hasTextFormat = false;
    if (args.foregroundColor) {
      const rgb = SheetsHelpers.hexToRgb(args.foregroundColor);
      if (!rgb) throw new UserError(`Invalid foreground color hex: ${args.foregroundColor}`);
      textFormat.foregroundColor = rgb;
      hasTextFormat = true;
    }
    if (args.bold !== undefined) { textFormat.bold = args.bold; hasTextFormat = true; }
    if (args.italic !== undefined) { textFormat.italic = args.italic; hasTextFormat = true; }
    if (args.fontSize !== undefined) { textFormat.fontSize = args.fontSize; hasTextFormat = true; }
    if (hasTextFormat) format.textFormat = textFormat;

    if (args.horizontalAlignment) format.horizontalAlignment = args.horizontalAlignment;
    if (args.verticalAlignment) format.verticalAlignment = args.verticalAlignment;
    if (args.wrapStrategy) format.wrapStrategy = args.wrapStrategy;
    if (args.numberFormat) format.numberFormat = args.numberFormat;

    await SheetsHelpers.formatCells(sheets, args.spreadsheetId, args.range, format);
    return `Successfully formatted cells ${args.range}.`;
  } catch (error: any) {
    log.error(`Error formatting cells: ${error.message || error}`);
    if (error instanceof UserError) throw error;
    throw new UserError(`Failed to format cells: ${error.message || 'Unknown error'}`);
  }
}
});

server.addTool({
name: 'createSpreadsheet',
description: 'Creates a new Google Spreadsheet.',
parameters: z.object({
  title: z.string().min(1).describe('Title for the new spreadsheet.'),
  parentFolderId: z.string().optional().describe('ID of folder where spreadsheet should be created. If not provided, creates in Drive root.'),
  initialData: z.array(z.array(z.any())).optional().describe('Optional initial data to populate in the first sheet. Each inner array represents a row.'),
}),
execute: async (args, { log }) => {
  const drive = await getDriveClient();
  const sheets = await getSheetsClient();
  log.info(`Creating new spreadsheet "${args.title}"`);

  try {
    // Create the spreadsheet file in Drive
    const spreadsheetMetadata: drive_v3.Schema$File = {
      name: args.title,
      mimeType: 'application/vnd.google-apps.spreadsheet',
    };

    if (args.parentFolderId) {
      spreadsheetMetadata.parents = [args.parentFolderId];
    }

    const driveResponse = await drive.files.create({
      requestBody: spreadsheetMetadata,
      fields: 'id,name,webViewLink',
      supportsAllDrives: true,
    });

    const spreadsheetId = driveResponse.data.id;
    if (!spreadsheetId) {
      throw new UserError('Failed to create spreadsheet - no ID returned.');
    }

    let result = `Successfully created spreadsheet "${driveResponse.data.name}" (ID: ${spreadsheetId})\nView Link: ${driveResponse.data.webViewLink}`;

    // Add initial data if provided
    if (args.initialData && args.initialData.length > 0) {
      try {
        await SheetsHelpers.writeRange(
          sheets,
          spreadsheetId,
          'A1',
          args.initialData,
          'USER_ENTERED'
        );
        result += `\n\nInitial data added to the spreadsheet.`;
      } catch (contentError: any) {
        log.warn(`Spreadsheet created but failed to add initial data: ${contentError.message}`);
        result += `\n\nSpreadsheet created but failed to add initial data. You can add data manually.`;
      }
    }

    return result;
  } catch (error: any) {
    log.error(`Error creating spreadsheet: ${error.message || error}`);
    if (error.code === 404) throw new UserError("Parent folder not found. Check the folder ID.");
    if (error.code === 403) throw new UserError("Permission denied. Make sure you have write access to the destination folder.");
    throw new UserError(`Failed to create spreadsheet: ${error.message || 'Unknown error'}`);
  }
}
});

server.addTool({
name: 'listGoogleSheets',
description: 'Lists Google Spreadsheets from your Google Drive with optional filtering.',
parameters: z.object({
  maxResults: z.number().int().min(1).max(100).optional().default(20).describe('Maximum number of spreadsheets to return (1-100).'),
  query: z.string().optional().describe('Search query to filter spreadsheets by name or content.'),
  orderBy: z.enum(['name', 'modifiedTime', 'createdTime']).optional().default('modifiedTime').describe('Sort order: name A-Z, dates newest first.'),
}),
execute: async (args, { log }) => {
  const drive = await getDriveClient();
  log.info(`Listing Google Sheets. Query: ${args.query || 'none'}, Max: ${args.maxResults}, Order: ${args.orderBy}`);

  try {
    // Build the query string for Google Drive API
    let queryString = "mimeType='application/vnd.google-apps.spreadsheet' and trashed=false";
    let usesFullText = false;
    if (args.query) {
      // Use name-only search to allow sorting, fullText search doesn't support orderBy
      queryString += ` and name contains ${DriveHelpers.driveQueryQuoted(args.query)}`;
    }

    const response = await drive.files.list({
      q: queryString,
      pageSize: args.maxResults,
      orderBy: args.orderBy === 'name' ? 'name' : `${args.orderBy} desc`,
      fields: 'files(id,name,modifiedTime,createdTime,size,webViewLink,owners(displayName,emailAddress))',
      supportsAllDrives: true,
      includeItemsFromAllDrives: true,
    });

    const files = response.data.files || [];

    if (files.length === 0) {
      return "No Google Spreadsheets found matching your criteria.";
    }

    let result = `Found ${files.length} Google Spreadsheet(s):\n\n`;
    files.forEach((file, index) => {
      const modifiedDate = file.modifiedTime ? new Date(file.modifiedTime).toLocaleDateString() : 'Unknown';
      const owner = file.owners?.[0]?.displayName;
      result += `${index + 1}. **${file.name}**\n`;
      result += `   ID: ${file.id}\n`;
      result += `   Modified: ${modifiedDate}\n`;
      if (owner) {
        result += `   Owner: ${owner}\n`;
      }
      result += `   Link: ${file.webViewLink}\n\n`;
    });

    return result;
  } catch (error: any) {
    log.error(`Error listing Google Sheets: ${error.message || error}`);
    if (error.code === 403) {
      // Check if this is an actual permission error or an API limitation
      const errorReason = error.response?.data?.error?.errors?.[0]?.reason;
      if (errorReason === 'forbidden' && error.message?.includes('Sorting')) {
        throw new UserError(`API limitation: ${error.message}`);
      }
      throw new UserError("Permission denied. Make sure you have granted Google Drive access to the application.");
    }
    throw new UserError(`Failed to list spreadsheets: ${error.message || 'Unknown error'}`);
  }
}
});

server.addTool({
name: 'insertRows',
description: 'Inserts empty rows into a sheet, moving existing rows down.',
parameters: z.object({
  spreadsheetId: z.string().describe('The spreadsheet ID.'),
  sheetName: z.string().optional().describe('Defaults to the first sheet.'),
  startRow: z.number().int().min(1).describe('1-based row where the first new row goes.'),
  count: z.number().int().min(1).optional().default(1),
  inheritFromBefore: z.boolean().optional().describe('Copy formatting from the row above (default, except at row 1) or below.'),
}).refine((data) => !(data.startRow === 1 && data.inheritFromBefore === true), {
  message: 'inheritFromBefore cannot be true when startRow is 1 (there is no row above).',
  path: ['inheritFromBefore'],
}),
execute: async (args, { log }) => {
  const sheets = await getSheetsClient();
  const count = args.count ?? 1;
  log.info(`Inserting ${count} row(s) at row ${args.startRow} in ${args.spreadsheetId}`);
  try {
    const sheetId = await SheetsHelpers.resolveSheetId(sheets, args.spreadsheetId, args.sheetName);
    await SheetsHelpers.insertRows(sheets, args.spreadsheetId, sheetId, args.startRow, count, args.inheritFromBefore);
    return `Inserted ${count} row(s) at row ${args.startRow}. Rows from ${args.startRow} down moved down by ${count}.`;
  } catch (error: any) {
    log.error(`Error inserting rows: ${error.message || error}`);
    if (error instanceof UserError) throw error;
    throw new UserError(`Failed to insert rows: ${error.message || 'Unknown error'}`);
  }
}
});

server.addTool({
name: 'deleteRows',
description: 'Deletes whole rows from a sheet, moving the rows below up. Read the rows first if unsure.',
parameters: z.object({
  spreadsheetId: z.string().describe('The spreadsheet ID.'),
  sheetName: z.string().optional().describe('Defaults to the first sheet.'),
  startRow: z.number().int().min(1).describe('First row to delete (1-based).'),
  endRow: z.number().int().min(1).describe('Last row to delete (inclusive).'),
}).refine((data) => data.endRow >= data.startRow, {
  message: 'endRow must be greater than or equal to startRow.',
  path: ['endRow'],
}),
execute: async (args, { log }) => {
  const sheets = await getSheetsClient();
  log.info(`Deleting rows ${args.startRow}-${args.endRow} in ${args.spreadsheetId}`);
  try {
    const sheetId = await SheetsHelpers.resolveSheetId(sheets, args.spreadsheetId, args.sheetName);
    await SheetsHelpers.deleteRows(sheets, args.spreadsheetId, sheetId, args.startRow, args.endRow);
    const count = args.endRow - args.startRow + 1;
    return `Deleted ${count} row(s) (${args.startRow}-${args.endRow}). Rows below moved up by ${count}.`;
  } catch (error: any) {
    log.error(`Error deleting rows: ${error.message || error}`);
    if (error instanceof UserError) throw error;
    throw new UserError(`Failed to delete rows: ${error.message || 'Unknown error'}`);
  }
}
});

server.addTool({
name: 'sortRange',
description: 'Sorts rows in a spreadsheet range. Only cells in the range move, so include every column of the table and leave out the header row.',
parameters: z.object({
  spreadsheetId: z.string().describe('The spreadsheet ID.'),
  range: z.string().describe('A1 notation, e.g. "Sheet1!A2:D50".'),
  sortBy: z.array(z.object({
    column: z.string().regex(/^[A-Za-z]{1,3}$/).describe('Column letter.'),
    descending: z.boolean().optional(),
  })).min(1).describe('Later entries break ties.'),
}),
execute: async (args, { log }) => {
  const sheets = await getSheetsClient();
  log.info(`Sorting ${args.range} in ${args.spreadsheetId}`);
  try {
    await SheetsHelpers.sortRange(sheets, args.spreadsheetId, args.range, args.sortBy);
    const order = args.sortBy.map(({ column, descending }) => `${column.toUpperCase()} ${descending ? 'descending' : 'ascending'}`);
    return `Sorted ${args.range} by ${order.join(', then ')}.`;
  } catch (error: any) {
    log.error(`Error sorting range: ${error.message || error}`);
    if (error instanceof UserError) throw error;
    throw new UserError(`Failed to sort range: ${error.message || 'Unknown error'}`);
  }
}
});

server.addTool({
name: 'findReplace',
description: 'Finds and replaces text in a spreadsheet, immediately. Pass exactly one of range, sheetName or allSheets.',
parameters: z.object({
  spreadsheetId: z.string().describe('The spreadsheet ID.'),
  find: z.string().min(1),
  replacement: z.string(),
  range: z.string().optional().describe('A1 notation.'),
  sheetName: z.string().optional(),
  allSheets: z.boolean().optional(),
  matchCase: z.boolean().optional(),
  matchEntireCell: z.boolean().optional(),
  searchByRegex: z.boolean().optional(),
  includeFormulas: z.boolean().optional().describe('Also change text inside formulas.'),
}),
execute: async (args, { log }) => {
  const sheets = await getSheetsClient();
  log.info(`Find and replace in ${args.spreadsheetId}`);
  try {
    const { spreadsheetId, ...options } = args;
    const result = await SheetsHelpers.findReplace(sheets, spreadsheetId, options);
    if (!result.occurrencesChanged) return `No matches for "${args.find}". Nothing was changed.`;
    return `Replaced ${result.occurrencesChanged} occurrence(s) in ${(result.valuesChanged ?? 0) + (result.formulasChanged ?? 0)} cell(s) on ${result.sheetsChanged ?? 0} sheet(s).`;
  } catch (error: any) {
    log.error(`Error in find and replace: ${error.message || error}`);
    if (error instanceof UserError) throw error;
    throw new UserError(`Failed to find and replace: ${error.message || 'Unknown error'}`);
  }
}
});

server.addTool({
name: 'mergeCells',
description: 'Merges spreadsheet cells. Only one value survives, normally the top-left, so it refuses if others could be lost.',
parameters: z.object({
  spreadsheetId: z.string().describe('The spreadsheet ID.'),
  range: z.string().describe('A1 notation, e.g. "Sheet1!A1:D1".'),
  mergeType: z.enum(['MERGE_ALL', 'MERGE_ROWS', 'MERGE_COLUMNS']).optional().default('MERGE_ALL')
    .describe('One block, or one merge per row or column.'),
  allowDataLoss: z.boolean().optional().default(false).describe('true only if the user agrees to lose the other values.'),
}),
execute: async (args, { log }) => {
  const sheets = await getSheetsClient();
  log.info(`Merging ${args.range} in ${args.spreadsheetId}`);
  try {
    const lost = await SheetsHelpers.mergeCells(
      sheets, args.spreadsheetId, args.range, args.mergeType ?? 'MERGE_ALL', args.allowDataLoss === true
    );
    return `Merged ${args.range}.${lost.length ? ` Only one value is kept, so check the result: up to ${lost.length} cell(s) lost their contents.` : ''}`;
  } catch (error: any) {
    log.error(`Error merging cells: ${error.message || error}`);
    if (error instanceof UserError) throw error;
    throw new UserError(`Failed to merge cells: ${error.message || 'Unknown error'}`);
  }
}
});

server.addTool({
name: 'unmergeCells',
description: 'Splits all merged cells in a spreadsheet range. The range must cover each merge fully.',
parameters: z.object({
  spreadsheetId: z.string().describe('The spreadsheet ID.'),
  range: z.string().describe('A1 notation.'),
}),
execute: async (args, { log }) => {
  const sheets = await getSheetsClient();
  log.info(`Unmerging ${args.range} in ${args.spreadsheetId}`);
  try {
    await SheetsHelpers.unmergeCells(sheets, args.spreadsheetId, args.range);
    return `Unmerged any merged cells in ${args.range}.`;
  } catch (error: any) {
    log.error(`Error unmerging cells: ${error.message || error}`);
    if (error instanceof UserError) throw error;
    throw new UserError(`Failed to unmerge cells: ${error.message || 'Unknown error'}`);
  }
}
});

server.addTool({
name: 'listSheetsComments',
description: 'Lists comments in a spreadsheet. Use getComment, replyToComment, resolveComment or deleteComment with the returned IDs.',
parameters: z.object({
  spreadsheetId: z.string().describe('The spreadsheet ID.'),
  sheetName: z.string().optional(),
  range: z.string().optional().describe('Cell, range, row or column: "B3", "A1:D10", "5:5", "B:B".'),
  includeResolved: z.boolean().optional().default(false),
}),
execute: async (args, { log }) => {
  log.info(`Listing comments in spreadsheet ${args.spreadsheetId}`);
  try {
    const drive = await getDriveClient();
    const sheets = await getSheetsClient();
    return JSON.stringify(await SheetsHelpers.listSheetsComments(drive, sheets, args), null, 2);
  } catch (error: any) {
    log.error(`Error listing spreadsheet comments: ${error.message || error}`);
    if (error instanceof UserError) throw error;
    throw new UserError(`Failed to list spreadsheet comments: ${error.message || 'Unknown error'}`);
  }
}
});

server.addTool({
name: 'createSheetsComment',
description: 'Creates a Drive comment on a spreadsheet, optionally with a click-through cell link.',
parameters: z.object({
  spreadsheetId: z.string().describe('The spreadsheet ID.'),
  content: z.string().min(1).describe('Comment text.'),
  sheetName: z.string().optional().describe('Sheet name when cell/range has no prefix.'),
  cell: z.string().optional().describe('Target cell in A1 notation.'),
  range: z.string().optional().describe('Target range in A1 notation.'),
  includeCellLink: z.boolean().optional().default(true).describe('Append a click-through Sheets URL when a cell/range is given.'),
})
  .refine((data) => !(data.cell && data.range), { message: 'Provide either cell or range, not both.', path: ['range'] })
  .refine((data) => {
    if (!data.cell && !data.range) return true;
    if (data.sheetName) return true;
    return (data.cell ?? data.range ?? '').includes('!');
  }, { message: 'sheetName is required when cell or range does not include a sheet prefix.', path: ['sheetName'] }),
execute: async (args, { log }) => {
  log.info(`Creating spreadsheet comment in ${args.spreadsheetId}`);
  try {
    const drive = await getDriveClient();
    const sheets = await getSheetsClient();
    let quotedText: string | undefined;
    let locationLabel: string | undefined;
    let cellUrl: string | undefined;
    if (args.cell || args.range) {
      const value = args.cell ?? args.range ?? '';
      const bangIndex = value.lastIndexOf('!');
      const rawSheetName = bangIndex >= 0 ? value.slice(0, bangIndex).replace(/^'|'$/g, '') : args.sheetName;
      const a1Range = bangIndex >= 0 ? value.slice(bangIndex + 1) : value;
      if (!rawSheetName) {
        throw new UserError('Could not determine the target sheet name for the spreadsheet comment.');
      }
      const startCell = a1Range.split(':')[0];
      if (!startCell.trim().match(/^([A-Za-z]+)(\d+)$/)) {
        throw new UserError(`Invalid A1 cell reference: ${startCell}`);
      }
      const sheetId = await SheetsHelpers.resolveSheetId(sheets, args.spreadsheetId, rawSheetName);
      const quotedSheet = "'" + rawSheetName.replace(/'/g, "''") + "'";
      const valuesRes = await sheets.spreadsheets.values.get({
        spreadsheetId: args.spreadsheetId,
        range: `${quotedSheet}!${a1Range}`,
        valueRenderOption: 'FORMATTED_VALUE',
      });
      const values = valuesRes.data.values || [];
      const lines = values.map((row) => row.map((cell) => String(cell)).join('\t').trimEnd()).filter((line) => line.length > 0);
      quotedText = lines.length > 0 ? lines.join('\n') : undefined;
      locationLabel = `${rawSheetName}!${a1Range}`;
      cellUrl = `https://docs.google.com/spreadsheets/d/${args.spreadsheetId}/edit#gid=${sheetId}&range=${encodeURIComponent(a1Range)}`;
    }
    const content = args.includeCellLink && cellUrl ? `${args.content}\n\n→ ${locationLabel}: ${cellUrl}` : args.content;
    const response = await drive.comments.create({
      fileId: args.spreadsheetId,
      fields: 'id,quotedFileContent,createdTime',
      requestBody: {
        content,
        ...(quotedText ? { quotedFileContent: { value: quotedText, mimeType: 'text/plain' } } : {}),
      },
    });
    const linkNote =
      args.includeCellLink && cellUrl
        ? ` A click-through link to ${locationLabel} was added to the comment body so users can jump to the target cell.`
        : locationLabel
          ? ` Target location: ${locationLabel}.`
          : '';
    return (
      `Comment added successfully. Comment ID: ${response.data.id}.` +
      linkNote +
      ' Note: the Drive API cannot natively anchor spreadsheet comments to a cell in the Sheets UI; use the click-through link to navigate to the location.'
    );
  } catch (error: any) {
    log.error(`Error creating sheets comment: ${error.message || error}`);
    if (error instanceof UserError) throw error;
    const errorDetails = error.response?.data?.error?.message || error.message || 'Unknown error';
    throw new UserError(`Failed to create spreadsheet comment: ${errorDetails}`);
  }
}
});

server.addTool({
name: 'setDropdownValidation',
description: 'Adds or removes a dropdown list on a range of cells.',
parameters: z.object({
  spreadsheetId: z.string().describe('The spreadsheet ID.'),
  range: z.string().describe('A1 notation range to apply the dropdown to.'),
  values: z.array(z.string()).optional().describe('Dropdown options. Omit to remove validation.'),
  strict: z.boolean().optional().default(true).describe('If true, reject values not in the list.'),
  inputMessage: z.string().optional().describe('Help text shown when the cell is selected.'),
}),
execute: async (args, { log }) => {
  const sheets = await getSheetsClient();
  const isClearing = !args.values || args.values.length === 0;
  log.info(`${isClearing ? 'Clearing' : 'Setting'} dropdown validation on "${args.range}"`);
  try {
    await SheetsHelpers.setDropdownValidation(sheets, args.spreadsheetId, args.range, args.values, args.strict, args.inputMessage);
    if (isClearing) {
      return `Successfully removed dropdown validation from range "${args.range}".`;
    }
    return `Successfully added dropdown validation to range "${args.range}" with ${args.values!.length} options: ${args.values!.join(', ')}.`;
  } catch (error: any) {
    log.error(`Error setting dropdown validation: ${error.message || error}`);
    if (error instanceof UserError) throw error;
    throw new UserError(`Failed to set dropdown validation: ${error.message || 'Unknown error'}`);
  }
}
});

currentToolGroup = 'sheets-advanced';

server.addTool({
name: 'batchWrite',
description: 'Writes data to multiple spreadsheet ranges in one API call.',
parameters: z.object({
  spreadsheetId: z.string().describe('The spreadsheet ID.'),
  data: z.array(z.object({
    range: z.string().describe('A1 notation range (e.g., "Sheet1!A1:B2").'),
    values: z.array(z.array(z.any())).describe('2D array of values. Each inner array is a row.'),
  })).min(1).max(100).describe('Range+values pairs to write.'),
  valueInputOption: z.enum(['RAW', 'USER_ENTERED']).optional().default('USER_ENTERED').describe('RAW stores as-is; USER_ENTERED parses like typed input.'),
}),
execute: async (args, { log }) => {
  const sheets = await getSheetsClient();
  log.info(`Batch writing to ${args.data.length} range(s) in spreadsheet ${args.spreadsheetId}`);
  try {
    const response = await sheets.spreadsheets.values.batchUpdate({
      spreadsheetId: args.spreadsheetId,
      requestBody: {
        valueInputOption: args.valueInputOption,
        data: args.data.map((d) => ({ range: d.range, values: d.values })),
      },
    });
    const totalCells = response.data.totalUpdatedCells || 0;
    const totalRows = response.data.totalUpdatedRows || 0;
    const totalColumns = response.data.totalUpdatedColumns || 0;
    const totalSheets = response.data.totalUpdatedSheets || 0;
    return `Successfully batch-wrote ${totalCells} cells (${totalRows} rows, ${totalColumns} columns) across ${totalSheets} sheet(s) in ${args.data.length} range(s).`;
  } catch (error: any) {
    log.error(`Error batch writing to spreadsheet ${args.spreadsheetId}: ${error.message || error}`);
    if (error instanceof UserError) throw error;
    if (error.code === 404) throw new UserError(`Spreadsheet not found (ID: ${args.spreadsheetId}). Check the ID.`);
    if (error.code === 403) throw new UserError(`Permission denied for spreadsheet (ID: ${args.spreadsheetId}). Ensure you have write access.`);
    throw new UserError(`Failed to batch write to spreadsheet: ${error.message || 'Unknown error'}`);
  }
}
});

server.addTool({
name: 'deleteSheet',
description: 'Deletes a sheet (tab) from a spreadsheet by numeric sheet ID.',
parameters: z.object({
  spreadsheetId: z.string().describe('The spreadsheet ID.'),
  sheetId: z.number().int().describe('Numeric sheet ID to delete.'),
}),
execute: async (args, { log }) => {
  const sheets = await getSheetsClient();
  log.info(`Deleting sheet ID ${args.sheetId} from spreadsheet ${args.spreadsheetId}`);
  try {
    await sheets.spreadsheets.batchUpdate({
      spreadsheetId: args.spreadsheetId,
      requestBody: { requests: [{ deleteSheet: { sheetId: args.sheetId } }] },
    });
    return `Successfully deleted sheet (ID: ${args.sheetId}) from spreadsheet.`;
  } catch (error: any) {
    log.error(`Error deleting sheet in spreadsheet ${args.spreadsheetId}: ${error.message || error}`);
    if (error instanceof UserError) throw error;
    throw new UserError(`Failed to delete sheet: ${error.message || 'Unknown error'}`);
  }
}
});

server.addTool({
name: 'duplicateSheet',
description: 'Duplicates a sheet within a spreadsheet, copying values, formulas, and formatting.',
parameters: z.object({
  spreadsheetId: z.string().describe('The spreadsheet ID.'),
  sheetId: z.number().int().describe('Numeric sheet ID to duplicate.'),
  newSheetName: z.string().min(1).optional().describe('Name for the duplicated sheet.'),
}),
execute: async (args, { log }) => {
  const sheets = await getSheetsClient();
  log.info(`Duplicating sheet ID ${args.sheetId} in spreadsheet ${args.spreadsheetId}`);
  try {
    const response = await sheets.spreadsheets.batchUpdate({
      spreadsheetId: args.spreadsheetId,
      requestBody: { requests: [{ duplicateSheet: { sourceSheetId: args.sheetId, newSheetName: args.newSheetName } }] },
    });
    const duplicatedSheet = response.data.replies?.[0]?.duplicateSheet?.properties;
    if (!duplicatedSheet) {
      throw new UserError('Failed to duplicate sheet - no sheet properties returned.');
    }
    return `Successfully duplicated sheet as "${duplicatedSheet.title}" (Sheet ID: ${duplicatedSheet.sheetId}).`;
  } catch (error: any) {
    log.error(`Error duplicating sheet in spreadsheet ${args.spreadsheetId}: ${error.message || error}`);
    if (error instanceof UserError) throw error;
    throw new UserError(`Failed to duplicate sheet: ${error.message || 'Unknown error'}`);
  }
}
});

server.addTool({
name: 'copySheetTo',
description: 'Copies a sheet from one spreadsheet to another.',
parameters: z.object({
  sourceSpreadsheetId: z.string().describe('Source spreadsheet ID.'),
  sheetId: z.number().int().describe('Numeric sheet ID to copy.'),
  destinationSpreadsheetId: z.string().describe('Destination spreadsheet ID.'),
}),
execute: async (args, { log }) => {
  const sheets = await getSheetsClient();
  log.info(`Copying sheet ${args.sheetId} from ${args.sourceSpreadsheetId} to ${args.destinationSpreadsheetId}`);
  try {
    const response = await sheets.spreadsheets.sheets.copyTo({
      spreadsheetId: args.sourceSpreadsheetId,
      sheetId: args.sheetId,
      requestBody: { destinationSpreadsheetId: args.destinationSpreadsheetId },
    });
    const props = response.data;
    return `Successfully copied sheet to destination as "${props.title}" (Sheet ID: ${props.sheetId}).`;
  } catch (error: any) {
    log.error(`Error copying sheet: ${error.message || error}`);
    if (error instanceof UserError) throw error;
    throw new UserError(`Failed to copy sheet: ${error.message || 'Unknown error'}`);
  }
}
});

server.addTool({
name: 'renameSheet',
description: 'Renames a sheet (tab) in a spreadsheet.',
parameters: z.object({
  spreadsheetId: z.string().describe('The spreadsheet ID.'),
  sheetId: z.number().int().describe('Numeric sheet ID to rename.'),
  newName: z.string().min(1).describe('The new name for the sheet.'),
}),
execute: async (args, { log }) => {
  const sheets = await getSheetsClient();
  log.info(`Renaming sheet ID ${args.sheetId} to "${args.newName}"`);
  try {
    await sheets.spreadsheets.batchUpdate({
      spreadsheetId: args.spreadsheetId,
      requestBody: {
        requests: [{
          updateSheetProperties: {
            properties: { sheetId: args.sheetId, title: args.newName },
            fields: 'title',
          },
        }],
      },
    });
    return `Successfully renamed sheet (ID: ${args.sheetId}) to "${args.newName}".`;
  } catch (error: any) {
    log.error(`Error renaming sheet in spreadsheet ${args.spreadsheetId}: ${error.message || error}`);
    if (error instanceof UserError) throw error;
    throw new UserError(`Failed to rename sheet: ${error.message || 'Unknown error'}`);
  }
}
});

server.addTool({
name: 'copyFormatting',
description: 'Copies formatting (not values) from a source range to a destination range.',
parameters: z.object({
  spreadsheetId: z.string().describe('The spreadsheet ID.'),
  sourceSheetName: z.string().min(1).describe('Source sheet name.'),
  sourceRange: z.string().describe('Source A1 range without sheet name.'),
  destinationSheetName: z.string().min(1).describe('Destination sheet name.'),
  destinationRange: z.string().describe('Destination A1 range without sheet name.'),
}),
execute: async (args, { log }) => {
  const sheets = await getSheetsClient();
  log.info(`Copying formatting from ${args.sourceSheetName}!${args.sourceRange} to ${args.destinationSheetName}!${args.destinationRange}`);
  try {
    const sourceSheetId = await SheetsHelpers.resolveSheetId(sheets, args.spreadsheetId, args.sourceSheetName);
    const destSheetId = await SheetsHelpers.resolveSheetId(sheets, args.spreadsheetId, args.destinationSheetName);
    const sourceGridRange = SheetsHelpers.parseA1ToGridRange(args.sourceRange, sourceSheetId);
    const destGridRange = SheetsHelpers.parseA1ToGridRange(args.destinationRange, destSheetId);
    await sheets.spreadsheets.batchUpdate({
      spreadsheetId: args.spreadsheetId,
      requestBody: {
        requests: [{
          copyPaste: {
            source: sourceGridRange,
            destination: destGridRange,
            pasteType: 'PASTE_FORMAT',
          },
        }],
      },
    });
    return `Successfully copied formatting from ${args.sourceSheetName}!${args.sourceRange} to ${args.destinationSheetName}!${args.destinationRange}.`;
  } catch (error: any) {
    log.error(`Error copying formatting in spreadsheet ${args.spreadsheetId}: ${error.message || error}`);
    if (error instanceof UserError) throw error;
    throw new UserError(`Failed to copy formatting: ${error.message || 'Unknown error'}`);
  }
}
});

server.addTool({
name: 'readCellFormat',
description: 'Reads per-cell formatting for a range and returns JSON.',
parameters: z.object({
  spreadsheetId: z.string().describe('The spreadsheet ID.'),
  range: z.string().describe('A1 notation range to read formatting from.'),
}),
execute: async (args, { log }) => {
  const sheets = await getSheetsClient();
  log.info(`Reading cell format for range "${args.range}" in spreadsheet ${args.spreadsheetId}`);
  try {
    const response = await sheets.spreadsheets.get({
      spreadsheetId: args.spreadsheetId,
      ranges: [args.range],
      includeGridData: true,
      fields: 'sheets.data.rowData.values.userEnteredFormat,sheets.data.startRow,sheets.data.startColumn',
    });
    const sheetData = response.data.sheets?.[0]?.data?.[0];
    if (!sheetData?.rowData) {
      return JSON.stringify({ range: args.range, cells: [] }, null, 2);
    }
    const startRow = sheetData.startRow ?? 0;
    const startCol = sheetData.startColumn ?? 0;
    const cells: Array<{ cell: string; format: Record<string, unknown> }> = [];
    const rgbaToHex = (color: { red?: number | null; green?: number | null; blue?: number | null } | null | undefined): string | null => {
      if (!color) return null;
      const r = Math.round((color.red ?? 0) * 255);
      const g = Math.round((color.green ?? 0) * 255);
      const b = Math.round((color.blue ?? 0) * 255);
      return `#${r.toString(16).padStart(2, '0').toUpperCase()}${g.toString(16).padStart(2, '0').toUpperCase()}${b.toString(16).padStart(2, '0').toUpperCase()}`;
    };
    for (let rowIdx = 0; rowIdx < sheetData.rowData.length; rowIdx++) {
      const row = sheetData.rowData[rowIdx];
      if (!row.values) continue;
      for (let colIdx = 0; colIdx < row.values.length; colIdx++) {
        const fmt = row.values[colIdx]?.userEnteredFormat as any;
        if (!fmt) continue;
        const result: Record<string, unknown> = {};
        if (fmt.textFormat) {
          const tf: Record<string, unknown> = {};
          if (fmt.textFormat.bold) tf.bold = true;
          if (fmt.textFormat.italic) tf.italic = true;
          if (fmt.textFormat.strikethrough) tf.strikethrough = true;
          if (fmt.textFormat.underline) tf.underline = true;
          if (fmt.textFormat.fontSize != null) tf.fontSize = fmt.textFormat.fontSize;
          if (fmt.textFormat.fontFamily) tf.fontFamily = fmt.textFormat.fontFamily;
          if (fmt.textFormat.foregroundColorStyle?.rgbColor) tf.foregroundColor = rgbaToHex(fmt.textFormat.foregroundColorStyle.rgbColor);
          else if (fmt.textFormat.foregroundColor) tf.foregroundColor = rgbaToHex(fmt.textFormat.foregroundColor);
          if (Object.keys(tf).length > 0) result.textFormat = tf;
        }
        if (fmt.backgroundColorStyle?.rgbColor) result.backgroundColor = rgbaToHex(fmt.backgroundColorStyle.rgbColor);
        else if (fmt.backgroundColor) result.backgroundColor = rgbaToHex(fmt.backgroundColor);
        if (fmt.horizontalAlignment) result.horizontalAlignment = fmt.horizontalAlignment;
        if (fmt.verticalAlignment) result.verticalAlignment = fmt.verticalAlignment;
        if (fmt.numberFormat) result.numberFormat = { type: fmt.numberFormat.type, pattern: fmt.numberFormat.pattern };
        if (fmt.wrapStrategy) result.wrapStrategy = fmt.wrapStrategy;
        if (Object.keys(result).length > 0) {
          cells.push({ cell: SheetsHelpers.rowColToA1(startRow + rowIdx, startCol + colIdx), format: result });
        }
      }
    }
    return JSON.stringify({ range: args.range, cells }, null, 2);
  } catch (error: any) {
    log.error(`Error reading cell format for spreadsheet ${args.spreadsheetId}: ${error.message || error}`);
    if (error instanceof UserError) throw error;
    throw new UserError(`Failed to read cell format: ${error.message || 'Unknown error'}`);
  }
}
});

server.addTool({
name: 'setCellBorders',
description: 'Sets top/bottom/left/right/inner borders on a cell range.',
parameters: z.object({
  spreadsheetId: z.string().describe('The spreadsheet ID.'),
  range: z.string().describe('A1 notation range.'),
  top: z.object({ style: z.enum(['SOLID', 'SOLID_MEDIUM', 'SOLID_THICK', 'DOTTED', 'DASHED', 'DOUBLE', 'NONE']), color: z.string().optional() }).optional(),
  bottom: z.object({ style: z.enum(['SOLID', 'SOLID_MEDIUM', 'SOLID_THICK', 'DOTTED', 'DASHED', 'DOUBLE', 'NONE']), color: z.string().optional() }).optional(),
  left: z.object({ style: z.enum(['SOLID', 'SOLID_MEDIUM', 'SOLID_THICK', 'DOTTED', 'DASHED', 'DOUBLE', 'NONE']), color: z.string().optional() }).optional(),
  right: z.object({ style: z.enum(['SOLID', 'SOLID_MEDIUM', 'SOLID_THICK', 'DOTTED', 'DASHED', 'DOUBLE', 'NONE']), color: z.string().optional() }).optional(),
  innerHorizontal: z.object({ style: z.enum(['SOLID', 'SOLID_MEDIUM', 'SOLID_THICK', 'DOTTED', 'DASHED', 'DOUBLE', 'NONE']), color: z.string().optional() }).optional(),
  innerVertical: z.object({ style: z.enum(['SOLID', 'SOLID_MEDIUM', 'SOLID_THICK', 'DOTTED', 'DASHED', 'DOUBLE', 'NONE']), color: z.string().optional() }).optional(),
}).refine(
  (d) => d.top !== undefined || d.bottom !== undefined || d.left !== undefined || d.right !== undefined || d.innerHorizontal !== undefined || d.innerVertical !== undefined,
  { message: 'At least one border side must be specified.' }
),
execute: async (args, { log }) => {
  const sheets = await getSheetsClient();
  log.info(`Setting borders on range "${args.range}" in spreadsheet ${args.spreadsheetId}`);
  try {
    const { sheetName, a1Range } = SheetsHelpers.parseRange(args.range);
    const sheetId = await SheetsHelpers.resolveSheetId(sheets, args.spreadsheetId, sheetName);
    const gridRange = SheetsHelpers.parseA1ToGridRange(a1Range, sheetId);
    const buildBorder = (b: { style: string; color?: string } | undefined) => {
      if (!b) return undefined;
      const border: sheets_v4.Schema$Border = { style: b.style };
      if (b.color) {
        const rgb = SheetsHelpers.hexToRgb(b.color);
        if (!rgb) throw new UserError(`Invalid border color: "${b.color}".`);
        border.colorStyle = { rgbColor: rgb };
      }
      return border;
    };
    const borders: Record<string, unknown> = {};
    if (args.top !== undefined) borders.top = buildBorder(args.top);
    if (args.bottom !== undefined) borders.bottom = buildBorder(args.bottom);
    if (args.left !== undefined) borders.left = buildBorder(args.left);
    if (args.right !== undefined) borders.right = buildBorder(args.right);
    if (args.innerHorizontal !== undefined) borders.innerHorizontal = buildBorder(args.innerHorizontal);
    if (args.innerVertical !== undefined) borders.innerVertical = buildBorder(args.innerVertical);
    await sheets.spreadsheets.batchUpdate({
      spreadsheetId: args.spreadsheetId,
      requestBody: { requests: [{ updateBorders: { range: gridRange, ...borders } }] },
    });
    return `Successfully set borders on range "${args.range}".`;
  } catch (error: any) {
    log.error(`Error setting borders: ${error.message || error}`);
    if (error instanceof UserError) throw error;
    throw new UserError(`Failed to set borders: ${error.message || 'Unknown error'}`);
  }
}
});

server.addTool({
name: 'freezeRowsAndColumns',
description: 'Pins rows and/or columns so they stay visible when scrolling.',
parameters: z.object({
  spreadsheetId: z.string().describe('The spreadsheet ID.'),
  sheetName: z.string().optional().describe('Sheet name. Defaults to the first sheet.'),
  frozenRows: z.number().int().min(0).optional().describe('Rows to freeze from the top. 0 unfreezes.'),
  frozenColumns: z.number().int().min(0).optional().describe('Columns to freeze from the left. 0 unfreezes.'),
}).refine((data) => data.frozenRows !== undefined || data.frozenColumns !== undefined, {
  message: 'At least one of frozenRows or frozenColumns must be provided.',
}),
execute: async (args, { log }) => {
  const sheets = await getSheetsClient();
  log.info(`Freezing rows/columns in spreadsheet ${args.spreadsheetId}`);
  try {
    await SheetsHelpers.freezeRowsAndColumns(sheets, args.spreadsheetId, args.sheetName, args.frozenRows, args.frozenColumns);
    const parts: string[] = [];
    if (args.frozenRows !== undefined) {
      parts.push(args.frozenRows === 0 ? 'unfroze rows' : `froze top ${args.frozenRows} row(s)`);
    }
    if (args.frozenColumns !== undefined) {
      parts.push(args.frozenColumns === 0 ? 'unfroze columns' : `froze left ${args.frozenColumns} column(s)`);
    }
    return `Successfully ${parts.join(' and ')}.`;
  } catch (error: any) {
    log.error(`Error freezing rows/columns: ${error.message || error}`);
    if (error instanceof UserError) throw error;
    throw new UserError(`Failed to freeze rows/columns: ${error.message || 'Unknown error'}`);
  }
}
});

server.addTool({
name: 'setColumnWidths',
description: 'Sets pixel widths for one or more columns or column ranges.',
parameters: z.object({
  spreadsheetId: z.string().describe('The spreadsheet ID.'),
  sheetName: z.string().optional().describe('Sheet name. Defaults to the first sheet.'),
  columnWidths: z.array(z.object({
    column: z.string().describe('Column or range in A1 letters (e.g., "A", "B:D").'),
    width: z.number().int().min(0).describe('Width in pixels. 0 hides the column.'),
  })).min(1).describe('Column width specifications.'),
}),
execute: async (args, { log }) => {
  const sheets = await getSheetsClient();
  log.info(`Setting column widths in spreadsheet ${args.spreadsheetId}`);
  try {
    await SheetsHelpers.setColumnWidths(sheets, args.spreadsheetId, args.sheetName, args.columnWidths);
    const summary = args.columnWidths.map((cw) => `${cw.column}=${cw.width}px`).join(', ');
    return `Successfully set column widths: ${summary}.`;
  } catch (error: any) {
    log.error(`Error setting column widths: ${error.message || error}`);
    if (error instanceof UserError) throw error;
    throw new UserError(`Failed to set column widths: ${error.message || 'Unknown error'}`);
  }
}
});

server.addTool({
name: 'setRowHeights',
description: 'Sets a fixed pixel height for a range of rows.',
parameters: z.object({
  spreadsheetId: z.string().describe('The spreadsheet ID.'),
  sheetName: z.string().optional().describe('Sheet name. Defaults to the first sheet.'),
  startRow: z.number().int().min(1).describe('1-based start row (inclusive).'),
  endRow: z.number().int().min(1).describe('1-based end row (inclusive).'),
  pixelSize: z.number().int().min(2).describe('Height in pixels.'),
}).refine((d) => d.endRow >= d.startRow, { message: 'endRow must be greater than or equal to startRow.' }),
execute: async (args, { log }) => {
  const sheets = await getSheetsClient();
  log.info(`Setting row heights in spreadsheet ${args.spreadsheetId}`);
  try {
    const sheetId = await SheetsHelpers.resolveSheetId(sheets, args.spreadsheetId, args.sheetName);
    await sheets.spreadsheets.batchUpdate({
      spreadsheetId: args.spreadsheetId,
      requestBody: {
        requests: [{
          updateDimensionProperties: {
            range: { sheetId, dimension: 'ROWS', startIndex: args.startRow - 1, endIndex: args.endRow },
            properties: { pixelSize: args.pixelSize },
            fields: 'pixelSize',
          },
        }],
      },
    });
    return `Successfully set rows ${args.startRow}–${args.endRow} to ${args.pixelSize}px height.`;
  } catch (error: any) {
    log.error(`Error setting row heights: ${error.message || error}`);
    if (error instanceof UserError) throw error;
    throw new UserError(`Failed to set row heights: ${error.message || 'Unknown error'}`);
  }
}
});

server.addTool({
name: 'autoResizeColumns',
description: 'Auto-resizes columns to fit their content.',
parameters: z.object({
  spreadsheetId: z.string().describe('The spreadsheet ID.'),
  sheetName: z.string().optional().describe('Sheet name. Defaults to the first sheet.'),
  columns: z.string().optional().describe('Column range such as "A:S". Omit to resize all columns.'),
}),
execute: async (args, { log }) => {
  const sheets = await getSheetsClient();
  log.info(`Auto-resizing columns in spreadsheet ${args.spreadsheetId}`);
  try {
    const sheetId = await SheetsHelpers.resolveSheetId(sheets, args.spreadsheetId, args.sheetName);
    const dimensionRange: sheets_v4.Schema$DimensionRange = { sheetId, dimension: 'COLUMNS' };
    if (args.columns) {
      const colonIdx = args.columns.indexOf(':');
      if (colonIdx !== -1) {
        dimensionRange.startIndex = SheetsHelpers.colLettersToIndex(args.columns.slice(0, colonIdx).trim());
        dimensionRange.endIndex = SheetsHelpers.colLettersToIndex(args.columns.slice(colonIdx + 1).trim()) + 1;
      } else {
        const idx = SheetsHelpers.colLettersToIndex(args.columns.trim());
        dimensionRange.startIndex = idx;
        dimensionRange.endIndex = idx + 1;
      }
    }
    await sheets.spreadsheets.batchUpdate({
      spreadsheetId: args.spreadsheetId,
      requestBody: { requests: [{ autoResizeDimensions: { dimensions: dimensionRange } }] },
    });
    const rangeDesc = args.columns ? `columns ${args.columns}` : 'all columns';
    return `Successfully auto-resized ${rangeDesc} to fit content.`;
  } catch (error: any) {
    log.error(`Error auto-resizing columns: ${error.message || error}`);
    if (error instanceof UserError) throw error;
    throw new UserError(`Failed to auto-resize columns: ${error.message || 'Unknown error'}`);
  }
}
});

server.addTool({
name: 'autoResizeRows',
description: 'Auto-resizes rows to fit their content.',
parameters: z.object({
  spreadsheetId: z.string().describe('The spreadsheet ID.'),
  sheetName: z.string().optional().describe('Sheet name. Defaults to the first sheet.'),
  startRow: z.number().int().min(1).optional().describe('1-based start row. Omit to start from row 1.'),
  endRow: z.number().int().min(1).optional().describe('1-based end row. Omit to resize to the last row.'),
}).refine((d) => d.startRow === undefined || d.endRow === undefined || d.endRow >= d.startRow, {
  message: 'endRow must be greater than or equal to startRow.',
}),
execute: async (args, { log }) => {
  const sheets = await getSheetsClient();
  log.info(`Auto-resizing rows in spreadsheet ${args.spreadsheetId}`);
  try {
    const sheetId = await SheetsHelpers.resolveSheetId(sheets, args.spreadsheetId, args.sheetName);
    const dimensionRange: sheets_v4.Schema$DimensionRange = { sheetId, dimension: 'ROWS' };
    if (args.startRow !== undefined) dimensionRange.startIndex = args.startRow - 1;
    if (args.endRow !== undefined) dimensionRange.endIndex = args.endRow;
    await sheets.spreadsheets.batchUpdate({
      spreadsheetId: args.spreadsheetId,
      requestBody: { requests: [{ autoResizeDimensions: { dimensions: dimensionRange } }] },
    });
    const rangeDesc = args.startRow !== undefined ? `rows ${args.startRow}–${args.endRow ?? 'end'}` : 'all rows';
    return `Successfully auto-resized ${rangeDesc} to fit content.`;
  } catch (error: any) {
    log.error(`Error auto-resizing rows: ${error.message || error}`);
    if (error instanceof UserError) throw error;
    throw new UserError(`Failed to auto-resize rows: ${error.message || 'Unknown error'}`);
  }
}
});

server.addTool({
name: 'protectRange',
description: 'Locks a range or entire sheet to prevent accidental edits.',
parameters: z.object({
  spreadsheetId: z.string().describe('The spreadsheet ID.'),
  sheetName: z.string().optional().describe('Sheet name. Defaults to the first sheet.'),
  range: z.string().optional().describe('A1 range to protect. Omit to protect the entire sheet.'),
  description: z.string().optional().describe('Human-readable protection description.'),
  warningOnly: z.boolean().optional().describe('If true, warn on edit instead of blocking.'),
}),
execute: async (args, { log }) => {
  const sheets = await getSheetsClient();
  log.info(`Protecting range in spreadsheet ${args.spreadsheetId}`);
  try {
    const sheetId = await SheetsHelpers.resolveSheetId(sheets, args.spreadsheetId, args.sheetName);
    const protectedRange: sheets_v4.Schema$ProtectedRange = {
      description: args.description ?? '',
      warningOnly: args.warningOnly ?? false,
      range: args.range ? SheetsHelpers.parseA1ToGridRange(args.range, sheetId) : { sheetId },
    };
    const response = await sheets.spreadsheets.batchUpdate({
      spreadsheetId: args.spreadsheetId,
      requestBody: { requests: [{ addProtectedRange: { protectedRange } }] },
    });
    const result = response.data.replies?.[0]?.addProtectedRange?.protectedRange;
    const target = args.range ? `range "${args.range}"` : 'entire sheet';
    const mode = args.warningOnly ? 'warning-only' : 'fully locked';
    return `Successfully protected ${target} (Protection ID: ${result?.protectedRangeId}, mode: ${mode}).`;
  } catch (error: any) {
    log.error(`Error protecting range: ${error.message || error}`);
    if (error instanceof UserError) throw error;
    throw new UserError(`Failed to protect range: ${error.message || 'Unknown error'}`);
  }
}
});

const SHEETS_ONE_VALUE_CONDITIONS = [
  'NUMBER_GREATER', 'NUMBER_GREATER_THAN_EQ', 'NUMBER_LESS', 'NUMBER_LESS_THAN_EQ',
  'NUMBER_EQ', 'NUMBER_NOT_EQ', 'CUSTOM_FORMULA',
] as const;
const SHEETS_TWO_VALUE_CONDITIONS = ['NUMBER_BETWEEN', 'NUMBER_NOT_BETWEEN'] as const;
const SHEETS_NO_VALUE_CONDITIONS = ['BLANK', 'NOT_BLANK'] as const;
const SHEETS_ALL_CONDITION_TYPES = [
  ...SHEETS_ONE_VALUE_CONDITIONS, ...SHEETS_TWO_VALUE_CONDITIONS, ...SHEETS_NO_VALUE_CONDITIONS,
] as const;

server.addTool({
name: 'addConditionalFormatting',
description: 'Adds a boolean conditional formatting rule to one or more ranges.',
parameters: z.object({
  spreadsheetId: z.string().describe('The spreadsheet ID.'),
  sheetName: z.string().optional().describe('Sheet name. Defaults to the first sheet.'),
  ranges: z.array(z.string()).min(1).describe('A1 ranges the rule applies to.'),
  conditionType: z.enum(SHEETS_ALL_CONDITION_TYPES).describe('Condition type.'),
  conditionValues: z.array(z.string()).optional().describe('Condition values. Count depends on conditionType.'),
  backgroundColor: z.string().optional().describe('Background hex color.'),
  bold: z.boolean().optional(),
  italic: z.boolean().optional(),
  strikethrough: z.boolean().optional(),
  underline: z.boolean().optional(),
  foregroundColor: z.string().optional().describe('Text hex color.'),
  fontSize: z.number().min(1).optional(),
})
  .refine((data) =>
    data.backgroundColor !== undefined || data.bold !== undefined || data.italic !== undefined ||
    data.strikethrough !== undefined || data.underline !== undefined ||
    data.foregroundColor !== undefined || data.fontSize !== undefined,
  { message: 'At least one formatting option must be provided.' })
  .refine((data) => {
    const values = data.conditionValues ?? [];
    if ((SHEETS_NO_VALUE_CONDITIONS as readonly string[]).includes(data.conditionType)) return values.length === 0;
    if ((SHEETS_TWO_VALUE_CONDITIONS as readonly string[]).includes(data.conditionType)) return values.length === 2;
    return values.length === 1;
  }, { message: 'conditionValues count must match conditionType (0 for BLANK/NOT_BLANK, 2 for BETWEEN, 1 otherwise).' }),
execute: async (args, { log }) => {
  const sheets = await getSheetsClient();
  log.info(`Adding conditional format rule to spreadsheet ${args.spreadsheetId}`);
  try {
    const sheetId = await SheetsHelpers.resolveSheetId(sheets, args.spreadsheetId, args.sheetName);
    const gridRanges = args.ranges.map((r) => {
      const { a1Range } = SheetsHelpers.parseRange(r);
      return SheetsHelpers.parseA1ToGridRange(a1Range, sheetId);
    });
    const conditionValues = (args.conditionValues ?? []).map((v) => ({ userEnteredValue: v }));
    const format: Record<string, unknown> = {};
    if (args.backgroundColor) {
      const rgb = SheetsHelpers.hexToRgb(args.backgroundColor);
      if (!rgb) throw new UserError(`Invalid background color: "${args.backgroundColor}".`);
      format.backgroundColor = rgb;
    }
    const hasTextFormat =
      args.bold !== undefined || args.italic !== undefined || args.strikethrough !== undefined ||
      args.underline !== undefined || args.fontSize !== undefined || args.foregroundColor !== undefined;
    if (hasTextFormat) {
      const textFormat: Record<string, unknown> = {};
      if (args.bold !== undefined) textFormat.bold = args.bold;
      if (args.italic !== undefined) textFormat.italic = args.italic;
      if (args.strikethrough !== undefined) textFormat.strikethrough = args.strikethrough;
      if (args.underline !== undefined) textFormat.underline = args.underline;
      if (args.fontSize !== undefined) textFormat.fontSize = args.fontSize;
      if (args.foregroundColor) {
        const rgb = SheetsHelpers.hexToRgb(args.foregroundColor);
        if (!rgb) throw new UserError(`Invalid foreground color: "${args.foregroundColor}".`);
        textFormat.foregroundColor = rgb;
      }
      format.textFormat = textFormat;
    }
    await SheetsHelpers.addConditionalFormatRule(
      sheets, args.spreadsheetId, gridRanges, args.conditionType, conditionValues, format
    );
    return `Successfully added conditional formatting rule to ${args.ranges.join(', ')}.`;
  } catch (error: any) {
    log.error(`Error adding conditional format rule: ${error.message || error}`);
    if (error instanceof UserError) throw error;
    throw new UserError(`Failed to add conditional formatting: ${error.message || 'Unknown error'}`);
  }
}
});

server.addTool({
name: 'getConditionalFormatting',
description: 'Lists conditional formatting rules for a sheet as JSON.',
parameters: z.object({
  spreadsheetId: z.string().describe('The spreadsheet ID.'),
  sheetName: z.string().optional().describe('Sheet name. Defaults to the first sheet.'),
}),
execute: async (args, { log }) => {
  const sheets = await getSheetsClient();
  log.info(`Getting conditional formatting rules for spreadsheet ${args.spreadsheetId}`);
  try {
    const sheetId = await SheetsHelpers.resolveSheetId(sheets, args.spreadsheetId, args.sheetName);
    const response = await sheets.spreadsheets.get({
      spreadsheetId: args.spreadsheetId,
      fields: 'sheets(properties(sheetId,title),conditionalFormats)',
    });
    const sheet = response.data.sheets?.find((s) => s.properties?.sheetId === sheetId);
    const rules = sheet?.conditionalFormats ?? [];
    const colIndexToLetters = (index: number): string => {
      let s = '';
      let i = index;
      do {
        s = String.fromCharCode(65 + (i % 26)) + s;
        i = Math.floor(i / 26) - 1;
      } while (i >= 0);
      return s;
    };
    const rgbToHex = (rgb: { red?: number; green?: number; blue?: number } | null | undefined): string => {
      if (!rgb) return '#000000';
      const r = Math.round((rgb.red ?? 0) * 255);
      const g = Math.round((rgb.green ?? 0) * 255);
      const b = Math.round((rgb.blue ?? 0) * 255);
      return `#${r.toString(16).padStart(2, '0')}${g.toString(16).padStart(2, '0')}${b.toString(16).padStart(2, '0')}`.toUpperCase();
    };
    const ruleSummaries = rules.map((rule, idx) => {
      const condition = rule.booleanRule?.condition;
      const gradient = rule.gradientRule;
      const fmt = rule.booleanRule?.format ?? {};
      const ranges = (rule.ranges ?? []).map((r) => {
        const startCol = r.startColumnIndex != null ? colIndexToLetters(r.startColumnIndex) : '';
        const endCol = r.endColumnIndex != null ? colIndexToLetters(r.endColumnIndex - 1) : '';
        const startRow = r.startRowIndex != null ? r.startRowIndex + 1 : '';
        const endRow = r.endRowIndex != null ? r.endRowIndex : '';
        return `${startCol}${startRow}:${endCol}${endRow}`;
      });
      const bg = fmt.backgroundColor;
      const fg = fmt.textFormat?.foregroundColor;
      return {
        index: idx,
        kind: gradient ? 'GRADIENT' : 'BOOLEAN',
        ranges,
        conditionType: condition?.type ?? (gradient ? 'GRADIENT' : null),
        conditionValues: (condition?.values ?? []).map((v) => v.userEnteredValue).filter((v): v is string => typeof v === 'string'),
        backgroundColor: bg ? rgbToHex({ red: bg.red ?? 0, green: bg.green ?? 0, blue: bg.blue ?? 0 }) : null,
        textColor: fg ? rgbToHex({ red: fg.red ?? 0, green: fg.green ?? 0, blue: fg.blue ?? 0 }) : null,
        bold: fmt.textFormat?.bold ?? false,
        italic: fmt.textFormat?.italic ?? false,
      };
    });
    return JSON.stringify({
      spreadsheetId: args.spreadsheetId,
      sheetName: sheet?.properties?.title ?? null,
      count: ruleSummaries.length,
      rules: ruleSummaries,
    }, null, 2);
  } catch (error: any) {
    log.error(`Error getting conditional formatting: ${error.message || error}`);
    if (error instanceof UserError) throw error;
    throw new UserError(`Failed to get conditional formatting: ${error.message || 'Unknown error'}`);
  }
}
});

server.addTool({
name: 'deleteConditionalFormatting',
description: 'Deletes conditional formatting rules by 0-based index.',
parameters: z.object({
  spreadsheetId: z.string().describe('The spreadsheet ID.'),
  sheetName: z.string().optional().describe('Sheet name. Defaults to the first sheet.'),
  ruleIndices: z.array(z.number().int().min(0)).min(1).describe('0-based rule indices to delete.'),
}),
execute: async (args, { log }) => {
  const sheets = await getSheetsClient();
  log.info(`Deleting conditional formatting rules from spreadsheet ${args.spreadsheetId}`);
  try {
    const sheetId = await SheetsHelpers.resolveSheetId(sheets, args.spreadsheetId, args.sheetName);
    const indices = [...args.ruleIndices].sort((a, b) => b - a);
    const requests = indices.map((index) => ({ deleteConditionalFormatRule: { sheetId, index } }));
    await sheets.spreadsheets.batchUpdate({
      spreadsheetId: args.spreadsheetId,
      requestBody: { requests },
    });
    return `Successfully deleted ${indices.length} conditional formatting rule(s) at indices: ${args.ruleIndices.join(', ')}.`;
  } catch (error: any) {
    log.error(`Error deleting conditional formatting: ${error.message || error}`);
    if (error instanceof UserError) throw error;
    throw new UserError(`Failed to delete conditional formatting: ${error.message || 'Unknown error'}`);
  }
}
});

server.addTool({
name: 'groupRows',
description: 'Creates collapsible row groups from 1-based inclusive ranges.',
parameters: z.object({
  spreadsheetId: z.string().describe('The spreadsheet ID.'),
  sheetName: z.string().optional().describe('Sheet name. Defaults to the first sheet.'),
  groups: z.array(z.object({
    startRowIndex: z.number().int().min(1).describe('1-based first row in the group (inclusive).'),
    endRowIndex: z.number().int().describe('1-based last row in the group (inclusive).'),
  })).min(1).describe('Row ranges to group.'),
}),
execute: async (args, { log }) => {
  const sheets = await getSheetsClient();
  log.info(`Grouping rows in spreadsheet ${args.spreadsheetId}`);
  try {
    for (const group of args.groups) {
      if (group.startRowIndex < 1) {
        throw new UserError(`startRowIndex must be >= 1, got ${group.startRowIndex}.`);
      }
      if (group.endRowIndex < group.startRowIndex) {
        throw new UserError(
          `endRowIndex ${group.endRowIndex} must be >= startRowIndex ${group.startRowIndex}.`
        );
      }
    }
    const sheetId = await SheetsHelpers.resolveSheetId(sheets, args.spreadsheetId, args.sheetName);
    const requests = args.groups.map(({ startRowIndex, endRowIndex }) => ({
      addDimensionGroup: {
        range: { sheetId, dimension: 'ROWS', startIndex: startRowIndex - 1, endIndex: endRowIndex },
      },
    }));
    await sheets.spreadsheets.batchUpdate({
      spreadsheetId: args.spreadsheetId,
      requestBody: { requests },
    });
    return `Successfully created ${args.groups.length} row group(s).`;
  } catch (error: any) {
    log.error(`Error grouping rows: ${error.message || error}`);
    if (error instanceof UserError) throw error;
    throw new UserError(`Failed to group rows: ${error.message || 'Unknown error'}`);
  }
}
});

server.addTool({
name: 'ungroupAllRows',
description: 'Removes all row groupings from a sheet.',
parameters: z.object({
  spreadsheetId: z.string().describe('The spreadsheet ID.'),
  sheetName: z.string().optional().describe('Sheet name. Defaults to the first sheet.'),
  totalRows: z.number().int().optional().default(500).describe('Rows to clear groups from (default 500).'),
}),
execute: async (args, { log }) => {
  const sheets = await getSheetsClient();
  log.info(`Removing all row groups from spreadsheet ${args.spreadsheetId}`);
  try {
    const sheetId = await SheetsHelpers.resolveSheetId(sheets, args.spreadsheetId, args.sheetName);
    const totalRows = args.totalRows ?? 500;
    const request = {
      deleteDimensionGroup: {
        range: { sheetId, dimension: 'ROWS', startIndex: 0, endIndex: totalRows },
      },
    };
    let removed = 0;
    while (true) {
      try {
        await sheets.spreadsheets.batchUpdate({
          spreadsheetId: args.spreadsheetId,
          requestBody: { requests: [request] },
        });
        removed++;
      } catch (err: any) {
        if (err.code === 400) break;
        throw err;
      }
    }
    return `Successfully removed all row groups (${removed} level(s) cleared).`;
  } catch (error: any) {
    log.error(`Error removing row groups: ${error.message || error}`);
    if (error instanceof UserError) throw error;
    throw new UserError(`Failed to remove row groups: ${error.message || 'Unknown error'}`);
  }
}
});

server.addTool({
name: 'insertChart',
description: 'Inserts a bar, column, line, area, scatter, pie, donut, or treemap chart.',
parameters: z.object({
  spreadsheetId: z.string().describe('The spreadsheet ID.'),
  sheetName: z.string().optional().describe('Sheet containing the data.'),
  chartType: z.enum(['BAR', 'COLUMN', 'LINE', 'AREA', 'SCATTER', 'PIE', 'DONUT', 'TREEMAP']).describe('Chart type.'),
  stackedType: z.enum(['NOT_STACKED', 'STACKED', 'PERCENT_STACKED']).default('NOT_STACKED').describe('Stacking for bar/column/area charts.'),
  title: z.string().optional().describe('Chart title.'),
  dataRange: z.string().describe('A1 data range, including header row if present.'),
  headerRow: z.boolean().default(true).describe('Whether the first row is a header.'),
  labelColumnIndex: z.number().int().min(1).optional().describe('1-based label column for pie/donut/treemap.'),
  parentColumnIndex: z.number().int().min(1).optional().describe('1-based parent column for treemap.'),
  valueColumnIndex: z.number().int().min(1).optional().describe('1-based value column for pie/donut/treemap.'),
  anchorRow: z.number().int().min(0).default(0).describe('0-based anchor row.'),
  anchorColumn: z.number().int().min(0).default(6).describe('0-based anchor column.'),
  offsetXPixels: z.number().int().default(0),
  offsetYPixels: z.number().int().default(0),
  widthPixels: z.number().int().default(600),
  heightPixels: z.number().int().default(400),
}),
execute: async (args, { log }) => {
  const sheets = await getSheetsClient();
  log.info(`Inserting ${args.chartType} chart into spreadsheet ${args.spreadsheetId}`);
  try {
    const { sheetName: dataSheetName, a1Range } = SheetsHelpers.parseRange(args.dataRange);
    if (dataSheetName && args.sheetName && dataSheetName !== args.sheetName) {
      throw new UserError(
        `dataRange sheet "${dataSheetName}" does not match sheetName "${args.sheetName}".`
      );
    }
    const sheetId = await SheetsHelpers.resolveSheetId(
      sheets,
      args.spreadsheetId,
      dataSheetName || args.sheetName
    );
    const gridRange = SheetsHelpers.parseA1ToGridRange(a1Range, sheetId);
    const startRow = gridRange.startRowIndex ?? 0;
    const endRow = gridRange.endRowIndex ?? startRow + 1;
    const startCol = gridRange.startColumnIndex ?? 0;
    const endCol = gridRange.endColumnIndex ?? startCol + 1;
    const dataStartRow = args.headerRow ? startRow + 1 : startRow;
    const labelCol = startCol + (args.labelColumnIndex ? args.labelColumnIndex - 1 : 0);
    const valueCol = startCol + (args.valueColumnIndex ? args.valueColumnIndex - 1 : 1);
    const parentCol = startCol + (args.parentColumnIndex ? args.parentColumnIndex - 1 : 0);
    const makeSourceRange = (colStart: number, colEnd: number, rowStart = dataStartRow) => ({
      sources: [{ sheetId, startRowIndex: rowStart, endRowIndex: endRow, startColumnIndex: colStart, endColumnIndex: colEnd }],
    });
    let chartSpec: Record<string, unknown> = {};
    if (args.chartType === 'PIE' || args.chartType === 'DONUT') {
      chartSpec.pieChart = {
        legendPosition: 'LABELED_LEGEND',
        pieHole: args.chartType === 'DONUT' ? 0.5 : 0,
        domain: { data: { sourceRange: makeSourceRange(labelCol, labelCol + 1) } },
        series: { data: { sourceRange: makeSourceRange(valueCol, valueCol + 1) } },
      };
    } else if (args.chartType === 'TREEMAP') {
      chartSpec.treemapChart = {
        labels: { sourceRange: makeSourceRange(labelCol, labelCol + 1) },
        parentLabels: { sourceRange: makeSourceRange(parentCol, parentCol + 1) },
        sizeData: { sourceRange: makeSourceRange(valueCol, valueCol + 1) },
        colorData: { sourceRange: makeSourceRange(valueCol, valueCol + 1) },
      };
    } else {
      const seriesCount = endCol - startCol - 1;
      if (seriesCount < 1) {
        throw new UserError('Chart data range must include a domain column and at least one series column.');
      }
      const series = Array.from({ length: seriesCount }, (_, i) => ({
        series: {
          sourceRange: {
            sources: [{
              sheetId,
              startRowIndex: startRow,
              endRowIndex: endRow,
              startColumnIndex: startCol + 1 + i,
              endColumnIndex: startCol + 2 + i,
            }],
          },
        },
        targetAxis: 'LEFT_AXIS',
      }));
      chartSpec.basicChart = {
        chartType: args.chartType,
        stackedType: args.stackedType,
        legendPosition: 'BOTTOM_LEGEND',
        axis: [{ position: 'BOTTOM_AXIS', title: '' }, { position: 'LEFT_AXIS', title: '' }],
        domains: [{
          domain: {
            sourceRange: {
              sources: [{
                sheetId,
                startRowIndex: startRow,
                endRowIndex: endRow,
                startColumnIndex: startCol,
                endColumnIndex: startCol + 1,
              }],
            },
          },
          reversed: false,
        }],
        series,
        headerCount: args.headerRow ? 1 : 0,
      };
    }
    if (args.title) chartSpec.title = args.title;
    const response = await sheets.spreadsheets.batchUpdate({
      spreadsheetId: args.spreadsheetId,
      requestBody: {
        requests: [{
          addChart: {
            chart: {
              spec: chartSpec,
              position: {
                overlayPosition: {
                  anchorCell: { sheetId, rowIndex: args.anchorRow, columnIndex: args.anchorColumn },
                  offsetXPixels: args.offsetXPixels,
                  offsetYPixels: args.offsetYPixels,
                  widthPixels: args.widthPixels,
                  heightPixels: args.heightPixels,
                },
              },
            },
          },
        }],
      },
    });
    const chartId = response.data.replies?.[0]?.addChart?.chart?.chartId;
    return `Chart created successfully${chartId ? ` (Chart ID: ${chartId})` : ''}.`;
  } catch (error: any) {
    log.error(`Error inserting chart: ${error.message || error}`);
    if (error instanceof UserError) throw error;
    throw new UserError(`Failed to insert chart: ${error.message || 'Unknown error'}`);
  }
}
});

server.addTool({
name: 'deleteChart',
description: 'Deletes a chart from a spreadsheet by chart ID.',
parameters: z.object({
  spreadsheetId: z.string().describe('The spreadsheet ID.'),
  chartId: z.number().int().describe('Numeric chart ID to delete.'),
}),
execute: async (args, { log }) => {
  const sheets = await getSheetsClient();
  log.info(`Deleting chart ${args.chartId} from spreadsheet ${args.spreadsheetId}`);
  try {
    await sheets.spreadsheets.batchUpdate({
      spreadsheetId: args.spreadsheetId,
      requestBody: { requests: [{ deleteEmbeddedObject: { objectId: args.chartId } }] },
    });
    return `Chart ${args.chartId} deleted successfully.`;
  } catch (error: any) {
    log.error(`Error deleting chart: ${error.message || error}`);
    if (error instanceof UserError) throw error;
    throw new UserError(`Failed to delete chart: ${error.message || 'Unknown error'}`);
  }
}
});

server.addTool({
name: 'createTable',
description: 'Creates a named Sheets table with optional typed columns.',
parameters: z.object({
  spreadsheetId: z.string().describe('The spreadsheet ID.'),
  name: z.string().min(1).describe('Unique table name.'),
  range: z.string().describe('A1 range for the table (e.g., "Sheet1!A1:E10").'),
  columns: z.array(z.object({
    columnName: z.string().min(1).describe('Column header name.'),
    columnType: z.enum(['TEXT', 'NUMBER', 'DATE', 'DROPDOWN', 'CHECKBOX', 'PERCENT', 'CURRENCY']).optional(),
    dropdownValues: z.array(z.string()).optional().describe('Required for DROPDOWN type.'),
  })).optional().describe('Column definitions.'),
  hasHeaderRow: z.boolean().optional().default(true),
  hasFooterRow: z.boolean().optional().default(false),
}).refine((data) => {
  if (data.columns) {
    for (const col of data.columns) {
      if (col.columnType === 'DROPDOWN' && (!col.dropdownValues || col.dropdownValues.length === 0)) {
        return false;
      }
    }
  }
  return true;
}, { message: 'DROPDOWN column type requires dropdownValues to be specified with at least one option.', path: ['columns'] }),
execute: async (args, { log }) => {
  const sheets = await getSheetsClient();
  log.info(`Creating table "${args.name}" in spreadsheet: ${args.spreadsheetId}`);
  try {
    const { sheetName, a1Range } = SheetsHelpers.parseRange(args.range);
    const sheetId = await SheetsHelpers.resolveSheetId(sheets, args.spreadsheetId, sheetName);
    const gridRange = SheetsHelpers.parseA1ToGridRange(a1Range, sheetId);
    let columnProperties: sheets_v4.Schema$TableColumnProperties[] | undefined;
    if (args.columns && args.columns.length > 0) {
      columnProperties = args.columns.map((col, index) => {
        const prop: sheets_v4.Schema$TableColumnProperties = { columnIndex: index, columnName: col.columnName };
        if (col.columnType) prop.columnType = col.columnType;
        if (col.columnType === 'DROPDOWN' && col.dropdownValues && col.dropdownValues.length > 0) {
          prop.dataValidationRule = {
            condition: {
              type: 'ONE_OF_LIST',
              values: col.dropdownValues.map((v) => ({ userEnteredValue: v })),
            },
          };
        }
        return prop;
      });
    }
    const rowsProperties: sheets_v4.Schema$TableRowsProperties = {
      ...(args.hasHeaderRow ? { headerColorStyle: {} } : {}),
      ...(args.hasFooterRow ? { footerColorStyle: {} } : {}),
    };
    const table = await SheetsHelpers.createTableHelper(sheets, args.spreadsheetId, {
      name: args.name,
      range: gridRange,
      columnProperties,
      rowsProperties,
    });
    return JSON.stringify({
      tableId: table.tableId,
      name: table.name,
      range: args.range,
      columnCount: table.columnProperties?.length || 0,
      message: `Table "${args.name}" created successfully.`,
    }, null, 2);
  } catch (error: any) {
    log.error(`Error creating table: ${error.message || error}`);
    if (error instanceof UserError) throw error;
    throw new UserError(`Failed to create table: ${error.message || 'Unknown error'}`);
  }
}
});

server.addTool({
name: 'listTables',
description: 'Lists Sheets tables in a spreadsheet or specific sheet.',
parameters: z.object({
  spreadsheetId: z.string().describe('The spreadsheet ID.'),
  sheetName: z.string().optional().describe('Optional sheet filter.'),
}),
execute: async (args, { log }) => {
  const sheets = await getSheetsClient();
  log.info(`Listing tables for spreadsheet: ${args.spreadsheetId}`);
  try {
    const tables = await SheetsHelpers.listAllTables(sheets, args.spreadsheetId, args.sheetName);
    if (tables.length === 0) {
      return JSON.stringify({
        spreadsheetId: args.spreadsheetId,
        sheetFilter: args.sheetName || 'All sheets',
        tables: [],
        message: 'No tables found. Use createTable to create a table.',
      }, null, 2);
    }
    const tableList = tables.map((item) => ({
      tableId: item.table.tableId,
      name: item.table.name,
      sheetName: item.sheetName,
      columnCount: item.table.columnProperties?.length || 0,
      range: item.table.range
        ? `${item.sheetName}!${SheetsHelpers.rowColToA1(item.table.range.startRowIndex || 0, item.table.range.startColumnIndex || 0)}:${SheetsHelpers.rowColToA1((item.table.range.endRowIndex || 1) - 1, (item.table.range.endColumnIndex || 1) - 1)}`
        : 'Unknown',
    }));
    return JSON.stringify({
      spreadsheetId: args.spreadsheetId,
      sheetFilter: args.sheetName || 'All sheets',
      count: tableList.length,
      tables: tableList,
    }, null, 2);
  } catch (error: any) {
    log.error(`Error listing tables: ${error.message || error}`);
    if (error instanceof UserError) throw error;
    throw new UserError(`Failed to list tables: ${error.message || 'Unknown error'}`);
  }
}
});

server.addTool({
name: 'getTable',
description: 'Gets detailed information about a Sheets table by name or ID.',
parameters: z.object({
  spreadsheetId: z.string().describe('The spreadsheet ID.'),
  tableIdentifier: z.string().describe('Table name or ID.'),
}),
execute: async (args, { log }) => {
  const sheets = await getSheetsClient();
  log.info(`Getting table details for: ${args.tableIdentifier}`);
  try {
    const { table, sheetName, sheetId } = await SheetsHelpers.resolveTableIdentifier(sheets, args.spreadsheetId, args.tableIdentifier);
    const columns = table.columnProperties?.map((col) => ({ index: col.columnIndex, name: col.columnName })) || [];
    const range = table.range
      ? `${sheetName}!${SheetsHelpers.rowColToA1(table.range.startRowIndex || 0, table.range.startColumnIndex || 0)}:${SheetsHelpers.rowColToA1((table.range.endRowIndex || 1) - 1, (table.range.endColumnIndex || 1) - 1)}`
      : 'Unknown';
    return JSON.stringify({
      tableId: table.tableId,
      name: table.name,
      sheetName,
      sheetId,
      range,
      columns,
      columnCount: table.columnProperties?.length || 0,
    }, null, 2);
  } catch (error: any) {
    log.error(`Error getting table details: ${error.message || error}`);
    if (error instanceof UserError) throw error;
    throw new UserError(`Failed to get table details: ${error.message || 'Unknown error'}`);
  }
}
});

server.addTool({
name: 'deleteTable',
description: 'Deletes a Sheets table object. Optionally also clears its cell data.',
parameters: z.object({
  spreadsheetId: z.string().describe('The spreadsheet ID.'),
  tableIdentifier: z.string().describe('Table name or ID.'),
  deleteData: z.boolean().optional().default(false).describe('If true, also clear cell data.'),
}),
execute: async (args, { log }) => {
  const sheets = await getSheetsClient();
  log.info(`Deleting table "${args.tableIdentifier}" from spreadsheet: ${args.spreadsheetId}`);
  try {
    const { table, sheetName } = await SheetsHelpers.resolveTableIdentifier(sheets, args.spreadsheetId, args.tableIdentifier);
    await SheetsHelpers.deleteTableHelper(sheets, args.spreadsheetId, table.tableId || '');
    let clearedRange = null;
    if (args.deleteData && table.range) {
      const range = `${sheetName}!${SheetsHelpers.rowColToA1(table.range.startRowIndex || 0, table.range.startColumnIndex || 0)}:${SheetsHelpers.rowColToA1((table.range.endRowIndex || 1) - 1, (table.range.endColumnIndex || 1) - 1)}`;
      await SheetsHelpers.clearRange(sheets, args.spreadsheetId, range);
      clearedRange = range;
    }
    return JSON.stringify({
      tableId: table.tableId,
      name: table.name,
      deleted: true,
      dataCleared: args.deleteData,
      clearedRange,
      message: args.deleteData
        ? `Table "${table.name}" deleted and data cleared.`
        : `Table "${table.name}" deleted. Data preserved in range.`,
    }, null, 2);
  } catch (error: any) {
    log.error(`Error deleting table: ${error.message || error}`);
    if (error instanceof UserError) throw error;
    throw new UserError(`Failed to delete table: ${error.message || 'Unknown error'}`);
  }
}
});

server.addTool({
name: 'updateTableRange',
description: 'Updates a Sheets table range. The new range must include the original range.',
parameters: z.object({
  spreadsheetId: z.string().describe('The spreadsheet ID.'),
  tableIdentifier: z.string().describe('Table name or ID.'),
  range: z.string().describe('New A1 range for the table.'),
}),
execute: async (args, { log }) => {
  const sheets = await getSheetsClient();
  log.info(`Updating table range for "${args.tableIdentifier}": ${args.range}`);
  try {
    const { table, sheetName } = await SheetsHelpers.resolveTableIdentifier(sheets, args.spreadsheetId, args.tableIdentifier);
    const { a1Range } = SheetsHelpers.parseRange(args.range);
    const sheetId = await SheetsHelpers.resolveSheetId(sheets, args.spreadsheetId, sheetName || undefined);
    const newRange = SheetsHelpers.parseA1ToGridRange(a1Range, sheetId);
    const oldRange = table.range;
    if (oldRange) {
      const oldStartRow = oldRange.startRowIndex ?? 0;
      const oldEndRow = oldRange.endRowIndex ?? oldStartRow + 1;
      const oldStartCol = oldRange.startColumnIndex ?? 0;
      const oldEndCol = oldRange.endColumnIndex ?? oldStartCol + 1;
      const newStartRow = newRange.startRowIndex ?? 0;
      const newEndRow = newRange.endRowIndex ?? newStartRow + 1;
      const newStartCol = newRange.startColumnIndex ?? 0;
      const newEndCol = newRange.endColumnIndex ?? newStartCol + 1;
      if (
        newStartRow > oldStartRow ||
        newEndRow < oldEndRow ||
        newStartCol > oldStartCol ||
        newEndCol < oldEndCol
      ) {
        throw new UserError('New table range must include the original table range.');
      }
    }
    const updatedTable = await SheetsHelpers.updateTableRangeHelper(sheets, args.spreadsheetId, table.tableId || '', newRange);
    return JSON.stringify({
      tableId: updatedTable.tableId,
      name: updatedTable.name,
      oldRange: table.range
        ? `${SheetsHelpers.rowColToA1(table.range.startRowIndex || 0, table.range.startColumnIndex || 0)}:${SheetsHelpers.rowColToA1((table.range.endRowIndex || 1) - 1, (table.range.endColumnIndex || 1) - 1)}`
        : 'Unknown',
      newRange: args.range,
      columnCount: updatedTable.columnProperties?.length || 0,
      message: `Table "${updatedTable.name}" range updated successfully.`,
    }, null, 2);
  } catch (error: any) {
    log.error(`Error updating table range: ${error.message || error}`);
    if (error instanceof UserError) throw error;
    throw new UserError(`Failed to update table range: ${error.message || 'Unknown error'}`);
  }
}
});

server.addTool({
name: 'appendTableRows',
description: 'Appends rows to the end of a Sheets table.',
parameters: z.object({
  spreadsheetId: z.string().describe('The spreadsheet ID.'),
  tableIdentifier: z.string().describe('Table name or ID.'),
  values: z.array(z.array(z.any())).min(1).describe('2D array of values to append.'),
  valueInputOption: z.enum(['RAW', 'USER_ENTERED']).optional().default('USER_ENTERED'),
}),
execute: async (args, { log }) => {
  const sheets = await getSheetsClient();
  log.info(`Appending ${args.values.length} rows to table "${args.tableIdentifier}"`);
  try {
    const { table } = await SheetsHelpers.resolveTableIdentifier(sheets, args.spreadsheetId, args.tableIdentifier);
    const result = await SheetsHelpers.appendToTableHelper(
      sheets,
      args.spreadsheetId,
      table.tableId || '',
      args.values,
      args.valueInputOption
    );
    return JSON.stringify({
      tableId: table.tableId,
      name: table.name,
      rowsAppended: result.rowsAppended,
      updatedRange: result.updatedRange,
      message: `Successfully appended ${result.rowsAppended} row(s) to table "${table.name}".`,
    }, null, 2);
  } catch (error: any) {
    log.error(`Error appending table rows: ${error.message || error}`);
    if (error instanceof UserError) throw error;
    throw new UserError(`Failed to append table rows: ${error.message || 'Unknown error'}`);
  }
}
});

server.addTool({
name: 'createSheetsCellNote',
description: 'Creates or replaces a native Google Sheets cell note on a cell or range.',
parameters: z.object({
  spreadsheetId: z.string().describe('The spreadsheet ID.'),
  range: z.string().describe('A1 cell or range to attach the note to.'),
  content: z.string().min(1).describe('Note content.'),
}),
execute: async (args, { log }) => {
  const sheets = await getSheetsClient();
  log.info(`Creating native cell note on ${args.range} in ${args.spreadsheetId}`);
  try {
    await SheetsHelpers.setCellNote(sheets, args.spreadsheetId, args.range, args.content);
    return `Cell note added successfully to range "${args.range}".`;
  } catch (error: any) {
    log.error(`Error creating sheets cell note: ${error.message || error}`);
    if (error instanceof UserError) throw error;
    throw new UserError(`Failed to create cell note: ${error.message || 'Unknown error'}`);
  }
}
});

// === ENHANCED FORMATTING TOOLS ===
currentToolGroup = 'docs';

// Schema for structured content sections
const FormattedSectionSchema = z.object({
  type: z.enum(['heading1', 'heading2', 'heading3', 'heading4', 'title', 'subtitle', 'normal', 'bullet', 'numbered']).describe('The type of content section'),
  text: z.string().describe('The text content for this section'),
  bold: z.boolean().optional().describe('Apply bold to the entire section'),
  italic: z.boolean().optional().describe('Apply italic to the entire section'),
  color: z.string().optional().describe('Text color in hex format (e.g., "#FF0000" for red)'),
});

const FormattedContentSchema = z.array(FormattedSectionSchema).describe('Array of formatted content sections to insert');

server.addTool({
  name: 'createFormattedDocument',
  description: `Creates a new Google Document with properly formatted content. Instead of raw text, you provide structured sections with formatting types (headings, bullets, etc.) and the tool applies proper Google Docs formatting automatically. This prevents auto-list conversion issues and ensures clean, professional documents.

IMPORTANT: Use this instead of createDocument + insertText when you need formatted content.

Example content array:
[
  { "type": "title", "text": "My Document Title" },
  { "type": "heading1", "text": "Introduction", "color": "#1565C0" },
  { "type": "normal", "text": "This is regular paragraph text." },
  { "type": "bullet", "text": "First bullet point" },
  { "type": "bullet", "text": "Second bullet point" },
  { "type": "heading2", "text": "Section Two" },
  { "type": "normal", "text": "More content here.", "bold": true }
]`,
  parameters: z.object({
    title: z.string().min(1).describe('Title for the new document (appears in Drive).'),
    content: FormattedContentSchema.describe('Array of formatted content sections'),
    parentFolderId: z.string().optional().describe('ID of folder where document should be created. If not provided, creates in Drive root.'),
  }),
  execute: async (args, { log }) => {
    const drive = await getDriveClient();
    const docs = await getDocsClient();
    log.info(`Creating formatted document "${args.title}" with ${args.content.length} sections`);

    try {
      const document = await GDocsHelpers.createFormattedDocument(drive, docs, {
        title: args.title,
        content: args.content,
        parentFolderId: args.parentFolderId,
      });
      log.info(`Document created: ${document.id}`);

      return `Successfully created formatted document "${document.name}" (ID: ${document.id})\nView Link: ${document.webViewLink}\n\nAdded ${args.content.length} formatted sections.`;

    } catch (error: any) {
      log.error(`Error creating formatted document: ${error.message || error}`);
      if (error instanceof UserError) throw error;
      if (error.code === 404) throw new UserError("Parent folder not found. Check the folder ID.");
      if (error.code === 403) throw new UserError("Permission denied. Make sure you have write access to the destination folder.");
      throw new UserError(`Failed to create formatted document: ${error.message || 'Unknown error'}`);
    }
  }
});

server.addTool({
  name: 'insertFormattedContent',
  description: `Inserts properly formatted content into an existing Google Document at a specified index. Uses structured sections with formatting types (headings, bullets, etc.) instead of raw text, ensuring clean formatting without auto-list conversion issues.

IMPORTANT: Use this instead of insertText when you need formatted content.

Example content array:
[
  { "type": "heading1", "text": "New Section", "color": "#1565C0" },
  { "type": "normal", "text": "This is paragraph text." },
  { "type": "bullet", "text": "Bullet point one" },
  { "type": "bullet", "text": "Bullet point two" }
]`,
  parameters: DocumentIdParameter.extend({
    index: z.number().int().min(1).describe('The index (1-based) where the content should be inserted.'),
    content: FormattedContentSchema.describe('Array of formatted content sections to insert'),
  }),
  execute: async (args, { log }) => {
    const docs = await getDocsClient();
    log.info(`Inserting ${args.content.length} formatted sections into document ${args.documentId} at index ${args.index}`);

    try {
      const { textRequests, styleRequests } = GDocsHelpers.buildFormattedContentRequests(args.content, args.index);
      await GDocsHelpers.executeBatchUpdate(docs, args.documentId, [...textRequests, ...styleRequests]);
      log.info(`Inserted ${textRequests.length} text sections`);
      log.info(`Applied ${styleRequests.length} style updates`);

      return `Successfully inserted ${args.content.length} formatted sections at index ${args.index}.`;

    } catch (error: any) {
      log.error(`Error inserting formatted content: ${error.message || error}`);
      if (error instanceof UserError) throw error;
      throw new UserError(`Failed to insert formatted content: ${error.message || 'Unknown error'}`);
    }
  }
});

server.addTool({
  name: 'replaceDocumentContent',
  description: `Completely replaces the content of an existing Google Document with properly formatted content. Useful for regenerating a document with clean formatting.

IMPORTANT: This will DELETE all existing content and replace it with the new formatted content.`,
  parameters: DocumentIdParameter.extend({
    content: FormattedContentSchema.describe('Array of formatted content sections to replace the document with'),
  }),
  execute: async (args, { log }) => {
    const docs = await getDocsClient();
    log.info(`Replacing content in document ${args.documentId} with ${args.content.length} formatted sections`);

    try {
      await GDocsHelpers.replaceFormattedDocumentContent(docs, args.documentId, args.content);

      return `Successfully replaced document content with ${args.content.length} formatted sections.`;

    } catch (error: any) {
      log.error(`Error replacing document content: ${error.message || error}`);
      if (error instanceof UserError) throw error;
      throw new UserError(`Failed to replace document content: ${error.message || 'Unknown error'}`);
    }
  }
});

server.addTool({
  name: 'updateDocumentSection',
  description: `Finds a document section by its heading text and replaces the content below it (or the heading + content) with new formatted content. This is the best way to update a specific section of a document without affecting the rest.

The tool finds the heading by exact text match, determines the section boundary (up to the next heading of equal or higher level), deletes that range, and inserts the new formatted content in its place.

Example: To replace everything under "Block 2: Activities" with new content:
{
  "documentId": "abc123",
  "headingText": "Block 2: Activities",
  "replaceHeading": false,
  "content": [
    { "type": "normal", "text": "New activity description here." },
    { "type": "bullet", "text": "Activity step 1" },
    { "type": "bullet", "text": "Activity step 2" }
  ]
}`,
  parameters: DocumentIdParameter.extend({
    headingText: z.string().describe('The heading text to find (exact match, trimmed)'),
    content: FormattedContentSchema,
    replaceHeading: z.boolean().default(false).describe('If true, also replaces the heading itself. If false (default), only replaces content below the heading.'),
  }),
  execute: async (args, { log }) => {
    const docs = await getDocsClient();
    log.info(`Updating section "${args.headingText}" in document ${args.documentId} (replaceHeading: ${args.replaceHeading})`);

    try {
      await GDocsHelpers.updateFormattedDocumentSection(
        docs,
        args.documentId,
        args.headingText,
        args.content,
        args.replaceHeading,
      );

      return `Successfully updated section "${args.headingText}" with ${args.content.length} formatted sections.${args.replaceHeading ? ' (heading was also replaced)' : ''}`;

    } catch (error: any) {
      log.error(`Error updating document section: ${error.message || error}`);
      if (error instanceof UserError) throw error;
      throw new UserError(`Failed to update document section: ${error.message || 'Unknown error'}`);
    }
  }
});

// === GOOGLE SLIDES TOOLS ===
currentToolGroup = 'slides';

// --- List/Search Tools ---

server.addTool({
  name: 'listGoogleSlides',
  description: 'Lists Google Slides presentations from your Google Drive with optional filtering.',
  parameters: z.object({
    maxResults: z.number().int().min(1).max(100).optional().default(20).describe('Maximum number of presentations to return (1-100).'),
    query: z.string().optional().describe('Search query to filter presentations by name.'),
    orderBy: z.enum(['name', 'modifiedTime', 'createdTime']).optional().default('modifiedTime').describe('Sort order: name A-Z, dates newest first.'),
  }),
  execute: async (args, { log }) => {
    const drive = await getDriveClient();
    log.info(`Listing Google Slides. Query: ${args.query || 'none'}, Max: ${args.maxResults}, Order: ${args.orderBy}`);

    try {
      let queryString = "mimeType='application/vnd.google-apps.presentation' and trashed=false";
      if (args.query) {
        queryString += ` and name contains ${DriveHelpers.driveQueryQuoted(args.query)}`;
      }

      const response = await drive.files.list({
        q: queryString,
        pageSize: args.maxResults,
        orderBy: args.orderBy === 'name' ? 'name' : `${args.orderBy} desc`,
        fields: 'files(id,name,modifiedTime,createdTime,size,webViewLink,owners(displayName,emailAddress))',
        supportsAllDrives: true,
        includeItemsFromAllDrives: true,
      });

      const files = response.data.files || [];

      if (files.length === 0) {
        return "No Google Slides presentations found matching your criteria.";
      }

      let result = `Found ${files.length} Google Slides presentation(s):\n\n`;
      files.forEach((file, index) => {
        const modifiedDate = file.modifiedTime ? new Date(file.modifiedTime).toLocaleDateString() : 'Unknown';
        const owner = file.owners?.[0]?.displayName;
        result += `${index + 1}. **${file.name}**\n`;
        result += `   ID: ${file.id}\n`;
        result += `   Modified: ${modifiedDate}\n`;
        if (owner) {
          result += `   Owner: ${owner}\n`;
        }
        result += `   Link: ${file.webViewLink}\n\n`;
      });

      return result;
    } catch (error: any) {
      log.error(`Error listing Google Slides: ${error.message || error}`);
      if (error.code === 403) {
        throw new UserError("Permission denied. Make sure you have granted Google Drive access to the application.");
      }
      throw new UserError(`Failed to list presentations: ${error.message || 'Unknown error'}`);
    }
  }
});

// --- Read Tools ---

server.addTool({
  name: 'getPresentation',
  description: 'Gets metadata and content of a Google Slides presentation including title, slide count, dimensions, and optionally full content.',
  parameters: z.object({
    presentationId: z.string().describe('The ID of the Google Slides presentation (from URL: docs.google.com/presentation/d/PRESENTATION_ID/edit).'),
    includeContent: z.boolean().optional().default(false).describe('If true, includes detailed content of all slides.'),
  }),
  execute: async (args, { log }) => {
    const slides = await getSlidesClient();
    log.info(`Getting presentation: ${args.presentationId}`);

    try {
      const presentation = await SlidesHelpers.getPresentation(slides, args.presentationId);

      const result: any = {
        presentationId: presentation.presentationId,
        title: presentation.title || 'Untitled Presentation',
        slideCount: presentation.slides?.length || 0,
        locale: presentation.locale,
        pageSize: presentation.pageSize ? {
          width: presentation.pageSize.width?.magnitude ? SlidesHelpers.pointsFromEmu(presentation.pageSize.width.magnitude) : null,
          height: presentation.pageSize.height?.magnitude ? SlidesHelpers.pointsFromEmu(presentation.pageSize.height.magnitude) : null,
          unit: 'points',
        } : null,
        slides: presentation.slides?.map((slide, index) => ({
          index,
          pageObjectId: slide.objectId,
          layoutObjectId: slide.slideProperties?.layoutObjectId,
        })) || [],
      };

      if (args.includeContent && presentation.slides) {
        result.slidesContent = presentation.slides.map((slide) => ({
          pageObjectId: slide.objectId,
          elements: slide.pageElements?.map((el) => {
            const element: any = {
              objectId: el.objectId,
              type: el.shape ? 'shape' : el.image ? 'image' : el.table ? 'table' : el.line ? 'line' : el.video ? 'video' : 'other',
              shapeType: el.shape?.shapeType,
            };

            // Extract actual text content instead of just boolean
            if (el.shape?.text?.textElements) {
              element.text = el.shape.text.textElements
                .filter((te: any) => te.textRun?.content)
                .map((te: any) => te.textRun?.content)
                .join('')
                .trim() || null;
            }

            // Extract table text
            if (el.table) {
              element.rows = el.table.rows;
              element.columns = el.table.columns;
              element.tableContent = el.table.tableRows?.map((row: any) =>
                row.tableCells?.map((cell: any) => {
                  const texts = cell.text?.textElements
                    ?.filter((te: any) => te.textRun?.content)
                    .map((te: any) => te.textRun?.content)
                    .join('')
                    .trim();
                  return texts || '';
                }) ?? []
              ) ?? [];
            }

            return element;
          }) || [],
        }));
      }

      return JSON.stringify(result, null, 2);
    } catch (error: any) {
      log.error(`Error getting presentation: ${error.message}`);
      if (error instanceof UserError) throw error;
      throw new UserError(`Failed to get presentation: ${error.message}`);
    }
  }
});

server.addTool({
  name: 'listSlides',
  description: 'Lists all slides in a Google Slides presentation with their IDs and basic info.',
  parameters: z.object({
    presentationId: z.string().describe('The ID of the Google Slides presentation.'),
  }),
  execute: async (args, { log }) => {
    const slides = await getSlidesClient();
    log.info(`Listing slides in presentation: ${args.presentationId}`);

    try {
      const presentation = await SlidesHelpers.getPresentation(slides, args.presentationId);

      const slideList = presentation.slides?.map((slide, index) => {
        // Try to find a title placeholder text
        let title = null;
        if (slide.pageElements) {
          for (const el of slide.pageElements) {
            if (el.shape?.placeholder?.type === 'TITLE' || el.shape?.placeholder?.type === 'CENTERED_TITLE') {
              const textElements = el.shape?.text?.textElements;
              if (textElements) {
                title = textElements
                  .filter((te) => te.textRun?.content)
                  .map((te) => te.textRun?.content?.trim())
                  .join('')
                  .trim() || null;
              }
              break;
            }
          }
        }

        return {
          index,
          pageObjectId: slide.objectId,
          title: title,
          layoutObjectId: slide.slideProperties?.layoutObjectId,
          elementCount: slide.pageElements?.length || 0,
        };
      }) || [];

      return JSON.stringify({
        presentationId: args.presentationId,
        title: presentation.title || 'Untitled Presentation',
        slideCount: slideList.length,
        slides: slideList,
      }, null, 2);
    } catch (error: any) {
      log.error(`Error listing slides: ${error.message}`);
      if (error instanceof UserError) throw error;
      throw new UserError(`Failed to list slides: ${error.message}`);
    }
  }
});

server.addTool({
  name: 'getSlide',
  description: 'Gets detailed content of one or more slides including all elements. Can fetch a single slide by ID, or multiple slides by index range.',
  parameters: z.object({
    presentationId: z.string().describe('The ID of the Google Slides presentation.'),
    pageObjectId: z.string().optional().describe('The object ID of a single slide to retrieve. Use this OR startIndex/endIndex, not both.'),
    startIndex: z.number().int().min(0).optional().describe('0-based start index for fetching a range of slides. Use with endIndex.'),
    endIndex: z.number().int().min(0).optional().describe('0-based end index (exclusive) for fetching a range of slides. Use with startIndex.'),
  }),
  execute: async (args, { log }) => {
    const slides = await getSlidesClient();

    // Extract text from shape elements
    const extractText = (shape: any): string | null => {
      if (!shape?.text?.textElements) return null;
      return shape.text.textElements
        .filter((te: any) => te.textRun?.content)
        .map((te: any) => te.textRun?.content)
        .join('')
        .trim() || null;
    };

    // Process a single slide into response format
    const processSlide = (slide: any, index?: number) => {
      const elements = slide.pageElements?.map((el: any) => {
        const element: any = {
          objectId: el.objectId,
          type: el.shape ? 'shape' : el.image ? 'image' : el.table ? 'table' : el.line ? 'line' : el.video ? 'video' : 'other',
        };

        if (el.shape) {
          element.shapeType = el.shape.shapeType;
          element.placeholderType = el.shape.placeholder?.type;
          element.text = extractText(el.shape);
        }

        if (el.image) {
          element.sourceUrl = el.image.sourceUrl;
          element.contentUrl = el.image.contentUrl;
        }

        if (el.table) {
          element.rows = el.table.rows;
          element.columns = el.table.columns;
          element.tableContent = el.table.tableRows?.map((row: any) =>
            row.tableCells?.map((cell: any) => extractText(cell) || '') ?? []
          ) ?? [];
        }

        // Include size/position if available
        if (el.size) {
          element.size = {
            width: el.size.width?.magnitude ? SlidesHelpers.pointsFromEmu(el.size.width.magnitude) : null,
            height: el.size.height?.magnitude ? SlidesHelpers.pointsFromEmu(el.size.height.magnitude) : null,
            unit: 'points',
          };
        }

        if (el.transform) {
          element.position = {
            x: el.transform.translateX ? SlidesHelpers.pointsFromEmu(el.transform.translateX) : 0,
            y: el.transform.translateY ? SlidesHelpers.pointsFromEmu(el.transform.translateY) : 0,
            unit: 'points',
          };
        }

        return element;
      }) || [];

      return {
        index: index,
        pageObjectId: slide.objectId,
        layoutObjectId: slide.slideProperties?.layoutObjectId,
        masterObjectId: slide.slideProperties?.masterObjectId,
        elementCount: elements.length,
        elements: elements,
      };
    };

    try {
      // Mode 1: Fetch single slide by pageObjectId
      if (args.pageObjectId) {
        log.info(`Getting slide ${args.pageObjectId} from presentation: ${args.presentationId}`);
        const slide = await SlidesHelpers.getSlide(slides, args.presentationId, args.pageObjectId);
        const result = processSlide(slide);
        delete result.index; // Remove index for single slide response (backward compatibility)
        return JSON.stringify(result, null, 2);
      }

      // Mode 2: Fetch slides by index range
      if (args.startIndex !== undefined && args.endIndex !== undefined) {
        if (args.startIndex >= args.endIndex) {
          throw new UserError('startIndex must be less than endIndex.');
        }

        log.info(`Getting slides ${args.startIndex}-${args.endIndex - 1} from presentation: ${args.presentationId}`);
        const presentation = await SlidesHelpers.getPresentation(slides, args.presentationId);
        const allSlides = presentation.slides || [];
        const totalSlides = allSlides.length;

        if (args.startIndex >= totalSlides) {
          throw new UserError(`startIndex (${args.startIndex}) is out of range. Presentation has ${totalSlides} slides.`);
        }

        const effectiveEndIndex = Math.min(args.endIndex, totalSlides);
        const selectedSlides = allSlides.slice(args.startIndex, effectiveEndIndex);

        const results = selectedSlides.map((slide, i) => processSlide(slide, args.startIndex! + i));

        return JSON.stringify({
          presentationId: args.presentationId,
          requestedRange: { startIndex: args.startIndex, endIndex: args.endIndex },
          actualRange: { startIndex: args.startIndex, endIndex: effectiveEndIndex },
          slideCount: results.length,
          totalSlides: totalSlides,
          slides: results,
        }, null, 2);
      }

      // No valid parameters provided
      throw new UserError('Either pageObjectId OR both startIndex and endIndex must be provided.');

    } catch (error: any) {
      log.error(`Error getting slide(s): ${error.message}`);
      if (error instanceof UserError) throw error;
      throw new UserError(`Failed to get slide(s): ${error.message}`);
    }
  }
});

server.addTool({
  name: 'mapSlide',
  description: 'Analyzes a slide to map dimensions, element positions, and available space. Use this BEFORE adding elements to understand the layout.',
  parameters: z.object({
    presentationId: z.string().describe('The ID of the Google Slides presentation.'),
    pageObjectId: z.string().describe('The object ID of the slide to analyze.'),
  }),
  execute: async (args, { log }) => {
    const slides = await getSlidesClient();
    log.info(`Mapping slide ${args.pageObjectId} in presentation: ${args.presentationId}`);

    try {
      // Get presentation for page dimensions
      const presentation = await SlidesHelpers.getPresentation(slides, args.presentationId);
      const pageWidth = presentation.pageSize?.width?.magnitude
        ? SlidesHelpers.pointsFromEmu(presentation.pageSize.width.magnitude)
        : 720;
      const pageHeight = presentation.pageSize?.height?.magnitude
        ? SlidesHelpers.pointsFromEmu(presentation.pageSize.height.magnitude)
        : 540;

      // Get slide content
      const slide = await SlidesHelpers.getSlide(slides, args.presentationId, args.pageObjectId);

      // Map element bounding boxes
      const elements: any[] = [];
      let minX = pageWidth, minY = pageHeight, maxX = 0, maxY = 0;

      for (const el of slide.pageElements || []) {
        const width = el.size?.width?.magnitude ? SlidesHelpers.pointsFromEmu(el.size.width.magnitude) : 0;
        const height = el.size?.height?.magnitude ? SlidesHelpers.pointsFromEmu(el.size.height.magnitude) : 0;
        const x = el.transform?.translateX ? SlidesHelpers.pointsFromEmu(el.transform.translateX) : 0;
        const y = el.transform?.translateY ? SlidesHelpers.pointsFromEmu(el.transform.translateY) : 0;

        // Extract element type and text
        let type = 'unknown';
        let text: string | null = null;
        if (el.shape) {
          type = el.shape.shapeType || 'shape';
          if (el.shape.text?.textElements) {
            text = el.shape.text.textElements
              .filter((te: any) => te.textRun?.content)
              .map((te: any) => te.textRun?.content)
              .join('')
              .trim() || null;
          }
        } else if (el.image) type = 'image';
        else if (el.table) {
          type = 'table';
          const cellTexts: string[] = [];
          for (const row of el.table.tableRows || []) {
            for (const cell of row.tableCells || []) {
              const cellText = cell.text?.textElements
                ?.filter((te: any) => te.textRun?.content)
                .map((te: any) => te.textRun?.content)
                .join('')
                .trim();
              if (cellText) cellTexts.push(cellText);
            }
          }
          text = cellTexts.join(' | ') || null;
        }
        else if (el.line) type = 'line';
        else if (el.video) type = 'video';

        const element = {
          objectId: el.objectId,
          type,
          text: text ? (text.length > 50 ? text.substring(0, 50) + '...' : text) : null,
          bounds: {
            x: Math.round(x),
            y: Math.round(y),
            width: Math.round(width),
            height: Math.round(height),
            right: Math.round(x + width),
            bottom: Math.round(y + height),
          }
        };
        elements.push(element);

        // Track content bounds
        if (x < minX) minX = x;
        if (y < minY) minY = y;
        if (x + width > maxX) maxX = x + width;
        if (y + height > maxY) maxY = y + height;
      }

      // Calculate available margins
      const margins = {
        top: Math.round(minY),
        bottom: Math.round(pageHeight - maxY),
        left: Math.round(minX),
        right: Math.round(pageWidth - maxX),
      };

      // Suggest safe insertion zones
      const safeZones = {
        topStrip: { x: 0, y: 0, width: pageWidth, height: Math.max(margins.top - 10, 40), note: 'Top margin area' },
        bottomStrip: { x: 0, y: maxY + 10, width: pageWidth, height: Math.max(margins.bottom - 10, 40), note: 'Bottom margin area' },
        topRight: { x: pageWidth - 100, y: 10, width: 90, height: 90, note: 'Top-right corner' },
        bottomRight: { x: pageWidth - 100, y: pageHeight - 100, width: 90, height: 90, note: 'Bottom-right corner' },
        bottomLeft: { x: 10, y: pageHeight - 100, width: 90, height: 90, note: 'Bottom-left corner' },
      };

      return JSON.stringify({
        page: {
          width: Math.round(pageWidth),
          height: Math.round(pageHeight),
          unit: 'points',
        },
        contentBounds: {
          minX: Math.round(minX),
          minY: Math.round(minY),
          maxX: Math.round(maxX),
          maxY: Math.round(maxY),
        },
        margins,
        elementCount: elements.length,
        elements,
        safeZones,
        tip: 'Use safeZones for adding new elements without overlap. All values in points.',
      }, null, 2);
    } catch (error: any) {
      log.error(`Error mapping slide: ${error.message}`);
      if (error instanceof UserError) throw error;
      throw new UserError(`Failed to map slide: ${error.message}`);
    }
  }
});

server.addTool({
  name: 'getSlideThumbnail',
  description: 'Saves a PNG picture of a slide to a local folder and returns its path.',
  parameters: z.object({
    presentationId: z.string(),
    pageObjectId: z.string().describe('The slide.'),
    savePath: z.string().describe('Absolute path of an existing local folder.'),
    filename: z.string().optional(),
    overwrite: z.boolean().optional().default(false),
    size: z.enum(['SMALL', 'MEDIUM', 'LARGE']).optional().default('LARGE').describe('200, 800 or 1600 pixels wide.'),
  }),
  execute: async (args, { log }) => {
    const slides = await getSlidesClient();
    log.info(`Saving picture of slide ${args.pageObjectId} to ${args.savePath}`);

    try {
      return JSON.stringify(await SlidesHelpers.saveSlideThumbnail(slides, args), null, 2);
    } catch (error: any) {
      log.error(`Error saving slide picture: ${error.message}`);
      if (error instanceof UserError) throw error;
      throw new UserError(`Failed to save slide picture: ${error.message}`);
    }
  }
});

// --- Create Tools ---

server.addTool({
  name: 'createPresentation',
  description: 'Creates a new Google Slides presentation. Returns the new presentation ID and URL.',
  parameters: z.object({
    title: z.string().describe('The title for the new presentation.'),
  }),
  execute: async (args, { log }) => {
    const slides = await getSlidesClient();
    log.info(`Creating new presentation: ${args.title}`);

    try {
      const response = await slides.presentations.create({
        requestBody: {
          title: args.title,
        },
      });

      const presentation = response.data;
      const presentationId = presentation.presentationId;
      const url = `https://docs.google.com/presentation/d/${presentationId}/edit`;

      return JSON.stringify({
        presentationId: presentationId,
        title: presentation.title,
        url: url,
        slideCount: presentation.slides?.length || 0,
        firstSlideId: presentation.slides?.[0]?.objectId || null,
      }, null, 2);
    } catch (error: any) {
      log.error(`Error creating presentation: ${error.message}`);
      if (error instanceof UserError) throw error;
      throw new UserError(`Failed to create presentation: ${error.message}`);
    }
  }
});

server.addTool({
  name: 'addSlide',
  description: 'Adds a new slide to a presentation. Returns the new slide ID.',
  parameters: z.object({
    presentationId: z.string().describe('The ID of the presentation.'),
    insertionIndex: z.number().int().min(0).optional().describe('Optional 0-based index where to insert the slide. Omit to add at the end.'),
    predefinedLayout: z.enum([
      'BLANK', 'CAPTION_ONLY', 'TITLE', 'TITLE_AND_BODY', 'TITLE_AND_TWO_COLUMNS',
      'TITLE_ONLY', 'SECTION_HEADER', 'SECTION_TITLE_AND_DESCRIPTION', 'ONE_COLUMN_TEXT',
      'MAIN_POINT', 'BIG_NUMBER'
    ]).optional().describe('Optional predefined layout type. Defaults to BLANK if not specified.'),
  }),
  execute: async (args, { log }) => {
    const slides = await getSlidesClient();
    log.info(`Adding slide to presentation: ${args.presentationId}`);

    try {
      const newSlideId = SlidesHelpers.generateObjectId('slide');
      const request = SlidesHelpers.buildCreateSlideRequest(
        args.insertionIndex,
        args.predefinedLayout,
        newSlideId
      );

      await SlidesHelpers.executeBatchUpdate(slides, args.presentationId, [request]);

      return JSON.stringify({
        success: true,
        pageObjectId: newSlideId,
        insertionIndex: args.insertionIndex ?? 'end',
        layout: args.predefinedLayout || 'BLANK',
      }, null, 2);
    } catch (error: any) {
      log.error(`Error adding slide: ${error.message}`);
      if (error instanceof UserError) throw error;
      throw new UserError(`Failed to add slide: ${error.message}`);
    }
  }
});

server.addTool({
  name: 'duplicateSlide',
  description: 'Duplicates an existing slide in the presentation.',
  parameters: z.object({
    presentationId: z.string().describe('The ID of the presentation.'),
    pageObjectId: z.string().describe('The object ID of the slide to duplicate.'),
  }),
  execute: async (args, { log }) => {
    const slides = await getSlidesClient();
    log.info(`Duplicating slide ${args.pageObjectId} in presentation: ${args.presentationId}`);

    try {
      const newSlideId = SlidesHelpers.generateObjectId('slide');
      const request = SlidesHelpers.buildDuplicateObjectRequest(args.pageObjectId, {
        [args.pageObjectId]: newSlideId,
      });

      const response = await SlidesHelpers.executeBatchUpdate(slides, args.presentationId, [request]);

      return JSON.stringify({
        success: true,
        originalSlideId: args.pageObjectId,
        newSlideId: newSlideId,
      }, null, 2);
    } catch (error: any) {
      log.error(`Error duplicating slide: ${error.message}`);
      if (error instanceof UserError) throw error;
      throw new UserError(`Failed to duplicate slide: ${error.message}`);
    }
  }
});

// --- Element Tools ---

server.addTool({
  name: 'addTextBox',
  description: 'Adds a text box to a slide at the specified position with optional initial text and styling.',
  parameters: z.object({
    presentationId: z.string().describe('The ID of the presentation.'),
    pageObjectId: z.string().describe('The object ID of the slide to add the text box to.'),
    x: z.number().min(0).describe('X position (left edge) in points from top-left corner.'),
    y: z.number().min(0).describe('Y position (top edge) in points from top-left corner.'),
    width: z.number().positive().describe('Width of the text box in points.'),
    height: z.number().positive().describe('Height of the text box in points.'),
    text: z.string().optional().describe('Optional initial text content for the text box.'),
    fontSize: z.number().positive().optional().describe('Font size in points (e.g., 12, 14, 18). If not specified, uses Google Slides default.'),
    fontFamily: z.string().optional().describe('Font family name (e.g., "Arial", "Times New Roman", "Roboto").'),
    bold: z.boolean().optional().describe('Whether the text should be bold.'),
    italic: z.boolean().optional().describe('Whether the text should be italic.'),
    textColor: z.string().regex(/^#?([0-9A-Fa-f]{3}|[0-9A-Fa-f]{6})$/).optional().describe('Text color in hex format (e.g., "#000000" for black, "#FF0000" for red).'),
  }),
  execute: async (args, { log }) => {
    const slides = await getSlidesClient();
    log.info(`Adding text box to slide ${args.pageObjectId}${args.fontSize ? ` with ${args.fontSize}pt font` : ''}`);

    try {
      const textBoxId = SlidesHelpers.generateObjectId('textbox');
      const requests: slides_v1.Schema$Request[] = [];

      // Create the text box shape
      requests.push(SlidesHelpers.buildCreateShapeRequest(
        args.pageObjectId,
        'TEXT_BOX',
        args.x,
        args.y,
        args.width,
        args.height,
        textBoxId
      ));

      // Insert text if provided
      if (args.text) {
        requests.push(SlidesHelpers.buildInsertTextRequest(textBoxId, args.text, 0));

        // Apply text styling if any style options are provided
        const hasStyleOptions = args.fontSize !== undefined ||
                                args.fontFamily !== undefined ||
                                args.bold !== undefined ||
                                args.italic !== undefined ||
                                args.textColor !== undefined;

        if (hasStyleOptions) {
          const styleRequest = SlidesHelpers.buildUpdateTextStyleRequest(
            textBoxId,
            {
              fontSize: args.fontSize,
              fontFamily: args.fontFamily,
              bold: args.bold,
              italic: args.italic,
              foregroundColor: args.textColor,
            },
            'ALL'
          );
          if (styleRequest) {
            requests.push(styleRequest);
          }
        }
      }

      await SlidesHelpers.executeBatchUpdate(slides, args.presentationId, requests);

      return JSON.stringify({
        success: true,
        objectId: textBoxId,
        position: { x: args.x, y: args.y, unit: 'points' },
        size: { width: args.width, height: args.height, unit: 'points' },
        hasText: !!args.text,
        style: {
          fontSize: args.fontSize,
          fontFamily: args.fontFamily,
          bold: args.bold,
          italic: args.italic,
          textColor: args.textColor,
        },
      }, null, 2);
    } catch (error: any) {
      log.error(`Error adding text box: ${error.message}`);
      if (error instanceof UserError) throw error;
      throw new UserError(`Failed to add text box: ${error.message}`);
    }
  }
});

server.addTool({
  name: 'addShape',
  description: 'Adds a shape (rectangle, ellipse, etc.) to a slide.',
  parameters: z.object({
    presentationId: z.string().describe('The ID of the presentation.'),
    pageObjectId: z.string().describe('The object ID of the slide.'),
    shapeType: z.enum([
      'RECTANGLE', 'ROUND_RECTANGLE', 'ELLIPSE', 'TRIANGLE', 'RIGHT_TRIANGLE',
      'PARALLELOGRAM', 'TRAPEZOID', 'PENTAGON', 'HEXAGON', 'HEPTAGON', 'OCTAGON',
      'STAR_4', 'STAR_5', 'STAR_6', 'STAR_8', 'STAR_10', 'STAR_12',
      'ARROW_EAST', 'ARROW_NORTH', 'ARROW_NORTH_EAST', 'CLOUD', 'HEART', 'PLUS'
    ]).describe('The type of shape to create.'),
    x: z.number().min(0).describe('X position in points.'),
    y: z.number().min(0).describe('Y position in points.'),
    width: z.number().positive().describe('Width in points.'),
    height: z.number().positive().describe('Height in points.'),
    fillColor: z.string().regex(/^#?([0-9A-Fa-f]{3}|[0-9A-Fa-f]{6})$/).optional().describe('Optional fill color in hex format (e.g., "#FF0000").'),
  }),
  execute: async (args, { log }) => {
    const slides = await getSlidesClient();
    log.info(`Adding ${args.shapeType} shape to slide ${args.pageObjectId}`);

    try {
      const shapeId = SlidesHelpers.generateObjectId('shape');
      const requests: slides_v1.Schema$Request[] = [];

      // Create the shape
      requests.push(SlidesHelpers.buildCreateShapeRequest(
        args.pageObjectId,
        args.shapeType,
        args.x,
        args.y,
        args.width,
        args.height,
        shapeId
      ));

      // Apply fill color if provided
      if (args.fillColor) {
        const fillRequest = SlidesHelpers.buildUpdateShapePropertiesRequest(shapeId, args.fillColor);
        if (fillRequest) {
          requests.push(fillRequest);
        }
      }

      await SlidesHelpers.executeBatchUpdate(slides, args.presentationId, requests);

      return JSON.stringify({
        success: true,
        objectId: shapeId,
        shapeType: args.shapeType,
        position: { x: args.x, y: args.y, unit: 'points' },
        size: { width: args.width, height: args.height, unit: 'points' },
        fillColor: args.fillColor || null,
      }, null, 2);
    } catch (error: any) {
      log.error(`Error adding shape: ${error.message}`);
      if (error instanceof UserError) throw error;
      throw new UserError(`Failed to add shape: ${error.message}`);
    }
  }
});

server.addTool({
  name: 'addImage',
  description: 'Adds an image to a slide from a publicly accessible URL.',
  parameters: z.object({
    presentationId: z.string().describe('The ID of the presentation.'),
    pageObjectId: z.string().describe('The object ID of the slide.'),
    imageUrl: z.string().url().describe('Publicly accessible URL of the image to insert.'),
    x: z.number().min(0).describe('X position in points.'),
    y: z.number().min(0).describe('Y position in points.'),
    width: z.number().positive().describe('Width in points.'),
    height: z.number().positive().describe('Height in points.'),
  }),
  execute: async (args, { log }) => {
    const slides = await getSlidesClient();
    log.info(`Adding image to slide ${args.pageObjectId}`);

    try {
      const imageId = SlidesHelpers.generateObjectId('image');
      const request = SlidesHelpers.buildCreateImageRequest(
        args.pageObjectId,
        args.imageUrl,
        args.x,
        args.y,
        args.width,
        args.height,
        imageId
      );

      await SlidesHelpers.executeBatchUpdate(slides, args.presentationId, [request]);

      return JSON.stringify({
        success: true,
        objectId: imageId,
        sourceUrl: args.imageUrl,
        position: { x: args.x, y: args.y, unit: 'points' },
        size: { width: args.width, height: args.height, unit: 'points' },
      }, null, 2);
    } catch (error: any) {
      log.error(`Error adding image: ${error.message}`);
      if (error instanceof UserError) throw error;
      throw new UserError(`Failed to add image: ${error.message}. Ensure the URL is publicly accessible.`);
    }
  }
});

server.addTool({
  name: 'addTable',
  description: 'Adds a table to a slide with the specified number of rows and columns.',
  parameters: z.object({
    presentationId: z.string().describe('The ID of the presentation.'),
    pageObjectId: z.string().describe('The object ID of the slide.'),
    rows: z.number().int().min(1).describe('Number of rows (minimum 1).'),
    columns: z.number().int().min(1).describe('Number of columns (minimum 1).'),
    x: z.number().min(0).describe('X position in points.'),
    y: z.number().min(0).describe('Y position in points.'),
    width: z.number().positive().describe('Width in points.'),
    height: z.number().positive().describe('Height in points.'),
  }),
  execute: async (args, { log }) => {
    const slides = await getSlidesClient();
    log.info(`Adding ${args.rows}x${args.columns} table to slide ${args.pageObjectId}`);

    try {
      const tableId = SlidesHelpers.generateObjectId('table');
      const request = SlidesHelpers.buildCreateTableRequest(
        args.pageObjectId,
        args.rows,
        args.columns,
        args.x,
        args.y,
        args.width,
        args.height,
        tableId
      );

      await SlidesHelpers.executeBatchUpdate(slides, args.presentationId, [request]);

      return JSON.stringify({
        success: true,
        objectId: tableId,
        dimensions: { rows: args.rows, columns: args.columns },
        position: { x: args.x, y: args.y, unit: 'points' },
        size: { width: args.width, height: args.height, unit: 'points' },
      }, null, 2);
    } catch (error: any) {
      log.error(`Error adding table: ${error.message}`);
      if (error instanceof UserError) throw error;
      throw new UserError(`Failed to add table: ${error.message}`);
    }
  }
});

server.addTool({
  name: 'addVideo',
  description: 'Adds a YouTube or Google Drive video to a slide.',
  parameters: z.object({
    presentationId: z.string(),
    pageObjectId: z.string().describe('The slide.'),
    video: z.string().min(1).describe('Link or ID.'),
    x: z.number().min(0).describe('X position in points.'),
    y: z.number().min(0).describe('Y position in points.'),
    width: z.number().positive().describe('Width in points.'),
    height: z.number().positive().describe('Height in points.'),
  }),
  execute: async (args, { log }) => {
    const slides = await getSlidesClient();
    log.info(`Adding video to slide ${args.pageObjectId}`);

    try {
      const videoId = SlidesHelpers.generateObjectId('video');
      const video = SlidesHelpers.parseVideoSource(args.video);
      const request = SlidesHelpers.buildCreateVideoRequest(
        args.pageObjectId,
        video,
        args.x,
        args.y,
        args.width,
        args.height,
        videoId
      );

      await SlidesHelpers.executeBatchUpdate(slides, args.presentationId, [request]);

      return JSON.stringify({
        success: true,
        objectId: videoId,
        video,
        position: { x: args.x, y: args.y, unit: 'points' },
        size: { width: args.width, height: args.height, unit: 'points' },
      }, null, 2);
    } catch (error: any) {
      log.error(`Error adding video: ${error.message}`);
      if (error instanceof UserError) throw error;
      throw new UserError(`Failed to add video: ${error.message}`);
    }
  }
});

server.addTool({
  name: 'addSheetsChart',
  description: 'Adds a chart from a Google Sheet to a slide.',
  parameters: z.object({
    presentationId: z.string(),
    pageObjectId: z.string().describe('The slide.'),
    spreadsheetId: z.string(),
    chartId: z.number().int().optional().describe('Only needed if the spreadsheet has several charts.'),
    linked: z.boolean().optional().default(false).describe('Keeps it updatable, but shows viewers a link to the spreadsheet.'),
    x: z.number().min(0).describe('X position in points.'),
    y: z.number().min(0).describe('Y position in points.'),
    width: z.number().positive().describe('Width in points.'),
    height: z.number().positive().describe('Height in points.'),
  }),
  execute: async (args, { log }) => {
    const slides = await getSlidesClient();
    const sheets = await getSheetsClient();
    log.info(`Adding chart from ${args.spreadsheetId} to slide ${args.pageObjectId}`);

    try {
      const chartId = await SheetsHelpers.resolveChartId(sheets, args.spreadsheetId, args.chartId);
      const objectId = SlidesHelpers.generateObjectId('chart');
      const request = SlidesHelpers.buildCreateSheetsChartRequest(
        args.pageObjectId,
        args.spreadsheetId,
        chartId,
        args.linked === true,
        args.x,
        args.y,
        args.width,
        args.height,
        objectId
      );

      await SlidesHelpers.executeBatchUpdate(slides, args.presentationId, [request]);

      return JSON.stringify({
        success: true,
        objectId,
        chartId,
        linked: args.linked === true,
        position: { x: args.x, y: args.y, unit: 'points' },
        size: { width: args.width, height: args.height, unit: 'points' },
      }, null, 2);
    } catch (error: any) {
      log.error(`Error adding chart: ${error.message}`);
      if (error instanceof UserError) throw error;
      throw new UserError(`Failed to add chart: ${error.message}`);
    }
  }
});

server.addTool({
  name: 'editSlideTableCell',
  description: 'Edits the text content and optional styling of a specific cell in a Slides table. Replaces all existing cell text with the new text.',
  parameters: z.object({
    presentationId: z.string().describe('The ID of the presentation.'),
    tableObjectId: z.string().describe('The object ID of the table element (from getSlide or addTable).'),
    rowIndex: z.number().int().min(0).describe('0-based row index of the cell to edit.'),
    columnIndex: z.number().int().min(0).describe('0-based column index of the cell to edit.'),
    text: z.string().describe('The new text content for the cell.'),
    fontSize: z.number().positive().optional().describe('Font size in points (e.g., 12, 14, 18).'),
    fontFamily: z.string().optional().describe('Font family name (e.g., "Arial", "Times New Roman", "Roboto").'),
    bold: z.boolean().optional().describe('Whether the text should be bold.'),
    italic: z.boolean().optional().describe('Whether the text should be italic.'),
    textColor: z.string().regex(/^#?([0-9A-Fa-f]{3}|[0-9A-Fa-f]{6})$/).optional().describe('Text color in hex format (e.g., "#000000" for black, "#FF0000" for red).'),
  }),
  execute: async (args, { log }) => {
    const slides = await getSlidesClient();
    log.info(`Editing table cell [${args.rowIndex}, ${args.columnIndex}] in table ${args.tableObjectId}`);

    try {
      const cellLocation = { rowIndex: args.rowIndex, columnIndex: args.columnIndex };
      const requests: slides_v1.Schema$Request[] = [];

      // Delete existing cell text
      requests.push({
        deleteText: {
          objectId: args.tableObjectId,
          cellLocation,
          textRange: { type: 'ALL' },
        },
      });

      // Insert new text if non-empty
      if (args.text.length > 0) {
        requests.push({
          insertText: {
            objectId: args.tableObjectId,
            cellLocation,
            text: args.text,
            insertionIndex: 0,
          },
        });
      }

      // Apply text styling if any style options are provided
      const hasStyleOptions = args.fontSize !== undefined ||
                              args.fontFamily !== undefined ||
                              args.bold !== undefined ||
                              args.italic !== undefined ||
                              args.textColor !== undefined;

      if (hasStyleOptions && args.text.length > 0) {
        const style: slides_v1.Schema$TextStyle = {};
        const fields: string[] = [];

        if (args.fontSize !== undefined) {
          style.fontSize = { magnitude: args.fontSize, unit: 'PT' };
          fields.push('fontSize');
        }
        if (args.fontFamily) {
          style.fontFamily = args.fontFamily;
          fields.push('fontFamily');
        }
        if (args.bold !== undefined) {
          style.bold = args.bold;
          fields.push('bold');
        }
        if (args.italic !== undefined) {
          style.italic = args.italic;
          fields.push('italic');
        }
        if (args.textColor) {
          const rgbColor = SlidesHelpers.hexToRgbColor(args.textColor);
          if (rgbColor) {
            style.foregroundColor = { opaqueColor: { rgbColor } };
            fields.push('foregroundColor');
          }
        }

        if (fields.length > 0) {
          requests.push({
            updateTextStyle: {
              objectId: args.tableObjectId,
              cellLocation,
              style,
              textRange: { type: 'ALL' },
              fields: fields.join(','),
            },
          });
        }
      }

      await SlidesHelpers.executeBatchUpdate(slides, args.presentationId, requests);

      return JSON.stringify({
        success: true,
        tableObjectId: args.tableObjectId,
        cell: { rowIndex: args.rowIndex, columnIndex: args.columnIndex },
        textLength: args.text.length,
        styled: hasStyleOptions,
      }, null, 2);
    } catch (error: any) {
      log.error(`Error editing table cell: ${error.message}`);
      if (error instanceof UserError) throw error;
      throw new UserError(`Failed to edit table cell: ${error.message}`);
    }
  }
});

// --- Modify Tools ---

server.addTool({
  name: 'deleteSlide',
  description: 'Deletes a slide from the presentation. Cannot delete the only slide.',
  parameters: z.object({
    presentationId: z.string().describe('The ID of the presentation.'),
    pageObjectId: z.string().describe('The object ID of the slide to delete.'),
  }),
  execute: async (args, { log }) => {
    const slides = await getSlidesClient();
    log.info(`Deleting slide ${args.pageObjectId} from presentation: ${args.presentationId}`);

    try {
      // First check if this is the only slide
      const presentation = await SlidesHelpers.getPresentation(slides, args.presentationId);
      if (!presentation.slides || presentation.slides.length <= 1) {
        throw new UserError('Cannot delete the only slide in a presentation. Add another slide first.');
      }

      const request = SlidesHelpers.buildDeleteObjectRequest(args.pageObjectId);
      await SlidesHelpers.executeBatchUpdate(slides, args.presentationId, [request]);

      return JSON.stringify({
        success: true,
        deletedSlideId: args.pageObjectId,
        remainingSlides: presentation.slides.length - 1,
      }, null, 2);
    } catch (error: any) {
      log.error(`Error deleting slide: ${error.message}`);
      if (error instanceof UserError) throw error;
      throw new UserError(`Failed to delete slide: ${error.message}`);
    }
  }
});

server.addTool({
  name: 'deleteElement',
  description: 'Deletes an element (shape, image, table) from a slide.',
  parameters: z.object({
    presentationId: z.string().describe('The ID of the presentation.'),
    objectId: z.string().describe('The object ID of the element to delete.'),
  }),
  execute: async (args, { log }) => {
    const slides = await getSlidesClient();
    log.info(`Deleting element ${args.objectId} from presentation: ${args.presentationId}`);

    try {
      const request = SlidesHelpers.buildDeleteObjectRequest(args.objectId);
      await SlidesHelpers.executeBatchUpdate(slides, args.presentationId, [request]);

      return JSON.stringify({
        success: true,
        deletedObjectId: args.objectId,
      }, null, 2);
    } catch (error: any) {
      log.error(`Error deleting element: ${error.message}`);
      if (error instanceof UserError) throw error;
      throw new UserError(`Failed to delete element: ${error.message}`);
    }
  }
});

server.addTool({
  name: 'updateSpeakerNotes',
  description: 'Updates the speaker notes for a slide.',
  parameters: z.object({
    presentationId: z.string().describe('The ID of the presentation.'),
    pageObjectId: z.string().describe('The object ID of the slide.'),
    notes: z.string().describe('The speaker notes text content.'),
  }),
  execute: async (args, { log }) => {
    const slides = await getSlidesClient();
    log.info(`Updating speaker notes for slide ${args.pageObjectId}`);

    try {
      // Get the slide to find the speaker notes shape ID
      const slide = await SlidesHelpers.getSlide(slides, args.presentationId, args.pageObjectId);
      const notesShapeId = SlidesHelpers.getSpeakerNotesShapeId(slide);

      if (!notesShapeId) {
        throw new UserError('Could not find speaker notes shape for this slide.');
      }

      const requests: slides_v1.Schema$Request[] = [];

      // Delete existing text first (if any)
      // We need to get the notes content length to delete properly
      const notesPage = slide.slideProperties?.notesPage;
      let hasExistingText = false;
      if (notesPage?.pageElements) {
        for (const el of notesPage.pageElements) {
          if (el.objectId === notesShapeId && el.shape?.text?.textElements) {
            const textLength = el.shape.text.textElements
              .filter((te: any) => te.textRun?.content)
              .map((te: any) => te.textRun?.content?.length || 0)
              .reduce((a: number, b: number) => a + b, 0);
            if (textLength > 0) {
              hasExistingText = true;
              requests.push(SlidesHelpers.buildDeleteTextRequest(notesShapeId, 0, textLength));
            }
            break;
          }
        }
      }

      // Insert new notes text
      requests.push(SlidesHelpers.buildInsertTextRequest(notesShapeId, args.notes, 0));

      await SlidesHelpers.executeBatchUpdate(slides, args.presentationId, requests);

      return JSON.stringify({
        success: true,
        slideId: args.pageObjectId,
        notesShapeId: notesShapeId,
        notesLength: args.notes.length,
      }, null, 2);
    } catch (error: any) {
      log.error(`Error updating speaker notes: ${error.message}`);
      if (error instanceof UserError) throw error;
      throw new UserError(`Failed to update speaker notes: ${error.message}`);
    }
  }
});

server.addTool({
  name: 'moveSlide',
  description: 'Moves a slide to a new position in the presentation.',
  parameters: z.object({
    presentationId: z.string().describe('The ID of the presentation.'),
    pageObjectId: z.string().describe('The object ID of the slide to move.'),
    newIndex: z.number().int().min(0).describe('The new 0-based index position for the slide.'),
  }),
  execute: async (args, { log }) => {
    const slides = await getSlidesClient();
    log.info(`Moving slide ${args.pageObjectId} to index ${args.newIndex}`);

    try {
      const request = SlidesHelpers.buildUpdateSlidesPositionRequest(
        [args.pageObjectId],
        args.newIndex
      );

      await SlidesHelpers.executeBatchUpdate(slides, args.presentationId, [request]);

      return JSON.stringify({
        success: true,
        slideId: args.pageObjectId,
        newIndex: args.newIndex,
      }, null, 2);
    } catch (error: any) {
      log.error(`Error moving slide: ${error.message}`);
      if (error instanceof UserError) throw error;
      throw new UserError(`Failed to move slide: ${error.message}`);
    }
  }
});

server.addTool({
  name: 'insertTextInElement',
  description: 'Inserts or replaces text in a shape or text box element.',
  parameters: z.object({
    presentationId: z.string().describe('The ID of the presentation.'),
    objectId: z.string().describe('The object ID of the shape/text box to insert text into.'),
    text: z.string().describe('The text to insert.'),
    insertionIndex: z.number().int().min(0).optional().describe('Optional index where to insert text (0 for beginning). Omit to replace all text.'),
    replaceAll: z.boolean().optional().default(false).describe('If true, deletes all existing text before inserting new text.'),
  }),
  execute: async (args, { log }) => {
    const slides = await getSlidesClient();
    log.info(`Inserting text into element ${args.objectId}`);

    try {
      const requests: slides_v1.Schema$Request[] = [];

      // If replaceAll, we need to delete existing text first
      // This requires knowing the current text length, which we'd need to fetch
      // For simplicity, we'll delete a large range if replaceAll is true
      if (args.replaceAll) {
        // Delete all text (using a large end index - API handles out-of-bounds)
        requests.push({
          deleteText: {
            objectId: args.objectId,
            textRange: {
              type: 'ALL',
            },
          },
        });
      }

      // Insert the new text
      requests.push(SlidesHelpers.buildInsertTextRequest(
        args.objectId,
        args.text,
        args.replaceAll ? 0 : (args.insertionIndex ?? 0)
      ));

      await SlidesHelpers.executeBatchUpdate(slides, args.presentationId, requests);

      return JSON.stringify({
        success: true,
        objectId: args.objectId,
        textInserted: args.text.length,
        replacedAll: args.replaceAll,
        insertionIndex: args.replaceAll ? 0 : (args.insertionIndex ?? 0),
      }, null, 2);
    } catch (error: any) {
      log.error(`Error inserting text: ${error.message}`);
      if (error instanceof UserError) throw error;
      throw new UserError(`Failed to insert text: ${error.message}`);
    }
  }
});

// ========================================
// === GMAIL TOOLS ===
// ========================================
currentToolGroup = 'gmail';

// --- send_email ---
server.addTool({
  name: 'send_email',
  description: 'Sends a new email with optional attachments. Supports plain text, HTML, and multipart/alternative formats.',
  parameters: SendEmailParameter,
  execute: async (args, { log }) => {
    const gmail = await getGmailClient();
    log.info(`Sending email to: ${args.to.join(', ')}`);

    try {
      const { content, signature } = await GmailHelpers.withSignature(gmail, args.includeSignature, {
        body: args.body,
        htmlBody: args.htmlBody,
        mimeType: args.mimeType,
      });
      const rawEmail = await GmailHelpers.createEmailWithAttachments({
        to: args.to,
        cc: args.cc,
        bcc: args.bcc,
        subject: args.subject,
        ...content,
        attachments: args.attachments,
        inReplyTo: args.inReplyTo,
      });

      const message = await GmailHelpers.sendEmail(gmail, rawEmail, args.threadId);

      return JSON.stringify({
        success: true,
        messageId: message.id,
        threadId: message.threadId,
        to: args.to,
        subject: args.subject,
        attachmentsCount: args.attachments?.length || 0,
        signature,
      }, null, 2);
    } catch (error: any) {
      log.error(`Error sending email: ${error.message}`);
      if (error instanceof UserError) throw error;
      throw new UserError(`Failed to send email: ${error.message}`);
    }
  }
});

// --- draft_email ---
server.addTool({
  name: 'draft_email',
  description: 'Creates a new email draft with optional attachments.',
  parameters: DraftEmailParameter,
  execute: async (args, { log }) => {
    const gmail = await getGmailClient();
    log.info(`Creating draft for: ${args.to.join(', ')}`);

    try {
      const { content, signature } = await GmailHelpers.withSignature(gmail, args.includeSignature, {
        body: args.body,
        htmlBody: args.htmlBody,
        mimeType: args.mimeType,
      });
      const rawEmail = await GmailHelpers.createEmailWithAttachments({
        to: args.to,
        cc: args.cc,
        bcc: args.bcc,
        subject: args.subject,
        ...content,
        attachments: args.attachments,
        inReplyTo: args.inReplyTo,
      });

      const draft = await GmailHelpers.createDraft(gmail, rawEmail, args.threadId);

      return JSON.stringify({
        success: true,
        draftId: draft.id,
        messageId: draft.message?.id,
        to: args.to,
        subject: args.subject,
        signature,
      }, null, 2);
    } catch (error: any) {
      log.error(`Error creating draft: ${error.message}`);
      if (error instanceof UserError) throw error;
      throw new UserError(`Failed to create draft: ${error.message}`);
    }
  }
});

// --- read_email ---
server.addTool({
  name: 'read_email',
  description: 'Retrieves the content of a specific email message including headers, body, and attachment information.',
  parameters: MessageIdParameter,
  execute: async (args, { log }) => {
    const gmail = await getGmailClient();
    log.info(`Reading email: ${args.messageId}`);

    try {
      const message = await GmailHelpers.getMessage(gmail, args.messageId);
      const formatted = GmailHelpers.formatMessage(message);

      return JSON.stringify({
        id: formatted.id,
        threadId: formatted.threadId,
        from: formatted.from,
        to: formatted.to,
        cc: formatted.cc,
        subject: formatted.subject,
        date: formatted.date,
        snippet: GmailHelpers.wrapUntrustedContent(formatted.snippet),
        body: GmailHelpers.wrapUntrustedContent(formatted.body),
        hasHtmlBody: !!formatted.htmlBody,
        attachments: formatted.attachments,
        labels: formatted.labelIds,
        isUnread: formatted.isUnread,
        isStarred: formatted.isStarred,
      }, null, 2);
    } catch (error: any) {
      log.error(`Error reading email: ${error.message}`);
      if (error instanceof UserError) throw error;
      throw new UserError(`Failed to read email: ${error.message}`);
    }
  }
});

// --- search_emails ---
server.addTool({
  name: 'search_emails',
  description: 'Searches for emails using Gmail search syntax (e.g., "from:user@example.com", "is:unread", "subject:meeting").',
  parameters: GmailSearchParameter,
  execute: async (args, { log }) => {
    const gmail = await getGmailClient();
    log.info(`Searching emails with query: ${args.query}`);

    try {
      const results = await GmailHelpers.searchMessages(gmail, {
        query: args.query,
        maxResults: args.maxResults,
        pageToken: args.pageToken,
        includeSpamTrash: args.includeSpamTrash,
      });

      const formattedMessages = results.messages.map(msg => {
        const headers = GmailHelpers.parseEmailHeaders(msg.payload?.headers || []);
        return {
          id: msg.id,
          threadId: msg.threadId,
          from: headers['from'],
          subject: headers['subject'] || '(No Subject)',
          date: headers['date'],
          snippet: GmailHelpers.wrapUntrustedContent(msg.snippet),
          labels: msg.labelIds,
        };
      });

      return JSON.stringify({
        query: args.query,
        resultCount: formattedMessages.length,
        resultSizeEstimate: results.resultSizeEstimate,
        nextPageToken: results.nextPageToken,
        messages: formattedMessages,
      }, null, 2);
    } catch (error: any) {
      log.error(`Error searching emails: ${error.message}`);
      if (error instanceof UserError) throw error;
      throw new UserError(`Failed to search emails: ${error.message}`);
    }
  }
});

// --- triage_inbox ---
server.addTool({
  name: 'triage_inbox',
  description: 'Fetches unread inbox emails with excerpts and rough hints (newsletter, meeting, question, action) in one call. Judge by the text; the hints are only keyword matches.',
  parameters: z.object({
    maxResults: z.number().int().min(1).max(50).optional().default(20),
    query: z.string().optional().describe('Extra Gmail search, e.g. "newer_than:2d".'),
    excerptLength: z.number().int().min(0).max(2000).optional().default(400),
  }),
  execute: async (args, { log }) => {
    const gmail = await getGmailClient();
    log.info(`Triaging inbox (max ${args.maxResults ?? 20})`);
    try {
      const { summary, messages } = await GmailHelpers.triageInbox(gmail, {
        maxResults: args.maxResults ?? 20,
        query: args.query,
        excerptLength: args.excerptLength ?? 400,
      });
      return `${JSON.stringify(summary, null, 2)}\n\n${GmailHelpers.wrapUntrustedContent(JSON.stringify(messages, null, 2))}`;
    } catch (error: any) {
      log.error(`Error triaging inbox: ${error.message}`);
      if (error instanceof UserError) throw error;
      throw new UserError(`Failed to triage inbox: ${error.message}`);
    }
  }
});

// --- modify_email ---
server.addTool({
  name: 'modify_email',
  description: 'Modifies email labels (add or remove). Use to move emails between folders, mark as read/unread, star/unstar.',
  parameters: ModifyLabelsParameter,
  execute: async (args, { log }) => {
    const gmail = await getGmailClient();
    log.info(`Modifying labels for email: ${args.messageId}`);

    try {
      const message = await GmailHelpers.modifyMessageLabels(
        gmail,
        args.messageId,
        args.addLabelIds,
        args.removeLabelIds
      );

      return JSON.stringify({
        success: true,
        messageId: message.id,
        currentLabels: message.labelIds,
        addedLabels: args.addLabelIds || [],
        removedLabels: args.removeLabelIds || [],
      }, null, 2);
    } catch (error: any) {
      log.error(`Error modifying email: ${error.message}`);
      if (error instanceof UserError) throw error;
      throw new UserError(`Failed to modify email: ${error.message}`);
    }
  }
});

// --- download_attachment ---
server.addTool({
  name: 'download_attachment',
  description: 'Downloads an email attachment to a specified location.',
  parameters: DownloadAttachmentParameter,
  execute: async (args, { log }) => {
    const gmail = await getGmailClient();
    log.info(`Downloading attachment ${args.attachmentId} from message ${args.messageId}`);

    try {
      const result = await GmailHelpers.downloadAttachment(
        gmail,
        args.messageId,
        args.attachmentId,
        args.savePath,
        args.filename,
        args.overwrite
      );

      return JSON.stringify({
        success: true,
        savedTo: result.savedTo,
        sizeBytes: result.size,
      }, null, 2);
    } catch (error: any) {
      log.error(`Error downloading attachment: ${error.message}`);
      if (error instanceof UserError) throw error;
      throw new UserError(`Failed to download attachment: ${error.message}`);
    }
  }
});

// --- list_email_labels ---
server.addTool({
  name: 'list_email_labels',
  description: 'Retrieves all available Gmail labels (both system and user-created).',
  parameters: z.object({}),
  execute: async (args, { log }) => {
    const gmail = await getGmailClient();
    log.info('Listing all Gmail labels');

    try {
      const labels = await LabelManager.listLabels(gmail);

      return JSON.stringify({
        totalLabels: labels.length,
        systemLabels: labels.filter(l => l.type === 'system').length,
        userLabels: labels.filter(l => l.type === 'user').length,
        labels: labels,
      }, null, 2);
    } catch (error: any) {
      log.error(`Error listing labels: ${error.message}`);
      throw new UserError(`Failed to list labels: ${error.message}`);
    }
  }
});

// --- create_label ---
server.addTool({
  name: 'create_label',
  description: 'Creates a new Gmail label.',
  parameters: CreateLabelParameter,
  execute: async (args, { log }) => {
    const gmail = await getGmailClient();
    log.info(`Creating label: ${args.name}`);

    try {
      const label = await LabelManager.createLabel(gmail, {
        name: args.name,
        labelListVisibility: args.labelListVisibility,
        messageListVisibility: args.messageListVisibility,
      });

      return JSON.stringify({
        success: true,
        label: label,
      }, null, 2);
    } catch (error: any) {
      log.error(`Error creating label: ${error.message}`);
      if (error instanceof UserError) throw error;
      throw new UserError(`Failed to create label: ${error.message}`);
    }
  }
});

// --- update_label ---
server.addTool({
  name: 'update_label',
  description: 'Updates an existing Gmail label (rename or change visibility).',
  parameters: z.object({
    id: z.string().describe('ID of the label to update.'),
    name: z.string().optional().describe('New name for the label.'),
    labelListVisibility: z.enum(['labelShow', 'labelShowIfUnread', 'labelHide']).optional()
      .describe('Visibility of the label in the label list.'),
    messageListVisibility: z.enum(['show', 'hide']).optional()
      .describe('Whether to show or hide the label in the message list.'),
  }),
  execute: async (args, { log }) => {
    const gmail = await getGmailClient();
    log.info(`Updating label: ${args.id}`);

    try {
      const label = await LabelManager.updateLabel(gmail, args.id, {
        name: args.name,
        labelListVisibility: args.labelListVisibility,
        messageListVisibility: args.messageListVisibility,
      });

      return JSON.stringify({
        success: true,
        label: label,
      }, null, 2);
    } catch (error: any) {
      log.error(`Error updating label: ${error.message}`);
      if (error instanceof UserError) throw error;
      throw new UserError(`Failed to update label: ${error.message}`);
    }
  }
});

// --- delete_label ---
server.addTool({
  name: 'delete_label',
  description: 'Deletes a Gmail label. System labels cannot be deleted.',
  parameters: z.object({
    id: z.string().describe('ID of the label to delete.'),
  }),
  execute: async (args, { log }) => {
    const gmail = await getGmailClient();
    log.info(`Deleting label: ${args.id}`);

    try {
      await LabelManager.deleteLabel(gmail, args.id);

      return JSON.stringify({
        success: true,
        deletedLabelId: args.id,
      }, null, 2);
    } catch (error: any) {
      log.error(`Error deleting label: ${error.message}`);
      if (error instanceof UserError) throw error;
      throw new UserError(`Failed to delete label: ${error.message}`);
    }
  }
});

// --- get_or_create_label ---
server.addTool({
  name: 'get_or_create_label',
  description: 'Gets an existing label by name or creates it if it does not exist. Idempotent operation.',
  parameters: CreateLabelParameter,
  execute: async (args, { log }) => {
    const gmail = await getGmailClient();
    log.info(`Getting or creating label: ${args.name}`);

    try {
      const label = await LabelManager.getOrCreateLabel(gmail, {
        name: args.name,
        labelListVisibility: args.labelListVisibility,
        messageListVisibility: args.messageListVisibility,
      });

      return JSON.stringify({
        success: true,
        label: label,
        created: !!(await LabelManager.findLabelByName(gmail, args.name)),
      }, null, 2);
    } catch (error: any) {
      log.error(`Error getting/creating label: ${error.message}`);
      if (error instanceof UserError) throw error;
      throw new UserError(`Failed to get or create label: ${error.message}`);
    }
  }
});

// --- batch_modify_emails ---
server.addTool({
  name: 'batch_modify_emails',
  description: 'Modifies labels for multiple emails in batches. More efficient than individual modifications.',
  parameters: BatchModifyLabelsParameter,
  execute: async (args, { log }) => {
    const gmail = await getGmailClient();
    log.info(`Batch modifying ${args.messageIds.length} emails`);

    try {
      const result = await GmailHelpers.batchModifyMessages(
        gmail,
        args.messageIds,
        args.addLabelIds,
        args.removeLabelIds,
        args.batchSize
      );

      return JSON.stringify({
        success: result.errors.length === 0,
        totalMessages: args.messageIds.length,
        processedCount: result.processed,
        errors: result.errors,
        addedLabels: args.addLabelIds || [],
        removedLabels: args.removeLabelIds || [],
      }, null, 2);
    } catch (error: any) {
      log.error(`Error batch modifying emails: ${error.message}`);
      throw new UserError(`Failed to batch modify emails: ${error.message}`);
    }
  }
});

// --- batch_trash_emails ---
server.addTool({
  name: 'batch_trash_emails',
  description: 'Moves multiple emails to trash, where untrash_email can restore them.',
  parameters: BatchTrashParameter,
  execute: async (args, { log }) => {
    const gmail = await getGmailClient();
    log.info(`Moving ${args.messageIds.length} emails to trash`);

    try {
      const result = await GmailHelpers.batchTrashMessages(gmail, args.messageIds);

      return JSON.stringify({
        success: result.failed.length === 0,
        totalMessages: result.total,
        trashedCount: result.trashed,
        failed: result.failed,
        canRestore: true,
      }, null, 2);
    } catch (error: any) {
      log.error(`Error batch trashing emails: ${error.message}`);
      throw new UserError(`Failed to batch trash emails: ${error.message}`);
    }
  }
});

// --- create_filter ---
server.addTool({
  name: 'create_filter',
  description: 'Creates a new Gmail filter with custom criteria and actions.',
  parameters: CreateFilterParameter,
  execute: async (args, { log }) => {
    const gmail = await getGmailClient();
    log.info('Creating new Gmail filter');

    try {
      const filter = await FilterManager.createFilter(gmail, args.criteria, args.action);

      return JSON.stringify({
        success: true,
        filter: filter,
      }, null, 2);
    } catch (error: any) {
      log.error(`Error creating filter: ${error.message}`);
      if (error instanceof UserError) throw error;
      throw new UserError(`Failed to create filter: ${error.message}`);
    }
  }
});

// --- list_filters ---
server.addTool({
  name: 'list_filters',
  description: 'Retrieves all Gmail filters.',
  parameters: z.object({}),
  execute: async (args, { log }) => {
    const gmail = await getGmailClient();
    log.info('Listing all Gmail filters');

    try {
      const filters = await FilterManager.listFilters(gmail);

      return JSON.stringify({
        totalFilters: filters.length,
        filters: filters,
      }, null, 2);
    } catch (error: any) {
      log.error(`Error listing filters: ${error.message}`);
      throw new UserError(`Failed to list filters: ${error.message}`);
    }
  }
});

// --- get_filter ---
server.addTool({
  name: 'get_filter',
  description: 'Gets details of a specific Gmail filter.',
  parameters: FilterIdParameter,
  execute: async (args, { log }) => {
    const gmail = await getGmailClient();
    log.info(`Getting filter: ${args.filterId}`);

    try {
      const filter = await FilterManager.getFilter(gmail, args.filterId);

      return JSON.stringify({
        filter: filter,
      }, null, 2);
    } catch (error: any) {
      log.error(`Error getting filter: ${error.message}`);
      if (error instanceof UserError) throw error;
      throw new UserError(`Failed to get filter: ${error.message}`);
    }
  }
});

// --- delete_filter ---
server.addTool({
  name: 'delete_filter',
  description: 'Deletes a Gmail filter.',
  parameters: FilterIdParameter,
  execute: async (args, { log }) => {
    const gmail = await getGmailClient();
    log.info(`Deleting filter: ${args.filterId}`);

    try {
      await FilterManager.deleteFilter(gmail, args.filterId);

      return JSON.stringify({
        success: true,
        deletedFilterId: args.filterId,
      }, null, 2);
    } catch (error: any) {
      log.error(`Error deleting filter: ${error.message}`);
      if (error instanceof UserError) throw error;
      throw new UserError(`Failed to delete filter: ${error.message}`);
    }
  }
});

// --- create_filter_from_template ---
server.addTool({
  name: 'create_filter_from_template',
  description: 'Creates a filter using a pre-defined template for common scenarios (fromSender, withSubject, withAttachments, largeEmails, containingText, mailingList).',
  parameters: FilterTemplateParameter,
  execute: async (args, { log }) => {
    const gmail = await getGmailClient();
    log.info(`Creating filter from template: ${args.template}`);

    try {
      const filter = await FilterManager.createFilterFromTemplate(
        gmail,
        args.template,
        args.parameters
      );

      return JSON.stringify({
        success: true,
        template: args.template,
        filter: filter,
      }, null, 2);
    } catch (error: any) {
      log.error(`Error creating filter from template: ${error.message}`);
      if (error instanceof UserError) throw error;
      throw new UserError(`Failed to create filter: ${error.message}`);
    }
  }
});

// --- get_thread ---
server.addTool({
  name: 'get_thread',
  description: 'Gets a full email conversation thread with all messages.',
  parameters: ThreadIdParameter,
  execute: async (args, { log }) => {
    const gmail = await getGmailClient();
    log.info(`Getting thread: ${args.threadId}`);

    try {
      const thread = await GmailHelpers.getThread(gmail, args.threadId);

      const formattedMessages = (thread.messages || []).map(msg => {
        const formatted = GmailHelpers.formatMessage(msg);
        return {
          id: formatted.id,
          from: formatted.from,
          to: formatted.to,
          subject: formatted.subject,
          date: formatted.date,
          snippet: GmailHelpers.wrapUntrustedContent(formatted.snippet),
          body: GmailHelpers.wrapUntrustedContent(formatted.body),
          attachments: formatted.attachments.length,
        };
      });

      return JSON.stringify({
        threadId: thread.id,
        messageCount: formattedMessages.length,
        messages: formattedMessages,
      }, null, 2);
    } catch (error: any) {
      log.error(`Error getting thread: ${error.message}`);
      if (error instanceof UserError) throw error;
      throw new UserError(`Failed to get thread: ${error.message}`);
    }
  }
});

// --- list_threads ---
server.addTool({
  name: 'list_threads',
  description: 'Lists email threads with optional search query.',
  parameters: z.object({
    query: z.string().optional().describe('Gmail search query to filter threads.'),
    maxResults: z.number().int().min(1).max(500).optional().default(10)
      .describe('Maximum number of threads to return.'),
    pageToken: z.string().optional().describe('Page token for pagination.'),
    includeSpamTrash: z.boolean().optional().default(false)
      .describe('Include threads from SPAM and TRASH.'),
  }),
  execute: async (args, { log }) => {
    const gmail = await getGmailClient();
    log.info(`Listing threads${args.query ? ` with query: ${args.query}` : ''}`);

    try {
      const result = await GmailHelpers.listThreads(gmail, {
        query: args.query,
        maxResults: args.maxResults,
        pageToken: args.pageToken,
        includeSpamTrash: args.includeSpamTrash,
      });

      return JSON.stringify({
        threadCount: result.threads.length,
        resultSizeEstimate: result.resultSizeEstimate,
        nextPageToken: result.nextPageToken,
        threads: result.threads.map(t => ({
          id: t.id,
          snippet: t.snippet,
          historyId: t.historyId,
        })),
      }, null, 2);
    } catch (error: any) {
      log.error(`Error listing threads: ${error.message}`);
      throw new UserError(`Failed to list threads: ${error.message}`);
    }
  }
});

// --- reply_to_email ---
server.addTool({
  name: 'reply_to_email',
  description: 'Sends a reply to an existing email, maintaining the conversation thread.',
  parameters: z.object({
    messageId: z.string().describe('ID of the message to reply to.'),
    body: z.string().describe('Reply message body.'),
    htmlBody: z.string().optional().describe('HTML version of the reply body.'),
    mimeType: z.enum(['text/plain', 'text/html', 'multipart/alternative']).optional().default('text/plain')
      .describe('Content type of the reply.'),
    cc: z.array(z.string().email()).optional().describe('Additional CC recipients.'),
    bcc: z.array(z.string().email()).optional().describe('BCC recipients.'),
    attachments: z.array(z.string()).optional().describe('File paths to attach.'),
    replyAll: z.boolean().optional().default(false).describe('Reply to all recipients.'),
  }).merge(EmailSignatureParameter),
  execute: async (args, { log }) => {
    const gmail = await getGmailClient();
    log.info(`Replying to message: ${args.messageId}`);

    try {
      // Get original message to extract headers
      const originalMessage = await GmailHelpers.getMessage(gmail, args.messageId, 'metadata');
      const headers = GmailHelpers.parseEmailHeaders(originalMessage.payload?.headers || []);

      const to = GmailHelpers.buildReplyRecipients(headers['from'], headers['to'], args.replyAll);

      const subject = headers['subject']?.startsWith('Re:')
        ? headers['subject']
        : `Re: ${headers['subject'] || ''}`;

      const messageId = headers['message-id'];

      const { content, signature } = await GmailHelpers.withSignature(gmail, args.includeSignature, {
        body: args.body,
        htmlBody: args.htmlBody,
        mimeType: args.mimeType,
      });
      const rawEmail = await GmailHelpers.createEmailWithAttachments({
        to,
        cc: args.cc,
        bcc: args.bcc,
        subject,
        ...content,
        attachments: args.attachments,
        inReplyTo: messageId,
      });

      const message = await GmailHelpers.sendEmail(gmail, rawEmail, originalMessage.threadId || undefined);

      return JSON.stringify({
        success: true,
        messageId: message.id,
        threadId: message.threadId,
        inReplyTo: args.messageId,
        to: to,
        subject: subject,
        signature,
      }, null, 2);
    } catch (error: any) {
      log.error(`Error replying to email: ${error.message}`);
      if (error instanceof UserError) throw error;
      throw new UserError(`Failed to reply to email: ${error.message}`);
    }
  }
});

// --- forward_email ---
server.addTool({
  name: 'forward_email',
  description: 'Forwards an email to new recipients.',
  parameters: z.object({
    messageId: z.string().describe('ID of the message to forward.'),
    to: z.array(z.string().email()).describe('Recipients to forward to.'),
    additionalMessage: z.string().optional().describe('Additional message to include with the forward.'),
    cc: z.array(z.string().email()).optional().describe('CC recipients.'),
    bcc: z.array(z.string().email()).optional().describe('BCC recipients.'),
  }).merge(EmailSignatureParameter),
  execute: async (args, { log }) => {
    const gmail = await getGmailClient();
    log.info(`Forwarding message ${args.messageId} to: ${args.to.join(', ')}`);

    try {
      // Get original message
      const originalMessage = await GmailHelpers.getMessage(gmail, args.messageId);
      const formatted = GmailHelpers.formatMessage(originalMessage);

      const subject = formatted.subject.startsWith('Fwd:')
        ? formatted.subject
        : `Fwd: ${formatted.subject}`;

      let body = `---------- Forwarded message ---------\n`;
      body += `From: ${formatted.from}\n`;
      body += `Date: ${formatted.date}\n`;
      body += `Subject: ${formatted.subject}\n`;
      body += `To: ${formatted.to}\n\n`;
      body += formatted.body;

      const { content, signature } = await GmailHelpers.withSignature(
        gmail,
        args.includeSignature,
        { body: args.additionalMessage ?? '', mimeType: 'text/plain' },
        body
      );
      const rawEmail = GmailHelpers.createSimpleEmail({
        to: args.to,
        cc: args.cc,
        bcc: args.bcc,
        subject,
        ...content,
      });

      const message = await GmailHelpers.sendEmail(gmail, rawEmail);

      return JSON.stringify({
        success: true,
        messageId: message.id,
        threadId: message.threadId,
        forwardedFrom: args.messageId,
        to: args.to,
        subject: subject,
        signature,
      }, null, 2);
    } catch (error: any) {
      log.error(`Error forwarding email: ${error.message}`);
      if (error instanceof UserError) throw error;
      throw new UserError(`Failed to forward email: ${error.message}`);
    }
  }
});

// --- trash_email ---
server.addTool({
  name: 'trash_email',
  description: 'Moves an email to trash. Can be restored using untrash_email.',
  parameters: MessageIdParameter,
  execute: async (args, { log }) => {
    const gmail = await getGmailClient();
    log.info(`Moving to trash: ${args.messageId}`);

    try {
      const message = await GmailHelpers.trashMessage(gmail, args.messageId);

      return JSON.stringify({
        success: true,
        messageId: message.id,
        action: 'moved_to_trash',
        canRestore: true,
      }, null, 2);
    } catch (error: any) {
      log.error(`Error trashing email: ${error.message}`);
      if (error instanceof UserError) throw error;
      throw new UserError(`Failed to trash email: ${error.message}`);
    }
  }
});

// --- untrash_email ---
server.addTool({
  name: 'untrash_email',
  description: 'Restores an email from trash.',
  parameters: MessageIdParameter,
  execute: async (args, { log }) => {
    const gmail = await getGmailClient();
    log.info(`Restoring from trash: ${args.messageId}`);

    try {
      const message = await GmailHelpers.untrashMessage(gmail, args.messageId);

      return JSON.stringify({
        success: true,
        messageId: message.id,
        action: 'restored_from_trash',
        currentLabels: message.labelIds,
      }, null, 2);
    } catch (error: any) {
      log.error(`Error untrashing email: ${error.message}`);
      if (error instanceof UserError) throw error;
      throw new UserError(`Failed to untrash email: ${error.message}`);
    }
  }
});

// --- archive_email ---
server.addTool({
  name: 'archive_email',
  description: 'Archives an email by removing it from the inbox (keeps in "All Mail").',
  parameters: MessageIdParameter,
  execute: async (args, { log }) => {
    const gmail = await getGmailClient();
    log.info(`Archiving email: ${args.messageId}`);

    try {
      const message = await GmailHelpers.modifyMessageLabels(
        gmail,
        args.messageId,
        undefined,
        ['INBOX']
      );

      return JSON.stringify({
        success: true,
        messageId: message.id,
        action: 'archived',
        currentLabels: message.labelIds,
      }, null, 2);
    } catch (error: any) {
      log.error(`Error archiving email: ${error.message}`);
      if (error instanceof UserError) throw error;
      throw new UserError(`Failed to archive email: ${error.message}`);
    }
  }
});

// --- mark_as_read ---
server.addTool({
  name: 'mark_as_read',
  description: 'Marks an email as read.',
  parameters: MessageIdParameter,
  execute: async (args, { log }) => {
    const gmail = await getGmailClient();
    log.info(`Marking as read: ${args.messageId}`);

    try {
      const message = await GmailHelpers.modifyMessageLabels(
        gmail,
        args.messageId,
        undefined,
        ['UNREAD']
      );

      return JSON.stringify({
        success: true,
        messageId: message.id,
        action: 'marked_as_read',
      }, null, 2);
    } catch (error: any) {
      log.error(`Error marking as read: ${error.message}`);
      if (error instanceof UserError) throw error;
      throw new UserError(`Failed to mark as read: ${error.message}`);
    }
  }
});

// --- mark_as_unread ---
server.addTool({
  name: 'mark_as_unread',
  description: 'Marks an email as unread.',
  parameters: MessageIdParameter,
  execute: async (args, { log }) => {
    const gmail = await getGmailClient();
    log.info(`Marking as unread: ${args.messageId}`);

    try {
      const message = await GmailHelpers.modifyMessageLabels(
        gmail,
        args.messageId,
        ['UNREAD'],
        undefined
      );

      return JSON.stringify({
        success: true,
        messageId: message.id,
        action: 'marked_as_unread',
      }, null, 2);
    } catch (error: any) {
      log.error(`Error marking as unread: ${error.message}`);
      if (error instanceof UserError) throw error;
      throw new UserError(`Failed to mark as unread: ${error.message}`);
    }
  }
});

// --- get_user_profile ---
server.addTool({
  name: 'get_user_profile',
  description: 'Gets the authenticated Gmail user profile (email address and message counts).',
  parameters: z.object({}),
  execute: async (args, { log }) => {
    const gmail = await getGmailClient();
    log.info('Getting user profile');

    try {
      const profile = await GmailHelpers.getUserProfile(gmail);

      return JSON.stringify({
        emailAddress: profile.emailAddress,
        messagesTotal: profile.messagesTotal,
        threadsTotal: profile.threadsTotal,
        historyId: profile.historyId,
      }, null, 2);
    } catch (error: any) {
      log.error(`Error getting profile: ${error.message}`);
      throw new UserError(`Failed to get user profile: ${error.message}`);
    }
  }
});

// --- list_drafts ---
server.addTool({
  name: 'list_drafts',
  description: 'Lists all email drafts.',
  parameters: z.object({
    maxResults: z.number().int().min(1).max(500).optional().default(10)
      .describe('Maximum number of drafts to return.'),
    pageToken: z.string().optional().describe('Page token for pagination.'),
  }),
  execute: async (args, { log }) => {
    const gmail = await getGmailClient();
    log.info('Listing drafts');

    try {
      const result = await GmailHelpers.listDrafts(gmail, {
        maxResults: args.maxResults,
        pageToken: args.pageToken,
      });

      return JSON.stringify({
        draftCount: result.drafts.length,
        nextPageToken: result.nextPageToken,
        drafts: result.drafts.map(d => ({
          id: d.id,
          messageId: d.message?.id,
        })),
      }, null, 2);
    } catch (error: any) {
      log.error(`Error listing drafts: ${error.message}`);
      throw new UserError(`Failed to list drafts: ${error.message}`);
    }
  }
});

// --- get_draft ---
server.addTool({
  name: 'get_draft',
  description: 'Gets the content of a specific draft.',
  parameters: DraftIdParameter,
  execute: async (args, { log }) => {
    const gmail = await getGmailClient();
    log.info(`Getting draft: ${args.draftId}`);

    try {
      const draft = await GmailHelpers.getDraft(gmail, args.draftId);
      const formatted = draft.message ? GmailHelpers.formatMessage(draft.message) : null;

      return JSON.stringify({
        draftId: draft.id,
        message: formatted ? {
          to: formatted.to,
          cc: formatted.cc,
          subject: formatted.subject,
          body: formatted.body,
          attachments: formatted.attachments,
        } : null,
      }, null, 2);
    } catch (error: any) {
      log.error(`Error getting draft: ${error.message}`);
      if (error instanceof UserError) throw error;
      throw new UserError(`Failed to get draft: ${error.message}`);
    }
  }
});

// --- update_draft ---
server.addTool({
  name: 'update_draft',
  description: 'Changes the parts of a draft you pass and keeps the rest, including its conversation and attachments. A new body replaces all the text; if the draft has an HTML version, it is rebuilt from body unless you pass htmlBody too.',
  parameters: z.object({
    draftId: z.string().describe('ID of the draft to update.'),
    to: z.array(z.string().email()).optional(),
    cc: z.array(z.string().email()).optional().describe('[] removes all.'),
    bcc: z.array(z.string().email()).optional().describe('[] removes all.'),
    subject: z.string().optional(),
    body: z.string().optional(),
    htmlBody: z.string().optional(),
    mimeType: z.enum(['text/plain', 'text/html', 'multipart/alternative']).optional()
      .describe('text/html if body is HTML.'),
    attachments: z.array(z.string()).optional().describe('File paths to add.'),
    keepAttachments: z.boolean().optional().default(true).describe('Keep files already attached.'),
  }),
  execute: async (args, { log }) => {
    const gmail = await getGmailClient();
    log.info(`Updating draft: ${args.draftId}`);

    try {
      const { draftId, ...changes } = args;
      const { draft, attachmentsCount, inlineImagesRemoved, bodyNote } = await GmailHelpers.editDraft(gmail, draftId, changes);

      return JSON.stringify({
        success: true,
        draftId: draft.id,
        messageId: draft.message?.id,
        threadId: draft.message?.threadId,
        attachmentsCount,
        bodyNote,
        ...(inlineImagesRemoved.length ? { inlineImagesRemoved } : {}),
      }, null, 2);
    } catch (error: any) {
      log.error(`Error updating draft: ${error.message}`);
      if (error instanceof UserError) throw error;
      throw new UserError(`Failed to update draft: ${error.message}`);
    }
  }
});

// --- delete_draft ---
server.addTool({
  name: 'delete_draft',
  description: 'Deletes a draft. This action cannot be undone.',
  parameters: DraftIdParameter,
  execute: async (args, { log }) => {
    const gmail = await getGmailClient();
    log.info(`Deleting draft: ${args.draftId}`);

    try {
      await GmailHelpers.deleteDraft(gmail, args.draftId);

      return JSON.stringify({
        success: true,
        deletedDraftId: args.draftId,
      }, null, 2);
    } catch (error: any) {
      log.error(`Error deleting draft: ${error.message}`);
      if (error instanceof UserError) throw error;
      throw new UserError(`Failed to delete draft: ${error.message}`);
    }
  }
});

// --- send_draft ---
server.addTool({
  name: 'send_draft',
  description: 'Sends an existing draft as an email.',
  parameters: DraftIdParameter,
  execute: async (args, { log }) => {
    const gmail = await getGmailClient();
    log.info(`Sending draft: ${args.draftId}`);

    try {
      const message = await GmailHelpers.sendDraft(gmail, args.draftId);

      return JSON.stringify({
        success: true,
        messageId: message.id,
        threadId: message.threadId,
        sentDraftId: args.draftId,
      }, null, 2);
    } catch (error: any) {
      log.error(`Error sending draft: ${error.message}`);
      if (error instanceof UserError) throw error;
      throw new UserError(`Failed to send draft: ${error.message}`);
    }
  }
});

// ========================================
// === END GMAIL TOOLS ===
// ========================================

// --- Server Startup ---
async function startServer() {
try {
console.error("Starting Ultimate Google Docs, Sheets & Slides MCP server...");

      // Transport is selectable via MCP_TRANSPORT env var.
      //   MCP_TRANSPORT=httpStream  → HTTP streaming (for remote hosting)
      //   unset / stdio            → stdio (default, spawned-by-client model)
      // When httpStream: MCP_PORT (default 8787) controls the listen port.
      await McpTransport.startConfiguredTransport(server, process.env, console.error);
      if (process.env.MCP_TRANSPORT !== 'httpStream') {
        // Parent (Claude Code) closed the stdio pipe → no client left, exit cleanly.
        // Without this, orphaned servers stay alive forever after the parent dies.
        process.stdin.on('end', () => {
          console.error('stdin closed (parent disconnected) — exiting');
          process.exit(0);
        });
        process.stdin.on('error', (err: NodeJS.ErrnoException) => {
          console.error('stdin error — exiting:', err.code || err.message);
          process.exit(0);
        });
      }

      // Sign in after the transport is up, so a login problem never stops the server:
      // tools stay listed and report the problem when called.
      void startGoogleClientInitialization().catch((error: unknown) => {
        const message = error instanceof Error ? error.message : String(error);
        console.error(`${message} The server is still running; tool calls will retry.`);
      });

      // Honor explicit termination signals on both transports
      process.on('SIGTERM', () => process.exit(0));
      process.on('SIGHUP', () => process.exit(0));
      process.on('SIGINT', () => process.exit(0));

      // Log that error handling has been enabled
      console.error('Process-level error handling configured to prevent crashes from timeout errors.');

} catch(startError: any) {
console.error("FATAL: Server failed to start:", startError.message || startError);
process.exit(1);
}
}

startServer(); // Removed .catch here, let errors propagate if startup fails critically
