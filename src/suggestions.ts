// src/suggestions.ts
//
// Suggested edits for Google Docs. Tools listed in SUGGESTABLE_TOOLS gain a
// `suggest` parameter (default true) and run inside an async context that
// executeBatchUpdate reads, so every batch a tool sends carries
// writeControl.writeMode = 'SUGGEST'. Adapted from a-bonus/google-docs-mcp.
import { AsyncLocalStorage } from 'node:async_hooks';
import { UserError } from 'fastmcp';
import type { docs_v1 } from 'googleapis';
import { z } from 'zod';

interface SuggestContext {
  states: (string | null | undefined)[];
}

const suggestContext = new AsyncLocalStorage<SuggestContext | null>();

/**
 * Tools that edit the content of an existing Doc. Tools missing here always edit
 * directly: addTab, renameTab and updateTableColumnWidth (the API refuses them as
 * suggestions), cloneTable (it copies column widths), addComment (a comment is not an
 * edit), and tools that create a Doc.
 */
export const SUGGESTABLE_TOOLS: ReadonlySet<string> = new Set([
  'appendToGoogleDoc',
  'replaceDocumentWithMarkdown',
  'appendMarkdownToGoogleDoc',
  'replaceRangeWithMarkdown',
  'insertText',
  'replaceAllText',
  'deleteRange',
  'applyTextStyle',
  'modifyText',
  'batchApplyTextStyle',
  'applyParagraphStyle',
  'insertTable',
  'insertTableWithData',
  'replaceTableRowData',
  'updateTableBorders',
  'updateTableRowStyle',
  'updateTableCellStyle',
  'editTableCell',
  'insertDocTableRow',
  'deleteDocTableRow',
  'mergeDocTableCells',
  'unmergeDocTableCells',
  'insertPageBreak',
  'insertSectionBreak',
  'updateSectionStyle',
  'setHeaderOrFooter',
  'insertFootnote',
  'insertImageFromUrl',
  'insertLocalImage',
  'formatMatchingText',
  'fixListFormatting',
  'insertDateChip',
  'insertPerson',
  'insertRichLink',
  'insertFormattedContent',
  'replaceDocumentContent',
  'updateDocumentSection',
]);

/** True while the running tool call must write suggestions instead of direct edits. */
export function isSuggesting(): boolean {
  return !!suggestContext.getStore();
}

/** Adds writeMode to one batch. Called per batch so a split write never turns live. */
export function applySuggestMode(
  writeControl?: docs_v1.Schema$WriteControl
): docs_v1.Schema$WriteControl | undefined {
  return isSuggesting() ? { ...writeControl, writeMode: 'SUGGEST' } : writeControl;
}

/** Records whether the API confirmed that one batch was saved as suggestions. */
export function recordSuggestState(response: docs_v1.Schema$BatchUpdateDocumentResponse): void {
  suggestContext.getStore()?.states.push(response?.commentUpdateState);
}

export function describeSuggestStates(states: (string | null | undefined)[]): string {
  if (states.length === 0) return '';
  const unsaved = states.filter((s) => s !== 'ALL_SAVED' && s !== 'NO_UPDATES_REQUESTED');
  if (unsaved.length > 0) {
    return (
      `\n\nWARNING: Google did not confirm these edits were saved as suggestions (${unsaved[0] ?? 'no status returned'}). ` +
      'They may be live. Check with listSuggestions and tell the user.'
    );
  }
  if (!states.includes('ALL_SAVED')) return '\n\nNo suggestions were needed: nothing changed.';
  return (
    '\n\nSaved as suggestions, not applied: the user can accept or reject them in the Doc. ' +
    'Normal reads show the text without them.'
  );
}

/** Runs fn so that every executeBatchUpdate inside it writes suggestions. */
export async function runSuggesting(fn: () => Promise<string>): Promise<string> {
  const context: SuggestContext = { states: [] };
  const result = await suggestContext.run(context, fn);
  return result + describeSuggestStates(context.states);
}

/** Adds the suggest parameter to a tool and routes its execute through it. */
export function withSuggestMode<T extends { parameters?: any; execute: any }>(tool: T): T {
  const execute = tool.execute;
  return {
    ...tool,
    parameters: tool.parameters.safeExtend({
      suggest: z
        .boolean()
        .optional()
        .default(true)
        .describe('false edits directly; only if the user asks.'),
    }),
    execute: async (args: any, context: any) => {
      const { suggest, ...rest } = args;
      if (suggest === false) return execute(rest, context);
      return runSuggesting(() => execute(rest, context));
    },
  };
}

// --- Reading pending suggestions ---

export interface PendingSuggestion {
  id: string;
  summary: string;
  author?: string;
  created?: string;
}

/** Lists open suggestions across all tabs, headers, footers and footnotes. */
export async function fetchPendingSuggestions(
  docs: docs_v1.Docs,
  documentId: string
): Promise<PendingSuggestion[]> {
  const res = await docs.documents.get({
    documentId,
    includeTabsContent: true,
    suggestionsViewMode: 'SUGGESTIONS_INLINE',
    commentsViewMode: 'COMMENTS_VIEW_MODE_INCLUDED',
    fields: 'suggestions',
  });
  return (res.data.suggestions ?? [])
    .filter((thread) => thread.status === 'OPEN' && !!thread.suggestionId)
    .map((thread) => ({
      id: thread.suggestionId!,
      summary: thread.summaryText ?? '(no summary)',
      author: thread.headPost?.author?.displayName ?? undefined,
      created: thread.headPost?.createTime ?? undefined,
    }));
}

const ACTION_KEYS = {
  accept: 'acceptSuggestion',
  reject: 'rejectSuggestion',
  delete: 'deleteSuggestion',
} as const;

export type SuggestionAction = keyof typeof ACTION_KEYS;

export function buildSuggestionRequests(
  action: SuggestionAction,
  suggestionIds: string[]
): docs_v1.Schema$Request[] {
  if (suggestionIds.length === 0) throw new UserError('No suggestion IDs were given.');
  return suggestionIds.map((suggestionId) => ({ [ACTION_KEYS[action]]: { suggestionId } }));
}

/** Marks suggested text in reads: {++added++} and {--removed--}. */
export function markSuggestedText(text: string, textRun: docs_v1.Schema$TextRun): string {
  let marked = text;
  if (textRun.suggestedInsertionIds?.length) marked = `{++${marked}++}`;
  if (textRun.suggestedDeletionIds?.length) marked = `{--${marked}--}`;
  return marked;
}
