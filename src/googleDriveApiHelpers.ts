// src/googleDriveApiHelpers.ts
import { createReadStream, readFileSync, statSync, writeFileSync } from 'node:fs';
import { extname } from 'node:path';
import { Readable } from 'node:stream';
import { inflateRawSync } from 'node:zlib';
import { UserError } from 'fastmcp';
import { docs_v1, drive_v3 } from 'googleapis';
import { executeBatchUpdate, getAllTabs, SUGGESTIONS_VIEW_MODE } from './googleDocsApiHelpers.js';
import { assertDestinationNotSymlink, assertDownloadDirectory, resolveSafeDownloadPath } from './googleGmailApiHelpers.js';
import { buildSuggestionRequests, fetchPendingSuggestions } from './suggestions.js';

/**
 * Returns a single-quoted Drive `q` literal with `\` then `'` escaped.
 */
export function driveQueryQuoted(value: string): string {
  return "'" + value.replace(/\\/g, '\\\\').replace(/'/g, "\\'") + "'";
}

/**
 * Lists every permission on a file, including inherited shared-drive roles,
 * paging through nextPageToken so results are not truncated at 100 ACLs.
 */
export async function listAllFilePermissions(
  drive: drive_v3.Drive,
  fileId: string
): Promise<drive_v3.Schema$Permission[]> {
  const permissions: drive_v3.Schema$Permission[] = [];
  let pageToken: string | undefined;
  do {
    const response = await drive.permissions.list({
      fileId,
      fields: 'nextPageToken,permissions(id,type,role,emailAddress,displayName,domain,permissionDetails)',
      supportsAllDrives: true,
      pageToken,
    });
    if (response.data.permissions) {
      permissions.push(...response.data.permissions);
    }
    pageToken = response.data.nextPageToken || undefined;
  } while (pageToken);
  return permissions;
}

export function formatFilePermissions(permissions: drive_v3.Schema$Permission[]): string {
  if (permissions.length === 0) {
    return 'No permissions found for this file.';
  }
  let result = `File has ${permissions.length} permission(s):\n\n`;
  permissions.forEach((perm, index) => {
    result += `${index + 1}. **${perm.role}** — `;
    if (perm.type === 'anyone') {
      result += 'Anyone with the link';
    } else if (perm.type === 'domain') {
      result += `Domain: ${perm.domain}`;
    } else {
      result += `${perm.displayName || 'Unknown'} (${perm.emailAddress || 'no email'})`;
    }
    result += ` [type: ${perm.type}]\n`;
    if (perm.permissionDetails && perm.permissionDetails.length > 0) {
      const details = perm.permissionDetails.map((detail) => {
        const origin = detail.inherited
          ? (detail.inheritedFrom ? `inherited from ${detail.inheritedFrom}` : 'inherited')
          : 'direct';
        return `${detail.role || 'unknown'} (${detail.permissionType || 'unknown'}, ${origin})`;
      }).join('; ');
      result += `   permissionDetails: ${details}\n`;
    }
  });
  return result;
}

// --- Plain-text files (.md and similar) ---
const TEXT_FILE_FIELDS = 'id,name,mimeType,size,webViewLink,modifiedTime';

/** Files uploaded without a type arrive as octet-stream, so a .md name counts too. */
function isTextFile(file: drive_v3.Schema$File): boolean {
  return (file.mimeType || '').startsWith('text/') || /\.(md|markdown)$/i.test(file.name || '');
}

async function getTextFile(drive: drive_v3.Drive, fileId: string): Promise<drive_v3.Schema$File> {
  const { data: file } = await drive.files.get({
    fileId,
    fields: TEXT_FILE_FIELDS,
    supportsAllDrives: true,
  });
  if (file.mimeType?.startsWith('application/vnd.google-apps.')) {
    throw new UserError(`"${file.name}" is a Google file (${file.mimeType}), not a plain-text file. Use the Docs, Sheets or Slides tools.`);
  }
  if (!isTextFile(file)) {
    throw new UserError(`"${file.name}" is not a plain-text file (${file.mimeType}).`);
  }
  return file;
}

async function getTextContent(drive: drive_v3.Drive, fileId: string): Promise<string> {
  const response = await drive.files.get(
    { fileId, alt: 'media', supportsAllDrives: true },
    { responseType: 'arraybuffer' }
  );
  return Buffer.from(response.data as unknown as ArrayBuffer).toString('utf8');
}

export async function createMarkdownFile(
  drive: drive_v3.Drive,
  name: string,
  content: string,
  parentFolderId?: string
): Promise<drive_v3.Schema$File> {
  const trimmed = name.trim();
  if (!trimmed) throw new UserError('The file name is empty.');
  const response = await drive.files.create({
    requestBody: {
      name: /\.(md|markdown)$/i.test(trimmed) ? trimmed : `${trimmed}.md`,
      mimeType: 'text/markdown',
      ...(parentFolderId ? { parents: [parentFolderId] } : {}),
    },
    media: { mimeType: 'text/markdown', body: Readable.from([content]) },
    fields: TEXT_FILE_FIELDS,
    supportsAllDrives: true,
  });
  return response.data;
}

export async function readTextFile(
  drive: drive_v3.Drive,
  fileId: string
): Promise<{ file: drive_v3.Schema$File; content: string }> {
  const file = await getTextFile(drive, fileId);
  return { file, content: await getTextContent(drive, fileId) };
}

export async function updateTextFile(
  drive: drive_v3.Drive,
  fileId: string,
  content: string,
  append: boolean
): Promise<drive_v3.Schema$File> {
  const file = await getTextFile(drive, fileId);
  const next = append ? (await getTextContent(drive, fileId)) + content : content;
  const response = await drive.files.update({
    fileId,
    // Keep the existing type so a .txt or .csv is not turned into markdown.
    media: { mimeType: file.mimeType || 'text/markdown', body: Readable.from([next]) },
    fields: TEXT_FILE_FIELDS,
    supportsAllDrives: true,
  });
  return response.data;
}

// --- Local files ---
export const UPLOAD_MIME_TYPES: Record<string, string> = {
  '.pdf': 'application/pdf',
  '.doc': 'application/msword',
  '.docx': 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  '.xls': 'application/vnd.ms-excel',
  '.xlsx': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  '.ppt': 'application/vnd.ms-powerpoint',
  '.pptx': 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
  '.txt': 'text/plain',
  '.md': 'text/markdown',
  '.csv': 'text/csv',
  '.jpg': 'image/jpeg',
  '.jpeg': 'image/jpeg',
  '.png': 'image/png',
  '.gif': 'image/gif',
  '.svg': 'image/svg+xml',
  '.webp': 'image/webp',
  '.zip': 'application/zip',
  '.mp4': 'video/mp4',
  '.mp3': 'audio/mpeg',
};

const GOOGLE_CONVERSIONS: Record<string, { mimeType: string; label: string }> = {
  '.docx': { mimeType: 'application/vnd.google-apps.document', label: 'Google Doc' },
  '.xlsx': { mimeType: 'application/vnd.google-apps.spreadsheet', label: 'Google Sheet' },
  '.csv': { mimeType: 'application/vnd.google-apps.spreadsheet', label: 'Google Sheet' },
  '.pptx': { mimeType: 'application/vnd.google-apps.presentation', label: 'Google Slides presentation' },
};

/** Target type and name for an upload that Drive should convert to a Google file. */
export function googleConversionFor(
  localFilePath: string,
  fileName: string
): { mimeType: string; label: string; name: string } {
  const ext = extname(localFilePath).toLowerCase();
  const target = GOOGLE_CONVERSIONS[ext];
  if (!target) {
    throw new UserError(
      `Cannot convert ${ext ? `${ext} files` : 'a file with no extension'} to a Google format. Supported: ${Object.keys(GOOGLE_CONVERSIONS).join(', ')}. Nothing was uploaded.`
    );
  }
  // Only the file's own extension goes, so "Unit 1.2" keeps its ".2".
  const name = fileName.toLowerCase().endsWith(ext) ? fileName.slice(0, -ext.length) : fileName;
  return { ...target, name: name || fileName };
}

function isSameFileType(target: drive_v3.Schema$File, localFilePath: string): boolean {
  const localExt = extname(localFilePath).toLowerCase();
  const localType = UPLOAD_MIME_TYPES[localExt];
  const driveType = target.mimeType || 'application/octet-stream';
  if (driveType === localType) return true;
  // Drive may hold a generic type or a variant (text/x-markdown), so the name decides then.
  const typeIsDecisive = !driveType.startsWith('text/') && Object.values(UPLOAD_MIME_TYPES).includes(driveType);
  return !typeIsDecisive && localExt !== '' && extname(target.name || '').toLowerCase() === localExt;
}

const GOOGLE_DOC_MIME_TYPE = 'application/vnd.google-apps.document';

interface DocReviewState {
  tabCount: number;
  /** Pending suggestions that still have text in the Doc. */
  suggestionIds: string[];
  /** Open comments that are still pinned to text in the Doc. */
  pinnedCommentIds: string[];
}

/**
 * Counts what a .docx import cannot take for granted: tabs, pending suggestions and pinned
 * comments. Threads whose text is gone stay listed as open, so only IDs found in the content count.
 */
async function readDocReviewState(docs: docs_v1.Docs, documentId: string): Promise<DocReviewState> {
  const { data: doc } = await docs.documents.get({
    documentId,
    includeTabsContent: true,
    suggestionsViewMode: SUGGESTIONS_VIEW_MODE,
    commentsViewMode: 'COMMENTS_VIEW_MODE_INCLUDED',
  });
  const content = JSON.stringify(doc.tabs ?? []);
  const inContent = (id?: string | null): id is string => !!id && content.includes(JSON.stringify(id));
  return {
    tabCount: getAllTabs(doc).length,
    suggestionIds: (doc.suggestions ?? [])
      .filter((thread) => thread.status === 'OPEN' && inContent(thread.suggestionId))
      .map((thread) => thread.suggestionId!),
    pinnedCommentIds: (doc.comments ?? [])
      .filter((thread) => thread.status === 'OPEN' && !!thread.commentId && inContent(thread.anchorId))
      .map((thread) => thread.commentId!),
  };
}

const TRACKED_CHANGE = /<w:(?:ins|del|moveFrom|moveTo|cellIns|cellDel|numberingChange|[a-zA-Z]+PrChange)[ >/]/g;

/** Tracked changes and comment threads in a .docx. Drive imports them as suggestions and pinned comments. */
function countDocxReviewMarks(zip: Buffer): { trackedChanges: number; commentThreads: number } {
  assertUnzippedSize(zip);
  let trackedChanges = 0;
  let comments = 0;
  let replies = 0;
  for (const { name, packed, isDeflated } of zipEntries(zip)) {
    if (!/^word\/[^/]+\.xml$/.test(name)) continue;
    const xml = (isDeflated ? inflateRawSync(packed) : packed).toString('utf8');
    if (name === 'word/comments.xml') comments += xml.match(/<w:comment[ >]/g)?.length ?? 0;
    else if (name === 'word/commentsExtended.xml') replies += xml.match(/w15:paraIdParent=/g)?.length ?? 0;
    else trackedChanges += xml.match(TRACKED_CHANGE)?.length ?? 0;
  }
  return { trackedChanges, commentThreads: Math.max(comments - replies, 0) };
}

/** Throws when replacing the Doc from this .docx would lose tabs, suggestions or pinned comments. */
function assertDocSurvivesReplace(name: string, before: DocReviewState, localFilePath: string): void {
  const losses: string[] = [];
  if (before.tabCount > 1) {
    losses.push(`its ${before.tabCount} tabs (Drive merges them into one, and no .docx can keep them apart)`);
  }
  const suggestions = before.suggestionIds.length;
  const comments = before.pinnedCommentIds.length;
  if (suggestions || comments) {
    let carried: { trackedChanges: number; commentThreads: number };
    try {
      carried = countDocxReviewMarks(readFileSync(localFilePath));
    } catch (error: any) {
      throw new UserError(`Cannot read ${localFilePath} as a .docx: ${error.message || 'unknown error'} Nothing was changed.`);
    }
    if (carried.trackedChanges < suggestions) {
      losses.push(`${suggestions} pending suggestion(s) (the .docx carries ${carried.trackedChanges} tracked change(s))`);
    }
    if (carried.commentThreads < comments) {
      losses.push(`${comments} open pinned comment(s) (the .docx carries ${carried.commentThreads})`);
    }
  }
  if (losses.length) {
    throw new UserError(
      `Replacing the content of "${name}" would discard ${losses.join('; ')}. Nothing was changed. ` +
        'Suggestions and comments are kept when the .docx carries them: download the Doc as .docx now and edit that file.'
    );
  }
}

/**
 * After a Doc was replaced from a .docx that carried its suggestions and comments. Drive imports
 * them as new threads and leaves the old ones open with no text, and an old imported comment can
 * pin itself to new text because imported anchor IDs repeat (kix.cmt0, kix.cmt1). So the old
 * threads are closed here, and the copies are counted.
 */
async function settleDocReview(
  drive: drive_v3.Drive,
  docs: docs_v1.Docs,
  documentId: string,
  before: DocReviewState
): Promise<string> {
  const notes: string[] = [];
  try {
    await executeBatchUpdate(docs, documentId, buildSuggestionRequests('reject', before.suggestionIds));
  } catch (error: any) {
    if (before.suggestionIds.length) notes.push(`Could not close the old suggestion threads: ${error.message || 'Unknown error'}`);
  }
  for (const commentId of before.pinnedCommentIds) {
    try {
      await drive.replies.create({ fileId: documentId, commentId, fields: 'id', requestBody: { action: 'resolve' } });
    } catch (error: any) {
      notes.push(`Could not resolve old comment ${commentId}: ${error.message || 'Unknown error'}`);
    }
  }
  const after = await readDocReviewState(docs, documentId);
  const suggestions = before.suggestionIds.length;
  const comments = before.pinnedCommentIds.length;
  const lost = after.suggestionIds.length < suggestions || after.pinnedCommentIds.length < comments;
  notes.unshift(
    `${lost ? 'WARNING: some were lost. ' : ''}Before: ${suggestions} pending suggestion(s), ${comments} open pinned comment(s). ` +
      `Now: ${after.suggestionIds.length} and ${after.pinnedCommentIds.length}, as copies marked as imported, with authors kept by name only. ` +
      'The old threads were rejected or resolved.' +
      (lost ? ' Tell the user: the earlier content is in the Doc\'s version history.' : '')
  );
  return notes.join(' ');
}

/**
 * Replaces a file's content in place; ID, link, name, folder and sharing stay.
 * A Google Doc takes a .docx, which Drive converts; the old content stays in version history.
 */
export async function replaceFileContent(
  drive: drive_v3.Drive,
  docs: docs_v1.Docs,
  fileId: string,
  localFilePath: string
): Promise<drive_v3.Schema$File & { note?: string }> {
  if (!statSync(localFilePath, { throwIfNoEntry: false })?.isFile()) {
    throw new UserError(`File not found: ${localFilePath}`);
  }
  const { data: target } = await drive.files.get({ fileId, fields: 'id,name,mimeType', supportsAllDrives: true });
  let docBefore: DocReviewState | undefined;
  if (target.mimeType === GOOGLE_DOC_MIME_TYPE) {
    if (extname(localFilePath).toLowerCase() !== '.docx') {
      throw new UserError(`"${target.name}" is a Google Doc, so its content can only be replaced from a .docx file. Nothing was changed.`);
    }
    docBefore = await readDocReviewState(docs, fileId);
    assertDocSurvivesReplace(target.name || fileId, docBefore, localFilePath);
  } else if (target.mimeType?.startsWith('application/vnd.google-apps.')) {
    throw new UserError(`"${target.name}" is a Google file (${target.mimeType}), so its content cannot be replaced from a local file. Only a Google Doc can be, from a .docx. Nothing was changed.`);
  } else if (!isSameFileType(target, localFilePath)) {
    throw new UserError(`File types differ: "${target.name}" is ${target.mimeType}, but the local file is ${extname(localFilePath) || 'missing an extension'}. Nothing was changed.`);
  }
  const response = await drive.files.update({
    fileId,
    media: {
      mimeType: docBefore ? UPLOAD_MIME_TYPES['.docx'] : target.mimeType || 'application/octet-stream',
      body: createReadStream(localFilePath),
    },
    fields: 'id,name,mimeType,size,webViewLink,modifiedTime',
    supportsAllDrives: true,
  });
  if (docBefore && (docBefore.suggestionIds.length || docBefore.pinnedCommentIds.length)) {
    return { ...response.data, note: await settleDocReview(drive, docs, fileId, docBefore) };
  }
  return response.data;
}

// --- PDF export ---
const PDF_MIME_TYPE = 'application/pdf';
const DOC_MIME_TYPE = 'application/vnd.google-apps.document';

async function findPdfsNamed(
  drive: drive_v3.Drive,
  folder: drive_v3.Schema$File,
  name: string
): Promise<drive_v3.Schema$File[]> {
  const found: drive_v3.Schema$File[] = [];
  let pageToken: string | undefined;
  do {
    const { data } = await drive.files.list({
      q: `name=${driveQueryQuoted(name)} and ${driveQueryQuoted(folder.id!)} in parents and mimeType='${PDF_MIME_TYPE}' and trashed=false`,
      fields: 'nextPageToken,files(id,name,modifiedTime,webViewLink)',
      supportsAllDrives: true,
      includeItemsFromAllDrives: true,
      pageToken,
    });
    found.push(...(data.files ?? []).filter((file) => file.name === name));
    pageToken = data.nextPageToken || undefined;
  } while (pageToken);
  return found;
}

async function pendingSuggestionWarning(docs: docs_v1.Docs, documentId: string): Promise<string | undefined> {
  try {
    const { length } = await fetchPendingSuggestions(docs, documentId);
    return length ? `The Doc has ${length} pending suggestion(s), and they show in the PDF as marked-up text. Review them, then export again for a clean copy.` : undefined;
  } catch (error: any) {
    return `Could not check the Doc for pending suggestions: ${error.message || 'Unknown error'}`;
  }
}

/** Saves a Doc as a PDF in Drive, updating a same-named PDF in the folder in place. */
export async function exportDocToPdf(
  drive: drive_v3.Drive,
  docs: docs_v1.Docs,
  options: { documentId: string; parentFolderId?: string; fileName?: string },
  exportLargePdf: (documentId: string, mimeType: string) => Promise<Buffer>
) {
  const { documentId } = options;
  const { data: doc } = await drive.files.get({
    fileId: documentId,
    fields: 'id,name,mimeType,parents',
    supportsAllDrives: true,
  });
  if (doc.mimeType !== DOC_MIME_TYPE) {
    throw new UserError(`"${doc.name}" is not a Google Doc (${doc.mimeType}).`);
  }
  const folderId = options.parentFolderId || doc.parents?.[0];
  if (!folderId) {
    throw new UserError(`Cannot see which folder "${doc.name}" is in, probably because it was shared with you. Pass parentFolderId ("root" for My Drive).`);
  }
  const { data: folder } = await drive.files.get({
    fileId: folderId,
    fields: 'id,name,mimeType',
    supportsAllDrives: true,
  });
  if (folder.mimeType !== 'application/vnd.google-apps.folder') {
    throw new UserError(`parentFolderId is not a folder: "${folder.name}".`);
  }

  const baseName = options.fileName?.trim() || doc.name || 'Untitled document';
  const name = /\.pdf$/i.test(baseName) ? baseName : `${baseName}.pdf`;
  const matches = await findPdfsNamed(drive, folder, name);
  if (matches.length > 1) {
    const list = matches.map((file) => `- ${file.id} (modified ${file.modifiedTime}) ${file.webViewLink}`).join('\n');
    throw new UserError(`${matches.length} PDFs named "${name}" are in "${folder.name}". Nothing was changed. Use another fileName, or remove the extras:\n${list}`);
  }

  const warning = await pendingSuggestionWarning(docs, documentId);

  let pdf: Buffer;
  try {
    const response = await drive.files.export(
      { fileId: documentId, mimeType: PDF_MIME_TYPE },
      { responseType: 'arraybuffer' }
    );
    pdf = Buffer.from(response.data as ArrayBuffer);
  } catch (error: any) {
    if (error.code !== 403) throw error;
    pdf = await exportLargePdf(documentId, DOC_MIME_TYPE);
  }
  // The web fallback can answer with an HTML page; never save that over a good PDF.
  if (pdf.subarray(0, 5).toString('latin1') !== '%PDF-') {
    throw new UserError('Google did not return a PDF. Nothing was changed.');
  }

  const existing = matches[0];
  const media = { mimeType: PDF_MIME_TYPE, body: Readable.from([pdf]) };
  const fields = 'id,name,webViewLink';
  const { data: saved } = existing
    ? await drive.files.update({ fileId: existing.id!, media, fields, supportsAllDrives: true })
    : await drive.files.create({
        requestBody: { name, mimeType: PDF_MIME_TYPE, parents: [folder.id!] },
        media,
        fields,
        supportsAllDrives: true,
      });
  return {
    action: existing ? 'replaced' : 'created',
    fileId: saved.id,
    name: saved.name,
    folder: folder.name,
    link: saved.webViewLink,
    ...(warning ? { warning } : {}),
  };
}

// --- Older versions ---
const VERSION_EXPIRY_NOTE = 'Drive may remove older versions of uploaded files after about 30 days unless they are marked "Keep forever".';
const EXPORT_FORMATS = ['pdf', 'docx', 'xlsx', 'csv', 'pptx', 'txt'] as const;
const DEFAULT_VERSION_FORMATS: Record<string, (typeof EXPORT_FORMATS)[number]> = {
  'application/vnd.google-apps.document': 'docx',
  'application/vnd.google-apps.spreadsheet': 'xlsx',
  'application/vnd.google-apps.presentation': 'pptx',
  'application/vnd.google-apps.drawing': 'pdf',
};

function isGoogleFile(file: drive_v3.Schema$File): boolean {
  return !!file.mimeType?.startsWith('application/vnd.google-apps.');
}

/** Lists a file's versions, newest first. */
export async function listFileVersions(drive: drive_v3.Drive, fileId: string, maxResults: number) {
  const { data: file } = await drive.files.get({
    fileId,
    fields: 'id,name,mimeType,headRevisionId',
    supportsAllDrives: true,
  });
  const revisions: drive_v3.Schema$Revision[] = [];
  let pageToken: string | undefined;
  do {
    const { data } = await drive.revisions.list({
      fileId,
      pageSize: 1000,
      pageToken,
      fields: 'nextPageToken,revisions(id,modifiedTime,size,keepForever,lastModifyingUser(displayName))',
    });
    revisions.push(...(data.revisions ?? []));
    pageToken = data.nextPageToken || undefined;
  } while (pageToken);
  revisions.sort((a, b) => (b.modifiedTime ?? '').localeCompare(a.modifiedTime ?? ''));

  return {
    file: file.name,
    total: revisions.length,
    versions: revisions.slice(0, maxResults).map((revision) => ({
      versionId: revision.id,
      modified: revision.modifiedTime,
      modifiedBy: revision.lastModifyingUser?.displayName,
      ...(isGoogleFile(file)
        ? {}
        : { bytes: Number(revision.size), keepForever: !!revision.keepForever, current: revision.id === file.headRevisionId }),
    })),
    note: isGoogleFile(file)
      ? 'Google may leave older versions of Docs, Sheets and Slides out of this list; the version history in the editor can show more.'
      : VERSION_EXPIRY_NOTE,
  };
}

/** Saves one version of a file to a local folder. Never changes or deletes the version. */
export async function downloadFileVersion(
  drive: drive_v3.Drive,
  options: {
    fileId: string;
    versionId: string;
    savePath: string;
    filename?: string;
    overwrite?: boolean;
    exportFormat?: (typeof EXPORT_FORMATS)[number];
  },
  fetchExport: (url: string) => Promise<Buffer>
): Promise<string> {
  const { fileId, versionId, savePath, overwrite } = options;
  assertDownloadDirectory(savePath);
  const { data: file } = await drive.files.get({ fileId, fields: 'id,name,mimeType', supportsAllDrives: true });
  const { data: version } = await drive.revisions.get({
    fileId,
    revisionId: versionId,
    fields: 'id,modifiedTime,originalFilename,keepForever,exportLinks',
  });

  let exportUrl: string | undefined;
  let extension: string;
  let name = file.name || 'untitled';
  if (isGoogleFile(file)) {
    const links = version.exportLinks ?? {};
    const format = options.exportFormat ?? DEFAULT_VERSION_FORMATS[file.mimeType!];
    extension = `.${format}`;
    exportUrl = links[UPLOAD_MIME_TYPES[extension]];
    if (!exportUrl) {
      const offered = EXPORT_FORMATS.filter((candidate) => links[UPLOAD_MIME_TYPES[`.${candidate}`]]);
      throw new UserError(
        `Google does not offer this version of "${name}" as ${format ?? 'a file'}. Formats it offers: ${offered.join(', ') || 'none'}.`
      );
    }
    // The access token goes with this request, so it may only go to Google.
    const { protocol, hostname } = new URL(exportUrl);
    if (protocol !== 'https:' || !/(^|\.)google\.com$/.test(hostname)) {
      throw new UserError(`Google returned an unexpected download address (${hostname}). Nothing was saved.`);
    }
  } else {
    name = version.originalFilename || name;
    extension = extname(name);
    if (extension) name = name.slice(0, -extension.length);
  }

  // The date keeps an old version from being mistaken for the current file.
  const date = (version.modifiedTime ?? versionId).slice(0, 19).replace('T', ' ').replaceAll(':', '.');
  let filename = options.filename ?? `${name} (version ${date})${extension}`;
  if (!filename.toLowerCase().endsWith(extension.toLowerCase())) filename += extension;
  const localPath = resolveSafeDownloadPath(savePath, filename, overwrite);

  let data: Buffer;
  if (exportUrl) {
    data = await fetchExport(exportUrl);
    if (/^\s*<(!doctype )?html/i.test(data.subarray(0, 200).toString('latin1'))) {
      throw new UserError('Google returned a web page instead of the file. Nothing was saved.');
    }
  } else {
    try {
      const response = await drive.revisions.get(
        { fileId, revisionId: versionId, alt: 'media' },
        { responseType: 'arraybuffer' }
      );
      data = Buffer.from(response.data as unknown as ArrayBuffer);
    } catch (error: any) {
      if (version.keepForever || ![400, 403, 404].includes(Number(error.code))) throw error;
      throw new UserError(
        `Google refused to send this version (${error.code}). It only promises downloads of versions marked "Keep forever". In Drive on the web, open the file's "Manage versions", mark this version, then try again. Nothing was saved.`
      );
    }
  }
  assertDestinationNotSymlink(localPath);
  writeFileSync(localPath, data);
  return [
    `Downloaded the version of "${file.name}" from ${version.modifiedTime ?? 'an unknown date'}${exportUrl ? ` (exported as ${extension})` : ''}`,
    `Saved to: ${localPath}`,
    `Size: ${data.length} bytes`,
    ...(exportUrl || version.keepForever ? [] : [VERSION_EXPIRY_NOTE]),
  ].join('\n');
}

// --- Text of PDF and Word files ---
const MAX_DOCUMENT_BYTES = 20 * 1024 * 1024;
const MAX_UNZIPPED_BYTES = 100 * 1024 * 1024;
const MEGABYTE = 1024 * 1024;

function pdfOrDocx(file: drive_v3.Schema$File): 'pdf' | 'docx' | undefined {
  if (file.mimeType === PDF_MIME_TYPE) return 'pdf';
  if (file.mimeType === UPLOAD_MIME_TYPES['.docx']) return 'docx';
  // Files uploaded without a type arrive as octet-stream, so the name decides then.
  if (file.mimeType && file.mimeType !== 'application/octet-stream') return undefined;
  const extension = extname(file.name || '').toLowerCase();
  return extension === '.pdf' ? 'pdf' : extension === '.docx' ? 'docx' : undefined;
}

/** One string per page. */
async function readPdfPages(bytes: Buffer): Promise<string[]> {
  const { extractText, getDocumentProxy } = await import('unpdf');
  const pdf = await getDocumentProxy(new Uint8Array(bytes), { verbosity: 0 });
  try {
    return (await extractText(pdf, { mergePages: false })).text;
  } finally {
    await pdf.loadingTask.destroy();
  }
}

/** The parts of a zip file, still packed, read from its central directory. */
function* zipEntries(zip: Buffer): Generator<{ name: string; packed: Buffer; isDeflated: boolean }> {
  const end = zip.lastIndexOf(Buffer.from('PK\x05\x06', 'latin1'));
  if (end < 0) throw new Error('it is not a Word file.');
  let entry = zip.readUInt32LE(end + 16);
  for (let count = zip.readUInt16LE(end + 10); count > 0; count--) {
    const nameLength = zip.readUInt16LE(entry + 28);
    const local = zip.readUInt32LE(entry + 42);
    const start = local + 30 + zip.readUInt16LE(local + 26) + zip.readUInt16LE(local + 28);
    yield {
      name: zip.toString('utf8', entry + 46, entry + 46 + nameLength),
      packed: zip.subarray(start, start + zip.readUInt32LE(entry + 20)),
      isDeflated: zip.readUInt16LE(entry + 10) === 8,
    };
    entry += 46 + nameLength + zip.readUInt16LE(entry + 30) + zip.readUInt16LE(entry + 32);
  }
}

/** A small .docx can unpack to gigabytes, so unpack every part here first, under a hard limit. */
function assertUnzippedSize(zip: Buffer): void {
  let left = MAX_UNZIPPED_BYTES;
  for (const { packed, isDeflated } of zipEntries(zip)) {
    left -= isDeflated ? inflateRawSync(packed, { maxOutputLength: Math.max(left, 1) }).length : packed.length;
  }
}

async function readDocxText(bytes: Buffer): Promise<string> {
  assertUnzippedSize(bytes);
  const { default: mammoth } = await import('mammoth');
  // mammoth's own raw-text mode drops line breaks, so its HTML is turned into text here.
  const { value: html } = await mammoth.convertToHtml(
    { buffer: bytes },
    { convertImage: mammoth.images.imgElement(async () => ({ src: '' })) }
  );
  return html
    .replace(/<\/p>\s*<\/t[dh]>/g, '\t')
    .replace(/<li[^>]*>/g, '- ')
    .replace(/<br\s*\/?>|<(ul|ol)[^>]*>|<\/(p|h[1-6]|li|tr)>/g, '\n')
    .replace(/<[^>]+>/g, '')
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&amp;/g, '&')
    .replace(/\n{3,}/g, '\n\n')
    .trim();
}

/** Reads the text of a PDF or .docx in memory; nothing is written to disk or Drive. */
export async function readPdfOrDocx(
  drive: drive_v3.Drive,
  fileId: string
): Promise<{ name: string; text: string; problem?: string }> {
  const { data: file } = await drive.files.get({ fileId, fields: 'id,name,mimeType,size', supportsAllDrives: true });
  const name = file.name || 'untitled';
  if (isGoogleFile(file)) {
    throw new UserError(`"${name}" is a Google file (${file.mimeType}). Use the Docs, Sheets or Slides tools.`);
  }
  const kind = pdfOrDocx(file);
  if (!kind) {
    const hint = file.mimeType === 'application/msword' ? ' Save it as .docx first.' : '';
    throw new UserError(`"${name}" is not a PDF or .docx file (${file.mimeType}).${hint}`);
  }
  const assertSize = (size: number) => {
    if (size > MAX_DOCUMENT_BYTES) {
      throw new UserError(`"${name}" is ${(size / MEGABYTE).toFixed(1)} MB. The limit is ${MAX_DOCUMENT_BYTES / MEGABYTE} MB.`);
    }
  };
  assertSize(Number(file.size ?? 0));
  const response = await drive.files.get(
    { fileId, alt: 'media', supportsAllDrives: true },
    { responseType: 'arraybuffer' }
  );
  const bytes = Buffer.from(response.data as unknown as ArrayBuffer);
  assertSize(bytes.length);

  try {
    if (kind === 'docx') {
      const text = await readDocxText(bytes);
      return { name, text, ...(text ? {} : { problem: `"${name}" has no text.` }) };
    }
    const pages = (await readPdfPages(bytes)).map((page) => page.trim());
    if (!pages.some(Boolean)) {
      return {
        name,
        text: '',
        problem: `"${name}" has no readable text. Its ${pages.length} page(s) are probably scanned pictures, which would need OCR (software that reads text from pictures) first.`,
      };
    }
    if (pages.length === 1) return { name, text: pages[0] };
    return {
      name,
      text: pages.map((page, index) => `[Page ${index + 1}${page ? '' : ': no text, probably a picture'}]\n${page}`.trim()).join('\n\n'),
    };
  } catch (error: any) {
    if (error.name === 'PasswordException') {
      throw new UserError(`"${name}" is password-protected, so its text cannot be read.`);
    }
    if (error.code === 'ERR_BUFFER_TOO_LARGE') {
      throw new UserError(`"${name}" unpacks to more than ${MAX_UNZIPPED_BYTES / MEGABYTE} MB, so it was not read.`);
    }
    throw new UserError(`Could not read "${name}"; the file may be damaged: ${error.message}`);
  }
}
