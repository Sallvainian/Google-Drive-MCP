// src/googleDriveApiHelpers.ts
import { createReadStream, statSync } from 'node:fs';
import { extname } from 'node:path';
import { Readable } from 'node:stream';
import { UserError } from 'fastmcp';
import { docs_v1, drive_v3 } from 'googleapis';
import { fetchPendingSuggestions } from './suggestions.js';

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

/** Replaces a file's content in place; ID, link, name, folder and sharing stay. */
export async function replaceFileContent(
  drive: drive_v3.Drive,
  fileId: string,
  localFilePath: string
): Promise<drive_v3.Schema$File> {
  if (!statSync(localFilePath, { throwIfNoEntry: false })?.isFile()) {
    throw new UserError(`File not found: ${localFilePath}`);
  }
  const { data: target } = await drive.files.get({ fileId, fields: 'id,name,mimeType', supportsAllDrives: true });
  if (target.mimeType?.startsWith('application/vnd.google-apps.')) {
    throw new UserError(`"${target.name}" is a Google file (${target.mimeType}), so its content cannot be replaced from a local file. Nothing was changed.`);
  }
  if (!isSameFileType(target, localFilePath)) {
    throw new UserError(`File types differ: "${target.name}" is ${target.mimeType}, but the local file is ${extname(localFilePath) || 'missing an extension'}. Nothing was changed.`);
  }
  const response = await drive.files.update({
    fileId,
    media: { mimeType: target.mimeType || 'application/octet-stream', body: createReadStream(localFilePath) },
    fields: 'id,name,mimeType,size,webViewLink,modifiedTime',
    supportsAllDrives: true,
  });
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
