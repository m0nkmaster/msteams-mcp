/**
 * File attachments in received chatsvc messages.
 *
 * Teams keeps the files attached to a chat or channel message in
 * `properties.files`, a JSON-encoded array (`ChatFileEntry` in types/teams.ts
 * is the shape Teams web sends). The message content does not mention them,
 * so without this a message with only a file reads as empty.
 */

import type { RawChatsvcMessage } from '../types/api-responses.js';

/** A file attached to a message. */
export interface MessageFile {
  /** File name, e.g. "report.pdf". */
  name: string;
  /** File type as Teams gives it, usually the extension ("pdf", "png"). */
  type?: string;
  /** SharePoint or OneDrive URL of the file. teams_download_file accepts it. */
  url?: string;
}

const asString = (value: unknown): string | undefined =>
  typeof value === 'string' && value !== '' ? value : undefined;

/**
 * Returns the files attached to a raw chatsvc message, or undefined when it
 * has none. `properties.files` is usually a JSON string; an array is accepted
 * too, and anything that does not parse is ignored.
 */
export function parseMessageFiles(msg: Pick<RawChatsvcMessage, 'properties'>): MessageFile[] | undefined {
  const raw = msg.properties?.files;
  let entries: unknown = raw;
  if (typeof raw === 'string') {
    try {
      entries = JSON.parse(raw);
    } catch {
      return undefined;
    }
  }
  if (!Array.isArray(entries)) return undefined;

  const files: MessageFile[] = [];
  for (const entry of entries) {
    if (!entry || typeof entry !== 'object') continue;
    const file = entry as Record<string, unknown>;
    const name = asString(file.fileName) ?? asString(file.title);
    if (!name) continue;
    const fileInfo = (file.fileInfo ?? {}) as Record<string, unknown>;
    files.push({
      name,
      type: asString(file.fileType) ?? asString(file.type),
      url: asString(file.objectUrl) ?? asString(fileInfo.fileUrl),
    });
  }
  return files.length > 0 ? files : undefined;
}
