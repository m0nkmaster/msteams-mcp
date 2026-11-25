/**
 * Safe access to local files that a tool sends somewhere else (chat
 * attachments).
 *
 * The MCP client chooses the path, so a file is only opened when it is a
 * regular file within the size limit, and, when `TEAMS_UPLOAD_ROOTS` is set,
 * when its real path (symlinks resolved) lies inside one of the listed roots.
 * The file is read through an open handle, one bounded range at a time.
 */

import { open, realpath, stat, type FileHandle } from 'node:fs/promises';
import { constants as fsConstants } from 'node:fs';
import { basename, delimiter, isAbsolute, relative, sep } from 'node:path';
import { type Result, ok, err } from '../types/result.js';
import { ErrorCode, createError } from '../types/errors.js';
import { MAX_ATTACHMENT_SIZE_BYTES, UPLOAD_ROOTS_ENV } from '../constants.js';

/** A validated local file, open for reading. Call `close()` when done. */
export interface LocalUploadFile {
  /** The path the caller asked for. */
  path: string;
  /** File name to upload as (the requested path's basename). */
  name: string;
  /** Size in bytes, from the open handle. */
  size: number;
  /** Reads `length` bytes at `position`; fails if the file shrank meanwhile. */
  read(position: number, length: number): Promise<Buffer>;
  close(): Promise<void>;
}

/** Characters OneDrive does not allow in file names (control characters are handled separately). */
const INVALID_DRIVE_NAME_CHARS = /["*:<>?/\\|]/g;

/** Below this code point a character is a control character. */
const FIRST_PRINTABLE_CODE_POINT = 0x20;

/** Makes a local file name acceptable to OneDrive without changing its extension. */
export function toDriveFileName(name: string): string {
  const printable = [...name].map(ch => (ch.codePointAt(0) ?? 0) < FIRST_PRINTABLE_CODE_POINT ? '_' : ch).join('');
  const cleaned = printable.replace(INVALID_DRIVE_NAME_CHARS, '_').trim().replace(/[. ]+$/, '');
  return cleaned || 'file';
}

/**
 * Parses `TEAMS_UPLOAD_ROOTS`. Returns null when unset or blank (no
 * restriction). Entries are separated by the platform path delimiter and must
 * be absolute.
 */
export function parseUploadRoots(value: string | undefined): Result<string[] | null> {
  if (value === undefined || value.trim() === '') return ok(null);
  const roots = value.split(delimiter).map(entry => entry.trim()).filter(Boolean);
  const relativeEntry = roots.find(root => !isAbsolute(root));
  if (relativeEntry) {
    return err(createError(ErrorCode.INVALID_INPUT,
      `${UPLOAD_ROOTS_ENV} entries must be absolute paths; "${relativeEntry}" is not`,
      { retryable: false, suggestions: [`Fix ${UPLOAD_ROOTS_ENV} in the MCP server environment`] }));
  }
  return ok(roots);
}

function isInside(root: string, target: string): boolean {
  const rel = relative(root, target);
  return rel === '' || (!rel.startsWith(`..${sep}`) && rel !== '..' && !isAbsolute(rel));
}

/** Real paths of the configured roots that exist; a missing root matches nothing. */
async function resolveRoots(roots: string[]): Promise<string[]> {
  const resolved = await Promise.all(roots.map(root => realpath(root).catch(() => null)));
  return resolved.filter((root): root is string => root !== null);
}

function invalid(message: string, suggestions?: string[]) {
  return err(createError(ErrorCode.INVALID_INPUT, message, { retryable: false, suggestions }));
}

/**
 * Validates and opens a local file for upload.
 *
 * Rejects relative paths, anything that is not a regular file (directories,
 * devices, FIFOs, sockets), files over `maxBytes`, and, when `roots` is given,
 * files whose real path lies outside every root. The handle is opened on the
 * resolved path without following a final symlink, and checked to be the same
 * file that was validated.
 */
export async function openLocalUpload(
  path: string,
  options: { roots?: string[] | null; maxBytes?: number } = {},
): Promise<Result<LocalUploadFile>> {
  const maxBytes = options.maxBytes ?? MAX_ATTACHMENT_SIZE_BYTES;
  if (!isAbsolute(path)) {
    return invalid(`Attachment path must be absolute: ${path}`);
  }

  let real: string;
  try {
    real = await realpath(path);
  } catch (error) {
    return invalid(`Cannot access attachment ${path}: ${errorMessage(error)}`);
  }

  if (options.roots) {
    const roots = await resolveRoots(options.roots);
    if (!roots.some(root => isInside(root, real))) {
      return invalid(`Attachment ${path} is outside the directories allowed by ${UPLOAD_ROOTS_ENV}`,
        [`Move the file under one of: ${options.roots.join(', ')}`, `Or change ${UPLOAD_ROOTS_ENV} in the MCP server environment`]);
    }
  }

  let validated;
  try {
    validated = await stat(real);
  } catch (error) {
    return invalid(`Cannot access attachment ${path}: ${errorMessage(error)}`);
  }
  if (!validated.isFile()) {
    return invalid(`Attachment ${path} is not a regular file`);
  }

  let handle: FileHandle;
  try {
    // O_NOFOLLOW is undefined on Windows; there the realpath check stands alone.
    handle = await open(real, fsConstants.O_RDONLY | (fsConstants.O_NOFOLLOW ?? 0));
  } catch (error) {
    return invalid(`Cannot open attachment ${path}: ${errorMessage(error)}`);
  }

  const fail = async <T>(result: Result<T>) => { await handle.close().catch(() => {}); return result; };
  const opened = await handle.stat().catch(() => null);
  // The file could have been swapped between validation and open.
  if (!opened || !opened.isFile() || opened.ino !== validated.ino || opened.dev !== validated.dev) {
    return fail(invalid(`Attachment ${path} changed while it was being opened`));
  }
  if (opened.size > maxBytes) {
    return fail(invalid(
      `Attachment ${path} is ${formatBytes(opened.size)}; the limit is ${formatBytes(maxBytes)}`,
      ['Share a larger file through OneDrive or SharePoint and send its link instead']));
  }

  return ok({
    path,
    name: toDriveFileName(basename(path)),
    size: opened.size,
    async read(position: number, length: number): Promise<Buffer> {
      const buffer = Buffer.alloc(length);
      let filled = 0;
      while (filled < length) {
        const { bytesRead } = await handle.read(buffer, filled, length - filled, position + filled);
        if (bytesRead === 0) throw new Error(`${path} changed while it was being uploaded`);
        filled += bytesRead;
      }
      return buffer;
    },
    close: () => handle.close(),
  });
}

/** Human-readable byte size (MiB with one decimal, or bytes). */
export function formatBytes(bytes: number): string {
  const mib = 1024 * 1024;
  return bytes >= mib ? `${(bytes / mib).toFixed(1)} MiB` : `${bytes} bytes`;
}

function errorMessage(error: unknown): string {
  return error instanceof Error ? error.message : String(error);
}
