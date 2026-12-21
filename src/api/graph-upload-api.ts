/**
 * Chat file uploads and sharing via Microsoft Graph.
 *
 * Teams web attaches a file to a 1:1/group chat message by uploading it to the
 * sender's OneDrive folder "Microsoft Teams Chat Files", granting the other
 * chat members read access, and referencing it from the message's
 * `properties.files`. This module does the OneDrive half:
 *
 * - `uploadChatFile()`: simple PUT for small files; a resumable upload session
 *   with chunked PUTs (multiples of 320 KiB) for larger ones. Name conflicts
 *   are resolved by OneDrive renaming the new file.
 * - `grantReadAccess()`: `POST /me/drive/items/{id}/invite` by Entra object ID,
 *   sign-in required, no invitation email, read-only.
 *
 * Auth: the Teams client's Graph token (`Files.ReadWrite.All`), passed in by the
 * caller from `requireGraphTokenAsync()`. Errors go through `graphAuthError()`
 * so a Graph failure never triggers the server's auto-login.
 */

import { httpRequest } from '../utils/http.js';
import { GRAPH_API } from '../utils/api-config.js';
import { type Result, ok, err } from '../types/result.js';
import { type McpError, ErrorCode, createError } from '../types/errors.js';
import type { RawGraphDriveItem, RawGraphUploadSession } from '../types/api-responses.js';
import type { LocalUploadFile } from '../utils/local-files.js';
import { isSharePointUrl, graphAuthError } from './graph-files-api.js';
import {
  GRAPH_SIMPLE_UPLOAD_MAX_BYTES,
  GRAPH_UPLOAD_CHUNK_BYTES,
  GRAPH_UPLOAD_REQUEST_TIMEOUT_MS,
  GRAPH_INVITE_BATCH_SIZE,
  TEAMS_CHAT_FILES_FOLDER,
} from '../constants.js';

/** OneDrive renames the new file instead of failing or replacing on a name clash. */
const CONFLICT_BEHAVIOR = 'rename';

/** Drive item fields the chat attachment needs. */
const UPLOADED_ITEM_SELECT = 'id,name,size,webUrl,eTag,sharepointIds';

/** An uploaded file in the user's OneDrive, with the fields `properties.files` needs. */
export interface UploadedDriveItem {
  id: string;
  name: string;
  size: number;
  webUrl: string;
  /** SharePoint list item unique ID (lowercase GUID); Teams' file `itemid`. */
  uniqueId: string;
  sharepointIds: {
    listId?: string;
    siteId?: string;
    /** Personal site URL, e.g. `https://contoso-my.sharepoint.com/personal/ada_contoso_com`. */
    siteUrl: string;
    webId?: string;
  };
}

/** A recipient Graph could not grant access to. */
export interface FailedGrant {
  objectId: string;
  error: McpError;
}

/** Outcome of granting read access to a set of users. */
export interface GrantResult {
  granted: string[];
  failed: FailedGrant[];
}

function bearer(token: string): Record<string, string> {
  return { Authorization: `Bearer ${token}`, Accept: 'application/json' };
}

/** Maps a Graph failure, discarding a rejected token and never asking for login. */
function graphFailure(error: McpError, token: string, action: string): McpError {
  const mapped = graphAuthError(error, token, 'OneDrive');
  const base = mapped ?? error;
  return { ...base, message: `${action}: ${base.message}` };
}

/** Extracts the GUID from a SharePoint eTag such as `"{0D4B...},1"`. */
export function uniqueIdFromETag(eTag: string | undefined): string | undefined {
  const match = /\{([0-9a-fA-F-]{36})\}/.exec(eTag ?? '');
  return match ? match[1].toLowerCase() : undefined;
}

/**
 * Uploads a local file to the user's "Microsoft Teams Chat Files" OneDrive
 * folder and returns the resulting drive item (possibly renamed). If the file
 * was stored but its details can't be read back, it is deleted again (best
 * effort) so it isn't left behind unattached; the error names it otherwise.
 */
export async function uploadChatFile(file: LocalUploadFile, token: string): Promise<Result<UploadedDriveItem>> {
  const uploaded = file.size <= GRAPH_SIMPLE_UPLOAD_MAX_BYTES
    ? await simpleUpload(file, token)
    : await sessionUpload(file, token);
  if (!uploaded.ok) return uploaded;

  const item = await getUploadedItem(uploaded.value.id, token);
  if (item.ok) return item;
  const deleted = await httpRequest(GRAPH_API.driveItem(uploaded.value.id), {
    method: 'DELETE', headers: bearer(token), maxRetries: 1,
  });
  const where = uploaded.value.webUrl ?? `item ${uploaded.value.id} in your OneDrive "${TEAMS_CHAT_FILES_FOLDER}" folder`;
  return err({
    ...item.error,
    message: deleted.ok
      ? `${item.error.message} The uploaded copy of ${file.name} was deleted again.`
      : `${item.error.message} The uploaded copy of ${file.name} could not be deleted and remains at ${where}.`,
  });
}

/** What an upload response tells us about the stored file. */
interface StoredItem {
  id: string;
  webUrl?: string;
}

/** One PUT with the whole (small) file. Not retried: a retry could duplicate it. */
async function simpleUpload(file: LocalUploadFile, token: string): Promise<Result<StoredItem>> {
  let body: Buffer;
  try {
    body = await file.read(0, file.size);
  } catch (error) {
    return err(readError(file, error));
  }
  const params = new URLSearchParams({ '@microsoft.graph.conflictBehavior': CONFLICT_BEHAVIOR });
  const response = await httpRequest<RawGraphDriveItem>(
    `${GRAPH_API.driveUploadContent(TEAMS_CHAT_FILES_FOLDER, file.name)}?${params.toString()}`,
    {
      method: 'PUT',
      headers: { ...bearer(token), 'Content-Type': 'application/octet-stream' },
      body: new Uint8Array(body),
      maxRetries: 1,
      timeoutMs: GRAPH_UPLOAD_REQUEST_TIMEOUT_MS,
    });
  if (!response.ok) return err(graphFailure(response.error, token, `Uploading ${file.name} failed`));
  return storedItemOf(response.value.data, file);
}

/**
 * Resumable upload: create a session, then PUT consecutive chunks to its
 * pre-authenticated SharePoint URL (no bearer token). Chunks are not retried:
 * re-sending a range the server already stored is refused (409/416). A
 * failure before the last chunk cancels the session, so no partial file is
 * left; a failed last chunk may still have been committed, so the session is
 * left alone and the error says the file may exist.
 */
async function sessionUpload(file: LocalUploadFile, token: string): Promise<Result<StoredItem>> {
  const session = await httpRequest<RawGraphUploadSession>(
    GRAPH_API.driveCreateUploadSession(TEAMS_CHAT_FILES_FOLDER, file.name),
    {
      method: 'POST',
      headers: { ...bearer(token), 'Content-Type': 'application/json' },
      body: JSON.stringify({ item: { '@microsoft.graph.conflictBehavior': CONFLICT_BEHAVIOR, name: file.name } }),
      maxRetries: 1,
    });
  if (!session.ok) return err(graphFailure(session.error, token, `Starting the upload of ${file.name} failed`));

  const uploadUrl = session.value.data.uploadUrl;
  if (!isSharePointUrl(uploadUrl)) {
    return err(createError(ErrorCode.API_ERROR,
      `Microsoft Graph did not return a SharePoint upload URL for ${file.name}`, { retryable: false }));
  }

  for (let start = 0; start < file.size; start += GRAPH_UPLOAD_CHUNK_BYTES) {
    const end = Math.min(start + GRAPH_UPLOAD_CHUNK_BYTES, file.size) - 1;
    const isLast = end === file.size - 1;
    let chunk: Buffer;
    try {
      chunk = await file.read(start, end - start + 1);
    } catch (error) {
      await cancelSession(uploadUrl);
      return err(readError(file, error));
    }
    const response = await httpRequest<RawGraphDriveItem>(uploadUrl, {
      method: 'PUT',
      headers: {
        'Content-Range': `bytes ${start}-${end}/${file.size}`,
        'Content-Type': 'application/octet-stream',
      },
      body: new Uint8Array(chunk),
      redirect: 'error',
      maxRetries: 1,
      timeoutMs: GRAPH_UPLOAD_REQUEST_TIMEOUT_MS,
    });
    if (!response.ok) {
      const error = uploadUrlFailure(response.error, `Uploading ${file.name} failed at byte ${start}`);
      if (!isLast) {
        await cancelSession(uploadUrl);
        return err(error);
      }
      return err({ ...error, retryable: false, message: `${error.message}. The upload may still have completed: check your OneDrive "${TEAMS_CHAT_FILES_FOLDER}" folder for ${file.name} (or a renamed copy) before retrying.` });
    }
    if (isLast) return storedItemOf(response.value.data, file);
  }
  // Unreachable for size > 0: sessions are only used above the simple-upload limit.
  return err(createError(ErrorCode.API_ERROR, `Upload of ${file.name} did not complete`, { retryable: false }));
}

/**
 * The upload URL carries its own authorisation, so a 401/403 from it says
 * nothing about the Teams session: report it without an auth code, which
 * would make the server log in again and re-run (re-upload) the whole call.
 */
function uploadUrlFailure(error: McpError, action: string): McpError {
  if (error.code === ErrorCode.AUTH_EXPIRED) {
    return createError(ErrorCode.API_ERROR, `${action}: the upload session was rejected or has expired (${error.message})`, { retryable: false });
  }
  if (error.code === ErrorCode.ACCESS_DENIED || error.code === ErrorCode.AUTH_REQUIRED) {
    return createError(ErrorCode.ACCESS_DENIED, `${action}: ${error.message}`, { retryable: false });
  }
  return { ...error, message: `${action}: ${error.message}` };
}

async function cancelSession(uploadUrl: string): Promise<void> {
  await httpRequest(uploadUrl, { method: 'DELETE', redirect: 'error', maxRetries: 1 }).catch(() => undefined);
}

function storedItemOf(item: RawGraphDriveItem, file: LocalUploadFile): Result<StoredItem> {
  if (!item?.id) {
    return err(createError(ErrorCode.API_ERROR,
      `Microsoft Graph accepted ${file.name} but returned no item id; check your OneDrive "${TEAMS_CHAT_FILES_FOLDER}" folder for it before retrying`,
      { retryable: false }));
  }
  return ok({ id: item.id, webUrl: item.webUrl });
}

function readError(file: LocalUploadFile, error: unknown): McpError {
  return createError(ErrorCode.INVALID_INPUT,
    `Reading ${file.path} failed: ${error instanceof Error ? error.message : String(error)}`, { retryable: false });
}

/** Reads back the fields an upload response may omit (SharePoint IDs). */
async function getUploadedItem(itemId: string, token: string): Promise<Result<UploadedDriveItem>> {
  const params = new URLSearchParams({ $select: UPLOADED_ITEM_SELECT });
  const response = await httpRequest<RawGraphDriveItem>(`${GRAPH_API.driveItem(itemId)}?${params.toString()}`, {
    method: 'GET',
    headers: bearer(token),
  });
  if (!response.ok) return err(graphFailure(response.error, token, 'Reading the uploaded file failed'));

  const item = response.value.data;
  const uniqueId = item.sharepointIds?.listItemUniqueId?.toLowerCase() ?? uniqueIdFromETag(item.eTag);
  const siteUrl = item.sharepointIds?.siteUrl;
  if (!item.id || !item.name || !item.webUrl || !uniqueId || !siteUrl) {
    return err(createError(ErrorCode.API_ERROR,
      'Microsoft Graph did not return the SharePoint details Teams needs for the uploaded file.',
      { retryable: false }));
  }
  return ok({
    id: item.id,
    name: item.name,
    size: item.size ?? 0,
    webUrl: item.webUrl,
    uniqueId,
    sharepointIds: {
      listId: item.sharepointIds?.listId,
      siteId: item.sharepointIds?.siteId,
      siteUrl,
      webId: item.sharepointIds?.webId,
    },
  });
}

/** Errors about a particular recipient; anything else (policy, throttling, outage, token) applies to all. */
const RECIPIENT_ERROR_CODES = new Set([ErrorCode.INVALID_INPUT, ErrorCode.NOT_FOUND]);

/**
 * Grants read access on a drive item to users by Entra object ID, without an
 * invitation email. Requests are batched. A batch refused for a
 * recipient-specific reason is retried one by one so the failures can be
 * named; a systemic refusal marks every remaining recipient failed with that
 * error and stops (the token may have just been discarded).
 */
export async function grantReadAccess(itemId: string, objectIds: string[], token: string): Promise<GrantResult> {
  const result: GrantResult = { granted: [], failed: [] };
  const failRest = (from: number, error: McpError) => {
    result.failed.push(...objectIds.slice(from).map(objectId => ({ objectId, error })));
    return result;
  };
  for (let i = 0; i < objectIds.length; i += GRAPH_INVITE_BATCH_SIZE) {
    const batch = objectIds.slice(i, i + GRAPH_INVITE_BATCH_SIZE);
    const batchError = await invite(itemId, batch, token);
    if (!batchError) {
      result.granted.push(...batch);
      continue;
    }
    if (!RECIPIENT_ERROR_CODES.has(batchError.code)) return failRest(i, batchError);
    if (batch.length === 1) {
      result.failed.push({ objectId: batch[0], error: batchError });
      continue;
    }
    for (let j = 0; j < batch.length; j++) {
      const error = await invite(itemId, [batch[j]], token);
      if (!error) result.granted.push(batch[j]);
      else if (RECIPIENT_ERROR_CODES.has(error.code)) result.failed.push({ objectId: batch[j], error });
      else return failRest(i + j, error);
    }
  }
  return result;
}

/** The invite request body Graph expects. */
export function buildInviteBody(objectIds: string[]): Record<string, unknown> {
  return {
    recipients: objectIds.map(objectId => ({ objectId })),
    requireSignIn: true,
    sendInvitation: false,
    roles: ['read'],
  };
}

async function invite(itemId: string, objectIds: string[], token: string): Promise<McpError | null> {
  const response = await httpRequest<unknown>(GRAPH_API.driveItemInvite(itemId), {
    method: 'POST',
    headers: { ...bearer(token), 'Content-Type': 'application/json' },
    body: JSON.stringify(buildInviteBody(objectIds)),
  });
  return response.ok ? null : graphFailure(response.error, token, 'Granting access failed');
}
