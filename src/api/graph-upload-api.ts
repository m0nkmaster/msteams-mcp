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
import { SHAREPOINT_HOST, graphAuthError } from './graph-files-api.js';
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
 * folder and returns the resulting drive item (possibly renamed).
 */
export async function uploadChatFile(file: LocalUploadFile, token: string): Promise<Result<UploadedDriveItem>> {
  const uploaded = file.size <= GRAPH_SIMPLE_UPLOAD_MAX_BYTES
    ? await simpleUpload(file, token)
    : await sessionUpload(file, token);
  if (!uploaded.ok) return uploaded;
  return getUploadedItem(uploaded.value, token);
}

/** One PUT with the whole (small) file. Not retried: a retry could duplicate it. */
async function simpleUpload(file: LocalUploadFile, token: string): Promise<Result<string>> {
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
  return itemIdOf(response.value.data, file);
}

/**
 * Resumable upload: create a session, then PUT consecutive chunks to its
 * pre-authenticated SharePoint URL (no bearer token). Chunks are retried by
 * `httpRequest`, which is safe because each PUT names its byte range. A failed
 * upload cancels the session so no partial file is left behind.
 */
async function sessionUpload(file: LocalUploadFile, token: string): Promise<Result<string>> {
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
      timeoutMs: GRAPH_UPLOAD_REQUEST_TIMEOUT_MS,
    });
    if (!response.ok) {
      await cancelSession(uploadUrl);
      return err({ ...response.error, message: `Uploading ${file.name} failed at byte ${start}: ${response.error.message}` });
    }
    if (end === file.size - 1) return itemIdOf(response.value.data, file);
  }
  // Unreachable for size > 0: sessions are only used above the simple-upload limit.
  return err(createError(ErrorCode.API_ERROR, `Upload of ${file.name} did not complete`, { retryable: false }));
}

async function cancelSession(uploadUrl: string): Promise<void> {
  await httpRequest(uploadUrl, { method: 'DELETE', redirect: 'error', maxRetries: 1 }).catch(() => undefined);
}

function isSharePointUrl(url: string | undefined): url is string {
  if (!url) return false;
  try {
    const parsed = new URL(url);
    return parsed.protocol === 'https:' && SHAREPOINT_HOST.test(parsed.hostname);
  } catch {
    return false;
  }
}

function itemIdOf(item: RawGraphDriveItem, file: LocalUploadFile): Result<string> {
  if (!item?.id) {
    return err(createError(ErrorCode.API_ERROR,
      `Microsoft Graph accepted ${file.name} but returned no item id`, { retryable: false }));
  }
  return ok(item.id);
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
      `Microsoft Graph did not return the SharePoint details Teams needs for the uploaded file${item.webUrl ? ` (${item.webUrl})` : ''}`,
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

/**
 * Grants read access on a drive item to users by Entra object ID, without an
 * invitation email. Requests are batched; when a batch is refused, its
 * recipients are retried one by one so the failures can be named.
 */
export async function grantReadAccess(itemId: string, objectIds: string[], token: string): Promise<GrantResult> {
  const result: GrantResult = { granted: [], failed: [] };
  for (let i = 0; i < objectIds.length; i += GRAPH_INVITE_BATCH_SIZE) {
    const batch = objectIds.slice(i, i + GRAPH_INVITE_BATCH_SIZE);
    const batchError = await invite(itemId, batch, token);
    if (!batchError) {
      result.granted.push(...batch);
      continue;
    }
    if (batch.length === 1) {
      result.failed.push({ objectId: batch[0], error: batchError });
      continue;
    }
    for (const objectId of batch) {
      const error = await invite(itemId, [objectId], token);
      if (error) result.failed.push({ objectId, error });
      else result.granted.push(objectId);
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
