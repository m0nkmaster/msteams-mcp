/**
 * File attachments for chat messages (`teams_send_message` `attachments`).
 *
 * Mirrors what Teams web does when you attach a file in a 1:1 or group chat:
 *
 * 1. Upload the file to the sender's OneDrive "Microsoft Teams Chat Files"
 *    folder (`graph-upload-api.ts`).
 * 2. Grant the other chat members read access (Graph invite by object ID).
 * 3. Reference the file from the message's `properties.files` (built here,
 *    sent by `sendMessage()`).
 *
 * Only self-notes, 1:1 and group/meeting chats are supported. Channel files
 * live in the team's SharePoint site, not the sender's OneDrive, so channels
 * are refused before anything is uploaded.
 *
 * Every local file is validated before the first upload. Members that cannot
 * be granted access (non-`8:orgid` identities such as federated or anonymous
 * users, or a refused grant) are reported as warnings; the files are still
 * attached for everyone else.
 */

import { httpRequest } from '../utils/http.js';
import { CHATSVC_API, getSkypeAuthHeaders } from '../utils/api-config.js';
import { requireGraphTokenAsync, requireMessageAuthWithConfig } from '../utils/auth-guards.js';
import { openLocalUpload, parseUploadRoots, type LocalUploadFile } from '../utils/local-files.js';
import { extractOneOnOneMemberIds } from './chatsvc-messaging.js';
import { uploadChatFile, grantReadAccess, type UploadedDriveItem } from './graph-upload-api.js';
import { type Result, ok, err } from '../types/result.js';
import { type McpError, ErrorCode, createError } from '../types/errors.js';
import type { RawThreadResponse } from '../types/api-responses.js';
import { MAX_MESSAGE_ATTACHMENTS, MRI_ORGID_PREFIX, SELF_CHAT_ID, TEAMS_CHAT_FILES_FOLDER, UPLOAD_ROOTS_ENV } from '../constants.js';

// ─────────────────────────────────────────────────────────────────────────────
// Types
// ─────────────────────────────────────────────────────────────────────────────

/** One requested attachment. */
export interface AttachmentRequest {
  /** Absolute path on the machine running the server. */
  path: string;
}

/**
 * One entry of a chatsvc message's `properties.files` (sent JSON-encoded), in
 * the shape the Teams web client produces for a OneDrive chat file.
 */
export interface ChatFileEntry {
  '@type': 'http://schema.skype.com/File';
  version: 2;
  id: string;
  itemid: string;
  fileName: string;
  fileType: string;
  title: string;
  type: string;
  state: 'active';
  baseUrl: string;
  objectUrl: string;
  fileInfo: {
    itemId: null;
    fileUrl: string;
    siteUrl: string;
    serverRelativeUrl: string;
    shareUrl: null;
    shareId: null;
  };
  fileChicletState: { serviceName: 'p2p'; state: 'active' };
  /** Who may open the file: the specific people it was shared with. */
  permissionScope: typeof FILE_PERMISSION_SCOPE;
  sharepointIds: {
    listId: string | null;
    listItemUniqueId: string;
    siteId: string | null;
    siteUrl: string;
    webId: string | null;
  };
  chicletBreadcrumbs: null;
  providerData: string;
  botFileProperties: Record<string, never>;
  isUploadError: null;
  progressComplete: null;
  filePreview: { previewUrl: string; previewHeight: number; previewWidth: number };
  publication: null;
  site: null;
}

/** An uploaded attachment, as reported back to the caller. */
export interface UploadedAttachment {
  /** Local path it was read from. */
  path: string;
  /** Name in OneDrive (may carry a rename suffix after a name clash). */
  name: string;
  size: number;
  /** Where the file lives in the sender's OneDrive. */
  webUrl: string;
  /** Number of chat members granted read access. */
  sharedWith: number;
}

/** Attachments ready to send, plus anything the caller should be told. */
export interface PreparedAttachments {
  files: ChatFileEntry[];
  uploaded: UploadedAttachment[];
  /** Partial failures (members without access, unknown roster). */
  warnings: string[];
}

/** An error that happened after some files were already uploaded. */
export interface AttachmentFailure {
  error: McpError;
  /** Files uploaded before the failure; they stay in the sender's OneDrive. */
  uploaded: UploadedAttachment[];
}

// ─────────────────────────────────────────────────────────────────────────────
// Conversation classification and roster
// ─────────────────────────────────────────────────────────────────────────────

/** Teams-web permission scope for files shared with specific chat members. */
export const FILE_PERMISSION_SCOPE = 'users';

/** chatsvc thread types that are channels or teams. */
const CHANNEL_THREAD_TYPES = new Set(['topic', 'space']);

/** Where the attachment goes, judged from the conversation ID alone. */
export type AttachmentTarget =
  | { kind: 'self' }
  | { kind: 'oneOnOne'; memberIds: string[] }
  | { kind: 'chat' }
  /** `@thread.skype` is used by legacy channels and legacy group chats alike. */
  | { kind: 'ambiguous' }
  | { kind: 'channel' }
  | { kind: 'unsupported' };

export function classifyAttachmentTarget(conversationId: string): AttachmentTarget {
  if (conversationId === SELF_CHAT_ID) return { kind: 'self' };
  const oneOnOne = extractOneOnOneMemberIds(conversationId);
  if (oneOnOne) return { kind: 'oneOnOne', memberIds: oneOnOne };
  if (/^19:.+@thread\.tacv2$/.test(conversationId)) return { kind: 'channel' };
  if (/^19:.+@thread\.v2$/.test(conversationId)) return { kind: 'chat' };
  if (/^19:.+@thread\.skype$/.test(conversationId)) return { kind: 'ambiguous' };
  return { kind: 'unsupported' };
}

function channelError(): McpError {
  return createError(ErrorCode.INVALID_INPUT,
    'File attachments are not supported in channels yet: channel files are stored in the team\'s SharePoint site, not your OneDrive.',
    { retryable: false, suggestions: [
      'Upload the file to the channel\'s Files tab in Teams and send its link',
      'Or attach the file in a 1:1 or group chat instead',
    ] });
}

interface Roster {
  members: string[];
  isChannel: boolean;
}

/** Fetches a thread's member MRIs and whether it is a channel. */
async function getRoster(conversationId: string): Promise<Result<Roster>> {
  const authResult = requireMessageAuthWithConfig();
  if (!authResult.ok) return authResult;
  const { auth, region, baseUrl } = authResult.value;
  const response = await httpRequest<RawThreadResponse>(CHATSVC_API.thread(region, conversationId, baseUrl), {
    method: 'GET',
    headers: getSkypeAuthHeaders(auth.skypeToken, auth.authToken, baseUrl),
  });
  if (!response.ok) return response;
  const data = response.value.data;
  const threadType = data.properties?.threadType?.toLowerCase();
  const productType = data.properties?.productThreadType ?? '';
  return ok({
    members: (data.members ?? []).map(m => m.id).filter((id): id is string => !!id),
    isChannel: (!!threadType && CHANNEL_THREAD_TYPES.has(threadType)) || productType.includes('Channel') || productType === 'TeamsTeam',
  });
}

/** Splits member MRIs into Entra object IDs to grant and identities that can't be granted. */
export function selectRecipients(members: string[], selfMri: string): { objectIds: string[]; skipped: string[] } {
  const self = selfMri.toLowerCase();
  const objectIds = new Set<string>();
  const skipped: string[] = [];
  for (const mri of members) {
    const lower = mri.toLowerCase();
    if (lower === self) continue;
    if (lower.startsWith(MRI_ORGID_PREFIX)) objectIds.add(lower.slice(MRI_ORGID_PREFIX.length));
    else skipped.push(mri);
  }
  return { objectIds: [...objectIds], skipped };
}

// ─────────────────────────────────────────────────────────────────────────────
// properties.files
// ─────────────────────────────────────────────────────────────────────────────

function fileExtension(name: string): string {
  const dot = name.lastIndexOf('.');
  return dot > 0 && dot < name.length - 1 ? name.slice(dot + 1).toLowerCase() : '';
}

/** Builds the `properties.files` entry Teams web sends for an uploaded chat file. */
export function buildChatFileEntry(item: UploadedDriveItem): ChatFileEntry {
  const siteUrl = item.sharepointIds.siteUrl.endsWith('/') ? item.sharepointIds.siteUrl : `${item.sharepointIds.siteUrl}/`;
  const type = fileExtension(item.name);
  return {
    '@type': 'http://schema.skype.com/File',
    version: 2,
    id: item.uniqueId,
    itemid: item.uniqueId,
    fileName: item.name,
    fileType: type,
    title: item.name,
    type,
    state: 'active',
    baseUrl: siteUrl,
    objectUrl: item.webUrl,
    fileInfo: {
      itemId: null,
      fileUrl: item.webUrl,
      siteUrl,
      serverRelativeUrl: '',
      shareUrl: null,
      shareId: null,
    },
    fileChicletState: { serviceName: 'p2p', state: 'active' },
    permissionScope: FILE_PERMISSION_SCOPE,
    sharepointIds: {
      listId: item.sharepointIds.listId ?? null,
      listItemUniqueId: item.uniqueId,
      siteId: item.sharepointIds.siteId ?? null,
      siteUrl: item.sharepointIds.siteUrl,
      webId: item.sharepointIds.webId ?? null,
    },
    chicletBreadcrumbs: null,
    providerData: '',
    botFileProperties: {},
    isUploadError: null,
    progressComplete: null,
    filePreview: { previewUrl: '', previewHeight: 0, previewWidth: 0 },
    publication: null,
    site: null,
  };
}

// ─────────────────────────────────────────────────────────────────────────────
// Orchestration
// ─────────────────────────────────────────────────────────────────────────────

/** Appends where already-uploaded files are, so none is left as an invisible orphan. */
export function withUploadedLocations(error: McpError, uploaded: UploadedAttachment[], context: string): McpError {
  if (uploaded.length === 0) return error;
  const where = uploaded.map(u => `${u.name}: ${u.webUrl}`).join('; ');
  return {
    ...error,
    message: `${error.message} ${context} Already uploaded to your OneDrive "${TEAMS_CHAT_FILES_FOLDER}" folder (${uploaded.length} file(s)): ${where}`,
    suggestions: [...error.suggestions, 'Retrying uploads the files again (renamed); delete the copies listed above from OneDrive if they are not needed'],
  };
}

async function closeAll(files: LocalUploadFile[]): Promise<void> {
  await Promise.all(files.map(f => f.close().catch(() => undefined)));
}

/**
 * Validates, uploads and shares the attachments for a message to
 * `conversationId`. Nothing is uploaded unless every file and the target are
 * valid. On failure after an upload, the error lists the uploaded files.
 */
export async function prepareChatAttachments(
  conversationId: string,
  attachments: AttachmentRequest[],
): Promise<Result<PreparedAttachments, AttachmentFailure>> {
  const fail = (error: McpError, uploaded: UploadedAttachment[] = []) => err<AttachmentFailure>({ error, uploaded });

  if (attachments.length > MAX_MESSAGE_ATTACHMENTS) {
    return fail(createError(ErrorCode.INVALID_INPUT,
      `At most ${MAX_MESSAGE_ATTACHMENTS} attachments per message`, { retryable: false }));
  }
  const target = classifyAttachmentTarget(conversationId);
  if (target.kind === 'channel') return fail(channelError());
  if (target.kind === 'unsupported') {
    return fail(createError(ErrorCode.INVALID_INPUT,
      `File attachments are only supported in 1:1 chats, group/meeting chats and self-notes (${SELF_CHAT_ID}); ${conversationId} is none of these.`,
      { retryable: false }));
  }

  const roots = parseUploadRoots(process.env[UPLOAD_ROOTS_ENV]);
  if (!roots.ok) return fail(roots.error);

  const authResult = requireMessageAuthWithConfig();
  if (!authResult.ok) return fail(authResult.error);
  const selfMri = authResult.value.auth.userMri;

  const warnings: string[] = [];
  let members: string[] = [];
  if (target.kind === 'oneOnOne') {
    members = target.memberIds.map(id => `${MRI_ORGID_PREFIX}${id}`);
  } else if (target.kind === 'chat' || target.kind === 'ambiguous') {
    const roster = await getRoster(conversationId);
    if (roster.ok && roster.value.isChannel) return fail(channelError());
    if (!roster.ok) {
      // A legacy @thread.skype ID may be a channel; don't guess.
      if (target.kind === 'ambiguous') return fail(roster.error);
      warnings.push(`Could not read the chat's members (${roster.error.message}); the files were not shared with anyone, so other members will have to request access.`);
    } else {
      members = roster.value.members;
    }
  }

  const { objectIds, skipped } = selectRecipients(members, selfMri);
  if (skipped.length > 0) {
    warnings.push(`Not shared with ${skipped.length} member(s) outside your organisation's directory (${skipped.join(', ')}); they will have to request access to the files.`);
  }

  // Validate every file before uploading any.
  const opened: LocalUploadFile[] = [];
  try {
    for (const attachment of attachments) {
      const file = await openLocalUpload(attachment.path, { roots: roots.value });
      if (!file.ok) return fail(file.error);
      opened.push(file.value);
    }

    const token = await requireGraphTokenAsync();
    if (!token.ok) return fail(token.error);

    const files: ChatFileEntry[] = [];
    const uploaded: UploadedAttachment[] = [];
    for (const file of opened) {
      const item = await uploadChatFile(file, token.value);
      if (!item.ok) {
        return fail(withUploadedLocations(item.error, uploaded, 'The message was not sent.'), uploaded);
      }
      let sharedWith = 0;
      if (objectIds.length > 0) {
        const grant = await grantReadAccess(item.value.id, objectIds, token.value);
        sharedWith = grant.granted.length;
        if (grant.failed.length > 0) {
          const reasons = [...new Set(grant.failed.map(f => f.error.message))].join('; ');
          warnings.push(`${item.value.name}: could not grant access to ${grant.failed.length} member(s) (${grant.failed.map(f => f.objectId).join(', ')}): ${reasons}`);
        }
      }
      uploaded.push({ path: file.path, name: item.value.name, size: item.value.size, webUrl: item.value.webUrl, sharedWith });
      files.push(buildChatFileEntry(item.value));
    }
    return ok({ files, uploaded, warnings });
  } finally {
    await closeAll(opened);
  }
}
