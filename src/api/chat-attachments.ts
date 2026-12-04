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
 * The target, its member list and every local file are checked before the
 * first upload, so an error up to that point (including an auth error, which
 * makes the server log in and re-run the call) has uploaded nothing. After the
 * first upload, errors never carry an auth code, so a re-run can't upload
 * duplicates, and they list the files already uploaded. Members that can't be
 * granted access (non-`8:orgid` identities, refused grants) become warnings;
 * the files are still attached for everyone else.
 */

import { httpRequest } from '../utils/http.js';
import { CHATSVC_API, getSkypeAuthHeaders } from '../utils/api-config.js';
import { requireGraphTokenAsync, requireMessageAuthWithConfig } from '../utils/auth-guards.js';
import { openLocalUpload, parseUploadRoots, type LocalUploadFile } from '../utils/local-files.js';
import { extractOneOnOneMemberIds, isChannelThread } from './chatsvc-messaging.js';
import { uploadChatFile, grantReadAccess, type UploadedDriveItem } from './graph-upload-api.js';
import { type Result, ok, err } from '../types/result.js';
import { type McpError, ErrorCode, createError } from '../types/errors.js';
import type { RawThreadResponse } from '../types/api-responses.js';
import type { ChatFileEntry } from '../types/teams.js';
import {
  MAX_MESSAGE_ATTACHMENTS,
  MRI_BOT_PREFIX,
  MRI_ORGID_PREFIX,
  SELF_CHAT_ID,
  TEAMS_CHAT_FILES_FOLDER,
  UPLOAD_ROOTS_ENV,
} from '../constants.js';

// ─────────────────────────────────────────────────────────────────────────────
// Types
// ─────────────────────────────────────────────────────────────────────────────

/** One requested attachment. */
export interface AttachmentRequest {
  /** Absolute path on the machine running the server. */
  path: string;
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
  /** Partial failures: members who could not be given access. */
  warnings: string[];
}

// ─────────────────────────────────────────────────────────────────────────────
// Conversation classification and roster
// ─────────────────────────────────────────────────────────────────────────────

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
  return ok({
    members: (data.members ?? []).map(m => m.id).filter((id): id is string => !!id),
    isChannel: isChannelThread(data.properties?.productThreadType, data.properties?.threadType?.toLowerCase()),
  });
}

/**
 * Splits member MRIs into Entra object IDs to grant and identities that can't
 * be granted. Self and bots (which never open files) are left out.
 */
export function selectRecipients(members: string[], selfMri: string): { objectIds: string[]; skipped: string[] } {
  const self = selfMri.toLowerCase();
  const objectIds = new Set<string>();
  const skipped: string[] = [];
  for (const mri of members) {
    const lower = mri.toLowerCase();
    if (lower === self || lower.startsWith(MRI_BOT_PREFIX)) continue;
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
    // Shared with specific people (the invite grants), never "anyone with the link".
    permissionScope: 'users',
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

/**
 * For an error after files were uploaded: names where they are, and turns an
 * auth error into a non-auth one, since the server's auto-login would re-run
 * the call and upload (and share) every file again.
 */
export function withUploadedLocations(error: McpError, uploaded: UploadedAttachment[], context: string): McpError {
  if (uploaded.length === 0) return error;
  const where = uploaded.map(u => `${u.name}: ${u.webUrl}`).join('; ');
  const message = `${error.message} ${context} Already uploaded to your OneDrive "${TEAMS_CHAT_FILES_FOLDER}" folder (${uploaded.length} file(s)): ${where}`;
  if (error.code === ErrorCode.AUTH_REQUIRED || error.code === ErrorCode.AUTH_EXPIRED) {
    return createError(ErrorCode.API_ERROR, message, { retryable: false, suggestions: [
      'Run teams_login, then resend the message',
      'The files are already uploaded at the links above: resend them as links, or delete them from OneDrive before resending with attachments',
    ] });
  }
  return {
    ...error,
    message,
    // A blind retry would upload and share every file again.
    retryable: false,
    suggestions: [...error.suggestions, 'Retrying uploads the files again (renamed); delete the copies listed above from OneDrive if they are not needed'],
  };
}

async function closeAll(files: LocalUploadFile[]): Promise<void> {
  await Promise.all(files.map(f => f.close().catch(() => undefined)));
}

/**
 * Validates, uploads and shares the attachments for a message to
 * `conversationId`. Nothing is uploaded unless the target, its member list
 * and every file are valid. On failure after an upload, the error lists the
 * uploaded files.
 */
export async function prepareChatAttachments(
  conversationId: string,
  attachments: AttachmentRequest[],
): Promise<Result<PreparedAttachments>> {
  if (attachments.length > MAX_MESSAGE_ATTACHMENTS) {
    return err(createError(ErrorCode.INVALID_INPUT,
      `At most ${MAX_MESSAGE_ATTACHMENTS} attachments per message`, { retryable: false }));
  }
  const target = classifyAttachmentTarget(conversationId);
  if (target.kind === 'channel') return err(channelError());
  if (target.kind === 'unsupported') {
    return err(createError(ErrorCode.INVALID_INPUT,
      `File attachments are only supported in 1:1 chats, group/meeting chats and self-notes (${SELF_CHAT_ID}); ${conversationId} is none of these.`,
      { retryable: false }));
  }

  const roots = parseUploadRoots(process.env[UPLOAD_ROOTS_ENV]);
  if (!roots.ok) return roots;

  const authResult = requireMessageAuthWithConfig();
  if (!authResult.ok) return authResult;
  const selfMri = authResult.value.auth.userMri;

  let members: string[] = [];
  if (target.kind === 'oneOnOne') {
    members = target.memberIds.map(id => `${MRI_ORGID_PREFIX}${id}`);
  } else if (target.kind === 'chat' || target.kind === 'ambiguous') {
    const roster = await getRoster(conversationId);
    if (!roster.ok) return roster;
    if (roster.value.isChannel) return err(channelError());
    members = roster.value.members;
  }

  const warnings: string[] = [];
  const { objectIds, skipped } = selectRecipients(members, selfMri);
  if (skipped.length > 0) {
    warnings.push(`Not shared with ${skipped.length} member(s) that are not accounts in your organisation's directory (${skipped.join(', ')}); they will have to request access to the files.`);
  }

  // Validate every file before uploading any.
  const opened: LocalUploadFile[] = [];
  try {
    for (const attachment of attachments) {
      const file = await openLocalUpload(attachment.path, { roots: roots.value });
      if (!file.ok) return file;
      opened.push(file.value);
    }

    const token = await requireGraphTokenAsync();
    if (!token.ok) return token;

    const files: ChatFileEntry[] = [];
    const uploaded: UploadedAttachment[] = [];
    for (const file of opened) {
      const item = await uploadChatFile(file, token.value);
      if (!item.ok) return err(withUploadedLocations(item.error, uploaded, 'The message was not sent.'));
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
