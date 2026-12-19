/**
 * Downloads of pictures pasted in messages, from the Teams media service (AMS:
 * `*.asm.skype.com` and `*.asyncgw.teams.microsoft.com`).
 *
 * Auth: the same skype token as messages, as `Authorization: skype_token …`.
 * `isTeamsMediaUrl()` limits the hosts it can be sent to.
 */

import { isAbsolute } from 'node:path';
import { type Result, ok, err } from '../types/result.js';
import { type McpError, ErrorCode, createError } from '../types/errors.js';
import { requireMessageAuth } from '../utils/auth-guards.js';
import { isTeamsMediaUrl } from '../utils/parsers-images.js';
import { streamToFile, type DownloadedFile } from './graph-files-api.js';

/** Downloads a picture to `outputPath` (absolute; parent must exist; never overwrites). */
export async function downloadPicture(url: string, outputPath: string): Promise<Result<DownloadedFile>> {
  if (!isTeamsMediaUrl(url)) {
    return err(createError(ErrorCode.INVALID_INPUT, 'url must be a picture URL from the imageUrls of a message'));
  }
  if (!isAbsolute(outputPath)) {
    return err(createError(ErrorCode.INVALID_INPUT, 'outputPath must be an absolute file path'));
  }

  const auth = requireMessageAuth();
  if (!auth.ok) return auth;

  const saved = await streamToFile(url, outputPath, undefined, {
    headers: { Authorization: `skype_token ${auth.value.skypeToken}` },
    httpError: pictureError,
  });
  if (!saved.ok) return saved;
  return ok({
    outputPath,
    size: saved.value.size,
    contentType: saved.value.contentType ?? 'application/octet-stream',
    sha256: saved.value.sha256,
  });
}

/** The service answers 401 only for a bad token, and 404 for a picture that is not there. */
function pictureError(status: number): McpError {
  switch (status) {
    case 401:
      return createError(ErrorCode.AUTH_EXPIRED, 'The Teams media service rejected the messaging token');
    case 403:
      return createError(ErrorCode.ACCESS_DENIED, 'You don\'t have access to this picture', { retryable: false });
    case 404:
      return createError(ErrorCode.NOT_FOUND, 'Picture not found. It may have been deleted.', { retryable: false });
    default:
      return createError(ErrorCode.API_ERROR, `Picture download failed: HTTP ${status}`, { retryable: status >= 500 });
  }
}
