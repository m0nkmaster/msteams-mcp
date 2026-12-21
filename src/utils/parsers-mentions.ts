/**
 * Mention parsing from raw chatsvc messages.
 */

import type { RawChatsvcMessage } from '../types/api-responses.js';

/** Someone or something mentioned in a message. */
export interface MessageMention {
  /** The person's MRI, the conversation ID for everyone and channel mentions, or the tag ID. */
  mri: string;
  /** Name as shown in the message. */
  displayName: string;
  /** Teams' mentionType: person, everyone, channel, tag. */
  type: string;
}

/**
 * Parses properties.mentions (a JSON string) into one entry per mentioned person or group.
 *
 * Teams often splits a name into one mention per word ("Ana", "Silva"), with the same MRI and
 * consecutive itemids. Those parts are joined back into one name. A person mentioned again later
 * in the message is listed once.
 */
export function parseMentions(msg: RawChatsvcMessage): MessageMention[] | undefined {
  const raw = msg.properties?.mentions;
  let list: unknown;
  try {
    list = typeof raw === 'string' ? JSON.parse(raw) : raw;
  } catch {
    return undefined;
  }
  if (!Array.isArray(list)) return undefined;

  const items = list
    .filter((item): item is Record<string, unknown> => typeof item === 'object' && item !== null && typeof item.mri === 'string' && item.mri !== '')
    .sort((a, b) => Number(a.itemid) - Number(b.itemid));

  const mentions: MessageMention[] = [];
  let previous: { mri: string; entry?: MessageMention } | undefined;
  for (const item of items) {
    const mri = item.mri as string;
    const name = typeof item.displayName === 'string' ? item.displayName.trim() : '';
    if (previous?.mri === mri) {
      if (previous.entry && name) previous.entry.displayName = `${previous.entry.displayName} ${name}`.trim();
      continue;
    }
    const entry = mentions.some(m => m.mri === mri)
      ? undefined
      : { mri, displayName: name, type: typeof item.mentionType === 'string' ? item.mentionType : 'person' };
    if (entry) mentions.push(entry);
    previous = { mri, entry };
  }
  return mentions.length > 0 ? mentions : undefined;
}
