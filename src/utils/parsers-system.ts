/**
 * System messages (members added or removed, topic changes, calls) as short readable text.
 *
 * chatsvc stores these as `ThreadActivity/*` and `Event/Call` messages whose content is XML or
 * JSON full of MRIs and timestamps. Stripping the tags leaves text like
 * "1796137954853 8:orgid:… 8:orgid:…", so they are parsed here instead.
 */

import { MRI_BOT_PREFIX } from '../constants.js';
import { decodeHtmlEntities } from './parsers-html.js';

/** A system message, parsed. People are MRIs, except call participants, which come with names. */
export type SystemEvent =
  | { kind: 'membersAdded' | 'membersRemoved'; initiator?: string; members: string[]; accountDeleted?: boolean }
  | { kind: 'membersJoined'; members: string[] }
  | { kind: 'topicChanged'; initiator?: string; topic: string }
  | { kind: 'callStarted' }
  | { kind: 'callEnded'; seconds?: number; participants: string[]; unnamedParticipants: number }
  | { kind: 'other'; name: string };

function tagValues(xml: string, tag: string): string[] {
  const pattern = new RegExp(`<${tag}(?:\\s[^>]*)?>([^<]*)</${tag}>`, 'gi');
  return [...xml.matchAll(pattern)].map(m => decodeHtmlEntities(m[1]).trim()).filter(Boolean);
}

function parseJson(content: string): Record<string, unknown> | undefined {
  try {
    const value: unknown = JSON.parse(content);
    return value && typeof value === 'object' ? value as Record<string, unknown> : undefined;
  } catch {
    return undefined;
  }
}

function parseCall(content: string): SystemEvent {
  const eventType = tagValues(content, 'callEventType')[0];
  const ended = eventType ? eventType === 'callEnded' : content.includes('<ended/>');
  if (!ended) return eventType && eventType !== 'callStarted' ? { kind: 'other', name: eventType } : { kind: 'callStarted' };

  const participants: string[] = [];
  const seen = new Set<string>();
  let unnamedParticipants = 0;
  let seconds: number | undefined;
  for (const [, identity, body] of content.matchAll(/<part\b[^>]*\bidentity="([^"]*)"[^>]*>([\s\S]*?)<\/part>/g)) {
    const duration = Number(tagValues(body, 'duration')[0]);
    if (Number.isFinite(duration)) seconds = Math.max(seconds ?? 0, duration);
    if (identity.startsWith(MRI_BOT_PREFIX) || seen.has(identity)) continue;
    seen.add(identity);
    const name = tagValues(body, 'displayName')[0];
    if (name) participants.push(name);
    else unnamedParticipants++;
  }
  return { kind: 'callEnded', seconds, participants, unnamedParticipants };
}

/**
 * Parses a system message, or returns undefined for a message a person wrote.
 * Types it does not know become `{ kind: 'other' }`, so their raw content is never shown.
 * `properties` are the message's chatsvc properties: `eventReason: "DeleteUser"` marks a member
 * removed because their account was deleted.
 */
export function parseSystemMessage(
  messageType: string | undefined,
  content: string,
  properties?: Record<string, unknown>
): SystemEvent | undefined {
  if (!messageType?.startsWith('ThreadActivity/') && !messageType?.startsWith('Event/')) return undefined;
  const name = messageType.slice(messageType.indexOf('/') + 1);

  switch (messageType) {
    case 'ThreadActivity/AddMember':
      return { kind: 'membersAdded', initiator: tagValues(content, 'initiator')[0], members: [...new Set(tagValues(content, 'target'))] };
    case 'ThreadActivity/DeleteMember': {
      const members = [...new Set(tagValues(content, 'target'))];
      // A deleted account shows up as the member removing themselves, which is not "left"
      if (properties?.eventReason === 'DeleteUser') return { kind: 'membersRemoved', members, accountDeleted: true };
      return { kind: 'membersRemoved', initiator: tagValues(content, 'initiator')[0], members };
    }
    case 'ThreadActivity/MemberJoined': {
      const members = parseJson(content)?.members;
      const ids = Array.isArray(members)
        ? members.map(m => (m as Record<string, unknown>)?.id).filter((id): id is string => typeof id === 'string')
        : [];
      return { kind: 'membersJoined', members: ids };
    }
    case 'ThreadActivity/TopicUpdate': {
      const topic = tagValues(content, 'value')[0];
      return topic === undefined ? { kind: 'other', name } : { kind: 'topicChanged', initiator: tagValues(content, 'initiator')[0], topic };
    }
    case 'Event/Call':
      return parseCall(content);
    default:
      return { kind: 'other', name };
  }
}

/** The MRIs a system event needs names for. */
export function systemEventMris(event: SystemEvent): string[] {
  switch (event.kind) {
    case 'membersAdded':
    case 'membersRemoved':
      return [...new Set([...(event.initiator ? [event.initiator] : []), ...event.members])];
    case 'membersJoined':
      return event.members;
    case 'topicChanged':
      return event.initiator ? [event.initiator] : [];
    default:
      return [];
  }
}

function plural(count: number, word: string): string {
  return `${count} ${word}${count === 1 ? '' : 's'}`;
}

/** "Ana, Bruno", "Ana and 2 others", or "3 members" when no name is known. */
function listPeople(names: string[], unknown: number, noun = 'member'): string {
  if (names.length === 0) return plural(unknown, noun);
  return unknown > 0 ? `${names.join(', ')} and ${plural(unknown, 'other')}` : names.join(', ');
}

function people(mris: string[], names: Map<string, string>): string {
  const known = mris.map(mri => names.get(mri.toLowerCase())).filter((name): name is string => !!name);
  return listPeople(known, mris.length - known.length);
}

function formatSeconds(total: number): string {
  const h = Math.floor(total / 3600);
  const m = Math.floor((total % 3600) / 60);
  const s = Math.round(total % 60);
  if (h > 0) return m > 0 ? `${h}h ${m}m` : `${h}h`;
  if (m > 0) return s > 0 ? `${m}m ${s}s` : `${m}m`;
  return `${s}s`;
}

/**
 * Describes a system event in one line. `names` maps MRI to display name; people missing from it
 * are counted instead of named ("Added 2 members"), so the text stays readable without a lookup.
 */
export function describeSystemEvent(event: SystemEvent, nameMap: Map<string, string> = new Map()): string {
  const names = new Map([...nameMap].map(([mri, name]) => [mri.toLowerCase(), name]));
  switch (event.kind) {
    case 'membersAdded':
    case 'membersRemoved': {
      const { initiator, members } = event;
      if (initiator && members.length === 1 && members[0] === initiator) {
        return `${people(members, names)} ${event.kind === 'membersAdded' ? 'joined' : 'left'}`;
      }
      const verb = event.kind === 'membersAdded' ? 'added' : 'removed';
      const by = initiator ? names.get(initiator.toLowerCase()) : undefined;
      const text = by ? `${by} ${verb} ${people(members, names)}` : `${verb[0].toUpperCase()}${verb.slice(1)} ${people(members, names)}`;
      return event.kind === 'membersRemoved' && event.accountDeleted ? `${text} (account deleted)` : text;
    }
    case 'membersJoined':
      return `${people(event.members, names)} joined`;
    case 'topicChanged': {
      const by = event.initiator ? names.get(event.initiator.toLowerCase()) : undefined;
      return by ? `${by} changed the topic to "${event.topic}"` : `Topic changed to "${event.topic}"`;
    }
    case 'callStarted':
      return 'Call started';
    case 'callEnded': {
      const ended = event.seconds ? `Call ended after ${formatSeconds(event.seconds)}` : 'Call ended';
      const count = event.participants.length + event.unnamedParticipants;
      return count > 0
        ? `${ended}. Participants: ${listPeople(event.participants, event.unnamedParticipants, 'participant')}`
        : ended;
    }
    case 'other':
      return `System event: ${event.name}`;
  }
}
