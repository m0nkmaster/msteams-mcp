/**
 * Card parsing for chatsvc messages.
 *
 * Apps put Adaptive Cards in `properties.cards` (a JSON string), for example
 * Microsoft Forms invitations and link previews (Jira, Confluence, GitHub).
 * For a Forms invitation the message `content` holds only a placeholder, so the
 * card is the only place with the title, the text and the link. This turns
 * each card into a short summary.
 */

import type { RawChatsvcMessage } from '../types/api-responses.js';

/** Longest card text kept, in characters. */
export const MAX_CARD_TEXT_CHARS = 500;

/** A link a card opens (a button or a link action). */
export interface CardLink {
  title?: string;
  url: string;
}

/** Summary of a card attached to a message. */
export interface MessageCard {
  /** App that posted or unfurled the card (e.g. "Jira Cloud"), when Teams names one. */
  app?: string;
  /** Card name, when it has one (e.g. a form's title). */
  title?: string;
  /** The card's text, one line per text element, cut at MAX_CARD_TEXT_CHARS. */
  text?: string;
  /** Links the card opens. */
  links?: CardLink[];
}

interface RawCard {
  contentType?: string;
  content?: unknown;
  name?: string;
  appName?: string;
  sourceType?: string;
}

const ADAPTIVE_CARD = 'application/vnd.microsoft.card.adaptive';

/** Cards that only ask to add an app to the chat to see a link preview. */
const APP_INSTALL_PROMPT = 'APP_INSTALL_TO_CONVERSATION';

function asRecord(value: unknown): Record<string, unknown> | undefined {
  return value && typeof value === 'object' && !Array.isArray(value) ? value as Record<string, unknown> : undefined;
}

function asText(value: unknown): string | undefined {
  return typeof value === 'string' && value.trim() ? value.trim() : undefined;
}

/** Collects text and links from an Adaptive Card element tree, in reading order. */
function walk(node: unknown, lines: string[], links: CardLink[]): void {
  if (Array.isArray(node)) {
    for (const child of node) walk(child, lines, links);
    return;
  }
  const element = asRecord(node);
  if (!element) return;
  const type = element.type;
  if (type === 'TextBlock') {
    const text = asText(element.text);
    if (text) lines.push(text);
  } else if (type === 'RichTextBlock' && Array.isArray(element.inlines)) {
    const runs = element.inlines.map(i => {
      const run = typeof i === 'string' ? i : asRecord(i)?.text;
      return typeof run === 'string' ? run : '';
    });
    const text = asText(runs.join(''));
    if (text) lines.push(text);
    return;
  } else if (type === 'FactSet' && Array.isArray(element.facts)) {
    for (const fact of element.facts) {
      const f = asRecord(fact);
      const title = asText(f?.title);
      const value = asText(f?.value);
      if (title || value) lines.push([title, value].filter(Boolean).join(': '));
    }
  } else if (type === 'Action.OpenUrl') {
    const url = asText(element.url);
    const title = asText(element.title);
    if (url && !links.some(l => l.url === url)) links.push(title ? { title, url } : { url });
  } else if (type === 'Action.ShowCard') {
    walk(element.card, lines, links);
  }
  // Containers, columns and action lists hold more elements.
  for (const key of ['body', 'items', 'columns', 'actions', 'selectAction']) {
    if (key in element) walk(element[key], lines, links);
  }
}

function summarise(card: RawCard): MessageCard | undefined {
  if (card.contentType !== ADAPTIVE_CARD || card.sourceType === APP_INSTALL_PROMPT) return undefined;
  const lines: string[] = [];
  const links: CardLink[] = [];
  walk(card.content, lines, links);
  const title = asText(card.name);
  if (title && lines[0] === title) lines.shift();
  const chars = Array.from(lines.join('\n'));
  const text = chars.length > MAX_CARD_TEXT_CHARS ? `${chars.slice(0, MAX_CARD_TEXT_CHARS - 1).join('')}…` : chars.join('');
  const summary: MessageCard = {
    ...(asText(card.appName) ? { app: asText(card.appName) } : {}),
    ...(title ? { title } : {}),
    ...(text ? { text } : {}),
    ...(links.length > 0 ? { links } : {}),
  };
  return Object.keys(summary).length > 0 ? summary : undefined;
}

/**
 * Summaries of the Adaptive Cards in a message's `properties.cards`, or
 * undefined when it has none. Prompts to add an app (shown in place of a link
 * preview) are left out; Submit and Execute buttons are left out because they
 * only work inside Teams.
 */
export function parseMessageCards(message: RawChatsvcMessage): MessageCard[] | undefined {
  const raw = message.properties?.cards;
  if (typeof raw !== 'string' || !raw.trim() || raw === '[]') return undefined;
  let parsed: unknown;
  try {
    parsed = JSON.parse(raw);
  } catch {
    return undefined;
  }
  if (!Array.isArray(parsed)) return undefined;
  const cards = parsed
    .map(card => asRecord(card))
    .filter((card): card is Record<string, unknown> => card !== undefined)
    .map(card => summarise(card as RawCard))
    .filter((card): card is MessageCard => card !== undefined);
  return cards.length > 0 ? cards : undefined;
}
