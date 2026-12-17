import { describe, it, expect } from 'vitest';
import { parseMessageCards, MAX_CARD_TEXT_CHARS, type MessageCard } from './parsers-cards.js';

const ADAPTIVE = 'application/vnd.microsoft.card.adaptive';
const FORM_URL = 'https://forms.cloud.microsoft/Pages/ResponsePage.aspx?id=abc&origin=Invitation';
const ISSUE_URL = 'https://contoso.atlassian.net/browse/PROJ-1';

function message(cards: unknown) {
  return { properties: { cards: typeof cards === 'string' ? cards : JSON.stringify(cards) } };
}

function card(content: unknown, extra: Record<string, unknown> = {}) {
  return { cardClientId: '1', contentType: ADAPTIVE, content: { type: 'AdaptiveCard', version: '1.3', ...content as object }, ...extra };
}

describe('parseMessageCards', () => {
  type Case = { name: string; cards: unknown[]; expected: MessageCard[] };

  it.each<Case>([
    {
      name: 'a form invitation: title, text and the form link',
      cards: [card({
        body: [
          { type: 'Container', items: [{ type: 'ColumnSet', columns: [{ type: 'Column', items: [{ type: 'TextBlock', text: 'Team survey' }] }] }] },
          { type: 'TextBlock', text: 'Tell us how the sprint went.' },
          { type: 'ActionSet', actions: [{ type: 'Action.OpenUrl', title: 'Start now', url: FORM_URL }] },
        ],
      }, { name: 'Team survey' })],
      expected: [{ title: 'Team survey', text: 'Tell us how the sprint went.', links: [{ title: 'Start now', url: FORM_URL }] }],
    },
    {
      name: 'a link preview from an app, with facts',
      cards: [card({
        body: [
          { type: 'TextBlock', text: `[PROJ-1: Fix login](${ISSUE_URL})` },
          { type: 'FactSet', facts: [{ title: 'Status', value: 'New' }, { title: 'Assignee', value: 'Ana' }] },
        ],
        actions: [{ type: 'Action.OpenUrl', title: 'Open', url: ISSUE_URL }, { type: 'Action.Submit', title: 'Comment' }],
      }, { appName: 'Jira Cloud' })],
      expected: [{ app: 'Jira Cloud', text: `[PROJ-1: Fix login](${ISSUE_URL})\nStatus: New\nAssignee: Ana`, links: [{ title: 'Open', url: ISSUE_URL }] }],
    },
    {
      name: 'a link on a whole container, given once',
      cards: [card({
        body: [{ type: 'Container', selectAction: { type: 'Action.OpenUrl', url: ISSUE_URL }, items: [{ type: 'TextBlock', text: 'PROJ-1' }] }],
        actions: [{ type: 'Action.OpenUrl', title: 'Open', url: ISSUE_URL }],
      })],
      expected: [{ text: 'PROJ-1', links: [{ url: ISSUE_URL }] }],
    },
    {
      name: 'rich text runs on one line',
      cards: [card({ body: [{ type: 'RichTextBlock', inlines: [{ type: 'TextRun', text: 'Build ' }, 'failed ', { type: 'TextRun', text: 'on main' }] }] })],
      expected: [{ text: 'Build failed on main' }],
    },
    {
      name: 'the text of a card shown by a button',
      cards: [card({ body: [], actions: [{ type: 'Action.ShowCard', title: 'Details', card: { type: 'AdaptiveCard', body: [{ type: 'TextBlock', text: 'More details' }] } }] })],
      expected: [{ text: 'More details' }],
    },
    {
      name: 'a long text, cut',
      cards: [card({ body: [{ type: 'TextBlock', text: 'x'.repeat(MAX_CARD_TEXT_CHARS + 10) }] })],
      expected: [{ text: `${'x'.repeat(MAX_CARD_TEXT_CHARS - 1)}…` }],
    },
    {
      name: 'only the cards with something to show',
      cards: [
        card({ body: [{ type: 'TextBlock', text: 'Add Jira Cloud to this chat to see a preview of your link.' }], actions: [{ type: 'Action.Submit', title: 'Add' }] }, { appName: 'Jira Cloud', sourceType: 'APP_INSTALL_TO_CONVERSATION' }),
        card({ body: [{ type: 'Image', url: 'https://example.com/a.png' }] }),
        card({ body: [{ type: 'TextBlock', text: 'Kept' }] }),
      ],
      expected: [{ text: 'Kept' }],
    },
  ])('$name', ({ cards, expected }) => {
    expect(parseMessageCards(message(cards))).toEqual(expected);
  });

  it.each([
    { name: 'no cards property', msg: { properties: {} } },
    { name: 'an empty list', msg: message('[]') },
    { name: 'invalid JSON', msg: message('[{') },
    { name: 'not a list', msg: message({ contentType: ADAPTIVE }) },
    { name: 'a card that is not an Adaptive Card', msg: message([{ contentType: 'application/vnd.microsoft.card.hero', content: { title: 'Hi' } }]) },
    { name: 'only a prompt to add an app', msg: message([card({ body: [{ type: 'TextBlock', text: 'Add' }] }, { sourceType: 'APP_INSTALL_TO_CONVERSATION' })]) },
  ])('returns undefined for $name', ({ msg }) => {
    expect(parseMessageCards(msg)).toBeUndefined();
  });
});
