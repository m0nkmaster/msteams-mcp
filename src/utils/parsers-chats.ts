/**
 * Chat search result parsing from Substrate suggestions API responses.
 */

/** Chat search result from the Substrate suggestions API. */
export interface ChatSearchResult {
  conversationId: string;       // Conversation ID (19:xxx@thread.v2)
  topic: string;                // Chat name as shown in Teams ('' when the chat has none)
  exactMatch: boolean;          // Topic equals the query (trimmed, single spaces, case-insensitive)
  threadType: string | null;    // e.g. "Chat"
  lastMessageTime: string | null;
  totalMembers: number | null;
  members: string[];            // Display names of the members the suggestion carries (usually a subset)
}

/** Normalises a name for comparison: trimmed, single spaces, lower case. */
function normaliseName(name: string): string {
  return name.trim().replace(/\s+/g, ' ').toLowerCase();
}

/**
 * Parses a single chat suggestion from the API response.
 *
 * @param suggestion - Raw suggestion object from API
 * @param query - The search query, used to set `exactMatch`
 * @returns Parsed chat result or null if the conversation ID is missing
 */
export function parseChatSuggestion(
  suggestion: Record<string, unknown>,
  query: string
): ChatSearchResult | null {
  const threadId = suggestion.ThreadId;
  if (typeof threadId !== 'string' || !threadId) {
    return null;
  }

  const topic = typeof suggestion.Name === 'string' ? suggestion.Name : '';
  const chatMembers = Array.isArray(suggestion.ChatMembers) ? suggestion.ChatMembers as Array<Record<string, unknown> | null> : [];

  return {
    conversationId: threadId,
    topic,
    exactMatch: topic !== '' && normaliseName(topic) === normaliseName(query),
    threadType: typeof suggestion.ThreadType === 'string' ? suggestion.ThreadType : null,
    lastMessageTime: typeof suggestion.LastMessageTime === 'string' ? suggestion.LastMessageTime : null,
    totalMembers: typeof suggestion.TotalChatMembersCount === 'number' ? suggestion.TotalChatMembersCount : null,
    members: chatMembers
      .map(m => m?.DisplayName)
      .filter((name): name is string => typeof name === 'string'),
  };
}

/**
 * Parses chat search results from the Groups/Suggestions structure.
 *
 * @param groups - Raw Groups array from suggestions API response
 * @param query - The search query, used to set `exactMatch`
 * @returns Array of parsed chat results
 */
export function parseChatResults(groups: unknown[] | undefined, query: string): ChatSearchResult[] {
  const results: ChatSearchResult[] = [];

  if (!Array.isArray(groups)) {
    return results;
  }

  for (const group of groups) {
    const suggestions = (group as Record<string, unknown> | null)?.Suggestions;

    if (Array.isArray(suggestions)) {
      for (const suggestion of suggestions) {
        const s = suggestion as Record<string, unknown> | null;
        // Only parse ChatSuggestion entities
        if (s?.EntityType === 'ChatSuggestion') {
          const parsed = parseChatSuggestion(s, query);
          if (parsed) results.push(parsed);
        }
      }
    }
  }

  return results;
}
