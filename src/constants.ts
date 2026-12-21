/**
 * Shared constants used across the codebase.
 * 
 * Centralising these values makes the code more maintainable and
 * allows for easier configuration changes.
 */

// ─────────────────────────────────────────────────────────────────────────────
// Content Thresholds
// ─────────────────────────────────────────────────────────────────────────────

/** Minimum content length to be considered valid (characters). */
export const MIN_CONTENT_LENGTH = 5;

// ─────────────────────────────────────────────────────────────────────────────
// Pagination Defaults
// ─────────────────────────────────────────────────────────────────────────────

/** Default page size for search results. */
export const DEFAULT_PAGE_SIZE = 25;

/** Maximum page size for search results. */
export const MAX_PAGE_SIZE = 100;

/** Maximum upstream pages scanned in one section-filtered message search. */
export const SECTION_SEARCH_PAGE_LIMIT = 3;

/** Default limit for thread messages. */
export const DEFAULT_THREAD_LIMIT = 50;

/** Maximum limit for thread messages. */
export const MAX_THREAD_LIMIT = 200;

/** Default limit for people search. */
export const DEFAULT_PEOPLE_LIMIT = 10;

/** Maximum limit for people search. */
export const MAX_PEOPLE_LIMIT = 50;

/** Default limit for the members of a chat. */
export const DEFAULT_CHAT_MEMBERS_LIMIT = 100;

/** Maximum limit for the members of a chat. */
export const MAX_CHAT_MEMBERS_LIMIT = 500;

/** Default limit for frequent contacts. */
export const DEFAULT_CONTACTS_LIMIT = 50;

/** Maximum limit for frequent contacts. */
export const MAX_CONTACTS_LIMIT = 500;

/** Default limit for channel search. */
export const DEFAULT_CHANNEL_LIMIT = 10;

/** Maximum limit for channel search. */
export const MAX_CHANNEL_LIMIT = 50;

// ─────────────────────────────────────────────────────────────────────────────
// Timeouts (milliseconds)
// ─────────────────────────────────────────────────────────────────────────────

/** Cancel a file download after this long without receiving any data. */
export const DOWNLOAD_INACTIVITY_TIMEOUT_MS = 30000;

/** Shared budget for silent recovery and interactive sign-in. */
export const LOGIN_TIMEOUT_MS = 5 * 60 * 1000;

/** Pause after showing progress overlay step (ms). */
export const OVERLAY_STEP_PAUSE_MS = 1500;

/** Pause after showing final "All done" overlay (ms). */
export const OVERLAY_COMPLETE_PAUSE_MS = 2000;

// ─────────────────────────────────────────────────────────────────────────────
// Chat File Attachments (teams_send_message)
// ─────────────────────────────────────────────────────────────────────────────

/** Maximum number of files attached to one message. */
export const MAX_MESSAGE_ATTACHMENTS = 10;

/** Maximum size of one attached file (bytes). */
export const MAX_ATTACHMENT_SIZE_BYTES = 250 * 1024 * 1024;

/** Files up to this size are uploaded with a single Graph PUT; larger ones use an upload session. */
export const GRAPH_SIMPLE_UPLOAD_MAX_BYTES = 4 * 1024 * 1024;

/** Graph requires upload-session chunks to be a multiple of 320 KiB (except the last). */
export const GRAPH_UPLOAD_CHUNK_UNIT_BYTES = 320 * 1024;

/** Upload-session chunk size: 16 x 320 KiB = 5 MiB (Graph recommends 5-10 MiB). */
export const GRAPH_UPLOAD_CHUNK_BYTES = 16 * GRAPH_UPLOAD_CHUNK_UNIT_BYTES;

/** Timeout for one upload request (a simple PUT or one session chunk). */
export const GRAPH_UPLOAD_REQUEST_TIMEOUT_MS = 120000;

/** Maximum recipients per Graph driveItem invite request. */
export const GRAPH_INVITE_BATCH_SIZE = 50;

/** OneDrive folder where Teams keeps files shared in chats. */
export const TEAMS_CHAT_FILES_FOLDER = 'Microsoft Teams Chat Files';

/**
 * Environment variable restricting attachment uploads to listed root
 * directories (separated by the platform path delimiter, `:` or `;`).
 */
export const UPLOAD_ROOTS_ENV = 'TEAMS_UPLOAD_ROOTS';

// ─────────────────────────────────────────────────────────────────────────────
// Session Management
// ─────────────────────────────────────────────────────────────────────────────

/** Session expiry threshold in hours. */
export const SESSION_EXPIRY_HOURS = 12;

// ─────────────────────────────────────────────────────────────────────────────
// Conversation IDs
// ─────────────────────────────────────────────────────────────────────────────

/**
 * Virtual Conversation IDs.
 * 
 * These special IDs are used with the standard chatsvc messages endpoint
 * (/users/ME/conversations/{id}/messages) to retrieve aggregated views
 * across all conversations. See docs/API-REFERENCE.md for details.
 */

/** Prefix for virtual conversation IDs (48:saved, 48:notifications, etc). */
export const VIRTUAL_CONVERSATION_PREFIX = '48:';

/** Self-chat (notes) conversation ID. */
export const SELF_CHAT_ID = '48:notes';

/** Activity feed (notifications) conversation ID. */
export const NOTIFICATIONS_ID = '48:notifications';

/** Saved messages virtual conversation ID. */
export const SAVED_MESSAGES_ID = '48:saved';

/** Followed threads virtual conversation ID. */
export const FOLLOWED_THREADS_ID = '48:threads';

// ─────────────────────────────────────────────────────────────────────────────
// Activity Feed
// ─────────────────────────────────────────────────────────────────────────────

/** Default limit for activity feed items. */
export const DEFAULT_ACTIVITY_LIMIT = 50;

// ─────────────────────────────────────────────────────────────────────────────
// New messages polling
// ─────────────────────────────────────────────────────────────────────────────

/** Default number of conversations scanned by teams_get_new_messages. */
export const DEFAULT_NEW_MESSAGES_MAX_CHATS = 30;

/** Default messages fetched per conversation by teams_get_new_messages. */
export const DEFAULT_NEW_MESSAGES_PER_CHAT = 50;

/** A conversation page holds at most 200 messages. */
export const MAX_NEW_MESSAGES_PER_CHAT = 200;

/** Maximum length of a new-message snippet, including any ellipsis. */
export const NEW_MESSAGES_SNIPPET_MAX_LENGTH = 200;

/** Maximum parallel conversation fetches per chat list or message scan. */
export const CHATSVC_FETCH_CONCURRENCY = 5;

/**
 * Overlap kept before the client clock when advancing the new-message poll
 * floor. Server message IDs can land slightly before a fast local clock; the
 * overlap means a brand-new conversation is not skipped. Already-seen chats
 * are filtered by their own watermark, so this cannot duplicate messages.
 */
export const NEW_MESSAGES_FLOOR_SKEW_MS = 60 * 1000;

// ─────────────────────────────────────────────────────────────────────────────
// MCP Events (SEP-3415)
// ─────────────────────────────────────────────────────────────────────────────

/** Minimum interval between upstream polls for MCP Events (traffic guard). */
export const MIN_EVENTS_INTERVAL_MS = 15_000;

/** Default interval between upstream polls for MCP Events. */
export const DEFAULT_EVENTS_INTERVAL_MS = 60_000;

/** Maximum interval between upstream polls for MCP Events. */
export const MAX_EVENTS_INTERVAL_MS = 15 * 60_000;

/** Cap for the exponential backoff after upstream errors. */
export const MAX_EVENTS_BACKOFF_MS = 15 * 60_000;

/** Maximum doublings applied to the events interval while backing off. */
export const MAX_EVENTS_BACKOFF_DOUBLINGS = 10;

/** Default heartbeat interval on an events/stream. */
export const DEFAULT_EVENTS_HEARTBEAT_MS = 30_000;

/** Minimum heartbeat interval the server grants. */
export const MIN_EVENTS_HEARTBEAT_MS = 5_000;

/** Maximum heartbeat interval the server grants. */
export const MAX_EVENTS_HEARTBEAT_MS = 60_000;

/** Default cap on events returned by one events/poll. */
export const DEFAULT_EVENTS_MAX_EVENTS = 100;

/** Hard cap on events returned by one events/poll. */
export const MAX_EVENTS_PER_POLL = 500;

/** A cursor timestamp further in the future than this is treated as clock skew. */
export const CURSOR_CLOCK_SKEW_MS = 5 * 60 * 1000;

// ─────────────────────────────────────────────────────────────────────────────
// Wait for reply
// ─────────────────────────────────────────────────────────────────────────────

/** Default seconds to block in teams_wait_for_reply before timing out. */
export const DEFAULT_WAIT_SECONDS = 60;

/**
 * Maximum seconds teams_wait_for_reply will block. Kept under common MCP client
 * request timeouts (~2 minutes) so the tool returns a resumable timeout rather
 * than having the whole call killed by the client.
 */
export const MAX_WAIT_SECONDS = 110;

/** Default seconds between polls while waiting for a reply. */
export const DEFAULT_WAIT_INTERVAL_SECONDS = 5;

// ─────────────────────────────────────────────────────────────────────────────
// Calendar/Meetings
// ─────────────────────────────────────────────────────────────────────────────

/** Default number of days ahead to fetch meetings. */
export const DEFAULT_MEETING_DAYS_AHEAD = 7;

/** Default limit for meeting results. */
export const DEFAULT_MEETING_LIMIT = 50;

/** Maximum limit for meeting results. */
export const MAX_MEETING_LIMIT = 200;

/** Maximum people per availability request. */
export const MAX_AVAILABILITY_PEOPLE = 20;

/** Maximum days per availability request (the limit of Graph getSchedule). */
export const MAX_AVAILABILITY_DAYS = 62;

/** Precision of the free/busy times (5 is the smallest Graph accepts). */
export const AVAILABILITY_SLOT_MINUTES = 5;

// ─────────────────────────────────────────────────────────────────────────────
// Files
// ─────────────────────────────────────────────────────────────────────────────

/** Default page size for shared files. */
export const DEFAULT_FILES_PAGE_SIZE = 25;

/** Maximum page size for shared files. */
export const MAX_FILES_PAGE_SIZE = 100;

// ─────────────────────────────────────────────────────────────────────────────
// Token Refresh
// ─────────────────────────────────────────────────────────────────────────────

/** Threshold for proactive token refresh (10 minutes before expiry). */
export const TOKEN_REFRESH_THRESHOLD_MS = 10 * 60 * 1000;

/**
 * How long to remember that an account can't get an optional token (EDU
 * Assignments, Microsoft Graph) before trying to mint one again.
 */
export const ASSIGNMENTS_UNAVAILABLE_TTL_MS = 30 * 60 * 1000;

// ─────────────────────────────────────────────────────────────────────────────
// User Identity
// ─────────────────────────────────────────────────────────────────────────────

/** MRI type prefix for Teams/AAD users (type 8). */
export const MRI_TYPE_PREFIX = '8:';

/** Identity type prefix for organisation users. */
export const ORGID_PREFIX = 'orgid:';

/** Full MRI prefix for organisation users (8:orgid:). */
export const MRI_ORGID_PREFIX = `${MRI_TYPE_PREFIX}${ORGID_PREFIX}`;

/** MRI prefix for bots (type 28). */
export const MRI_BOT_PREFIX = '28:';

// ─────────────────────────────────────────────────────────────────────────────
// Emoji Data
// ─────────────────────────────────────────────────────────────────────────────

/** Standard Teams emoji entry. */
export interface StandardEmoji {
  key: string;
  description: string;
  category: 'reaction' | 'expression' | 'affection' | 'action' | 'animal' | 'object' | 'other';
}

/**
 * Standard Teams emoji shortcuts (built-in, no API call needed).
 * These are the common emojis available in Teams for reactions and messages.
 */
export const STANDARD_EMOJIS: readonly StandardEmoji[] = [
  // Quick reactions (shown in reaction picker)
  { key: 'like', description: 'Thumbs up 👍', category: 'reaction' },
  { key: 'heart', description: 'Heart ❤️', category: 'reaction' },
  { key: 'laugh', description: 'Laughing 😂', category: 'reaction' },
  { key: 'surprised', description: 'Surprised 😮', category: 'reaction' },
  { key: 'sad', description: 'Sad 😢', category: 'reaction' },
  { key: 'angry', description: 'Angry 😠', category: 'reaction' },
  // Expressions
  { key: 'smile', description: 'Smiley 😊', category: 'expression' },
  { key: 'wink', description: 'Winking 😉', category: 'expression' },
  { key: 'cry', description: 'Crying 😭', category: 'expression' },
  { key: 'cwl', description: 'Crying with laughter 😂', category: 'expression' },
  { key: 'rofl', description: 'Rolling on floor laughing 🤣', category: 'expression' },
  { key: 'blush', description: 'Blushing 😊', category: 'expression' },
  { key: 'speechless', description: 'Speechless 😶', category: 'expression' },
  { key: 'wonder', description: 'Wondering 🤔', category: 'expression' },
  { key: 'sleepy', description: 'Sleepy 😴', category: 'expression' },
  { key: 'yawn', description: 'Yawning 🥱', category: 'expression' },
  { key: 'eyeroll', description: 'Eye roll 🙄', category: 'expression' },
  { key: 'worry', description: 'Worried 😟', category: 'expression' },
  { key: 'puke', description: 'Puking 🤮', category: 'expression' },
  { key: 'giggle', description: 'Giggling 🤭', category: 'expression' },
  { key: 'tongueout', description: 'Tongue out 😛', category: 'expression' },
  // Affection
  { key: 'kiss', description: 'Kiss 😘', category: 'affection' },
  { key: 'inlove', description: 'In love 😍', category: 'affection' },
  { key: 'hug', description: 'Hug 🤗', category: 'affection' },
  { key: 'lips', description: 'Kissing lips 💋', category: 'affection' },
  // Actions
  { key: 'facepalm', description: 'Facepalm 🤦', category: 'action' },
  { key: 'sweat', description: 'Sweating 😓', category: 'action' },
  { key: 'dance', description: 'Dancing 💃', category: 'action' },
  { key: 'bow', description: 'Bowing 🙇', category: 'action' },
  { key: 'headbang', description: 'Banging head on wall', category: 'action' },
  { key: 'wasntme', description: "It wasn't me 🤷", category: 'action' },
  { key: 'hungover', description: 'Hungover', category: 'action' },
  { key: 'shivering', description: 'Shivering 🥶', category: 'action' },
  // Animals
  { key: 'penguin', description: 'Penguin 🐧', category: 'animal' },
  { key: 'cat', description: 'Cat 🐱', category: 'animal' },
  { key: 'monkey', description: 'Monkey 🐵', category: 'animal' },
  { key: 'polarbear', description: 'Polar bear 🐻‍❄️', category: 'animal' },
  { key: 'elephant', description: 'Elephant 🐘', category: 'animal' },
  // Objects
  { key: 'flower', description: 'Flower 🌸', category: 'object' },
  { key: 'sun', description: 'Sun ☀️', category: 'object' },
  { key: 'star', description: 'Star ⭐', category: 'object' },
  { key: 'xmastree', description: 'Christmas tree 🎄', category: 'object' },
  { key: 'cake', description: 'Cake 🎂', category: 'object' },
  { key: 'gift', description: 'Gift 🎁', category: 'object' },
  { key: 'cash', description: 'Cash 💵', category: 'object' },
  { key: 'champagne', description: 'Champagne 🍾', category: 'object' },
  // Other
  { key: 'yes', description: 'Yes/Thumbs up ✅', category: 'other' },
  { key: 'cool', description: 'Cool 😎', category: 'other' },
  { key: 'party', description: 'Party 🎉', category: 'other' },
  { key: 'hi', description: 'Wave/Hello 👋', category: 'other' },
  { key: 'angel', description: 'Angel 😇', category: 'other' },
  { key: 'devil', description: 'Devil 😈', category: 'other' },
  { key: 'holidayspirit', description: 'Holiday spirit 🎅', category: 'other' },
  { key: 'lipssealed', description: 'Lips sealed 🤐', category: 'other' },
  { key: 'makeup', description: 'Make-up 💄', category: 'other' },
  { key: 'snowangel', description: 'Snow angel', category: 'other' },
];

/** OAuth audience of the Teams EDU Assignments service. */
export const ASSIGNMENTS_APP_ID = '8f348934-64be-4bb2-bc16-c54c96789f43';

/** Microsoft Graph token audiences: MSAL caches either the URL or the app ID. */
export const GRAPH_AUDIENCES: readonly string[] = ['https://graph.microsoft.com', '00000003-0000-0000-c000-000000000000'];

/**
 * Teams web hosts, in the order a session's origins should be preferred.
 *
 * Microsoft keeps adding hosts (`teams.cloud.microsoft`, then
 * `teams.chat.microsoft.com`) and redirects users to them without warning, so
 * every host check reads this one list: a missing host makes login detection
 * fail on a page that is in fact signed in.
 */
export const TEAMS_HOSTS: readonly string[] = [
  'teams.cloud.microsoft',    // New Teams (often holds the SubstrateSearch token)
  'teams.chat.microsoft.com', // New Teams chat host
  'teams.microsoft.com',      // Commercial legacy
  'teams.live.com',           // Personal Teams
  'teams.microsoft.us',       // GCC-High
  'dod.teams.microsoft.us',   // DoD
];
