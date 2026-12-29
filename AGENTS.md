# Agent Guidelines for Teams MCP

Non-obvious project knowledge for AI agents. This is not a tool reference: tool parameters and usage live in the tool definitions (`src/tools/*.ts`), which are the source of truth and are sent to AI assistants via MCP.

## Repository

- **Repository**: https://github.com/m0nkmaster/msteams-mcp
- **Install**: `npx -y msteams-mcp@latest`, or clone, `npm install && npm run build`, then point your MCP client at `dist/index.js`

## Project Overview

An MCP (Model Context Protocol) server that lets AI assistants interact with Microsoft Teams. Instead of the Microsoft Graph API, it calls Teams' own APIs (Substrate, chatsvc, CSA) using tokens extracted from a browser session. The browser is only used for initial login; all operations are direct API calls.

## Directory Structure

```
src/
├── index.ts              # Entry point, runs the MCP server
├── cli.ts                # Standalone CLI (msteams bin) - full tool parity via in-memory MCP transport
├── cli/                  # CLI plumbing, all driven by the tool definitions
│   ├── resolve.ts        # Command resolution and schema-driven flag parsing
│   ├── render.ts         # Generic response rendering, colour/TTY handling
│   └── help.ts           # Generated command index and per-command help
├── server.ts             # MCP server (TeamsServer class) - delegates to tool registry
├── constants.ts          # Shared constants (page sizes, timeouts, thresholds)
├── tools/                # Tool handlers (modular design)
│   ├── index.ts          # Tool context and type definitions
│   ├── registry.ts       # Tool registry - maps names to handlers
│   ├── search-tools.ts   # Search and channel tools
│   ├── message-tools.ts  # Messaging, favourites, save/unsave tools
│   ├── people-tools.ts   # People search and profile tools
│   ├── meeting-tools.ts  # Calendar and meeting tools
│   ├── calendar-tools.ts # One meeting in detail and calendar changes (Microsoft Graph)
│   ├── file-tools.ts     # Shared files and file download tools
│   ├── tag-tools.ts      # Channel tag tools
│   ├── assignment-tools.ts # EDU Assignments tools (list, get with attachments, submission actions)
│   └── auth-tools.ts     # Login and status tools
├── auth/                 # Authentication and credential management
│   ├── crypto.ts         # AES-256-GCM encryption for credentials at rest
│   ├── session-store.ts  # Secure session state storage with encryption
│   ├── session-lock.ts   # Lock between processes that share the session
│   ├── token-extractor.ts # Extract tokens from Playwright session state
│   ├── token-refresh.ts  # Token refresh orchestrator (HTTP-first, browser fallback)
│   └── token-refresh-http.ts # Browserless token refresh via direct OAuth2 calls
├── api/                  # API client modules (one per API surface)
│   ├── substrate-api.ts  # Search and people APIs (Substrate v2)
│   ├── chatsvc-api.ts    # Barrel file re-exporting all chatsvc sub-modules
│   ├── chatsvc-common.ts # Shared utilities (date formatting)
│   ├── chatsvc-messaging.ts # Send, edit, delete, threads, 1:1/group chat
│   ├── chatsvc-quote-reply.ts # Quote-replies for teams_send_message (Reply blockquote + properties.qtdMsgs)
│   ├── chatsvc-conversations.ts # Recent conversation list with last-message preview
│   ├── chatsvc-new-messages.ts # New-message polling across conversations (opaque cursor)
│   ├── chatsvc-activity.ts  # Activity feed (mentions, reactions, replies)
│   ├── chatsvc-reactions.ts # Add/remove emoji reactions
│   ├── chatsvc-virtual.ts   # Saved messages, followed threads, save/unsave
│   ├── chatsvc-readstatus.ts # Consumption horizons, mark as read, unread
│   ├── chatsvc-members.ts   # Chat members and their read positions
│   ├── csa-api.ts        # Favorites API (CSA)
│   ├── calendar-api.ts   # Calendar/meetings API
│   ├── graph-events-api.ts # Event attendees, series and changes via Microsoft Graph /me/events
│   ├── transcript-api.ts # Meeting transcripts (Substrate WorkingSetFiles)
│   ├── files-api.ts      # Shared files (Substrate AllFiles)
│   ├── tags-api.ts       # Channel tags (mt/part teams/{groupId}/tags)
│   ├── assignments-api.ts # EDU Assignments (assignments.edu.cloud.microsoft, OneNote EDU)
│   ├── graph-files-api.ts # File downloads via Microsoft Graph (shared files and assignment attachments)
│   ├── teams-media-api.ts # Downloads of pictures pasted in messages (Teams media service)
│   ├── graph-upload-api.ts # Chat file uploads to OneDrive (simple PUT / chunked upload session) and read grants (invite)
│   ├── chat-attachments.ts # teams_send_message attachments: target checks, roster, upload + share, properties.files
│   ├── graph-mail-api.ts  # Single-email reads via Microsoft Graph /me/messages
│   ├── graph-availability-api.ts # Free/busy, working hours and automatic replies via Microsoft Graph
│   └── profile-api.ts    # Resolve MRIs to profiles (middleTier fetchShortProfile)
├── events/               # MCP Events extension (SEP-3415), opt-in
│   ├── config.ts         # TEAMS_EVENTS opt-in and interval clamping
│   ├── cursor.ts         # Activity cursor wrapper + scan-cursor helpers
│   ├── event-types.ts    # Event descriptors, subscription arguments, payload mapping
│   ├── service.ts        # Poll/stream delivery, filters, backoff, heartbeats
│   └── register.ts       # Wire-level events/list, events/poll, events/stream handlers
├── browser/              # Playwright browser automation (login only)
│   ├── context.ts        # Persistent browser profile management
│   └── auth.ts           # Authentication detection and manual login handling
├── utils/
│   ├── parsers.ts        # Pure parsing functions (barrel; testable submodules)
│   ├── parsers-*.ts      # Parser submodules (html, markdown, search, people, channels, chats, identifiers, reactions, system, virtual)
│   ├── http.ts           # HTTP client with retry, timeout, error handling
│   ├── api-config.ts     # API endpoints and header configuration
│   ├── logger.ts         # Prefixed logger used for all production logging
│   ├── local-files.ts    # Safe local file access for uploads (regular files, size limit, TEAMS_UPLOAD_ROOTS)
│   └── auth-guards.ts    # Reusable auth check utilities (Result types)
├── types/
│   ├── teams.ts          # Teams data interfaces
│   ├── errors.ts         # Error taxonomy with machine-readable codes
│   ├── result.ts         # Result<T, E> type for explicit error handling
│   └── api-responses.ts  # Typed interfaces for raw API response shapes
├── __fixtures__/
│   └── api-responses.ts  # Mock API responses for testing
```

## Implementation Patterns

- **Result types**: API functions return `Result<T, McpError>` for explicit success/failure handling.
- **Error taxonomy**: Errors use machine-readable codes (`ErrorCode` enum), `retryable` flags, and `suggestions` arrays so LLMs can understand failures and recover.
- **HTTP utilities**: A centralised client (`utils/http.ts`) provides retry with exponential backoff, timeouts, and rate-limit tracking. Use `httpRequest()` for all new API calls.
- **Stateless server**: `TeamsServer` holds no browser; login and refresh open the persistent-profile browser, save the session, and close it. Tool handlers take only their validated input.
- **Tool registry**: Tools are grouped by category (`search-tools.ts`, `message-tools.ts`, etc.) and wired through `tools/registry.ts`.
- **Auth guards**: `utils/auth-guards.ts` provides reusable, `Result`-returning auth checks plus cached `getTenantId()`, `getRegion()`, and `getTeamsBaseUrl()` helpers.
- **Shared constants**: Magic numbers (page sizes, timeouts, thresholds) live in `constants.ts`.
- **MCP resources**: Passive resources (`teams://me/profile`, `teams://me/favorites`, `teams://status`) provide context discovery without tool calls.
- **Markdown to Teams HTML**: `markdownToTeamsHtml()` in `utils/parsers.ts` converts markdown (bold, italic, code, code blocks, strikethrough, lists, newlines) to the `RichText/Html` Teams expects. Used by `sendMessage()` and `editMessage()`. When messages contain @mentions or links, `parseContentWithMentionsAndLinks()` applies the same conversion to text between inline elements.
- **Auto-login on auth failure**: The `CallToolRequestSchema` handler in `server.ts` retries tool calls that fail with `AUTH_REQUIRED`/`AUTH_EXPIRED`, after one core refresh (`refreshTokensViaBrowser()`: HTTP refresh, then headless browser SSO). Auth tools (`teams_login`, `teams_status`) are excluded to avoid loops. Concurrent failures share the same in-flight refresh, so only one runs at a time. `classifyHttpError()` maps HTTP 401 to `AUTH_EXPIRED` and 403 to `ACCESS_DENIED`: the Teams, Substrate and Graph APIs answer a bad or expired token with 401, so a 403 (such as reading a chat you are not a member of) never triggers a refresh.

### Dynamic Configuration from Session

All tenant-specific config is extracted from the user's session localStorage, so the server works across Teams environments (commercial, GCC, GCC-High, DoD):

- **Region & partition**: From `DISCOVER-REGION-GTM` (e.g. region `amer`, partition `02`), via cached `getRegion()`.
- **Teams base URL**: From the `chatServiceAfd` URL in `DISCOVER-REGION-GTM` (e.g. `https://teams.microsoft.com`, or `https://teams.microsoft.us` for government clouds), via cached `getTeamsBaseUrl()`.
- **Service URLs**: Full chatsvc, CSA, and mt/part URLs are in the config and passed to endpoint builders.

**Note**: The Substrate search URL (`substrate.office.com`) and the EDU Assignments URL (`assignments.edu.cloud.microsoft`) are hardcoded, as no config source has been found for them. These may need to become configurable if GCC/GCC-High/DoD users report issues.

## Authentication

### Login flow

All operations use direct API calls. A persistent browser profile (`~/.teams-mcp-server/browser-profile/`) stores Microsoft session cookies and MSAL tokens, enabling silent re-authentication.

1. **First login**: Visible browser opens, user authenticates, session state is saved, browser closes.
2. **Token expiry**: Headless browser (persistent profile) refreshes tokens via silent SSO, no interaction.
3. **Session fully expired**: Falls back to a visible browser for manual re-login.
4. **All API operations**: Use cached tokens, no browser.

`teams_login` tries HTTP refresh, then headless SSO before showing a visible browser. If Teams opens with stale credentials and silent SSO times out, interactive recovery starts in a fresh dedicated profile. A successful save selects it for future SSO. An unsuccessful sign-in discards the new profile and preserves the saved session. The exception is `forceNew`, which deletes the whole config directory (browser profile, cookies, MSAL caches, session state, token cache) and goes straight to a visible sign-in. The server supports one account at a time, and a shared profile let a previously signed-in account leak in: Teams kept offering it, and tokens from both accounts sat side by side in the saved session. Long-lived Microsoft session cookies (days/weeks) mean users rarely re-authenticate manually, even though MSAL tokens expire after ~1 hour.

A saved session holds only the tokens the browser itself had acquired, and Teams JS mints some lazily — the CSA (chatsvcagg) token behind favorites is routinely absent right after SSO, including after a `forceNew` sign-in from scratch. `teams_login` therefore tops up: if any core credential (Substrate, Skype Spaces, CSA, messaging cookies) is missing it runs one HTTP refresh before returning, so `teams_status` is accurate immediately after login instead of recovering on some later call. Login reports availability for each core capability after the top-up. A partially usable session returns a warning listing the gaps. If no core capability is usable, login returns an authentication error.

Microsoft redirects Teams users to new hosts without warning (`teams.cloud.microsoft`, then `teams.chat.microsoft.com`), so every host check reads one list: `TEAMS_HOSTS` in `constants.ts`. A host missing from it makes login polling miss the Teams page on a session that is in fact signed in, and manual login then hangs with the window open until the 5-minute timeout. Headless login requires a live Substrate token. Interactive login also accepts a live Skype Spaces token and attempts the core credential top-up. New Teams renders none of the `data-tid` elements earlier versions exposed, so waiting on the DOM never completes.

The server uses the system browser via Playwright's `launchPersistentContext()` (Edge on Windows, Chrome on macOS/Linux; ~180MB saved vs bundled Chromium). Only one process can use the profile at a time (Chromium lock); the token-refresh module serializes refreshes to prevent concurrent access and session-state overwrites. Several processes can share one session (an MCP server per client, plus CLI runs), so refreshes and session saves also hold a lock file, `session.lock` in the config directory (`auth/session-lock.ts`). A process that finds it held waits, then refreshes from the session the other one saved, instead of failing to open the profile or writing older state over the new session. A lock left by a process that has exited, or older than 3 minutes, is taken over. `TEAMS_BROWSER=firefox` switches to Playwright's own Firefox build (installed with `npx playwright install firefox`; a stock Firefox can't be driven) and a separate `browser-profile-firefox/` directory, since profile formats differ. Browser profile locking is handled by the browser. If the browser can't be launched, the error says how to install it.

### Token refresh

Refresh uses an HTTP-first strategy in `token-refresh-http.ts`:

1. **HTTP (~1s)**: Extract the MSAL refresh token from session state and POST to Azure AD's OAuth2 token endpoint for each required scope (Substrate, Skype Spaces, and chatsvcagg). Optional resources (EDU Assignments and Microsoft Graph) are acquired separately, on demand, so users who never call those tools incur no extra OAuth call. The Teams host client (`5e3ce6c0-…`) can mint both tokens directly; Teams web also caches its own Graph token (`Files.ReadWrite.All`), which is reused while valid. Optional auth can never block the rest of Teams: it uses a single HTTP exchange, a failure of its own never launches a browser or refreshes core credentials, and it never returns `AUTH_REQUIRED`/`AUTH_EXPIRED` (which would trigger the server's auto-login). The one exception is an expired refresh token (`AADSTS700084`, the fixed 24-hour lifetime of a SPA refresh token; `700082`; `70043`): the core refresh fails the same way, so the core session is renewed (HTTP, then browser) and the exchange is tried once more. Without this, email and file downloads would fail until some core call renewed the session. Optional tokens are selected by JWT audience, not MSAL target, because Graph and Assignments grant overlapping permission names. Definitive refusals are remembered for 30 minutes, per resource. Exchange the Skype Spaces token for the `skypetoken_asm` cookie via `authsvc.teams.microsoft.com/v1.0/authz`. Write updated tokens back to session state in MSAL cache format so `token-extractor.ts` finds them. The `Origin: https://teams.microsoft.com` header is required (the Teams client ID is a SPA; without it Azure AD returns AADSTS9002327).
2. **Browser fallback (~8s)**: If HTTP fails (e.g. refresh token expired, Conditional Access), a headless browser uses the persistent profile's session cookies for silent SSO.

Both are seamless (no window, no interaction). If both fail, the user must re-authenticate via `teams_login`. First login always needs a browser (no refresh token yet). Works identically for standard MS login and corporate SSO (ADFS/Okta federation). Test with `npm run cli -- login`.

### Auth per API

Different Teams APIs use different auth mechanisms:

| API | Auth Method | Helper Function |
|-----|-------------|-----------------|
| **Search / Email / People** (Substrate) | JWT Bearer from MSAL (People also needs `cvid`/`logicalId`) | `getValidSubstrateToken()` |
| **Messaging / Threads** (chatsvc) | `skypetoken_asm` cookie | `extractMessageAuth()` |
| **Favorites** (csa/conversationFolders) | CSA token from MSAL + `skypetoken_asm` | `extractCsaToken()` + `extractMessageAuth()` |
| **Calendar** (mt/part/calendarView) | Skype Spaces token + `skypetoken_asm` | `extractSkypeSpacesToken()` |
| **Calendar details and changes** (Graph `/me/events`) | Teams client's Graph JWT (`Calendars.ReadWrite`); ids are the `objectId` of calendarView | `requireGraphTokenAsync()` |
| **Transcripts** (Substrate WorkingSetFiles; fallback: meeting chat recording message's `amsTranscript` WebVTT link on the Teams async media gateway) | Substrate JWT + `Prefer` header; fallback `Authorization: skype_token …` | `getValidSubstrateToken()`, `extractMessageAuth()` |
| **Files** (Substrate AllFiles) | Substrate JWT + message auth for user MRI | `getValidSubstrateToken()` + `extractMessageAuth()` |
| **Pasted pictures** (Teams media service, `*.asm.skype.com`) | `Authorization: skype_token …` | `requireMessageAuth()` |
| **Profiles** (mt/part fetchShortProfile) | Skype Spaces token + `skypetoken_asm` | `requireSkypeSpacesAuthWithConfig()` |
| **Tags** (mt/part teams/{groupId}/tags) | Skype Spaces token + `skypetoken_asm` | `requireSkypeSpacesAuth()` |
| **File downloads** (Graph drive items; SharePoint URLs resolved via `/shares`) | Teams client's Graph JWT (aud `https://graph.microsoft.com`); the resulting `downloadUrl` is pre-authenticated and gets no header | `requireGraphTokenAsync()` |
| **Chat file uploads** (Graph `/me/drive` "Microsoft Teams Chat Files" upload + `/invite`; roster from chatsvc `/v1/threads/{id}`) | Teams client's Graph JWT (`Files.ReadWrite.All`); upload-session chunk PUTs go to the pre-authenticated SharePoint `uploadUrl` with no header | `requireGraphTokenAsync()` + `requireMessageAuthWithConfig()` |
| **Email read** (Graph `/me/messages/{id}`) | Teams client's Graph JWT (`Mail.ReadWrite`); ids are Graph REST ids (the EWS id made URL-safe) | `requireGraphTokenAsync()` |
| **Availability** (Graph `/me/calendar/getSchedule`, `/me/getMailTips`) | Teams client's Graph JWT (`Calendars.ReadWrite`, `Mail.ReadWrite`) | `requireGraphTokenAsync()` |
| **Assignments** (assignments.edu.cloud.microsoft) | JWT Bearer for the Assignments app (aud `8f348934-…`) + `MS-Int-AppID: assignments-ui` header | `requireAssignmentsTokenAsync()` |

The `extract*`/`getValid*` helpers live in `auth/token-extractor`; the `require*` guards live in `utils/auth-guards`. Notes:
- The CSA API (favorites) needs GET to read; POST is only for modifications.
- The Substrate suggestions API requires `cvid` and `logicalId` correlation IDs in the body.
- Regional APIs (chatsvc, csa, mt/part) resolve their region via `getRegion()`; partitioned endpoints (mt/part Calendar) also use the partition suffix from `DISCOVER-REGION-GTM`.

### Session persistence and encryption

Two layers work together:

1. **Persistent browser profile** (`browser-profile/`): retains Microsoft session cookies, extensions, and autofill across launches; enables silent headless re-auth.
2. **Encrypted session state** (`session-state.json`): Playwright `storageState()` output from which tokens are extracted for browserless API calls.

MSAL.js v4+ encrypts its own localStorage cache (`{id, nonce, data}` envelopes; HKDF-SHA256 + AES-256-GCM keyed by the `msal.cache.encryption` session cookie). `auth/msal-cache-crypto.ts` decrypts those entries in Node when the session is saved, when login is being detected, and when an older session is read; entries it cannot decrypt are kept unchanged. Substrate scope matching is case-insensitive because v4 may store scopes lowercased.

Session state and token cache files are encrypted at rest with AES-256-GCM using a key derived from machine-specific values (hostname + username), stored with 0o600 permissions. They are written to a temporary file and renamed into place, so another process reading at the same time never gets a partial file.

## MCP Tools

Tool definitions in `src/tools/*.ts` are the source of truth. Their `description` fields are sent to AI assistants via MCP, so keep them comprehensive: what the tool does, key parameters, common gotchas, and related tools. Do not maintain a duplicate tool list here.

**Design philosophy**: a minimal toolset - fewer, more powerful, composable tools rather than convenience wrappers. The AI builds queries using search operators.

For manual testing of all tools, see `docs/MANUAL-TEST-SCRIPT.md`.

## MCP Events (opt-in)

`TEAMS_EVENTS=1` advertises `capabilities.extensions["io.modelcontextprotocol/events"]` and registers `events/list`, `events/poll` and `events/stream` (SEP-3415). Off by default because it polls Teams from the user's machine on a timer. `TEAMS_EVENTS_INTERVAL_MS` (default 60s) is clamped to 15s–15min.

- **Two sources, three event types.** `teams.message.new` calls `getNewMessages()` from `api/chatsvc-new-messages.ts` (#61), reusing its cursor and respecting its `includeOwn` option. `teams.mention` and `teams.reply` call `getActivityFeed()`: the channel message feed omits thread replies, so the activity feed is the only source for replies and for mentions inside threads. `events/cursor.ts` wraps the activity `syncState` with its issue time for `maxAgeMs`; scan cursors stay in #61's format.
- **Wire-level, not SDK-level.** The bundled `@modelcontextprotocol/sdk` negotiates protocol `2025-11-25`, which predates the extension (`2026-07-28`). `register.ts` defines the three request schemas itself and advertises the capability in the initialize result. The SDK's Zod 4 bundles alongside this project's Zod 3, so `setExtensionHandler()` casts only the types; runtime parsing works through the SDK's Zod compat layer. SDK-based clients strip `extensions` from the initialize result, so wire-level raw JSON-RPC is the only faithful test (see `register.test.ts`).
- **Cursor semantics differ per delivery mode.** `cursor: null` means "start from now": `events/poll` returns no events and a fresh cursor. A scan cursor older than `maxAgeMs` (judged from the newest per-chat watermark, not the poll floor) restarts from now with `truncated: true`; so does a stale activity cursor. A full message page is not a gap: poll returns `hasMore: true` with the resumable cursor. A full activity page is a gap (the `syncState` is a watermark, not a page cursor), so it returns `truncated: true`.
- **`maxEvents` cuts a batch by whole conversations.** A conversation's cursor state covers all its messages, including older pages still to fetch (`pending`), so a poll that hits `maxEvents` returns whole conversations only and gives them the scan's state for them (`cutScanBatch`). Everything else stays at the incoming cursor and is scanned again. The per-chat page is capped at `maxEvents` so one conversation always fits. Advancing a watermark to the last returned message instead would drop the `pending` note and skip the older pages for good.
- **Push streams own their polling.** Each stream confirms with `notifications/events/active`, then polls at the configured interval and emits `notifications/events/event`. Events carry the batch-start cursor, so a reconnect mid-batch replays the batch (clients deduplicate by `eventId`) but never skips. Heartbeats (granted 5–60s) carry the latest cursor, and keep going while the stream backs off after an upstream error, so a client does not reconnect and poll Teams again straight away.
- **Events refresh their own tokens.** `events/*` requests bypass the tool-call auto-login, so `EventsService` wraps both upstream fetches: an `AUTH_REQUIRED`/`AUTH_EXPIRED` result runs one `refreshTokensViaBrowser()` and retries. Without it an events-only client would stop receiving anything once the token expired. Cancellation arrives as `extra.signal` (the SDK aborts on `notifications/cancelled`).
- **Backoff is shared across subscriptions** per server process: `EventsService` doubles the interval on failures and honours a throttling `retryAfterMs`, capped at 15 minutes. Auth failures and scan failures are surfaced (JSON-RPC error on poll, `notifications/events/error` on a stream) rather than silently dropped.

## Development

```bash
npm run dev           # Run MCP server in development mode
npm run build         # Compile TypeScript
npm run lint          # Run ESLint (lint:fix to auto-fix)
npm start             # Run compiled MCP server
npm test              # Run unit tests
npm run test:watch    # Unit tests in watch mode
npm run test:coverage # Coverage report
npm run typecheck     # Type checking only
```

CI (GitHub Actions) runs lint, typecheck, tests, and build on every push and PR, plus a debounced doc-accuracy review on main commits. See `.github/workflows/`.

### CLI as test harness

`src/cli.ts` is a first-class, installable CLI (`msteams` bin) with full tool parity to the MCP server. It runs the server in-process over the SDK's `InMemoryTransport`, so every call exercises the real MCP protocol layer (tool definitions, input validation, response formatting). This makes it both the integration-test harness and the way to test against live Teams APIs. Use `npm run cli` from a clone (via `tsx`, no build needed) or the installed binary.

Everything user-facing is derived from the tool definitions, so a new tool is
callable, documented and type-coerced with no CLI changes:

- `src/cli/resolve.ts` resolves a typed command to a tool name (exact, then
  `teams_<cmd>`, `teams_search_<cmd>`, `teams_get_<cmd>`, a unique
  `teams_<cmd>*` prefix, then a unique substring match), and parses flags with
  `node:util` `parseArgs` using an options config built from the tool's JSON
  input schema. Types come from the schema, so there is no hand-maintained
  flag or numeric-field table. The first bare value maps to the first required
  string parameter, or to `conversationId` for `thread` and `wait_for_reply`,
  where `fromUrl` can replace it (`POSITIONAL_OVERRIDES`). Unknown flags, bad numbers and missing required parameters
  are usage errors raised before the server is called.
- `src/cli/render.ts` prints any response shape: the first array becomes a
  numbered list with a headline field and labelled fields, everything else
  becomes labelled fields. There is no per-tool printer.
- `src/cli/help.ts` generates the command index (one line per command, first
  sentence of the description) and per-command help (flags, types, required
  markers) from the same definitions. Tool descriptions are written for an LLM,
  so help uses only their first sentence; `firstSentence()` treats a period
  followed by a non-capital (as in "e.g.") as mid-sentence.
- Grouping in the index comes from `toolCategories` in `tools/registry.ts`,
  derived from the same arrays as the registry itself.

Conventions worth keeping: data on stdout and diagnostics on stderr (all of
`utils/logger.ts` writes to stderr, since stdout is the MCP stdio channel),
colour and emoji only when `process.stdout.isTTY` and `NO_COLOR` is unset, and
exit codes 0 success / 1 tool failure / 2 malformed command. `--json` prints the
tool's own payload, not the MCP envelope.

```bash
npm run cli                                     # Command index
npm run cli -- help send_message                # One command in detail
npm run cli -- find_channel --query "support"   # Full tool name
npm run cli -- search "your query"              # Bare value -> --query
npm run cli -- login --force true               # Clear session and re-login
npm run cli -- search "your query" --json       # Tool payload as JSON
npm run cli -- search "your query" --from 25 --size 25  # Pagination
```

### Unit tests

Vitest, focused on pure functions and outcomes over implementation. Tests are colocated with source as `src/**/*.test.ts` and span `api/`, `auth/`, `cli/`, `events/`, `tools/`, `types/` and `utils/`; `parsers.test.ts` is the largest, covering HTML stripping/entity decoding, deep-link generation, timestamp extraction, search/people/email result parsing, JWT profile extraction, token-status calculation, base64 GUID decoding, and user-ID extraction. Fixtures (`src/__fixtures__/api-responses.ts`) mirror real API shapes.

Run a subset with `npx vitest run src/utils/parsers.test.ts` (one file), `npx vitest run src/auth` (a directory), or `npx vitest run -t "extractObjectId"` (by test name).

### Extending

**New tool**: pick the appropriate `src/tools/*.ts` file (or add a category), define a Zod input schema and the MCP tool definition, implement the handler returning `ToolResult`, export it into the module's `*Tools` array, and register a new category in `tools/registry.ts`. Back it with `Result<T, McpError>` API functions.

**New API endpoint**: add the URL to `utils/api-config.ts`, add a function in the relevant `src/api/*.ts` using `httpRequest()`, and return `Result<T, McpError>`.

### Roadmap

When a roadmap item is completed, remove it entirely from `ROADMAP.md` - do not cross it out or mark it done.

## Troubleshooting

**Session/token expired**: call `teams_login` or run `npm run cli -- login`. Check capability availability with `teams_status`. Use `forceNew: true` only for an intentional reset of all local login data.

**Browser won't launch (login)**: ensure Chrome (macOS/Linux) or Edge (Windows) is installed; as a fallback run `npx playwright install chromium`; check for browser processes holding the profile lock.

**Login timeout with MFA**: MCP clients have request timeouts (2-5 min). If SSO/MFA takes longer, the request times out but login continues in the background - completing MFA in the browser saves the session and later calls work. This is rare because headless SSO is tried first and a visible browser only opens when credentials are actually required.

**Search misses thread replies**: Substrate search is full-text and only returns messages matching the terms. A reply that does not contain the search keywords will not appear even if it is a direct reply. Workaround: after finding a message, use `teams_get_thread` with its `conversationId` for full context.

## Reference

### File locations

Session files live in a per-user config directory (consistent regardless of invocation method):

- **macOS/Linux**: `~/.teams-mcp-server/`
- **Windows**: `%APPDATA%\teams-mcp-server\`

Contents: `session-state.json` (encrypted session), `token-cache.json` (encrypted tokens), `browser-profile/` (persistent Chrome/Edge profile), `session.lock` (only while a refresh or login save runs). Dev-only: `./debug-output/` (gitignored screenshots/HTML). Reference docs: `docs/API-REFERENCE.md`, `docs/SESSION-DATA-REFERENCE.md`.

### Message deep links

Teams needs different deep-link formats per conversation type:

| Conversation Type | Format |
|-------------------|--------|
| **Channel (top-level)** | `/l/message/{channelId}/{msgTimestamp}` |
| **Channel (thread reply)** | `/l/message/{channelId}/{msgTimestamp}?parentMessageId={parentId}` |
| **1:1 / Group chat** | `/l/message/{chatId}/{msgTimestamp}?context={"contextType":"chat"}` |
| **Meeting chat** | `/l/message/{meetingId}/{msgTimestamp}?context={"contextType":"chat"}` |

Conversation ID patterns: channels `19:xxx@thread.tacv2`; meetings `19:meeting_xxx@thread.v2`; 1:1 `19:guid_guid@unq.gbl.spaces` (GUIDs sorted lexicographically); group chats `19:xxx@thread.v2`. To detect a thread reply, compare the `messageid` in `ClientConversationId` with the message's own `DateTimeReceived` timestamp; if they differ it needs `parentMessageId`.

### API internals

- **Conversation types**: chatsvc returns `threadType` (`topic`, `space`, `meeting`, `chat`) and `productThreadType` (`TeamsStandardChannel`, `TeamsTeam`, `TeamsPrivateChannel`, `Meeting`, `Chat`, `OneOnOne`). See `docs/API-REFERENCE.md`.
- **Edited messages**: an edited message has `properties.edittime` (ms since the epoch); `messageEditedAt()` returns it as `editedAt`. The message `version` is not an edit marker: it changes on any update, reactions included. With `startTime`, chatsvc returns every message changed since then (by `version`, pages still ordered by ID), so older messages that were edited or got a reaction come back after the new ones.
- **Chats without a topic**: the conversation list carries no member names. `teams_list_chats` names 1:1 chats from the other member in the conversation ID and group chats from the thread roster (`/v1/threads/{id}`), with one `fetchShortProfile` call for all the names.
- **System messages**: members added or removed, topic changes and calls come as `ThreadActivity/*` and `Event/Call` messages whose content is XML or JSON full of MRIs. `parsers-system.ts` turns them into one line of text ("Ana added Bruno, Carla", "Call ended after 44m 24s. Participants: ...") and keeps the type in `contentType`. Threads name the people in the same `fetchShortProfile` call as the reactors; the chat list preview makes no lookup, so it counts people instead ("Added 2 members").
- **Virtual conversations**: IDs like `48:saved`, `48:threads`, `48:mentions`, `48:notifications`, `48:notes` aggregate across conversations; messages include `clumpId` for the source.
- **Activity feed items**: reactions, @everyone mentions and calendar updates come with empty `content` and `imdisplayname`, and `from` is a contacts URL. The details are in `properties.activity`: `activityType`/`activitySubtype` (e.g. `reactionInChat`/`like`), `sourceUserId` and `sourceUserImDisplayName` (who did it), `sourceThreadId` and `sourceMessageId` (the message it is about) and `messagePreview`. `parseActivityItem()` prefers them, and mention/reply events use `messageId`, not the feed item `id`.
- **User ID formats**: `extractObjectId()` in `parsers.ts` handles raw GUIDs, MRIs (`8:orgid:...`), tenant-suffixed IDs, base64 GUIDs (little-endian), and Skype IDs.
- **Message sender**: chatsvc usually sends a message's `from` as a contacts URL (`https://.../v1/users/ME/contacts/8:orgid:...`), not a bare MRI. Pass it through `extractSenderMri()` before comparing it with `userMri` or returning it as `sender.mri`.
- **Deleted messages**: returned with empty `content` and a `deletetime` property; filtered out in `getThreadMessages()` to avoid phantom "empty" messages.
- **Images and files in messages**: pictures, emoji and GIFs are `<img>` tags in the content (`itemtype` `AMSImage`, `Emoji` or `CustomEmoji`; GIFs come from giphy.com). `stripHtml()` turns them into text (`[image]`, the emoji itself, `:name:`, `[GIF: title]`). Attached files are not in the content but in `properties.files`; `parseMessageFiles()` (`parsers-files.ts`) returns them as `files`, with a URL that `teams_download_file` accepts.
- **Message ordering**: chatsvc can return its newest page first even with `startTime`. Follow `_metadata.backwardLink` to reach older messages. `getThreadMessages()` defaults to `order: 'desc'` but accepts `'asc'` for chronological reading.
- **Quote-replies**: a chat reply that quotes another message starts with `<blockquote itemtype="http://schema.skype.com/Reply" itemid="<quoted message id>">` holding the author (`itemprop="mri"`, MRI in `itemid`), `time` and `preview`; `properties.qtdMsgs` carries the same id. `splitQuotedReply()` (`utils/parsers-quotes.ts`) takes the quote out of `content` and returns it as `quotedMessage` (`quotedMessageId` in `teams_get_new_messages`). Some clients write the placeholder "Display Name" as the author, so missing names are resolved from the MRI.

### Chat file attachments

`teams_send_message` `attachments` reproduces what Teams web does in chats: upload to the sender's OneDrive folder "Microsoft Teams Chat Files", grant the other members read access (`invite` by Entra object ID, `requireSignIn`, no email), and send the message with a JSON-encoded `properties.files` array (`permissionScope: "users"`). The `properties.files` shape was reverse-engineered from Teams web traffic; the file `itemid`/`id` is the SharePoint list item unique ID (`sharepointIds.listItemUniqueId`, or the GUID in the item's `eTag`).

- **Targets**: 1:1 (`@unq.gbl.spaces`, members from the ID), group/meeting chats (`@thread.v2`, members from the chatsvc thread roster) and `48:notes` (no grant). Channels (`@thread.tacv2`, or a legacy `@thread.skype` whose roster says it is a channel, via `isChannelThread()`) are refused: their files belong in the team's SharePoint site. Scheduled messages are drafts and can't carry files.
- **Ordering and auto-login**: the target, the roster and every local file are checked before the first upload, so an error up to then (including an auth error, which makes `server.ts` log in and re-run the tool) has uploaded nothing. After the first upload no error carries `AUTH_REQUIRED`/`AUTH_EXPIRED` (a re-run would upload and share every file again): Graph errors go through `graphAuthError()`, errors from the pre-authenticated SharePoint upload URL are mapped to `API_ERROR`/`ACCESS_DENIED`, and a send failure after uploads is mapped by `withUploadedLocations()`, which also lists the uploaded files' `webUrl`s.
- **Uploads**: up to 4 MiB in one PUT (never retried, it could duplicate); larger files through an upload session in 5 MiB chunks (multiples of 320 KiB), each sent once (re-sending a stored range is refused with 409/416). A failure before the last chunk cancels the session; a failed last chunk may have committed, so the session is left alone and the error says the file may exist. If an upload succeeds but its SharePoint details can't be read back, the file is deleted again, or the error names it when that fails too. A file stored without any response (lost last-chunk reply) is the one case the server can't name; the error points the user at the OneDrive folder.
- **Partial sharing**: members that aren't `8:orgid:` (visitors, consumer accounts) and refused grants (e.g. federated users from another tenant) become `warnings` in a successful result, never a silent success; bots (`28:`) are skipped silently. A recipient-specific invite refusal (400/404) is retried member by member to name who failed; a systemic one (403 policy, 401, 429, 5xx) marks everyone left as failed without further calls.
- **Local files** (`utils/local-files.ts`): only absolute paths to regular files within `MAX_ATTACHMENT_SIZE_BYTES`, read through one handle in bounded ranges. The path comes from the model, which untrusted message content can steer, so with `TEAMS_UPLOAD_ROOTS` set the real path (symlinks resolved) must be inside a listed root, and without it any hidden segment in the requested or real path (`~/.ssh`, `~/.aws`, `.env`) is refused. The server's own data directory (`CONFIG_DIR`: session, tokens, browser profile) is refused either way, since on Windows it has no hidden segment. Local races (swapping a file between check and open) are out of scope.

### Known limitations

- **Presence/status**: real-time via WebSocket, not available over HTTP.
- **Assignments**: EDU-tenant feature only (education tenants that use Teams Assignments). List, get, attachments, attachment download, and the submission `submit`/`unsubmit` actions are verified live against an education tenant; the submission "view" action is verified against a captured web session. `submit`/`unsubmit` act on the user's real account (a re-submit records a new submitted date the teacher sees), are not replayed by HTTP retries, and only report success after reading back the expected submission state.

## Dependencies

- `@modelcontextprotocol/sdk`: MCP protocol implementation
- `playwright`: browser automation (login only)
- `zod`: runtime input validation
- `vitest`: unit testing (dev)
