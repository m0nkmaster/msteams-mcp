# Microsoft Teams MCP Server & CLI

[![CI](https://github.com/m0nkmaster/msteams-mcp/actions/workflows/ci.yml/badge.svg)](https://github.com/m0nkmaster/msteams-mcp/actions/workflows/ci.yml)
[![npm version](https://img.shields.io/npm/v/msteams-mcp.svg)](https://www.npmjs.com/package/msteams-mcp)
[![npm downloads](https://img.shields.io/npm/dm/msteams-mcp.svg)](https://www.npmjs.com/package/msteams-mcp)
[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](https://opensource.org/licenses/MIT)
[![Node.js](https://img.shields.io/badge/node-%3E%3D20-brightgreen.svg)](https://nodejs.org/)

Give AI access to Microsoft Teams easily with your standard Teams login.

> ### No Azure setup, app registration, Graph permissions or IT support required.
Search messages and email, catch up on unread chats, read threads, send replies, retrieve meeting transcripts and more.


## Why msteams-mcp?

- **Do real work** - search, unread chats, threads, replies, people, channels, meetings, transcripts, files, reactions, and assignments on education tenants.
- **Sign in once** - tokens refresh automatically and the browser stays out of routine operations.
- **Secure** - the assistant has only your existing Teams permissions, with encrypted session data stored locally.
- **Use it anywhere** - every capability works through both MCP clients and the included `msteams` CLI.



## Quick start



### Prerequisites

- Node.js 20+
- A Microsoft account with Teams access
- Google Chrome, Microsoft Edge, or Chromium browser installed



### Configure your MCP client

Add to your MCP client configuration (e.g., Claude Desktop, Windsurf, Cursor):

```json
{
  "mcpServers": {
    "teams": {
      "command": "npx",
      "args": ["-y", "msteams-mcp@latest"]
    }
  }
}
```

That is it. `npx` downloads and runs the latest version. Ask your assistant to call `teams_login` once, complete the normal Microsoft sign-in in the browser, and then start using Teams.

## How it works

This server calls Microsoft's Teams services directly (Substrate, chatsvc, CSA), using the authenticated session created by the Teams web app.

1. `teams_login` opens a browser for your normal Microsoft sign-in.
2. The resulting OAuth tokens and session data are encrypted and cached locally.
3. Routine operations use those tokens directly, without browser automation.
4. Expiring tokens are refreshed automatically over HTTP, with headless browser SSO as a fallback.

Your access remains limited to what your Teams account can already see and do.

### From Source (alternative)

If you prefer to run from a local clone:

```bash
git clone https://github.com/m0nkmaster/msteams-mcp.git
cd msteams-mcp
npm install && npm run build
```

Then configure your MCP client:

```json
{
  "mcpServers": {
    "teams": {
      "command": "node",
      "args": ["/path/to/msteams-mcp/dist/index.js"]
    }
  }
}
```

The server uses your system's Chrome (macOS/Linux) or Edge (Windows) for authentication.

To use Firefox instead, install Playwright's Firefox build and set `TEAMS_BROWSER=firefox` in the server's environment:

```bash
npx playwright install firefox
```

```json
{
  "mcpServers": {
    "teams": {
      "command": "npx",
      "args": ["-y", "msteams-mcp@latest"],
      "env": { "TEAMS_BROWSER": "firefox" }
    }
  }
}
```

`TEAMS_BROWSER` also accepts `chrome` and `msedge`.

`teams_send_message` can attach files from the machine the server runs on. To limit which files it may read and upload, set `TEAMS_UPLOAD_ROOTS` to one or more absolute directories, separated by `:` (`;` on Windows). A file is then accepted only when its real path, with symlinks resolved, is inside one of them. Unset, any regular file the server process can read is allowed, except paths with a hidden file or directory in them (`~/.ssh`, `~/.aws`, `~/.config`, `.env`). The server's own login data is never sent, with or without roots. The hidden-path rule does not cover credential stores in ordinary folders, such as `AppData` on Windows or `~/Library/Keychains` on macOS, so set roots there.

**Security note:** the model chooses which files to attach, and text in a Teams message, email or file it reads could try to talk it into sending something private. Set `TEAMS_UPLOAD_ROOTS` to a folder meant for sharing if your MCP client approves tool calls automatically.

```json
"env": { "TEAMS_UPLOAD_ROOTS": "/Users/me/Documents/share:/Users/me/Downloads" }
```

### CLI

The same functionality is also available as a standalone command-line tool, `msteams`. This is useful when you want Teams from a shell or script instead of an MCP client.

Install it globally from npm:

```bash
npm install -g msteams-mcp
```

This installs two binaries: `msteams-mcp` (the MCP server) and `msteams` (the CLI wrapper). Or run it without installing:

```bash
npx -y msteams-mcp msteams status
```

See [CLI Usage](#cli-usage) for commands, or run `msteams` for the command list.

## Available Tools



### Search & Discovery


| Tool                 | Description                                                                                                                                           |
| -------------------- | ----------------------------------------------------------------------------------------------------------------------------------------------------- |
| `teams_search`       | Search Teams messages with operators (`from:`, `sent:`, `in:`, `hasattachment:`, etc.)                                                                |
| `teams_search_email` | Search emails in your mailbox (same auth as Teams - no extra login)                                                                                   |
| `teams_get_email`    | Get one email's full body, recipients and attachment list, by ID from `teams_search_email`                                                            |
| `teams_list_chats`   | List recent conversations (1:1, group, meeting, channel) with a last-message preview, and the team name for channels                                  |
| `teams_get_new_messages` | New messages across conversations since an opaque cursor; cheap polling with compact summaries and @mentions (`after`/`nextAfter`); `includeEdits` adds edited messages |
| `teams_get_message`  | Get a single message by ID with full content (any age); includes reactions and @mentions                                                              |
| `teams_get_thread`   | Get messages from a conversation/thread; includes reactions and @mentions; `threadRootId` scopes to one channel thread; `fromUrl` accepts a Teams message deep link; `cursor` pages back through older history |
| `teams_find_chat`    | Find chats by name, regardless if they are recent or old ones does                                                                                                 |
| `teams_find_channel` | Find channels by name (your teams + org-wide discovery)                                                                                               |
| `teams_list_teams`   | List the teams you are a member of, with all their channels (no search term needed)                                                                   |
| `teams_get_tags`     | List a team's channel tags for tag @mentions                                                                                                          |
| `teams_get_activity` | Get activity feed (mentions, reactions, replies, notifications)                                                                                       |




### Messaging


| Tool                   | Description                                                                                                                                                                                                           |
| ---------------------- | --------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `teams_send_message`   | Send a message (default: self-chat/notes). `replyToMessageId` for thread replies, `quoteMessageId` to answer a message with a quote of it, `subject` for a new channel thread, `scheduleAt` to schedule, `contentType` (`auto`/`text`/`html`/`markdown`) to control formatting, `attachments` to attach local files (chats only) |
| `teams_wait_for_reply` | Block until a new message arrives (server-side poll, capped ~110s); idempotent `after`/`nextAfter` cursor - pair with `teams_send_message`                                                                            |
| `teams_edit_message`   | Edit one of your own messages (`contentType` supported)                                                                                                                                                               |
| `teams_delete_message` | Delete one of your own messages (soft delete)                                                                                                                                                                         |




### People & Contacts


| Tool                          | Description                                                                    |
| ----------------------------- | ------------------------------------------------------------------------------ |
| `teams_get_me`                | Get current user profile (email, name, ID)                                     |
| `teams_search_people`         | Search for people by name or email                                             |
| `teams_get_frequent_contacts` | Get frequently contacted people (useful for name resolution)                   |
| `teams_get_person`            | Resolve one or more MRIs to full profiles (name, email, job title, department) |
| `teams_get_availability`      | Free/busy times, working hours and automatic reply of up to 20 people          |
| `teams_get_chat`              | Get conversation ID for 1:1 chat with a person                                 |
| `teams_create_group_chat`     | Create a new group chat with multiple people (2+ others)                       |
| `teams_get_chat_members`      | Who is in a chat, and who has read a message (1:1 chats and small groups)      |




### Organisation


| Tool                         | Description                                                  |
| ---------------------------- | ------------------------------------------------------------ |
| `teams_get_sections` | List sidebar sections or inspect the conversations in one by name or ID |
| `teams_update_section` | Create or delete a custom section, or add or remove a conversation |
| `teams_get_favorites`        | Get pinned/favourite conversations                           |
| `teams_add_favorite`         | Pin a conversation                                           |
| `teams_remove_favorite`      | Unpin a conversation                                         |
| `teams_save_message`         | Bookmark a message                                           |
| `teams_unsave_message`       | Remove bookmark from a message                               |
| `teams_get_saved_messages`   | Get list of saved/bookmarked messages with source references |
| `teams_get_followed_threads` | Get list of followed threads with source references          |
| `teams_get_unread`           | Get unread counts (aggregate or per-conversation)            |
| `teams_mark_read`            | Mark a conversation as read up to a message                  |




### Reactions


| Tool                    | Description                                              |
| ----------------------- | -------------------------------------------------------- |
| `teams_search_emoji`    | Search for emojis by name (standard + custom org emojis) |
| `teams_add_reaction`    | Add an emoji reaction to a message                       |
| `teams_remove_reaction` | Remove an emoji reaction from a message                  |


**Quick reactions:** `like`, `heart`, `laugh`, `surprised`, `sad`, `angry` can be used directly without searching.

### Calendar & Meetings


| Tool                       | Description                                                                          |
| -------------------------- | ------------------------------------------------------------------------------------ |
| `teams_get_meetings`       | Get meetings from calendar (defaults to next 7 days)                                 |
| `teams_get_transcript`     | Get meeting transcript (requires `threadId` from `teams_get_meetings`)               |
| `teams_respond_to_meeting` | Accept, tentatively accept or decline an invite (one occurrence or the whole series) |


`teams_get_meetings` returns: subject, times, organiser, join URL, `threadId` for meeting chat. Use `threadId` with `teams_get_thread` to read meeting chat, or with `teams_get_transcript` to get the full transcript with speakers and timestamps. Its `id` is the Graph event id, which `teams_respond_to_meeting` uses to answer the invite through Microsoft Graph.

| Tool                         | Description                                                                          |
| ---------------------------- | ------------------------------------------------------------------------------------ |
| `teams_get_meeting`          | One meeting in detail: attendees and their answers, description, recurrence          |
| `teams_get_calendar_changes` | Events created or changed since a date, at any time in the calendar                  |


### Files


| Tool                     | Description                                                        |
| ------------------------ | ------------------------------------------------------------------ |
| `teams_get_shared_files` | Get files and links shared in a conversation (supports pagination) |
| `teams_download_file`    | Download a shared file, pasted picture or assignment attachment    |


`teams_get_shared_files` returns both files (name, extension, URL, size, and for chat uploads the sharing link `shareUrl`) and links (URL, title), along with who shared each item. Works for channels, group chats, 1:1 chats, and meeting chats.

`teams_download_file` takes a file's `shareUrl` (or its `webUrl` when it has none) from `teams_get_shared_files`, or an attachment's `fileUrl` from `teams_get_assignment`. It downloads through Microsoft Graph using the Teams client's own access, so no extra sign-in is needed. Like Teams, it opens a sharing link as if you clicked it, so a file someone shared in a chat downloads even if you have not opened it yet. Files stream straight to disk, never overwrite an existing file, and are removed if the download fails part-way. Links and Microsoft Forms aren't files and can't be downloaded.

Pictures pasted in a message are not shared files. `teams_get_message` and `teams_get_thread` return their URLs in `imageUrls`, and `teams_download_file` saves them in full size.

To send files, pass `attachments` (absolute local paths, up to 10 files of up to 250 MiB each) to `teams_send_message`. As Teams does, each file is uploaded to your OneDrive "Microsoft Teams Chat Files" folder (large files in chunks; a name clash gets a renamed copy), shared read-only with the other chat members in your organisation (no email is sent), and attached to the message. This works in 1:1 chats, group and meeting chats, and self-notes. It does not work in channels, whose files live in the team's SharePoint site. Members outside your organisation's directory can't be shared with automatically; the result lists them as warnings. If the message fails to send after an upload, the error gives each uploaded file's OneDrive link. Use `TEAMS_UPLOAD_ROOTS` (see [From Source](#from-source-alternative), next to `TEAMS_BROWSER`) to restrict which local files can be sent.

### Assignments (education tenants only)


| Tool                      | Description                                                                                    |
| ------------------------- | ---------------------------------------------------------------------------------------------- |
| `teams_list_assignments`  | List your assignments across classes (`active`, `completed` or `all`), with due dates, grades and your submission state |
| `teams_get_assignment`    | Get one assignment's full detail, including instructions, attachments and your submission (with your own copies of files) |
| `teams_submission_action` | Turn in, undo turn-in, or mark viewed on your own submission                                   |


Assignments is optional. It only works on education tenants that use Teams Assignments, and its token is requested separately, on demand, so other accounts pay no extra cost. If Assignments isn't available, or its authorisation fails, only these tools return an error: the rest of Teams keeps working, and no browser or re-login is triggered.

Download attachments (Word, PowerPoint and other files) with `teams_download_file`. Microsoft Forms quizzes and links are returned as URLs instead.

### Session


| Tool           | Description                            |
| -------------- | -------------------------------------- |
| `teams_login`  | Trigger manual login (opens browser)   |
| `teams_status` | Check authentication and session state |




### Search Operators

Both `teams_search` (Teams messages) and `teams_search_email` (emails) support native operators:

```
from:sarah@company.com     # Messages/emails from person
sent:2026-01-20            # From specific date
sent:>=2026-01-15          # Since date
in:project-alpha           # Messages in channel (Teams only)
is:Channels                # Only channels; also is:Chats, is:Meetings (Teams only)
subject:"budget"           # By subject (email)
"Rob Smith"                # Find @mentions (name in quotes)
hasattachment:true         # With files
is:unread                  # Unread emails (email only)
NOT from:email@co.com      # Exclude results
```

Combine operators: `from:sarah@co.com sent:>=2026-01-18 hasattachment:true`

**Note:** `@me`, `from:me`, `to:me` do NOT work. Use `teams_get_me` first to get your email/displayName. `sent:today` works, but `sent:lastweek` and `sent:thisweek` do NOT - use explicit dates or omit (results are sorted by recency).

## MCP Resources

The server also exposes passive resources for context discovery:


| Resource URI           | Description            |
| ---------------------- | ---------------------- |
| `teams://me/profile`   | Current user's profile |
| `teams://me/favorites` | Pinned conversations   |
| `teams://status`       | Authentication status  |




## MCP Events

With events enabled, the server advertises the draft `io.modelcontextprotocol/events` extension ([SEP-3415](https://modelcontextprotocol.io/seps/3415-events-extension)) and wakes a supporting client when something happens, instead of the model polling.

Events are **off by default**, because they make this server poll Teams from your machine on a timer. Enable them in the MCP client's environment:

```json
{
  "mcpServers": {
    "teams": {
      "command": "npx",
      "args": ["-y", "msteams-mcp@latest"],
      "env": {
        "TEAMS_EVENTS": "1",
        "TEAMS_EVENTS_INTERVAL_MS": "60000"
      }
    }
  }
}
```

| Variable | Default | Description |
|----------|---------|-------------|
| `TEAMS_EVENTS` | unset | Set to `1`, `true`, `yes` or `on` to enable events. |
| `TEAMS_EVENTS_INTERVAL_MS` | `60000` | Upstream poll interval. Clamped to 15s–15min so a bad value cannot flood Teams. |

| Event | Arguments | Payload |
|-------|-----------|---------|
| `teams.message.new` | `conversationIds?`, `includeOwn` (default `false`) | `conversationId`, `messageId`, `senderName`, `sentAt`, `snippet` (≤200 chars) |
| `teams.mention` | none | same |
| `teams.reply` | none | same |

Delivery is available as `events/poll` and `events/stream` (push). Webhook is not offered, since the server is local and stdio-based.

`teams.message.new` builds on the same scan as `teams_get_new_messages`. Mentions and replies come from the Teams activity feed, the only source that sees replies inside channel threads. Each cursor is opaque: the scan cursor for new messages, a wrapped activity `syncState` for mentions and replies.

`events/poll` returns `nextPollMs`; the server backs off exponentially on errors and throttling (honouring `retryAfterMs`). `truncated: true` means events were skipped: a cursor older than the request's `maxAgeMs`, a conversation that could not be scanned, or a full activity page. A full message batch instead sets `hasMore: true` so the client can immediately drain it. Push streams poll Teams at the same configured interval and report upstream or scan failures with `notifications/events/error` rather than dropping them silently.

**Protocol note:** SEP-3415 is specified for protocol revision `2026-07-28`, which the bundled MCP SDK does not negotiate yet. The server handles `events/list`, `events/poll` and `events/stream` at the wire level and advertises `capabilities.extensions["io.modelcontextprotocol/events"]`, so a client that implements the extension can use it. SDK-based clients that strip unknown initialize-result fields will not see the advertisement until the SDK catches up.




## CLI Usage

`msteams` exposes every tool the MCP server does - full parity, same authentication, same session files. Commands, flags and help are generated from the tool definitions, so the CLI never lags behind the server.

If you installed globally (`npm install -g msteams-mcp`), invoke it directly:

```bash
# The command list, one line each
msteams
msteams --version

# What one command does, and all of its flags
msteams help send_message
msteams search --help

# Check authentication status
msteams status

# Log in (opens a browser; tries silent SSO first)
msteams login
msteams login --force        # delete all local login data and sign in from scratch

# Search messages
msteams search "meeting notes"
msteams search "project" --from 0 --size 50

# Sidebar sections
msteams get_sections
msteams update_section --action create --name "Projects"
msteams get_sections --section "Projects"
msteams update_section --action add --section "Projects" --conversationId "<chat-or-channel-id>"
msteams search "launch date" --section "Projects"
msteams update_section --action remove --section "Projects" --conversationId "<chat-or-channel-id>"
msteams update_section --action delete --section "<custom-section-id>"

# Search emails
msteams email "from:sarah@company.com"

# Send a message (default: your own self-chat, 48:notes)
msteams send "Hello from Teams MCP!"
msteams send "Message" --to "conversation-id"
msteams send "Report attached" --to "conversation-id" --attachments '[{"path":"/abs/path/report.pdf"}]'

# People, contacts, favourites, activity, unread
msteams people "john smith"
msteams favorites
msteams activity
msteams unread

# Machine-readable output, on stdout, for scripts
msteams search "query" --json | jq '.results[0].conversationId'
```

System sections appear in the list with a null item count. Favorites and custom sections support inspection and search. Inspection reports `skippedItems` for entries without a usable conversation ID.

Section searches match conversation IDs, including the parent channel of a thread reply. If some section entries lack a conversation ID, search returns matches from readable entries and reports the number omitted in `skippedItems`. If every entry is unreadable, search returns an error. For sparse matches a page can be empty while `pagination.hasMore` is true. Pass `pagination.nextFrom` to `--from` to continue.

**Command form:** `msteams <command> [value] [--flag value]`.

- **Commands** are the tool names without the `teams_`/`get_` prefix (`search`, `send_message`, `thread`, `meetings`). Any unambiguous abbreviation works, so `send` reaches `send_message`; the full tool name always works too.
- **Flags** are the tool's own parameters, in camelCase (`--conversationId`, `--threadRootId`, `--fromUrl`). A few short aliases exist where they read better: `--to`, `--msg`, `--reply`, `--user`, `--force`. Booleans work bare (`--markRead`) or with a value (`--markRead false`). Unknown flags are rejected with the list of valid ones.
- **The first bare value** goes to the command's main parameter: `msteams search "query"` is `--query "query"`, and `msteams thread "conversation-id"` is `--conversationId "conversation-id"`.
- **Output** goes to stdout, diagnostics to stderr, so pipes and redirects behave. Colour and emoji appear only on a terminal, and `NO_COLOR` turns them off.
- **Exit codes:** `0` success, `1` the tool failed, `2` the command was malformed.
- **`--json`** prints the tool's JSON payload, ready for `jq`.

### From a repo clone

If you're working from source, the same CLI is wired to `npm run cli` (runs via `tsx`, no build needed):

```bash
npm run cli                          # command list
npm run cli -- search "your query"
npm run cli -- status
npm run cli -- send "Hi" --to "conversation-id"
```

## Limitations

- **Login required** - Run `teams_login` to authenticate (opens browser)
- **Token expiry** - Tokens expire after ~1 hour; headless refresh is attempted or run `teams_login` again when needed
- **Undocumented APIs** - Uses Microsoft's internal APIs which may change without notice
- **Search limitations** - Full-text search only; thread replies not matching search terms won't appear (but LLM will likely use `teams_get_thread` for full context)
- **File attachments** - 1:1, group and meeting chats and self-notes only (not channels or scheduled messages); members outside your organisation's directory are not given access automatically and are listed as warnings
- **Assignments** - Education tenants only. Turn-in and undo turn-in act on your real account; handing in again records a new hand-in date that your teacher sees



## Session Files

Session files are stored in a user config directory (encrypted):

- **macOS/Linux**: `~/.teams-mcp-server/`
- **Windows**: `%APPDATA%\teams-mcp-server\`

Contents: `session-state.json`, `token-cache.json`, `browser-profile/` (`browser-profile-firefox/` with Firefox)

If your session expires, call `teams_login` or delete the config directory.

## Development

For local development:

```bash
git clone https://github.com/m0nkmaster/msteams-mcp.git
cd msteams-mcp
npm install
npm run build
```

Development commands:

```bash
npm run dev          # Run MCP server in dev mode
npm run build        # Compile TypeScript
npm run lint         # Run ESLint
npm test             # Run unit tests
npm run typecheck    # TypeScript type checking
```

For development with hot reload, configure your MCP client:

```json
{
  "mcpServers": {
    "teams": {
      "command": "npx",
      "args": ["tsx", "/path/to/msteams-mcp/src/index.ts"]
    }
  }
}
```

See [AGENTS.md](AGENTS.md) for detailed architecture and contribution guidelines.

---

