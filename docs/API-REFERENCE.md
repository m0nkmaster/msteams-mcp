# Microsoft Teams Web API Reference

Complete reference for the undocumented Microsoft Teams APIs used by this MCP server. These are internal APIs discovered through browser network inspection, not the official Microsoft Graph API.

## Table of Contents

1. [Authentication](#authentication)
2. [Regional Variations](#regional-variations)
3. [Search APIs](#search-apis)
4. [People APIs](#people-apis)
5. [Virtual Conversations](#virtual-conversations)
6. [Messaging APIs](#messaging-apis)
7. [Conversation APIs](#conversation-apis)
8. [Activity & Notifications](#activity--notifications)
9. [Reactions & Emoji](#reactions--emoji)
10. [Calendar & Scheduling](#calendar--scheduling)
11. [Transcripts](#transcripts)
12. [Files & Attachments](#files--attachments)
13. [Assignments (EDU)](#assignments-edu)
14. [Common Gotchas](#common-gotchas)

---

## Authentication

Teams uses multiple authentication mechanisms depending on the API surface:

| Auth Type | Header | Source | Used By |
|-----------|--------|--------|---------|
| **Bearer (Substrate)** | `Authorization: Bearer {token}` | MSAL localStorage, `SubstrateSearch-Internal.ReadWrite` scope | Search, Email Search, People |
| **Bearer (CSA)** | `Authorization: Bearer {csaToken}` | MSAL, `chatsvcagg.teams.microsoft.com` audience | Teams list, Favorites |
| **Bearer (Spaces)** | `Authorization: Bearer {spacesToken}` | MSAL, `api.spaces.skype.com` audience | Calendar/Meetings |
| **Skype Token** | `Authentication: skypetoken={token}` | Cookie `skypetoken_asm` | Messaging, Threads, Calendar |
| **Bearer (Substrate + Prefer)** | `Authorization: Bearer {token}` + `Prefer` header | Same as Substrate search token | Transcripts (WorkingSetFiles) |
| **Bearer (Graph)** | `Authorization: Bearer {token}` | MSAL, audience `https://graph.microsoft.com` (requested on demand) | File downloads (shared files, assignment attachments) |
| **Bearer (Assignments)** | `Authorization: Bearer {token}` + `MS-Int-AppID: assignments-ui` | MSAL, audience `8f348934-64be-4bb2-bc16-c54c96789f43` (requested on demand) | EDU Assignments |

### Required Headers

Most endpoints require these headers:

```
Origin: https://teams.microsoft.com
Referer: https://teams.microsoft.com/
Content-Type: application/json
```

### Token Storage (MSAL Cache)

Tokens are stored in browser localStorage under MSAL cache keys. Tokens typically expire after ~1 hour.

**MSAL Cache Key Formats:**

| Entry Type | Key Format | Example |
|------------|-----------|---------|
| **Refresh Token** | `{homeAccountId}-{environment}-refreshtoken-{clientId}----` | `ab76f827-...56b731a8-...-login.windows.net-refreshtoken-5e3ce6c0-...----` |
| **Access Token** | `{homeAccountId}-{environment}-accesstoken-{clientId}-{tenantId}-{scopes}` | `ab76f827-...-login.windows.net-accesstoken-5e3ce6c0-...-56b731a8-...-https://substrate.office.com/.default` |
| **Account** | `{homeAccountId}-{environment}-{tenantId}` | `ab76f827-...-login.windows.net-56b731a8-...` |

**Key Values:**
- **Client ID**: `5e3ce6c0-2b1f-4285-8d4b-75ee78787346` (Microsoft Teams Web Client, registered as a SPA)
- **Environment**: `login.windows.net`
- **homeAccountId**: `{userObjectId}.{tenantId}`

**Access Token Entry Structure:**
```json
{
  "credentialType": "AccessToken",
  "homeAccountId": "{userOid}.{tenantId}",
  "environment": "login.windows.net",
  "clientId": "5e3ce6c0-2b1f-4285-8d4b-75ee78787346",
  "realm": "{tenantId}",
  "target": "https://substrate.office.com/SubstrateSearch-Internal.ReadWrite https://substrate.office.com/.default ...",
  "tokenType": "Bearer",
  "secret": "eyJ0eXAi...",
  "expiresOn": "1770938426",
  "extendedExpiresOn": "1770942075",
  "cachedAt": "1770934778"
}
```

**Refresh Token Entry Structure:**
```json
{
  "credentialType": "RefreshToken",
  "homeAccountId": "{userOid}.{tenantId}",
  "environment": "login.windows.net",
  "clientId": "5e3ce6c0-2b1f-4285-8d4b-75ee78787346",
  "secret": "{opaque_refresh_token}",
  "expiresOn": "1770943425"
}
```

The refresh token is opaque (not a JWT), ~1800 chars, and long-lived (days/weeks).

### Token Refresh (Browserless)

Tokens can be refreshed without a browser by POSTing directly to Azure AD's OAuth2 token endpoint:

```
POST https://login.microsoftonline.com/{tenantId}/oauth2/v2.0/token
Content-Type: application/x-www-form-urlencoded
Origin: https://teams.microsoft.com

grant_type=refresh_token
&client_id=5e3ce6c0-2b1f-4285-8d4b-75ee78787346
&refresh_token={refresh_token}
&scope=https://substrate.office.com/.default offline_access
```

**Critical:** The `Origin: https://teams.microsoft.com` header is **required**. The Teams client ID is registered as a Single-Page Application (SPA), and Azure AD validates that refresh token grants from SPA clients include a cross-origin `Origin` header. Without it, Azure AD returns error `AADSTS9002327` ("Tokens issued for the 'Single-Page Application' client-type may only be redeemed via cross-origin requests").

**Scopes to refresh:**

| Scope | Used For |
|-------|----------|
| `https://substrate.office.com/.default offline_access` | Search, People, Transcripts, Files |
| `https://api.spaces.skype.com/.default offline_access` | Calendar, Meetings + skypetoken_asm derivation |
| `https://chatsvcagg.teams.microsoft.com/.default offline_access` | Favorites, Teams list (CSA) |

These three are refreshed together. The EDU Assignments scope (`8f348934-64be-4bb2-bc16-c54c96789f43/.default offline_access`) and the Microsoft Graph scope (`https://graph.microsoft.com/.default offline_access`) are **not** part of that set: each is requested separately, only when a tool needs it. See [Assignments (EDU)](#assignments-edu).

Azure AD may rotate the refresh token on each use — always store the new `refresh_token` from the response.

### Skype Token Exchange

The `skypetoken_asm` cookie (used for messaging/chatsvc APIs) is obtained by exchanging a Skype Spaces access token:

```
POST https://authsvc.teams.microsoft.com/v1.0/authz
Authorization: Bearer {api.spaces.skype.com_access_token}
Content-Type: application/json

{}
```

**Response:**
```json
{
  "tokens": {
    "skypeToken": "eyJ0eXAi...",
    "expiresIn": 86400
  },
  "regionGtms": {
    "middleTier": "https://teams.microsoft.com/api/mt/part/amer-02",
    "chatServiceAfd": "https://teams.microsoft.com/api/chatsvc/amer",
    ...
  }
}
```

The `skypeToken` is set as the `skypetoken_asm` cookie on `.asyncgw.teams.microsoft.com` and `.asm.skype.com`. The `regionGtms` response also provides regional API URLs.

The `authtoken` cookie (on `teams.microsoft.com`) is the Skype Spaces access token itself, URL-encoded with a `Bearer=` prefix.

### Session Persistence

Session state includes:
- Cookies (`skypetoken_asm`, `authtoken` — for messaging APIs)
- localStorage (contains MSAL token cache)
- sessionStorage

---

## Regional Variations

API URLs include regional identifiers based on the user's tenant location:

| Region | Code |
|--------|------|
| Americas | `amer` |
| Europe/Middle East/Africa | `emea` |
| Asia Pacific | `apac` |

**Usage patterns:**
- `/api/csa/{region}/api/v1/...`
- `/api/chatsvc/{region}/v1/...`
- `/api/mt/part/{region}/beta/...`
- `nam.loki.delve.office.com` (North America Delve APIs)

---

## Search APIs

### Full-Text Message Search

**Endpoint:** `POST https://substrate.office.com/searchservice/api/v2/query`

**Auth:** Bearer (Substrate)

**Request:**
```json
{
  "entityRequests": [
    {
      "entityType": "Message",
      "contentSources": ["Teams"],
      "fields": [
        "Extension_SkypeSpaces_ConversationPost_Extension_FromSkypeInternalId_String",
        "Extension_SkypeSpaces_ConversationPost_Extension_FileData_String",
        "Extension_SkypeSpaces_ConversationPost_Extension_ThreadType_String"
      ],
      "propertySet": "Optimized",
      "query": {
        "queryString": "search term AND NOT (isClientSoftDeleted:TRUE)",
        "displayQueryString": "search term"
      },
      "from": 0,
      "size": 25,
      "topResultsCount": 0
    }
  ],
  "QueryAlterationOptions": {
    "EnableAlteration": true,
    "EnableSuggestion": true,
    "SupportedRecourseDisplayTypes": ["Suggestion"]
  },
  "cvid": "uuid",
  "logicalId": "uuid",
  "scenario": {
    "Dimensions": [
      {"DimensionName": "QueryType", "DimensionValue": "Messages"},
      {"DimensionName": "FormFactor", "DimensionValue": "general.web.reactSearch"}
    ],
    "Name": "powerbar"
  }
}
```

**Response:**
```json
{
  "EntitySets": [
    {
      "ResultSets": [
        {
          "Total": 4307,
          "Results": [
            {
              "Id": "AAMkA...",
              "ReferenceId": "uuid.1000.1",
              "HitHighlightedSummary": "Message with <c0>highlights</c0>...",
              "Source": {
                "Summary": "Plain text content",
                "From": {
                  "EmailAddress": {
                    "Name": "Smith, John",
                    "Address": "john.smith@company.com"
                  }
                }
              }
            }
          ]
        }
      ]
    }
  ]
}
```

**Pagination:**
- `from`: Starting offset (0, 25, 50, ...)
- `size`: Page size (default 25, max ~50)
- `Total` is an estimate and is often too high. `MoreResultsAvailable` on the result set says whether another page exists. On the last page `teams_search` reports the exact count.
- With `topResultsCount` above 0, the top results come first and shift the pages after them, so some messages come twice and others never come. `teams_search` sends 0.
- Now and then a later page comes back empty with `MoreResultsAvailable: false`, and the same request returns the items a moment later. `teams_search` asks again once.

**Search Operators:**

| Operator | Example | Description |
|----------|---------|-------------|
| `from:` | `from:john.smith@company.com` | Messages from a person |
| `in:` | `in:general` | Messages in a channel |
| `sent:` | `sent:2026-01-20`, `sent:>=2026-01-15` | By date (explicit dates only) |
| `subject:` | `subject:budget` | In message subject |
| `"Name"` | `"Smith, John"` | Find @mentions (name in quotes) |
| `hasattachment:true` | - | Messages with files |
| `is:Channels`, `is:Chats`, `is:Meetings`, `is:Messages` | `is:Channels budget` | By kind of conversation (see below) |
| `NOT` | `NOT from:user@co.com` | Exclude results |

**Kind of conversation:** Substrate does not know the `is:` operators. A query with any `is:` term returns 0 results. `teams_search` rewrites them into the property that the Teams client filters on, `Extension_SkypeSpaces_ConversationPost_Extension_ThreadType_String`, with the values `topic` and `space` (channels), `chat` and `meeting`. For example, `is:Channels` becomes `(Extension_SkypeSpaces_ConversationPost_Extension_ThreadType_String:(topic OR space))`.

**Finding @mentions:**
```
"Macdonald, Rob"              # Find mentions of you
"Macdonald, Rob" from:diego   # Mentions from a specific person
```

---

### Email Search

**Endpoint:** `POST https://substrate.office.com/searchservice/api/v2/query`

**Auth:** Bearer (Substrate) — same token as Teams message search

Uses the same Substrate v2 query endpoint as Teams message search, but with `contentSources: ["Exchange"]` instead of `["Teams"]` and `QueryType: "Mail"` in the scenario dimensions.

**Request:**
```json
{
  "entityRequests": [
    {
      "entityType": "Message",
      "contentSources": ["Exchange"],
      "fields": [
        "Subject",
        "From",
        "ToRecipients",
        "CcRecipients",
        "DisplayTo",
        "DisplayCc",
        "DateTimeReceived",
        "DateTimeSent",
        "HasAttachments",
        "Importance",
        "IsRead",
        "Preview",
        "WebLink",
        "ConversationId",
        "FromAddress",
        "SenderSmtpAddress"
      ],
      "propertySet": "Optimized",
      "query": {
        "queryString": "search term",
        "displayQueryString": "search term"
      },
      "from": 0,
      "size": 25,
      "topResultsCount": 0
    }
  ],
  "QueryAlterationOptions": {
    "EnableAlteration": true,
    "EnableSuggestion": true,
    "SupportedRecourseDisplayTypes": ["Suggestion"]
  },
  "cvid": "uuid",
  "logicalId": "uuid",
  "scenario": {
    "Dimensions": [
      {"DimensionName": "QueryType", "DimensionValue": "Mail"},
      {"DimensionName": "FormFactor", "DimensionValue": "general.web.reactSearch"}
    ],
    "Name": "powerbar"
  }
}
```

**Response:**
```json
{
  "EntitySets": [
    {
      "ResultSets": [
        {
          "Total": 2973,
          "Results": [
            {
              "Id": "AAMkAGU5NDVj...",
              "Subject": "Q3 Budget Review",
              "HitHighlightedSummary": "Please review the attached <c0>budget</c0> spreadsheet",
              "Source": {
                "Subject": "Q3 Budget Review",
                "From": {
                  "EmailAddress": {
                    "Name": "Smith, John",
                    "Address": "john.smith@company.com"
                  }
                },
                "DateTimeReceived": "2026-01-20T14:30:00.000Z",
                "HasAttachments": true,
                "Importance": "Normal",
                "IsRead": true,
                "DisplayTo": "Jane Doe; Rob MacDonald",
                "DisplayCc": "Finance Team",
                "WebLink": "https://outlook.office.com/mail/id/AAMkAGU5NDVj...",
                "ConversationId": {
                  "Id": "AAQkAGU5NDVjNjAz..."
                },
                "Preview": "Please review the attached budget spreadsheet for Q3"
              }
            }
          ]
        }
      ]
    }
  ]
}
```

**Key Differences from Teams Message Search:**

| Aspect | Teams Messages | Email |
|--------|---------------|-------|
| `contentSources` | `["Teams"]` | `["Exchange"]` |
| `QueryType` dimension | `"Messages"` | `"Mail"` |
| `Subject` field | Not present (in content) | Top-level and in `Source` |
| `From` field | String or `{EmailAddress: {Name, Address}}` | Same formats |
| `ConversationId` | String (Teams thread ID) | Object `{Id: "..."}` (email thread) |
| `IsRead` | Not present | Boolean |
| `Importance` | Not present | `"Normal"`, `"High"`, `"Low"` |
| `DisplayTo`/`DisplayCc` | Not present | Semicolon-separated recipient names |
| `ToRecipients`/`CcRecipients` | Not present | Array of `{EmailAddress: {Name, Address}}` |

**Search Operators:**

| Operator | Example | Description |
|----------|---------|-------------|
| `from:` | `from:john@company.com` | Emails from a person |
| `to:` | `to:jane` | Emails sent to a person |
| `subject:` | `subject:"budget review"` | By subject line |
| `sent:` | `sent:2026-01-20`, `sent:>=2026-01-15` | By date |
| `hasattachment:true` | - | Emails with attachments |
| `is:read` / `is:unread` | - | By read status (sent to Substrate as `isread:true` / `isread:false`, since it ignores the `is:` form) |
| `NOT` | `NOT from:user@co.com` | Exclude results |

**Pagination:** `from` and `size`, as in Teams message search. `Total` is an estimate and is often too high; `MoreResultsAvailable` on the result set says whether another page exists. On the last page `teams_search_email` reports the exact count (`from` plus the items on that page). Its `nextFrom` is `from` plus every item Substrate returned, including filtered calendar responses, so the next page neither skips nor repeats emails. `size` is capped at `maxResults`, so no fetched item goes unshown.

**Meeting mails:** `teams_search_email` leaves out answers to invites (subjects that start with `Accepted:`, `Declined:` or `Tentative:`) and reports how many in `calendarResponsesFiltered`. Cancellations (`Canceled:` or `Cancelled:`) stay in the results with `emailType: "calendar-cancellation"`.

**Top results:** with `topResultsCount` above 0, the first page starts with up to that many top results and then repeats them in the date-sorted list, so the same email appears twice. Email search sends `topResultsCount: 0`.

---

### People Search (Autocomplete)

**Endpoint:** `POST https://substrate.office.com/search/api/v1/suggestions?scenario=powerbar`

**Auth:** Bearer (Substrate)

**Request:**
```json
{
  "EntityRequests": [
    {
      "Query": {
        "QueryString": "rob",
        "DisplayQueryString": "rob"
      },
      "EntityType": "People",
      "Size": 5,
      "Fields": ["Id", "MRI", "DisplayName", "EmailAddresses", "JobTitle", "Department"]
    }
  ]
}
```

**Response:**
```json
{
  "Groups": [
    {
      "Suggestions": [
        {
          "Id": "uuid@tenant",
          "DisplayName": "Smith, John",
          "GivenName": "John",
          "Surname": "Smith",
          "EmailAddresses": ["user@company.com"],
          "CompanyName": "Company Name",
          "Department": "Engineering",
          "JobTitle": "Senior Engineer"
        }
      ]
    }
  ]
}
```

---

### Frequent Contacts

**Endpoint:** `POST https://substrate.office.com/search/api/v1/suggestions?scenario=peoplecache`

**Auth:** Bearer (Substrate)

Same as people search, but with empty `QueryString`. Returns ranked list of frequently contacted people.

**Request:**
```json
{
  "EntityRequests": [
    {
      "Query": { "QueryString": "", "DisplayQueryString": "" },
      "EntityType": "People",
      "Size": 500,
      "Fields": ["Id", "MRI", "DisplayName", "EmailAddresses", "GivenName", "Surname", "CompanyName", "JobTitle"]
    }
  ]
}
```

---

### Channel Search (Organisation-wide)

**Endpoint:** `POST https://substrate.office.com/search/api/v1/suggestions?scenario=powerbar&setflight=TurnOffMPLSuppressionTeams,EnableTeamsChannelDomainPowerbar&domain=TeamsChannel`

**Auth:** Bearer (Substrate)

**Request:**
```json
{
  "EntityRequests": [
    {
      "Query": {
        "QueryString": "testing",
        "DisplayQueryString": "testing"
      },
      "EntityType": "TeamsChannel",
      "Size": 10
    }
  ],
  "cvid": "uuid",
  "logicalId": "uuid"
}
```

**Response:**
```json
{
  "Groups": [
    {
      "Suggestions": [
        {
          "Name": "AI In Testing",
          "ThreadId": "19:ca554e7ce33b4a2f8099765fba3079bf@thread.tacv2",
          "TeamName": "AI Team",
          "GroupId": "df865310-bf69-4f1b-8dc7-ebd0cbfa090f",
          "EntityType": "ChannelSuggestion",
          "ChannelType": "Standard",
          "Text": "testing",
          "PropertyHits": ["Name"]
        }
      ]
    }
  ]
}
```

**Key Fields:**
- `Name`: Channel display name
- `ThreadId`: Conversation ID for use with messaging APIs
- `TeamName`: Parent team's display name
- `GroupId`: Team's Azure AD group ID
- `ChannelType`: `"Standard"`, `"Private"`, or `"Shared"`

---

### Chat Search

**Endpoint:** `POST https://substrate.office.com/search/api/v1/suggestions?scenario=powerbar`

**Auth:** Bearer (Substrate). The same URL, token and `cvid`/`logicalId` body fields as the people search; only `EntityType` differs.

Finds a chat by name. Used by `teams_find_chat`. It does NOT depend on the conversation list behind `teams_list_chats`.

**Request:**
```json
{
  "EntityRequests": [
    {
      "Query": {
        "QueryString": "release planning",
        "DisplayQueryString": "release planning"
      },
      "EntityType": "Chat",
      "Size": 10
    }
  ],
  "cvid": "uuid",
  "logicalId": "uuid"
}
```

**Response (fields read):**
```json
{
  "Groups": [
    {
      "Suggestions": [
        {
          "EntityType": "ChatSuggestion",
          "ThreadId": "19:abc@thread.v2",
          "Name": "Release Planning",
          "ThreadType": "Chat",
          "LastMessageTime": "2026-10-21T14:12:58.0000000",
          "TotalChatMembersCount": 7,
          "ChatMembers": [{ "DisplayName": "Ana Silva" }]
        }
      ]
    }
  ]
}
```

**Key Fields:**
- `ThreadId`: Conversation ID for use with messaging APIs
- `Name`: Chat name as shown in Teams
- `ChatMembers`: Some of the members (a subset of `TotalChatMembersCount`)

**Notes:**
- This is a typeahead API: near matches can appear next to the exact one, so `teams_find_chat` sets `exactMatch` by comparing the name with the query (ignoring case and extra spaces).

---

## People APIs

### Person Profile (Delve)

**Endpoint:** `POST https://nam.loki.delve.office.com/api/v2/person?smtp={email}&personaType=User&locale=en-gb`

**Auth:** Bearer

**Response:**
```json
{
  "person": {
    "names": [
      {
        "value": {
          "displayName": "Smith, John",
          "givenName": "John",
          "surname": "Smith"
        },
        "source": "Organisation"
      }
    ],
    "emailAddresses": [
      {
        "value": {
          "name": "user@company.com",
          "address": "user@company.com"
        }
      }
    ]
  }
}
```

---

### Batch User Lookup

**Endpoint:** `POST https://teams.microsoft.com/api/mt/part/{region}/beta/users/fetch`

**Auth:** Bearer

**Request Body:**
```json
["8:orgid:{userId1}", "8:orgid:{userId2}"]
```

**Response:**
```json
{
  "value": [
    {
      "alias": "USERNAME",
      "mail": "user@domain.com",
      "displayName": "Display Name",
      "objectType": "User"
    }
  ]
}
```

---

### Batch Profile Resolution (fetchShortProfile)

**Endpoint:** `POST https://teams.microsoft.com/api/mt/part/{region}/beta/users/fetchShortProfile?isMailAddress=false&enableGuest=true&skypeTeamsInfo=true&canBeSmtpAddress=false&includeIBBarredUsers=true&includeDisabledAccounts=true`

**Auth:** Skype Token + Bearer

This is the primary API Teams uses to resolve MRIs to display names. It supports batching multiple MRIs in a single request.

**Request Body:**
```json
[
  "8:orgid:ab76f827-27e2-4c67-a765-f1a53145fa24",
  "8:orgid:0166b018-6b8a-4352-9c64-004738067307",
  "28:fd931076-bbfb-4a38-a85c-1f0fb5b61bee"
]
```

**Response:**
```json
{
  "type": "Microsoft.SkypeSpaces.MiddleTier.Models.IUserIdentity",
  "value": [
    {
      "userPrincipalName": "john.smith@company.com",
      "givenName": "John",
      "surname": "Smith",
      "displayName": "Smith, John",
      "jobTitle": "Senior Engineer",
      "department": "Engineering",
      "email": "john.smith@company.com",
      "userType": "Member",
      "isShortProfile": true,
      "tenantName": "Company Name",
      "companyName": "Company Inc",
      "mri": "8:orgid:ab76f827-27e2-4c67-a765-f1a53145fa24"
    }
  ]
}
```

**Supported MRI Formats:**

| Format | Example | Description |
|--------|---------|-------------|
| Organisation user | `8:orgid:{guid}` | Standard Teams/AAD user |
| Bot/App | `28:{guid}` | Teams bot or application |

**Use Cases:**
- Resolving sender MRIs from activity feed to display names
- Bulk resolving user identities for message display
- Getting profile details (job title, department) for users

**Notes:**
- Disabled/deleted accounts return minimal data with `accountEnabled: false`
- Guests may have limited profile information
- The response `mri` field confirms which MRI each result corresponds to

---

### Profile Picture

**Endpoint:** `GET https://teams.microsoft.com/api/mt/part/{region}/beta/users/{userId}/profilepicturev2/{mri}?size=HR96x96`

Available sizes: `HR64x64`, `HR96x96`, `HR196x196`

---

## Virtual Conversations

Teams uses special "virtual conversation" IDs that act as aggregated views across all conversations. These follow the same messaging API pattern but return consolidated data.

**Endpoint:** `GET https://teams.microsoft.com/api/chatsvc/{region}/v1/users/ME/conversations/{virtualId}/messages?view=msnp24Equivalent|supportsMessageProperties&pageSize=200&startTime=1`

**Auth:** Skype Token + Bearer

### Available Virtual Conversations

| Virtual ID | Purpose | Content Quality | Notes |
|------------|---------|-----------------|-------|
| `48:mentions` | @mentions | **Full content (RichText/Html)** | Messages where you were @mentioned - includes complete message text |
| `48:annotations` | Messages with reactions | **Full content (RichText/Html)** | Messages that received reactions - includes the reacted-to message content |
| `48:notifications` | Activity feed (aggregate) | Stubs with references | All notifications combined - often has empty content, use `clumpId` to fetch source |
| `48:saved` | Saved/bookmarked messages | Stubs with references | Messages you've bookmarked - use `secondaryReferenceId` to get original |
| `48:threads` | Followed threads | Stubs with references | Threads you're following for updates |
| `48:notes` | Personal notes | Full content | Self-chat / notes to self |
| `48:calllogs` | Call history | Unknown | Record of calls made/received (endpoint exists, message format unconfirmed) |
| `48:drafts` | Draft messages | Full content | Unsent scheduled messages (uses different endpoint pattern) |

**Content Quality Explanation:**

- **Full content**: The `content` field contains the actual message HTML. Ready to use directly.
- **Stubs with references**: The `content` field is often empty. Use `clumpId` (source conversation ID) and `secondaryReferenceId` to fetch the actual message from the source conversation.

**Recommendation for Activity Data:**

For the richest activity data, prefer `48:mentions` and `48:annotations` over `48:notifications`. The mentions and annotations endpoints return complete message content, while notifications returns stub records that require additional API calls to resolve.

### Response Structure

Virtual conversation messages include additional fields to identify the source:

```json
{
  "messages": [
    {
      "sequenceId": 55,
      "conversationid": "48:saved",
      "conversationLink": "https://teams.microsoft.com/api/chatsvc/amer/v1/users/ME/conversations/48:saved",
      "contenttype": "text",
      "type": "Message",
      "s2spartnername": "skypespaces",
      "clumpId": "19:QsLXSoyGdLTIChUa-elhfgq_VyIauBGVMBk3-7orc1w1@thread.tacv2",
      "secondaryReferenceId": "T_19:QsLXSoyGdLTIChUa-elhfgq_VyIauBGVMBk3-7orc1w1@thread.tacv2_M_1769464929223",
      "id": "1769470012345",
      "originalarrivaltime": "2026-01-26T18:30:00.000Z",
      "content": "Message content here...",
      "from": "8:orgid:ab76f827-27e2-4c67-a765-f1a53145fa24",
      "imdisplayname": "Smith, John"
    }
  ]
}
```

**Key Fields:**

| Field | Description |
|-------|-------------|
| `clumpId` | The original conversation ID where the message lives |
| `secondaryReferenceId` | Composite key: `T_{conversationId}_M_{messageId}` for messages, `T_{conversationId}_P_{postId}_Threads` for followed threads |
| `id` | Message ID within the virtual conversation (not the original message ID) |
| `originalarrivaltime` | Original timestamp from source conversation |

### Drafts Endpoint (Different Pattern)

Drafts use a slightly different endpoint:

**Endpoint:** `GET https://teams.microsoft.com/api/chatsvc/{region}/v1/users/ME/drafts?view=msnp24Equivalent&pageSize=200&startTime=1`

**Response:**
```json
{
  "drafts": [
    {
      "sequenceId": 1,
      "conversationid": "48:drafts",
      "draftType": "ScheduledDraft",
      "innerThreadId": "19:abc_def@unq.gbl.spaces",
      "draftDetails": {
        "sendAt": "1755475200000"
      },
      "content": "Scheduled message content..."
    }
  ]
}
```

---

## Messaging APIs

### Send Message

**Endpoint:** `POST https://teams.microsoft.com/api/chatsvc/{region}/v1/users/ME/conversations/{conversationId}/messages`

**Auth:** Skype Token + Bearer

**Request:**
```json
{
  "id": "-1",
  "type": "Message",
  "conversationid": "{conversationId}",
  "conversationLink": "blah/{conversationId}",
  "from": "8:orgid:{userId}",
  "fromUserId": "8:orgid:{userId}",
  "composetime": "2026-01-23T18:03:50.335Z",
  "originalarrivaltime": "2026-01-23T18:03:50.335Z",
  "content": "<p>Message content here</p>",
  "messagetype": "RichText/Html",
  "contenttype": "Text",
  "imdisplayname": "Display Name",
  "clientmessageid": "{uniqueId}"
}
```

**Response:**
```json
{
  "OriginalArrivalTime": 1769191432285
}
```

**Special Conversation IDs:** See [Virtual Conversations](#virtual-conversations) for the full list (`48:notes`, `48:saved`, `48:threads`, etc.)

**Quote-reply** (Reply on a message in a chat, `quoteMessageId` in `teams_send_message`): the content starts with a quote of the other message, and `properties.qtdMsgs` lists it (JSON string, up to 5 entries in the Teams client):
```json
{
  "content": "<blockquote itemscope itemtype=\"http://schema.skype.com/Reply\" itemid=\"1769189921704\"><strong itemprop=\"mri\" itemid=\"8:orgid:{userId}\">Smith, John</strong><span itemprop=\"time\" itemid=\"1769189921704\"></span><p itemprop=\"preview\">Message content</p></blockquote><p>Reply text</p>",
  "messagetype": "RichText/Html",
  "properties": {
    "qtdMsgs": "[{\"messageId\":1769189921704,\"sender\":\"8:orgid:{userId}\",\"time\":1769189921704}]"
  }
}
```
The preview is the quoted text on one line, without its own quote, cut at 200 characters with "…". Quote-replies sent by the Teams client come back with a `validationResult` (`"Valid"`) in each `qtdMsgs` entry and `hasValidMsgReferences: true`; in `48:notes`, chatsvc keeps `qtdMsgs` as sent.

---

### Get Messages

**Endpoint:** `GET https://teams.microsoft.com/api/chatsvc/{region}/v1/users/ME/conversations/{conversationId}/messages?pageSize=50&view=msnp24Equivalent`

**Auth:** Skype Token + Bearer

**Response:**
```json
{
  "messages": [
    {
      "id": "1769189921704",
      "originalarrivaltime": "2026-01-23T17:54:43.263Z",
      "messagetype": "RichText/Html",
      "contenttype": "text",
      "content": "<p>Message content</p>",
      "from": "8:orgid:ab76f827-27e2-4c67-a765-f1a53145fa24",
      "imdisplayname": "Smith, John"
    }
  ],
  "_metadata": {
    "backwardLink": "<full URL of the next-older page, with startTime and syncState>",
    "syncState": "..."
  }
}
```

A page holds at most 200 messages. `_metadata.backwardLink` points at the next-older page, so following it walks a conversation back to its start (verified on a busy channel: three contiguous pages back to five weeks ago). `teams_get_thread` returns its query parameters as `olderCursor` and replays them against its own messages URL, so the authenticated request never leaves the configured host.

**Changed messages:** with `startTime`, a page holds only the messages whose `version` is after that time, newest ID first. These are the new messages, and older messages that were edited, reacted to or deleted after that time. `version` changes with each of these, so only `properties.edittime` says that a message was edited. `backwardLink` is there only when the page is full, and it keeps the `startTime` filter. In the conversation list, `lastUpdatedMessageId` and `lastUpdatedMessageVersion` point at the last changed message and its `version`. `teams_get_new_messages` uses them with `includeEdits`. Changes to older messages are only kept for some days: in a test, changes from 1 to 5 days before came back, and changes from 11 or more days before did not, even with an older `startTime`.

**History limit:** someone added to a chat may not see the messages from before. The page then ends at the time they were added, with no error. `GET /v1/threads/{threadId}?view=msnp24Equivalent` says so in `shareHistoryTime` of your entry in `members`: ms since the epoch, or `0` when the whole history is shared. It can also be absent, which says nothing. `teams_get_thread` reads it when it finds no messages, to explain the empty result in `note`.

---

### Get Single Message

**Endpoint:** `GET https://teams.microsoft.com/api/chatsvc/{region}/v1/users/ME/conversations/{conversationId}/messages/{messageId}`

**Auth:** Skype Token + Bearer

Fetches a single message by ID with full content. No age/retention limit observed - works for messages months old.

**Response:**
```json
{
  "sequenceId": 3145,
  "conversationid": "19:abc@thread.tacv2",
  "id": "1772040539785",
  "messagetype": "RichText/Html",
  "content": "<p>Full message HTML content</p>",
  "from": "https://teams.microsoft.com/api/chatsvc/amer/v1/users/ME/contacts/8:orgid:user-guid",
  "imdisplayname": "Smith, John",
  "composetime": "2026-02-25T17:28:59.7850000Z",
  "originalarrivaltime": "2026-02-25T17:28:59.7850000Z",
  "rootMessageId": "1771973623236",
  "annotationsSummary": { "emotions": { "heart": 1 } },
  "properties": {
    "mentions": "[]",
    "links": "[]",
    "emotions": [...]
  }
}
```

**Use cases:**
- Resolving truncated search result snippets to full content
- Fetching full content for saved message stubs (from `48:saved`)
- Getting a specific message when you have conversationId + messageId

**Cards:** apps put Adaptive Cards in `properties.cards`, a JSON string with one entry per card (`contentType: "application/vnd.microsoft.card.adaptive"`, `content`, and `name` or `appName`). For a Microsoft Forms invitation, `content` is only a placeholder (`<span itemtype="http://schema.skype.com/InputExtension">`), so the title, the text and the link are only in the card. Link previews (Jira, Confluence, GitHub) also come as cards, and an entry with `sourceType: "APP_INSTALL_TO_CONVERSATION"` only asks to add the app to see the preview. `teams_get_message` and `teams_get_thread` return each card as `cards: [{ app?, title?, text?, links? }]`, with the text of its text blocks and facts and the URLs of its `Action.OpenUrl` actions.


---

### Reply to Thread (Channel)

**Endpoint:** `POST https://teams.microsoft.com/api/chatsvc/{region}/v1/users/ME/conversations/{channelId};messageid={threadRootId}/messages`

**Auth:** Skype Token + Bearer

The `;messageid=` suffix indicates a thread reply. URL-encoded as `%3Bmessageid%3D`.

**URL Pattern Differences:**

| Action | URL Path |
|--------|----------|
| New channel post | `conversations/{channelId}/messages` |
| Reply to thread | `conversations/{channelId};messageid={threadRootId}/messages` |
| Chat message | `conversations/{chatId}/messages` |

**Note:** Chats (1:1, group, meeting) don't use threading. All messages go to the flat conversation.

---

### Edit Message

**Endpoint:** `PUT https://teams.microsoft.com/api/chatsvc/{region}/v1/users/ME/conversations/{conversationId}/messages/{messageId}`

**Auth:** Skype Token + Bearer

**Request:**
```json
{
  "id": "{messageId}",
  "type": "Message",
  "conversationid": "{conversationId}",
  "content": "<p>Updated message content</p>",
  "messagetype": "RichText/Html",
  "contenttype": "text",
  "imdisplayname": "Display Name"
}
```

**Response:** `200 OK` (empty or minimal body)

You can only edit your own messages. Returns `403 Forbidden` for others' messages.

---

### Delete Message

**Endpoint:** `DELETE https://teams.microsoft.com/api/chatsvc/{region}/v1/users/ME/conversations/{conversationId}/messages/{messageId}?behavior=softDelete`

**Auth:** Skype Token + Bearer

**Response:** `200 OK` with `null` body

This is a soft delete. Channel owners/moderators can delete others' messages.

---

### Typing Indicator

**Endpoint:** `POST https://teams.microsoft.com/api/chatsvc/{region}/v1/users/ME/conversations/{conversationId}/messages`

**Request:**
```json
{
  "content": "",
  "contenttype": "Application/Message",
  "messagetype": "Control/Typing"
}
```

---

## Conversation APIs

### Create Group Chat

**Endpoint:** `POST https://teams.microsoft.com/api/chatsvc/{region}/v1/threads`

**Auth:** Skype Token + Bearer

**Request:**
```json
{
  "members": [
    { "id": "8:orgid:user1-guid", "role": "Admin" },
    { "id": "8:orgid:user2-guid", "role": "Admin" },
    { "id": "8:orgid:user3-guid", "role": "Admin" }
  ],
  "properties": {
    "threadType": "chat",
    "topic": "Optional chat name"
  }
}
```

**Response (201):**
```json
{
  "threadResource": {
    "id": "19:5bf2c81dc44b4a60a181bf9170953912@thread.v2",
    "tenantId": "56b731a8-...",
    "type": "Thread",
    "properties": {
      "creator": "8:orgid:user1-guid",
      "threadType": "chat",
      "historydisclosed": "false"
    }
  }
}
```

**Notes:**
- All members get `"role": "Admin"` for group chats
- The `topic` property is optional - sets the chat name
- **Response body may be empty `{}`** - extract conversation ID from `Location` header instead
- Location header format: `https://amer.ng.msg.teams.microsoft.com/v1/threads/19:xxx@thread.v2`
- Use the extracted ID with the messages endpoint to send messages

---

### Get User's Teams & Channels

**Endpoint:** `GET https://teams.microsoft.com/api/csa/{region}/api/v3/teams/users/me?isPrefetch=false&enableMembershipSummary=true`

**Auth:** Skype Token + Bearer (CSA)

**Response:**
```json
{
  "conversationFolders": {
    "folderHierarchyVersion": 1769200822270,
    "conversationFolders": [
      {
        "id": "folder-guid",
        "sortType": "UserDefinedCustomOrder",
        "name": "Folder Name",
        "folderType": "UserCreated",
        "conversationFolderItems": [
          {
            "conversationId": "19:channelId@thread.tacv2",
            "createdTime": 1753172521981
          }
        ]
      }
    ]
  },
  "teams": [
    {
      "id": "19:teamId@thread.tacv2",
      "displayName": "Team Name",
      "description": "Team description",
      "isFavorite": false,
      "teamSiteInformation": {
        "groupId": "team-group-guid"
      },
      "channels": [
        {
          "id": "19:teamId@thread.tacv2",
          "displayName": "General",
          "description": "Channel description",
          "channelType": 0,
          "isGeneral": true,
          "isFavorite": true,
          "groupId": "team-group-guid"
        },
        {
          "id": "19:channelId@thread.tacv2",
          "displayName": "Design",
          "channelType": 0,
          "isGeneral": false,
          "isFavorite": false
        }
      ]
    }
  ]
}
```

**Notes:**
- The team `id` is the General channel's conversation ID.
- The team's group ID (used by the tags API) is in `teamSiteInformation.groupId`. Of the channels, only General carries it as `groupId`.
- `channelType`: 0 = Standard, 1 = Private, 2 = Shared.
- Used by `teams_list_teams` and, filtered by name, by `teams_find_channel`.

---

### Get Conversation Details

**Endpoint:** `GET https://teams.microsoft.com/api/chatsvc/{region}/v1/users/ME/conversations/{conversationId}?view=msnp24Equivalent`

**Auth:** Skype Token + Bearer

**Response:**
```json
{
  "id": "19:abc@thread.tacv2",
  "threadProperties": {
    "threadType": "topic",
    "productThreadType": "TeamsStandardChannel",
    "groupId": "guid",
    "topic": "Channel topic",
    "topicThreadTopic": "Channel Name",
    "spaceThreadTopic": "Team Name",
    "spaceId": "19:teamroot@thread.tacv2"
  },
  "members": [...],
  "lastMessage": {...}
}
```

**Conversation Type Identification:**

| Type | `threadType` | `productThreadType` | Name Source |
|------|--------------|---------------------|-------------|
| Standard Channel | `topic` | `TeamsStandardChannel` | `topicThreadTopic` |
| Team (General/Root) | `space` | `TeamsTeam` | `spaceThreadTopic` |
| Private Channel | `space` | `TeamsPrivateChannel` | `topicThreadTopic` |
| Meeting Chat | `meeting` | `Meeting` | `topic` |
| Group Chat | `chat` | `Chat` | `topic` or members |
| 1:1 Chat | `chat` | `OneToOneChat` | Other participant |

Channels and group chats created long ago have `@thread.skype` IDs, so the ID alone cannot tell them apart. `teams_list_chats` and `teams_get_unread` use `threadType`, and the ID (`@thread.tacv2`, `@thread.v2`, `meeting_`, `@unq.gbl.spaces`) only when it is missing.

---

### Channel Posts

**Endpoint:** `GET https://teams.microsoft.com/api/csa/{region}/api/v1/containers/{containerId}/posts`

**Query Parameters:**
- `threadedPostsOnly=true` - Only top-level posts
- `pageSize=20`
- `teamId={teamId}`
- `includeRcMetadata=true` - Include read/saved metadata

**Response:**
```json
{
  "posts": [
    {
      "containerId": "19:channelId@thread.tacv2",
      "id": "1769189921704",
      "latestMessageTime": "2026-01-23T17:54:43.263Z",
      "message": {
        "messageType": "RichText/Html",
        "content": "<p>Message content</p>",
        "fromFamilyNameInToken": "Smith",
        "fromGivenNameInToken": "John"
      }
    }
  ]
}
```

---

### Favourites (Get/Modify)

**Endpoint:** `POST https://teams.microsoft.com/api/csa/{region}/api/v1/teams/users/me/conversationFolders?supportsAdditionalSystemGeneratedFolders=true`

**Auth:** Skype Token + Bearer (CSA)

Read the folder hierarchy with `GET` on the collection. Deleted folders can still appear with `isDeleted: true`. The MCP excludes these from section listing and lookup.

Create a custom section with `POST` to the collection. Send the current `folderHierarchyVersion`, `folderName`, `sortType: "UserDefinedCustomOrder"`, `isExpanded: true`, and `actions: [{"action":"AddFolder"}]`. The response includes the new folder ID. To move a conversation between editable sections, send one versioned POST with an `AddItem` action for the destination followed by a `RemoveItem` action for the source.

Delete a custom section with `DELETE` on `conversationFolders/{encodedFolderId}`, including the hierarchy version in the JSON body. Deleting a populated section leaves its chats and channels accessible.

**Add to Favorites:**
```json
{
  "actions": [
    {
      "action": "AddItem",
      "folderId": "{tenantId}~{userId}~Favorites",
      "itemId": "{conversationId}"
    }
  ]
}
```

**Remove from Favorites:**
```json
{
  "actions": [
    {
      "action": "RemoveItem",
      "folderId": "{tenantId}~{userId}~Favorites",
      "itemId": "{conversationId}"
    }
  ]
}
```

**Response:**
```json
{
  "folderHierarchyVersion": 1769200822270,
  "conversationFolders": [
    {
      "id": "{tenantId}~{userId}~Favorites",
      "name": "Favorites",
      "folderType": "Favorites",
      "conversationFolderItems": [
        {
          "conversationId": "19:abc@thread.tacv2",
          "createdTime": 1750768187119
        }
      ]
    }
  ]
}
```

---

### Save/Unsave Message (Bookmarks)

**Endpoint:** `PUT https://teams.microsoft.com/api/chatsvc/{region}/v1/users/ME/conversations/{conversationId}/rcmetadata/{rootMessageId}`

**Auth:** Skype Token + Bearer

**Two-ID System:**

The rcmetadata API uses two different message IDs:
- **URL path** (`rootMessageId`): The thread root post ID for channel threaded replies, or the message ID itself for top-level posts
- **Body** (`mid`): The actual message being saved/unsaved

For **1:1 chats, group chats, meetings, and channel top-level posts**: `rootMessageId` = `messageId` (same value)

For **channel threaded replies**: `rootMessageId` = parent post ID ≠ `messageId`

**Save:**
```json
{ "s": 1, "mid": 1769200192761 }
```

**Unsave:**
```json
{ "s": 0, "mid": 1769200192761 }
```

**Response:**
```json
{
  "conversationId": "19:abc@thread.v2",
  "rootMessageId": 1769200192761,
  "rcMetadata": {
    "lu": 1769200800298,
    "s": 1
  }
}
```

---

### Mark as Read

**Endpoint:** `PUT https://teams.microsoft.com/api/chatsvc/{region}/v1/users/ME/conversations/{conversationId}/properties?name=consumptionhorizon`

**Auth:** Skype Token + Bearer

**Request:**
```json
{ "consumptionhorizon": "{lastReadMessageId};{timeOfReading};{clientMessageId}" }
```

`teams_mark_read` sends the message ID in all three places. Teams itself sends a client ID (18 or 19 digits) as the third value, so only the first value can be compared with message IDs.

---

### Get Your Read Position

**Endpoint:** `GET https://teams.microsoft.com/api/chatsvc/{region}/v1/users/ME/conversations/{conversationId}?view=msnp24Equivalent`

**Auth:** Skype Token + Bearer

`properties.consumptionhorizon` has your read position, in the format above. It works for 1:1, group and meeting chats and for channels. It is missing if you never opened the conversation.

---

### Get Read Positions of All Members

**Endpoint:** `GET https://teams.microsoft.com/api/chatsvc/{region}/v1/threads/{threadId}/consumptionhorizons`

**Auth:** Skype Token + Bearer

**Response:**
```json
{
  "id": "19:meeting_abc@thread.v2",
  "version": "1769191217184",
  "consumptionhorizons": []
}
```

Only 1:1 and group chats list their members here. The list is empty for meeting chats, and most channels return 403.

---

### Chat Members and Read Receipts

`teams_get_chat_members` joins two calls, plus a profile lookup for the names:

- `GET /api/chatsvc/{region}/v1/threads/{threadId}?view=msnp24Equivalent` has the `members` with their MRIs.
- `GET /api/chatsvc/{region}/v1/threads/{threadId}/consumptionhorizons` has the read position of each member:

```json
{
  "consumptionhorizons": [
    { "id": "8:orgid:{guid}", "consumptionhorizon": "{lastReadMessageId};{timeOfReading};{clientMessageId}" }
  ]
}
```

Message IDs are arrival times in milliseconds, so a person has read a message when their `lastReadMessageId` is equal or higher.

A member without an entry is unknown, not unread. 1:1 chats and groups of up to 12 people had an entry for almost everyone, a group of 44 only for 5 people, and meeting chats for nobody (an empty list or 403). Bots have no entry. In channels the positions return 403 and most rosters list one person, so the tool refuses them.

---

### 1:1 Chat ID Format

Conversation IDs for 1:1 chats are **predictable** - no API call needed:

```
19:{userId1}_{userId2}@unq.gbl.spaces
```

- User IDs are Azure AD object IDs (GUIDs)
- IDs are **sorted lexicographically** (both participants get the same ID)
- The conversation is created implicitly when the first message is sent

**Example:**
- Your ID: `ab76f827-27e2-4c67-a765-f1a53145fa24`
- Other: `5817f485-f870-46eb-bbc4-de216babac62`
- Since `'5' < 'a'`: `19:5817f485-..._ab76f827-...@unq.gbl.spaces`

---

## Activity & Notifications

Teams provides multiple virtual conversation endpoints for activity data. Each has different content quality:

### Mentions Feed (Recommended for @mentions)

**Endpoint:** `GET https://teams.microsoft.com/api/chatsvc/{region}/v1/users/ME/conversations/48%3Amentions/messages?view=msnp24Equivalent|supportsMessageProperties&pageSize=200&startTime=1`

**Auth:** Skype Token + Bearer

Returns messages where you were @mentioned with **full content**.

**Response:**
```json
{
  "messages": [
    {
      "sequenceId": 221,
      "conversationid": "48:mentions",
      "contenttype": "RichText/Html",
      "messagetype": "RichText/Html",
      "content": "<p>Hey <span itemtype=\"http://schema.skype.com/Mention\">@Rob</span>, can you review this?</p>",
      "from": "8:orgid:ab76f827-27e2-4c67-a765-f1a53145fa24",
      "imdisplayname": "Smith, John",
      "clumpId": "19:154a997776b7479cbc27fc34b3e3688a@thread.tacv2",
      "secondaryReferenceId": "T_19:154a997776b7479cbc27fc34b3e3688a@thread.tacv2_M_1769794973794",
      "id": "1769794976533",
      "originalarrivaltime": "2026-01-30T12:30:00.000Z"
    }
  ]
}
```

---

### Annotations Feed (Messages with Reactions)

**Endpoint:** `GET https://teams.microsoft.com/api/chatsvc/{region}/v1/users/ME/conversations/48%3Aannotations/messages?view=msnp24Equivalent|supportsMessageProperties&pageSize=200&startTime=1`

**Auth:** Skype Token + Bearer

Returns messages that received reactions/annotations with **full content**.

**Response:**
```json
{
  "messages": [
    {
      "sequenceId": 2267,
      "conversationid": "48:annotations",
      "contenttype": "Text",
      "messagetype": "RichText/Html",
      "content": "<p>FYI the deployment is complete</p>",
      "from": "8:orgid:ab76f827-27e2-4c67-a765-f1a53145fa24",
      "imdisplayname": "Macdonald, Rob",
      "clumpId": "19:meeting_abc123@thread.v2",
      "id": "1769797291002",
      "originalarrivaltime": "2026-01-30T13:15:00.000Z"
    }
  ]
}
```

---

### Aggregate Activity Feed

**Endpoint:** `GET https://teams.microsoft.com/api/chatsvc/{region}/v1/users/ME/conversations/48%3Anotifications/messages?view=msnp24Equivalent|supportsMessageProperties&pageSize=50`

**Auth:** Skype Token + Bearer

Returns all activity types combined but with **limited content** (often empty stubs).

**Response:**
```json
{
  "messages": [
    {
      "sequenceId": 4230,
      "conversationid": "48:notifications",
      "contenttype": "text",
      "s2spartnername": "skypespaces",
      "clumpId": "19:QsLXSoyGdLTIChUa-elhfgq_VyIauBGVMBk3-7orc1w1@thread.tacv2",
      "secondaryReferenceId": "T_19:QsLXSoyGdLTIChUa-elhfgq_VyIauBGVMBk3-7orc1w1@thread.tacv2_P_1769200182753_Threads",
      "content": "",
      "from": "8:orgid:ab76f827-27e2-4c67-a765-f1a53145fa24",
      "id": "1769276832046",
      "originalarrivaltime": "2026-01-24T18:47:12.046Z"
    }
  ],
  "syncState": "base64EncodedState..."
}
```

**Content Limitations:**

The `48:notifications` endpoint often returns empty `content` fields. To get actual message content:

1. Extract `clumpId` (the source conversation ID)
2. Extract message ID from `secondaryReferenceId` (format: `T_{convId}_M_{messageId}` or `T_{convId}_P_{postId}_Threads`)
3. Fetch the message from the source conversation using the messages API

**Activity Types (identified via `messagetype` and content patterns):**

| Type | Identification |
|------|----------------|
| @Mention | Content contains `<span itemtype="http://schema.skype.com/Mention">` |
| Reaction | `messagetype` contains reaction identifier |
| Reply | Standard message in a thread context |

**Recommendation:** For rich activity data, prefer `48:mentions` and `48:annotations` which include full message content. Use `48:notifications` when you need a combined view and are willing to make follow-up API calls for content.

Use `syncState` from response for efficient incremental polling.

---

### Thread Annotations (Reactions, Read Status)

**Endpoint:** `GET https://teams.microsoft.com/api/chatsvc/{region}/v1/threads/{threadId}/annotations?messageIds={id1},{id2}`

**Response:**
```json
{
  "annotations": {
    "1769013008614": {
      "annotations": [
        {
          "mri": "8:orgid:user-guid",
          "time": 1769076365,
          "annotationType": "l2ch",
          "annotationGroup": "userMetaData"
        }
      ]
    }
  }
}
```

---

## Reactions & Emoji

### Add Reaction

**Endpoint:** `PUT https://teams.microsoft.com/api/chatsvc/{region}/v1/users/ME/conversations/{conversationId}/messages/{messageId}/properties?name=emotions`

**Auth:** Skype Token + Bearer

**Request:**
```json
{
  "emotions": {
    "key": "like",
    "value": 1769429691997
  }
}
```

### Remove Reaction

**Endpoint:** `DELETE https://teams.microsoft.com/api/chatsvc/{region}/v1/users/ME/conversations/{conversationId}/messages/{messageId}/properties?name=emotions`

**Request:**
```json
{
  "emotions": {
    "key": "like"
  }
}
```

### Emoji Key Format

**Standard emojis:** Just the name (e.g., `like`, `heart`, `laugh`)

**Custom/org emojis:** `{name};{storage-id}` (e.g., `octi-search;0-wus-d10-66fac2a3b0cda332435c21a14485efe7`)

**Quick Reaction Keys:**

| Emoji | Key |
|-------|-----|
| 👍 | `like` |
| ❤️ | `heart` |
| 😂 | `laugh` |
| 😮 | `surprised` |
| 😢 | `sad` |
| 😠 | `angry` |

**Other Common Keys:**

| Category | Keys |
|----------|------|
| Expressions | `smile`, `wink`, `cry`, `cwl`, `rofl`, `blush`, `speechless`, `wonder`, `sleepy`, `yawn`, `eyeroll`, `worry`, `puke`, `giggle` |
| Affection | `kiss`, `inlove`, `hug`, `lips` |
| Actions | `facepalm`, `sweat`, `dance`, `bow`, `headbang`, `wasntme`, `hungover`, `shivering` |
| Animals | `penguin`, `cat`, `monkey`, `polarbear`, `elephant` |
| Objects | `flower`, `sun`, `star`, `xmastree`, `cake`, `gift`, `cash`, `champagne` |

---

### Custom Emoji Metadata

**Endpoint:** `GET https://teams.microsoft.com/api/csa/{region}/api/v1/customemoji/metadata`

**Response:**
```json
{
  "categories": [
    {
      "id": "customEmoji",
      "title": "Custom Emoji",
      "emoticons": [
        {
          "id": "angrysteam;0-wus-d4-2137e02e9efa1e425eeab4373bbe8827",
          "documentId": "0-wus-d4-2137e02e9efa1e425eeab4373bbe8827",
          "shortcuts": ["angrysteam"],
          "description": "angrysteam"
        }
      ]
    }
  ]
}
```

**Image URL pattern:** `https://statics.teams.cdn.office.net/evergreen-assets/personal-expressions/v2/assets/emoticons/{emoji-id}/default/20_f.png`

---

## Calendar & Scheduling

### Meeting Details and Changes (Microsoft Graph)

The calendar view below has no attendees (`$select=attendees` returns 400). Graph has them, and the `objectId` of the calendar view is the Graph event `id`. Both calls use the same on-demand Graph token as file downloads.

**One event** (`teams_get_meeting`):

```
GET https://graph.microsoft.com/v1.0/me/events/{eventId}?$select=subject,start,end,attendees,recurrence,seriesMasterId,body,...
Prefer: outlook.body-content-type="text"
```

**Changes since a date** (`teams_get_calendar_changes`):

```
GET https://graph.microsoft.com/v1.0/me/events?$filter=lastModifiedDateTime ge 2026-12-18T09:00:00.000Z&$orderby=lastModifiedDateTime desc&$top=50
```

- `/me/events` returns single events and series masters, not occurrences. When one occurrence changes, the `lastModifiedDateTime` of its series changes too, so the series is in the result.
- The same `$filter` on `/me/calendarView` returns nothing, with status 200.
- Deleted events are not returned.
- `attendees[].status` comes from your copy of the event and can miss answers. In a check of 58 meetings, 9 had `none` for the signed-in user, who had accepted. `responseStatus` was right in all of them.
- `recurrence.pattern` always has all fields. The ones that its `type` does not use are `0`, `[]` or `first`. With `range.type` `noEnd`, `endDate` is `0001-01-01`.
- Times are in UTC. An all-day event comes as `00:00:00` UTC of its date, so use only the date.

---

### Get Meetings (Calendar View)

**Endpoint:** `GET https://teams.microsoft.com/api/mt/part/{region}-{partition}/v2.1/me/calendars/calendarView`

**Auth:** Skype Token + Skype Spaces Bearer Token

This is the primary endpoint for fetching upcoming and recent meetings. Supports OData-style query parameters.

**Region Partitioning:**

The `mt/part` endpoints use partitioned regions (e.g., `amer-02`, `emea-01`). The partition is tenant-specific and assigned when the tenant is provisioned.

**Finding the Correct Partition:**

Teams stores the user's region/partition in localStorage under a key containing `DISCOVER-REGION-GTM`. This contains a `middleTier` URL like:
```
https://teams.microsoft.com/api/mt/part/amer-02
```

Extract the region-partition from this URL to use the correct endpoint without guessing.

**Authentication:**

This endpoint requires a specific token combination:
- `Authentication: skypetoken={skypetoken_asm}` (from cookies)
- `Authorization: Bearer {spacesToken}` (from MSAL localStorage)

The Bearer token must have scope `https://api.spaces.skype.com/Authorization.ReadWrite`. Other tokens (authtoken cookie, CSA token, Substrate token) will return 401 Unauthorized.

**Finding the Spaces Token:**

Look in MSAL localStorage for an accesstoken entry where `target` includes `api.spaces.skype.com`. Extract the `secret` field as the Bearer token.

**Query Parameters:**

| Parameter | Description | Example |
|-----------|-------------|---------|
| `startDate` | Start of date range (ISO 8601) | `2026-02-01T00:00:00.000Z` |
| `endDate` | End of date range (ISO 8601) | `2026-02-11T00:00:00.000Z` |
| `$top` | Max results to return | `100` |
| `$skip` | Pagination offset | `0` |
| `$count` | Include `count`, the number of items in this page (not the total of the range) | `true` |
| `$orderby` | Sort order | `startTime asc` or `endTime desc` |
| `$filter` | Filter criteria | See below |
| `$select` | Fields to return | See below |

**Common Filters:**

```
isAppointment eq false and isAllDayEvent eq false and isCancelled eq false
```

Without `isAllDayEvent eq false`, the response also has all-day events (`isAllDayEvent: true`). They come as midnight UTC of their date (`2026-12-25T00:00:00+00:00` to `2026-12-26T00:00:00+00:00`), so use only the date: in the Americas that time is the day before.

**Recommended Select Fields:**

```
cleanGlobalObjectId,endTime,eventTimeZone,eventType,hasAttachments,iCalUid,
isAllDayEvent,isAppointment,isCancelled,isOnlineMeeting,isOrganizer,isPrivate,
lastModifiedTime,location,myResponseType,objectId,organizerAddress,organizerName,
schedulingServiceUpdateUrl,showAs,skypeTeamsData,skypeTeamsMeetingUrl,startTime,subject
```

**Example: Upcoming Meetings (next 10 days)**

```
GET /api/mt/part/amer-02/v2.1/me/calendars/calendarView
  ?startDate=2026-02-01T00:00:00.000Z
  &endDate=2026-02-11T00:00:00.000Z
  &$top=100&$count=true&$skip=0
  &$orderby=startTime asc
  &$filter=isAppointment eq false and isAllDayEvent eq false and isCancelled eq false
  &$select=...
```

**Example: Recent Meetings (past 5 days)**

```
GET /api/mt/part/amer-02/v2.1/me/calendars/calendarView
  ?startDate=2026-01-27T23:59:59.999Z
  &endDate=2026-02-01T23:59:59.999Z
  &$top=500&$count=true&$skip=0
  &$orderby=endTime desc
  &$filter=isAppointment eq false and isAllDayEvent eq false and isCancelled eq false
  &$select=...
```

**Response:**

```json
{
  "count": 15,
  "value": [
    {
      "objectId": "AQMkAGU5NDVj...",
      "startTime": "2026-01-30T13:30:00+00:00",
      "endTime": "2026-01-30T14:30:00+00:00",
      "lastModifiedTime": "2026-01-30T13:31:46+00:00",
      "eventTimeZone": "IndianSt",
      "eventType": "Single",
      "subject": "Weekly Standup",
      "location": "Conference Room A",
      "organizerName": "Smith, John",
      "organizerAddress": "john.smith@company.com",
      "isOnlineMeeting": true,
      "skypeTeamsMeetingUrl": "https://teams.microsoft.com/l/meetup-join/...",
      "myResponseType": "Accepted",
      "isOrganizer": false,
      "isCancelled": false,
      "isPrivate": false,
      "showAs": "Busy"
    }
  ]
}
```

**Key Response Fields:**

| Field | Description |
|-------|-------------|
| `subject` | Meeting title |
| `startTime`, `endTime` | Meeting times (ISO 8601 with timezone) |
| `organizerName`, `organizerAddress` | Who created the meeting |
| `skypeTeamsMeetingUrl` | Teams join link (if online meeting) |
| `isOnlineMeeting` | Whether it's a Teams meeting |
| `location` | Location text or room name |
| `myResponseType` | Your RSVP: `None`, `Accepted`, `Tentative`, `Declined` |
| `showAs` | Calendar status: `Free`, `Busy`, `Tentative`, `OutOfOffice` |
| `eventType` | `Single`, `Occurrence`, `Exception`, `SeriesMaster` |
| `skypeTeamsData` | Contains meeting thread ID for fetching chat messages |

**Alternative Endpoint (simpler, less filtering):**

```
GET /api/mt/part/{region}/v2.0/me/calendars/default/calendarView
  ?StartDate=2026-02-01T00:00:00.000Z
  &EndDate=2026-02-07T00:00:00.000Z
  &shouldDecryptData=true
```

---

### Free/Busy and Automatic Replies (Microsoft Graph)

`teams_get_availability` makes these two calls at the same time, with the same on-demand Graph token as file downloads. Both are `POST` but only read.

```
POST https://graph.microsoft.com/v1.0/me/calendar/getSchedule
```
```json
{
  "schedules": ["ana@contoso.com"],
  "startTime": { "dateTime": "2026-12-21T14:00:00", "timeZone": "UTC" },
  "endTime": { "dateTime": "2026-12-21T15:00:00", "timeZone": "UTC" },
  "availabilityViewInterval": 5
}
```

Each item of `value` has `scheduleId` (the address as sent), `availabilityView`, `scheduleItems` and `workingHours` (with the person's own time zone), or an `error`.

- `availabilityView` has one digit per interval: `0` free, `1` tentative, `2` busy, `3` out of office, `4` working elsewhere, `5` no data (not in the Graph docs). When events overlap, out of office wins, then busy, then tentative.
- `scheduleItems` is empty and `workingHours` is missing for people who share only merged free/busy, even when the view says that they are out of office. This is why the tool reads the view.
- The range can be up to 62 days (`ErrorTimeIntervalTooBig`), and the interval from 5 to 1440 minutes.
- An address outside the organisation returns `5016` (`Proxy web request failed.`), and text that is not an address returns `5035`. The other people in the request still work.

```
POST https://graph.microsoft.com/v1.0/me/getMailTips
```
```json
{ "EmailAddresses": ["ana@contoso.com"], "MailTipsOptions": "automaticReplies" }
```

`automaticReplies` is `{}` when no automatic reply is on. Otherwise `message` has the text, which can be HTML.

---

### Schedule / Availability

**Endpoint:** `POST https://nam.loki.delve.office.com/api/v1/schedule?smtp={email}&personaType=User`

**Response:**
```json
{
  "nextAvailability": {
    "utcDateTime": "0001-01-01T00:00:00",
    "currentStatus": "Free",
    "nextStatus": "Free"
  },
  "workingHoursCalendar": {
    "daysOfWeek": ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday"],
    "startTime": "08:00:00",
    "endTime": "17:00:00",
    "timeZone": { "name": "Greenwich Mean Time" }
  }
}
```

---

### Out of Office Status

**Endpoint:** `POST https://nam.loki.delve.office.com/api/v1/oofstatus?smtp={email}&personaType=User`

**Response:**
```json
{
  "outOfOfficeState": "Disabled",
  "externalAudience": "Unknown",
  "emailAddress": "USER@COMPANY.COM"
}
```

---

### Answer a Meeting Invite (Graph)

**Endpoint:** `POST https://graph.microsoft.com/v1.0/me/events/{eventId}/{accept|tentativelyAccept|decline}`

**Auth:** Bearer (Graph token, `Calendars.ReadWrite`)

**Request:**
```json
{ "comment": "Optional note to the organizer", "sendResponse": true }
```

**Response:** `202 Accepted` with an empty body.

**Notes:**
- The `objectId` from the calendar view above (the `id` in `teams_get_meetings`) is the Graph event `id`, so no lookup is needed.
- For a recurring meeting that id is one occurrence. To answer the whole series, read `GET /me/events/{eventId}?$select=seriesMasterId` and answer the series master.
- `sendResponse: false` updates your own calendar without telling the organizer.

---

### Meeting Tabs

**Endpoint:** `GET https://teams.microsoft.com/api/mt/part/{region}/beta/chats/{meetingThreadId}/tabs`

**Response:**
```json
{
  "value": [
    {
      "id": "uuid",
      "name": "Polls",
      "appId": "uuid",
      "configuration": {
        "entityId": "TeamsMeetingPollPage",
        "contentUrl": "https://forms.office.com/..."
      }
    }
  ]
}
```

---

## Transcripts

### Meeting Transcript via WorkingSetFiles

**Endpoint:** `GET https://substrate.office.com/api/beta/me/WorkingSetFiles/`

**Auth:** Bearer (Substrate) — same token as Search

**Critical Header:**
```
Prefer: substrate.flexibleschema,outlook.data-source="Substrate",exchange.behavior="SubstrateFiles"
```

Without this `Prefer` header, the API returns `400 Resource not found for the segment 'WorkingSetFiles'`.

**How It Works:**

The Teams web app stores meeting recordings on SharePoint/OneDrive. The Substrate WorkingSetFiles API indexes these files with meeting metadata, including the **full transcript JSON** embedded in `ItemProperties.Default.TranscriptJson`.

This means the transcript can be retrieved in a **single API call** using the existing Substrate search token — no Graph API permissions or Azure App registration required.

**Query Parameters:**

| Parameter | Description | Example |
|-----------|-------------|--------|
| `$filter` | Filter by meeting thread ID and optional date range | See below |
| `$orderby` | Sort order | `FileCreatedTime desc` |
| `$select` | Fields to return | See below |

**Filter by Meeting Thread ID:**
```
$filter=ItemProperties/Default/MeetingThreadId eq '19:meeting_xxx@thread.v2'
  AND FileCreatedTime gt 2026-02-09T00:00:00.000Z
  AND FileCreatedTime lt 2026-02-11T00:00:00.000Z
```

**Alternative Filter (by ICalUId):**
```
$filter=ItemProperties/Default/MeetingICalUId eq '040000008200E00074C5B7101A82E008...'
```

**Recommended Select Fields:**
```
SharePointItem,Visualization,
ItemProperties/Default/MeetingCallId,
ItemProperties/Default/DriveId,
ItemProperties/Default/RecordingStartDateTime,
ItemProperties/Default/RecordingEndDateTime,
ItemProperties/Default/TranscriptJson,
ItemProperties/Default/DocumentLink
```

**Full Example URL:**
```
GET https://substrate.office.com/api/beta/me/WorkingSetFiles/
  ?$filter=ItemProperties/Default/MeetingThreadId eq '19:meeting_abc@thread.v2'
    AND FileCreatedTime gt 2026-02-09T00:00:00.000Z
    AND FileCreatedTime lt 2026-02-11T00:00:00.000Z
  &$orderby=FileCreatedTime desc
  &$select=SharePointItem,Visualization,ItemProperties/Default/TranscriptJson,...
```

**Response:**
```json
{
  "value": [
    {
      "SharePointItem": {
        "SitePath": "https://tenant-my.sharepoint.com/personal/user_company_com",
        "SiteId": "62a4d642-7d66-4def-bc88-68f1be573afb",
        "UniqueId": "534d9639-9296-4662-bb7e-76cd9f957e55",
        "FileUrl": "https://...Recordings/Meeting-Recording.mp4",
        "MediaDuration": 3134
      },
      "Visualization": {
        "Title": "Weekly Standup",
        "Type": "Video",
        "StaticTeaser": "50d6a4c6-...\r\nSmith, John: Hello everyone...."
      },
      "ItemProperties": {
        "Default": {
          "MeetingCallId": "d10867a1-17f2-4024-880e-1876e23f83a6",
          "DriveId": "b!QtakaGZ97028iGjRvlc6-...",
          "RecordingStartDateTime": "2026-02-10T17:00:26Z",
          "RecordingEndDateTime": "2026-02-10T17:52:40Z",
          "TranscriptJson": "{\"$schema\":\"http://stream.office.com/schemas/transcript.json\",...}",
          "DocumentLink": "https://...Recordings/Meeting-Recording.mp4"
        }
      }
    }
  ]
}
```

**TranscriptJson Format:**

The `TranscriptJson` field is a JSON string containing the full transcript:

```json
{
  "$schema": "http://stream.office.com/schemas/transcript.json",
  "version": "1.0.0",
  "type": "Transcript",
  "entries": [
    {
      "id": "45de8890-da20-4a5f-8a9d-5d4d831402c2/8",
      "text": "Hello everyone.",
      "speakerId": "b71f4d0f-ed13-4f3e-abdf-037e146be579@56b731a8-...",
      "speakerDisplayName": "Smith, John",
      "confidence": 0.54141116,
      "startOffset": "00:00:22.2871418",
      "endOffset": "00:00:23.1671418",
      "hasBeenEdited": false,
      "spokenLanguageTag": "en-gb"
    }
  ]
}
```

**Transcript Entry Fields:**

| Field | Description |
|-------|-------------|
| `text` | Spoken text content |
| `speakerDisplayName` | Speaker's display name |
| `speakerId` | Speaker's MRI (objectId@tenantId) |
| `startOffset` | Start time (HH:MM:SS.mmmmmmm) |
| `endOffset` | End time (HH:MM:SS.mmmmmmm) |
| `confidence` | Speech recognition confidence (0-1) |
| `spokenLanguageTag` | Language (e.g., `en-gb`, `en-us`) |
| `hasBeenEdited` | Whether the entry was manually edited |

**Notes:**
- The transcript is the **full content** — not paginated or progressive
- Only meetings with recording/transcription enabled will have entries
- The recording must be stored on SharePoint/OneDrive (standard for Teams)
- `Visualization.StaticTeaser` contains a short preview of the transcript
- The SharePoint `media/transcripts` endpoint is also available for streaming the transcript separately (used by the Teams web player), but the WorkingSetFiles approach is simpler as it returns everything in one call

---

## Files & Attachments

### Files Shared in Conversation

**Endpoint:** `GET https://substrate.office.com/AllFiles/api/users('OID:{userId}@{tenantId}')/AllShared?ThreadId={conversationId}&ItemTypes=File&ItemTypes=Link&PageSize=25`

**Response:**
```json
{
  "Items": [
    {
      "ItemType": "File",
      "FileData": {
        "FileName": "Meeting Recording.mp4",
        "FileExtension": "mp4",
        "FileUrl": "https://contoso-my.sharepoint.com/personal/john_contoso_com/Documents/Microsoft Teams Chat Files/Meeting Recording.mp4",
        "WebUrl": "https://contoso-my.sharepoint.com/:v:/g/personal/john_contoso_com/EaBc..."
      },
      "SharedByDisplayName": "Smith, John",
      "SharedBySmtp": "john.smith@company.com"
    },
    {
      "ItemType": "Link",
      "WeblinkData": {
        "WebUrl": "https://jira.company.com/...",
        "Title": "JIRA Ticket"
      }
    }
  ]
}
```

For a file uploaded in a chat, `FileUrl` is the file path and `WebUrl` is the sharing link (the same as `fileInfo.shareUrl` in the message's `properties.files`). `teams_get_shared_files` returns them as `webUrl` and `shareUrl`.

### Downloading a File (Microsoft Graph)

One flow serves both shared files and assignment attachments, as the Assignments web client does. The Graph token is only ever sent to `graph.microsoft.com`.

1. **Resolve to a drive item.**
   - A Graph drive-item URL (`https://graph.microsoft.com/v1.0/drives/{driveId}/items/{itemId}`, an assignment `fileUrl`) is used as-is.
   - A SharePoint/OneDrive web URL (a shared file's `webUrl`) goes through the shares API: `https://graph.microsoft.com/v1.0/shares/u!{base64url(webUrl)}/driveItem`. Verified live for OneDrive chat uploads (`-my.sharepoint.com/personal/…`), team-site file paths (`/sites/…`), `/_layouts/15/Doc.aspx` viewer links, and sharing links (`/:v:/g/personal/…`).
   - Send `Prefer: redeemSharingLink` with it, as the Teams client does when it opens or previews a chat file. For a sharing link this is the same as opening it in the browser. A recipient of a chat file may only have access through the sharing link until then: the file path can fail with `403 sharesAccessDenied` while the sharing link works.
2. **Get the download link.**
   ```
   GET {driveItemUrl}?$select=name,size,file,currentUserRole,content.downloadUrl
   Authorization: Bearer {graphToken}
   ```
3. **Download.** `@microsoft.graph.downloadUrl` is a short-lived, pre-authenticated SharePoint link (`/_layouts/15/download.aspx?…&tempauth=…`). Fetch it with **no** Authorization header. `currentUserRole.blocksDownload` is `true` when the owner has blocked downloads. `GET {driveItemUrl}/content` also works (302 to the same link).

**Token:** the Teams client (`5e3ce6c0-…`) holds Graph `Files.ReadWrite.All`/`Sites.ReadWrite.All`. Teams web caches it (audience `https://graph.microsoft.com` or `00000003-0000-0000-c000-000000000000`), and the refresh-token grant with scope `https://graph.microsoft.com/.default offline_access` renews it. It is optional: fetched on demand and never allowed to trigger re-login.

### Downloading a Pasted Picture (Teams Media Service)

A picture pasted in a message is not a SharePoint file. The message `content` has an `<img>` with `itemtype="http://schema.skype.com/AMSImage"`, whose `src` points at the Teams media service:

```
GET https://{region}-api.asm.skype.com/v1/objects/{objectId}/views/{view}
Authorization: skype_token {skypeToken}
```

| View | What it returns |
|------|-----------------|
| `imgo` | The one in the message: a JPEG, scaled down to fit 800 pixels |
| `imgpsh_fullsize` | The picture in its original size |

Custom emoji use the same service on `{region}.asyncgw.teams.microsoft.com`, sometimes with the tenant ID before `objects`. The answer is 401 for a bad token and 404 for an unknown object.

---

## Assignments (EDU)

The API behind the Teams **Assignments** tab, available only on education tenants. It is not Microsoft Graph, although the data model mirrors Graph's `education` types.

**Base URL:** `https://assignments.edu.cloud.microsoft/api/v1.0` (hardcoded; no session config source found yet)

**Headers:**
```
Authorization: Bearer {assignmentsToken}
MS-Int-AppID: assignments-ui
Accept: application/json
```

### Token (optional, on demand)

The Teams web client (`5e3ce6c0-…`) can mint the token directly with the normal refresh-token grant, scope `8f348934-64be-4bb2-bc16-c54c96789f43/.default offline_access`. Because most tenants don't have Assignments, the server treats it as optional:

- The token is requested only when an Assignments tool runs, with a single HTTP exchange. Its own failures never launch a browser or refresh the core Teams tokens. Only an expired refresh token (`AADSTS700084`, `700082`, `70043`), which the core tokens share, renews the core session first and then tries once more.
- Assignments auth failures never surface as `AUTH_REQUIRED`/`AUTH_EXPIRED`, so they can't trigger the server's auto-login or disturb the main Teams session.
- These Azure AD errors are treated as a definitive refusal (`ACCESS_DENIED`) and remembered for 30 minutes, or until `teams_login`: `AADSTS50105` (user not assigned), `53003` (Conditional Access block), `65001`/`65004` (consent), `90094` (admin consent required), `500011` (resource not in tenant), `650057` (invalid resource), `700016` (app not found).
- A 401 from the API discards the token and returns a retryable error; the next call requests a fresh one.

### List My Work

**Endpoint:** `GET /edu/me/work?$filter={filter}&$top={n}&$orderby={order}&$expand=submissions($expand=outcomes)`

| Slice | `$filter` | `$orderby` |
|-------|-----------|------------|
| active | `status eq microsoft.education.assignments.api.educationAssignmentStatus'assigned' and isCompleted eq false` | `dueDateTime asc,id asc` |
| completed | `isCompleted eq true` | `dueDateTime desc,id asc` |
| all | (none) | `dueDateTime desc,id asc` |

Returns `{ value: [assignment…], "@odata.nextLink"? }`. Each assignment includes the caller's own submission with its grade outcomes.

`id` is not a sortable property (HTTP 400, error `20143`); sortable properties are `dueDateTime`, `status`, `createdDateTime`, `displayName`, `assignDateTime`, `assignedDateTime`, `lastModifiedDateTime`, `classworkModuleId` and `closeDateTime`.

**Paging:** follow `@odata.nextLink` (an opaque `$skiptoken`) when present. `$top` is applied before the status filter, so filtered pages can be short or empty while more follow. Some responses omit it even when the page is full; the server then offers a `$skip` offset link. If following that link returns the same page again, the service ignored `$skip`, and the server returns an error instead of looping.

### Get Assignment

**Endpoints (requested in parallel):**
- `GET /edu/classes/{classId}/assignments/{assignmentId}`
- `GET /edu/classes/{classId}/assignments/{assignmentId}/submissions?$expand=outcomes` (a student sees only their own)

Grades need the second call: expanding `submissions($expand=outcomes)` on the assignment itself returns the submission with an empty `outcomes` array. An unknown class or assignment ID returns 403 rather than 404.

### Attachments

Teacher attachments come from `GET /edu/classes/{classId}/assignments/{assignmentId}?$expand=resources`; the student's own files from the submissions call with `$expand=outcomes,resources,submittedResources`. Each entry wraps a `resource`:

| `@odata.type` (suffix) | Useful fields |
|------------------------|---------------|
| `educationWordResource`, `educationPowerPointResource`, `educationExcelResource`, `educationFileResource` | `displayName`, `fileUrl` (a Graph drive-item URL) |
| `educationFormResource` | `displayName`, `viewUrl` (`forms.office.com`), `formId`; no file |
| `educationLinkResource` | `displayName`, `link` |

Word, PowerPoint, File and Form resources are verified live; Excel and Link follow the Graph education schema and have not yet been seen in a capture.

On assignment resources, `distributeForStudentWork: true` means each student gets a personal copy, which appears in their submission's `resources`. `submittedResources` holds the files as last turned in.

Download attachments with the Graph flow in [Downloading a File](#downloading-a-file-microsoft-graph).

### Submission Actions

| Action | Method | Path | Verified |
|--------|--------|------|----------|
| Mark viewed | `PATCH` | `/edu/classes/{classId}/assignments/{assignmentId}/submissions/{submissionId}/view` | Captured web session |
| Turn in | `POST` | `…/submissions/{submissionId}/submit` | Live (education tenant) |
| Undo turn-in | `POST` | `…/submissions/{submissionId}/unsubmit` | Live (education tenant) |

Neither takes a request body. Undo turn-in moves the submission to `working`, clears `submittedResources` and keeps the student's working files; turning in again copies them back and sets a new `submittedDateTime`. Submit and unsubmit are never replayed by HTTP retries. Success is reported only after a follow-up `GET …/submissions/{submissionId}` shows the expected status (`submitted` or `working`).

---

## Common Gotchas

1. **Date operators** - Only explicit dates work (`sent:2026-01-20`) or `sent:today`. Named shortcuts like `sent:lastweek` and `sent:thisweek` return 0 results.

2. **`@me` doesn't exist** - `from:me`, `to:me`, and `mentions:me` don't work. Get your email/name first, then search with those values.

3. **Thread replies require `;messageid=`** - The URL suffix is required for channel thread replies. Chats don't have threading.

4. **Token expiry** - MSAL tokens last ~1 hour. They only refresh when an API call requires them, not on page load.

5. **CSA vs chatsvc auth** - CSA needs the CSA Bearer token; chatsvc uses the skypetoken cookie.

6. **Search won't find all thread replies** - It's full-text search. A reply that doesn't contain your search terms won't appear. Use `teams_get_thread` for full context.

7. **User ID formats vary** - APIs return IDs as raw GUIDs, MRIs (`8:orgid:...`), with tenant suffixes (`...@tenantId`), or base64-encoded. Handle all formats.

8. **Message deep links** - Format: `https://teams.microsoft.com/l/message/{threadId}/{messageTimestamp}`. Use the thread ID, not the channel ID, for threaded messages.

9. **Activity feed content is often empty** - The `48:notifications` endpoint returns stub records with empty `content` fields for many activity types. Use `48:mentions` for @mentions and `48:annotations` for reactions to get full message content.

10. **Sender names not always included** - Activity items may only include the MRI (`8:orgid:...`) without `imdisplayname`. Use the `fetchShortProfile` API to batch-resolve MRIs to display names.
