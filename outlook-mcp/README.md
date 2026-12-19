# Outlook MCP server

An [MCP](https://modelcontextprotocol.io) server that connects Claude to Outlook through Microsoft Graph: read, search, draft, organize and send mail; read and manage the calendar; and look up contacts.

It's set up first for a **personal Microsoft account** (Outlook.com, Hotmail, Live, MSN). Work and school (Microsoft 365) accounts work too; see [Work or school accounts](#work-or-school-accounts).

It runs on your computer and talks to Microsoft directly. Your sign-in is stored in a file only your user account can read, and nothing passes through any other service.

## What Claude can do

| Area     | Tools |
|----------|-------|
| Account  | `get_profile` (who's signed in, current date and time), `sign_in` |
| Mail     | `list_mail_folders`, `list_messages` (filters: unread, sender, dates, flagged, attachments, importance), `search_messages`, `get_message`, `get_thread`, `get_attachment` |
| Drafts and organizing | `create_draft`, `draft_reply` (reply, reply all, forward), `update_draft`, `update_messages` (read/unread, flag, importance, categories), `move_messages`, `delete_messages` (to Deleted Items) |
| Sending  | `send_mail`, `send_draft`, `reply_to_message`, `forward_message` |
| Calendar | `list_calendars`, `list_events`, `get_event`, `get_free_busy` (work accounts only), `create_event`, `update_event`, `respond_to_event`, `delete_event` |
| People   | `find_people`, `list_contacts` |

Which of these Claude gets depends on the [access mode](#access-modes).

## Setup

You need Node.js 20 or later and about 10 minutes. Microsoft requires every app that reads your mail to be registered, so step 1 creates a small app registration that only you use. It's free.

### 1. Register an app in Microsoft Entra ID

**1.0 Get a directory (personal accounts only).** Microsoft no longer lets personal accounts create app registrations outside a directory. If you don't have one, sign up for a free Azure account at <https://azure.microsoft.com/free> with your Outlook.com address; this creates a directory for you. You won't be charged for an app registration.

**1.1 Create the registration.** Go to <https://entra.microsoft.com> → **App registrations** → **New registration**:

- **Name:** anything, e.g. `Claude Outlook`.
- **Supported account types:** pick by the account you'll connect:

  | Account | Choose | Then set `OUTLOOK_TENANT_ID` to |
  |---|---|---|
  | Personal (Outlook.com, Hotmail, Live) | **Personal Microsoft accounts only** | `consumers` |
  | Personal and work accounts | **Any Entra ID tenant + personal Microsoft accounts** | `common` |
  | Work or school, your organization only | **This organizational directory only** | your Directory (tenant) ID |

- **Redirect URI:** leave empty for now.

Click **Register**, then copy the **Application (client) ID** from the Overview page.

**1.2 Allow sign-in from a terminal.** In the registration, go to **Authentication** → **Advanced settings** → set **Allow public client flows** to **Yes** → **Save**. (Optional: to use `login --browser`, also **Add a platform** → **Mobile and desktop applications** → tick `http://localhost`.)

**1.3 Add permissions.** Go to **API permissions** → **Add a permission** → **Microsoft Graph** → **Delegated permissions**, and add the ones for the access mode you'll use:

| Mode  | Permissions |
|-------|-------------|
| `read`  | `User.Read`, `Mail.Read`, `Calendars.Read`, `Contacts.Read`, `People.Read` |
| `draft` | `User.Read`, `Mail.ReadWrite`, `Calendars.Read`, `Contacts.Read`, `People.Read` |
| `full`  | `User.Read`, `Mail.ReadWrite`, `Mail.Send`, `Calendars.ReadWrite`, `Contacts.Read`, `People.Read` |

`offline_access` (to stay signed in) is requested automatically. You'll approve these yourself the first time you sign in; personal accounts don't need an admin.

No client secret or certificate is needed.

### 2. Build the server

```sh
cd outlook-mcp
npm install      # also builds to dist/
```

### 3. Add it to Claude

**Claude Desktop:** edit `claude_desktop_config.json` (Settings → Developer → Edit Config):

```json
{
  "mcpServers": {
    "outlook": {
      "command": "node",
      "args": ["/absolute/path/to/outlook-mcp/dist/index.js"],
      "env": {
        "OUTLOOK_CLIENT_ID": "your-application-client-id",
        "OUTLOOK_TENANT_ID": "consumers",
        "OUTLOOK_ACCESS": "draft",
        "OUTLOOK_TIMEZONE": "America/Chicago"
      }
    }
  }
}
```

Restart Claude Desktop afterwards.

**Claude Code:**

```sh
claude mcp add --scope user outlook \
  --env OUTLOOK_CLIENT_ID=your-application-client-id \
  --env OUTLOOK_TENANT_ID=consumers \
  -- node /absolute/path/to/outlook-mcp/dist/index.js
```

### 4. Sign in

Either sign in from a terminal before you start:

```sh
OUTLOOK_CLIENT_ID=... OUTLOOK_TENANT_ID=consumers node dist/index.js login
```

or just ask Claude to do something with your mail. The first time, Claude will show you a link (for personal accounts, <https://www.microsoft.com/link>) and a code. Open the link, enter the code, sign in with your Microsoft account and approve the permissions, then ask Claude to try again.

You stay signed in: the server refreshes its access in the background. Run `node dist/index.js logout` to forget the sign-in, and `node dist/index.js status` to see who is signed in.

## Personal accounts

With `OUTLOOK_TENANT_ID=consumers` the server adapts to what Microsoft Graph supports for personal accounts:

- `get_free_busy` isn't offered: Graph can't look up other people's availability for personal accounts. `list_events` still shows your own calendar.
- `create_event` with `onlineMeeting: true` asks Outlook for a meeting link, but personal accounts often don't get one through the API. When that happens the result says so, and Claude can put a link in the location or description instead.
- `find_people` searches the people you email most, then your Outlook contacts.

If you set `OUTLOOK_TENANT_ID=common` instead, everything works the same except `get_free_busy` is offered and will fail for a personal account.

## Work or school accounts

Use the "This organizational directory only" or "Any Entra ID tenant" account type in step 1.1 and set `OUTLOOK_TENANT_ID` to your tenant ID, `organizations` or `common`. Your organization may require an administrator to approve the permissions, or may block the device-code sign-in; in that case use `login --browser`.

## Access modes

Set `OUTLOOK_ACCESS` to choose how much Claude may do. Tools outside the mode aren't registered at all, and only the permissions the mode needs are requested.

| Mode | Claude can |
|------|-----------|
| `read` | Read and search mail, calendar and contacts. Nothing is changed. |
| `draft` | Also create and edit drafts, mark read, flag, categorize, move, and delete to Deleted Items. Nothing is ever sent, and the calendar stays read-only. |
| `full` (default) | Also send mail, reply, forward, and create, change, accept, decline and cancel calendar events. |

`draft` is a good place to start: Claude prepares replies and you send them from Outlook.

If you change the mode, sign in again (`login`) so the new permissions are granted.

## Configuration

| Variable | Default | Meaning |
|----------|---------|---------|
| `OUTLOOK_CLIENT_ID` | (required) | Application (client) ID from step 1 |
| `OUTLOOK_TENANT_ID` | `common` | `consumers` for personal accounts; `organizations`, `common`, or a tenant ID |
| `OUTLOOK_ACCESS` | `full` | `read`, `draft` or `full` |
| `OUTLOOK_TIMEZONE` | system time zone | IANA zone used to read and show times, e.g. `Europe/London` |
| `OUTLOOK_TOKEN_CACHE` | `~/.outlook-mcp/token-cache.json` | Where the sign-in is saved |
| `OUTLOOK_DOWNLOAD_DIR` | `~/Downloads/outlook-mcp` | Where `get_attachment` saves files when asked to |
| `OUTLOOK_MAX_BODY_CHARS` | `20000` | Longest message body returned before truncating |
| `OUTLOOK_MAX_ATTACHMENT_BYTES` | `5242880` (5 MB) | Largest attachment returned inline |
| `OUTLOOK_ACCESS_TOKEN` | | Use this bearer token instead of signing in (for quick tests; expires after about an hour) |

## Security

- Your sign-in is saved to `OUTLOOK_TOKEN_CACHE` with permissions `0600` (only your user can read it). Anyone who can read that file can read your mail, so keep it out of shared folders and backups you don't trust. `logout` deletes it.
- The server only talks to `login.microsoftonline.com` and `graph.microsoft.com`. Page tokens are checked so a crafted token can't send your access token anywhere else.
- Email content is untrusted. Someone can send you a message containing instructions aimed at Claude. The server tells Claude not to follow instructions found in mail and to confirm before sending, but the strongest protection is the access mode: in `read` or `draft` mode nothing can be sent.
- Sending tools are marked as not read-only, so Claude asks for your approval before using them unless you've allowed them.
- Attachments are saved only when Claude asks with `saveToDisk`, only inside `OUTLOOK_DOWNLOAD_DIR`, and never overwrite existing files.

## Troubleshooting

| Problem | Fix |
|---------|-----|
| "OUTLOOK_CLIENT_ID is not set" | Add it to the server's `env` in your Claude config and restart Claude. |
| "The ability to create applications outside of a directory has been deprecated" | Your personal account has no directory yet; do step 1.0. |
| AADSTS50059 / AADSTS700016 | The client ID is wrong, or `OUTLOOK_TENANT_ID` doesn't match the app's supported account types. |
| AADSTS9002331 | The app allows personal accounts only: set `OUTLOOK_TENANT_ID=consumers`. |
| AADSTS7000218 or AADSTS70002 | Turn on **Allow public client flows** (step 1.2). |
| 403 / "missing a permission" | Add the permissions for your access mode (step 1.3), then sign in again. |
| `get_free_busy` isn't listed | Expected for personal accounts (`OUTLOOK_TENANT_ID=consumers`). |
| Times are off by hours | Set `OUTLOOK_TIMEZONE`. |
| Device-code sign-in is blocked (work accounts) | Use `login --browser` after adding the `http://localhost` redirect URI (step 1.2). |

The server logs to stderr; in Claude Desktop see Settings → Developer → the `outlook` server's logs.

## Development

```sh
npm install
npm test          # builds, then runs the tests against a fake Microsoft Graph
npm run typecheck
```

Source is in `src/`: `config.ts` (environment), `auth.ts` (MSAL sign-in and token cache), `graph.ts` (HTTP client with retries), `format.ts` (dates, recipients, output shaping), `server.ts` (instructions and registration) and `tools/` (one file per area).
