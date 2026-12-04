# outlook-web-cli

An unofficial **Rust CLI** for Outlook (Microsoft 365) mail and calendar, using your **Outlook web session** instead of an Azure app registration. If you can open Outlook in a browser, you can use it from the terminal, from scripts, and from AI agents. No admin consent and no client secret.

It reads mail, searches, reads the calendar and attachments, checks when coworkers are free or busy, books calendar meetings (with Microsoft Teams links on by default), and saves mail drafts. **It never sends mail**: there is no mail-send code path, and write commands (`draft-*` and `meeting-new`) do nothing without `--yes`.

```bash
outlook-web-cli auth chrome --account work --cdp-port 9230
outlook-web-cli messages --account work --unread --limit 10
outlook-web-cli read --account work --id AAMkAG...
outlook-web-cli agenda --today
outlook-web-cli freebusy --emails alice@contoso.com,bob@contoso.com --tomorrow
outlook-web-cli meeting-new --subject "Project Sync" --start 2026-12-01T12:00 --duration 30 --required alice@contoso.com --yes
outlook-web-cli draft-reply --account work --id AAMkAG... --reply-all --body "Thanks, done." --yes
```

## Install

Install a current stable Rust toolchain from [rustup.rs](https://rustup.rs/) (1.88 or newer), then:

```bash
cargo install --locked --git https://github.com/andrewfurman/outlook-web-cli
outlook-web-cli --help
```

Cargo places `outlook-web-cli` in `~/.cargo/bin`; add that directory to your PATH if needed. From a checkout:

```bash
cargo install --locked --path cli
```

To build a release binary without installing it (Linux x86_64 shown; the binary lands in `cli/target/x86_64-unknown-linux-gnu/release/outlook-web-cli`):

```bash
cargo build --locked --release --manifest-path cli/Cargo.toml --target x86_64-unknown-linux-gnu
```

It runs on Linux and macOS. Sessions saved by the earlier Node.js version (v0.3.0) keep working unchanged: the config directory, `config.json` and the session file format are the same.

## Multiple accounts

Each mailbox is a named account with its own saved session, so work mailboxes in different organizations live side by side:

```bash
outlook-web-cli auth chrome --account contoso  --cdp-port 9230
outlook-web-cli auth chrome --account fabrikam --cdp-port 9231 --mailbox-url https://outlook.cloud.microsoft/mail/me@fabrikam.com/
outlook-web-cli accounts                                   # both, with their aliases and session state
outlook-web-cli messages --unread                          # every account, newest first across both
outlook-web-cli agenda --tomorrow --account fabrikam       # one account; aliases, email domains and addresses also work
outlook-web-cli freebusy --emails pat@fabrikam.com         # picks fabrikam from the email domain
outlook-web-cli auth refresh --all --rotate                # keep every account signed in (cron)
```

Read commands (`status`, `messages`, `search`, `agenda`) cover every account when `--account` is left out or set to `all`. Commands that act on one message or draft need `--account`.

## Signing in: how the web session works

Outlook web is a single-page app that signs in with Microsoft's MSAL library. Two things in your browser keep you signed in, and `outlook-web-cli` saves and uses both, the same way the web app does:

| What | Lifetime | How outlook-web-cli uses it |
| --- | --- | --- |
| Outlook web's **refresh token** (in the page's local storage) | 24 hours from sign-in (Microsoft's fixed limit for single-page apps) | Redeemed at `login.microsoftonline.com` with Outlook's `Origin`, for a 60–90 minute access token |
| Microsoft's **sign-in cookies** (`ESTSAUTHPERSISTENT` on `login.microsoftonline.com`) | Months, when "Stay signed in" was chosen | A silent sign-in (`prompt=none` + PKCE), exactly like Outlook web's hidden renewal iframe, gives a new refresh token and renewed cookies |

The access token is for `https://outlook.office.com` with the web app's own `Mail.ReadWrite` and `Calendars` scopes, and calls go to the Outlook REST API. Each call uses the saved access token while it's valid, then the refresh token, then the cookies. Run `outlook-web-cli auth refresh --all --rotate` from cron or a systemd timer every 6 hours to keep the cookies renewed. The "Stay signed in" cookie still has a hard expiry that renewing does not extend (`auth status` shows it as `sign_in_cookie_expires`); sign in again before then. [Keeping a session alive](docs/SESSION_REFRESH.md) covers the keep-alive schedule, that expiry, re-signing in on a headless VM over noVNC, and health checks.

### Import from Chrome

Start Chrome with a DevTools port, sign in to Outlook web there (tick "Stay signed in"), then:

```bash
google-chrome --remote-debugging-port=9230 --user-data-dir="$HOME/.chrome-outlook" https://outlook.cloud.microsoft/mail/
outlook-web-cli auth chrome --account work --cdp-port 9230
```

The port is remembered. If the saved session ever stops working, `outlook-web-cli` re-imports from that Chrome automatically. If that Chrome isn't running, it goes straight to "needs sign-in".

For a second mailbox open in the same Chrome profile (`https://outlook.cloud.microsoft/mail/you@other.com/`), pass `--mailbox-url` so the right tab is picked.

### Import cookies from any browser

Export the cookies for `login.microsoftonline.com` with a cookie-export extension, either as Cookie-Editor JSON or as a Netscape `cookies.txt`:

```bash
outlook-web-cli auth cookies --account work --file ~/Downloads/cookies.json --username me@contoso.com
rm ~/Downloads/cookies.json
```

Only the `login.microsoftonline.com` cookies are kept.

### Check, renew, and move between machines

```bash
outlook-web-cli auth status          # per account: token minutes left, refresh-token hours left, cookie expiry
outlook-web-cli auth refresh --all   # mint fresh tokens now; --rotate also renews the sign-in cookies
outlook-web-cli auth export --output outlook-sessions.json   # portable 0600 bundle for another VM
outlook-web-cli auth import --file outlook-sessions.json     # import and verify on the target VM
outlook-web-cli auth export | ssh other-vm 'outlook-web-cli auth import --file -'
outlook-web-cli auth logout --account work
```

`auth export` defaults to every saved account (add `--account NAME` for one); `auth import` accepts either the multi-account bundle or a single `sessions/<name>.json` file (add `--no-verify` to skip the Microsoft token check). Delete any temporary transfer file after importing: it contains live tokens and cookies.

For servers and virtual machines, see [Keeping a session alive](docs/SESSION_REFRESH.md).

## Where things are stored

`~/.config/outlook-web-cli/` (or `$OUTLOOK_WEB_CONFIG_DIR`):

- `config.json` holds the account list: name, aliases, username, and Chrome port.
- `sessions/<account>.json` holds the tokens and cookies, written atomically with mode `0600`. Fields this version doesn't know about are kept when the file is rewritten.

They are credentials: anyone with the file can read that mailbox until the session ends. Keep them out of git and backups you share. Signing out of Outlook web everywhere, or changing your password, ends the session.

`config.json` example with aliases (so `--account contoso.com` or `--account me@contoso.com` also work):

```json
{
  "accounts": [
    { "name": "work", "aliases": ["contoso", "contoso.com"], "username": "me@contoso.com", "cdp_port": 9230 }
  ]
}
```

## Commands

| Command | What it does |
| --- | --- |
| `accounts` | Configured accounts and whether a session is saved |
| `status [--account A\|all]` | Whether each account can get a token, and from where |
| `messages` | Inbox (or `--folder sent\|drafts\|archive\|deleted\|junk`), newest first; `--unread`, `--from`, `--since YYYY-MM-DD`, `--search`, `--limit` |
| `search --query Q` | Full-mailbox search |
| `read --id ID` | One message, with its body as text |
| `agenda` | Calendar for `--today`, `--tomorrow`, or `--start-date`/`--end-date` (America/New_York) |
| `freebusy --emails a@x.com,b@x.com` | When each person is busy and the slots when everyone is free, like Outlook's Scheduling Assistant. Works for coworkers who haven't shared their calendar (you see busy/tentative/out-of-office, plus subjects only if they share more). Same range flags as `agenda` (`--start-date`/`--end-date` also take times, e.g. `2026-11-17T11:00`); `--day-start 09:00 --day-end 17:00`, `--min-minutes 30`, `--weekends`. Up to 20 people; times are America/New_York. The account defaults to the one matching their email domain |
| `attachments --id ID` | List attachments, including inline screenshots; `--include-data` returns base64 (`--offset`/`--length` for big files) |
| `attachment-inspect --id ID` | Describe and transcribe an image attachment with a vision model (`OPENROUTER_API_KEY`) |
| `draft-new`, `draft-reply`, `draft-delete` | Save, reply to (`--reply-all`, `--add-to`, `--add-cc`) or discard drafts. Requires `--yes`. Formatted HTML emails: see [Writing an HTML email](#writing-an-html-email) |
| `meeting-new` (alias `book`) | Book a single or recurring calendar meeting via `POST /api/v2.0/me/events` (`--subject`, `--start`, `--duration`, `--required`, `--optional`, `--description`, `--location`, `--teams yes\|no`, `--repeat daily\|weekly\|monthly`, `--interval`, `--days`, `--until` or `--count` — **Microsoft Teams link is on by default**). Requires `--yes`. See [Booking meetings](#booking-meetings) |
| `meeting-cancel` | Cancel a meeting or a single occurrence of a recurring series via `POST /api/v2.0/me/events/{id}/cancel` (`--id`, optional `--comment`). Requires `--yes` |

### Getting help

`outlook-web-cli` (or `--help`, `-h`, `help`) prints one screen: first-time setup, every command grouped by purpose, copy-pasteable examples and the safety rules. Each command has its own page with every flag, accepted values, defaults and examples:

```bash
outlook-web-cli --help               # overview and examples
outlook-web-cli freebusy --help      # one command: every flag, plus examples (same as: outlook-web-cli help freebusy)
outlook-web-cli auth chrome --help   # subcommands too
```

Common tasks:

```bash
outlook-web-cli accounts
outlook-web-cli messages --account work --unread --limit 10
outlook-web-cli search --account work --query "invoice"
outlook-web-cli read --account work --id AAMkAGExample
outlook-web-cli agenda --tomorrow
outlook-web-cli freebusy --emails jane@contoso.com,sam@fabrikam.com --tomorrow
outlook-web-cli draft-reply --account work --id AAMkAGExample --body "Thanks!" --yes
outlook-web-cli auth refresh --all --rotate
```

A missing or invalid argument returns `"ok": false` with a `hint` that names the command's `--help`. Draft commands never send mail and do nothing without `--yes`.

Omit `--account` on read commands to cover every account. Every command takes `--json '{...}'` with the same fields in snake_case, merged over the flags (for example `--json '{"inline_images":[{"url":"https://...","content_id":"shot1"}]}'` on `draft-new`). Output is JSON, and the exit code is 1 when `ok` is false. `outlook-web-cli help COMMAND` shows each command's flags.

Environment settings:

| Variable | What it does |
| --- | --- |
| `OUTLOOK_WEB_CONFIG_DIR` | Where `config.json` and `sessions/` live (default `~/.config/outlook-web-cli`) |
| `OPENROUTER_API_KEY`, `OUTLOOK_WEB_VISION_MODEL` | Image model for `attachment-inspect` (default model `google/gemini-2.5-flash`) |
| `OUTLOOK_INLINE_IMAGE_HOSTS` | Comma-separated hosts that draft inline images may be fetched from (none by default) |

## Writing an HTML email

Drafts are saved as HTML. `--body` is plain text that the CLI converts; `--body-html` (alias `--html`) is used exactly as given. Nothing is ever sent: open the returned `web_link`, review the draft and send it from Outlook.

### Long bodies: put the draft in a JSON file

A formatted email is too long and too full of quotes for one shell argument. Write every field to a JSON file and pass it with `--json` (the same field names as the flags, in snake_case):

```json
{
  "account": "work",
  "to": "oscar@contoso.com,rebecca@contoso.com",
  "cc": "neill@contoso.com",
  "subject": "Claims priorities: weekly update (Thu 11/19)",
  "body_html": "<div style=\"font-family:Calibri,Segoe UI,Arial,sans-serif;font-size:11pt;color:#111827;max-width:820px\"><p>Hi Oscar,</p>...</div>"
}
```

```bash
outlook-web-cli draft-new --json "$(cat draft.json)" --yes
# reply-all on a thread instead: set "id" (the message to reply to) and "reply_all": true
outlook-web-cli draft-reply --json "$(cat reply.json)" --yes
```

Build the JSON with a script (for example Python's `json.dump`) rather than by hand, so quotes and newlines in the HTML are escaped correctly.

### HTML that renders in Outlook

Outlook's renderer ignores most modern CSS. To get the same result in Outlook web, Outlook desktop and phones:

- **Inline styles only.** No `<style>` block, no classes, no `<html>`/`<head>`. Wrap the body in one `<div>` that sets the font (`font-family:Calibri,Segoe UI,Arial,sans-serif;font-size:11pt`) and a `max-width` (about 760–820px).
- **Tables for anything tabular**, with `border-collapse:collapse` on the table and the full style (font, padding, border) repeated on every `<th>` and `<td>`; cells don't inherit it. A grey row spanning all columns (`colspan`) works as a section heading inside a table.
- **Plain building blocks:** `<p>`, `<b>`, `<ul>`/`<ol>`, `<a href="https://...">` with absolute URLs, `<br>`. Avoid flexbox, grid, positioning and background images.
- **Replies:** `draft-reply` puts your HTML above the quoted thread, so write only the new message (greeting, body, sign-off).
- **Style / punctuation:** Do not use em dashes (`—` / `&mdash;`) when generating email copy unless explicitly asked to or doing so very purposefully; use commas, parentheses, colons, or separate sentences instead.

### Images: link them, don't attach them

Prefer images hosted on HTTPS and referenced by URL:

```html
<img src="https://cdn.example.com/2026-11-19/1-policy.png" alt="1. The policy today" width="680"
     style="display:block;width:100%;max-width:680px;height:auto;border:1px solid #d1d5db;border-radius:6px">
```

- Hosted images add no attachments, so the email stays small in every recipient's mailbox.
- They can't be lost when another mail app re-saves the draft. Apple Mail, for example, can drop inline attachments it hasn't finished downloading.
- Outlook may ask recipients outside your organization to click "Download pictures" first.
- Anyone with the link can open a hosted image, so only host screenshots that are fine to be public: demo data, no customer details.
- Check each URL returns 200 before saving the draft.

**Inline (attached) images** are also supported when an image can't be public: pass `inline_images` and reference each one as `cid:` in the HTML. The CLI downloads each image, which must be under 3 MB, from a host listed in `OUTLOOK_INLINE_IMAGE_HOSTS`, and attaches it to the draft:

```json
"body_html": "... <img src=\"cid:shot1\" width=\"680\" style=\"max-width:680px;height:auto\"> ...",
"inline_images": [{ "url": "https://cdn.example.com/1-policy.png", "content_id": "shot1", "name": "1-policy.png" }]
```

```bash
OUTLOOK_INLINE_IMAGE_HOSTS=cdn.example.com outlook-web-cli draft-new --json "$(cat draft.json)" --yes
```

**Video (Loom etc.):** put a thumbnail image inside a link to the video, plus a text link above it for clients that block images:

```html
<p><a href="https://www.loom.com/share/VIDEO_ID">&#9654; Watch the 3-minute video</a></p>
<a href="https://www.loom.com/share/VIDEO_ID"><img src="https://cdn.example.com/video-thumb.jpg" alt="Watch the video" width="560" style="display:block;max-width:560px;height:auto"></a>
```

### File attachments

`draft-new` and `draft-reply` accept local file attachments (up to 3 MB each) via repeatable `--attach` flags or via `"attachments"` in `--json`:

```bash
outlook-web-cli draft-new --account work --to jane@contoso.com --subject "Expense receipt" \
  --body "PDF receipt attached." --attach ./receipt.pdf --yes
```

In `--json`, `"attachments"` can be a list of file paths or `{ "path": "...", "name": "...", "content_type": "..." }` objects (where `name` and `content_type` are optional overrides). Files are validated before the draft is created so a missing or oversized file never leaves an empty draft behind.

### Check the draft, and change it

- `outlook-web-cli attachments --account work --id DRAFT_ID` lists what's attached: 0 for a hosted-image email, one per `inline_images` entry otherwise.
- Open `web_link` from the result and read it in Outlook web before sending.
- **Reviewing drafts in Apple Mail:** HTML replies above Outlook/Word threads can show as white-on-white in Dark Mode, and Apple Mail can wipe text when re-saving replies that carry copied inline `cid:` images. See [docs/APPLE_MAIL_DRAFTS.md](docs/APPLE_MAIL_DRAFTS.md) for the plain-text workaround and details.
- A saved draft can't be edited from the CLI. To change one, `draft-delete` it (it goes to Deleted Items) and save a new draft. If someone opened the draft in another mail app, look it up again first (`messages --folder drafts`), because the app may have re-saved it under a new id.

## Booking meetings

`meeting-new` (alias `book`) creates a calendar event on the Outlook REST API (`POST /api/v2.0/me/events`) and sends invites to the attendees. Times are US Eastern (`America/New_York`). A **Microsoft Teams meeting link is included by default** (`IsOnlineMeeting: true`, `OnlineMeetingProvider: "TeamsForBusiness"`).

| Flag | Required | Default | Description |
| --- | --- | --- | --- |
| `--subject` | Yes | — | Meeting title (`--title` alias) |
| `--start` | Yes | — | Start date and time in Eastern Time, e.g. `2026-12-01T12:00` or `"2026-12-01 12:00"` |
| `--duration` | No | `30` | Duration in minutes (`5`–`480`) |
| `--required` | No | — | Comma-separated required attendee emails (supports `"Name <a@contoso.com>"`) |
| `--optional` | No | — | Comma-separated optional attendee emails |
| `--description` | No | — | Plain-text meeting description (or `--description-html` for raw HTML) |
| `--location` | No | — | Optional physical room or location |
| `--teams` | No | `yes` | Include a Microsoft Teams meeting link (`yes`/`no` or `true`/`false`) |
| `--account` | No | auto | Account to book from (defaults to the account matching the attendees' domain, else the only account) |
| `--yes` | Yes (to book) | `false` | Without `--yes`, nothing is booked — the CLI returns a preview with `"status": "confirmation_required"` |

```bash
# Preview first (no --yes: nothing is created)
outlook-web-cli meeting-new \
  --subject "Project Sync" \
  --start 2026-12-01T12:00 \
  --duration 30 \
  --required jane@contoso.com \
  --optional sam@contoso.com \
  --description "Review launch checklist and open questions."

# Book with Microsoft Teams link (on by default)
outlook-web-cli meeting-new \
  --subject "Project Sync" \
  --start 2026-12-01T12:00 \
  --duration 30 \
  --required jane@contoso.com \
  --optional sam@contoso.com \
  --description "Review launch checklist and open questions." \
  --yes

# Book without a Teams link (in-person)
outlook-web-cli meeting-new \
  --subject "Coffee Chat" \
  --start 2026-12-02T10:30 \
  --duration 30 \
  --required jane@contoso.com \
  --location "Main Lobby" \
  --teams no \
  --yes
```

On success, the JSON output includes `"status": "meeting_created"`, `"id"`, `"join_url"` (the Microsoft Teams link when enabled), and `"web_link"`.

## Maintaining the CLI with Browser DevTools (Network Tab)

This CLI talks to the same Outlook REST / web endpoints that Outlook Web itself uses — with no Azure app registration and no separate SDK. **The standard workflow for adding commands or fixing breakage when Microsoft changes an endpoint is to inspect the real browser traffic in DevTools:**

1. Open Outlook Web (`https://outlook.cloud.microsoft/`) in Chrome (or launch Chrome with `--remote-debugging-port=9230` to inspect over CDP).
2. Open **DevTools → Network** tab (`F12` or right-click → **Inspect** → **Network**), filter by **Fetch/XHR**, and enable **Preserve log**.
3. Perform the action in the Outlook Web UI — for example:
   - Click **New event**, add required/optional attendees, toggle **Microsoft Teams meeting**, set the date/time and description, and click **Send**.
   - Or open Scheduling Assistant (for `freebusy`), reply to an email (for `draft-reply`), or open an attachment.
4. Inspect the captured requests to `https://outlook.office.com/api/v2.0/...` or `https://outlook.cloud.microsoft/api/v2.0/...` (and `owa/service.svc`):
   - Check the **Request URL**, **Method**, required **Headers** (such as `Prefer: outlook.timezone=...`), **Request Payload** JSON, and **Response** JSON (for example, `IsOnlineMeeting: true`, `OnlineMeetingProvider: "TeamsForBusiness"`, and `OnlineMeeting.JoinUrl` on `POST /api/v2.0/me/events`).
   - Verify what scopes the web session access token already carries (e.g., `Mail.ReadWrite`, `Calendars.ReadWrite`, `OnlineMeetings.ReadWrite`).
5. Never commit captured `Authorization` headers, cookies, tokens, or real mailbox data. Translate the observed request/response shapes into Rust code and mocked HTTP tests using placeholder domains (`contoso.com`, `fabrikam.com`).


### Recurring meetings

Pass `--repeat daily|weekly|monthly` to `meeting-new` to create a recurring series:

| Flag | Default | Description |
| --- | --- | --- |
| `--repeat` | _(single meeting)_ | `daily`, `weekly`, or `monthly` |
| `--interval` | `1` | Repeat every N days/weeks/months (`1–99`) |
| `--days` | `--start` weekday | Comma-separated weekdays for `--repeat weekly` (e.g. `tue` or `mon,wed,fri`) |
| `--until` | _(no end date)_ | Inclusive end date `YYYY-MM-DD` (mutually exclusive with `--count`) |
| `--count` | _(no end date)_ | Number of occurrences `1–999` (mutually exclusive with `--until`) |

```bash
# Weekly on Tuesdays through Dec 22 (Teams link included by default)
outlook-web-cli meeting-new --account work --subject "Underwriting Sync" --start 2026-12-08T11:00 --required dia@contoso.com --repeat weekly --until 2026-12-22 --yes

# Weekly on Thursdays going forward (no end date)
outlook-web-cli meeting-new --account work --subject "Claims Priorities" --start 2026-12-03T11:00 --duration 45 --required oscar@contoso.com --repeat weekly --days thu --yes
```

### Canceling a meeting or single occurrence

`meeting-cancel` cancels an event via `POST /api/v2.0/me/events/{id}/cancel` and notifies attendees (organizer only; requires `--yes`). Pass an occurrence `--id` from `outlook-web-cli agenda` to cancel just that one occurrence while leaving the rest of the series intact, or pass a series master id to cancel the whole series:

```bash
outlook-web-cli meeting-cancel --account work --id AAMkAGExample --comment "Canceling for Christmas Eve." --yes
```

## Tests

```bash
cargo test --manifest-path cli/Cargo.toml
cargo clippy --manifest-path cli/Cargo.toml --all-targets -- -D warnings
cargo fmt --manifest-path cli/Cargo.toml --check
```

The tests use fake Outlook, Microsoft Graph, Microsoft sign-in and Chrome DevTools servers and need no account. `OUTLOOK_TEST_TOKEN` / `OUTLOOK_TEST_TOKEN_<ACCOUNT>`, `OUTLOOK_REST_BASE_URL`, `OUTLOOK_GRAPH_BASE_URL`, `OUTLOOK_WEB_LOGIN_BASE_URL`, `OPENROUTER_BASE_URL` and `OUTLOOK_TEST_NOW_MS` point the code at test servers and a fixed clock. CI runs all three commands on Linux and macOS.

## Contributing

All changes to this repository are made through pull requests, for tracking: create a branch, make a focused change, and open a PR describing the resulting behavior and how it was validated. Nothing is pushed directly to `main`. CI must pass before a PR is merged. Use only placeholder data (contoso.com, fabrikam.com) in tests and examples, never real mailboxes, tokens or cookies.

## History

Rewritten in Rust in v1.0.0 to match the owner's other command-line tools, such as [google-photos-web-cli](https://github.com/andrewfurman/google-photos-web-cli). The commands, flags, JSON output and saved-session format are the same. The Node.js version, including its importable JavaScript library (`configureAccounts`, `commands`, `setVisionAnalyzer`, ...), remains available at tag [`v0.3.0`](https://github.com/andrewfurman/outlook-web-cli/tree/v0.3.0):

```bash
npm install https://github.com/andrewfurman/outlook-web-cli/archive/refs/tags/v0.3.0.tar.gz
```

## Caveats

This is not a Microsoft product. It relies on how Outlook web signs in today (its public client ID, its redirect URI, and the Outlook REST API), which Microsoft can change. Organizations can block it with Conditional Access, such as device compliance or token protection. Use it only with mailboxes you're allowed to access, and within your organization's policies.
