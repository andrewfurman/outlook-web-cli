# Apple Mail Draft Rendering & Sync Pitfalls (Dark Mode + `createreplyall`)

When a draft created via `outlook-web-cli draft-reply` (or Exchange REST `createreplyall`) is opened in **Apple Mail** (macOS or iOS), two distinct issues can make the draft appear blank or unreadable:

## 1. White text on a white background in Apple Mail Dark Mode

- `draft-reply` currently converts `--body` to HTML (`draft_content()` in `cli/src/drafts.rs`) and injects an unstyled `<div>{new}</div><br>` right after `<body>` (`prepend_to_body()`). Even when `--body` is plain text, replying to an HTML message always produces `ContentType: "HTML"`.
- If the quoted thread comes from Microsoft Outlook desktop / Word HTML (`<meta name="Generator" content="Microsoft Word 15">`, `color:windowtext`, `color:black`, `color:#111111`), Apple Mail marks the compose view with `apple-mail-supports-explicit-dark-mode`.
- Because the prepended reply `<div>` has no explicit `color`, Apple Mail's dark-mode composer can render the reply text as white on a white compose surface (invisible until selected).

## 2. Apple Mail stripping body text when re-saving `createreplyall` drafts with inline `cid:` attachments

- Calling Exchange `createreply` / `createreplyall` on a thread that contains inline `cid:` screenshots copies all of those inline attachments onto the new draft automatically.
- Observed on 2026-11-30: when Apple Mail opened an Exchange `createreplyall` draft containing 37 KB of Microsoft Word 15 HTML and 12 copied inline `cid:` images, Apple Mail synced the draft back to Exchange under a new item ID with **only** `<div dir="ltr">&#65279;<img src="cid:...">...</div>`, discarding all text in the draft.

## Workarounds right now

1. **For replies you plan to review/send from Apple Mail (best option):** save the draft as **true plain text** (`Body.ContentType = "Text"`) and delete copied-forward inline attachments from the draft before opening it in Apple Mail. Apple Mail renders `text/plain` drafts using native Light/Dark Mode system colors and never hits HTML dark-mode or Word-HTML/CID sync bugs.
2. **If you need HTML formatting:**
   - Open and send the draft via the returned `web_link` in **Outlook Web** instead of Apple Mail.
   - Always set an explicit text color on the reply wrapper (e.g. `style="font-family:Calibri,Segoe UI,Arial,sans-serif;font-size:11pt;color:#111827"`) rather than unstyled `<p>` tags.
   - Prefer HTTPS-hosted images over inline `cid:` attachments on threads that may be replied to from Apple Mail.

## Future CLI improvements (`cli/src/drafts.rs`)

- Add a `--plain-text` flag to `draft-new` and `draft-reply` that writes `Body.ContentType = "Text"` (converting or quoting the original as plain text) and removes inherited inline `cid:` attachments on the created reply draft.
- When saving HTML replies, wrap `prepend_to_body()`'s injected `<div>` with an explicit dark-mode-safe default text color instead of a bare `<div>`.
