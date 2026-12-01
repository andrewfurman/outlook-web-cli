# Apple Mail Draft Rendering & Sync Pitfalls (Dark Mode + `createreplyall`)

When a reply draft created via `outlook-web-cli draft-reply` (or Exchange REST `createreplyall`) is opened in **Apple Mail** (macOS or iOS), two issues can make the draft appear blank or unreadable:

## 1. White text on a white background in Apple Mail Dark Mode

- `draft-reply` converts `--body` to HTML (`draft_content()` in `cli/src/drafts.rs`) and injects an **unstyled** `<div>{new}</div><br>` right after `<body>` (`prepend_to_body()`).
- When the quoted thread comes from Microsoft Outlook desktop / Word HTML (`<meta name="Generator" content="Microsoft Word 15">`, `color:windowtext`, `color:black`, `color:#111111`), Apple Mail marks the compose view with `apple-mail-supports-explicit-dark-mode`.
- Because the prepended reply `<div>` has no explicit `color`, Apple Mail's dark-mode composer can render the reply text as white on a white surface.

## 2. Apple Mail stripping body text when re-saving `createreplyall` drafts with inline `cid:` attachments

- Calling Exchange `createreply` / `createreplyall` on a thread with inline `cid:` screenshots copies all of those inline attachments onto the new draft.
- Observed on 2026-11-30: when Apple Mail opened and re-saved a `createreplyall` draft containing 37 KB of Microsoft Word 15 HTML and 12 copied inline `cid:` images, Apple Mail synced the draft back under a new item ID containing **only** `<div dir="ltr">&#65279;<img src="cid:...">...</div>`, discarding all text.

## Recommended fix: match Outlook Web's native Reply All HTML

To preserve the full formatted HTML thread below your reply **and** render cleanly in both Apple Mail (Light & Dark Mode) and Outlook Web:

1. Start from Exchange's native `createreply` / `createreplyall` draft so the quoted HTML thread, `<hr>`, `<div id="divRplyFwdMsg">`, and threading headers stay intact.
2. Wrap every reply paragraph/block in Outlook Web's native reply markup with an **explicit text color** (`color:rgb(0,0,0)`) and font, followed by `<div id="appendonsend"></div>` right before `<hr>`:

```html
<div class="elementToProof" style="font-family:Aptos,Aptos_EmbeddedFont,Aptos_MSFontService,Calibri,Helvetica,Arial,sans-serif; font-size:11pt; color:rgb(0,0,0); margin:0 0 12px 0;">Hi Dia,</div>
...
<div id="appendonsend"></div>
```

Explicit `color:rgb(0,0,0)` on an uncolored background renders black-on-white in Light Mode and is cleanly inverted by Apple Mail in Dark Mode — matching what Outlook Web itself generates when you click Reply All and type.

*(Avoid converting the whole draft to `ContentType: "Text"` unless you specifically want to strip formatting from the quoted thread.)*

## Future CLI improvement (`cli/src/drafts.rs`)

- Update `prepend_to_body()` (and `text_to_html()`) so replies always wrap injected blocks with Outlook Web's explicit `font-family` + `color:rgb(0,0,0)` and `<div id="appendonsend"></div>`, instead of a bare unstyled `<div>`.
