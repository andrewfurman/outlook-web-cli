# Apple Mail Draft Rendering & Sync Pitfalls (Dark Mode + `createreplyall`)

When a reply draft created via `outlook-web-cli draft-reply` (or Exchange REST `createreplyall`) is opened in **Apple Mail** (macOS or iOS), three issues can break rendering or syncing:

## 1. Dark Mode contrast in Apple Mail (iOS & macOS)

- Hardcoding `color:rgb(0,0,0)` or dark grays (such as `#374151`) on reply blocks looks poor in iPhone Apple Mail Dark Mode.
- Conversely, a bare unstyled `<div>` prepended before Microsoft Word 15 quoted HTML can lose consistent typography.
- **Fix (implemented in `cli/src/drafts.rs`):** `prepend_to_body()` wraps injected reply content in Outlook Web's `elementToProof` div with `font-family:Aptos,Calibri,Helvetica,Arial,sans-serif; font-size:11pt; line-height:1.45;` and **no hardcoded `color:`**, followed by `<div id="appendonsend"></div>` right before `<hr>`. Omitting `color:` lets Apple Mail use native Light Mode and Dark Mode text colors cleanly.

```html
<div class="elementToProof" style="font-family:Aptos,Calibri,Helvetica,Arial,sans-serif; font-size:11pt; line-height:1.45;">Hi Dia,</div>
...
<div id="appendonsend"></div>
```

## 2. Oversized Word-15 inline images (`width="2880"`, `width:30.0in`) breaking mobile wrapping

- Microsoft Word / Outlook desktop rewrites inline screenshots in quoted threads to fixed dimensions like `width="2880" height="1801" style="width:30.0in; height:18.7583in"`.
- Because Exchange / Outlook Web strips `<style>` blocks on send, CSS rules inside `<style>` cannot fix this. The 30-inch image stretches the entire iPhone Mail viewport horizontally so the reply text scrolls far off-screen.
- **Fix (implemented in `cli/src/drafts.rs`):** `draft-reply` (`normalize_oversized_quoted_images()`) automatically strips fixed `width`/`height` attributes and inline `width:`/`height:` declarations on quoted `<img>` tags wider than `680px` or `7in`, replacing them with inline `max-width:100%; height:auto;`.

## 3. iPhone "Download Full Message" stub & body-stripping when re-saving `createreplyall` drafts with inline `cid:` attachments

- Calling Exchange `createreply` / `createreplyall` on a thread that already carries many large inline `cid:` screenshots (~5 MB total) copies all of those inline attachments onto the new draft.
- iPhone Mail refuses to auto-download multi-megabyte Exchange drafts, showing a truncated stub behind **"Download Full Message"**.
- Observed on 2026-11-30: when Apple Mail opened and re-saved a `createreplyall` draft containing 37 KB of Microsoft Word 15 HTML and 12 copied inline `cid:` images before downloading the full message, Apple Mail synced the draft back under a new item ID containing **only** `<div dir="ltr">&#65279;<img src="cid:...">...</div>`, discarding all text.
- **Workaround:** Prefer hosted HTTPS images so reply drafts stay ~10-40 KB, or delete copied inline `cid:` attachments on the draft when replying to legacy threads.
