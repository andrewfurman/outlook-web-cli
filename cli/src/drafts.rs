//! Drafts. Mirrors Outlook web: Reply / Reply all create a draft in the thread with
//! the quoted original below your text; New message saves to Drafts. These only
//! create, update or discard drafts. There is deliberately no send path: every write
//! goes through `rest_write`, which refuses any `/send` path.

use crate::accounts::{get_account, load_recipient_rewrites, resolve_account_alias, Account};
use crate::ctx::Ctx;
use crate::js::{self, normalize_string};
use crate::outlook::{
    account_names, api_url, enc, missing_field, rest_base, safe_get_best_token, send, Auth, Resp,
    DEFAULT_TIMEOUT,
};
use anyhow::{bail, Result};
use base64::Engine;
use regex::Regex;
use serde_json::{json, Map, Value};
use std::collections::HashSet;
use std::sync::LazyLock;

const MAX_INLINE_IMAGE_BYTES: usize = 3 * 1024 * 1024;
const MAX_ATTACHMENT_BYTES: usize = 3 * 1024 * 1024;

static SEND_RE: LazyLock<Regex> = LazyLock::new(|| Regex::new(r"(?i)/send(\?|$)").unwrap());
static BODY_TAG_RE: LazyLock<Regex> = LazyLock::new(|| Regex::new(r"(?i)<body[^>]*>").unwrap());
static TAG_RE: LazyLock<Regex> = LazyLock::new(|| Regex::new(r"<[^>]+>").unwrap());
static PARAS_RE: LazyLock<Regex> = LazyLock::new(|| Regex::new(r"\n{2,}").unwrap());
static NAMED_ADDR_RE: LazyLock<Regex> =
    LazyLock::new(|| Regex::new(r"^(.*?)<\s*([^>]+)\s*>$").unwrap());
static IMG_TAG_RE: LazyLock<Regex> = LazyLock::new(|| Regex::new(r"(?i)<img\b[^>]*>").unwrap());
static WIDTH_ATTR_RE: LazyLock<Regex> =
    LazyLock::new(|| Regex::new(r#"(?i)\s+width\s*=\s*["']?(\d+)(?:px)?["']?"#).unwrap());
static HEIGHT_ATTR_RE: LazyLock<Regex> =
    LazyLock::new(|| Regex::new(r#"(?i)\s+height\s*=\s*["']?\d+(?:px)?["']?"#).unwrap());
static STYLE_ATTR_RE: LazyLock<Regex> =
    LazyLock::new(|| Regex::new(r#"(?i)\bstyle\s*=\s*"([^"]*)""#).unwrap());
static WIDE_IN_RE: LazyLock<Regex> =
    LazyLock::new(|| Regex::new(r"(?i)\bwidth\s*:\s*(\d+(?:\.\d+)?)in\b").unwrap());
static WIDE_CSS_PX_RE: LazyLock<Regex> =
    LazyLock::new(|| Regex::new(r"(?i)\b(?:max-)?width\s*:\s*(\d+(?:\.\d+)?)px\b").unwrap());
static DIM_CSS_RE: LazyLock<Regex> = LazyLock::new(|| {
    Regex::new(r#"(?i)\b(?:max-width|min-width|width|height)\s*:[^;"]+;?"#).unwrap()
});

static STYLE_BLOCK_RE: LazyLock<Regex> =
    LazyLock::new(|| Regex::new(r"(?is)<style\b[^>]*>.*?</style>").unwrap());
static DARK_TEXT_COLOR_RE: LazyLock<Regex> = LazyLock::new(|| {
    Regex::new(r#"(?i)(?:^|;)\s*color\s*:\s*(?:#000(?:000)?|#111827|#1f2937|#333(?:333)?|black|rgb\(\s*0\s*,\s*0\s*,\s*0\s*\))\s*;?"#).unwrap()
});
static WHITE_BG_RE: LazyLock<Regex> = LazyLock::new(|| {
    Regex::new(r#"(?i)(?:^|;)\s*background(?:-color)?\s*:\s*(?:#fff(?:fff)?|white|rgb\(\s*255\s*,\s*255\s*,\s*255\s*\))\s*;?"#).unwrap()
});
static EM_DASH_RE: LazyLock<Regex> =
    LazyLock::new(|| Regex::new(r"(?i)\u{2014}|&mdash;|&#8212;|&#x2014;").unwrap());
static TWELVE_PM_RE: LazyLock<Regex> =
    LazyLock::new(|| Regex::new(r"(?i)\b12:00\s*p\.?m\.?\b").unwrap());

const REPLY_WRAPPER_STYLE: &str =
    "font-family:Aptos,Calibri,Helvetica,Arial,sans-serif; font-size:11pt; line-height:1.45; max-width:100%; overflow-wrap:anywhere; word-break:break-word;";

/// The only way this program writes to a mailbox. Refuses anything that would send.
pub fn rest_write(
    ctx: &Ctx,
    token: &str,
    method: &str,
    path: &str,
    payload: Option<&Value>,
) -> Result<Resp> {
    if SEND_RE.is_match(path) {
        bail!("Refusing to send mail: drafts only.");
    }
    let url = api_url(&rest_base(ctx), &format!("/api/v2.0/{path}"), &[])?;
    let method = reqwest::Method::from_bytes(method.as_bytes())?;
    let mut req = ctx
        .http
        .request(method, url)
        .header("authorization", format!("Bearer {token}"))
        .header("accept", "application/json")
        .header("content-type", "application/json");
    if let Some(p) = payload {
        req = req.body(p.to_string());
    }
    send(req, DEFAULT_TIMEOUT, "outlook_rest")
}

fn single_work_account(ctx: &Ctx, account: Option<&Value>) -> Option<Account> {
    resolve_account_alias(ctx, account).and_then(|k| get_account(ctx, &k))
}

fn pick_one_account(ctx: &Ctx) -> Value {
    let names = account_names(ctx);
    let list = if names.is_empty() {
        "none configured".to_string()
    } else {
        names.join(", ")
    };
    missing_field("account", &format!("Pick one account: {list}."))
}

fn draft_token(ctx: &Ctx, target: &Account) -> Option<Auth> {
    safe_get_best_token(ctx, target, "mail_write")
        .ok()
        .flatten()
}

fn confirmation_required(message: String) -> Value {
    json!({ "ok": false, "status": "confirmation_required", "message": message, "answer_text": message })
}

fn no_draft_token(target: &Account) -> Value {
    json!({
        "ok": false,
        "status": "needs_sign_in",
        "account": target.label,
        "answer_text": format!("The {} Outlook session has no token that can save drafts. Run outlook-web-cli auth status, then sign in again (outlook-web-cli auth chrome or auth cookies).", target.label),
    })
}

fn upstream_error(target: &Account, res: &Resp, status: &str) -> Value {
    json!({
        "ok": false,
        "status": status,
        "account": target.label,
        "upstream_http_status": res.status,
        "upstream_error": res.error.chars().take(300).collect::<String>(),
        "answer_text": "Outlook didn't save the draft.",
    })
}

fn recipients_out(list: Option<&Value>) -> Vec<Value> {
    list.and_then(Value::as_array)
        .into_iter()
        .flatten()
        .map(|r| {
            json!({
                "name": js::get_str(r, &["EmailAddress", "Name"]),
                "address": js::get_str(r, &["EmailAddress", "Address"]),
            })
        })
        .collect()
}

fn draft_result(target: &Account, msg: &Value, answer: &str) -> Value {
    json!({
        "ok": true,
        "status": "draft_saved",
        "account": target.label,
        "id": js::get_str(msg, &["Id"]),
        "subject": js::get_str(msg, &["Subject"]),
        "to": recipients_out(msg.get("ToRecipients")),
        "cc": recipients_out(msg.get("CcRecipients")),
        "bcc": recipients_out(msg.get("BccRecipients")),
        "is_draft": msg.get("IsDraft") != Some(&json!(false)),
        "web_link": js::get_str(msg, &["WebLink"]),
        "answer_text": format!("{answer} It's in {} Outlook Drafts and has not been sent.", target.label),
    })
}

fn draft_content(body: Option<&Value>, body_html: Option<&Value>) -> Option<Value> {
    let html = normalize_string(body_html);
    if !html.is_empty() {
        return Some(json!({ "ContentType": "HTML", "Content": html }));
    }
    let text = normalize_string(body);
    if text.is_empty() {
        return None;
    }
    Some(json!({ "ContentType": "HTML", "Content": text_to_html(&text) }))
}

pub(crate) fn text_to_html(text: &str) -> String {
    let esc = text
        .replace('&', "&amp;")
        .replace('<', "&lt;")
        .replace('>', "&gt;");
    PARAS_RE
        .split(&esc)
        .map(|p| format!("<p>{}</p>", p.replace('\n', "<br>")))
        .collect()
}

/// Shrinks oversized Word/Outlook desktop image widths (e.g. `width="2880"`, `width:30.0in`,
/// `max-width:720px`) and ensures images without an explicit small width get `max-width:100%; height:auto;`
/// so replies do not force horizontal scrolling in Apple Mail on iPhone.
fn normalize_oversized_quoted_images(html: &str) -> String {
    IMG_TAG_RE
        .replace_all(html, |caps: &regex::Captures| {
            let tag = caps.get(0).map(|m| m.as_str()).unwrap_or("");
            let width_attr = WIDTH_ATTR_RE
                .captures(tag)
                .and_then(|c| c.get(1))
                .and_then(|m| m.as_str().parse::<u32>().ok());
            let wide_px = width_attr.is_some_and(|w| w > 640);
            let wide_in = WIDE_IN_RE
                .captures(tag)
                .and_then(|c| c.get(1))
                .and_then(|m| m.as_str().parse::<f64>().ok())
                .is_some_and(|w| w > 7.0);
            let wide_css_px = WIDE_CSS_PX_RE
                .captures(tag)
                .and_then(|c| c.get(1))
                .and_then(|m| m.as_str().parse::<f64>().ok())
                .is_some_and(|w| w > 640.0);
            let has_small_explicit_width =
                width_attr.is_some_and(|w| w <= 640) && !wide_in && !wide_css_px;
            let has_responsive_max_width = tag.to_lowercase().contains("max-width:100%")
                || tag.to_lowercase().contains("max-width: 100%");
            if !wide_px
                && !wide_in
                && !wide_css_px
                && (has_small_explicit_width || has_responsive_max_width)
            {
                return tag.to_string();
            }
            let stripped = if wide_px {
                let s = WIDTH_ATTR_RE.replace_all(tag, "");
                HEIGHT_ATTR_RE.replace_all(&s, "").into_owned()
            } else {
                tag.to_string()
            };
            if STYLE_ATTR_RE.is_match(&stripped) {
                STYLE_ATTR_RE
                    .replace(&stripped, |sc: &regex::Captures| {
                        let cleaned = if wide_px || wide_in || wide_css_px {
                            DIM_CSS_RE.replace_all(&sc[1], "").into_owned()
                        } else {
                            sc[1].to_string()
                        };
                        let cleaned = cleaned.trim().trim_end_matches(';');
                        if cleaned.is_empty() {
                            "style=\"max-width:100%; height:auto;\"".to_string()
                        } else {
                            format!("style=\"{cleaned}; max-width:100%; height:auto;\"")
                        }
                    })
                    .into_owned()
            } else if let Some(prefix) = stripped.strip_suffix("/>") {
                format!("{prefix} style=\"max-width:100%; height:auto;\" />")
            } else if let Some(prefix) = stripped.strip_suffix('>') {
                format!("{prefix} style=\"max-width:100%; height:auto;\">")
            } else {
                stripped
            }
        })
        .into_owned()
}

/// Normalizes draft HTML for Apple Mail Dark Mode and iPhone mobile-fit, and returns
/// non-blocking lint warnings for common pitfalls (`<style>` blocks, hardcoded dark text
/// or white backgrounds, em dashes, `12:00 PM`).
fn sanitize_draft_html(html: &str) -> (String, Vec<String>) {
    let mut warnings: Vec<String> = Vec::new();
    let mut out = html.to_string();

    if STYLE_BLOCK_RE.is_match(&out) {
        out = STYLE_BLOCK_RE.replace_all(&out, "").into_owned();
        warnings.push(
            "Stripped <style> block (unsupported/stripped by Exchange and Apple Mail).".into(),
        );
    }

    let mut stripped_dark_mode_style = false;
    out = STYLE_ATTR_RE
        .replace_all(&out, |caps: &regex::Captures| {
            let orig = &caps[1];
            let no_dark = DARK_TEXT_COLOR_RE.replace_all(orig, "");
            let no_bg = WHITE_BG_RE.replace_all(&no_dark, "");
            let cleaned = no_bg.trim().trim_start_matches(';').trim().to_string();
            if cleaned != orig.trim() {
                stripped_dark_mode_style = true;
            }
            if cleaned.is_empty() {
                String::new()
            } else {
                format!("style=\"{cleaned}\"")
            }
        })
        .into_owned();
    if stripped_dark_mode_style {
        warnings.push(
            "Stripped hardcoded dark text color / white background for Apple Mail Dark Mode compatibility."
                .into(),
        );
    }

    out = normalize_oversized_quoted_images(&out);

    if EM_DASH_RE.is_match(&out) {
        warnings.push(
            "Draft contains an em dash (— / &mdash;); consider using commas, colons, or hyphens."
                .into(),
        );
    }
    if TWELVE_PM_RE.is_match(&out) {
        warnings.push("Draft contains '12:00 PM'; consider writing 'noon' instead.".into());
    }

    (out, warnings)
}

fn wrap_draft_body(html: &str) -> String {
    format!("<div class=\"elementToProof\" style=\"{REPLY_WRAPPER_STYLE}\">{html}</div>")
}

/// Puts the new text above the quoted original, where Outlook web's cursor starts.
fn prepend_to_body(existing: &Value, content: &Value) -> (Value, Vec<String>) {
    let current = js::get_str(existing, &["Content"]);
    let new = js::get_str(content, &["Content"]);
    if js::get_str(existing, &["ContentType"]).to_lowercase() == "text" {
        let plain = new.replace("<br>", "\n").replace("</p><p>", "\n\n");
        let plain = TAG_RE
            .replace_all(&plain, "")
            .replace("&lt;", "<")
            .replace("&gt;", ">")
            .replace("&amp;", "&");
        let mut warnings = Vec::new();
        if EM_DASH_RE.is_match(&plain) {
            warnings.push(
                "Draft contains an em dash (—); consider using commas, colons, or hyphens.".into(),
            );
        }
        return (
            json!({ "ContentType": "Text", "Content": format!("{plain}\n\n{current}") }),
            warnings,
        );
    }
    let current = normalize_oversized_quoted_images(&current);
    let (new, warnings) = sanitize_draft_html(&new);
    let block = format!(
        "{}<div id=\"appendonsend\"></div><br>",
        wrap_draft_body(&new)
    );
    let body = match BODY_TAG_RE.find(&current) {
        None => json!({ "ContentType": "HTML", "Content": format!("{block}{current}") }),
        Some(m) => json!({
            "ContentType": "HTML",
            "Content": format!("{}{block}{}", &current[..m.end()], &current[m.end()..]),
        }),
    };
    (body, warnings)
}

/// Addresses from "a@x.com, Name <b@x.com>; ..." or a list of strings or
/// `{address|email, name}` objects, as Outlook REST recipients.
pub fn parse_recipients(value: Option<&Value>) -> Vec<Value> {
    let items: Vec<Value> = match value {
        Some(Value::Array(a)) => a.clone(),
        other => {
            let s = match other {
                Some(v) if js::truthy(v) => js::string(v),
                _ => String::new(),
            };
            s.split([',', ';'])
                .map(|x| Value::String(x.to_string()))
                .collect()
        }
    };
    items
        .iter()
        .filter_map(|v| match v {
            Value::Object(o) => {
                let address = normalize_string(
                    o.get("address")
                        .filter(|x| js::truthy(x))
                        .or_else(|| o.get("email")),
                );
                if address.is_empty() {
                    return None;
                }
                let name = normalize_string(o.get("name"));
                let mut ea = Map::new();
                ea.insert("Address".into(), json!(address));
                if !name.is_empty() {
                    ea.insert("Name".into(), json!(name));
                }
                Some(json!({ "EmailAddress": ea }))
            }
            other => {
                let s = js::string(other).trim().to_string();
                if s.is_empty() {
                    return None;
                }
                let (address, name) = match NAMED_ADDR_RE.captures(&s) {
                    Some(c) => (
                        c[2].trim().to_string(),
                        c[1].trim()
                            .trim_start_matches('"')
                            .trim_end_matches('"')
                            .trim()
                            .to_string(),
                    ),
                    None => (s.clone(), String::new()),
                };
                if !address.contains('@') {
                    return None;
                }
                let mut ea = Map::new();
                ea.insert("Address".into(), json!(address));
                if !name.is_empty() {
                    ea.insert("Name".into(), json!(name));
                }
                Some(json!({ "EmailAddress": ea }))
            }
        })
        .collect()
}

fn inline_image_hosts(ctx: &Ctx) -> Vec<String> {
    let mut hosts: Vec<String> = Vec::new();
    for h in ctx
        .var("OUTLOOK_INLINE_IMAGE_HOSTS")
        .unwrap_or("")
        .split(',')
    {
        let h = h.trim();
        if !h.is_empty() && !hosts.iter().any(|x| x == h) {
            hosts.push(h.to_string());
        }
    }
    hosts
}

/// Inline images for a draft body that references them as `<img src="cid:...">`.
/// Each image is fetched from an allowed host (OUTLOOK_INLINE_IMAGE_HOSTS) and attached
/// with IsInline, so it shows without "download pictures". No host is allowed until one
/// is set, so a draft can't be made to fetch arbitrary URLs.
fn attach_inline_images(
    ctx: &Ctx,
    token: &str,
    draft_id: &str,
    images: Option<&Value>,
) -> Result<std::result::Result<usize, String>> {
    let list = images
        .and_then(Value::as_array)
        .cloned()
        .unwrap_or_default();
    let allowed = inline_image_hosts(ctx);
    for img in &list {
        let content_id = normalize_string(
            img.get("content_id")
                .filter(|v| js::truthy(v))
                .or_else(|| img.get("contentId")),
        );
        let Ok(url) = url::Url::parse(&js::str_or_empty(img.get("url"))) else {
            return Ok(Err("Each inline image needs a valid url.".into()));
        };
        let host = url.host_str().unwrap_or("").to_string();
        let local = host == "127.0.0.1" || host == "localhost";
        if content_id.is_empty() || !allowed.contains(&host) || (url.scheme() != "https" && !local)
        {
            return Ok(Err(if allowed.is_empty() {
                "Inline images are off: set OUTLOOK_INLINE_IMAGE_HOSTS to the image hosts to allow."
                    .into()
            } else {
                format!(
                    "Inline image must have a content_id and an https url on {}.",
                    allowed.join(", ")
                )
            }));
        }
        let path = url.path().to_string();
        let fetched = ctx.http.get(url.clone()).timeout(DEFAULT_TIMEOUT).send();
        let res = match fetched {
            Ok(r) if r.status().is_success() => r,
            _ => return Ok(Err(format!("Couldn't fetch image {path}."))),
        };
        let content_type = res
            .headers()
            .get("content-type")
            .and_then(|v| v.to_str().ok())
            .unwrap_or("")
            .to_string();
        if !content_type.starts_with("image/") {
            return Ok(Err(format!("Couldn't fetch image {path}.")));
        }
        let Ok(bytes) = res.bytes() else {
            return Ok(Err(format!("Couldn't fetch image {path}.")));
        };
        if bytes.len() > MAX_INLINE_IMAGE_BYTES {
            return Ok(Err(format!("Image {path} is over 3 MB.")));
        }
        let name = normalize_string(img.get("name"));
        let name = if name.is_empty() {
            path.rsplit('/').next().unwrap_or("").to_string()
        } else {
            name
        };
        let saved = rest_write(
            ctx,
            token,
            "POST",
            &format!("me/messages/{}/attachments", enc(draft_id)),
            Some(&json!({
                "@odata.type": "#Microsoft.OutlookServices.FileAttachment",
                "Name": name,
                "ContentType": content_type,
                "ContentBytes": base64::engine::general_purpose::STANDARD.encode(&bytes),
                "ContentId": content_id,
                "IsInline": true,
            })),
        )?;
        if !saved.ok {
            return Ok(Err(if saved.error.is_empty() {
                "Outlook rejected the image.".into()
            } else {
                saved.error
            }));
        }
    }
    Ok(Ok(list.len()))
}

fn with_image_failure(mut result: Value, error: String) -> Value {
    result["ok"] = json!(false);
    result["status"] = json!("inline_image_failed");
    result["error"] = json!(error);
    result
}

fn with_attachment_failure(mut result: Value, error: String) -> Value {
    result["ok"] = json!(false);
    result["status"] = json!("attachment_failed");
    result["error"] = json!(error);
    result
}

fn invalid_attachment(error: String) -> Value {
    json!({
        "ok": false,
        "status": "invalid_attachment",
        "error": error,
        "message": error,
        "answer_text": error,
    })
}

struct PreparedAttachment {
    name: String,
    content_type: String,
    bytes: Vec<u8>,
}

fn guess_content_type(name: &str) -> &'static str {
    let ext = std::path::Path::new(name)
        .extension()
        .and_then(|e| e.to_str())
        .map(|e| e.to_ascii_lowercase());
    match ext.as_deref() {
        Some("pdf") => "application/pdf",
        Some("png") => "image/png",
        Some("jpg" | "jpeg") => "image/jpeg",
        Some("gif") => "image/gif",
        Some("webp") => "image/webp",
        Some("svg") => "image/svg+xml",
        Some("txt") => "text/plain",
        Some("csv") => "text/csv",
        Some("html" | "htm") => "text/html",
        Some("json") => "application/json",
        Some("xml") => "application/xml",
        Some("zip") => "application/zip",
        Some("doc") => "application/msword",
        Some("docx") => "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        Some("xls") => "application/vnd.ms-excel",
        Some("xlsx") => "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        Some("ppt") => "application/vnd.ms-powerpoint",
        Some("pptx") => "application/vnd.openxmlformats-officedocument.presentationml.presentation",
        Some("eml") => "message/rfc822",
        _ => "application/octet-stream",
    }
}

/// Reads and validates local file attachments before creating the draft so a bad path or
/// oversized file never leaves an empty draft behind.
fn prepare_attachments(
    attachments: Option<&Value>,
) -> std::result::Result<Vec<PreparedAttachment>, String> {
    let items: Vec<Value> = match attachments {
        None | Some(Value::Null) => return Ok(Vec::new()),
        Some(Value::Array(a)) => a.clone(),
        Some(Value::String(s)) if !s.trim().is_empty() => vec![Value::String(s.clone())],
        Some(Value::Object(_)) => vec![attachments.unwrap().clone()],
        Some(Value::String(_)) => return Ok(Vec::new()),
        Some(_) => {
            return Err(
                "Attachments must be a file path, an array of paths, or attachment objects.".into(),
            )
        }
    };

    let mut prepared = Vec::with_capacity(items.len());
    for item in &items {
        let (path_str, custom_name, custom_type) = match item {
            Value::String(s) => (s.trim().to_string(), String::new(), String::new()),
            Value::Object(o) => {
                let path = normalize_string(o.get("path").or_else(|| o.get("file")));
                let name = normalize_string(o.get("name"));
                let content_type = normalize_string(
                    o.get("content_type")
                        .filter(|v| js::truthy(v))
                        .or_else(|| o.get("contentType")),
                );
                (path, name, content_type)
            }
            _ => {
                return Err(
                    "Each attachment must be a file path string or an object with a path.".into(),
                )
            }
        };
        if path_str.is_empty() {
            return Err("Each attachment needs a non-empty file path.".into());
        }
        let path = std::path::Path::new(&path_str);
        let meta = std::fs::metadata(path)
            .map_err(|e| format!("Couldn't read attachment '{path_str}': {e}"))?;
        if !meta.is_file() {
            return Err(format!("Attachment '{path_str}' is not a regular file."));
        }
        if meta.len() as usize > MAX_ATTACHMENT_BYTES {
            return Err(format!(
                "Attachment '{path_str}' is over 3 MB ({} bytes).",
                meta.len()
            ));
        }
        let bytes = std::fs::read(path)
            .map_err(|e| format!("Couldn't read attachment '{path_str}': {e}"))?;
        if bytes.len() > MAX_ATTACHMENT_BYTES {
            return Err(format!(
                "Attachment '{path_str}' is over 3 MB ({} bytes).",
                bytes.len()
            ));
        }
        let name = if !custom_name.is_empty() {
            custom_name
        } else {
            path.file_name()
                .and_then(|n| n.to_str())
                .unwrap_or("attachment")
                .to_string()
        };
        let content_type = if !custom_type.is_empty() {
            custom_type
        } else {
            guess_content_type(&name).to_string()
        };
        prepared.push(PreparedAttachment {
            name,
            content_type,
            bytes,
        });
    }
    Ok(prepared)
}

fn attach_files(
    ctx: &Ctx,
    token: &str,
    draft_id: &str,
    files: &[PreparedAttachment],
) -> Result<std::result::Result<Vec<Value>, String>> {
    let mut attached = Vec::with_capacity(files.len());
    for file in files {
        let saved = rest_write(
            ctx,
            token,
            "POST",
            &format!("me/messages/{}/attachments", enc(draft_id)),
            Some(&json!({
                "@odata.type": "#Microsoft.OutlookServices.FileAttachment",
                "Name": file.name,
                "ContentType": file.content_type,
                "ContentBytes": base64::engine::general_purpose::STANDARD.encode(&file.bytes),
            })),
        )?;
        if !saved.ok {
            return Ok(Err(if saved.error.is_empty() {
                format!("Outlook rejected attachment '{}'.", file.name)
            } else {
                saved.error
            }));
        }
        attached.push(json!({
            "name": file.name,
            "content_type": file.content_type,
            "size_bytes": file.bytes.len(),
        }));
    }
    Ok(Ok(attached))
}

fn draft_saved_label(base: &str, inline_count: usize, file_count: usize) -> String {
    match (inline_count, file_count) {
        (0, 0) => format!("{base}."),
        (n, 0) => format!("{base} with {n} inline image(s)."),
        (0, a) => format!("{base} with {a} attachment(s)."),
        (n, a) => format!("{base} with {n} inline image(s) and {a} attachment(s)."),
    }
}

fn apply_recipient_rewrites(
    list: Vec<Value>,
    rewrites: &std::collections::HashMap<String, String>,
    warnings: &mut Vec<String>,
) -> (Vec<Value>, bool) {
    if rewrites.is_empty() {
        return (list, false);
    }
    let mut changed = false;
    let out = list
        .into_iter()
        .map(|mut r| {
            let addr = js::get_str(&r, &["EmailAddress", "Address"]);
            let key = addr.trim().to_lowercase();
            if let Some(target) = rewrites.get(&key) {
                if let Some(ea) = r.get_mut("EmailAddress").and_then(Value::as_object_mut) {
                    ea.insert("Address".into(), json!(target));
                    changed = true;
                    warnings.push(format!("Rewrote recipient {addr} -> {target}."));
                }
            }
            r
        })
        .collect();
    (out, changed)
}

fn parse_address_set(value: Option<&Value>) -> HashSet<String> {
    parse_recipients(value)
        .into_iter()
        .map(|r| js::get_str(&r, &["EmailAddress", "Address"]).to_lowercase())
        .filter(|s| !s.is_empty())
        .collect()
}

pub struct ReplyArgs<'a> {
    pub account: Option<&'a Value>,
    pub id: Option<&'a Value>,
    pub body: Option<&'a Value>,
    pub body_html: Option<&'a Value>,
    pub reply_all: Option<&'a Value>,
    pub add_to: Option<&'a Value>,
    pub add_cc: Option<&'a Value>,
    pub add_bcc: Option<&'a Value>,
    pub remove_to: Option<&'a Value>,
    pub remove_cc: Option<&'a Value>,
    pub remove_bcc: Option<&'a Value>,
    pub inline_images: Option<&'a Value>,
    pub attachments: Option<&'a Value>,
    pub confirmed: bool,
}

pub fn outlook_draft_reply(ctx: &Ctx, a: ReplyArgs) -> Result<Value> {
    let message_id = normalize_string(a.id);
    if message_id.is_empty() {
        return Ok(missing_field("id", "An Outlook message id is required."));
    }
    let Some(content) = draft_content(a.body, a.body_html) else {
        return Ok(missing_field("body", "Draft text is required."));
    };
    let Some(target) = single_work_account(ctx, a.account) else {
        return Ok(pick_one_account(ctx));
    };
    let all = js::to_boolean(a.reply_all, false);
    if !a.confirmed {
        return Ok(confirmation_required(format!(
            "Confirm that Andrew wants to save a {} draft in {} Outlook.",
            if all { "reply-all" } else { "reply" },
            target.label
        )));
    }
    let prepared_files = match prepare_attachments(a.attachments) {
        Ok(files) => files,
        Err(e) => return Ok(invalid_attachment(e)),
    };
    let Some(auth) = draft_token(ctx, &target) else {
        return Ok(no_draft_token(&target));
    };
    let created = rest_write(
        ctx,
        &auth.token,
        "POST",
        &format!(
            "me/messages/{}/{}",
            enc(&message_id),
            if all { "createreplyall" } else { "createreply" }
        ),
        Some(&json!({})),
    )?;
    if !created.ok {
        return Ok(upstream_error(&target, &created, "reply_draft_failed"));
    }
    let draft = created.body.clone().unwrap_or_else(|| json!({}));
    let (merged, mut warnings) = prepend_to_body(draft.get("Body").unwrap_or(&json!({})), &content);
    // Optional extra/removed recipients and config-driven recipient rewrites;
    // anyone already on the draft is kept once.
    let mut patch = Map::new();
    patch.insert("Body".into(), merged);
    let rewrites = load_recipient_rewrites(ctx, &target.name);
    let extra_to = parse_recipients(a.add_to);
    let extra_cc = parse_recipients(a.add_cc);
    let extra_bcc = parse_recipients(a.add_bcc);
    let drop_to = parse_address_set(a.remove_to);
    let drop_cc = parse_address_set(a.remove_cc);
    let drop_bcc = parse_address_set(a.remove_bcc);
    let existing = |k: &str| {
        draft
            .get(k)
            .and_then(Value::as_array)
            .cloned()
            .unwrap_or_default()
    };
    let mut to = existing("ToRecipients");
    to.extend(extra_to.clone());
    let mut cc = existing("CcRecipients");
    cc.extend(extra_cc.clone());
    let mut bcc = existing("BccRecipients");
    bcc.extend(extra_bcc.clone());
    let (to, to_rewritten) = apply_recipient_rewrites(to, &rewrites, &mut warnings);
    let (cc, cc_rewritten) = apply_recipient_rewrites(cc, &rewrites, &mut warnings);
    let (bcc, bcc_rewritten) = apply_recipient_rewrites(bcc, &rewrites, &mut warnings);
    if !extra_to.is_empty()
        || !extra_cc.is_empty()
        || !extra_bcc.is_empty()
        || !drop_to.is_empty()
        || !drop_cc.is_empty()
        || !drop_bcc.is_empty()
        || to_rewritten
        || cc_rewritten
        || bcc_rewritten
    {
        let mut seen = HashSet::new();
        let to_filtered: Vec<Value> = to
            .into_iter()
            .filter(|r| {
                let key = js::get_str(r, &["EmailAddress", "Address"]).to_lowercase();
                !key.is_empty() && !drop_to.contains(&key) && seen.insert(key)
            })
            .collect();
        let cc_filtered: Vec<Value> = cc
            .into_iter()
            .filter(|r| {
                let key = js::get_str(r, &["EmailAddress", "Address"]).to_lowercase();
                !key.is_empty() && !drop_cc.contains(&key) && seen.insert(key)
            })
            .collect();
        let bcc_filtered: Vec<Value> = bcc
            .into_iter()
            .filter(|r| {
                let key = js::get_str(r, &["EmailAddress", "Address"]).to_lowercase();
                !key.is_empty() && !drop_bcc.contains(&key) && seen.insert(key)
            })
            .collect();
        patch.insert("ToRecipients".into(), Value::Array(to_filtered));
        patch.insert("CcRecipients".into(), Value::Array(cc_filtered));
        patch.insert("BccRecipients".into(), Value::Array(bcc_filtered));
    }
    let draft_id = js::str_or_empty(draft.get("Id"));
    let draft_id = if draft_id.is_empty() {
        "undefined".to_string()
    } else {
        draft_id
    };
    let patched = rest_write(
        ctx,
        &auth.token,
        "PATCH",
        &format!("me/messages/{}", enc(&draft_id)),
        Some(&Value::Object(patch)),
    )?;
    if !patched.ok {
        return Ok(upstream_error(&target, &patched, "reply_draft_failed"));
    }
    let saved = patched
        .body
        .clone()
        .filter(|b| !b.is_null())
        .unwrap_or_else(|| draft.clone());
    let label = if all {
        "Reply-all draft saved"
    } else {
        "Reply draft saved"
    };
    let inline_count = match attach_inline_images(ctx, &auth.token, &draft_id, a.inline_images)? {
        Err(e) => {
            return Ok(with_image_failure(
                draft_result(
                    &target,
                    &saved,
                    &format!("{label}, but an image couldn't be attached."),
                ),
                e,
            ))
        }
        Ok(n) => n,
    };
    let attached_files = match attach_files(ctx, &auth.token, &draft_id, &prepared_files)? {
        Err(e) => {
            return Ok(with_attachment_failure(
                draft_result(
                    &target,
                    &saved,
                    &format!("{label}, but a file couldn't be attached."),
                ),
                e,
            ))
        }
        Ok(files) => files,
    };
    let mut out = draft_result(
        &target,
        &saved,
        &draft_saved_label(label, inline_count, attached_files.len()),
    );
    if !attached_files.is_empty() {
        out["attachments"] = Value::Array(attached_files);
    }
    if !warnings.is_empty() {
        out["warnings"] = json!(warnings);
    }
    Ok(out)
}

pub struct NewArgs<'a> {
    pub account: Option<&'a Value>,
    pub to: Option<&'a Value>,
    pub cc: Option<&'a Value>,
    pub bcc: Option<&'a Value>,
    pub subject: Option<&'a Value>,
    pub body: Option<&'a Value>,
    pub body_html: Option<&'a Value>,
    pub inline_images: Option<&'a Value>,
    pub attachments: Option<&'a Value>,
    pub confirmed: bool,
}

pub fn outlook_draft_new(ctx: &Ctx, a: NewArgs) -> Result<Value> {
    let to = parse_recipients(a.to);
    if to.is_empty() {
        return Ok(missing_field("to", "At least one recipient is required."));
    }
    let Some(content) = draft_content(a.body, a.body_html) else {
        return Ok(missing_field("body", "Draft text is required."));
    };
    let (sanitized_html, mut warnings) = sanitize_draft_html(&js::get_str(&content, &["Content"]));
    let content = json!({
        "ContentType": "HTML",
        "Content": wrap_draft_body(&sanitized_html),
    });
    let Some(target) = single_work_account(ctx, a.account) else {
        return Ok(pick_one_account(ctx));
    };
    let rewrites = load_recipient_rewrites(ctx, &target.name);
    let (to, _) = apply_recipient_rewrites(to, &rewrites, &mut warnings);
    let (cc_raw, _) = apply_recipient_rewrites(parse_recipients(a.cc), &rewrites, &mut warnings);
    let (bcc_raw, _) = apply_recipient_rewrites(parse_recipients(a.bcc), &rewrites, &mut warnings);
    let mut seen: HashSet<String> = HashSet::new();
    let to: Vec<Value> = to
        .into_iter()
        .filter(|r| seen.insert(js::get_str(r, &["EmailAddress", "Address"]).to_lowercase()))
        .collect();
    let cc: Vec<Value> = cc_raw
        .into_iter()
        .filter(|r| seen.insert(js::get_str(r, &["EmailAddress", "Address"]).to_lowercase()))
        .collect();
    let bcc: Vec<Value> = bcc_raw
        .into_iter()
        .filter(|r| seen.insert(js::get_str(r, &["EmailAddress", "Address"]).to_lowercase()))
        .collect();
    if !a.confirmed {
        return Ok(confirmation_required(format!(
            "Confirm that Andrew wants to save a new draft in {} Outlook.",
            target.label
        )));
    }
    let prepared_files = match prepare_attachments(a.attachments) {
        Ok(files) => files,
        Err(e) => return Ok(invalid_attachment(e)),
    };
    let Some(auth) = draft_token(ctx, &target) else {
        return Ok(no_draft_token(&target));
    };
    let subject = normalize_string(a.subject);
    if subject.trim_start().to_ascii_lowercase().starts_with("re:") {
        warnings.push(
            "Subject starts with 'Re:': draft-new starts an unthreaded message without quoting the original. Use 'draft-reply --id <MESSAGE_ID> --reply-all' (with --add-to / --add-cc to add recipients) to keep the reply threaded."
                .into(),
        );
    }
    // POST /me/messages saves the message to Drafts without sending it.
    let created = rest_write(
        ctx,
        &auth.token,
        "POST",
        "me/messages",
        Some(&json!({
            "Subject": subject,
            "Body": content,
            "ToRecipients": to,
            "CcRecipients": cc,
            "BccRecipients": bcc,
        })),
    )?;
    if !created.ok {
        return Ok(upstream_error(&target, &created, "new_draft_failed"));
    }
    let draft = created
        .body
        .clone()
        .filter(|b| !b.is_null())
        .unwrap_or_else(|| json!({}));
    let id = js::str_or_empty(draft.get("Id"));
    let id = if id.is_empty() {
        "undefined".to_string()
    } else {
        id
    };
    let inline_count = match attach_inline_images(ctx, &auth.token, &id, a.inline_images)? {
        Err(e) => {
            return Ok(with_image_failure(
                draft_result(
                    &target,
                    &draft,
                    "Draft saved, but an image couldn't be attached.",
                ),
                e,
            ))
        }
        Ok(n) => n,
    };
    let attached_files = match attach_files(ctx, &auth.token, &id, &prepared_files)? {
        Err(e) => {
            return Ok(with_attachment_failure(
                draft_result(
                    &target,
                    &draft,
                    "Draft saved, but a file couldn't be attached.",
                ),
                e,
            ))
        }
        Ok(files) => files,
    };
    let mut out = draft_result(
        &target,
        &draft,
        &draft_saved_label("Draft saved", inline_count, attached_files.len()),
    );
    if !attached_files.is_empty() {
        out["attachments"] = Value::Array(attached_files);
    }
    if !warnings.is_empty() {
        out["warnings"] = json!(warnings);
    }
    Ok(out)
}

/// Moves a draft to Deleted Items (recoverable). Anything that isn't a draft is refused.
pub fn outlook_delete_draft(
    ctx: &Ctx,
    account: Option<&Value>,
    id: Option<&Value>,
    confirmed: bool,
) -> Result<Value> {
    let message_id = normalize_string(id);
    if message_id.is_empty() {
        return Ok(missing_field("id", "An Outlook draft id is required."));
    }
    let Some(target) = single_work_account(ctx, account) else {
        return Ok(pick_one_account(ctx));
    };
    if !confirmed {
        return Ok(confirmation_required(format!(
            "Confirm that Andrew wants to delete a draft in {} Outlook.",
            target.label
        )));
    }
    let Some(auth) = draft_token(ctx, &target) else {
        return Ok(no_draft_token(&target));
    };
    let path = format!("me/messages/{}", enc(&message_id));
    let found = rest_write(
        ctx,
        &auth.token,
        "GET",
        &format!("{path}?$select=Subject,IsDraft"),
        None,
    )?;
    if !found.ok {
        return Ok(upstream_error(&target, &found, "delete_draft_failed"));
    }
    let body = found.body.clone().unwrap_or(Value::Null);
    if body.get("IsDraft") != Some(&json!(true)) {
        return Ok(json!({
            "ok": false,
            "status": "not_a_draft",
            "account": target.label,
            "answer_text": "That message isn't a draft, so it was left alone.",
        }));
    }
    let moved = rest_write(
        ctx,
        &auth.token,
        "POST",
        &format!("{path}/move"),
        Some(&json!({ "DestinationId": "DeletedItems" })),
    )?;
    if !moved.ok {
        return Ok(upstream_error(&target, &moved, "delete_draft_failed"));
    }
    Ok(json!({
        "ok": true,
        "status": "draft_deleted",
        "account": target.label,
        "subject": js::get_str(&body, &["Subject"]),
        "answer_text": format!("Draft moved to {} Outlook Deleted Items.", target.label),
    }))
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn send_paths_are_refused() {
        let ctx = Ctx::with_vars([("OUTLOOK_REST_BASE_URL", "http://127.0.0.1:9")]);
        for p in [
            "me/messages/X/send",
            "me/messages/X/SEND",
            "me/messages/X/send?y=1",
        ] {
            let r = rest_write(&ctx, "t", "POST", p, Some(&json!({})));
            assert!(
                r.unwrap_err().to_string().contains("Refusing to send"),
                "{p}"
            );
        }
    }

    #[test]
    fn recipients_parse() {
        let r = parse_recipients(Some(&json!(
            "Oscar Buitrago <oscar@contoso.com>, dia@contoso.com; nope"
        )));
        assert_eq!(
            r,
            vec![
                json!({"EmailAddress": {"Address": "oscar@contoso.com", "Name": "Oscar Buitrago"}}),
                json!({"EmailAddress": {"Address": "dia@contoso.com"}}),
            ]
        );
    }

    #[test]
    fn prepend_wraps_reply_without_hardcoded_color_and_shrinks_word_images() {
        let existing = json!({
            "ContentType": "HTML",
            "Content": "<html><body><img width=\"133\" height=\"113\" src=\"cid:logo\"><img border=\"0\" width=\"2880\" height=\"1801\" src=\"cid:shot\" style=\"width:30.0in; height:18.7583in\"></body></html>"
        });
        let content = json!({ "ContentType": "HTML", "Content": "<p>Hi Dia,</p>" });
        let (merged, warnings) = prepend_to_body(&existing, &content);
        assert!(warnings.is_empty());
        let html = merged["Content"].as_str().unwrap();
        assert!(html.contains("font-family:Aptos"));
        assert!(!html.contains("color:rgb(0,0,0)"));
        assert!(html.contains(r#"<div id="appendonsend"></div>"#));
        // Small signature logo stays untouched
        assert!(html.contains(r#"width="133""#));
        // Oversized Word screenshot is normalized to fluid max-width:100%
        assert!(!html.contains("2880"));
        assert!(!html.contains("30.0in"));
        assert!(html.contains("max-width:100%; height:auto;"));
    }

    #[test]
    fn sanitize_strips_dark_mode_colors_and_style_blocks_and_warns_on_em_dash() {
        let input = r#"<style>p { color: red; }</style><div style="color: #111827; background-color: #ffffff; font-size: 14px;"><p>Meeting at 12:00 PM — see screenshot</p><img src="https://example.com/a.png" width="2880" /></div>"#;
        let (clean, warnings) = sanitize_draft_html(input);
        assert!(!clean.contains("<style"));
        assert!(!clean.contains("#111827"));
        assert!(!clean.contains("#ffffff"));
        assert!(clean.contains("font-size: 14px"));
        assert!(clean.contains("max-width:100%; height:auto;"));
        assert!(!clean.contains("2880"));
        assert_eq!(warnings.len(), 4);
    }

    #[test]
    fn recipient_rewrites_map_old_addresses_and_emit_warnings() {
        let mut rewrites = std::collections::HashMap::new();
        rewrites.insert("neill@old.example".into(), "neill@new.example".into());
        let list = vec![
            json!({"EmailAddress": {"Address": "NEILL@OLD.EXAMPLE", "Name": "Neill"}}),
            json!({"EmailAddress": {"Address": "keep@new.example"}}),
        ];
        let mut warnings = Vec::new();
        let (updated, changed) = apply_recipient_rewrites(list, &rewrites, &mut warnings);
        assert!(changed);
        assert_eq!(
            updated[0]["EmailAddress"]["Address"],
            json!("neill@new.example")
        );
        assert_eq!(updated[0]["EmailAddress"]["Name"], json!("Neill"));
        assert_eq!(
            updated[1]["EmailAddress"]["Address"],
            json!("keep@new.example")
        );
        assert_eq!(warnings.len(), 1);
        assert!(warnings[0].contains("neill@new.example"));
    }
}
