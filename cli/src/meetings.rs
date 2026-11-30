//! Calendar meeting creation through the Outlook REST API (`POST /api/v2.0/me/events`).
//! Supports required/optional attendees, start date/time, duration, description, optional
//! location, and Microsoft Teams meeting links (enabled by default). Requires `--yes`.
//! All wall-clock times are US Eastern (`America/New_York`).

use crate::accounts::{
    get_account, list_accounts, resolve_account_alias, resolve_alias_str, Account,
};
use crate::ctx::Ctx;
use crate::drafts::{parse_recipients, rest_write, text_to_html};
use crate::js::{self, normalize_string};
use crate::outlook::{account_names, missing_field, safe_get_best_token, Auth, Resp, ET_TIMEZONE};
use anyhow::Result;
use chrono::{Duration, NaiveDateTime};
use serde_json::{json, Map, Value};
use std::collections::HashSet;

const WINDOWS_TZ: &str = "Eastern Standard Time";
const DEFAULT_DURATION_MINUTES: i64 = 30;
const MIN_DURATION_MINUTES: i64 = 5;
const MAX_DURATION_MINUTES: i64 = 480;

pub struct MeetingArgs<'a> {
    pub account: Option<&'a Value>,
    pub subject: Option<&'a Value>,
    pub start: Option<&'a Value>,
    pub duration: Option<&'a Value>,
    pub required: Option<&'a Value>,
    pub optional: Option<&'a Value>,
    pub description: Option<&'a Value>,
    pub description_html: Option<&'a Value>,
    pub location: Option<&'a Value>,
    pub teams: Option<&'a Value>,
    pub confirmed: bool,
}

fn meeting_account(ctx: &Ctx, account: Option<&Value>, attendees: &[String]) -> Option<Account> {
    let named = normalize_string(account);
    if !named.is_empty() && named.to_lowercase() != "all" {
        return resolve_account_alias(ctx, account).and_then(|k| get_account(ctx, &k));
    }
    let all = list_accounts(ctx);
    for email in attendees {
        let domain = email.rsplit('@').next().unwrap_or(email);
        if let Some(key) = resolve_alias_str(ctx, domain) {
            return get_account(ctx, &key);
        }
    }
    if all.len() == 1 {
        all.into_iter().next()
    } else {
        None
    }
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

fn calendar_write_token(ctx: &Ctx, target: &Account) -> Option<Auth> {
    safe_get_best_token(ctx, target, "calendar_write")
        .ok()
        .flatten()
}

fn no_calendar_token(target: &Account) -> Value {
    json!({
        "ok": false,
        "status": "needs_sign_in",
        "account": target.label,
        "answer_text": format!(
            "The {} Outlook session has no token that can book meetings (Calendars.ReadWrite). Run outlook-web-cli auth status, then sign in again (outlook-web-cli auth chrome or auth cookies).",
            target.label
        ),
    })
}

fn upstream_error(target: &Account, res: &Resp) -> Value {
    json!({
        "ok": false,
        "status": "meeting_create_failed",
        "account": target.label,
        "upstream_http_status": res.status,
        "upstream_error": res.error.chars().take(300).collect::<String>(),
        "answer_text": "Outlook didn't create the meeting.",
    })
}

/// Parses `YYYY-MM-DDTHH:MM`, `YYYY-MM-DD HH:MM`, `YYYY-MM-DDTHH:MM:SS`, or `YYYY-MM-DD HH:MM:SS`.
fn parse_start(raw: &str) -> Option<NaiveDateTime> {
    let s = raw.trim();
    for fmt in [
        "%Y-%m-%dT%H:%M",
        "%Y-%m-%d %H:%M",
        "%Y-%m-%dT%H:%M:%S",
        "%Y-%m-%d %H:%M:%S",
    ] {
        if let Ok(dt) = NaiveDateTime::parse_from_str(s, fmt) {
            return Some(dt);
        }
    }
    None
}

fn parse_duration(v: Option<&Value>) -> std::result::Result<i64, Value> {
    let Some(val) = v else {
        return Ok(DEFAULT_DURATION_MINUTES);
    };
    if val.is_null() {
        return Ok(DEFAULT_DURATION_MINUTES);
    }
    let parsed = match val {
        Value::Number(n) => n.as_i64(),
        Value::String(s) => {
            let t = s.trim();
            if t.is_empty() {
                return Ok(DEFAULT_DURATION_MINUTES);
            }
            t.parse::<i64>().ok()
        }
        _ => None,
    };
    match parsed {
        Some(m) if (MIN_DURATION_MINUTES..=MAX_DURATION_MINUTES).contains(&m) => Ok(m),
        _ => Err(json!({
            "ok": false,
            "status": "invalid_duration",
            "message": format!("--duration must be an integer between {MIN_DURATION_MINUTES} and {MAX_DURATION_MINUTES} minutes."),
            "answer_text": format!("Duration must be between {MIN_DURATION_MINUTES} and {MAX_DURATION_MINUTES} minutes."),
        })),
    }
}

/// Parses `--teams` (defaults to `true` when omitted or null). Accepts true/false/yes/no/1/0.
fn parse_teams(v: Option<&Value>) -> std::result::Result<bool, Value> {
    let Some(val) = v else {
        return Ok(true);
    };
    match val {
        Value::Null => Ok(true),
        Value::Bool(b) => Ok(*b),
        Value::String(s) => match s.trim().to_lowercase().as_str() {
            "" | "true" | "yes" | "y" | "1" | "on" => Ok(true),
            "false" | "no" | "n" | "0" | "off" => Ok(false),
            other => Err(json!({
                "ok": false,
                "status": "invalid_teams",
                "message": format!("--teams must be yes/no or true/false (got '{other}')."),
                "answer_text": format!("--teams must be yes/no or true/false (got '{other}')."),
            })),
        },
        _ => Err(json!({
            "ok": false,
            "status": "invalid_teams",
            "message": "--teams must be yes/no or true/false.",
            "answer_text": "--teams must be yes/no or true/false.",
        })),
    }
}

fn meeting_body(description: Option<&Value>, description_html: Option<&Value>) -> Option<Value> {
    let html = normalize_string(description_html);
    if !html.is_empty() {
        return Some(json!({ "ContentType": "HTML", "Content": html }));
    }
    let text = normalize_string(description);
    if text.is_empty() {
        return None;
    }
    Some(json!({ "ContentType": "HTML", "Content": text_to_html(&text) }))
}

fn build_attendees(
    required: Option<&Value>,
    optional: Option<&Value>,
) -> (Vec<Value>, Vec<String>, Vec<String>) {
    let mut seen: HashSet<String> = HashSet::new();
    let mut attendees = Vec::new();
    let mut req_addrs = Vec::new();
    let mut opt_addrs = Vec::new();

    for r in parse_recipients(required) {
        let addr = js::get_str(&r, &["EmailAddress", "Address"]);
        let key = addr.to_lowercase();
        if !key.is_empty() && seen.insert(key) {
            req_addrs.push(addr);
            attendees.push(json!({
                "EmailAddress": r["EmailAddress"],
                "Type": "Required",
            }));
        }
    }
    for r in parse_recipients(optional) {
        let addr = js::get_str(&r, &["EmailAddress", "Address"]);
        let key = addr.to_lowercase();
        if !key.is_empty() && seen.insert(key) {
            opt_addrs.push(addr);
            attendees.push(json!({
                "EmailAddress": r["EmailAddress"],
                "Type": "Optional",
            }));
        }
    }
    (attendees, req_addrs, opt_addrs)
}

fn attendees_out(list: Option<&Value>, kind: &str) -> Vec<Value> {
    list.and_then(Value::as_array)
        .into_iter()
        .flatten()
        .filter(|a| js::get_str(a, &["Type"]).eq_ignore_ascii_case(kind))
        .map(|a| {
            json!({
                "name": js::get_str(a, &["EmailAddress", "Name"]),
                "address": js::get_str(a, &["EmailAddress", "Address"]),
            })
        })
        .collect()
}

pub fn outlook_meeting_new(ctx: &Ctx, a: MeetingArgs) -> Result<Value> {
    let subject = normalize_string(a.subject);
    if subject.is_empty() {
        return Ok(missing_field("subject", "Give a meeting --subject."));
    }
    let start_raw = normalize_string(a.start);
    if start_raw.is_empty() {
        return Ok(missing_field(
            "start",
            "Give a --start date and time in Eastern Time, e.g. 2026-12-01T12:00.",
        ));
    }
    let Some(start_dt) = parse_start(&start_raw) else {
        return Ok(json!({
            "ok": false,
            "status": "invalid_start",
            "message": format!("Could not parse --start '{start_raw}'. Use YYYY-MM-DDTHH:MM (e.g. 2026-12-01T12:00) in Eastern Time."),
            "answer_text": format!("Invalid start time '{start_raw}'. Use YYYY-MM-DDTHH:MM in Eastern Time."),
        }));
    };
    let duration_minutes = match parse_duration(a.duration) {
        Ok(m) => m,
        Err(v) => return Ok(v),
    };
    let include_teams = match parse_teams(a.teams) {
        Ok(b) => b,
        Err(v) => return Ok(v),
    };

    let (attendees_json, req_addrs, opt_addrs) = build_attendees(a.required, a.optional);
    let all_addrs: Vec<String> = req_addrs.iter().chain(opt_addrs.iter()).cloned().collect();
    let Some(target) = meeting_account(ctx, a.account, &all_addrs) else {
        return Ok(pick_one_account(ctx));
    };

    let end_dt = start_dt + Duration::minutes(duration_minutes);
    let start_str = start_dt.format("%Y-%m-%dT%H:%M:%S").to_string();
    let end_str = end_dt.format("%Y-%m-%dT%H:%M:%S").to_string();
    let start_short = start_dt.format("%Y-%m-%d %H:%M").to_string();
    let end_short = end_dt.format("%H:%M").to_string();

    if !a.confirmed {
        let mut who_parts = Vec::new();
        if !req_addrs.is_empty() {
            who_parts.push(format!("required: {}", req_addrs.join(", ")));
        }
        if !opt_addrs.is_empty() {
            who_parts.push(format!("optional: {}", opt_addrs.join(", ")));
        }
        let who = if who_parts.is_empty() {
            "no attendees".to_string()
        } else {
            who_parts.join("; ")
        };
        let teams_txt = if include_teams {
            "with a Microsoft Teams link"
        } else {
            "without a Microsoft Teams link"
        };
        let msg = format!(
            "Nothing was booked yet. Pass --yes to create \"{subject}\" on {} ({start_short}-{end_short} ET, {duration_minutes} min, {who}, {teams_txt}).",
            target.label
        );
        return Ok(json!({
            "ok": false,
            "status": "confirmation_required",
            "account": target.label,
            "subject": subject,
            "start": start_str,
            "end": end_str,
            "duration_minutes": duration_minutes,
            "timezone": ET_TIMEZONE,
            "required": req_addrs,
            "optional": opt_addrs,
            "teams": include_teams,
            "message": msg,
            "answer_text": msg,
        }));
    }

    let Some(auth) = calendar_write_token(ctx, &target) else {
        return Ok(no_calendar_token(&target));
    };

    let mut payload = Map::new();
    payload.insert("Subject".into(), json!(subject));
    payload.insert(
        "Start".into(),
        json!({ "DateTime": start_str, "TimeZone": WINDOWS_TZ }),
    );
    payload.insert(
        "End".into(),
        json!({ "DateTime": end_str, "TimeZone": WINDOWS_TZ }),
    );
    if !attendees_json.is_empty() {
        payload.insert("Attendees".into(), Value::Array(attendees_json));
    }
    if let Some(body) = meeting_body(a.description, a.description_html) {
        payload.insert("Body".into(), body);
    }
    let location = normalize_string(a.location);
    if !location.is_empty() {
        payload.insert("Location".into(), json!({ "DisplayName": location }));
    }
    payload.insert("IsOnlineMeeting".into(), json!(include_teams));
    if include_teams {
        payload.insert("OnlineMeetingProvider".into(), json!("TeamsForBusiness"));
    }

    let res = rest_write(
        ctx,
        &auth.token,
        "POST",
        "me/events",
        Some(&Value::Object(payload)),
    )?;
    if !res.ok {
        return Ok(upstream_error(&target, &res));
    }
    let ev = res.body.unwrap_or_else(|| json!({}));
    let join_url = {
        let nested = js::get_str(&ev, &["OnlineMeeting", "JoinUrl"]);
        if !nested.is_empty() {
            nested
        } else {
            js::get_str(&ev, &["OnlineMeetingUrl"])
        }
    };
    let is_online = ev
        .get("IsOnlineMeeting")
        .and_then(Value::as_bool)
        .unwrap_or(include_teams);
    let provider = js::get_str(&ev, &["OnlineMeetingProvider"]);
    let ev_subject = {
        let s = js::get_str(&ev, &["Subject"]);
        if s.is_empty() {
            subject
        } else {
            s
        }
    };
    let ev_location = js::get_str(&ev, &["Location", "DisplayName"]);
    let web_link = js::get_str(&ev, &["WebLink"]);

    let teams_note = if is_online {
        if !join_url.is_empty() {
            " with a Microsoft Teams link"
        } else {
            " (Microsoft Teams meeting)"
        }
    } else {
        ""
    };
    let answer = format!(
        "Booked \"{ev_subject}\" on {} for {start_short}-{end_short} ET ({duration_minutes} min){teams_note}.",
        target.label
    );

    Ok(json!({
        "ok": true,
        "status": "meeting_created",
        "account": target.label,
        "id": js::get_str(&ev, &["Id"]),
        "subject": ev_subject,
        "start": start_str,
        "end": end_str,
        "duration_minutes": duration_minutes,
        "timezone": ET_TIMEZONE,
        "required": attendees_out(ev.get("Attendees"), "Required"),
        "optional": attendees_out(ev.get("Attendees"), "Optional"),
        "location": ev_location,
        "is_online_meeting": is_online,
        "online_meeting_provider": provider,
        "join_url": join_url,
        "web_link": web_link,
        "answer_text": answer,
    }))
}
