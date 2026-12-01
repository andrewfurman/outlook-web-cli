//! Calendar meeting creation and cancellation through the Outlook REST API
//! (`POST /api/v2.0/me/events` and `POST /api/v2.0/me/events/{id}/cancel`).
//! Supports single and recurring meetings, required/optional attendees, start date/time,
//! duration, description, optional location, Microsoft Teams links (enabled by default),
//! and canceling a single event, a single occurrence of a series, or a series master.
//! Requires `--yes`. All wall-clock times are US Eastern (`America/New_York`).

use crate::accounts::{
    get_account, list_accounts, resolve_account_alias, resolve_alias_str, Account,
};
use crate::ctx::Ctx;
use crate::drafts::{parse_recipients, rest_write, text_to_html};
use crate::js::{self, normalize_string};
use crate::outlook::{
    account_names, api_url, enc, missing_field, rest_base, safe_get_best_token, send, Auth, Resp,
    DEFAULT_TIMEOUT, ET_TIMEZONE,
};
use anyhow::Result;
use chrono::{Datelike, Duration, NaiveDate, NaiveDateTime, Weekday};
use serde_json::{json, Map, Value};
use std::collections::HashSet;

const WINDOWS_TZ: &str = "Eastern Standard Time";
const DEFAULT_DURATION_MINUTES: i64 = 30;
const MIN_DURATION_MINUTES: i64 = 5;
const MAX_DURATION_MINUTES: i64 = 480;
const MAX_INTERVAL: i64 = 99;
const MAX_COUNT: i64 = 999;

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
    pub repeat: Option<&'a Value>,
    pub interval: Option<&'a Value>,
    pub days: Option<&'a Value>,
    pub until: Option<&'a Value>,
    pub count: Option<&'a Value>,
    pub confirmed: bool,
}

pub struct CancelArgs<'a> {
    pub account: Option<&'a Value>,
    pub id: Option<&'a Value>,
    pub comment: Option<&'a Value>,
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
            "The {} Outlook session has no token that can manage meetings (Calendars.ReadWrite). Run outlook-web-cli auth status, then sign in again (outlook-web-cli auth chrome or auth cookies).",
            target.label
        ),
    })
}

fn upstream_error(target: &Account, status: &str, answer: &str, res: &Resp) -> Value {
    json!({
        "ok": false,
        "status": status,
        "account": target.label,
        "upstream_http_status": res.status,
        "upstream_error": res.error.chars().take(300).collect::<String>(),
        "answer_text": answer,
    })
}

fn invalid_recurrence(msg: impl Into<String>) -> Value {
    let msg = msg.into();
    json!({
        "ok": false,
        "status": "invalid_recurrence",
        "message": msg,
        "answer_text": msg,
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

fn parse_optional_int(v: Option<&Value>) -> std::result::Result<Option<i64>, ()> {
    let Some(val) = v else {
        return Ok(None);
    };
    if val.is_null() {
        return Ok(None);
    }
    match val {
        Value::Number(n) => n.as_i64().map(Some).ok_or(()),
        Value::String(s) => {
            let t = s.trim();
            if t.is_empty() {
                Ok(None)
            } else {
                t.parse::<i64>().map(Some).map_err(|_| ())
            }
        }
        _ => Err(()),
    }
}

fn parse_duration(v: Option<&Value>) -> std::result::Result<i64, Value> {
    match parse_optional_int(v) {
        Ok(None) => Ok(DEFAULT_DURATION_MINUTES),
        Ok(Some(m)) if (MIN_DURATION_MINUTES..=MAX_DURATION_MINUTES).contains(&m) => Ok(m),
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

fn weekday_name(w: Weekday) -> &'static str {
    match w {
        Weekday::Sun => "Sunday",
        Weekday::Mon => "Monday",
        Weekday::Tue => "Tuesday",
        Weekday::Wed => "Wednesday",
        Weekday::Thu => "Thursday",
        Weekday::Fri => "Friday",
        Weekday::Sat => "Saturday",
    }
}

fn parse_weekday(token: &str) -> Option<&'static str> {
    match token.trim().to_lowercase().as_str() {
        "sun" | "sunday" => Some("Sunday"),
        "mon" | "monday" => Some("Monday"),
        "tue" | "tues" | "tuesday" => Some("Tuesday"),
        "wed" | "wednesday" => Some("Wednesday"),
        "thu" | "thur" | "thurs" | "thursday" => Some("Thursday"),
        "fri" | "friday" => Some("Friday"),
        "sat" | "saturday" => Some("Saturday"),
        _ => None,
    }
}

fn parse_days(v: Option<&Value>) -> std::result::Result<Vec<String>, Value> {
    let Some(val) = v else {
        return Ok(Vec::new());
    };
    if val.is_null() {
        return Ok(Vec::new());
    }
    let raw_items: Vec<String> = match val {
        Value::Array(arr) => arr
            .iter()
            .map(|x| js::string(x).trim().to_string())
            .filter(|s| !s.is_empty())
            .collect(),
        other => js::string(other)
            .split([',', ';'])
            .map(|s| s.trim().to_string())
            .filter(|s| !s.is_empty())
            .collect(),
    };
    let mut out = Vec::new();
    let mut seen = HashSet::new();
    for item in raw_items {
        let Some(name) = parse_weekday(&item) else {
            return Err(invalid_recurrence(format!(
                "Unknown weekday '{item}' in --days. Use Sunday..Saturday (or sun..sat)."
            )));
        };
        if seen.insert(name) {
            out.push(name.to_string());
        }
    }
    Ok(out)
}

struct RecurrenceSpec {
    payload: Value,
    summary: String,
}

fn build_recurrence(
    start_dt: NaiveDateTime,
    repeat: Option<&Value>,
    interval: Option<&Value>,
    days: Option<&Value>,
    until: Option<&Value>,
    count: Option<&Value>,
) -> std::result::Result<Option<RecurrenceSpec>, Value> {
    let is_present = |v: Option<&Value>| match v {
        None | Some(Value::Null) => false,
        Some(Value::String(s)) => !s.trim().is_empty(),
        Some(_) => true,
    };
    let repeat_raw = normalize_string(repeat).to_lowercase();
    let has_interval = is_present(interval);
    let days_list = parse_days(days)?;
    let until_raw = normalize_string(until);
    let has_count = is_present(count);

    if repeat_raw.is_empty() {
        if has_interval || !days_list.is_empty() || !until_raw.is_empty() || has_count {
            return Err(invalid_recurrence(
                "Pass --repeat daily|weekly|monthly when using --interval, --days, --until, or --count.",
            ));
        }
        return Ok(None);
    }

    let step = match parse_optional_int(interval) {
        Ok(None) => 1,
        Ok(Some(n)) if (1..=MAX_INTERVAL).contains(&n) => n,
        _ => {
            return Err(invalid_recurrence(format!(
                "--interval must be an integer between 1 and {MAX_INTERVAL}."
            )))
        }
    };

    if !until_raw.is_empty() && has_count {
        return Err(invalid_recurrence(
            "Use either --until or --count, not both.",
        ));
    }

    let start_date = start_dt.date();
    let start_date_str = start_date.format("%Y-%m-%d").to_string();

    let (pattern, pattern_summary) = match repeat_raw.as_str() {
        "daily" => {
            if !days_list.is_empty() {
                return Err(invalid_recurrence(
                    "--days is only valid with --repeat weekly.",
                ));
            }
            let summary = if step == 1 {
                "daily".to_string()
            } else {
                format!("every {step} days")
            };
            (
                json!({
                    "Type": "Daily",
                    "Interval": step,
                }),
                summary,
            )
        }
        "weekly" => {
            let days_of_week = if days_list.is_empty() {
                vec![weekday_name(start_date.weekday()).to_string()]
            } else {
                days_list
            };
            let days_text = days_of_week.join(", ");
            let summary = if step == 1 {
                format!("weekly on {days_text}")
            } else {
                format!("every {step} weeks on {days_text}")
            };
            (
                json!({
                    "Type": "Weekly",
                    "Interval": step,
                    "DaysOfWeek": days_of_week,
                    "FirstDayOfWeek": "Sunday",
                }),
                summary,
            )
        }
        "monthly" => {
            if !days_list.is_empty() {
                return Err(invalid_recurrence(
                    "--days is only valid with --repeat weekly.",
                ));
            }
            let dom = start_date.day();
            let summary = if step == 1 {
                format!("monthly on day {dom}")
            } else {
                format!("every {step} months on day {dom}")
            };
            (
                json!({
                    "Type": "AbsoluteMonthly",
                    "Interval": step,
                    "DayOfMonth": dom,
                }),
                summary,
            )
        }
        other => {
            return Err(invalid_recurrence(format!(
                "--repeat must be daily, weekly, or monthly (got '{other}')."
            )))
        }
    };

    let (range, range_summary) = if !until_raw.is_empty() {
        let Ok(end_date) = NaiveDate::parse_from_str(&until_raw, "%Y-%m-%d") else {
            return Err(invalid_recurrence(format!(
                "Could not parse --until '{until_raw}'. Use YYYY-MM-DD."
            )));
        };
        if end_date < start_date {
            return Err(invalid_recurrence(format!(
                "--until ({until_raw}) must be on or after the start date ({start_date_str})."
            )));
        }
        (
            json!({
                "Type": "EndDate",
                "StartDate": start_date_str,
                "EndDate": until_raw,
                "RecurrenceTimeZone": WINDOWS_TZ,
            }),
            format!("until {until_raw}"),
        )
    } else if has_count {
        let n = match parse_optional_int(count) {
            Ok(Some(n)) if (1..=MAX_COUNT).contains(&n) => n,
            _ => {
                return Err(invalid_recurrence(format!(
                    "--count must be an integer between 1 and {MAX_COUNT}."
                )))
            }
        };
        (
            json!({
                "Type": "Numbered",
                "StartDate": start_date_str,
                "NumberOfOccurrences": n,
                "RecurrenceTimeZone": WINDOWS_TZ,
            }),
            if n == 1 {
                "1 occurrence".to_string()
            } else {
                format!("{n} occurrences")
            },
        )
    } else {
        (
            json!({
                "Type": "NoEnd",
                "StartDate": start_date_str,
                "RecurrenceTimeZone": WINDOWS_TZ,
            }),
            "no end date".to_string(),
        )
    };

    Ok(Some(RecurrenceSpec {
        payload: json!({
            "Pattern": pattern,
            "Range": range,
        }),
        summary: format!("repeats {pattern_summary} ({range_summary})"),
    }))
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
    let recurrence =
        match build_recurrence(start_dt, a.repeat, a.interval, a.days, a.until, a.count) {
            Ok(r) => r,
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
        let recur_txt = recurrence
            .as_ref()
            .map(|r| format!(", {}", r.summary))
            .unwrap_or_default();
        let msg = format!(
            "Nothing was booked yet. Pass --yes to create \"{subject}\" on {} ({start_short}-{end_short} ET, {duration_minutes} min{recur_txt}, {who}, {teams_txt}).",
            target.label
        );
        let mut out = json!({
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
        });
        if let Some(ref r) = recurrence {
            out["recurrence"] = r.payload.clone();
        }
        return Ok(out);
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
    if let Some(ref r) = recurrence {
        payload.insert("Recurrence".into(), r.payload.clone());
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
        return Ok(upstream_error(
            &target,
            "meeting_create_failed",
            "Outlook didn't create the meeting.",
            &res,
        ));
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
    let ev_type = {
        let t = js::get_str(&ev, &["Type"]);
        if !t.is_empty() {
            t
        } else if recurrence.is_some() {
            "SeriesMaster".to_string()
        } else {
            "SingleInstance".to_string()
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
    let recur_note = recurrence
        .as_ref()
        .map(|r| format!(", {}", r.summary))
        .unwrap_or_default();
    let answer = format!(
        "Booked \"{ev_subject}\" on {} for {start_short}-{end_short} ET ({duration_minutes} min{recur_note}){teams_note}.",
        target.label
    );

    let mut out = json!({
        "ok": true,
        "status": "meeting_created",
        "account": target.label,
        "id": js::get_str(&ev, &["Id"]),
        "event_type": ev_type,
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
    });
    if let Some(ref r) = recurrence {
        out["recurrence"] = ev
            .get("Recurrence")
            .filter(|v| !v.is_null())
            .cloned()
            .unwrap_or_else(|| r.payload.clone());
    }
    Ok(out)
}

fn rest_get_event(ctx: &Ctx, token: &str, id: &str) -> Result<Resp> {
    let url = api_url(
        &rest_base(ctx),
        &format!("/api/v2.0/me/events/{}", enc(id)),
        &[(
            "$select",
            "Id,Subject,Start,End,Type,IsOrganizer,IsCancelled".to_string(),
        )],
    )?;
    let req = ctx
        .http
        .get(url)
        .header("authorization", format!("Bearer {token}"))
        .header("accept", "application/json")
        .header("prefer", format!("outlook.timezone=\"{ET_TIMEZONE}\""));
    send(req, DEFAULT_TIMEOUT, "outlook_rest")
}

pub fn outlook_meeting_cancel(ctx: &Ctx, a: CancelArgs) -> Result<Value> {
    let id = normalize_string(a.id);
    if id.is_empty() {
        return Ok(missing_field(
            "id",
            "Give the event or occurrence --id (from `outlook-web-cli agenda`).",
        ));
    }
    let Some(target) = meeting_account(ctx, a.account, &[]) else {
        return Ok(pick_one_account(ctx));
    };
    let comment = normalize_string(a.comment);

    if !a.confirmed {
        let note_txt = if comment.is_empty() {
            "with no cancellation note".to_string()
        } else {
            format!("with note \"{comment}\"")
        };
        let msg = format!(
            "Nothing was canceled yet. Pass --yes to cancel event {id} on {} ({note_txt}).",
            target.label
        );
        return Ok(json!({
            "ok": false,
            "status": "confirmation_required",
            "account": target.label,
            "id": id,
            "comment": comment,
            "message": msg,
            "answer_text": msg,
        }));
    }

    let Some(auth) = calendar_write_token(ctx, &target) else {
        return Ok(no_calendar_token(&target));
    };

    let get_res = rest_get_event(ctx, &auth.token, &id)?;
    if !get_res.ok {
        if get_res.status == 404 {
            return Ok(json!({
                "ok": false,
                "status": "meeting_not_found",
                "account": target.label,
                "id": id,
                "answer_text": format!("Event {id} was not found on {}.", target.label),
            }));
        }
        return Ok(upstream_error(
            &target,
            "meeting_lookup_failed",
            "Outlook didn't return the meeting details.",
            &get_res,
        ));
    }
    let ev = get_res.body.unwrap_or_else(|| json!({}));
    if ev.get("IsOrganizer") == Some(&json!(false)) {
        return Ok(json!({
            "ok": false,
            "status": "not_organizer",
            "account": target.label,
            "id": id,
            "subject": js::get_str(&ev, &["Subject"]),
            "answer_text": "Only the meeting organizer can cancel this event.",
        }));
    }

    let cancel_payload = if comment.is_empty() {
        json!({})
    } else {
        json!({ "Comment": comment })
    };
    let cancel_res = rest_write(
        ctx,
        &auth.token,
        "POST",
        &format!("me/events/{}/cancel", enc(&id)),
        Some(&cancel_payload),
    )?;
    if !cancel_res.ok {
        return Ok(upstream_error(
            &target,
            "meeting_cancel_failed",
            "Outlook didn't cancel the meeting.",
            &cancel_res,
        ));
    }

    let subject = js::get_str(&ev, &["Subject"]);
    let start = js::get_str(&ev, &["Start", "DateTime"]);
    let event_type = js::get_str(&ev, &["Type"]);
    let note_txt = if comment.is_empty() {
        ""
    } else {
        " with a cancellation note"
    };
    let label = if subject.is_empty() {
        id.clone()
    } else {
        format!("\"{subject}\"")
    };
    let scope = if event_type.eq_ignore_ascii_case("Occurrence")
        || event_type.eq_ignore_ascii_case("Exception")
    {
        format!(" (single occurrence, {start})")
    } else if !start.is_empty() {
        format!(" ({start})")
    } else {
        String::new()
    };
    let answer = format!("Canceled {label}{scope} on {}{note_txt}.", target.label);

    Ok(json!({
        "ok": true,
        "status": "meeting_canceled",
        "account": target.label,
        "id": id,
        "subject": subject,
        "start": start,
        "event_type": event_type,
        "comment": comment,
        "answer_text": answer,
    }))
}
