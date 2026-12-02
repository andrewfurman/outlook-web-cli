//! Outlook contacts: list/search, create, update, and emergency-only delete through
//! the Outlook REST API v2.0 (using the same Outlook web session token).

use crate::accounts::{get_account, list_accounts, resolve_account_alias, Account};
use crate::ctx::Ctx;
use crate::drafts::rest_write;
use crate::js::{self, normalize_string, plural};
use crate::outlook::{
    account_names, api_url, enc, missing_field, rest_base, safe_get_best_token, send, Auth, Resp,
    DEFAULT_TIMEOUT,
};
use anyhow::Result;
use serde_json::{json, Map, Value};

const DEFAULT_CONTACTS_LIMIT: usize = 50;
const MAX_CONTACTS_LIMIT: usize = 200;

pub struct ContactsArgs<'a> {
    pub account: Option<&'a Value>,
    pub query: Option<&'a Value>,
    pub limit: Option<&'a Value>,
}

pub struct ContactNewArgs<'a> {
    pub account: Option<&'a Value>,
    pub email: Option<&'a Value>,
    pub first_name: Option<&'a Value>,
    pub last_name: Option<&'a Value>,
    pub display_name: Option<&'a Value>,
    pub company: Option<&'a Value>,
    pub job_title: Option<&'a Value>,
    pub mobile_phone: Option<&'a Value>,
    pub business_phone: Option<&'a Value>,
    pub notes: Option<&'a Value>,
    pub confirmed: bool,
}

pub struct ContactUpdateArgs<'a> {
    pub account: Option<&'a Value>,
    pub id: Option<&'a Value>,
    pub email: Option<&'a Value>,
    pub first_name: Option<&'a Value>,
    pub last_name: Option<&'a Value>,
    pub display_name: Option<&'a Value>,
    pub company: Option<&'a Value>,
    pub job_title: Option<&'a Value>,
    pub mobile_phone: Option<&'a Value>,
    pub business_phone: Option<&'a Value>,
    pub notes: Option<&'a Value>,
    pub confirmed: bool,
}

pub struct ContactDeleteArgs<'a> {
    pub account: Option<&'a Value>,
    pub id: Option<&'a Value>,
    pub emergency: bool,
    pub confirmed: bool,
}

fn rest_get(ctx: &Ctx, token: &str, path: &str, params: &[(&str, String)]) -> Result<Resp> {
    let url = api_url(&rest_base(ctx), &format!("/api/v2.0/{path}"), params)?;
    let req = ctx
        .http
        .get(url)
        .header("authorization", format!("Bearer {token}"))
        .header("accept", "application/json");
    send(req, DEFAULT_TIMEOUT, "outlook_rest")
}

fn single_account(ctx: &Ctx, account: Option<&Value>) -> Option<Account> {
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

fn contact_token(ctx: &Ctx, target: &Account) -> Option<Auth> {
    safe_get_best_token(ctx, target, "contacts").ok().flatten()
}

fn no_token(target: &Account) -> Value {
    json!({
        "ok": false,
        "status": "needs_sign_in",
        "account": target.label,
        "answer_text": format!(
            "The {} Outlook session has no token that can access contacts. Run outlook-web-cli auth status, then sign in again (outlook-web-cli auth chrome or auth cookies).",
            target.label
        ),
    })
}

fn upstream_error(target: &Account, res: &Resp, status: &str, action: &str) -> Value {
    json!({
        "ok": false,
        "status": status,
        "account": target.label,
        "upstream_http_status": res.status,
        "upstream_error": res.error.chars().take(300).collect::<String>(),
        "answer_text": format!("Outlook failed to {action}."),
    })
}

fn confirmation_required(message: String) -> Value {
    json!({
        "ok": false,
        "status": "confirmation_required",
        "message": message,
        "answer_text": message,
    })
}

fn parse_emails(raw: Option<&Value>) -> Vec<String> {
    let Some(v) = raw else {
        return Vec::new();
    };
    let mut out = Vec::new();
    match v {
        Value::Array(items) => {
            for item in items {
                let s = normalize_string(Some(item));
                for part in s.split(',') {
                    let trimmed = part.trim();
                    if !trimmed.is_empty() {
                        out.push(trimmed.to_string());
                    }
                }
            }
        }
        _ => {
            let s = normalize_string(Some(v));
            for part in s.split(',') {
                let trimmed = part.trim();
                if !trimmed.is_empty() {
                    out.push(trimmed.to_string());
                }
            }
        }
    }
    out
}

fn str_any(obj: &Value, keys: &[&str]) -> String {
    for k in keys {
        let s = js::get_str(obj, &[k]);
        if !s.is_empty() {
            return s;
        }
    }
    String::new()
}

fn normalize_contact(account: &str, raw: &Value) -> Value {
    let emails: Vec<Value> = raw
        .get("EmailAddresses")
        .or_else(|| raw.get("emailAddresses"))
        .and_then(Value::as_array)
        .into_iter()
        .flatten()
        .map(|e| {
            json!({
                "name": str_any(e, &["Name", "name"]),
                "address": str_any(e, &["Address", "address"]),
            })
        })
        .collect();

    let business_phones: Vec<String> = raw
        .get("BusinessPhones")
        .or_else(|| raw.get("businessPhones"))
        .and_then(Value::as_array)
        .into_iter()
        .flatten()
        .filter_map(|p| p.as_str().map(str::trim).filter(|s| !s.is_empty()))
        .map(String::from)
        .collect();

    json!({
        "account": account,
        "id": str_any(raw, &["Id", "id"]),
        "display_name": str_any(raw, &["DisplayName", "displayName"]),
        "first_name": str_any(raw, &["GivenName", "givenName"]),
        "last_name": str_any(raw, &["Surname", "surname"]),
        "email_addresses": emails,
        "company": str_any(raw, &["CompanyName", "companyName"]),
        "job_title": str_any(raw, &["JobTitle", "jobTitle"]),
        "mobile_phone": str_any(raw, &["MobilePhone1", "mobilePhone"]),
        "business_phones": business_phones,
        "notes": str_any(raw, &["PersonalNotes", "personalNotes"]),
    })
}

fn contact_matches(contact: &Value, query_lower: &str) -> bool {
    if query_lower.is_empty() {
        return true;
    }
    for field in [
        "display_name",
        "first_name",
        "last_name",
        "company",
        "job_title",
        "mobile_phone",
        "notes",
    ] {
        if js::get_str(contact, &[field])
            .to_lowercase()
            .contains(query_lower)
        {
            return true;
        }
    }
    if let Some(emails) = contact.get("email_addresses").and_then(Value::as_array) {
        for e in emails {
            if js::get_str(e, &["address"])
                .to_lowercase()
                .contains(query_lower)
                || js::get_str(e, &["name"])
                    .to_lowercase()
                    .contains(query_lower)
            {
                return true;
            }
        }
    }
    false
}

fn resolve_accounts_for_read(ctx: &Ctx, account: Option<&Value>) -> Result<Vec<Account>> {
    let raw = normalize_string(account);
    if raw.is_empty() || raw.eq_ignore_ascii_case("all") {
        let all = list_accounts(ctx);
        let mut out = Vec::new();
        for a in all {
            if let Some(acc) = get_account(ctx, &a.name) {
                out.push(acc);
            }
        }
        return Ok(out);
    }
    match single_account(ctx, account) {
        Some(acc) => Ok(vec![acc]),
        None => Ok(Vec::new()),
    }
}

/// List or search contacts in one or all Outlook accounts.
pub fn outlook_contacts(ctx: &Ctx, args: ContactsArgs<'_>) -> Result<Value> {
    let targets = resolve_accounts_for_read(ctx, args.account)?;
    if targets.is_empty() {
        return Ok(pick_one_account(ctx));
    }

    let query = normalize_string(args.query);
    let query_lower = query.to_lowercase();
    let limit = {
        let n = js::number(args.limit);
        if n > 0.0 {
            (n as usize).clamp(1, MAX_CONTACTS_LIMIT)
        } else {
            DEFAULT_CONTACTS_LIMIT
        }
    };

    // When filtering client-side by query, fetch up to MAX_CONTACTS_LIMIT per account
    // so partial name/email matches are not missed.
    let fetch_top = if query.is_empty() {
        limit
    } else {
        MAX_CONTACTS_LIMIT
    };

    let mut items = Vec::new();
    let mut errors = Vec::new();

    for target in &targets {
        let Some(auth) = contact_token(ctx, target) else {
            errors.push(no_token(target));
            continue;
        };
        let params = vec![
            ("$top", fetch_top.to_string()),
            ("$orderby", "DisplayName".to_string()),
            (
                "$select",
                "Id,DisplayName,GivenName,Surname,EmailAddresses,CompanyName,JobTitle,MobilePhone1,BusinessPhones,PersonalNotes"
                    .to_string(),
            ),
        ];
        let res = rest_get(ctx, &auth.token, "me/contacts", &params)?;
        if !res.ok {
            errors.push(upstream_error(
                target,
                &res,
                "contacts_list_failed",
                "list contacts",
            ));
            continue;
        }
        let rows = res
            .body
            .as_ref()
            .and_then(|b| b.get("value"))
            .and_then(Value::as_array)
            .cloned()
            .unwrap_or_default();
        for row in rows {
            let norm = normalize_contact(&target.label, &row);
            if contact_matches(&norm, &query_lower) {
                items.push(norm);
            }
        }
    }

    if items.is_empty() && !errors.is_empty() && errors.len() == targets.len() {
        return Ok(errors.remove(0));
    }

    items.sort_by(|a, b| {
        js::get_str(a, &["display_name"])
            .to_lowercase()
            .cmp(&js::get_str(b, &["display_name"]).to_lowercase())
    });
    items.truncate(limit);

    let count = items.len();
    let scope = if targets.len() == 1 {
        targets[0].label.clone()
    } else {
        "all".to_string()
    };
    let answer = if query.is_empty() {
        format!("Found {count} contact{}.", plural(count))
    } else {
        format!(
            "Found {count} contact{} matching \"{query}\".",
            plural(count)
        )
    };

    Ok(json!({
        "ok": true,
        "status": "ok",
        "scope": scope,
        "query": if query.is_empty() { Value::Null } else { json!(query) },
        "returned_count": count,
        "items": items,
        "answer_text": answer,
    }))
}

fn build_email_entries(emails: &[String], display_name: &str) -> Value {
    Value::Array(
        emails
            .iter()
            .map(|addr| {
                json!({
                    "Address": addr,
                    "Name": if display_name.is_empty() { addr.as_str() } else { display_name },
                })
            })
            .collect(),
    )
}

/// Create a new Outlook contact. Requires `--yes`.
pub fn outlook_contact_new(ctx: &Ctx, args: ContactNewArgs<'_>) -> Result<Value> {
    let Some(target) = single_account(ctx, args.account) else {
        return Ok(pick_one_account(ctx));
    };
    let emails = parse_emails(args.email);
    let first_name = normalize_string(args.first_name);
    let last_name = normalize_string(args.last_name);
    let mut display_name = normalize_string(args.display_name);
    if display_name.is_empty() {
        let joined = format!("{first_name} {last_name}").trim().to_string();
        if !joined.is_empty() {
            display_name = joined;
        } else if let Some(first_email) = emails.first() {
            display_name = first_email.clone();
        }
    }
    if display_name.is_empty() && emails.is_empty() {
        return Ok(missing_field(
            "email",
            "Provide at least --email (and optionally --first-name / --last-name / --display-name).",
        ));
    }

    let company = normalize_string(args.company);
    let job_title = normalize_string(args.job_title);
    let mobile_phone = normalize_string(args.mobile_phone);
    let business_phone = normalize_string(args.business_phone);
    let notes = normalize_string(args.notes);

    if !args.confirmed {
        let email_desc = if emails.is_empty() {
            "(no email)".to_string()
        } else {
            emails.join(", ")
        };
        return Ok(confirmation_required(format!(
            "Would create contact \"{display_name}\" ({email_desc}) in {} Outlook Contacts. Re-run with --yes to save.",
            target.label
        )));
    }

    let Some(auth) = contact_token(ctx, &target) else {
        return Ok(no_token(&target));
    };

    let mut payload = Map::new();
    if !display_name.is_empty() {
        payload.insert("DisplayName".into(), json!(display_name));
    }
    if !first_name.is_empty() {
        payload.insert("GivenName".into(), json!(first_name));
    }
    if !last_name.is_empty() {
        payload.insert("Surname".into(), json!(last_name));
    }
    if !emails.is_empty() {
        payload.insert(
            "EmailAddresses".into(),
            build_email_entries(&emails, &display_name),
        );
    }
    if !company.is_empty() {
        payload.insert("CompanyName".into(), json!(company));
    }
    if !job_title.is_empty() {
        payload.insert("JobTitle".into(), json!(job_title));
    }
    if !mobile_phone.is_empty() {
        payload.insert("MobilePhone1".into(), json!(mobile_phone));
    }
    if !business_phone.is_empty() {
        payload.insert("BusinessPhones".into(), json!([business_phone]));
    }
    if !notes.is_empty() {
        payload.insert("PersonalNotes".into(), json!(notes));
    }

    let res = rest_write(
        ctx,
        &auth.token,
        "POST",
        "me/contacts",
        Some(&Value::Object(payload)),
    )?;
    if !res.ok {
        return Ok(upstream_error(
            &target,
            &res,
            "contact_create_failed",
            "create the contact",
        ));
    }
    let created = res
        .body
        .as_ref()
        .map(|b| normalize_contact(&target.label, b))
        .unwrap_or_else(|| json!({}));
    Ok(json!({
        "ok": true,
        "status": "contact_created",
        "account": target.label,
        "contact": created,
        "answer_text": format!("Created contact \"{display_name}\" in {} Outlook Contacts.", target.label),
    }))
}

/// Update an existing Outlook contact by ID. Requires `--yes`.
pub fn outlook_contact_update(ctx: &Ctx, args: ContactUpdateArgs<'_>) -> Result<Value> {
    let Some(target) = single_account(ctx, args.account) else {
        return Ok(pick_one_account(ctx));
    };
    let id = normalize_string(args.id);
    if id.is_empty() {
        return Ok(missing_field(
            "id",
            "Pass --id <CONTACT_ID> (find it with `outlook-web-cli contacts`).",
        ));
    }

    let emails = parse_emails(args.email);
    let first_name = normalize_string(args.first_name);
    let last_name = normalize_string(args.last_name);
    let display_name = normalize_string(args.display_name);
    let company = normalize_string(args.company);
    let job_title = normalize_string(args.job_title);
    let mobile_phone = normalize_string(args.mobile_phone);
    let business_phone = normalize_string(args.business_phone);
    let notes = normalize_string(args.notes);

    let mut payload = Map::new();
    if !display_name.is_empty() {
        payload.insert("DisplayName".into(), json!(display_name));
    }
    if !first_name.is_empty() {
        payload.insert("GivenName".into(), json!(first_name));
    }
    if !last_name.is_empty() {
        payload.insert("Surname".into(), json!(last_name));
    }
    if !emails.is_empty() {
        let name_hint = if !display_name.is_empty() {
            display_name.clone()
        } else {
            format!("{first_name} {last_name}").trim().to_string()
        };
        payload.insert(
            "EmailAddresses".into(),
            build_email_entries(&emails, &name_hint),
        );
    }
    if !company.is_empty() {
        payload.insert("CompanyName".into(), json!(company));
    }
    if !job_title.is_empty() {
        payload.insert("JobTitle".into(), json!(job_title));
    }
    if !mobile_phone.is_empty() {
        payload.insert("MobilePhone1".into(), json!(mobile_phone));
    }
    if !business_phone.is_empty() {
        payload.insert("BusinessPhones".into(), json!([business_phone]));
    }
    if !notes.is_empty() {
        payload.insert("PersonalNotes".into(), json!(notes));
    }

    if payload.is_empty() {
        return Ok(missing_field(
            "fields",
            "Specify at least one field to update (--email, --first-name, --last-name, --display-name, --company, --job-title, --mobile-phone, --business-phone, or --notes).",
        ));
    }

    if !args.confirmed {
        let fields: Vec<&str> = payload.keys().map(String::as_str).collect();
        return Ok(confirmation_required(format!(
            "Would update contact {id} ({}) in {} Outlook Contacts. Re-run with --yes to save.",
            fields.join(", "),
            target.label
        )));
    }

    let Some(auth) = contact_token(ctx, &target) else {
        return Ok(no_token(&target));
    };

    let path = format!("me/contacts/{}", enc(&id));
    let res = rest_write(
        ctx,
        &auth.token,
        "PATCH",
        &path,
        Some(&Value::Object(payload)),
    )?;
    if !res.ok {
        return Ok(upstream_error(
            &target,
            &res,
            "contact_update_failed",
            "update the contact",
        ));
    }
    let updated = res
        .body
        .as_ref()
        .map(|b| normalize_contact(&target.label, b))
        .unwrap_or_else(|| json!({ "id": id }));
    Ok(json!({
        "ok": true,
        "status": "contact_updated",
        "account": target.label,
        "contact": updated,
        "answer_text": format!("Updated contact {id} in {} Outlook Contacts.", target.label),
    }))
}

/// Delete an Outlook contact permanently. EMERGENCY / SPECIAL USE ONLY: requires BOTH
/// `--emergency` and `--yes`. Verify that deleting this contact is truly needed first.
pub fn outlook_contact_delete(ctx: &Ctx, args: ContactDeleteArgs<'_>) -> Result<Value> {
    let Some(target) = single_account(ctx, args.account) else {
        return Ok(pick_one_account(ctx));
    };
    let id = normalize_string(args.id);
    if id.is_empty() {
        return Ok(missing_field(
            "id",
            "Pass --id <CONTACT_ID> (find it with `outlook-web-cli contacts`).",
        ));
    }

    if !args.emergency {
        let msg = "contact-delete is for EMERGENCY / SPECIAL USE ONLY. Verify that permanently deleting this contact is truly needed, then pass both --emergency and --yes.".to_string();
        return Ok(json!({
            "ok": false,
            "status": "emergency_flag_required",
            "account": target.label,
            "id": id,
            "message": msg,
            "answer_text": msg,
        }));
    }

    if !args.confirmed {
        return Ok(confirmation_required(format!(
            "EMERGENCY / SPECIAL USE ONLY: would permanently delete contact {id} from {} Outlook Contacts. Verify this delete is truly needed, then re-run with both --emergency and --yes.",
            target.label
        )));
    }

    let Some(auth) = contact_token(ctx, &target) else {
        return Ok(no_token(&target));
    };

    let path = format!("me/contacts/{}", enc(&id));
    let res = rest_write(ctx, &auth.token, "DELETE", &path, None)?;
    if !res.ok {
        return Ok(upstream_error(
            &target,
            &res,
            "contact_delete_failed",
            "delete the contact",
        ));
    }
    Ok(json!({
        "ok": true,
        "status": "contact_deleted",
        "account": target.label,
        "id": id,
        "answer_text": format!("Permanently deleted contact {id} from {} Outlook Contacts.", target.label),
    }))
}
