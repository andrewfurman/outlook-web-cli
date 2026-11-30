//! Meeting booking tests: confirmation gate, Teams meeting on by default, Teams off,
//! required and optional attendees, duration math, description HTML, validation errors,
//! and domain-based account selection.

mod common;

use common::*;
use outlook_web_cli::commands::run;
use serde_json::{json, Value};

fn fake() -> Fake {
    Fake::start(|req| {
        if req.method == "POST" && req.path == "/api/v2.0/me/events" {
            let b = req.json();
            let is_online = b["IsOnlineMeeting"].as_bool().unwrap_or(false);
            let mut resp = json!({
                "Id": "EVENT_1",
                "Subject": b["Subject"],
                "Start": b["Start"],
                "End": b["End"],
                "Attendees": b.get("Attendees").cloned().unwrap_or_else(|| json!([])),
                "Location": b.get("Location").cloned().unwrap_or_else(|| {
                    if is_online {
                        json!({ "DisplayName": "Microsoft Teams Meeting" })
                    } else {
                        json!({ "DisplayName": "" })
                    }
                }),
                "IsOnlineMeeting": is_online,
                "OnlineMeetingProvider": b.get("OnlineMeetingProvider").cloned().unwrap_or_else(|| json!("Unknown")),
                "WebLink": "https://outlook.office.com/owa/?itemid=EVENT_1&path=/calendar/item",
            });
            if is_online {
                resp["OnlineMeeting"] = json!({
                    "JoinUrl": "https://teams.microsoft.com/l/meetup-join/example-join-url"
                });
            }
            return Reply::json(201, resp);
        }
        Reply::json(404, json!({ "error": { "message": "not found" } }))
    })
}

#[test]
fn meeting_new_confirmation_and_teams_default() {
    let server = fake();
    let dir = two_accounts();
    let token = jwt(json!({ "aud": "https://outlook.office.com", "scp": "Calendars.ReadWrite" }));
    let ctx = ctx(
        &dir,
        &[
            ("OUTLOOK_TEST_TOKEN_FABRIKAM", &token),
            ("OUTLOOK_REST_BASE_URL", &server.base),
        ],
    );
    let r = |b: Value, yes: bool| run(&ctx, "meeting-new", &body(b), yes).unwrap();

    // 1. Nothing is booked without --yes, and Teams is on by default.
    let preview = r(
        json!({
            "subject": "Quarterly Sync",
            "start": "2026-12-01T12:00",
            "required": "jane@fabrikam.com",
        }),
        false,
    );
    assert_eq!(preview["ok"], json!(false));
    assert_eq!(preview["status"], json!("confirmation_required"));
    assert_eq!(preview["account"], json!("fabrikam"));
    assert_eq!(preview["teams"], json!(true));
    assert_eq!(preview["duration_minutes"], json!(30));
    assert_eq!(preview["start"], json!("2026-12-01T12:00:00"));
    assert_eq!(preview["end"], json!("2026-12-01T12:30:00"));
    assert_eq!(server.count(), 0);

    // 2. Confirmed booking sends POST /api/v2.0/me/events with TeamsForBusiness,
    //    required + optional attendees (deduped), duration, and HTML description.
    let created = r(
        json!({
            "subject": "Quarterly Sync",
            "start": "2026-12-01T12:00",
            "duration": 45,
            "required": "Jane Doe <jane@fabrikam.com>",
            "optional": "jane@fabrikam.com, sam@contoso.com",
            "description": "Agenda line 1.\n\nThanks,\nPat",
        }),
        true,
    );
    assert_eq!(created["ok"], json!(true));
    assert_eq!(created["status"], json!("meeting_created"));
    assert_eq!(created["id"], json!("EVENT_1"));
    assert_eq!(created["is_online_meeting"], json!(true));
    assert_eq!(
        created["online_meeting_provider"],
        json!("TeamsForBusiness")
    );
    assert_eq!(
        created["join_url"],
        json!("https://teams.microsoft.com/l/meetup-join/example-join-url")
    );
    assert_eq!(created["end"], json!("2026-12-01T12:45:00"));
    assert_eq!(created["required"].as_array().unwrap().len(), 1);
    assert_eq!(created["optional"].as_array().unwrap().len(), 1);

    let sent = std::mem::take(&mut *server.log.lock().unwrap());
    assert_eq!(sent.len(), 1);
    assert_eq!(sent[0].method, "POST");
    assert_eq!(sent[0].path, "/api/v2.0/me/events");
    let payload = sent[0].json();
    assert_eq!(payload["IsOnlineMeeting"], json!(true));
    assert_eq!(payload["OnlineMeetingProvider"], json!("TeamsForBusiness"));
    assert_eq!(payload["Start"]["DateTime"], json!("2026-12-01T12:00:00"));
    assert_eq!(payload["Start"]["TimeZone"], json!("Eastern Standard Time"));
    assert_eq!(payload["End"]["DateTime"], json!("2026-12-01T12:45:00"));
    assert_eq!(payload["Body"]["ContentType"], json!("HTML"));
    assert!(payload["Body"]["Content"]
        .as_str()
        .unwrap()
        .contains("<p>Agenda line 1.</p>"));
    let atts = payload["Attendees"].as_array().unwrap();
    assert_eq!(atts.len(), 2);
    assert_eq!(atts[0]["Type"], json!("Required"));
    assert_eq!(
        atts[0]["EmailAddress"]["Address"],
        json!("jane@fabrikam.com")
    );
    assert_eq!(atts[1]["Type"], json!("Optional"));
    assert_eq!(atts[1]["EmailAddress"]["Address"], json!("sam@contoso.com"));
}

#[test]
fn meeting_new_without_teams_and_validation() {
    let server = fake();
    let dir = two_accounts();
    let token = jwt(json!({ "aud": "https://outlook.office.com", "scp": "Calendars.ReadWrite" }));
    let ctx = ctx(
        &dir,
        &[
            ("OUTLOOK_TEST_TOKEN_CONTOSO", &token),
            ("OUTLOOK_REST_BASE_URL", &server.base),
        ],
    );
    let r = |b: Value, yes: bool| run(&ctx, "meeting-new", &body(b), yes).unwrap();

    // Teams disabled explicitly with "no" + physical location
    let created = r(
        json!({
            "account": "contoso",
            "subject": "In-Person Coffee",
            "start": "2026-12-02 10:30",
            "duration": 30,
            "required": "alex@contoso.com",
            "location": "Main Lobby",
            "teams": "no",
        }),
        true,
    );
    assert_eq!(created["ok"], json!(true));
    assert_eq!(created["is_online_meeting"], json!(false));
    assert_eq!(created["join_url"], json!(""));
    assert_eq!(created["location"], json!("Main Lobby"));

    let sent = std::mem::take(&mut *server.log.lock().unwrap());
    assert_eq!(sent.len(), 1);
    let payload = sent[0].json();
    assert_eq!(payload["IsOnlineMeeting"], json!(false));
    assert!(payload.get("OnlineMeetingProvider").is_none());
    assert_eq!(payload["Location"]["DisplayName"], json!("Main Lobby"));

    // Validation errors hit zero network calls
    let missing_subj = r(json!({ "start": "2026-12-02T10:30" }), true);
    assert_eq!(missing_subj["status"], json!("missing_field"));
    assert_eq!(missing_subj["field"], json!("subject"));
    let missing_start = r(json!({ "subject": "Test" }), true);
    assert_eq!(missing_start["status"], json!("missing_field"));
    assert_eq!(missing_start["field"], json!("start"));
    assert_eq!(
        r(json!({ "subject": "Test", "start": "next tuesday" }), true)["status"],
        json!("invalid_start")
    );
    assert_eq!(
        r(
            json!({ "subject": "Test", "start": "2026-12-02T10:30", "duration": 2 }),
            true
        )["status"],
        json!("invalid_duration")
    );
    assert_eq!(
        r(
            json!({ "subject": "Test", "start": "2026-12-02T10:30", "teams": "maybe" }),
            true
        )["status"],
        json!("invalid_teams")
    );
    assert_eq!(server.count(), 0);
}
