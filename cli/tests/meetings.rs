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
            if let Some(rec) = b.get("Recurrence") {
                resp["Type"] = json!("SeriesMaster");
                resp["Recurrence"] = rec.clone();
            } else {
                resp["Type"] = json!("SingleInstance");
            }
            return Reply::json(201, resp);
        }
        if req.method == "GET" && req.path == "/api/v2.0/me/events/OCC_DEC24" {
            return Reply::json(
                200,
                json!({
                    "Id": "OCC_DEC24",
                    "Subject": "Claims weekly priorities",
                    "Start": { "DateTime": "2026-12-24T11:00:00", "TimeZone": "America/New_York" },
                    "End": { "DateTime": "2026-12-24T11:45:00", "TimeZone": "America/New_York" },
                    "Type": "Occurrence",
                    "IsOrganizer": true,
                    "IsCancelled": false,
                }),
            );
        }
        if req.method == "GET" && req.path == "/api/v2.0/me/events/OTHER_ORG" {
            return Reply::json(
                200,
                json!({
                    "Id": "OTHER_ORG",
                    "Subject": "Someone Else's Sync",
                    "Start": { "DateTime": "2026-12-24T14:00:00", "TimeZone": "America/New_York" },
                    "Type": "SingleInstance",
                    "IsOrganizer": false,
                    "IsCancelled": false,
                }),
            );
        }
        if req.method == "POST" && req.path == "/api/v2.0/me/events/OCC_DEC24/cancel" {
            return Reply::json(202, json!({}));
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

#[test]
fn meeting_new_recurring_weekly_daily_monthly_and_validation() {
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

    // 1. Weekly with --until defaults --days to the --start weekday (2026-12-08 is Tuesday).
    let preview = r(
        json!({
            "subject": "Underwriting prioritization",
            "start": "2026-12-08T11:00",
            "required": "dia@fabrikam.com",
            "repeat": "weekly",
            "until": "2026-12-22",
        }),
        false,
    );
    assert_eq!(preview["status"], json!("confirmation_required"));
    assert_eq!(preview["recurrence"]["Pattern"]["Type"], json!("Weekly"));
    assert_eq!(
        preview["recurrence"]["Pattern"]["DaysOfWeek"],
        json!(["Tuesday"])
    );
    assert_eq!(preview["recurrence"]["Range"]["Type"], json!("EndDate"));
    assert_eq!(
        preview["recurrence"]["Range"]["EndDate"],
        json!("2026-12-22")
    );
    assert_eq!(server.count(), 0);

    let created = r(
        json!({
            "subject": "Underwriting prioritization",
            "start": "2026-12-08T11:00",
            "required": "dia@fabrikam.com",
            "repeat": "weekly",
            "until": "2026-12-22",
        }),
        true,
    );
    assert_eq!(created["ok"], json!(true));
    assert_eq!(created["event_type"], json!("SeriesMaster"));
    assert_eq!(created["recurrence"]["Pattern"]["Type"], json!("Weekly"));
    assert_eq!(
        created["recurrence"]["Range"]["EndDate"],
        json!("2026-12-22")
    );

    // 2. Weekly with explicit --days and no end date (NoEnd).
    let no_end = r(
        json!({
            "subject": "Claims weekly priorities",
            "start": "2026-12-03T11:00",
            "duration": 45,
            "required": "oscar@fabrikam.com",
            "repeat": "weekly",
            "days": "thu, fri",
        }),
        true,
    );
    assert_eq!(no_end["ok"], json!(true));
    assert_eq!(no_end["recurrence"]["Range"]["Type"], json!("NoEnd"));
    assert_eq!(
        no_end["recurrence"]["Pattern"]["DaysOfWeek"],
        json!(["Thursday", "Friday"])
    );

    // 3. Monthly with --count and --interval.
    let monthly = r(
        json!({
            "subject": "Monthly Review",
            "start": "2026-12-15T10:00",
            "required": "dia@fabrikam.com",
            "repeat": "monthly",
            "interval": 2,
            "count": 6,
        }),
        true,
    );
    assert_eq!(monthly["ok"], json!(true));
    assert_eq!(
        monthly["recurrence"]["Pattern"]["Type"],
        json!("AbsoluteMonthly")
    );
    assert_eq!(monthly["recurrence"]["Pattern"]["DayOfMonth"], json!(15));
    assert_eq!(monthly["recurrence"]["Pattern"]["Interval"], json!(2));
    assert_eq!(monthly["recurrence"]["Range"]["Type"], json!("Numbered"));
    assert_eq!(
        monthly["recurrence"]["Range"]["NumberOfOccurrences"],
        json!(6)
    );

    let sent = std::mem::take(&mut *server.log.lock().unwrap());
    assert_eq!(sent.len(), 3);

    // 4. Validation errors make zero network calls.
    for bad in [
        json!({ "subject": "X", "start": "2026-12-08T11:00", "until": "2026-12-22" }),
        json!({ "subject": "X", "start": "2026-12-08T11:00", "repeat": "yearly" }),
        json!({ "subject": "X", "start": "2026-12-08T11:00", "repeat": "daily", "days": "mon" }),
        json!({ "subject": "X", "start": "2026-12-08T11:00", "repeat": "weekly", "until": "2026-12-22", "count": 3 }),
        json!({ "subject": "X", "start": "2026-12-08T11:00", "repeat": "weekly", "until": "2026-12-01" }),
        json!({ "subject": "X", "start": "2026-12-08T11:00", "repeat": "weekly", "days": "funday" }),
        json!({ "subject": "X", "start": "2026-12-08T11:00", "repeat": "weekly", "interval": 0 }),
        json!({ "subject": "X", "start": "2026-12-08T11:00", "repeat": "weekly", "count": 0 }),
    ] {
        assert_eq!(r(bad, true)["status"], json!("invalid_recurrence"));
    }
    assert_eq!(server.count(), 0);
}

#[test]
fn meeting_cancel_single_occurrence_and_guards() {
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
    let r = |b: Value, yes: bool| run(&ctx, "meeting-cancel", &body(b), yes).unwrap();

    // Missing --id and --account
    assert_eq!(
        r(json!({ "account": "fabrikam" }), true)["field"],
        json!("id")
    );
    assert_eq!(
        r(json!({ "id": "OCC_DEC24" }), true)["field"],
        json!("account")
    );

    // Confirmation gate: zero network calls without --yes
    let preview = r(
        json!({
            "account": "fabrikam",
            "id": "OCC_DEC24",
            "comment": "Canceling for Christmas Eve.",
        }),
        false,
    );
    assert_eq!(preview["ok"], json!(false));
    assert_eq!(preview["status"], json!("confirmation_required"));
    assert_eq!(server.count(), 0);

    // Non-organizer event is refused before POST /cancel
    let not_org = r(json!({ "account": "fabrikam", "id": "OTHER_ORG" }), true);
    assert_eq!(not_org["ok"], json!(false));
    assert_eq!(not_org["status"], json!("not_organizer"));

    // Missing event returns meeting_not_found
    let missing = r(json!({ "account": "fabrikam", "id": "NOPE" }), true);
    assert_eq!(missing["ok"], json!(false));
    assert_eq!(missing["status"], json!("meeting_not_found"));

    std::mem::take(&mut *server.log.lock().unwrap());

    // Confirmed single-occurrence cancel sends POST /api/v2.0/me/events/OCC_DEC24/cancel with Comment
    let canceled = r(
        json!({
            "account": "fabrikam",
            "id": "OCC_DEC24",
            "comment": "Canceling for Christmas Eve.",
        }),
        true,
    );
    assert_eq!(canceled["ok"], json!(true));
    assert_eq!(canceled["status"], json!("meeting_canceled"));
    assert_eq!(canceled["event_type"], json!("Occurrence"));
    assert_eq!(canceled["subject"], json!("Claims weekly priorities"));
    assert_eq!(canceled["comment"], json!("Canceling for Christmas Eve."));
    assert!(canceled["answer_text"]
        .as_str()
        .unwrap()
        .contains("single occurrence"));

    let sent = std::mem::take(&mut *server.log.lock().unwrap());
    assert_eq!(sent.len(), 2);
    assert_eq!(sent[0].method, "GET");
    assert_eq!(sent[1].method, "POST");
    assert_eq!(sent[1].path, "/api/v2.0/me/events/OCC_DEC24/cancel");
    assert_eq!(
        sent[1].json(),
        json!({ "Comment": "Canceling for Christmas Eve." })
    );
}
