//! Integration tests for Outlook contacts: list/search, create, update, and
//! emergency-gated delete.

mod common;

use common::*;
use outlook_web_cli::commands::run;
use serde_json::{json, Value};

fn fake_contacts() -> Fake {
    Fake::start(|req| {
        let (m, p) = (req.method.as_str(), req.path.as_str());
        if m == "GET" && p == "/api/v2.0/me/contacts" {
            return Reply::json(
                200,
                json!({
                    "value": [
                        {
                            "Id": "CONTACT_1",
                            "DisplayName": "Phil Mayer",
                            "GivenName": "Phil",
                            "Surname": "Mayer",
                            "EmailAddresses": [{ "Name": "Phil Mayer", "Address": "phil@covernode.io" }],
                            "CompanyName": "CoverNode",
                            "JobTitle": "Engineering",
                            "MobilePhone1": "",
                            "BusinessPhones": [],
                            "PersonalNotes": ""
                        },
                        {
                            "Id": "CONTACT_2",
                            "DisplayName": "Lydia Castillo",
                            "GivenName": "Lydia",
                            "Surname": "Castillo",
                            "EmailAddresses": [{ "Name": "Lydia Castillo", "Address": "lydia@ad-ga.com" }],
                            "CompanyName": "Aguila Dorada",
                            "JobTitle": "Claims Manager",
                            "MobilePhone1": "956-555-0100",
                            "BusinessPhones": [],
                            "PersonalNotes": ""
                        }
                    ]
                }),
            );
        }
        if m == "POST" && p == "/api/v2.0/me/contacts" {
            let mut body = req.json();
            body["Id"] = json!("CONTACT_NEW_1");
            return Reply::json(201, body);
        }
        if m == "PATCH" && p == "/api/v2.0/me/contacts/CONTACT_1" {
            let mut body = req.json();
            body["Id"] = json!("CONTACT_1");
            if body.get("DisplayName").is_none() {
                body["DisplayName"] = json!("Phil Mayer");
            }
            return Reply::json(200, body);
        }
        if m == "DELETE" && p == "/api/v2.0/me/contacts/CONTACT_1" {
            return Reply {
                status: 204,
                headers: vec![],
                body: vec![],
            };
        }
        Reply::json(
            404,
            json!({ "error": { "message": format!("unexpected {m} {p}") } }),
        )
    })
}

fn setup(fake: &Fake) -> (tempfile::TempDir, outlook_web_cli::Ctx) {
    let dir = config_dir(json!([
        { "name": "adga", "aliases": ["ad-ga.com"], "username": "andrew@ad-ga.com" }
    ]));
    let tok = rest_token();
    let c = ctx(
        &dir,
        &[
            ("OUTLOOK_REST_BASE_URL", &fake.base),
            ("OUTLOOK_GRAPH_BASE_URL", &fake.base),
            ("OUTLOOK_TEST_TOKEN", &tok),
        ],
    );
    (dir, c)
}

#[test]
fn contacts_list_and_search() {
    let fake = fake_contacts();
    let (_dir, c) = setup(&fake);

    let all = run(&c, "contacts", &body(json!({ "account": "adga" })), false).unwrap();
    assert_eq!(all["ok"], json!(true));
    assert_eq!(all["returned_count"], json!(2));
    assert_eq!(all["items"][0]["display_name"], json!("Lydia Castillo"));
    assert_eq!(all["items"][1]["display_name"], json!("Phil Mayer"));

    let filtered = run(
        &c,
        "contacts",
        &body(json!({ "account": "adga", "query": "covernode.io" })),
        false,
    )
    .unwrap();
    assert_eq!(filtered["ok"], json!(true));
    assert_eq!(filtered["returned_count"], json!(1));
    assert_eq!(filtered["items"][0]["id"], json!("CONTACT_1"));
}

#[test]
fn contact_new_requires_yes_and_creates_when_confirmed() {
    let fake = fake_contacts();
    let (_dir, c) = setup(&fake);
    let args = body(json!({
        "account": "adga",
        "first_name": "Neill",
        "last_name": "Silva",
        "email": "neill@covernode.io",
        "company": "CoverNode"
    }));

    let dry = run(&c, "contact-new", &args, false).unwrap();
    assert_eq!(dry["ok"], json!(false));
    assert_eq!(dry["status"], json!("confirmation_required"));
    assert_eq!(fake.log.lock().unwrap().len(), 0);

    let created = run(&c, "contact-new", &args, true).unwrap();
    assert_eq!(created["ok"], json!(true));
    assert_eq!(created["status"], json!("contact_created"));
    assert_eq!(created["contact"]["id"], json!("CONTACT_NEW_1"));
    assert_eq!(created["contact"]["display_name"], json!("Neill Silva"));
    assert_eq!(
        created["contact"]["email_addresses"][0]["address"],
        json!("neill@covernode.io")
    );
    let log = fake.log.lock().unwrap();
    assert_eq!(log.len(), 1);
    assert_eq!(log[0].method, "POST");
}

#[test]
fn contact_update_requires_yes_and_patches_only_given_fields() {
    let fake = fake_contacts();
    let (_dir, c) = setup(&fake);
    let args = body(json!({
        "account": "adga",
        "id": "CONTACT_1",
        "email": "phil@covernode.io",
        "job_title": "Principal Engineer"
    }));

    let dry = run(&c, "contact-update", &args, false).unwrap();
    assert_eq!(dry["ok"], json!(false));
    assert_eq!(dry["status"], json!("confirmation_required"));
    assert_eq!(fake.log.lock().unwrap().len(), 0);

    let updated = run(&c, "contact-update", &args, true).unwrap();
    assert_eq!(updated["ok"], json!(true));
    assert_eq!(updated["status"], json!("contact_updated"));
    let log = fake.log.lock().unwrap();
    assert_eq!(log.len(), 1);
    assert_eq!(log[0].method, "PATCH");
    let sent: Value = log[0].json();
    assert_eq!(sent["JobTitle"], json!("Principal Engineer"));
    assert_eq!(
        sent["EmailAddresses"][0]["Address"],
        json!("phil@covernode.io")
    );
    assert!(sent.get("CompanyName").is_none());
}

#[test]
fn contact_delete_requires_both_emergency_and_yes() {
    let fake = fake_contacts();
    let (_dir, c) = setup(&fake);

    // 1. Neither --emergency nor --yes -> blocked with emergency_flag_required
    let no_flags = run(
        &c,
        "contact-delete",
        &body(json!({ "account": "adga", "id": "CONTACT_1" })),
        false,
    )
    .unwrap();
    assert_eq!(no_flags["ok"], json!(false));
    assert_eq!(no_flags["status"], json!("emergency_flag_required"));
    assert_eq!(fake.log.lock().unwrap().len(), 0);

    // 2. --yes without --emergency -> still blocked
    let yes_only = run(
        &c,
        "contact-delete",
        &body(json!({ "account": "adga", "id": "CONTACT_1" })),
        true,
    )
    .unwrap();
    assert_eq!(yes_only["ok"], json!(false));
    assert_eq!(yes_only["status"], json!("emergency_flag_required"));
    assert_eq!(fake.log.lock().unwrap().len(), 0);

    // 3. --emergency without --yes -> blocked with confirmation_required
    let emergency_only = run(
        &c,
        "contact-delete",
        &body(json!({ "account": "adga", "id": "CONTACT_1", "emergency": true })),
        false,
    )
    .unwrap();
    assert_eq!(emergency_only["ok"], json!(false));
    assert_eq!(emergency_only["status"], json!("confirmation_required"));
    assert_eq!(fake.log.lock().unwrap().len(), 0);

    // 4. Both --emergency and --yes -> deletes
    let deleted = run(
        &c,
        "contact-delete",
        &body(json!({ "account": "adga", "id": "CONTACT_1", "emergency": true })),
        true,
    )
    .unwrap();
    assert_eq!(deleted["ok"], json!(true));
    assert_eq!(deleted["status"], json!("contact_deleted"));
    let log = fake.log.lock().unwrap();
    assert_eq!(log.len(), 1);
    assert_eq!(log[0].method, "DELETE");
    assert_eq!(log[0].path, "/api/v2.0/me/contacts/CONTACT_1");
}
