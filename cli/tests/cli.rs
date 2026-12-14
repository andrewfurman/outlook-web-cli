//! The `outlook-web-cli` binary: help, flags and `--json` bodies, JSON output and exit
//! codes, and the auth commands end to end (cookies, Chrome over a fake DevTools
//! endpoint, status without secrets, refresh, logout, accounts).

mod common;

use assert_cmd::Command;
use common::*;
use serde_json::{json, Value};
use std::net::TcpListener;

fn cli(dir: &tempfile::TempDir) -> Command {
    let mut c = Command::new(assert_cmd::cargo::cargo_bin!("outlook-web-cli"));
    c.env_clear()
        .env("HOME", dir.path())
        .env("OUTLOOK_WEB_CONFIG_DIR", dir.path());
    c
}

fn json_out(out: &std::process::Output) -> Value {
    serde_json::from_slice(&out.stdout)
        .unwrap_or_else(|_| panic!("{}", String::from_utf8_lossy(&out.stdout)))
}

#[test]
fn help_lists_every_command() {
    let dir = config_dir(json!([]));
    for args in [vec![], vec!["--help"], vec!["help"]] {
        let out = cli(&dir).args(&args).output().unwrap();
        assert!(out.status.success(), "{args:?}");
        let text = String::from_utf8(out.stdout).unwrap();
        for phrase in [
            "auth chrome",
            "auth cookies",
            "freebusy",
            "meeting-new",
            "draft-reply",
            "attachment-inspect",
            "--json",
            "mail is never sent",
        ] {
            assert!(text.contains(phrase), "{phrase} missing from {args:?}");
        }
    }
    for sub in ["messages", "freebusy", "meeting-new", "draft-new", "auth"] {
        cli(&dir).args([sub, "--help"]).assert().success();
    }
    let v = cli(&dir).arg("--version").output().unwrap();
    assert!(String::from_utf8_lossy(&v.stdout).contains(env!("CARGO_PKG_VERSION")));
}

#[test]
fn flags_and_json_bodies_reach_the_api() {
    let server = Fake::start(|req| {
        if req.path.starts_with("/api/v2.0/me/MailFolders/") {
            return Reply::json(200, json!({ "value": [] }));
        }
        Reply::not_found()
    });
    let dir = two_accounts();
    let token = rest_token();
    let run = |args: &[&str]| {
        cli(&dir)
            .env("OUTLOOK_REST_BASE_URL", &server.base)
            .env("OUTLOOK_TEST_TOKEN", &token)
            .args(args)
            .output()
            .unwrap()
    };
    // Flags: --kebab-case, --flag=value, bare booleans.
    let out = run(&[
        "messages",
        "--account",
        "contoso",
        "--limit=3",
        "--unread",
        "--from",
        "pat@contoso.com",
        "--folder",
        "sent",
    ]);
    assert!(out.status.success());
    let v = json_out(&out);
    assert_eq!(v["folder"], json!("SentItems"));
    let req = server.last();
    assert_eq!(req.path, "/api/v2.0/me/MailFolders/SentItems/messages");
    assert_eq!(req.q("$top").as_deref(), Some("3"));
    assert_eq!(
        req.q("$filter").as_deref(),
        Some("ReceivedDateTime ge 1900-01-01T00:00:00Z and IsRead eq false and From/EmailAddress/Address eq 'pat@contoso.com'")
    );
    // --json is merged over the flags (snake_case fields, real types).
    run(&[
        "messages",
        "--account",
        "contoso",
        "--limit",
        "9",
        "--json",
        r#"{"limit": 4, "folder": "drafts"}"#,
    ]);
    assert_eq!(server.last().q("$top").as_deref(), Some("4"));
    assert_eq!(
        server.last().path,
        "/api/v2.0/me/MailFolders/Drafts/messages"
    );
    // Aliases.
    run(&[
        "messages",
        "--account",
        "fabrikam.com",
        "--max-results",
        "2",
    ]);
    assert_eq!(server.last().q("$top").as_deref(), Some("2"));

    // ok=false -> exit 1, and the JSON still prints.
    let bad = run(&["messages", "--account", "contoso", "--folder", "everything"]);
    assert_eq!(bad.status.code(), Some(1));
    assert_eq!(json_out(&bad)["status"], json!("invalid_folder"));
    // Draft commands do nothing without --yes.
    let pending = run(&[
        "draft-new",
        "--account",
        "contoso",
        "--to",
        "a@contoso.com",
        "--subject",
        "s",
        "--body",
        "b",
    ]);
    assert_eq!(pending.status.code(), Some(1));
    assert_eq!(json_out(&pending)["status"], json!("confirmation_required"));
    // Errors become {ok:false, status:"error"}.
    let err = run(&["messages", "--account", "gmail"]);
    assert_eq!(err.status.code(), Some(1));
    let e = json_out(&err);
    assert_eq!(e["status"], json!("error"));
    assert!(e["message"]
        .as_str()
        .unwrap()
        .contains("Unknown account 'gmail'"));
    let bad_json = run(&["status", "--json", "{nope"]);
    assert_eq!(json_out(&bad_json)["status"], json!("error"));
    assert!(server.requests().iter().all(|r| r.method == "GET"));
}

/// A fake Chrome: /json/list over HTTP and a DevTools websocket answering
/// Runtime.evaluate (the MSAL cache) and Network.getAllCookies.
fn fake_chrome() -> (Fake, std::thread::JoinHandle<()>) {
    let ws = TcpListener::bind("127.0.0.1:0").unwrap();
    let ws_port = ws.local_addr().unwrap().port();
    let handle = std::thread::spawn(move || {
        let (stream, _) = ws.accept().unwrap();
        let mut sock = tungstenite::accept(stream).unwrap();
        loop {
            let msg = match sock.read() {
                Ok(tungstenite::Message::Text(t)) => t.to_string(),
                Ok(_) => continue,
                Err(_) => break,
            };
            let req: Value = serde_json::from_str(&msg).unwrap();
            let result = match req["method"].as_str().unwrap() {
                "Runtime.evaluate" => json!({ "result": { "type": "object", "value": {
                    "refresh": [{ "secret": "rt-chrome", "clientId": "9199bf20-a13f-4107-85dc-02114787ef48", "homeAccountId": "oid-1.tenant-1", "environment": "login.microsoftonline.com" }],
                    "accounts": [{ "homeAccountId": "oid-1.tenant-1", "username": "me@contoso.com", "realm": "tenant-1" }],
                } } }),
                "Network.getAllCookies" => json!({ "cookies": [
                    { "name": "ESTSAUTHPERSISTENT", "value": "cookie-v1", "domain": ".login.microsoftonline.com", "path": "/", "expires": 1802000000.5 },
                    { "name": "SID", "value": "x", "domain": ".google.com", "path": "/", "expires": -1 },
                ] }),
                _ => json!({}),
            };
            sock.send(tungstenite::Message::text(
                json!({ "id": req["id"], "result": result }).to_string(),
            ))
            .unwrap();
        }
    });
    let http = Fake::start(move |req| {
        if req.path == "/json/list" {
            return Reply::json(
                200,
                json!([
                    { "type": "service_worker", "url": "https://outlook.cloud.microsoft/sw.js", "webSocketDebuggerUrl": "ws://127.0.0.1:1/x" },
                    { "type": "page", "url": "https://outlook.cloud.microsoft/mail/inbox", "webSocketDebuggerUrl": format!("ws://127.0.0.1:{ws_port}/devtools/page/1") },
                ]),
            );
        }
        Reply::not_found()
    });
    (http, handle)
}

fn fake_login() -> Fake {
    Fake::start(|req| {
        if req.path.ends_with("/oauth2/v2.0/token")
            && req.header("origin").as_deref() == Some("https://outlook.cloud.microsoft")
        {
            let exp = chrono::Utc::now().timestamp() + 3600;
            return Reply::json(
                200,
                json!({
                    "access_token": jwt(json!({ "aud": "https://outlook.office.com", "tid": "tenant-1", "exp": exp })),
                    "refresh_token": "rt-next",
                    "id_token": jwt(json!({ "tid": "tenant-1", "oid": "oid-1", "preferred_username": "me@contoso.com" })),
                }),
            );
        }
        if req.path.ends_with("/oauth2/v2.0/authorize") {
            return Reply::json(302, json!({})).header(
                "location",
                "https://outlook.cloud.microsoft/mail/#error=login_required",
            );
        }
        Reply::json(400, json!({ "error": "invalid_request" }))
    })
}

#[test]
fn auth_commands_end_to_end() {
    let login = fake_login();
    let (chrome, ws_thread) = fake_chrome();
    let chrome_port = chrome.base.rsplit(':').next().unwrap().to_string();
    let dir = config_dir(json!([]));
    std::fs::remove_file(dir.path().join("config.json")).unwrap();
    let run = |args: &[&str]| {
        cli(&dir)
            .env("OUTLOOK_WEB_LOGIN_BASE_URL", &login.base)
            .args(args)
            .output()
            .unwrap()
    };

    // auth chrome: reads the MSAL refresh token + login cookies, then verifies with a token.
    let out = run(&[
        "auth",
        "chrome",
        "--account",
        "Work",
        "--cdp-port",
        &chrome_port,
    ]);
    let v = json_out(&out);
    assert!(out.status.success(), "{v}");
    assert_eq!(v["account"], json!("work"));
    assert_eq!(v["verified"], json!("token minted via refresh_token"));
    assert_eq!(v["username"], json!("me@contoso.com"));
    assert_eq!(v["source"], json!(format!("chrome:{chrome_port}")));
    ws_thread.join().unwrap();
    let saved: Value = serde_json::from_str(
        &std::fs::read_to_string(dir.path().join("sessions/work.json")).unwrap(),
    )
    .unwrap();
    let keys: Vec<&str> = saved
        .as_object()
        .unwrap()
        .keys()
        .map(String::as_str)
        .collect();
    assert_eq!(
        keys,
        [
            "source",
            "client_id",
            "origin",
            "redirect_uri",
            "tenant_id",
            "home_account_id",
            "username",
            "refresh_token",
            "refresh_token_obtained_at",
            "cookies",
            "access_token",
            "version",
            "account",
            "updated_at"
        ]
    );
    assert_eq!(saved["refresh_token"], json!("rt-next"));
    assert_eq!(saved["tenant_id"], json!("tenant-1"));
    assert_eq!(saved["home_account_id"], json!("oid-1.tenant-1"));
    assert_eq!(
        saved["cookies"],
        json!([{ "name": "ESTSAUTHPERSISTENT", "value": "cookie-v1", "domain": ".login.microsoftonline.com", "path": "/", "expires": 1802000000 }])
    );
    assert_eq!(
        saved["access_token"]["audience"],
        json!("https://outlook.office.com")
    );
    // The Chrome port is remembered in config.json (mode 0600).
    let config: Value =
        serde_json::from_str(&std::fs::read_to_string(dir.path().join("config.json")).unwrap())
            .unwrap();
    assert_eq!(
        config,
        json!({ "accounts": [{ "name": "work", "cdp_port": chrome_port.parse::<u16>().unwrap(), "username": "me@contoso.com" }] })
    );
    #[cfg(unix)]
    {
        use std::os::unix::fs::PermissionsExt;
        assert_eq!(
            std::fs::metadata(dir.path().join("config.json"))
                .unwrap()
                .permissions()
                .mode()
                & 0o777,
            0o600
        );
        assert_eq!(
            std::fs::metadata(dir.path().join("sessions/work.json"))
                .unwrap()
                .permissions()
                .mode()
                & 0o777,
            0o600
        );
    }

    // auth status and accounts never print secrets.
    let status = run(&["auth", "status"]);
    let s = json_out(&status);
    assert_eq!(s["accounts"][0]["account"], json!("work"));
    assert_eq!(s["accounts"][0]["refresh_token"], json!(true));
    assert_eq!(
        s["accounts"][0]["sign_in_cookie_expires"],
        json!("2027-02-07")
    );
    assert_eq!(
        s["accounts"][0]["cdp_port"],
        json!(chrome_port.parse::<u16>().unwrap())
    );
    let accounts = json_out(&run(&["accounts"]));
    assert_eq!(
        accounts["accounts"][0],
        json!({ "account": "work", "username": "me@contoso.com", "aliases": [], "cdp_port": chrome_port.parse::<u16>().unwrap(), "saved_session": true })
    );
    let secrets = regex::Regex::new(r"rt-|cookie-v|eyJ").unwrap();
    for out in [&status.stdout, &run(&["auth", "refresh", "--all"]).stdout] {
        assert!(
            !secrets.is_match(&String::from_utf8_lossy(out)),
            "no secrets"
        );
    }

    // auth cookies from a Netscape cookies.txt on stdin: the silent sign-in is refused here,
    // so it reports why and exits 1, but the cookies are saved.
    let txt = "#HttpOnly_.login.microsoftonline.com\tTRUE\t/\tTRUE\t1802000000\tESTSAUTHPERSISTENT\tcookie-v5\n";
    let out = cli(&dir)
        .env("OUTLOOK_WEB_LOGIN_BASE_URL", &login.base)
        .args([
            "auth",
            "cookies",
            "--account",
            "other",
            "--file",
            "-",
            "--username",
            "me@fabrikam.com",
        ])
        .write_stdin(txt)
        .output()
        .unwrap();
    let v = json_out(&out);
    assert_eq!(out.status.code(), Some(1));
    assert_eq!(v["sign_in_cookie"], json!(true));
    assert!(v["verified"][0]
        .as_str()
        .unwrap()
        .contains("login_required"));
    assert!(!secrets.is_match(&v.to_string()));

    // logout removes the session.
    let gone = json_out(&run(&["auth", "logout", "--account", "other"]));
    assert_eq!(
        gone,
        json!({ "ok": true, "account": "other", "removed": true })
    );
    // --account is required for logout.
    assert_eq!(
        json_out(&run(&["auth", "logout"]))["status"],
        json!("error")
    );
}

#[test]
fn draft_new_attach_flag_repeats_via_cli() {
    let server = Fake::start(|req| {
        if req.method == "POST" && req.path == "/api/v2.0/me/messages" {
            let b = req.json();
            return Reply::json(
                201,
                json!({
                    "Id": "NEW_CLI_1",
                    "Subject": b["Subject"],
                    "IsDraft": true,
                    "ToRecipients": b["ToRecipients"],
                    "CcRecipients": b["CcRecipients"],
                    "WebLink": ""
                }),
            );
        }
        if req.method == "POST" && req.path == "/api/v2.0/me/messages/NEW_CLI_1/attachments" {
            return Reply::json(201, json!({ "Id": "ATT_CLI" }));
        }
        Reply::not_found()
    });
    let dir = two_accounts();
    let token = jwt(json!({ "aud": "https://outlook.office.com", "scp": "Mail.ReadWrite" }));
    let f1 = dir.path().join("one.pdf");
    let f2 = dir.path().join("two.txt");
    std::fs::write(&f1, b"%PDF-1.4 one").unwrap();
    std::fs::write(&f2, b"two").unwrap();

    let out = cli(&dir)
        .env("OUTLOOK_REST_BASE_URL", &server.base)
        .env("OUTLOOK_TEST_TOKEN", &token)
        .args([
            "draft-new",
            "--account",
            "contoso",
            "--to",
            "pat@contoso.com",
            "--subject",
            "Receipts",
            "--body",
            "Attached.",
            "--attach",
            f1.to_str().unwrap(),
            "--attach",
            f2.to_str().unwrap(),
            "--yes",
        ])
        .output()
        .unwrap();
    assert!(
        out.status.success(),
        "{}",
        String::from_utf8_lossy(&out.stdout)
    );
    let v = json_out(&out);
    assert_eq!(v["status"], json!("draft_saved"));
    assert_eq!(v["attachments"].as_array().unwrap().len(), 2);
    assert_eq!(v["attachments"][0]["name"], json!("one.pdf"));
    assert_eq!(v["attachments"][1]["name"], json!("two.txt"));
}

#[test]
fn auth_export_and_import_roundtrip() {
    let src = two_accounts();
    // Seed saved sessions for both accounts on source machine.
    let sessions_dir = src.path().join("sessions");
    std::fs::create_dir_all(&sessions_dir).unwrap();
    std::fs::write(
        sessions_dir.join("contoso.json"),
        serde_json::to_string_pretty(&json!({
            "version": 1,
            "account": "contoso",
            "username": "jane@contoso.com",
            "tenant_id": "tenant-c",
            "refresh_token": "RT_SECRET_CONTOSO",
            "cookies": [
                { "name": "ESTSAUTHPERSISTENT", "value": "COOKIE_CONTOSO", "domain": ".login.microsoftonline.com", "path": "/", "expires": 4102444800i64 }
            ]
        }))
        .unwrap(),
    )
    .unwrap();
    std::fs::write(
        sessions_dir.join("fabrikam.json"),
        serde_json::to_string_pretty(&json!({
            "version": 1,
            "account": "fabrikam",
            "username": "jane@fabrikam.com",
            "tenant_id": "tenant-f",
            "refresh_token": "RT_SECRET_FABRIKAM",
            "cookies": [
                { "name": "ESTSAUTHPERSISTENT", "value": "COOKIE_FABRIKAM", "domain": ".login.microsoftonline.com", "path": "/", "expires": 4102444800i64 }
            ]
        }))
        .unwrap(),
    )
    .unwrap();

    // 1. Export all accounts to a private file with --output; stdout must NOT contain secrets.
    let bundle_path = src.path().join("exported.json");
    let exp_file_out = cli(&src)
        .args(["auth", "export", "--output", bundle_path.to_str().unwrap()])
        .output()
        .unwrap();
    assert!(exp_file_out.status.success());
    let exp_meta = json_out(&exp_file_out);
    assert_eq!(exp_meta["ok"], json!(true));
    assert_eq!(exp_meta["count"], json!(2));
    assert!(!exp_meta.to_string().contains("RT_SECRET"));
    assert!(!exp_meta.to_string().contains("COOKIE_"));
    let stderr_str = String::from_utf8_lossy(&exp_file_out.stderr);
    assert!(stderr_str.contains("Warning:"));

    #[cfg(unix)]
    {
        use std::os::unix::fs::PermissionsExt;
        let mode = std::fs::metadata(&bundle_path)
            .unwrap()
            .permissions()
            .mode()
            & 0o777;
        assert_eq!(mode, 0o600);
    }

    // 2. Import all accounts on a clean target machine with --no-verify; stdout must NOT contain secrets.
    let dst = tempfile::tempdir().unwrap();
    let imp_out = cli(&dst)
        .args([
            "auth",
            "import",
            "--file",
            bundle_path.to_str().unwrap(),
            "--no-verify",
        ])
        .output()
        .unwrap();
    assert!(imp_out.status.success());
    let imp_v = json_out(&imp_out);
    assert_eq!(imp_v["ok"], json!(true));
    assert_eq!(imp_v["imported"], json!(2));
    assert!(!imp_v.to_string().contains("RT_SECRET"));
    assert!(!imp_v.to_string().contains("COOKIE_"));

    // Verify status and aliases/username survived on target, without copying source cdp_port.
    let status = json_out(&cli(&dst).args(["auth", "status"]).output().unwrap());
    assert_eq!(status["accounts"].as_array().unwrap().len(), 2);
    assert_eq!(status["accounts"][0]["saved"], json!(true));
    assert_eq!(status["accounts"][0]["sign_in_cookie"], json!(true));
    assert_eq!(status["accounts"][0]["cdp_port"], Value::Null);

    // 3. Export single account to stdout and pipe to stdin (`--file -`) on another clean target.
    let exp_stdout = cli(&src)
        .args(["auth", "export", "--account", "contoso"])
        .output()
        .unwrap();
    assert!(exp_stdout.status.success());
    let dst2 = tempfile::tempdir().unwrap();
    let imp_stdin = cli(&dst2)
        .args(["auth", "import", "--file", "-", "--no-verify"])
        .write_stdin(exp_stdout.stdout)
        .output()
        .unwrap();
    assert!(imp_stdin.status.success());
    let imp2_v = json_out(&imp_stdin);
    assert_eq!(imp2_v["imported"], json!(1));
    assert_eq!(imp2_v["accounts"][0]["account"], json!("contoso"));

    // 4. Import a raw single-account session file directly.
    let dst3 = tempfile::tempdir().unwrap();
    let imp_raw = cli(&dst3)
        .args([
            "auth",
            "import",
            "--file",
            sessions_dir.join("fabrikam.json").to_str().unwrap(),
            "--no-verify",
        ])
        .output()
        .unwrap();
    assert!(imp_raw.status.success());
    let imp3_v = json_out(&imp_raw);
    assert_eq!(imp3_v["imported"], json!(1));
    assert_eq!(imp3_v["accounts"][0]["account"], json!("fabrikam"));

    // 5. Importing invalid JSON fails cleanly.
    let bad = cli(&dst3)
        .args(["auth", "import", "--file", "-", "--no-verify"])
        .write_stdin("not json")
        .output()
        .unwrap();
    assert_eq!(bad.status.code(), Some(1));
    assert_eq!(json_out(&bad)["ok"], json!(false));
}

#[test]
fn draft_reply_to_and_cc_flags_print_add_recipient_hint() {
    let dir = tempfile::tempdir().unwrap();
    for bad_flag in ["--cc", "--to"] {
        let out = cli(&dir)
            .args([
                "draft-reply",
                "--account",
                "work",
                "--id",
                "MSG_1",
                bad_flag,
                "jane@contoso.com",
            ])
            .output()
            .unwrap();
        assert!(!out.status.success(), "{bad_flag} should fail");
        let stderr = String::from_utf8_lossy(&out.stderr);
        assert!(
            stderr.contains("--add-to / --add-cc"),
            "expected --add-to / --add-cc hint for {bad_flag}, got: {stderr}"
        );
        assert!(
            stderr.contains("quoted original"),
            "expected quoted-original guidance for {bad_flag}, got: {stderr}"
        );
    }
}
