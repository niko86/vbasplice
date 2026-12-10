//! Contract tests: the built binary observed from outside, through its argv,
//! its two streams and its exit code, and nothing else.
//!
//! What is here is what needs a process: what clap does before a verb is
//! reached, the argv scan that decides the shape of a usage error before clap
//! can, and that a real run's answer reaches the right stream with the right
//! exit code. How an answer is laid out is asserted at the library seam, in
//! `render.rs`, and the whole exit-code table in `exit_codes.rs`.

mod support;

use serde_json::json;
use support::binary::{exit_code, json, run, stderr, stdout};

const VERSION: &str = env!("CARGO_PKG_VERSION");

#[test]
fn a_verb_answers_in_text_on_stdout_and_exits_zero() {
    let out = run(&["version"]);

    assert_eq!(exit_code(&out), 0);
    assert_eq!(stdout(&out), format!("vbasplice {VERSION}\n"));
    assert_eq!(stderr(&out), "", "a success says nothing on stderr");
}

#[test]
fn a_verb_answers_under_json_with_one_envelope_and_exits_zero() {
    let out = run(&["version", "--json"]);

    assert_eq!(exit_code(&out), 0);
    assert_eq!(
        json(&out),
        json!({"ok": true, "schema_version": 1, "version": VERSION})
    );
    assert_eq!(stderr(&out), "");
}

#[test]
fn an_unknown_flag_is_a_usage_error_in_text_on_stderr() {
    let out = run(&["version", "--nope"]);

    assert_eq!(exit_code(&out), 2);
    assert_eq!(stdout(&out), "", "a failure in text leaves stdout empty");
    let said = stderr(&out);
    assert!(said.starts_with("error: "), "{said}");
    assert!(
        said.contains("--nope"),
        "the offending flag is named: {said}"
    );
    assert!(said.contains("Usage:"), "the usage line is offered: {said}");
}

#[test]
fn an_unknown_flag_under_json_is_a_usage_error_in_the_envelope() {
    let out = run(&["version", "--nope", "--json"]);

    assert_eq!(exit_code(&out), 2);
    assert_eq!(
        stderr(&out),
        "",
        "under --json the envelope is the whole response"
    );
    let body = json(&out);
    assert_eq!(body["ok"], json!(false));
    assert_eq!(body["schema_version"], json!(1));
    assert_eq!(body["error"]["code"], json!("usage"));
    let message = body["error"]["message"].as_str().expect("a message");
    assert!(message.contains("--nope"), "{message}");
    assert!(message.contains("Usage:"), "{message}");
}

#[test]
fn a_topic_there_is_none_of_is_a_usage_error() {
    let out = run(&["help", "nope", "--json"]);

    assert_eq!(exit_code(&out), 2);
    assert_eq!(json(&out)["error"]["code"], json!("usage"));
}

#[test]
fn a_missing_verb_is_a_usage_error_in_either_shape() {
    assert_eq!(exit_code(&run(&[])), 2);
    let out = run(&["--json"]);
    assert_eq!(exit_code(&out), 2);
    assert_eq!(json(&out)["error"]["code"], json!("usage"));
}

/// clap lexes `--json=x` as the `--json` flag before rejecting the value, so
/// the scan that decides the shape of a usage error sees it the same way.
#[test]
fn a_value_glued_to_json_still_selects_the_envelope() {
    let out = run(&["version", "--json=true"]);

    assert_eq!(exit_code(&out), 2);
    assert_eq!(json(&out)["error"]["code"], json!("usage"));
}

#[test]
fn json_after_the_double_dash_is_an_operand_not_a_flag() {
    let out = run(&["version", "--", "--json"]);

    assert_eq!(exit_code(&out), 2);
    assert_eq!(
        stdout(&out),
        "",
        "`--` made --json an operand, so no envelope"
    );
    assert!(stderr(&out).starts_with("error: "));
}

#[test]
fn help_and_version_flags_stay_text_and_exit_zero() {
    for args in [["--help"], ["--version"]] {
        let out = run(&args);
        assert_eq!(exit_code(&out), 0, "{args:?}");
        assert!(!stdout(&out).is_empty(), "{args:?} prints on stdout");
        assert_eq!(stderr(&out), "", "{args:?}");
    }
}

/// The other half of the rule, pretty on a terminal, is held at the library
/// seam: a spawned process has no terminal to give it.
#[test]
fn json_is_one_compact_line_when_stdout_is_a_pipe() {
    let body = stdout(&run(&["version", "--json"]));

    assert_eq!(body.lines().count(), 1, "{body}");
    assert!(
        !body.contains(": "),
        "compact JSON has no space after a colon: {body}"
    );
}

#[test]
fn help_json_carries_the_topic_and_its_text_in_the_envelope() {
    let out = run(&["help", "json", "--json"]);

    assert_eq!(exit_code(&out), 0);
    let body = json(&out);
    assert_eq!(body["topic"], json!("json"));
    let text = body["text"].as_str().expect("the text is a string");
    assert!(text.starts_with("THE JSON ENVELOPE\n"), "{text}");
}

/// clap is built without its `color` feature, so nothing it writes carries an
/// escape sequence, even for a usage error.
#[test]
fn nothing_written_is_coloured() {
    for args in [&["--help"][..], &["version", "--nope"][..]] {
        let out = run(args);
        assert!(!stdout(&out).contains('\u{1b}'), "{args:?}");
        assert!(!stderr(&out).contains('\u{1b}'), "{args:?}");
    }
}
