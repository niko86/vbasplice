//! The contract at the library seam: what one outcome puts on each stream and
//! what it exits with, asked of `render` without a process.

use vbasplice::render::crash;
use vbasplice::{Answer, Error, ErrorCode, JsonStyle, OutputMode, Rendered, TextStyle, render};

/// stdout as text, which every answer here is.
trait StdoutText {
    fn stdout_text(&self) -> String;
}

impl StdoutText for Rendered {
    fn stdout_text(&self) -> String {
        String::from_utf8(self.stdout.clone()).expect("stdout is UTF-8")
    }
}

#[test]
fn a_failure_under_json_is_the_envelope_with_its_code_and_stderr_stays_clean() {
    let rendered = render(
        Err(Error::not_found("no module named 'Module9'")),
        OutputMode::Json(JsonStyle::Compact),
    );

    assert_eq!(
        rendered.stdout_text(),
        "{\"ok\":false,\"schema_version\":1,\
         \"error\":{\"code\":\"not_found\",\"message\":\"no module named 'Module9'\"}}\n"
    );
    assert_eq!(rendered.stderr, "");
    assert_eq!(rendered.exit, 3);
}

#[test]
fn a_failure_in_text_leaves_the_data_channel_empty_and_says_so_on_stderr() {
    let rendered = render(
        Err(Error::unreadable("not a compound file")),
        OutputMode::Text(TextStyle::Tsv),
    );

    assert_eq!(rendered.stdout_text(), "");
    assert_eq!(rendered.stderr, "error: not a compound file\n");
    assert_eq!(rendered.exit, 5);
}

const HEADERS: [&str; 2] = ["NAME", "TYPE"];

fn modules() -> Answer {
    Answer::rows(
        serde_json::json!({"modules": [
            {"name": "Module1", "type": "procedural"},
            {"name": "ThisWorkbook", "type": "document"},
        ]}),
        &HEADERS,
        vec![
            vec!["Module1".to_owned(), "procedural".to_owned()],
            vec!["ThisWorkbook".to_owned(), "document".to_owned()],
        ],
    )
    .expect("every row is as wide as the headers")
}

#[test]
fn an_answer_under_json_is_its_payload_in_the_envelope_and_exits_zero() {
    let rendered = render(Ok(modules()), OutputMode::Json(JsonStyle::Compact));

    assert_eq!(
        rendered.stdout_text(),
        "{\"ok\":true,\"schema_version\":1,\"modules\":[\
         {\"name\":\"Module1\",\"type\":\"procedural\"},\
         {\"name\":\"ThisWorkbook\",\"type\":\"document\"}]}\n"
    );
    assert_eq!(rendered.stderr, "");
    assert_eq!(rendered.exit, 0);
}

#[test]
fn an_answer_on_a_terminal_is_a_table_padded_under_its_headers() {
    let rendered = render(Ok(modules()), OutputMode::Text(TextStyle::Table));

    assert_eq!(
        rendered.stdout_text(),
        "NAME          TYPE\n\
         Module1       procedural\n\
         ThisWorkbook  document\n"
    );
    assert_eq!(rendered.stderr, "");
    assert_eq!(rendered.exit, 0);
}

#[test]
fn an_answer_in_a_pipe_is_tab_separated_with_no_header() {
    let rendered = render(Ok(modules()), OutputMode::Text(TextStyle::Tsv));

    assert_eq!(
        rendered.stdout_text(),
        "Module1\tprocedural\nThisWorkbook\tdocument\n"
    );
}

#[test]
fn a_row_not_as_wide_as_the_headers_is_refused_as_internal() {
    for row in [
        vec!["Module1".to_owned()],
        vec!["a".into(), "b".into(), "c".into()],
    ] {
        let refused = Answer::rows(serde_json::json!({}), &HEADERS, vec![row.clone()])
            .expect_err("a row of the wrong width must not become an answer");

        assert_eq!(refused.code(), ErrorCode::Internal, "{row:?}");
    }
}

#[test]
fn a_payload_that_is_not_an_object_is_refused_as_internal() {
    let refused = Answer::rows(serde_json::json!(["Module1"]), &HEADERS, Vec::new())
        .expect_err("the envelope has nowhere to put a bare array");

    assert_eq!(refused.code(), ErrorCode::Internal);
}

/// Nothing to say is said with nothing: a pipe gets no blank line, and a
/// terminal still gets the header so a person can see what was asked.
#[test]
fn no_rows_leaves_the_header_alone_on_a_terminal_and_nothing_in_a_pipe() {
    let empty = || Answer::rows(serde_json::json!({"modules": []}), &HEADERS, Vec::new()).unwrap();

    assert_eq!(
        render(Ok(empty()), OutputMode::Text(TextStyle::Table)).stdout_text(),
        "NAME  TYPE\n"
    );
    assert_eq!(
        render(Ok(empty()), OutputMode::Text(TextStyle::Tsv)).stdout_text(),
        ""
    );
}

/// The crash rule, both halves of it: the envelope, so a program parsing
/// stdout can parse every outcome, and the diagnostic on stderr as well, the
/// one place the two channels both speak.
#[test]
fn a_crash_under_json_carries_the_envelope_and_still_reports_on_stderr() {
    let rendered = crash(
        Some(("src/dir.rs", 42)),
        "a record that is not there",
        OutputMode::Json(JsonStyle::Compact),
    );

    assert_eq!(rendered.exit, 1);
    assert_eq!(
        rendered.stdout_text(),
        "{\"ok\":false,\"schema_version\":1,\"error\":{\"code\":\"internal\",\
         \"message\":\"internal error at src/dir.rs:42: a record that is not there. \
         This is a bug in vbasplice; please report it with the command you ran.\"}}\n"
    );
    assert!(
        rendered
            .stderr
            .starts_with("error: internal error at src/dir.rs:42"),
        "{}",
        rendered.stderr
    );
}

#[test]
fn a_crash_in_text_says_nothing_on_stdout() {
    let rendered = crash(None, "panicked", OutputMode::Text(TextStyle::Tsv));

    assert_eq!(rendered.exit, 1);
    assert_eq!(rendered.stdout_text(), "");
    assert!(
        rendered
            .stderr
            .starts_with("error: internal error: panicked."),
        "{}",
        rendered.stderr
    );
}

#[test]
fn json_is_asked_for_and_the_terminal_decides_the_style_within_it() {
    assert_eq!(
        OutputMode::new(true, false),
        OutputMode::Json(JsonStyle::Compact)
    );
    assert_eq!(
        OutputMode::new(true, true),
        OutputMode::Json(JsonStyle::Pretty)
    );
    assert_eq!(
        OutputMode::new(false, false),
        OutputMode::Text(TextStyle::Tsv)
    );
    assert_eq!(
        OutputMode::new(false, true),
        OutputMode::Text(TextStyle::Table)
    );
}

#[test]
fn a_pretty_envelope_is_indented_and_says_what_a_compact_one_says() {
    let pretty = render(Ok(modules()), OutputMode::Json(JsonStyle::Pretty)).stdout_text();
    let compact = render(Ok(modules()), OutputMode::Json(JsonStyle::Compact)).stdout_text();

    assert!(
        pretty.starts_with("{\n  \"ok\": true,\n  \"schema_version\": 1,"),
        "{pretty}"
    );
    assert_eq!(
        serde_json::from_str::<serde_json::Value>(&pretty).unwrap(),
        serde_json::from_str::<serde_json::Value>(&compact).unwrap()
    );
}

/// Text that is a sentence is the same sentence on a terminal and in a pipe.
#[test]
fn a_line_is_the_same_line_in_either_text_style() {
    for style in [TextStyle::Table, TextStyle::Tsv] {
        let answer =
            Answer::line(serde_json::json!({"version": "0.1.0"}), "vbasplice 0.1.0").unwrap();
        assert_eq!(
            render(Ok(answer), OutputMode::Text(style)).stdout_text(),
            "vbasplice 0.1.0\n"
        );
    }
}
