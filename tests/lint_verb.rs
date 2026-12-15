//! The `lint` verb at the answer seam: what it answers from an opened
//! package or VBA project, rendered as `render` renders it, without a
//! process. What a rule finds in a source is `tests/language.rs`'s.
//!
//! Every input is built by the fixture builder; none was saved by Office.

mod support;

use support::fixture::{Module, Package, Project};
use vbasplice::language::Host;
use vbasplice::{ErrorCode, JsonStyle, OutputMode, Rendered, TextStyle, answer, open, render};

const JSON: OutputMode = OutputMode::Json(JsonStyle::Compact);
const TSV: OutputMode = OutputMode::Text(TextStyle::Tsv);
const TABLE: OutputMode = OutputMode::Text(TextStyle::Table);

/// The sentence of `option-explicit-missing`, transcribed.
const SENTENCE: &str = "The module has code and no Option Explicit statement, so a misspelt \
                        variable name is a new variable.";

fn lint(bytes: &[u8], module: Option<&str>, mode: OutputMode) -> Rendered {
    render(
        answer::lint(open(bytes).unwrap(), module, Some(Host::Excel), &[]),
        mode,
    )
}

fn json(rendered: &Rendered) -> serde_json::Value {
    serde_json::from_slice(&rendered.stdout).unwrap()
}

fn text(rendered: &Rendered) -> &str {
    std::str::from_utf8(&rendered.stdout).unwrap()
}

/// Four modules, listed by the project in an order that is not the order of
/// their names: two with code and no `Option Explicit`, one with the
/// statement, and one with no code.
fn example() -> Project {
    Project::new()
        .module(Module::document("ThisWorkbook"))
        .module(Module::procedural("Module2").source(
            "Attribute VB_Name = \"Module2\"\r\n' a note\r\nSub B()\r\n    n = 1\r\nEnd Sub\r\n",
        ))
        .module(
            Module::procedural("Module1").source(
                "Attribute VB_Name = \"Module1\"\r\nOption Explicit\r\nSub A()\r\nEnd Sub\r\n",
            ),
        )
        .module(
            Module::class("Class1")
                .source("Attribute VB_Name = \"Class1\"\r\nPublic Total As Long\r\n"),
        )
}

#[test]
fn lint_under_json_gives_the_findings_of_every_module_in_order_of_name() {
    let rendered = lint(&Package::new(example().build()).build(), None, JSON);

    assert_eq!(
        json(&rendered),
        serde_json::json!({
            "ok": true,
            "schema_version": 1,
            "findings": [
                {
                    "module": "Class1",
                    "first_line": 2,
                    "last_line": 2,
                    "rule": "option-explicit-missing",
                    "message": SENTENCE,
                },
                {
                    "module": "Module2",
                    "first_line": 3,
                    "last_line": 3,
                    "rule": "option-explicit-missing",
                    "message": SENTENCE,
                },
            ],
            "rules_not_run": [],
        })
    );
    assert_eq!(rendered.stderr, "");
    assert_eq!(rendered.exit, 0);
}

#[test]
fn lint_in_a_pipe_is_one_row_per_finding() {
    let rendered = lint(&example().build(), None, TSV);

    assert_eq!(
        text(&rendered),
        format!(
            "Class1\t2\t2\toption-explicit-missing\t{SENTENCE}\n\
             Module2\t3\t3\toption-explicit-missing\t{SENTENCE}\n"
        )
    );
    assert_eq!(rendered.exit, 0);
}

#[test]
fn lint_on_a_terminal_is_a_table_under_its_headers() {
    let rendered = lint(&example().build(), None, TABLE);

    assert_eq!(
        text(&rendered)
            .lines()
            .next()
            .unwrap()
            .split("  ")
            .filter(|head| !head.is_empty())
            .map(str::trim)
            .collect::<Vec<_>>(),
        ["MODULE", "FIRST LINE", "LAST LINE", "RULE", "FINDING"]
    );
}

#[test]
fn lint_of_one_module_gives_that_modules_findings_its_name_taken_without_regard_to_case() {
    let bytes = example().build();

    let rendered = lint(&bytes, Some("mODULE2"), JSON);
    assert_eq!(
        json(&rendered)["findings"],
        serde_json::json!([{
            "module": "Module2",
            "first_line": 3,
            "last_line": 3,
            "rule": "option-explicit-missing",
            "message": SENTENCE,
        }])
    );

    let rendered = lint(&bytes, Some("module1"), JSON);
    assert_eq!(json(&rendered)["findings"], serde_json::json!([]));
    assert_eq!(rendered.exit, 0);
}

#[test]
fn a_module_there_is_not_is_not_found() {
    let rendered = lint(&example().build(), Some("Module9"), JSON);

    assert_eq!(
        json(&rendered)["error"]["code"],
        ErrorCode::NotFound.as_str()
    );
    assert_eq!(rendered.exit, 3);
}

#[test]
fn a_package_with_no_vba_project_answers_no_findings() {
    let bytes = Package::without_vba_project().build();

    let rendered = lint(&bytes, None, JSON);
    assert_eq!(
        json(&rendered),
        serde_json::json!({
            "ok": true,
            "schema_version": 1,
            "findings": [],
            "rules_not_run": [],
        })
    );
    assert_eq!(rendered.exit, 0);

    let rendered = lint(&bytes, None, TSV);
    assert_eq!(text(&rendered), "");
    assert_eq!(rendered.exit, 0);
}

#[test]
fn a_module_named_in_a_package_with_no_vba_project_is_not_found_as_get_has_it() {
    let bytes = Package::without_vba_project().build();

    let rendered = lint(&bytes, Some("Module1"), JSON);

    assert_eq!(
        json(&rendered)["error"]["code"],
        ErrorCode::NotFound.as_str()
    );
    assert_eq!(rendered.exit, 3);
}

#[test]
fn one_source_that_does_not_decode_refuses_the_whole_answer_with_exit_4() {
    let bytes = example()
        .code_page(65001)
        .module(Module::procedural("Module3").source_bytes(b"' a\xFFb\r\n"))
        .build();

    let rendered = lint(&bytes, None, JSON);

    assert_eq!(
        json(&rendered),
        serde_json::json!({
            "ok": false,
            "schema_version": 1,
            "error": {
                "code": "refused",
                "message": "the module Module3's source holds bytes that do not decode from \
                            the VBA project's code page, so the package is not linted: \
                            findings for some of its modules could pass for findings for all \
                            of them; the get verb with --raw shows its bytes as they are \
                            stored",
            },
        })
    );
    assert_eq!(rendered.exit, 4);
}

#[test]
fn a_locked_project_is_linted_like_any_other() {
    let locked = lint(&example().locked().build(), None, TSV);
    let open = lint(&example().build(), None, TSV);

    assert_eq!(text(&locked), text(&open));
    assert_eq!(text(&locked).lines().count(), 2);
}

#[test]
fn a_project_that_records_code_page_0_warns_of_the_one_chosen() {
    let rendered = lint(&example().code_page(0).build(), None, JSON);

    assert_eq!(json(&rendered)["findings"].as_array().unwrap().len(), 2);
    assert!(
        rendered.stderr.starts_with("warning: ") && rendered.stderr.contains("code page 0"),
        "{}",
        rendered.stderr
    );
}

#[test]
fn help_json_documents_what_lint_answers() {
    let text = vbasplice::help::Topic::Json.text();

    assert!(text.contains("WHAT LINT ANSWERS"), "{text}");
    for field in [
        "findings",
        "module",
        "first_line",
        "last_line",
        "rule",
        "message",
    ] {
        assert!(text.contains(field), "{field}: {text}");
    }
}
