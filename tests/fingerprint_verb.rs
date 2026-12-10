//! The `fingerprint` verb at the answer seam: what it answers from an opened
//! package or VBA project, rendered as `render` renders it, without a
//! process. What the fingerprints are is `tests/fingerprint.rs`'s.
//!
//! Every input is built by the fixture builder; none was saved by Office.

mod support;

use support::fixture::{Module, Package, Project, Reference};
use vbasplice::{ErrorCode, JsonStyle, OutputMode, Rendered, TextStyle, answer, open, render};

const JSON: OutputMode = OutputMode::Json(JsonStyle::Compact);
const TSV: OutputMode = OutputMode::Text(TextStyle::Tsv);
const TABLE: OutputMode = OutputMode::Text(TextStyle::Table);

/// `docs/fingerprint.md`'s worked example, as `tests/fingerprint.rs` pins it.
const MODULE1: &str = "fp1:c1c868f4ccb8165b5fcedad2fa2e8803098dd884b8bbc326ad0f24a160002da2";
const CLASS1: &str = "fp1:11ecf58c89b8ec2571c0018550486513b014a72f2bb4c1f2e9b73d21efba4dca";
const PROJECT: &str = "fp1:72eff9452e03e62dd458b42c7cd9fea95d22ec847ea772d59b7883ba9efb7b78";

fn example() -> Project {
    Project::new()
        .module(Module::procedural("Module1").source("Option Explicit\r\nSub A()\r\nEnd Sub\r\n"))
        .module(Module::class("Class1").source("Attribute VB_PredeclaredId = True\r\n"))
        .references(vec![
            Reference::vba(),
            Reference::project(
                "Shared",
                r"*\CC:\Fixture\Projects\Shared.xlam",
                r"*\CShared.xlam",
                26,
                2,
            ),
        ])
}

fn fingerprint(bytes: &[u8], mode: OutputMode) -> Rendered {
    render(answer::fingerprint(open(bytes).unwrap()), mode)
}

fn json(rendered: &Rendered) -> serde_json::Value {
    serde_json::from_slice(&rendered.stdout).unwrap()
}

fn text(rendered: &Rendered) -> &str {
    std::str::from_utf8(&rendered.stdout).unwrap()
}

#[test]
fn fingerprint_under_json_gives_each_module_in_order_of_name_and_the_project() {
    let rendered = fingerprint(&Package::new(example().build()).build(), JSON);

    assert_eq!(
        json(&rendered),
        serde_json::json!({
            "ok": true,
            "schema_version": 1,
            "modules": [
                {"name": "Class1", "type": "class", "fingerprint": CLASS1},
                {"name": "Module1", "type": "procedural", "fingerprint": MODULE1},
            ],
            "project_fingerprint": PROJECT,
        })
    );
    assert_eq!(rendered.stderr, "");
    assert_eq!(rendered.exit, 0);
}

#[test]
fn fingerprint_in_a_pipe_is_one_row_per_module_then_the_projects() {
    let rendered = fingerprint(&example().build(), TSV);

    assert_eq!(
        text(&rendered),
        format!(
            "Class1\tclass\t{CLASS1}\n\
             Module1\tprocedural\t{MODULE1}\n\
             \tproject\t{PROJECT}\n"
        )
    );
}

#[test]
fn fingerprint_on_a_terminal_is_a_table_under_its_headers() {
    let rendered = fingerprint(&example().build(), TABLE);

    assert_eq!(
        text(&rendered)
            .lines()
            .next()
            .unwrap()
            .split_whitespace()
            .collect::<Vec<_>>(),
        ["NAME", "TYPE", "FINGERPRINT"]
    );
}

#[test]
fn a_package_with_no_vba_project_has_no_modules_and_a_null_project_fingerprint() {
    let bytes = Package::without_vba_project().build();

    let rendered = fingerprint(&bytes, JSON);
    assert_eq!(
        json(&rendered),
        serde_json::json!({
            "ok": true,
            "schema_version": 1,
            "modules": [],
            "project_fingerprint": null,
        })
    );

    let rendered = fingerprint(&bytes, TSV);
    assert_eq!(text(&rendered), "");
    assert_eq!(rendered.exit, 0);
}

#[test]
fn a_source_that_does_not_decode_is_refused_with_exit_4() {
    let bytes = Project::new()
        .code_page(65001)
        .module(Module::procedural("Module1").source_bytes(b"' a\xFFb\r\n"))
        .build();

    let rendered = fingerprint(&bytes, JSON);

    assert_eq!(
        json(&rendered)["error"]["code"],
        ErrorCode::Refused.as_str()
    );
    assert_eq!(rendered.exit, 4);
}

#[test]
fn a_project_that_records_code_page_0_warns_of_the_one_chosen() {
    let bytes = example().code_page(0).build();

    let rendered = fingerprint(&bytes, JSON);

    assert_eq!(json(&rendered)["project_fingerprint"], PROJECT);
    assert!(
        rendered.stderr.starts_with("warning: ") && rendered.stderr.contains("code page 0"),
        "{}",
        rendered.stderr
    );
}
