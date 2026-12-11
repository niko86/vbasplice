//! The `fingerprint` verb at the answer seam: what it answers from an opened
//! package or VBA project, rendered as `render` renders it, without a
//! process. What the fingerprints are is `tests/fingerprint.rs`'s.
//!
//! Every input is built by the fixture builder; none was saved by Office.

mod support;

use support::fixture::{Module, Package, Project};
use support::fp1::{CLASS1, MODULE1, PROJECT, example};
use support::fp2;
use vbasplice::fingerprint::Scheme;
use vbasplice::{ErrorCode, JsonStyle, OutputMode, Rendered, TextStyle, answer, open, render};

const JSON: OutputMode = OutputMode::Json(JsonStyle::Compact);
const TSV: OutputMode = OutputMode::Text(TextStyle::Tsv);
const TABLE: OutputMode = OutputMode::Text(TextStyle::Table);

fn fingerprint(bytes: &[u8], mode: OutputMode) -> Rendered {
    render(answer::fingerprint(open(bytes).unwrap(), Scheme::Fp1), mode)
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

#[test]
fn fingerprint_under_fp2_gives_the_fp2_values_whatever_a_forms_base() {
    for base in [fp2::BASE, fp2::NEXT_BASE] {
        let rendered = render(
            answer::fingerprint(open(&fp2::example(base).build()).unwrap(), Scheme::Fp2),
            JSON,
        );

        assert_eq!(
            json(&rendered),
            serde_json::json!({
                "ok": true,
                "schema_version": 1,
                "modules": [
                    {"name": "Module1", "type": "procedural", "fingerprint": fp2::MODULE1},
                    {"name": "UserForm1", "type": "designer", "fingerprint": fp2::FORM},
                ],
                "project_fingerprint": fp2::PROJECT,
            })
        );
    }
}
