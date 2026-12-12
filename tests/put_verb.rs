//! The `put` verb at the answer seam: what it answers from what `replace`
//! did and where the bytes went, rendered as `render` renders it, without a
//! process. What `replace` does is `tests/replace.rs`'s.
//!
//! Every input is built by the fixture builder; none was saved by Office.

mod support;

use serde_json::json;
use support::fixture::{Module, Project};
use vbasplice::{JsonStyle, OutputMode, Rendered, TextStyle, answer, render, replace};

const JSON: OutputMode = OutputMode::Json(JsonStyle::Compact);
const TSV: OutputMode = OutputMode::Text(TextStyle::Tsv);
const TABLE: OutputMode = OutputMode::Text(TextStyle::Table);

fn text(bytes: &[u8]) -> &str {
    std::str::from_utf8(bytes).unwrap()
}

fn envelope(rendered: &Rendered) -> serde_json::Value {
    serde_json::from_slice(&rendered.stdout).unwrap()
}

/// A project with p-code and a project cache, and a module to write.
fn project() -> Vec<u8> {
    Project::new()
        .module(Module::document("ThisWorkbook"))
        .module(Module::procedural("Synartisi").unicode_name("Συνάρτηση"))
        .build()
}

/// A source other than the one stored, which is the `Attribute` line and
/// `Option Explicit`.
const NEW: &[u8] = b"Attribute VB_Name = \"Synartisi\"\r\nOption Private Module\r\n";

fn put(source: &[u8], written_to: Option<&str>, mode: OutputMode) -> Rendered {
    let replaced = replace(&project(), "συνάρτηση", source).unwrap();
    render(answer::put(&replaced, written_to), mode)
}

#[test]
fn a_write_answers_one_row() {
    let rendered = put(NEW, Some("out/vbaProject.bin"), TSV);

    assert_eq!(
        text(&rendered.stdout),
        "Συνάρτηση\tyes\tout/vbaProject.bin\tyes\tyes\n"
    );
    assert_eq!(rendered.stderr, "");
    assert_eq!(rendered.exit, 0);
}

#[test]
fn a_write_on_a_terminal_is_a_table_under_its_headers() {
    let rendered = put(NEW, Some("vbaProject.bin"), TABLE);

    assert_eq!(
        text(&rendered.stdout),
        "MODULE     CHANGED  WRITTEN TO      P-CODE DROPPED  CACHE DROPPED\n\
         Συνάρτηση  yes      vbaProject.bin  yes             yes\n"
    );
}

#[test]
fn a_write_answers_its_fields_in_the_envelope() {
    let rendered = put(NEW, Some("vbaProject.bin"), JSON);

    assert_eq!(
        envelope(&rendered),
        json!({
            "ok": true,
            "schema_version": 1,
            "changed": true,
            "module": "Συνάρτηση",
            "written_to": "vbaProject.bin",
            "dropped": { "p_code": true, "project_cache": true },
        })
    );
    assert_eq!(rendered.exit, 0);
}

#[test]
fn a_write_that_changes_nothing_in_place_was_written_nowhere() {
    let stored = b"Attribute VB_Name = \"Synartisi\"\r\nOption Explicit\r\n";
    let unchanged = replace(&project(), "Συνάρτηση", stored).unwrap();

    let json = render(answer::put(&unchanged, None), JSON);
    let tsv = render(answer::put(&unchanged, None), TSV);

    assert_eq!(
        envelope(&json),
        json!({
            "ok": true,
            "schema_version": 1,
            "changed": false,
            "module": "Συνάρτηση",
            "written_to": null,
            "dropped": { "p_code": false, "project_cache": false },
        })
    );
    assert_eq!(text(&tsv.stdout), "Συνάρτηση\tno\t\tno\tno\n");
}

#[test]
fn help_json_documents_what_put_answers() {
    let text = vbasplice::help::Topic::Json.text();

    assert!(text.contains("WHAT PUT ANSWERS"), "{text}");
    for field in [
        "changed",
        "module",
        "written_to",
        "dropped",
        "p_code",
        "project_cache",
    ] {
        assert!(text.contains(field), "{field}: {text}");
    }
}
