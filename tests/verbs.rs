//! The `modules` and `get` verbs at the answer seam: what each answers from
//! an opened package or VBA project, rendered as `render` renders it, without
//! a process.
//!
//! Every input is built by the fixture builder; none was saved by Office.

mod support;

use support::fixture::{Module, Package, Project};
use vbasplice::{ErrorCode, JsonStyle, OutputMode, Rendered, TextStyle, answer, open, render};

const JSON: OutputMode = OutputMode::Json(JsonStyle::Compact);
const TSV: OutputMode = OutputMode::Text(TextStyle::Tsv);
const TABLE: OutputMode = OutputMode::Text(TextStyle::Table);

fn modules(bytes: &[u8], mode: OutputMode) -> Rendered {
    render(answer::modules(open(bytes).unwrap()), mode)
}

fn get(bytes: &[u8], name: &str, raw: bool, mode: OutputMode) -> Rendered {
    render(answer::get(open(bytes).unwrap(), name, raw), mode)
}

fn text(bytes: &[u8]) -> &str {
    std::str::from_utf8(bytes).unwrap()
}

fn project() -> Project {
    Project::new()
        .module(Module::document("ThisWorkbook"))
        .module(Module::procedural("Synartisi").unicode_name("Συνάρτηση"))
        .module(Module::class("Class1").without_unicode_name())
}

#[test]
fn modules_answers_one_row_per_module_in_dir_order() {
    let rendered = modules(&project().build(), TSV);

    assert_eq!(
        text(&rendered.stdout),
        "ThisWorkbook\tThisWorkbook\tThisWorkbook\tdocument\tyes\n\
         Synartisi\tΣυνάρτηση\tSynartisi\tprocedural\tyes\n\
         Class1\t\tClass1\tclass\tyes\n"
    );
    assert_eq!(rendered.stderr, "");
    assert_eq!(rendered.exit, 0);
}

#[test]
fn modules_on_a_terminal_is_a_table_under_its_headers() {
    let bytes = Project::new()
        .purged()
        .module(Module::procedural("Module1"))
        .build();

    assert_eq!(
        text(&modules(&bytes, TABLE).stdout),
        "NAME     UNICODE NAME  STREAM   TYPE        P-CODE\n\
         Module1  Module1       Module1  procedural  no\n"
    );
}

#[test]
fn modules_under_json_gives_every_field_and_null_for_a_missing_unicode_name() {
    let rendered = modules(&project().build(), JSON);
    let json: serde_json::Value = serde_json::from_slice(&rendered.stdout).unwrap();

    assert_eq!(
        json,
        serde_json::json!({
            "ok": true,
            "schema_version": 1,
            "modules": [
                {"name": "ThisWorkbook", "unicode_name": "ThisWorkbook",
                 "stream_name": "ThisWorkbook", "type": "document", "p_code": true},
                {"name": "Synartisi", "unicode_name": "Συνάρτηση",
                 "stream_name": "Synartisi", "type": "procedural", "p_code": true},
                {"name": "Class1", "unicode_name": null,
                 "stream_name": "Class1", "type": "class", "p_code": true},
            ]
        })
    );
}

#[test]
fn modules_of_a_package_with_no_vba_project_is_an_empty_list() {
    let bytes = Package::without_vba_project().build();

    assert_eq!(text(&modules(&bytes, TSV).stdout), "");
    assert_eq!(
        text(&modules(&bytes, JSON).stdout),
        "{\"ok\":true,\"schema_version\":1,\"modules\":[]}\n"
    );
}

#[test]
fn modules_of_a_package_lists_its_vba_project() {
    let bytes = Package::new(project().build()).build();

    assert_eq!(text(&modules(&bytes, TSV).stdout).lines().count(), 3);
}

#[test]
fn get_prints_the_source_with_its_line_endings_as_stored_and_its_nuls_trimmed() {
    let bytes = Project::new()
        .module(Module::procedural("Module1").source_bytes(b"Sub A()\r\n' lf\nEnd Sub\0\0"))
        .build();

    for mode in [TSV, TABLE] {
        let rendered = get(&bytes, "Module1", false, mode);
        assert_eq!(rendered.stdout, b"Sub A()\r\n' lf\nEnd Sub");
        assert_eq!(rendered.stderr, "");
        assert_eq!(rendered.exit, 0);
    }
}

#[test]
fn get_under_json_gives_the_module_and_its_source() {
    let bytes = Project::new()
        .module(
            Module::procedural("Synartisi")
                .unicode_name("Συνάρτηση")
                .source("Sub A()\r\nEnd Sub\r\n"),
        )
        .build();

    let rendered = get(&bytes, "συνάρτηση", false, JSON);

    assert_eq!(
        serde_json::from_slice::<serde_json::Value>(&rendered.stdout).unwrap(),
        serde_json::json!({
            "ok": true,
            "schema_version": 1,
            "module": "Συνάρτηση",
            "source": "Sub A()\r\nEnd Sub\r\n",
            "replaced": false,
        })
    );
}

#[test]
fn get_decodes_a_source_from_a_code_page_that_is_not_1252() {
    let bytes = Project::new()
        .code_page(1251)
        .module(
            Module::procedural("Модуль1")
                .mbcs_name(b"\xCC\xEE\xE4\xF3\xEB\xFC1")
                .source_bytes(b"' \xCF\xF0\xE8\xE2\xE5\xF2\r\n"),
        )
        .build();

    assert_eq!(
        text(&get(&bytes, "модуль1", false, TSV).stdout),
        "' Привет\r\n"
    );
}

/// UTF-8, in which 0xFF is never a byte.
fn undecodable() -> Vec<u8> {
    Project::new()
        .code_page(65001)
        .module(Module::procedural("Module1").source_bytes(b"' a\xFFb\r\n\0"))
        .build()
}

#[test]
fn get_under_json_says_when_bytes_did_not_decode() {
    let rendered = get(&undecodable(), "Module1", false, JSON);
    let json: serde_json::Value = serde_json::from_slice(&rendered.stdout).unwrap();

    assert_eq!(json["replaced"], true);
    assert_eq!(json["source"], "' a\u{FFFD}b\r\n");
}

#[test]
fn get_replaces_bytes_that_do_not_decode_and_warns_on_stderr() {
    for mode in [TSV, JSON] {
        let rendered = get(&undecodable(), "Module1", false, mode);

        assert!(text(&rendered.stdout).contains("' a\u{FFFD}b"), "{mode:?}");
        assert!(
            rendered.stderr.starts_with("warning: ") && rendered.stderr.contains("Module1"),
            "{mode:?}: {}",
            rendered.stderr
        );
        assert_eq!(rendered.exit, 0);
    }
}

#[test]
fn get_raw_writes_the_decompressed_bytes_untouched() {
    let rendered = get(&undecodable(), "Module1", true, TSV);

    assert_eq!(rendered.stdout, b"' a\xFFb\r\n\0");
    assert_eq!(rendered.stderr, "");
}

#[test]
fn get_reads_a_designer_module_like_any_other() {
    let project = Project::new().module(Module::designer("UserForm1"));

    assert_eq!(
        get(&project.build(), "userform1", false, TSV).stdout,
        project.source_of(0)
    );
}

#[test]
fn get_a_module_there_is_not_is_not_found() {
    for bytes in [project().build(), Package::without_vba_project().build()] {
        let outcome = answer::get(open(&bytes).unwrap(), "Module9", false);

        let err = outcome.unwrap_err();
        assert_eq!(err.code(), ErrorCode::NotFound);
        assert!(err.message().contains("Module9"), "{}", err.message());
    }
}

#[test]
fn modules_and_get_warn_when_the_code_page_is_assumed() {
    let bytes = Project::new()
        .code_page(0)
        .module(Module::procedural("Module1").source("Sub A()\r\nEnd Sub\r\n"))
        .build();

    for rendered in [modules(&bytes, TSV), get(&bytes, "Module1", false, JSON)] {
        assert!(
            rendered.stderr.starts_with("warning: ")
                && rendered.stderr.contains("reads it as 1252"),
            "{}",
            rendered.stderr
        );
        assert_eq!(rendered.exit, 0);
    }
    assert_eq!(modules(&project().build(), TSV).stderr, "");
}
