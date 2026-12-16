//! The `rewrite` verb at the answer seam: what it answers from an opened
//! package or VBA project, rendered as `render` renders it, without a
//! process. What a rewrite makes of a source is
//! `tests/language_rewrite.rs`'s; here are what the container adds, which
//! is the project's other modules, the host, and the two shapes.
//!
//! Every input is built by the fixture builder; none was saved by Office.

mod support;

use support::fixture::{Host as Kind, Module, Package, Project};
use vbasplice::language::{Host, Rule};
use vbasplice::{ErrorCode, JsonStyle, OutputMode, Rendered, TextStyle, answer, open, render};

const JSON: OutputMode = OutputMode::Json(JsonStyle::Compact);
const TSV: OutputMode = OutputMode::Text(TextStyle::Tsv);
const TABLE: OutputMode = OutputMode::Text(TextStyle::Table);

const STS: Rule = Rule::SelectThenSelection;

/// `Module1`: a range selected on line 4 and replaced on line 7, then one
/// selected on line 7 that nothing replaces. Line 6 names `Tidy`.
const SOURCE: &str = "Attribute VB_Name = \"Module1\"\r\nOption Explicit\r\nSub A()\r\n    \
                      Range(\"A1\").Select\r\n    Selection.Value = 1\r\n    n = 2 ' Tidy\r\n    \
                      Range(\"B1\").Select\r\n    Selection.Copy\r\nEnd Sub\r\n";

/// `SOURCE` with its first finding rewritten.
const REWRITTEN: &str = "Attribute VB_Name = \"Module1\"\r\nOption Explicit\r\nSub A()\r\n    \
                         Range(\"A1\").Value = 1\r\n    n = 2 ' Tidy\r\n    \
                         Range(\"B1\").Select\r\n    Selection.Copy\r\nEnd Sub\r\n";

/// A project of `Module1` and the modules `others`.
fn project(others: Vec<Module>) -> Project {
    let mut project = Project::new().module(Module::procedural("Module1").source(SOURCE));
    for module in others {
        project = project.module(module);
    }
    project
}

fn rewrite(bytes: &[u8], module: &str, host: Option<Host>, mode: OutputMode) -> Rendered {
    render(
        answer::rewrite(open(bytes).unwrap(), module, host, &[STS]),
        mode,
    )
}

fn json(rendered: &Rendered) -> serde_json::Value {
    serde_json::from_slice(&rendered.stdout).unwrap()
}

/// The refusal of each finding, from the JSON shape.
fn refusals(rendered: &Rendered) -> Vec<serde_json::Value> {
    json(rendered)["findings"]
        .as_array()
        .unwrap()
        .iter()
        .map(|finding| finding["refusal"].clone())
        .collect()
}

#[test]
fn rewrite_under_json_gives_the_module_its_rewritten_source_and_each_findings_outcome() {
    let bytes = Package::new(project(vec![]).build()).build();

    let rendered = rewrite(&bytes, "module1", None, JSON);

    assert_eq!(
        json(&rendered),
        serde_json::json!({
            "ok": true,
            "schema_version": 1,
            "module": "Module1",
            "source": REWRITTEN,
            "rules_not_run": [],
            "findings": [
                {
                    "rule": "select-then-selection",
                    "first_line": 4,
                    "last_line": 5,
                    "rewritten": true,
                    "refusal": null,
                },
                {
                    "rule": "select-then-selection",
                    "first_line": 7,
                    "last_line": 8,
                    "rewritten": false,
                    "refusal": "kept-last",
                },
            ],
        })
    );
    assert_eq!(rendered.stderr, "");
    assert_eq!(rendered.exit, 0);
}

#[test]
fn rewrite_in_a_pipe_or_on_a_terminal_is_the_rewritten_source_as_get_prints_it() {
    let bytes = Package::new(project(vec![]).build()).build();

    for mode in [TSV, TABLE] {
        let rendered = rewrite(&bytes, "Module1", None, mode);
        assert_eq!(rendered.stdout, REWRITTEN.as_bytes());
        assert_eq!(rendered.stderr, "");
        assert_eq!(rendered.exit, 0);
    }
}

#[test]
fn an_event_handler_in_another_module_refuses_every_finding() {
    let sheet = Module::document("Sheet1").source(
        "Attribute VB_Name = \"Sheet1\"\r\nPrivate Sub Worksheet_SelectionChange(ByVal Target \
         As Range)\r\nEnd Sub\r\n",
    );
    let bytes = Package::new(project(vec![sheet]).build()).build();

    let rendered = rewrite(&bytes, "Module1", None, JSON);

    assert_eq!(json(&rendered)["source"], SOURCE);
    assert_eq!(refusals(&rendered), ["event-handler", "kept-last"]);
    assert_eq!(rendered.exit, 0);
}

#[test]
fn a_procedure_declared_in_another_module_and_named_in_the_stretch_refuses() {
    let called = Module::procedural("Module2")
        .source("Attribute VB_Name = \"Module2\"\r\nSub Tidy()\r\nEnd Sub\r\n");
    let source = SOURCE.replace("n = 2 ' Tidy", "Tidy");
    let bytes = Package::new(
        Project::new()
            .module(Module::procedural("Module1").source(&source))
            .module(called)
            .build(),
    )
    .build();

    let rendered = rewrite(&bytes, "Module1", None, JSON);

    assert_eq!(json(&rendered)["source"], source);
    assert_eq!(refusals(&rendered), ["call", "kept-last"]);
}

#[test]
fn a_procedure_named_only_in_a_comment_refuses_nothing() {
    let named = Module::procedural("Module2")
        .source("Attribute VB_Name = \"Module2\"\r\nSub Tidy()\r\nEnd Sub\r\n");
    let bytes = Package::new(project(vec![named]).build()).build();

    let rendered = rewrite(&bytes, "Module1", None, JSON);

    assert_eq!(json(&rendered)["source"], REWRITTEN);
}

#[test]
fn one_source_elsewhere_that_does_not_decode_refuses_the_whole_answer_with_exit_4() {
    let bytes = project(vec![
        Module::procedural("Module3").source_bytes(b"' a\xFFb\r\n"),
    ])
    .code_page(65001)
    .build();

    let rendered = rewrite(&bytes, "Module1", Some(Host::Excel), JSON);

    assert_eq!(
        json(&rendered),
        serde_json::json!({
            "ok": false,
            "schema_version": 1,
            "error": {
                "code": "refused",
                "message": "the module Module3's source holds bytes that do not decode from \
                            the VBA project's code page, so nothing is rewritten: the \
                            procedures and event handlers a rewrite must know of are read \
                            from every module; the get verb with --raw shows its bytes as \
                            they are stored",
            },
        })
    );
    assert_eq!(rendered.exit, 4);
}

#[test]
fn a_word_or_powerpoint_package_runs_no_rewrite_and_names_the_rule_as_not_run() {
    for kind in [Kind::Docm, Kind::Pptm] {
        let bytes = Package::new(project(vec![]).build()).host(kind).build();

        let rendered = rewrite(&bytes, "Module1", None, JSON);
        let body = json(&rendered);
        assert_eq!(body["source"], SOURCE);
        assert_eq!(body["findings"], serde_json::json!([]));
        assert_eq!(
            body["rules_not_run"],
            serde_json::json!(["select-then-selection"])
        );

        let rendered = rewrite(&bytes, "Module1", None, TSV);
        assert_eq!(rendered.stdout, SOURCE.as_bytes());
        assert!(
            rendered
                .stderr
                .starts_with("warning: select-then-selection was not run: ")
                && rendered.stderr.contains("the host is "),
            "{}",
            rendered.stderr
        );
        assert_eq!(rendered.exit, 0);
    }
}

#[test]
fn a_vba_project_on_its_own_is_rewritten_only_when_told_its_host_is_excel() {
    let bytes = project(vec![]).build();

    let untold = rewrite(&bytes, "Module1", None, JSON);
    assert_eq!(json(&untold)["source"], SOURCE);
    assert_eq!(
        json(&untold)["rules_not_run"],
        serde_json::json!(["select-then-selection"])
    );
    assert!(untold.stderr.contains("--host excel"), "{}", untold.stderr);

    let told = rewrite(&bytes, "Module1", Some(Host::Excel), JSON);
    assert_eq!(json(&told)["source"], REWRITTEN);
    assert_eq!(json(&told)["rules_not_run"], serde_json::json!([]));
}

#[test]
fn a_package_of_another_host_told_its_host_is_excel_is_a_usage_error() {
    let bytes = Package::new(project(vec![]).build())
        .host(Kind::Docm)
        .build();

    let rendered = rewrite(&bytes, "Module1", Some(Host::Excel), JSON);

    assert_eq!(json(&rendered)["error"]["code"], ErrorCode::Usage.as_str());
    assert_eq!(rendered.exit, 2);
}

#[test]
fn a_module_there_is_not_and_a_package_with_no_vba_project_are_not_found() {
    let rendered = rewrite(
        &Package::new(project(vec![]).build()).build(),
        "Module9",
        None,
        JSON,
    );
    assert_eq!(
        json(&rendered)["error"]["code"],
        ErrorCode::NotFound.as_str()
    );

    let rendered = rewrite(
        &Package::without_vba_project().build(),
        "Module1",
        None,
        JSON,
    );
    assert_eq!(
        json(&rendered)["error"]["code"],
        ErrorCode::NotFound.as_str()
    );
    assert_eq!(rendered.exit, 3);
}

#[test]
fn no_rule_or_a_rule_with_no_rewrite_is_a_usage_error() {
    let bytes = Package::new(project(vec![]).build()).build();
    for rules in [
        &[][..],
        &[Rule::ActivecellUse],
        &[STS, Rule::ActivateThenUnqualified],
    ] {
        let rendered = render(
            answer::rewrite(open(&bytes).unwrap(), "Module1", None, rules),
            JSON,
        );
        assert_eq!(json(&rendered)["error"]["code"], ErrorCode::Usage.as_str());
        assert_eq!(rendered.exit, 2);
    }
}

#[test]
fn help_json_documents_what_rewrite_answers_and_every_refusal() {
    let text = vbasplice::help::Topic::Json.text();

    assert!(text.contains("WHAT REWRITE ANSWERS"), "{text}");
    for field in ["source", "rewritten", "refusal", "rules_not_run"] {
        assert!(text.contains(field), "{field}: {text}");
    }
    for refusal in vbasplice::language::Refusal::ALL {
        assert!(text.contains(refusal.id()), "{}", refusal.id());
    }
}
