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
                         Range(\"A1\").MergeArea.Value = 1\r\n    n = 2 ' Tidy\r\n    \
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
fn a_selection_change_handler_in_another_module_refuses_every_select_then_selection_finding() {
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
        &[STS, Rule::CopyPasteSpecial],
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

const ATU: Rule = Rule::ActivateThenUnqualified;

/// A module that activates `Data` on line 3, replaced on line 5 by `Other`'s
/// selection, which nothing replaces; and a range selected on line 6,
/// replaced on line 8.
fn hops(name: &str) -> String {
    format!(
        "Attribute VB_Name = \"{name}\"\r\nSub B()\r\n    Sheets(\"Data\").Activate\r\n    \
         Range(\"A1\").Value = 1\r\n    Sheets(\"Other\").Select\r\n    Range(\"B1\").Select\r\n    \
         Selection.Value = 2\r\n    Range(\"C1\").Select\r\nEnd Sub\r\n"
    )
}

fn rewrite_rules(bytes: &[u8], module: &str, rules: &[Rule]) -> serde_json::Value {
    let rendered = render(
        answer::rewrite(open(bytes).unwrap(), module, None, rules),
        JSON,
    );
    assert_eq!(rendered.exit, 0);
    json(&rendered)
}

/// A finding as `rewrite --json` gives it.
fn outcome(rule: Rule, first: usize, last: usize, refusal: Option<&str>) -> serde_json::Value {
    serde_json::json!({
        "rule": rule.id(),
        "first_line": first,
        "last_line": last,
        "rewritten": refusal.is_none(),
        "refusal": refusal,
    })
}

#[test]
fn activate_then_unqualified_alone_prefixes_the_sheet_and_leaves_the_selects_as_they_are() {
    let project = Project::new().module(Module::procedural("Module1").source(&hops("Module1")));
    let bytes = Package::new(project.build()).build();

    let body = rewrite_rules(&bytes, "Module1", &[ATU]);

    assert_eq!(
        body["source"],
        "Attribute VB_Name = \"Module1\"\r\nSub B()\r\n    \
         Sheets(\"Data\").Range(\"A1\").Value = 1\r\n    Sheets(\"Other\").Select\r\n    \
         Range(\"B1\").Select\r\n    Selection.Value = 2\r\n    Range(\"C1\").Select\r\nEnd \
         Sub\r\n"
    );
    assert_eq!(
        body["findings"],
        serde_json::json!([
            outcome(ATU, 3, 4, None),
            outcome(ATU, 5, 6, Some("kept-last")),
        ])
    );
    assert_eq!(body["rules_not_run"], serde_json::json!([]));
}

#[test]
fn both_rules_together_rewrite_each_its_own_findings_in_lints_order() {
    let project = Project::new().module(Module::procedural("Module1").source(&hops("Module1")));
    let bytes = Package::new(project.build()).build();

    let body = rewrite_rules(&bytes, "Module1", &[ATU, STS]);

    assert_eq!(
        body["source"],
        "Attribute VB_Name = \"Module1\"\r\nSub B()\r\n    \
         Sheets(\"Data\").Range(\"A1\").Value = 1\r\n    Sheets(\"Other\").Select\r\n    \
         Range(\"B1\").MergeArea.Value = 2\r\n    Range(\"C1\").Select\r\nEnd Sub\r\n"
    );
    assert_eq!(
        body["findings"],
        serde_json::json!([
            outcome(ATU, 3, 4, None),
            outcome(ATU, 5, 6, Some("kept-last")),
            outcome(STS, 6, 7, None),
        ])
    );
}

#[test]
fn every_finding_in_a_document_module_refuses_as_document_module() {
    let project = Project::new()
        .module(Module::document("Sheet1").source(&hops("Sheet1")))
        .module(Module::procedural("Module1").source("Attribute VB_Name = \"Module1\"\r\n"));
    let bytes = Package::new(project.build()).build();

    let body = rewrite_rules(&bytes, "Sheet1", &[ATU, STS]);

    assert_eq!(body["source"], hops("Sheet1"));
    assert_eq!(
        body["findings"],
        serde_json::json!([
            outcome(ATU, 3, 4, Some("document-module")),
            outcome(ATU, 5, 6, Some("kept-last")),
            outcome(STS, 6, 7, Some("document-module")),
        ])
    );

    // The same source in a procedural module is rewritten.
    let body = rewrite_rules(
        &Package::new(
            Project::new()
                .module(Module::procedural("Module1").source(&hops("Module1")))
                .build(),
        )
        .build(),
        "Module1",
        &[ATU, STS],
    );
    assert_eq!(body["findings"][0]["rewritten"], true);
}

/// `hops("Module1")` with both rules rewritten, as where the project handles
/// no event.
const HOPS_REWRITTEN: &str = "Attribute VB_Name = \"Module1\"\r\nSub B()\r\n    \
                              Sheets(\"Data\").Range(\"A1\").Value = 1\r\n    \
                              Sheets(\"Other\").Select\r\n    \
                              Range(\"B1\").MergeArea.Value = 2\r\n    \
                              Range(\"C1\").Select\r\nEnd Sub\r\n";

/// The findings of `hops`, with `activation`'s refusal for the first and
/// `select`'s for the range's select.
fn hops_outcomes(activation: Option<&str>, select: Option<&str>) -> serde_json::Value {
    serde_json::json!([
        outcome(ATU, 3, 4, activation),
        outcome(ATU, 5, 6, Some("kept-last")),
        outcome(STS, 6, 7, select),
    ])
}

/// What `rewrite` gives `Module1`, holding `hops`, for both rules, in a
/// project that also holds `other`.
fn hops_beside(other: Module) -> serde_json::Value {
    let project = Project::new()
        .module(Module::procedural("Module1").source(&hops("Module1")))
        .module(other);
    rewrite_rules(
        &Package::new(project.build()).build(),
        "Module1",
        &[ATU, STS],
    )
}

/// `Private Sub` `name`, taking `parameters`, with no body.
fn handler(name: &str, parameters: &str) -> String {
    format!("Private Sub {name}({parameters})\r\nEnd Sub\r\n")
}

#[test]
fn a_selection_change_handler_in_a_document_module_refuses_only_select_then_selection() {
    let sheet = Module::document("Sheet1").source(&format!(
        "Attribute VB_Name = \"Sheet1\"\r\n{}",
        handler("Worksheet_SelectionChange", "ByVal Target As Range")
    ));

    let body = hops_beside(sheet);

    assert_eq!(
        body["source"],
        "Attribute VB_Name = \"Module1\"\r\nSub B()\r\n    \
         Sheets(\"Data\").Range(\"A1\").Value = 1\r\n    Sheets(\"Other\").Select\r\n    \
         Range(\"B1\").Select\r\n    Selection.Value = 2\r\n    Range(\"C1\").Select\r\nEnd \
         Sub\r\n"
    );
    assert_eq!(body["findings"], hops_outcomes(None, Some("event-handler")));
}

#[test]
fn a_handlers_name_in_a_standard_module_refuses_nothing() {
    let module = Module::procedural("Module2").source(&format!(
        "Attribute VB_Name = \"Module2\"\r\n{}{}",
        handler("Worksheet_SelectionChange", "ByVal Target As Range"),
        handler("Worksheet_Activate", "")
    ));

    let body = hops_beside(module);

    assert_eq!(body["source"], HOPS_REWRITTEN);
    assert_eq!(body["findings"], hops_outcomes(None, None));
}

#[test]
fn a_handler_of_an_object_a_class_module_declares_with_events_refuses_the_rule_it_applies_to() {
    let class = |event: &str| {
        Module::class("Watcher").source(&format!(
            "Attribute VB_Name = \"Watcher\"\r\nPrivate WithEvents App As Application\r\n{}",
            handler(&format!("App_{event}"), "ByVal Sh As Object")
        ))
    };

    let body = hops_beside(class("SheetActivate"));
    assert_eq!(
        body["source"],
        "Attribute VB_Name = \"Module1\"\r\nSub B()\r\n    Sheets(\"Data\").Activate\r\n    \
         Range(\"A1\").Value = 1\r\n    Sheets(\"Other\").Select\r\n    \
         Range(\"B1\").MergeArea.Value = 2\r\n    Range(\"C1\").Select\r\nEnd Sub\r\n"
    );
    assert_eq!(body["findings"], hops_outcomes(Some("event-handler"), None));

    let body = hops_beside(class("SheetSelectionChange"));
    assert_eq!(body["findings"], hops_outcomes(None, Some("event-handler")));
}

/// `Module2`: a cell selected on line 3 to be written through `ActiveCell`
/// on line 4, then a cell selected on line 5 to be written through
/// `Selection` on line 6, then one selected on line 7 and kept.
const ACTIVECELL_SOURCE: &str = "Attribute VB_Name = \"Module2\"\r\nSub B()\r\n    \
                                 Range(\"B2\").Select\r\n    ActiveCell.Value = 1\r\n    \
                                 Range(\"C3\").Select\r\n    Selection.Value = 2\r\n    \
                                 Range(\"D4\").Select\r\nEnd Sub\r\n";

#[test]
fn select_then_activecell_is_rewritten_alone_and_together_with_the_other_two_rules() {
    let module2 = Module::procedural("Module2").source(ACTIVECELL_SOURCE);
    let bytes = Package::new(project(vec![module2]).build()).build();
    let rewritten = |rules: &[Rule]| {
        json(&render(
            answer::rewrite(open(&bytes).unwrap(), "Module2", None, rules),
            JSON,
        ))
    };

    let alone = rewritten(&[Rule::SelectThenActivecell]);
    assert_eq!(
        alone["source"],
        "Attribute VB_Name = \"Module2\"\r\nSub B()\r\n    \
         Range(\"B2\").MergeArea.Cells(1, 1).Value = 1\r\n    Range(\"C3\").Select\r\n    Selection.Value = 2\r\n    Range(\"D4\").Select\r\nEnd \
         Sub\r\n"
    );
    assert_eq!(
        alone["findings"],
        serde_json::json!([{
            "rule": "select-then-activecell",
            "first_line": 3,
            "last_line": 4,
            "rewritten": true,
            "refusal": null,
        }])
    );

    let all = rewritten(&[
        STS,
        Rule::ActivateThenUnqualified,
        Rule::SelectThenActivecell,
    ]);
    assert_eq!(
        all["source"],
        "Attribute VB_Name = \"Module2\"\r\nSub B()\r\n    \
         Range(\"B2\").MergeArea.Cells(1, 1).Value = 1\r\n    \
         Range(\"C3\").MergeArea.Value = 2\r\n    Range(\"D4\").Select\r\nEnd Sub\r\n"
    );
    let rules: Vec<&str> = all["findings"]
        .as_array()
        .unwrap()
        .iter()
        .map(|finding| finding["rule"].as_str().unwrap())
        .collect();
    assert_eq!(rules, ["select-then-activecell", "select-then-selection"]);
    assert!(
        all["findings"]
            .as_array()
            .unwrap()
            .iter()
            .all(|finding| finding["refusal"].is_null()),
        "{all}"
    );
}

/// `Module2`: several cells selected on line 3, written through `Selection`
/// on line 4 and through `ActiveCell` on line 5, and replaced on line 6.
const SEVERAL_CELLS: &str = "Attribute VB_Name = \"Module2\"\r\nSub B()\r\n    \
                             Range(\"A1:B5\").Select\r\n    Selection.Value = 1\r\n    \
                             ActiveCell.Value = 2\r\n    Range(\"D4\").Select\r\nEnd Sub\r\n";

#[test]
fn a_select_of_several_cells_refuses_as_not_single_cell_and_its_source_comes_back_as_it_was() {
    let module2 = Module::procedural("Module2").source(SEVERAL_CELLS);
    let bytes = Package::new(project(vec![module2]).build()).build();

    for rules in [
        &[STS][..],
        &[
            STS,
            Rule::ActivateThenUnqualified,
            Rule::SelectThenActivecell,
        ],
    ] {
        let body = json(&render(
            answer::rewrite(open(&bytes).unwrap(), "Module2", None, rules),
            JSON,
        ));
        assert_eq!(body["source"], SEVERAL_CELLS, "{rules:?}");
        assert_eq!(
            body["findings"],
            serde_json::json!([outcome(STS, 3, 4, Some("not-single-cell"))]),
            "{rules:?}"
        );
        for mode in [TSV, TABLE] {
            let rendered = render(
                answer::rewrite(open(&bytes).unwrap(), "Module2", None, rules),
                mode,
            );
            assert_eq!(rendered.stdout, SEVERAL_CELLS.as_bytes(), "{rules:?}");
            assert_eq!(rendered.stderr, "");
            assert_eq!(rendered.exit, 0);
        }
    }
}
