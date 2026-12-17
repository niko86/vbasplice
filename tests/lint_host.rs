//! The host at the answer seam: which rules `lint` runs on an opened package
//! or VBA project, and how the answer names the rules it did not run, in
//! both of its shapes. What the two rules about Excel find in a source is
//! `tests/language_host.rs`'s.
//!
//! Every input is built by the fixture builder; none was saved by Office.

mod support;

use support::fixture::{Host as Kind, Module, Package, Project};
use vbasplice::language::{Host, Rule};
use vbasplice::{JsonStyle, OutputMode, Rendered, TextStyle, answer, open, render};

const JSON: OutputMode = OutputMode::Json(JsonStyle::Compact);
const TSV: OutputMode = OutputMode::Text(TextStyle::Tsv);
const TABLE: OutputMode = OutputMode::Text(TextStyle::Table);

/// The sentences of the three rules these tests meet, transcribed.
const ACTIVECELL: &str = "The statement uses ActiveCell, so what it does depends on where \
                          the cursor is; a range addressed by its sheet does not.";
const PASTE: &str = "The statement calls PasteSpecial, which goes through the clipboard; \
                     assigning the values, or copying to a destination, does not.";
const MISSING: &str = "The module has code and no Option Explicit statement, so a misspelt \
                       variable name is a new variable.";

/// What the row of a rule not run says where nothing says the host, and
/// where a package's main document says it is Word.
const NO_HOST: &str = "Not run: the rule is about Excel, and nothing says the host is Excel; \
                       --host excel says it for a VBA project given on its own.";
const IN_WORD: &str = "Not run: the rule is about Excel, and the host is Word.";

fn lint(bytes: &[u8], host: Option<Host>, rules: &[Rule], mode: OutputMode) -> Rendered {
    render(answer::lint(open(bytes).unwrap(), None, host, rules), mode)
}

fn json(rendered: &Rendered) -> serde_json::Value {
    serde_json::from_slice(&rendered.stdout).unwrap()
}

fn text(rendered: &Rendered) -> &str {
    std::str::from_utf8(&rendered.stdout).unwrap()
}

/// Two modules. `Module1` uses `ActiveCell` on line 4 and calls
/// `.PasteSpecial` on lines 5 to 6, under an `Option Explicit`. `Module2`
/// has code and no `Option Explicit`: a finding in any host.
fn project() -> Project {
    Project::new()
        .module(Module::procedural("Module1").source(
            "Attribute VB_Name = \"Module1\"\r\nOption Explicit\r\nSub A()\r\n    \
             ActiveCell.Copy\r\n    Range(\"B2\").PasteSpecial _\r\n        \
             xlPasteValues\r\nEnd Sub\r\n",
        ))
        .module(
            Module::procedural("Module2")
                .source("Attribute VB_Name = \"Module2\"\r\nSub B()\r\nEnd Sub\r\n"),
        )
}

/// The same VBA project in a package of `kind`.
fn package(kind: Kind) -> Vec<u8> {
    Package::new(project().build()).host(kind).build()
}

/// The three findings the project has in Excel, as `lint --json` gives them.
fn in_excel() -> serde_json::Value {
    serde_json::json!([
        {
            "module": "Module1",
            "first_line": 4,
            "last_line": 4,
            "rule": "activecell-use",
            "message": ACTIVECELL,
        },
        {
            "module": "Module1",
            "first_line": 5,
            "last_line": 6,
            "rule": "copy-paste-special",
            "message": PASTE,
        },
        {
            "module": "Module2",
            "first_line": 2,
            "last_line": 2,
            "rule": "option-explicit-missing",
            "message": MISSING,
        },
    ])
}

/// The one finding it has in any host.
fn in_any_host() -> serde_json::Value {
    serde_json::json!([{
        "module": "Module2",
        "first_line": 2,
        "last_line": 2,
        "rule": "option-explicit-missing",
        "message": MISSING,
    }])
}

#[test]
fn an_excel_package_gets_both_rules_findings_and_no_rule_is_left_out() {
    for kind in [Kind::Xlsm, Kind::Xlsb] {
        let rendered = lint(&package(kind), None, &[], JSON);

        assert_eq!(
            json(&rendered),
            serde_json::json!({
                "ok": true,
                "schema_version": 1,
                "findings": in_excel(),
                "rules_not_run": [],
            }),
            "{kind:?}"
        );
        assert_eq!(rendered.stderr, "");
        assert_eq!(rendered.exit, 0);
    }
}

#[test]
fn an_excel_package_in_a_pipe_is_one_row_per_finding_and_no_other_row() {
    let rendered = lint(&package(Kind::Xlsm), None, &[], TSV);

    assert_eq!(
        text(&rendered),
        format!(
            "Module1\t4\t4\tactivecell-use\t{ACTIVECELL}\n\
             Module1\t5\t6\tcopy-paste-special\t{PASTE}\n\
             Module2\t2\t2\toption-explicit-missing\t{MISSING}\n"
        )
    );
}

#[test]
fn a_word_or_powerpoint_package_gets_only_the_language_rules_and_names_those_not_run() {
    for kind in [Kind::Docm, Kind::Pptm] {
        let rendered = lint(&package(kind), None, &[], JSON);

        assert_eq!(
            json(&rendered),
            serde_json::json!({
                           "ok": true,
                           "schema_version": 1,
                           "findings": in_any_host(),
                           "rules_not_run": ["select-then-selection", "activate-then-unqualified", "select-then-activecell", "activecell-use",
            "copy-paste-special",
            "select-in-loop",
            "cell-write-in-loop",
            "sheet-lookup-in-loop",
            "delete-rows-in-loop"],
                       }),
            "{kind:?}"
        );
        assert_eq!(rendered.stderr, "");
        assert_eq!(rendered.exit, 0);
    }
}

#[test]
fn the_rules_not_run_are_rows_after_the_findings_with_no_module_and_no_lines() {
    let rendered = lint(&package(Kind::Docm), None, &[], TSV);

    assert_eq!(
        text(&rendered),
        format!(
            "Module2\t2\t2\toption-explicit-missing\t{MISSING}\n\
             \t\t\tselect-then-selection\t{IN_WORD}\n\
             \t\t\tactivate-then-unqualified\t{IN_WORD}\n\
             \t\t\tselect-then-activecell\t{IN_WORD}\n\
             \t\t\tactivecell-use\t{IN_WORD}\n\
             \t\t\tcopy-paste-special\t{IN_WORD}\n\
             \t\t\tselect-in-loop\t{IN_WORD}\n\
             \t\t\tcell-write-in-loop\t{IN_WORD}\n\
             \t\t\tsheet-lookup-in-loop\t{IN_WORD}\n\
             \t\t\tdelete-rows-in-loop\t{IN_WORD}\n"
        )
    );

    let rendered = lint(&package(Kind::Pptm), None, &[], TSV);
    assert!(
        text(&rendered).ends_with(
            "\t\t\tdelete-rows-in-loop\tNot run: the rule is about Excel, and the host is \
             PowerPoint.\n"
        ),
        "{}",
        text(&rendered)
    );
}

#[test]
fn the_rules_not_run_are_rows_of_the_table_on_a_terminal_too() {
    let rendered = lint(&package(Kind::Docm), None, &[], TABLE);

    let rows: Vec<Vec<&str>> = text(&rendered)
        .lines()
        .skip(1)
        .map(|row| row.split_whitespace().take(2).collect())
        .collect();
    assert_eq!(
        rows,
        [
            ["Module2", "2"],
            ["select-then-selection", "Not"],
            ["activate-then-unqualified", "Not"],
            ["select-then-activecell", "Not"],
            ["activecell-use", "Not"],
            ["copy-paste-special", "Not"],
            ["select-in-loop", "Not"],
            ["cell-write-in-loop", "Not"],
            ["sheet-lookup-in-loop", "Not"],
            ["delete-rows-in-loop", "Not"],
        ]
    );
}

#[test]
fn a_vba_project_on_its_own_gets_only_the_language_rules_and_names_those_not_run() {
    let bytes = project().build();

    let rendered = lint(&bytes, None, &[], JSON);
    assert_eq!(
        json(&rendered),
        serde_json::json!({
                   "ok": true,
                   "schema_version": 1,
                   "findings": in_any_host(),
                   "rules_not_run": ["select-then-selection", "activate-then-unqualified", "select-then-activecell", "activecell-use",
        "copy-paste-special",
        "select-in-loop",
        "cell-write-in-loop",
        "sheet-lookup-in-loop",
        "delete-rows-in-loop"],
               })
    );

    let rendered = lint(&bytes, None, &[], TSV);
    assert_eq!(
        text(&rendered),
        format!(
            "Module2\t2\t2\toption-explicit-missing\t{MISSING}\n\
             \t\t\tselect-then-selection\t{NO_HOST}\n\
             \t\t\tactivate-then-unqualified\t{NO_HOST}\n\
             \t\t\tselect-then-activecell\t{NO_HOST}\n\
             \t\t\tactivecell-use\t{NO_HOST}\n\
             \t\t\tcopy-paste-special\t{NO_HOST}\n\
             \t\t\tselect-in-loop\t{NO_HOST}\n\
             \t\t\tcell-write-in-loop\t{NO_HOST}\n\
             \t\t\tsheet-lookup-in-loop\t{NO_HOST}\n\
             \t\t\tdelete-rows-in-loop\t{NO_HOST}\n"
        )
    );
    assert_eq!(rendered.stderr, "");
    assert_eq!(rendered.exit, 0);
}

#[test]
fn a_vba_project_on_its_own_told_its_host_is_excel_gets_both_rules_findings() {
    let rendered = lint(&project().build(), Some(Host::Excel), &[], JSON);

    assert_eq!(
        json(&rendered),
        serde_json::json!({
            "ok": true,
            "schema_version": 1,
            "findings": in_excel(),
            "rules_not_run": [],
        })
    );
    assert_eq!(rendered.exit, 0);
}

#[test]
fn an_excel_package_told_its_host_is_excel_answers_what_it_answers_untold() {
    let bytes = package(Kind::Xlsm);

    assert_eq!(
        lint(&bytes, Some(Host::Excel), &[], JSON),
        lint(&bytes, None, &[], JSON)
    );
}

#[test]
fn a_package_of_another_host_told_its_host_is_excel_is_a_usage_error() {
    for (kind, name) in [(Kind::Docm, "Word"), (Kind::Pptm, "PowerPoint")] {
        let rendered = lint(&package(kind), Some(Host::Excel), &[], JSON);

        let body = json(&rendered);
        assert_eq!(body["ok"], false, "{kind:?}");
        assert_eq!(body["error"]["code"], "usage");
        assert_eq!(
            body["error"]["message"],
            format!(
                "the package's main document says its host is {name}, so --host excel is \
                 not taken: the rules about Excel would report falsely on it; leave --host \
                 out, which is for a VBA project given on its own"
            )
        );
        assert_eq!(rendered.exit, 2);
    }
}

#[test]
fn a_rule_named_and_not_run_is_named_and_one_not_named_is_not() {
    let bytes = project().build();

    let rendered = lint(&bytes, None, &[Rule::CopyPasteSpecial], JSON);
    assert_eq!(json(&rendered)["findings"], serde_json::json!([]));
    assert_eq!(
        json(&rendered)["rules_not_run"],
        serde_json::json!(["copy-paste-special"])
    );
    let rendered = lint(&bytes, None, &[Rule::CopyPasteSpecial], TSV);
    assert_eq!(
        text(&rendered),
        format!("\t\t\tcopy-paste-special\t{NO_HOST}\n")
    );

    // Only rules about the language named: every rule wanted was run.
    let rendered = lint(&bytes, None, &[Rule::OptionExplicitMissing], JSON);
    assert_eq!(json(&rendered)["findings"], in_any_host());
    assert_eq!(json(&rendered)["rules_not_run"], serde_json::json!([]));

    // Named and run.
    let rendered = lint(&bytes, Some(Host::Excel), &[Rule::CopyPasteSpecial], TSV);
    assert_eq!(
        text(&rendered),
        format!("Module1\t5\t6\tcopy-paste-special\t{PASTE}\n")
    );
}

#[test]
fn one_module_named_still_names_the_rules_not_run() {
    let rendered = render(
        answer::lint(
            open(&project().build()).unwrap(),
            Some("module1"),
            None,
            &[],
        ),
        JSON,
    );

    assert_eq!(json(&rendered)["findings"], serde_json::json!([]));
    assert_eq!(
        json(&rendered)["rules_not_run"],
        serde_json::json!([
            "select-then-selection",
            "activate-then-unqualified",
            "select-then-activecell",
            "activecell-use",
            "copy-paste-special",
            "select-in-loop",
            "cell-write-in-loop",
            "sheet-lookup-in-loop",
            "delete-rows-in-loop"
        ])
    );
}

#[test]
fn a_vba_project_with_no_module_still_names_the_rules_not_run() {
    let rendered = lint(&Project::new().build(), None, &[], JSON);

    assert_eq!(json(&rendered)["findings"], serde_json::json!([]));
    assert_eq!(
        json(&rendered)["rules_not_run"],
        serde_json::json!([
            "select-then-selection",
            "activate-then-unqualified",
            "select-then-activecell",
            "activecell-use",
            "copy-paste-special",
            "select-in-loop",
            "cell-write-in-loop",
            "sheet-lookup-in-loop",
            "delete-rows-in-loop"
        ])
    );
}

/// No rule was run and none was left out for the host: there was no source.
#[test]
fn a_package_with_no_vba_project_has_no_findings_and_no_rule_not_run() {
    let bytes = Package::without_vba_project().build();

    let rendered = lint(&bytes, None, &[], JSON);
    assert_eq!(
        json(&rendered),
        serde_json::json!({
            "ok": true,
            "schema_version": 1,
            "findings": [],
            "rules_not_run": [],
        })
    );
    assert_eq!(text(&lint(&bytes, None, &[], TSV)), "");
    assert_eq!(text(&lint(&bytes, Some(Host::Excel), &[], TSV)), "");
}

#[test]
fn an_opened_package_says_its_host_and_a_vba_project_on_its_own_says_none() {
    let host = |bytes: &[u8]| match open(bytes).unwrap() {
        vbasplice::Opened::VbaProject(project) => project.host(),
        vbasplice::Opened::NoVbaProject => panic!("the fixture has a VBA project"),
    };

    assert_eq!(host(&package(Kind::Xlsm)), Some(Host::Excel));
    assert_eq!(host(&package(Kind::Xlsb)), Some(Host::Excel));
    assert_eq!(host(&package(Kind::Docm)), Some(Host::Word));
    assert_eq!(host(&package(Kind::Pptm)), Some(Host::PowerPoint));
    assert_eq!(host(&project().build()), None);
}

#[test]
fn help_rules_lists_the_two_rules_as_about_excel() {
    let topic = vbasplice::help::Topic::named("rules").unwrap();
    let rendered = render(answer::topic(topic), TSV);

    let rows: Vec<&str> = text(&rendered).lines().collect();
    assert!(
        rows.contains(&"activecell-use\texcel\tno\tA statement that uses ActiveCell."),
        "{rows:?}"
    );
    assert!(
        rows.contains(&"copy-paste-special\texcel\tno\tA statement that calls .PasteSpecial."),
        "{rows:?}"
    );
    assert!(
        rows.contains(
            &"integer-declared\tlanguage\tno\tA statement that declares something As Integer."
        ),
        "{rows:?}"
    );
}

#[test]
fn help_json_documents_the_rules_not_run() {
    let text = vbasplice::help::Topic::Json.text();

    assert!(text.contains("rules_not_run"), "{text}");
}
