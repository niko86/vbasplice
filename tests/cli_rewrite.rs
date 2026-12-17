//! `rewrite` through the binary: what only a process shows, which is how
//! argv reaches the verb and what the exit code is. What it answers is
//! `tests/rewrite_verb.rs`'s.

mod support;

use std::path::PathBuf;

use support::binary::{exit_code, json, run, stderr, stdout};
use support::fixture::{Module, Package, Project};

/// A fixture written to a file of its own under Cargo's scratch directory for
/// integration tests, named for the test that wrote it.
fn file(name: &str, bytes: &[u8]) -> String {
    let path = PathBuf::from(env!("CARGO_TARGET_TMPDIR")).join(name);
    std::fs::write(&path, bytes).unwrap();
    path.to_str().unwrap().to_owned()
}

/// One module: a range selected on line 3 and replaced on line 5, which is
/// selected again and kept.
const SOURCE: &str = "Attribute VB_Name = \"Module1\"\r\nSub A()\r\n    Range(\"A1\").Select\r\n    \
                      Selection.Copy\r\n    Range(\"B1\").Select\r\n    Selection.Paste\r\nEnd Sub\r\n";

fn project() -> Project {
    Project::new().module(Module::procedural("Module1").source(SOURCE))
}

#[test]
fn rewrite_prints_the_rewritten_source_and_exits_0_with_a_finding_refused() {
    let path = file("rewrite.xlsm", &Package::new(project().build()).build());

    let out = run(&[
        "rewrite",
        &path,
        "module1",
        "--rule",
        "select-then-selection",
    ]);

    assert_eq!(exit_code(&out), 0, "{}", stderr(&out));
    assert_eq!(
        stdout(&out),
        "Attribute VB_Name = \"Module1\"\r\nSub A()\r\n    Range(\"A1\").MergeArea.Copy\r\n    \
         Range(\"B1\").Select\r\n    Selection.Paste\r\nEnd Sub\r\n"
    );
    assert_eq!(stderr(&out), "");
}

#[test]
fn rewrite_takes_json_and_the_host_of_a_vba_project_on_its_own_from_argv() {
    let path = file("rewrite.bin", &project().build());

    let out = run(&[
        "rewrite",
        &path,
        "Module1",
        "--rule",
        "select-then-selection",
        "--host",
        "excel",
        "--json",
    ]);

    assert_eq!(exit_code(&out), 0, "{}", stderr(&out));
    let answer = json(&out);
    assert_eq!(answer["ok"], true);
    assert_eq!(answer["findings"][0]["rewritten"], true);
    assert_eq!(answer["findings"][1]["refusal"], "kept-last");
}

#[test]
fn rewrite_without_a_rule_is_a_usage_error() {
    let path = file(
        "rewrite-no-rule.xlsm",
        &Package::new(project().build()).build(),
    );

    let out = run(&["rewrite", &path, "Module1", "--json"]);

    assert_eq!(exit_code(&out), 2);
    assert_eq!(json(&out)["error"]["code"], "usage");
    assert!(
        json(&out)["error"]["message"]
            .as_str()
            .unwrap()
            .contains("--rule"),
        "{}",
        stdout(&out)
    );
}

#[test]
fn rewrite_with_a_rule_that_has_no_rewrite_is_a_usage_error() {
    let path = file(
        "rewrite-no-rewrite.xlsm",
        &Package::new(project().build()).build(),
    );

    for id in ["copy-paste-special", "activecell-use", "no-such-rule"] {
        let out = run(&["rewrite", &path, "Module1", "--rule", id]);

        assert_eq!(exit_code(&out), 2, "{id}");
        assert!(stderr(&out).contains(id), "{id}: {}", stderr(&out));
        assert_eq!(stdout(&out), "", "{id}");
    }
}

/// One module: `Data` activated on line 3 and replaced on line 5 by `Other`,
/// whose activation is kept; a range selected on line 6 and replaced on
/// line 8.
const HOPS: &str = "Attribute VB_Name = \"Module1\"\r\nSub A()\r\n    Sheets(\"Data\").Activate\r\n    \
                    Range(\"A1\").Value = 1\r\n    Sheets(\"Other\").Activate\r\n    \
                    Range(\"B1\").Select\r\n    Selection.Value = 2\r\n    Range(\"C1\").Select\r\nEnd \
                    Sub\r\n";

#[test]
fn rewrite_takes_activate_then_unqualified_alone_and_with_select_then_selection() {
    let path = file(
        "rewrite-activate.xlsm",
        &Package::new(
            Project::new()
                .module(Module::procedural("Module1").source(HOPS))
                .build(),
        )
        .build(),
    );

    let alone = run(&[
        "rewrite",
        &path,
        "Module1",
        "--rule",
        "activate-then-unqualified",
    ]);
    assert_eq!(exit_code(&alone), 0, "{}", stderr(&alone));
    assert_eq!(
        stdout(&alone),
        "Attribute VB_Name = \"Module1\"\r\nSub A()\r\n    \
         Sheets(\"Data\").Range(\"A1\").Value = 1\r\n    Sheets(\"Other\").Activate\r\n    \
         Range(\"B1\").Select\r\n    Selection.Value = 2\r\n    Range(\"C1\").Select\r\nEnd \
         Sub\r\n"
    );

    let both = run(&[
        "rewrite",
        &path,
        "Module1",
        "--rule",
        "activate-then-unqualified",
        "--rule",
        "select-then-selection",
        "--json",
    ]);
    assert_eq!(exit_code(&both), 0, "{}", stderr(&both));
    let answer = json(&both);
    assert_eq!(
        answer["source"],
        "Attribute VB_Name = \"Module1\"\r\nSub A()\r\n    \
         Sheets(\"Data\").Range(\"A1\").Value = 1\r\n    Sheets(\"Other\").Activate\r\n    \
         Range(\"B1\").MergeArea.Value = 2\r\n    Range(\"C1\").Select\r\nEnd Sub\r\n"
    );
    let refusals: Vec<&serde_json::Value> = answer["findings"]
        .as_array()
        .unwrap()
        .iter()
        .map(|finding| &finding["refusal"])
        .collect();
    assert_eq!(
        refusals,
        [
            &serde_json::json!(null),
            &"kept-last".into(),
            &serde_json::json!(null)
        ]
    );
}

/// One module: a cell selected on line 3 to be written through `ActiveCell`
/// on line 4, then a cell selected on line 5 to be written through
/// `Selection` on line 6, then one selected on line 7 and kept.
const CELLS: &str = "Attribute VB_Name = \"Module1\"\r\nSub A()\r\n    Range(\"B2\").Select\r\n    \
                     ActiveCell.FormulaR1C1 = \"=1\"\r\n    Cells(3, 3).Select\r\n    \
                     Selection.Value = 2\r\n    Range(\"D4\").Select\r\nEnd Sub\r\n";

#[test]
fn rewrite_takes_select_then_activecell_alone_and_with_the_other_two_rules() {
    let path = file(
        "rewrite-activecell.xlsm",
        &Package::new(
            Project::new()
                .module(Module::procedural("Module1").source(CELLS))
                .build(),
        )
        .build(),
    );

    let alone = run(&[
        "rewrite",
        &path,
        "Module1",
        "--rule",
        "select-then-activecell",
    ]);
    assert_eq!(exit_code(&alone), 0, "{}", stderr(&alone));
    assert_eq!(
        stdout(&alone),
        "Attribute VB_Name = \"Module1\"\r\nSub A()\r\n    \
         Range(\"B2\").MergeArea.Cells(1, 1).FormulaR1C1 = \"=1\"\r\n    Cells(3, 3).Select\r\n    Selection.Value = 2\r\n    \
         Range(\"D4\").Select\r\nEnd Sub\r\n"
    );

    let all = run(&[
        "rewrite",
        &path,
        "Module1",
        "--rule",
        "select-then-selection",
        "--rule",
        "activate-then-unqualified",
        "--rule",
        "select-then-activecell",
    ]);
    assert_eq!(exit_code(&all), 0, "{}", stderr(&all));
    assert_eq!(
        stdout(&all),
        "Attribute VB_Name = \"Module1\"\r\nSub A()\r\n    \
         Range(\"B2\").MergeArea.Cells(1, 1).FormulaR1C1 = \"=1\"\r\n    \
         Cells(3, 3).MergeArea.Value = 2\r\n    Range(\"D4\").Select\r\nEnd Sub\r\n"
    );
}
