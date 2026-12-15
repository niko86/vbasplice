//! `lint` through the binary: what only a process shows, which is how argv
//! reaches the verb and what the exit code is. What it answers is
//! `tests/lint_verb.rs`'s.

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

/// Two modules with code and no `Option Explicit`, and one with no code.
fn package() -> Vec<u8> {
    Package::new(
        Project::new()
            .module(Module::document("ThisWorkbook"))
            .module(
                Module::procedural("Module1")
                    .source("Attribute VB_Name = \"Module1\"\r\nSub A()\r\nEnd Sub\r\n"),
            )
            .module(
                Module::procedural("Module2")
                    .source("Attribute VB_Name = \"Module2\"\r\n\r\nSub B()\r\nEnd Sub\r\n"),
            )
            .build(),
    )
    .build()
}

#[test]
fn lint_lists_the_findings_of_the_file_it_is_given_and_exits_0() {
    let path = file("lint.xlsm", &package());

    let out = run(&["lint", &path]);

    assert_eq!(exit_code(&out), 0, "{}", stderr(&out));
    let rows: Vec<Vec<String>> = stdout(&out)
        .lines()
        .map(|line| line.split('\t').take(4).map(str::to_owned).collect())
        .collect();
    assert_eq!(
        rows,
        [
            ["Module1", "2", "2", "option-explicit-missing"],
            ["Module2", "3", "3", "option-explicit-missing"],
        ]
    );
}

#[test]
fn lint_takes_a_module_and_json_from_argv() {
    let path = file("lint-module.xlsm", &package());

    let out = run(&["lint", &path, "module2", "--json"]);

    assert_eq!(exit_code(&out), 0, "{}", stderr(&out));
    let answer = json(&out);
    assert_eq!(answer["ok"], true);
    let findings = answer["findings"].as_array().unwrap();
    assert_eq!(findings.len(), 1);
    assert_eq!(findings[0]["module"], "Module2");
    assert_eq!(findings[0]["first_line"], 3);
    assert_eq!(findings[0]["rule"], "option-explicit-missing");
}

#[test]
fn lint_of_a_module_there_is_not_exits_3() {
    let path = file("lint-missing-module.xlsm", &package());

    let out = run(&["lint", &path, "Module9"]);

    assert_eq!(exit_code(&out), 3);
    assert!(stderr(&out).contains("Module9"), "{}", stderr(&out));
}

#[test]
fn lint_with_no_file_is_a_usage_error() {
    let out = run(&["lint", "--json"]);

    assert_eq!(exit_code(&out), 2);
    assert_eq!(json(&out)["error"]["code"], "usage");
}
