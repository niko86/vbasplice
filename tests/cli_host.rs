//! `--host` through the binary: what only a process shows, which is what
//! clap makes of the flag and its value. What `lint` answers for a host is
//! `tests/lint_host.rs`'s.

mod support;

use std::path::PathBuf;

use support::binary::{exit_code, json, run, stderr, stdout};
use support::fixture::{Host as Kind, Module, Package, Project};

/// A fixture written to a file of its own under Cargo's scratch directory for
/// integration tests, named for the test that wrote it.
fn file(name: &str, bytes: &[u8]) -> String {
    let path = PathBuf::from(env!("CARGO_TARGET_TMPDIR")).join(name);
    std::fs::write(&path, bytes).unwrap();
    path.to_str().unwrap().to_owned()
}

/// One module that uses `ActiveCell` on line 4, under an `Option Explicit`.
fn project() -> Vec<u8> {
    Project::new()
        .module(Module::procedural("Module1").source(
            "Attribute VB_Name = \"Module1\"\r\nOption Explicit\r\nSub A()\r\n    \
             ActiveCell.Value = 1\r\nEnd Sub\r\n",
        ))
        .build()
}

#[test]
fn lint_of_a_vba_project_on_its_own_names_the_rules_not_run_and_exits_0() {
    let path = file("host-bare.bin", &project());

    let out = run(&["lint", &path, "--json"]);

    assert_eq!(exit_code(&out), 0, "{}", stderr(&out));
    assert_eq!(json(&out)["findings"], serde_json::json!([]));
    assert_eq!(
        json(&out)["rules_not_run"],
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
fn lint_takes_the_host_from_argv_and_runs_the_rules_about_it() {
    let path = file("host-said.bin", &project());

    let out = run(&["lint", &path, "--host", "excel"]);

    assert_eq!(exit_code(&out), 0, "{}", stderr(&out));
    let rows: Vec<Vec<String>> = stdout(&out)
        .lines()
        .map(|line| line.split('\t').take(4).map(str::to_owned).collect())
        .collect();
    assert_eq!(rows, [["Module1", "4", "4", "activecell-use"]]);
}

#[test]
fn a_host_no_rule_is_about_is_a_usage_error_that_names_the_one_there_is() {
    let path = file("host-unknown.bin", &project());

    for host in ["word", "Excel", "outlook"] {
        let out = run(&["lint", &path, "--json", "--host", host]);

        assert_eq!(exit_code(&out), 2, "{host}");
        assert_eq!(json(&out)["error"]["code"], "usage");
        let message = json(&out)["error"]["message"].as_str().unwrap().to_owned();
        assert!(message.contains(&format!("'{host}'")), "{message}");
        assert!(message.contains("[possible values: excel]"), "{message}");
    }
}

#[test]
fn the_host_said_for_a_package_of_another_host_is_a_usage_error() {
    let path = file(
        "host-other.docm",
        &Package::new(project()).host(Kind::Docm).build(),
    );

    let out = run(&["lint", &path, "--json", "--host", "excel"]);

    assert_eq!(exit_code(&out), 2);
    assert_eq!(json(&out)["error"]["code"], "usage");

    let out = run(&["lint", &path, "--json"]);
    assert_eq!(exit_code(&out), 0, "{}", stderr(&out));
    assert_eq!(
        json(&out)["rules_not_run"],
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
