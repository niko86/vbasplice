//! `--rule` and `help rules` through the binary: what only a process shows,
//! which is what clap makes of a rule id and of the topic's name. What they
//! answer is `tests/lint_rule.rs`'s and `tests/help_rules.rs`'s.
//!
//! The rules are read from `Rule::ALL`, never listed here.

mod support;

use std::path::PathBuf;

use support::binary::{exit_code, json, run, stderr, stdout};
use support::fixture::{Module, Package, Project};
use vbasplice::language::Rule;

/// A fixture written to a file of its own under Cargo's scratch directory for
/// integration tests, named for the test that wrote it.
fn file(name: &str, bytes: &[u8]) -> String {
    let path = PathBuf::from(env!("CARGO_TARGET_TMPDIR")).join(name);
    std::fs::write(&path, bytes).unwrap();
    path.to_str().unwrap().to_owned()
}

/// One module with code and no `Option Explicit`, an `Integer` and an `On
/// Error Resume Next` that nothing restores.
fn package() -> Vec<u8> {
    Package::new(
        Project::new()
            .module(Module::procedural("Module1").source(
                "Attribute VB_Name = \"Module1\"\r\nSub A()\r\n    Dim i As Integer\r\n    \
                 On Error Resume Next\r\n    i = 1\r\nEnd Sub\r\n",
            ))
            .build(),
    )
    .build()
}

#[test]
fn lint_takes_a_rule_from_argv_and_answers_its_findings() {
    let path = file("rule.xlsm", &package());

    let out = run(&["lint", &path, "--rule", "option-explicit-missing"]);

    assert_eq!(exit_code(&out), 0, "{}", stderr(&out));
    let rows: Vec<Vec<String>> = stdout(&out)
        .lines()
        .map(|line| line.split('\t').take(4).map(str::to_owned).collect())
        .collect();
    assert_eq!(rows, [["Module1", "2", "2", "option-explicit-missing"]]);
}

#[test]
fn every_rule_named_once_each_answers_what_no_rule_named_answers() {
    let path = file("rule-every.xlsm", &package());
    let mut args = vec!["lint", path.as_str(), "--json"];
    for rule in Rule::ALL {
        args.extend(["--rule", rule.id()]);
    }

    let named = run(&args);
    let plain = run(&["lint", &path, "--json"]);

    assert_eq!(exit_code(&named), 0, "{}", stderr(&named));
    assert_eq!(json(&named), json(&plain));
    assert!(!json(&plain)["findings"].as_array().unwrap().is_empty());
}

#[test]
fn a_rule_there_is_not_is_a_usage_error_that_names_the_rules_there_are() {
    let path = file("rule-unknown.xlsm", &package());

    let out = run(&["lint", &path, "--json", "--rule", "option-explicit"]);

    assert_eq!(exit_code(&out), 2);
    assert_eq!(json(&out)["error"]["code"], "usage");
    let message = json(&out)["error"]["message"].as_str().unwrap().to_owned();
    assert!(message.contains("'option-explicit'"), "{message}");
    for rule in Rule::ALL {
        assert!(message.contains(rule.id()), "{}: {message}", rule.id());
    }
}

#[test]
fn help_lists_the_rules_topic_among_those_it_explains() {
    let out = run(&["help", "--help"]);

    assert_eq!(exit_code(&out), 0);
    let listed = stdout(&out);
    assert!(
        listed
            .lines()
            .any(|line| line.trim_start().starts_with("- rules:")),
        "{listed}"
    );

    let out = run(&["help", "rules"]);
    assert_eq!(exit_code(&out), 0, "{}", stderr(&out));
    assert_eq!(stdout(&out).lines().count(), Rule::ALL.len());
}
