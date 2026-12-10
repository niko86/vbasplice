//! `modules` and `get` through the binary: what only a process shows, which
//! is how argv reaches the verb, how the file is read, and what the exit code
//! is. What each verb answers is `tests/verbs.rs`'s.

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

fn package() -> Vec<u8> {
    Package::new(
        Project::new()
            .module(Module::document("ThisWorkbook"))
            .module(Module::procedural("Module1").source("Sub A()\r\nEnd Sub\r\n"))
            .build(),
    )
    .build()
}

#[test]
fn modules_lists_the_modules_of_the_file_it_is_given() {
    let path = file("modules.xlsm", &package());

    let out = run(&["modules", &path]);

    assert_eq!(exit_code(&out), 0, "{}", stderr(&out));
    assert_eq!(
        stdout(&out),
        "ThisWorkbook\tThisWorkbook\tThisWorkbook\tdocument\tyes\n\
         Module1\tModule1\tModule1\tprocedural\tyes\n"
    );
}

#[test]
fn get_prints_a_modules_source_and_raw_its_bytes() {
    let path = file("get.xlsm", &package());

    let out = run(&["get", &path, "module1"]);
    assert_eq!(exit_code(&out), 0, "{}", stderr(&out));
    assert_eq!(stdout(&out), "Sub A()\r\nEnd Sub\r\n");

    let out = run(&["get", &path, "Module1", "--raw"]);
    assert_eq!(exit_code(&out), 0, "{}", stderr(&out));
    assert_eq!(out.stdout, b"Sub A()\r\nEnd Sub\r\n");

    let out = run(&["get", "--json", &path, "Module1"]);
    assert_eq!(json(&out)["source"], "Sub A()\r\nEnd Sub\r\n");
}

#[test]
fn get_raw_under_json_is_a_usage_error() {
    let path = file("get-raw-json.xlsm", &package());

    let out = run(&["get", &path, "Module1", "--raw", "--json"]);

    assert_eq!(exit_code(&out), 2);
    assert_eq!(json(&out)["error"]["code"], "usage");
}

#[test]
fn a_module_there_is_not_exits_3() {
    let path = file("get-missing-module.xlsm", &package());

    let out = run(&["get", &path, "Module9"]);

    assert_eq!(exit_code(&out), 3);
    assert!(stderr(&out).contains("Module9"), "{}", stderr(&out));
}

#[test]
fn a_file_there_is_not_is_not_found() {
    let path = PathBuf::from(env!("CARGO_TARGET_TMPDIR")).join("no-such-file.xlsm");

    for args in [vec!["modules"], vec!["get"]] {
        let mut argv = args.clone();
        argv.push(path.to_str().unwrap());
        if args == ["get"] {
            argv.push("Module1");
        }
        let out = run(&[&argv[..], &["--json"]].concat());

        assert_eq!(exit_code(&out), 3, "{argv:?}");
        assert_eq!(json(&out)["error"]["code"], "not_found", "{argv:?}");
    }
}

#[test]
fn a_file_that_is_neither_is_unreadable() {
    let path = file("text.xlsm", b"Attribute VB_Name = \"Module1\"\r\n");

    let out = run(&["modules", &path]);

    assert_eq!(exit_code(&out), 5);
}
