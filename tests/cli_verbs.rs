//! `modules`, `get`, `info` and `fingerprint` through the binary: what only a process shows, which
//! is how argv reaches the verb, how the file is read, and what the exit code
//! is. What each verb answers is `tests/verbs.rs`'s, `tests/info_verb.rs`'s
//! and `tests/fingerprint_verb.rs`'s.

mod support;

use std::path::PathBuf;

use support::binary::{exit_code, json, run, stderr, stdout};
use support::fixture::{Module, Package, Project, Reference};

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

    for args in [vec!["modules"], vec!["get"], vec!["fingerprint"]] {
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

#[test]
fn info_reports_on_the_file_it_is_given_and_shows_paths_only_with_paths() {
    let bytes = Package::new(
        Project::new()
            .module(Module::procedural("Module1"))
            .references(vec![Reference::vba()])
            .build(),
    )
    .build();
    let path = file("info.xlsm", &bytes);

    let hidden = run(&["info", &path, "--json"]);
    let shown = run(&["info", "--paths", &path, "--json"]);

    assert_eq!(exit_code(&hidden), 0, "{}", stderr(&hidden));
    assert_eq!(json(&hidden)["vba_project"]["module_count"], 1);
    assert_eq!(
        json(&hidden)["vba_project"]["references"][0]["path"],
        serde_json::Value::Null
    );
    assert_eq!(
        json(&shown)["vba_project"]["references"][0]["path"],
        r"C:\Fixture\Library\vba.dll"
    );
}

#[test]
fn info_of_a_package_with_no_vba_project_succeeds_with_a_null_vba_project() {
    let path = file("info-none.xlsx", &Package::without_vba_project().build());

    let out = run(&["info", &path, "--json"]);

    assert_eq!(exit_code(&out), 0, "{}", stderr(&out));
    assert_eq!(json(&out)["vba_project"], serde_json::Value::Null);
}

#[test]
fn fingerprint_fingerprints_the_file_it_is_given() {
    let path = file("fingerprint.xlsm", &package());

    let out = run(&["fingerprint", &path, "--json"]);

    assert_eq!(exit_code(&out), 0, "{}", stderr(&out));
    let modules = json(&out)["modules"].as_array().unwrap().clone();
    let names: Vec<&str> = modules
        .iter()
        .map(|m| m["name"].as_str().unwrap())
        .collect();
    assert_eq!(names, ["Module1", "ThisWorkbook"]);
    for fingerprint in modules
        .iter()
        .map(|m| &m["fingerprint"])
        .chain([&json(&out)["project_fingerprint"]])
    {
        let fingerprint = fingerprint.as_str().unwrap();
        assert!(
            fingerprint.starts_with("fp1:") && fingerprint.len() == 68,
            "{fingerprint}"
        );
    }
}
