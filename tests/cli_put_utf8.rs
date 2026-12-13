//! `put` without `--raw`, through the binary: the source read as UTF-8 and
//! encoded into the project's code page, so that `get`, edit, `put`, `get`
//! round-trips. What the encoding refuses is `tests/replace_text.rs`'s; what
//! only a process shows is here.

mod support;

use std::path::{Path, PathBuf};

use support::binary::{exit_code, json, run, stderr, stdout};
use support::fixture::{Module, Project};

/// A fresh directory of its own under Cargo's scratch directory for
/// integration tests, named for the test that uses it.
fn dir(name: &str) -> PathBuf {
    let path = PathBuf::from(env!("CARGO_TARGET_TMPDIR")).join(format!("put-utf8-{name}"));
    let _ = std::fs::remove_dir_all(&path);
    std::fs::create_dir_all(&path).unwrap();
    path
}

fn path(path: &Path) -> &str {
    path.to_str().unwrap()
}

/// A project whose module `Module1` is in `code_page`, written into `dir`.
fn project(dir: &Path, code_page: u16) -> PathBuf {
    let file = dir.join("vbaProject.bin");
    let bytes = Project::new()
        .code_page(code_page)
        .module(Module::document("ThisWorkbook"))
        .module(Module::procedural("Module1"))
        .build();
    std::fs::write(&file, bytes).unwrap();
    file
}

#[test]
fn get_edit_put_get_round_trips_text_beyond_ascii() {
    let dir = dir("round-trip");
    let file = project(&dir, 1251);
    let got = run(&["get", path(&file), "Module1"]);
    assert_eq!(exit_code(&got), 0, "{}", stderr(&got));
    let edited = format!("{}' Привет, мир\r\n", stdout(&got));
    let source = dir.join("Module1.bas");
    std::fs::write(&source, &edited).unwrap();

    let put = run(&["put", path(&file), "Module1", path(&source)]);

    assert_eq!(exit_code(&put), 0, "{}", stderr(&put));
    let got = run(&["get", path(&file), "Module1"]);
    assert_eq!(stdout(&got), edited);
    let raw = run(&["get", path(&file), "Module1", "--raw"]);
    assert!(
        raw.stdout
            .ends_with(b"' \xCF\xF0\xE8\xE2\xE5\xF2, \xEC\xE8\xF0\r\n"),
        "stored in 1251: {:?}",
        raw.stdout
    );
}

/// `get`, edit, the edit saved with a UTF-8 byte-order mark before it, as
/// Notepad on Windows can save it, `put`, `get`: the mark is dropped.
fn put_with_a_mark(name: &str, code_page: u16, extra: &str) {
    let dir = dir(name);
    let file = project(&dir, code_page);
    let got = run(&["get", path(&file), "Module1"]);
    assert_eq!(exit_code(&got), 0, "{}", stderr(&got));
    let edited = format!("{}{extra}", stdout(&got));
    let source = dir.join("Module1.bas");
    std::fs::write(&source, format!("\u{FEFF}{edited}")).unwrap();

    let put = run(&["put", path(&file), "Module1", path(&source)]);

    assert_eq!(exit_code(&put), 0, "{}", stderr(&put));
    assert_eq!(stdout(&run(&["get", path(&file), "Module1"])), edited);
    let raw = run(&["get", path(&file), "Module1", "--raw"]);
    assert!(!raw.stdout.starts_with(b"\xEF\xBB\xBF"), "{:?}", raw.stdout);
}

#[test]
fn a_leading_byte_order_mark_is_dropped_in_1252() {
    put_with_a_mark("mark-1252", 1252, "' café\r\n");
}

#[test]
fn a_leading_byte_order_mark_is_dropped_in_1251() {
    put_with_a_mark("mark-1251", 1251, "' Привет\r\n");
}

/// `--raw` stores bytes as given, a leading mark's among them. The mark is
/// on a line of its own, because a mark before `Attribute VB_Name` hides the
/// line from the check that the source names its module, as any other bytes
/// before it would.
#[test]
fn put_raw_keeps_a_leading_byte_order_mark() {
    let dir = dir("mark-raw");
    let file = project(&dir, 1252);
    let new = b"\xEF\xBB\xBF\r\nAttribute VB_Name = \"Module1\"\r\nOption Private Module\r\n";
    let source = dir.join("Module1.bas");
    std::fs::write(&source, new).unwrap();

    let put = run(&["put", path(&file), "Module1", path(&source), "--raw"]);

    assert_eq!(exit_code(&put), 0, "{}", stderr(&put));
    let raw = run(&["get", path(&file), "Module1", "--raw"]);
    assert_eq!(raw.stdout, new);
}

/// Run a `put` without `--raw` of `source` that must be refused: check that
/// it exits 4 having written nothing, and give back its message.
fn refused(name: &str, code_page: u16, source: &[u8]) -> String {
    let dir = dir(name);
    let file = project(&dir, code_page);
    let before = std::fs::read(&file).unwrap();
    let new = dir.join("Module1.bas");
    std::fs::write(&new, source).unwrap();
    let elsewhere = dir.join("never.bin");

    let out = run(&[
        "put",
        path(&file),
        "Module1",
        path(&new),
        "--out",
        path(&elsewhere),
        "--json",
    ]);

    assert_eq!(exit_code(&out), 4, "{}", stdout(&out));
    assert_eq!(json(&out)["error"]["code"], "refused");
    assert_eq!(std::fs::read(&file).unwrap(), before, "{name}");
    assert!(!elsewhere.exists(), "{name}");
    json(&out)["error"]["message"].as_str().unwrap().to_owned()
}

#[test]
fn a_source_that_is_not_utf_8_is_refused() {
    let message = refused(
        "not-utf-8",
        1252,
        b"Attribute VB_Name = \"Module1\"\r\n' caf\xE9\r\n",
    );

    assert!(message.contains("line 2, column 6"), "{message}");
    assert!(message.contains("--raw"), "{message}");
}

#[test]
fn a_character_the_code_page_cannot_hold_is_refused() {
    let message = refused(
        "unmappable",
        1252,
        "Attribute VB_Name = \"Module1\"\r\n' Привет\r\n".as_bytes(),
    );

    assert!(message.contains("U+041F"), "{message}");
    assert!(message.contains("line 2, column 3"), "{message}");
}

#[test]
fn a_source_beyond_ascii_in_a_code_page_0_project_is_refused() {
    let message = refused(
        "code-page-0",
        0,
        "Attribute VB_Name = \"Module1\"\r\n' café\r\n".as_bytes(),
    );

    assert!(message.contains("--raw"), "{message}");
}

#[test]
fn put_help_describes_both_modes() {
    let out = run(&["put", "--help"]);

    assert_eq!(exit_code(&out), 0);
    let help = stdout(&out);
    assert!(help.contains("UTF-8"), "{help}");
    assert!(help.contains("code page"), "{help}");
    assert!(help.contains("--raw"), "{help}");
    assert!(!help.contains("Required for now"), "{help}");
    assert!(help.contains("byte-order mark"), "{help}");
}
