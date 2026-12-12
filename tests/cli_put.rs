//! `put` through the binary: what only a process shows, which is how argv and
//! stdin reach the verb, where the bytes land on disk, and what the exit code
//! is. What `put` writes is `tests/replace.rs`'s, and what it answers is
//! `tests/put_verb.rs`'s.

mod support;

use std::io::Write;
use std::path::PathBuf;
use std::process::{Command, Output, Stdio};
use std::time::{Duration, SystemTime};

use support::binary::{exit_code, json, run, stderr, stdout};
use support::fixture::{Module, Package, Project};
use vbasplice::{Opened, open};

/// A fresh directory of its own under Cargo's scratch directory for
/// integration tests, named for the test that uses it.
fn dir(name: &str) -> PathBuf {
    let path = PathBuf::from(env!("CARGO_TARGET_TMPDIR")).join(format!("put-{name}"));
    let _ = std::fs::remove_dir_all(&path);
    std::fs::create_dir_all(&path).unwrap();
    path
}

fn project() -> Vec<u8> {
    Project::new()
        .module(Module::document("ThisWorkbook"))
        .module(Module::procedural("Module1"))
        .module(Module::designer("UserForm1"))
        .build()
}

const NEW: &[u8] = b"Attribute VB_Name = \"Module1\"\r\nOption Private Module\r\n";

/// The source `bytes`, a VBA project, holds for `name`.
fn source_of(bytes: &[u8], name: &str) -> Vec<u8> {
    let Opened::VbaProject(mut project) = open(bytes).unwrap() else {
        panic!("a VBA project");
    };
    let modules = project.modules().unwrap();
    project.source(modules.find(name).unwrap()).unwrap()
}

/// A VBA project and a source written into `dir`: their paths.
fn files(dir: &std::path::Path, project: &[u8], source: &[u8]) -> (String, String) {
    let (file, new) = (dir.join("vbaProject.bin"), dir.join("Module1.bas"));
    std::fs::write(&file, project).unwrap();
    std::fs::write(&new, source).unwrap();
    let path = |path: PathBuf| path.to_str().unwrap().to_owned();
    (path(file), path(new))
}

fn run_with_stdin(args: &[&str], input: &[u8]) -> Output {
    let mut child = Command::new(env!("CARGO_BIN_EXE_vbasplice"))
        .args(args)
        .stdin(Stdio::piped())
        .stdout(Stdio::piped())
        .stderr(Stdio::piped())
        .spawn()
        .expect("the binary under test must be runnable");
    child.stdin.take().unwrap().write_all(input).unwrap();
    child.wait_with_output().unwrap()
}

#[test]
fn put_writes_the_source_in_place() {
    let dir = dir("in-place");
    let (file, source) = files(&dir, &project(), NEW);

    let out = run(&["put", &file, "module1", &source, "--raw"]);

    assert_eq!(exit_code(&out), 0, "{}", stderr(&out));
    assert_eq!(stdout(&out), format!("Module1\tyes\t{file}\tyes\tyes\n"));
    assert_eq!(source_of(&std::fs::read(&file).unwrap(), "Module1"), NEW);
    assert_eq!(
        std::fs::read_dir(&dir).unwrap().count(),
        2,
        "no temporary file is left beside the project"
    );
}

#[test]
fn put_out_writes_elsewhere_and_leaves_the_input_alone() {
    let dir = dir("out");
    let (file, source) = files(&dir, &project(), NEW);
    let elsewhere = dir.join("written.bin");
    let elsewhere = elsewhere.to_str().unwrap();

    let out = run(&[
        "put", &file, "Module1", &source, "--raw", "--out", elsewhere, "--json",
    ]);

    assert_eq!(exit_code(&out), 0, "{}", stderr(&out));
    assert_eq!(json(&out)["written_to"], elsewhere);
    assert_eq!(json(&out)["changed"], true);
    assert_eq!(std::fs::read(&file).unwrap(), project());
    assert_eq!(
        source_of(&std::fs::read(elsewhere).unwrap(), "Module1"),
        NEW
    );
}

#[test]
fn put_reads_the_source_from_stdin_given_a_dash() {
    let dir = dir("stdin");
    let (file, _) = files(&dir, &project(), b"");

    let out = run_with_stdin(&["put", &file, "Module1", "-", "--raw"], NEW);

    assert_eq!(exit_code(&out), 0, "{}", stderr(&out));
    assert_eq!(source_of(&std::fs::read(&file).unwrap(), "Module1"), NEW);
}

/// A write in place keeps the file's permissions: a VBA project can name
/// people and machines, so a file its owner made private stays private.
#[cfg(unix)]
#[test]
fn put_in_place_keeps_the_files_permissions() {
    use std::os::unix::fs::PermissionsExt;

    let dir = dir("permissions");
    let (file, source) = files(&dir, &project(), NEW);
    std::fs::set_permissions(&file, std::fs::Permissions::from_mode(0o600)).unwrap();

    let out = run(&["put", &file, "Module1", &source, "--raw"]);

    assert_eq!(exit_code(&out), 0, "{}", stderr(&out));
    assert_eq!(source_of(&std::fs::read(&file).unwrap(), "Module1"), NEW);
    let mode = std::fs::metadata(&file).unwrap().permissions().mode() & 0o777;
    assert_eq!(mode, 0o600, "{mode:o}");
}

/// `--out` over a file already there keeps that file's permissions, as a
/// write in place keeps the input's.
#[cfg(unix)]
#[test]
fn put_out_over_an_existing_file_keeps_its_permissions() {
    use std::os::unix::fs::PermissionsExt;

    let dir = dir("out-permissions");
    let (file, source) = files(&dir, &project(), NEW);
    let elsewhere = dir.join("written.bin");
    std::fs::write(&elsewhere, b"an older copy").unwrap();
    std::fs::set_permissions(&elsewhere, std::fs::Permissions::from_mode(0o600)).unwrap();

    let out = run(&[
        "put",
        &file,
        "Module1",
        &source,
        "--raw",
        "--out",
        elsewhere.to_str().unwrap(),
    ]);

    assert_eq!(exit_code(&out), 0, "{}", stderr(&out));
    assert_eq!(
        source_of(&std::fs::read(&elsewhere).unwrap(), "Module1"),
        NEW
    );
    let mode = std::fs::metadata(&elsewhere).unwrap().permissions().mode() & 0o777;
    assert_eq!(mode, 0o600, "{mode:o}");
}

/// A write of the source already stored leaves the file alone, its
/// modification time included, and answers that nothing was written.
#[test]
fn put_of_the_stored_source_leaves_the_file_untouched_in_place() {
    let dir = dir("unchanged");
    let stored = source_of(&project(), "Module1");
    let (file, source) = files(&dir, &project(), &stored);
    let long_ago = SystemTime::UNIX_EPOCH + Duration::from_secs(1_000_000_000);
    std::fs::File::options()
        .write(true)
        .open(&file)
        .unwrap()
        .set_modified(long_ago)
        .unwrap();

    let out = run(&["put", &file, "Module1", &source, "--raw", "--json"]);

    assert_eq!(exit_code(&out), 0, "{}", stderr(&out));
    assert_eq!(json(&out)["changed"], false);
    assert_eq!(json(&out)["written_to"], serde_json::Value::Null);
    assert_eq!(std::fs::read(&file).unwrap(), project());
    let modified = std::fs::metadata(&file).unwrap().modified().unwrap();
    assert_eq!(modified, long_ago);
}

#[test]
fn put_of_the_stored_source_with_out_copies_the_input_there() {
    let dir = dir("unchanged-out");
    let stored = source_of(&project(), "Module1");
    let (file, source) = files(&dir, &project(), &stored);
    let elsewhere = dir.join("copy.bin");
    let elsewhere = elsewhere.to_str().unwrap();

    let out = run(&[
        "put", &file, "Module1", &source, "--raw", "--out", elsewhere, "--json",
    ]);

    assert_eq!(exit_code(&out), 0, "{}", stderr(&out));
    assert_eq!(json(&out)["changed"], false);
    assert_eq!(json(&out)["written_to"], elsewhere);
    assert_eq!(std::fs::read(elsewhere).unwrap(), project());
}

/// Every failure exits non-zero with the input's bytes as they were, and
/// nothing at `--out`.
#[test]
fn a_put_that_fails_writes_nothing() {
    let raw_chunk: Vec<u8> = {
        let mut state: u32 = 0x2545_F491;
        let mut bytes = b"Attribute VB_Name = \"Module1\"\r\n' ".to_vec();
        bytes.extend((0..5000).map(|_| {
            state ^= state << 13;
            state ^= state >> 17;
            state ^= state << 5;
            b"ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz"[state as usize % 52]
        }));
        bytes
    };
    let signed = Package::new(project()).signed().build();
    let other = b"Attribute VB_Name = \"Module2\"\r\n";
    assert_eq!(fails("unknown", &project(), "Module9", NEW, true), 3);
    assert_eq!(fails("designer", &project(), "UserForm1", NEW, true), 4);
    assert_eq!(
        fails("no-vb-name", &project(), "Module1", b"Rem\r\n", true),
        4
    );
    assert_eq!(
        fails("other-vb-name", &project(), "Module1", other, true),
        4
    );
    assert_eq!(
        fails("raw-chunk", &project(), "Module1", &raw_chunk, true),
        4
    );
    assert_eq!(fails("signed", &signed, "Module1", NEW, true), 4);
    assert_eq!(fails("utf-8", &project(), "Module1", NEW, false), 2);
}

/// Run a `put` of `new` to `module` of `input`, with `--out` and `--json`,
/// that must fail: check that it wrote nothing, and give back its exit code.
fn fails(name: &str, input: &[u8], module: &str, new: &[u8], raw: bool) -> i32 {
    let dir = dir(&format!("fails-{name}"));
    let (file, source) = files(&dir, input, new);
    let elsewhere = dir.join("never.bin");
    let mut args = vec!["put", &file, module, &source, "--json", "--out"];
    args.push(elsewhere.to_str().unwrap());
    if raw {
        args.push("--raw");
    }

    let out = run(&args);

    assert_eq!(json(&out)["ok"], false, "{name}");
    assert_eq!(std::fs::read(&file).unwrap(), input, "{name}");
    assert!(!elsewhere.exists(), "{name}");
    assert_eq!(std::fs::read_dir(&dir).unwrap().count(), 2, "{name}");
    exit_code(&out)
}

#[test]
fn without_raw_put_says_utf_8_is_not_built_yet() {
    let dir = dir("no-raw");
    let (file, source) = files(&dir, &project(), NEW);

    let out = run(&["put", &file, "Module1", &source]);

    assert_eq!(exit_code(&out), 2);
    assert!(stderr(&out).contains("UTF-8"), "{}", stderr(&out));
    assert!(stderr(&out).contains("--raw"), "{}", stderr(&out));
}

#[test]
fn a_source_there_is_not_exits_3() {
    let dir = dir("no-source");
    let (file, _) = files(&dir, &project(), NEW);
    let missing = dir.join("missing.bas");

    let out = run(&["put", &file, "Module1", missing.to_str().unwrap(), "--raw"]);

    assert_eq!(exit_code(&out), 3, "{}", stderr(&out));
    assert_eq!(std::fs::read(&file).unwrap(), project());
}

#[test]
fn put_help_says_what_is_not_checked_and_not_proved() {
    let out = run(&["put", "--help"]);

    assert_eq!(exit_code(&out), 0);
    let help = stdout(&out);
    assert!(help.contains("signature cannot be checked"), "{help}");
    assert!(help.contains("not yet proved by Excel"), "{help}");
}
