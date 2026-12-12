//! `put` through the binary, on packages: that the package-level contract,
//! writing in place or to `--out`, writing nothing when nothing changed, and
//! writing nothing on a non-zero exit, holds as it holds for a VBA project
//! given on its own. What the write does to the package is
//! `tests/replace_package.rs`'s.

mod support;

use std::path::{Path, PathBuf};
use std::time::{Duration, SystemTime};

use support::binary::{exit_code, json, run, stderr, stdout};
use support::fixture::{Host, Module, Package, Project};
use vbasplice::{Opened, open};

/// A fresh directory of its own under Cargo's scratch directory for
/// integration tests, named for the test that uses it.
fn dir(name: &str) -> PathBuf {
    let path = PathBuf::from(env!("CARGO_TARGET_TMPDIR")).join(format!("put-package-{name}"));
    let _ = std::fs::remove_dir_all(&path);
    std::fs::create_dir_all(&path).unwrap();
    path
}

fn project() -> Project {
    Project::new()
        .module(Module::document("ThisWorkbook"))
        .module(Module::procedural("Module1"))
}

fn package(host: Host) -> Vec<u8> {
    Package::new(project().build()).host(host).build()
}

const NEW: &[u8] = b"Attribute VB_Name = \"Module1\"\r\nOption Private Module\r\n";

/// The source the package `bytes` holds for `name`.
fn source_of(bytes: &[u8], name: &str) -> Vec<u8> {
    let Opened::VbaProject(mut project) = open(bytes).unwrap() else {
        panic!("a VBA project");
    };
    let modules = project.modules().unwrap();
    project.source(modules.find(name).unwrap()).unwrap()
}

/// A package, named `file`, and a source written into `dir`: their paths.
fn files(dir: &Path, file: &str, package: &[u8], source: &[u8]) -> (String, String) {
    let (file, new) = (dir.join(file), dir.join("Module1.bas"));
    std::fs::write(&file, package).unwrap();
    std::fs::write(&new, source).unwrap();
    let path = |path: PathBuf| path.to_str().unwrap().to_owned();
    (path(file), path(new))
}

#[test]
fn put_writes_into_an_xlsm_and_an_xlsb_in_place() {
    for (host, name) in [(Host::Xlsm, "Book1.xlsm"), (Host::Xlsb, "Book1.xlsb")] {
        let dir = dir(name);
        let (file, source) = files(&dir, name, &package(host), NEW);

        let out = run(&["put", &file, "Module1", &source, "--raw"]);

        assert_eq!(exit_code(&out), 0, "{name}: {}", stderr(&out));
        assert_eq!(stdout(&out), format!("Module1\tyes\t{file}\tyes\tyes\n"));
        assert_eq!(source_of(&std::fs::read(&file).unwrap(), "Module1"), NEW);
        assert_eq!(
            std::fs::read_dir(&dir).unwrap().count(),
            2,
            "{name}: no temporary file is left beside the package"
        );
    }
}

#[test]
fn put_out_writes_a_package_elsewhere_and_leaves_the_input_alone() {
    let dir = dir("out");
    let input = package(Host::Xlsm);
    let (file, source) = files(&dir, "Book1.xlsm", &input, NEW);
    let elsewhere = dir.join("Book2.xlsm");
    let elsewhere = elsewhere.to_str().unwrap();

    let out = run(&[
        "put", &file, "Module1", &source, "--raw", "--out", elsewhere, "--json",
    ]);

    assert_eq!(exit_code(&out), 0, "{}", stderr(&out));
    assert_eq!(json(&out)["written_to"], elsewhere);
    assert_eq!(std::fs::read(&file).unwrap(), input);
    assert_eq!(
        source_of(&std::fs::read(elsewhere).unwrap(), "Module1"),
        NEW
    );
}

/// A put to a package of the source it already holds leaves the file alone,
/// its modification time included, and with `--out` copies it there.
#[test]
fn put_of_the_stored_source_leaves_a_package_untouched() {
    let dir = dir("unchanged");
    let input = package(Host::Xlsm);
    let stored = source_of(&input, "Module1");
    let (file, source) = files(&dir, "Book1.xlsm", &input, &stored);
    let long_ago = SystemTime::UNIX_EPOCH + Duration::from_secs(1_000_000_000);
    std::fs::File::options()
        .write(true)
        .open(&file)
        .unwrap()
        .set_modified(long_ago)
        .unwrap();
    let elsewhere = dir.join("copy.xlsm");
    let elsewhere = elsewhere.to_str().unwrap();

    let in_place = run(&["put", &file, "Module1", &source, "--raw", "--json"]);
    let out = run(&[
        "put", &file, "Module1", &source, "--raw", "--out", elsewhere, "--json",
    ]);

    assert_eq!(exit_code(&in_place), 0, "{}", stderr(&in_place));
    assert_eq!(json(&in_place)["changed"], false);
    assert_eq!(json(&in_place)["written_to"], serde_json::Value::Null);
    assert_eq!(std::fs::read(&file).unwrap(), input);
    let modified = std::fs::metadata(&file).unwrap().modified().unwrap();
    assert_eq!(modified, long_ago);
    assert_eq!(exit_code(&out), 0, "{}", stderr(&out));
    assert_eq!(json(&out)["written_to"], elsewhere);
    assert_eq!(std::fs::read(elsewhere).unwrap(), input);
}

/// Every refusal a package alone can earn exits non-zero, with its code, the
/// input's bytes as they were and nothing at `--out`.
#[test]
fn a_put_to_a_package_that_fails_writes_nothing() {
    let signed = Package::new(project().build()).signed().build();
    let none = Package::without_vba_project().build();
    for (name, input, code, error) in [
        ("signed", signed, 4, "refused"),
        ("docm", package(Host::Docm), 4, "refused"),
        ("pptm", package(Host::Pptm), 4, "refused"),
        ("no-vba-project", none, 3, "not_found"),
    ] {
        let dir = dir(&format!("fails-{name}"));
        let (file, source) = files(&dir, "Book1.xlsm", &input, NEW);
        let elsewhere = dir.join("never.xlsm");

        let out = run(&[
            "put",
            &file,
            "Module1",
            &source,
            "--raw",
            "--json",
            "--out",
            elsewhere.to_str().unwrap(),
        ]);

        assert_eq!(exit_code(&out), code, "{name}");
        assert_eq!(json(&out)["error"]["code"], error, "{name}");
        assert_eq!(std::fs::read(&file).unwrap(), input, "{name}");
        assert!(!elsewhere.exists(), "{name}");
        assert_eq!(std::fs::read_dir(&dir).unwrap().count(), 2, "{name}");
    }
}

/// A write into a package in place keeps the file's permissions, as a write
/// to a VBA project on its own does.
#[cfg(unix)]
#[test]
fn put_into_a_package_keeps_the_files_permissions() {
    use std::os::unix::fs::PermissionsExt;

    let dir = dir("permissions");
    let (file, source) = files(&dir, "Book1.xlsm", &package(Host::Xlsm), NEW);
    std::fs::set_permissions(&file, std::fs::Permissions::from_mode(0o600)).unwrap();

    let out = run(&["put", &file, "Module1", &source, "--raw"]);

    assert_eq!(exit_code(&out), 0, "{}", stderr(&out));
    let mode = std::fs::metadata(&file).unwrap().permissions().mode() & 0o777;
    assert_eq!(mode, 0o600, "{mode:o}");
}
