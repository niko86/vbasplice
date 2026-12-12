//! `replace` at the library seam: a VBA project's bytes, a module and a new
//! source in; the new bytes and what was dropped out. What comes back is
//! read through the public readers and compared, stream by stream, with what
//! went in, so the tests check what a caller can observe rather than how the
//! splice got there.
//!
//! Every input is built by the fixture builder; none was saved by Office.

mod support;

use std::collections::BTreeMap;
use std::io::{Cursor, Read};

use cfb::CompoundFile;
use support::fixture::{Module, Package, Project, projects};
use vbasplice::{Dropped, ErrorCode, Opened, VbaProject, open, replace};

/// `_VBA_PROJECT` with no project cache: its header, version 0xFFFF.
const HEADER_ONLY: [u8; 7] = [0xCC, 0x61, 0xFF, 0xFF, 0x00, 0x00, 0x00];

/// The fixture of `projects()` called `name`.
fn fixture(name: &str) -> Project {
    projects()
        .into_iter()
        .find(|(found, _)| *found == name)
        .unwrap_or_else(|| panic!("no fixture called {name}"))
        .1
}

fn opened(bytes: &[u8]) -> VbaProject {
    match open(bytes).unwrap() {
        Opened::VbaProject(project) => project,
        Opened::NoVbaProject => panic!("a VBA project"),
    }
}

/// Every stream of a compound file, by path, with its bytes.
fn streams(bytes: &[u8]) -> BTreeMap<String, Vec<u8>> {
    let mut file = CompoundFile::open_strict(Cursor::new(bytes)).unwrap();
    let paths: Vec<String> = file
        .walk()
        .filter(|entry| entry.is_stream())
        .map(|entry| entry.path().to_string_lossy().into_owned())
        .collect();
    paths
        .into_iter()
        .map(|path| {
            let mut bytes = Vec::new();
            file.open_stream(&path)
                .unwrap()
                .read_to_end(&mut bytes)
                .unwrap();
            (path, bytes)
        })
        .collect()
}

/// Which streams differ from `before` to `after`: changed, removed, added.
fn differing(before: &[u8], after: &[u8]) -> (Vec<String>, Vec<String>, Vec<String>) {
    let (before, after) = (streams(before), streams(after));
    let changed = before
        .iter()
        .filter(|(path, bytes)| after.get(*path).is_some_and(|other| other != *bytes))
        .map(|(path, _)| path.clone())
        .collect();
    let removed = before
        .keys()
        .filter(|path| !after.contains_key(*path))
        .cloned()
        .collect();
    let added = after
        .keys()
        .filter(|path| !before.contains_key(*path))
        .cloned()
        .collect();
    (changed, removed, added)
}

/// The `n`th module's source, with a procedure added at its end.
fn edited(project: &Project, n: usize) -> Vec<u8> {
    [
        &project.source_of(n)[..],
        b"\r\nPublic Sub Added()\r\n    Debug.Print \"added\"\r\nEnd Sub\r\n",
    ]
    .concat()
}

/// Replace `name`'s source in `project` with `new`, and check everything a
/// replace promises: the new source reads back, the target alone loses its
/// p-code, the project cache is gone, and every stream but the target's,
/// `dir` and `_VBA_PROJECT` is byte-identical.
fn assert_replaced(project: &Project, name: &str, new: &[u8]) -> Dropped {
    let input = project.build();
    let mut before = opened(&input);
    let modules = before.modules().unwrap();
    let target = modules.find(name).unwrap().clone();
    let had_p_code: Vec<(String, bool)> = modules
        .iter()
        .map(|module| (module.stream_name().to_owned(), module.has_p_code()))
        .collect();
    let cache = before.stream("VBA/_VBA_PROJECT").unwrap();
    let srp = before.info().unwrap().srp_stream_count;

    let replaced = replace(&input, name, new).unwrap();

    assert!(replaced.changed);
    assert_eq!(replaced.module, target.display_name());
    assert_eq!(
        replaced.dropped,
        Dropped {
            p_code: target.has_p_code(),
            project_cache: cache.len() > HEADER_ONLY.len() || srp > 0,
        }
    );
    let output = replaced.bytes.expect("a change gives back bytes");
    let mut after = opened(&output);
    let modules = after.modules().unwrap();
    let module = modules.find(name).unwrap();
    assert_eq!(after.source(module).unwrap(), new);
    assert!(!module.has_p_code());
    for (other, (stream, p_code)) in modules.iter().zip(&had_p_code) {
        if other.stream_name() != target.stream_name() {
            assert_eq!(other.has_p_code(), *p_code, "{stream} keeps its p-code");
        }
    }
    assert_eq!(after.stream("VBA/_VBA_PROJECT").unwrap(), HEADER_ONLY);
    assert_eq!(after.info().unwrap().srp_stream_count, 0);

    let (changed, removed, added) = differing(&input, &output);
    let mut expected = vec![format!("/VBA/{}", target.stream_name())];
    if target.has_p_code() {
        expected.push("/VBA/dir".to_owned());
    }
    if cache != HEADER_ONLY {
        expected.push("/VBA/_VBA_PROJECT".to_owned());
    }
    expected.sort();
    assert_eq!(changed, expected, "only these streams change");
    assert!(removed.iter().all(|path| path.starts_with("/VBA/__SRP_")));
    assert_eq!(removed.len(), srp, "every __SRP_* stream, and only those");
    assert!(added.is_empty(), "{added:?}");
    replaced.dropped
}

#[test]
fn a_procedural_module_takes_its_new_source() {
    let project = fixture("plain");
    let dropped = assert_replaced(&project, "Module1", &edited(&project, 2));
    assert!(dropped.p_code);
}

#[test]
fn a_class_module_takes_its_new_source() {
    let project = fixture("plain");
    assert_replaced(&project, "Class1", &edited(&project, 3));
}

#[test]
fn a_document_module_takes_its_new_source() {
    let project = fixture("plain");
    assert_replaced(&project, "Sheet1", &edited(&project, 1));
}

#[test]
fn a_locked_project_is_written_like_any_other() {
    let project = fixture("locked");
    assert_replaced(&project, "Module1", &edited(&project, 2));
}

#[test]
fn the_module_is_matched_by_its_unicode_name_without_regard_to_case() {
    let project = fixture("Unicode name not the MBCS name");
    let replaced = assert_replaced(&project, "συνάρτηση", &edited(&project, 0));
    assert!(replaced.p_code);
}

/// A source over several chunks, into a project whose caches span both the
/// mini stream and full sectors, and whose target stream is in full sectors.
#[test]
fn a_source_over_several_chunks_drops_every_cache() {
    let project = fixture("__SRP_* streams and a long module");
    let body: String = (0..300)
        .map(|n| format!("Public Sub Next{n}()\r\n    Debug.Print {n} * 2\r\nEnd Sub\r\n"))
        .collect();
    let new = format!("Attribute VB_Name = \"Long\"\r\n{body}");
    assert!(new.len() > 3 * 4096);

    let dropped = assert_replaced(&project, "Long", new.as_bytes());

    assert_eq!(
        dropped,
        Dropped {
            p_code: true,
            project_cache: true
        }
    );
}

/// The target's stream shrinks from full sectors into the mini stream, and
/// another module is untouched.
#[test]
fn a_short_source_shrinks_a_long_modules_stream() {
    let project = fixture("__SRP_* streams and a long module");
    assert_replaced(&project, "Long", b"Attribute VB_Name = \"Long\"\r\n");
}

/// A purged project has no p-code or cache to drop, so only the target's
/// stream changes.
#[test]
fn a_purged_project_changes_only_the_target_stream() {
    let project = fixture("purged");
    let dropped = assert_replaced(&project, "Module1", &edited(&project, 2));
    assert_eq!(dropped, Dropped::default());
}

#[test]
fn the_same_source_again_changes_nothing_even_with_p_code() {
    let project = fixture("plain");
    let input = project.build();

    let replaced = replace(&input, "Module1", &project.source_of(2)).unwrap();

    assert!(!replaced.changed);
    assert_eq!(replaced.bytes, None);
    assert_eq!(replaced.module, "Module1");
    assert_eq!(replaced.dropped, Dropped::default());
}

#[test]
fn a_second_write_of_the_same_source_changes_nothing() {
    let project = fixture("plain");
    let new = edited(&project, 2);
    let once = replace(&project.build(), "Module1", &new).unwrap();

    let twice = replace(&once.bytes.unwrap(), "Module1", &new).unwrap();

    assert!(!twice.changed);
    assert_eq!(twice.bytes, None);
}

fn refusal(bytes: &[u8], name: &str, source: &[u8]) -> vbasplice::Error {
    replace(bytes, name, source).expect_err("refused")
}

#[test]
fn an_unknown_module_is_not_found() {
    let project = fixture("plain");
    let err = refusal(&project.build(), "Module9", &edited(&project, 2));
    assert_eq!(err.code(), ErrorCode::NotFound, "{err}");
}

#[test]
fn a_designer_module_is_refused() {
    let project = fixture("with a form");
    let err = refusal(
        &project.build(),
        "UserForm1",
        b"Attribute VB_Name = \"UserForm1\"\r\n",
    );
    assert_eq!(err.code(), ErrorCode::Refused, "{err}");
    assert!(err.message().contains("form"), "{err}");
}

#[test]
fn a_source_without_vb_name_is_refused() {
    let err = refusal(&fixture("plain").build(), "Module1", b"Option Explicit\r\n");
    assert_eq!(err.code(), ErrorCode::Refused, "{err}");
    assert!(err.message().contains("VB_Name"), "{err}");
}

#[test]
fn a_source_naming_another_module_is_refused() {
    for name in ["Module2", "module1"] {
        let source = format!("Attribute VB_Name = \"{name}\"\r\nOption Explicit\r\n");
        let err = refusal(&fixture("plain").build(), "Module1", source.as_bytes());
        assert_eq!(err.code(), ErrorCode::Refused, "{err}");
        assert!(err.message().contains(name), "{err}");
    }
}

/// Letters and digits from a fixed xorshift, which seldom repeat three in a
/// row, so that a chunk of them does not compress.
fn unrepeating(count: usize) -> Vec<u8> {
    const LETTERS: &[u8] = b"ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789";
    let mut state: u32 = 0x2545_F491;
    (0..count)
        .map(|_| {
            state ^= state << 13;
            state ^= state >> 17;
            state ^= state << 5;
            LETTERS[state as usize % LETTERS.len()]
        })
        .collect()
}

#[test]
fn a_source_that_would_be_stored_as_a_raw_chunk_is_refused() {
    let source = [
        &b"Attribute VB_Name = \"Module1\"\r\n' "[..],
        &unrepeating(5000),
        b"\r\n",
    ]
    .concat();

    let err = refusal(&fixture("plain").build(), "Module1", &source);

    assert_eq!(err.code(), ErrorCode::Refused, "{err}");
    assert!(err.message().contains("Excel for Mac"), "{err}");
    assert!(err.message().contains("#47"), "{err}");
}

#[test]
fn a_dir_that_would_be_stored_as_a_raw_chunk_is_refused() {
    let project = fixture("plain");
    // A record no reader knows, which the walker steps over, holding a chunk
    // of bytes that do not compress.
    let mut dir = 0x7FFF_u16.to_le_bytes().to_vec();
    dir.extend(5000_u32.to_le_bytes());
    dir.extend(unrepeating(5000));
    dir.extend(project.decompressed_dir());
    let project = project.with_dir(dir);

    let err = refusal(&project.build(), "Module1", &edited(&project, 2));

    assert_eq!(err.code(), ErrorCode::Refused, "{err}");
    assert!(err.message().contains("dir"), "{err}");
    assert!(err.message().contains("#47"), "{err}");
}

#[test]
fn a_package_is_refused_until_packages_are_written() {
    let project = fixture("plain");
    let package = Package::new(project.build()).build();

    let err = refusal(&package, "Module1", &edited(&project, 2));

    assert_eq!(err.code(), ErrorCode::Refused, "{err}");
    assert!(err.message().contains("package"), "{err}");
}

#[test]
fn a_module_with_its_stream_named_by_mbcs_alone_is_found() {
    let project = Project::new().module(Module::procedural("Module1").unicode_stream_name("Wrong"));
    assert_replaced(&project, "Module1", &edited(&project, 0));
}
