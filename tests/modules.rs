//! Walking `dir` and reading module streams, at the library seam: what
//! `VbaProject::modules` lists, and what `VbaProject::source` reads.
//!
//! Every input is built by the fixture builder; none was saved by Office.

mod support;

use support::fixture::{Module, Package, Project};
use vbasplice::modules::{ModuleType, Modules};
use vbasplice::{ErrorCode, Opened, VbaProject, open};

fn vba_project(bytes: &[u8]) -> VbaProject {
    match open(bytes) {
        Ok(Opened::VbaProject(project)) => project,
        other => panic!("expected a VBA project, got {other:?}"),
    }
}

fn modules(bytes: &[u8]) -> Modules {
    vba_project(bytes).modules().expect("the modules list")
}

/// Each module as (name, Unicode name, stream name, type, has p-code).
fn rows(modules: &Modules) -> Vec<(String, Option<String>, String, ModuleType, bool)> {
    modules
        .iter()
        .map(|m| {
            (
                m.name().to_owned(),
                m.unicode_name().map(str::to_owned),
                m.stream_name().to_owned(),
                m.module_type(),
                m.has_p_code(),
            )
        })
        .collect()
}

fn row(
    name: &str,
    unicode: Option<&str>,
    stream: &str,
    module_type: ModuleType,
    p_code: bool,
) -> (String, Option<String>, String, ModuleType, bool) {
    (
        name.to_owned(),
        unicode.map(str::to_owned),
        stream.to_owned(),
        module_type,
        p_code,
    )
}

#[test]
fn every_module_type_is_listed_in_dir_order() {
    let bytes = Project::new()
        .module(Module::document("ThisWorkbook"))
        .module(Module::procedural("Module1"))
        .module(Module::class("Class1"))
        .module(Module::designer("UserForm1"))
        .build();

    assert_eq!(
        rows(&modules(&bytes)),
        [
            row(
                "ThisWorkbook",
                Some("ThisWorkbook"),
                "ThisWorkbook",
                ModuleType::Document,
                true
            ),
            row(
                "Module1",
                Some("Module1"),
                "Module1",
                ModuleType::Procedural,
                true
            ),
            row("Class1", Some("Class1"), "Class1", ModuleType::Class, true),
            row(
                "UserForm1",
                Some("UserForm1"),
                "UserForm1",
                ModuleType::Designer,
                true
            ),
        ]
    );
}

#[test]
fn a_unicode_name_that_is_not_the_mbcs_name_is_listed_beside_it() {
    let bytes = Project::new()
        .module(Module::procedural("Συνάρτηση").mbcs_name(b"Synartisi"))
        .build();

    assert_eq!(
        rows(&modules(&bytes)),
        [row(
            "Synartisi",
            Some("Συνάρτηση"),
            "Συνάρτηση",
            ModuleType::Procedural,
            true
        )]
    );
}

#[test]
fn a_module_without_modulenameunicode_has_no_unicode_name() {
    let bytes = Project::new()
        .module(Module::procedural("Module1").without_unicode_name())
        .build();

    assert_eq!(
        rows(&modules(&bytes)),
        [row(
            "Module1",
            None,
            "Module1",
            ModuleType::Procedural,
            true
        )]
    );
}

#[test]
fn a_stream_the_unicode_stream_name_misses_is_found_by_its_mbcs_name() {
    // In code page 1251, so that the MBCS name is decoded to find it.
    let bytes = Project::new()
        .code_page(1251)
        .module(
            Module::procedural("Модуль1")
                .mbcs_name(b"\xCC\xEE\xE4\xF3\xEB\xFC1")
                .unicode_stream_name("Missing"),
        )
        .build();

    assert_eq!(
        rows(&modules(&bytes)),
        [row(
            "Модуль1",
            Some("Модуль1"),
            "Модуль1",
            ModuleType::Procedural,
            true
        )]
    );
}

#[test]
fn a_module_whose_stream_neither_name_finds_is_unreadable() {
    let bytes = Project::new()
        .module(
            Module::procedural("Module1")
                .mbcs_name(b"Elsewhere")
                .unicode_stream_name("Missing"),
        )
        .build();

    let err = vba_project(&bytes).modules().unwrap_err();

    assert_eq!(err.code(), ErrorCode::Unreadable);
    assert!(
        err.message().contains("no stream for the module Elsewhere"),
        "{}",
        err.message()
    );
}

#[test]
fn optional_records_are_stepped_over() {
    let bytes = Project::new()
        .without_compat_version()
        .module(Module::procedural("Module1").read_only())
        .module(Module::class("Class1").private())
        .module(Module::procedural("Module2").without_unicode_name())
        .build();

    let names: Vec<String> = modules(&bytes)
        .iter()
        .map(|m| m.name().to_owned())
        .collect();

    assert_eq!(names, ["Module1", "Class1", "Module2"]);
}

#[test]
fn a_purged_project_has_no_p_code() {
    let bytes = Project::new()
        .purged()
        .module(Module::procedural("Module1"))
        .build();

    assert!(!modules(&bytes).iter().next().unwrap().has_p_code());
}

#[test]
fn a_procedural_module_project_does_not_list_is_still_listed() {
    let bytes = Project::new()
        .module(Module::document("ThisWorkbook"))
        .module(Module::procedural("Hidden").hidden())
        .build();

    assert_eq!(
        rows(&modules(&bytes))[1],
        row(
            "Hidden",
            Some("Hidden"),
            "Hidden",
            ModuleType::Procedural,
            true
        )
    );
}

#[test]
fn a_module_that_is_not_procedural_and_project_does_not_list_is_unreadable() {
    let bytes = Project::new()
        .module(Module::class("Hidden").hidden())
        .build();

    let err = vba_project(&bytes).modules().unwrap_err();

    assert_eq!(err.code(), ErrorCode::Unreadable);
    assert!(err.message().contains("Hidden"), "{}", err.message());
}

#[test]
fn a_package_with_no_vba_project_has_no_modules() {
    let bytes = Package::without_vba_project().build();

    assert!(matches!(open(&bytes), Ok(Opened::NoVbaProject)));
    assert!(Modules::none().is_empty());
}

#[test]
fn a_code_page_with_no_encoding_is_refused() {
    // 437, the original PC's, which `encoding_rs` does not carry.
    let bytes = Project::new()
        .code_page(437)
        .module(Module::procedural("Module1"))
        .build();

    let err = vba_project(&bytes).modules().unwrap_err();

    assert_eq!(err.code(), ErrorCode::Refused);
    assert!(err.message().contains("code page 437"), "{}", err.message());
}

/// `dir` as the builder writes it, with `edit` made to it.
fn with_dir(edit: impl FnOnce(&mut Vec<u8>)) -> Vec<u8> {
    let project = Project::new().module(Module::procedural("Module1"));
    let mut dir = project.decompressed_dir();
    edit(&mut dir);
    project.with_dir(dir).build()
}

#[test]
fn a_malformed_dir_is_unreadable() {
    let cases: Vec<(&str, Vec<u8>)> = vec![
        ("cut short", with_dir(|dir| dir.truncate(dir.len() - 3))),
        (
            "without its terminator",
            with_dir(|dir| dir.truncate(dir.len() - 6)),
        ),
        ("empty", with_dir(Vec::clear)),
        (
            "a record that runs past the end",
            with_dir(|dir| {
                let at = dir.len() - 6;
                dir.splice(at..at, [0x2A, 0x00, 0xFF, 0xFF, 0x00, 0x00]);
            }),
        ),
        (
            "PROJECTVERSION's Size taken at its word",
            with_dir(|dir| {
                let at = find(dir, &[0x09, 0x00, 0x04, 0x00, 0x00, 0x00]);
                dir.drain(at + 12..at + 14);
            }),
        ),
        (
            "one module fewer than PROJECTMODULES says",
            with_dir(|dir| {
                let at = find(dir, &[0x0F, 0x00, 0x02, 0x00, 0x00, 0x00]);
                dir[at + 6] = 2;
            }),
        ),
    ];
    for (what, bytes) in cases {
        let err = vba_project(&bytes).modules().expect_err(what);
        assert_eq!(
            err.code(),
            ErrorCode::Unreadable,
            "{what}: {}",
            err.message()
        );
        assert!(
            err.message().contains("dir stream is malformed"),
            "{what}: {}",
            err.message()
        );
    }
}

fn find(haystack: &[u8], needle: &[u8]) -> usize {
    haystack
        .windows(needle.len())
        .position(|window| window == needle)
        .expect("the record is there")
}

/// The source of the module `name`, decompressed and untouched.
fn source_of(bytes: &[u8], name: &str) -> Vec<u8> {
    let mut project = vba_project(bytes);
    let modules = project.modules().unwrap();
    let module = modules.find(name).unwrap();
    project.source(module).unwrap()
}

#[test]
fn every_module_type_reads_its_source_from_past_its_p_code() {
    let long: String = (0..200)
        .map(|n| format!("Public Sub Step{n}()\r\n    Debug.Print {n}\r\nEnd Sub\r\n"))
        .collect();
    let project = Project::new()
        .module(Module::document("ThisWorkbook"))
        .module(Module::procedural("Module1").source("Sub A()\r\nEnd Sub\r\n"))
        .module(Module::class("Class1"))
        .module(Module::designer("UserForm1"))
        .module(Module::procedural("Long").source(&long).p_code(5000));
    let bytes = project.build();

    for (n, name) in ["ThisWorkbook", "Module1", "Class1", "UserForm1", "Long"]
        .into_iter()
        .enumerate()
    {
        assert_eq!(source_of(&bytes, name), project.source_of(n), "{name}");
    }
}

#[test]
fn a_purged_module_reads_its_source_from_its_first_byte() {
    let project = Project::new()
        .purged()
        .module(Module::procedural("Module1").source("Sub A()\r\nEnd Sub\r\n"));

    assert_eq!(
        source_of(&project.build(), "Module1"),
        b"Sub A()\r\nEnd Sub\r\n"
    );
}

#[test]
fn a_source_in_another_code_page_decodes_from_it() {
    let bytes = Project::new()
        .code_page(1251)
        .module(
            Module::procedural("Модуль1")
                .mbcs_name(b"\xCC\xEE\xE4\xF3\xEB\xFC1")
                .source_bytes(b"' \xCF\xF0\xE8\xE2\xE5\xF2\r\n"),
        )
        .build();
    let mut project = vba_project(&bytes);
    let modules = project.modules().unwrap();
    let raw = project.source(modules.find("Модуль1").unwrap()).unwrap();

    let source = modules.decode(&raw);

    assert_eq!(source.text, "' Привет\r\n");
    assert!(!source.replaced);
}

#[test]
fn bytes_that_do_not_decode_become_the_replacement_character() {
    // UTF-8, in which 0xFF is never a byte.
    let bytes = Project::new()
        .code_page(65001)
        .module(Module::procedural("Module1").source_bytes(b"' a\xFFb\r\n"))
        .build();
    let mut project = vba_project(&bytes);
    let modules = project.modules().unwrap();
    let raw = project.source(modules.find("Module1").unwrap()).unwrap();

    let source = modules.decode(&raw);

    assert_eq!(raw, b"' a\xFFb\r\n");
    assert_eq!(source.text, "' a\u{FFFD}b\r\n");
    assert!(source.replaced);
}

#[test]
fn trailing_nuls_are_trimmed_from_the_text_but_not_from_the_bytes() {
    let bytes = Project::new()
        .module(Module::procedural("Module1").source_bytes(b"Sub A()\nEnd Sub\n\0\0\0"))
        .build();
    let mut project = vba_project(&bytes);
    let modules = project.modules().unwrap();
    let raw = project.source(modules.find("Module1").unwrap()).unwrap();

    assert_eq!(raw, b"Sub A()\nEnd Sub\n\0\0\0");
    assert_eq!(modules.decode(&raw).text, "Sub A()\nEnd Sub\n");
}

#[test]
fn a_module_is_found_by_its_unicode_name_whatever_its_case() {
    let bytes = Project::new()
        .module(Module::procedural("Συνάρτηση").mbcs_name(b"Synartisi"))
        .module(Module::procedural("Module1").without_unicode_name())
        .build();
    let modules = modules(&bytes);

    assert_eq!(modules.find("ΣΥΝΆΡΤΗΣΗ").unwrap().name(), "Synartisi");
    assert_eq!(modules.find("module1").unwrap().name(), "Module1");
}

#[test]
fn a_name_no_module_has_is_not_found() {
    let bytes = Project::new()
        .module(Module::procedural("Synartisi").unicode_name("Συνάρτηση"))
        .build();
    let modules = modules(&bytes);

    for name in ["Module9", "Synartisi"] {
        let err = modules.find(name).unwrap_err();
        assert_eq!(err.code(), ErrorCode::NotFound, "{name}");
        assert!(err.message().contains(name), "{}", err.message());
    }
}

#[test]
fn two_modules_whose_names_differ_only_in_case_are_unreadable() {
    let bytes = Project::new()
        .module(Module::procedural("Module1"))
        .module(Module::procedural("Module2").unicode_name("MODULE1"))
        .build();
    let modules = modules(&bytes);

    assert_eq!(
        modules.find("Module2").unwrap_err().code(),
        ErrorCode::NotFound
    );
    let err = modules.find("module1").unwrap_err();
    assert_eq!(err.code(), ErrorCode::Unreadable);
    assert!(err.message().contains("MODULE1"), "{}", err.message());
}
