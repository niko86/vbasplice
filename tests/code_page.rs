//! A VBA project that records its code page as 0, at the library seam.
//!
//! 0 is `CP_ACP`, "the ANSI code page of the machine that saved it", which
//! says nothing a reader on another machine can use. Such a project is read
//! in the code page of its locale (`PROJECTLCID`), checked against the names
//! it stores twice, once in the code page and once in UTF-16, and the
//! assumption is reported.
//!
//! Every input is built by the fixture builder; none was saved by Office.

mod support;

use support::fixture::{Module, Project};
use vbasplice::code_page::{AssumedCodePage, Evidence};
use vbasplice::modules::Modules;
use vbasplice::{Opened, VbaProject, open};

fn vba_project(bytes: &[u8]) -> VbaProject {
    match open(bytes) {
        Ok(Opened::VbaProject(project)) => project,
        other => panic!("expected a VBA project, got {other:?}"),
    }
}

/// The modules, and the source of the first, as text.
fn read(bytes: &[u8]) -> (Modules, String) {
    let mut project = vba_project(bytes);
    let modules = project.modules().expect("the modules list");
    let first = modules.iter().next().expect("a module").clone();
    let source = modules.decode(&project.source(&first).unwrap()).text;
    (modules, source)
}

#[test]
fn a_project_with_code_page_0_and_ascii_names_is_read_in_its_locales_code_page_unconfirmed() {
    let bytes = Project::new()
        .code_page(0)
        .lcid(0x0409)
        .module(Module::procedural("Module1").source_bytes(b"' caf\xE9\r\n"))
        .build();

    let (modules, source) = read(&bytes);

    assert_eq!(source, "' café\r\n");
    assert_eq!(
        modules.assumed_code_page(),
        Some(AssumedCodePage {
            code_page: 1252,
            lcid: 0x0409,
            evidence: Evidence::Unconfirmed
        })
    );
}

#[test]
fn a_project_with_code_page_0_and_a_cyrillic_locale_is_read_in_1251_confirmed_by_its_names() {
    let bytes = Project::new()
        .code_page(0)
        .lcid(0x0419)
        .module(
            Module::procedural("Модуль1")
                .mbcs_name(b"\xCC\xEE\xE4\xF3\xEB\xFC1")
                .source_bytes(b"' \xCF\xF0\xE8\xE2\xE5\xF2\r\n"),
        )
        .build();

    let (modules, source) = read(&bytes);

    assert_eq!(source, "' Привет\r\n");
    assert_eq!(modules.iter().next().unwrap().name(), "Модуль1");
    assert_eq!(
        modules.assumed_code_page(),
        Some(AssumedCodePage {
            code_page: 1251,
            lcid: 0x0419,
            evidence: Evidence::Names
        })
    );
}

#[test]
fn names_that_the_locales_code_page_does_not_fit_choose_the_code_page_that_does() {
    // Greek names, saved under an English locale.
    let bytes = Project::new()
        .code_page(0)
        .lcid(0x0409)
        .module(
            Module::procedural("Συνάρτηση")
                .mbcs_name(b"\xD3\xF5\xED\xDC\xF1\xF4\xE7\xF3\xE7")
                .source_bytes(b"' \xE3\xE5\xE9\xDC\r\n"),
        )
        .build();

    let (modules, source) = read(&bytes);

    assert_eq!(source, "' γειά\r\n");
    assert_eq!(
        modules.assumed_code_page(),
        Some(AssumedCodePage {
            code_page: 1253,
            lcid: 0x0409,
            evidence: Evidence::Names
        })
    );
}

#[test]
fn names_that_fit_no_code_page_leave_the_locales_code_page_contradicted() {
    let bytes = Project::new()
        .code_page(0)
        .lcid(0x0419)
        .module(
            Module::procedural("Module1")
                .mbcs_name(b"Modul\xE91")
                .unicode_name("Nothing like it"),
        )
        .build();

    let modules = vba_project(&bytes).modules().unwrap();

    assert_eq!(
        modules.assumed_code_page(),
        Some(AssumedCodePage {
            code_page: 1251,
            lcid: 0x0419,
            evidence: Evidence::Contradicted
        })
    );
}

#[test]
fn a_traditional_chinese_locale_reads_code_page_0_as_950() {
    let bytes = Project::new()
        .code_page(0)
        .lcid(0x0404)
        .module(Module::procedural("Module1"))
        .build();

    let assumed = vba_project(&bytes).modules().unwrap().assumed_code_page();

    assert_eq!(
        assumed.map(|a| (a.code_page, a.evidence)),
        Some((950, Evidence::Unconfirmed))
    );
}

#[test]
fn a_project_that_records_its_code_page_is_read_in_it_with_nothing_assumed() {
    let bytes = Project::new()
        .code_page(1251)
        .lcid(0x0409)
        .module(Module::procedural("Module1"))
        .build();

    assert_eq!(
        vba_project(&bytes).modules().unwrap().assumed_code_page(),
        None
    );
}
