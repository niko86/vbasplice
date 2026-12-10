//! What `VbaProject::info` reports on a VBA project as a whole, at the
//! library seam.
//!
//! Every input is built by the fixture builder; none was saved by Office.

mod support;

use support::fixture::{Module, Package, Project, Reference, Signature, VBA_VERSION};
use vbasplice::info::{self, Info};
use vbasplice::open::Signatures;
use vbasplice::{Opened, VbaProject, open};

fn vba_project(bytes: &[u8]) -> VbaProject {
    match open(bytes) {
        Ok(Opened::VbaProject(project)) => project,
        other => panic!("expected a VBA project, got {other:?}"),
    }
}

fn info(bytes: &[u8]) -> Info {
    vba_project(bytes).info().expect("the project's info")
}

fn plain() -> Project {
    Project::new()
        .module(Module::document("ThisWorkbook"))
        .module(Module::document("Sheet1"))
        .module(Module::procedural("Module1"))
        .module(Module::class("Class1"))
}

#[test]
fn a_plain_project_gives_its_name_code_page_and_module_count() {
    let info = info(&plain().name("Ledger").build());

    assert_eq!(info.name, "Ledger");
    assert_eq!(info.code_page, 1252);
    assert_eq!(info.module_count, 4);
}

#[test]
fn a_project_that_is_not_purged_gives_its_vba_project_version_srp_streams_and_p_code() {
    let info = info(&plain().srp_streams(&[40, 5000, 12]).build());

    assert_eq!(info.vba_project_version, VBA_VERSION);
    assert_eq!(info.srp_stream_count, 3);
    assert!(info.p_code);
}

#[test]
fn a_purged_project_has_version_ffff_no_srp_streams_and_no_p_code() {
    let info = info(&plain().purged().build());

    assert_eq!(info.vba_project_version, 0xFFFF);
    assert_eq!(info.srp_stream_count, 0);
    assert!(!info.p_code);
}

#[test]
fn a_project_with_no_password_is_neither_locked_nor_passworded_though_its_protection_lines_are_there()
 {
    let info = info(&plain().build());

    assert!(!info.locked);
    assert!(!info.password);
}

#[test]
fn a_project_with_a_password_that_the_editor_still_shows_is_not_locked() {
    let info = info(&plain().password().build());

    assert!(!info.locked);
    assert!(info.password);
}

#[test]
fn a_project_locked_for_viewing_is_locked_and_has_a_password() {
    let info = info(&plain().locked().build());

    assert!(info.locked);
    assert!(info.password);
}

#[test]
fn a_vba_project_given_on_its_own_says_nothing_of_signatures() {
    assert_eq!(info(&plain().build()).signatures, None);
}

#[test]
fn an_unsigned_package_has_no_signature_parts() {
    let info = info(&Package::new(plain().build()).build());

    assert_eq!(
        info.signatures,
        Some(Signatures {
            original: false,
            agile: false,
            v3: false
        })
    );
}

#[test]
fn a_signed_package_says_which_signature_parts_its_vba_project_reaches() {
    let signed = Package::new(plain().build()).signed();
    let every = signed
        .clone()
        .signed_with(Signature::Agile)
        .signed_with(Signature::V3)
        .vba_project_at("xl/macros/project.bin");

    assert_eq!(
        info(&signed.build()).signatures,
        Some(Signatures {
            original: true,
            agile: false,
            v3: false
        })
    );
    assert_eq!(
        info(&every.build()).signatures,
        Some(Signatures {
            original: true,
            agile: true,
            v3: true
        })
    );
}

/// A reference as (name, GUID, version, path).
type ReferenceRow<'a> = (&'a str, Option<&'a str>, Option<&'a str>, Option<&'a str>);

fn references(info: &Info) -> Vec<ReferenceRow<'_>> {
    info.references
        .iter()
        .map(|r| {
            (
                r.name.as_str(),
                r.guid.as_deref(),
                r.version.as_deref(),
                r.path.as_deref(),
            )
        })
        .collect()
}

#[test]
fn references_are_given_by_guid_and_version_in_dir_order_with_their_paths() {
    let project = plain()
        .reference(Reference::forms())
        .reference(Reference::project(
            "Shared",
            r"*\CC:\Fixture\Projects\Shared.xlam",
            r"*\CShared.xlam",
            26,
            2,
        ));

    let info = info(&project.build());

    assert_eq!(
        references(&info),
        [
            (
                "VBA",
                Some("{000204EF-0000-0000-C000-000000000046}"),
                Some("4.2"),
                Some(r"C:\Fixture\Library\vba.dll")
            ),
            (
                "Excel",
                Some("{00020813-0000-0000-C000-000000000046}"),
                Some("1.9"),
                Some(r"C:\Fixture\Library\host.exe")
            ),
            (
                "stdole",
                Some("{00020430-0000-0000-C000-000000000046}"),
                Some("2.0"),
                Some(r"C:\Fixture\Library\stdole.tlb")
            ),
            (
                "Office",
                Some("{2DF8D04C-5BFA-101B-BDE5-00AA0044DE52}"),
                Some("2.8"),
                Some(r"C:\Fixture\Library\office.dll")
            ),
            (
                "MSForms",
                Some("{0D452EE1-E08F-101A-852E-02608C4D0BB4}"),
                Some("2.0"),
                Some(r"C:\Fixture\Library\forms.dll")
            ),
            (
                "Shared",
                None,
                // A libid writes versions in hexadecimal digits, and Office in
                // lower case; a project's is written the same way.
                Some("1a.2"),
                Some(r"C:\Fixture\Projects\Shared.xlam")
            ),
        ]
    );
}

#[test]
fn a_project_with_no_references_lists_none() {
    let info = info(&plain().references(Vec::new()).build());

    assert_eq!(info.references, Vec::<info::Reference>::new());
}
