//! Fingerprint scheme fp1, at the seam of its two pure functions, which take
//! a module's or a project's fields and give their fingerprints, and at the
//! library seam, `VbaProject::fingerprints`, which reads those fields from a
//! VBA project.
//!
//! The pinned values were computed apart from this crate, from the byte
//! layout in `docs/fingerprint.md`, so that the code and the specification
//! are each checked against the other. Every input is built by the fixture
//! builder; none was saved by Office.

mod support;

use support::fixture::{Module, Project, Reference};
use vbasplice::fingerprint::{self, Fingerprints};
use vbasplice::modules::ModuleType;
use vbasplice::{Opened, open};

/// The worked example of `docs/fingerprint.md`.
const MODULE1_SOURCE: &str = "Option Explicit\r\nSub A()\r\nEnd Sub\r\n";
const MODULE1: &str = "fp1:c1c868f4ccb8165b5fcedad2fa2e8803098dd884b8bbc326ad0f24a160002da2";

#[test]
fn a_module_fingerprint_is_the_pinned_fp1_value() {
    let fingerprint = fingerprint::module("Module1", ModuleType::Procedural, MODULE1_SOURCE);

    assert_eq!(fingerprint.to_string(), MODULE1);
}

#[test]
fn line_endings_do_not_move_a_module_fingerprint() {
    for source in [
        "Option Explicit\nSub A()\nEnd Sub\n",
        "Option Explicit\rSub A()\rEnd Sub\r",
        "Option Explicit\r\nSub A()\nEnd Sub\r",
    ] {
        let fingerprint = fingerprint::module("Module1", ModuleType::Procedural, source);

        assert_eq!(fingerprint.to_string(), MODULE1, "{source:?}");
    }
}

#[test]
fn trailing_nuls_do_not_move_a_module_fingerprint() {
    let padded = format!("{MODULE1_SOURCE}\0\0\0");

    let fingerprint = fingerprint::module("Module1", ModuleType::Procedural, &padded);

    assert_eq!(fingerprint.to_string(), MODULE1);
}

#[test]
fn source_name_and_type_each_move_a_module_fingerprint() {
    let moved = [
        fingerprint::module("Module1", ModuleType::Procedural, "Option Explicit\r\n"),
        fingerprint::module("Module2", ModuleType::Procedural, MODULE1_SOURCE),
        fingerprint::module("module1", ModuleType::Procedural, MODULE1_SOURCE),
        fingerprint::module("Module1", ModuleType::Class, MODULE1_SOURCE),
        // A blank line is source, not a line ending.
        fingerprint::module(
            "Module1",
            ModuleType::Procedural,
            "Option Explicit\r\n\r\nSub A()\r\nEnd Sub\r\n",
        ),
    ];

    for fingerprint in moved {
        assert_ne!(fingerprint.to_string(), MODULE1);
    }
}

const CLASS1_SOURCE: &str = "Attribute VB_PredeclaredId = True\r\n";
const CLASS1: &str = "fp1:11ecf58c89b8ec2571c0018550486513b014a72f2bb4c1f2e9b73d21efba4dca";
const VBA_GUID: &str = "{000204EF-0000-0000-C000-000000000046}";
/// The project of `docs/fingerprint.md`'s worked example: `Module1` and
/// `Class1`, referencing the VBA runtime 4.2 and a VBA project 1a.2, which
/// has no GUID.
const PROJECT: &str = "fp1:72eff9452e03e62dd458b42c7cd9fea95d22ec847ea772d59b7883ba9efb7b78";

fn module1() -> fingerprint::Fingerprint {
    fingerprint::module("Module1", ModuleType::Procedural, MODULE1_SOURCE)
}

fn class1() -> fingerprint::Fingerprint {
    fingerprint::module("Class1", ModuleType::Class, CLASS1_SOURCE)
}

#[test]
fn a_project_fingerprint_is_the_pinned_fp1_value() {
    assert_eq!(class1().to_string(), CLASS1);

    let fingerprint = fingerprint::project(
        &[("Module1", module1()), ("Class1", class1())],
        &[(Some(VBA_GUID), Some("4.2")), (None, Some("1a.2"))],
    );

    assert_eq!(fingerprint.to_string(), PROJECT);
}

/// The worked example as a VBA project.
fn example() -> Project {
    Project::new()
        .module(Module::procedural("Module1").source(MODULE1_SOURCE))
        .module(Module::class("Class1").source(CLASS1_SOURCE))
        .references(vec![
            Reference::vba(),
            shared(r"*\CC:\Fixture\Projects\Shared.xlam", 26, 2),
        ])
}

/// A reference to another VBA project, which has no GUID.
fn shared(absolute: &str, major: u32, minor: u16) -> Reference {
    Reference::project("Shared", absolute, r"*\CShared.xlam", major, minor)
}

fn fingerprints(bytes: &[u8]) -> Fingerprints {
    match open(bytes) {
        Ok(Opened::VbaProject(mut project)) => project.fingerprints().expect("the fingerprints"),
        other => panic!("expected a VBA project, got {other:?}"),
    }
}

/// The modules' names, types and fingerprints, and the project's.
fn printed(fingerprints: &Fingerprints) -> (Vec<(String, ModuleType, String)>, String) {
    let modules = fingerprints
        .modules
        .iter()
        .map(|module| {
            (
                module.name.clone(),
                module.module_type,
                module.fingerprint.to_string(),
            )
        })
        .collect();
    (modules, fingerprints.project.to_string())
}

#[test]
fn a_project_gives_the_pinned_fp1_values_one_per_module_in_order_of_name() {
    let fingerprints = fingerprints(&example().build());

    assert_eq!(
        printed(&fingerprints),
        (
            vec![
                ("Class1".to_owned(), ModuleType::Class, CLASS1.to_owned()),
                (
                    "Module1".to_owned(),
                    ModuleType::Procedural,
                    MODULE1.to_owned()
                ),
            ],
            PROJECT.to_owned()
        )
    );
}

#[test]
fn module_order_reference_order_and_reference_paths_do_not_move_the_project_fingerprint() {
    let reordered = Project::new()
        .module(Module::class("Class1").source(CLASS1_SOURCE))
        .module(Module::procedural("Module1").source(MODULE1_SOURCE))
        .references(vec![
            shared(r"*\CD:\Elsewhere\Shared.xlam", 26, 2),
            Reference::registered(
                "VBA",
                r"*\G{000204ef-0000-0000-c000-000000000046}#4.2#9#D:\Elsewhere\vba.dll#Another description",
            ),
        ]);

    assert_eq!(
        fingerprints(&reordered.build()).project.to_string(),
        PROJECT
    );
}

#[test]
fn line_endings_and_padding_as_stored_do_not_move_a_fingerprint() {
    for stored in [
        "Option Explicit\nSub A()\nEnd Sub\n",
        "Option Explicit\r\nSub A()\r\nEnd Sub\r\n\0\0",
    ] {
        let project = Project::new()
            .module(Module::procedural("Module1").source_bytes(stored.as_bytes()))
            .module(Module::class("Class1").source(CLASS1_SOURCE))
            .references(example_references());

        let fingerprints = fingerprints(&project.build());

        assert_eq!(
            fingerprints.modules[1].fingerprint.to_string(),
            MODULE1,
            "{stored:?}"
        );
        assert_eq!(fingerprints.project.to_string(), PROJECT, "{stored:?}");
    }
}

fn example_references() -> Vec<Reference> {
    vec![
        Reference::vba(),
        shared(r"*\CC:\Fixture\Projects\Shared.xlam", 26, 2),
    ]
}

#[test]
fn a_modules_source_name_or_type_and_a_references_version_each_move_the_project_fingerprint() {
    let moved = [
        Project::new()
            .module(Module::procedural("Module1").source("Option Explicit\r\n"))
            .module(Module::class("Class1").source(CLASS1_SOURCE)),
        Project::new()
            .module(Module::procedural("Module2").source(MODULE1_SOURCE))
            .module(Module::class("Class1").source(CLASS1_SOURCE)),
        Project::new()
            .module(Module::class("Module1").source(MODULE1_SOURCE))
            .module(Module::class("Class1").source(CLASS1_SOURCE)),
        // The attribute that makes a class's default instance.
        Project::new()
            .module(Module::procedural("Module1").source(MODULE1_SOURCE))
            .module(Module::class("Class1").source("Attribute VB_PredeclaredId = False\r\n")),
        Project::new().module(Module::procedural("Module1").source(MODULE1_SOURCE)),
    ]
    .map(|project| project.references(example_references()));
    let versions = [
        example().references(vec![Reference::vba(), shared(r"*\CC:\Fixture\Projects\Shared.xlam", 26, 3)]),
        example().references(vec![
            Reference::registered(
                "VBA",
                r"*\G{000204EF-0000-0000-C000-000000000046}#4.1#9#C:\Fixture\Library\vba.dll#Fixture runtime library",
            ),
            shared(r"*\CC:\Fixture\Projects\Shared.xlam", 26, 2),
        ]),
        example().references(vec![Reference::vba()]),
    ];

    for project in moved.into_iter().chain(versions) {
        assert_ne!(
            fingerprints(&project.build()).project.to_string(),
            PROJECT,
            "{project:?}"
        );
    }
}

/// What `docs/fingerprint.md` gives for a project with no modules and no
/// references.
const EMPTY_PROJECT: &str = "fp1:7a2fd6672c410e2bfceb5b8d68284323061ac78d77d99796ea7d261da1b284a1";

#[test]
fn the_specification_gives_the_values_pinned_here() {
    let spec = std::fs::read_to_string(concat!(env!("CARGO_MANIFEST_DIR"), "/docs/fingerprint.md"))
        .expect("docs/fingerprint.md");

    for pinned in [MODULE1, CLASS1, PROJECT, EMPTY_PROJECT] {
        assert!(
            spec.contains(pinned),
            "docs/fingerprint.md does not give {pinned}"
        );
    }
}

#[test]
fn a_project_with_no_modules_still_has_a_project_fingerprint() {
    let fingerprints = fingerprints(&Project::new().references(vec![]).build());

    assert!(fingerprints.modules.is_empty());
    assert_eq!(fingerprints.project.to_string(), EMPTY_PROJECT);
}

fn refusal(project: Project) -> vbasplice::Error {
    match open(&project.build()) {
        Ok(Opened::VbaProject(mut project)) => project.fingerprints().expect_err("a refusal"),
        other => panic!("expected a VBA project, got {other:?}"),
    }
}

#[test]
fn a_source_that_does_not_decode_is_refused() {
    let error = refusal(
        Project::new()
            .code_page(65001)
            .module(Module::procedural("Module1").source_bytes(b"' a\xFFb\r\n")),
    );

    assert_eq!(error.code(), vbasplice::ErrorCode::Refused);
    assert!(error.message().contains("Module1"), "{}", error.message());
}

#[test]
fn a_name_with_no_unicode_copy_that_does_not_decode_is_refused() {
    let error = refusal(
        Project::new().code_page(65001).module(
            Module::procedural("Module1")
                .mbcs_name(b"Module\xFF")
                .without_unicode_name(),
        ),
    );

    assert_eq!(error.code(), vbasplice::ErrorCode::Refused);
    assert!(error.message().contains("name"), "{}", error.message());
}
