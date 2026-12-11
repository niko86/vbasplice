//! Fingerprint scheme fp1, at the seam of its two pure functions, which take
//! a module's or a project's fields and give their fingerprints, and at the
//! library seam, `VbaProject::fingerprints`, which reads those fields from a
//! VBA project.
//!
//! The pinned values are `tests/support/fp1.rs`'s, computed apart from this
//! crate. Every input is built by the fixture builder; none was saved by
//! Office.

mod support;

use support::fixture::{Module, Project, Reference};
use support::fp1::{
    CLASS1, CLASS1_SOURCE, EMPTY_PROJECT, MODULE1, MODULE1_SOURCE, PROJECT, VBA_GUID, example,
    example_references, shared,
};
use vbasplice::fingerprint::{self, Fingerprints, ModuleFingerprint, ReferenceIdentity, Scheme};
use vbasplice::modules::ModuleType;
use vbasplice::{Opened, open};

#[test]
fn a_module_fingerprint_is_the_pinned_fp1_value() {
    let fingerprint = fingerprint::module(
        Scheme::Fp1,
        "Module1",
        ModuleType::Procedural,
        MODULE1_SOURCE,
    );

    assert_eq!(fingerprint.to_string(), MODULE1);
}

#[test]
fn line_endings_do_not_move_a_module_fingerprint() {
    for source in [
        "Option Explicit\nSub A()\nEnd Sub\n",
        "Option Explicit\rSub A()\rEnd Sub\r",
        "Option Explicit\r\nSub A()\nEnd Sub\r",
    ] {
        let fingerprint =
            fingerprint::module(Scheme::Fp1, "Module1", ModuleType::Procedural, source);

        assert_eq!(fingerprint.to_string(), MODULE1, "{source:?}");
    }
}

#[test]
fn a_nul_in_the_text_is_source() {
    // Trailing NULs are trimmed from the stored bytes, before they are
    // decoded; a NUL the text holds is source like any other character.
    let text = format!("{MODULE1_SOURCE}\0");

    let fingerprint = fingerprint::module(Scheme::Fp1, "Module1", ModuleType::Procedural, &text);

    assert_ne!(fingerprint.to_string(), MODULE1);
}

#[test]
fn source_name_and_type_each_move_a_module_fingerprint() {
    let moved = [
        fingerprint::module(
            Scheme::Fp1,
            "Module1",
            ModuleType::Procedural,
            "Option Explicit\r\n",
        ),
        fingerprint::module(
            Scheme::Fp1,
            "Module2",
            ModuleType::Procedural,
            MODULE1_SOURCE,
        ),
        fingerprint::module(
            Scheme::Fp1,
            "module1",
            ModuleType::Procedural,
            MODULE1_SOURCE,
        ),
        fingerprint::module(Scheme::Fp1, "Module1", ModuleType::Class, MODULE1_SOURCE),
        fingerprint::module(Scheme::Fp1, "Module1", ModuleType::Document, MODULE1_SOURCE),
        fingerprint::module(Scheme::Fp1, "Module1", ModuleType::Designer, MODULE1_SOURCE),
        // A blank line is source, not a line ending.
        fingerprint::module(
            Scheme::Fp1,
            "Module1",
            ModuleType::Procedural,
            "Option Explicit\r\n\r\nSub A()\r\nEnd Sub\r\n",
        ),
    ];

    for fingerprint in moved {
        assert_ne!(fingerprint.to_string(), MODULE1);
    }
    let types = [
        ModuleType::Procedural,
        ModuleType::Class,
        ModuleType::Document,
        ModuleType::Designer,
    ]
    .map(|module_type| fingerprint::module(Scheme::Fp1, "Module1", module_type, MODULE1_SOURCE));
    for (at, fingerprint) in types.iter().enumerate() {
        assert!(!types[..at].contains(fingerprint), "{fingerprint}");
    }
}

/// The worked example's two modules, as the project fingerprint takes them.
fn example_modules() -> [ModuleFingerprint; 2] {
    [
        ("Module1", ModuleType::Procedural, MODULE1_SOURCE),
        ("Class1", ModuleType::Class, CLASS1_SOURCE),
    ]
    .map(|(name, module_type, source)| ModuleFingerprint {
        name: name.to_owned(),
        module_type,
        fingerprint: fingerprint::module(Scheme::Fp1, name, module_type, source),
    })
}

#[test]
fn a_project_fingerprint_is_the_pinned_fp1_value() {
    assert_eq!(example_modules()[1].fingerprint.to_string(), CLASS1);

    let fingerprint = fingerprint::project(
        Scheme::Fp1,
        &example_modules(),
        &[
            ReferenceIdentity::new(Some(VBA_GUID), Some("4.2")),
            ReferenceIdentity::new(None, Some("1a.2")),
        ],
    );

    assert_eq!(fingerprint.to_string(), PROJECT);
}

fn fingerprints(bytes: &[u8]) -> Fingerprints {
    match open(bytes) {
        Ok(Opened::VbaProject(mut project)) => {
            project.fingerprints(Scheme::Fp1).expect("the fingerprints")
        }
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

#[test]
fn trailing_nul_bytes_are_trimmed_before_the_source_is_decoded() {
    // In ISO-2022-JP the NUL is followed by an escape back to ASCII, so the
    // bytes do not end in NUL but the text they decode to does. The NUL is
    // kept, as the specification's order of steps says.
    let project = Project::new()
        .code_page(50220)
        .module(
            Module::procedural("Module1")
                .source_bytes(format!("{MODULE1_SOURCE}\0\x1b(B\0\0").as_bytes()),
        )
        .references(vec![]);

    let fingerprints = fingerprints(&project.build());

    assert_ne!(fingerprints.modules[0].fingerprint.to_string(), MODULE1);
    assert_eq!(
        fingerprints.modules[0].fingerprint,
        fingerprint::module(
            Scheme::Fp1,
            "Module1",
            ModuleType::Procedural,
            &format!("{MODULE1_SOURCE}\0")
        )
    );
}

#[test]
fn a_control_reference_is_taken_by_its_original_libid() {
    let project = example().references(vec![
        Reference::vba(),
        shared(r"*\CC:\Fixture\Projects\Shared.xlam", 26, 2),
        Reference::forms(),
    ]);

    let fingerprints = fingerprints(&project.build());

    assert_eq!(
        fingerprints.project,
        fingerprint::project(
            Scheme::Fp1,
            &example_modules(),
            &[
                ReferenceIdentity::new(Some(VBA_GUID), Some("4.2")),
                ReferenceIdentity::new(None, Some("1a.2")),
                ReferenceIdentity::new(Some("{0D452EE1-E08F-101A-852E-02608C4D0BB4}"), Some("2.0")),
            ],
        )
    );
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
        Ok(Opened::VbaProject(mut project)) => {
            project.fingerprints(Scheme::Fp1).expect_err("a refusal")
        }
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

#[test]
fn a_name_that_holds_u_fffd_as_text_is_not_refused() {
    let project = Project::new().code_page(65001).module(
        Module::procedural("Module1")
            .mbcs_name("Modul\u{FFFD}".as_bytes())
            .without_unicode_name(),
    );

    let fingerprints = fingerprints(&project.build());

    assert_eq!(fingerprints.modules[0].name, "Modul\u{FFFD}");
}

#[test]
fn a_reference_guid_that_is_not_ascii_is_refused() {
    let project = example();
    let dir = project.decompressed_dir();
    let at = dir
        .windows(VBA_GUID.len())
        .position(|window| window == VBA_GUID.as_bytes())
        .expect("the VBA runtime's GUID in dir");
    let mut broken = dir.clone();
    broken[at + 1] = 0xFF;

    let error = refusal(project.with_dir(broken));

    assert_eq!(error.code(), vbasplice::ErrorCode::Refused);
    assert!(
        error.message().contains("reference 1"),
        "{}",
        error.message()
    );
}

#[test]
fn a_reference_libid_whose_path_does_not_decode_still_has_a_fingerprint() {
    let project = example().code_page(65001);
    let dir = project.decompressed_dir();
    let path = br"C:\Fixture\Library\vba.dll";
    let at = dir
        .windows(path.len())
        .position(|window| window == path)
        .expect("the VBA runtime's path in dir");
    let mut broken = dir.clone();
    broken[at + 3] = 0xFF;

    let fingerprints = fingerprints(&project.with_dir(broken).build());

    assert_eq!(fingerprints.project.to_string(), PROJECT);
}

/// The table `docs/fingerprint.md` gives, from Windows code page to the
/// WHATWG encoding a source in it is decoded as.
fn code_page_table(spec: &str) -> Vec<(u16, String)> {
    let start = spec
        .find("| Code page | Encoding |")
        .expect("the code page table");
    spec[start..]
        .lines()
        .skip(2)
        .take_while(|line| line.starts_with('|'))
        .map(|line| {
            let cells: Vec<&str> = line.split('|').map(str::trim).collect();
            (
                cells[1].parse().unwrap(),
                cells[2].trim_matches('`').to_owned(),
            )
        })
        .collect()
}

#[test]
fn the_specifications_code_page_table_is_the_one_sources_are_decoded_through() {
    let spec = std::fs::read_to_string(concat!(env!("CARGO_MANIFEST_DIR"), "/docs/fingerprint.md"))
        .expect("docs/fingerprint.md");
    let decoded: Vec<(u16, String)> = (0..=u16::MAX)
        .filter_map(|code_page| {
            let encoding = codepage::to_encoding_no_replacement(code_page)?;
            let utf16 = encoding == encoding_rs::UTF_16LE || encoding == encoding_rs::UTF_16BE;
            (!utf16).then(|| (code_page, encoding.name().to_owned()))
        })
        .collect();

    assert_eq!(code_page_table(&spec), decoded);
}

#[test]
fn a_project_in_each_code_page_of_the_table_has_fingerprints_and_one_in_no_other_is_refused() {
    let spec = std::fs::read_to_string(concat!(env!("CARGO_MANIFEST_DIR"), "/docs/fingerprint.md"))
        .expect("docs/fingerprint.md");
    let in_code_page = |code_page: u16| {
        Project::new()
            .code_page(code_page)
            .module(Module::procedural("Module1").source(MODULE1_SOURCE))
            .references(vec![])
    };

    for (code_page, _) in code_page_table(&spec) {
        let fingerprints = fingerprints(&in_code_page(code_page).build());

        assert_eq!(
            fingerprints.modules[0].fingerprint.to_string(),
            MODULE1,
            "code page {code_page}"
        );
    }
    // UTF-16, which the codepage crate maps but a VBA project cannot be in,
    // and code pages it does not map.
    for code_page in [1200, 1201, 437, 65000] {
        let error = refusal(in_code_page(code_page));

        assert_eq!(
            error.code(),
            vbasplice::ErrorCode::Refused,
            "code page {code_page}"
        );
    }
}
