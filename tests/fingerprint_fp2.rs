//! Fingerprint scheme fp2: fp1 with a form's `VB_Base` line dropped, at the
//! seam of its two pure functions and at the library seam,
//! `VbaProject::fingerprints`.
//!
//! The pinned values are `tests/support/fp2.rs`'s, computed apart from this
//! crate. Every input is built by the fixture builder; none was saved by
//! Office.

mod support;

use support::fp1::{MODULE1_SOURCE, VBA_GUID};
use support::fp2::{BASE, EMPTY_PROJECT, FORM, MODULE1, NEXT_BASE, PROJECT, example, form_source};
use vbasplice::fingerprint::{self, Fingerprints, ModuleFingerprint, ReferenceIdentity, Scheme};
use vbasplice::modules::ModuleType;
use vbasplice::{Opened, open};

#[test]
fn a_forms_fingerprint_is_the_pinned_fp2_value() {
    let fingerprint = fingerprint::module(
        Scheme::Fp2,
        "UserForm1",
        ModuleType::Designer,
        &form_source(BASE),
    );

    assert_eq!(fingerprint.to_string(), FORM);
}

/// The fp2 fingerprint of a module named `UserForm1`, of whatever type is
/// given, so that two calls differ only in type or source.
fn fp2(module_type: ModuleType, source: &str) -> String {
    fingerprint::module(Scheme::Fp2, "UserForm1", module_type, source).to_string()
}

#[test]
fn a_new_base_does_not_move_a_forms_fp2_fingerprint_as_it_moves_its_fp1() {
    assert_eq!(fp2(ModuleType::Designer, &form_source(NEXT_BASE)), FORM);

    let fp1 = |base| {
        fingerprint::module(
            Scheme::Fp1,
            "UserForm1",
            ModuleType::Designer,
            &form_source(base),
        )
    };
    assert_ne!(fp1(BASE), fp1(NEXT_BASE));
}

#[test]
fn another_attribute_line_or_the_rest_of_the_source_still_moves_a_forms_fp2_fingerprint() {
    let form = form_source(BASE);
    for moved in [
        form.replace("VB_PredeclaredId = True", "VB_PredeclaredId = False"),
        form.replace("Attribute VB_Exposed = False\r\n", ""),
        format!("{form}Private Sub UserForm_Click()\r\nEnd Sub\r\n"),
    ] {
        assert_ne!(fp2(ModuleType::Designer, &moved), FORM, "{moved:?}");
    }
}

#[test]
fn a_new_base_still_moves_the_fp2_fingerprint_of_a_module_that_is_not_a_form() {
    for module_type in [
        ModuleType::Document,
        ModuleType::Procedural,
        ModuleType::Class,
    ] {
        assert_ne!(
            fp2(module_type, &form_source(BASE)),
            fp2(module_type, &form_source(NEXT_BASE)),
            "{module_type:?}"
        );
    }
}

#[test]
fn a_base_line_is_found_in_any_case_and_spacing_and_by_nothing_else() {
    let without = form_source(BASE).replace(&format!("Attribute VB_Base = \"0{BASE}\"\r\n"), "");
    let dropped = |line: &str| {
        fp2(
            ModuleType::Designer,
            &form_source(BASE).replace(&format!("Attribute VB_Base = \"0{BASE}\""), line),
        ) == fp2(ModuleType::Designer, &without)
    };

    for line in [
        "attribute vb_base = \"0\"",
        "ATTRIBUTE VB_BASE=\"0\"",
        "Attribute \t VB_Base\t= \"0\"",
    ] {
        assert!(dropped(line), "{line:?} sets VB_Base");
    }
    for line in [
        "Attribute VB_BaseName = \"0\"",
        " Attribute VB_Base = \"0\"",
        "Attribute VB_Base \"0\"",
        "Attribute\tVB_Base = \"0\"",
        "' Attribute VB_Base = \"0\"",
    ] {
        assert!(!dropped(line), "{line:?} does not set VB_Base");
    }
}

#[test]
fn fp2_tags_every_module_apart_from_fp1_even_where_it_drops_nothing() {
    let fingerprint = fingerprint::module(
        Scheme::Fp2,
        "Module1",
        ModuleType::Procedural,
        MODULE1_SOURCE,
    );

    assert_eq!(fingerprint.to_string(), MODULE1);
    assert_eq!(fingerprint.scheme(), Scheme::Fp2);
}

fn fingerprints(bytes: &[u8], scheme: Scheme) -> Fingerprints {
    match open(bytes) {
        Ok(Opened::VbaProject(mut project)) => {
            project.fingerprints(scheme).expect("the fingerprints")
        }
        other => panic!("expected a VBA project, got {other:?}"),
    }
}

/// The modules' names and printed fingerprints, and the project's.
fn printed(fingerprints: &Fingerprints) -> (Vec<(String, String)>, String) {
    let modules = fingerprints
        .modules
        .iter()
        .map(|module| (module.name.clone(), module.fingerprint.to_string()))
        .collect();
    (modules, fingerprints.project.to_string())
}

#[test]
fn a_project_gives_the_pinned_fp2_values_whatever_its_forms_base() {
    for base in [BASE, NEXT_BASE] {
        let fingerprints = fingerprints(&example(base).build(), Scheme::Fp2);

        assert_eq!(
            printed(&fingerprints),
            (
                vec![
                    ("Module1".to_owned(), MODULE1.to_owned()),
                    ("UserForm1".to_owned(), FORM.to_owned()),
                ],
                PROJECT.to_owned()
            ),
            "{base}"
        );
    }
}

#[test]
fn under_fp1_the_same_project_moves_with_its_forms_base() {
    let fp1 = |base| fingerprints(&example(base).build(), Scheme::Fp1).project;

    assert_ne!(fp1(BASE), fp1(NEXT_BASE));
    assert_eq!(fp1(BASE).scheme(), Scheme::Fp1);
}

#[test]
fn a_project_fingerprint_is_the_pinned_fp2_value() {
    let modules = [
        ("Module1", ModuleType::Procedural, MODULE1_SOURCE.to_owned()),
        ("UserForm1", ModuleType::Designer, form_source(BASE)),
    ]
    .map(|(name, module_type, source)| ModuleFingerprint {
        name: name.to_owned(),
        module_type,
        fingerprint: fingerprint::module(Scheme::Fp2, name, module_type, &source),
    });

    let fingerprint = fingerprint::project(
        Scheme::Fp2,
        &modules,
        &[ReferenceIdentity::new(Some(VBA_GUID), Some("4.2"))],
    );

    assert_eq!(fingerprint.to_string(), PROJECT);
    assert_eq!(
        fingerprint::project(Scheme::Fp2, &[], &[]).to_string(),
        EMPTY_PROJECT
    );
}

#[test]
#[should_panic(expected = "a module was fingerprinted under fp1, and the project is under fp2")]
fn a_project_fingerprint_over_another_schemes_module_fingerprints_is_a_mistake() {
    let module = ModuleFingerprint {
        name: "Module1".to_owned(),
        module_type: ModuleType::Procedural,
        fingerprint: fingerprint::module(
            Scheme::Fp1,
            "Module1",
            ModuleType::Procedural,
            MODULE1_SOURCE,
        ),
    };

    fingerprint::project(Scheme::Fp2, &[module], &[]);
}

#[test]
fn the_specification_gives_the_values_pinned_here() {
    let spec = std::fs::read_to_string(concat!(
        env!("CARGO_MANIFEST_DIR"),
        "/docs/fingerprint-fp2.md"
    ))
    .expect("docs/fingerprint-fp2.md");

    for pinned in [FORM, MODULE1, PROJECT, EMPTY_PROJECT, BASE, NEXT_BASE] {
        assert!(
            spec.contains(pinned),
            "docs/fingerprint-fp2.md does not give {pinned}"
        );
    }
}
