//! The worked example of `docs/fingerprint-fp2.md`, which the fp2 suites
//! share: its sources, the VBA project they make, and the fp2 values pinned
//! for them.
//!
//! The values were computed apart from this crate, from the byte layout the
//! specification gives, so that the code and the specification are each
//! checked against the other.

#![allow(dead_code, reason = "each suite that includes this uses part of it")]

use super::fixture::{Module, Project, Reference};

/// The `VB_Base` of the form as one save wrote it.
pub const BASE: &str =
    "{11111111-2222-4333-8444-555555555555}{66666666-7777-4888-9999-AAAAAAAAAAAA}";

/// The `VB_Base` of the same form as the next save wrote it: two new GUIDs.
pub const NEXT_BASE: &str =
    "{BBBBBBBB-CCCC-4DDD-8EEE-FFFFFFFFFFFF}{01234567-89AB-4CDE-8F01-23456789ABCD}";

/// The source of the form `UserForm1`, as a save that wrote `base` stored it.
pub fn form_source(base: &str) -> String {
    format!(
        "Attribute VB_Name = \"UserForm1\"\r\n\
         Attribute VB_Base = \"0{base}\"\r\n\
         Attribute VB_GlobalNameSpace = False\r\n\
         Attribute VB_Creatable = False\r\n\
         Attribute VB_PredeclaredId = True\r\n\
         Attribute VB_Exposed = False\r\n"
    )
}

/// `UserForm1`, a designer, whatever its `VB_Base`.
pub const FORM: &str = "fp2:e5f31133fab2f70ffb6fd6fc6e91bab0ce1ee0a716b469f989ddcce0e23e427c";

/// `Module1` of fp1's worked example, procedural, under fp2.
pub const MODULE1: &str = "fp2:dfd8a04efd36028066b688a36457e614c6feb4c4e7dfcfafa9fbf51c83b80e27";

/// The project of `Module1` and `UserForm1`, referencing the VBA runtime 4.2:
/// [`example`], whatever the form's `VB_Base`.
pub const PROJECT: &str = "fp2:fef91610b6d7d9e63e17e464e0f3ec1164c20baf62f35f9e31a07d6ac5abe9b3";

/// A project with no modules and no references.
pub const EMPTY_PROJECT: &str =
    "fp2:cdbc8b0451241afb3f5c0cbec6a8140a6aa4072607648338eac08fb7392fabfb";

/// The worked example as a VBA project, its form saved with `base`.
pub fn example(base: &str) -> Project {
    Project::new()
        .module(Module::procedural("Module1").source(super::fp1::MODULE1_SOURCE))
        .module(Module::designer("UserForm1").source(&form_source(base)))
        .references(vec![Reference::vba()])
}
