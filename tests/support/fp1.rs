//! The worked example of `docs/fingerprint.md`, which the fingerprint suites
//! share: its sources, the VBA project they make, and the fp1 values pinned
//! for them.
//!
//! The values were computed apart from this crate, from the byte layout the
//! specification gives, so that the code and the specification are each
//! checked against the other.

#![allow(dead_code, reason = "each suite that includes this uses part of it")]

use super::fixture::{Module, Project, Reference};

pub const MODULE1_SOURCE: &str = "Option Explicit\r\nSub A()\r\nEnd Sub\r\n";
/// `Module1`, procedural, whose source is [`MODULE1_SOURCE`].
pub const MODULE1: &str = "fp1:c1c868f4ccb8165b5fcedad2fa2e8803098dd884b8bbc326ad0f24a160002da2";

pub const CLASS1_SOURCE: &str = "Attribute VB_PredeclaredId = True\r\n";
/// `Class1`, a class, whose source is [`CLASS1_SOURCE`].
pub const CLASS1: &str = "fp1:11ecf58c89b8ec2571c0018550486513b014a72f2bb4c1f2e9b73d21efba4dca";

/// The GUID of the VBA runtime, as [`Reference::vba`] gives it.
pub const VBA_GUID: &str = "{000204EF-0000-0000-C000-000000000046}";

/// The project of the two modules, referencing the VBA runtime 4.2 and a VBA
/// project 26.2, which has no GUID: [`example`].
pub const PROJECT: &str = "fp1:72eff9452e03e62dd458b42c7cd9fea95d22ec847ea772d59b7883ba9efb7b78";

/// A project with no modules and no references.
pub const EMPTY_PROJECT: &str =
    "fp1:7a2fd6672c410e2bfceb5b8d68284323061ac78d77d99796ea7d261da1b284a1";

/// The worked example as a VBA project.
pub fn example() -> Project {
    Project::new()
        .module(Module::procedural("Module1").source(MODULE1_SOURCE))
        .module(Module::class("Class1").source(CLASS1_SOURCE))
        .references(example_references())
}

/// The worked example's references.
pub fn example_references() -> Vec<Reference> {
    vec![
        Reference::vba(),
        shared(r"*\CC:\Fixture\Projects\Shared.xlam", 26, 2),
    ]
}

/// A reference to another VBA project, which has no GUID.
pub fn shared(absolute: &str, major: u32, minor: u16) -> Reference {
    Reference::project("Shared", absolute, r"*\CShared.xlam", major, minor)
}
