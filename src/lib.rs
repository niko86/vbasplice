//! vbasplice: reading the VBA project inside an Office package.
//!
//! See the issues for what the crate is to cover. What is here is the
//! contract every command speaks, copied from xlsplice's as a convention
//! rather than shared as a crate; the [MS-OVBA] decompressor that every
//! compressed stream of a VBA project is read through ([`compression`]);
//! [`open()`], which takes the bytes of a package or a VBA project to an
//! opened VBA project, or to a package's having none; [`modules`], which
//! lists an opened project's modules and reads their sources; [`info`],
//! which reports on an opened project as a whole; and [`fingerprint`], which
//! hashes its modules and the project under scheme fp1 or fp2. [`language`]
//! reads a source as VBA and gives the findings of its rules, knowing only
//! text, and [`lint`] puts a project's modules through it; [`rewrite`]
//! puts one module's source through its rewrite, told what the project's
//! other modules declare. [`replace()`]
//! is the one write: new source in one module of a VBA project, given on its
//! own or in an `.xlsm` or `.xlsb` package.
//!
//! A verb comes back with an [`Answer`], one result in two shapes, or an
//! [`Error`], whose stable code maps to a frozen exit code. [`render()`] turns
//! either into the bytes of the two streams and the code to exit with: under
//! `--json`, the one JSON envelope; without it, rows under column headers.
//! So the whole contract can be observed without a process.
//!
//! The library touches no filesystem: it works on the `&[u8]` it is handed,
//! and the `vbasplice` binary is what reads files.
//!
//! See `GLOSSARY.md` for the vocabulary and `docs/adr/` for the decisions.

pub mod answer;
pub mod code_page;
pub mod compression;
pub mod crash;
mod dir;
pub mod envelope;
pub mod error;
pub mod fingerprint;
pub mod help;
pub mod info;
pub mod language;
pub mod lint;
pub mod modules;
pub mod open;
mod package;
mod rebuild;
pub mod render;
pub mod replace;
pub mod rewrite;
pub mod text;

pub use answer::Answer;
pub use envelope::{JsonStyle, SCHEMA_VERSION};
pub use error::{EXIT_SUCCESS, Error, ErrorCode, Result};
pub use open::{Opened, VbaProject, open};
pub use render::{OutputMode, Rendered, TextStyle, render};
pub use replace::{Dropped, Replaced, replace, replace_text};
