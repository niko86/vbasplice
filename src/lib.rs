//! vbasplice: reading the VBA project inside an Office package.
//!
//! Little about VBA is built yet; see the issues for what the crate is to
//! cover. What is here is the contract every command will speak, copied from
//! xlsplice's as a convention rather than shared as a crate, and the
//! [MS-OVBA] decompressor that every compressed stream of a VBA project is
//! read through ([`compression`]).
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
pub mod compression;
pub mod crash;
pub mod envelope;
pub mod error;
pub mod help;
pub mod render;

pub use answer::Answer;
pub use envelope::{JsonStyle, SCHEMA_VERSION};
pub use error::{EXIT_SUCCESS, Error, ErrorCode, Result};
pub use render::{OutputMode, Rendered, TextStyle, render};
