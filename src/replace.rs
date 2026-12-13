//! Replace: new source in one module of a VBA project, that module's p-code
//! and the project cache dropped, and nothing else changed (`GLOSSARY.md`).
//!
//! The write is the one the survey's purge proved on Excel for Mac (#36,
//! #47, #53):
//!
//! - the target's module stream becomes its new source, compressed, alone;
//! - its `MODULEOFFSET` becomes 0, in a `dir` decompressed, patched and
//!   recompressed whole;
//! - `_VBA_PROJECT` becomes its 7-byte header with version 0xFFFF;
//! - every `__SRP_*` stream is removed.
//!
//! The other modules keep their p-code. The compound file is edited in place
//! under the strict open the readers use, and never re-serialised
//! (ADR-0003), so every stream not named above is byte-identical. A stream
//! the write would leave as it is, such as the `dir` of a module with no
//! p-code to drop, is not written at all.
//!
//! Guards run before anything is compressed, and the raw-chunk guard runs
//! last, on what the compressor gave back: Excel for Mac does not load a
//! raw chunk (#47), so a write that would hold one is refused. The
//! compressor itself is not changed to avoid one.
//!
//! In a package, the VBA project part is written the same way, and is the
//! only zip entry rewritten: every other is copied as stored
//! ([`crate::rebuild`]). A signed package, and a package that is not a
//! workbook, are refused first ([`crate::package::check_writable`]).
//!
//! The library works on bytes. The binary reads the file and the source, and
//! puts the bytes that come back where they go.

use crate::compression::compress;
use crate::dir;
use crate::error::{Error, Result};
use crate::info::is_srp;
use crate::modules::{Module, ModuleType, Modules};
use crate::open::{Opened, open};
use crate::text::encode;
use crate::{package, rebuild};

/// `_VBA_PROJECT` with no project cache: its header, `Reserved1` 0x61CC and
/// version 0xFFFF, then `Reserved2` and `Reserved3` ([MS-OVBA] 2.3.4.1).
const HEADER_ONLY: [u8; 7] = [0xCC, 0x61, 0xFF, 0xFF, 0x00, 0x00, 0x00];

/// A chunk header's CompressedChunkFlag ([MS-OVBA] 2.4.1.1.5): clear for a
/// raw chunk.
const COMPRESSED_FLAG: u16 = 0x8000;

/// A chunk header's CompressedChunkSize, less three.
const SIZE_MASK: u16 = 0x0FFF;

/// What a replace did.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Replaced {
    /// The VBA project's new bytes, or `None` when nothing changed and
    /// nothing is to be written.
    pub bytes: Option<Vec<u8>>,
    /// Whether the new source differs from the stored one. When it does not,
    /// nothing is dropped either, p-code included.
    pub changed: bool,
    /// The module written, by the name it is asked for by: its Unicode name,
    /// or its name where it has none.
    pub module: String,
    /// What the write dropped.
    pub dropped: Dropped,
}

/// What a replace dropped, each `true` where there was any to drop.
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
pub struct Dropped {
    /// The target module's p-code.
    pub p_code: bool,
    /// The project cache: `_VBA_PROJECT` past its header, and the `__SRP_*`
    /// streams.
    pub project_cache: bool,
}

/// Replace the source of the module named `name` in `bytes`, an `.xlsm` or
/// `.xlsb` package or a VBA project given on its own, with `source`, taken as
/// the bytes to store: in the project's code page, with its line endings as
/// given. What comes back is the same kind of file as went in.
///
/// The module is matched as `get` matches it, by its Unicode name without
/// regard to case. A source equal to the stored one, byte for byte, changes
/// nothing: no bytes come back.
///
/// # Errors
///
/// [`NotFound`](crate::ErrorCode::NotFound) for a module the project does not
/// have, or a package with no VBA project. [`Refused`](crate::ErrorCode::Refused)
/// for a package whose VBA project is signed; a Word or PowerPoint package, or
/// any other that is not a workbook, which writes are not yet proved on; a
/// form's module; a source with no `Attribute VB_Name` line,
/// or one naming another module; and a source or `dir` the compressor would
/// store with a raw chunk. Whatever stops the project opening for a reader
/// stops it here too.
pub fn replace(bytes: &[u8], name: &str, source: &[u8]) -> Result<Replaced> {
    splice(bytes, name, New::Bytes(source))
}

/// Replace the source of the module named `name` in `bytes`, as
/// [`replace`] does, with `source` given as text: encoded into the project's
/// code page with the tables `get` decodes with, so that what `get` printed,
/// edited, is put back. Its line endings are stored as given.
///
/// A byte-order mark (U+FEFF) at the very start of `source` is dropped before
/// it is encoded, and before it is compared with the stored source: an editor
/// may save one, `get` never prints one, and VBA source cannot begin with
/// one, so dropping it cannot change what the caller meant. Only that one is
/// dropped; a U+FEFF anywhere else is a character like any other.
///
/// # Errors
///
/// Those of [`replace`], and [`Refused`](crate::ErrorCode::Refused) for a
/// character the code page cannot hold, and for any character beyond ASCII
/// in a project that records code page 0 ([`text`](crate::text)).
pub fn replace_text(bytes: &[u8], name: &str, source: &str) -> Result<Replaced> {
    let source = source.strip_prefix('\u{FEFF}').unwrap_or(source);
    splice(bytes, name, New::Text(source))
}

/// A new source, as the caller gave it.
enum New<'a> {
    /// Bytes to store as they are, in the project's code page.
    Bytes(&'a [u8]),
    /// Text, to encode into the project's code page.
    Text(&'a str),
}

/// What [`replace`] and [`replace_text`] share: the project is opened once,
/// and a source given as text is encoded once the code page is known, before
/// the guards and the comparison that read the bytes to be stored.
fn splice(bytes: &[u8], name: &str, new: New) -> Result<Replaced> {
    let mut project = match open(bytes)? {
        Opened::VbaProject(project) => project,
        Opened::NoVbaProject => {
            return Err(Error::not_found(
                "the package has no VBA project, so it has no module to write; give \
                 vbasplice the copy that holds the VBA project, such as the .xlsm rather \
                 than the .xlsx",
            ));
        }
    };
    let part = project.part().map(str::to_owned);
    if let Some(part) = &part {
        package::check_writable(bytes, part)?;
    }
    let modules = project.modules()?;
    let target = modules.find(name)?;
    let index = modules
        .iter()
        .position(|module| std::ptr::eq(module, target))
        .expect("find gives back one of the modules");
    if target.module_type() == ModuleType::Designer {
        return Err(Error::refused(format!(
            "the module {} belongs to a form, and a form's module is not written, \
             because the form's own storage would no longer agree with it; change it \
             in the editor",
            target.display_name()
        )));
    }
    let encoded;
    let source = match new {
        New::Bytes(source) => source,
        New::Text(text) => {
            encoded = encode(text, modules.encoding(), modules.assumed_code_page())?;
            &encoded
        }
    };
    check_vb_name(source, target, &modules)?;

    let module = target.display_name().to_owned();
    let stored = project.source(target)?;
    if source == stored || source == trimmed(&stored) {
        return Ok(Replaced {
            bytes: None,
            changed: false,
            module,
            dropped: Dropped::default(),
        });
    }

    let compressed = compress(source);
    refuse_raw(
        &compressed,
        "the new source",
        "change the source, say by breaking up a long run of text that does not \
         repeat, and put it again",
    )?;
    let p_code = target.has_p_code();
    let dir = match p_code {
        true => {
            let mut dir = project.decompressed_dir()?;
            let at = dir::parse(&dir)?.modules[index].offset_at;
            dir[at..at + 4].copy_from_slice(&[0; 4]);
            let dir = compress(&dir);
            refuse_raw(
                &dir,
                "the project's dir stream",
                "nothing in the source changes that, so vbasplice cannot write to this \
                 project",
            )?;
            Some(dir)
        }
        false => None,
    };
    let vba_project = project.required("VBA/_VBA_PROJECT")?;
    let srp: Vec<String> = project
        .streams_in("VBA")
        .into_iter()
        .filter(|stream| is_srp(stream))
        .collect();
    let project_cache = vba_project.len() > HEADER_ONLY.len() || !srp.is_empty();

    // In the order the survey's purge writes them, so that the sectors freed
    // and taken again fall as they did in what Excel for Mac loaded.
    project.write_stream(&format!("VBA/{}", target.stream_name()), &compressed)?;
    if let Some(dir) = dir {
        project.write_stream("VBA/dir", &dir)?;
    }
    if vba_project != HEADER_ONLY {
        project.write_stream("VBA/_VBA_PROJECT", &HEADER_ONLY)?;
    }
    for stream in srp {
        project.remove_stream(&format!("VBA/{stream}"))?;
    }
    let written = project.into_bytes()?;
    Ok(Replaced {
        bytes: Some(match part {
            Some(part) => rebuild::rebuild(bytes, &part, &written)?,
            None => written,
        }),
        changed: true,
        module,
        dropped: Dropped {
            p_code,
            project_cache,
        },
    })
}

/// Refuse a source whose `Attribute VB_Name` line is missing, or names a
/// module other than `target`: storing it would rename the module, or leave
/// it with no name, the next time Office saves the project.
///
/// The name is compared with `MODULENAME`, which is what the line holds, in
/// the code page, and exactly: a name that differs only in case is a rename
/// too.
fn check_vb_name(source: &[u8], target: &Module, modules: &Modules) -> Result<()> {
    let Some(named) = vb_name(source) else {
        return Err(Error::refused(format!(
            "the new source has no Attribute VB_Name line, which names the module it \
             belongs to; start it with Attribute VB_Name = \"{}\", as get prints it",
            target.name()
        )));
    };
    let named = modules.decode(named).text;
    if named != target.name() {
        return Err(Error::refused(format!(
            "the new source's Attribute VB_Name line names {named}, not {}, and storing \
             it would rename the module; put it to the module it names, or correct the \
             line",
            target.name()
        )));
    }
    Ok(())
}

/// The name in the first `Attribute VB_Name = "..."` line of `source`, as
/// stored: the bytes between the quotes.
fn vb_name(source: &[u8]) -> Option<&[u8]> {
    const KEY: &[u8] = b"Attribute VB_Name";
    source.split(|&byte| byte == b'\n').find_map(|line| {
        let rest = line
            .get(..KEY.len())
            .filter(|key| key.eq_ignore_ascii_case(KEY))
            .map(|_| &line[KEY.len()..])?;
        let rest = rest.trim_ascii_start().strip_prefix(b"=")?;
        let rest = rest.trim_ascii_start().strip_prefix(b"\"")?;
        let end = rest.iter().position(|&byte| byte == b'"')?;
        Some(&rest[..end])
    })
}

/// `source` without the NULs a raw last chunk leaves at its end: the stored
/// source as `get` prints it, where `get --raw` prints it whole.
fn trimmed(source: &[u8]) -> &[u8] {
    let end = source
        .iter()
        .rposition(|&byte| byte != 0)
        .map_or(0, |at| at + 1);
    &source[..end]
}

/// Refuse `container`, a CompressedContainer the compressor gave back for
/// `what`, if any of its chunks is raw. `fix` is what the caller can do.
fn refuse_raw(container: &[u8], what: &str, fix: &str) -> Result<()> {
    let mut at = 1;
    while let Some(&[low, high]) = container.get(at..at + 2) {
        let header = u16::from_le_bytes([low, high]);
        if header & COMPRESSED_FLAG == 0 {
            return Err(Error::refused(format!(
                "{what} would be stored with a raw chunk, 4096 bytes the compressor \
                 cannot shrink, and Excel for Mac does not load a VBA project that \
                 holds one, though [MS-OVBA] allows it (#47); {fix}"
            )));
        }
        at += usize::from(header & SIZE_MASK) + 3;
    }
    Ok(())
}
