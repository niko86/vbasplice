//! The variant writer for #29's survey: a package in, the same package with
//! one function changed, out, in one of five shapes.
//!
//! The function is `Probe`, and every variant makes it return `"new"`. Which
//! module holds it is found by reading: the one module whose source declares
//! `Function Probe(`. The new source is that source with the literal of
//! `Probe`'s first `Probe = "..."` inside its body made `new`, and nothing
//! else changed, its `Attribute` lines included. The variants are:
//!
//! - [`Variant::Stomp`]: the module stream keeps its p-code and takes the new
//!   compressed source after it. Nothing else changes.
//! - [`Variant::VersionOnly`]: as the stomp, and `_VBA_PROJECT`'s version
//!   becomes 0xFFFF, the rest of it kept.
//! - [`Variant::Purge`]: the module stream becomes the new compressed source
//!   alone, its `MODULEOFFSET` becomes 0 in a recompressed `dir`,
//!   `_VBA_PROJECT` becomes its 7-byte header with version 0xFFFF, and every
//!   `__SRP_*` stream is removed. The other module streams keep their p-code
//!   and their offsets.
//! - [`Variant::PurgeSeveralChunks`]: the purge, with comment lines added to
//!   the new source until it is longer than one chunk, 4096 bytes.
//! - [`Variant::PurgeRawChunk`]: the purge, with comment lines of letters and
//!   digits that do not repeat added until the source is exactly 4096 bytes,
//!   which the compressor cannot fit in a compressed chunk and so stores raw.
//!   Exactly one full chunk, so that no NUL pads it.
//!
//! The compound file is edited in place with `cfb`, and every stream the
//! variant does not target is left as it was. The package is rewritten part
//! by part: every part but the VBA project part is copied as it is stored.
//! Compression is the codec's own, through the test-only `fixtures` feature.
//!
//! It is test code for the survey, not a write path: it refuses a signed
//! package, whose signature would no longer match, rather than deciding what
//! to do with the signature, which belongs to #12's write.

#![allow(dead_code, reason = "each suite that includes this uses part of it")]

use std::io::{Cursor, Read, Write};

use cfb::CompoundFile;
use vbasplice::compression::{compress_for_fixtures as compress, decompress};
use vbasplice::{Opened, open};

/// The size of a decompressed chunk ([MS-OVBA] 2.4.1.1.4).
const CHUNK: usize = 4096;

/// `_VBA_PROJECT` once purged: its header, with version 0xFFFF ([MS-OVBA]
/// 2.3.4.1).
const PURGED: [u8; 7] = [0xCC, 0x61, 0xFF, 0xFF, 0x00, 0x00, 0x00];

/// `MODULEOFFSET`'s `Id` in `dir`.
const MODULE_OFFSET: u16 = 0x0031;
/// `PROJECTVERSION`'s `Id`: its `Size` says 4 and its data is 6 bytes.
const PROJECT_VERSION: u16 = 0x0009;
/// The `Id` of the record that ends `dir`.
const TERMINATOR: u16 = 0x0010;

/// One shape a changed `Probe` is written in.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Variant {
    Stomp,
    VersionOnly,
    Purge,
    PurgeSeveralChunks,
    PurgeRawChunk,
}

impl Variant {
    pub const ALL: [Variant; 5] = [
        Variant::Stomp,
        Variant::VersionOnly,
        Variant::Purge,
        Variant::PurgeSeveralChunks,
        Variant::PurgeRawChunk,
    ];

    /// The variant as #29 names it.
    pub fn name(self) -> &'static str {
        match self {
            Variant::Stomp => "stomp",
            Variant::VersionOnly => "version-only",
            Variant::Purge => "purge",
            Variant::PurgeSeveralChunks => "purge, several chunks",
            Variant::PurgeRawChunk => "purge, raw chunk",
        }
    }

    fn purges(self) -> bool {
        !matches!(self, Variant::Stomp | Variant::VersionOnly)
    }
}

/// A variant, written.
#[derive(Debug)]
pub struct Written {
    /// The whole package.
    pub package: Vec<u8>,
    /// The name of the changed module's stream, under `VBA`.
    pub stream: String,
    /// The changed module's new source, as stored: in the project's code
    /// page.
    pub source: Vec<u8>,
}

/// Why a package was not written.
#[derive(Debug, Clone, PartialEq, Eq)]
pub enum Refusal {
    /// The package holds a signature over its VBA project, which a changed
    /// project would no longer match.
    Signed,
    /// No module declares `Probe`, or more than one does, or `Probe` has no
    /// `Probe = "..."` to change. Why, in words.
    NoProbe(String),
    /// `Probe`'s module has no p-code, so there is none to keep or drop.
    NoPCode,
    /// Anything else that stops the write, such as a package that does not
    /// open. Why, in words.
    Unsuitable(String),
}

fn unsuitable(why: impl std::fmt::Display) -> Refusal {
    Refusal::Unsuitable(why.to_string())
}

/// Write `variant` of `package`, the bytes of a whole package.
pub fn write(package: &[u8], variant: Variant) -> Result<Written, Refusal> {
    let mut project = match open(package) {
        Ok(Opened::VbaProject(project)) => project,
        Ok(Opened::NoVbaProject) => {
            return Err(Refusal::NoProbe("the package has no VBA project".into()));
        }
        Err(err) => return Err(unsuitable(err)),
    };
    let part = project
        .part()
        .ok_or_else(|| unsuitable("a VBA project on its own, not a package"))?
        .to_owned();
    let signatures = project.signatures().unwrap();
    if signatures.original || signatures.agile || signatures.v3 {
        return Err(Refusal::Signed);
    }

    // The one module that declares `Probe`, by its place in `dir`.
    let modules = project.modules().map_err(unsuitable)?;
    let mut declaring = Vec::new();
    for (index, module) in modules.iter().enumerate() {
        let source = project.source(module).map_err(unsuitable)?;
        if find(&source, b"Function Probe(").is_some() {
            declaring.push((index, module.stream_name().to_owned(), source));
        }
    }
    let (index, stream, source) = match declaring.len() {
        1 => declaring.pop().unwrap(),
        0 => return Err(Refusal::NoProbe("no module declares Probe".into())),
        n => return Err(Refusal::NoProbe(format!("{n} modules declare Probe"))),
    };
    let source = pad(rewritten(&source)?, variant)?;

    let mut archive = zip::ZipArchive::new(Cursor::new(package)).map_err(unsuitable)?;
    let mut vba_project = Vec::new();
    archive
        .by_name(&part)
        .and_then(|mut file| Ok(file.read_to_end(&mut vba_project)?))
        .map_err(unsuitable)?;
    let mut file = CompoundFile::open_strict(Cursor::new(vba_project)).map_err(unsuitable)?;

    let mut dir = decompress(&read(&mut file, "/VBA/dir")?).map_err(unsuitable)?;
    let offsets = module_offsets(&dir)?;
    if offsets.len() != modules.iter().count() {
        return Err(unsuitable("dir has not one MODULEOFFSET per module"));
    }
    let (at, offset) = offsets[index];
    if offset == 0 {
        return Err(Refusal::NoPCode);
    }

    let module = format!("/VBA/{stream}");
    if variant.purges() {
        put(&mut file, &module, &compress(&source))?;
        dir[at..at + 4].copy_from_slice(&[0; 4]);
        put(&mut file, "/VBA/dir", &compress(&dir))?;
        put(&mut file, "/VBA/_VBA_PROJECT", &PURGED)?;
        let srp: Vec<String> = file
            .read_storage("/VBA")
            .map_err(unsuitable)?
            .filter(|entry| entry.is_stream() && entry.name().starts_with("__SRP_"))
            .map(|entry| format!("/VBA/{}", entry.name()))
            .collect();
        for path in srp {
            file.remove_stream(&path).map_err(unsuitable)?;
        }
    } else {
        let mut bytes = read(&mut file, &module)?;
        if bytes.len() < offset as usize {
            return Err(unsuitable("MODULEOFFSET is past the end of its stream"));
        }
        bytes.truncate(offset as usize);
        bytes.extend(compress(&source));
        put(&mut file, &module, &bytes)?;
        if variant == Variant::VersionOnly {
            let mut header = read(&mut file, "/VBA/_VBA_PROJECT")?;
            if header.len() < PURGED.len() {
                return Err(unsuitable("_VBA_PROJECT is shorter than its header"));
            }
            header[2..4].copy_from_slice(&[0xFF, 0xFF]);
            put(&mut file, "/VBA/_VBA_PROJECT", &header)?;
        }
    }
    file.flush().map_err(unsuitable)?;
    let vba_project = file.into_inner().into_inner();

    Ok(Written {
        package: replace_part(&mut archive, &part, &vba_project)?,
        stream,
        source,
    })
}

/// `source`, with the literal `Probe` returns made `new`: the first
/// `Probe = "..."` between `Function Probe(` and the `End Function` after it.
/// Trailing NULs, which a raw last chunk leaves, are dropped.
fn rewritten(source: &[u8]) -> Result<Vec<u8>, Refusal> {
    let end = source.iter().rposition(|&b| b != 0).map_or(0, |at| at + 1);
    let source = &source[..end];
    let no_literal = || Refusal::NoProbe("Probe has no Probe = \"...\" to change".into());
    let start = find(source, b"Function Probe(").unwrap();
    let body_end = find(&source[start..], b"End Function").map_or(source.len(), |at| start + at);
    let open = find(&source[start..body_end], b"Probe = \"").ok_or_else(no_literal)? + start + 9;
    let close = find(&source[open..body_end], b"\"").ok_or_else(no_literal)? + open;
    if &source[open..close] == b"new" {
        return Err(Refusal::NoProbe("Probe already returns \"new\"".into()));
    }
    Ok([&source[..open], b"new", &source[close..]].concat())
}

/// The new source as `variant` needs it: comment lines added past one chunk,
/// or to exactly one chunk of bytes the compressor stores raw.
fn pad(mut source: Vec<u8>, variant: Variant) -> Result<Vec<u8>, Refusal> {
    if !matches!(
        variant,
        Variant::PurgeSeveralChunks | Variant::PurgeRawChunk
    ) {
        return Ok(source);
    }
    if !source.ends_with(b"\r\n") {
        source.extend(b"\r\n");
    }
    if variant == Variant::PurgeSeveralChunks {
        for line in 1.. {
            if source.len() > CHUNK {
                break;
            }
            source.extend(
                format!("' Padding, so that the source is past one chunk: line {line}\r\n").bytes(),
            );
        }
        return Ok(source);
    }
    if source.len() + 3 > CHUNK {
        return Err(unsuitable(
            "the source leaves no room to pad it to one raw chunk",
        ));
    }
    // Letters and digits from a fixed xorshift, so that three bytes in a row
    // seldom repeat and the chunk does not compress. Each line is `'`, the
    // filler and CRLF, at most 100 bytes, and never leaves fewer than three
    // bytes for the last.
    const FILLER: &[u8] = b"ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789";
    let mut state: u32 = 0x2545_F491;
    while source.len() < CHUNK {
        let line = match CHUNK - source.len() {
            room if room <= 100 => room,
            room if room < 103 => 50,
            _ => 100,
        };
        source.push(b'\'');
        for _ in 3..line {
            state ^= state << 13;
            state ^= state >> 17;
            state ^= state << 5;
            source.push(FILLER[state as usize % FILLER.len()]);
        }
        source.extend(b"\r\n");
    }
    Ok(source)
}

/// Where each `MODULEOFFSET`'s value sits in `dir`, decompressed, and what it
/// is, in `dir` order. `dir` is walked by `Id` and `Size`, as [MS-OVBA]
/// 2.3.4.2 lays it out, `PROJECTVERSION` being 2 bytes longer than it says.
fn module_offsets(dir: &[u8]) -> Result<Vec<(usize, u32)>, Refusal> {
    let mut offsets = Vec::new();
    let mut at = 0;
    while at + 6 <= dir.len() {
        let id = u16::from_le_bytes([dir[at], dir[at + 1]]);
        let size = u32::from_le_bytes(dir[at + 2..at + 6].try_into().unwrap()) as usize;
        let data = at + 6;
        let end = data + size + if id == PROJECT_VERSION { 2 } else { 0 };
        if end > dir.len() {
            return Err(unsuitable("dir ends inside a record"));
        }
        match (id, size) {
            (TERMINATOR, _) => return Ok(offsets),
            (MODULE_OFFSET, 4) => {
                offsets.push((data, u32::from_le_bytes(dir[data..end].try_into().unwrap())))
            }
            (MODULE_OFFSET, _) => return Err(unsuitable("a MODULEOFFSET is not 4 bytes")),
            _ => {}
        }
        at = end;
    }
    Err(unsuitable("dir has no terminator"))
}

/// `archive` with the part `name` holding `bytes`, compressed as it was, and
/// every other part copied as it is stored, in the same order.
fn replace_part(
    archive: &mut zip::ZipArchive<Cursor<&[u8]>>,
    name: &str,
    bytes: &[u8],
) -> Result<Vec<u8>, Refusal> {
    let mut out = zip::ZipWriter::new(Cursor::new(Vec::new()));
    for n in 0..archive.len() {
        let file = archive.by_index_raw(n).map_err(unsuitable)?;
        if file.name() == name {
            let options =
                zip::write::SimpleFileOptions::default().compression_method(file.compression());
            drop(file);
            out.start_file(name, options).map_err(unsuitable)?;
            out.write_all(bytes).map_err(unsuitable)?;
        } else {
            out.raw_copy_file(file).map_err(unsuitable)?;
        }
    }
    Ok(out.finish().map_err(unsuitable)?.into_inner())
}

fn read(file: &mut CompoundFile<Cursor<Vec<u8>>>, path: &str) -> Result<Vec<u8>, Refusal> {
    let mut bytes = Vec::new();
    file.open_stream(path)
        .and_then(|mut stream| stream.read_to_end(&mut bytes))
        .map_err(|err| unsuitable(format!("{path}: {err}")))?;
    Ok(bytes)
}

/// Replace the stream at `path` with one holding `bytes`.
fn put(file: &mut CompoundFile<Cursor<Vec<u8>>>, path: &str, bytes: &[u8]) -> Result<(), Refusal> {
    file.create_stream(path)
        .and_then(|mut stream| stream.write_all(bytes))
        .map_err(|err| unsuitable(format!("{path}: {err}")))
}

fn find(haystack: &[u8], needle: &[u8]) -> Option<usize> {
    haystack.windows(needle.len()).position(|w| w == needle)
}
