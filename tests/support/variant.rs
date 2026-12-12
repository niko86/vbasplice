//! The variant writer for #29's survey: a package in, the same package with
//! one function changed, out, in one of eight shapes.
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
//! Two more, of #47, separate the suspects for why Excel for Mac would not
//! load the raw chunk ([`Variant::SEPARATING`]). Each is the raw-chunk
//! purge with one thing changed:
//!
//! - [`Variant::PurgeRawChunkOwnEndings`]: the padding ends its lines as the
//!   module's source does, LF or CRLF, judged by its first line, so that a
//!   source Excel for Mac saved with LF stays LF throughout.
//! - [`Variant::PurgeCompressedChunk`]: the padding is CRLF lines, as the
//!   raw chunk's, but of letters that repeat, so the same 4096 bytes are
//!   stored as a compressed chunk. In a source saved with LF, CRLF is mixed
//!   into LF exactly as in the raw chunk.
//!
//! One more, of #53, is the fallback #12 would take if p-code saved by
//! another Excel proves to cause trouble ([`Variant::FALLBACK`]):
//!
//! - [`Variant::PurgeEveryModule`]: the purge, and every other module stream
//!   loses its p-code too. It becomes the compressed source it already held,
//!   the bytes from its `MODULEOFFSET` on, copied and not recompressed, and
//!   every `MODULEOFFSET` becomes 0, a document module's included. A new
//!   source the compressor would store as a raw chunk, which #47 found Excel
//!   for Mac does not load, is refused rather than written.
//!
//! The compound file is edited in place with `cfb`, and every stream the
//! variant does not target is left as it was. The package is rewritten part
//! by part: every part but the VBA project part is copied as it is stored.
//! Compression is the codec's own, through the test-only `fixtures` feature.
//!
//! It is test code for the survey, not a write path: it refuses a signed
//! package, whose signature would no longer match, rather than deciding what
//! to do with the signature, which belongs to #12's write.
//!
//! [`write_by_put`] is not a variant. It makes the same change to `Probe`
//! and hands it to the library's own `replace_text`, for the survey's `put`
//! row (#61), so that the survey asks Excel about `put`'s write as well.

#![allow(dead_code, reason = "each suite that includes this uses part of it")]

use std::io::{Cursor, Read, Write};

use cfb::CompoundFile;
use vbasplice::compression::{compress_for_fixtures as compress, decompress};
use vbasplice::modules::Modules;
use vbasplice::{Opened, VbaProject, open};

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
    PurgeRawChunkOwnEndings,
    PurgeCompressedChunk,
    PurgeEveryModule,
}

impl Variant {
    pub const ALL: [Variant; 5] = [
        Variant::Stomp,
        Variant::VersionOnly,
        Variant::Purge,
        Variant::PurgeSeveralChunks,
        Variant::PurgeRawChunk,
    ];

    /// The two of #47, each the raw-chunk purge with one thing changed: its
    /// line endings, or its chunk compressed. Apart from [`Variant::ALL`],
    /// which stays #29's five.
    pub const SEPARATING: [Variant; 2] = [
        Variant::PurgeRawChunkOwnEndings,
        Variant::PurgeCompressedChunk,
    ];

    /// The one of #53: the fallback #12 would take if p-code another Excel
    /// saved proves to cause trouble. Apart from the other two groups, which
    /// it neither belongs to nor changes.
    pub const FALLBACK: [Variant; 1] = [Variant::PurgeEveryModule];

    /// The variant as #29 names it, as #47 names its two, or as #53 names its
    /// one.
    pub fn name(self) -> &'static str {
        match self {
            Variant::Stomp => "stomp",
            Variant::VersionOnly => "version-only",
            Variant::Purge => "purge",
            Variant::PurgeSeveralChunks => "purge, several chunks",
            Variant::PurgeRawChunk => "purge, raw chunk",
            Variant::PurgeRawChunkOwnEndings => "purge, raw chunk, own line endings",
            Variant::PurgeCompressedChunk => "purge, compressed chunk, CRLF padding",
            Variant::PurgeEveryModule => "purge, every module",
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

    let modules = project.modules().map_err(unsuitable)?;
    let (index, source) = declaring(&mut project, &modules)?;
    let stream = modules.iter().nth(index).unwrap().stream_name().to_owned();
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
        if variant == Variant::PurgeEveryModule {
            // Every other module keeps the compressed source its stream
            // already holds, from its `MODULEOFFSET` on, sliced and not
            // recompressed, and its offset becomes 0.
            for (n, (other, &(at, offset))) in modules.iter().zip(&offsets).enumerate() {
                if n == index {
                    continue;
                }
                let path = format!("/VBA/{}", other.stream_name());
                let bytes = read(&mut file, &path)?;
                let compressed = bytes
                    .get(offset as usize..)
                    .ok_or_else(|| unsuitable("MODULEOFFSET is past the end of its stream"))?;
                put(&mut file, &path, compressed)?;
                dir[at..at + 4].copy_from_slice(&[0; 4]);
            }
        }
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

/// The package `put` writes for the survey's `put` row: `Probe` made to
/// return `"new"` by the library itself, as a user's `get`, edit, `put`
/// would make it. The source is read as `get` reads it, as text; the
/// literal is changed as every variant changes it; and the text goes back
/// through [`vbasplice::replace_text`], the default UTF-8 path, under the
/// module's name as `get` and `put` take it.
///
/// Nothing is checked here that the library checks: a signed package, say,
/// is refused by `replace_text`, and its reason comes back as
/// [`Refusal::Unsuitable`], so that the row says what `put` would say.
pub fn write_by_put(package: &[u8]) -> Result<Vec<u8>, Refusal> {
    let mut project = match open(package) {
        Ok(Opened::VbaProject(project)) => project,
        Ok(Opened::NoVbaProject) => {
            return Err(Refusal::NoProbe("the package has no VBA project".into()));
        }
        Err(err) => return Err(unsuitable(err)),
    };
    let modules = project.modules().map_err(unsuitable)?;
    let (index, source) = declaring(&mut project, &modules)?;
    let module = modules.iter().nth(index).unwrap();
    let text = modules.decode(&source).text;
    let text = String::from_utf8(rewritten(text.as_bytes())?)
        .expect("only an ASCII literal is changed in text that was UTF-8");
    let replaced =
        vbasplice::replace_text(package, module.display_name(), &text).map_err(unsuitable)?;
    replaced
        .bytes
        .ok_or_else(|| unsuitable("put found the source unchanged and wrote nothing"))
}

/// The one module that declares `Probe`: its place in `dir`, and its source
/// as stored.
fn declaring(project: &mut VbaProject, modules: &Modules) -> Result<(usize, Vec<u8>), Refusal> {
    let mut declaring = Vec::new();
    for (index, module) in modules.iter().enumerate() {
        let source = project.source(module).map_err(unsuitable)?;
        if find(&source, b"Function Probe(").is_some() {
            declaring.push((index, source));
        }
    }
    match declaring.len() {
        1 => Ok(declaring.pop().unwrap()),
        0 => Err(Refusal::NoProbe("no module declares Probe".into())),
        n => Err(Refusal::NoProbe(format!("{n} modules declare Probe"))),
    }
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
/// or to exactly one chunk of bytes, which the compressor stores raw, or for
/// [`Variant::PurgeCompressedChunk`] compressed. A chunk the compressor would
/// not store as the variant intends is refused, not written, and for
/// [`Variant::PurgeEveryModule`] that is any raw chunk.
fn pad(mut source: Vec<u8>, variant: Variant) -> Result<Vec<u8>, Refusal> {
    let ending: &[u8] = match variant {
        Variant::PurgeSeveralChunks | Variant::PurgeRawChunk | Variant::PurgeCompressedChunk => {
            b"\r\n"
        }
        Variant::PurgeRawChunkOwnEndings => line_ending(&source),
        Variant::Stomp | Variant::VersionOnly | Variant::Purge => return Ok(source),
        // #47 found that Excel for Mac does not load a raw chunk, so this
        // variant, whose question is the p-code alone, never writes one.
        Variant::PurgeEveryModule => {
            let compressed = compress(&source);
            let mut at = 1;
            while at + 1 < compressed.len() {
                let header = u16::from_le_bytes([compressed[at], compressed[at + 1]]);
                if header & 0x8000 == 0 {
                    return Err(unsuitable("the new source would be stored as a raw chunk"));
                }
                at += usize::from(header & 0x0FFF) + 3;
            }
            return Ok(source);
        }
    };
    if !source.ends_with(ending) {
        source.extend(ending);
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
    // seldom repeat and the chunk does not compress; or, for the compressed
    // chunk, the same letters and digits in turn, which repeat. Each line is
    // `'`, the filler and its ending, at most 100 bytes, and never leaves
    // fewer than three bytes for the last.
    const FILLER: &[u8] = b"ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789";
    let raw = variant != Variant::PurgeCompressedChunk;
    let mut state: u32 = 0x2545_F491;
    while source.len() < CHUNK {
        let line = match CHUNK - source.len() {
            room if room <= 100 => room,
            room if room < 103 => 50,
            _ => 100,
        };
        source.push(b'\'');
        for _ in 1 + ending.len()..line {
            state ^= state << 13;
            state ^= state >> 17;
            state ^= state << 5;
            let at = if raw { state as usize } else { source.len() };
            source.push(FILLER[at % FILLER.len()]);
        }
        source.extend(ending);
    }
    // The chunk header's flag is bit 15: 0 for a raw chunk.
    if (compress(&source)[2] & 0x80 == 0) != raw {
        return Err(unsuitable(format!(
            "the padded source would not be stored as a {} chunk",
            if raw { "raw" } else { "compressed" }
        )));
    }
    Ok(source)
}

/// The line ending `source` uses, judged by its first line: LF where that
/// ends in a bare LF, as Excel for Mac saves a module, and otherwise CRLF.
fn line_ending(source: &[u8]) -> &'static [u8] {
    match source.iter().position(|&b| b == b'\n') {
        Some(at) if at == 0 || source[at - 1] != b'\r' => b"\n",
        _ => b"\r\n",
    }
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
