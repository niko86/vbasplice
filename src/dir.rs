//! The `dir` stream, decompressed: what a reader of modules needs from it.
//!
//! `dir` ([MS-OVBA] 2.3.4.2) is a run of records, each an `Id` (u16), a
//! `Size` (u32) and `Size` bytes of data. It is walked generically, by `Id`
//! and `Size`, so that a record this walker has no use for, or one the
//! specification added after it was written (`PROJECTCOMPATVERSION`, say),
//! is stepped over rather than misread. The one record whose `Size` lies is
//! `PROJECTVERSION`, which is 2 bytes longer than it says.
//!
//! What is kept is the project's code page and, for each module, the records
//! that name it, find its stream, and say where its source starts and whether
//! it is procedural. A record the walker needs that is missing, or one cut
//! short, makes the project unreadable.

use crate::compression::decompress;
use crate::error::{Error, RESAVE, Result};
use crate::open::VbaProject;

/// `PROJECTLCID`.
const LCID: u16 = 0x0002;
/// `PROJECTCODEPAGE`.
const CODE_PAGE: u16 = 0x0003;
/// `PROJECTNAME`.
const PROJECT_NAME: u16 = 0x0004;
/// `PROJECTVERSION`, whose `Size` (always 4) leaves out its last 2 bytes.
const VERSION: u16 = 0x0009;
/// `REFERENCENAME`, which starts a reference, and which a control reference
/// repeats for its extended part.
const REFERENCE_NAME: u16 = 0x0016;
/// The Unicode copy of `REFERENCENAME`, under its own `Id`.
const REFERENCE_NAME_UNICODE: u16 = 0x003E;
/// `REFERENCEREGISTERED`: a library by its libid.
const REFERENCE_REGISTERED: u16 = 0x000D;
/// `REFERENCEPROJECT`: another VBA project, by path and version.
const REFERENCE_PROJECT: u16 = 0x000E;
/// `REFERENCEORIGINAL`: a control library's libid, which comes first.
const REFERENCE_ORIGINAL: u16 = 0x0033;
/// `REFERENCECONTROL`: a control library's twiddled libid.
const REFERENCE_CONTROL: u16 = 0x002F;
/// The extended part of `REFERENCECONTROL`, under its own `Id`, which ends it.
const REFERENCE_EXTENDED: u16 = 0x0030;
/// `PROJECTMODULES`: how many modules follow.
const MODULES: u16 = 0x000F;
/// `PROJECTCOOKIE`, which follows `PROJECTMODULES`.
const COOKIE: u16 = 0x0013;
/// The record that ends `dir`.
const TERMINATOR: u16 = 0x0010;

/// `MODULENAME`, which starts a module.
const MODULE_NAME: u16 = 0x0019;
/// `MODULENAMEUNICODE`, which is optional.
const MODULE_NAME_UNICODE: u16 = 0x0047;
/// `MODULESTREAMNAME`.
const STREAM_NAME: u16 = 0x001A;
/// The Unicode copy of `MODULESTREAMNAME`, under its own `Id`.
const STREAM_NAME_UNICODE: u16 = 0x0032;
/// `MODULEOFFSET`: where the source starts in the module stream.
const OFFSET: u16 = 0x0031;
/// `MODULETYPE` for a procedural module.
const PROCEDURAL: u16 = 0x0021;
/// `MODULETYPE` for a document, class or designer module.
const NOT_PROCEDURAL: u16 = 0x0022;
/// The record that ends a module.
const MODULE_TERMINATOR: u16 = 0x002B;

/// What `dir` says that a reader of modules needs.
#[derive(Debug)]
pub(crate) struct Dir {
    /// `PROJECTNAME`, in the code page.
    pub name: Vec<u8>,
    /// `PROJECTCODEPAGE`: the code page of every MBCS string in the project,
    /// or 0 for the code page of whichever machine saved it.
    pub code_page: u16,
    /// `PROJECTLCID`: the locale of the machine that saved it, if `dir`
    /// says.
    pub lcid: Option<u32>,
    /// The references, in the order `dir` gives them.
    pub references: Vec<DirReference>,
    /// The modules, in the order `dir` gives them.
    pub modules: Vec<DirModule>,
}

/// One reference's records, undecoded.
#[derive(Debug)]
pub(crate) struct DirReference {
    /// `REFERENCENAME`, in the code page.
    pub name: Vec<u8>,
    /// Its Unicode copy, UTF-16LE, if it is there.
    pub name_unicode: Option<Vec<u8>>,
    /// What it refers to, if a record said.
    pub target: Option<Target>,
}

/// What a reference refers to.
#[derive(Debug)]
pub(crate) enum Target {
    /// A library, by its libid, in the code page: a registered library's, or
    /// a control library's original libid, else its twiddled one.
    Libid(Vec<u8>),
    /// Another VBA project, by its absolute libid and its version.
    Project {
        libid: Vec<u8>,
        major: u32,
        minor: u16,
    },
}

/// One module's records, undecoded.
#[derive(Debug)]
pub(crate) struct DirModule {
    /// `MODULENAME`, in the code page.
    pub name: Vec<u8>,
    /// `MODULENAMEUNICODE`, UTF-16LE, if it is there.
    pub name_unicode: Option<Vec<u8>>,
    /// `MODULESTREAMNAME`, in the code page.
    pub stream_name: Vec<u8>,
    /// Its Unicode copy, UTF-16LE.
    pub stream_name_unicode: Vec<u8>,
    /// `MODULEOFFSET`.
    pub offset: u32,
    /// Where `MODULEOFFSET`'s 4 bytes of data sit in `dir`, decompressed:
    /// what a replace sets to 0.
    pub offset_at: usize,
    /// Whether `MODULETYPE` says procedural rather than document, class or
    /// designer.
    pub procedural: bool,
}

/// One record: its `Id`, its data, and where its data starts.
struct Record<'a> {
    id: u16,
    data: &'a [u8],
    at: usize,
}

/// The records of `dir`, read one at a time.
struct Records<'a> {
    bytes: &'a [u8],
    at: usize,
}

impl<'a> Records<'a> {
    /// The next record, which there must be: `dir` ends with a terminator,
    /// not with its last byte.
    fn next(&mut self) -> Result<Record<'a>> {
        let start = self.at;
        let header = self
            .bytes
            .get(start..start + 6)
            .ok_or_else(|| malformed(format!("it ends at byte {start}, before its terminator")))?;
        let id = u16::from_le_bytes([header[0], header[1]]);
        let size = u32::from_le_bytes([header[2], header[3], header[4], header[5]]) as usize;
        let size = match id {
            VERSION => size + 2,
            _ => size,
        };
        let data = self.bytes.get(start + 6..start + 6 + size).ok_or_else(|| {
            malformed(format!(
                "the record {id:#06x} at byte {start} runs past its end"
            ))
        })?;
        self.at = start + 6 + size;
        Ok(Record {
            id,
            data,
            at: start + 6,
        })
    }
}

impl VbaProject {
    /// What the project's `dir` stream says.
    pub(crate) fn dir(&mut self) -> Result<Dir> {
        parse(&self.decompressed_dir()?)
    }

    /// The project's `dir` stream, decompressed.
    pub(crate) fn decompressed_dir(&mut self) -> Result<Vec<u8>> {
        decompress(&self.required("VBA/dir")?).map_err(|err| {
            Error::unreadable(format!(
                "the VBA project's dir stream cannot be read: {}, so the project is \
                 damaged; {RESAVE}",
                err.message()
            ))
        })
    }
}

/// Read `dir`, decompressed.
pub(crate) fn parse(bytes: &[u8]) -> Result<Dir> {
    let mut records = Records { bytes, at: 0 };
    let mut code_page = None;
    let mut lcid = None;
    let mut name = None;
    let mut references = References::default();
    let count = loop {
        let record = records.next()?;
        match record.id {
            CODE_PAGE => code_page = Some(u16_of(&record)?),
            LCID => lcid = Some(u32_of(&record)?),
            PROJECT_NAME => name = Some(record.data.to_vec()),
            MODULES => break u16_of(&record)?,
            TERMINATOR => return Err(malformed("it ends before PROJECTMODULES")),
            // Every other record is a reference's, which `References` reads,
            // or one this walker has no use for, which it steps over.
            _ => references.record(&record)?,
        }
    };
    let code_page = code_page.ok_or_else(|| malformed("it has no PROJECTCODEPAGE"))?;
    let name = name.ok_or_else(|| malformed("it has no PROJECTNAME"))?;
    if records.next()?.id != COOKIE {
        return Err(malformed("PROJECTMODULES is not followed by PROJECTCOOKIE"));
    }
    let modules = (0..count)
        .map(|_| module(&mut records))
        .collect::<Result<Vec<_>>>()?;
    if records.next()?.id != TERMINATOR {
        return Err(malformed(format!(
            "more modules follow the {count} PROJECTMODULES gives"
        )));
    }
    Ok(Dir {
        name,
        code_page,
        lcid,
        references: references.all,
        modules,
    })
}

/// The references, as their records are read.
#[derive(Default)]
struct References {
    all: Vec<DirReference>,
    /// Whether the records are inside a control reference, between its
    /// twiddled libid and its extended part, where `REFERENCENAME` names the
    /// extended part rather than starting a reference.
    in_control: bool,
}

impl References {
    /// Read `record`, if it belongs to a reference; step over it if not.
    fn record(&mut self, record: &Record<'_>) -> Result<()> {
        match (record.id, self.in_control) {
            (REFERENCE_NAME, false) => self.all.push(DirReference {
                name: record.data.to_vec(),
                name_unicode: None,
                target: None,
            }),
            (REFERENCE_NAME_UNICODE, false) => {
                self.current(record)?
                    .name_unicode
                    .get_or_insert_with(|| record.data.to_vec());
            }
            (REFERENCE_NAME | REFERENCE_NAME_UNICODE, true) => {}
            (REFERENCE_ORIGINAL, _) => {
                self.current(record)?.target = Some(Target::Libid(record.data.to_vec()));
            }
            (REFERENCE_CONTROL, _) => {
                self.in_control = true;
                let twiddled = sized(record, record.data)?.0;
                self.current(record)?
                    .target
                    .get_or_insert_with(|| Target::Libid(twiddled.to_vec()));
            }
            (REFERENCE_EXTENDED, _) => self.in_control = false,
            (REFERENCE_REGISTERED, _) => {
                let libid = sized(record, record.data)?.0;
                self.current(record)?.target = Some(Target::Libid(libid.to_vec()));
            }
            (REFERENCE_PROJECT, _) => {
                let (libid, rest) = sized(record, record.data)?;
                let (_relative, rest) = sized(record, rest)?;
                let (&major, rest) = rest
                    .split_first_chunk::<4>()
                    .ok_or_else(|| cut_short(record))?;
                let &minor = rest.first_chunk::<2>().ok_or_else(|| cut_short(record))?;
                self.current(record)?.target = Some(Target::Project {
                    libid: libid.to_vec(),
                    major: u32::from_le_bytes(major),
                    minor: u16::from_le_bytes(minor),
                });
            }
            _ => {}
        }
        Ok(())
    }

    /// The reference `record` belongs to: the last one named.
    fn current(&mut self, record: &Record<'_>) -> Result<&mut DirReference> {
        self.all.last_mut().ok_or_else(|| {
            malformed(format!(
                "the reference record {:#06x} comes before any REFERENCENAME",
                record.id
            ))
        })
    }
}

/// A u32 size, then that many bytes, from the start of `data`, a part of
/// `record`'s: the bytes, and what follows them.
fn sized<'a>(record: &Record<'_>, data: &'a [u8]) -> Result<(&'a [u8], &'a [u8])> {
    let (&size, rest) = data
        .split_first_chunk::<4>()
        .ok_or_else(|| cut_short(record))?;
    let size = u32::from_le_bytes(size) as usize;
    match rest.len() >= size {
        true => Ok(rest.split_at(size)),
        false => Err(cut_short(record)),
    }
}

fn cut_short(record: &Record<'_>) -> Error {
    malformed(format!(
        "the record {:#06x} is too short for what it holds",
        record.id
    ))
}

/// One `MODULE` record, from its `MODULENAME` to its terminator.
fn module(records: &mut Records<'_>) -> Result<DirModule> {
    let first = records.next()?;
    if first.id != MODULE_NAME {
        return Err(malformed(format!(
            "a module starts with the record {:#06x}, not MODULENAME",
            first.id
        )));
    }
    let name = first.data.to_vec();
    let mut name_unicode = None;
    let mut stream_name = None;
    let mut stream_name_unicode = None;
    let mut offset = None;
    let mut procedural = None;
    loop {
        let record = records.next()?;
        match record.id {
            MODULE_NAME_UNICODE => name_unicode = Some(record.data.to_vec()),
            STREAM_NAME => stream_name = Some(record.data.to_vec()),
            STREAM_NAME_UNICODE => stream_name_unicode = Some(record.data.to_vec()),
            OFFSET => offset = Some((u32_of(&record)?, record.at)),
            PROCEDURAL => procedural = Some(true),
            NOT_PROCEDURAL => procedural = Some(false),
            MODULE_TERMINATOR => break,
            MODULE_NAME | TERMINATOR => {
                return Err(malformed("a module has no terminator"));
            }
            _ => {}
        }
    }
    let missing = |what: &str| {
        malformed(format!(
            "the module {} has no {what}",
            String::from_utf8_lossy(&name)
        ))
    };
    let (offset, offset_at) = offset.ok_or_else(|| missing("MODULEOFFSET"))?;
    Ok(DirModule {
        stream_name: stream_name.ok_or_else(|| missing("MODULESTREAMNAME"))?,
        stream_name_unicode: stream_name_unicode
            .ok_or_else(|| missing("Unicode MODULESTREAMNAME"))?,
        offset,
        offset_at,
        procedural: procedural.ok_or_else(|| missing("MODULETYPE"))?,
        name_unicode,
        name,
    })
}

fn u16_of(record: &Record<'_>) -> Result<u16> {
    match record.data {
        &[a, b] => Ok(u16::from_le_bytes([a, b])),
        _ => Err(wrong_size(record, 2)),
    }
}

fn u32_of(record: &Record<'_>) -> Result<u32> {
    match record.data {
        &[a, b, c, d] => Ok(u32::from_le_bytes([a, b, c, d])),
        _ => Err(wrong_size(record, 4)),
    }
}

fn wrong_size(record: &Record<'_>, size: usize) -> Error {
    malformed(format!(
        "the record {:#06x} holds {} bytes, not {size}",
        record.id,
        record.data.len()
    ))
}

/// The error for a `dir` that breaks [MS-OVBA] 2.3.4.2.
fn malformed(what: impl std::fmt::Display) -> Error {
    Error::unreadable(format!(
        "the VBA project's dir stream is malformed: {what}, so the project is \
         damaged; {RESAVE}"
    ))
}
