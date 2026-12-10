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

use crate::error::{Error, Result};

/// `PROJECTCODEPAGE`.
const CODE_PAGE: u16 = 0x0003;
/// `PROJECTVERSION`, whose `Size` (always 4) leaves out its last 2 bytes.
const VERSION: u16 = 0x0009;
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
    /// `PROJECTCODEPAGE`: the code page of every MBCS string in the project.
    pub code_page: u16,
    /// The modules, in the order `dir` gives them.
    pub modules: Vec<DirModule>,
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
    /// Whether `MODULETYPE` says procedural rather than document, class or
    /// designer.
    pub procedural: bool,
}

/// One record: its `Id` and its data.
struct Record<'a> {
    id: u16,
    data: &'a [u8],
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
        Ok(Record { id, data })
    }
}

/// Read `dir`, decompressed.
pub(crate) fn parse(bytes: &[u8]) -> Result<Dir> {
    let mut records = Records { bytes, at: 0 };
    let mut code_page = None;
    let count = loop {
        let record = records.next()?;
        match record.id {
            CODE_PAGE => code_page = Some(u16_of(&record)?),
            MODULES => break u16_of(&record)?,
            TERMINATOR => return Err(malformed("it ends before PROJECTMODULES")),
            _ => {}
        }
    };
    let code_page = code_page.ok_or_else(|| malformed("it has no PROJECTCODEPAGE"))?;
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
    Ok(Dir { code_page, modules })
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
            OFFSET => offset = Some(u32_of(&record)?),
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
    Ok(DirModule {
        stream_name: stream_name.ok_or_else(|| missing("MODULESTREAMNAME"))?,
        stream_name_unicode: stream_name_unicode
            .ok_or_else(|| missing("Unicode MODULESTREAMNAME"))?,
        offset: offset.ok_or_else(|| missing("MODULEOFFSET"))?,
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
        "the VBA project's dir stream is malformed: {what}. The project may be \
         damaged; if Office opens it, save a copy from Office and read that"
    ))
}
