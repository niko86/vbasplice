//! A package's zip container, rebuilt with one entry's bytes replaced and
//! every other entry copied exactly as stored.
//!
//! This is xlsplice's raw-entry rebuild (`Package::rebuild` in its
//! `src/package.rs`, at revision 74e56a2), copied and adapted as #12 decides
//! (decision 18) rather than shared through a crate. What it keeps from
//! xlsplice: every entry stays in the order the container holds it, the
//! replaced entry keeps its place and what its own entry carried, its method
//! and timestamp among them, and the rebuild gives back bytes and touches no
//! disk.
//!
//! What it changes is how an untouched entry is copied. xlsplice copies each
//! with the `zip` crate's raw copy, which keeps the compressed bytes, method,
//! CRC and timestamp but writes a local header of its own: it drops the
//! extra field (on files Excel saved, growth-hint padding), clears the
//! deflate option bits of the flags, and moves a data descriptor's sizes into
//! the header. xlsplice's ADR-0001 records that as a known deviation, and
//! names the way past it: a writer over the crate's entry offsets. #60 asks
//! for every other entry byte-identical as stored, so this is that writer.
//! The crate reads the container and says where each entry lies, and the
//! bytes are copied from there:
//!
//! - an untouched entry's local record, its header, name, extra field,
//!   compressed bytes and any data descriptor, byte for byte;
//! - the replaced entry's own local header, with its CRC and sizes set and
//!   its data descriptor flag cleared, then the new bytes, compressed by the
//!   entry's own method, with no data descriptor after them;
//! - each central directory record, with the offset of its local header set,
//!   and the replaced entry's CRC, sizes and flag as in its local header;
//! - the end of central directory record and the archive comment, with the
//!   directory's size and offset set.
//!
//! A container that needs Zip64 to say where its entries are, which Office
//! writes only past 4 GiB, is refused rather than half understood.

use std::io::{Cursor, Read, Write};
use std::ops::Range;

use zip::write::SimpleFileOptions;
use zip::{CompressionMethod, ZipArchive, ZipWriter};

use crate::error::{Error, Result};

/// The signature of the end of central directory record.
const END_OF_DIRECTORY: [u8; 4] = *b"PK\x05\x06";

/// The length of the end of central directory record before its comment.
const END_OF_DIRECTORY_LENGTH: usize = 22;

/// The signatures of a local header and of a central directory record.
const LOCAL_HEADER: [u8; 4] = *b"PK\x03\x04";
const CENTRAL_HEADER: [u8; 4] = *b"PK\x01\x02";

/// The general purpose flag that puts an entry's CRC and sizes in a data
/// descriptor after its bytes.
const DATA_DESCRIPTOR: u16 = 0x0008;

/// What a 2- or 4-byte field holds when the real value is in a Zip64 record.
const ZIP64_COUNT: usize = 0xFFFF;
const ZIP64_FIELD: usize = 0xFFFF_FFFF;

/// One entry, where the container holds it.
struct Entry {
    name: String,
    method: CompressionMethod,
    /// Where its local header starts.
    local: usize,
    /// Its central directory record.
    central: Range<usize>,
}

/// The bytes of the zip container `bytes`, with the entry named `part`
/// holding `content` and every other entry copied as stored.
pub(crate) fn rebuild(bytes: &[u8], part: &str, content: &[u8]) -> Result<Vec<u8>> {
    let end = end_of_directory(bytes)?;
    let count = u16_at(bytes, end + 10)?;
    let size = u32_at(bytes, end + 12)?;
    let directory = u32_at(bytes, end + 16)?;
    if count == ZIP64_COUNT || [size, directory].contains(&ZIP64_FIELD) || directory + size != end {
        return Err(unwritable(
            "needs Zip64, or holds more than its directory says",
        ));
    }
    let entries = entries(bytes)?;
    // The local records in the order they lie in, which is the order they
    // are written back in.
    let mut order: Vec<usize> = (0..entries.len()).collect();
    order.sort_by_key(|&index| entries[index].local);
    let start = order
        .first()
        .map_or(directory, |&first| entries[first].local);

    // Whatever comes before the first entry, which in a package is nothing.
    let mut out = bytes[..start].to_vec();
    let mut offsets = vec![0; entries.len()];
    let mut replaced = None;
    for (n, &index) in order.iter().enumerate() {
        let entry = &entries[index];
        let next = order
            .get(n + 1)
            .map_or(directory, |&next| entries[next].local);
        offsets[index] = out.len();
        if entry.name != part {
            out.extend_from_slice(&bytes[entry.local..next]);
            continue;
        }
        let (crc, compressed) = compress(content, entry.method, part)?;
        let header = 30 + u16_at(bytes, entry.local + 26)? + u16_at(bytes, entry.local + 28)?;
        let mut local = bytes[entry.local..entry.local + header].to_vec();
        let flags = u16::from_le_bytes([local[6], local[7]]) & !DATA_DESCRIPTOR;
        local[6..8].copy_from_slice(&flags.to_le_bytes());
        set_sizes(&mut local, 14, crc, compressed.len(), content.len())?;
        replaced = Some((index, flags, crc, compressed.len()));
        out.extend(local);
        out.extend(compressed);
    }
    let Some((target, flags, crc, compressed)) = replaced else {
        return Err(Error::internal(format!(
            "the package holds no entry {part} to write the VBA project to"
        )));
    };

    let directory_at = out.len();
    for (index, entry) in entries.iter().enumerate() {
        let mut record = bytes[entry.central.clone()].to_vec();
        if index == target {
            record[8..10].copy_from_slice(&flags.to_le_bytes());
            set_sizes(&mut record, 16, crc, compressed, content.len())?;
        }
        set_u32(&mut record, 42, offsets[index])?;
        out.extend(record);
    }
    let mut tail = bytes[end..].to_vec();
    set_u32(&mut tail, 12, out.len() - directory_at)?;
    set_u32(&mut tail, 16, directory_at)?;
    out.extend(tail);
    Ok(out)
}

/// Every entry of the container, in the order of its central directory, as
/// the `zip` crate reads it.
///
/// The reader opened this same container before the rebuild was reached, so
/// opening it again cannot fail on anything the input holds, and a failure
/// there is a bug. Reading an entry can: the reader read only the VBA project
/// part, and `by_index_raw` reads each entry's local header where the
/// directory says it starts, failing when no local header is there, before
/// the check below can say so. That failure is the same refusal.
fn entries(bytes: &[u8]) -> Result<Vec<Entry>> {
    let mut archive = ZipArchive::new(Cursor::new(bytes))
        .map_err(|err| Error::internal(format!("the package cannot be read again: {err}")))?;
    let misplaced = || unwritable("has an entry that is not where its directory says");
    (0..archive.len())
        .map(|index| {
            let entry = archive.by_index_raw(index).map_err(|_| misplaced())?;
            let local = to_usize(entry.header_start())?;
            let at = to_usize(entry.central_header_start())?;
            if bytes.get(local..local + 4) != Some(&LOCAL_HEADER[..])
                || bytes.get(at..at + 4) != Some(&CENTRAL_HEADER[..])
            {
                return Err(misplaced());
            }
            let length =
                46 + u16_at(bytes, at + 28)? + u16_at(bytes, at + 30)? + u16_at(bytes, at + 32)?;
            if [20, 24, 42]
                .iter()
                .any(|field| u32_at(bytes, at + field).ok() == Some(ZIP64_FIELD))
            {
                return Err(unwritable("needs Zip64"));
            }
            Ok(Entry {
                name: entry.name().to_owned(),
                method: entry.compression(),
                local,
                central: at..at + length,
            })
        })
        .collect()
}

/// `content` compressed by `method`, as the `zip` crate compresses an entry,
/// and its CRC. Only the two methods Office writes are written.
fn compress(content: &[u8], method: CompressionMethod, part: &str) -> Result<(u32, Vec<u8>)> {
    if !matches!(
        method,
        CompressionMethod::Stored | CompressionMethod::Deflated
    ) {
        return Err(unwritable(&format!(
            "stores {part} by compression method {method}, which vbasplice does not write"
        )));
    }
    let failed = |err: &dyn std::fmt::Display| {
        Error::internal(format!("the new {part} cannot be compressed: {err}"))
    };
    let mut writer = ZipWriter::new(Cursor::new(Vec::new()));
    writer
        .start_file(
            part,
            SimpleFileOptions::default().compression_method(method),
        )
        .map_err(|err| failed(&err))?;
    writer.write_all(content).map_err(|err| failed(&err))?;
    let container = writer.finish().map_err(|err| failed(&err))?.into_inner();
    let mut archive = ZipArchive::new(Cursor::new(container)).map_err(|err| failed(&err))?;
    let mut entry = archive.by_index_raw(0).map_err(|err| failed(&err))?;
    let mut compressed = Vec::new();
    entry
        .read_to_end(&mut compressed)
        .map_err(|err| failed(&err))?;
    Ok((entry.crc32(), compressed))
}

/// Where the end of central directory record starts: the last signature of
/// one whose comment runs exactly to the end of `bytes`.
fn end_of_directory(bytes: &[u8]) -> Result<usize> {
    let last = bytes.len().checked_sub(END_OF_DIRECTORY_LENGTH);
    let found = last.and_then(|last| {
        (0..=last)
            .rev()
            .take(usize::from(u16::MAX) + 1)
            .find(|&at| {
                bytes[at..at + 4] == END_OF_DIRECTORY
                    && u16_at(bytes, at + 20)
                        .is_ok_and(|comment| at + END_OF_DIRECTORY_LENGTH + comment == bytes.len())
            })
    });
    found.ok_or_else(|| unwritable("has no end of central directory record where it should"))
}

/// Set the CRC and the compressed and uncompressed sizes, which sit together
/// from `at` in a local header and in a central directory record.
fn set_sizes(record: &mut [u8], at: usize, crc: u32, compressed: usize, size: usize) -> Result<()> {
    record[at..at + 4].copy_from_slice(&crc.to_le_bytes());
    set_u32(record, at + 4, compressed)?;
    set_u32(record, at + 8, size)
}

fn set_u32(record: &mut [u8], at: usize, value: usize) -> Result<()> {
    let value = u32::try_from(value)
        .ok()
        .filter(|_| value != ZIP64_FIELD)
        .ok_or_else(|| unwritable("would need Zip64 once written"))?;
    record[at..at + 4].copy_from_slice(&value.to_le_bytes());
    Ok(())
}

fn u16_at(bytes: &[u8], at: usize) -> Result<usize> {
    match bytes.get(at..at + 2) {
        Some(&[low, high]) => Ok(usize::from(u16::from_le_bytes([low, high]))),
        _ => Err(unwritable("ends inside a record")),
    }
}

fn u32_at(bytes: &[u8], at: usize) -> Result<usize> {
    match bytes.get(at..at + 4) {
        Some(&[a, b, c, d]) => to_usize(u64::from(u32::from_le_bytes([a, b, c, d]))),
        _ => Err(unwritable("ends inside a record")),
    }
}

fn to_usize(value: u64) -> Result<usize> {
    usize::try_from(value).map_err(|_| unwritable("is larger than this machine can hold"))
}

/// A package whose container a write will not go into, and `why`.
fn unwritable(why: &str) -> Error {
    Error::refused(format!(
        "the package's zip container {why}, and vbasplice writes only a container it can \
         copy entry by entry, as Office saves one; save a copy from Office and put to that"
    ))
}

#[cfg(test)]
mod tests {
    //! The tests of xlsplice's rebuild that reach what `replace` cannot,
    //! adapted: a package `replace` is handed always holds its parts in the
    //! fixture builder's order, deflated, with no comment. Its tests of
    //! removed and created parts are left behind with the code they tested,
    //! and its test that a rebuild reads nothing twice has no memo here to
    //! hold to.

    use super::*;

    /// Three parts, in an order nobody would have sorted them into, because
    /// container order is a promise.
    const PARTS: [(&str, &str); 3] = [
        ("xl/workbook.xml", "<workbook/>"),
        ("[Content_Types].xml", "<Types/>"),
        ("xl/worksheets/sheet1.xml", "<worksheet/>"),
    ];

    /// A container holding [`PARTS`], each by `method`, with `comment`.
    fn container(method: CompressionMethod, comment: &str) -> Vec<u8> {
        let mut writer = ZipWriter::new(Cursor::new(Vec::new()));
        for (part, text) in PARTS {
            let options = SimpleFileOptions::default().compression_method(method);
            writer.start_file(part, options).unwrap();
            writer.write_all(text.as_bytes()).unwrap();
        }
        writer.set_comment(comment).unwrap();
        writer.finish().unwrap().into_inner()
    }

    /// What a container holds, in the order it holds it, each part with its
    /// method.
    fn parts_of(bytes: &[u8]) -> Vec<(String, CompressionMethod, String)> {
        let mut archive = ZipArchive::new(Cursor::new(bytes)).unwrap();
        (0..archive.len())
            .map(|index| {
                let mut entry = archive.by_index(index).unwrap();
                let mut text = String::new();
                entry.read_to_string(&mut text).unwrap();
                (entry.name().to_owned(), entry.compression(), text)
            })
            .collect()
    }

    #[test]
    fn a_replaced_part_carries_the_new_bytes_and_keeps_its_place() {
        let bytes = container(CompressionMethod::Deflated, "");

        let rebuilt = rebuild(&bytes, "[Content_Types].xml", b"<Types count=\"1\"/>").unwrap();

        assert_eq!(
            parts_of(&rebuilt)
                .into_iter()
                .map(|(part, _, text)| (part, text))
                .collect::<Vec<_>>(),
            [
                ("xl/workbook.xml".to_owned(), "<workbook/>".to_owned()),
                (
                    "[Content_Types].xml".to_owned(),
                    "<Types count=\"1\"/>".to_owned()
                ),
                (
                    "xl/worksheets/sheet1.xml".to_owned(),
                    "<worksheet/>".to_owned()
                ),
            ],
            "every part, in the order it was in"
        );
    }

    #[test]
    fn a_part_stored_without_compression_is_written_back_so() {
        let bytes = container(CompressionMethod::Stored, "");

        let rebuilt = rebuild(&bytes, "xl/workbook.xml", b"<workbook a=\"1\"/>").unwrap();

        assert!(
            parts_of(&rebuilt)
                .iter()
                .all(|(_, method, _)| *method == CompressionMethod::Stored)
        );
        assert_eq!(parts_of(&rebuilt)[0].2, "<workbook a=\"1\"/>");
    }

    #[test]
    fn the_archive_comment_is_kept() {
        let bytes = container(CompressionMethod::Deflated, "kept");

        let rebuilt = rebuild(&bytes, "xl/workbook.xml", b"<workbook a=\"1\"/>").unwrap();

        assert!(rebuilt.ends_with(b"kept"));
        assert_eq!(
            ZipArchive::new(Cursor::new(&rebuilt[..]))
                .unwrap()
                .comment(),
            b"kept"
        );
    }

    /// `replace` cannot reach this: it reads the VBA project part, and so
    /// decompresses it, before the rebuild, and the crate as built here
    /// reads only stored and deflate, so such a package is unreadable first.
    /// The rebuild reads entries raw, so here it is reached.
    #[test]
    fn a_part_stored_by_a_method_office_does_not_write_is_refused() {
        let mut bytes = container(CompressionMethod::Stored, "");
        let central = {
            let mut archive = ZipArchive::new(Cursor::new(&bytes[..])).unwrap();
            let entry = archive.by_index_raw(0).unwrap();
            assert_eq!(entry.name(), "xl/workbook.xml");
            assert_eq!(entry.header_start(), 0);
            usize::try_from(entry.central_header_start()).unwrap()
        };
        // 12 is bzip2, which this crate's `zip` is built without.
        bytes[8..10].copy_from_slice(&12_u16.to_le_bytes());
        bytes[central + 10..central + 12].copy_from_slice(&12_u16.to_le_bytes());

        let err = rebuild(&bytes, "xl/workbook.xml", b"<workbook a=\"1\"/>").unwrap_err();

        assert_eq!(err.code(), crate::ErrorCode::Refused, "{err}");
        assert!(
            err.message()
                .contains("stores xl/workbook.xml by compression method"),
            "{err}"
        );
    }

    #[test]
    fn writing_the_bytes_a_part_already_holds_gives_back_the_container_it_was() {
        let bytes = container(CompressionMethod::Deflated, "");

        assert_eq!(
            rebuild(&bytes, "xl/workbook.xml", b"<workbook/>").unwrap(),
            bytes
        );
    }
}
