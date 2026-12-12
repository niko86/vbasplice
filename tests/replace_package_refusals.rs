//! The package rebuild's refusals: a zip container that `replace` cannot copy
//! entry by entry is refused with exit 4, and nothing is written. Each
//! container is a fixture package with the bytes that make the case changed
//! in place, at the offsets the zip APPNOTE gives and `src/rebuild.rs` reads.
//!
//! The refusal of a VBA project part stored by a method other than stored or
//! deflate is not here: the part is read, and so decompressed, before the
//! rebuild is reached, and the `zip` crate as this crate builds it reads only
//! those two methods, so `replace` says such a package is unreadable. It is
//! tested on the rebuild itself, in `src/rebuild.rs`.
//!
//! Every input is built by the fixture builder; none was saved by Office.

mod support;

use std::io::Cursor;
use std::path::PathBuf;

use support::binary::{exit_code, json, run};
use support::fixture::{Module, Package, Project, VBA_PROJECT_PART};
use vbasplice::{ErrorCode, replace};

const NEW: &[u8] = b"Attribute VB_Name = \"Module1\"\r\nOption Private Module\r\n";

fn package() -> Vec<u8> {
    Package::new(
        Project::new()
            .module(Module::document("ThisWorkbook"))
            .module(Module::procedural("Module1"))
            .build(),
    )
    .build()
}

fn u32_at(bytes: &[u8], at: usize) -> u32 {
    u32::from_le_bytes(bytes[at..at + 4].try_into().unwrap())
}

fn u16_at(bytes: &[u8], at: usize) -> usize {
    usize::from(u16::from_le_bytes([bytes[at], bytes[at + 1]]))
}

/// Where the end of central directory record starts: the fixture builder
/// writes no archive comment, so it is the last 22 bytes.
fn end_of_directory(bytes: &[u8]) -> usize {
    let end = bytes.len() - 22;
    assert_eq!(&bytes[end..end + 4], b"PK\x05\x06");
    end
}

/// Where the central directory record of the entry `name` starts.
fn central_record(bytes: &[u8], name: &str) -> usize {
    let mut archive = zip::ZipArchive::new(Cursor::new(bytes)).unwrap();
    let entry = archive.by_name(name).unwrap();
    usize::try_from(entry.central_header_start()).unwrap()
}

/// `package` with a Zip64 end of central directory record and its locator
/// between the central directory and the end record, both saying what the
/// end record says, as a writer that always writes Zip64 would leave it.
/// With `sentinels`, the end record's fields named there are set to what
/// they hold when the real value is in the Zip64 record: 8 and 10 the entry
/// counts, 12 the directory's size, 16 its offset.
fn with_zip64_end(package: &[u8], sentinels: &[usize]) -> Vec<u8> {
    let end = end_of_directory(package);
    let count = u64::from(u16::from_le_bytes([package[end + 10], package[end + 11]]));
    let size = u64::from(u32_at(package, end + 12));
    let offset = u64::from(u32_at(package, end + 16));

    let mut record = b"PK\x06\x06".to_vec();
    record.extend(44_u64.to_le_bytes());
    record.extend(45_u16.to_le_bytes());
    record.extend(45_u16.to_le_bytes());
    record.extend([0; 8]);
    for value in [count, count, size, offset] {
        record.extend(value.to_le_bytes());
    }
    let mut locator = b"PK\x06\x07".to_vec();
    locator.extend(0_u32.to_le_bytes());
    locator.extend(u64::try_from(end).unwrap().to_le_bytes());
    locator.extend(1_u32.to_le_bytes());

    let mut tail = package[end..].to_vec();
    for &field in sentinels {
        let width = if field < 12 { 2 } else { 4 };
        tail[field..field + width].fill(0xFF);
    }
    [&package[..end], &record, &locator, &tail].concat()
}

/// `package` with the field at `field` of the VBA project part's central
/// directory record, 20 its compressed size, 24 its size and 42 its local
/// header's offset, set to what it holds when the real value is in a Zip64
/// extended information extra field, and that field added to the record.
/// The directory grows by the field, and the end record says so.
fn with_zip64_field(package: &[u8], field: usize) -> Vec<u8> {
    let at = central_record(package, VBA_PROJECT_PART);
    let real = u64::from(u32_at(package, at + field));
    let extra = u16_at(package, at + 30);
    let mut zip64 = vec![0x01, 0x00, 0x08, 0x00];
    zip64.extend(real.to_le_bytes());

    let mut bytes = package.to_vec();
    bytes[at + field..at + field + 4].fill(0xFF);
    let grown = u16::try_from(extra + zip64.len()).unwrap();
    bytes[at + 30..at + 32].copy_from_slice(&grown.to_le_bytes());
    let into = at + 46 + u16_at(package, at + 28) + extra;
    bytes.splice(into..into, zip64.iter().copied());
    let end = end_of_directory(&bytes);
    let size = u32_at(&bytes, end + 12) + u32::try_from(zip64.len()).unwrap();
    bytes[end + 12..end + 16].copy_from_slice(&size.to_le_bytes());
    bytes
}

/// The write to `container`, refused, with `case` in what it says.
fn assert_refused(container: &[u8], case: &str) {
    let err = replace(container, "Module1", NEW).expect_err("the write must be refused");
    assert_eq!(err.code(), ErrorCode::Refused, "{err}");
    assert!(err.message().contains(case), "{err}");
    assert!(
        err.message().contains("copy entry by entry"),
        "the refusal says why: {err}"
    );
}

#[test]
fn the_containers_here_are_readable_and_the_plain_one_is_written() {
    let package = package();
    for container in [
        with_zip64_end(&package, &[8, 10, 12, 16]),
        with_zip64_end(&package, &[]),
        with_zip64_field(&package, 42),
    ] {
        let mut archive = zip::ZipArchive::new(Cursor::new(&container[..])).unwrap();
        assert!(
            archive.by_name(VBA_PROJECT_PART).is_ok(),
            "the zip crate reads what the rebuild refuses"
        );
    }

    assert!(replace(&package, "Module1", NEW).unwrap().changed);
}

#[test]
fn an_end_record_at_its_zip64_sentinels_is_refused() {
    let package = package();
    for sentinels in [&[8, 10][..], &[12], &[16], &[8, 10, 12, 16]] {
        let container = with_zip64_end(&package, sentinels);

        assert_refused(&container, "needs Zip64");
    }
}

#[test]
fn a_central_record_at_its_zip64_sentinels_is_refused() {
    let package = package();
    for field in [20, 24, 42] {
        let container = with_zip64_field(&package, field);

        assert_refused(&container, "needs Zip64");
        let err = replace(&container, "Module1", NEW).unwrap_err();
        assert!(
            !err.message().contains("holds more"),
            "{field}: refused for the record, not the end record: {err}"
        );
    }
}

#[test]
fn a_zip64_end_record_between_the_directory_and_the_end_record_is_refused() {
    let container = with_zip64_end(&package(), &[]);

    assert_refused(&container, "holds more than its directory says");
}

#[test]
fn an_entry_whose_local_header_is_not_where_its_directory_says_is_refused() {
    let container = with_local_header_moved(&package());

    assert_refused(&container, "not where its directory says");
}

/// `package` with the central directory record of an entry other than the
/// VBA project part saying its local header starts a byte later than it
/// does, so the reader, which reads only that part, still reads the package.
fn with_local_header_moved(package: &[u8]) -> Vec<u8> {
    let mut bytes = package.to_vec();
    let at = central_record(&bytes, "xl/worksheets/sheet1.xml");
    let moved = u32_at(&bytes, at + 42) + 1;
    bytes[at + 42..at + 46].copy_from_slice(&moved.to_le_bytes());
    bytes
}

/// A fresh directory of its own under Cargo's scratch directory for
/// integration tests, named for the test that uses it.
fn dir(name: &str) -> PathBuf {
    let path = PathBuf::from(env!("CARGO_TARGET_TMPDIR")).join(format!("refusals-{name}"));
    let _ = std::fs::remove_dir_all(&path);
    std::fs::create_dir_all(&path).unwrap();
    path
}

/// A container the rebuild refuses exits 4 and writes nothing: in place, the
/// file is as it was and nothing is left beside it; with `--out`, nothing is
/// at `--out`.
#[test]
fn a_put_to_a_container_the_rebuild_refuses_writes_nothing() {
    let package = package();
    for (name, input) in [
        ("zip64-end", with_zip64_end(&package, &[8, 10, 12, 16])),
        ("zip64-field", with_zip64_field(&package, 42)),
        ("more-than-the-directory", with_zip64_end(&package, &[])),
        ("local-header-moved", with_local_header_moved(&package)),
    ] {
        let dir = dir(name);
        let file = dir.join("Book1.xlsm");
        let source = dir.join("Module1.bas");
        let elsewhere = dir.join("never.xlsm");
        std::fs::write(&file, &input).unwrap();
        std::fs::write(&source, NEW).unwrap();
        let (file, source) = (file.to_str().unwrap(), source.to_str().unwrap());

        let in_place = run(&["put", file, "Module1", source, "--raw", "--json"]);
        let out = run(&[
            "put",
            file,
            "Module1",
            source,
            "--raw",
            "--json",
            "--out",
            elsewhere.to_str().unwrap(),
        ]);

        for out in [&in_place, &out] {
            assert_eq!(exit_code(out), 4, "{name}");
            assert_eq!(json(out)["error"]["code"], "refused", "{name}");
        }
        assert_eq!(std::fs::read(file).unwrap(), input, "{name}");
        assert!(!elsewhere.exists(), "{name}");
        assert_eq!(std::fs::read_dir(&dir).unwrap().count(), 2, "{name}");
    }
}
