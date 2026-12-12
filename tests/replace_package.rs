//! `replace` on a package: the VBA project part is written as a bare VBA
//! project is, and every other zip entry is copied as stored. The entries are
//! compared as raw records, local header, extra field, compressed bytes and
//! central directory record, not as what they decompress to, because "copied
//! raw" is a promise about the bytes.
//!
//! Every input is built by the fixture builder; none was saved by Office.

mod support;

use std::io::{Cursor, Read, Write};

use support::fixture::{Host, Module, Package, Project, Signature, VBA_PROJECT_PART};
use vbasplice::{ErrorCode, Opened, open, replace};

fn project() -> Project {
    Project::new()
        .module(Module::document("ThisWorkbook"))
        .module(Module::procedural("Module1").source(
            "Attribute VB_Name = \"Module1\"\r\nPublic Function Probe() As String\r\n    \
             Probe = \"old\"\r\nEnd Function\r\n",
        ))
}

const NEW: &[u8] = b"Attribute VB_Name = \"Module1\"\r\nPublic Function Probe() As String\r\n    \
                     Probe = \"new\"\r\nEnd Function\r\n";

/// One zip entry as the container stores it.
#[derive(Debug, PartialEq, Eq)]
struct Entry {
    name: String,
    /// The local header, its name and extra field, and the compressed bytes.
    local: Vec<u8>,
    /// The central directory record, with the local header's offset zeroed,
    /// since an entry after a rewritten one moves.
    central: Vec<u8>,
}

fn u16_at(bytes: &[u8], at: usize) -> usize {
    usize::from(u16::from_le_bytes([bytes[at], bytes[at + 1]]))
}

/// Every entry of the zip container `bytes`, in central directory order.
fn entries(bytes: &[u8]) -> Vec<Entry> {
    let mut archive = zip::ZipArchive::new(Cursor::new(bytes)).unwrap();
    (0..archive.len())
        .map(|index| {
            let entry = archive.by_index_raw(index).unwrap();
            let at = usize::try_from(entry.header_start()).unwrap();
            let data = at + 30 + u16_at(bytes, at + 26) + u16_at(bytes, at + 28);
            let end = data + usize::try_from(entry.compressed_size()).unwrap();
            let central = usize::try_from(entry.central_header_start()).unwrap();
            let length = 46
                + u16_at(bytes, central + 28)
                + u16_at(bytes, central + 30)
                + u16_at(bytes, central + 32);
            let mut record = bytes[central..central + length].to_vec();
            record[42..46].fill(0);
            Entry {
                name: entry.name().to_owned(),
                local: bytes[at..end].to_vec(),
                central: record,
            }
        })
        .collect()
}

/// The decompressed bytes of the entry `name` of `bytes`.
fn part(bytes: &[u8], name: &str) -> Vec<u8> {
    let mut archive = zip::ZipArchive::new(Cursor::new(bytes)).unwrap();
    let mut out = Vec::new();
    archive
        .by_name(name)
        .unwrap()
        .read_to_end(&mut out)
        .unwrap();
    out
}

/// Replace Module1's source in `package`, whose VBA project part is `vba`
/// and was built from `project`, and check what a package write promises:
/// the part holds what a bare write of the same project gives back, and
/// every other entry is the same raw record, in the same place.
fn assert_written(package: &[u8], vba: &str, project: &[u8]) {
    let bare = replace(project, "Module1", NEW).unwrap();

    let replaced = replace(package, "Module1", NEW).unwrap();

    assert!(replaced.changed);
    assert_eq!(replaced.module, bare.module);
    assert_eq!(replaced.dropped, bare.dropped);
    let output = replaced.bytes.expect("a change gives back bytes");
    assert_eq!(
        part(&output, vba),
        bare.bytes.unwrap(),
        "the part is written as a bare project is"
    );
    let (before, after) = (entries(package), entries(&output));
    assert_eq!(
        after.iter().map(|entry| &entry.name).collect::<Vec<_>>(),
        before.iter().map(|entry| &entry.name).collect::<Vec<_>>(),
        "every entry, in the order it was in"
    );
    for (old, new) in before.iter().zip(&after) {
        if old.name != vba {
            assert!(new == old, "{} is copied as stored", old.name);
        }
    }
    let Opened::VbaProject(mut written) = open(&output).unwrap() else {
        panic!("a VBA project");
    };
    let modules = written.modules().unwrap();
    assert_eq!(
        written.source(modules.find("Module1").unwrap()).unwrap(),
        NEW
    );
}

#[test]
fn an_xlsm_takes_the_new_source_in_its_vba_project_part_alone() {
    let project = project().build();
    let package = Package::new(project.clone()).build();

    assert_written(&package, VBA_PROJECT_PART, &project);
}

#[test]
fn an_xlsb_takes_the_new_source_in_its_vba_project_part_alone() {
    let project = project().build();
    let package = Package::new(project.clone()).host(Host::Xlsb).build();

    assert_written(&package, VBA_PROJECT_PART, &project);
}

#[test]
fn a_vba_project_part_found_elsewhere_by_relationship_is_the_one_written() {
    let project = project().build();
    let package = Package::new(project.clone())
        .vba_project_at("xl/macros/project.bin")
        .build();

    assert_written(&package, "xl/macros/project.bin", &project);
}

/// `package` rebuilt entry by entry, as Office might have stored it: each
/// entry with an extra field of padding, and its local and central headers'
/// flags carrying the deflate option bits. The `zip` crate writes neither,
/// and its raw copy keeps neither. The field's ID is one no one has
/// registered, since the crate writes Office's own growth hint (0xA220) only
/// under a feature this crate does not turn on; what is kept is any field,
/// whatever its ID.
fn as_office_might_store(package: &[u8]) -> Vec<u8> {
    let mut archive = zip::ZipArchive::new(Cursor::new(package)).unwrap();
    let mut writer = zip::ZipWriter::new(Cursor::new(Vec::new()));
    for index in 0..archive.len() {
        let mut entry = archive.by_index(index).unwrap();
        let mut bytes = Vec::new();
        entry.read_to_end(&mut bytes).unwrap();
        let mut options = zip::write::FullFileOptions::default()
            .compression_method(zip::CompressionMethod::Deflated);
        options.add_extra_data(0x8A8A, [0x80; 6], false).unwrap();
        writer.start_file(entry.name(), options).unwrap();
        writer.write_all(&bytes).unwrap();
    }
    let mut bytes = writer.finish().unwrap().into_inner();
    let headers: Vec<(usize, usize)> = {
        let mut archive = zip::ZipArchive::new(Cursor::new(&bytes[..])).unwrap();
        (0..archive.len())
            .map(|index| {
                let entry = archive.by_index_raw(index).unwrap();
                (
                    usize::try_from(entry.header_start()).unwrap(),
                    usize::try_from(entry.central_header_start()).unwrap(),
                )
            })
            .collect()
    };
    for (local, central) in headers {
        bytes[local + 6] |= 0x06;
        bytes[central + 8] |= 0x06;
    }
    bytes
}

#[test]
fn an_untouched_entry_keeps_its_extra_field_and_its_flags() {
    let project = project().build();
    let package = as_office_might_store(&Package::new(project.clone()).build());
    assert!(
        entries(&package)
            .iter()
            .all(|entry| entry.local[6] & 0x06 == 0x06),
        "the input carries what is to be kept"
    );

    assert_written(&package, VBA_PROJECT_PART, &project);
}

/// `package` rebuilt as a writer that cannot seek stores it: every entry's
/// sizes and CRC in a data descriptor after its bytes.
fn with_data_descriptors(package: &[u8]) -> Vec<u8> {
    let mut archive = zip::ZipArchive::new(Cursor::new(package)).unwrap();
    let mut writer = zip::ZipWriter::new_stream(Vec::new());
    for index in 0..archive.len() {
        let mut entry = archive.by_index(index).unwrap();
        let mut bytes = Vec::new();
        entry.read_to_end(&mut bytes).unwrap();
        let options = zip::write::SimpleFileOptions::default()
            .compression_method(zip::CompressionMethod::Deflated);
        writer.start_file(entry.name(), options).unwrap();
        writer.write_all(&bytes).unwrap();
    }
    writer.finish().unwrap().into_inner()
}

#[test]
fn a_package_whose_entries_carry_data_descriptors_is_written() {
    let project = project().build();
    let package = with_data_descriptors(&Package::new(project.clone()).build());
    assert!(
        entries(&package)
            .iter()
            .all(|entry| entry.local[6] & 0x08 == 0x08),
        "the input carries data descriptors"
    );

    assert_written(&package, VBA_PROJECT_PART, &project);
}

#[test]
fn the_same_source_again_writes_nothing() {
    let project = project();
    let package = Package::new(project.build()).build();
    let stored = project.source_of(1);

    let replaced = replace(&package, "Module1", &stored).unwrap();

    assert!(!replaced.changed);
    assert_eq!(replaced.bytes, None);
}

fn refusal(package: &[u8]) -> vbasplice::Error {
    replace(package, "Module1", NEW).expect_err("the write must be refused")
}

#[test]
fn a_signed_package_is_refused_naming_its_signature_parts() {
    let project = project().build();
    let once = Package::new(project.clone()).signed().build();
    let thrice = Package::new(project)
        .signed()
        .signed_with(Signature::Agile)
        .signed_with(Signature::V3)
        .build();

    let err = refusal(&once);
    assert_eq!(err.code(), ErrorCode::Refused, "{err}");
    assert!(
        err.message().contains("xl/vbaProjectSignature.bin"),
        "{err}"
    );

    let err = refusal(&thrice);
    assert_eq!(err.code(), ErrorCode::Refused, "{err}");
    for name in [
        "xl/vbaProjectSignature.bin",
        "xl/vbaProjectSignatureAgile.bin",
        "xl/vbaProjectSignatureV3.bin",
    ] {
        assert!(err.message().contains(name), "{name}: {err}");
    }
}

#[test]
fn word_and_powerpoint_packages_are_refused_as_not_yet_proved() {
    for host in [Host::Docm, Host::Pptm] {
        let package = Package::new(project().build()).host(host).build();

        let err = refusal(&package);

        assert_eq!(err.code(), ErrorCode::Refused, "{host:?}: {err}");
        assert!(err.message().contains("not yet proved"), "{host:?}: {err}");
        assert!(
            err.message().contains(host.content_type()),
            "{host:?}: {err}"
        );
    }
}

#[test]
fn a_package_with_no_vba_project_is_not_found_and_says_so() {
    let package = Package::without_vba_project().build();

    let err = refusal(&package);

    assert_eq!(err.code(), ErrorCode::NotFound, "{err}");
    assert!(err.message().contains("no VBA project"), "{err}");
}
