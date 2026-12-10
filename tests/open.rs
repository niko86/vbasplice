//! Getting from bytes to an opened VBA project, at the library seam: what the
//! bytes are is decided by their first four, a package reaches its VBA
//! project by relationship, and every container is opened under strict
//! validation, with no fallback.
//!
//! Every input is built here or by the fixture builder; none was saved by
//! Office.

mod support;

use std::io::{Cursor, Read, Write};

use cfb::CompoundFile;
use support::fixture::{Module, Package, Project};
use vbasplice::{ErrorCode, Opened, VbaProject, open};

fn project() -> Project {
    Project::new()
        .module(Module::document("ThisWorkbook"))
        .module(Module::procedural("Module1"))
}

/// The stream at `path` in the compound file `bytes`, read by `cfb` alone:
/// what the opened project must agree with.
fn stream_in(bytes: &[u8], path: &str) -> Vec<u8> {
    let mut file = CompoundFile::open(Cursor::new(bytes)).unwrap();
    let mut stream = Vec::new();
    file.open_stream(path)
        .unwrap()
        .read_to_end(&mut stream)
        .unwrap();
    stream
}

fn vba_project(bytes: &[u8]) -> VbaProject {
    match open(bytes) {
        Ok(Opened::VbaProject(project)) => project,
        other => panic!("expected a VBA project, got {other:?}"),
    }
}

#[test]
fn a_vba_project_given_on_its_own_opens_from_no_part() {
    let bytes = project().build();

    let mut opened = vba_project(&bytes);

    assert_eq!(opened.part(), None);
    assert_eq!(
        opened.stream("VBA/dir").unwrap(),
        stream_in(&bytes, "/VBA/dir")
    );
}

fn error(bytes: &[u8]) -> vbasplice::Error {
    open(bytes).expect_err("these bytes must not open")
}

#[test]
fn bytes_that_begin_as_neither_container_does_are_unreadable() {
    for (what, bytes) in [
        ("nothing", &b""[..]),
        ("text", b"Attribute VB_Name = \"Module1\"\r\n"),
        ("three bytes of a zip", b"PK\x03"),
        (
            "an empty zip",
            b"PK\x05\x06\0\0\0\0\0\0\0\0\0\0\0\0\0\0\0\0\0\0",
        ),
    ] {
        let err = error(bytes);
        assert_eq!(err.code(), ErrorCode::Unreadable, "{what}");
        assert!(
            err.message()
                .contains("neither a package nor a VBA project"),
            "{what}: {}",
            err.message()
        );
    }
}

/// A VBA project whose header breaks [MS-CFB] 2.2 in a way `cfb`'s permissive
/// open repairs: a version 3 file's count of directory sectors must be zero.
fn with_directory_sectors_counted(mut bytes: Vec<u8>) -> Vec<u8> {
    assert_eq!(bytes[0x1A], 3, "the fixture is a version 3 compound file");
    bytes[0x28..0x2C].copy_from_slice(&1u32.to_le_bytes());
    bytes
}

#[test]
fn a_compound_file_strict_validation_refuses_is_unreadable_though_a_permissive_open_would_take_it()
{
    let bytes = with_directory_sectors_counted(project().build());
    assert!(
        CompoundFile::open(Cursor::new(&bytes)).is_ok(),
        "a permissive open repairs this, so only strict validation refuses it"
    );

    let err = error(&bytes);

    assert_eq!(err.code(), ErrorCode::Unreadable);
    assert!(
        err.message().contains("directory sectors"),
        "{}",
        err.message()
    );
}

#[test]
fn a_truncated_compound_file_is_unreadable() {
    let bytes = project().build();

    for length in [4, 511, bytes.len() / 2] {
        assert_eq!(
            error(&bytes[..length]).code(),
            ErrorCode::Unreadable,
            "{length} bytes"
        );
    }
}

/// A compound file holding `entries`, each a storage (no bytes) or a stream,
/// made in the order given.
fn compound_file(entries: &[(&str, Option<&[u8]>)]) -> Vec<u8> {
    let mut file =
        CompoundFile::create_with_version(cfb::Version::V3, Cursor::new(Vec::new())).unwrap();
    for (path, bytes) in entries {
        match bytes {
            None => file.create_storage(path).unwrap(),
            Some(bytes) => file.create_stream(path).unwrap().write_all(bytes).unwrap(),
        }
    }
    file.flush().unwrap();
    file.into_inner().into_inner()
}

#[test]
fn the_vba_storage_is_found_whatever_its_case() {
    let bytes = compound_file(&[
        (
            "/PROJECT",
            Some(b"ID=\"{0F1C7DE5-0000-4000-8000-000000000001}\"\r\n"),
        ),
        ("/vba", None),
        ("/vba/dir", Some(&[0x80, 0x81])),
    ]);

    let mut opened = vba_project(&bytes);

    assert_eq!(opened.stream("VBA/dir").unwrap(), [0x80, 0x81]);
}

#[test]
fn a_compound_file_with_no_vba_storage_at_its_root_is_refused_as_a_legacy_format() {
    for (what, bytes) in [
        (
            "a legacy workbook",
            compound_file(&[
                ("/Workbook", Some(&[0x80; 16])),
                ("/_VBA_PROJECT_CUR", None),
                ("/_VBA_PROJECT_CUR/VBA", None),
                ("/_VBA_PROJECT_CUR/VBA/dir", Some(&[0x80])),
            ]),
        ),
        (
            "a legacy document",
            compound_file(&[
                ("/WordDocument", Some(&[0x80; 16])),
                ("/Macros", None),
                ("/Macros/VBA", None),
            ]),
        ),
        ("an empty compound file", compound_file(&[])),
    ] {
        let err = error(&bytes);
        assert_eq!(err.code(), ErrorCode::Refused, "{what}");
        assert!(
            err.message()
                .contains("legacy formats are not supported yet"),
            "{what}: {}",
            err.message()
        );
    }
}

#[test]
fn an_encrypted_package_is_refused_as_encrypted_rather_than_as_legacy() {
    let bytes = compound_file(&[
        ("/EncryptionInfo", Some(&[0x80; 16])),
        ("/EncryptedPackage", Some(&[0x80; 16])),
    ]);

    let err = error(&bytes);

    assert_eq!(err.code(), ErrorCode::Refused);
    assert!(err.message().contains("encrypted"), "{}", err.message());
    assert!(!err.message().contains("legacy"), "{}", err.message());
}

#[test]
fn a_package_opens_to_the_vba_project_its_relationship_names() {
    let project = project().build();

    for (part, package) in [
        ("xl/vbaProject.bin", Package::new(project.clone())),
        (
            "xl/macros/project.bin",
            Package::new(project.clone()).vba_project_at("xl/macros/project.bin"),
        ),
    ] {
        let mut opened = vba_project(&package.build());

        assert_eq!(opened.part(), Some(part));
        assert_eq!(
            opened.stream("PROJECT").unwrap(),
            stream_in(&project, "/PROJECT"),
            "{part}"
        );
    }
}

#[test]
fn a_package_with_no_vba_project_opens_to_no_vba_project() {
    let bytes = Package::without_vba_project().build();

    assert!(matches!(open(&bytes), Ok(Opened::NoVbaProject)));
}

#[test]
fn a_vba_project_at_the_usual_path_that_no_relationship_names_is_not_the_packages() {
    let bytes = Package::without_vba_project()
        .part("xl/vbaProject.bin", &project().build())
        .build();

    assert!(matches!(open(&bytes), Ok(Opened::NoVbaProject)));
}

/// `package` with each part passed through `change`, which may drop it.
fn rezip(package: &[u8], change: impl Fn(&str, Vec<u8>) -> Option<Vec<u8>>) -> Vec<u8> {
    let mut archive = zip::ZipArchive::new(Cursor::new(package)).unwrap();
    let mut parts = Vec::new();
    for index in 0..archive.len() {
        let mut entry = archive.by_index(index).unwrap();
        let name = entry.name().to_owned();
        let mut bytes = Vec::new();
        entry.read_to_end(&mut bytes).unwrap();
        if let Some(bytes) = change(&name, bytes) {
            parts.push((name, bytes));
        }
    }
    let parts: Vec<(&str, &[u8])> = parts
        .iter()
        .map(|(name, bytes)| (name.as_str(), bytes.as_slice()))
        .collect();
    zip_of(&parts)
}

/// The plain package, with its VBA project part's bytes replaced.
fn with_vba_project_part(bytes: Vec<u8>) -> Vec<u8> {
    Package::new(bytes).build()
}

#[test]
fn a_package_that_breaks_on_the_way_to_its_vba_project_is_unreadable() {
    let package = Package::new(project().build()).build();
    let legacy = compound_file(&[("/Workbook", Some(&[0x80; 16]))]);

    for (what, bytes, names) in [
        ("truncated", package[..package.len() / 2].to_vec(), "zip"),
        (
            "a zip that is not a package",
            rezip(&package, |name, bytes| {
                (name != "_rels/.rels").then_some(bytes)
            }),
            "main document",
        ),
        (
            "relationships that are not XML",
            rezip(&package, |name, bytes| {
                Some(match name {
                    "xl/_rels/workbook.xml.rels" => b"<Relationships>".to_vec(),
                    _ => bytes,
                })
            }),
            "xl/_rels/workbook.xml.rels",
        ),
        (
            "the VBA project part missing",
            rezip(&package, |name, bytes| {
                (name != "xl/vbaProject.bin").then_some(bytes)
            }),
            "xl/vbaProject.bin",
        ),
        (
            "a VBA project part only a permissive open would take",
            with_vba_project_part(with_directory_sectors_counted(project().build())),
            "xl/vbaProject.bin",
        ),
        (
            "a VBA project part that is text",
            with_vba_project_part(b"Attribute VB_Name = \"Module1\"\r\n".to_vec()),
            "xl/vbaProject.bin",
        ),
        (
            "a VBA project part with no VBA storage",
            with_vba_project_part(legacy.clone()),
            "xl/vbaProject.bin",
        ),
    ] {
        let err = error(&bytes);
        assert_eq!(
            err.code(),
            ErrorCode::Unreadable,
            "{what}: {}",
            err.message()
        );
        assert!(err.message().contains(names), "{what}: {}", err.message());
    }
}

#[test]
fn every_fixture_project_opens_on_its_own_and_in_a_package() {
    for (name, project) in support::fixture::projects() {
        let bytes = project.build();

        assert_eq!(vba_project(&bytes).part(), None, "{name}");
        let in_package = Package::new(bytes).build();
        assert_eq!(
            vba_project(&in_package).part(),
            Some("xl/vbaProject.bin"),
            "{name}"
        );
    }
}

#[test]
fn every_fixture_package_opens_to_a_vba_project_unless_it_has_none() {
    for (name, package) in support::fixture::packages() {
        let opened = open(&package.build()).unwrap_or_else(|err| panic!("{name}: {err}"));

        assert_eq!(
            matches!(opened, Opened::NoVbaProject),
            name == "no VBA project",
            "{name}: {opened:?}"
        );
    }
}

/// A zip container holding `parts`, as they are.
fn zip_of(parts: &[(&str, &[u8])]) -> Vec<u8> {
    let mut out = zip::ZipWriter::new(Cursor::new(Vec::new()));
    for (name, bytes) in parts {
        out.start_file(*name, zip::write::SimpleFileOptions::default())
            .unwrap();
        out.write_all(bytes).unwrap();
    }
    out.finish().unwrap().into_inner()
}

#[test]
fn a_package_with_its_main_part_outside_xl_reaches_its_vba_project_the_same_way() {
    let project = project().build();
    let bytes = zip_of(&[
        (
            "_rels/.rels",
            br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="/word/document.xml"/></Relationships>"#,
        ),
        ("word/document.xml", b"<w:document xmlns:w=\"urn:w\"/>"),
        (
            "word/_rels/document.xml.rels",
            br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId9" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/></Relationships>"#,
        ),
        ("word/vbaProject.bin", &project),
    ]);

    let mut opened = vba_project(&bytes);

    assert_eq!(opened.part(), Some("word/vbaProject.bin"));
    assert_eq!(
        opened.stream("PROJECT").unwrap(),
        stream_in(&project, "/PROJECT")
    );
}

#[test]
fn a_part_is_found_and_named_as_stored_whatever_the_case_its_relationship_spells_it_in() {
    let bytes = rezip(&Package::new(project().build()).build(), |name, bytes| {
        Some(match name {
            "xl/_rels/workbook.xml.rels" => String::from_utf8(bytes)
                .unwrap()
                .replace(r#"Target="vbaProject.bin""#, r#"Target="VBAProject.BIN""#)
                .into_bytes(),
            _ => bytes,
        })
    });

    // The part is named as the container holds it, not as it was asked for.
    assert_eq!(vba_project(&bytes).part(), Some("xl/vbaProject.bin"));
}

#[test]
fn a_stream_the_vba_project_does_not_hold_is_not_found() {
    let mut opened = vba_project(&project().build());

    let err = opened.stream("VBA/NoSuchModule").unwrap_err();

    assert_eq!(err.code(), ErrorCode::NotFound, "{}", err.message());
    assert!(
        err.message().contains("VBA/NoSuchModule"),
        "{}",
        err.message()
    );
}

#[test]
fn a_strict_open_xml_package_without_macros_opens_to_no_vba_project() {
    let bytes = zip_of(&[
        (
            "_rels/.rels",
            br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://purl.oclc.org/ooxml/officeDocument/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>"#,
        ),
        ("xl/workbook.xml", b"<workbook xmlns=\"urn:x\"/>"),
    ]);

    assert!(matches!(open(&bytes), Ok(Opened::NoVbaProject)));
}
