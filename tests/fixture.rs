//! The fixture builder (`support/fixture.rs`), held to what [MS-OVBA] and
//! [MS-CFB] say a VBA project is, by reading what it builds with nothing of
//! its own: `cfb`'s strict open for the container, the public decompressor,
//! and a generic `dir` record walker written here.
//!
//! The walker knows one thing about `dir` beyond `Id`, `Size`, data: that
//! `PROJECTVERSION` (0x0009) has two bytes its `Size` does not count. Every
//! record must end exactly where the next begins, and the last must be the
//! terminator 0x0010 at the very end, so a `Size` the builder got wrong shows
//! as a walk that fails.

mod support;

use std::io::{Cursor, Read};

use cfb::CompoundFile;
use vbasplice::compression::decompress;

use support::fixture::{Module, Package, Project, Reference};

/// `PROJECT`, which is MBCS text: as lines, where the fixture keeps to ASCII.
fn project_lines(file: &mut CompoundFile<Cursor<Vec<u8>>>) -> Vec<String> {
    String::from_utf8(stream(file, "/PROJECT"))
        .expect("an ASCII PROJECT stream")
        .split("\r\n")
        .map(str::to_owned)
        .collect()
}

/// A record of `dir`: its `Id` and its data.
type Record = (u16, Vec<u8>);

/// Open a VBA project the way the reader will: strictly, refusing anything
/// `cfb` would have to repair.
fn open(bytes: Vec<u8>) -> CompoundFile<Cursor<Vec<u8>>> {
    CompoundFile::open_strict(Cursor::new(bytes))
        .unwrap_or_else(|err| panic!("the fixture must open under strict validation: {err}"))
}

fn stream(file: &mut CompoundFile<Cursor<Vec<u8>>>, path: &str) -> Vec<u8> {
    let mut bytes = Vec::new();
    file.open_stream(path)
        .unwrap_or_else(|err| panic!("{path} must be a stream: {err}"))
        .read_to_end(&mut bytes)
        .unwrap();
    bytes
}

/// `dir`, decompressed and walked record by record to its terminator.
fn dir(file: &mut CompoundFile<Cursor<Vec<u8>>>) -> Vec<Record> {
    let dir = decompress(&stream(file, "/VBA/dir")).expect("dir is a compressed container");
    let mut records = Vec::new();
    let mut at = 0;
    loop {
        let id = u16::from_le_bytes(dir[at..at + 2].try_into().unwrap());
        let mut size = u32::from_le_bytes(dir[at + 2..at + 6].try_into().unwrap()) as usize;
        if id == 0x0009 {
            size += 2;
        }
        let data = dir
            .get(at + 6..at + 6 + size)
            .unwrap_or_else(|| panic!("record {id:#06x} at byte {at} runs past the end of dir"));
        records.push((id, data.to_vec()));
        at += 6 + size;
        if id == 0x0010 {
            break;
        }
    }
    assert_eq!(at, dir.len(), "the terminator 0x0010 must end dir");
    records
}

/// The records of each `MODULE`, in order: what follows `PROJECTCOOKIE`
/// (0x0013), split after each module terminator (0x002B).
fn modules(records: &[Record]) -> Vec<Vec<Record>> {
    let cookie = records
        .iter()
        .position(|(id, _)| *id == 0x0013)
        .expect("dir has PROJECTCOOKIE");
    let mut modules = vec![Vec::new()];
    for record in &records[cookie + 1..records.len() - 1] {
        modules.last_mut().unwrap().push(record.clone());
        if record.0 == 0x002B {
            modules.push(Vec::new());
        }
    }
    assert!(
        modules.pop().unwrap().is_empty(),
        "every MODULE ends in 0x002B"
    );
    modules
}

/// The data of the one record with this `Id`.
fn field(records: &[Record], id: u16) -> &[u8] {
    let found: Vec<_> = records.iter().filter(|(each, _)| *each == id).collect();
    assert_eq!(found.len(), 1, "exactly one record {id:#06x}");
    &found[0].1
}

fn u32_of(bytes: &[u8]) -> u32 {
    u32::from_le_bytes(bytes.try_into().expect("four bytes"))
}

#[test]
fn a_procedural_module_reads_back_from_its_offset() {
    let source = "Attribute VB_Name = \"Module1\"\r\nSub Hello()\r\nEnd Sub\r\n";
    let mut file = open(
        Project::new()
            .module(Module::procedural("Module1").source(source))
            .build(),
    );

    let records = dir(&mut file);
    let modules = modules(&records);
    assert_eq!(modules.len(), 1);
    let module = &modules[0];
    assert_eq!(field(module, 0x0019), b"Module1");
    assert!(
        module.iter().any(|(id, _)| *id == 0x0021),
        "MODULETYPE procedural"
    );

    let offset = u32_of(field(module, 0x0031)) as usize;
    let stream = stream(&mut file, "/VBA/Module1");
    assert_eq!(decompress(&stream[offset..]).unwrap(), source.as_bytes());
}

#[test]
fn class_document_and_designer_modules_are_recorded_as_their_type() {
    let mut file = open(
        Project::new()
            .module(Module::document("ThisWorkbook"))
            .module(Module::class("Class1"))
            .module(Module::designer("UserForm1"))
            .build(),
    );

    let modules = modules(&dir(&mut file));
    let names: Vec<_> = modules.iter().map(|m| field(m, 0x0019).to_vec()).collect();
    assert_eq!(names, [&b"ThisWorkbook"[..], b"Class1", b"UserForm1"]);
    for module in &modules {
        assert!(
            module.iter().any(|(id, _)| *id == 0x0022),
            "MODULETYPE other"
        );
    }

    let lines = project_lines(&mut file);
    for line in [
        "Document=ThisWorkbook/&H00000000",
        "Class=Class1",
        "BaseClass=UserForm1",
        "Package={AC9F2F90-E877-11CE-9F68-00AA00574A4F}",
    ] {
        assert!(
            lines.iter().any(|l| l == line),
            "PROJECT has {line}: {lines:?}"
        );
    }

    // A form keeps its layout in a storage of its own, by the module's name.
    assert!(file.is_storage("/UserForm1"));
    for name in ["ThisWorkbook", "Class1", "UserForm1"] {
        let stream = stream(&mut file, &format!("/VBA/{name}"));
        let source = decompress(&stream[support::fixture::P_CODE..]).unwrap();
        let first = format!("Attribute VB_Name = \"{name}\"\r\n");
        assert!(source.starts_with(first.as_bytes()), "{name}");
    }
}

/// UTF-16LE, unterminated.
fn utf16(text: &str) -> Vec<u8> {
    text.encode_utf16().flat_map(u16::to_le_bytes).collect()
}

#[test]
fn a_module_whose_unicode_name_is_not_its_mbcs_name_has_its_stream_under_the_unicode_name() {
    let unicode = "Συνάρτηση";
    let mut file = open(
        Project::new()
            .module(Module::procedural(unicode).mbcs_name(b"Synartisi"))
            .build(),
    );

    let module = &modules(&dir(&mut file))[0];
    assert_eq!(field(module, 0x0019), b"Synartisi", "MODULENAME");
    assert_eq!(field(module, 0x0047), utf16(unicode), "MODULENAMEUNICODE");
    assert_eq!(field(module, 0x001A), b"Synartisi", "MODULESTREAMNAME");
    assert_eq!(field(module, 0x0032), utf16(unicode), "its Unicode copy");
    assert!(file.is_stream(format!("/VBA/{unicode}")));
    assert!(project_lines(&mut file).contains(&"Module=Synartisi".to_owned()));

    // PROJECTwm: the MBCS name, NUL; the Unicode name, two NULs; then two
    // more NULs to end the map.
    let mut name_map = b"Synartisi\0".to_vec();
    name_map.extend(utf16(unicode));
    name_map.extend([0, 0, 0, 0]);
    assert_eq!(stream(&mut file, "/PROJECTwm"), name_map);
}

#[test]
fn modulenameunicode_can_be_left_out_as_older_writers_do() {
    let mut file = open(
        Project::new()
            .module(Module::procedural("Module1").without_unicode_name())
            .build(),
    );
    let module = &modules(&dir(&mut file))[0];
    assert!(module.iter().all(|(id, _)| *id != 0x0047));
    assert_eq!(field(module, 0x0032), utf16("Module1"));
}

#[test]
fn a_project_in_code_page_1251_holds_names_and_source_in_it() {
    // "Модуль1", and a comment reading "привет", in windows-1251.
    let name = b"\xCC\xEE\xE4\xF3\xEB\xFC1";
    let source =
        b"Attribute VB_Name = \"\xCC\xEE\xE4\xF3\xEB\xFC1\"\r\n' \xEF\xF0\xE8\xE2\xE5\xF2\r\n";
    let mut file = open(
        Project::new()
            .code_page(1251)
            .module(
                Module::procedural("Модуль1")
                    .mbcs_name(name)
                    .source_bytes(source),
            )
            .build(),
    );

    let records = dir(&mut file);
    assert_eq!(field(&records, 0x0003), 1251_u16.to_le_bytes());
    let module = &modules(&records)[0];
    assert_eq!(field(module, 0x0019), name);
    let offset = u32_of(field(module, 0x0031)) as usize;
    let stream = stream(&mut file, "/VBA/Модуль1");
    assert_eq!(decompress(&stream[offset..]).unwrap(), source);
}

#[test]
fn every_project_has_cmg_dpb_and_gc_lines_as_office_writes_them_and_a_lock_changes_what_they_hold()
{
    let line = |project: Project, key: &str| {
        project_lines(&mut open(project.build()))
            .into_iter()
            .find(|line| line.starts_with(key))
    };
    for key in ["CMG=\"", "DPB=\"", "GC=\""] {
        let unlocked = line(Project::new(), key);
        let locked = line(Project::new().locked(), key);
        assert!(unlocked.is_some(), "unlocked: {key}");
        assert!(locked.is_some(), "locked: {key}");
        assert_ne!(unlocked, locked, "{key}");
    }
}

/// Each module's MODULEOFFSET, and the source read back from it.
fn offsets_and_sources(bytes: Vec<u8>) -> Vec<(u32, Vec<u8>)> {
    let mut file = open(bytes);
    modules(&dir(&mut file))
        .iter()
        .map(|module| {
            let offset = u32_of(field(module, 0x0031));
            // The stream by its Unicode name, the copy MODULESTREAMNAME keeps.
            let units: Vec<u16> = field(module, 0x0032)
                .chunks(2)
                .map(|pair| u16::from_le_bytes([pair[0], pair[1]]))
                .collect();
            let name = String::from_utf16(&units).unwrap();
            let stream = stream(&mut file, &format!("/VBA/{name}"));
            (offset, decompress(&stream[offset as usize..]).unwrap())
        })
        .collect()
}

#[test]
fn a_project_as_office_saves_one_has_p_code_and_a_versioned_vba_project() {
    let project = Project::new()
        .module(Module::procedural("Module1").source("Sub A()\r\nEnd Sub\r\n"))
        .module(Module::class("Class1").p_code(5000));

    let mut file = open(project.build());
    let vba_project = stream(&mut file, "/VBA/_VBA_PROJECT");
    assert_eq!(vba_project[..2], [0xCC, 0x61]);
    assert_ne!(
        vba_project[2..4],
        [0xFF, 0xFF],
        "a version an Office build writes"
    );
    assert!(vba_project.len() > 7, "a PerformanceCache after the header");

    let read = offsets_and_sources(project.build());
    assert_eq!(read[0], (96, b"Sub A()\r\nEnd Sub\r\n".to_vec()));
    assert_eq!(read[1].0, 5000);
}

#[test]
fn a_purged_project_has_a_seven_byte_vba_project_and_every_offset_zero() {
    let project = Project::new()
        .purged()
        .module(Module::procedural("Module1").source("Sub A()\r\nEnd Sub\r\n"))
        .module(Module::document("Sheet1"));

    let mut file = open(project.build());
    assert_eq!(
        stream(&mut file, "/VBA/_VBA_PROJECT"),
        [0xCC, 0x61, 0xFF, 0xFF, 0x00, 0x00, 0x00]
    );
    let read = offsets_and_sources(project.build());
    assert_eq!(read[0], (0, b"Sub A()\r\nEnd Sub\r\n".to_vec()));
    assert_eq!(read[1].0, 0);
}

#[test]
#[should_panic(expected = "p-code in a purged project")]
fn p_code_in_a_purged_project_is_a_mistake_in_the_test() {
    Project::new()
        .purged()
        .module(Module::procedural("Module1").p_code(10))
        .build();
}

#[test]
fn srp_streams_are_numbered_from_zero_at_the_sizes_given() {
    // One past the 4096-byte cutoff, so it lives in ordinary sectors.
    let mut file = open(Project::new().srp_streams(&[40, 5000]).build());
    assert_eq!(stream(&mut file, "/VBA/__SRP_0").len(), 40);
    assert_eq!(stream(&mut file, "/VBA/__SRP_1").len(), 5000);
    assert!(!file.exists("/VBA/__SRP_2"));
}

/// The data of a record that holds a libid, as its text.
fn libid(data: &[u8]) -> String {
    let size = u32_of(&data[..4]) as usize;
    assert_eq!(
        data[4 + size..4 + size + 6],
        [0; 6],
        "Reserved1 and Reserved2"
    );
    String::from_utf8(data[4..4 + size].to_vec()).unwrap()
}

#[test]
fn references_are_recorded_with_their_names_and_libids() {
    let mut file = open(
        Project::new()
            .references(vec![Reference::vba(), Reference::forms()])
            .build(),
    );
    let records = dir(&mut file);
    let names: Vec<_> = records
        .iter()
        .filter(|(id, _)| *id == 0x0016)
        .map(|(_, data)| data.clone())
        .collect();
    // The forms library is named twice: once before it, once in its
    // extended record.
    assert_eq!(names, [&b"VBA"[..], b"MSForms", b"MSForms"]);

    let registered = libid(field(&records, 0x000D));
    assert!(registered.starts_with(r"*\G{000204EF-0000-0000-C000-000000000046}#4.2#"));

    let original = String::from_utf8(field(&records, 0x0033).to_vec()).unwrap();
    assert!(original.starts_with(r"*\G{0D452EE1-E08F-101A-852E-02608C4D0BB4}#2.0#"));
    assert!(
        libid(field(&records, 0x002F))
            .starts_with(r"*\G{0F1C7DE5-0000-4000-8000-0000000000F1}#1.0#")
    );
    let extended = field(&records, 0x0030);
    let size = 4 + u32_of(&extended[..4]) as usize + 6;
    assert!(libid(extended).ends_with("forms.exd#Fixture forms library"));
    // OriginalTypeLib, the forms library's GUID as bytes, then a Cookie.
    assert_eq!(
        extended[size..],
        [
            0xE1, 0x2E, 0x45, 0x0D, 0x8F, 0xE0, 0x1A, 0x10, 0x85, 0x2E, 0x02, 0x60, 0x8C, 0x4D,
            0x0B, 0xB4, 0, 0, 0, 0
        ]
    );
}

/// Every part of a package, by name, in container order.
fn parts(package: Vec<u8>) -> Vec<(String, Vec<u8>)> {
    let mut archive = zip::ZipArchive::new(Cursor::new(package)).expect("a package is a zip");
    (0..archive.len())
        .map(|i| {
            let mut part = archive.by_index(i).unwrap();
            let mut bytes = Vec::new();
            part.read_to_end(&mut bytes).unwrap();
            (part.name().to_owned(), bytes)
        })
        .collect()
}

fn text_of<'a>(parts: &'a [(String, Vec<u8>)], name: &str) -> &'a str {
    let (_, bytes) = parts
        .iter()
        .find(|(each, _)| each == name)
        .unwrap_or_else(|| panic!("the package has {name}"));
    std::str::from_utf8(bytes).unwrap()
}

#[test]
fn a_package_reaches_its_vba_project_by_relationship_from_the_workbook() {
    let project = Project::new().module(Module::procedural("Module1")).build();
    let parts = parts(Package::new(project.clone()).build());

    let names: Vec<_> = parts.iter().map(|(name, _)| name.as_str()).collect();
    assert_eq!(
        names,
        [
            "[Content_Types].xml",
            "_rels/.rels",
            "xl/workbook.xml",
            "xl/_rels/workbook.xml.rels",
            "xl/worksheets/sheet1.xml",
            "xl/vbaProject.bin",
        ]
    );
    let (_, part) = parts
        .iter()
        .find(|(n, _)| n == "xl/vbaProject.bin")
        .unwrap();
    assert_eq!(*part, project);

    assert!(text_of(&parts, "_rels/.rels").contains(r#"Target="xl/workbook.xml""#));
    assert!(text_of(&parts, "xl/_rels/workbook.xml.rels").contains(
        r#"Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin""#
    ));
    let content_types = text_of(&parts, "[Content_Types].xml");
    assert!(content_types.contains(
        r#"<Override PartName="/xl/vbaProject.bin" ContentType="application/vnd.ms-office.vbaProject"/>"#
    ));
    assert!(content_types.contains("application/vnd.ms-excel.sheet.macroEnabled.main+xml"));
}

#[test]
fn a_signed_package_reaches_its_signature_from_the_vba_project_part() {
    let parts = parts(Package::new(Project::new().build()).signed().build());

    assert!(text_of(&parts, "xl/_rels/vbaProject.bin.rels").contains(
        r#"Type="http://schemas.microsoft.com/office/2006/relationships/vbaProjectSignature" Target="vbaProjectSignature.bin""#
    ));
    assert!(text_of(&parts, "[Content_Types].xml").contains(
        r#"<Override PartName="/xl/vbaProjectSignature.bin" ContentType="application/vnd.ms-office.vbaProjectSignature"/>"#
    ));
    assert!(
        parts
            .iter()
            .any(|(name, bytes)| name == "xl/vbaProjectSignature.bin" && !bytes.is_empty())
    );
}

#[test]
fn a_vba_project_part_can_sit_anywhere_its_relationship_says() {
    let parts = parts(
        Package::new(Project::new().build())
            .vba_project_at("xl/macros/project.bin")
            .signed()
            .build(),
    );
    assert!(
        text_of(&parts, "xl/_rels/workbook.xml.rels").contains(r#"Target="macros/project.bin""#)
    );
    assert!(
        text_of(&parts, "xl/macros/_rels/project.bin.rels")
            .contains(r#"Target="vbaProjectSignature.bin""#)
    );
    assert!(
        parts
            .iter()
            .any(|(name, _)| name == "xl/macros/vbaProjectSignature.bin")
    );
    assert!(parts.iter().all(|(name, _)| name != "xl/vbaProject.bin"));
}

#[test]
fn a_package_without_a_vba_project_has_no_part_and_no_relationship_to_one() {
    let parts = parts(Package::without_vba_project().build());
    assert!(parts.iter().all(|(name, _)| !name.ends_with(".bin")));
    assert!(!text_of(&parts, "xl/_rels/workbook.xml.rels").contains("vbaProject"));
    assert!(!text_of(&parts, "[Content_Types].xml").contains("vbaProject"));
}

#[test]
fn a_package_has_no_docprops_unless_a_test_adds_a_part() {
    let plain = parts(Package::without_vba_project().build());
    assert!(plain.iter().all(|(name, _)| !name.starts_with("docProps/")));

    let core = b"<cp:coreProperties/>".to_vec();
    let with = parts(
        Package::without_vba_project()
            .part("docProps/core.xml", &core)
            .build(),
    );
    assert!(with.contains(&("docProps/core.xml".to_owned(), core)));
}

#[test]
fn every_project_reopens_strictly_and_every_module_reads_back() {
    for (name, project) in support::fixture::projects() {
        let read = offsets_and_sources(project.build());
        let mut file = open(project.build());
        assert!(file.is_storage("/VBA"), "{name}");
        stream(&mut file, "/PROJECT");
        stream(&mut file, "/PROJECTwm");
        stream(&mut file, "/VBA/_VBA_PROJECT");
        assert_eq!(read.len(), project.module_count(), "{name}");
        for (n, (_, source)) in read.iter().enumerate() {
            assert_eq!(*source, project.source_of(n), "{name}, module {n}");
        }
    }
}

#[test]
fn every_package_holds_a_vba_project_that_reopens_strictly() {
    for (name, package) in support::fixture::packages() {
        let parts = parts(package.build());
        for (part, bytes) in &parts {
            if part.ends_with(".xml") || part.ends_with(".rels") {
                assert!(std::str::from_utf8(bytes).is_ok(), "{name}: {part}");
            }
        }
        // The VBA project part, followed from the workbook's relationship.
        let rels = text_of(&parts, "xl/_rels/workbook.xml.rels");
        let marker = r#"relationships/vbaProject" Target=""#;
        let Some(at) = rels.find(marker) else {
            assert_eq!(name, "no VBA project", "{name} has no VBA project");
            continue;
        };
        let target = &rels[at + marker.len()..];
        let target = format!("xl/{}", &target[..target.find('"').unwrap()]);
        let (_, bytes) = parts
            .iter()
            .find(|(part, _)| *part == target)
            .unwrap_or_else(|| panic!("{name}: the relationship's target {target} is a part"));
        open(bytes.clone());
    }
}

#[test]
fn a_fixture_is_the_same_bytes_every_time_it_is_built() {
    for (name, project) in support::fixture::projects() {
        assert_eq!(project.build(), project.build(), "{name}");
    }
    for (name, package) in support::fixture::packages() {
        assert_eq!(package.build(), package.build(), "{name}");
    }
}
