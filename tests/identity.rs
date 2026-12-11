//! No fixture carries identity: `CLAUDE.md`'s rule, held by a test rather
//! than by prose.
//!
//! Every fixture the builder in `tests/support/fixture.rs` catalogues, and
//! every binary under `tests/`, is refused if it holds an e-mail-shaped
//! string, a path with a `\Users\` segment, or a non-empty `dc:creator`,
//! `cp:lastModifiedBy`, `Company` or `Manager` in a package's `docProps`.
//! A package is checked part by part and a compound file stream by stream,
//! each as stored and, wherever a CompressedContainer starts in it, as
//! [MS-OVBA] 2.4.1 decompresses it, because a module's source and `dir` are
//! compressed. Text is read as single bytes and as UTF-16LE.
//!
//! Every value planted here is invented, on a domain reserved for examples.

mod support;

use std::io::{Cursor, Read};

use cfb::CompoundFile;
use vbasplice::compression::decompress;

use support::fixture::{Module, Package, Project, Reference};

/// One place a fixture carries identity: where, what, and the offset in
/// what was scanned. The text itself is left out, so that a real address
/// never reaches a test's output, and a log that goes public with the
/// repository.
#[derive(Debug, Clone, PartialEq, Eq)]
struct Finding {
    where_: String,
    what: &'static str,
    offset: usize,
}

/// Everywhere in `bytes` that carries identity: a package, a compound file,
/// or any other bytes, which are scanned as they are.
fn findings(bytes: &[u8]) -> Vec<Finding> {
    let mut found = Vec::new();
    check(bytes, "the file", &mut found);
    found
}

/// The magic a zip container, which a package is, opens with.
const ZIP: &[u8] = b"PK\x03\x04";

/// The magic a compound file opens with ([MS-CFB] 2.2).
const CFB: &[u8] = &[0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1];

/// Scan `bytes`, found at `where_`, as stored, and then whatever it holds:
/// each part of a package and each stream of a compound file, since either
/// may hold the other.
fn check(bytes: &[u8], where_: &str, found: &mut Vec<Finding>) {
    scan(bytes, &format!("{where_}, as stored"), found);
    if bytes.starts_with(ZIP) {
        match parts(bytes) {
            Ok(parts) => {
                for (name, part) in parts {
                    let at = format!("{where_} > {name}");
                    if name.starts_with("docProps/") && name.ends_with(".xml") {
                        document_properties(&part, &at, found);
                    }
                    check(&part, &at, found);
                }
            }
            Err(_) => unreadable(where_, found),
        }
    } else if bytes.starts_with(CFB) {
        match streams(bytes) {
            Ok(streams) => {
                for (path, stream) in streams {
                    let at = format!("{where_} > {path}");
                    check(&stream, &at, found);
                    for (offset, decompressed) in compressed_containers(&stream) {
                        scan(
                            &decompressed,
                            &format!("{at}, decompressed from {offset}"),
                            found,
                        );
                    }
                }
            }
            Err(_) => unreadable(where_, found),
        }
    }
}

/// A container that does not open cannot be checked, so it does not pass.
fn unreadable(where_: &str, found: &mut Vec<Finding>) {
    found.push(Finding {
        where_: where_.to_owned(),
        what: "a container that cannot be opened to be checked",
        offset: 0,
    });
}

/// Each part of a zip container, by name, decompressed.
fn parts(bytes: &[u8]) -> zip::result::ZipResult<Vec<(String, Vec<u8>)>> {
    let mut zip = zip::ZipArchive::new(Cursor::new(bytes))?;
    let mut parts = Vec::new();
    for n in 0..zip.len() {
        let mut part = zip.by_index(n)?;
        let mut bytes = Vec::new();
        part.read_to_end(&mut bytes)?;
        parts.push((part.name().to_owned(), bytes));
    }
    Ok(parts)
}

/// Each stream of a compound file, by path. Opened leniently, so that a
/// file `cfb` would repair is still checked.
fn streams(bytes: &[u8]) -> std::io::Result<Vec<(String, Vec<u8>)>> {
    let mut file = CompoundFile::open(Cursor::new(bytes))?;
    let paths: Vec<_> = file
        .walk()
        .filter(|entry| entry.is_stream())
        .map(|entry| entry.path().to_owned())
        .collect();
    let mut streams = Vec::new();
    for path in paths {
        let mut stream = Vec::new();
        file.open_stream(&path)?.read_to_end(&mut stream)?;
        streams.push((path.to_string_lossy().into_owned(), stream));
    }
    Ok(streams)
}

/// The document properties that name a person or an organisation, by local
/// name, and what a finding calls each when it is not empty: `dc:creator`
/// and `cp:lastModifiedBy` in `core.xml`, and `Company` and `Manager` in
/// `app.xml`.
const PROPERTIES: [(&str, &str); 4] = [
    ("creator", "a non-empty dc:creator"),
    ("lastModifiedBy", "a non-empty cp:lastModifiedBy"),
    ("Company", "a non-empty Company"),
    ("Manager", "a non-empty Manager"),
];

fn document_properties(xml: &[u8], where_: &str, found: &mut Vec<Finding>) {
    let Ok(document) = std::str::from_utf8(xml)
        .map_err(|_| ())
        .and_then(|text| roxmltree::Document::parse(text).map_err(|_| ()))
    else {
        found.push(Finding {
            where_: where_.to_owned(),
            what: "a document property part that is not XML, so cannot be checked",
            offset: 0,
        });
        return;
    };
    for node in document.descendants().filter(roxmltree::Node::is_element) {
        let Some(&(_, what)) = PROPERTIES
            .iter()
            .find(|(name, _)| *name == node.tag_name().name())
        else {
            continue;
        };
        let text: String = node
            .descendants()
            .filter(roxmltree::Node::is_text)
            .filter_map(|n| n.text())
            .collect();
        if !text.trim().is_empty() {
            found.push(Finding {
                where_: where_.to_owned(),
                what,
                offset: node.range().start,
            });
        }
    }
}

/// Every offset in `stream` from which the rest decompresses, with what it
/// decompresses to: wherever a CompressedContainer may start, whatever
/// `dir` says, so that a stream whose offsets lie is checked too.
fn compressed_containers(stream: &[u8]) -> Vec<(usize, Vec<u8>)> {
    (0..stream.len())
        .filter(|&at| stream[at] == 0x01)
        .filter_map(|at| decompress(&stream[at..]).ok().map(|bytes| (at, bytes)))
        .filter(|(_, bytes)| !bytes.is_empty())
        .collect()
}

/// A shape of text that carries identity: the offset where each instance
/// of it in some text starts.
type Shape = fn(&[u8]) -> Vec<usize>;

/// What carries identity in text, by what a finding calls it.
const SHAPES: [(&str, Shape); 2] = [
    ("an e-mail-shaped string", e_mail_addresses),
    ("a path with a Users segment", users_paths),
];

/// Look for every shape in `bytes` read as single bytes, which is every
/// code page's ASCII, and as UTF-16LE from either alignment, which is how a
/// VBA project holds its Unicode names.
fn scan(bytes: &[u8], where_: &str, found: &mut Vec<Finding>) {
    for (what, shape) in SHAPES {
        for offset in shape(bytes) {
            found.push(Finding {
                where_: where_.to_owned(),
                what,
                offset,
            });
        }
        for alignment in [0, 1] {
            for unit in shape(&ascii_of_utf16(bytes, alignment)) {
                found.push(Finding {
                    where_: format!("{where_}, as UTF-16"),
                    what,
                    offset: alignment + 2 * unit,
                });
            }
        }
    }
}

/// `bytes` from `alignment` as UTF-16LE code units, one byte each: the
/// unit where it is ASCII, and NUL, which no shape crosses, where it is not.
fn ascii_of_utf16(bytes: &[u8], alignment: usize) -> Vec<u8> {
    bytes
        .get(alignment..)
        .unwrap_or_default()
        .as_chunks::<2>()
        .0
        .iter()
        .map(|&[low, high]| if high == 0 && low.is_ascii() { low } else { 0 })
        .collect()
}

/// The offset of each `\Users\` segment in `text`, in any case and with
/// either separator, as a path in a string literal may be written.
fn users_paths(text: &[u8]) -> Vec<usize> {
    let separator = |b: &u8| *b == b'\\' || *b == b'/';
    text.windows(7)
        .enumerate()
        .filter(|(_, w)| {
            separator(&w[0]) && separator(&w[6]) && w[1..6].eq_ignore_ascii_case(b"users")
        })
        .map(|(at, _)| at)
        .collect()
}

/// The offset of each e-mail-shaped string in `text`: a local part, `@`,
/// and a domain of two or more labels whose last is two or more letters.
fn e_mail_addresses(text: &[u8]) -> Vec<usize> {
    let local = |b: u8| b.is_ascii_alphanumeric() || b"._%+-".contains(&b);
    let domain = |b: u8| b.is_ascii_alphanumeric() || b".-".contains(&b);
    let mut found = Vec::new();
    for (at, _) in text.iter().enumerate().filter(|&(_, &b)| b == b'@') {
        let start = text[..at]
            .iter()
            .rposition(|&b| !local(b))
            .map_or(0, |i| i + 1);
        let end = text[at + 1..]
            .iter()
            .position(|&b| !domain(b))
            .map_or(text.len(), |i| at + 1 + i);
        // A full stop after an address ends the sentence, not the domain.
        let host = &text[at + 1..end];
        let host = host.strip_suffix(b".").unwrap_or(host);
        let labels: Vec<&[u8]> = host.split(|&b| b == b'.').collect();
        let top = labels.last().unwrap();
        if start < at
            && labels.len() >= 2
            && labels.iter().all(|label| !label.is_empty())
            && top.len() >= 2
            && top.iter().all(u8::is_ascii_alphabetic)
        {
            found.push(start);
        }
    }
    found
}

/// An address on a domain reserved for examples, which names no one.
const PLANTED_ADDRESS: &str = "fixture@example.invalid";

#[test]
fn an_e_mail_address_in_a_modules_source_is_refused_naming_the_stream() {
    let project = Project::new().module(Module::procedural("Module1").source(&format!(
        "Attribute VB_Name = \"Module1\"\r\nConst To = \"{PLANTED_ADDRESS}\"\r\n"
    )));
    let found = findings(&project.build());
    assert!(
        found.iter().any(|f| f.where_.contains("VBA/Module1")),
        "{found:?}"
    );
}

#[test]
fn a_users_path_in_a_reference_is_refused_naming_dir() {
    let project = Project::new().reference(Reference::registered(
        "Planted",
        r"*\G{0F1C7DE5-0000-4000-8000-0000000000AA}#1.0#0#C:\Users\FixtureUser\planted.dll#Planted library",
    ));
    let found = findings(&project.build());
    assert!(
        found
            .iter()
            .any(|f| f.where_.contains("VBA/dir, decompressed")),
        "{found:?}"
    );
}

#[test]
fn an_e_mail_address_held_only_as_utf_16_is_refused() {
    // MODULENAMEUNICODE is the only record that holds it, and it is UTF-16LE.
    let project =
        Project::new().module(Module::procedural("Module1").unicode_name(PLANTED_ADDRESS));
    let found = findings(&project.build());
    assert!(
        found
            .iter()
            .any(|f| f.where_.contains("VBA/dir, decompressed") && f.what.contains("e-mail")),
        "{found:?}"
    );
}

/// `docProps/core.xml` with `dc:creator` and `cp:lastModifiedBy` as given.
fn core(creator: &str, last_modified_by: &str) -> Vec<u8> {
    format!(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:creator>{creator}</dc:creator><cp:lastModifiedBy>{last_modified_by}</cp:lastModifiedBy></cp:coreProperties>"#
    )
    .into_bytes()
}

/// `docProps/app.xml` with `Company` and `Manager` as given.
fn app(company: &str, manager: &str) -> Vec<u8> {
    format!(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>Fixture</Application><Manager>{manager}</Manager><Company>{company}</Company></Properties>"#
    )
    .into_bytes()
}

fn package_with(core_xml: Vec<u8>, app_xml: Vec<u8>) -> Vec<u8> {
    Package::new(Project::new().build())
        .part("docProps/core.xml", &core_xml)
        .part("docProps/app.xml", &app_xml)
        .build()
}

#[test]
fn empty_document_properties_pass() {
    assert_eq!(findings(&package_with(core("", ""), app("", ""))), []);
}

#[test]
fn each_document_property_that_names_someone_is_refused_naming_the_part() {
    for (bytes, part, property) in [
        (
            package_with(core("Fixture Author", ""), app("", "")),
            "docProps/core.xml",
            "creator",
        ),
        (
            package_with(core("", "Fixture Author"), app("", "")),
            "docProps/core.xml",
            "lastModifiedBy",
        ),
        (
            package_with(core("", ""), app("Fixture Organisation", "")),
            "docProps/app.xml",
            "Company",
        ),
        (
            package_with(core("", ""), app("", "Fixture Author")),
            "docProps/app.xml",
            "Manager",
        ),
    ] {
        let found = findings(&bytes);
        assert!(
            found
                .iter()
                .any(|f| f.where_.contains(part) && f.what.contains(property)),
            "{property}: {found:?}"
        );
    }
}

#[test]
fn a_vba_project_in_a_package_is_checked_through_its_part() {
    let project = Project::new().module(Module::procedural("Module1").source(&format!(
        "Attribute VB_Name = \"Module1\"\r\nConst To = \"{PLANTED_ADDRESS}\"\r\n"
    )));
    let found = findings(&Package::new(project.build()).build());
    assert!(
        found
            .iter()
            .any(|f| f.where_.contains("xl/vbaProject.bin") && f.where_.contains("VBA/Module1")),
        "{found:?}"
    );
}

#[test]
fn no_fixture_the_builder_makes_carries_identity() {
    for (name, project) in support::fixture::projects() {
        assert_eq!(findings(&project.build()), [], "project {name:?}");
    }
    for (name, package) in support::fixture::packages() {
        assert_eq!(findings(&package.build()), [], "package {name:?}");
    }
}

/// Every file under `dir`, at any depth.
fn files_under(dir: &std::path::Path) -> Vec<std::path::PathBuf> {
    let mut files = Vec::new();
    for entry in std::fs::read_dir(dir).unwrap() {
        let path = entry.unwrap().path();
        if path.is_dir() {
            files.extend(files_under(&path));
        } else {
            files.push(path);
        }
    }
    files
}

#[test]
fn no_binary_under_tests_carries_identity() {
    // Every file on disk, committed or not, so that one about to be
    // committed is caught too. Text is the suites' own source, which names
    // the shapes this test looks for; a binary is anything that is not
    // UTF-8 or that holds a NUL.
    let tests = std::path::Path::new(env!("CARGO_MANIFEST_DIR")).join("tests");
    let files = files_under(&tests);
    assert!(
        files.iter().any(|file| file.ends_with("identity.rs")),
        "the walk reaches this file"
    );
    for file in files {
        let bytes = std::fs::read(&file).unwrap();
        let binary = bytes.contains(&0) || std::str::from_utf8(&bytes).is_err();
        if binary {
            assert_eq!(findings(&bytes), [], "{}", file.display());
        }
    }
}
