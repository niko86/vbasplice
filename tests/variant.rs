//! The variant writer in `tests/support/variant.rs`, held to what #29's
//! survey needs of it: each variant opens under strict validation and reads
//! back with only `Probe`'s module changed, every stream and part it did not
//! target is the bytes it was, and the caches are exactly as the variant says.
//!
//! Every package is built by the fixture builder; none was saved by Office.

mod support;

use std::io::{Cursor, Read};

use cfb::CompoundFile;
use vbasplice::compression::{compress_for_fixtures as compress, decompress};
use vbasplice::{Opened, VbaProject, open};

use support::fixture::{
    Module, P_CODE, Package, Project, Signature, VBA_VERSION, packages, projects,
};
use support::variant::{Refusal, Variant, Written, write};

#[path = "support/compression.rs"]
mod vectors;

use vectors::RAW_HEADER;

/// The size of a decompressed chunk ([MS-OVBA] 2.4.1.1.4).
const CHUNK: usize = 4096;

/// `_VBA_PROJECT` once purged: its header, with version 0xFFFF.
const PURGED: [u8; 7] = [0xCC, 0x61, 0xFF, 0xFF, 0x00, 0x00, 0x00];

/// One variant written: the project it came from, the package before, and
/// what the writer made of it.
struct Case {
    project: &'static str,
    variant: Variant,
    original: Vec<u8>,
    written: Written,
}

impl Case {
    fn label(&self) -> String {
        format!("{} of {:?}", self.variant.name(), self.project)
    }
}

/// Every variant of every fixture project the writer can write: each project
/// with a `Probe` that has p-code. A project without one is refused, as the
/// tests at the end show.
fn cases() -> Vec<Case> {
    let mut cases = Vec::new();
    for (project, fixture) in projects() {
        let original = Package::new(fixture.build()).build();
        for variant in Variant::ALL {
            match write(&original, variant) {
                Ok(written) => cases.push(Case {
                    project,
                    variant,
                    original: original.clone(),
                    written,
                }),
                Err(Refusal::NoProbe(_) | Refusal::NoPCode) => {}
                Err(refusal) => panic!("{} of {project:?}: {refusal:?}", variant.name()),
            }
        }
    }
    let written: Vec<&str> = cases.iter().map(|case| case.project).collect();
    for needed in ["plain", "with a form", "__SRP_* streams and a long module"] {
        assert!(written.contains(&needed), "{needed:?} is written");
    }
    cases
}

fn vba_project(package: &[u8]) -> VbaProject {
    match open(package) {
        Ok(Opened::VbaProject(project)) => project,
        other => panic!("expected a VBA project, got {other:?}"),
    }
}

/// The package's parts, in order, each as its contents.
fn parts(package: &[u8]) -> Vec<(String, Vec<u8>)> {
    let mut archive = zip::ZipArchive::new(Cursor::new(package)).unwrap();
    (0..archive.len())
        .map(|n| {
            let mut file = archive.by_index(n).unwrap();
            let mut bytes = Vec::new();
            file.read_to_end(&mut bytes).unwrap();
            (file.name().to_owned(), bytes)
        })
        .collect()
}

/// The VBA project part's every stream, by path, read by `cfb` alone.
fn streams(package: &[u8]) -> Vec<(String, Vec<u8>)> {
    let part = vba_project(package).part().unwrap().to_owned();
    let (_, bytes) = parts(package)
        .into_iter()
        .find(|(name, _)| *name == part)
        .unwrap();
    let mut file = CompoundFile::open_strict(Cursor::new(bytes)).unwrap();
    let paths: Vec<String> = file
        .walk()
        .filter(|entry| entry.is_stream())
        .map(|entry| entry.path().to_string_lossy().replace('\\', "/"))
        .collect();
    paths
        .into_iter()
        .map(|path| {
            let mut bytes = Vec::new();
            file.open_stream(&path)
                .unwrap()
                .read_to_end(&mut bytes)
                .unwrap();
            (path, bytes)
        })
        .collect()
}

fn stream<'a>(streams: &'a [(String, Vec<u8>)], path: &str) -> &'a [u8] {
    streams
        .iter()
        .find(|(name, _)| name == path)
        .map(|(_, bytes)| bytes.as_slice())
        .unwrap_or_else(|| panic!("no stream {path}"))
}

fn is_srp(path: &str) -> bool {
    path.starts_with("/VBA/__SRP_")
}

/// `Probe = "old"` made `Probe = "new"`, and nothing else.
fn with_new_literal(source: &[u8]) -> Vec<u8> {
    let at = source
        .windows(13)
        .position(|w| w == b"Probe = \"old\"")
        .expect("the fixture's Probe returns \"old\"");
    [&source[..at], b"Probe = \"new\"", &source[at + 13..]].concat()
}

/// Each chunk header of a CompressedContainer, in order.
fn chunk_headers(container: &[u8]) -> Vec<u16> {
    let mut headers = Vec::new();
    let mut at = 1;
    while at < container.len() {
        let header = u16::from_le_bytes([container[at], container[at + 1]]);
        headers.push(header);
        at += usize::from(header & 0x0FFF) + 3;
    }
    headers
}

#[test]
fn every_variant_reopens_strictly_and_reads_back_with_only_probe_changed() {
    for case in cases() {
        let label = case.label();
        let mut before = vba_project(&case.original);
        let mut after = vba_project(&case.written.package);
        let (old_modules, modules) = (before.modules().unwrap(), after.modules().unwrap());
        assert_eq!(
            old_modules.iter().count(),
            modules.iter().count(),
            "{label}"
        );
        let mut changed = 0;
        for (was, module) in old_modules.iter().zip(modules.iter()) {
            assert_eq!(was.stream_name(), module.stream_name(), "{label}");
            let source = after.source(module).unwrap();
            let old = before.source(was).unwrap();
            if module.stream_name() == case.written.stream {
                changed += 1;
                assert_eq!(source, case.written.source, "{label}");
                // The literal changed, the `Attribute` lines and the rest
                // kept, and anything after only comment lines.
                let expected = with_new_literal(&old);
                assert!(source.starts_with(&expected), "{label}");
                let padding = &source[expected.len()..];
                assert!(
                    padding
                        .split(|&b| b == b'\n')
                        .filter(|line| !line.is_empty())
                        .all(|line| line.starts_with(b"'") && line.ends_with(b"\r")),
                    "{label}: what is added is comment lines"
                );
                let padded = matches!(
                    case.variant,
                    Variant::PurgeSeveralChunks | Variant::PurgeRawChunk
                );
                assert_eq!(padding.is_empty(), !padded, "{label}");
            } else {
                assert_eq!(source, old, "{label}: {}", module.display_name());
            }
        }
        assert_eq!(changed, 1, "{label}");
    }
}

#[test]
fn every_stream_and_part_a_variant_did_not_target_is_the_bytes_it_was() {
    for case in cases() {
        let label = case.label();
        let module = format!("/VBA/{}", case.written.stream);
        let targeted = |path: &str| {
            path == module
                || match case.variant {
                    Variant::Stomp => false,
                    Variant::VersionOnly => path == "/VBA/_VBA_PROJECT",
                    _ => path == "/VBA/_VBA_PROJECT" || path == "/VBA/dir" || is_srp(path),
                }
        };
        let after = streams(&case.written.package);
        for (path, bytes) in streams(&case.original) {
            if !targeted(&path) {
                assert_eq!(stream(&after, &path), bytes, "{label}: {path}");
            }
        }
        for (path, _) in &after {
            assert!(
                streams(&case.original).iter().any(|(p, _)| p == path),
                "{label}: {path} is new"
            );
        }

        let part = vba_project(&case.original).part().unwrap().to_owned();
        let (before, after) = (parts(&case.original), parts(&case.written.package));
        let names = |parts: &[(String, Vec<u8>)]| -> Vec<String> {
            parts.iter().map(|(name, _)| name.clone()).collect()
        };
        assert_eq!(names(&before), names(&after), "{label}");
        for ((name, old), (_, new)) in before.iter().zip(&after) {
            if *name != part {
                assert_eq!(old, new, "{label}: {name}");
            }
        }
    }
}

#[test]
fn stomp_keeps_the_p_code_the_version_dir_and_every_srp_stream() {
    for case in cases().iter().filter(|c| c.variant == Variant::Stomp) {
        let label = case.label();
        let (before, after) = (streams(&case.original), streams(&case.written.package));
        for path in before.iter().map(|(p, _)| p.as_str()).filter(|p| is_srp(p)) {
            assert_eq!(stream(&after, path), stream(&before, path), "{label}");
        }
        for path in ["/VBA/_VBA_PROJECT", "/VBA/dir"] {
            assert_eq!(stream(&after, path), stream(&before, path), "{label}");
        }
        assert_eq!(
            stream(&after, "/VBA/_VBA_PROJECT")[2..4],
            VBA_VERSION.to_le_bytes(),
            "{label}"
        );
        let module = format!("/VBA/{}", case.written.stream);
        let (old, new) = (stream(&before, &module), stream(&after, &module));
        assert_eq!(new[..P_CODE], old[..P_CODE], "{label}: the p-code");
        assert_eq!(new[P_CODE..], compress(&case.written.source), "{label}");
    }
}

#[test]
fn version_only_makes_the_version_ffff_and_keeps_the_p_code_dir_and_srp_streams() {
    for case in cases().iter().filter(|c| c.variant == Variant::VersionOnly) {
        let label = case.label();
        let (before, after) = (streams(&case.original), streams(&case.written.package));
        let (old, new) = (
            stream(&before, "/VBA/_VBA_PROJECT"),
            stream(&after, "/VBA/_VBA_PROJECT"),
        );
        assert_eq!(old[2..4], VBA_VERSION.to_le_bytes(), "{label}");
        assert_eq!(new[..2], old[..2], "{label}");
        assert_eq!(new[2..4], [0xFF, 0xFF], "{label}");
        assert_eq!(new[4..], old[4..], "{label}");
        assert_eq!(
            stream(&after, "/VBA/dir"),
            stream(&before, "/VBA/dir"),
            "{label}"
        );
        for path in before.iter().map(|(p, _)| p.as_str()).filter(|p| is_srp(p)) {
            assert_eq!(stream(&after, path), stream(&before, path), "{label}");
        }
        let module = format!("/VBA/{}", case.written.stream);
        let (old, new) = (stream(&before, &module), stream(&after, &module));
        assert_eq!(new[..P_CODE], old[..P_CODE], "{label}: the p-code");
        assert_eq!(new[P_CODE..], compress(&case.written.source), "{label}");
    }
}

#[test]
fn a_purge_drops_the_caches_and_zeroes_only_the_changed_modules_offset() {
    let purges = cases()
        .into_iter()
        .filter(|c| !matches!(c.variant, Variant::Stomp | Variant::VersionOnly));
    let mut seen_srp = false;
    for case in purges {
        let label = case.label();
        let (before, after) = (streams(&case.original), streams(&case.written.package));
        assert_eq!(stream(&after, "/VBA/_VBA_PROJECT"), PURGED, "{label}");
        seen_srp |= before.iter().any(|(p, _)| is_srp(p));
        assert!(!after.iter().any(|(p, _)| is_srp(p)), "{label}");

        let module = format!("/VBA/{}", case.written.stream);
        assert_eq!(
            stream(&after, &module),
            compress(&case.written.source),
            "{label}: the source alone, from byte 0"
        );

        // `dir` changes in one MODULEOFFSET's value alone: a record 0x0031
        // of size 4 that held the p-code's size and now holds 0.
        let old = decompress(stream(&before, "/VBA/dir")).unwrap();
        let new = decompress(stream(&after, "/VBA/dir")).unwrap();
        assert_eq!(old.len(), new.len(), "{label}");
        let differ: Vec<usize> = (0..old.len()).filter(|&i| old[i] != new[i]).collect();
        let at = *differ.first().expect("dir changes");
        let value = (at.saturating_sub(3)..=at)
            .find(|&v| v >= 6 && old[v - 6..v] == [0x31, 0x00, 0x04, 0x00, 0x00, 0x00])
            .unwrap_or_else(|| panic!("{label}: dir changes outside a MODULEOFFSET"));
        assert!(differ.iter().all(|&i| i < value + 4), "{label}");
        assert_eq!(
            old[value..value + 4],
            (P_CODE as u32).to_le_bytes(),
            "{label}"
        );
        assert_eq!(new[value..value + 4], [0; 4], "{label}");

        let modules = vba_project(&case.written.package).modules().unwrap();
        for module in modules.iter() {
            let changed = module.stream_name() == case.written.stream;
            assert_eq!(module.has_p_code(), !changed, "{label}");
        }
    }
    assert!(seen_srp, "some purge had __SRP_* streams to remove");
}

#[test]
fn the_several_chunks_source_decompresses_from_more_than_one_chunk() {
    for case in cases()
        .iter()
        .filter(|c| c.variant == Variant::PurgeSeveralChunks)
    {
        let label = case.label();
        assert!(case.written.source.len() > CHUNK, "{label}");
        let module = format!("/VBA/{}", case.written.stream);
        let container = stream(&streams(&case.written.package), &module).to_vec();
        assert!(chunk_headers(&container).len() > 1, "{label}");
        assert_eq!(decompress(&container).unwrap(), case.written.source);
    }
}

#[test]
fn the_raw_chunk_source_decompresses_from_a_raw_chunk() {
    for case in cases()
        .iter()
        .filter(|c| c.variant == Variant::PurgeRawChunk)
    {
        let label = case.label();
        let module = format!("/VBA/{}", case.written.stream);
        let container = stream(&streams(&case.written.package), &module).to_vec();
        // One full raw chunk, so no NUL pads the source.
        assert_eq!(case.written.source.len(), CHUNK, "{label}");
        assert_eq!(chunk_headers(&container), [u16::from_le_bytes(RAW_HEADER)]);
        assert_eq!(
            container,
            [&[0x01][..], &RAW_HEADER, &case.written.source].concat()
        );
    }
}

#[test]
fn a_signed_package_is_refused_by_every_variant() {
    let probe = projects()
        .into_iter()
        .find(|(name, _)| *name == "plain")
        .unwrap()
        .1
        .build();
    let mut signed: Vec<Vec<u8>> = packages()
        .into_iter()
        .filter(|(name, _)| !matches!(*name, "plain" | "no VBA project"))
        .map(|(_, package)| package.build())
        .collect();
    for signature in [Signature::Original, Signature::Agile, Signature::V3] {
        signed.push(Package::new(probe.clone()).signed_with(signature).build());
    }
    assert_eq!(signed.len(), 6);
    for package in signed {
        for variant in Variant::ALL {
            assert!(matches!(write(&package, variant), Err(Refusal::Signed)));
        }
    }
}

#[test]
fn a_package_with_no_probe_is_refused() {
    let without = [
        Package::new(Project::new().module(Module::procedural("Module1")).build()),
        Package::new(Project::new().build()),
        Package::without_vba_project(),
    ];
    for package in without {
        for variant in Variant::ALL {
            assert!(matches!(
                write(&package.build(), variant),
                Err(Refusal::NoProbe(_))
            ));
        }
    }
    // Two modules that both declare it leave the writer no way to choose.
    let probe = "Public Function Probe() As String\r\n    Probe = \"old\"\r\nEnd Function\r\n";
    let twice = Project::new()
        .module(Module::procedural("Module1").source(probe))
        .module(Module::procedural("Module2").source(probe));
    let package = Package::new(twice.build()).build();
    assert!(matches!(
        write(&package, Variant::Purge),
        Err(Refusal::NoProbe(_))
    ));
}

#[test]
fn a_probe_with_no_p_code_is_refused() {
    let purged = projects()
        .into_iter()
        .find(|(name, _)| *name == "purged")
        .unwrap()
        .1;
    let package = Package::new(purged.build()).build();
    for variant in Variant::ALL {
        assert_eq!(write(&package, variant).err(), Some(Refusal::NoPCode));
    }
}

/// `Module1` as Excel for Mac saves it, each line ending in LF alone. The
/// text is invented here, not taken from a saved package.
const LF_SOURCE: &str = "Attribute VB_Name = \"Module1\"\nOption Explicit\n\n\
                         Public Function Probe() As String\n    Probe = \"old\"\nEnd Function\n";

/// Every package #47's two variants are written for, by name: each fixture
/// project the purge writes, and one whose source ends its lines in LF.
fn separating_originals() -> Vec<(&'static str, Vec<u8>)> {
    let lf = Project::new()
        .module(Module::document("ThisWorkbook"))
        .module(Module::procedural("Module1").source(LF_SOURCE));
    projects()
        .into_iter()
        .chain([("saved with LF", lf)])
        .map(|(name, project)| (name, Package::new(project.build()).build()))
        .filter(|(_, package)| write(package, Variant::Purge).is_ok())
        .collect()
}

/// The variant written, or a panic that says which and why not.
fn written(project: &str, original: &[u8], variant: Variant) -> Written {
    write(original, variant)
        .unwrap_or_else(|refusal| panic!("{} of {project:?}: {refusal:?}", variant.name()))
}

/// The comment lines `source` ends in, after `Probe`'s module as it was with
/// the literal made `new`: each line with its LF, and its CR if it has one.
fn padding<'a>(source: &'a [u8], was: &[u8]) -> Vec<&'a [u8]> {
    let expected = with_new_literal(was);
    assert!(source.starts_with(&expected));
    let lines: Vec<&[u8]> = source[expected.len()..]
        .split_inclusive(|&b| b == b'\n')
        .collect();
    assert!(lines.iter().all(|line| line.ends_with(b"\n")));
    assert!(
        lines
            .iter()
            .all(|line| line.starts_with(b"'") || *line == b"\r\n")
    );
    lines
}

#[test]
fn each_variant_of_47_is_the_purge_but_for_the_source_of_probes_module() {
    let originals = separating_originals();
    assert!(originals.iter().any(|(name, _)| *name == "saved with LF"));
    for (project, original) in originals {
        let purge = written(project, &original, Variant::Purge);
        let purged = streams(&purge.package);
        let part = vba_project(&original).part().unwrap().to_owned();
        for variant in Variant::SEPARATING {
            let label = format!("{} of {project:?}", variant.name());
            let case = written(project, &original, variant);
            assert_eq!(case.stream, purge.stream, "{label}");
            let module = format!("/VBA/{}", case.stream);
            let after = streams(&case.package);
            let paths = |streams: &[(String, Vec<u8>)]| -> Vec<String> {
                streams.iter().map(|(path, _)| path.clone()).collect()
            };
            assert_eq!(paths(&after), paths(&purged), "{label}");
            for (path, bytes) in &after {
                let expected = if *path == module {
                    compress(&case.source)
                } else {
                    stream(&purged, path).to_vec()
                };
                assert_eq!(*bytes, expected, "{label}: {path}");
            }
            for ((name, old), (new_name, new)) in parts(&original).iter().zip(parts(&case.package))
            {
                assert_eq!(*name, new_name, "{label}");
                assert!(*name == part || *old == new, "{label}: {name}");
            }

            let (mut before, mut after) = (vba_project(&original), vba_project(&case.package));
            let (old_modules, modules) = (before.modules().unwrap(), after.modules().unwrap());
            for (was, module) in old_modules.iter().zip(modules.iter()) {
                let (old, new) = (before.source(was).unwrap(), after.source(module).unwrap());
                if module.stream_name() == case.stream {
                    assert_eq!(new, case.source, "{label}");
                    assert!(!padding(&new, &old).is_empty(), "{label}");
                } else {
                    assert_eq!(new, old, "{label}: {}", module.display_name());
                }
            }
        }
    }
}

#[test]
fn the_raw_chunk_with_its_own_line_endings_is_one_raw_chunk_padded_as_the_source_ends_lines() {
    for (project, original) in separating_originals() {
        let label = format!("own line endings of {project:?}");
        let case = written(project, &original, Variant::PurgeRawChunkOwnEndings);
        let module = format!("/VBA/{}", case.stream);
        let container = stream(&streams(&case.package), &module).to_vec();
        assert_eq!(case.source.len(), CHUNK, "{label}");
        assert_eq!(
            container,
            [&[0x01][..], &RAW_HEADER, &case.source].concat(),
            "{label}"
        );
        if project == "saved with LF" {
            assert!(!case.source.contains(&b'\r'), "{label}: LF throughout");
            let lines = padding(&case.source, LF_SOURCE.as_bytes());
            assert!(lines.iter().all(|line| line.starts_with(b"'")), "{label}");
        } else {
            // A source saved with CRLF is padded just as the raw chunk is.
            let raw = written(project, &original, Variant::PurgeRawChunk);
            assert_eq!(case.source, raw.source, "{label}");
        }
    }
}

#[test]
fn the_compressed_chunk_is_the_raw_chunks_crlf_lines_in_one_compressed_chunk() {
    for (project, original) in separating_originals() {
        let label = format!("compressed chunk of {project:?}");
        let case = written(project, &original, Variant::PurgeCompressedChunk);
        let module = format!("/VBA/{}", case.stream);
        let container = stream(&streams(&case.package), &module).to_vec();
        assert_eq!(case.source.len(), CHUNK, "{label}");
        let headers = chunk_headers(&container);
        assert_eq!(headers.len(), 1, "{label}");
        assert_eq!(
            headers[0] & 0xF000,
            0xB000,
            "{label}: signature 0b011, flag 1"
        );
        assert_eq!(decompress(&container).unwrap(), case.source, "{label}");

        // Its lines break where the raw chunk's do: only their letters differ.
        let raw = written(project, &original, Variant::PurgeRawChunk);
        let breaks = |source: &[u8]| -> Vec<usize> {
            (0..source.len()).filter(|&i| source[i] == b'\n').collect()
        };
        assert_eq!(breaks(&case.source), breaks(&raw.source), "{label}");
        if project == "saved with LF" {
            let lines = padding(&case.source, LF_SOURCE.as_bytes());
            assert_eq!(lines[0], b"\r\n", "{label}: CRLF after the LF source");
            assert!(lines.iter().all(|line| line.ends_with(b"\r\n")), "{label}");
        }
    }
}

#[test]
fn the_variants_of_47_refuse_what_the_purge_refuses() {
    let mut originals: Vec<Vec<u8>> = packages().into_iter().map(|(_, p)| p.build()).collect();
    originals.extend(
        projects()
            .into_iter()
            .map(|(_, project)| Package::new(project.build()).build()),
    );
    let mut refused = 0;
    for original in originals {
        let purge = write(&original, Variant::Purge).err();
        refused += usize::from(purge.is_some());
        for variant in Variant::SEPARATING {
            assert_eq!(write(&original, variant).err(), purge, "{}", variant.name());
        }
    }
    assert!(refused > 0);
}

/// `data` as a CompressedContainer of literals alone, every flag byte 0: as
/// [MS-OVBA] 2.4.1 allows, and not what the codec's compressor writes for
/// text that repeats. Each chunk must stay short enough to fit compressed.
fn literals_only(data: &[u8]) -> Vec<u8> {
    let mut container = vec![0x01];
    for chunk in data.chunks(CHUNK) {
        let body: Vec<u8> = chunk
            .chunks(8)
            .flat_map(|g| [&[0][..], g].concat())
            .collect();
        let header = 0xB000 | u16::try_from(body.len() - 1).unwrap();
        container.extend(header.to_le_bytes());
        container.extend(body);
    }
    container
}

/// Every package #53's variant is written for, by name: each fixture project
/// the purge writes, and `plain` with `Class1`'s source stored as literals
/// alone, so that a source recompressed rather than copied would show.
fn every_module_originals() -> Vec<(&'static str, Vec<u8>)> {
    let (_, plain) = projects().into_iter().find(|(n, _)| *n == "plain").unwrap();
    let mut file = CompoundFile::open_strict(Cursor::new(plain.build())).unwrap();
    let mut old = Vec::new();
    let mut class = file.open_stream("/VBA/Class1").unwrap();
    class.read_to_end(&mut old).unwrap();
    drop(class);
    let source = decompress(&old[P_CODE..]).unwrap();
    assert_ne!(literals_only(&source), compress(&source));
    let stored = [&old[..P_CODE], &literals_only(&source)].concat();
    std::io::Write::write_all(&mut file.create_stream("/VBA/Class1").unwrap(), &stored).unwrap();
    let hand_stored = file.into_inner().into_inner();
    projects()
        .into_iter()
        .map(|(name, project)| (name, Package::new(project.build()).build()))
        .chain([(
            "Class1 stored as literals",
            Package::new(hand_stored).build(),
        )])
        .filter(|(_, package)| write(package, Variant::Purge).is_ok())
        .collect()
}

/// Where each `MODULEOFFSET`'s 4-byte value sits in `dir`, decompressed.
fn offset_values(dir: &[u8]) -> Vec<usize> {
    (6..dir.len().saturating_sub(3))
        .filter(|&v| dir[v - 6..v] == [0x31, 0x00, 0x04, 0x00, 0x00, 0x00])
        .collect()
}

#[test]
fn purge_every_module_leaves_every_module_its_source_alone_and_every_offset_0() {
    let originals = every_module_originals();
    let mut others_with_p_code = 0;
    for (project, original) in originals {
        let label = format!("purge, every module of {project:?}");
        let case = written(project, &original, Variant::PurgeEveryModule);
        let (before, after) = (streams(&original), streams(&case.package));
        assert_eq!(stream(&after, "/VBA/_VBA_PROJECT"), PURGED, "{label}");
        assert!(!after.iter().any(|(p, _)| is_srp(p)), "{label}");

        // `dir` changes in its MODULEOFFSETs' values alone, every one now 0.
        let old_dir = decompress(stream(&before, "/VBA/dir")).unwrap();
        let new_dir = decompress(stream(&after, "/VBA/dir")).unwrap();
        let values = offset_values(&old_dir);
        let mut expected = old_dir.clone();
        for &v in &values {
            expected[v..v + 4].copy_from_slice(&[0; 4]);
        }
        assert_eq!(new_dir, expected, "{label}");

        let (mut old_project, mut new_project) =
            (vba_project(&original), vba_project(&case.package));
        let (old_modules, modules) = (
            old_project.modules().unwrap(),
            new_project.modules().unwrap(),
        );
        assert_eq!(values.len(), modules.iter().count(), "{label}");
        let mut module_streams = Vec::new();
        for ((was, module), &v) in old_modules.iter().zip(modules.iter()).zip(&values) {
            let path = format!("/VBA/{}", module.stream_name());
            let (old, new) = (stream(&before, &path), stream(&after, &path));
            let offset = u32::from_le_bytes(old_dir[v..v + 4].try_into().unwrap()) as usize;
            assert!(!module.has_p_code(), "{label}: {path}");
            let source = new_project.source(module).unwrap();
            if module.stream_name() == case.stream {
                assert_eq!(source, case.source, "{label}");
                assert_eq!(source, with_new_literal(&old_project.source(was).unwrap()));
                assert_eq!(new, compress(&case.source), "{label}: {path}");
            } else {
                others_with_p_code += usize::from(offset > 0);
                assert_eq!(new, &old[offset..], "{label}: {path}, sliced as it was");
                assert_eq!(source, old_project.source(was).unwrap(), "{label}: {path}");
            }
            module_streams.push(path);
        }

        // Nothing else changes: no stream is new, and every part but the VBA
        // project's is the bytes it was.
        let targeted = |path: &str| {
            module_streams.iter().any(|m| m == path)
                || ["/VBA/_VBA_PROJECT", "/VBA/dir"].contains(&path)
                || is_srp(path)
        };
        for (path, bytes) in &before {
            if !targeted(path) {
                assert_eq!(stream(&after, path), bytes.as_slice(), "{label}: {path}");
            }
        }
        assert!(
            after
                .iter()
                .all(|(p, _)| before.iter().any(|(q, _)| q == p))
        );
        let part = vba_project(&original).part().unwrap().to_owned();
        for ((name, old), (_, new)) in parts(&original).iter().zip(parts(&case.package)) {
            assert!(*name == part || *old == new, "{label}: {name}");
        }
    }
    assert!(
        others_with_p_code >= 2,
        "other modules with p-code are purged"
    );
}

#[test]
fn purge_every_module_refuses_a_new_source_it_would_store_as_a_raw_chunk() {
    // Probe, then a comment of letters and digits that seldom repeat, enough
    // to fill the first chunk, which the compressor then stores raw.
    let mut state: u32 = 0x2545_F491;
    let filler: String = (0..CHUNK)
        .map(|_| {
            state ^= state << 13;
            state ^= state >> 17;
            state ^= state << 5;
            b"ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789"[state as usize % 62]
                as char
        })
        .collect();
    let source = format!(
        "Attribute VB_Name = \"Module1\"\r\nPublic Function Probe() As String\r\n    \
         Probe = \"old\"\r\nEnd Function\r\n' {filler}\r\n"
    );
    let project = Project::new()
        .module(Module::document("ThisWorkbook"))
        .module(Module::procedural("Module1").source(&source));
    let original = Package::new(project.build()).build();
    let purge = written("raw", &original, Variant::Purge);
    let container = stream(&streams(&purge.package), "/VBA/Module1").to_vec();
    assert_eq!(
        chunk_headers(&container)[0] & 0x8000,
        0,
        "the purge stores it raw"
    );
    assert!(matches!(
        write(&original, Variant::PurgeEveryModule),
        Err(Refusal::Unsuitable(_))
    ));
}

#[test]
fn purge_every_module_refuses_what_the_purge_refuses() {
    let mut originals: Vec<Vec<u8>> = packages().into_iter().map(|(_, p)| p.build()).collect();
    originals.extend(
        projects()
            .into_iter()
            .map(|(_, project)| Package::new(project.build()).build()),
    );
    let mut refused = 0;
    for original in originals {
        let purge = write(&original, Variant::Purge).err();
        refused += usize::from(purge.is_some());
        assert_eq!(write(&original, Variant::PurgeEveryModule).err(), purge);
    }
    assert!(refused > 0);
}
