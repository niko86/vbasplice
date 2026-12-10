//! A package, as far as reading its VBA project needs: the zip container, and
//! the relationships that lead from its root to the VBA project part.
//!
//! A package never names a part from another part directly. The root's
//! relationships (`_rels/.rels`) name the main document, a workbook, document
//! or presentation, and the main document's relationships name its VBA
//! project ([MS-OFFMACRO2]). Following them, rather than looking for
//! `xl/vbaProject.bin`, finds a VBA project wherever the package keeps it,
//! and in any kind of package.
//!
//! A main document with no relationship to a VBA project is a package
//! without macros, which is not an error. Everything that breaks on the way
//! is unreadable: a container `zip` cannot read, a package with no main
//! document, relationships that are not XML, and a relationship to a part
//! the package does not hold.

use std::io::{Cursor, Read};

use roxmltree::Document;
use zip::ZipArchive;

use crate::error::{Error, RESAVE, Result};
use crate::open::Signatures;

/// The relationship types of the package's main document: transitional, as
/// Office writes every package that can hold macros, and strict, which a
/// package without macros may be.
const OFFICE_DOCUMENT: [&str; 2] = [
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument",
    "http://purl.oclc.org/ooxml/officeDocument/relationships/officeDocument",
];

/// The relationship type of a main document's VBA project.
const VBA_PROJECT: &str = "http://schemas.microsoft.com/office/2006/relationships/vbaProject";

/// The relationship types of the signatures over a VBA project, each from
/// the VBA project part to a part of its own ([MS-OFFMACRO2]): the first
/// kind, the agile kind and the V3 kind.
const SIGNATURE: &str =
    "http://schemas.microsoft.com/office/2006/relationships/vbaProjectSignature";
const AGILE_SIGNATURE: &str =
    "http://schemas.microsoft.com/office/2014/relationships/vbaProjectSignatureAgile";
const V3_SIGNATURE: &str =
    "http://schemas.microsoft.com/office/2020/07/relationships/vbaProjectSignatureV3";

/// The package root, as the owner of a set of relationships. It is not a
/// part, so it is named by no path at all.
const PACKAGE_ROOT: &str = "";

/// A package's VBA project part.
pub(crate) struct VbaProjectPart {
    /// Its name, as the container stores it.
    pub name: String,
    pub bytes: Vec<u8>,
    /// Which signature parts its relationships reach.
    pub signatures: Signatures,
}

/// The package's VBA project, if it has one.
pub(crate) fn vba_project(bytes: &[u8]) -> Result<Option<VbaProjectPart>> {
    let mut package = Package::over(bytes)?;
    let root = package.relationships(PACKAGE_ROOT)?;
    let Some(document) = OFFICE_DOCUMENT
        .iter()
        .find_map(|kind| root.part_of_kind(kind))
    else {
        return Err(Error::unreadable(
            "a zip container but not a package: its root has no relationship to a main \
             document; give vbasplice a package (.xlsm, .xlsb, .docm, .pptm) or a VBA \
             project on its own",
        ));
    };
    let Some(part) = package.relationships(&document)?.part_of_kind(VBA_PROJECT) else {
        return Ok(None);
    };
    let Some(stored) = package.stored_name(&part) else {
        return Err(Error::unreadable(format!(
            "{document} names its VBA project as {part}, which the package does not \
             hold, so the package is damaged; {RESAVE}"
        )));
    };
    let bytes = package.read(&stored)?;
    let signatures = package.signatures(&stored)?;
    Ok(Some(VbaProjectPart {
        name: stored,
        bytes,
        signatures,
    }))
}

/// The zip container.
struct Package<'a> {
    archive: ZipArchive<Cursor<&'a [u8]>>,
}

impl<'a> Package<'a> {
    fn over(bytes: &'a [u8]) -> Result<Self> {
        let archive = ZipArchive::new(Cursor::new(bytes)).map_err(|err| {
            Error::unreadable(format!(
                "a zip container that cannot be read, so the package is damaged: {err}; \
                 {RESAVE}"
            ))
        })?;
        Ok(Package { archive })
    }

    /// The name the container stores `part` under. The Open Packaging
    /// Conventions (ISO/IEC 29500-2) compare part names without regard to
    /// ASCII case, so a relationship that spells a part differently from the
    /// container still finds it.
    fn stored_name(&self, part: &str) -> Option<String> {
        if self.archive.index_for_name(part).is_some() {
            return Some(part.to_owned());
        }
        self.archive
            .file_names()
            .find(|name| name.eq_ignore_ascii_case(part))
            .map(str::to_owned)
    }

    /// The bytes of the part the container stores as `stored`, a name
    /// [`stored_name`](Self::stored_name) gave back.
    fn read(&mut self, stored: &str) -> Result<Vec<u8>> {
        let damaged = |err: &dyn std::fmt::Display| {
            Error::unreadable(format!(
                "part {stored} cannot be read, so the package is damaged: {err}; {RESAVE}"
            ))
        };
        let mut entry = self.archive.by_name(stored).map_err(|err| damaged(&err))?;
        let mut bytes = Vec::new();
        entry.read_to_end(&mut bytes).map_err(|err| damaged(&err))?;
        Ok(bytes)
    }

    /// Which signature parts the VBA project part `part` reaches. A
    /// relationship to a part the package does not hold reaches none.
    fn signatures(&mut self, part: &str) -> Result<Signatures> {
        let relationships = self.relationships(part)?;
        let reaches = |kind| {
            relationships
                .part_of_kind(kind)
                .is_some_and(|signature| self.stored_name(&signature).is_some())
        };
        Ok(Signatures {
            original: reaches(SIGNATURE),
            agile: reaches(AGILE_SIGNATURE),
            v3: reaches(V3_SIGNATURE),
        })
    }

    /// The relationships of `owner`, [`PACKAGE_ROOT`] for the package root.
    /// A part with no relationships part beside it simply has none.
    fn relationships(&mut self, owner: &str) -> Result<Relationships> {
        let Some(rels) = self.stored_name(&rels_path(owner)) else {
            return Ok(Relationships::none(owner));
        };
        let bytes = self.read(&rels)?;
        let xml = std::str::from_utf8(&bytes).map_err(|_| {
            Error::unreadable(format!(
                "{rels} is not UTF-8 text, so the package is damaged; {RESAVE}"
            ))
        })?;
        Relationships::parse(owner, xml).map_err(|err| {
            Error::unreadable(format!(
                "{rels} is not valid XML, so the package is damaged: {err}; {RESAVE}"
            ))
        })
    }
}

/// One part's relationships, resolved against the part that owns them.
#[derive(Debug)]
struct Relationships {
    owner: String,
    entries: Vec<Relationship>,
}

#[derive(Debug)]
struct Relationship {
    kind: String,
    target: String,
    /// An external target is a URL, not a part.
    external: bool,
}

impl Relationships {
    fn none(owner: &str) -> Self {
        Relationships {
            owner: owner.to_owned(),
            entries: Vec::new(),
        }
    }

    fn parse(owner: &str, xml: &str) -> std::result::Result<Self, roxmltree::Error> {
        let document = Document::parse(xml)?;
        // Only the local name is compared, so a part written with a namespace
        // prefix reads the same as one without.
        let entries = document
            .root_element()
            .children()
            .filter(|node| node.is_element() && node.tag_name().name() == "Relationship")
            .map(|node| Relationship {
                kind: node.attribute("Type").unwrap_or_default().to_owned(),
                target: node.attribute("Target").unwrap_or_default().to_owned(),
                external: node.attribute("TargetMode") == Some("External"),
            })
            .collect();
        Ok(Relationships {
            owner: owner.to_owned(),
            entries,
        })
    }

    /// The part the first relationship of `kind` points at. A package has
    /// one main document, and a main document one VBA project.
    fn part_of_kind(&self, kind: &str) -> Option<String> {
        self.entries
            .iter()
            .filter(|entry| entry.kind == kind && !entry.external && !entry.target.is_empty())
            .map(|entry| resolve(&self.owner, &entry.target))
            .next()
    }
}

/// Where the relationships of `part` live: `_rels` beside it, named after it.
/// The package root owns `_rels/.rels`, and is named by the empty string.
fn rels_path(part: &str) -> String {
    if part == PACKAGE_ROOT {
        return "_rels/.rels".to_owned();
    }
    match part.rsplit_once('/') {
        Some((dir, file)) => format!("{dir}/_rels/{file}.rels"),
        None => format!("_rels/{part}.rels"),
    }
}

/// Resolve a relationship target against the part that owns it.
///
/// A target beginning with `/` is already a path from the package root; any
/// other is relative to the directory holding the owner. `.` and `..` are
/// walked rather than left in the path, because a part path is compared
/// against the container's own listing.
fn resolve(owner: &str, target: &str) -> String {
    let mut segments: Vec<&str> = Vec::new();
    if !target.starts_with('/')
        && let Some((dir, _)) = owner.rsplit_once('/')
    {
        segments.extend(dir.split('/'));
    }
    for segment in target.trim_start_matches('/').split('/') {
        match segment {
            "" | "." => {}
            ".." => {
                segments.pop();
            }
            other => segments.push(other),
        }
    }
    segments.join("/")
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn a_parts_relationships_sit_in_rels_beside_it() {
        assert_eq!(rels_path(""), "_rels/.rels");
        assert_eq!(rels_path("xl/workbook.xml"), "xl/_rels/workbook.xml.rels");
        assert_eq!(
            rels_path("word/document.xml"),
            "word/_rels/document.xml.rels"
        );
        assert_eq!(rels_path("loose.xml"), "_rels/loose.xml.rels");
    }

    #[test]
    fn a_target_is_resolved_against_the_directory_holding_its_owner() {
        assert_eq!(
            resolve("xl/workbook.xml", "vbaProject.bin"),
            "xl/vbaProject.bin"
        );
        assert_eq!(resolve("", "xl/workbook.xml"), "xl/workbook.xml");
        assert_eq!(
            resolve("xl/workbook.xml", "../macros/vbaProject.bin"),
            "macros/vbaProject.bin"
        );
        assert_eq!(
            resolve("xl/workbook.xml", "./vbaProject.bin"),
            "xl/vbaProject.bin"
        );
    }

    #[test]
    fn a_target_from_the_package_root_ignores_where_its_owner_sits() {
        assert_eq!(
            resolve("xl/workbook.xml", "/xl/vbaProject.bin"),
            "xl/vbaProject.bin"
        );
    }

    #[test]
    fn an_external_relationship_names_no_part() {
        let xml = r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="t" Target="https://example.invalid/x" TargetMode="External"/><Relationship Id="rId2" Type="t" Target="b.bin"/></Relationships>"#;
        let rels = Relationships::parse("xl/workbook.xml", xml).unwrap();

        assert_eq!(rels.part_of_kind("t").as_deref(), Some("xl/b.bin"));
    }

    #[test]
    fn a_relationship_written_with_a_prefix_is_read() {
        let xml = r#"<r:Relationships xmlns:r="http://schemas.openxmlformats.org/package/2006/relationships"><r:Relationship Id="rId1" Type="t" Target="a.bin"/></r:Relationships>"#;
        let rels = Relationships::parse("", xml).unwrap();

        assert_eq!(rels.part_of_kind("t").as_deref(), Some("a.bin"));
    }
}
