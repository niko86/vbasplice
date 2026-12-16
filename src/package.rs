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
use crate::language::Host;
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

/// Where a package gives the content type of each of its parts.
const CONTENT_TYPES: &str = "[Content_Types].xml";

/// A package's VBA project part.
pub(crate) struct VbaProjectPart {
    /// Its name, as the container stores it.
    pub name: String,
    pub bytes: Vec<u8>,
    /// Which signature parts its relationships reach.
    pub signatures: Signatures,
    /// The host the package's main document says, if it says one.
    pub host: Option<Host>,
}

/// The package's VBA project, if it has one.
pub(crate) fn vba_project(bytes: &[u8]) -> Result<Option<VbaProjectPart>> {
    let mut package = Package::over(bytes)?;
    let document = package.main_document()?;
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
    // Content types that cannot be read say no host, and stop nothing: the
    // VBA project is reached by relationships alone, and every verb read a
    // package like that before the host was asked for.
    let host = package
        .content_type(&document)
        .ok()
        .flatten()
        .and_then(|kind| host(&kind));
    Ok(Some(VbaProjectPart {
        name: stored,
        bytes,
        signatures,
        host,
    }))
}

/// The content types of a main document, by how each begins, and the host
/// whose they are. The first of each pair is the family a package with
/// macros is of ([MS-OFFMACRO2] 2.1.1.1, 2.2.1.4, 2.3.1.1, and an `.xlsb`'s
/// and an add-in's, which begin the same): a workbook, a template or an
/// add-in alike. The second is the family of a package without macros
/// (ISO/IEC 29500-1), which can still be the host's.
const HOSTS: [(&str, Host); 6] = [
    ("application/vnd.ms-excel.", Host::Excel),
    (
        "application/vnd.openxmlformats-officedocument.spreadsheetml.",
        Host::Excel,
    ),
    ("application/vnd.ms-word.", Host::Word),
    (
        "application/vnd.openxmlformats-officedocument.wordprocessingml.",
        Host::Word,
    ),
    ("application/vnd.ms-powerpoint.", Host::PowerPoint),
    (
        "application/vnd.openxmlformats-officedocument.presentationml.",
        Host::PowerPoint,
    ),
];

/// The host a main document of the content type `kind` is of, or `None` for
/// a content type of no host vbasplice knows. A content type is compared
/// without regard to ASCII case, as the Open Packaging Conventions compare
/// them.
fn host(kind: &str) -> Option<Host> {
    HOSTS
        .iter()
        .find(|(family, _)| {
            kind.get(..family.len())
                .is_some_and(|start| start.eq_ignore_ascii_case(family))
        })
        .map(|&(_, host)| host)
}

/// The content types of the main documents a write goes into: an `.xlsm`'s
/// workbook and an `.xlsb`'s ([MS-OFFMACRO2]).
const WRITTEN: [&str; 2] = [
    "application/vnd.ms-excel.sheet.macroEnabled.main+xml",
    "application/vnd.ms-excel.sheet.binary.macroEnabled.main",
];

/// Refuse a write into the package `bytes`, whose VBA project is the part
/// `vba`, when its VBA project is signed, or when its main document is not a
/// workbook of a kind a write has been proved on.
///
/// The host is told by the main document's content type, in
/// `[Content_Types].xml`, because the library is handed bytes and has no file
/// name to go by. A Word or PowerPoint package is refused only because no
/// oracle has yet seen Word or PowerPoint load what a write leaves.
pub(crate) fn check_writable(bytes: &[u8], vba: &str) -> Result<()> {
    let mut package = Package::over(bytes)?;
    let signatures: Vec<String> = package
        .signature_parts(vba)?
        .into_iter()
        .flatten()
        .collect();
    if !signatures.is_empty() {
        return Err(Error::refused(format!(
            "the VBA project is signed, by {}, and a write would leave a signature that no \
             longer matches the code; remove the signature in Office, or put to a copy \
             that has none",
            signatures.join(" and ")
        )));
    }
    let document = package.main_document()?;
    let content_type = package.content_type(&document)?;
    if content_type.as_deref().is_some_and(|kind| {
        WRITTEN
            .iter()
            .any(|written| kind.eq_ignore_ascii_case(written))
    }) {
        return Ok(());
    }
    let what = match content_type.as_deref() {
        Some(kind) if kind.starts_with("application/vnd.ms-word.") => {
            format!("a Word package, whose main document {document} is {kind}")
        }
        Some(kind) if kind.starts_with("application/vnd.ms-powerpoint.") => {
            format!("a PowerPoint package, whose main document {document} is {kind}")
        }
        Some(kind) => format!("a package whose main document {document} is {kind}"),
        None => format!("a package whose main document {document} has no content type"),
    };
    Err(Error::refused(format!(
        "{what}: writes to it are not yet proved, because no Office has yet been seen to \
         load what a write leaves there, so vbasplice writes only .xlsm and .xlsb \
         packages and VBA projects on their own"
    )))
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

    /// The main document: the part the package root names as its content.
    fn main_document(&mut self) -> Result<String> {
        let root = self.relationships(PACKAGE_ROOT)?;
        OFFICE_DOCUMENT
            .iter()
            .find_map(|kind| root.part_of_kind(kind))
            .ok_or_else(|| {
                Error::unreadable(
                    "a zip container but not a package: its root has no relationship to a \
                     main document; give vbasplice a package (.xlsm, .xlsb, .docm, .pptm) or \
                     a VBA project on its own",
                )
            })
    }

    /// Which signatures over it the VBA project part `part` reaches.
    fn signatures(&mut self, part: &str) -> Result<Signatures> {
        let [original, agile, v3] = self.signature_parts(part)?.map(|found| found.is_some());
        Ok(Signatures {
            original,
            agile,
            v3,
        })
    }

    /// The signature parts the VBA project part `part` reaches, of the first
    /// kind, the agile kind and the V3 kind, each by the name the container
    /// stores it under. A relationship to a part the package does not hold
    /// reaches none.
    fn signature_parts(&mut self, part: &str) -> Result<[Option<String>; 3]> {
        let relationships = self.relationships(part)?;
        Ok([SIGNATURE, AGILE_SIGNATURE, V3_SIGNATURE].map(|kind| {
            relationships
                .part_of_kind(kind)
                .and_then(|signature| self.stored_name(&signature))
        }))
    }

    /// The content type of `part`, as `[Content_Types].xml` gives it: by an
    /// override for the part, or else by a default for its extension, each
    /// compared without regard to ASCII case, as the Open Packaging
    /// Conventions compare them. `None` where it gives none.
    fn content_type(&mut self, part: &str) -> Result<Option<String>> {
        let Some(stored) = self.stored_name(CONTENT_TYPES) else {
            return Ok(None);
        };
        let bytes = self.read(&stored)?;
        let damaged = |why: &dyn std::fmt::Display| {
            Error::unreadable(format!(
                "{CONTENT_TYPES} {why}, so the package is damaged; {RESAVE}"
            ))
        };
        let xml = std::str::from_utf8(&bytes).map_err(|_| damaged(&"is not UTF-8 text"))?;
        let document = Document::parse(xml)
            .map_err(|err| damaged(&format_args!("is not valid XML: {err}")))?;
        let types: Vec<_> = document
            .root_element()
            .children()
            .filter(|node| node.is_element())
            .collect();
        let name = format!("/{part}");
        let extension = part.rsplit_once('.').map(|(_, extension)| extension);
        let of = |tag: &str, key: &str, value: Option<&str>| {
            types
                .iter()
                .filter(|node| node.tag_name().name() == tag)
                .find(|node| {
                    node.attribute(key)
                        .zip(value)
                        .is_some_and(|(found, value)| found.eq_ignore_ascii_case(value))
                })
                .and_then(|node| node.attribute("ContentType"))
                .map(str::to_owned)
        };
        Ok(of("Override", "PartName", Some(&name))
            .or_else(|| of("Default", "Extension", extension)))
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
    fn a_main_documents_content_type_says_the_host() {
        for (kind, said) in [
            (
                "application/vnd.ms-excel.sheet.macroEnabled.main+xml",
                Some(Host::Excel),
            ),
            (
                "application/vnd.ms-excel.sheet.binary.macroEnabled.main",
                Some(Host::Excel),
            ),
            (
                "application/vnd.ms-excel.template.macroEnabled.main+xml",
                Some(Host::Excel),
            ),
            (
                "application/vnd.ms-excel.addin.macroEnabled.main+xml",
                Some(Host::Excel),
            ),
            (
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml",
                Some(Host::Excel),
            ),
            (
                "APPLICATION/VND.MS-EXCEL.SHEET.MACROENABLED.MAIN+XML",
                Some(Host::Excel),
            ),
            (
                "application/vnd.ms-word.document.macroEnabled.main+xml",
                Some(Host::Word),
            ),
            (
                "application/vnd.ms-word.template.macroEnabledTemplate.main+xml",
                Some(Host::Word),
            ),
            (
                "application/vnd.ms-powerpoint.slideshow.macroEnabled.main+xml",
                Some(Host::PowerPoint),
            ),
            (
                "application/vnd.ms-visio.drawing.macroEnabled.main+xml",
                None,
            ),
            ("application/vnd.ms-excel", None),
            ("application/xml", None),
            ("", None),
        ] {
            assert_eq!(host(kind), said, "{kind}");
        }
    }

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
