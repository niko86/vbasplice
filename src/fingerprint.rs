//! Fingerprint scheme fp1: a hash of a module, and of a whole VBA project,
//! that does not change with whichever Office last saved the package.
//!
//! `docs/fingerprint.md` is the specification, frozen: what is hashed, in
//! which bytes, and why. This module is one implementation of it. A change to
//! what is hashed is scheme fp2, never an edit to fp1.

use std::fmt;

use sha2::{Digest, Sha256};

use crate::code_page::AssumedCodePage;
use crate::dir::{DirReference, Target};
use crate::error::{Error, Result};
use crate::modules::ModuleType;
use crate::open::VbaProject;

/// The tag every fp1 fingerprint is printed with.
const SCHEME: &str = "fp1";

/// The tag that is the first field of a module fingerprint's input.
const MODULE_TAG: &[u8] = b"fp1 module";

/// The tag that is the first field of a project fingerprint's input.
const PROJECT_TAG: &[u8] = b"fp1 project";

/// A fingerprint: the 32 bytes of a SHA-256 hash, printed as `fp1:` and
/// their 64 lower-case hex digits.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub struct Fingerprint([u8; 32]);

impl Fingerprint {
    /// The 32 bytes of the hash.
    pub fn as_bytes(&self) -> &[u8; 32] {
        &self.0
    }
}

impl fmt::Display for Fingerprint {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        write!(f, "{SCHEME}:")?;
        self.0.iter().try_for_each(|byte| write!(f, "{byte:02x}"))
    }
}

/// A VBA project's fingerprints.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Fingerprints {
    /// One per module, in order of name, as the project fingerprint takes
    /// them, so that the order `dir` lists them in plays no part here
    /// either.
    pub modules: Vec<ModuleFingerprint>,
    /// The project fingerprint.
    pub project: Fingerprint,
    /// The code page the project is read in, where it records none and
    /// vbasplice had to choose one. Its sources are decoded in it, so a
    /// wrong choice gives a different fingerprint.
    pub assumed_code_page: Option<AssumedCodePage>,
}

/// One module's fingerprint, and what it is a fingerprint of.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct ModuleFingerprint {
    /// Its Unicode name, or its name where it has none.
    pub name: String,
    /// Its type, which the fingerprint covers.
    pub module_type: ModuleType,
    /// Its fingerprint.
    pub fingerprint: Fingerprint,
}

/// What fp1 takes of a reference: its GUID and its `major.minor` version,
/// each `None` where the reference does not give it.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct ReferenceIdentity {
    /// The GUID of the library it refers to; another VBA project has none.
    pub guid: Option<String>,
    /// Its version, as `major.minor`.
    pub version: Option<String>,
}

impl ReferenceIdentity {
    /// A reference's identity, from its GUID and its version.
    pub fn new(guid: Option<&str>, version: Option<&str>) -> Self {
        Self {
            guid: guid.map(str::to_owned),
            version: version.map(str::to_owned),
        }
    }
}

impl VbaProject {
    /// The fingerprint of every module, and of the project as a whole.
    ///
    /// A module whose source, or whose name where it has no Unicode name,
    /// does not decode from the project's code page is refused: U+FFFD in
    /// place of what did not decode could make two different modules give
    /// one fingerprint.
    pub fn fingerprints(&mut self) -> Result<Fingerprints> {
        let modules = self.modules()?;
        let mut fingerprints = Vec::new();
        for module in modules.iter() {
            let name = module.display_name();
            if module.unicode_name().is_none() && module.name_replaced() {
                return Err(undecodable(
                    &format!("the module {name}'s name"),
                    "saving the project from a current Office writes the module's \
                     Unicode name, which fp1 takes in its place",
                ));
            }
            let source = modules.decode(&self.source(module)?);
            if source.replaced {
                return Err(undecodable(
                    &format!("the module {name}'s source"),
                    "the get verb with --raw shows its bytes as they are stored",
                ));
            }
            fingerprints.push(ModuleFingerprint {
                name: name.to_owned(),
                module_type: module.module_type(),
                fingerprint: self::module(name, module.module_type(), &source.text),
            });
        }
        fingerprints.sort_by_key(by_name);
        let references = self
            .dir()?
            .references
            .iter()
            .enumerate()
            .map(|(index, reference)| identity(reference, index + 1))
            .collect::<Result<Vec<_>>>()?;
        let project_fingerprint = project(&fingerprints, &references);
        Ok(Fingerprints {
            modules: fingerprints,
            project: project_fingerprint,
            assumed_code_page: modules.assumed_code_page(),
        })
    }
}

/// Why `what` gives no fingerprint, and what to do about it.
fn undecodable(what: &str, remedy: &str) -> Error {
    Error::refused(format!(
        "{what} holds bytes that do not decode from the VBA project's code page, so \
         it has no fingerprint: one taken over U+FFFD in their place could match a \
         different module's; {remedy}"
    ))
}

/// A reference's GUID and version, as fp1 takes them: read from the bytes of
/// its libid without decoding the rest of it, so that neither its name nor
/// its path, which play no part, can stop a fingerprint. A GUID and a version
/// are ASCII ([MS-OVBA] 2.1.1.8), so one that is not is refused rather than
/// decoded to U+FFFD. `position` counts the reference from 1, for the
/// message.
fn identity(reference: &DirReference, position: usize) -> Result<ReferenceIdentity> {
    match &reference.target {
        Some(Target::Libid(libid)) => {
            let Some(fields) = libid
                .strip_prefix(br"*\G")
                .or_else(|| libid.strip_prefix(br"*\H"))
            else {
                return Ok(ReferenceIdentity::new(None, None));
            };
            let mut fields = fields.split(|&byte| byte == b'#');
            let mut next = || match fields.next() {
                Some(field) if !field.is_ascii() => Err(Error::refused(format!(
                    "reference {position}'s libid holds a GUID or version that is not \
                     ASCII, so it has no fingerprint: one taken over U+FFFD in its place \
                     could match a different reference's; remove the reference under \
                     Tools, References in the VBA editor, add it again and save the \
                     project"
                ))),
                Some(field) if !field.is_empty() => {
                    Ok(Some(String::from_utf8_lossy(field).into_owned()))
                }
                _ => Ok(None),
            };
            Ok(ReferenceIdentity {
                guid: next()?,
                version: next()?,
            })
        }
        Some(Target::Project { major, minor, .. }) => Ok(ReferenceIdentity {
            guid: None,
            version: Some(format!("{major:x}.{minor:x}")),
        }),
        None => Ok(ReferenceIdentity::new(None, None)),
    }
}

/// The fingerprint of a module: its name (the Unicode name, or the name
/// where it has none), its type, and its source as text, decoded from its
/// stored bytes once their trailing NULs are trimmed.
///
/// CRLF and lone CR in the source become LF, and nothing else is normalised:
/// its `Attribute` lines are kept, and so is a NUL in the text, which only
/// the stored bytes are trimmed of.
pub fn module(name: &str, module_type: ModuleType, source: &str) -> Fingerprint {
    let source = normalise(source);
    let mut input = Input::new(MODULE_TAG);
    input.field(name.as_bytes());
    input.field(module_type.as_str().as_bytes());
    input.field(source.as_bytes());
    input.finish()
}

/// The fingerprint of a VBA project: its modules' names and fingerprints,
/// and its references' GUIDs and `major.minor` versions.
///
/// Modules are taken in order of name, and references in order of GUID then
/// version, so the order a project lists them in plays no part. A GUID is
/// taken in upper case and a version in lower case, because each is hex
/// digits that a writer may spell in either.
pub fn project(modules: &[ModuleFingerprint], references: &[ReferenceIdentity]) -> Fingerprint {
    let mut modules: Vec<&ModuleFingerprint> = modules.iter().collect();
    modules.sort_by_key(|module| by_name(module));
    let mut references: Vec<(String, String)> = references
        .iter()
        .map(|reference| {
            (
                reference
                    .guid
                    .as_deref()
                    .unwrap_or_default()
                    .to_ascii_uppercase(),
                reference
                    .version
                    .as_deref()
                    .unwrap_or_default()
                    .to_ascii_lowercase(),
            )
        })
        .collect();
    references.sort();
    let mut input = Input::new(PROJECT_TAG);
    input.count(modules.len());
    for module in &modules {
        input.field(module.fingerprint.as_bytes());
    }
    input.count(references.len());
    for (guid, version) in &references {
        input.field(guid.as_bytes());
        input.field(version.as_bytes());
    }
    input.finish()
}

/// The order modules are taken in: by the bytes of their names, and where
/// two are the same, which a well-formed project never has, by the bytes of
/// their fingerprints.
fn by_name(module: &ModuleFingerprint) -> (Vec<u8>, [u8; 32]) {
    (module.name.as_bytes().to_vec(), module.fingerprint.0)
}

/// A source with every line ending LF.
fn normalise(source: &str) -> String {
    source.replace("\r\n", "\n").replace('\r', "\n")
}

/// What is hashed, as it is built.
struct Input(Sha256);

impl Input {
    /// An input whose first field is `tag`, which keeps one kind of input
    /// from ever being read as another.
    fn new(tag: &[u8]) -> Self {
        let mut input = Input(Sha256::new());
        input.field(tag);
        input
    }

    /// A field: its length in bytes, as a little-endian u64, then its bytes.
    fn field(&mut self, bytes: &[u8]) {
        self.count(bytes.len());
        self.0.update(bytes);
    }

    /// A count, as a little-endian u64.
    fn count(&mut self, count: usize) {
        self.0.update((count as u64).to_le_bytes());
    }

    /// The fingerprint of what was put in.
    fn finish(self) -> Fingerprint {
        Fingerprint(self.0.finalize().into())
    }
}
