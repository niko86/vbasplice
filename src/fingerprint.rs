//! Fingerprint schemes fp1 and fp2: a hash of a module, and of a whole VBA
//! project, that does not change with whichever Office last saved the
//! package.
//!
//! Each scheme has its specification, frozen: `docs/fingerprint.md` for fp1
//! and `docs/fingerprint-fp2.md` for fp2, which is fp1 with a form's
//! `VB_Base` line dropped. This module is one implementation of both. A
//! change to what either hashes is a new scheme, never an edit to one.

use std::fmt;

use sha2::{Digest, Sha256};

use crate::code_page::AssumedCodePage;
use crate::dir::{DirReference, Target};
use crate::error::{Error, Result};
use crate::modules::ModuleType;
use crate::open::VbaProject;

/// The rules a fingerprint is computed under, each frozen in its own
/// document.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum Scheme {
    /// `docs/fingerprint.md`.
    Fp1,
    /// `docs/fingerprint-fp2.md`: fp1, but a form's `VB_Base` line, whose
    /// GUIDs Excel makes new at every save, is dropped before it is hashed.
    Fp2,
}

impl Scheme {
    /// Every scheme, oldest first.
    pub const ALL: [Scheme; 2] = [Scheme::Fp1, Scheme::Fp2];

    /// The scheme as its fingerprints are tagged and as the command line
    /// names it.
    pub fn as_str(self) -> &'static str {
        match self {
            Scheme::Fp1 => "fp1",
            Scheme::Fp2 => "fp2",
        }
    }

    /// One line on what the scheme hashes, and where it is specified.
    pub fn description(self) -> &'static str {
        match self {
            Scheme::Fp1 => "keeps every Attribute line (docs/fingerprint.md)",
            Scheme::Fp2 => "fp1, but drops a form's VB_Base line (docs/fingerprint-fp2.md)",
        }
    }

    /// The scheme named `name`, if there is one.
    pub fn named(name: &str) -> Option<Scheme> {
        Scheme::ALL
            .into_iter()
            .find(|scheme| scheme.as_str() == name)
    }

    /// Whether the scheme drops `VB_Base` from a module of `module_type`:
    /// fp2 does from a form, whose `VB_Base` Excel writes anew at every save.
    fn drops_base(self, module_type: ModuleType) -> bool {
        self == Scheme::Fp2 && module_type == ModuleType::Designer
    }
}

/// What an input is a fingerprint of, which its tag names.
#[derive(Debug, Clone, Copy)]
enum Kind {
    Module,
    Project,
}

/// A fingerprint: the scheme it was computed under, and the 32 bytes of a
/// SHA-256 hash. Printed as the scheme's name, `:`, and the hash's 64
/// lower-case hex digits, so that a printed fingerprint says which scheme
/// to compare it under.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub struct Fingerprint {
    scheme: Scheme,
    hash: [u8; 32],
}

impl Fingerprint {
    /// The scheme it was computed under.
    pub fn scheme(&self) -> Scheme {
        self.scheme
    }

    /// The 32 bytes of the hash.
    pub fn as_bytes(&self) -> &[u8; 32] {
        &self.hash
    }
}

impl fmt::Display for Fingerprint {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        write!(f, "{}:", self.scheme.as_str())?;
        self.hash
            .iter()
            .try_for_each(|byte| write!(f, "{byte:02x}"))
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
    /// The fingerprint of every module, and of the project as a whole, under
    /// `scheme`.
    ///
    /// A module whose source, or whose name where it has no Unicode name,
    /// does not decode from the project's code page is refused: U+FFFD in
    /// place of what did not decode could make two different modules give
    /// one fingerprint.
    pub fn fingerprints(&mut self, scheme: Scheme) -> Result<Fingerprints> {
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
                fingerprint: self::module(scheme, name, module.module_type(), &source.text),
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
        let project_fingerprint = project(scheme, &fingerprints, &references);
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

/// The fingerprint of a module under `scheme`: its name (the Unicode name,
/// or the name where it has none), its type, and its source as text, decoded
/// from its stored bytes once their trailing NULs are trimmed.
///
/// CRLF and lone CR in the source become LF. Under fp2 a form, a designer
/// module, also loses its `VB_Base` line. Nothing else is normalised: the
/// other `Attribute` lines are kept, and so is a NUL in the text, which only
/// the stored bytes are trimmed of.
pub fn module(scheme: Scheme, name: &str, module_type: ModuleType, source: &str) -> Fingerprint {
    let mut source = normalise(source);
    if scheme.drops_base(module_type) {
        source = without_base(&source);
    }
    let mut input = Input::new(scheme, Kind::Module);
    input.field(name.as_bytes());
    input.field(module_type.as_str().as_bytes());
    input.field(source.as_bytes());
    input.finish()
}

/// The fingerprint of a VBA project under `scheme`: its modules' names and
/// fingerprints, and its references' GUIDs and `major.minor` versions.
///
/// Modules are taken in order of name, and references in order of GUID then
/// version, so the order a project lists them in plays no part. A GUID is
/// taken in upper case and a version in lower case, because each is hex
/// digits that a writer may spell in either.
///
/// # Panics
///
/// If a module's fingerprint was computed under another scheme: a project
/// fingerprint over another scheme's module fingerprints would be neither
/// scheme's.
pub fn project(
    scheme: Scheme,
    modules: &[ModuleFingerprint],
    references: &[ReferenceIdentity],
) -> Fingerprint {
    if let Some(other) = modules
        .iter()
        .find(|module| module.fingerprint.scheme != scheme)
    {
        panic!(
            "a module was fingerprinted under {}, and the project is under {}",
            other.fingerprint.scheme.as_str(),
            scheme.as_str()
        );
    }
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
    let mut input = Input::new(scheme, Kind::Project);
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
    (module.name.as_bytes().to_vec(), module.fingerprint.hash)
}

/// A source with every line ending LF.
fn normalise(source: &str) -> String {
    source.replace("\r\n", "\n").replace('\r', "\n")
}

/// A source whose line endings are LF, without its `VB_Base` lines: split at
/// every LF, every line that sets `VB_Base` dropped, and the rest joined
/// with LF again.
fn without_base(source: &str) -> String {
    source
        .split('\n')
        .filter(|line| !sets_base(line))
        .collect::<Vec<_>>()
        .join("\n")
}

/// Whether a line sets `VB_Base`: `Attribute`, a space, any spaces or tabs,
/// `VB_Base`, any spaces or tabs, then `=`, each word in any ASCII case.
fn sets_base(line: &str) -> bool {
    let blanks: &[char] = &[' ', '\t'];
    let Some(rest) = strip_word(line, "Attribute ") else {
        return false;
    };
    strip_word(rest.trim_start_matches(blanks), "VB_Base")
        .is_some_and(|rest| rest.trim_start_matches(blanks).starts_with('='))
}

/// `text` after `word`, if it begins with `word` in any ASCII case.
fn strip_word<'a>(text: &'a str, word: &str) -> Option<&'a str> {
    let start = text.get(..word.len())?;
    start
        .eq_ignore_ascii_case(word)
        .then(|| &text[word.len()..])
}

/// What is hashed, as it is built, and the scheme it is built under.
struct Input {
    scheme: Scheme,
    hash: Sha256,
}

impl Input {
    /// An input under `scheme` whose first field is its tag, such as
    /// `fp2 module`: the scheme's name, a space and the kind of input. The
    /// tag keeps one scheme's input, and one kind of input, from ever being
    /// read as another.
    fn new(scheme: Scheme, kind: Kind) -> Self {
        let kind = match kind {
            Kind::Module => "module",
            Kind::Project => "project",
        };
        let mut input = Input {
            scheme,
            hash: Sha256::new(),
        };
        input.field(format!("{} {kind}", scheme.as_str()).as_bytes());
        input
    }

    /// A field: its length in bytes, as a little-endian u64, then its bytes.
    fn field(&mut self, bytes: &[u8]) {
        self.count(bytes.len());
        self.hash.update(bytes);
    }

    /// A count, as a little-endian u64.
    fn count(&mut self, count: usize) {
        self.hash.update((count as u64).to_le_bytes());
    }

    /// The fingerprint of what was put in.
    fn finish(self) -> Fingerprint {
        Fingerprint {
            scheme: self.scheme,
            hash: self.hash.finalize().into(),
        }
    }
}
