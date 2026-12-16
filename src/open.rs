//! From the bytes a caller hands over to an opened VBA project.
//!
//! What the bytes are is decided by their first four, never by a name: a zip
//! container (`PK\3\4`) is a package, and a compound file (`D0 CF 11 E0`) is
//! a VBA project given on its own. Anything else is unreadable.
//!
//! Every compound file is opened under `cfb`'s strict validation, and one it
//! refuses is unreadable. There is no permissive fallback: a container that
//! breaks [MS-CFB] is reported, not repaired.

use std::fmt;
use std::io::{Cursor, ErrorKind, Read, Write};

use cfb::CompoundFile;

use crate::error::{Error, ErrorCode, RESAVE, Result};
use crate::language::Host;
use crate::package;

/// The first four bytes of a zip container's first local file header, and so
/// of a package.
const PACKAGE_SIGNATURE: [u8; 4] = *b"PK\x03\x04";

/// The first four bytes of a compound file ([MS-CFB] 2.2).
const COMPOUND_FILE_SIGNATURE: [u8; 4] = [0xD0, 0xCF, 0x11, 0xE0];

/// The storage at the root of a VBA project that holds its modules ([MS-OVBA]
/// 2.2.2). `cfb` compares names as [MS-CFB] 2.6.4 says, without regard to
/// case, so a writer that spells it `vba` is found too.
const VBA: &str = "/VBA";

/// The stream that holds a package encrypted with a password ([MS-OFFCRYPTO]).
const ENCRYPTED_PACKAGE: &str = "/EncryptedPackage";

/// Which signatures over a VBA project its package holds, each a part
/// reached by relationship from the VBA project part ([MS-OFFMACRO2]).
/// Whether a signature is valid is not asked.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct Signatures {
    /// The original kind, over the Contents Hash ([MS-OVBA] 2.4.2).
    pub original: bool,
    /// The agile kind, over the Agile Content Hash.
    pub agile: bool,
    /// The V3 kind, over the V3 Content Hash.
    pub v3: bool,
}

/// What the bytes opened to.
#[derive(Debug)]
pub enum Opened {
    /// A VBA project, given on its own or found in a package.
    VbaProject(VbaProject),
    /// A package with no VBA project: one without macros. This is not an
    /// error, and a verb answers from it as it would from an empty project.
    NoVbaProject,
}

/// A VBA project, opened: the compound file, and the package part it was
/// read from, if it was read from one.
pub struct VbaProject {
    file: CompoundFile<Cursor<Vec<u8>>>,
    part: Option<String>,
    signatures: Option<Signatures>,
    host: Option<Host>,
}

impl VbaProject {
    /// The package part the VBA project was read from, or `None` for one
    /// given on its own.
    pub fn part(&self) -> Option<&str> {
        self.part.as_deref()
    }

    /// The host the package's main document says the VBA project runs in, or
    /// `None` where it says none vbasplice knows, and for a VBA project
    /// given on its own, which has no main document.
    pub fn host(&self) -> Option<Host> {
        self.host
    }

    /// Which signature parts the package's VBA project part reaches, or
    /// `None` for a VBA project given on its own, which has no parts beside
    /// it.
    pub fn signatures(&self) -> Option<Signatures> {
        self.signatures
    }

    /// The bytes of the stream at `path`, from the root of the VBA project:
    /// `PROJECT`, or `VBA/dir`.
    ///
    /// A stream the project does not hold is not found, so that a reader can
    /// try another name for it; whether its absence makes the project
    /// malformed is the reader's to say. A stream that is there but cannot be
    /// read is unreadable.
    pub fn stream(&mut self, path: &str) -> Result<Vec<u8>> {
        let mut bytes = Vec::new();
        self.file
            .open_stream(path)
            .and_then(|mut stream| stream.read_to_end(&mut bytes))
            .map_err(|err| match err.kind() {
                ErrorKind::NotFound => {
                    Error::not_found(format!("the VBA project holds no stream {path}"))
                }
                _ => Error::unreadable(format!(
                    "the VBA project's stream {path} cannot be read: {err}"
                )),
            })?;
        Ok(bytes)
    }

    /// The stream at `path`, which a VBA project must hold: one it does not
    /// is unreadable.
    pub(crate) fn required(&mut self, path: &str) -> Result<Vec<u8>> {
        self.stream(path).map_err(|err| match err.code() {
            ErrorCode::NotFound => Error::unreadable(format!(
                "the VBA project has no {path} stream, so it is damaged; {RESAVE}"
            )),
            _ => err,
        })
    }

    /// The names of the streams directly in the storage at `path`, from the
    /// project's root.
    pub(crate) fn streams_in(&self, path: &str) -> Vec<String> {
        self.file
            .read_storage(path)
            .map(|entries| {
                entries
                    .filter(|entry| entry.is_stream())
                    .map(|entry| entry.name().to_owned())
                    .collect()
            })
            .unwrap_or_default()
    }

    /// Whether the project holds a stream at `path`, from its root.
    pub(crate) fn has_stream(&self, path: &str) -> bool {
        self.file.is_stream(path)
    }

    /// Make the stream at `path`, from the project's root, hold `bytes`.
    ///
    /// The compound file is edited in place, as ADR-0003 decides: `cfb`
    /// moves this stream's sectors, between the mini stream and full sectors
    /// as its new length needs, and leaves every other stream where it was.
    pub(crate) fn write_stream(&mut self, path: &str, bytes: &[u8]) -> Result<()> {
        self.file
            .create_stream(path)
            .and_then(|mut stream| {
                stream.write_all(bytes)?;
                stream.flush()
            })
            .map_err(|err| {
                Error::internal(format!(
                    "the VBA project's stream {path} cannot be written: {err}"
                ))
            })
    }

    /// Take the stream at `path`, from the project's root, out of the
    /// project, in place. Its sectors are freed and keep their bytes.
    pub(crate) fn remove_stream(&mut self, path: &str) -> Result<()> {
        self.file.remove_stream(path).map_err(|err| {
            Error::internal(format!(
                "the VBA project's stream {path} cannot be removed: {err}"
            ))
        })
    }

    /// The bytes of the compound file, as written so far.
    pub(crate) fn into_bytes(mut self) -> Result<Vec<u8>> {
        self.file
            .flush()
            .map_err(|err| Error::internal(format!("the VBA project cannot be written: {err}")))?;
        Ok(self.file.into_inner().into_inner())
    }
}

impl fmt::Debug for VbaProject {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        f.debug_struct("VbaProject")
            .field("part", &self.part)
            .field("signatures", &self.signatures)
            .field("host", &self.host)
            .finish_non_exhaustive()
    }
}

/// Open `bytes` as a package or a VBA project, deciding which by their first
/// four bytes.
pub fn open(bytes: &[u8]) -> Result<Opened> {
    if bytes.starts_with(&PACKAGE_SIGNATURE) {
        let Some(found) = package::vba_project(bytes)? else {
            return Ok(Opened::NoVbaProject);
        };
        let part = found.name;
        let file = compound_file(found.bytes, &format!("the VBA project part {part}"))?;
        if !file.is_storage(VBA) {
            return Err(Error::unreadable(format!(
                "the VBA project part {part} has no VBA storage at its root, so it is not \
                 a VBA project and the package is damaged; if Office opens it, save a \
                 copy from Office and read that"
            )));
        }
        return Ok(Opened::VbaProject(VbaProject {
            file,
            part: Some(part),
            signatures: Some(found.signatures),
            host: found.host,
        }));
    }
    if bytes.starts_with(&COMPOUND_FILE_SIGNATURE) {
        let file = compound_file(bytes.to_vec(), "this compound file")?;
        if !file.is_storage(VBA) {
            return Err(not_a_vba_project(&file));
        }
        return Ok(Opened::VbaProject(VbaProject {
            file,
            part: None,
            signatures: None,
            host: None,
        }));
    }
    Err(Error::unreadable(
        "neither a package nor a VBA project: a package begins PK\\3\\4 and a VBA \
         project begins D0 CF 11 E0, and these bytes begin with neither; give vbasplice \
         a package (.xlsm, .xlsb, .docm, .pptm) or a VBA project on its own",
    ))
}

/// `bytes` as a compound file, under strict validation. `what` names them
/// for the message.
fn compound_file(bytes: Vec<u8>, what: &str) -> Result<CompoundFile<Cursor<Vec<u8>>>> {
    CompoundFile::open_strict(Cursor::new(bytes)).map_err(|err| {
        Error::unreadable(format!(
            "{what} cannot be read as a compound file that keeps to [MS-CFB], which is \
             the only kind vbasplice reads: {err}. It may be damaged; if Office opens \
             it, save a copy from Office and read that"
        ))
    })
}

/// Why a compound file with no `VBA` storage at its root is not opened.
///
/// It is still an Office file, most likely: a legacy workbook or document,
/// which keeps its VBA project in a storage of its own below the root, or a
/// package encrypted with a password, which is a compound file wrapped
/// around the package ([MS-OFFCRYPTO]). Both are refused rather than
/// unreadable, because the container read cleanly and a guard said no.
fn not_a_vba_project(file: &CompoundFile<Cursor<Vec<u8>>>) -> Error {
    if file.is_stream(ENCRYPTED_PACKAGE) {
        return Error::refused(
            "an encrypted package: vbasplice cannot read a package encrypted with a \
             password; save a copy without the password and read that",
        );
    }
    Error::refused(
        "a compound file with no VBA storage at its root, such as a legacy .xls or \
         .doc: legacy formats are not supported yet; save it as a package (.xlsm, \
         .docm) and read that",
    )
}
