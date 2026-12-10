//! What `info` reports on a VBA project as a whole.
//!
//! Most of it is read from `dir` and from the headers of streams: the name,
//! code page and references from `dir`, the version of the p-code from
//! `_VBA_PROJECT`, and the caches from what `VBA` holds. Whether the project
//! is locked, and whether it has a password, are in `PROJECT`'s `GC=` and
//! `DPB=` lines, which Office writes whatever their answer, obfuscated as
//! [MS-OVBA] 2.4.3 says; so they are decoded rather than looked for. The
//! signatures are not in the VBA project at all but beside it in the
//! package, and are found when it is opened.

use crate::error::{Error, RESAVE, Result};
use encoding_rs::Encoding;

use crate::code_page::{self, AssumedCodePage};
use crate::dir::{DirReference, Target};
use crate::modules::{decode, utf16};
use crate::open::{Signatures, VbaProject};

/// The storage that holds the modules and the caches.
const VBA: &str = "VBA";
/// The stream whose header carries the version of the project's p-code.
const VBA_PROJECT: &str = "VBA/_VBA_PROJECT";
/// What every `__SRP_*` stream's name starts with.
const SRP: &str = "__SRP_";

/// A VBA project, as a whole.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Info {
    /// `PROJECTNAME`, decoded from the code page.
    pub name: String,
    /// `PROJECTCODEPAGE`: 0 where the project records none.
    pub code_page: u16,
    /// The code page the project is read in, where it records none and
    /// vbasplice had to choose one.
    pub assumed_code_page: Option<AssumedCodePage>,
    /// How many modules `dir` lists.
    pub module_count: usize,
    /// The `Version` in `_VBA_PROJECT`: the Office build whose p-code the
    /// project carries. A purged project has 0xFFFF, which [MS-OVBA] asks
    /// every writer for, so it does not by itself say the project is purged;
    /// [`p_code`](Self::p_code) says that.
    pub vba_project_version: u16,
    /// How many `__SRP_*` streams `VBA` holds.
    pub srp_stream_count: usize,
    /// Whether any module stream holds p-code before its source.
    pub p_code: bool,
    /// Whether the project is locked for viewing: whether `GC=` says the
    /// editor does not show it without its password.
    pub locked: bool,
    /// Whether the project has a password: whether `DPB=` holds a password
    /// hash. A project can have one and not be locked, when the password
    /// guards only its properties.
    pub password: bool,
    /// Which signature parts the package's VBA project part reaches, or
    /// `None` for a VBA project given on its own.
    pub signatures: Option<Signatures>,
    /// The references, in the order `dir` gives them.
    pub references: Vec<Reference>,
}

/// A library or VBA project that a VBA project references.
///
/// What a reference's libid ([MS-OVBA] 2.1.1.8) does not say is `None`: a
/// VBA project has no GUID, and a libid that does not keep to the
/// specification gives none of its fields.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Reference {
    /// Its Unicode name, or its name where it has none.
    pub name: String,
    /// The library's GUID, as the libid writes it.
    pub guid: Option<String>,
    /// Its major and minor version, `major.minor`, in the hexadecimal digits
    /// a libid writes them in. A VBA project's, which `dir` holds as numbers,
    /// is written the same way, in lower case as Office writes a libid's.
    pub version: Option<String>,
    /// Where the machine that saved the project found it. It can name that
    /// machine's user.
    pub path: Option<String>,
}

impl VbaProject {
    /// What the project says about itself as a whole.
    pub fn info(&mut self) -> Result<Info> {
        let dir = self.dir()?;
        let code_page = code_page::resolve(&dir)?;
        let encoding = code_page.encoding;
        let protection = protection(&self.required("PROJECT")?)?;
        Ok(Info {
            name: decode(encoding, &dir.name).into_owned(),
            code_page: dir.code_page,
            assumed_code_page: code_page.assumed,
            module_count: dir.modules.len(),
            vba_project_version: self.vba_project_version()?,
            srp_stream_count: self
                .streams_in(VBA)
                .iter()
                .filter(|name| is_srp(name))
                .count(),
            p_code: dir.modules.iter().any(|module| module.offset > 0),
            locked: protection.locked,
            password: protection.password,
            signatures: self.signatures(),
            references: dir
                .references
                .iter()
                .map(|reference| self::reference(reference, encoding))
                .collect::<Result<_>>()?,
        })
    }

    /// The `Version` field of `_VBA_PROJECT` ([MS-OVBA] 2.3.4.1), which
    /// follows its 2-byte `Reserved1`.
    fn vba_project_version(&mut self) -> Result<u16> {
        match self.required(VBA_PROJECT)?.as_slice() {
            &[_, _, low, high, _, _, _, ..] => Ok(u16::from_le_bytes([low, high])),
            short => Err(Error::unreadable(format!(
                "the VBA project's {VBA_PROJECT} stream holds {} bytes, fewer than the \
                 7 of its header, so the project is damaged; {RESAVE}",
                short.len()
            ))),
        }
    }
}

/// Whether a stream in `VBA` is one of the `__SRP_*` caches ([MS-OVBA]
/// 2.2.6). Names are compared without regard to case, as [MS-CFB] does.
fn is_srp(name: &str) -> bool {
    name.get(..SRP.len())
        .is_some_and(|prefix| prefix.eq_ignore_ascii_case(SRP))
}

/// A reference, decoded.
fn reference(reference: &DirReference, encoding: &'static Encoding) -> Result<Reference> {
    let mbcs = decode(encoding, &reference.name).into_owned();
    let name = match &reference.name_unicode {
        Some(unicode) => utf16(unicode, &format!("Unicode REFERENCENAME for {mbcs}"))?,
        None => mbcs,
    };
    let (guid, version, path) = match &reference.target {
        Some(Target::Libid(libid)) => libid_fields(&decode(encoding, libid)),
        Some(Target::Project {
            libid,
            major,
            minor,
        }) => (
            None,
            Some(format!("{major:x}.{minor:x}")),
            project_path(&decode(encoding, libid)),
        ),
        None => (None, None, None),
    };
    Ok(Reference {
        name,
        guid,
        version,
        path,
    })
}

/// A reference's GUID and version, as fingerprint scheme fp1 takes them:
/// read from the bytes of its libid without decoding the rest of it, so that
/// neither its name nor its path, which play no part, can stop a
/// fingerprint. A GUID and a version are ASCII ([MS-OVBA] 2.1.1.8), so one
/// that is not is refused rather than decoded to U+FFFD. `position` counts
/// the reference from 1, for the message.
pub(crate) fn identity(
    reference: &DirReference,
    position: usize,
) -> Result<(Option<String>, Option<String>)> {
    match &reference.target {
        Some(Target::Libid(libid)) => {
            let Some(fields) = libid
                .strip_prefix(br"*\G")
                .or_else(|| libid.strip_prefix(br"*\H"))
            else {
                return Ok((None, None));
            };
            let mut fields = fields.split(|&byte| byte == b'#');
            let mut next = || match fields.next() {
                Some(field) if !field.is_ascii() => Err(Error::refused(format!(
                    "reference {position}'s libid holds a GUID or version that is not \
                     ASCII, so it has no fingerprint: one taken over U+FFFD in its place \
                     could match a different reference's; {RESAVE}"
                ))),
                Some(field) if !field.is_empty() => {
                    Ok(Some(String::from_utf8_lossy(field).into_owned()))
                }
                _ => Ok(None),
            };
            Ok((next()?, next()?))
        }
        Some(Target::Project { major, minor, .. }) => {
            Ok((None, Some(format!("{major:x}.{minor:x}"))))
        }
        None => Ok((None, None)),
    }
}

/// The GUID, version and path of a library's libid, which is
/// `*\G{GUID}#major.minor#lcid#path#description` (`*\H` on a Mac).
fn libid_fields(libid: &str) -> (Option<String>, Option<String>, Option<String>) {
    let Some(fields) = libid
        .strip_prefix(r"*\G")
        .or_else(|| libid.strip_prefix(r"*\H"))
    else {
        return (None, None, None);
    };
    let mut fields = fields.split('#');
    let mut next = || {
        fields
            .next()
            .filter(|field| !field.is_empty())
            .map(str::to_owned)
    };
    let guid = next();
    let version = next();
    let _lcid = next();
    (guid, version, next())
}

/// The path of a VBA project's libid, which is `*\C` and the path (`*\D`
/// on a Mac).
fn project_path(libid: &str) -> Option<String> {
    libid
        .strip_prefix(r"*\C")
        .or_else(|| libid.strip_prefix(r"*\D"))
        .filter(|path| !path.is_empty())
        .map(str::to_owned)
}

/// What the protection lines of `PROJECT` say.
struct Protection {
    locked: bool,
    password: bool,
}

/// Read `PROJECT`'s `DPB=` and `GC=` lines ([MS-OVBA] 2.3.1.16-17), which
/// come before its first section. Office writes both whether or not there is
/// a password, so it is what they hold, not whether they are there, that
/// counts. A project with neither has no password and is shown.
fn protection(project: &[u8]) -> Result<Protection> {
    let mut protection = Protection {
        locked: false,
        password: false,
    };
    let lines = project
        .split(|&byte| byte == b'\n')
        .map(|line| line.strip_suffix(b"\r").unwrap_or(line))
        .take_while(|line| !line.starts_with(b"["));
    for line in lines {
        let Some(equals) = line.iter().position(|&byte| byte == b'=') else {
            continue;
        };
        let (key, value) = (&line[..equals], &line[equals + 1..]);
        match key {
            // No password is a single NUL; anything else is a PasswordHash.
            b"DPB" => protection.password = deobfuscate("DPB", value)? != [0x00],
            // Not visible is 0x00, and visible 0xFF.
            b"GC" => protection.locked = deobfuscate("GC", value)? == [0x00],
            _ => {}
        }
    }
    Ok(protection)
}

/// The data a protection line holds, undoing the obfuscation of [MS-OVBA]
/// 2.4.3.3: a seed, the version and the project key XORed with it, as many
/// ignored bytes as the seed says, then the data's length and the data, each
/// byte XORed with the sum of the encrypted byte two back and the plain byte
/// one back. `key` names the line for the message.
fn deobfuscate(key: &str, value: &[u8]) -> Result<Vec<u8>> {
    let malformed = || {
        Error::unreadable(format!(
            "the PROJECT stream's {key}= line is not obfuscated as [MS-OVBA] 2.4.3 \
             says, so the project is malformed; {RESAVE}"
        ))
    };
    let value = value
        .strip_prefix(b"\"")
        .and_then(|value| value.strip_suffix(b"\""))
        .ok_or_else(malformed)?;
    let bytes = unhex(value).ok_or_else(malformed)?;
    let (&[seed, version_enc, key_enc], rest) = bytes.split_first_chunk().ok_or_else(malformed)?;
    if seed ^ version_enc != 2 {
        return Err(malformed());
    }
    let (mut plain_1, mut enc_1, mut enc_2) = (seed ^ key_enc, key_enc, version_enc);
    let mut plain = rest.iter().map(|&enc| {
        let byte = enc ^ enc_2.wrapping_add(plain_1);
        enc_2 = enc_1;
        enc_1 = enc;
        plain_1 = byte;
        byte
    });
    let ignored = usize::from((seed & 6) / 2);
    let length: Vec<u8> = plain.by_ref().skip(ignored).take(4).collect();
    let length = <[u8; 4]>::try_from(length).map_err(|_| malformed())?;
    let data: Vec<u8> = plain.collect();
    match u32::from_le_bytes(length) as usize == data.len() {
        true => Ok(data),
        false => Err(malformed()),
    }
}

/// Hex digits as the bytes they spell.
fn unhex(digits: &[u8]) -> Option<Vec<u8>> {
    if !digits.len().is_multiple_of(2) {
        return None;
    }
    digits
        .chunks_exact(2)
        .map(|pair| u8::from_str_radix(std::str::from_utf8(pair).ok()?, 16).ok())
        .collect()
}
