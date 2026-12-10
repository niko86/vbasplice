//! A VBA project's modules: what `dir` and `PROJECT` say each one is, and
//! its source.
//!
//! `dir` gives the modules, their order, their names and streams, and whether
//! each is procedural. Whether one that is not procedural is a class, a
//! document or a designer module only `PROJECT` says ([MS-OVBA] 2.3.1.3), so
//! a module `dir` says is not procedural and `PROJECT` does not list is
//! unreadable: there is no type to give it. A procedural module `PROJECT`
//! does not list, as a tool that hides modules from the editor leaves it, is
//! listed all the same.
//!
//! Every MBCS string is in the project's code page (`PROJECTCODEPAGE`),
//! decoded through `encoding_rs`. A code page it has no encoding for is
//! refused.

use std::borrow::Cow;

use encoding_rs::{Encoding, UTF_16BE, UTF_16LE};

use crate::compression::decompress;
use crate::dir::{self, DirModule};
use crate::error::{Error, RESAVE, Result};
use crate::open::VbaProject;

/// What kind of module one is.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum ModuleType {
    /// A standard module: `Module=` in `PROJECT`.
    Procedural,
    /// A class module: `Class=`.
    Class,
    /// A module that belongs to a sheet or to the workbook: `Document=`.
    Document,
    /// A module that belongs to a form: `BaseClass=`.
    Designer,
}

impl ModuleType {
    /// The type as the answers spell it.
    pub fn as_str(self) -> &'static str {
        match self {
            ModuleType::Procedural => "procedural",
            ModuleType::Class => "class",
            ModuleType::Document => "document",
            ModuleType::Designer => "designer",
        }
    }
}

/// One module of a VBA project.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Module {
    name: String,
    unicode_name: Option<String>,
    stream_name: String,
    module_type: ModuleType,
    offset: u32,
}

impl Module {
    /// `MODULENAME`, decoded from the code page.
    pub fn name(&self) -> &str {
        &self.name
    }

    /// `MODULENAMEUNICODE`, which older writers leave out.
    pub fn unicode_name(&self) -> Option<&str> {
        self.unicode_name.as_deref()
    }

    /// The name a module is asked for by: its Unicode name, or its name
    /// where it has none.
    pub fn display_name(&self) -> &str {
        self.unicode_name().unwrap_or(self.name())
    }

    /// The name of the module stream, under `VBA`, as the project holds it.
    pub fn stream_name(&self) -> &str {
        &self.stream_name
    }

    pub fn module_type(&self) -> ModuleType {
        self.module_type
    }

    /// Whether the module stream holds p-code before the source: whether
    /// `MODULEOFFSET` is past its first byte.
    pub fn has_p_code(&self) -> bool {
        self.offset > 0
    }
}

/// A project's modules, in `dir` order, and the code page their names and
/// sources are in.
#[derive(Debug, Clone)]
pub struct Modules {
    modules: Vec<Module>,
    encoding: &'static Encoding,
}

impl Modules {
    /// No modules: what a package with no VBA project has.
    pub fn none() -> Self {
        Modules {
            modules: Vec::new(),
            encoding: encoding_rs::WINDOWS_1252,
        }
    }

    pub fn iter(&self) -> impl Iterator<Item = &Module> {
        self.modules.iter()
    }

    pub fn is_empty(&self) -> bool {
        self.modules.is_empty()
    }

    /// The module whose Unicode name is `name`, without regard to case. One
    /// with no Unicode name is matched by its name.
    ///
    /// No module by that name is not found. Two, whose names differ only in
    /// case, make the project malformed, because VBA does not tell them apart.
    pub fn find(&self, name: &str) -> Result<&Module> {
        let wanted = name.to_lowercase();
        let mut matches = self
            .modules
            .iter()
            .filter(|module| module.display_name().to_lowercase() == wanted);
        let Some(found) = matches.next() else {
            return Err(Error::not_found(format!(
                "the VBA project has no module named {name}; the modules verb lists \
                 the modules it has"
            )));
        };
        if let Some(other) = matches.next() {
            return Err(Error::unreadable(format!(
                "the VBA project has two modules named {name}, {} and {}, whose names \
                 differ only in case, which VBA does not allow, so the project is \
                 malformed; {RESAVE}",
                found.display_name(),
                other.display_name()
            )));
        }
        Ok(found)
    }

    /// A module's source, as [`VbaProject::source`] reads it, as text: its
    /// trailing NULs trimmed, decoded from the code page, and its line endings
    /// as they are stored.
    pub fn decode(&self, source: &[u8]) -> Source {
        let end = source
            .iter()
            .rposition(|&byte| byte != 0)
            .map_or(0, |at| at + 1);
        let (text, replaced) = self.encoding.decode_without_bom_handling(&source[..end]);
        Source {
            text: text.into_owned(),
            replaced,
        }
    }
}

/// A module's source as text.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Source {
    /// The text, with U+FFFD for every run of bytes that did not decode.
    pub text: String,
    /// Whether any bytes did not decode.
    pub replaced: bool,
}

impl VbaProject {
    /// The project's modules, in `dir` order.
    pub fn modules(&mut self) -> Result<Modules> {
        let dir = decompress(&self.required("VBA/dir")?).map_err(|err| {
            Error::unreadable(format!(
                "the VBA project's dir stream cannot be read: {}, so the project is \
                 damaged; {RESAVE}",
                err.message()
            ))
        })?;
        let dir = dir::parse(&dir)?;
        let encoding = encoding(dir.code_page)?;
        let declared = declared(&self.required("PROJECT")?);
        let modules = dir
            .modules
            .iter()
            .map(|module| self.module(module, encoding, &declared))
            .collect::<Result<_>>()?;
        Ok(Modules { modules, encoding })
    }

    /// A module's source, decompressed from its stream past its p-code, and
    /// otherwise untouched: in the code page, and with any NULs a raw last
    /// chunk left at its end.
    pub fn source(&mut self, module: &Module) -> Result<Vec<u8>> {
        let stream = self.required(&format!("VBA/{}", module.stream_name))?;
        let compressed = stream.get(module.offset as usize..).ok_or_else(|| {
            Error::unreadable(format!(
                "the module {}'s source starts at byte {} of its stream, which holds \
                 only {}, so the project is damaged; {RESAVE}",
                module.display_name(),
                module.offset,
                stream.len()
            ))
        })?;
        decompress(compressed).map_err(|err| {
            Error::unreadable(format!(
                "the module {}'s source cannot be read: {}, so the project is \
                 damaged; {RESAVE}",
                module.display_name(),
                err.message()
            ))
        })
    }

    /// The stream at `path`, which a VBA project must hold.
    fn required(&mut self, path: &str) -> Result<Vec<u8>> {
        self.stream(path).map_err(|err| match err.code() {
            crate::ErrorCode::NotFound => Error::unreadable(format!(
                "the VBA project has no {path} stream, so it is damaged; {RESAVE}"
            )),
            _ => err,
        })
    }

    fn module(
        &self,
        module: &DirModule,
        encoding: &'static Encoding,
        declared: &[Declaration],
    ) -> Result<Module> {
        let name = decode(encoding, &module.name).into_owned();
        let unicode_name = module
            .name_unicode
            .as_deref()
            .map(|bytes| utf16(bytes, &name, "MODULENAMEUNICODE"))
            .transpose()?;
        let module_type = module_type(module, &name, declared)?;
        let unicode_stream = utf16(
            &module.stream_name_unicode,
            &name,
            "its Unicode stream name",
        )?;
        let mbcs_stream = decode(encoding, &module.stream_name).into_owned();
        let stream_name = [unicode_stream, mbcs_stream]
            .into_iter()
            .find(|candidate| self.has_module_stream(candidate))
            .ok_or_else(|| {
                Error::unreadable(format!(
                    "the VBA project has no stream for the module {name}, so it is \
                     damaged; {RESAVE}"
                ))
            })?;
        Ok(Module {
            name,
            unicode_name,
            stream_name,
            module_type,
            offset: module.offset,
        })
    }

    /// Whether `VBA` holds a stream called `name`. A name that would reach
    /// outside `VBA` names no module stream.
    fn has_module_stream(&self, name: &str) -> bool {
        !name.is_empty()
            && !name.contains(['/', '\\', '\0'])
            && self.has_stream(&format!("VBA/{name}"))
    }
}

/// A `PROJECT` line that lists a module: the type it gives and the module's
/// MBCS name.
struct Declaration {
    module_type: ModuleType,
    name: Vec<u8>,
}

/// The modules `PROJECT` lists ([MS-OVBA] 2.3.1.3). The lines that list them
/// come before the first section, `[Host Extender Info]`, and a line this has
/// no use for is passed over.
fn declared(project: &[u8]) -> Vec<Declaration> {
    project
        .split(|&byte| byte == b'\n')
        .map(|line| line.strip_suffix(b"\r").unwrap_or(line))
        .take_while(|line| !line.starts_with(b"["))
        .filter_map(|line| {
            let equals = line.iter().position(|&byte| byte == b'=')?;
            let (key, value) = (&line[..equals], &line[equals + 1..]);
            let module_type = match key {
                b"Module" => ModuleType::Procedural,
                b"Class" => ModuleType::Class,
                b"BaseClass" => ModuleType::Designer,
                b"Document" => ModuleType::Document,
                _ => return None,
            };
            // A document module's line ends `/&H` and its version.
            let name = match module_type {
                ModuleType::Document => value.split(|&byte| byte == b'/').next()?,
                _ => value,
            };
            Some(Declaration {
                module_type,
                name: name.to_vec(),
            })
        })
        .collect()
}

/// A module's type, from `dir`'s `MODULETYPE` and `PROJECT`'s line for it.
fn module_type(module: &DirModule, name: &str, declared: &[Declaration]) -> Result<ModuleType> {
    let line = declared
        .iter()
        .find(|line| line.name.eq_ignore_ascii_case(&module.name))
        .map(|line| line.module_type);
    match (module.procedural, line) {
        (true, None | Some(ModuleType::Procedural)) => Ok(ModuleType::Procedural),
        (false, Some(ModuleType::Procedural)) => Err(Error::unreadable(format!(
            "the dir stream says the module {name} is not procedural, but the PROJECT \
             stream declares it procedural, so the project is malformed; {RESAVE}"
        ))),
        (false, Some(module_type)) => Ok(module_type),
        (false, None) => Err(Error::unreadable(format!(
            "the module {name} is not procedural, and the PROJECT stream does not \
             say whether it is a class, document or designer module, so the project \
             is malformed; it may have been hidden from the editor. {RESAVE}"
        ))),
        (true, Some(module_type)) => Err(Error::unreadable(format!(
            "the dir stream says the module {name} is procedural, but the PROJECT \
             stream declares it a {} module, so the project is malformed; {RESAVE}",
            module_type.as_str()
        ))),
    }
}

/// The encoding of a code page, if `encoding_rs` has one that can hold the
/// MBCS strings of a VBA project, which UTF-16 cannot.
fn encoding(code_page: u16) -> Result<&'static Encoding> {
    codepage::to_encoding_no_replacement(code_page)
        .filter(|&encoding| encoding != UTF_16LE && encoding != UTF_16BE)
        .ok_or_else(|| {
            Error::refused(format!(
                "the VBA project is in code page {code_page}, which vbasplice cannot \
                 decode; save it from an Office whose language uses a code page \
                 vbasplice supports, such as 1252, and read that"
            ))
        })
}

/// `bytes`, in the code page, as text. A byte that does not decode becomes
/// U+FFFD.
fn decode<'a>(encoding: &'static Encoding, bytes: &'a [u8]) -> Cow<'a, str> {
    encoding.decode_without_bom_handling(bytes).0
}

/// A UTF-16LE record of the module `name` as text. `what` names the record.
fn utf16(bytes: &[u8], name: &str, what: &str) -> Result<String> {
    let malformed = || {
        Error::unreadable(format!(
            "the dir stream's {what} for the module {name} is not UTF-16, so the \
             project is malformed; {RESAVE}"
        ))
    };
    if !bytes.len().is_multiple_of(2) {
        return Err(malformed());
    }
    let units: Vec<u16> = bytes
        .chunks_exact(2)
        .map(|pair| u16::from_le_bytes([pair[0], pair[1]]))
        .collect();
    String::from_utf16(&units).map_err(|_| malformed())
}
