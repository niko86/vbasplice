//! Fixtures: VBA projects and packages built in code, from literal streams,
//! so that no test needs a project Office saved, and none is ever committed.
//!
//! [`Project`] builds a VBA project ([MS-OVBA] 2.2) as the bytes of a compound
//! file: `PROJECT`, `PROJECTwm`, `VBA/_VBA_PROJECT`, a compressed `VBA/dir`,
//! and one module stream per [`Module`], each its p-code (invented bytes)
//! followed by its compressed source. It is built in memory and never touches
//! a file. Compression is the codec's own compressor, reached through the
//! test-only `fixtures` feature.
//!
//! Every string in a fixture is invented: the project and module names, the
//! sources, and the paths and descriptions of the references. Only the
//! references' GUIDs are real, because a reader identifies a library by its
//! GUID. Invented bytes (p-code, caches, `__SRP_*`, a signature) are drawn
//! from 0x80 and up, so no text can be read into them.
//!
//! [`Package`] wraps a VBA project, or none, in the smallest package that
//! reaches one by relationship: `[Content_Types].xml`, a workbook, one sheet,
//! the VBA project part and, optionally, signature parts. It has no
//! `docProps`.
//!
//! `PROJECT` carries `CMG=`, `DPB=` and `GC=` lines whether or not the project
//! has a password, as Office writes it, each obfuscated as [MS-OVBA] 2.4.3
//! says, so that a reader must decode them to tell a locked project from one
//! that is not.

#![allow(dead_code, reason = "each suite that includes this uses part of it")]

use std::io::{Cursor, Write};
use std::time::{Duration, UNIX_EPOCH};

use cfb::CompoundFile;
use vbasplice::compression::compress_for_fixtures as compress;

/// The code page a project is in unless it says otherwise: Western European.
pub const WINDOWS_1252: u16 = 1252;

/// The locale a project is in unless it says otherwise: US English.
pub const US_ENGLISH: u32 = 0x0409;

/// How many bytes of invented p-code a module of a project that is not
/// purged carries unless it says otherwise.
pub const P_CODE: usize = 96;

/// The `_VBA_PROJECT` version of a project that is not purged: an Office
/// build's, as an Office build would write it.
pub const VBA_VERSION: u16 = 0x00B2;

/// A module's type, as `dir` and `PROJECT` record it.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Kind {
    Procedural,
    Class,
    Document,
    Designer,
}

/// One module of a [`Project`].
#[derive(Debug, Clone)]
pub struct Module {
    kind: Kind,
    name: String,
    mbcs_name: Option<Vec<u8>>,
    unicode_name_record: bool,
    unicode_name: Option<String>,
    unicode_stream_name: Option<String>,
    source: Option<Vec<u8>>,
    p_code: Option<usize>,
    read_only: bool,
    private: bool,
    hidden: bool,
}

impl Module {
    fn new(kind: Kind, name: &str) -> Self {
        Self {
            kind,
            name: name.to_owned(),
            mbcs_name: None,
            unicode_name_record: true,
            unicode_name: None,
            unicode_stream_name: None,
            source: None,
            p_code: None,
            read_only: false,
            private: false,
            hidden: false,
        }
    }

    pub fn procedural(name: &str) -> Self {
        Self::new(Kind::Procedural, name)
    }

    pub fn class(name: &str) -> Self {
        Self::new(Kind::Class, name)
    }

    /// A module that belongs to a sheet or to the workbook.
    pub fn document(name: &str) -> Self {
        Self::new(Kind::Document, name)
    }

    /// A module that belongs to a form.
    pub fn designer(name: &str) -> Self {
        Self::new(Kind::Designer, name)
    }

    /// The source, which must be ASCII, so that it is the same bytes in
    /// every code page. Without one, the module gets the `Attribute` lines
    /// its type starts with and nothing else.
    pub fn source(self, text: &str) -> Self {
        assert!(text.is_ascii(), "source() takes ASCII; use source_bytes()");
        self.source_bytes(text.as_bytes())
    }

    /// The source as bytes in the project's code page.
    pub fn source_bytes(mut self, bytes: &[u8]) -> Self {
        self.source = Some(bytes.to_vec());
        self
    }

    /// The name in the project's code page, where it is not the Unicode name
    /// (which is also the stream's name). A name that is not ASCII needs one.
    pub fn mbcs_name(mut self, bytes: &[u8]) -> Self {
        self.mbcs_name = Some(bytes.to_vec());
        self
    }

    /// Leave out `MODULENAMEUNICODE`, which is optional, as older writers do.
    pub fn without_unicode_name(mut self) -> Self {
        self.unicode_name_record = false;
        self
    }

    /// What `MODULENAMEUNICODE` says, where it is not the name the module
    /// was made with, which stays the name of its stream.
    pub fn unicode_name(mut self, name: &str) -> Self {
        self.unicode_name = Some(name.to_owned());
        self
    }

    /// What the Unicode copy of `MODULESTREAMNAME` says, where it is not the
    /// name of the stream, which stays the module's Unicode name: as a writer
    /// that gets it wrong leaves it, so that only the MBCS name finds the
    /// stream.
    pub fn unicode_stream_name(mut self, name: &str) -> Self {
        self.unicode_stream_name = Some(name.to_owned());
        self
    }

    /// Mark the module read-only: `MODULEREADONLY`, which is optional.
    pub fn read_only(mut self) -> Self {
        self.read_only = true;
        self
    }

    /// Mark the module private: `MODULEPRIVATE`, which is optional.
    pub fn private(mut self) -> Self {
        self.private = true;
        self
    }

    /// Leave the module out of `PROJECT`, as a tool that hides a module from
    /// the editor does. `dir` still lists it.
    pub fn hidden(mut self) -> Self {
        self.hidden = true;
        self
    }

    /// The locale a project is in unless it says otherwise: US English.
    pub const US_ENGLISH: u32 = 0x0409;

    /// How many bytes of invented p-code precede the source: `MODULEOFFSET`.
    pub fn p_code(mut self, bytes: usize) -> Self {
        self.p_code = Some(bytes);
        self
    }

    fn mbcs(&self) -> Vec<u8> {
        self.mbcs_name.clone().unwrap_or_else(|| {
            assert!(
                self.name.is_ascii(),
                "module {:?} needs an mbcs_name()",
                self.name
            );
            self.name.as_bytes().to_vec()
        })
    }

    /// The source as stored: the one given, or the attributes of its type.
    pub fn source_as_stored(&self) -> Vec<u8> {
        if let Some(source) = &self.source {
            return source.clone();
        }
        let mut text = b"Attribute VB_Name = \"".to_vec();
        text.extend(self.mbcs());
        text.extend(b"\"\r\n");
        text.extend(
            match self.kind {
                Kind::Procedural => "Option Explicit\r\n",
                Kind::Class => {
                    "Attribute VB_GlobalNameSpace = False\r\n\
                 Attribute VB_Creatable = False\r\n\
                 Attribute VB_PredeclaredId = False\r\n\
                 Attribute VB_Exposed = False\r\n\
                 Option Explicit\r\n"
                }
                Kind::Document => {
                    "Attribute VB_Base = \"0{00020820-0000-0000-C000-000000000046}\"\r\n\
                 Attribute VB_GlobalNameSpace = False\r\n\
                 Attribute VB_Creatable = False\r\n\
                 Attribute VB_PredeclaredId = True\r\n\
                 Attribute VB_Exposed = True\r\n\
                 Attribute VB_TemplateDerived = False\r\n\
                 Attribute VB_Customizable = True\r\n"
                }
                Kind::Designer => {
                    "Attribute VB_GlobalNameSpace = False\r\n\
                 Attribute VB_Creatable = False\r\n\
                 Attribute VB_PredeclaredId = True\r\n\
                 Attribute VB_Exposed = False\r\n\
                 Attribute VB_TemplateDerived = False\r\n\
                 Attribute VB_Customizable = False\r\n"
                }
            }
            .bytes(),
        );
        text
    }
}

/// A library a [`Project`] references.
#[derive(Debug, Clone)]
pub struct Reference {
    name: String,
    record: ReferenceRecord,
}

#[derive(Debug, Clone)]
enum ReferenceRecord {
    /// REFERENCEREGISTERED (0x000D).
    Registered { libid: String },
    /// REFERENCEORIGINAL (0x0033) then REFERENCECONTROL (0x002F), as a
    /// control library such as the forms library is recorded.
    Control {
        original: String,
        twiddled: String,
        extended: String,
        type_lib: String,
    },
    /// REFERENCEPROJECT (0x000E): another VBA project, by path, with no GUID.
    Project {
        absolute: String,
        relative: String,
        major: u32,
        minor: u16,
    },
}

impl Reference {
    /// A registered library, by its `*\G{GUID}#major.minor#lcid#path#description`
    /// libid.
    pub fn registered(name: &str, libid: &str) -> Self {
        Self {
            name: name.to_owned(),
            record: ReferenceRecord::Registered {
                libid: libid.to_owned(),
            },
        }
    }

    /// A control library, by its original, twiddled and extended libids and
    /// the GUID of its original type library.
    pub fn control(
        name: &str,
        original: &str,
        twiddled: &str,
        extended: &str,
        type_lib: &str,
    ) -> Self {
        Self {
            name: name.to_owned(),
            record: ReferenceRecord::Control {
                original: original.to_owned(),
                twiddled: twiddled.to_owned(),
                extended: extended.to_owned(),
                type_lib: type_lib.to_owned(),
            },
        }
    }

    /// Another VBA project, by its absolute and relative libids and its
    /// version.
    pub fn project(name: &str, absolute: &str, relative: &str, major: u32, minor: u16) -> Self {
        Self {
            name: name.to_owned(),
            record: ReferenceRecord::Project {
                absolute: absolute.to_owned(),
                relative: relative.to_owned(),
                major,
                minor,
            },
        }
    }

    /// The VBA runtime, which every project references.
    pub fn vba() -> Self {
        Self::registered(
            "VBA",
            r"*\G{000204EF-0000-0000-C000-000000000046}#4.2#9#C:\Fixture\Library\vba.dll#Fixture runtime library",
        )
    }

    /// The host's own library: here, the spreadsheet host's.
    pub fn host() -> Self {
        Self::registered(
            "Excel",
            r"*\G{00020813-0000-0000-C000-000000000046}#1.9#0#C:\Fixture\Library\host.exe#Fixture host library",
        )
    }

    /// OLE Automation.
    pub fn stdole() -> Self {
        Self::registered(
            "stdole",
            r"*\G{00020430-0000-0000-C000-000000000046}#2.0#0#C:\Fixture\Library\stdole.tlb#Fixture automation library",
        )
    }

    /// The shared Office library.
    pub fn office() -> Self {
        Self::registered(
            "Office",
            r"*\G{2DF8D04C-5BFA-101B-BDE5-00AA0044DE52}#2.8#0#C:\Fixture\Library\office.dll#Fixture shared library",
        )
    }

    /// The forms library, a control library, which a project with a form
    /// references.
    pub fn forms() -> Self {
        Self::control(
            "MSForms",
            r"*\G{0D452EE1-E08F-101A-852E-02608C4D0BB4}#2.0#0#C:\Fixture\Library\forms.dll#Fixture forms library",
            // The twiddled libid differs, so that a reader taking it for the
            // original shows.
            r"*\G{0F1C7DE5-0000-4000-8000-0000000000F1}#1.0#0#C:\Fixture\Temp\twiddled.dll#Fixture twiddled library",
            r"*\G{0F1C7DE5-0000-4000-8000-0000000000F0}#2.0#0#C:\Fixture\Temp\forms.exd#Fixture forms library",
            "{0D452EE1-E08F-101A-852E-02608C4D0BB4}",
        )
    }
}

/// A VBA project, built by [`Project::build`].
#[derive(Debug, Clone)]
pub struct Project {
    name: String,
    code_page: u16,
    lcid: u32,
    modules: Vec<Module>,
    references: Vec<Reference>,
    password: bool,
    locked: bool,
    srp: Vec<usize>,
    purged: bool,
    compat_version: bool,
    dir: Option<Vec<u8>>,
}

impl Project {
    /// A project named `VBAProject` in code page 1252, referencing the VBA
    /// runtime, the host's library, OLE Automation and the shared Office
    /// library, with no modules yet.
    pub fn new() -> Self {
        Self {
            name: "VBAProject".to_owned(),
            code_page: WINDOWS_1252,
            lcid: US_ENGLISH,
            modules: Vec::new(),
            references: vec![
                Reference::vba(),
                Reference::host(),
                Reference::stdole(),
                Reference::office(),
            ],
            password: false,
            locked: false,
            srp: Vec::new(),
            purged: false,
            compat_version: true,
            dir: None,
        }
    }

    /// `PROJECTNAME`, and `Name=` in `PROJECT`, which must be ASCII.
    pub fn name(mut self, name: &str) -> Self {
        assert!(name.is_ascii(), "a fixture project's name is ASCII");
        self.name = name.to_owned();
        self
    }

    /// `PROJECTLCID` and `PROJECTLCIDINVOKE`: the locale of the machine
    /// that saved the project.
    pub fn lcid(mut self, lcid: u32) -> Self {
        self.lcid = lcid;
        self
    }

    /// `PROJECTCODEPAGE`. Module names and sources given as bytes must be in
    /// it.
    pub fn code_page(mut self, code_page: u16) -> Self {
        self.code_page = code_page;
        self
    }

    pub fn module(mut self, module: Module) -> Self {
        self.modules.push(module);
        self
    }

    /// Replace the references.
    pub fn references(mut self, references: Vec<Reference>) -> Self {
        self.references = references;
        self
    }

    pub fn reference(mut self, reference: Reference) -> Self {
        self.references.push(reference);
        self
    }

    /// Give the project a password, without locking it for viewing: `DPB=`
    /// holds a password hash, and `GC=` still says visible.
    pub fn password(mut self) -> Self {
        self.password = true;
        self
    }

    /// Lock the project for viewing: it has a password, and `GC=` says the
    /// editor does not show it.
    pub fn locked(mut self) -> Self {
        self.password = true;
        self.locked = true;
        self
    }

    /// Add `__SRP_0`, `__SRP_1` and so on, one of each size, in order.
    pub fn srp_streams(mut self, sizes: &[usize]) -> Self {
        self.srp = sizes.to_vec();
        self
    }

    /// Purge the project: `_VBA_PROJECT` is its 7-byte header with version
    /// 0xFFFF, and no module has p-code, so every `MODULEOFFSET` is 0. A
    /// purged project with `__SRP_*` streams or p-code is a test's mistake,
    /// and building one panics.
    pub fn purged(mut self) -> Self {
        self.purged = true;
        self
    }

    /// Leave out `PROJECTCOMPATVERSION`, which is optional, as writers before
    /// it was added do.
    pub fn without_compat_version(mut self) -> Self {
        self.compat_version = false;
        self
    }

    /// `dir` as the builder writes it, decompressed: for a test to break.
    pub fn decompressed_dir(&self) -> Vec<u8> {
        self.dir()
    }

    /// Write `dir` as these bytes, compressed, in place of what the builder
    /// would write.
    pub fn with_dir(mut self, decompressed: Vec<u8>) -> Self {
        self.dir = Some(decompressed);
        self
    }

    pub fn module_count(&self) -> usize {
        self.modules.len()
    }

    /// The source of the `n`th module, as it is stored.
    pub fn source_of(&self, n: usize) -> Vec<u8> {
        self.modules[n].source_as_stored()
    }

    fn p_code_of(&self, module: &Module) -> usize {
        match module.p_code {
            Some(bytes) => {
                assert!(
                    !self.purged || bytes == 0,
                    "module {:?} has p-code in a purged project",
                    module.name
                );
                bytes
            }
            None if self.purged => 0,
            None => P_CODE,
        }
    }

    /// The bytes of the compound file.
    pub fn build(&self) -> Vec<u8> {
        assert!(
            !self.purged || self.srp.is_empty(),
            "a purged project has no __SRP_* streams"
        );
        let mut file = CompoundFile::create_with_version(cfb::Version::V3, Cursor::new(Vec::new()))
            .expect("a compound file in memory");
        put(&mut file, "/PROJECT", &self.project_stream());
        put(&mut file, "/PROJECTwm", &self.name_map());
        file.create_storage("/VBA").unwrap();
        put(&mut file, "/VBA/_VBA_PROJECT", &self.vba_project_stream());
        let dir = self.dir.clone().unwrap_or_else(|| self.dir());
        put(&mut file, "/VBA/dir", &compress(&dir));
        for module in &self.modules {
            let mut stream = invented(self.p_code_of(module));
            stream.extend(compress(&module.source_as_stored()));
            put(&mut file, &format!("/VBA/{}", module.name), &stream);
        }
        for (n, &size) in self.srp.iter().enumerate() {
            put(&mut file, &format!("/VBA/__SRP_{n}"), &invented(size));
        }
        let mut storages = vec!["/".to_owned(), "/VBA".to_owned()];
        for module in self.modules.iter().filter(|m| m.kind == Kind::Designer) {
            // A form's layout ([MS-OFORMS]) is out of scope; its storage
            // holds only the text that names the form.
            let storage = format!("/{}", module.name);
            file.create_storage(&storage).unwrap();
            put(
                &mut file,
                &format!("{storage}/\u{3}VBFrame"),
                &frame(&module.mbcs()),
            );
            storages.push(storage);
        }
        // Storages are stamped with the time they were made; a fixed time
        // makes a fixture the same bytes on every build.
        let fixed = UNIX_EPOCH + Duration::from_secs(1_000_000_000);
        for storage in &storages {
            file.set_created_time(storage, fixed).unwrap();
            file.set_modified_time(storage, fixed).unwrap();
        }
        file.flush().unwrap();
        file.into_inner().into_inner()
    }

    /// `PROJECT` ([MS-OVBA] 2.3.1): MBCS text, one line per module.
    fn project_stream(&self) -> Vec<u8> {
        let mut text = format!("ID=\"{PROJECT_ID}\"\r\n").into_bytes();
        if self.modules.iter().any(|m| m.kind == Kind::Designer) {
            // The forms package, which a designer module's form belongs to.
            text.extend(b"Package={AC9F2F90-E877-11CE-9F68-00AA00574A4F}\r\n");
        }
        for module in self.modules.iter().filter(|m| !m.hidden) {
            let (key, suffix): (&[u8], &[u8]) = match module.kind {
                Kind::Procedural => (b"Module=", b""),
                Kind::Class => (b"Class=", b""),
                Kind::Document => (b"Document=", b"/&H00000000"),
                Kind::Designer => (b"BaseClass=", b""),
            };
            text.extend(key);
            text.extend(module.mbcs());
            text.extend(suffix);
            text.extend(b"\r\n");
        }
        text.extend(format!("Name=\"{}\"\r\n", self.name).bytes());
        text.extend(b"HelpContextID=\"0\"\r\nVersionCompatible32=\"393222000\"\r\n");
        // Protection state, password and visibility ([MS-OVBA] 2.3.1.15-17).
        // Each line has its own seed, so that between them they step over
        // 0, 1 and 3 ignored bytes.
        let state: [u8; 4] = match self.password {
            true => [0x04, 0, 0, 0],
            false => [0; 4],
        };
        let password: Vec<u8> = match self.password {
            // A PasswordHash (2.3.1.16) of invented bytes: its reserved 0xFF,
            // 27 bytes of key and hash, and its terminator.
            true => [vec![0xFF], invented(27), vec![0x00]].concat(),
            // No password: a single NUL.
            false => vec![0x00],
        };
        let visibility = match self.locked {
            true => 0x00,
            false => 0xFF,
        };
        for (key, seed, data) in [
            ("CMG", 0x31, state.to_vec()),
            ("DPB", 0x93, password),
            ("GC", 0x0F, vec![visibility]),
        ] {
            text.extend(format!("{key}=\"{}\"\r\n", obfuscate(seed, PROJECT_ID, &data)).bytes());
        }
        text.extend(b"\r\n[Host Extender Info]\r\n");
        text.extend(b"&H00000001={3832D640-CF90-11CF-8E43-00A0C911005A};VBE;&H00000000\r\n");
        text.extend(b"\r\n[Workspace]\r\n");
        for module in &self.modules {
            text.extend(module.mbcs());
            text.extend(b"=0, 0, 0, 0, C\r\n");
        }
        text
    }

    /// `PROJECTwm` ([MS-OVBA] 2.3.3): each module's MBCS name and Unicode
    /// name, both terminated, in module order, then a terminator.
    fn name_map(&self) -> Vec<u8> {
        let mut map = Vec::new();
        for module in &self.modules {
            map.extend(module.mbcs());
            map.push(0);
            map.extend(utf16(&module.name));
            map.extend([0, 0]);
        }
        map.extend([0, 0]);
        map
    }

    /// `_VBA_PROJECT` ([MS-OVBA] 2.3.4.1).
    fn vba_project_stream(&self) -> Vec<u8> {
        let version = if self.purged { 0xFFFF } else { VBA_VERSION };
        let mut stream = vec![0xCC, 0x61];
        stream.extend(version.to_le_bytes());
        stream.extend([0x00, 0x00, 0x00]);
        if !self.purged {
            stream.extend(invented(256));
        }
        stream
    }

    /// `dir`, decompressed ([MS-OVBA] 2.3.4.2).
    fn dir(&self) -> Vec<u8> {
        let mut dir = Records::default();
        // PROJECTINFORMATION.
        dir.u32(0x0001, 1); // PROJECTSYSKIND: 32-bit Windows
        if self.compat_version {
            dir.u32(0x004A, 2); // PROJECTCOMPATVERSION
        }
        dir.u32(0x0002, self.lcid); // PROJECTLCID
        dir.u32(0x0014, self.lcid); // PROJECTLCIDINVOKE
        dir.u16(0x0003, self.code_page); // PROJECTCODEPAGE
        dir.record(0x0004, self.name.as_bytes()); // PROJECTNAME
        dir.record(0x0005, b""); // PROJECTDOCSTRING
        dir.record(0x0040, b""); // its Unicode copy
        dir.record(0x0006, b""); // PROJECTHELPFILEPATH
        dir.record(0x003D, b""); // the second help file path
        dir.u32(0x0007, 0); // PROJECTHELPCONTEXT
        dir.u32(0x0008, 0); // PROJECTLIBFLAGS
        // PROJECTVERSION: a Size of 4 that leaves out the last two bytes.
        dir.bytes.extend(0x0009_u16.to_le_bytes());
        dir.bytes.extend(4_u32.to_le_bytes());
        dir.bytes.extend(1_u32.to_le_bytes());
        dir.bytes.extend(0_u16.to_le_bytes());
        dir.record(0x000C, b""); // PROJECTCONSTANTS
        dir.record(0x003C, b""); // its Unicode copy

        for reference in &self.references {
            dir.record(0x0016, reference.name.as_bytes()); // REFERENCENAME
            dir.record(0x003E, &utf16(&reference.name)); // its Unicode copy
            match &reference.record {
                ReferenceRecord::Registered { libid } => {
                    dir.record(0x000D, &libid_then_reserved(libid));
                }
                ReferenceRecord::Control {
                    original,
                    twiddled,
                    extended,
                    type_lib,
                } => {
                    dir.record(0x0033, original.as_bytes());
                    dir.record(0x002F, &libid_then_reserved(twiddled));
                    dir.record(0x0016, reference.name.as_bytes());
                    dir.record(0x003E, &utf16(&reference.name));
                    let mut data = libid_then_reserved(extended);
                    data.extend(guid(type_lib));
                    data.extend(0_u32.to_le_bytes()); // Cookie
                    dir.record(0x0030, &data);
                }
                ReferenceRecord::Project {
                    absolute,
                    relative,
                    major,
                    minor,
                } => {
                    let mut data = (absolute.len() as u32).to_le_bytes().to_vec();
                    data.extend(absolute.as_bytes());
                    data.extend((relative.len() as u32).to_le_bytes());
                    data.extend(relative.as_bytes());
                    data.extend(major.to_le_bytes());
                    data.extend(minor.to_le_bytes());
                    dir.record(0x000E, &data);
                }
            }
        }

        dir.u16(0x000F, self.modules.len() as u16); // PROJECTMODULES
        dir.u16(0x0013, 0xFFFF); // PROJECTCOOKIE
        for module in &self.modules {
            dir.record(0x0019, &module.mbcs()); // MODULENAME
            if module.unicode_name_record {
                let unicode_name = module.unicode_name.as_ref().unwrap_or(&module.name);
                dir.record(0x0047, &utf16(unicode_name));
            }
            dir.record(0x001A, &module.mbcs()); // MODULESTREAMNAME
            let unicode_stream_name = module.unicode_stream_name.as_ref().unwrap_or(&module.name);
            dir.record(0x0032, &utf16(unicode_stream_name)); // its Unicode copy
            dir.record(0x001C, b""); // MODULEDOCSTRING
            dir.record(0x0048, b""); // its Unicode copy
            dir.u32(0x0031, self.p_code_of(module) as u32); // MODULEOFFSET
            dir.u32(0x001E, 0); // MODULEHELPCONTEXT
            dir.u16(0x002C, 0xFFFF); // MODULECOOKIE
            let kind = match module.kind {
                Kind::Procedural => 0x0021,
                Kind::Class | Kind::Document | Kind::Designer => 0x0022,
            };
            dir.record(kind, b""); // MODULETYPE
            if module.read_only {
                dir.record(0x0025, b""); // MODULEREADONLY
            }
            if module.private {
                dir.record(0x0028, b""); // MODULEPRIVATE
            }
            dir.record(0x002B, b""); // terminator
        }
        dir.record(0x0010, b""); // terminator
        dir.bytes
    }
}

/// The project's `ID=` in `PROJECT`: an invented GUID.
const PROJECT_ID: &str = "{0F1C7DE5-0000-4000-8000-000000000001}";

/// `data` obfuscated as [MS-OVBA] 2.4.3.2 says, as the hex `PROJECT` holds:
/// `seed`, then the version and the project key, each XORed with it, then
/// as many ignored bytes as the seed says, the length of `data` and `data`
/// itself, each byte XORed with the sum of the encrypted byte two back and
/// the plain byte one back.
fn obfuscate(seed: u8, project_id: &str, data: &[u8]) -> String {
    let key = project_id.bytes().fold(0_u8, u8::wrapping_add);
    let version_enc = seed ^ 2;
    let key_enc = seed ^ key;
    let mut out = vec![seed, version_enc, key_enc];
    let (mut plain_1, mut enc_1, mut enc_2) = (key, key_enc, version_enc);
    let ignored = vec![0x5A; usize::from((seed & 6) / 2)];
    let length = (data.len() as u32).to_le_bytes();
    for &byte in ignored.iter().chain(&length).chain(data) {
        let enc = byte ^ enc_2.wrapping_add(plain_1);
        out.push(enc);
        enc_2 = enc_1;
        enc_1 = enc;
        plain_1 = byte;
    }
    out.iter().map(|byte| format!("{byte:02X}")).collect()
}

/// A form's `\x03VBFrame` stream: the text that opens a form's definition.
fn frame(name: &[u8]) -> Vec<u8> {
    let mut text = b"VERSION 5.00\r\nBegin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} ".to_vec();
    text.extend(name);
    text.extend(b" \r\n   Caption         =   \"");
    text.extend(name);
    text.extend(b"\"\r\n   ClientHeight    =   3000\r\n   ClientWidth     =   4500\r\nEnd\r\n");
    text
}

/// `dir` records as they are written: `Id`, `Size`, data.
#[derive(Default)]
struct Records {
    bytes: Vec<u8>,
}

impl Records {
    fn record(&mut self, id: u16, data: &[u8]) {
        self.bytes.extend(id.to_le_bytes());
        self.bytes.extend((data.len() as u32).to_le_bytes());
        self.bytes.extend(data);
    }

    fn u16(&mut self, id: u16, value: u16) {
        self.record(id, &value.to_le_bytes());
    }

    fn u32(&mut self, id: u16, value: u32) {
        self.record(id, &value.to_le_bytes());
    }
}

/// A libid as REFERENCEREGISTERED and REFERENCECONTROL hold one: its size,
/// the libid, then six reserved zero bytes.
fn libid_then_reserved(libid: &str) -> Vec<u8> {
    let mut data = (libid.len() as u32).to_le_bytes().to_vec();
    data.extend(libid.as_bytes());
    data.extend([0; 6]);
    data
}

/// A `{XXXXXXXX-XXXX-XXXX-XXXX-XXXXXXXXXXXX}` GUID as its 16 bytes: the first
/// three fields little-endian, the last eight bytes as written.
fn guid(text: &str) -> Vec<u8> {
    let hex: String = text.chars().filter(char::is_ascii_hexdigit).collect();
    assert_eq!(hex.len(), 32, "{text} is a GUID");
    let byte = |i: usize| u8::from_str_radix(&hex[2 * i..2 * i + 2], 16).unwrap();
    let mut bytes: Vec<u8> = (0..16).map(byte).collect();
    bytes[0..4].reverse();
    bytes[4..6].reverse();
    bytes[6..8].reverse();
    bytes
}

/// UTF-16LE, unterminated.
fn utf16(text: &str) -> Vec<u8> {
    text.encode_utf16().flat_map(u16::to_le_bytes).collect()
}

/// `count` invented bytes, all 0x80 and up, so that no text can be read into
/// them.
fn invented(count: usize) -> Vec<u8> {
    (0..count).map(|i| 0x80 | (i % 0x80) as u8).collect()
}

/// Create the stream at `path` holding `bytes`.
fn put(file: &mut CompoundFile<Cursor<Vec<u8>>>, path: &str, bytes: &[u8]) {
    file.create_stream(path)
        .unwrap_or_else(|err| panic!("{path}: {err}"))
        .write_all(bytes)
        .unwrap();
}

/// Where a package keeps its VBA project unless it says otherwise.
pub const VBA_PROJECT_PART: &str = "xl/vbaProject.bin";

/// A package, built by [`Package::build`]: a workbook with one sheet, and
/// a VBA project reached from the workbook by relationship. [`host`] makes
/// it another kind of package, with another main document.
///
/// [`host`]: Package::host
#[derive(Debug, Clone)]
pub struct Package {
    host: Host,
    vba_project: Option<Vec<u8>>,
    vba_project_part: String,
    signatures: Vec<Signature>,
    extra: Vec<(String, Vec<u8>)>,
}

impl Package {
    /// A package holding `vba_project` at `xl/vbaProject.bin`.
    pub fn new(vba_project: Vec<u8>) -> Self {
        Self {
            host: Host::Xlsm,
            vba_project: Some(vba_project),
            vba_project_part: VBA_PROJECT_PART.to_owned(),
            signatures: Vec::new(),
            extra: Vec::new(),
        }
    }

    /// A package with no VBA project, and no relationship to one.
    pub fn without_vba_project() -> Self {
        Self {
            vba_project: None,
            ..Self::new(Vec::new())
        }
    }

    /// Put the VBA project part at `part`, a path under `xl/`.
    pub fn vba_project_at(mut self, part: &str) -> Self {
        assert!(
            part.starts_with("xl/"),
            "the VBA project part sits under xl/"
        );
        self.vba_project_part = part.to_owned();
        self
    }

    /// Make the package `host`'s: its main document, and the folder it and
    /// the VBA project part sit in, are that application's.
    pub fn host(mut self, host: Host) -> Self {
        let file = self.vba_project_part.strip_prefix("xl/").unwrap();
        self.vba_project_part = format!("{}/{file}", host.folder());
        self.host = host;
        self
    }

    /// Add the signature part, of invented bytes, reached by relationship
    /// from the VBA project part and sitting beside it.
    pub fn signed(self) -> Self {
        self.signed_with(Signature::Original)
    }

    /// Add a signature part of the kind given, as [`signed`](Self::signed)
    /// adds the first kind.
    pub fn signed_with(mut self, signature: Signature) -> Self {
        self.signatures.push(signature);
        self
    }

    /// Add a part as it is, with no content type and no relationship: for a
    /// test that needs something the builder does not write, such as
    /// `docProps`.
    pub fn part(mut self, name: &str, bytes: &[u8]) -> Self {
        self.extra.push((name.to_owned(), bytes.to_vec()));
        self
    }

    /// The bytes of the zip container.
    pub fn build(&self) -> Vec<u8> {
        let (folder, file) = self.vba_project_part.rsplit_once('/').unwrap();
        let host = self.host;
        let document = format!("{}/{}", host.folder(), host.document());

        let mut content_types = format!(
            r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/{document}" ContentType="{}"/>"#,
            host.content_type()
        );
        let mut document_rels = Vec::new();
        let mut sheets = Vec::new();
        if let Some((sheet, content_type, bytes)) = host.sheet() {
            content_types.push_str(&format!(
                r#"<Override PartName="/xl/{sheet}" ContentType="{content_type}"/>"#
            ));
            document_rels.push(relationship(
                "rId1",
                "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet",
                sheet,
            ));
            sheets.push((format!("xl/{sheet}"), bytes));
        }
        let mut parts: Vec<(String, Vec<u8>)> = Vec::new();
        if let Some(vba_project) = &self.vba_project {
            content_types.push_str(&format!(
                r#"<Override PartName="/{}" ContentType="application/vnd.ms-office.vbaProject"/>"#,
                self.vba_project_part
            ));
            document_rels.push(relationship(
                "rId2",
                "http://schemas.microsoft.com/office/2006/relationships/vbaProject",
                self.vba_project_part
                    .strip_prefix(&format!("{}/", host.folder()))
                    .unwrap(),
            ));
            parts.push((self.vba_project_part.clone(), vba_project.clone()));
            let mut signature_rels = Vec::new();
            for (n, signature) in self.signatures.iter().enumerate() {
                let (name, content_type, kind) = signature.part();
                content_types.push_str(&format!(
                    r#"<Override PartName="/{folder}/{name}" ContentType="{content_type}"/>"#
                ));
                signature_rels.push(relationship(&format!("rId{}", n + 1), kind, name));
                parts.push((format!("{folder}/{name}"), invented(64)));
            }
            if !signature_rels.is_empty() {
                parts.push((
                    format!("{folder}/_rels/{file}.rels"),
                    relationships(&signature_rels).into_bytes(),
                ));
            }
        }
        content_types.push_str("</Types>");

        let mut all = vec![
            ("[Content_Types].xml".to_owned(), content_types.into_bytes()),
            (
                "_rels/.rels".to_owned(),
                relationships(&[relationship(
                    "rId1",
                    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument",
                    &document,
                )])
                .into_bytes(),
            ),
            (document.clone(), host.document_bytes()),
            (
                format!("{}/_rels/{}.rels", host.folder(), host.document()),
                relationships(&document_rels).into_bytes(),
            ),
        ];
        all.extend(sheets);
        all.extend(parts);
        all.extend(self.extra.iter().cloned());

        let mut zip = zip::ZipWriter::new(Cursor::new(Vec::new()));
        let options = zip::write::SimpleFileOptions::default()
            .compression_method(zip::CompressionMethod::Deflated);
        for (name, bytes) in all {
            zip.start_file(name, options).unwrap();
            zip.write_all(&bytes).unwrap();
        }
        zip.finish().unwrap().into_inner()
    }
}

/// The application a package is for, which its main document says by its
/// content type. The parts of every kind but [`Xlsm`](Host::Xlsm) are
/// invented: a main document of the right name and content type, and in an
/// `.xlsb` one sheet, each of invented bytes where Office's are binary.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Host {
    /// An Excel workbook with macros, in XML: the default.
    Xlsm,
    /// An Excel workbook with macros, in binary parts.
    Xlsb,
    /// A Word document with macros.
    Docm,
    /// A PowerPoint presentation with macros.
    Pptm,
}

impl Host {
    /// The folder the main document and the VBA project part sit in.
    pub fn folder(self) -> &'static str {
        match self {
            Host::Xlsm | Host::Xlsb => "xl",
            Host::Docm => "word",
            Host::Pptm => "ppt",
        }
    }

    /// The main document's name in [`folder`](Self::folder).
    fn document(self) -> &'static str {
        match self {
            Host::Xlsm => "workbook.xml",
            Host::Xlsb => "workbook.bin",
            Host::Docm => "document.xml",
            Host::Pptm => "presentation.xml",
        }
    }

    /// The main document's content type, as Office writes it.
    pub fn content_type(self) -> &'static str {
        match self {
            Host::Xlsm => "application/vnd.ms-excel.sheet.macroEnabled.main+xml",
            Host::Xlsb => "application/vnd.ms-excel.sheet.binary.macroEnabled.main",
            Host::Docm => "application/vnd.ms-word.document.macroEnabled.main+xml",
            Host::Pptm => "application/vnd.ms-powerpoint.presentation.macroEnabled.main+xml",
        }
    }

    fn document_bytes(self) -> Vec<u8> {
        match self {
            Host::Xlsm => WORKBOOK.as_bytes().to_vec(),
            Host::Xlsb => invented(48),
            Host::Docm => DOCUMENT.as_bytes().to_vec(),
            Host::Pptm => PRESENTATION.as_bytes().to_vec(),
        }
    }

    /// A workbook's one sheet: its path under `xl/`, its content type and
    /// its bytes. Word and PowerPoint have none.
    fn sheet(self) -> Option<(&'static str, &'static str, Vec<u8>)> {
        match self {
            Host::Xlsm => Some((
                "worksheets/sheet1.xml",
                "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml",
                SHEET.as_bytes().to_vec(),
            )),
            Host::Xlsb => Some((
                "worksheets/sheet1.bin",
                "application/vnd.ms-excel.worksheet",
                invented(32),
            )),
            Host::Docm | Host::Pptm => None,
        }
    }
}

/// A kind of signature over a VBA project ([MS-OVBA] 2.4.2), each in a part
/// of its own beside the VBA project part.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Signature {
    /// The first kind, over the Contents Hash.
    Original,
    /// The agile kind, over the Agile Content Hash.
    Agile,
    /// The V3 kind, over the V3 Content Hash.
    V3,
}

impl Signature {
    /// The part's name, its content type, and the type of the relationship
    /// to it from the VBA project part.
    fn part(self) -> (&'static str, &'static str, &'static str) {
        match self {
            Signature::Original => (
                "vbaProjectSignature.bin",
                "application/vnd.ms-office.vbaProjectSignature",
                "http://schemas.microsoft.com/office/2006/relationships/vbaProjectSignature",
            ),
            Signature::Agile => (
                "vbaProjectSignatureAgile.bin",
                "application/vnd.ms-office.vbaProjectSignatureAgile",
                "http://schemas.microsoft.com/office/2014/relationships/vbaProjectSignatureAgile",
            ),
            Signature::V3 => (
                "vbaProjectSignatureV3.bin",
                "application/vnd.ms-office.vbaProjectSignatureV3",
                "http://schemas.microsoft.com/office/2020/07/relationships/vbaProjectSignatureV3",
            ),
        }
    }
}

const WORKBOOK: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><workbookPr codeName="ThisWorkbook"/><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>"#;

const SHEET: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetPr codeName="Sheet1"/><sheetData/></worksheet>"#;

const DOCUMENT: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body/></w:document>"#;

const PRESENTATION: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"/>"#;

fn relationship(id: &str, kind: &str, target: &str) -> String {
    format!(r#"<Relationship Id="{id}" Type="{kind}" Target="{target}"/>"#)
}

fn relationships(each: &[String]) -> String {
    format!(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{}</Relationships>"#,
        each.concat()
    )
}

/// One of each kind of VBA project the builder makes, by name: what a test
/// that must hold for every fixture, such as reopening each under strict
/// validation, or #15's check that none carries identity, goes through.
pub fn projects() -> Vec<(&'static str, Project)> {
    let plain = Project::new()
        .module(Module::document("ThisWorkbook"))
        .module(Module::document("Sheet1"))
        .module(Module::procedural("Module1").source(
            "Attribute VB_Name = \"Module1\"\r\nOption Explicit\r\n\r\n\
             Public Function Probe() As String\r\n    Probe = \"old\"\r\nEnd Function\r\n",
        ))
        .module(Module::class("Class1"));
    // Several chunks of source, in a stream past the 4096-byte cutoff.
    let long_source: String = (0..200)
        .map(|n| format!("Public Sub Step{n}()\r\n    Debug.Print {n}\r\nEnd Sub\r\n"))
        .collect();
    vec![
        ("plain", plain.clone()),
        (
            "with a form",
            plain
                .clone()
                .module(Module::designer("UserForm1"))
                .reference(Reference::forms()),
        ),
        (
            "Unicode name not the MBCS name",
            Project::new().module(Module::procedural("Συνάρτηση").mbcs_name(b"Synartisi")),
        ),
        (
            "no MODULENAMEUNICODE",
            Project::new().module(Module::procedural("Module1").without_unicode_name()),
        ),
        (
            "code page 1251",
            Project::new().code_page(1251).module(
                Module::procedural("Модуль1")
                    .mbcs_name(b"\xCC\xEE\xE4\xF3\xEB\xFC1")
                    .source_bytes(b"Attribute VB_Name = \"\xCC\xEE\xE4\xF3\xEB\xFC1\"\r\n"),
            ),
        ),
        ("password", plain.clone().password()),
        ("locked", plain.clone().locked()),
        (
            "__SRP_* streams and a long module",
            plain
                .clone()
                .srp_streams(&[40, 5000])
                .module(Module::procedural("Long").source(&long_source).p_code(5000)),
        ),
        (
            "purged",
            plain
                .purged()
                .module(Module::procedural("Long").source(&long_source)),
        ),
        ("no modules", Project::new()),
    ]
}

/// One package for each host the builder makes one for, each with a plain
/// VBA project, by name: what the identity test reads beside
/// [`packages`], which are all `.xlsm`.
pub fn hosts() -> Vec<(&'static str, Package)> {
    let plain = Project::new()
        .module(Module::document("ThisWorkbook"))
        .module(Module::procedural("Module1"))
        .build();
    [
        ("xlsm", Host::Xlsm),
        ("xlsb", Host::Xlsb),
        ("docm", Host::Docm),
        ("pptm", Host::Pptm),
    ]
    .into_iter()
    .map(|(name, host)| (name, Package::new(plain.clone()).host(host)))
    .collect()
}

/// One of each kind of package the builder makes, by name.
pub fn packages() -> Vec<(&'static str, Package)> {
    let plain = || {
        Project::new()
            .module(Module::document("ThisWorkbook"))
            .module(Module::document("Sheet1"))
            .module(Module::procedural("Module1"))
            .build()
    };
    vec![
        ("plain", Package::new(plain())),
        ("signed", Package::new(plain()).signed()),
        (
            "every kind of signature",
            Package::new(plain())
                .signed()
                .signed_with(Signature::Agile)
                .signed_with(Signature::V3),
        ),
        (
            "VBA project part moved",
            Package::new(plain())
                .vba_project_at("xl/macros/project.bin")
                .signed(),
        ),
        ("no VBA project", Package::without_vba_project()),
    ]
}
