//! The code page a VBA project's MBCS strings are in.
//!
//! `PROJECTCODEPAGE` names it, and a project that names one is read in it,
//! or refused where `encoding_rs` has no encoding for it. A project can also
//! record 0, `CP_ACP`: whatever the ANSI code page was on the machine that
//! saved it, which a reader on another machine cannot know. Refusing those
//! would leave them unread, so one is chosen instead, and the choice is
//! reported:
//!
//! - the ANSI code page of the project's locale (`PROJECTLCID`), which on
//!   the machine that saved it is most likely what 0 meant;
//! - checked against the names `dir` stores twice, in the code page and in
//!   UTF-16, which say for certain whether a code page is right where they
//!   are not ASCII. Where the locale's code page does not turn them into
//!   their UTF-16 copies, the first Windows ANSI code page that does is used.
//!
//! Where every name is ASCII nothing can confirm the choice, and where no
//! code page fits the names the locale's is used anyway; either way the
//! report says so.

use std::fmt;

use encoding_rs::{Encoding, UTF_16BE, UTF_16LE};

use crate::dir::Dir;
use crate::error::{Error, Result};

/// The Windows ANSI code pages, tried in this order after the locale's.
const ANSI_CODE_PAGES: [u16; 14] = [
    1252, 1250, 1251, 1253, 1254, 1255, 1256, 1257, 1258, 874, 932, 936, 949, 950,
];

/// The code page a project that records 0 is read in, and why.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct AssumedCodePage {
    /// The code page chosen.
    pub code_page: u16,
    /// `PROJECTLCID`, or 0 where `dir` has none.
    pub lcid: u32,
    /// What the project's names say about the choice.
    pub evidence: Evidence,
}

/// What a project's names say about the code page chosen for it.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Evidence {
    /// Every name stored twice decodes, in the code page chosen, to its
    /// UTF-16 copy, and at least one is not ASCII.
    Names,
    /// Every name is ASCII, the same in every code page, so the choice is
    /// the locale's alone.
    Unconfirmed,
    /// No code page tried turns the names into their UTF-16 copies, so the
    /// choice is the locale's alone.
    Contradicted,
}

impl fmt::Display for AssumedCodePage {
    /// The warning that goes with the choice.
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        let AssumedCodePage {
            code_page,
            lcid,
            evidence,
        } = self;
        write!(
            f,
            "the VBA project records code page 0, which means the code page of \
             whichever machine saved it, so vbasplice reads it as {code_page}, "
        )?;
        match evidence {
            Evidence::Names => write!(
                f,
                "the code page in which its names decode to the Unicode copies it \
                 also stores"
            ),
            Evidence::Unconfirmed => write!(
                f,
                "the code page of its locale ({lcid:#06x}); its names are all ASCII, \
                 so nothing confirms it, and text outside ASCII may be wrong"
            ),
            Evidence::Contradicted => write!(
                f,
                "the code page of its locale ({lcid:#06x}), though its names match \
                 their Unicode copies in no code page vbasplice tried, so text outside \
                 ASCII may be wrong"
            ),
        }
    }
}

/// The code page a project is read in: its encoding, and the choice made
/// where the project records none.
pub(crate) struct CodePage {
    pub encoding: &'static Encoding,
    pub assumed: Option<AssumedCodePage>,
}

/// The code page `dir` says a project is in, or one chosen for it where it
/// says 0.
pub(crate) fn resolve(dir: &Dir) -> Result<CodePage> {
    if dir.code_page != 0 {
        return Ok(CodePage {
            encoding: encoding(dir.code_page)?,
            assumed: None,
        });
    }
    let lcid = dir.lcid.unwrap_or(0);
    let locale = ansi_code_page(lcid);
    let names = names_stored_twice(dir);
    let (code_page, evidence) = match names.is_empty() {
        true => (locale, Evidence::Unconfirmed),
        false => std::iter::once(locale)
            .chain(ANSI_CODE_PAGES)
            .find(|&candidate| decodes_all(candidate, &names))
            .map_or((locale, Evidence::Contradicted), |found| {
                (found, Evidence::Names)
            }),
    };
    Ok(CodePage {
        encoding: encoding(code_page)?,
        assumed: Some(AssumedCodePage {
            code_page,
            lcid,
            evidence,
        }),
    })
}

/// The encoding of a code page, if `encoding_rs` has one that can hold the
/// MBCS strings of a VBA project, which UTF-16 cannot.
pub(crate) fn encoding(code_page: u16) -> Result<&'static Encoding> {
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

/// The module and reference names `dir` stores both in the code page and in
/// UTF-16, where the first is not ASCII: the only ones that can tell code
/// pages apart.
fn names_stored_twice(dir: &Dir) -> Vec<(&[u8], String)> {
    let modules = dir
        .modules
        .iter()
        .map(|module| (&module.name, &module.name_unicode));
    let references = dir
        .references
        .iter()
        .map(|reference| (&reference.name, &reference.name_unicode));
    modules
        .chain(references)
        .filter(|(mbcs, _)| !mbcs.is_ascii())
        .filter_map(|(mbcs, unicode)| {
            let unicode = unicode.as_deref()?;
            let units: Vec<u16> = unicode
                .as_chunks::<2>()
                .0
                .iter()
                .map(|&pair| u16::from_le_bytes(pair))
                .collect();
            Some((mbcs.as_slice(), String::from_utf16_lossy(&units)))
        })
        .collect()
}

/// Whether every name decodes, in `code_page`, to its UTF-16 copy.
fn decodes_all(code_page: u16, names: &[(&[u8], String)]) -> bool {
    let Ok(encoding) = encoding(code_page) else {
        return false;
    };
    names.iter().all(|(mbcs, unicode)| {
        let (text, replaced) = encoding.decode_without_bom_handling(mbcs);
        !replaced && text == *unicode
    })
}

/// The Windows ANSI code page of a locale: of its language, and for the few
/// languages written in more than one script, of its script. A locale this
/// does not know, or one with no ANSI code page, gets 1252, Western
/// European.
fn ansi_code_page(lcid: u32) -> u16 {
    let language = lcid & 0x03FF;
    match (language, lcid & 0xFFFF) {
        // Chinese: traditional in Taiwan, Hong Kong and Macao, simplified
        // elsewhere.
        (0x04, 0x0404 | 0x0C04 | 0x1404) => 950,
        (0x04, _) => 936,
        (0x11, _) => 932,                // Japanese
        (0x12, _) => 949,                // Korean
        (0x1E, _) => 874,                // Thai
        (0x2A, _) => 1258,               // Vietnamese
        (0x08, _) => 1253,               // Greek
        (0x0D, _) => 1255,               // Hebrew
        (0x01 | 0x20 | 0x29, _) => 1256, // Arabic, Urdu, Persian
        (0x25..=0x27, _) => 1257,        // Estonian, Latvian, Lithuanian
        (0x1F, _) => 1254,               // Turkish
        // Azerbaijani and Uzbek: Latin script is Turkish, Cyrillic Cyrillic.
        (0x2C, 0x082C) | (0x43, 0x0843) => 1251,
        (0x2C | 0x43, _) => 1254,
        // Croatian, Serbian and Bosnian share a language: the Cyrillic
        // locales are Cyrillic, the rest Central European.
        (0x1A, 0x0C1A | 0x1C1A | 0x201A | 0x281A | 0x301A) => 1251,
        (0x1A, _) => 1250,
        // Bulgarian, Russian, Ukrainian, Belarusian, Tajik, Macedonian,
        // Kazakh, Kyrgyz, Tatar, Mongolian.
        (0x02 | 0x19 | 0x22 | 0x23 | 0x28 | 0x2F | 0x3F | 0x40 | 0x44 | 0x50, _) => 1251,
        // Czech, Hungarian, Polish, Romanian, Slovak, Albanian, Slovenian.
        (0x05 | 0x0E | 0x15 | 0x18 | 0x1B | 0x1C | 0x24, _) => 1250,
        _ => 1252,
    }
}
