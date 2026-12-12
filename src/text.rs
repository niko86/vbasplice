//! A new source as text: read from UTF-8, and encoded into the project's
//! code page, the reverse of what `get` does.
//!
//! The encoding is the one `get` decodes with, from the same `codepage`
//! table, so that `get`, edit, `put`, `get` gives back what was edited. A
//! character the code page cannot hold is refused rather than replaced:
//! `encoding_rs`'s plain `encode` would put an HTML character reference in
//! its place and succeed. So is one the code page holds only as another
//! character, as Shift_JIS stores the yen sign as the byte that reads back as
//! a backslash: whatever is stored must read back as what was given.
//!
//! A project that records code page 0 is in whichever code page the machine
//! that saved it used. `get` reads it in one it chooses, and warns; a write
//! has no business guessing, so only ASCII, which is the same in every ANSI
//! code page, is written there, and `--raw` is the way to store anything else.
//!
//! Where a refusal points, it gives the line and the column, counted in
//! characters from 1, as an editor shows them. Lines end at a line feed, so a
//! carriage return before one is the last character of its line.

use encoding_rs::{EncoderResult, Encoding};

use crate::code_page::AssumedCodePage;
use crate::error::{Error, Result};

/// `bytes`, a new source, as text: refused where they are not UTF-8, at the
/// first byte that is not, by its offset and by line and column.
///
/// # Errors
///
/// [`Refused`](crate::ErrorCode::Refused) for bytes that are not UTF-8.
pub fn from_utf8(bytes: &[u8]) -> Result<&str> {
    std::str::from_utf8(bytes).map_err(|err| {
        let at = err.valid_up_to();
        let before = std::str::from_utf8(&bytes[..at]).expect("valid up to here");
        Error::refused(format!(
            "the new source is not UTF-8 from byte offset {at} ({}) on, and put reads \
             its source as UTF-8; save it as UTF-8, or give --raw to store its bytes as \
             they are, which must then be in the project's code page",
            position(before)
        ))
    })
}

/// `text` in `encoding`, the project's code page, or in a code-page-0
/// project, where `assumed` is the code page chosen to read it in, `text`
/// itself, if it is ASCII.
///
/// # Errors
///
/// [`Refused`](crate::ErrorCode::Refused) for a character the code page
/// cannot hold, or holds only as another, and in a code-page-0 project for
/// any character beyond ASCII.
pub(crate) fn encode(
    text: &str,
    encoding: &'static Encoding,
    assumed: Option<AssumedCodePage>,
) -> Result<Vec<u8>> {
    if let Some(assumed) = assumed {
        return match text.char_indices().find(|(_, c)| !c.is_ascii()) {
            None => Ok(text.as_bytes().to_vec()),
            Some((at, c)) => Err(Error::refused(format!(
                "the new source holds {} at {}, beyond ASCII, and the VBA project \
                 records code page 0, which means the code page of whichever machine \
                 saved it, so vbasplice cannot know how to store it; if the project is \
                 in code page {}, as get assumes, convert the source to that code page \
                 and give --raw, or keep the source to ASCII",
                named(c),
                position(&text[..at]),
                assumed.code_page
            ))),
        };
    }
    let code_page = codepage::from_encoding(encoding)
        .map_or_else(|| encoding.name().to_owned(), |number| number.to_string());
    let refuse = |at: usize, c: char, how: &str| {
        Error::refused(format!(
            "the new source holds {} at {}, which code page {code_page}, the VBA \
             project's, {how}; replace it with characters the code page holds, or, in \
             a string, build it at run time with ChrW(&H{:X})",
            named(c),
            position(&text[..at]),
            u32::from(c)
        ))
    };
    // UTF-16, which a VBA project's code page cannot be, encodes as UTF-8 in
    // `encoding_rs`; `code_page::encoding` refuses it before a project opens.
    if encoding.output_encoding() != encoding {
        return Err(Error::refused(format!(
            "the VBA project is in code page {code_page}, which vbasplice cannot encode \
             into; give --raw to store the source's bytes as they are"
        )));
    }
    let mut encoder = encoding.new_encoder();
    let mut bytes = Vec::with_capacity(
        encoder
            .max_buffer_length_from_utf8_without_replacement(text.len())
            .unwrap_or(text.len()),
    );
    let mut read = 0;
    loop {
        let (result, consumed) =
            encoder.encode_from_utf8_to_vec_without_replacement(&text[read..], &mut bytes, true);
        read += consumed;
        match result {
            EncoderResult::InputEmpty => break,
            EncoderResult::OutputFull => bytes.reserve(text.len() - read + 16),
            // The character is consumed with what came before it.
            EncoderResult::Unmappable(c) => {
                return Err(refuse(read - c.len_utf8(), c, "cannot hold"));
            }
        }
    }
    let (back, _) = encoding.decode_without_bom_handling(&bytes);
    if back != text {
        let mut stored = back.chars();
        let (at, c) = text
            .char_indices()
            .find(|&(_, given)| stored.next() != Some(given))
            .or_else(|| text.char_indices().last())
            .expect("text that differs from what it reads back as is not empty");
        return Err(refuse(at, c, "holds only as another character"));
    }
    Ok(bytes)
}

/// A character as a refusal names it: itself, and its code point.
fn named(c: char) -> String {
    format!("{c} (U+{:04X})", u32::from(c))
}

/// Where the text after `before` starts: its line and column, from 1.
fn position(before: &str) -> String {
    let line = before.matches('\n').count() + 1;
    let line_start = before.rfind('\n').map_or(0, |at| at + 1);
    let column = before[line_start..].chars().count() + 1;
    format!("line {line}, column {column}")
}
