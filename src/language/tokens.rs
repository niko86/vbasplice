//! The tokenizer: a source cut into tokens by the lexical grammar of
//! [MS-VBAL] section 3.
//!
//! It is vbasplice's own (ADR-0005). Every byte of the source belongs to
//! exactly one token, a slice of it, so the tokens concatenate back to the
//! source: a character the grammar gives no token is a token of its own, and
//! nothing fails. Whitespace and line terminators are tokens too, where the
//! grammar folds them into the token that follows ([MS-VBAL] 3.3), because a
//! later rewrite has to leave them where they are.
//!
//! A token is as long as the grammar lets it be. That is how Office reads
//! `5^` at a line's end as a LongLong literal, and why the editor writes an
//! operator with a space on each side.

/// What a token is.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(super) enum Kind {
    /// A line terminator ([MS-VBAL] 3.2.1): CRLF, CR, LF, U+2028 or U+2029,
    /// kept as it is.
    LineEnd,
    /// A run of whitespace characters, `WSC` ([MS-VBAL] 3.2.2).
    Whitespace,
    /// The underscore and line terminator of a line continuation ([MS-VBAL]
    /// 3.2.2). The whitespace the grammar wants before it is the token
    /// before.
    Continuation,
    /// A `'` comment up to the end of its logical line ([MS-VBAL] 3.3.1),
    /// which is past any line continuation in it.
    Comment,
    /// A string token ([MS-VBAL] 3.3.4).
    String,
    /// A date token ([MS-VBAL] 3.3.3).
    Date,
    /// A number token, with its type suffix ([MS-VBAL] 3.3.2).
    Number,
    /// An identifier, reserved or not, with its type suffix ([MS-VBAL] 3.3.5,
    /// 3.3.5.3).
    Identifier,
    /// A `[foreign name]` ([MS-VBAL] 3.3.5.3).
    ForeignName,
    /// The `#` that opens a conditional compilation line ([MS-VBAL] 3.4).
    Directive,
    /// A special token ([MS-VBAL] 3.3.1), or the `:=` of a named argument.
    Special,
    /// A character the lexical grammar gives no token.
    Unknown,
}

/// One token: what it is, and the slice of the source it covers.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(super) struct Token<'a> {
    pub(super) kind: Kind,
    pub(super) text: &'a str,
}

/// The tokens of `source`, in order, covering every byte of it.
pub(super) fn tokenize(source: &str) -> Vec<Token<'_>> {
    let mut tokens: Vec<Token<'_>> = Vec::new();
    let mut at = 0;
    // Whether nothing but whitespace has come since the logical line began,
    // which is where a conditional compilation line's `#` stands.
    let mut line_start = true;
    while let Some(first) = source[at..].chars().next() {
        let rest = &source[at..];
        let after_whitespace = tokens
            .last()
            .is_some_and(|token| token.kind == Kind::Whitespace);
        let (kind, len) = next(rest, first, line_start, after_whitespace);
        line_start = match kind {
            Kind::LineEnd => true,
            Kind::Whitespace | Kind::Continuation => line_start,
            _ => false,
        };
        tokens.push(Token {
            kind,
            text: &rest[..len],
        });
        at += len;
    }
    tokens
}

/// The kind and the length in bytes of the token `rest` starts with, whose
/// first character is `first`.
fn next(rest: &str, first: char, line_start: bool, after_whitespace: bool) -> (Kind, usize) {
    if let Some(len) = line_end(rest) {
        return (Kind::LineEnd, len);
    }
    if is_wsc(first) {
        return (Kind::Whitespace, run(rest, is_wsc));
    }
    let found = match first {
        // [MS-VBAL] 3.2.2: a line continuation is whitespace, an underscore
        // and a line terminator, with nothing between the last two.
        '_' if after_whitespace => line_end(&rest[1..]).map(|end| (Kind::Continuation, 1 + end)),
        '\'' => Some((Kind::Comment, comment(rest))),
        '"' => Some((Kind::String, string(rest))),
        '#' if line_start && opens_directive(rest) => Some((Kind::Directive, 1)),
        '#' => date(rest).map(|len| (Kind::Date, len)),
        '0'..='9' | '.' | '&' => number(rest).map(|len| (Kind::Number, len)),
        '[' => foreign_name(rest).map(|len| (Kind::ForeignName, len)),
        // `:=` is one token here, so that the `:` that separates statements
        // is always a token of its own.
        ':' if rest[1..].starts_with('=') => Some((Kind::Special, 2)),
        _ if first.is_alphabetic() => Some((Kind::Identifier, identifier(rest))),
        _ => None,
    };
    found.unwrap_or(match first {
        // [MS-VBAL] 3.3.1, `special-token`.
        ',' | '.' | '!' | '#' | '&' | '(' | ')' | '*' | '+' | '-' | '/' | ':' | ';' | '<' | '='
        | '>' | '?' | '\\' | '^' => (Kind::Special, 1),
        _ => (Kind::Unknown, first.len_utf8()),
    })
}

/// The length of the line terminator `text` starts with, if it starts with
/// one ([MS-VBAL] 3.2.1). CRLF is one terminator.
pub(super) fn line_end(text: &str) -> Option<usize> {
    ["\r\n", "\r", "\n", "\u{2028}", "\u{2029}"]
        .into_iter()
        .find(|end| text.starts_with(end))
        .map(str::len)
}

/// Whether `c` is a whitespace character, `WSC` ([MS-VBAL] 3.2.2): tab, the
/// end-of-medium character, space, the ideographic space, and the rest of
/// Unicode class Zs but the no-break space, which a Windows code page holds
/// above 0x7F.
fn is_wsc(c: char) -> bool {
    matches!(
        c,
        '\t' | '\u{19}' | ' ' | '\u{1680}' | '\u{2000}'
            ..='\u{200A}' | '\u{202F}' | '\u{205F}' | '\u{3000}'
    )
}

/// The length in bytes of the characters at the start of `text` that
/// `wanted` holds for.
fn run(text: &str, wanted: impl Fn(char) -> bool) -> usize {
    text.find(|c| !wanted(c)).unwrap_or(text.len())
}

/// `text` without the whitespace characters it starts with.
fn skip_wsc(text: &str) -> &str {
    &text[run(text, is_wsc)..]
}

/// Where the physical line `text` starts in ends: the offset of its line
/// terminator, or the end of `text`.
fn physical_line(text: &str) -> usize {
    text.find(['\r', '\n', '\u{2028}', '\u{2029}'])
        .unwrap_or(text.len())
}

/// Whether `text`, the start of a physical line up to its terminator, ends
/// in the whitespace and underscore of a line continuation.
fn ends_in_continuation(text: &str) -> bool {
    text.strip_suffix('_')
        .is_some_and(|before| before.ends_with(is_wsc))
}

/// The length of the comment `rest` starts with: from its `'` to the end of
/// the logical line, its terminator left out ([MS-VBAL] 3.3.1,
/// `comment-body`). A line continuation is part of a comment's body, so a
/// comment whose line ends in one goes on to the next line.
fn comment(rest: &str) -> usize {
    let mut end = 0;
    loop {
        end += physical_line(&rest[end..]);
        match line_end(&rest[end..]) {
            Some(terminator) if ends_in_continuation(&rest[1..end]) => end += terminator,
            _ => return end,
        }
    }
}

/// The length of the string token `rest` starts with ([MS-VBAL] 3.3.4): from
/// its quote to the quote that closes it, where two quotes together are a
/// quote in the string and close nothing. One with no closing quote ends at
/// the end of its line, or before the line continuation that ends the line.
fn string(rest: &str) -> usize {
    let line = &rest[..physical_line(rest)];
    let mut chars = line.char_indices().skip(1).peekable();
    while let Some((at, c)) = chars.next() {
        if c != '"' {
            continue;
        }
        match chars.peek() {
            Some((_, '"')) => {
                chars.next();
            }
            _ => return at + 1,
        }
    }
    match ends_in_continuation(line) && line.len() < rest.len() {
        true => {
            let before = line[..line.len() - 1].trim_end_matches(is_wsc).len();
            // The opening quote is the least a string is.
            before.max(1)
        }
        false => line.len(),
    }
}

/// The words that follow `#` on a conditional compilation line ([MS-VBAL]
/// 3.4.1, 3.4.2).
const DIRECTIVES: [&str; 6] = ["const", "if", "elseif", "else", "end", "endif"];

/// Whether the `#` that `rest` starts with opens a conditional compilation
/// line: one of the directives' words follows it.
fn opens_directive(rest: &str) -> bool {
    let after = skip_wsc(&rest[1..]);
    let word = &after[..run(after, |c| c.is_ascii_alphabetic())];
    DIRECTIVES
        .iter()
        .any(|directive| word.eq_ignore_ascii_case(directive))
}

/// The length of the date token `rest` starts with, if its `#` opens one
/// ([MS-VBAL] 3.3.3): what lies between it and the next `#` on the line is a
/// date or a time by the grammar. So the `#` of a file number opens none.
fn date(rest: &str) -> Option<usize> {
    let line = &rest[..physical_line(rest)];
    let close = 1 + line[1..].find('#')?;
    let between = skip_wsc(&line[1..close]).trim_end_matches(is_wsc);
    is_date_or_time(between).then_some(close + 1)
}

/// Whether the whole of `text` is a `date-or-time`: a date, a time, or a
/// date, whitespace and a time.
fn is_date_or_time(text: &str) -> bool {
    let whole = |rest: &&str| rest.is_empty();
    time_value(text).iter().any(whole)
        || date_value(text).into_iter().any(|rest| {
            let time = skip_wsc(rest);
            rest.is_empty() || (time.len() < rest.len() && time_value(time).iter().any(whole))
        })
}

/// What can follow a `date-value` at the start of `text`: one remainder for
/// each way the grammar reads one there, since its third part is optional.
fn date_value(text: &str) -> Vec<&str> {
    let mut rests = Vec::new();
    let middle = date_part(text).and_then(date_separator).and_then(date_part);
    if let Some(after_middle) = middle {
        rests.push(after_middle);
        rests.extend(date_separator(after_middle).and_then(date_part));
    }
    rests
}

/// The month names of `month-name` and their abbreviations.
const MONTHS: [&str; 23] = [
    "january",
    "february",
    "march",
    "april",
    "may",
    "june",
    "july",
    "august",
    "september",
    "october",
    "november",
    "december",
    "jan",
    "feb",
    "mar",
    "apr",
    "jun",
    "jul",
    "aug",
    "sep",
    "oct",
    "nov",
    "dec",
];

/// What follows the number or month name at the start of `text`.
fn date_part(text: &str) -> Option<&str> {
    digits(text).or_else(|| word(text, &MONTHS))
}

/// What follows the `decimal-literal` at the start of `text`.
fn digits(text: &str) -> Option<&str> {
    match run(text, |c| c.is_ascii_digit()) {
        0 => None,
        len => Some(&text[len..]),
    }
}

/// What follows the letters at the start of `text`, if they are one of
/// `words`, without regard to case.
fn word<'a>(text: &'a str, words: &[&str]) -> Option<&'a str> {
    let len = run(text, |c| c.is_ascii_alphabetic());
    words
        .iter()
        .any(|word| text[..len].eq_ignore_ascii_case(word))
        .then_some(&text[len..])
}

/// What follows the `date-separator` at the start of `text`: whitespace, or
/// a `/`, `-` or `,` with any whitespace around it.
fn date_separator(text: &str) -> Option<&str> {
    let after = skip_wsc(text);
    match after.strip_prefix(['/', '-', ',']) {
        Some(rest) => Some(skip_wsc(rest)),
        None => (after.len() < text.len()).then_some(after),
    }
}

/// What can follow a `time-value` at the start of `text`: an hour with `am`
/// or `pm`, or an hour and a minute, with or without a second and either.
fn time_value(text: &str) -> Vec<&str> {
    let mut rests = Vec::new();
    let Some(after_hour) = digits(text) else {
        return rests;
    };
    rests.extend(ampm(after_hour));
    let mut after = after_hour;
    // The minute, then the second.
    for _ in 0..2 {
        let Some(next) = time_separator(after).and_then(digits) else {
            break;
        };
        rests.push(next);
        rests.extend(ampm(next));
        after = next;
    }
    rests
}

/// What follows the `time-separator` at the start of `text`: a `:` or a `.`
/// with any whitespace around it.
fn time_separator(text: &str) -> Option<&str> {
    skip_wsc(text).strip_prefix([':', '.']).map(skip_wsc)
}

/// What follows the `ampm` at the start of `text`.
fn ampm(text: &str) -> Option<&str> {
    word(skip_wsc(text), &["am", "pm", "a", "p"])
}

/// The length of the number token `rest` starts with, if it starts with one
/// ([MS-VBAL] 3.3.2): an `INTEGER` in decimal, octal or hexadecimal, or a
/// `FLOAT`, with its type suffix. The suffix is taken wherever it stands:
/// `5^` is a LongLong literal, never `5` and an operator.
fn number(rest: &str) -> Option<usize> {
    let bytes = rest.as_bytes();
    let digit = |at: usize| bytes.get(at).is_some_and(u8::is_ascii_digit);
    let count = |from: usize, wanted: fn(&u8) -> bool| {
        bytes[from..].iter().take_while(|byte| wanted(byte)).count()
    };
    let suffix = |at: usize, suffixes: &[u8]| match bytes.get(at) {
        Some(byte) if suffixes.contains(byte) => at + 1,
        _ => at,
    };
    if bytes[0] == b'&' {
        // `octal-literal` and `hex-literal`: `&` or `&O` or `&o`, or `&H` or
        // `&h`, and at least one digit of the radix.
        let (from, wanted): (usize, fn(&u8) -> bool) = match bytes.get(1) {
            Some(b'H' | b'h') => (2, u8::is_ascii_hexdigit),
            Some(b'O' | b'o') => (2, |byte| (b'0'..=b'7').contains(byte)),
            _ => (1, |byte| (b'0'..=b'7').contains(byte)),
        };
        return match count(from, wanted) {
            0 => None,
            digits => Some(suffix(from + digits, b"%&^")),
        };
    }
    let mut at = count(0, u8::is_ascii_digit);
    let mut float = false;
    // `floating-point-literal`: digits and a point, with or without digits
    // after it, or a point and digits.
    if bytes.get(at) == Some(&b'.') && (at > 0 || digit(at + 1)) {
        at += 1;
        at += count(at, u8::is_ascii_digit);
        float = true;
    }
    if at == 0 {
        return None;
    }
    // `exponent`: a letter, a sign or none, and at least one digit.
    if matches!(bytes.get(at), Some(b'D' | b'E' | b'd' | b'e')) {
        let signed = at + 1 + usize::from(matches!(bytes.get(at + 1), Some(b'+' | b'-')));
        if digit(signed) {
            at = signed + count(signed, u8::is_ascii_digit);
            float = true;
        }
    }
    Some(match float {
        true => suffix(at, b"!#@"),
        false => suffix(at, b"%&^!#@"),
    })
}

/// The length of the foreign name `rest` starts with, if its `[` opens one
/// ([MS-VBAL] 3.3.5.3): at least one character, and a `]` on the same line.
fn foreign_name(rest: &str) -> Option<usize> {
    let line = &rest[..physical_line(rest)];
    match line.find(']')? {
        1 => None,
        close => Some(close + 1),
    }
}

/// The length of the identifier `rest` starts with, reserved or not, with
/// its type suffix if it has one ([MS-VBAL] 3.3.5, 3.3.5.3).
///
/// The grammar's letters beyond Latin are those of a code page ([MS-VBAL]
/// 3.3.5.1); here they are whatever Unicode calls a letter, since the source
/// is already text and its code page is not known to this layer.
fn identifier(rest: &str) -> usize {
    let name = run(rest, |c| c.is_alphanumeric() || c == '_');
    let mut after = rest[name..].chars();
    match after.next() {
        // `x!y` looks `y` up in `x`: the `!` is a suffix only where no name
        // follows it.
        Some('!') if after.next().is_some_and(|c| c.is_alphabetic() || c == '[') => name,
        Some('%' | '&' | '^' | '!' | '#' | '@' | '$') => name + 1,
        _ => name,
    }
}
