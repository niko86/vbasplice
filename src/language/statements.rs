//! Statements and procedures: the tokens of a source formed into what a rule
//! is about.
//!
//! A rule is told apart from a line pattern by this: it sees one statement
//! however many lines it is split over, each statement of a line that holds
//! several, and which procedure a statement is in. There is no expression
//! parser, and conditional compilation is not evaluated: every branch is
//! code.

use std::ops::Range;

use super::tokens::{self, Kind, Token};

/// One statement, as far as a rule needs it: the lines it starts and ends
/// on, counted from 1, and its tokens but for whitespace, line continuations
/// and comments. It also keeps the conditional compilation lines that stand
/// between the statement before it and itself, each by the word after its
/// `#`: they are no statements, and a reader of blocks has to know where a
/// branch begins.
pub(super) struct Statement<'a> {
    pub(super) first_line: usize,
    pub(super) last_line: usize,
    words: Vec<Token<'a>>,
    directives: Vec<&'a str>,
}

impl<'a> Statement<'a> {
    /// Whether the statement's first token is the keyword `keyword`. A
    /// keyword is matched without regard to case ([MS-VBAL] 3.3.5.2).
    pub(super) fn starts_with(&self, keyword: &str) -> bool {
        self.words.first().is_some_and(|word| is(word, keyword))
    }

    /// Whether the statement is `keywords` and nothing else.
    pub(super) fn is(&self, keywords: &[&str]) -> bool {
        self.words.len() == keywords.len() && starts_with(&self.words, keywords)
    }

    /// What follows `keywords` in the statement, as text, where it holds
    /// them one after another: after the first place it does.
    ///
    /// A rule looks for its keywords anywhere in a statement and not only at
    /// its start, because `If` is a flat statement here: the `On Error` of
    /// `If quiet Then On Error Resume Next` is inside it.
    pub(super) fn after(&self, keywords: &[&str]) -> Option<Vec<&'a str>> {
        (0..self.words.len())
            .find(|&at| starts_with(&self.words[at..], keywords))
            .map(|at| {
                self.words[at + keywords.len()..]
                    .iter()
                    .map(|word| word.text)
                    .collect()
            })
    }

    /// The statement's tokens.
    pub(super) fn words(&self) -> &[Token<'a>] {
        &self.words
    }

    /// The word after the `#` of each conditional compilation line between
    /// the statement before and this one, in order.
    pub(super) fn directives(&self) -> &[&'a str] {
        &self.directives
    }

    /// The statements this one holds, each as its tokens: itself, or what a
    /// single-line `If` runs.
    ///
    /// `If` is a flat statement here, so the whole of `If c Then a Else b`
    /// is one ([MS-VBAL] 5.4.2.9), and the `Then` of a block `If` ends its
    /// statement ([MS-VBAL] 5.4.2.8). `Then` and `Else` are reserved
    /// ([MS-VBAL] 3.3.5.2), so the statement is cut at each, and the
    /// condition before the first `Then` is left out: `If Cells(1, 1) = 2
    /// Then` compares and assigns nothing. A line number before the
    /// statement ([MS-VBAL] 5.4.1.1) is left out too.
    pub(super) fn parts(&self) -> Vec<&[Token<'a>]> {
        let words = match self.words.first() {
            Some(number) if number.kind == Kind::Number => &self.words[1..],
            _ => &self.words[..],
        };
        let mut parts: Vec<&[Token<'a>]> = words
            .split(|word| is(word, "Then") || is(word, "Else"))
            .collect();
        let conditional = ["If", "ElseIf"]
            .iter()
            .any(|keyword| starts_with(words, &[keyword]));
        if conditional && parts.len() > 1 {
            parts.remove(0);
        }
        parts
    }

    /// Whether the statement holds `keywords` one after another.
    pub(super) fn holds(&self, keywords: &[&str]) -> bool {
        self.after(keywords).is_some()
    }

    /// Whether the statement holds the name `member` straight after a `.`:
    /// a member access ([MS-VBAL] 5.6.12), or the member of a `With` block's
    /// object ([MS-VBAL] 5.6.15). Whitespace and a line continuation
    /// between the two are no part of a statement's tokens here.
    pub(super) fn holds_member(&self, member: &str) -> bool {
        self.words.windows(2).any(|pair| {
            pair[0].kind == Kind::Special && pair[0].text == "." && is(&pair[1], member)
        })
    }
}

/// Whether `token` is the keyword `keyword`.
pub(super) fn is(token: &Token<'_>, keyword: &str) -> bool {
    token.kind == Kind::Identifier && token.text.eq_ignore_ascii_case(keyword)
}

/// Whether `words` starts with `keywords`, one after another.
fn starts_with(words: &[Token<'_>], keywords: &[&str]) -> bool {
    words.len() >= keywords.len()
        && words
            .iter()
            .zip(keywords)
            .all(|(word, keyword)| is(word, keyword))
}

/// The statements of a source, from its tokens.
///
/// A statement ends at the end of its logical line or at a `:` ([MS-VBAL]
/// 3.3.1, `EOS`), so `a: b` is two. A conditional compilation line ([MS-VBAL]
/// 3.4) is no statement, and is left out whole; the lines between two of
/// them are read whichever branch they are in. Lines are physical lines
/// ([MS-VBAL] 3.2.1): each line terminator ends one, a lone CR too.
///
/// `Rem` is a statement ([MS-VBAL] 5.4.1.2): where one starts with it, it
/// and the rest of its logical line are a comment, and no statement here. It
/// is recognised here and not by the tokenizer because only here is it known
/// where a statement starts, which after a `:` is not where a line does. The
/// tokens of a `Rem` line are cut as code's are, and that changes nothing:
/// no token but a comment runs past the end of its physical line, and a
/// comment and code are continued by the same whitespace and underscore, so
/// the logical line ends where it would have.
pub(super) fn read<'a>(tokens: &[Token<'a>]) -> Vec<Statement<'a>> {
    let mut statements: Vec<Statement<'a>> = Vec::new();
    let mut line = 1;
    // Whether the next word starts a statement, and whether the rest of the
    // logical line is left out.
    let mut open = false;
    let mut left_out = false;
    // The conditional compilation lines since the last statement, and
    // whether the word of one is still to come.
    let mut directives: Vec<&'a str> = Vec::new();
    let mut directive = false;
    for token in tokens {
        match token.kind {
            Kind::LineEnd => {
                line += 1;
                open = false;
                left_out = false;
            }
            Kind::Continuation => line += 1,
            // A comment that continues covers more than one line.
            Kind::Comment => line += line_ends(token.text),
            Kind::Whitespace => {}
            Kind::Directive => {
                left_out = true;
                directive = true;
            }
            Kind::Identifier if directive => {
                directives.push(token.text);
                directive = false;
            }
            _ if left_out => {}
            Kind::Special if token.text == ":" => open = false,
            _ if !open && is(token, "Rem") => left_out = true,
            _ => {
                if !open {
                    statements.push(Statement {
                        first_line: line,
                        last_line: line,
                        words: Vec::new(),
                        directives: std::mem::take(&mut directives),
                    });
                    open = true;
                }
                if let Some(statement) = statements.last_mut() {
                    statement.last_line = line;
                    statement.words.push(*token);
                }
            }
        }
    }
    statements
}

/// How many line terminators `text` holds, CRLF being one.
fn line_ends(text: &str) -> usize {
    let mut count = 0;
    let mut rest = text;
    while let Some(c) = rest.chars().next() {
        let len = tokens::line_end(rest).inspect(|_| count += 1);
        rest = &rest[len.unwrap_or(c.len_utf8())..];
    }
    count
}

/// The procedures of a source: for each, the statements from its declaration
/// to its `End`, both included, as a range of `statements`.
///
/// A declaration seen inside a procedure opens a new one and ends the one
/// before, as does the end of the source: conditional compilation is not
/// evaluated, so a procedure declared once in each branch of a `#If` is
/// read as two, and what follows the block belongs to the second.
pub(super) fn procedures(statements: &[Statement<'_>]) -> Vec<Range<usize>> {
    let mut procedures = Vec::new();
    let mut declared = None;
    for (at, statement) in statements.iter().enumerate() {
        if declares_procedure(statement) {
            procedures.extend(declared.replace(at).map(|start| start..at));
        } else if ends_procedure(statement) {
            procedures.extend(declared.take().map(|start| start..at + 1));
        }
    }
    procedures.extend(declared.map(|start| start..statements.len()));
    procedures
}

/// Whether `statement` declares a procedure ([MS-VBAL] 5.3.1): `Sub`,
/// `Function` or `Property`, after any of the words that can stand before
/// one. A `Declare` line names a `Sub` or a `Function` of a library and is
/// no procedure: `Declare` comes before either word.
fn declares_procedure(statement: &Statement<'_>) -> bool {
    const MODIFIERS: [&str; 5] = ["Public", "Private", "Friend", "Global", "Static"];
    let modifiers = statement
        .words
        .iter()
        .take_while(|word| MODIFIERS.iter().any(|modifier| is(word, modifier)))
        .count();
    let words = &statement.words[modifiers..];
    // `Property` is not reserved ([MS-VBAL] 3.3.5.2), so it declares only
    // with its kind after it.
    ["Sub", "Function"]
        .iter()
        .any(|keyword| starts_with(words, &[keyword]))
        || ["Get", "Let", "Set"]
            .iter()
            .any(|kind| starts_with(words, &["Property", kind]))
}

/// Whether `statement` is the `End` of a procedure.
fn ends_procedure(statement: &Statement<'_>) -> bool {
    ["Sub", "Function", "Property"]
        .iter()
        .any(|keyword| statement.is(&["End", keyword]))
}
