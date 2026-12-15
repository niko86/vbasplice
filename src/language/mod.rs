//! VBA read as a language: a source as text in, findings out.
//!
//! This layer knows only text (ADR-0004). It never sees a package, a VBA
//! project or a stream, and it names nothing outside itself and `std`, which
//! `tests/layering.rs` holds it to. Its primary source is [MS-VBAL], as
//! [MS-OVBA] is the container code's.

mod tokens;

use self::tokens::{Kind, Token};

/// One named thing looked for in a source, with an id that does not change.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum Rule {
    /// A module that has code and no `Option Explicit` statement.
    OptionExplicitMissing,
}

impl Rule {
    /// Every rule, in the order they are listed.
    pub const ALL: [Rule; 1] = [Rule::OptionExplicitMissing];

    /// The rule's id, frozen once released.
    pub fn id(self) -> &'static str {
        match self {
            Rule::OptionExplicitMissing => "option-explicit-missing",
        }
    }

    /// What a finding of the rule says: one sentence, fixed, that never
    /// quotes the source.
    pub fn sentence(self) -> &'static str {
        match self {
            Rule::OptionExplicitMissing => {
                "The module has code and no Option Explicit statement, so a misspelt \
                 variable name is a new variable."
            }
        }
    }

    /// What the rule looks for: one line, fixed, for a list of the rules.
    pub fn looks_for(self) -> &'static str {
        match self {
            Rule::OptionExplicitMissing => {
                "A module that has code and no Option Explicit statement."
            }
        }
    }

    /// What the rule is about, as a list of the rules names it: `language`
    /// for a rule about the language, which holds in any host.
    pub fn host(self) -> &'static str {
        match self {
            Rule::OptionExplicitMissing => "language",
        }
    }

    /// The rule with the id `id`, or `None` for an id no rule has. An id is
    /// matched as it is written.
    pub fn named(id: &str) -> Option<Rule> {
        Rule::ALL.into_iter().find(|rule| rule.id() == id)
    }
}

/// One place in a source where a rule matched. Lines count from 1 in the
/// source as it is given.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct Finding {
    /// The rule that matched.
    pub rule: Rule,
    /// The first line of the place.
    pub first_line: usize,
    /// Its last line.
    pub last_line: usize,
}

/// The findings of the rules in `rules`, and of no other, in `source`, a
/// module's source as text. Where no rule is wanted there are none.
pub fn findings_of(source: &str, rules: &[Rule]) -> Vec<Finding> {
    let mut found = findings(source);
    found.retain(|finding| rules.contains(&finding.rule));
    found
}

/// The findings of every rule in `source`, a module's source as text.
pub fn findings(source: &str) -> Vec<Finding> {
    let statements = statements(&tokens::tokenize(source));
    option_explicit_missing(&statements).into_iter().collect()
}

/// `option-explicit-missing`: the module has code and no `Option Explicit`
/// statement ([MS-VBAL] 5.2.1.3), which leaves a name that was never
/// declared to be a new variable.
///
/// `Attribute` lines are not code, and neither are the other `Option`
/// statements, which only choose how code is read. The finding is on the
/// line of the first statement that is not an `Attribute` line: where the
/// editor shows the module to begin, and where the statement would go.
fn option_explicit_missing(statements: &[Statement<'_>]) -> Option<Finding> {
    let mut first_line = None;
    let mut code = false;
    for statement in statements {
        if statement.starts_with("Attribute") {
            continue;
        }
        if statement.is(&["Option", "Explicit"]) {
            return None;
        }
        first_line.get_or_insert(statement.line);
        code |= !statement.starts_with("Option");
    }
    let line = first_line.filter(|_| code)?;
    Some(Finding {
        rule: Rule::OptionExplicitMissing,
        first_line: line,
        last_line: line,
    })
}

/// One statement, as far as a rule needs it: the line it starts on, counted
/// from 1, and its tokens but for whitespace, line continuations and
/// comments.
struct Statement<'a> {
    line: usize,
    words: Vec<Token<'a>>,
}

impl Statement<'_> {
    /// Whether the statement's first token is the keyword `keyword`. A
    /// keyword is matched without regard to case ([MS-VBAL] 3.3.5.2).
    fn starts_with(&self, keyword: &str) -> bool {
        self.words.first().is_some_and(|word| is(word, keyword))
    }

    /// Whether the statement is `keywords` and nothing else.
    fn is(&self, keywords: &[&str]) -> bool {
        self.words.len() == keywords.len()
            && self
                .words
                .iter()
                .zip(keywords)
                .all(|(word, keyword)| is(word, keyword))
    }
}

/// Whether `token` is the keyword `keyword`.
fn is(token: &Token<'_>, keyword: &str) -> bool {
    token.kind == Kind::Identifier && token.text.eq_ignore_ascii_case(keyword)
}

/// The statements of a source, from its tokens.
///
/// A statement ends at the end of its logical line or at a `:` ([MS-VBAL]
/// 3.3.1, `EOS`), so `a: b` is two. A conditional compilation line ([MS-VBAL]
/// 3.4) is no statement, and is left out whole; the lines between two of
/// them are read whichever branch they are in. Lines are physical lines
/// ([MS-VBAL] 3.2.1): each line terminator ends one, a lone CR too.
fn statements<'a>(tokens: &[Token<'a>]) -> Vec<Statement<'a>> {
    let mut statements: Vec<Statement<'a>> = Vec::new();
    let mut line = 1;
    // Whether the next word starts a statement, and whether the logical
    // line is a conditional compilation line.
    let mut open = false;
    let mut directive = false;
    for token in tokens {
        match token.kind {
            Kind::LineEnd => {
                line += 1;
                open = false;
                directive = false;
            }
            Kind::Continuation => line += 1,
            // A comment that continues covers more than one line.
            Kind::Comment => line += line_ends(token.text),
            Kind::Whitespace => {}
            Kind::Directive => directive = true,
            _ if directive => {}
            Kind::Special if token.text == ":" => open = false,
            _ => {
                if !open {
                    statements.push(Statement {
                        line,
                        words: Vec::new(),
                    });
                    open = true;
                }
                if let Some(statement) = statements.last_mut() {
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

/// The tokens of `source`, each a slice of it, in order. Every byte of the
/// source belongs to exactly one token, so they concatenate back to it.
pub fn tokens(source: &str) -> Vec<&str> {
    tokens::tokenize(source)
        .into_iter()
        .map(|token| token.text)
        .collect()
}
