//! VBA read as a language: a source as text in, findings out.
//!
//! This layer knows only text (ADR-0004). It never sees a package, a VBA
//! project or a stream, and it names nothing outside itself and `std`, which
//! `tests/layering.rs` holds it to. Its primary source is [MS-VBAL], as
//! [MS-OVBA] is the container code's.

mod rules;
mod statements;
mod tokens;

use self::statements::Statement;

/// One named thing looked for in a source, with an id that does not change.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum Rule {
    /// A module that has code and no `Option Explicit` statement.
    OptionExplicitMissing,
    /// An `On Error Resume Next` that nothing later in its procedure undoes.
    ResumeNextUnrestored,
    /// A statement that declares something `As Integer`.
    IntegerDeclared,
}

impl Rule {
    /// Every rule, in the order they are listed.
    pub const ALL: [Rule; 3] = [
        Rule::OptionExplicitMissing,
        Rule::ResumeNextUnrestored,
        Rule::IntegerDeclared,
    ];

    /// The rule's id, frozen once released.
    pub fn id(self) -> &'static str {
        match self {
            Rule::OptionExplicitMissing => "option-explicit-missing",
            Rule::ResumeNextUnrestored => "resume-next-unrestored",
            Rule::IntegerDeclared => "integer-declared",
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
            Rule::ResumeNextUnrestored => {
                "No On Error GoTo 0 and no error handler follows this On Error Resume Next \
                 in its procedure, so every error after it is ignored to the procedure's end."
            }
            Rule::IntegerDeclared => {
                "The statement declares something As Integer, which overflows past 32,767; \
                 a Long holds any row number."
            }
        }
    }

    /// What the rule looks for: one line, fixed, for a list of the rules.
    pub fn looks_for(self) -> &'static str {
        match self {
            Rule::OptionExplicitMissing => {
                "A module that has code and no Option Explicit statement."
            }
            Rule::ResumeNextUnrestored => {
                "An On Error Resume Next that nothing later in its procedure undoes."
            }
            Rule::IntegerDeclared => "A statement that declares something As Integer.",
        }
    }

    /// What the rule is about, as a list of the rules names it: `language`
    /// for a rule about the language, which holds in any host.
    pub fn host(self) -> &'static str {
        match self {
            Rule::OptionExplicitMissing | Rule::ResumeNextUnrestored | Rule::IntegerDeclared => {
                "language"
            }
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
/// module's source as text, in the order `findings` gives them. Where no
/// rule is wanted there are none.
pub fn findings_of(source: &str, rules: &[Rule]) -> Vec<Finding> {
    let mut found = findings(source);
    found.retain(|finding| rules.contains(&finding.rule));
    found
}

/// The findings of every rule in `source`, a module's source as text, in
/// order of the line each starts on.
pub fn findings(source: &str) -> Vec<Finding> {
    let statements = statements::read(&tokens::tokenize(source));
    let procedures = statements::procedures(&statements);
    let mut findings: Vec<Finding> = option_explicit_missing(&statements).into_iter().collect();
    findings.extend(rules::resume_next_unrestored(&statements, &procedures));
    findings.extend(rules::integer_declared(&statements));
    // Stable, so findings on the same lines stay in the order of their rules.
    findings.sort_by_key(|finding| (finding.first_line, finding.last_line));
    findings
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
        first_line.get_or_insert(statement.first_line);
        code |= !statement.starts_with("Option");
    }
    let line = first_line.filter(|_| code)?;
    Some(Finding {
        rule: Rule::OptionExplicitMissing,
        first_line: line,
        last_line: line,
    })
}

/// The tokens of `source`, each a slice of it, in order. Every byte of the
/// source belongs to exactly one token, so they concatenate back to it.
pub fn tokens(source: &str) -> Vec<&str> {
    tokens::tokenize(source)
        .into_iter()
        .map(|token| token.text)
        .collect()
}
