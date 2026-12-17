//! VBA read as a language: a source as text, its host and the rules wanted
//! in, findings out; and beside them, the source with the findings of the
//! rules that have a rewrite rewritten or refused.
//!
//! This layer knows only text (ADR-0004). It never sees a package, a VBA
//! project or a stream, and it names nothing outside itself and `std`, which
//! `tests/layering.rs` holds it to. Its primary source is [MS-VBAL], as
//! [MS-OVBA] is the container code's.

mod activate;
mod blocks;
mod rewrite;
mod rules;
mod select;
mod statements;
mod then;
mod tokens;

use self::statements::Statement;

pub use self::rewrite::{ModuleKind, Outcome, ProjectFacts, Refusal, Rewritten, rewrite};

/// The Office application a VBA project runs in. The layer is told it, as a
/// value of its own, by whoever knows where the source came from: nothing in
/// a source says it.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum Host {
    /// Excel.
    Excel,
    /// Word.
    Word,
    /// PowerPoint.
    PowerPoint,
}

impl Host {
    /// Every host the layer can be told.
    pub const ALL: [Host; 3] = [Host::Excel, Host::Word, Host::PowerPoint];

    /// The host as it is written on a command line and in a list of the
    /// rules.
    pub fn as_str(self) -> &'static str {
        match self {
            Host::Excel => "excel",
            Host::Word => "word",
            Host::PowerPoint => "powerpoint",
        }
    }

    /// The application's name, for a sentence.
    pub fn name(self) -> &'static str {
        match self {
            Host::Excel => "Excel",
            Host::Word => "Word",
            Host::PowerPoint => "PowerPoint",
        }
    }

    /// The host written `name`, or `None` for a name no host has.
    pub fn named(name: &str) -> Option<Host> {
        Host::ALL.into_iter().find(|host| host.as_str() == name)
    }
}

/// One named thing looked for in a source, with an id that does not change.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum Rule {
    /// A module that has code and no `Option Explicit` statement.
    OptionExplicitMissing,
    /// An `On Error Resume Next` that nothing later in its procedure undoes.
    ResumeNextUnrestored,
    /// A statement that declares something `As Integer`.
    IntegerDeclared,
    /// A statement that ends in `.Select`, and the next one on Excel's
    /// `Selection`.
    SelectThenSelection,
    /// A statement that selects or activates a sheet, and the next one where
    /// it uses a bare `Range(…)` or `Cells(…)`.
    ActivateThenUnqualified,
    /// A statement that ends in `.Select`, and is no sheet's, and the next
    /// one on Excel's `ActiveCell`.
    SelectThenActivecell,
    /// A statement that uses Excel's `ActiveCell`.
    ActivecellUse,
    /// A statement that calls Excel's `.PasteSpecial`.
    CopyPasteSpecial,
    /// A statement inside a loop that calls Excel's `.Select` or `.Activate`.
    SelectInLoop,
    /// A statement inside a loop that assigns to a cell of Excel's.
    CellWriteInLoop,
    /// A statement inside a loop that looks a sheet of Excel's up by a string.
    SheetLookupInLoop,
    /// A statement inside a loop that deletes rows of Excel's.
    DeleteRowsInLoop,
}

impl Rule {
    /// Every rule, in the order they are listed.
    pub const ALL: [Rule; 12] = [
        Rule::OptionExplicitMissing,
        Rule::ResumeNextUnrestored,
        Rule::IntegerDeclared,
        Rule::SelectThenSelection,
        Rule::ActivateThenUnqualified,
        Rule::SelectThenActivecell,
        Rule::ActivecellUse,
        Rule::CopyPasteSpecial,
        Rule::SelectInLoop,
        Rule::CellWriteInLoop,
        Rule::SheetLookupInLoop,
        Rule::DeleteRowsInLoop,
    ];

    /// The rule's id, frozen once released.
    pub fn id(self) -> &'static str {
        match self {
            Rule::OptionExplicitMissing => "option-explicit-missing",
            Rule::ResumeNextUnrestored => "resume-next-unrestored",
            Rule::IntegerDeclared => "integer-declared",
            Rule::SelectThenSelection => "select-then-selection",
            Rule::ActivateThenUnqualified => "activate-then-unqualified",
            Rule::SelectThenActivecell => "select-then-activecell",
            Rule::ActivecellUse => "activecell-use",
            Rule::CopyPasteSpecial => "copy-paste-special",
            Rule::SelectInLoop => "select-in-loop",
            Rule::CellWriteInLoop => "cell-write-in-loop",
            Rule::SheetLookupInLoop => "sheet-lookup-in-loop",
            Rule::DeleteRowsInLoop => "delete-rows-in-loop",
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
            Rule::SelectThenSelection => {
                "A statement that ends in .Select is followed by one on Selection, so the \
                 selection is moved only to be named; the second can address the range itself."
            }
            Rule::ActivateThenUnqualified => {
                "A sheet is selected or activated and the next statement uses a bare Range or \
                 Cells, which is read on whichever sheet is active; qualified by its sheet, \
                 it needs none activated."
            }
            Rule::SelectThenActivecell => {
                "A statement that ends in .Select is followed by one on ActiveCell, so a cell \
                 is selected only to be named; the second can address the cell itself."
            }
            Rule::ActivecellUse => {
                "The statement uses ActiveCell, so what it does depends on where the cursor \
                 is; a range addressed by its sheet does not."
            }
            Rule::CopyPasteSpecial => {
                "The statement calls PasteSpecial, which goes through the clipboard; \
                 assigning the values, or copying to a destination, does not."
            }
            Rule::SelectInLoop => {
                "The statement calls Select or Activate inside a loop, so the selection \
                 moves on every pass; a range addressed directly needs neither."
            }
            Rule::CellWriteInLoop => {
                "The statement writes a cell inside a loop, which is a call into the sheet \
                 on every pass; an array filled in the loop and written once is one call."
            }
            Rule::SheetLookupInLoop => {
                "The statement looks a sheet up by its name inside a loop, so the name is \
                 searched for on every pass; a variable set before the loop is looked up \
                 once."
            }
            Rule::DeleteRowsInLoop => {
                "The statement deletes rows inside a loop, so the sheet is rearranged on \
                 every pass; rows gathered in the loop and deleted after it are deleted \
                 once."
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
            Rule::SelectThenSelection => {
                "A statement that ends in .Select, followed by a statement on Selection."
            }
            Rule::ActivateThenUnqualified => {
                "A statement that selects or activates a sheet, followed by one that uses a \
                 bare Range or Cells."
            }
            Rule::SelectThenActivecell => {
                "A statement that ends in .Select, and is no sheet's, followed by a statement \
                 on ActiveCell."
            }
            Rule::ActivecellUse => "A statement that uses ActiveCell.",
            Rule::CopyPasteSpecial => "A statement that calls .PasteSpecial.",
            Rule::SelectInLoop => "A statement inside a loop that calls .Select or .Activate.",
            Rule::CellWriteInLoop => {
                "A statement inside a loop that assigns to a Cells(...) or Range(...), or to \
                 its value or formula."
            }
            Rule::SheetLookupInLoop => {
                "A statement inside a loop that looks a sheet up by a string: \
                 Sheets(\"...\") or Worksheets(\"...\")."
            }
            Rule::DeleteRowsInLoop => {
                "A statement inside a loop that deletes rows: Rows(...).Delete or \
                 .EntireRow.Delete."
            }
        }
    }

    /// The host whose object model the rule is about, which is the only host
    /// it is run in, or `None` for a rule about the language, which holds in
    /// any host.
    pub fn host(self) -> Option<Host> {
        match self {
            Rule::OptionExplicitMissing | Rule::ResumeNextUnrestored | Rule::IntegerDeclared => {
                None
            }
            Rule::SelectThenSelection
            | Rule::ActivateThenUnqualified
            | Rule::SelectThenActivecell
            | Rule::ActivecellUse
            | Rule::CopyPasteSpecial
            | Rule::SelectInLoop
            | Rule::CellWriteInLoop
            | Rule::SheetLookupInLoop
            | Rule::DeleteRowsInLoop => Some(Host::Excel),
        }
    }

    /// What the rule is about, as a list of the rules names it: `language`,
    /// or its host.
    pub fn about(self) -> &'static str {
        self.host().map_or("language", Host::as_str)
    }

    /// Whether [`rewrite`] has a rewrite for the rule's findings.
    pub fn has_rewrite(self) -> bool {
        matches!(
            self,
            Rule::SelectThenSelection | Rule::ActivateThenUnqualified | Rule::SelectThenActivecell
        )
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

/// What the rules found in one source, and which of them were not run.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Found {
    /// The findings, in order of the line each starts on.
    pub findings: Vec<Finding>,
    /// The rules wanted that were not run for want of their host, in the
    /// order of [`Rule::ALL`]: each is about one host's object model, and
    /// `host` was another or none. That a rule found nothing says nothing
    /// where the rule is listed here.
    pub not_run: Vec<Rule>,
}

/// The layer's entry point: the findings in `source`, a module's source as
/// text, of the rules in `rules` and of no other, where the source runs in
/// `host`, or in no host that is known.
///
/// A rule about the language is run whatever the host. A rule about a host's
/// object model is run only where `host` is that host, and is otherwise
/// given back as not run: the same word names another thing in another host
/// (ADR-0004). Where no rule is wanted there are no findings and no rule not
/// run.
pub fn findings(source: &str, host: Option<Host>, rules: &[Rule]) -> Found {
    let (run, not_run): (Vec<Rule>, Vec<Rule>) = Rule::ALL
        .into_iter()
        .filter(|rule| rules.contains(rule))
        .partition(|rule| rule.host().is_none_or(|its| Some(its) == host));
    let statements = statements::read(&tokens::tokenize(source));
    let procedures = statements::procedures(&statements);
    let mut findings: Vec<Finding> = option_explicit_missing(&statements).into_iter().collect();
    findings.extend(rules::resume_next_unrestored(&statements, &procedures));
    findings.extend(rules::integer_declared(&statements));
    findings.extend(then::select_then_selection(&statements, &procedures));
    findings.extend(then::activate_then_unqualified(&statements, &procedures));
    findings.extend(then::select_then_activecell(&statements, &procedures));
    findings.extend(rules::activecell_use(&statements));
    findings.extend(rules::copy_paste_special(&statements));
    let places = blocks::read(&statements, &procedures);
    findings.extend(rules::select_in_loop(&statements, &places));
    findings.extend(rules::cell_write_in_loop(&statements, &places));
    findings.extend(rules::sheet_lookup_in_loop(&statements, &places));
    findings.extend(rules::delete_rows_in_loop(&statements, &places));
    findings.retain(|finding| run.contains(&finding.rule));
    // Stable, so findings on the same lines stay in the order of their rules.
    findings.sort_by_key(|finding| (finding.first_line, finding.last_line));
    Found { findings, not_run }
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
