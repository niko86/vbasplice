//! The rewrite of `activate-then-unqualified`: the activation deleted, and
//! each bare reference up to the activation that replaces it made to name
//! the sheet itself (ADR-0006).
//!
//! A finding's activation is `X.Activate` or `X.Select`, where `X` is a
//! sheet as `hops_sheet` sees one. The stretch is the statements after it up
//! to the next such activation of its procedure, that one included: the
//! statement that replaces it. In the stretch, `X` and a `.` are put before
//! every bare `Range(`, `Cells(`, `Cells.`, `Rows(` and `Columns(`: only the
//! bytes of each reference change, and no `With` block is added. `X` is
//! copied as the source has it.
//!
//! Each condition is tried in the order of [`Refusal::ALL`], and the first
//! that fails is the finding's refusal. Every one is read from the tokens
//! alone, with no expression parser, so each says below exactly which tokens
//! it looks for: what it cannot see to be safe, it refuses.

use std::ops::Range;

use super::rewrite::{Edit, ProjectFacts, Refusal, Text};
use super::select::{EXCELS, assigned, calls, jumps, resume_next_in_force};
use super::statements::{Statement, is};
use super::then::{hops_sheet, numbered, opener, special};
use super::tokens::{Kind, Token};

/// The edits that rewrite the finding whose activation is `statements[at]`,
/// in `procedure` of a document module's source where `document` holds, or
/// why it is refused.
pub(super) fn rewrite<'a>(
    text: &Text<'_, 'a>,
    statements: &[Statement<'a>],
    procedure: &Range<usize>,
    at: usize,
    project: &ProjectFacts,
    document: bool,
) -> Result<Vec<Edit<'a>>, Refusal> {
    let activation = &statements[at];
    let words = activation.words();
    let (sheet, dot) = (&words[..words.len() - 2], &words[words.len() - 2]);
    let replaced = (at + 1..procedure.end)
        .find(|&next| hops_sheet(statements[next].words()))
        .ok_or(Refusal::KeptLast)?;
    let stretch = &statements[at + 1..=replaced];
    let (between, replacing) = stretch.split_at(stretch.len() - 1);
    // An activation that a line number or a label on its line labels would
    // take the label with it; one an `If` runs is not always run.
    let unlabelled = !numbered(activation)
        && !(text.joined_before(activation) && text.label(&statements[at - 1]));
    if !unlabelled
        || activation.starts_with("If")
        || stretch.iter().any(|statement| jumps(text, statement))
    {
        return Err(Refusal::ControlFlow);
    }
    if statements[at..=replaced]
        .iter()
        .any(|statement| calls(statement, project))
    {
        return Err(Refusal::Call);
    }
    if resume_next_in_force(
        &statements[procedure.start..=replaced],
        at - procedure.start,
    ) {
        return Err(Refusal::ResumeNextInForce);
    }
    // A sheet's activation changes no sheet's selection, so only a handler
    // of a sheet's activation or deactivation could stop running (ADR-0007).
    if project.handles_sheet_activation {
        return Err(Refusal::EventHandler);
    }
    if stretch.iter().any(reads_active_state)
        || between.iter().any(moves)
        || replacing.iter().any(opens_workbook)
    {
        return Err(Refusal::ActiveStateRead);
    }
    if !literal_sheet(sheet, stretch) {
        return Err(Refusal::UnsupportedSheet);
    }
    if document {
        return Err(Refusal::DocumentModule);
    }
    let (sheet, dot) = (text.of(sheet), dot.text);
    let mut edits = vec![text.delete(activation)];
    for statement in stretch {
        let words = statement.words();
        for word in (0..words.len()).filter(|&at| bare(words, at)) {
            edits.extend(text.prefix(&words[word], sheet, dot));
        }
    }
    Ok(edits)
}

/// Whether `words[at]` is a reference the rewrite prefixes: `Range`, `Rows`
/// or `Columns` with a `(` after it, or `Cells` with a `(` or a `.` after
/// it, and no `.` before it. A `.` before it is an object's member
/// ([MS-VBAL] 5.6.12) or the member of a `With` block's object ([MS-VBAL]
/// 5.6.15): either way the sheet is said. `As Range` has no `(` and is a
/// type.
fn bare(words: &[Token<'_>], at: usize) -> bool {
    let word = &words[at];
    let next = |text: &str| words.get(at + 1).is_some_and(|next| special(next, text));
    !member(words, at)
        && (["Range", "Rows", "Columns"]
            .iter()
            .any(|name| is(word, name))
            && next("(")
            || is(word, "Cells") && (next("(") || next(".")))
}

/// Whether `words[at]` comes straight after a `.`.
fn member(words: &[Token<'_>], at: usize) -> bool {
    at > 0 && special(&words[at - 1], ".")
}

/// Whether `statement` reads state that the activation set and the rewrite
/// does not carry, or may change the active sheet unseen.
///
/// - `ActiveSheet`, `ActiveCell`, `Selection` or `ActiveWindow` anywhere;
///   a `[…]`, `Evaluate` or a `.Goto`; and `SendKeys`, whose keys go to the
///   active sheet.
/// - `Shapes`, `Names` or `ChartObjects` with no `.` before them.
/// - The active sheet read by a name the rewrite does not prefix: `Cells`
///   with neither a `(` nor a `.` after it, or `Rows` or `Columns` with no
///   `(` (`Rows.Count`), with no `.` before them; or `Range`, `Cells`,
///   `Rows` or `Columns` as `Application`'s member.
/// - A workbook opened or activated ([`opens_workbook`]).
/// - A sheet added, copied, moved, deleted or renamed: `.Add`, `.Copy`,
///   `.Move`, `.Delete` or `.Name` after `Sheets`, `Worksheets` or `Charts`,
///   or after the `)` that closes the argument list after one. A sheet
///   added, copied or moved is made the active one, deleting the active
///   sheet activates another, and after a rename or a move the literal may
///   name another sheet. A sheet held in a variable is not seen.
fn reads_active_state(statement: &Statement<'_>) -> bool {
    let words = statement.words();
    let read = words.iter().enumerate().any(|(at, word)| {
        let next = |text: &str| words.get(at + 1).is_some_and(|next| special(next, text));
        let any = |names: &[&str]| names.iter().any(|name| is(word, name));
        let bare = !member(words, at);
        any(&[
            "ActiveSheet",
            "ActiveCell",
            "Selection",
            "ActiveWindow",
            "Evaluate",
            "SendKeys",
        ]) || word.kind == Kind::ForeignName
            || bare && any(&["Shapes", "Names", "ChartObjects"])
            || bare && is(word, "Cells") && !next("(") && !next(".")
            || bare && any(&["Rows", "Columns"]) && !next("(")
            || member(words, at)
                && at >= 2
                && is(&words[at - 2], "Application")
                && any(&["Range", "Cells", "Rows", "Columns"])
    });
    read || statement.holds_member("Goto") || opens_workbook(statement) || changes_sheets(words)
}

/// Whether `statement` opens a workbook or activates one: it names
/// `Workbooks` and holds `.Open`, `.OpenText`, `.OpenXML`, `.Add`,
/// `.Activate` or `.Select`. So the activation of a sheet in another
/// workbook, which may make that workbook the active one, is one too.
fn opens_workbook(statement: &Statement<'_>) -> bool {
    statement.words().iter().any(|word| is(word, "Workbooks"))
        && ["Open", "OpenText", "OpenXML", "Add", "Activate", "Select"]
            .iter()
            .any(|verb| statement.holds_member(verb))
}

/// Whether `words` add, copy, move, delete or rename a sheet, as
/// [`reads_active_state`] reads it.
fn changes_sheets(words: &[Token<'_>]) -> bool {
    let sheets = |word: &Token<'_>| {
        ["Sheets", "Worksheets", "Charts"]
            .iter()
            .any(|name| is(word, name))
    };
    (1..words.len().saturating_sub(1)).any(|dot| {
        special(&words[dot], ".")
            && ["Add", "Copy", "Move", "Delete", "Name"]
                .iter()
                .any(|verb| is(&words[dot + 1], verb))
            && (sheets(&words[dot - 1])
                || special(&words[dot - 1], ")")
                    && opener(&words[..dot]).is_some_and(|open| {
                        open.checked_sub(1).is_some_and(|name| sheets(&words[name]))
                    }))
    })
}

/// Whether `statement`, before the activation that replaces the one
/// removed, selects or activates anything: a range would be selected on a
/// sheet that is no longer active, which fails, and anything else may be a
/// sheet or a workbook that is not seen to be one.
fn moves(statement: &Statement<'_>) -> bool {
    statement.holds_member("Select") || statement.holds_member("Activate")
}

/// Whether `sheet`, what is activated, names the same sheet wherever it is
/// written in `stretch`: its last member is `Sheets(…)` or `Worksheets(…)`
/// with one string or number token in its argument list; what qualifies it
/// names no `Range`, `Cells`, `Rows`, `Columns`, `ActiveSheet`,
/// `ActiveCell`, `Selection` or `ActiveWindow` and no `[…]`; where it begins
/// with a `.`, the member of a `With` block's object, no `With` opens or
/// closes in the stretch; and no statement of the stretch assigns to a
/// variable it names, read as the select's rewrite reads one.
fn literal_sheet(sheet: &[Token<'_>], stretch: &[Statement<'_>]) -> bool {
    let Some(open) = sheet
        .last()
        .filter(|last| special(last, ")"))
        .and_then(|_| opener(sheet))
    else {
        return false;
    };
    let named = open
        .checked_sub(1)
        .is_some_and(|name| is(&sheet[name], "Sheets") || is(&sheet[name], "Worksheets"));
    let literal = matches!(&sheet[open + 1..sheet.len() - 1], [one]
        if matches!(one.kind, Kind::String | Kind::Number));
    if !named || !literal {
        return false;
    }
    let active = [
        "Range",
        "Cells",
        "Rows",
        "Columns",
        "ActiveSheet",
        "ActiveCell",
        "Selection",
        "ActiveWindow",
    ];
    if sheet
        .iter()
        .any(|word| word.kind == Kind::ForeignName || active.iter().any(|name| is(word, name)))
    {
        return false;
    }
    let with =
        |statement: &Statement<'_>| statement.starts_with("With") || statement.is(&["End", "With"]);
    if sheet.first().is_some_and(|dot| special(dot, ".")) && stretch.iter().any(with) {
        return false;
    }
    let variables: Vec<&Token<'_>> = sheet
        .iter()
        .enumerate()
        .filter(|&(at, word)| {
            word.kind == Kind::Identifier
                && !member(sheet, at)
                && !EXCELS.iter().any(|name| is(word, name))
        })
        .map(|(_, word)| word)
        .collect();
    !stretch.iter().any(|statement| {
        assigned(statement.words()).is_some_and(|name| {
            variables
                .iter()
                .any(|variable| variable.text.eq_ignore_ascii_case(name.text))
        })
    })
}
