//! The rules that match one statement followed by another: the "then" of a
//! rule's name.
//!
//! Each is about Excel's object model, and whether it is run is decided at
//! the layer's entry point. There is no expression parser, so each says
//! below exactly which tokens it takes for its pattern: what it does not
//! see to be the pattern is no finding.
//!
//! A loop's edge is told here by how a statement, or what a single-line
//! `If` runs, begins: the block reader says how many loops a statement is
//! inside, and not whether it opens or closes one.

use std::ops::Range;

use super::statements::{Statement, is};
use super::tokens::{Kind, Token};
use super::{Finding, Rule};

/// The pairs a "then" rule is looked for in: a statement and the next one
/// of the same procedure, where control runs straight from the one to the
/// other.
///
/// Comments, `Rem`s and blank lines are no statements, so none stands
/// between two; two statements joined by a `:` are two. What does stand
/// between, and leaves no pair:
///
/// - a line label ([MS-VBAL] 5.4.1.1), which control can be sent to from
///   elsewhere. A name with its `:` is read as a statement of its own, so
///   the two are not next to one another, whether the label has a line to
///   itself or shares the second statement's. A line number is the first
///   token of the statement it labels, and only there does a statement
///   begin with a number;
/// - a loop's opening or closing statement, which is itself the first or
///   the second of no pair: what it reads, it may read again at every turn;
/// - a conditional compilation line ([MS-VBAL] 3.4), since the two are then
///   in different branches, or one is in a branch and the other in none;
/// - the end of a procedure. Statements outside any procedure cannot
///   compile, and are not looked at.
///
/// Each pair is given as the index of its first statement in `statements`:
/// the second is the one after it.
fn pairs<'s>(
    statements: &'s [Statement<'_>],
    procedures: &'s [Range<usize>],
) -> impl Iterator<Item = usize> + 's {
    procedures
        .iter()
        .flat_map(|procedure| procedure.start..procedure.end.saturating_sub(1))
        .filter(|&at| {
            let (first, second) = (&statements[at], &statements[at + 1]);
            second.directives().is_empty()
                && !numbered(second)
                && !loop_edge(first)
                && !loop_edge(second)
        })
}

/// Whether a line number labels `statement` ([MS-VBAL] 5.4.1.1,
/// `line-number-label`).
pub(super) fn numbered(statement: &Statement<'_>) -> bool {
    statement
        .words()
        .first()
        .is_some_and(|word| word.kind == Kind::Number)
}

/// Whether `statement` opens or closes a loop ([MS-VBAL] 5.4.2): it, or
/// what a single-line `If` runs, begins with `For`, which `For Each` does
/// too, `Do` or `While`, or with `Next`, `Loop` or `Wend`. Each is reserved
/// ([MS-VBAL] 3.3.5.2), so nothing else begins with one. The parts are the
/// block reader's, so `If c Then For …` is an edge here as it opens a loop
/// there. Nesting is not followed: nothing here needs to know which opening
/// a closing belongs to.
pub(super) fn loop_edge(statement: &Statement<'_>) -> bool {
    statement.parts().iter().any(|part| {
        part.first().is_some_and(|first| {
            ["For", "Do", "While", "Next", "Loop", "Wend"]
                .iter()
                .any(|keyword| is(first, keyword))
        })
    })
}

/// The finding of `rule` over both statements of a pair.
fn finding(rule: Rule, first: &Statement<'_>, second: &Statement<'_>) -> Finding {
    Finding {
        rule,
        first_line: first.first_line,
        last_line: second.last_line,
    }
}

/// Whether `token` is the special token `text`.
pub(super) fn special(token: &Token<'_>, text: &str) -> bool {
    token.kind == Kind::Special && token.text == text
}

/// `select-then-selection`: a statement that ends in `.Select`, followed by
/// a statement on `Selection`: the selection is moved only so that the next
/// statement can name what was selected.
///
/// The first ends in `.Select` where its last two tokens are a `.` and the
/// name, whatever comes before: a range, a sheet, the object of a `With`,
/// or the `If … Then` of a one-line `If`, which is a flat statement here. A
/// `Select` with arguments after it does not end the statement, and is not
/// the pattern. The second is on `Selection` where it begins with the name
/// and goes on past it, or begins `With Selection`. One that only reads
/// `Selection` further in (`n = Selection.Count`) is not on it, and
/// `ActiveCell` is `activecell-use`'s. There is no expression parser, so a
/// project that declares a `Selection` of its own is reported too.
pub(super) fn select_then_selection(
    statements: &[Statement<'_>],
    procedures: &[Range<usize>],
) -> Vec<Finding> {
    select_then_selection_at(statements, procedures)
        .map(|at| {
            finding(
                Rule::SelectThenSelection,
                &statements[at],
                &statements[at + 1],
            )
        })
        .collect()
}

/// Where each finding of `select-then-selection` begins: the index of its
/// statement that ends in `.Select`, for the rewrite to start from.
pub(super) fn select_then_selection_at<'s>(
    statements: &'s [Statement<'_>],
    procedures: &'s [Range<usize>],
) -> impl Iterator<Item = usize> + 's {
    pairs(statements, procedures).filter(|&at| {
        ends_in_select(statements[at].words()) && on(statements[at + 1].words(), "Selection")
    })
}

/// Whether the statement's last two tokens are `.` and `Select`.
pub(super) fn ends_in_select(words: &[Token<'_>]) -> bool {
    matches!(words, [.., dot, verb] if special(dot, ".") && is(verb, "Select"))
}

/// Whether the statement begins with the name `object`, `Selection` or
/// `ActiveCell`, and is more than the name, or begins `With` and the name.
fn on(words: &[Token<'_>], object: &str) -> bool {
    match words {
        [with, name, ..] if is(with, "With") => is(name, object),
        [name, _, ..] => is(name, object),
        _ => false,
    }
}

/// `select-then-activecell`: a statement that ends in `.Select` and is no
/// sheet's, followed by a statement on `ActiveCell`: a cell is selected only
/// so that the next statement can name it as the active cell.
///
/// The first ends in `.Select` as for `select-then-selection`, and is not a
/// sheet's selection as [`hops_sheet`] sees one: after a sheet's select the
/// active cell is wherever that sheet last had it. The second is on
/// `ActiveCell` where it begins with the name and goes on past it, or begins
/// `With ActiveCell`, as one on `Selection` is. One that only reads
/// `ActiveCell` further in (`x = ActiveCell.Value`) is not on it, and the
/// name alone is no statement on it. Whether what is selected is one cell
/// is the rewrite's to see: `activecell-use` still reports the second
/// statement, whatever is selected.
pub(super) fn select_then_activecell(
    statements: &[Statement<'_>],
    procedures: &[Range<usize>],
) -> Vec<Finding> {
    select_then_activecell_at(statements, procedures)
        .map(|at| {
            finding(
                Rule::SelectThenActivecell,
                &statements[at],
                &statements[at + 1],
            )
        })
        .collect()
}

/// Where each finding of `select-then-activecell` begins: the index of its
/// statement that ends in `.Select`, for the rewrite to start from.
pub(super) fn select_then_activecell_at<'s>(
    statements: &'s [Statement<'_>],
    procedures: &'s [Range<usize>],
) -> impl Iterator<Item = usize> + 's {
    pairs(statements, procedures).filter(|&at| {
        let first = statements[at].words();
        ends_in_select(first) && !hops_sheet(first) && on(statements[at + 1].words(), "ActiveCell")
    })
}

/// `activate-then-unqualified`: a statement that selects or activates a
/// sheet, followed by one that uses a bare `Range(…)` or `Cells(…)`, which
/// is read on whichever sheet is active.
pub(super) fn activate_then_unqualified(
    statements: &[Statement<'_>],
    procedures: &[Range<usize>],
) -> Vec<Finding> {
    activate_then_unqualified_at(statements, procedures)
        .map(|at| {
            finding(
                Rule::ActivateThenUnqualified,
                &statements[at],
                &statements[at + 1],
            )
        })
        .collect()
}

/// Where each finding of `activate-then-unqualified` begins: the index of
/// its statement that selects or activates a sheet, for the rewrite to start
/// from.
pub(super) fn activate_then_unqualified_at<'s>(
    statements: &'s [Statement<'_>],
    procedures: &'s [Range<usize>],
) -> impl Iterator<Item = usize> + 's {
    pairs(statements, procedures)
        .filter(|&at| hops_sheet(statements[at].words()) && uses_bare(statements[at + 1].words()))
}

/// Whether the statement is seen to select or activate a sheet: it ends in
/// `.Select` or `.Activate`, and what the `.` follows is one of three.
///
/// - `Sheets(…)` or `Worksheets(…)`, however qualified: the `)` before the
///   `.` closes the `(` after the name. So `Sheets("a").Range("b").Select`,
///   whose `)` closes `Range`'s, is a range selected and no sheet.
/// - `ActiveSheet`, however qualified.
/// - For `.Activate` alone, a name that nothing qualifies and that is not
///   one of [`NOT_SHEETS`]: a variable or a sheet's code name. A workbook
///   held in a variable is taken for a sheet by this. A name's `.Select`
///   says nothing, since a range in a variable is selected the same way.
///
/// With no expression parser, a sheet reached any other way is not seen:
/// one in a variable or by its code name that is selected, the object of a
/// `With`, what a function gives back, `Charts(…)`, and a `Select` with
/// its `Replace` argument.
pub(super) fn hops_sheet(words: &[Token<'_>]) -> bool {
    let [receiver @ .., dot, verb] = words else {
        return false;
    };
    let activates = is(verb, "Activate");
    if !special(dot, ".") || !(activates || is(verb, "Select")) {
        return false;
    }
    match receiver {
        [.., last] if is(last, "ActiveSheet") => true,
        [.., last] if special(last, ")") => opener(receiver).is_some_and(|open| {
            open.checked_sub(1).is_some_and(|before| {
                is(&receiver[before], "Sheets") || is(&receiver[before], "Worksheets")
            })
        }),
        [.., before, _] if special(before, ".") => false,
        [.., last] => {
            activates
                && last.kind == Kind::Identifier
                && !NOT_SHEETS.iter().any(|name| is(last, name))
        }
        [] => false,
    }
}

/// Names of Excel's own that `.Activate` follows and that are never a
/// sheet.
const NOT_SHEETS: [&str; 5] = [
    "Selection",
    "ActiveCell",
    "ActiveWorkbook",
    "ThisWorkbook",
    "ActiveWindow",
];

/// Where the `(` is that the `)` at the end of `words` closes, if one does.
/// A parenthesis inside a string is no token of its own.
pub(super) fn opener(words: &[Token<'_>]) -> Option<usize> {
    let mut depth = 0usize;
    for (at, word) in words.iter().enumerate().rev() {
        if special(word, ")") {
            depth += 1;
        } else if special(word, "(") {
            depth = depth.checked_sub(1)?;
            if depth == 0 {
                return Some(at);
            }
        }
    }
    None
}

/// Whether the statement uses a bare `Range(…)` or `Cells(…)`: the name,
/// with a `(` after it and no `.` before it, anywhere in the statement. A
/// `.` before it is an object's member ([MS-VBAL] 5.6.12) or, with nothing
/// written before the `.`, the member of a `With` block's object ([MS-VBAL]
/// 5.6.15): either way the sheet is said. `As Range` has no `(`, and
/// neither has `Cells.Clear`, which is bare and is not looked for.
fn uses_bare(words: &[Token<'_>]) -> bool {
    (0..words.len()).any(|at| {
        (is(&words[at], "Range") || is(&words[at], "Cells"))
            && words.get(at + 1).is_some_and(|next| special(next, "("))
            && !at
                .checked_sub(1)
                .is_some_and(|before| special(&words[before], "."))
    })
}
