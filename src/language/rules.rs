//! The rules that are decided on statements and procedures.
//!
//! Each looks for keywords one after another in a statement's tokens, so the
//! words inside a string, a comment or a `Rem` are never the pattern.
//!
//! The rules about Excel's object model are here too. Each still reads only
//! the statement: whether it is run is decided at the layer's entry point,
//! from the host the layer is told. Four of them ask one thing more, of the
//! block reader: whether the statement is inside a loop.

use std::ops::Range;

use super::blocks::Place;
use super::statements::{self, Statement};
use super::tokens::{Kind, Token};
use super::{Finding, Rule};

/// The finding of `rule` on the whole of `statement`.
fn finding(rule: Rule, statement: &Statement<'_>) -> Finding {
    Finding {
        rule,
        first_line: statement.first_line,
        last_line: statement.last_line,
    }
}

/// `resume-next-unrestored`: an `On Error Resume Next` that no later
/// statement of its procedure undoes ([MS-VBAL] 5.4.4.1), so that every
/// error from there to the procedure's end is ignored.
///
/// `On Error GoTo 0` undoes it, by disabling the procedure's error-handling
/// policy, and so does `On Error GoTo` a label, which sets the policy to go
/// to the label: errors are then handled, not ignored. `On Error GoTo -1`
/// does not: the grammar allows it, and the section says nothing of it that
/// ends a `Resume Next`. "Later" is later in the text, with no regard to
/// which way control runs. One outside any procedure cannot compile, and is
/// not looked at.
pub(super) fn resume_next_unrestored(
    statements: &[Statement<'_>],
    procedures: &[Range<usize>],
) -> Vec<Finding> {
    let mut findings = Vec::new();
    for procedure in procedures {
        let statements = &statements[procedure.clone()];
        for (at, statement) in statements.iter().enumerate() {
            if statement.holds(&["On", "Error", "Resume", "Next"])
                && !statements[at + 1..].iter().any(restores)
            {
                findings.push(finding(Rule::ResumeNextUnrestored, statement));
            }
        }
    }
    findings
}

/// Whether `statement` holds an `On Error GoTo` that ends a `Resume Next`:
/// one to `0` or to a label, and not to `-1`.
pub(super) fn restores(statement: &Statement<'_>) -> bool {
    statement
        .after(&["On", "Error", "GoTo"])
        .is_some_and(|target| target.first().is_some_and(|&first| first != "-"))
}

/// `integer-declared`: a statement that declares something `As Integer`: a
/// variable, a parameter, a function's type, a constant or a member of a
/// `Type`. An Integer is 16 bits, and a row number does not fit in one.
///
/// `As` and `Integer` are reserved ([MS-VBAL] 3.3.5.2), so the two together
/// are a declared type wherever they stand in a statement. One finding for
/// the statement, however many of its declarations are `As Integer`. A
/// `Declare` line is left alone: the width of what it declares is the
/// library's to say, and a Long there would be wrong. `Declare` is reserved
/// too, so a statement that holds it is one.
pub(super) fn integer_declared(statements: &[Statement<'_>]) -> Vec<Finding> {
    statements
        .iter()
        .filter(|statement| statement.holds(&["As", "Integer"]) && !statement.holds(&["Declare"]))
        .map(|statement| finding(Rule::IntegerDeclared, statement))
        .collect()
}

/// `activecell-use`: a statement that uses Excel's `ActiveCell`, the cell
/// the cursor is on, so that what the statement does depends on where the
/// user or an earlier `Select` left it.
///
/// The name is looked for as a whole identifier anywhere in the statement,
/// alone or after a `.`, as in `Application.ActiveCell`. There is no
/// expression parser, so a project that declares something of its own by
/// this name is reported too. One finding for the statement, however often
/// it uses the name.
pub(super) fn activecell_use(statements: &[Statement<'_>]) -> Vec<Finding> {
    statements
        .iter()
        .filter(|statement| statement.holds(&["ActiveCell"]))
        .map(|statement| finding(Rule::ActivecellUse, statement))
        .collect()
}

/// `copy-paste-special`: a statement that calls `.PasteSpecial`, of a range
/// or of a sheet, which pastes what an earlier `Copy` put on the clipboard.
///
/// The name counts only as a member, after a `.`: inside a `With` block the
/// object is not written and the `.` still is. `PasteSpecial` with no `.`
/// before it is a procedure of the project's own. One finding for the
/// statement.
pub(super) fn copy_paste_special(statements: &[Statement<'_>]) -> Vec<Finding> {
    statements
        .iter()
        .filter(|statement| statement.holds_member("PasteSpecial"))
        .map(|statement| finding(Rule::CopyPasteSpecial, statement))
        .collect()
}

/// The finding of `rule` on each of `statements` that is inside a loop and
/// that `matches` holds for.
fn in_a_loop(
    rule: Rule,
    statements: &[Statement<'_>],
    places: &[Place],
    matches: impl Fn(&Statement<'_>) -> bool,
) -> Vec<Finding> {
    statements
        .iter()
        .zip(places)
        .filter(|(statement, place)| place.loops > 0 && matches(statement))
        .map(|(statement, _)| finding(rule, statement))
        .collect()
}

/// `select-in-loop`: a statement inside a loop that calls `.Select` or
/// `.Activate`, so that the selection moves on every pass.
///
/// Either name counts only as a member, after a `.`, as `.PasteSpecial`
/// does: `Select Case` is another statement, and `Selection` another name.
pub(super) fn select_in_loop(statements: &[Statement<'_>], places: &[Place]) -> Vec<Finding> {
    in_a_loop(Rule::SelectInLoop, statements, places, |statement| {
        statement.holds_member("Select") || statement.holds_member("Activate")
    })
}

/// `cell-write-in-loop`: a statement inside a loop that assigns to a
/// `Cells(…)` or a `Range(…)`, or to its value or formula: a call into the
/// sheet on every pass.
///
/// There is no expression parser, so the rule reads the left of a Let
/// statement ([MS-VBAL] 5.4.3.8) as tokens: see [`writes_cell`].
pub(super) fn cell_write_in_loop(statements: &[Statement<'_>], places: &[Place]) -> Vec<Finding> {
    in_a_loop(Rule::CellWriteInLoop, statements, places, |statement| {
        statement.parts().into_iter().any(writes_cell)
    })
}

/// The members of a range that hold what its cells hold: an assignment to
/// one writes the cells. One that holds how they look does not.
const WRITTEN: [&str; 9] = [
    "Value",
    "Value2",
    "Formula",
    "Formula2",
    "FormulaR1C1",
    "Formula2R1C1",
    "FormulaLocal",
    "FormulaR1C1Local",
    "FormulaArray",
];

/// Whether `part`, a statement or what a single-line `If` runs, assigns to a
/// cell.
///
/// It does where, after a `Let` or none, it starts with a chain of names,
/// each followed by any number of parenthesised argument lists and joined to
/// the next by a `.` ([MS-VBAL] 5.6.12, 5.6.13), with a `.` before the first
/// or none ([MS-VBAL] 5.6.15), and the chain is followed by `=`; and the
/// chain ends in `Cells` or `Range` with one argument list, or in that and
/// one of [`WRITTEN`]. Anything else before the `=` is not a chain, which
/// leaves out a comparison: in `Debug.Print Cells(1, 1) = 2` two names
/// stand side by side. A `Set` binds a name and writes no cell.
///
/// A cell come to another way is not seen: by `.Offset(…)` or `.Resize(…)`,
/// through a variable, `ActiveCell` or `Selection`, or as the object of a
/// `With` block.
fn writes_cell(part: &[Token<'_>]) -> bool {
    let mut rest = match part.first() {
        Some(word) if statements::is(word, "Let") => &part[1..],
        _ => part,
    };
    if rest.first().is_some_and(|word| special(word, ".")) {
        rest = &rest[1..];
    }
    // Each name of the chain, and how many argument lists follow it.
    let mut chain: Vec<(&Token<'_>, usize)> = Vec::new();
    loop {
        let Some(name) = rest.first().filter(|word| word.kind == Kind::Identifier) else {
            return false;
        };
        rest = &rest[1..];
        let mut lists = 0;
        while let Some(len) = argument_list(rest) {
            rest = &rest[len..];
            lists += 1;
        }
        chain.push((name, lists));
        match rest.first() {
            Some(word) if special(word, ".") => rest = &rest[1..],
            Some(word) if special(word, "=") => break,
            _ => return false,
        }
    }
    let cell = |&(name, lists): &(&Token<'_>, usize)| {
        lists == 1
            && ["Cells", "Range"]
                .iter()
                .any(|cells| statements::is(name, cells))
    };
    match chain.as_slice() {
        [.., last] if cell(last) => true,
        [.., before, (member, 0)] => {
            cell(before)
                && WRITTEN
                    .iter()
                    .any(|written| statements::is(member, written))
        }
        _ => false,
    }
}

/// `sheet-lookup-in-loop`: a statement inside a loop that looks a sheet up
/// by a string, `Sheets("…")` or `Worksheets("…")`, so that the name is
/// searched for on every pass.
///
/// Either name, alone or after a `.`, with one string token and nothing
/// else in its parentheses: a sheet looked up by a number, a variable or a
/// string put together in the loop is not one that a variable set before
/// the loop could stand for. One finding for the statement.
pub(super) fn sheet_lookup_in_loop(statements: &[Statement<'_>], places: &[Place]) -> Vec<Finding> {
    in_a_loop(Rule::SheetLookupInLoop, statements, places, |statement| {
        statement.words().windows(4).any(|words| {
            ["Sheets", "Worksheets"]
                .iter()
                .any(|sheets| statements::is(&words[0], sheets))
                && special(&words[1], "(")
                && words[2].kind == Kind::String
                && special(&words[3], ")")
        })
    })
}

/// `delete-rows-in-loop`: a statement inside a loop that deletes rows, so
/// that the sheet is rearranged on every pass.
///
/// Two patterns: `.EntireRow.Delete`, and `Rows`, alone or after a `.`,
/// with one argument list and `.Delete` straight after it. Rows deleted
/// another way are not seen: through a variable, `Selection` or a `With`
/// block's object, or as a range that happens to be whole rows.
pub(super) fn delete_rows_in_loop(statements: &[Statement<'_>], places: &[Place]) -> Vec<Finding> {
    in_a_loop(Rule::DeleteRowsInLoop, statements, places, |statement| {
        let words = statement.words();
        let deletes = |after: &[Token<'_>]| {
            after.len() >= 2 && special(&after[0], ".") && statements::is(&after[1], "Delete")
        };
        (0..words.len()).any(|at| {
            let after = &words[at + 1..];
            if statements::is(&words[at], "EntireRow") {
                at > 0 && special(&words[at - 1], ".") && deletes(after)
            } else {
                statements::is(&words[at], "Rows")
                    && argument_list(after).is_some_and(|len| deletes(&after[len..]))
            }
        })
    })
}

/// Whether `word` is the special token `text`.
fn special(word: &Token<'_>, text: &str) -> bool {
    word.kind == Kind::Special && word.text == text
}

/// The length in tokens of the parenthesised argument list `words` starts
/// with, to the `)` that closes it, if it starts with one.
pub(super) fn argument_list(words: &[Token<'_>]) -> Option<usize> {
    if !special(words.first()?, "(") {
        return None;
    }
    let mut depth = 0usize;
    for (at, word) in words.iter().enumerate() {
        if special(word, "(") {
            depth += 1;
        } else if special(word, ")") {
            depth -= 1;
            if depth == 0 {
                return Some(at + 1);
            }
        }
    }
    None
}
