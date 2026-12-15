//! The rules that are decided on statements and procedures.
//!
//! Each looks for keywords one after another in a statement's tokens, so the
//! words inside a string, a comment or a `Rem` are never the pattern.

use std::ops::Range;

use super::statements::Statement;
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
fn restores(statement: &Statement<'_>) -> bool {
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
