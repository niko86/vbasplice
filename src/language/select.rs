//! The rewrite of `select-then-selection`: the select deleted, and each
//! statement on `Selection` up to the next range selection made to name the
//! range itself (ADR-0006).
//!
//! A finding's select is `X.Select`. The stretch is the statements after it
//! up to the next range selection of its procedure, that one included: the
//! statement that replaces it. In the stretch, a statement that begins with
//! `Selection` begins with `X` instead, and `With Selection` becomes
//! `With X`. `X` is copied as the source has it.
//!
//! Each condition is tried in the order of [`Refusal::ALL`], and the first
//! that fails is the finding's refusal. Every one is read from the tokens
//! alone, with no expression parser, so each says below exactly which tokens
//! it looks for: what it cannot see to be safe, it refuses.

use std::ops::Range;

use super::rewrite::{Edit, ProjectFacts, Refusal, Text};
use super::rules;
use super::statements::{Statement, is};
use super::then::{ends_in_select, hops_sheet, loop_edge, numbered, opener, special};
use super::tokens::{Kind, Token};

/// The edits that rewrite the finding whose select is `statements[at]`, in
/// `procedure` of a document module's source where `document` holds, or why
/// it is refused.
pub(super) fn rewrite<'a>(
    text: &Text<'_, 'a>,
    statements: &[Statement<'a>],
    procedure: &Range<usize>,
    at: usize,
    project: &ProjectFacts,
    document: bool,
) -> Result<Vec<Edit<'a>>, Refusal> {
    let select = &statements[at];
    let words = select.words();
    let range = &words[..words.len() - 2];
    // A range selection is replaced only by a later range selection, so a
    // sheet's activation, or a select of what may be a sheet, stands in the
    // stretch and is not its end.
    let replaced = (at + 1..procedure.end)
        .find(|&next| range_selection(statements[next].words()))
        .ok_or(Refusal::KeptLast)?;
    let stretch = &statements[at + 1..=replaced];
    let (between, _) = stretch.split_at(stretch.len() - 1);
    // A select that a line number or a label on its line labels would take
    // the label with it; one an `If` runs is not always run.
    let unlabelled =
        !numbered(select) && !(text.joined_before(select) && text.label(&statements[at - 1]));
    if !unlabelled
        || select.starts_with("If")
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
    // A range's select changes no sheet's activation, so only a handler of
    // a selection change could stop running (ADR-0007).
    if project.handles_selection_change {
        return Err(Refusal::EventHandler);
    }
    if stretch.iter().any(reads_active_state) {
        return Err(Refusal::ActiveStateRead);
    }
    if !stable(range, stretch) {
        return Err(Refusal::UnstableRange);
    }
    if document {
        return Err(Refusal::DocumentModule);
    }
    // Last, so that a finding is counted here only where nothing else
    // refuses it: the findings a later loosening of this one condition could
    // reach.
    if between.iter().any(moves_sheet) {
        return Err(Refusal::SheetActivation);
    }
    let named = text.of(range);
    let mut edits = vec![text.delete(select)];
    for statement in stretch {
        let selection = match statement.words() {
            [with, name, ..] if is(with, "With") && is(name, "Selection") => Some(name),
            [name, ..] if is(name, "Selection") => Some(name),
            _ => None,
        };
        edits.extend(selection.map(|name| text.replace(name, named)));
    }
    Ok(edits)
}

/// Whether the statement selects a range: it ends in `.Select`, it is no
/// sheet's selection as `activate-then-unqualified` sees one, and what it
/// selects is seen to be a range ([`seen_range`]).
fn range_selection(words: &[Token<'_>]) -> bool {
    ends_in_select(words) && !hops_sheet(words) && seen_range(&words[..words.len() - 2])
}

/// Whether `words`, what comes before a `.Select`, is seen to be a range:
/// its last member is `Range(…)`, `Cells(…)`, `Rows(…)`, `Columns(…)`,
/// `Offset(…)` or `Resize(…)` with one argument list, or `Cells`,
/// `EntireRow` or `EntireColumn` with none.
///
/// A sheet's `Range` is a range on that sheet, so `Sheets("a").Range("b")`
/// is one, whatever qualifies it. A name alone, a sheet, a shape or a chart
/// is not: after a sheet's select `Selection` is a range on it, and after a
/// shape's it is a drawing object, so neither may stand for `Selection`.
/// Nor is a `UsedRange` or a `CurrentRegion`: a statement that writes next
/// to one grows it, so the cells it names would change from one statement
/// of the stretch to the next, where `Selection` stays the cells selected.
fn seen_range(words: &[Token<'_>]) -> bool {
    match words {
        [.., last] if special(last, ")") => opener(words).is_some_and(|open| {
            open.checked_sub(1).is_some_and(|name| {
                ["Range", "Cells", "Rows", "Columns", "Offset", "Resize"]
                    .iter()
                    .any(|member| is(&words[name], member))
            })
        }),
        [.., last] => ["Cells", "EntireRow", "EntireColumn"]
            .iter()
            .any(|member| is(last, member)),
        [] => false,
    }
}

/// Whether control can leave a straight run at `statement`, or come into
/// one there.
///
/// It does at a conditional compilation line before it, a line number or a
/// label, a loop's opening or closing statement, and a statement that
/// begins with `If`, `ElseIf`, `Else`, `Select`, `Case`, `GoTo`, `GoSub`,
/// `Return`, `Resume`, `Exit` or `Stop`, or with `End` but for `End With`;
/// at an `On … GoTo` or `On … GoSub` that is not `On Error`; and at
/// `DoEvents` anywhere in it, which hands control to whatever events are
/// waiting, the user's clicks included.
pub(super) fn jumps(text: &Text<'_, '_>, statement: &Statement<'_>) -> bool {
    const JUMPS: [&str; 11] = [
        "If", "ElseIf", "Else", "Select", "Case", "GoTo", "GoSub", "Return", "Resume", "Exit",
        "Stop",
    ];
    let words = statement.words();
    let ends = matches!(words, [end, rest @ ..] if is(end, "End")
        && !rest.first().is_some_and(|with| is(with, "With")));
    let on = statement.starts_with("On")
        && !statement.holds(&["On", "Error"])
        && (statement.holds(&["GoTo"]) || statement.holds(&["GoSub"]));
    !statement.directives().is_empty()
        || numbered(statement)
        || text.label(statement)
        || loop_edge(statement)
        || JUMPS.iter().any(|jump| statement.starts_with(jump))
        || ends
        || on
        || statement.holds(&["DoEvents"])
}

/// Whether `statement`, before the one that replaces the select, moves the
/// selection to a sheet or to what may be one: it selects or activates a
/// sheet as `activate-then-unqualified` sees one, or selects anything at
/// all, since the first range selection after the select is the one that
/// replaces it.
fn moves_sheet(statement: &Statement<'_>) -> bool {
    hops_sheet(statement.words()) || statement.holds_member("Select")
}

/// Whether `statement` names a procedure of the project, anywhere in it and
/// as a member too, since a document or class module's procedure is called
/// on its object; or holds `Run`, as `Application.Run` or alone, `CallByName`
/// or `RaiseEvent`. A variable or a member that shares a procedure's name
/// refuses too.
pub(super) fn calls(statement: &Statement<'_>, project: &ProjectFacts) -> bool {
    statement.words().iter().any(|word| {
        word.kind == Kind::Identifier
            && (project.declares(word.text)
                || ["Run", "CallByName", "RaiseEvent"]
                    .iter()
                    .any(|call| is(word, call)))
    })
}

/// Whether an `On Error Resume Next` is in force at any of `statements`
/// from `from` on, read as `resume-next-unrestored` reads one: from the
/// statement that holds it to the first later one in the text that holds an
/// `On Error GoTo` to `0` or to a label.
pub(super) fn resume_next_in_force(statements: &[Statement<'_>], from: usize) -> bool {
    let mut in_force = false;
    statements.iter().enumerate().any(|(at, statement)| {
        if statement.holds(&["On", "Error", "Resume", "Next"]) {
            in_force = true;
        } else if rules::restores(statement) {
            in_force = false;
        }
        at >= from && in_force
    })
}

/// Whether `statement` reads state that the select set and the rewrite
/// does not carry: `Selection` anywhere but at its start or after a `With`
/// there; `ActiveCell`, `ActiveSheet` or `ActiveWindow` anywhere, since a
/// paste onto the active sheet lands at the selection and a select scrolls
/// the window; a `[…]` or `Evaluate`, which may read either; `SendKeys`; and
/// a `.Goto` or an `.Activate` of anything but a sheet as `hops_sheet` sees
/// one, which move the selection or the active cell themselves. A sheet's
/// activation is `sheet-activation`'s, tried last.
fn reads_active_state(statement: &Statement<'_>) -> bool {
    let words = statement.words();
    let with = words.first().is_some_and(|first| is(first, "With"));
    words.iter().enumerate().any(|(at, word)| {
        (is(word, "Selection") && at != usize::from(with))
            || [
                "ActiveCell",
                "ActiveSheet",
                "ActiveWindow",
                "Evaluate",
                "SendKeys",
            ]
            .iter()
            .any(|name| is(word, name))
            || word.kind == Kind::ForeignName
    }) || statement.holds_member("Goto")
        || (statement.holds_member("Activate") && !hops_sheet(words))
}

/// Excel's own names that a range may be built from, which no statement
/// assigns to.
pub(super) const EXCELS: [&str; 12] = [
    "Range",
    "Cells",
    "Rows",
    "Columns",
    "Sheets",
    "Worksheets",
    "Workbooks",
    "ThisWorkbook",
    "ActiveWorkbook",
    "Application",
    "Union",
    "Intersect",
];

/// Whether `range`, what the select selects, means the same cells at every
/// statement of `stretch` where it is written: it is seen to be a range
/// ([`seen_range`]); it names no `ActiveCell`, `Selection`, `ActiveSheet` or
/// `ActiveWindow`; where it begins with a `.`, the member of a `With` block's
/// object, no `With` opens or closes in the stretch; and no statement of the
/// stretch assigns to a variable it names.
///
/// A variable it names is a name in it that is no member, after no `.`, no
/// named argument's, before no `:=`, and none of Excel's in [`EXCELS`]. A
/// statement assigns to one where, after any `Let`, `Set` or `ReDim` and
/// `Preserve`, or after `Erase`, it begins with the name, with one argument
/// list after it or none and then `=` for an assignment. A variable changed
/// another way, as by a library's procedure it is passed to or by `Input #`,
/// is not seen.
fn stable(range: &[Token<'_>], stretch: &[Statement<'_>]) -> bool {
    let active = ["ActiveCell", "Selection", "ActiveSheet", "ActiveWindow"];
    if !seen_range(range)
        || range
            .iter()
            .any(|word| active.iter().any(|name| is(word, name)))
    {
        return false;
    }
    let with =
        |statement: &Statement<'_>| statement.starts_with("With") || statement.is(&["End", "With"]);
    if range.first().is_some_and(|dot| special(dot, ".")) && stretch.iter().any(with) {
        return false;
    }
    let variables: Vec<&Token<'_>> = range
        .iter()
        .enumerate()
        .filter(|&(at, word)| {
            word.kind == Kind::Identifier
                && !(at > 0 && special(&range[at - 1], "."))
                && !range.get(at + 1).is_some_and(|next| special(next, ":="))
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

/// The name a statement assigns to, as [`stable`] reads one.
pub(super) fn assigned<'t, 'a>(words: &'t [Token<'a>]) -> Option<&'t Token<'a>> {
    let mut rest = words;
    if let [erase, name, ..] = rest
        && is(erase, "Erase")
    {
        return Some(name);
    }
    for keyword in ["Let", "Set", "ReDim", "Preserve"] {
        if rest.first().is_some_and(|word| is(word, keyword)) {
            rest = &rest[1..];
        }
    }
    let (name, after) = rest.split_first()?;
    let after = match rules::argument_list(after) {
        Some(len) => &after[len..],
        None => after,
    };
    let redim = words.first().is_some_and(|word| is(word, "ReDim"));
    (redim || after.first().is_some_and(|next| special(next, "="))).then_some(name)
}
