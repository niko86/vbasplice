//! The rewrite of `select-then-selection` and of `select-then-activecell`,
//! which is one rewrite: the select deleted, and each statement on
//! `Selection` or `ActiveCell` up to the next range selection made to name
//! the cell selected itself (ADR-0006).
//!
//! A finding's select is `X.Select`, where `X` is a single cell
//! ([`single_cell`]). The stretch is the statements after it up to the next
//! range selection of its procedure, that one included: the statement that
//! replaces it. After a select of a cell, `Selection` is the cell's merged
//! area and `ActiveCell` that area's top-left cell, and a cell that is not
//! merged is its own merged area (ADR-0008). So in the stretch a statement
//! that begins with `Selection` begins with `X.MergeArea` instead, and one
//! that begins with `ActiveCell` with `X.MergeArea.Cells(1, 1)`; `With
//! Selection` and `With ActiveCell` become `With` the same. `X` is copied as
//! the source has it. Either rule's finding is rewritten the same way, so a
//! stretch that holds statements on both is rewritten whole, or not at all.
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
    // Excel widens a selection of several cells over any merged area it
    // partly covers, and no expression names what it widens to (ADR-0008).
    if !single_cell(range) {
        return Err(Refusal::NotSingleCell);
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
        let Some(name) = leading(statement.words()) else {
            continue;
        };
        // After a select of the cell `X`, `Selection` is `X`'s merged area
        // and `ActiveCell` that area's top-left cell (ADR-0008).
        let Some(through) = [
            ("Selection", ".MergeArea"),
            ("ActiveCell", ".MergeArea.Cells(1, 1)"),
        ]
        .into_iter()
        .find_map(|(active, through)| is(name, active).then_some(through)) else {
            continue;
        };
        edits.push(text.replace(name, named));
        edits.push(text.append(name, through));
    }
    Ok(edits)
}

/// The name a statement is on: its first word, or its second after a `With`
/// there.
fn leading<'t, 'a>(words: &'t [Token<'a>]) -> Option<&'t Token<'a>> {
    match words {
        [with, name, ..] if is(with, "With") => Some(name),
        [name, ..] => Some(name),
        [] => None,
    }
}

/// Whether `words`, what comes before a `.Select`, is seen to be a single
/// cell, so that selecting it selects the cell's merged area and makes that
/// area's top-left cell the active cell. It is one of:
///
/// - `Range("…")` with one string whose text is one A1 address: an optional
///   `$`, one to three letters, an optional `$`, and digits. So
///   `Range("$B$2")` is one, and `Range("A1:A1")`, a defined name and an
///   address on another sheet are not;
/// - `Cells(a, b)` with two arguments;
/// - either, followed by `.Offset(…)`, as often as it is.
///
/// Whatever qualifies the `Range` or the `Cells` may come before it, as
/// [`seen_range`] allows it: a sheet's `Range`, or a range's `Cells`, whose
/// two arguments name one cell of it. Nothing else is seen to be one.
fn single_cell(words: &[Token<'_>]) -> bool {
    let Some(open) = words
        .last()
        .filter(|last| special(last, ")"))
        .and_then(|_| opener(words))
    else {
        return false;
    };
    let Some(name) = open.checked_sub(1) else {
        return false;
    };
    let before = &words[..name];
    if before.last().is_some_and(|last| !special(last, ".")) {
        return false;
    }
    let arguments = &words[open + 1..words.len() - 1];
    if is(&words[name], "Offset") {
        return !before.is_empty() && single_cell(&before[..before.len() - 1]);
    }
    if is(&words[name], "Range") {
        return matches!(arguments, [address] if address.kind == Kind::String
            && a1(address.text));
    }
    is(&words[name], "Cells") && two_arguments(arguments)
}

/// Whether `string`, a string token with its quotes, is one A1 address: an
/// optional `$`, one to three letters, an optional `$`, and digits.
fn a1(string: &str) -> bool {
    let Some(address) = string
        .strip_prefix('"')
        .and_then(|rest| rest.strip_suffix('"'))
    else {
        return false;
    };
    let address = address.strip_prefix('$').unwrap_or(address);
    let letters = address.bytes().take_while(u8::is_ascii_alphabetic).count();
    let rest = &address[letters..];
    let digits = rest.strip_prefix('$').unwrap_or(rest);
    (1..=3).contains(&letters) && !digits.is_empty() && digits.bytes().all(|b| b.is_ascii_digit())
}

/// Whether `arguments`, what stands between an argument list's parentheses,
/// is two arguments, neither of them left out: one `,` outside any inner
/// parentheses, with something on each side of it.
fn two_arguments(arguments: &[Token<'_>]) -> bool {
    let mut depth = 0usize;
    let mut commas = Vec::new();
    for (at, word) in arguments.iter().enumerate() {
        if special(word, "(") {
            depth += 1;
        } else if special(word, ")") {
            depth = depth.saturating_sub(1);
        } else if depth == 0 && special(word, ",") {
            commas.push(at);
        }
    }
    matches!(commas[..], [comma] if comma > 0 && comma + 1 < arguments.len())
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
/// there; `ActiveCell` the same, and in a cursor walk, a statement on it
/// that selects, which moves the active cell itself; `ActiveSheet` or
/// `ActiveWindow` anywhere, since a paste onto the active sheet lands at the
/// selection and a select scrolls the window; a `[…]` or `Evaluate`, which
/// may read either; `SendKeys`; and a `.Goto` or an `.Activate` of anything
/// but a sheet as `hops_sheet` sees one, which move the selection or the
/// active cell themselves. A sheet's activation is `sheet-activation`'s,
/// tried last.
///
/// A statement on `ActiveCell` is let through here whatever `X` is: where
/// `X` is no single cell, the finding refuses as `not-single-cell`, since
/// the active cell is then not seen to be in `X`'s merged area (#112).
fn reads_active_state(statement: &Statement<'_>) -> bool {
    let words = statement.words();
    let with = words.first().is_some_and(|first| is(first, "With"));
    let lead = usize::from(with);
    let walk = ends_in_select(words);
    words.iter().enumerate().any(|(at, word)| {
        (is(word, "Selection") && at != lead)
            || (is(word, "ActiveCell") && (at != lead || walk))
            || ["ActiveSheet", "ActiveWindow", "Evaluate", "SendKeys"]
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
/// ([`seen_range`]); it names no `ActiveCell`, `Selection`,
/// `ActiveSheet` or `ActiveWindow`; where it begins with a `.`, the member of
/// a `With` block's object, no `With` opens or closes in the stretch; and no
/// statement of the stretch assigns to a variable it names.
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
