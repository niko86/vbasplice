//! The rewrite of `select-then-selection` at the language layer's rewrite
//! entry point: a source as a string and the project's two facts in, the
//! rewritten source and each finding's outcome out.
//!
//! Every expected source is written out whole, by hand, so each test also
//! holds that the bytes outside the rewritten statements are unchanged. Every
//! source given is also cut into tokens, which must concatenate back to it,
//! and the findings rewritten or refused must be the very findings `lint`
//! gives.

use vbasplice::language::{self, Host, ModuleKind, ProjectFacts, Refusal, Rule};

/// The refusal ids and their sentences, transcribed and not derived, as the
/// rule ids are pinned: an id is frozen once released, so a rename fails
/// here.
const REFUSALS: [(&str, Refusal, &str); 11] = [
    (
        "kept-last",
        Refusal::KeptLast,
        "Nothing later in the procedure replaces what this statement selects or \
         activates, so it is kept: it is what the procedure leaves behind.",
    ),
    (
        "control-flow",
        Refusal::ControlFlow,
        "Control does not run straight from this statement to the one that replaces it: \
         a loop's edge, a label, a jump, an If, a Select Case or a conditional compilation \
         line stands between them.",
    ),
    (
        "call",
        Refusal::Call,
        "Between this statement and the one that replaces it, a procedure of the project \
         is named, or Application.Run, CallByName or RaiseEvent is used, so code \
         elsewhere could see what it selected.",
    ),
    (
        "resume-next-in-force",
        Refusal::ResumeNextInForce,
        "An On Error Resume Next is in force between this statement and the one that \
         replaces it, so a statement that failed silently could start doing something.",
    ),
    (
        "event-handler",
        Refusal::EventHandler,
        "The project handles an event that this rewrite would stop firing: a selection \
         change, where a select is removed, or a sheet's activation or deactivation, where \
         an activation is removed.",
    ),
    (
        "active-state-read",
        Refusal::ActiveStateRead,
        "Something between this statement and the one that replaces it reads the \
         selection, the active cell, the active sheet or the active window, which the \
         rewrite would leave elsewhere.",
    ),
    (
        "unstable-range",
        Refusal::UnstableRange,
        "What is selected is not seen to be a range that means the same cells wherever \
         it is written: it reads the active state or a variable assigned before the \
         next selection, or it may be no range at all.",
    ),
    (
        "not-single-cell",
        Refusal::NotSingleCell,
        "What is selected is not seen to be a single cell, and Excel widens a selection \
         of several cells over any merged area it partly covers, so no range written in \
         its place is sure to be the cells selected.",
    ),
    (
        "unsupported-sheet",
        Refusal::UnsupportedSheet,
        "The sheet is not given by Sheets(...) or Worksheets(...) with one literal \
         argument, so written elsewhere it could name another sheet.",
    ),
    (
        "document-module",
        Refusal::DocumentModule,
        "The module belongs to a sheet or to the workbook, where a bare Range, Cells, Rows \
         or Columns can name the module's own sheet and not the active one, so nothing in \
         it is rewritten.",
    ),
    (
        "sheet-activation",
        Refusal::SheetActivation,
        "A sheet is selected or activated, or something that may be a sheet is selected, \
         between this statement and the one that replaces it, and a sheet remembers its \
         selection.",
    ),
];

const STS: Rule = Rule::SelectThenSelection;

/// A rewritten source, and each finding as its first line, its last line
/// and its refusal id, or `None` where it was rewritten.
type Back = (String, Vec<(usize, usize, Option<&'static str>)>);

/// `lines` joined by CRLF, as the body of a `Sub` under an `Option Explicit`
/// on line 1: the first of them is line 3.
fn module(lines: &[&str]) -> String {
    let mut source = String::from("Option Explicit\r\nSub A()\r\n");
    for line in lines {
        source.push_str(line);
        source.push_str("\r\n");
    }
    source.push_str("End Sub\r\n");
    source
}

/// What the rewrite gives back for `source` in Excel, with the project's
/// facts `facts`: the source, and each finding as its first line, its last
/// line and its refusal id, or `None` where it was rewritten.
///
/// The findings must be `lint`'s, in its order, and no rule may be named as
/// not run.
fn rewrite_with(source: &str, facts: &ProjectFacts) -> Back {
    assert_eq!(language::tokens(source).concat(), source);
    let rewritten = language::rewrite(
        source,
        ModuleKind::Standard,
        Some(Host::Excel),
        &[STS],
        facts,
    );
    assert_eq!(rewritten.not_run, []);
    let linted = language::findings(source, Some(Host::Excel), &[STS]).findings;
    let outcomes: Vec<_> = rewritten
        .outcomes
        .iter()
        .map(|outcome| outcome.finding)
        .collect();
    assert_eq!(outcomes, linted, "the findings are lint's");
    let outcomes = rewritten
        .outcomes
        .iter()
        .map(|outcome| {
            (
                outcome.finding.first_line,
                outcome.finding.last_line,
                outcome.refusal.map(Refusal::id),
            )
        })
        .collect();
    (rewritten.source, outcomes)
}

/// [`rewrite_with`] in a project that declares only `A` and handles no event.
fn rewrite(source: &str) -> Back {
    rewrite_with(source, &facts(&["A"], false))
}

/// A project that declares `procedures`, and handles both a selection
/// change and a sheet's activation where `handles` holds, or neither.
fn facts(procedures: &[&str], handles: bool) -> ProjectFacts {
    ProjectFacts {
        procedures: procedures.iter().map(|name| (*name).to_owned()).collect(),
        handles_selection_change: handles,
        handles_sheet_activation: handles,
    }
}

/// That `source` comes back byte for byte, with one finding on lines 3 to 4
/// refused as `refusal`.
#[track_caller]
fn refused(source: &str, refusal: &str) {
    assert_eq!(
        rewrite(source),
        (source.to_owned(), vec![(3, 4, Some(refusal))]),
        "{source}"
    );
}

#[test]
fn every_refusal_has_its_frozen_id_and_sentence_and_no_other_refusal_exists() {
    assert_eq!(Refusal::ALL.len(), REFUSALS.len());
    for (at, (id, refusal, sentence)) in REFUSALS.into_iter().enumerate() {
        assert_eq!(Refusal::ALL[at], refusal);
        assert_eq!(refusal.id(), id);
        assert_eq!(refusal.sentence(), sentence, "{id}");
        assert!(!sentence.contains('"'), "{id}: a sentence quotes nothing");
    }
}

#[test]
fn only_the_two_select_rules_and_activate_then_unqualified_have_a_rewrite() {
    let with: Vec<Rule> = Rule::ALL
        .into_iter()
        .filter(|rule| rule.has_rewrite())
        .collect();
    assert_eq!(
        with,
        [
            STS,
            Rule::ActivateThenUnqualified,
            Rule::SelectThenActivecell
        ]
    );
}

#[test]
fn a_select_replaced_by_a_later_one_is_deleted_and_each_statement_on_selection_names_the_range() {
    let source = module(&[
        "    Range(\"A1\").Select",
        "    Selection.Value = 1",
        "    Selection.Font.Bold = True",
        "    Range(\"B1\").Select",
    ]);
    let expected = module(&[
        "    Range(\"A1\").MergeArea.Value = 1",
        "    Range(\"A1\").MergeArea.Font.Bold = True",
        "    Range(\"B1\").Select",
    ]);
    assert_eq!(rewrite(&source), (expected, vec![(3, 4, None)]));
}

#[test]
fn with_selection_becomes_with_the_cells_merged_area() {
    let source = module(&[
        "    Range(\"B2\").Select",
        "    With Selection",
        "        .Font.Bold = True",
        "        .Interior.ColorIndex = 6",
        "    End With",
        "    With Selection.Borders",
        "        .Weight = 2",
        "    End With",
        "    Range(\"C1\").Select",
    ]);
    let expected = module(&[
        "    With Range(\"B2\").MergeArea",
        "        .Font.Bold = True",
        "        .Interior.ColorIndex = 6",
        "    End With",
        "    With Range(\"B2\").MergeArea.Borders",
        "        .Weight = 2",
        "    End With",
        "    Range(\"C1\").Select",
    ]);
    assert_eq!(rewrite(&source), (expected, vec![(3, 4, None)]));
}

#[test]
fn a_chain_of_selects_is_rewritten_but_for_the_last_which_is_kept() {
    let source = module(&[
        "    Range(\"C1\").Select",
        "    Selection.FormulaR1C1 = \"=SUM(R[-2]C:R[-1]C)\"",
        "    Cells(2, 3).Select",
        "    Selection.Value = 2",
        "    Rows(\"4:4\").Select",
        "    Selection.Insert Shift:=xlDown",
    ]);
    let expected = module(&[
        "    Range(\"C1\").MergeArea.FormulaR1C1 = \"=SUM(R[-2]C:R[-1]C)\"",
        "    Cells(2, 3).MergeArea.Value = 2",
        "    Rows(\"4:4\").Select",
        "    Selection.Insert Shift:=xlDown",
    ]);
    assert_eq!(
        rewrite(&source),
        (
            expected,
            vec![(3, 4, None), (5, 6, None), (7, 8, Some("kept-last"))]
        )
    );
}

#[test]
fn the_replacing_select_is_rewritten_too_where_it_begins_with_selection() {
    let source = module(&[
        "    Range(\"A1\").Select",
        "    Selection.Value = 1",
        "    Selection.Offset(1, 0).Select",
    ]);
    let expected = module(&[
        "    Range(\"A1\").MergeArea.Value = 1",
        "    Range(\"A1\").MergeArea.Offset(1, 0).Select",
    ]);
    assert_eq!(rewrite(&source), (expected, vec![(3, 4, None)]));
}

/// Only a single cell is taken (ADR-0008): a range of several cells is
/// `tests/language_rewrite_merged_area.rs`'s, where it refuses.
#[test]
fn every_range_the_rewrite_takes_is_rewritten() {
    for range in [
        "Range(\"A1\")",
        "Sheets(\"Data\").Range(\"A1\")",
        "ws.Cells(1, 1)",
        "Range(\"A1\").Offset(1, 0)",
    ] {
        let source = module(&[
            &format!("    {range}.Select"),
            "    Selection.ClearContents",
            "    Range(\"Z1\").Select",
        ]);
        let expected = module(&[
            &format!("    {range}.MergeArea.ClearContents"),
            "    Range(\"Z1\").Select",
        ]);
        assert_eq!(rewrite(&source), (expected, vec![(3, 4, None)]), "{range}");
    }
}

#[test]
fn a_select_with_a_comment_after_it_leaves_the_comment_at_its_indentation() {
    let source = module(&[
        "        Range(\"A1\").Select   ' go to A1",
        "    Selection.Value = 1",
        "    Range(\"B1\").Select",
    ]);
    let expected = module(&[
        "        ' go to A1",
        "    Range(\"A1\").MergeArea.Value = 1",
        "    Range(\"B1\").Select",
    ]);
    assert_eq!(rewrite(&source), (expected, vec![(3, 4, None)]));
}

#[test]
fn a_select_joined_by_a_colon_goes_with_one_separator() {
    let source = module(&[
        "    Range(\"A1\").Select: Selection.Value = 1",
        "    n = 1: Range(\"B1\").Select",
        "    Selection.Value = n: Range(\"C1\").Select ' last",
    ]);
    let expected = module(&[
        "    Range(\"A1\").MergeArea.Value = 1",
        "    n = 1",
        "    Range(\"B1\").MergeArea.Value = n: Range(\"C1\").Select ' last",
    ]);
    assert_eq!(
        rewrite(&source),
        (expected, vec![(3, 3, None), (4, 5, None)])
    );
}

#[test]
fn a_line_left_holding_only_whitespace_goes_whole() {
    let source = module(&[
        "\tRange(\"A1\").Select:  ",
        "\tSelection.Value = 1",
        "\tRange(\"B1\").Select",
    ]);
    let expected = module(&[
        "\tRange(\"A1\").MergeArea.Value = 1",
        "\tRange(\"B1\").Select",
    ]);
    assert_eq!(rewrite(&source), (expected, vec![(3, 4, None)]));
}

#[test]
fn a_continued_select_goes_with_all_its_lines() {
    let source = module(&[
        "    Range(\"A1\"). _",
        "        Select",
        "    Selection.Value = _",
        "        1",
        "    Range(\"B1\").Select",
    ]);
    let expected = module(&[
        "    Range(\"A1\").MergeArea.Value = _",
        "        1",
        "    Range(\"B1\").Select",
    ]);
    assert_eq!(rewrite(&source), (expected, vec![(3, 6, None)]));
}

#[test]
fn a_range_written_over_lines_is_copied_as_it_is_written() {
    let source = module(&[
        "    Range( _",
        "        \"A1\").Select",
        "    Selection.Value = 1",
        "    Range(\"B1\").Select",
    ]);
    let expected = module(&[
        "    Range( _",
        "        \"A1\").MergeArea.Value = 1",
        "    Range(\"B1\").Select",
    ]);
    assert_eq!(rewrite(&source), (expected, vec![(3, 5, None)]));
}

#[test]
fn line_endings_of_every_kind_are_kept() {
    let source =
        "Sub A()\nRange(\"A1\").Select\rSelection.Value = 1\r\nRange(\"B1\").Select\nEnd Sub";
    let expected = "Sub A()\nRange(\"A1\").MergeArea.Value = 1\r\nRange(\"B1\").Select\nEnd Sub";
    assert_eq!(
        rewrite_with(source, &facts(&[], false)),
        (expected.to_owned(), vec![(2, 3, None)])
    );
}

#[test]
fn a_source_with_no_finding_of_the_rules_wanted_comes_back_byte_for_byte() {
    for source in [
        "",
        "Attribute VB_Name = \"Module1\"\r\nSub A()\r\n    ActiveCell.Value = 1\r\nEnd Sub",
        "Sub A()\r\n    Range(\"A1\").Select\r\n    n = Selection.Count\r\nEnd Sub\r\n",
        "Sub A()\r\n    Dim i As Integer\r\n    Range(\"A1\").Select\r\nEnd Sub\r\n",
    ] {
        assert_eq!(rewrite(source), (source.to_owned(), vec![]), "{source}");
    }
}

#[test]
fn outside_excel_the_rule_is_not_run_and_the_source_comes_back_byte_for_byte() {
    let source = module(&[
        "    Range(\"A1\").Select",
        "    Selection.Value = 1",
        "    Range(\"B1\").Select",
    ]);
    for host in [Some(Host::Word), Some(Host::PowerPoint), None] {
        let rewritten = language::rewrite(
            &source,
            ModuleKind::Standard,
            host,
            &[STS],
            &facts(&[], false),
        );
        assert_eq!(rewritten.source, source);
        assert_eq!(rewritten.outcomes, []);
        assert_eq!(rewritten.not_run, [STS]);
    }
}

#[test]
fn the_last_range_selection_of_its_procedure_is_kept() {
    refused(
        &module(&["    Range(\"A1\").Select", "    Selection.Copy"]),
        "kept-last",
    );
    // A select in the next procedure replaces nothing in this one, and a
    // sheet's is no range selection.
    let source = module(&[
        "    Range(\"A1\").Select",
        "    Selection.Copy",
        "    Sheets(\"Data\").Select",
        "End Sub",
        "Sub B()",
        "    Range(\"B1\").Select",
    ]);
    assert_eq!(
        rewrite_with(&source, &facts(&[], false)),
        (source.clone(), vec![(3, 4, Some("kept-last"))])
    );
}

#[test]
fn control_that_does_not_run_straight_to_the_next_select_refuses() {
    for between in [
        &["    For i = 1 To 2", "    Next"][..],
        &["    Do While n < 2", "        n = n + 1", "    Loop"],
        &["Again:"],
        &["    GoTo Done"],
        &["    GoSub Tidy"],
        &["    Exit Sub"],
        &["    End"],
        &["    Stop"],
        &["    DoEvents"],
        &["    Resume Next"],
        &["    If n > 1 Then n = 1"],
        &["    If n > 1 Then", "        n = 1", "    End If"],
        &["    Select Case n", "        Case 1", "    End Select"],
        &["#If Mac Then", "    n = 1", "#End If"],
        &["    On n GoTo Done"],
    ] {
        let mut lines = vec!["    Range(\"A1\").Select", "    Selection.Copy"];
        lines.extend(between);
        lines.push("    Range(\"B1\").Select");
        refused(&module(&lines), "control-flow");
    }
    refused(
        &module(&[
            "    Range(\"A1\").Select",
            "    Selection.Copy",
            "20  Range(\"B1\").Select",
        ]),
        "control-flow",
    );
    refused(
        &module(&[
            "    Range(\"A1\").Select",
            "    Selection.Copy",
            "    If n > 1 Then Range(\"B1\").Select",
        ]),
        "control-flow",
    );
}

#[test]
fn a_sheet_selected_or_activated_before_the_next_range_selection_refuses_as_sheet_activation() {
    for between in [
        "    Sheets(\"Data\").Select",
        "    Worksheets(\"Data\").Activate",
        "    target.Select",
    ] {
        refused(
            &module(&[
                "    Range(\"A1\").Select",
                "    Selection.Copy",
                between,
                "    Range(\"B1\").Select",
            ]),
            "sheet-activation",
        );
    }
}

#[test]
fn a_sheet_activation_is_tried_last_of_the_conditions() {
    // A hop with each other condition that fails: that one is the refusal.
    for (also, refusal) in [
        ("    Next", "control-flow"),
        ("    Tidy", "call"),
        ("    On Error Resume Next", "resume-next-in-force"),
        ("    n = ActiveCell.Value", "active-state-read"),
    ] {
        let source = module(&[
            "    Range(\"A1\").Select",
            "    Selection.Copy",
            "    Sheets(\"Data\").Select",
            also,
            "    Range(\"B1\").Select",
        ]);
        assert_eq!(
            rewrite_with(&source, &facts(&["A", "Tidy"], false)),
            (source.clone(), vec![(3, 4, Some(refusal))]),
            "{also}"
        );
    }
    let source = module(&[
        "    Range(\"A1\").Select",
        "    Selection.Copy",
        "    Sheets(\"Data\").Select",
        "    Range(\"B1\").Select",
    ]);
    assert_eq!(
        rewrite_with(&source, &facts(&["A"], true)).1,
        [(3, 4, Some("event-handler"))]
    );
    refused(
        &module(&[
            "    ws.UsedRange.Select",
            "    Selection.Copy",
            "    Sheets(\"Data\").Select",
            "    Range(\"B1\").Select",
        ]),
        "unstable-range",
    );
    let back = language::rewrite(
        &source,
        ModuleKind::Document,
        Some(Host::Excel),
        &[STS],
        &facts(&["A"], false),
    );
    assert_eq!(back.source, source);
    assert_eq!(back.outcomes[0].refusal, Some(Refusal::DocumentModule));
}

#[test]
fn a_select_that_is_labelled_or_run_by_an_if_refuses_as_control_flow() {
    for select in [
        "10  Range(\"A1\").Select",
        "Top: Range(\"A1\").Select",
        "    If n > 1 Then Range(\"A1\").Select",
    ] {
        refused(
            &module(&[select, "    Selection.Copy", "    Range(\"B1\").Select"]),
            "control-flow",
        );
    }
}

#[test]
fn a_procedure_of_the_project_named_in_the_stretch_refuses() {
    for between in [
        "    Tidy",
        "    Call Tidy(1)",
        "    n = helper$(2)",
        "    Module2.Tidy",
        "    Application.Run \"Other\"",
        "    Run \"Other\"",
        "    CallByName target, \"Tidy\", VbMethod",
        "    RaiseEvent Changed",
    ] {
        let source = module(&[
            "    Range(\"A1\").Select",
            "    Selection.Copy",
            between,
            "    Range(\"B1\").Select",
        ]);
        assert_eq!(
            rewrite_with(&source, &facts(&["A", "Tidy", "Helper"], false)),
            (source.clone(), vec![(3, 4, Some("call"))]),
            "{between}"
        );
    }
}

#[test]
fn an_on_error_resume_next_is_read_as_resume_next_unrestored_reads_it() {
    // In force from the statement that sets it, in the stretch too.
    let source = module(&[
        "    Range(\"A1\").Select",
        "    Selection.Copy",
        "    On Error Resume Next",
        "    Range(\"B1\").Select",
    ]);
    refused(&source, "resume-next-in-force");
    // Undone before the select, by GoTo 0 or a handler, it is not in force;
    // GoTo -1 does not undo it.
    for (undo, outcome) in [
        ("    On Error GoTo 0", None),
        ("    On Error GoTo Handler", None),
        ("    On Error GoTo -1", Some("resume-next-in-force")),
    ] {
        let source = module(&[
            "    On Error Resume Next",
            undo,
            "    Range(\"A1\").Select",
            "    Selection.Copy",
            "    Range(\"B1\").Select",
        ]);
        let (_, outcomes) = rewrite(&source);
        assert_eq!(outcomes, [(5, 6, outcome)], "{undo}");
    }
}

#[test]
fn a_project_that_handles_a_selection_or_activation_event_refuses() {
    let source = module(&[
        "    Range(\"A1\").Select",
        "    Selection.Copy",
        "    Range(\"B1\").Select",
    ]);
    assert_eq!(
        rewrite_with(&source, &facts(&["A"], true)),
        (source.clone(), vec![(3, 4, Some("event-handler"))])
    );
}

#[test]
fn a_range_not_seen_to_stay_the_same_cells_refuses() {
    for (select, between) in [
        ("    ActiveCell.Offset(1, 0).Select", "    n = 1"),
        ("    ActiveSheet.Range(\"A1\").Select", "    n = 1"),
        (
            "    Range(ActiveWindow.VisibleRange(1), \"B2\").Select",
            "    n = 1",
        ),
        ("    target.Select", "    n = 1"),
        (
            "    Sheets(\"Data\").Range(\"A1\").Font.Select",
            "    n = 1",
        ),
        ("    Range(\"A1\").End(xlDown).Select", "    n = 1"),
        ("    ws.Shapes(1).Select", "    n = 1"),
        ("    Cells(r, 1).Select", "    r = r + 1"),
        ("    Range(\"A\" & r).Select", "    Let r = 2"),
        ("    Range(\"A1\")(1).Select", "    n = 1"),
        ("    .Range(\"A1\").Select", "    End With"),
        // A write next to the region grows it, so the cells it names would
        // change between the statements it is written in.
        (
            "    Range(\"A1\").CurrentRegion.Select",
            "    Selection.Offset(0, 1).Value = 2",
        ),
        ("    ws.UsedRange.Select", "    n = 1"),
    ] {
        refused(
            &module(&[
                select,
                "    Selection.Copy",
                between,
                "    Range(\"B1\").Select",
            ]),
            "unstable-range",
        );
    }
}

#[test]
fn a_variable_the_stretch_does_not_assign_to_is_stable() {
    let source = module(&[
        "    Cells(r, 1).Select",
        "    Selection.Value = r",
        "    n = r",
        "    Cells(r, 2).Select",
    ]);
    let expected = module(&[
        "    Cells(r, 1).MergeArea.Value = r",
        "    n = r",
        "    Cells(r, 2).Select",
    ]);
    assert_eq!(rewrite(&source), (expected, vec![(3, 4, None)]));
}

#[test]
fn a_stretch_that_reads_active_state_refuses() {
    for between in [
        "    n = Selection.Count",
        "    Set found = Application.Selection",
        "    n = ActiveCell.Value",
        "    ActiveSheet.Paste",
        "    ActiveWindow.SmallScroll Down:=3",
        "    Application.Goto Range(\"C1\")",
        "    [A1] = 1",
        "    n = Evaluate(\"A1\")",
        "    SendKeys \"~\"",
        "    Range(\"C1\").Activate",
    ] {
        refused(
            &module(&[
                "    Range(\"A1\").Select",
                "    Selection.Copy",
                between,
                "    Range(\"B1\").Select",
            ]),
            "active-state-read",
        );
    }
    refused(
        &module(&[
            "    Range(\"A1\").Select",
            "    Selection.Copy",
            "    ActiveCell.Offset(1, 0).Select",
        ]),
        "active-state-read",
    );
}

/// After a select of a single cell, the active cell is that cell, so a
/// statement that begins with `ActiveCell` reads nothing the rewrite leaves
/// elsewhere: it is turned as one on `Selection` is (#108). Before #108 it
/// refused as `active-state-read`.
#[test]
fn a_statement_on_activecell_after_a_select_of_a_single_cell_names_the_cell() {
    let source = module(&[
        "    Range(\"A1\").Select",
        "    Selection.Copy",
        "    ActiveCell.Value = 1",
        "    Range(\"B1\").Select",
    ]);
    let expected = module(&[
        "    Range(\"A1\").MergeArea.Copy",
        "    Range(\"A1\").MergeArea.Cells(1, 1).Value = 1",
        "    Range(\"B1\").Select",
    ]);
    assert_eq!(rewrite(&source), (expected, vec![(3, 4, None)]));
}

#[test]
fn of_several_conditions_that_fail_the_first_in_order_names_the_refusal() {
    // kept-last, control-flow, call, resume-next-in-force, event-handler,
    // active-state-read, unstable-range: the order of the table.
    let everything = facts(&["A", "Tidy"], true);
    let cases = [
        (
            &["    ActiveCell.Select", "    Selection.Copy", "    Tidy"][..],
            "kept-last",
        ),
        (
            &[
                "    ActiveCell.Select",
                "    Selection.Copy",
                "    Tidy",
                "Again:",
                "    Range(\"B1\").Select",
            ],
            "control-flow",
        ),
        (
            &[
                "    On Error Resume Next",
                "    ActiveCell.Select",
                "    Selection.Copy",
                "    Tidy",
                "    Range(\"B1\").Select",
            ],
            "call",
        ),
        (
            &[
                "    On Error Resume Next",
                "    ActiveCell.Select",
                "    Selection.Copy",
                "    Range(\"B1\").Select",
            ],
            "resume-next-in-force",
        ),
        (
            &[
                "    ActiveCell.Select",
                "    Selection.Copy",
                "    Range(\"B1\").Select",
            ],
            "event-handler",
        ),
    ];
    for (lines, refusal) in cases {
        let source = module(lines);
        let (back, outcomes) = rewrite_with(&source, &everything);
        assert_eq!(back, source);
        assert_eq!(outcomes.len(), 1, "{source}");
        assert_eq!(outcomes[0].2, Some(refusal), "{source}");
    }
    let source = module(&[
        "    ActiveCell.Select",
        "    Selection.Copy",
        "    n = ActiveCell.Value",
        "    Range(\"B1\").Select",
    ]);
    refused(&source, "active-state-read");
}

/// Whether a project of a standard module and `source`, a module of the kind
/// `kind`, handles a selection change, and whether a sheet's activation.
fn handles(source: &str, kind: ModuleKind) -> (bool, bool) {
    let project = ProjectFacts::of([
        ("Sub A()\r\nEnd Sub\r\n", ModuleKind::Standard),
        (source, kind),
    ]);
    (
        project.handles_selection_change,
        project.handles_sheet_activation,
    )
}

const SELECTION_CHANGE: (bool, bool) = (true, false);
const SHEET_ACTIVATION: (bool, bool) = (false, true);
const NEITHER: (bool, bool) = (false, false);

/// A source of `declarations`, then a `Private Sub` named `procedure`.
fn declaring(declarations: &str, procedure: &str) -> String {
    format!("{declarations}Private Sub {procedure}()\r\nEnd Sub\r\n")
}

#[test]
fn a_projects_facts_are_its_procedures_names_from_every_module() {
    let project = ProjectFacts::of([
        (
            "Attribute VB_Name = \"Module1\"\r\nSub A()\r\nEnd Sub\r\nPrivate Function Helper$(x)\r\nEnd Function\r\n",
            ModuleKind::Standard,
        ),
        (
            "Public Property Get Total() As Long\r\nEnd Property\r\nDeclare PtrSafe Sub Sleep Lib \"k\" (ByVal n As Long)\r\n",
            ModuleKind::Class,
        ),
    ]);
    assert_eq!(project.procedures, ["A", "Helper", "Total"]);
    assert!(!project.handles_selection_change);
    assert!(!project.handles_sheet_activation);
}

#[test]
fn a_sheets_the_workbooks_or_a_chart_sheets_handler_counts_only_in_a_document_module() {
    for (name, handled) in [
        ("Worksheet_SelectionChange", SELECTION_CHANGE),
        ("Workbook_SheetSelectionChange", SELECTION_CHANGE),
        ("Chart_Select", SELECTION_CHANGE),
        ("Worksheet_Activate", SHEET_ACTIVATION),
        ("Worksheet_Deactivate", SHEET_ACTIVATION),
        ("Workbook_SheetActivate", SHEET_ACTIVATION),
        ("Workbook_SheetDeactivate", SHEET_ACTIVATION),
        ("Chart_Activate", SHEET_ACTIVATION),
        ("Chart_Deactivate", SHEET_ACTIVATION),
        ("Worksheet_Change", NEITHER),
        ("Workbook_Open", NEITHER),
        ("SelectionChange", NEITHER),
        ("Sheet_Activate", NEITHER),
    ] {
        let source = declaring("", name);
        assert_eq!(handles(&source, ModuleKind::Document), handled, "{name}");
        assert_eq!(handles(&source, ModuleKind::Class), NEITHER, "{name}");
        assert_eq!(handles(&source, ModuleKind::Standard), NEITHER, "{name}");
    }
}

#[test]
fn the_workbooks_and_a_forms_own_activation_counts_for_nothing() {
    for name in [
        "Workbook_Activate",
        "Workbook_Deactivate",
        "UserForm_Activate",
        "UserForm_Deactivate",
    ] {
        for kind in [ModuleKind::Document, ModuleKind::Class] {
            assert_eq!(handles(&declaring("", name), kind), NEITHER, "{name}");
        }
    }
}

#[test]
fn an_objects_handler_counts_where_its_module_declares_it_with_events_of_a_type_that_has_the_event()
{
    for (declared, event, handled) in [
        ("Application", "SheetSelectionChange", SELECTION_CHANGE),
        ("Application", "SheetActivate", SHEET_ACTIVATION),
        ("Application", "SheetDeactivate", SHEET_ACTIVATION),
        ("Application", "SelectionChange", NEITHER),
        ("Application", "Activate", NEITHER),
        ("Workbook", "SheetSelectionChange", SELECTION_CHANGE),
        ("Workbook", "SheetActivate", SHEET_ACTIVATION),
        ("Excel.Workbook", "SheetDeactivate", SHEET_ACTIVATION),
        ("Workbook", "Activate", NEITHER),
        ("Workbook", "Deactivate", NEITHER),
        ("Worksheet", "SelectionChange", SELECTION_CHANGE),
        ("Worksheet", "Activate", SHEET_ACTIVATION),
        ("Excel.Worksheet", "Deactivate", SHEET_ACTIVATION),
        ("Worksheet", "SheetActivate", NEITHER),
        ("Worksheet", "SheetSelectionChange", NEITHER),
        ("Worksheet", "Change", NEITHER),
    ] {
        let source = declaring(
            &format!("Private WithEvents Watched As {declared}\r\n"),
            &format!("Watched_{event}"),
        );
        for kind in [ModuleKind::Class, ModuleKind::Document] {
            assert_eq!(handles(&source, kind), handled, "{declared} {event}");
        }
        assert_eq!(
            handles(&source, ModuleKind::Standard),
            NEITHER,
            "{declared} {event}"
        );
    }
}

#[test]
fn an_object_declared_with_events_of_a_type_not_read_counts_for_every_event_it_could_have() {
    for declaration in [
        "Private WithEvents Watched As Chart\r\n",
        "Private WithEvents Watched As Word.Application\r\n",
        "Private WithEvents Watched As Watcher\r\n",
        "Private WithEvents Watched\r\n",
    ] {
        for (event, handled) in [
            ("SheetSelectionChange", SELECTION_CHANGE),
            ("SelectionChange", SELECTION_CHANGE),
            ("SheetActivate", SHEET_ACTIVATION),
            ("SheetDeactivate", SHEET_ACTIVATION),
            ("Activate", SHEET_ACTIVATION),
            ("Deactivate", SHEET_ACTIVATION),
            ("Change", NEITHER),
        ] {
            let source = declaring(declaration, &format!("Watched_{event}"));
            assert_eq!(
                handles(&source, ModuleKind::Class),
                handled,
                "{declaration} {event}"
            );
        }
    }
}

#[test]
fn a_with_events_declaration_is_read_after_dim_private_or_public_and_beside_others() {
    for (declarations, procedure) in [
        ("Dim WithEvents App As Application\r\n", "App_SheetActivate"),
        (
            "Public WithEvents App As Excel.Application\r\n",
            "App_SheetActivate",
        ),
        (
            "Private n As Long, WithEvents App As Application\r\n",
            "App_SheetActivate",
        ),
        (
            "Private WithEvents Book As Workbook, WithEvents App As Application\r\n",
            "App_SheetActivate",
        ),
        (
            "Private WithEvents My_App As Application\r\n",
            "My_App_SheetActivate",
        ),
    ] {
        assert_eq!(
            handles(&declaring(declarations, procedure), ModuleKind::Class),
            SHEET_ACTIVATION,
            "{declarations}"
        );
    }
}

#[test]
fn an_objects_procedure_with_no_with_events_declaration_of_it_counts_for_nothing() {
    for declarations in [
        "",
        "Private App As Application\r\n",
        "Private WithEvents Other As Application\r\n",
    ] {
        for kind in [ModuleKind::Class, ModuleKind::Document] {
            for procedure in ["App_SheetActivate", "App_SheetSelectionChange"] {
                assert_eq!(
                    handles(&declaring(declarations, procedure), kind),
                    NEITHER,
                    "{declarations} {procedure}"
                );
            }
        }
    }
    // A declaration in another module wires nothing here.
    let project = ProjectFacts::of([
        (
            "Private WithEvents App As Application\r\n",
            ModuleKind::Class,
        ),
        (&declaring("", "App_SheetActivate"), ModuleKind::Class),
    ]);
    assert!(!project.handles_sheet_activation);
}

#[test]
fn a_handlers_name_and_its_objects_type_are_matched_without_regard_to_case() {
    assert_eq!(
        handles(
            &declaring("", "worksheet_selectionchange"),
            ModuleKind::Document
        ),
        SELECTION_CHANGE
    );
    assert_eq!(
        handles(
            &declaring("", "WORKBOOK_SHEETACTIVATE"),
            ModuleKind::Document
        ),
        SHEET_ACTIVATION
    );
    assert_eq!(
        handles(&declaring("", "userform_activate"), ModuleKind::Class),
        NEITHER
    );
    assert_eq!(
        handles(
            &declaring(
                "private withevents APP as excel.WORKSHEET\r\n",
                "app_selectionchange"
            ),
            ModuleKind::Class
        ),
        SELECTION_CHANGE
    );
}
