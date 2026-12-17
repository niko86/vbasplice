//! The rewrite of `activate-then-unqualified` at the language layer's
//! rewrite entry point: a source as a string, whether it is a document
//! module's, and the project's two facts in; the rewritten source and each
//! finding's outcome out.
//!
//! Every expected source is written out whole, by hand, so each test also
//! holds that the bytes outside the rewritten statements are unchanged. Every
//! source given is also cut into tokens, which must concatenate back to it,
//! and the findings rewritten or refused must be the very findings `lint`
//! gives.

use vbasplice::language::{self, Host, ModuleKind, ProjectFacts, Refusal, Rule};

const ATU: Rule = Rule::ActivateThenUnqualified;
const STS: Rule = Rule::SelectThenSelection;

/// A rewritten source, and each finding as its rule, its first line, its
/// last line and its refusal id, or `None` where it was rewritten.
type Back = (
    String,
    Vec<(&'static str, usize, usize, Option<&'static str>)>,
);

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

/// A project that declares `procedures`, and handles both a selection
/// change and a sheet's activation where `handles` holds, or neither.
fn facts(procedures: &[&str], handles: bool) -> ProjectFacts {
    ProjectFacts {
        procedures: procedures.iter().map(|name| (*name).to_owned()).collect(),
        handles_selection_change: handles,
        handles_sheet_activation: handles,
    }
}

/// What the rewrite gives back for `source`, a module of the kind `kind`, in
/// Excel, with `rules` wanted and the project's facts `facts`.
///
/// The findings must be `lint`'s for those rules, in its order, and no rule
/// may be named as not run.
fn rewrite_as(source: &str, kind: ModuleKind, rules: &[Rule], facts: &ProjectFacts) -> Back {
    assert_eq!(language::tokens(source).concat(), source);
    let rewritten = language::rewrite(source, kind, Some(Host::Excel), rules, facts);
    assert_eq!(rewritten.not_run, []);
    let linted = language::findings(source, Some(Host::Excel), rules).findings;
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
                outcome.finding.rule.id(),
                outcome.finding.first_line,
                outcome.finding.last_line,
                outcome.refusal.map(Refusal::id),
            )
        })
        .collect();
    (rewritten.source, outcomes)
}

/// [`rewrite_as`] for `activate-then-unqualified` alone, in a module that is
/// no document module, in a project that declares only `A` and handles no
/// event.
fn rewrite(source: &str) -> Back {
    rewrite_as(source, ModuleKind::Standard, &[ATU], &facts(&["A"], false))
}

/// One finding of `activate-then-unqualified` on `first` to `last`, and its
/// refusal.
fn atu(
    first: usize,
    last: usize,
    refusal: Option<&'static str>,
) -> (&'static str, usize, usize, Option<&'static str>) {
    (ATU.id(), first, last, refusal)
}

/// That `source` comes back byte for byte, with one finding on lines 3 to 4
/// refused as `refusal`.
#[track_caller]
fn refused(source: &str, refusal: &'static str) {
    assert_eq!(
        rewrite(source),
        (source.to_owned(), vec![atu(3, 4, Some(refusal))]),
        "{source}"
    );
}

/// The activation of `Data`, `lines` after it, and `Other`'s activation,
/// which replaces it.
fn replaced(lines: &[&str]) -> String {
    let mut all = vec![
        "    Sheets(\"Data\").Activate",
        "    Range(\"A1\").Value = 1",
    ];
    all.extend(lines);
    all.push("    Sheets(\"Other\").Activate");
    module(&all)
}

#[test]
fn each_of_the_five_bare_forms_is_prefixed_with_the_sheet_and_the_activation_is_deleted() {
    let source = module(&[
        "    Sheets(\"Data\").Activate",
        "    Range(\"A1\").Value = 1",
        "    Cells(2, 1).Value = 2",
        "    Cells.Replace What:=\"x\", Replacement:=\"y\"",
        "    Rows(3).ClearContents",
        "    Columns(\"B:B\").ClearContents",
        "    Sheets(\"Other\").Activate",
    ]);
    let expected = module(&[
        "    Sheets(\"Data\").Range(\"A1\").Value = 1",
        "    Sheets(\"Data\").Cells(2, 1).Value = 2",
        "    Sheets(\"Data\").Cells.Replace What:=\"x\", Replacement:=\"y\"",
        "    Sheets(\"Data\").Rows(3).ClearContents",
        "    Sheets(\"Data\").Columns(\"B:B\").ClearContents",
        "    Sheets(\"Other\").Activate",
    ]);
    assert_eq!(rewrite(&source), (expected, vec![atu(3, 4, None)]));
}

#[test]
fn every_bare_reference_in_a_statement_is_prefixed_as_it_is_written() {
    let source = replaced(&[
        "    range(Cells(1, 1), CELLS(2, 2)).Copy Destination:=Range(\"D1\")",
        "    With Range(\"E1\")",
        "        .Value = Cells(1, 1).Value",
        "    End With",
    ]);
    let expected = module(&[
        "    Sheets(\"Data\").Range(\"A1\").Value = 1",
        "    Sheets(\"Data\").range(Sheets(\"Data\").Cells(1, 1), Sheets(\"Data\").CELLS(2, \
         2)).Copy Destination:=Sheets(\"Data\").Range(\"D1\")",
        "    With Sheets(\"Data\").Range(\"E1\")",
        "        .Value = Sheets(\"Data\").Cells(1, 1).Value",
        "    End With",
        "    Sheets(\"Other\").Activate",
    ]);
    assert_eq!(rewrite(&source), (expected, vec![atu(3, 4, None)]));
}

#[test]
fn every_sheet_the_rewrite_takes_is_prefixed_as_it_is_written() {
    for (activation, sheet) in [
        ("Sheets(\"Data\").Select", "Sheets(\"Data\")"),
        ("Worksheets(\"Data\").Activate", "Worksheets(\"Data\")"),
        ("worksheets(\"Data\").activate", "worksheets(\"Data\")"),
        ("Sheets(2).Activate", "Sheets(2)"),
        (
            "ThisWorkbook.Sheets(\"Data\").Activate",
            "ThisWorkbook.Sheets(\"Data\")",
        ),
        (
            "Workbooks(\"Book1.xlsm\").Worksheets(\"Data\").Select",
            "Workbooks(\"Book1.xlsm\").Worksheets(\"Data\")",
        ),
    ] {
        let source = module(&[
            &format!("    {activation}"),
            "    Cells(1, 1).Value = 1",
            "    Sheets(\"Other\").Select",
        ]);
        let expected = module(&[
            &format!("    {sheet}.Cells(1, 1).Value = 1"),
            "    Sheets(\"Other\").Select",
        ]);
        assert_eq!(
            rewrite(&source),
            (expected, vec![atu(3, 4, None)]),
            "{activation}"
        );
    }
}

#[test]
fn a_reference_already_qualified_or_a_with_blocks_member_is_left_alone() {
    let source = replaced(&[
        "    Range(\"B1\").Value = Sheets(\"Other\").Range(\"B1\").Value",
        "    ws.Cells(1, 1).Value = Application.WorksheetFunction.Sum(ws.Rows(1))",
        "    With Sheets(\"Other\")",
        "        .Range(\"C1\").Value = .Cells(1, 1).Value",
        "        .Cells.ClearComments",
        "        .Rows(2).ClearContents",
        "    End With",
        "    Dim r As Range",
    ]);
    let expected = module(&[
        "    Sheets(\"Data\").Range(\"A1\").Value = 1",
        "    Sheets(\"Data\").Range(\"B1\").Value = Sheets(\"Other\").Range(\"B1\").Value",
        "    ws.Cells(1, 1).Value = Application.WorksheetFunction.Sum(ws.Rows(1))",
        "    With Sheets(\"Other\")",
        "        .Range(\"C1\").Value = .Cells(1, 1).Value",
        "        .Cells.ClearComments",
        "        .Rows(2).ClearContents",
        "    End With",
        "    Dim r As Range",
        "    Sheets(\"Other\").Activate",
    ]);
    assert_eq!(rewrite(&source), (expected, vec![atu(3, 4, None)]));
}

#[test]
fn a_chain_of_activations_is_rewritten_but_for_the_last_which_is_kept() {
    let source = module(&[
        "    Sheets(\"Data\").Select",
        "    Range(\"A1\").Value = 1",
        "    Sheets(\"Other\").Select",
        "    Range(\"B1\").Value = 2",
        "    Sheets(\"Data\").Select",
        "    Range(\"C1\").Value = 3",
    ]);
    let expected = module(&[
        "    Sheets(\"Data\").Range(\"A1\").Value = 1",
        "    Sheets(\"Other\").Range(\"B1\").Value = 2",
        "    Sheets(\"Data\").Select",
        "    Range(\"C1\").Value = 3",
    ]);
    assert_eq!(
        rewrite(&source),
        (
            expected,
            vec![
                atu(3, 4, None),
                atu(5, 6, None),
                atu(7, 8, Some("kept-last"))
            ]
        )
    );
}

#[test]
fn a_bare_reference_in_the_replacing_activation_is_prefixed_too() {
    let source = module(&[
        "    Sheets(\"Data\").Activate",
        "    Range(\"A1\").Value = 1",
        "    Sheets(Cells(1, 2).Value).Activate",
    ]);
    let expected = module(&[
        "    Sheets(\"Data\").Range(\"A1\").Value = 1",
        "    Sheets(Sheets(\"Data\").Cells(1, 2).Value).Activate",
    ]);
    assert_eq!(rewrite(&source), (expected, vec![atu(3, 4, None)]));
}

#[test]
fn a_with_blocks_sheet_is_prefixed_where_no_with_opens_or_closes_in_the_stretch() {
    let source = module(&[
        "    With ThisWorkbook",
        "        .Sheets(\"Data\").Activate",
        "        Range(\"A1\").Value = 1",
        "        .Sheets(\"Other\").Activate",
        "    End With",
    ]);
    let expected = module(&[
        "    With ThisWorkbook",
        "        .Sheets(\"Data\").Range(\"A1\").Value = 1",
        "        .Sheets(\"Other\").Activate",
        "    End With",
    ]);
    assert_eq!(rewrite(&source), (expected, vec![atu(4, 5, None)]));
}

#[test]
fn an_activation_with_a_comment_after_it_leaves_the_comment_at_its_indentation() {
    let source = module(&[
        "        Sheets(\"Data\").Activate   ' to Data",
        "    Range(\"A1\").Value = 1",
        "    Sheets(\"Other\").Activate",
    ]);
    let expected = module(&[
        "        ' to Data",
        "    Sheets(\"Data\").Range(\"A1\").Value = 1",
        "    Sheets(\"Other\").Activate",
    ]);
    assert_eq!(rewrite(&source), (expected, vec![atu(3, 4, None)]));
}

#[test]
fn an_activation_joined_by_a_colon_goes_with_one_separator() {
    let source = module(&[
        "    Sheets(\"Data\").Activate: Range(\"A1\").Value = 1",
        "    n = 1: Sheets(\"Other\").Activate",
        "    Cells(1, 1).Value = n: Sheets(\"Data\").Activate ' last",
    ]);
    let expected = module(&[
        "    Sheets(\"Data\").Range(\"A1\").Value = 1",
        "    n = 1",
        "    Sheets(\"Other\").Cells(1, 1).Value = n: Sheets(\"Data\").Activate ' last",
    ]);
    assert_eq!(
        rewrite(&source),
        (expected, vec![atu(3, 3, None), atu(4, 5, None)])
    );
}

#[test]
fn a_continued_activation_goes_with_all_its_lines_and_a_sheet_over_lines_is_copied_as_written() {
    let source = module(&[
        "    Sheets(\"Data\") _",
        "        .Activate",
        "    Range(\"A1\").Value = 1",
        "    Sheets( _",
        "        \"Other\").Activate",
        "    Range(\"B1\").Value = 2",
        "    Sheets(\"Data\").Activate",
    ]);
    let expected = module(&[
        "    Sheets(\"Data\").Range(\"A1\").Value = 1",
        "    Sheets( _",
        "        \"Other\").Range(\"B1\").Value = 2",
        "    Sheets(\"Data\").Activate",
    ]);
    assert_eq!(
        rewrite(&source),
        (expected, vec![atu(3, 5, None), atu(6, 8, None)])
    );
}

#[test]
fn a_cells_reference_continued_over_lines_takes_the_prefix_before_cells_and_keeps_its_break() {
    let source = replaced(&["    Cells _", "        .ClearContents"]);
    let expected = module(&[
        "    Sheets(\"Data\").Range(\"A1\").Value = 1",
        "    Sheets(\"Data\").Cells _",
        "        .ClearContents",
        "    Sheets(\"Other\").Activate",
    ]);
    assert_eq!(rewrite(&source), (expected, vec![atu(3, 4, None)]));
}

#[test]
fn a_source_with_no_finding_of_the_rule_comes_back_byte_for_byte() {
    for source in [
        "",
        "Sub A()\r\n    Sheets(\"Data\").Activate\r\n    n = 1\r\n    Range(\"A1\").Value = n\r\nEnd Sub\r\n",
        "Sub A()\r\n    Range(\"A1\").Value = 1\r\nEnd Sub",
    ] {
        assert_eq!(rewrite(source), (source.to_owned(), vec![]), "{source}");
    }
}

#[test]
fn outside_excel_the_rule_is_not_run_and_the_source_comes_back_byte_for_byte() {
    let source = replaced(&[]);
    for host in [Some(Host::Word), Some(Host::PowerPoint), None] {
        let rewritten = language::rewrite(
            &source,
            ModuleKind::Standard,
            host,
            &[ATU],
            &facts(&[], false),
        );
        assert_eq!(rewritten.source, source);
        assert_eq!(rewritten.outcomes, []);
        assert_eq!(rewritten.not_run, [ATU]);
    }
}

#[test]
fn the_last_activation_of_its_procedure_is_kept() {
    refused(
        &module(&[
            "    Sheets(\"Data\").Activate",
            "    Range(\"A1\").Value = 1",
        ]),
        "kept-last",
    );
    // An activation in the next procedure replaces nothing in this one, and a
    // range's select or a workbook's activation is no sheet's.
    let source = module(&[
        "    Sheets(\"Data\").Activate",
        "    Range(\"A1\").Value = 1",
        "    ThisWorkbook.Activate",
        "    Range(\"B1\").Select",
        "End Sub",
        "Sub B()",
        "    Sheets(\"Other\").Activate",
    ]);
    assert_eq!(
        rewrite_as(&source, ModuleKind::Standard, &[ATU], &facts(&[], false)),
        (source.clone(), vec![atu(3, 4, Some("kept-last"))])
    );
}

#[test]
fn control_that_does_not_run_straight_to_the_next_activation_refuses() {
    for between in [
        &["    For i = 1 To 2", "    Next"][..],
        &["Again:"],
        &["    GoTo Done"],
        &["    Exit Sub"],
        &["    DoEvents"],
        &["    If n > 1 Then n = 1"],
        &["    If n > 1 Then", "        n = 1", "    End If"],
        &["    Select Case n", "        Case 1", "    End Select"],
        &["#If Mac Then", "    n = 1", "#End If"],
    ] {
        refused(&replaced(between), "control-flow");
    }
    refused(
        &module(&[
            "    Sheets(\"Data\").Activate",
            "    Range(\"A1\").Value = 1",
            "    If n > 1 Then Sheets(\"Other\").Activate",
        ]),
        "control-flow",
    );
    for activation in [
        "10  Sheets(\"Data\").Activate",
        "Top: Sheets(\"Data\").Activate",
        "    If n > 1 Then Sheets(\"Data\").Activate",
    ] {
        let source = module(&[
            activation,
            "    Range(\"A1\").Value = 1",
            "    Sheets(\"Other\").Activate",
        ]);
        refused(&source, "control-flow");
    }
}

#[test]
fn a_procedure_of_the_project_named_in_the_stretch_refuses() {
    for between in [
        "    Tidy",
        "    Call Tidy(1)",
        "    Application.Run \"Other\"",
        "    CallByName target, \"Tidy\", VbMethod",
        "    RaiseEvent Changed",
    ] {
        let source = replaced(&[between]);
        assert_eq!(
            rewrite_as(
                &source,
                ModuleKind::Standard,
                &[ATU],
                &facts(&["A", "Tidy"], false)
            ),
            (source.clone(), vec![atu(3, 4, Some("call"))]),
            "{between}"
        );
    }
}

#[test]
fn an_on_error_resume_next_in_force_refuses() {
    refused(
        &replaced(&["    On Error Resume Next"]),
        "resume-next-in-force",
    );
    let source = module(&[
        "    On Error Resume Next",
        "    On Error GoTo 0",
        "    Sheets(\"Data\").Activate",
        "    Range(\"A1\").Value = 1",
        "    Sheets(\"Other\").Activate",
    ]);
    assert_eq!(rewrite(&source).1, [atu(5, 6, None)]);
}

#[test]
fn a_project_that_handles_a_selection_or_activation_event_refuses() {
    let source = replaced(&[]);
    assert_eq!(
        rewrite_as(&source, ModuleKind::Standard, &[ATU], &facts(&["A"], true)),
        (source.clone(), vec![atu(3, 4, Some("event-handler"))])
    );
}

#[test]
fn each_rule_is_refused_only_by_a_handler_of_the_event_its_rewrite_could_stop() {
    // A sheet activated on line 3 and replaced on line 5, which nothing
    // replaces; a range selected on line 6 and replaced on line 8.
    let source = module(&[
        "    Sheets(\"Data\").Activate",
        "    Range(\"A1\").Value = 1",
        "    Sheets(\"Other\").Select",
        "    Range(\"B1\").Select",
        "    Selection.Value = 2",
        "    Range(\"C1\").Select",
    ]);
    let handles = |selection_change, sheet_activation| ProjectFacts {
        procedures: vec!["A".to_owned()],
        handles_selection_change: selection_change,
        handles_sheet_activation: sheet_activation,
    };
    let sts = |refusal| (STS.id(), 6, 7, refusal);
    let cases = [
        (
            handles(false, false),
            "Option Explicit\r\nSub A()\r\n    Sheets(\"Data\").Range(\"A1\").Value = 1\r\n    \
             Sheets(\"Other\").Select\r\n    Range(\"B1\").MergeArea.Value = 2\r\n    \
             Range(\"C1\").Select\r\nEnd Sub\r\n",
            [None, None],
        ),
        (
            handles(true, false),
            "Option Explicit\r\nSub A()\r\n    Sheets(\"Data\").Range(\"A1\").Value = 1\r\n    \
             Sheets(\"Other\").Select\r\n    Range(\"B1\").Select\r\n    \
             Selection.Value = 2\r\n    Range(\"C1\").Select\r\nEnd Sub\r\n",
            [None, Some("event-handler")],
        ),
        (
            handles(false, true),
            "Option Explicit\r\nSub A()\r\n    Sheets(\"Data\").Activate\r\n    \
             Range(\"A1\").Value = 1\r\n    Sheets(\"Other\").Select\r\n    \
             Range(\"B1\").MergeArea.Value = 2\r\n    Range(\"C1\").Select\r\nEnd Sub\r\n",
            [Some("event-handler"), None],
        ),
        (
            handles(true, true),
            "Option Explicit\r\nSub A()\r\n    Sheets(\"Data\").Activate\r\n    \
             Range(\"A1\").Value = 1\r\n    Sheets(\"Other\").Select\r\n    \
             Range(\"B1\").Select\r\n    Selection.Value = 2\r\n    \
             Range(\"C1\").Select\r\nEnd Sub\r\n",
            [Some("event-handler"), Some("event-handler")],
        ),
    ];
    for (facts, expected, [activation, select]) in cases {
        assert_eq!(
            rewrite_as(&source, ModuleKind::Standard, &[ATU, STS], &facts),
            (
                expected.to_owned(),
                vec![
                    atu(3, 4, activation),
                    atu(5, 6, Some("kept-last")),
                    sts(select)
                ]
            ),
            "{facts:?}"
        );
    }
}

#[test]
fn a_stretch_that_reads_active_state_refuses() {
    for between in [
        // The list ADR-0006 and the spec give.
        "    ActiveSheet.Range(\"A1\").Value = 1",
        "    ActiveCell.Value = 1",
        "    n = Selection.Count",
        "    ActiveWindow.SmallScroll Down:=3",
        "    [A1] = 1",
        "    n = Evaluate(\"A1\")",
        "    Application.Goto Sheets(\"Other\").Range(\"A1\")",
        "    Shapes(1).Delete",
        "    Names.Add Name:=\"x\", RefersTo:=\"=A1\"",
        "    ChartObjects(1).Delete",
        "    Workbooks.Open \"Book2.xlsx\"",
        "    Set book = Workbooks.Add",
        "    Workbooks(\"Book2.xlsx\").Activate",
        "    ThisWorkbook.Activate",
        // A range's select or activation would land on a sheet not active.
        "    Range(\"B1\").Select",
        "    Cells(2, 2).Activate",
        "    target.Select",
        // A sheet added, copied, moved, deleted or renamed may be active
        // after it, or no longer be the sheet the literal names.
        "    Sheets.Add",
        "    Set ws = Worksheets.Add(After:=Sheets(1))",
        "    Sheets(\"Other\").Copy After:=Sheets(1)",
        "    Worksheets(\"Other\").Move Before:=Sheets(1)",
        "    Sheets(\"Other\").Delete",
        "    Sheets(\"Data\").Name = \"Old\"",
        // The active sheet read by no name the rewrite prefixes.
        "    n = Cells(Rows.Count, 1).End(xlUp).Row",
        "    n = Columns.Count",
        "    Set r = Cells",
        "    Application.Range(\"A1\").Value = 1",
        "    SendKeys \"~\"",
    ] {
        refused(&replaced(&[between]), "active-state-read");
    }
    for replacing in [
        "    ActiveSheet.Select",
        "    Workbooks(\"Book2.xlsx\").Sheets(\"Other\").Activate",
    ] {
        refused(
            &module(&[
                "    Sheets(\"Data\").Activate",
                "    Range(\"A1\").Value = 1",
                replacing,
            ]),
            "active-state-read",
        );
    }
}

#[test]
fn a_sheet_not_given_by_sheets_or_worksheets_with_one_literal_refuses() {
    for activation in [
        "    ws.Activate",
        "    Sheet2.Activate",
        "    ActiveSheet.Activate",
        "    ActiveSheet.Select",
        "    Sheets(n).Activate",
        "    Sheets(\"Da\" & \"ta\").Activate",
        "    Sheets(-1).Activate",
        "    Sheets(Array(\"Data\", \"Other\")).Select",
        "    Sheets(Cells(1, 1).Value).Activate",
        "    ActiveWorkbook.Sheets(1).Activate",
    ] {
        let source = module(&[
            activation,
            "    Range(\"A1\").Value = 1",
            "    Sheets(\"Other\").Activate",
        ]);
        let expected = match activation {
            // `ActiveWorkbook` is no active state the stretch reads: the
            // sheet is its workbook's, and no workbook is activated.
            "    ActiveWorkbook.Sheets(1).Activate" => module(&[
                "    ActiveWorkbook.Sheets(1).Range(\"A1\").Value = 1",
                "    Sheets(\"Other\").Activate",
            ]),
            _ => source.clone(),
        };
        let refusal = (expected == source).then_some("unsupported-sheet");
        assert_eq!(
            rewrite(&source),
            (expected, vec![atu(3, 4, refusal)]),
            "{activation}"
        );
    }
    // A variable the sheet is reached through, assigned in the stretch.
    refused(
        &module(&[
            "    book.Sheets(\"Data\").Activate",
            "    Range(\"A1\").Value = 1",
            "    Set book = Workbooks(2)",
            "    Sheets(\"Other\").Activate",
        ]),
        "unsupported-sheet",
    );
    // A With block's sheet, where the With closes in the stretch.
    let source = module(&[
        "    With ThisWorkbook",
        "        .Sheets(\"Data\").Activate",
        "        Range(\"A1\").Value = 1",
        "    End With",
        "    Sheets(\"Other\").Activate",
    ]);
    assert_eq!(
        rewrite(&source),
        (source.clone(), vec![atu(4, 5, Some("unsupported-sheet"))])
    );
}

#[test]
fn every_finding_in_a_document_module_refuses_of_either_rule() {
    let source = module(&[
        "    Sheets(\"Data\").Activate",
        "    Range(\"A1\").Value = 1",
        "    Sheets(\"Other\").Activate",
        "    Range(\"B1\").Select",
        "    Selection.Value = 2",
        "    Range(\"C1\").Select",
    ]);
    assert_eq!(
        rewrite_as(
            &source,
            ModuleKind::Document,
            &[ATU, STS],
            &facts(&["A"], false)
        ),
        (
            source.clone(),
            vec![
                atu(3, 4, Some("document-module")),
                atu(5, 6, Some("kept-last")),
                (STS.id(), 6, 7, Some("document-module")),
            ]
        )
    );
}

#[test]
fn of_several_conditions_that_fail_the_first_in_order_names_the_refusal() {
    let cases = [
        (
            &["    ws.Activate", "    Range(\"A1\").Value = 1"][..],
            ModuleKind::Document,
            "kept-last",
        ),
        (
            &[
                "    ws.Activate",
                "    Range(\"A1\").Value = ActiveCell.Value",
                "    Sheets(\"Other\").Activate",
            ],
            ModuleKind::Document,
            "active-state-read",
        ),
        (
            &[
                "    ws.Activate",
                "    Range(\"A1\").Value = 1",
                "    Sheets(\"Other\").Activate",
            ],
            ModuleKind::Document,
            "unsupported-sheet",
        ),
    ];
    for (lines, kind, refusal) in cases {
        let source = module(lines);
        assert_eq!(
            rewrite_as(&source, kind, &[ATU], &facts(&["A"], false)),
            (source.clone(), vec![atu(3, 4, Some(refusal))]),
            "{source}"
        );
    }
}

#[test]
fn both_rules_asked_for_rewrite_their_own_findings_in_one_source_and_their_edits_never_meet() {
    let source = module(&[
        "    Sheets(\"Data\").Activate",
        "    Range(\"A1\").Value = 1",
        "    Sheets(\"Other\").Activate: Range(\"B1\").Select",
        "    Selection.Value = 2",
        "    Range(\"C1\").Select",
        "    Selection.Copy",
        "    Sheets(\"Data\").Select",
        "    Cells(1, 1).Value = 3",
        "    Sheets(\"Other\").Select",
    ]);
    let expected = module(&[
        "    Sheets(\"Data\").Range(\"A1\").Value = 1",
        "    Sheets(\"Other\").Activate",
        "    Range(\"B1\").MergeArea.Value = 2",
        "    Range(\"C1\").Select",
        "    Selection.Copy",
        "    Sheets(\"Data\").Cells(1, 1).Value = 3",
        "    Sheets(\"Other\").Select",
    ]);
    // The activation of `Other` on line 5 is replaced on line 9, but a range
    // is selected between; the select of `C1` is replaced by none.
    assert_eq!(
        rewrite_as(
            &source,
            ModuleKind::Standard,
            &[STS, ATU],
            &facts(&["A"], false)
        ),
        (
            expected,
            vec![
                atu(3, 4, None),
                atu(5, 5, Some("active-state-read")),
                (STS.id(), 5, 6, None),
                (STS.id(), 7, 8, Some("kept-last")),
                atu(9, 10, None),
            ]
        )
    );
}
