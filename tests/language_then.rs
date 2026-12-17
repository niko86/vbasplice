//! The rules that match one statement followed by another, at the
//! language layer's entry point: a source as a string in, findings out, by
//! rule id and lines.
//!
//! No package is built: the layer is told the host as a value. Every source
//! here is also cut into tokens, which must concatenate back to it.

use vbasplice::language::{self, Host, Rule};

const SELECT: &str = "select-then-selection";
const ACTIVATE: &str = "activate-then-unqualified";
const ON_ACTIVECELL: &str = "select-then-activecell";
const ACTIVECELL_USE: &str = "activecell-use";

/// The findings of every rule in `source`, in Excel, as rule id, first line
/// and last line, once its tokens are seen to concatenate back to it.
fn in_excel(source: &str) -> Vec<(&'static str, usize, usize)> {
    assert_eq!(
        language::tokens(source).concat(),
        source,
        "the tokens must concatenate back to the source"
    );
    let found = language::findings(source, Some(Host::Excel), &Rule::ALL);
    assert_eq!(found.not_run, [], "in Excel every rule is run");
    found
        .findings
        .into_iter()
        .map(|finding| (finding.rule.id(), finding.first_line, finding.last_line))
        .collect()
}

/// `lines` joined by CRLF, as the body of a `Sub` under an `Option Explicit`
/// on line 1: the first of them is line 3, and no rule about the language
/// has anything to say.
fn module(lines: &[&str]) -> String {
    let mut source = String::from("Option Explicit\r\nSub A()\r\n");
    for line in lines {
        source.push_str(line);
        source.push_str("\r\n");
    }
    source.push_str("End Sub\r\n");
    source
}

#[test]
fn a_statement_that_ends_in_select_then_one_on_selection_is_one_finding_over_both() {
    for first in [
        "    Range(\"A1\").Select",
        "    Cells(1, 1).Select",
        "    Columns(\"A:A\").select",
        "    ActiveSheet.Range(\"A1\").Select",
        "    target.Select",
        "    If ok Then target.Select",
    ] {
        for second in [
            "    Selection.Copy",
            "    Selection.Font.Bold = True",
            "    selection.ClearContents",
            "    Selection = 1",
            "    With Selection",
            "    With Selection.Font",
        ] {
            assert_eq!(
                in_excel(&module(&[first, second])),
                [(SELECT, 3, 4)],
                "{first} / {second}"
            );
        }
    }
}

#[test]
fn a_statement_that_selects_or_activates_a_sheet_then_a_bare_range_or_cells_is_one_finding() {
    for first in [
        "    Sheets(\"Data\").Select",
        "    Worksheets(\"Data\").Activate",
        "    Sheets(2).Activate",
        "    sheets(Names(1)).select",
        "    ThisWorkbook.Worksheets(\"Data\").Select",
        "    Workbooks(\"Book1\").Sheets(1).Activate",
        "    ActiveSheet.Select",
        "    book.ActiveSheet.Activate",
        "    Sheet1.Activate",
        "    target.Activate",
        "    If ok Then Sheets(\"Data\").Select",
    ] {
        for second in [
            "    Range(\"A1\").Value = 1",
            "    Cells(1, 1) = 1",
            "    cells (1, 1) = 1",
            "    n = Cells(Rows.Count, 1).End(xlUp).Row",
            "    Set found = Range(\"A1:B2\")",
            "    Range(\"A1\").Copy Destination:=other.Range(\"B1\")",
            "    other.Range(\"B1\").Value = Range(\"A1\").Value",
        ] {
            assert_eq!(
                in_excel(&module(&[first, second])),
                [(ACTIVATE, 3, 4)],
                "{first} / {second}"
            );
        }
    }
}

#[test]
fn comments_rems_and_blank_lines_between_the_two_are_ignored() {
    let between = ["", "    ' a note", "    Rem another", "   "];
    let mut lines = vec!["    Range(\"A1\").Select ' first"];
    lines.extend(between);
    lines.push("    Selection.Copy");
    assert_eq!(in_excel(&module(&lines)), [(SELECT, 3, 8)]);

    let mut lines = vec!["    Sheets(\"Data\").Select: Rem first"];
    lines.extend(between);
    lines.push("    Range(\"A1\").Value = 1");
    assert_eq!(in_excel(&module(&lines)), [(ACTIVATE, 3, 8)]);
}

#[test]
fn two_statements_joined_on_one_line_by_a_colon_are_a_pair() {
    let source = module(&["    Range(\"A1\").Select: Selection.Copy"]);
    assert_eq!(in_excel(&source), [(SELECT, 3, 3)]);

    let source = module(&["    Sheets(\"Data\").Select: Range(\"A1\").Value = 1"]);
    assert_eq!(in_excel(&source), [(ACTIVATE, 3, 3)]);
}

#[test]
fn a_finding_runs_from_the_first_statements_first_line_to_the_seconds_last() {
    let source = module(&[
        "    Range(\"A1\"). _",
        "        Select",
        "",
        "    Selection.Font.Bold = _",
        "        True",
    ]);
    assert_eq!(in_excel(&source), [(SELECT, 3, 7)]);

    let source = module(&[
        "    Sheets( _",
        "        \"Data\").Activate",
        "    Cells(1, 1) = _",
        "        1",
    ]);
    assert_eq!(in_excel(&source), [(ACTIVATE, 3, 6)]);
}

#[test]
fn of_three_statements_in_a_chain_only_the_adjacent_pair_is_a_finding() {
    let source = module(&[
        "    Range(\"A1\").Select",
        "    Selection.Copy",
        "    Selection.Font.Bold = True",
    ]);
    assert_eq!(in_excel(&source), [(SELECT, 3, 4)]);

    let source = module(&[
        "    Sheets(\"Data\").Select",
        "    Range(\"A1\").Value = 1",
        "    Range(\"A2\").Value = 2",
    ]);
    assert_eq!(in_excel(&source), [(ACTIVATE, 3, 4)]);
}

#[test]
fn a_statement_that_is_the_second_of_one_pair_can_be_the_first_of_another() {
    let source = module(&[
        "    Sheets(\"Data\").Select",
        "    Range(\"A1\").Select",
        "    Selection.Copy",
    ]);
    assert_eq!(in_excel(&source), [(ACTIVATE, 3, 4), (SELECT, 4, 5)]);
}

#[test]
fn neither_matches_across_a_line_label() {
    for (first, second) in [
        ("    Range(\"A1\").Select", "    Selection.Copy"),
        ("    Sheets(\"Data\").Select", "    Range(\"A1\").Value = 1"),
    ] {
        // A label on a line of its own, and on the second statement's line.
        assert_eq!(in_excel(&module(&[first, "again:", second])), [], "{first}");
        let labelled = format!("again: {}", second.trim_start());
        assert_eq!(in_excel(&module(&[first, &labelled])), [], "{first}");
        // A line number is a label too.
        let numbered = format!("10 {}", second.trim_start());
        assert_eq!(in_excel(&module(&[first, &numbered])), [], "{first}");
    }
}

#[test]
fn a_line_label_on_the_first_statement_stands_between_nothing() {
    let source = module(&["again: Range(\"A1\").Select", "    Selection.Copy"]);
    assert_eq!(in_excel(&source), [(SELECT, 3, 4)]);

    let source = module(&["10 Sheets(\"Data\").Select", "    Range(\"A1\").Value = 1"]);
    assert_eq!(in_excel(&source), [(ACTIVATE, 3, 4)]);
}

#[test]
fn neither_matches_across_a_loops_opening_or_closing_statement() {
    for edge in [
        "    For i = 1 To 3",
        "    For Each item In items",
        "    Do",
        "    Do While i < 3",
        "    While i < 3",
        "    Next",
        "    Next i",
        "    Loop",
        "    Loop Until i > 3",
        "    Wend",
    ] {
        let source = module(&["    Range(\"A1\").Select", edge, "    Selection.Copy"]);
        assert_eq!(in_excel(&source), [], "{edge}");
        // A read, since a cell written inside a loop is another rule's.
        let source = module(&[
            "    Sheets(\"Data\").Select",
            edge,
            "    n = Range(\"A1\").Value",
        ]);
        assert_eq!(in_excel(&source), [], "{edge}");
    }
}

#[test]
fn a_loops_opening_or_closing_statement_is_not_the_second_of_a_pair() {
    for edge in [
        "    For i = 1 To Cells(1, 1).Value",
        "    For Each cell In Range(\"A1:A9\")",
        "    Do While Cells(i, 1).Value <> \"\"",
        "    Do Until Range(\"A1\").Value = 0",
        "    While Cells(i, 1).Value <> \"\"",
        "    Loop Until Cells(i, 1).Value = \"\"",
        "    Loop While Range(\"A1\").Value > 0",
    ] {
        let source = module(&["    Sheets(\"Data\").Select", edge]);
        assert_eq!(in_excel(&source), [], "{edge}");
    }
}

#[test]
fn two_statements_inside_one_loop_are_a_pair() {
    let source = module(&[
        "    For i = 1 To 3",
        "        Sheets(i).Select",
        "        Range(\"A1\").Select",
        "        Selection.Copy",
        "    Next i",
    ]);
    // Each `.Select` inside the loop is `select-in-loop`'s too.
    assert_eq!(
        in_excel(&source),
        [
            ("select-in-loop", 4, 4),
            (ACTIVATE, 4, 5),
            ("select-in-loop", 5, 5),
            (SELECT, 5, 6)
        ]
    );
}

#[test]
fn neither_matches_across_a_conditional_compilation_line() {
    for directive in [
        "#If Mac Then",
        "#ElseIf Win64 Then",
        "#Else",
        "#End If",
        "    #Const Quiet = 1",
    ] {
        let source = module(&["    Range(\"A1\").Select", directive, "    Selection.Copy"]);
        assert_eq!(in_excel(&source), [], "{directive}");
        let source = module(&[
            "    Sheets(\"Data\").Select",
            directive,
            "    Range(\"A1\").Value = 1",
        ]);
        assert_eq!(in_excel(&source), [], "{directive}");
    }
}

#[test]
fn two_statements_in_one_branch_of_a_conditional_compilation_block_are_a_pair() {
    let source = module(&[
        "#If Mac Then",
        "    Range(\"A1\").Select",
        "    Selection.Copy",
        "#Else",
        "    Sheets(\"Data\").Select",
        "    Range(\"A1\").Value = 1",
        "#End If",
    ]);
    assert_eq!(in_excel(&source), [(SELECT, 4, 5), (ACTIVATE, 7, 8)]);
}

#[test]
fn neither_matches_across_the_end_of_a_procedure() {
    let source = "Option Explicit\r\nSub A()\r\n    Range(\"A1\").Select\r\nEnd Sub\r\n\
                  Sub B()\r\n    Selection.Copy\r\nEnd Sub\r\n";
    assert_eq!(in_excel(source), []);

    let source = "Option Explicit\r\nSub A()\r\n    Sheets(\"Data\").Select\r\nEnd Sub\r\n\
                  Sub B(): Range(\"A1\").Value = 1: End Sub\r\n";
    assert_eq!(in_excel(source), []);

    // A procedure with no `End` ends where the next is declared, and a
    // declaration is no statement of the procedure before it.
    let source = "Option Explicit\r\nSub A()\r\n    Sheets(\"Data\").Select\r\n\
                  Function B(): B = Range(\"A1\").Value: End Function\r\n";
    assert_eq!(in_excel(source), []);
}

#[test]
fn two_statements_outside_any_procedure_are_not_looked_at() {
    let source = "Option Explicit\r\nRange(\"A1\").Select\r\nSelection.Copy\r\n\
                  Sheets(\"Data\").Select\r\nRange(\"A1\").Value = 1\r\n";
    assert_eq!(in_excel(source), []);
}

#[test]
fn a_range_or_cells_qualified_by_an_object_or_by_a_with_is_not_bare() {
    for second in [
        "    Sheets(\"Data\").Range(\"A1\").Value = 1",
        "    target.Cells(1, 1) = 1",
        "    ActiveSheet.Range(\"A1\").Value = 1",
        // Inside a `With`, where the object is not written.
        "    .Range(\"A1\").Value = 1",
        "    .Cells(1, 1) = 1",
        "    n = .Cells(.Rows.Count, 1).End(xlUp).Row",
    ] {
        let source = module(&["    Sheets(\"Data\").Select", second]);
        assert_eq!(in_excel(&source), [], "{second}");
    }
    // The dot on one line and the name on the next.
    let source = module(&[
        "    Sheets(\"Data\").Select",
        "    target. _",
        "        Range(\"A1\").Value = 1",
    ]);
    assert_eq!(in_excel(&source), []);
}

#[test]
fn a_name_that_is_not_a_call_of_range_or_cells_is_not_one() {
    for second in [
        "    Dim found As Range",
        "    Cells.ClearContents",
        "    n = RangeCount(1)",
        "    MyCells(1, 1) = 1",
        "    s = \"Range(\"\"A1\"\")\"",
        "    n = 1 ' Range(\"A1\")",
        "    Rem Cells(1, 1) = 1",
    ] {
        let source = module(&["    Sheets(\"Data\").Select", second]);
        assert_eq!(in_excel(&source), [], "{second}");
    }
}

#[test]
fn a_select_or_activate_that_is_not_seen_to_be_a_sheets_is_not_a_sheet_hop() {
    for first in [
        // A range selected: `select-then-selection`'s, were `Selection` next.
        "    Range(\"A1\").Select",
        "    Sheets(\"Data\").Range(\"A1\").Select",
        "    Worksheets(1).Cells(1, 1).Activate",
        "    Sheets(\"Data\").Shapes(1).Select",
        // A name alone is selected as a range is, and says nothing.
        "    target.Select",
        // A workbook or a window, and names that are never a sheet.
        "    Workbooks(\"Book1\").Activate",
        "    Windows(\"Book1\").Activate",
        "    ThisWorkbook.Activate",
        "    ActiveWorkbook.Activate",
        "    ActiveWindow.Activate",
        "    Selection.Activate",
        "    book.Windows(1).Activate",
        "    target.Parent.Activate",
        // Inside a `With`, where the object is not written.
        "    .Activate",
        // Not the end of the statement.
        "    Sheets(\"Data\").Select False",
        "    Sheets(\"Data\").Activate.Name = \"\"",
        "    n = Sheets(\"Data\").SelectCount",
        "    s = \"Sheets(1).Select\"",
        "    ' Sheets(1).Select",
    ] {
        let source = module(&[first, "    Range(\"B2\").Value = 1"]);
        assert_eq!(in_excel(&source), [], "{first}");
    }
}

#[test]
fn a_statement_that_does_not_end_in_select_is_not_the_first_of_a_pair() {
    for first in [
        "    Range(\"A1\").Select False",
        "    Range(\"A1\").Activate",
        "    Range(\"A1\").SelectAll",
        "    list.Selected(1) = True",
        "    Select Case n",
        "    Call DoSelect",
        "    s = \"Range(\"\"A1\"\").Select\"",
        "    ' Range(\"A1\").Select",
        "    Rem Range(\"A1\").Select",
    ] {
        let source = module(&[first, "    Selection.Copy"]);
        assert_eq!(in_excel(&source), [], "{first}");
    }
}

#[test]
fn a_statement_that_only_reads_selection_or_names_it_within_is_not_one_on_it() {
    for second in [
        "    n = Selection.Rows.Count",
        "    MsgBox Selection.Address",
        "    Set found = Selection",
        "    Application.Selection.Copy",
        "    SelectionCount = 1",
        "    With SelectionRange",
        "    s = \"Selection.Copy\"",
        "    ' Selection.Copy",
    ] {
        let source = module(&["    Range(\"A1\").Select", second]);
        assert_eq!(in_excel(&source), [], "{second}");
    }
}

/// `select-then-selection` names `Selection` only: the pair is
/// `select-then-activecell`'s, and `activecell-use` still reports the second
/// statement.
#[test]
fn a_select_then_a_statement_on_activecell_is_not_select_then_selection() {
    let source = module(&["    Range(\"A1\").Select", "    ActiveCell.Value = 1"]);
    assert_eq!(
        in_excel(&source),
        [(ON_ACTIVECELL, 3, 4), (ACTIVECELL_USE, 4, 4)]
    );
}

#[test]
fn a_statement_that_ends_in_select_then_one_on_activecell_is_one_finding_over_both() {
    for first in [
        "    Range(\"B2\").Select",
        "    Cells(i, 1).Select",
        "    Range(\"A1:B2\").Select",
        "    ActiveSheet.Range(\"A1\").Select",
        "    Range(\"B2\").Offset(1, 0).Select",
        "    target.Select",
        "    If ok Then target.Select",
    ] {
        for second in [
            "    ActiveCell.FormulaR1C1 = \"=R[-1]C*2\"",
            "    ActiveCell.Value = 1",
            "    activecell = 1",
            "    ActiveCell.Font.Bold = True",
            "    ActiveCell.Offset(1, 0).Select",
            "    With ActiveCell",
            "    With ActiveCell.Font",
        ] {
            assert_eq!(
                in_excel(&module(&[first, second])),
                [(ON_ACTIVECELL, 3, 4), (ACTIVECELL_USE, 4, 4)],
                "{first} / {second}"
            );
        }
    }
}

#[test]
fn a_sheets_select_then_a_statement_on_activecell_is_no_pair() {
    for first in [
        "    Sheets(\"Data\").Select",
        "    Worksheets(1).Select",
        "    ActiveSheet.Select",
    ] {
        let source = module(&[first, "    ActiveCell.Value = 1"]);
        assert_eq!(in_excel(&source), [(ACTIVECELL_USE, 4, 4)], "{first}");
    }
}

#[test]
fn a_statement_that_only_reads_activecell_or_is_the_name_alone_is_not_one_on_it() {
    for second in [
        "    x = ActiveCell.Value",
        "    Set here = ActiveCell",
        "    Application.ActiveCell.Value = 1",
        "    Cells(ActiveCell.Row, 1) = 2",
        "    ActiveCell",
    ] {
        let source = module(&["    Range(\"B2\").Select", second]);
        assert_eq!(in_excel(&source), [(ACTIVECELL_USE, 4, 4)], "{second}");
    }
}

#[test]
fn a_select_and_a_statement_on_activecell_apart_are_no_pair() {
    for between in ["Again:", "#If Win64 Then", "    Next", "    Loop"] {
        let source = module(&[
            "    Range(\"B2\").Select",
            between,
            "    ActiveCell.Value = 1",
        ]);
        assert!(
            !in_excel(&source)
                .iter()
                .any(|(rule, ..)| *rule == ON_ACTIVECELL),
            "{between}"
        );
    }
    let source = "Option Explicit\r\nSub A()\r\n    Range(\"B2\").Select\r\nEnd Sub\r\n\
                  Sub B()\r\n    ActiveCell.Value = 1\r\nEnd Sub\r\n";
    assert_eq!(in_excel(source), [(ACTIVECELL_USE, 6, 6)]);
}

#[test]
fn both_are_about_excel_and_are_not_run_in_another_host_or_in_none() {
    let source = module(&[
        "    Sheets(\"Data\").Select",
        "    Range(\"A1\").Select",
        "    Selection.Copy",
    ]);
    let wanted = [Rule::named(SELECT).unwrap(), Rule::named(ACTIVATE).unwrap()];
    for rule in wanted {
        assert_eq!(rule.host(), Some(Host::Excel));
    }
    for host in [None, Some(Host::Word), Some(Host::PowerPoint)] {
        let found = language::findings(&source, host, &wanted);
        assert_eq!(found.findings, [], "{host:?}");
        assert_eq!(found.not_run, wanted, "{host:?}");
    }
}

#[test]
fn each_is_run_alone_where_it_alone_is_wanted() {
    let source = module(&[
        "    Sheets(\"Data\").Select",
        "    Range(\"A1\").Select",
        "    Selection.Copy",
    ]);
    let lines = |id: &str| -> Vec<(usize, usize)> {
        language::findings(&source, Some(Host::Excel), &[Rule::named(id).unwrap()])
            .findings
            .into_iter()
            .map(|finding| (finding.first_line, finding.last_line))
            .collect()
    };
    assert_eq!(lines(SELECT), [(4, 5)]);
    assert_eq!(lines(ACTIVATE), [(3, 4)]);
}

/// The block reader takes `If c Then For …` to open a loop, so it is a
/// loop's edge here too.
#[test]
fn a_single_line_if_that_opens_or_closes_a_loop_is_a_loops_edge() {
    for edge in [
        "    If ok Then For i = 1 To Cells(1, 1).Value",
        "    If ok Then Do While Cells(i, 1).Value <> \"\"",
        "    If ok Then n = 1 Else For Each cell In Range(\"A1:A9\")",
    ] {
        let source = module(&["    Sheets(\"Data\").Select", edge]);
        assert_eq!(in_excel(&source), [], "{edge}");
    }
    for edge in ["    If done Then Next", "    If ok Then Do"] {
        let source = module(&["    Range(\"A1\").Select", edge, "    Selection.Copy"]);
        assert_eq!(in_excel(&source), [], "{edge}");
    }
    // One that runs no loop's edge is a statement like another.
    let source = module(&[
        "    Sheets(\"Data\").Select",
        "    If ok Then Range(\"A1\").Value = 1",
    ]);
    assert_eq!(in_excel(&source), [(ACTIVATE, 3, 4)]);
}

#[test]
fn a_select_inside_a_loop_then_a_statement_on_selection_is_a_finding_of_both_rules() {
    let source = module(&[
        "    For i = 1 To 3",
        "        target.Select",
        "        Selection.Copy",
        "    Next i",
    ]);
    assert_eq!(
        in_excel(&source),
        [("select-in-loop", 4, 4), (SELECT, 4, 5)]
    );
}

#[test]
fn select_then_activecell_is_about_excel_and_is_run_alone_where_it_alone_is_wanted() {
    let source = module(&[
        "    Range(\"A1\").Select",
        "    Selection.Copy",
        "    Range(\"B2\").Select",
        "    ActiveCell.Value = 1",
    ]);
    let wanted = [Rule::named(ON_ACTIVECELL).unwrap()];
    assert_eq!(wanted[0].host(), Some(Host::Excel));
    for host in [None, Some(Host::Word), Some(Host::PowerPoint)] {
        let found = language::findings(&source, host, &wanted);
        assert_eq!(found.findings, [], "{host:?}");
        assert_eq!(found.not_run, wanted, "{host:?}");
    }
    let found = language::findings(&source, Some(Host::Excel), &wanted);
    let lines: Vec<(usize, usize)> = found
        .findings
        .iter()
        .map(|finding| (finding.first_line, finding.last_line))
        .collect();
    assert_eq!(lines, [(5, 6)]);
}
