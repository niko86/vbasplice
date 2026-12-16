//! The four rules that ask whether a statement is inside a loop, at the
//! language layer's entry point: a source as a string in, findings out, by
//! rule id and lines.
//!
//! How loops are read is asserted nowhere: only which statements a caller is
//! told are inside one. Every source here is also cut into tokens, which
//! must concatenate back to it.

use vbasplice::language::{self, Host, Rule};

const SELECT: &str = "select-in-loop";
const WRITE: &str = "cell-write-in-loop";
const LOOKUP: &str = "sheet-lookup-in-loop";
const DELETE: &str = "delete-rows-in-loop";

/// One statement that each rule matches inside a loop, and no other rule
/// does.
const EACH: [(&str, &str); 4] = [
    (SELECT, "        Cells(i, 1).Select"),
    (WRITE, "        Cells(i, 1).Value = i"),
    (LOOKUP, "        Set ws = Worksheets(\"Data\")"),
    (DELETE, "        Rows(i).Delete"),
];

/// The four loop forms, each by its opening and its closing statement.
const LOOPS: [(&str, &str); 4] = [
    ("    For i = 1 To 9", "    Next i"),
    ("    For Each c In area", "    Next c"),
    ("    Do While i < 9", "    Loop"),
    ("    While i < 9", "    Wend"),
];

/// The findings of every rule in `source`, in Excel, as rule id, first line
/// and last line, once its tokens are seen to concatenate back to it.
fn findings(source: &str) -> Vec<(&'static str, usize, usize)> {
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

/// `line` as the one statement of a `For` loop: it is line 4.
fn in_a_loop(line: &str) -> String {
    module(&["    For i = 1 To 9", line, "    Next i"])
}

#[test]
fn each_rule_matches_its_statement_inside_each_of_the_four_loop_forms() {
    for (rule, statement) in EACH {
        for (opening, closing) in LOOPS {
            let source = module(&[opening, statement, closing]);
            assert_eq!(findings(&source), [(rule, 4, 4)], "{rule} in {opening}");
        }
    }
}

#[test]
fn the_same_statement_outside_any_loop_is_no_finding() {
    for (rule, statement) in EACH {
        assert_eq!(findings(&module(&[statement])), [], "{rule}");
        for (opening, closing) in LOOPS {
            // Before the loop opens and after it closes.
            let source = module(&[statement, opening, "        n = n + 1", closing, statement]);
            assert_eq!(findings(&source), [], "{rule} around {opening}");
        }
    }
}

#[test]
fn a_do_loop_is_a_loop_wherever_its_condition_is_and_with_none() {
    for (opening, closing) in [
        ("    Do", "    Loop"),
        ("    Do", "    Loop While i < 9"),
        ("    Do", "    Loop Until i = 9"),
        ("    Do Until i = 9", "    Loop"),
        ("    do while i < 9", "    loop"),
    ] {
        let source = module(&[
            opening,
            "        Rows(i).Delete",
            closing,
            "    Rows(1).Delete",
        ]);
        assert_eq!(findings(&source), [(DELETE, 4, 4)], "{opening} … {closing}");
    }
}

#[test]
fn a_statement_in_a_nested_loop_is_one_finding_and_not_one_per_loop() {
    let source = module(&[
        "    For i = 1 To 9",
        "        Do While j < 9",
        "            Cells(i, j) = 1",
        "        Loop",
        "        Cells(i, 1) = 2",
        "    Next i",
        "    Cells(1, 1) = 3",
    ]);

    assert_eq!(findings(&source), [(WRITE, 5, 5), (WRITE, 7, 7)]);
}

#[test]
fn a_loop_written_on_one_line_with_colons_is_read_as_a_loop() {
    let source = module(&[
        "    For i = 1 To 9: Cells(i, 1) = i: Next i",
        "    Cells(1, 1) = 0",
        "    Do: Rows(1).Delete: Loop Until done: Rows(1).Delete",
    ]);

    assert_eq!(findings(&source), [(WRITE, 3, 3), (DELETE, 5, 5)]);
}

#[test]
fn a_next_that_names_two_variables_closes_both_loops() {
    let source = module(&[
        "    For i = 1 To 9",
        "        For j = 1 To 9",
        "            Cells(i, j) = 1",
        "    Next j, i",
        "    Cells(1, 1) = 2",
    ]);
    assert_eq!(findings(&source), [(WRITE, 5, 5)]);

    // A `Next` that names one closes one, and so does one that names none.
    for next in ["    Next j", "    Next", "    Next a(j, 1)"] {
        let source = module(&[
            "    For i = 1 To 9",
            "        For j = 1 To 9",
            next,
            "        Cells(i, 1) = 2",
            "    Next",
            "    Cells(1, 1) = 3",
        ]);
        assert_eq!(findings(&source), [(WRITE, 6, 6)], "{next}");
    }
}

#[test]
fn an_exit_for_or_an_exit_do_does_not_end_its_loop() {
    let source = module(&[
        "    For i = 1 To 9",
        "        If done Then Exit For",
        "        Exit For",
        "        Cells(i, 1) = 1",
        "    Next",
        "    Do",
        "        Exit Do",
        "        Cells(i, 1) = 2",
        "    Loop",
    ]);

    assert_eq!(findings(&source), [(WRITE, 6, 6), (WRITE, 10, 10)]);
}

#[test]
fn a_loop_left_open_at_a_procedures_end_does_not_carry_into_the_next_procedure() {
    let source = "Option Explicit\r\nSub A()\r\n    For i = 1 To 9\r\nEnd Sub\r\n\
                  Sub B()\r\n    Cells(1, 1) = 1\r\nEnd Sub\r\n";
    assert_eq!(findings(source), []);

    // Nor where the first procedure has no `End` either.
    let source = "Option Explicit\r\nSub A()\r\n    Do\r\n        Cells(1, 1) = 1\r\n\
                  Function B()\r\n    Cells(1, 1) = 2\r\nEnd Function\r\n";
    assert_eq!(findings(source), [(WRITE, 4, 4)]);
}

#[test]
fn a_loops_own_opening_and_closing_statements_are_not_inside_it() {
    let source = module(&[
        "    Do While Sheets(\"Data\").Cells(i, 1) <> \"\"",
        "        i = i + 1",
        "    Loop Until Worksheets(\"Data\").Cells(i, 2) = 1",
        "    For Each c In Sheets(\"Data\").UsedRange",
        "    Next",
    ]);
    assert_eq!(findings(&source), []);

    // The opening and closing statements of a loop inside another are
    // inside the other.
    let source = module(&[
        "    For i = 1 To 9",
        "        For Each c In Sheets(\"Data\").UsedRange",
        "        Next",
        "        Do",
        "        Loop Until Sheets(\"Data\").Cells(i, 1) = 1",
        "    Next",
    ]);
    assert_eq!(findings(&source), [(LOOKUP, 4, 4), (LOOKUP, 7, 7)]);
}

#[test]
fn a_loop_that_a_single_line_if_opens_is_a_loop() {
    let source = module(&[
        "    If ok Then For i = 1 To 9: Cells(i, 1) = i: Next",
        "    Cells(1, 1) = 0",
        "    If ok Then n = 1 Else Do While n < 9",
        "        Cells(n, 1) = 0",
        "    Loop",
    ]);

    assert_eq!(findings(&source), [(WRITE, 3, 3), (WRITE, 6, 6)]);
}

#[test]
fn a_loop_opened_once_in_each_branch_of_a_conditional_compilation_block_is_one_loop() {
    let source = module(&[
        "#If Win64 Then",
        "    For i = 1 To 9",
        "#ElseIf Mac Then",
        "    For i = 1 To 5",
        "        Rows(i).Delete",
        "#Else",
        "    For i = 1 To 3",
        "#End If",
        "        Cells(i, 1) = 1",
        "    Next",
        "    Cells(1, 1) = 2",
    ]);

    assert_eq!(findings(&source), [(DELETE, 7, 7), (WRITE, 11, 11)]);
}

#[test]
fn a_with_block_is_no_loop_and_ends_none() {
    let source = module(&[
        "    With ws",
        "        .Cells(1, 1) = 1",
        "        .Select",
        "    End With",
        "    For i = 1 To 9",
        "        With ws",
        "            .Cells(i, 1) = 1",
        "        End With",
        "        .Activate",
        "    Next",
    ]);

    assert_eq!(findings(&source), [(WRITE, 9, 9), (SELECT, 11, 11)]);
}

#[test]
fn a_pattern_in_a_string_a_comment_or_a_rem_inside_a_loop_is_no_finding() {
    for line in [
        "        s = \"Cells(i, 1).Value = 1: Rows(i).Delete\"",
        "        ' Rows(i).Delete",
        "        n = 1 ' then .Select",
        "        Rem Set ws = Sheets(\"Data\")",
        "        n = 1: Rem Cells(i, 1) = 1",
    ] {
        assert_eq!(findings(&in_a_loop(line)), [], "{line}");
    }
}

#[test]
fn a_loops_keyword_in_a_string_a_comment_or_a_rem_opens_no_loop() {
    for line in [
        "    ' For i = 1 To 9",
        "    s = \"Do\"",
        "    Rem While i < 9",
        "    Resume Next",
        "    Open path For Output As #1",
    ] {
        assert_eq!(
            findings(&module(&[line, "    Rows(1).Delete"])),
            [],
            "{line}"
        );
    }
}

#[test]
fn select_in_loop_is_a_call_of_select_or_activate_after_a_dot() {
    for line in [
        "        Range(\"A\" & i).Select",
        "        ws.Activate",
        "        .Select",
        "        Sheets(i).activate",
        "        If ok Then c.Select",
        "        Windows(1).Activate: n = 1",
    ] {
        assert_eq!(findings(&in_a_loop(line)), [(SELECT, 4, 4)], "{line}");
    }
    for line in [
        "        Select Case i",
        "        Selection.Copy",
        "        c.Selected = True",
        "        Call Activate",
        "        n = c.Activated",
    ] {
        assert_eq!(findings(&in_a_loop(line)), [], "{line}");
    }
}

#[test]
fn cell_write_in_loop_is_an_assignment_to_a_cells_or_a_range_or_its_value_or_formula() {
    for line in [
        "        Cells(i, 1) = i",
        "        Range(\"A\" & i) = i",
        "        cells(i, 1).value = i",
        "        ws.Range(\"A\" & i).Value2 = i",
        "        Range(\"A\" & i).Formula = \"=B1\"",
        "        Cells(i, 1).FormulaR1C1 = \"=RC[1]\"",
        "        ThisWorkbook.Sheets(n).Cells(i, 1).Value = i",
        "        Range(\"A1:B9\").Cells(i, 1) = i",
        "        .Cells(i, 1) = i",
        "        Let Cells(i, 1) = i",
        "        Cells(i, 1).Value = Cells(i, 2).Value",
        "        Cells(Rows.Count, (i)) = i",
        "        If ok Then Cells(i, 1) = i",
        "        If ok Then n = 1 Else Cells(i, 1) = i",
        "10      Cells(i, 1) = i",
    ] {
        assert_eq!(findings(&in_a_loop(line)), [(WRITE, 4, 4)], "{line}");
    }
    for line in [
        // Read, compared or passed, and not assigned to.
        "        n = Cells(i, 1).Value",
        "        If Cells(i, 1) = 1 Then n = n + 1",
        "        If ok Then If Cells(i, 1) = 1 Then n = 1",
        "        Debug.Print Cells(i, 1) = 1",
        "        Call Fill(Cells(i, 1) = 1)",
        "        ok = Cells(i, 1) = 1",
        "        Set c = Cells(i, 1)",
        "        Cells(i, 1).ClearContents",
        // Another member than its value or formula.
        "        Cells(i, 1).Interior.Color = 5",
        "        Range(\"A1\").NumberFormat = \"0\"",
        // Another name.
        "        MyCells(i, 1) = i",
        "        Ranges(i) = i",
        // What the rule does not reach: a cell come to another way.
        "        Range(\"A1\").Offset(i, 0).Value = i",
        "        c.Value = i",
        "        Cells.Value = i",
    ] {
        assert_eq!(findings(&in_a_loop(line)), [], "{line}");
    }
}

#[test]
fn sheet_lookup_in_loop_is_sheets_or_worksheets_given_one_string() {
    for line in [
        "        Set ws = Sheets(\"Data\")",
        "        n = worksheets(\"Data\").Index",
        "        ThisWorkbook.Worksheets(\"Data\").Calculate",
        "        If Sheets(\"Data\").Visible Then n = 1",
        "        n = Sheets(\"A\").Index + Sheets(\"B\").Index",
    ] {
        assert_eq!(findings(&in_a_loop(line)), [(LOOKUP, 4, 4)], "{line}");
    }
    for line in [
        "        Set ws = Sheets(i)",
        "        Set ws = Sheets(name)",
        "        Set ws = Sheets(\"Data\" & i)",
        "        n = Worksheets.Count",
        "        Set ws = MySheets(\"Data\")",
        "        Set ch = Charts(\"Data\")",
        "        s = \"Sheets(\"\"Data\"\")\"",
    ] {
        assert_eq!(findings(&in_a_loop(line)), [], "{line}");
    }
}

#[test]
fn delete_rows_in_loop_is_a_delete_of_rows_or_of_an_entire_row() {
    for line in [
        "        Rows(i).Delete",
        "        ws.Rows(i).Delete Shift:=xlUp",
        "        Rows(i & \":\" & i).delete",
        "        Rows(Cells(i, 1).Row).Delete",
        "        Cells(i, 1).EntireRow.Delete",
        "        c.entirerow.delete",
        "        .EntireRow.Delete",
        "        If c = \"\" Then c.EntireRow.Delete",
    ] {
        assert_eq!(findings(&in_a_loop(line)), [(DELETE, 4, 4)], "{line}");
    }
    for line in [
        "        Columns(i).Delete",
        "        c.EntireColumn.Delete",
        "        Rows(i).Hidden = True",
        "        Rows(i).ClearContents",
        "        n = Rows(i).Count",
        "        c.Delete",
        "        MyRows(i).Delete",
        "        Rows(i).EntireRow.Deleted = True",
    ] {
        assert_eq!(findings(&in_a_loop(line)), [], "{line}");
    }
}

#[test]
fn each_rule_gives_one_finding_for_a_statement_however_it_is_laid_out() {
    // Two statements on a line, each matched by two rules: a finding for
    // each, in the order of the rules.
    let source = in_a_loop("        Sheets(\"Data\").Rows(i).Delete: Sheets(\"Data\").Select");
    assert_eq!(
        findings(&source),
        [
            (SELECT, 4, 4),
            (LOOKUP, 4, 4),
            (LOOKUP, 4, 4),
            (DELETE, 4, 4)
        ]
    );

    // One statement split over lines: its first and last line.
    let source = module(&[
        "    For i = 1 To 9",
        "        Worksheets( _",
        "            \"Data\").Cells(i, 1). _",
        "            Value = i",
        "    Next",
    ]);
    assert_eq!(findings(&source), [(WRITE, 4, 6), (LOOKUP, 4, 6)]);
}

#[test]
fn the_four_are_about_excel_and_are_not_run_and_are_named_where_the_host_is_not() {
    let source = in_a_loop("        Sheets(\"Data\").Rows(i).Delete");
    let wanted = [
        Rule::SelectInLoop,
        Rule::CellWriteInLoop,
        Rule::SheetLookupInLoop,
        Rule::DeleteRowsInLoop,
    ];

    for host in [None, Some(Host::Word), Some(Host::PowerPoint)] {
        let found = language::findings(&source, host, &wanted);
        assert_eq!(found.findings, [], "{host:?}");
        assert_eq!(
            found.not_run.into_iter().map(Rule::id).collect::<Vec<_>>(),
            [SELECT, WRITE, LOOKUP, DELETE],
            "{host:?}"
        );
    }
    for rule in wanted {
        assert_eq!(rule.about(), "excel");
    }
}
