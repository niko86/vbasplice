//! The rules that need statements and procedures, at the language layer's
//! entry point: a source as a string in, findings out, by rule id and lines.
//!
//! `resume-next-unrestored` is decided within one procedure, and
//! `integer-declared` on one statement. Every source here is also cut into
//! tokens, which must concatenate back to it. How statements are formed and
//! procedures found is asserted nowhere: only what a caller is told.

use vbasplice::language::{self, Host, Rule};

const MISSING: &str = "option-explicit-missing";
const RESUME: &str = "resume-next-unrestored";
const INTEGER: &str = "integer-declared";

/// The findings of `source` as rule id, first line and last line, once its
/// tokens are seen to concatenate back to it.
fn findings(source: &str) -> Vec<(&'static str, usize, usize)> {
    assert_eq!(
        language::tokens(source).concat(),
        source,
        "the tokens must concatenate back to the source"
    );
    language::findings(source, Some(Host::Excel), &Rule::ALL)
        .findings
        .into_iter()
        .map(|finding| (finding.rule.id(), finding.first_line, finding.last_line))
        .collect()
}

/// `lines` joined by CRLF under an `Option Explicit` on line 1, so that the
/// first of them is line 2 and the first rule has nothing to say.
fn module(lines: &[&str]) -> String {
    let mut source = String::from("Option Explicit\r\n");
    for line in lines {
        source.push_str(line);
        source.push_str("\r\n");
    }
    source
}

#[test]
fn a_resume_next_that_no_goto_0_follows_in_its_procedure_is_a_finding_on_it() {
    let source = module(&[
        "Sub A()",
        "    On Error Resume Next",
        "    x = 1",
        "End Sub",
    ]);

    assert_eq!(findings(&source), [(RESUME, 3, 3)]);
}

#[test]
fn a_resume_next_that_a_goto_0_follows_in_its_procedure_is_no_finding() {
    let source = module(&[
        "Sub A()",
        "    On Error Resume Next",
        "    x = 1",
        "    On Error GoTo 0",
        "End Sub",
    ]);
    assert_eq!(findings(&source), []);

    // Without regard to case or spacing.
    let source = module(&[
        "Sub A()",
        "    on error resume next",
        "    ON  ERROR\tGOTO  0 ' restored",
        "End Sub",
    ]);
    assert_eq!(findings(&source), []);
}

#[test]
fn a_goto_0_before_the_resume_next_does_not_restore_it() {
    let source = module(&[
        "Sub A()",
        "    On Error GoTo 0",
        "    On Error Resume Next",
        "End Sub",
    ]);

    assert_eq!(findings(&source), [(RESUME, 4, 4)]);
}

#[test]
fn a_goto_0_in_another_procedure_does_not_restore_it() {
    let source = module(&[
        "Sub A()",
        "    On Error Resume Next",
        "End Sub",
        "Sub B()",
        "    On Error GoTo 0",
        "End Sub",
    ]);

    assert_eq!(findings(&source), [(RESUME, 3, 3)]);
}

#[test]
fn each_resume_next_is_judged_by_what_follows_it() {
    // One `GoTo 0` restores both that came before it.
    let source = module(&[
        "Sub A()",
        "    On Error Resume Next",
        "    On Error Resume Next",
        "    On Error GoTo 0",
        "End Sub",
    ]);
    assert_eq!(findings(&source), []);

    // And none that comes after it.
    let source = module(&[
        "Sub A()",
        "    On Error Resume Next",
        "    On Error GoTo 0",
        "    On Error Resume Next",
        "    x = 1",
        "    On Error Resume Next",
        "End Sub",
    ]);
    assert_eq!(findings(&source), [(RESUME, 5, 5), (RESUME, 7, 7)]);
}

#[test]
fn an_exit_statement_does_not_end_the_procedure() {
    let source = module(&[
        "Function F()",
        "    On Error Resume Next",
        "    If x Then Exit Function",
        "    On Error GoTo 0",
        "End Function",
    ]);

    assert_eq!(findings(&source), []);
}

#[test]
fn a_procedure_is_a_sub_function_or_property_whatever_modifiers_come_first() {
    for declaration in [
        "Sub A()",
        "Function A()",
        "Property Get A()",
        "Property Let A(v)",
        "Property Set A(v)",
        "Public Sub A()",
        "Private Function A() As Long",
        "Friend Property Get A() As Long",
        "Static Sub A()",
        "Public Static Function A()",
        "private static sub A()",
    ] {
        let source = module(&[declaration, "    On Error Resume Next", "End Sub"]);
        assert_eq!(findings(&source), [(RESUME, 3, 3)], "{declaration}");
    }
}

#[test]
fn a_resume_next_outside_any_procedure_is_no_finding() {
    let source = module(&["On Error Resume Next"]);
    assert_eq!(findings(&source), []);

    // After a procedure's `End`, too.
    let source = module(&["Sub A()", "End Sub", "On Error Resume Next"]);
    assert_eq!(findings(&source), []);
}

#[test]
fn a_declare_line_is_not_the_start_of_a_procedure() {
    for declare in [
        "Declare Sub S Lib \"k\" ()",
        "Private Declare PtrSafe Function F Lib \"k\" () As Long",
        "Public Declare Function F Lib \"k\" Alias \"G\" (ByVal n As Long) As Long",
    ] {
        // Were the `Declare` line a procedure, the line after it would be
        // inside one.
        let source = module(&[declare, "On Error Resume Next"]);
        assert_eq!(findings(&source), [], "{declare}");
    }

    // And it does not end the procedure before it, nor open one after it.
    let source = module(&[
        "Declare Sub S Lib \"k\" ()",
        "Sub A()",
        "    On Error Resume Next",
        "End Sub",
    ]);
    assert_eq!(findings(&source), [(RESUME, 4, 4)]);
}

#[test]
fn an_on_error_goto_a_label_restores_and_a_goto_minus_1_does_not() {
    let source = module(&[
        "Sub A()",
        "    On Error Resume Next",
        "    On Error GoTo Failed",
        "    Exit Sub",
        "Failed:",
        "End Sub",
    ]);
    assert_eq!(findings(&source), []);

    let source = module(&[
        "Sub A()",
        "    On Error Resume Next",
        "    On Error GoTo -1",
        "End Sub",
    ]);
    assert_eq!(findings(&source), [(RESUME, 3, 3)]);
}

#[test]
fn a_resume_statement_that_is_not_on_error_is_no_finding() {
    let source = module(&[
        "Sub A()",
        "    On Error GoTo Failed",
        "    Exit Sub",
        "Failed:",
        "    Resume Next",
        "End Sub",
    ]);

    assert_eq!(findings(&source), []);
}

#[test]
fn resume_next_in_a_string_a_comment_or_a_rem_is_no_finding() {
    for line in [
        "    s = \"On Error Resume Next\"",
        "    ' On Error Resume Next",
        "    x = 1 ' On Error Resume Next",
        "    Rem On Error Resume Next",
        "    x = 1: Rem On Error Resume Next",
    ] {
        let source = module(&["Sub A()", line, "End Sub"]);
        assert_eq!(findings(&source), [], "{line}");
    }
}

#[test]
fn a_goto_0_in_a_string_a_comment_or_a_rem_restores_nothing() {
    for line in [
        "    s = \"On Error GoTo 0\"",
        "    ' On Error GoTo 0",
        "    Rem On Error GoTo 0",
    ] {
        let source = module(&["Sub A()", "    On Error Resume Next", line, "End Sub"]);
        assert_eq!(findings(&source), [(RESUME, 3, 3)], "{line}");
    }
}

#[test]
fn a_finding_on_a_statement_split_over_lines_gives_its_first_and_last_line() {
    let source = module(&[
        "Sub A()",
        "    On Error _",
        "        Resume _",
        "        Next",
        "End Sub",
    ]);
    assert_eq!(findings(&source), [(RESUME, 3, 5)]);

    let source = module(&[
        "Function F(ByVal a As Long, _",
        "           ByVal b As Integer) _",
        "           As Long",
        "End Function",
    ]);
    assert_eq!(findings(&source), [(INTEGER, 2, 4)]);
}

#[test]
fn a_goto_0_split_over_lines_still_restores() {
    let source = module(&[
        "Sub A()",
        "    On Error Resume Next",
        "    On Error _",
        "        GoTo 0",
        "End Sub",
    ]);

    assert_eq!(findings(&source), []);
}

#[test]
fn two_statements_on_one_line_joined_by_a_colon_are_told_apart() {
    // The second statement restores the first.
    let source = module(&[
        "Sub A()",
        "    On Error Resume Next: On Error GoTo 0",
        "End Sub",
    ]);
    assert_eq!(findings(&source), []);

    // The first cannot restore the second.
    let source = module(&[
        "Sub A()",
        "    On Error GoTo 0: On Error Resume Next",
        "End Sub",
    ]);
    assert_eq!(findings(&source), [(RESUME, 3, 3)]);

    // One finding for each statement that holds a declaration, not one for
    // the line.
    let source = module(&["Dim i As Integer: Dim n As Long"]);
    assert_eq!(findings(&source), [(INTEGER, 2, 2)]);
    let source = module(&["Dim i As Integer: Dim n As Long: Dim j As Integer"]);
    assert_eq!(findings(&source), [(INTEGER, 2, 2), (INTEGER, 2, 2)]);

    // A procedure whole on one line.
    let source =
        module(&["Sub A(): On Error Resume Next: End Sub: Sub B(): On Error GoTo 0: End Sub"]);
    assert_eq!(findings(&source), [(RESUME, 2, 2)]);
}

#[test]
fn a_finding_inside_either_branch_of_a_conditional_compilation_block_is_reported() {
    let source = module(&[
        "Sub A()",
        "#If Mac Then",
        "    On Error Resume Next",
        "    Dim i As Integer",
        "#Else",
        "    Dim j As Integer",
        "    On Error Resume Next",
        "#End If",
        "End Sub",
    ]);

    assert_eq!(
        findings(&source),
        [
            (RESUME, 4, 4),
            (INTEGER, 5, 5),
            (INTEGER, 7, 7),
            (RESUME, 8, 8)
        ]
    );
}

#[test]
fn a_procedure_declared_in_each_branch_is_one_procedure_to_what_follows() {
    let source = module(&[
        "#If VBA7 Then",
        "Sub A(ByVal p As LongPtr)",
        "#Else",
        "Sub A(ByVal p As Long)",
        "#End If",
        "    On Error Resume Next",
        "End Sub",
    ]);

    assert_eq!(findings(&source), [(RESUME, 7, 7)]);
}

#[test]
fn a_declaration_as_integer_is_a_finding_on_its_statement() {
    for (lines, line) in [
        // A variable, in a procedure and in the module.
        (&["Sub A()", "    Dim i As Integer", "End Sub"][..], 3),
        (&["Dim i As Integer"][..], 2),
        (&["Public Count As Integer"][..], 2),
        (&["Private rows() As Integer"][..], 2),
        (
            &["Sub A()", "    Static calls As Integer", "End Sub"][..],
            3,
        ),
        // A parameter, and a function's type.
        (&["Sub A(ByVal row As Integer)", "End Sub"][..], 2),
        (&["Sub A(Optional n As Integer = 1)", "End Sub"][..], 2),
        (&["Function F() As Integer", "End Function"][..], 2),
        (&["Property Get P() As Integer", "End Property"][..], 2),
        // A constant, and a member of a type.
        (&["Const Limit As Integer = 10"][..], 2),
        (
            &[
                "Type Pair",
                "    Left As Long",
                "    Right As Integer",
                "End Type",
            ][..],
            4,
        ),
        // Without regard to case or spacing.
        (&["dim i   as\tinteger"][..], 2),
    ] {
        assert_eq!(
            findings(&module(lines)),
            [(INTEGER, line, line)],
            "{lines:?}"
        );
    }
}

#[test]
fn a_statement_with_several_declarations_as_integer_is_one_finding() {
    let source = module(&["Dim i As Integer, j As Integer, k As Long"]);
    assert_eq!(findings(&source), [(INTEGER, 2, 2)]);

    let source = module(&[
        "Function F(a As Integer, b As Integer) As Integer",
        "End Function",
    ]);
    assert_eq!(findings(&source), [(INTEGER, 2, 2)]);
}

#[test]
fn a_declaration_of_another_type_is_no_finding() {
    for line in [
        "Dim i As Long",
        "Dim Integer1 As Long",
        "Dim i As IntegerLike",
        "Dim i As New Collection",
        "Dim i",
        "Dim i%",
        "DefInt A-Z",
        "x = CInt(y)",
    ] {
        assert_eq!(findings(&module(&[line])), [], "{line}");
    }
}

#[test]
fn as_integer_in_a_string_a_comment_or_a_rem_is_no_finding() {
    for line in [
        "s = \"Dim i As Integer\"",
        "' Dim i As Integer",
        "Dim n As Long ' was As Integer",
        "Rem Dim i As Integer",
        "Dim n As Long: Rem was As Integer",
    ] {
        assert_eq!(findings(&module(&[line])), [], "{line}");
    }
}

#[test]
fn a_declare_line_is_not_reported_for_the_width_its_library_fixes() {
    let source = module(&[
        "Private Declare PtrSafe Function GetKeyState Lib \"user32\" (ByVal key As Long) As Integer",
    ]);

    assert_eq!(findings(&source), []);
}

#[test]
fn a_rem_statement_and_the_rest_of_its_logical_line_are_a_comment() {
    // A `:` in it separates nothing, and neither a quote nor a `'` in it
    // changes where it ends.
    for line in [
        "Rem a: Dim i As Integer",
        "Rem \"open: Dim i As Integer",
        "Rem it's: Dim i As Integer",
        "REM Dim i As Integer",
        "rem\tDim i As Integer",
        "Rem",
    ] {
        let source = module(&[line, "Dim n As Long"]);
        assert_eq!(findings(&source), [], "{line}");
    }
}

#[test]
fn a_rem_whose_line_ends_in_a_continuation_goes_on_to_the_next_line() {
    let source = module(&["Rem a note _", "    Dim i As Integer", "Dim j As Integer"]);
    assert_eq!(findings(&source), [(INTEGER, 4, 4)]);

    // With a `'` in it, which would open a comment anywhere else.
    let source = module(&[
        "Rem it's a note _",
        "    Dim i As Integer",
        "Dim j As Integer",
    ]);
    assert_eq!(findings(&source), [(INTEGER, 4, 4)]);
}

#[test]
fn a_rem_ends_with_its_logical_line() {
    let source = module(&["Rem a note", "Dim i As Integer"]);

    assert_eq!(findings(&source), [(INTEGER, 3, 3)]);
}

#[test]
fn a_module_that_holds_only_rem_lines_has_no_code() {
    let source = "Attribute VB_Name = \"Module1\"\r\nRem a note\r\nrem another: x = 1\r\n";
    assert_eq!(findings(source), []);

    // A `Rem` is not where the module's code begins.
    let source = "Rem a note\r\nSub A()\r\nEnd Sub\r\n";
    assert_eq!(findings(source), [(MISSING, 2, 2)]);

    // And an `Option Explicit` inside one is not the statement.
    let source = "Rem Option Explicit\r\nSub A()\r\nEnd Sub\r\n";
    assert_eq!(findings(source), [(MISSING, 2, 2)]);
}

#[test]
fn a_name_that_only_starts_with_rem_is_code() {
    for source in ["Remark = 1\r\n", "Rem1 = 1\r\n", "x = 1: Remainder = 2\r\n"] {
        assert_eq!(findings(source), [(MISSING, 1, 1)], "{source:?}");
    }

    // `Rem` where no statement starts is not the statement.
    let source = module(&["Dim n As Long, Rem As Integer"]);
    assert_eq!(findings(&source), [(INTEGER, 2, 2)]);
}

#[test]
fn findings_come_in_order_of_line_whatever_their_rule() {
    let source = "Sub A()\r\n    On Error Resume Next\r\n    Dim i As Integer\r\nEnd Sub\r\n\
                  Function F() As Integer\r\n    On Error Resume Next\r\nEnd Function\r\n";

    assert_eq!(
        findings(source),
        [
            (MISSING, 1, 1),
            (RESUME, 2, 2),
            (INTEGER, 3, 3),
            (INTEGER, 5, 5),
            (RESUME, 6, 6),
        ]
    );
}
