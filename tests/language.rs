//! The language layer at its entry point: a source as a string in, findings
//! out, by rule id and lines. No package is built: the layer knows only text.
//!
//! Every source a test here gives the layer is also cut into tokens, and the
//! tokens must concatenate back to it byte for byte. What kind a token is,
//! and how statements are formed, are free to change and asserted nowhere.

use vbasplice::language::{self, Host, Rule};

/// The rule ids and their sentences, transcribed and not derived, as the
/// exit-code table is pinned: an id is frozen once released, so a rename
/// fails here.
const RULES: [(&str, Rule, &str); 12] = [
    (
        "option-explicit-missing",
        Rule::OptionExplicitMissing,
        "The module has code and no Option Explicit statement, so a misspelt variable name \
         is a new variable.",
    ),
    (
        "resume-next-unrestored",
        Rule::ResumeNextUnrestored,
        "No On Error GoTo 0 and no error handler follows this On Error Resume Next in its \
         procedure, so every error after it is ignored to the procedure's end.",
    ),
    (
        "integer-declared",
        Rule::IntegerDeclared,
        "The statement declares something As Integer, which overflows past 32,767; a Long \
         holds any row number.",
    ),
    (
        "select-then-selection",
        Rule::SelectThenSelection,
        "A statement that ends in .Select is followed by one on Selection, so the selection \
         is moved only to be named; the second can address the range itself.",
    ),
    (
        "activate-then-unqualified",
        Rule::ActivateThenUnqualified,
        "A sheet is selected or activated and the next statement uses a bare Range or Cells, \
         which is read on whichever sheet is active; qualified by its sheet, it needs none \
         activated.",
    ),
    (
        "select-then-activecell",
        Rule::SelectThenActivecell,
        "A statement that ends in .Select is followed by one on ActiveCell, so a cell is \
         selected only to be named; the second can address the cell itself.",
    ),
    (
        "activecell-use",
        Rule::ActivecellUse,
        "The statement uses ActiveCell, so what it does depends on where the cursor is; a \
         range addressed by its sheet does not.",
    ),
    (
        "copy-paste-special",
        Rule::CopyPasteSpecial,
        "The statement calls PasteSpecial, which goes through the clipboard; assigning the \
         values, or copying to a destination, does not.",
    ),
    (
        "select-in-loop",
        Rule::SelectInLoop,
        "The statement calls Select or Activate inside a loop, so the selection moves on \
         every pass; a range addressed directly needs neither.",
    ),
    (
        "cell-write-in-loop",
        Rule::CellWriteInLoop,
        "The statement writes a cell inside a loop, which is a call into the sheet on every \
         pass; an array filled in the loop and written once is one call.",
    ),
    (
        "sheet-lookup-in-loop",
        Rule::SheetLookupInLoop,
        "The statement looks a sheet up by its name inside a loop, so the name is searched \
         for on every pass; a variable set before the loop is looked up once.",
    ),
    (
        "delete-rows-in-loop",
        Rule::DeleteRowsInLoop,
        "The statement deletes rows inside a loop, so the sheet is rearranged on every \
         pass; rows gathered in the loop and deleted after it are deleted once.",
    ),
];

const MISSING: &str = "option-explicit-missing";

/// The findings of `source` as rule id, first line and last line, once its
/// tokens are seen to concatenate back to it.
fn findings(source: &str) -> Vec<(&'static str, usize, usize)> {
    assert_eq!(
        language::tokens(source).concat(),
        source,
        "the tokens must concatenate back to the source"
    );
    assert!(
        language::tokens(source)
            .iter()
            .all(|token| !token.is_empty()),
        "no token is empty"
    );
    language::findings(source, Some(Host::Excel), &Rule::ALL)
        .findings
        .into_iter()
        .map(|finding| (finding.rule.id(), finding.first_line, finding.last_line))
        .collect()
}

#[test]
fn every_rule_has_its_frozen_id_and_sentence_and_no_other_rule_exists() {
    assert_eq!(Rule::ALL.len(), RULES.len());
    for (id, rule, sentence) in RULES {
        assert_eq!(rule.id(), id);
        assert_eq!(rule.sentence(), sentence, "{id}");
    }
}

#[test]
fn a_module_with_code_and_no_option_explicit_is_one_finding_on_its_first_statement() {
    let source = "Attribute VB_Name = \"Module1\"\r\nSub A()\r\n    x = 1\r\nEnd Sub\r\n";

    assert_eq!(findings(source), [(MISSING, 2, 2)]);
}

#[test]
fn a_module_with_option_explicit_is_no_finding() {
    let source = "Attribute VB_Name = \"Module1\"\r\nOption Explicit\r\nSub A()\r\nEnd Sub\r\n";

    assert_eq!(findings(source), []);
}

#[test]
fn a_module_with_no_code_is_no_finding() {
    for source in [
        "",
        "\r\n",
        "Attribute VB_Name = \"Sheet1\"\r\nAttribute VB_Base = \"0{00020820-0000-0000-C000-000000000046}\"\r\n",
        "Attribute VB_Name = \"Module1\"\r\n\r\n' only a note\r\n   \r\n",
        "Attribute VB_Name = \"Module1\"",
    ] {
        assert_eq!(findings(source), [], "{source:?}");
    }
}

#[test]
fn option_explicit_is_matched_without_regard_to_case_or_spacing() {
    for source in [
        "OPTION EXPLICIT\r\nSub A()\r\nEnd Sub\r\n",
        "option\texplicit\r\nSub A()\r\nEnd Sub\r\n",
        "  Option   Explicit   \r\nSub A()\r\nEnd Sub\r\n",
        "Option Explicit ' as it should be\r\nSub A()\r\nEnd Sub\r\n",
    ] {
        assert_eq!(findings(source), [], "{source:?}");
    }
}

#[test]
fn option_explicit_inside_a_string_is_not_the_statement() {
    let source = "Sub A()\r\n    s = \"Option Explicit\"\r\nEnd Sub\r\n";
    assert_eq!(findings(source), [(MISSING, 1, 1)]);

    // The whole of the line after `=` is one string: a doubled quote does not
    // close it, so the `:` and what follows are inside it.
    let source = "s = \"say \"\"hi\"\": Option Explicit\"\r\n";
    assert_eq!(findings(source), [(MISSING, 1, 1)]);
}

#[test]
fn option_explicit_inside_a_comment_is_not_the_statement() {
    let source = "' Option Explicit\r\nSub A() ' Option Explicit\r\nEnd Sub\r\n";

    assert_eq!(findings(source), [(MISSING, 2, 2)]);
}

#[test]
fn a_comment_whose_line_ends_in_a_continuation_goes_on_to_the_next_line() {
    let source = "' a note that goes on _\r\nOption Explicit\r\nSub A()\r\nEnd Sub\r\n";

    assert_eq!(findings(source), [(MISSING, 3, 3)]);
}

#[test]
fn an_underscore_that_no_whitespace_precedes_does_not_continue_a_comment() {
    let source = "' a_note_\r\nOption Explicit\r\nSub A()\r\nEnd Sub\r\n";

    assert_eq!(findings(source), []);
}

#[test]
fn a_statement_split_over_lines_by_a_continuation_is_one_statement() {
    let source = "Option _\r\n    Explicit\r\nSub A()\r\nEnd Sub\r\n";

    assert_eq!(findings(source), []);
}

#[test]
fn a_statement_after_a_colon_is_a_statement_of_its_own() {
    let source = "Dim x: Option Explicit\r\n";
    assert_eq!(findings(source), []);

    // A named argument's `:=` separates nothing.
    let source = "Sub A()\r\n    Call B(Option:=Explicit)\r\nEnd Sub\r\n";
    assert_eq!(findings(source), [(MISSING, 1, 1)]);
}

#[test]
fn a_string_that_is_closed_ends_where_its_quote_does() {
    for source in [
        "s = \"a\"\"\": Option Explicit\r\n",
        "s = \"\": Option Explicit\r\n",
        "s = \"it's\": Option Explicit\r\n",
    ] {
        assert_eq!(findings(source), [], "{source:?}");
    }
}

#[test]
fn a_string_with_no_closing_quote_ends_at_the_end_of_its_line() {
    let source = "s = \"never closed\r\nOption Explicit\r\n";

    assert_eq!(findings(source), []);
}

#[test]
fn a_quote_mark_inside_a_foreign_name_opens_no_comment() {
    let source = "x = [a'b]: Option Explicit\r\n";

    assert_eq!(findings(source), []);
}

#[test]
fn a_hash_that_opens_no_date_swallows_nothing() {
    // A file number, and a `#` later on the line: what lies between them is
    // no date, so `Option Explicit` still stands as a statement.
    let source = "Print #1, x: Option Explicit ' #\r\n";

    assert_eq!(findings(source), []);
}

#[test]
fn a_long_long_literal_at_a_lines_end_leaves_the_line_end_alone() {
    let source = "Attribute VB_Name = \"M\"\r\n' note\r\ny = 5^\r\nz = 2\r\n";
    assert_eq!(findings(source), [(MISSING, 3, 3)]);

    let source = "y = 5^\r\nOption Explicit\r\n";
    assert_eq!(findings(source), []);
}

#[test]
fn lines_count_from_1_with_attribute_lines_comments_and_blank_lines_included() {
    let source = "Attribute VB_Name = \"Module1\"\r\n\
                  Attribute VB_Exposed = False\r\n\
                  \r\n\
                  ' a note\r\n\
                  Public Total As Long\r\n\
                  Sub A()\r\n\
                  End Sub\r\n";

    assert_eq!(findings(source), [(MISSING, 5, 5)]);
}

#[test]
fn crlf_cr_and_lf_each_end_one_line() {
    assert_eq!(findings("' a\n' b\nx = 1\n"), [(MISSING, 3, 3)]);
    assert_eq!(findings("' a\r' b\rx = 1\r"), [(MISSING, 3, 3)]);
    assert_eq!(findings("' a\r\n' b\n' c\r\r\nx = 1"), [(MISSING, 5, 5)]);
}

#[test]
fn a_continued_line_counts_every_line_it_covers() {
    let source = "' one _\r\n  two _\n  three\r\nCall A( _\r\n  1)\r\n";
    assert_eq!(findings(source), [(MISSING, 4, 4)]);

    // The finding is on the line its statement starts on, not the one it
    // ends on.
    let source = "Attribute VB_Name = _\r\n  \"M\"\r\nCall A( _\r\n  1)\r\n";
    assert_eq!(findings(source), [(MISSING, 3, 3)]);
}

#[test]
fn a_module_that_holds_only_option_statements_has_no_code() {
    let source = "Attribute VB_Name = \"Module1\"\r\nOption Compare Text\r\nOption Base 1\r\n";

    assert_eq!(findings(source), []);
}

#[test]
fn the_finding_is_on_the_first_statement_that_is_not_an_attribute_line_even_an_option() {
    let source =
        "Attribute VB_Name = \"Module1\"\r\nOption Compare Text\r\n\r\nSub A()\r\nEnd Sub\r\n";

    assert_eq!(findings(source), [(MISSING, 2, 2)]);
}

#[test]
fn another_statement_that_starts_with_option_is_not_option_explicit() {
    for source in [
        "Option Explicitly\r\nx = 1\r\n",
        "Option Explicit Text\r\nx = 1\r\n",
        "Option Private Module\r\nx = 1\r\n",
    ] {
        assert_eq!(findings(source), [(MISSING, 1, 1)], "{source:?}");
    }
}

#[test]
fn every_branch_of_a_conditional_compilation_block_is_read() {
    let source = "#If VBA7 Then\r\nOption Explicit\r\n#Else\r\n#End If\r\nSub A()\r\nEnd Sub\r\n";
    assert_eq!(findings(source), []);

    let source = "#If VBA7 Then\r\n    Declare PtrSafe Sub S Lib \"k\" ()\r\n#End If\r\n";
    assert_eq!(findings(source), [(MISSING, 2, 2)]);
}

#[test]
fn conditional_compilation_lines_are_not_code() {
    let source = "#Const Debugging = 1\r\n#If Debugging Then ' Option Explicit\r\n#End If\r\n";

    assert_eq!(findings(source), []);
}

#[test]
fn the_tokens_of_a_source_concatenate_back_to_it_byte_for_byte() {
    for source in [
        // CRLF and LF mixed, and a lone CR.
        "Sub A()\r\n    x = 1\n    y = 2\rEnd Sub\n\r\n",
        // A line continued, and a comment continued.
        "Call A(1, _\r\n       2) ' and a note _\r\n   that goes on\r\n",
        // A quote doubled, a string left open, and one cut by a continuation.
        "s = \"a \"\"b\"\" c\" & \"open\r\nt = \"cut _\r\n\"\r\n",
        // Date tokens, and a `#` that opens none.
        "d = #1/2/2020#: t = # 10:30:00 PM #: e = #March 4, 2021 1:02 am#\r\nPrint #1, d; t\r\n",
        // Colons: two statements, a label, a named argument.
        "a: b\r\nDim s As String: s = \"x\" : Dim d As Date\r\nCall F(n:=1)\r\n",
        // Number tokens with their suffixes, and identifiers with theirs.
        "v = 5^ + 5& + &HFF& + &O17 + &7 + 1.5E+3! + .5 + 1# + 2@ + 1D2 + 3%\r\ns$ = x!y & n% & l& & c@ & d# & b^ & f! \r\n",
        // Foreign names, conditional compilation, and the special tokens.
        "#If Win64 Then\r\nx = [A1:B2] + [not closed\r\n#End If\r\n? a , b . c ; d < e > f \\ g * h - i / j\r\n",
        // Characters the grammar gives no token: nothing is dropped.
        "x = {1} | ~ ` @ $ % ] _ \u{0} \u{7f} \u{a0} \u{3000} caf\u{e9} \u{65e5}\u{672c} \u{1f600}\r\n",
        // Line terminators of [MS-VBAL] 3.2.1 beyond CR and LF.
        "a\u{2028}b\u{2029}c",
        "'",
        "\"",
        "#",
        " _",
        " _\r",
        "&",
        "&H",
        "1.",
        "1e",
        "[",
    ] {
        // `findings` asserts it.
        findings(source);
    }
}
