//! The host at the language layer's entry point, and the two rules about
//! Excel that are decided on one statement: a source as a string, the host
//! and the rules wanted in; findings out, by rule id and lines, with the
//! rules not run.
//!
//! No package is built: the layer is told the host as a value. Every source
//! here is also cut into tokens, which must concatenate back to it.

use vbasplice::language::{self, Host, Rule};

const ACTIVECELL: &str = "activecell-use";
const PASTE: &str = "copy-paste-special";

/// The ids of the rules about Excel, in the order of the rules: what is not
/// run where the host is not Excel and every rule is wanted.
const ABOUT_EXCEL: [&str; 9] = [
    "select-then-selection",
    "activate-then-unqualified",
    "select-then-activecell",
    ACTIVECELL,
    PASTE,
    "select-in-loop",
    "cell-write-in-loop",
    "sheet-lookup-in-loop",
    "delete-rows-in-loop",
];

/// The findings of every rule in `source`, in `host`, as rule id, first line
/// and last line, and the ids of the rules not run, once its tokens are seen
/// to concatenate back to it.
type Told = (Vec<(&'static str, usize, usize)>, Vec<&'static str>);

fn told(source: &str, host: Option<Host>, rules: &[Rule]) -> Told {
    assert_eq!(
        language::tokens(source).concat(),
        source,
        "the tokens must concatenate back to the source"
    );
    let found = language::findings(source, host, rules);
    (
        found
            .findings
            .into_iter()
            .map(|finding| (finding.rule.id(), finding.first_line, finding.last_line))
            .collect(),
        found.not_run.into_iter().map(Rule::id).collect(),
    )
}

/// The findings of every rule in `source`, in Excel.
fn in_excel(source: &str) -> Vec<(&'static str, usize, usize)> {
    let (findings, not_run) = told(source, Some(Host::Excel), &Rule::ALL);
    assert_eq!(not_run, [] as [&str; 0], "in Excel every rule is run");
    findings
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

/// A source with one finding of each rule about Excel, on lines 3 and 4.
fn both() -> String {
    module(&[
        "    ActiveCell.Value = 1",
        "    Range(\"B2\").PasteSpecial xlPasteValues",
    ])
}

#[test]
fn a_statement_that_uses_activecell_is_a_finding_on_it() {
    for line in [
        "    ActiveCell.Value = 1",
        "    n = ActiveCell.Row",
        "    Set here = ActiveCell",
        "    activecell.Offset(1, 0).Select",
        "    Application.ActiveCell.ClearContents",
        "    If ActiveCell = \"\" Then Exit Sub",
        "    Cells(ActiveCell.Row, 1) = 2",
    ] {
        assert_eq!(in_excel(&module(&[line])), [(ACTIVECELL, 3, 3)], "{line}");
    }
}

#[test]
fn a_statement_that_uses_activecell_more_than_once_is_one_finding() {
    let source = module(&["    ActiveCell.Value = ActiveCell.Offset(0, 1).Value"]);
    assert_eq!(in_excel(&source), [(ACTIVECELL, 3, 3)]);
}

#[test]
fn a_name_that_only_holds_activecell_is_not_it() {
    for line in [
        "    ActiveCellRow = 1",
        "    MyActiveCell.Value = 1",
        "    n = ActiveCells",
    ] {
        assert_eq!(in_excel(&module(&[line])), [], "{line}");
    }
}

#[test]
fn activecell_in_a_string_a_comment_or_a_rem_is_no_finding() {
    for line in [
        "    s = \"ActiveCell.Value = 1\"",
        "    ' ActiveCell.Value = 1",
        "    n = 1 ' then ActiveCell",
        "    Rem ActiveCell.Value = 1",
        "    n = 1: Rem ActiveCell",
    ] {
        assert_eq!(in_excel(&module(&[line])), [], "{line}");
    }
}

#[test]
fn a_statement_that_calls_paste_special_is_a_finding_on_it() {
    for line in [
        "    Range(\"B2\").PasteSpecial xlPasteValues",
        "    Selection.PasteSpecial Paste:=xlPasteValues, Operation:=xlNone",
        "    Selection.pastespecial",
        "    ActiveSheet.PasteSpecial Format:=\"Text\"",
        "    Call Range(\"B2\").PasteSpecial(xlPasteFormats)",
        // Inside a `With`, where the object is not written.
        "    .PasteSpecial xlPasteValues",
        "    If ok Then target.PasteSpecial xlPasteAll",
    ] {
        assert_eq!(in_excel(&module(&[line])), [(PASTE, 3, 3)], "{line}");
    }
}

#[test]
fn paste_special_that_no_dot_comes_before_is_not_the_call() {
    for line in [
        // A procedure of the project's own, called by its name.
        "    PasteSpecial xlPasteValues",
        "    Call PasteSpecial",
        "    n = PasteSpecialCount",
        "    target.PasteSpecialValues",
        "    target.Paste",
    ] {
        assert_eq!(in_excel(&module(&[line])), [], "{line}");
    }
}

#[test]
fn paste_special_in_a_string_a_comment_or_a_rem_is_no_finding() {
    for line in [
        "    s = \"Selection.PasteSpecial xlPasteValues\"",
        "    ' Selection.PasteSpecial xlPasteValues",
        "    n = 1 ' .PasteSpecial",
        "    Rem Selection.PasteSpecial",
    ] {
        assert_eq!(in_excel(&module(&[line])), [], "{line}");
    }
}

#[test]
fn each_matches_within_one_statement_however_its_lines_are_laid_out() {
    // Split over three lines: one statement, and its first and last line.
    let source = module(&[
        "    Selection.PasteSpecial _",
        "        Paste:=xlPasteValues, _",
        "        Operation:=xlNone",
    ]);
    assert_eq!(in_excel(&source), [(PASTE, 3, 5)]);

    // The dot on one line and the name on the next.
    let source = module(&["    Selection. _", "        PasteSpecial xlPasteValues"]);
    assert_eq!(in_excel(&source), [(PASTE, 3, 4)]);

    // Two statements on one line: a finding each.
    let source = module(&["    ActiveCell.Copy: Range(\"B2\").PasteSpecial"]);
    assert_eq!(in_excel(&source), [(ACTIVECELL, 3, 3), (PASTE, 3, 3)]);

    // One statement that is both: one finding of each rule.
    let source = module(&["    ActiveCell.PasteSpecial xlPasteValues"]);
    assert_eq!(in_excel(&source), [(ACTIVECELL, 3, 3), (PASTE, 3, 3)]);

    // Two statements that each call it, on one line.
    let source = module(&["    a.PasteSpecial: b.PasteSpecial"]);
    assert_eq!(in_excel(&source), [(PASTE, 3, 3), (PASTE, 3, 3)]);
}

#[test]
fn a_finding_in_either_branch_of_a_conditional_compilation_block_is_reported() {
    let source = module(&[
        "#If Mac Then",
        "    ActiveCell.Value = 1",
        "#Else",
        "    Selection.PasteSpecial",
        "#End If",
    ]);
    assert_eq!(in_excel(&source), [(ACTIVECELL, 4, 4), (PASTE, 6, 6)]);
}

#[test]
fn in_excel_both_rules_are_run_and_none_is_left_out() {
    assert_eq!(
        told(&both(), Some(Host::Excel), &Rule::ALL),
        (vec![(ACTIVECELL, 3, 3), (PASTE, 4, 4)], vec![])
    );
}

#[test]
fn with_no_host_the_rules_about_excel_are_not_run_and_are_named() {
    assert_eq!(
        told(&both(), None, &Rule::ALL),
        (vec![], ABOUT_EXCEL.to_vec())
    );
}

#[test]
fn in_another_host_the_rules_about_excel_are_not_run_and_are_named() {
    for host in [Host::Word, Host::PowerPoint] {
        assert_eq!(
            told(&both(), Some(host), &Rule::ALL),
            (vec![], ABOUT_EXCEL.to_vec()),
            "{host:?}"
        );
    }
}

#[test]
fn a_rule_about_the_language_is_run_whatever_the_host() {
    let source = "Sub A()\r\n    ActiveCell.Value = 1\r\nEnd Sub\r\n";
    for host in [None, Some(Host::Word), Some(Host::PowerPoint)] {
        assert_eq!(
            told(source, host, &Rule::ALL),
            (
                vec![("option-explicit-missing", 1, 1)],
                ABOUT_EXCEL.to_vec()
            ),
            "{host:?}"
        );
    }
    assert_eq!(
        told(source, Some(Host::Excel), &Rule::ALL),
        (
            vec![("option-explicit-missing", 1, 1), (ACTIVECELL, 2, 2)],
            vec![]
        )
    );
}

#[test]
fn only_a_rule_that_is_wanted_is_named_as_not_run() {
    // Wanted and not run: named, in the order of the rules and once.
    assert_eq!(
        told(
            &both(),
            None,
            &[Rule::CopyPasteSpecial, Rule::CopyPasteSpecial]
        ),
        (vec![], vec![PASTE])
    );
    assert_eq!(
        told(
            &both(),
            None,
            &[Rule::CopyPasteSpecial, Rule::ActivecellUse]
        ),
        (vec![], vec![ACTIVECELL, PASTE])
    );
    // Not wanted: neither run nor named.
    assert_eq!(
        told(&both(), None, &[Rule::IntegerDeclared]),
        (vec![], vec![])
    );
    assert_eq!(told(&both(), None, &[]), (vec![], vec![]));
    // Wanted and run: its findings alone.
    assert_eq!(
        told(&both(), Some(Host::Excel), &[Rule::CopyPasteSpecial]),
        (vec![(PASTE, 4, 4)], vec![])
    );
}

#[test]
fn a_rule_is_about_the_language_or_about_excel() {
    let about_excel: Vec<&str> = Rule::ALL
        .into_iter()
        .filter(|rule| rule.host() == Some(Host::Excel))
        .map(Rule::id)
        .collect();
    assert_eq!(about_excel, ABOUT_EXCEL);
    assert_eq!(Rule::ActivecellUse.about(), "excel");
    assert_eq!(Rule::OptionExplicitMissing.about(), "language");
    assert_eq!(Rule::OptionExplicitMissing.host(), None);
}

#[test]
fn a_host_is_named_as_the_command_line_writes_it() {
    assert_eq!(Host::named("excel"), Some(Host::Excel));
    assert_eq!(Host::Excel.as_str(), "excel");
    assert_eq!(Host::named("Excel"), None);
    assert_eq!(Host::named("outlook"), None);
}
