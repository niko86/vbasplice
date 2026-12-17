//! The rewrite of `select-then-activecell` at the language layer's rewrite
//! entry point (#108): a source as a string and the project's facts in, the
//! rewritten source and each finding's outcome out.
//!
//! It is `select-then-selection`'s rewrite, with one edit more: in the
//! stretch, a statement that begins with `ActiveCell` comes to begin with
//! what was selected, where that is a single cell. So the tests here are of
//! that edit and of where it refuses; the conditions the two rules share are
//! `tests/language_rewrite.rs`'s, and each is tried here once.
//!
//! Every expected source is written out whole, by hand. Every source given
//! is also cut into tokens, which must concatenate back to it, and the
//! findings rewritten or refused must be the very findings `lint` gives.

use vbasplice::language::{self, Host, ModuleKind, ProjectFacts, Refusal, Rule};

const SAC: Rule = Rule::SelectThenActivecell;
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

/// [`rewrite_as`] for `rules`, in a standard module of a project that
/// declares only `A` and handles no event.
fn rewrite_for(source: &str, rules: &[Rule]) -> Back {
    rewrite_as(source, ModuleKind::Standard, rules, &facts(&["A"], false))
}

/// [`rewrite_for`] `select-then-activecell` alone.
fn rewrite(source: &str) -> Back {
    rewrite_for(source, &[SAC])
}

/// That `source` comes back byte for byte, with one finding of `rule` on
/// lines 3 to 4 refused as `refusal`.
#[track_caller]
fn refused_as(source: &str, rule: Rule, refusal: &str) {
    assert_eq!(
        rewrite_for(source, &[rule]),
        (source.to_owned(), vec![(rule.id(), 3, 4, Some(refusal))]),
        "{source}"
    );
}

#[test]
fn the_recorders_select_and_activecell_pairs_down_a_column_are_rewritten_but_for_the_last() {
    let source = module(&[
        "    Range(\"B2\").Select",
        "    ActiveCell.FormulaR1C1 = \"=R[-1]C*2\"",
        "    Range(\"B3\").Select",
        "    ActiveCell.FormulaR1C1 = \"=R[-1]C*2\"",
        "    Range(\"B4\").Select",
        "    ActiveCell.FormulaR1C1 = \"=R[-1]C*2\"",
    ]);
    let expected = module(&[
        "    Range(\"B2\").MergeArea.Cells(1, 1).FormulaR1C1 = \"=R[-1]C*2\"",
        "    Range(\"B3\").MergeArea.Cells(1, 1).FormulaR1C1 = \"=R[-1]C*2\"",
        "    Range(\"B4\").Select",
        "    ActiveCell.FormulaR1C1 = \"=R[-1]C*2\"",
    ]);
    assert_eq!(
        rewrite(&source),
        (
            expected,
            vec![
                ("select-then-activecell", 3, 4, None),
                ("select-then-activecell", 5, 6, None),
                ("select-then-activecell", 7, 8, Some("kept-last")),
            ]
        )
    );
}

#[test]
fn every_single_cell_the_rewrite_takes_is_rewritten() {
    for cell in [
        "Range(\"B2\")",
        "Range(\"$B$2\")",
        "Range(\"$B2\")",
        "Range(\"b2\")",
        "Range(\"XFD1048576\")",
        "Cells(2, 2)",
        "Cells(i, 1)",
        "Cells(RowIndex:=2, ColumnIndex:=2)",
        "ws.Cells(2, 2)",
        "Sheets(\"Data\").Range(\"B2\")",
        "Range(\"A1:B9\").Cells(2, 1)",
        "Range(\"B2\").Offset(1, 0)",
        "Cells(2, 2).Offset(1)",
        "Cells(2, 2).Offset(1, 0).Offset(0, 1)",
    ] {
        let source = module(&[
            &format!("    {cell}.Select"),
            "    ActiveCell.Value = 1",
            "    Range(\"Z1\").Select",
        ]);
        let expected = module(&[
            &format!("    {cell}.MergeArea.Cells(1, 1).Value = 1"),
            "    Range(\"Z1\").Select",
        ]);
        assert_eq!(
            rewrite(&source),
            (expected, vec![("select-then-activecell", 3, 4, None)]),
            "{cell}"
        );
    }
}

#[test]
fn with_activecell_becomes_with_the_top_left_cell_of_the_cells_merged_area() {
    let source = module(&[
        "    Range(\"B2\").Select",
        "    With ActiveCell",
        "        .Value = 1",
        "        .Font.Bold = True",
        "    End With",
        "    With ActiveCell.Interior",
        "        .ColorIndex = 6",
        "    End With",
        "    Range(\"C1\").Select",
    ]);
    let expected = module(&[
        "    With Range(\"B2\").MergeArea.Cells(1, 1)",
        "        .Value = 1",
        "        .Font.Bold = True",
        "    End With",
        "    With Range(\"B2\").MergeArea.Cells(1, 1).Interior",
        "        .ColorIndex = 6",
        "    End With",
        "    Range(\"C1\").Select",
    ]);
    assert_eq!(
        rewrite(&source),
        (expected, vec![("select-then-activecell", 3, 4, None)])
    );
}

/// Only a single cell is certainly the active cell: after a select of
/// several, it is whichever Excel makes active, and a defined name may cover
/// many cells.
#[test]
fn a_select_that_is_not_seen_to_be_a_single_cell_refuses_as_unstable_range() {
    for range in [
        "Range(\"A1:B2\")",
        "Range(\"A1:A1\")",
        "Range(\"Total\")",
        "Range(\"A1,B2\")",
        "Range(\"Data!B2\")",
        "Range(\"A1\", \"A1\")",
        "Range(address)",
        "Range(\"B\" & r)",
        "Rows(2)",
        "Columns(\"B:B\")",
        "Cells",
        "Cells(2)",
        "Range(\"B2\").Resize(1, 1)",
        "Range(\"B2\").EntireRow",
        "Range(\"A1:B2\").Offset(1, 0)",
    ] {
        refused_as(
            &module(&[
                &format!("    {range}.Select"),
                "    ActiveCell.Value = 1",
                "    Range(\"Z1\").Select",
            ]),
            SAC,
            "unstable-range",
        );
    }
}

/// `select-then-selection`'s stretch is the same, so a statement on
/// `ActiveCell` in it after a select of several cells refuses it the same
/// way, where it used to refuse as reading active state.
#[test]
fn a_statement_on_activecell_after_a_select_of_several_cells_refuses_either_rule_as_unstable_range()
{
    refused_as(
        &module(&[
            "    Range(\"A1:B2\").Select",
            "    Selection.Copy",
            "    ActiveCell.Value = 1",
            "    Range(\"Z1\").Select",
        ]),
        STS,
        "unstable-range",
    );
    refused_as(
        &module(&[
            "    Range(\"A1:B2\").Select",
            "    ActiveCell.Value = 1",
            "    Selection.Copy",
            "    Range(\"Z1\").Select",
        ]),
        SAC,
        "unstable-range",
    );
}

#[test]
fn a_stretch_mixing_selection_and_activecell_is_rewritten_whole_under_either_rule() {
    let source = module(&[
        "    Range(\"B2\").Select",
        "    Selection.Font.Bold = True",
        "    ActiveCell.Value = 1",
        "    Range(\"C3\").Select",
    ]);
    let expected = module(&[
        "    Range(\"B2\").MergeArea.Font.Bold = True",
        "    Range(\"B2\").MergeArea.Cells(1, 1).Value = 1",
        "    Range(\"C3\").Select",
    ]);
    assert_eq!(
        rewrite_for(&source, &[STS]),
        (expected, vec![("select-then-selection", 3, 4, None)])
    );

    let source = module(&[
        "    Range(\"B2\").Select",
        "    ActiveCell.Value = 1",
        "    Selection.Font.Bold = True",
        "    Range(\"C3\").Select",
    ]);
    let expected = module(&[
        "    Range(\"B2\").MergeArea.Cells(1, 1).Value = 1",
        "    Range(\"B2\").MergeArea.Font.Bold = True",
        "    Range(\"C3\").Select",
    ]);
    assert_eq!(
        rewrite(&source),
        (expected, vec![("select-then-activecell", 3, 4, None)])
    );
}

#[test]
fn both_select_rules_wanted_together_each_rewrite_their_own_findings() {
    let source = module(&[
        "    Range(\"B2\").Select",
        "    ActiveCell.Value = 1",
        "    Range(\"C3\").Select",
        "    Selection.Value = 2",
        "    Cells(4, 4).Select",
        "    ActiveCell.Value = 3",
    ]);
    let expected = module(&[
        "    Range(\"B2\").MergeArea.Cells(1, 1).Value = 1",
        "    Range(\"C3\").MergeArea.Value = 2",
        "    Cells(4, 4).Select",
        "    ActiveCell.Value = 3",
    ]);
    assert_eq!(
        rewrite_for(&source, &[STS, Rule::ActivateThenUnqualified, SAC]),
        (
            expected,
            vec![
                ("select-then-activecell", 3, 4, None),
                ("select-then-selection", 5, 6, None),
                ("select-then-activecell", 7, 8, Some("kept-last")),
            ]
        )
    );
}

/// Only a statement that begins with `ActiveCell` is turned. A cursor walk
/// moves the active cell itself, and `ActiveCell` anywhere else in a
/// statement is read where the rewrite does not reach.
#[test]
fn a_cursor_walk_or_activecell_read_within_a_statement_refuses_as_active_state_read() {
    for between in [
        "    ActiveCell.Offset(1, 0).Range(\"A1\").Select",
        "    ActiveCell.Activate",
        "    x = ActiveCell.Value",
        "    ActiveCell.Value = ActiveCell.Value + 1",
        "    Cells(ActiveCell.Row, 1) = 2",
        "    ok = (ActiveCell.Value > 0)",
        "    Application.ActiveCell.Value = 1",
    ] {
        refused_as(
            &module(&[
                "    Range(\"B2\").Select",
                "    ActiveCell.Value = 1",
                between,
                "    Range(\"Z1\").Select",
            ]),
            SAC,
            "active-state-read",
        );
    }
    // The walk as the select that replaces it: the recorder's way down a
    // column, whose own select is then the last.
    let source = module(&[
        "    Range(\"B2\").Select",
        "    ActiveCell.Value = 1",
        "    ActiveCell.Offset(1, 0).Select",
        "    ActiveCell.Value = 2",
    ]);
    assert_eq!(
        rewrite(&source),
        (
            source.clone(),
            vec![
                ("select-then-activecell", 3, 4, Some("active-state-read")),
                ("select-then-activecell", 5, 6, Some("kept-last")),
            ]
        )
    );
}

#[test]
fn the_last_select_of_its_procedure_is_kept() {
    refused_as(
        &module(&["    Range(\"B2\").Select", "    ActiveCell.Value = 1"]),
        SAC,
        "kept-last",
    );
}

#[test]
fn the_conditions_shared_with_select_then_selection_refuse_it_alike() {
    let lines = |between: &'static str| -> String {
        module(&[
            "    Range(\"B2\").Select",
            "    ActiveCell.Value = 1",
            between,
            "    Range(\"Z1\").Select",
        ])
    };
    let none = facts(&["A", "Tidy"], false);
    for (between, refusal) in [
        ("    Next", "control-flow"),
        ("    Tidy", "call"),
        ("    On Error Resume Next", "resume-next-in-force"),
    ] {
        let source = lines(between);
        assert_eq!(
            rewrite_as(&source, ModuleKind::Standard, &[SAC], &none),
            (
                source.clone(),
                vec![("select-then-activecell", 3, 4, Some(refusal))]
            ),
            "{between}"
        );
    }
    let source = lines("    n = 1");
    let handler = ProjectFacts {
        handles_selection_change: true,
        ..facts(&["A"], false)
    };
    assert_eq!(
        rewrite_as(&source, ModuleKind::Standard, &[SAC], &handler),
        (
            source.clone(),
            vec![("select-then-activecell", 3, 4, Some("event-handler"))]
        )
    );
    // A sheet's activation handler cannot fire on a range's select.
    let activation = ProjectFacts {
        handles_sheet_activation: true,
        ..facts(&["A"], false)
    };
    assert_eq!(
        rewrite_as(&source, ModuleKind::Standard, &[SAC], &activation).1,
        [("select-then-activecell", 3, 4, None)]
    );
    assert_eq!(
        rewrite_as(&source, ModuleKind::Document, &[SAC], &facts(&["A"], false)),
        (
            source.clone(),
            vec![("select-then-activecell", 3, 4, Some("document-module"))]
        )
    );
}

#[test]
fn a_source_with_no_finding_of_the_rule_comes_back_byte_for_byte() {
    for source in [
        "",
        "Sub A()\r\n    ActiveCell.Value = 1\r\nEnd Sub",
        "Sub A()\r\n    Range(\"B2\").Select\r\n    x = ActiveCell.Value\r\n    \
         Range(\"B3\").Select\r\nEnd Sub\r\n",
        "Sub A()\r\n    Sheets(\"Data\").Select\r\n    ActiveCell.Value = 1\r\n    \
         Range(\"B3\").Select\r\nEnd Sub\r\n",
        "Sub A()\r\n    Range(\"B2\").Select\r\n    Selection.Value = 1\r\n    \
         Range(\"B3\").Select\r\nEnd Sub\r\n",
    ] {
        assert_eq!(rewrite(source), (source.to_owned(), vec![]), "{source}");
    }
}

#[test]
fn outside_excel_the_rule_is_not_run_and_the_source_comes_back_byte_for_byte() {
    let source = module(&[
        "    Range(\"B2\").Select",
        "    ActiveCell.Value = 1",
        "    Range(\"B3\").Select",
    ]);
    for host in [Some(Host::Word), Some(Host::PowerPoint), None] {
        let rewritten = language::rewrite(
            &source,
            ModuleKind::Standard,
            host,
            &[SAC],
            &facts(&[], false),
        );
        assert_eq!(rewritten.source, source);
        assert_eq!(rewritten.outcomes, []);
        assert_eq!(rewritten.not_run, [SAC]);
    }
}
