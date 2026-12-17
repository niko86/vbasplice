//! The select rewrites through a merged area (#112, ADR-0008), at the
//! language layer's rewrite entry point: a source as a string and the
//! project's facts in, the rewritten source and each finding's outcome out.
//!
//! After a select of a single cell `X`, `Selection` is `X`'s merged area and
//! `ActiveCell` that area's top-left cell, whether or not the cell is merged,
//! since a cell that is not merged is its own merged area. So both select
//! rules name `X.MergeArea` where the stretch wrote `Selection`, and
//! `X.MergeArea.Cells(1, 1)` where it wrote `ActiveCell`. Where `X` is not
//! seen to be a single cell, Excel may widen the selection over a merged
//! area, and no expression names what it widens to: the finding refuses as
//! `not-single-cell`.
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

/// What the rewrite gives back for `source`, a standard module, in Excel,
/// with `rules` wanted, in a project that declares only `A` and handles no
/// event.
///
/// The findings must be `lint`'s for those rules, in its order, and no rule
/// may be named as not run.
fn rewrite(source: &str, rules: &[Rule]) -> Back {
    assert_eq!(language::tokens(source).concat(), source);
    let facts = ProjectFacts {
        procedures: vec!["A".to_owned()],
        handles_selection_change: false,
        handles_sheet_activation: false,
    };
    let rewritten = language::rewrite(
        source,
        ModuleKind::Standard,
        Some(Host::Excel),
        rules,
        &facts,
    );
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

/// That `source` comes back byte for byte under `rule`, with one finding of
/// it on lines 3 to 4 refused as `refusal`.
#[track_caller]
fn refused(source: &str, rule: Rule, refusal: &str) {
    assert_eq!(
        rewrite(source, &[rule]),
        (source.to_owned(), vec![(rule.id(), 3, 4, Some(refusal))]),
        "{source}"
    );
}

/// The four edits, each once in one stretch: `Selection` and `ActiveCell`
/// at a statement's start, and after a `With` there. Either rule's finding
/// is the select on line 3, so the stretch is rewritten whole under each.
#[test]
fn each_of_the_four_edits_names_the_cells_merged_area_under_either_select_rule() {
    let body = [
        "    Selection.Value = 1",
        "    ActiveCell.Font.Bold = True",
        "    With Selection",
        "        .Interior.ColorIndex = 6",
        "    End With",
        "    With ActiveCell",
        "        .NumberFormat = \"0.00\"",
        "    End With",
    ];
    let edited = [
        "    Range(\"C3\").MergeArea.Value = 1",
        "    Range(\"C3\").MergeArea.Cells(1, 1).Font.Bold = True",
        "    With Range(\"C3\").MergeArea",
        "        .Interior.ColorIndex = 6",
        "    End With",
        "    With Range(\"C3\").MergeArea.Cells(1, 1)",
        "        .NumberFormat = \"0.00\"",
        "    End With",
    ];
    // Under select-then-selection the second statement is on Selection;
    // under select-then-activecell, on ActiveCell: the first two swap.
    for (rule, order) in [(STS, [0, 1]), (SAC, [1, 0])] {
        let mut lines = vec!["    Range(\"C3\").Select"];
        let mut expected = Vec::new();
        for at in order {
            lines.push(body[at]);
            expected.push(edited[at]);
        }
        lines.extend(&body[2..]);
        expected.extend(&edited[2..]);
        lines.push("    Range(\"E5\").Select");
        expected.push("    Range(\"E5\").Select");
        assert_eq!(
            rewrite(&module(&lines), &[rule]),
            (module(&expected), vec![(rule.id(), 3, 4, None)]),
            "{}",
            rule.id()
        );
    }
}

/// What comes after `Selection` or `ActiveCell` follows the edit, so an
/// offset moves from what was selected, or from what was active, as before:
/// the edit is at the statement's first name and nowhere else.
#[test]
fn an_offset_or_any_member_after_selection_or_activecell_follows_the_edit() {
    let source = module(&[
        "    Range(\"B2\").Select",
        "    ActiveCell.Offset(1, 0).Value = 1",
        "    Selection.Offset(0, 1).Value = 2",
        "    ActiveCell.Offset(1, 0).Range(\"A1\").Value = 3",
        "    With Selection.Offset(2, 2)",
        "        .Value = 4",
        "    End With",
        "    Range(\"E5\").Select",
    ]);
    let expected = module(&[
        "    Range(\"B2\").MergeArea.Cells(1, 1).Offset(1, 0).Value = 1",
        "    Range(\"B2\").MergeArea.Offset(0, 1).Value = 2",
        "    Range(\"B2\").MergeArea.Cells(1, 1).Offset(1, 0).Range(\"A1\").Value = 3",
        "    With Range(\"B2\").MergeArea.Offset(2, 2)",
        "        .Value = 4",
        "    End With",
        "    Range(\"E5\").Select",
    ]);
    assert_eq!(
        rewrite(&source, &[SAC]),
        (expected, vec![(SAC.id(), 3, 4, None)])
    );
}

/// The loops' commonest select: `Cells(i, 1)` with `i` assigned before the
/// select and not in the stretch.
#[test]
fn cells_with_an_index_the_stretch_does_not_assign_names_its_merged_area() {
    let source = module(&[
        "    Cells(i, 1).Select",
        "    Selection.Value = i",
        "    ActiveCell.Offset(0, 1).Value = 0",
        "    Cells(i + 1, 1).Select",
    ]);
    let expected = module(&[
        "    Cells(i, 1).MergeArea.Value = i",
        "    Cells(i, 1).MergeArea.Cells(1, 1).Offset(0, 1).Value = 0",
        "    Cells(i + 1, 1).Select",
    ]);
    assert_eq!(
        rewrite(&source, &[STS, SAC]),
        (expected, vec![(STS.id(), 3, 4, None)])
    );
}

/// What is selected and is not seen to be a single cell: several cells,
/// rows, columns, a range widened, a defined name, an address on another
/// sheet, and a range built from a variable. Each is seen to be a range, so
/// `unstable-range` lets it through.
const NOT_SINGLE_CELLS: [&str; 18] = [
    "Range(\"A1:B5\")",
    "Range(\"A1:A1\")",
    "Range(\"A1,B2\")",
    "Range(\"A1\", \"A1\")",
    "Rows(2)",
    "Rows(\"4:4\")",
    "Columns(\"B:C\")",
    "Cells",
    "Cells(2)",
    "Range(\"B2\").EntireRow",
    "Range(\"B2\").EntireColumn",
    "Range(\"B2\").Resize(2, 2)",
    "Range(\"B2\").Resize(1, 1)",
    "Range(\"A1:B2\").Offset(1, 0)",
    "Range(\"Total\")",
    "Range(\"Data!B2\")",
    "Range(address)",
    "Range(\"B\" & r)",
];

#[test]
fn a_select_not_seen_to_be_a_single_cell_refuses_either_rule_as_not_single_cell() {
    for range in NOT_SINGLE_CELLS {
        for (rule, on) in [
            (STS, "    Selection.Value = 1"),
            (SAC, "    ActiveCell.Value = 1"),
        ] {
            refused(
                &module(&[
                    &format!("    {range}.Select"),
                    on,
                    "    Range(\"Z1\").Select",
                ]),
                rule,
                "not-single-cell",
            );
        }
    }
}

/// Before #112 a statement on `ActiveCell` after a select of several cells
/// refused either rule as `unstable-range`: the active cell was not seen to
/// be what was selected. That is now the same cause as any other select of
/// several cells, so it has the same id.
#[test]
fn a_statement_on_activecell_after_a_select_of_several_cells_refuses_either_rule_as_not_single_cell()
 {
    refused(
        &module(&[
            "    Range(\"A1:B2\").Select",
            "    Selection.Copy",
            "    ActiveCell.Value = 1",
            "    Range(\"Z1\").Select",
        ]),
        STS,
        "not-single-cell",
    );
    refused(
        &module(&[
            "    Range(\"A1:B2\").Select",
            "    ActiveCell.Value = 1",
            "    Selection.Copy",
            "    Range(\"Z1\").Select",
        ]),
        SAC,
        "not-single-cell",
    );
}

/// `not-single-cell` comes right after `unstable-range`: a select that fails
/// both names `unstable-range`, and one that is not a single cell names
/// `not-single-cell` over a document module or a sheet's activation.
#[test]
fn not_single_cell_comes_after_unstable_range_and_before_document_module_and_sheet_activation() {
    for (select, between) in [
        ("    Range(\"B\" & r).Select", "    r = r + 1"),
        ("    ws.UsedRange.Select", "    n = 1"),
        ("    ActiveSheet.Range(\"A1:B2\").Select", "    n = 1"),
    ] {
        for (rule, on) in [(STS, "    Selection.Copy"), (SAC, "    ActiveCell.Copy")] {
            refused(
                &module(&[select, on, between, "    Range(\"Z1\").Select"]),
                rule,
                "unstable-range",
            );
        }
    }
    let source = module(&[
        "    Range(\"A1:B2\").Select",
        "    Selection.Copy",
        "    Sheets(\"Data\").Select",
        "    Range(\"Z1\").Select",
    ]);
    refused(&source, STS, "not-single-cell");
    let back = language::rewrite(
        &source,
        ModuleKind::Document,
        Some(Host::Excel),
        &[STS],
        &ProjectFacts::default(),
    );
    assert_eq!(back.source, source);
    assert_eq!(back.outcomes[0].refusal, Some(Refusal::NotSingleCell));
}
