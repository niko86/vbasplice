//! The proof in Excel that the select rewrites hold in a merged area (#112,
//! ADR-0008): for each case, the macro as written and the macro `rewrite`
//! gives for it, under both select rules, must leave equal workbook states.
//! Each macro makes its own merged area before the select, so the claim
//! proved is that after a select of a cell `X`, `X.MergeArea` stands for
//! `Selection` and `X.MergeArea.Cells(1, 1)` for `ActiveCell`, where the cell
//! is merged. The harness is `tests/support/proof.rs`.
//!
//! The other side of each case is not written here: it is built at run time
//! from what the language layer's rewrite gives for the written side, with
//! the facts of the project the side is written into. The test that runs
//! everywhere holds each case's outcomes and its rewritten text as literals,
//! so that the proof is known to exercise real rewrites, through a merged
//! area, and not sources given back as they were.
//!
//! The run drives Excel, so it is ignored, and skips absent
//! `VBASPLICE_PROBE`, before writing or asking anything.

mod support;

use support::proof::{Case, Expect, facts, prove, sources};
use vbasplice::language::{self, Host, ModuleKind, Rule};

/// Each case: its name, `Module1` as written, and `Module1` as the rewrite
/// gives it, written out by hand. The first body line of each is line 4, and
/// every case runs on one sheet, `Data`.
const CASES: [(&str, &str, &str); 6] = [
    (
        "activecell-after-a-select-of-a-cell-not-the-top-left",
        "Option Explicit\n\nSub Macro()\n    Range(\"B2:C3\").Merge\n    Range(\"C3\").Select\n    \
         ActiveCell.Value = 1\n    Range(\"E5\").Select\nEnd Sub\n",
        "Option Explicit\n\nSub Macro()\n    Range(\"B2:C3\").Merge\n    \
         Range(\"C3\").MergeArea.Cells(1, 1).Value = 1\n    Range(\"E5\").Select\nEnd Sub\n",
    ),
    (
        "selection-value-after-a-select-of-a-cell-not-the-top-left",
        "Option Explicit\n\nSub Macro()\n    Range(\"B2:C3\").Merge\n    Range(\"C3\").Select\n    \
         Selection.Value = 1\n    Range(\"E5\").Select\nEnd Sub\n",
        "Option Explicit\n\nSub Macro()\n    Range(\"B2:C3\").Merge\n    \
         Range(\"C3\").MergeArea.Value = 1\n    Range(\"E5\").Select\nEnd Sub\n",
    ),
    (
        "selection-clearcontents-after-a-select-of-the-top-left",
        "Option Explicit\n\nSub Macro()\n    Range(\"B2:C3\").Merge\n    Range(\"B2\").Value = 9\n    \
         Range(\"B2\").Select\n    Selection.ClearContents\n    Range(\"E5\").Select\nEnd Sub\n",
        "Option Explicit\n\nSub Macro()\n    Range(\"B2:C3\").Merge\n    Range(\"B2\").Value = 9\n    \
         Range(\"B2\").MergeArea.ClearContents\n    Range(\"E5\").Select\nEnd Sub\n",
    ),
    (
        "selection-clearcontents-after-a-select-of-another-cell",
        "Option Explicit\n\nSub Macro()\n    Range(\"B2:C3\").Merge\n    Range(\"B2\").Value = 9\n    \
         Range(\"C3\").Select\n    Selection.ClearContents\n    Range(\"E5\").Select\nEnd Sub\n",
        "Option Explicit\n\nSub Macro()\n    Range(\"B2:C3\").Merge\n    Range(\"B2\").Value = 9\n    \
         Range(\"C3\").MergeArea.ClearContents\n    Range(\"E5\").Select\nEnd Sub\n",
    ),
    (
        "cells-with-an-unchanged-index-landing-in-a-merged-area",
        "Option Explicit\n\nSub Macro()\n    Dim i As Long\n    Range(\"A3:A4\").Merge\n    i = \
         4\n    Cells(i, 1).Select\n    ActiveCell.Value = i * 10\n    Selection.Offset(0, \
         1).Value = i\n    Cells(i + 1, 1).Select\n    ActiveCell.Value = 0\nEnd Sub\n",
        "Option Explicit\n\nSub Macro()\n    Dim i As Long\n    Range(\"A3:A4\").Merge\n    i = \
         4\n    Cells(i, 1).MergeArea.Cells(1, 1).Value = i * 10\n    Cells(i, \
         1).MergeArea.Offset(0, 1).Value = i\n    Cells(i + 1, 1).Select\n    ActiveCell.Value = \
         0\nEnd Sub\n",
    ),
    (
        "with-selection-in-a-merged-area",
        "Option Explicit\n\nSub Macro()\n    Range(\"B2:C3\").Merge\n    Range(\"C2\").Select\n    \
         With Selection\n        .Value = 7\n        .NumberFormat = \"0.00\"\n    End With\n    \
         Range(\"E5\").Select\nEnd Sub\n",
        "Option Explicit\n\nSub Macro()\n    Range(\"B2:C3\").Merge\n    With \
         Range(\"C2\").MergeArea\n        .Value = 7\n        .NumberFormat = \"0.00\"\n    End \
         With\n    Range(\"E5\").Select\nEnd Sub\n",
    ),
];

const SHEETS: &[&str] = &["Data"];

/// What the rewrite gives for `written`, a standard module, in Excel, under
/// both select rules, with the facts of the project it is written into.
fn rewritten(written: &str) -> language::Rewritten {
    language::rewrite(
        written,
        ModuleKind::Standard,
        Some(Host::Excel),
        &[Rule::SelectThenSelection, Rule::SelectThenActivecell],
        &facts(&sources(SHEETS, None, None, written)),
    )
}

#[test]
#[ignore = "drives Excel"]
fn each_macro_and_its_rewrite_leave_equal_workbook_states_in_a_merged_area() {
    let others: Vec<String> = CASES
        .iter()
        .map(|(_, written, _)| rewritten(written).source)
        .collect();
    let cases: Vec<Case> = CASES
        .iter()
        .zip(&others)
        .map(|(&(name, written, _), other)| Case {
            name,
            sheets: SHEETS,
            written,
            other,
            sheet1: None,
            this_workbook: None,
            expect: Expect::Equal,
            holds: &[],
        })
        .collect();
    prove(&cases);
}

/// A finding as its rule, its first line, its last line and its refusal id.
type Outcome = (&'static str, usize, usize, Option<&'static str>);

#[test]
fn each_written_macro_is_rewritten_through_the_merged_area_as_the_proof_expects() {
    let expected: [&[Outcome]; 6] = [
        &[("select-then-activecell", 5, 6, None)],
        &[("select-then-selection", 5, 6, None)],
        &[("select-then-selection", 6, 7, None)],
        &[("select-then-selection", 6, 7, None)],
        &[
            ("select-then-activecell", 7, 8, None),
            ("select-then-activecell", 10, 11, Some("kept-last")),
        ],
        &[("select-then-selection", 5, 6, None)],
    ];
    for ((name, written, other), expected) in CASES.iter().zip(expected) {
        let project = facts(&sources(SHEETS, None, None, written));
        assert!(!project.handles_selection_change, "{name}");
        assert!(!project.handles_sheet_activation, "{name}");
        let back = rewritten(written);
        let outcomes: Vec<Outcome> = back
            .outcomes
            .iter()
            .map(|outcome| {
                (
                    outcome.finding.rule.id(),
                    outcome.finding.first_line,
                    outcome.finding.last_line,
                    outcome.refusal.map(|refusal| refusal.id()),
                )
            })
            .collect();
        assert_eq!(outcomes, expected, "{name}");
        assert_eq!(back.not_run, [], "{name}");
        assert_eq!(back.source, *other, "{name}");
    }
}
