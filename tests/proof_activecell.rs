//! The proof in Excel of `select-then-activecell`'s rewrite (#108): for each
//! case, the macro as written and the macro `rewrite` gives for it must
//! leave equal workbook states. The claim proved is that a single cell's
//! select makes that cell the active cell, so that a statement on
//! `ActiveCell` after it may name the cell instead. The harness is
//! `tests/support/proof.rs`.
//!
//! The other side of each case is not written here: it is built at run time
//! from what the language layer's rewrite gives for the written side, for
//! `select-then-activecell` alone, with the facts of the project the side is
//! written into. So the proof is of the rewrite as it is, and the test that
//! runs everywhere holds those facts and which of each written side's
//! findings are rewritten, so that the proof is known to exercise real
//! rewrites and not sources given back as they were.
//!
//! The run drives Excel, so it is ignored, and skips absent
//! `VBASPLICE_PROBE`, before writing or asking anything.

mod support;

use support::proof::{Case, Expect, facts, prove, sources};
use vbasplice::language::{self, Host, ModuleKind, Rule};

/// Each case: its name, its sheets, and `Module1` as written. The first
/// body line of each is line 4.
const WRITTEN: [(&str, &[&str], &str); 5] = [
    (
        "activecell-formula-down-a-column",
        &["Data"],
        "Option Explicit\n\nSub Macro()\n    Range(\"B1\").Value = 3\n    Range(\"B2\").Select\n    \
         ActiveCell.FormulaR1C1 = \"=R[-1]C*2\"\n    Range(\"B3\").Select\n    \
         ActiveCell.FormulaR1C1 = \"=R[-1]C*2\"\n    Range(\"B4\").Select\n    \
         ActiveCell.FormulaR1C1 = \"=R[-1]C*2\"\nEnd Sub\n",
    ),
    (
        "with-activecell",
        &["Data"],
        "Option Explicit\n\nSub Macro()\n    Range(\"C2\").Select\n    With ActiveCell\n        \
         .Value = 7\n        .NumberFormat = \"0.00\"\n    End With\n    \
         Range(\"D4\").Select\nEnd Sub\n",
    ),
    (
        "selection-and-activecell-mixed",
        &["Data"],
        "Option Explicit\n\nSub Macro()\n    Range(\"A1\").Value = 4\n    Range(\"A2\").Select\n    \
         ActiveCell.Formula = \"=A1+1\"\n    Selection.Offset(0, 1).Value = 5\n    \
         ActiveCell.Offset(0, 2).Formula = \"=B2*2\"\n    Range(\"E5\").Select\nEnd Sub\n",
    ),
    (
        "cells-with-an-unchanged-index",
        &["Data"],
        "Option Explicit\n\nSub Macro()\n    Dim i As Long\n    i = 3\n    Cells(i, 1).Select\n    \
         ActiveCell.Value = i * 10\n    ActiveCell.Offset(0, 1).Value = i\n    Cells(i + 1, \
         1).Select\n    ActiveCell.Value = 0\nEnd Sub\n",
    ),
    (
        "offset-select",
        &["Data"],
        "Option Explicit\n\nSub Macro()\n    Range(\"B2\").Offset(1, 0).Select\n    \
         ActiveCell.Value = \"below\"\n    Range(\"F6\").Select\nEnd Sub\n",
    ),
];

/// What the rewrite gives for `written`, a standard module, in Excel, with
/// the facts of the project it is written into.
fn rewritten(sheets: &[&str], written: &str) -> language::Rewritten {
    language::rewrite(
        written,
        ModuleKind::Standard,
        Some(Host::Excel),
        &[Rule::SelectThenActivecell],
        &facts(&sources(sheets, None, None, written)),
    )
}

#[test]
#[ignore = "drives Excel"]
fn each_macro_and_its_rewrite_leave_equal_workbook_states() {
    let others: Vec<String> = WRITTEN
        .iter()
        .map(|(_, sheets, written)| rewritten(sheets, written).source)
        .collect();
    let cases: Vec<Case> = WRITTEN
        .iter()
        .zip(&others)
        .map(|(&(name, sheets, written), other)| Case {
            name,
            sheets,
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

#[test]
fn each_written_macro_has_its_findings_rewritten_or_refused_as_the_proof_expects() {
    // Each finding's first line, last line and refusal id.
    let expected: [&[(usize, usize, Option<&str>)]; 5] = [
        &[(5, 6, None), (7, 8, None), (9, 10, Some("kept-last"))],
        &[(4, 5, None)],
        &[(5, 6, None)],
        &[(6, 7, None), (9, 10, Some("kept-last"))],
        &[(4, 5, None)],
    ];
    for ((name, sheets, written), expected) in WRITTEN.iter().zip(expected) {
        let project = facts(&sources(sheets, None, None, written));
        assert!(!project.handles_selection_change, "{name}");
        assert!(!project.handles_sheet_activation, "{name}");
        let back = rewritten(sheets, written);
        let outcomes: Vec<(usize, usize, Option<&str>)> = back
            .outcomes
            .iter()
            .map(|outcome| {
                (
                    outcome.finding.first_line,
                    outcome.finding.last_line,
                    outcome.refusal.map(|refusal| refusal.id()),
                )
            })
            .collect();
        assert_eq!(outcomes, expected, "{name}");
        assert_eq!(back.not_run, [], "{name}");
        assert_ne!(back.source, *written, "{name}: the proof needs a rewrite");
        assert!(back.source.contains("\nSub Macro()\n"), "{name}");
    }
}

/// The mixed case's rewrite, written out by hand: both kinds of statement
/// in the stretch name the cell, under `select-then-activecell` alone.
#[test]
fn the_mixed_case_is_rewritten_whole() {
    let (_, sheets, written) = WRITTEN[2];
    assert_eq!(
        rewritten(sheets, written).source,
        "Option Explicit\n\nSub Macro()\n    Range(\"A1\").Value = 4\n    \
         Range(\"A2\").MergeArea.Cells(1, 1).Formula = \"=A1+1\"\n    \
         Range(\"A2\").MergeArea.Offset(0, 1).Value = 5\n    \
         Range(\"A2\").MergeArea.Cells(1, 1).Offset(0, 2).Formula = \"=B2*2\"\n    \
         Range(\"E5\").Select\nEnd Sub\n"
    );
}
