//! The proof in Excel of `select-then-selection`'s rewrite (#97, #95): for
//! each case, the macro as written and the macro `rewrite` gives for it must
//! leave equal workbook states. The harness is `tests/support/proof.rs`.
//!
//! The other side of each case is not written here: it is built at run time
//! from what the language layer's rewrite gives for the written side, in a
//! project that declares only `Macro` and handles no event. So the proof is
//! of the rewrite as it is, and the test that runs everywhere holds which of
//! each written side's findings are rewritten, so that the proof is known to
//! exercise real rewrites and not sources given back as they were.
//!
//! The run drives Excel, so it is ignored, and skips absent
//! `VBASPLICE_PROBE`, before writing or asking anything.

mod support;

use support::proof::{Case, Expect, prove};
use vbasplice::language::{self, Host, ModuleKind, ProjectFacts, Rule};

/// Each case: its name, its sheets, and `Module1` as written. The first
/// body line of each is line 4.
const WRITTEN: [(&str, &[&str], &str); 5] = [
    (
        "with-selection",
        &["Data"],
        "Option Explicit\n\nSub Macro()\n    Range(\"A1:B2\").Select\n    With Selection\n        \
         .Value = 7\n        .NumberFormat = \"0.00\"\n    End With\n    Range(\"D4\").Select\nEnd \
         Sub\n",
    ),
    (
        "formula-through-selection",
        &["Data"],
        "Option Explicit\n\nSub Macro()\n    Range(\"A1\").Value = 2\n    Range(\"A2\").Value = \
         0\n    Range(\"A3\").Select\n    Selection.Formula = \"=A1+A1\"\n    \
         Range(\"B3\").Select\n    Selection.Formula = \"=A1/A2\"\n    Range(\"C3\").Select\nEnd \
         Sub\n",
    ),
    (
        "chain-kept-last",
        &["Data"],
        "Option Explicit\n\nSub Macro()\n    Range(\"A1\").Select\n    Selection.Value = 1\n    \
         Cells(2, 1).Select\n    Selection.Value = 2\n    Range(\"A3\").Select\n    \
         Selection.Value = 3\nEnd Sub\n",
    ),
    (
        "rows-insert",
        &["Data"],
        "Option Explicit\n\nSub Macro()\n    Range(\"A1\").Value = \"a\"\n    Range(\"A2\").Value \
         = \"b\"\n    Rows(\"2:2\").Select\n    Selection.Insert Shift:=xlDown\n    \
         Selection.Cells(1, 1).Value = \"new\"\n    Range(\"A1\").Select\nEnd Sub\n",
    ),
    (
        "cut-with-destination",
        &["Data"],
        "Option Explicit\n\nSub Macro()\n    Range(\"A1\").Value = 5\n    Range(\"A1\").Select\n    \
         Selection.Cut Destination:=Range(\"C1\")\n    Selection.Value = 6\n    \
         Range(\"E1\").Select\nEnd Sub\n",
    ),
];

/// What the rewrite gives for `written`, in Excel, in a project that
/// declares only `Macro` and handles no event.
fn rewritten(written: &str) -> language::Rewritten {
    let facts = ProjectFacts {
        procedures: vec!["Macro".to_owned()],
        handles_selection_change: false,
        handles_sheet_activation: false,
    };
    language::rewrite(
        written,
        ModuleKind::Standard,
        Some(Host::Excel),
        &[Rule::SelectThenSelection],
        &facts,
    )
}

#[test]
#[ignore = "drives Excel"]
fn each_macro_and_its_rewrite_leave_equal_workbook_states() {
    let others: Vec<String> = WRITTEN
        .iter()
        .map(|(_, _, written)| rewritten(written).source)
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
            expect: Expect::Equal,
            holds: &[],
        })
        .collect();
    prove(&cases);
}

#[test]
fn each_written_macro_has_its_findings_rewritten_or_refused_as_the_proof_expects() {
    let expected: [&[(usize, usize, Option<&str>)]; 5] = [
        &[(4, 5, None)],
        &[(6, 7, None), (8, 9, None)],
        &[(4, 5, None), (6, 7, None), (8, 9, Some("kept-last"))],
        &[(6, 7, None)],
        &[(5, 6, None)],
    ];
    for ((name, _, written), expected) in WRITTEN.iter().zip(expected) {
        let back = rewritten(written);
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
