//! The proof in Excel of `select-then-selection`'s rewrite (#97, #95): for
//! each case, the macro as written and the macro `rewrite` gives for it must
//! leave equal workbook states. The harness is `tests/support/proof.rs`.
//!
//! The other side of each case is not written here: it is built at run time
//! from what the language layer's rewrite gives for the written side, with
//! the facts of the project the side is written into. So the proof is of the
//! rewrite as it is, and the test that runs everywhere holds those facts and
//! which of each written side's findings are rewritten, so that the proof is
//! known to exercise real rewrites and not sources given back as they were.
//!
//! The run drives Excel, so it is ignored, and skips absent
//! `VBASPLICE_PROBE`, before writing or asking anything.

mod support;

use support::proof::{Case, Expect, facts, prove, sources};
use vbasplice::language::{self, Host, ModuleKind, Rule};

/// `Sheet1`'s source for the case whose handler a range's select must not
/// fire (ADR-0007): it appends each activation and deactivation of `Data` to
/// its `E1`, with events off while it writes, so that its own write is not
/// one. The harness's own activations fire it, so it is seen to run.
const ACTIVATE_HANDLER: &str = "Option Explicit\n\nPrivate Sub Worksheet_Activate()\n    \
                                Mark \"activate\"\nEnd Sub\n\nPrivate Sub \
                                Worksheet_Deactivate()\n    Mark \"deactivate\"\nEnd \
                                Sub\n\nPrivate Sub Mark(ByVal what As String)\n    \
                                Application.EnableEvents = False\n    Me.Range(\"E1\").Value = \
                                Me.Range(\"E1\").Value & what & \";\"\n    \
                                Application.EnableEvents = True\nEnd Sub\n";

/// Each case: its name, its sheets, `Sheet1`'s source where it gives one,
/// and `Module1` as written. The first body line of each is line 4.
///
/// Each selects a single cell, since a select of several cells is refused
/// (ADR-0008): `with-selection` selected `A1:B2` and `rows-insert` row 2
/// before #112, and each now selects one cell for the same statements.
const WRITTEN: [(&str, &[&str], Option<&str>, &str); 6] = [
    (
        "with-selection",
        &["Data"],
        None,
        "Option Explicit\n\nSub Macro()\n    Range(\"B2\").Select\n    With Selection\n        \
         .Value = 7\n        .NumberFormat = \"0.00\"\n    End With\n    Range(\"D4\").Select\nEnd \
         Sub\n",
    ),
    (
        "formula-through-selection",
        &["Data"],
        None,
        "Option Explicit\n\nSub Macro()\n    Range(\"A1\").Value = 2\n    Range(\"A2\").Value = \
         0\n    Range(\"A3\").Select\n    Selection.Formula = \"=A1+A1\"\n    \
         Range(\"B3\").Select\n    Selection.Formula = \"=A1/A2\"\n    Range(\"C3\").Select\nEnd \
         Sub\n",
    ),
    (
        "chain-kept-last",
        &["Data"],
        None,
        "Option Explicit\n\nSub Macro()\n    Range(\"A1\").Select\n    Selection.Value = 1\n    \
         Cells(2, 1).Select\n    Selection.Value = 2\n    Range(\"A3\").Select\n    \
         Selection.Value = 3\nEnd Sub\n",
    ),
    (
        "rows-insert",
        &["Data"],
        None,
        "Option Explicit\n\nSub Macro()\n    Range(\"A1\").Value = \"a\"\n    Range(\"A2\").Value \
         = \"b\"\n    Range(\"A2\").Select\n    Selection.Insert Shift:=xlDown\n    \
         Selection.Cells(1, 1).Value = \"new\"\n    Range(\"A1\").Select\nEnd Sub\n",
    ),
    (
        "cut-with-destination",
        &["Data"],
        None,
        "Option Explicit\n\nSub Macro()\n    Range(\"A1\").Value = 5\n    Range(\"A1\").Select\n    \
         Selection.Cut Destination:=Range(\"C1\")\n    Selection.Value = 6\n    \
         Range(\"E1\").Select\nEnd Sub\n",
    ),
    (
        "activate-handler-beside-select",
        &["Data", "Other"],
        Some(ACTIVATE_HANDLER),
        "Option Explicit\n\nSub Macro()\n    Range(\"A1\").Select\n    Selection.Value = 1\n    \
         Range(\"B2\").Select\n    Selection.Value = 2\n    Range(\"C3\").Select\nEnd Sub\n",
    ),
];

/// Whether the project a side of the case is written into handles a
/// selection change, and whether a sheet's activation.
fn handles(sheets: &[&str], sheet1: Option<&str>, written: &str) -> (bool, bool) {
    let facts = facts(&sources(sheets, None, sheet1, written));
    (
        facts.handles_selection_change,
        facts.handles_sheet_activation,
    )
}

/// What the rewrite gives for `written`, a standard module, in Excel, with
/// the facts of the project it is written into.
fn rewritten(sheets: &[&str], sheet1: Option<&str>, written: &str) -> language::Rewritten {
    language::rewrite(
        written,
        ModuleKind::Standard,
        Some(Host::Excel),
        &[Rule::SelectThenSelection],
        &facts(&sources(sheets, None, sheet1, written)),
    )
}

#[test]
#[ignore = "drives Excel"]
fn each_macro_and_its_rewrite_leave_equal_workbook_states() {
    let others: Vec<String> = WRITTEN
        .iter()
        .map(|(_, sheets, sheet1, written)| rewritten(sheets, *sheet1, written).source)
        .collect();
    let cases: Vec<Case> = WRITTEN
        .iter()
        .zip(&others)
        .map(|(&(name, sheets, sheet1, written), other)| Case {
            name,
            sheets,
            written,
            other,
            sheet1,
            this_workbook: None,
            expect: Expect::Equal,
            holds: &[],
        })
        .collect();
    prove(&cases);
}

/// Whether a side's project handles a selection change and a sheet's
/// activation, and each finding's first line, last line and refusal id.
type Expected = (
    (bool, bool),
    &'static [(usize, usize, Option<&'static str>)],
);

#[test]
fn each_written_macro_has_its_findings_rewritten_or_refused_as_the_proof_expects() {
    // Whether the project handles a selection change and a sheet's
    // activation, and each finding's outcome.
    let expected: [Expected; 6] = [
        ((false, false), &[(4, 5, None)]),
        ((false, false), &[(6, 7, None), (8, 9, None)]),
        (
            (false, false),
            &[(4, 5, None), (6, 7, None), (8, 9, Some("kept-last"))],
        ),
        ((false, false), &[(6, 7, None)]),
        ((false, false), &[(5, 6, None)]),
        ((false, true), &[(4, 5, None), (6, 7, None)]),
    ];
    for ((name, sheets, sheet1, written), (handled, expected)) in WRITTEN.iter().zip(expected) {
        assert_eq!(handles(sheets, *sheet1, written), handled, "{name}");
        let back = rewritten(sheets, *sheet1, written);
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

/// The two cases that select one cell since #112, rewritten, written out by
/// hand: each statement on `Selection` names the cell's merged area.
#[test]
fn the_cases_that_now_select_one_cell_are_rewritten_through_its_merged_area() {
    for (at, expected) in [
        (
            0,
            "Option Explicit\n\nSub Macro()\n    With Range(\"B2\").MergeArea\n        .Value = \
             7\n        .NumberFormat = \"0.00\"\n    End With\n    Range(\"D4\").Select\nEnd \
             Sub\n",
        ),
        (
            3,
            "Option Explicit\n\nSub Macro()\n    Range(\"A1\").Value = \"a\"\n    \
             Range(\"A2\").Value = \"b\"\n    Range(\"A2\").MergeArea.Insert Shift:=xlDown\n    \
             Range(\"A2\").MergeArea.Cells(1, 1).Value = \"new\"\n    Range(\"A1\").Select\nEnd \
             Sub\n",
        ),
    ] {
        let (name, sheets, sheet1, written) = WRITTEN[at];
        assert_eq!(
            rewritten(sheets, sheet1, written).source,
            expected,
            "{name}"
        );
    }
}
