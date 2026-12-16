//! The proof in Excel of `activate-then-unqualified`'s rewrite (#98, #95):
//! for each case, the macro as written and the macro `rewrite` gives for it
//! must leave equal workbook states. The harness is `tests/support/proof.rs`.
//!
//! The other side of each case is not written here: it is built at run time
//! from what the language layer's rewrite gives for the written side, in a
//! procedural module, with the facts of a project of that `Module1` and the
//! case's `Sheet1`. So the proof is of the rewrite as it is, and the test
//! that runs everywhere holds which of each written side's findings are
//! rewritten, so that the proof is known to exercise real rewrites and not
//! sources given back as they were.
//!
//! The run drives Excel, so it is ignored, and skips absent
//! `VBASPLICE_PROBE`, before writing or asking anything.

mod support;

use support::fixture::{Package, projects};
use support::proof::{Case, Expect, SHEET1, prove, write_with_sheet1};
use vbasplice::language::{self, Host, ModuleKind, ProjectFacts, Rule};

/// `Sheet1`'s source for the case whose handler must fire either way: it
/// appends the address of every change to `Data` to `E1`, with events off
/// while it writes, so that its own write is not one. `Worksheet_Change` is
/// no selection or sheet-activation event, so it refuses nothing.
const CHANGE_HANDLER: &str = "Option Explicit\n\nPrivate Sub Worksheet_Change(ByVal Target As \
                              Range)\n    Application.EnableEvents = False\n    \
                              Me.Range(\"E1\").Value = Me.Range(\"E1\").Value & \
                              Target.Address(False, False) & \";\"\n    \
                              Application.EnableEvents = True\nEnd Sub\n";

/// Each case: its name, its sheets, `Sheet1`'s source where it gives one,
/// and `Module1` as written. The first body line of each is line 4.
const WRITTEN: [(&str, &[&str], Option<&str>, &str); 4] = [
    (
        "five-bare-forms",
        &["Data", "Other"],
        None,
        "Option Explicit\n\nSub Macro()\n    Sheets(\"Other\").Activate\n    Range(\"A1\").Value = \
         1\n    Cells(2, 1).Value = 2\n    Range(\"D5\").Value = \"old\"\n    Cells.Replace \
         What:=\"old\", Replacement:=\"new\", LookAt:=xlWhole\n    Range(\"A3:C4\").Value = 3\n    \
         Rows(3).ClearContents\n    Columns(2).ClearContents\n    Sheets(\"Data\").Activate\nEnd \
         Sub\n",
    ),
    (
        "hop-and-back",
        &["Data", "Other"],
        None,
        "Option Explicit\n\nSub Macro()\n    Range(\"A1\").Value = \"start\"\n    \
         Sheets(\"Other\").Select\n    Range(\"B2\").Value = 2\n    Sheets(\"Data\").Select\n    \
         Range(\"C3\").Value = 3\n    Sheets(\"Other\").Select\n    Cells(4, 4).Value = 4\n    \
         Sheets(\"Data\").Select\nEnd Sub\n",
    ),
    (
        "formula-after-hop",
        &["Data", "Other"],
        None,
        "Option Explicit\n\nSub Macro()\n    Sheets(\"Other\").Activate\n    Range(\"A1\").Value = \
         5\n    Range(\"A2\").Formula = \"=A1*2\"\n    Range(\"A3\").Formula = \"=1/0\"\n    \
         Sheets(\"Data\").Activate\n    Range(\"B1\").Formula = \"=Other!A2+1\"\n    \
         Sheets(\"Other\").Activate\nEnd Sub\n",
    ),
    (
        "worksheet-change-fires",
        &["Data", "Other"],
        Some(CHANGE_HANDLER),
        "Option Explicit\n\nSub Macro()\n    Sheets(\"Other\").Activate\n    Range(\"A1\").Value = \
         1\n    Sheets(\"Data\").Activate\n    Range(\"A1\").Value = 2\n    Cells(2, 1).Value = \
         3\n    Sheets(\"Other\").Activate\nEnd Sub\n",
    ),
];

/// The facts of a project of `Module1` as `written` and `Sheet1` as `sheet1`.
fn facts(written: &str, sheet1: Option<&str>) -> ProjectFacts {
    ProjectFacts::of([
        (written, ModuleKind::Standard),
        (sheet1.unwrap_or(SHEET1), ModuleKind::Document),
    ])
}

/// What the rewrite gives for `written`, a procedural module, in Excel.
fn rewritten(written: &str, sheet1: Option<&str>) -> language::Rewritten {
    language::rewrite(
        written,
        ModuleKind::Standard,
        Some(Host::Excel),
        &[Rule::ActivateThenUnqualified],
        &facts(written, sheet1),
    )
}

#[test]
#[ignore = "drives Excel"]
fn each_macro_and_its_rewrite_leave_equal_workbook_states() {
    let others: Vec<String> = WRITTEN
        .iter()
        .map(|(_, _, sheet1, written)| rewritten(written, *sheet1).source)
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
            expect: Expect::Equal,
            holds: &[],
        })
        .collect();
    prove(&cases);
}

#[test]
fn each_written_macro_has_its_findings_rewritten_or_refused_as_the_proof_expects() {
    let expected: [&[(usize, usize, Option<&str>)]; 4] = [
        &[(4, 5, None)],
        &[(5, 6, None), (7, 8, None), (9, 10, None)],
        &[(4, 5, None), (8, 9, None)],
        &[(4, 5, None), (6, 7, None)],
    ];
    for ((name, _, sheet1, written), expected) in WRITTEN.iter().zip(expected) {
        assert!(!facts(written, *sheet1).handles_selection_change, "{name}");
        let back = rewritten(written, *sheet1);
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

#[test]
fn the_rewrite_of_the_five_bare_forms_is_the_one_written_out_by_hand() {
    assert_eq!(
        rewritten(WRITTEN[0].3, None).source,
        "Option Explicit\n\nSub Macro()\n    Sheets(\"Other\").Range(\"A1\").Value = 1\n    \
         Sheets(\"Other\").Cells(2, 1).Value = 2\n    Sheets(\"Other\").Range(\"D5\").Value = \
         \"old\"\n    Sheets(\"Other\").Cells.Replace What:=\"old\", Replacement:=\"new\", \
         LookAt:=xlWhole\n    Sheets(\"Other\").Range(\"A3:C4\").Value = 3\n    \
         Sheets(\"Other\").Rows(3).ClearContents\n    \
         Sheets(\"Other\").Columns(2).ClearContents\n    Sheets(\"Data\").Activate\nEnd Sub\n"
    );
}

#[test]
fn a_case_that_gives_sheet1_has_it_written_after_sheet1s_own_attribute_lines() {
    let (_, project) = projects()
        .into_iter()
        .find(|(name, _)| *name == "plain")
        .expect("the plain fixture project");
    let package = Package::new(project.build()).build();

    let written = write_with_sheet1(&package, &["Data"], CHANGE_HANDLER, WRITTEN[3].3)
        .expect("the side is written");

    let Ok(vbasplice::Opened::VbaProject(mut project)) = vbasplice::open(&written) else {
        panic!("a package with a VBA project");
    };
    let modules = project.modules().unwrap();
    let sheet1 = modules.find("Sheet1").unwrap();
    let text = modules.decode(&project.source(sheet1).unwrap()).text;
    assert!(
        text.starts_with("Attribute VB_Name = \"Sheet1\"\r\n"),
        "{text}"
    );
    assert!(
        text.ends_with(&CHANGE_HANDLER.replace('\n', "\r\n")),
        "{text}"
    );
}
