//! The proof in Excel of `activate-then-unqualified`'s rewrite (#98, #95):
//! for each case, the macro as written and the macro `rewrite` gives for it
//! must leave equal workbook states. The harness is `tests/support/proof.rs`.
//!
//! The other side of each case is not written here: it is built at run time
//! from what the language layer's rewrite gives for the written side, in a
//! procedural module, with the facts of the project the side is written
//! into. So the proof is of the rewrite as it is, and the test that runs
//! everywhere holds those facts and which of each written side's findings
//! are rewritten, so that the proof is known to exercise real rewrites and
//! not sources given back as they were.
//!
//! The run drives Excel, so it is ignored, and skips absent
//! `VBASPLICE_PROBE`, before writing or asking anything.

mod support;

use support::fixture::{Package, projects};
use support::proof::{
    Case, Expect, facts, prove, sources, this_workbook, write_sources, write_with_sheet1,
};
use vbasplice::language::{self, Host, ModuleKind, Rule};

/// `Sheet1`'s source for the case whose handler must fire either way: it
/// appends the address of every change to `Data` to `E1`, with events off
/// while it writes, so that its own write is not one. `Worksheet_Change` is
/// no selection or sheet-activation event, so it refuses nothing.
const CHANGE_HANDLER: &str = "Option Explicit\n\nPrivate Sub Worksheet_Change(ByVal Target As \
                              Range)\n    Application.EnableEvents = False\n    \
                              Me.Range(\"E1\").Value = Me.Range(\"E1\").Value & \
                              Target.Address(False, False) & \";\"\n    \
                              Application.EnableEvents = True\nEnd Sub\n";

/// `Sheet1`'s source for a case whose handler a sheet's activation must not
/// fire (ADR-0007): it appends the address of each change of `Data`'s
/// selection to its `H1`, with events off while it writes, so that its own
/// write is not one. The macro's own select fires it, so it is seen to run.
const SELECTION_HANDLER: &str = "Option Explicit\n\nPrivate Sub Worksheet_SelectionChange(ByVal \
                                 Target As Range)\n    Application.EnableEvents = False\n    \
                                 Me.Range(\"H1\").Value = Me.Range(\"H1\").Value & \
                                 Target.Address(False, False) & \";\"\n    \
                                 Application.EnableEvents = True\nEnd Sub\n";

/// What a case adds to `ThisWorkbook` for the same, for any sheet: it
/// appends the sheet's name and the address to the first sheet's `H1`.
const SHEET_SELECTION_HANDLER: &str = "Private Sub Workbook_SheetSelectionChange(ByVal Sh As \
                                       Object, ByVal Target As Range)\n    \
                                       Application.EnableEvents = False\n    \
                                       Me.Worksheets(1).Range(\"H1\").Value = \
                                       Me.Worksheets(1).Range(\"H1\").Value & Sh.Name & \"!\" & \
                                       Target.Address(False, False) & \";\"\n    \
                                       Application.EnableEvents = True\nEnd Sub\n";

/// A case as written: its name, its sheets, `Sheet1`, what it adds to
/// `ThisWorkbook`, and `Module1`.
type Written = (
    &'static str,
    &'static [&'static str],
    Option<&'static str>,
    Option<&'static str>,
    &'static str,
);

/// Each case: its name, its sheets, `Sheet1`'s source where it gives one,
/// what it adds to `ThisWorkbook` where it does, and `Module1` as written.
/// The first body line of each is line 4.
const WRITTEN: [Written; 6] = [
    (
        "five-bare-forms",
        &["Data", "Other"],
        None,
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
        None,
        "Option Explicit\n\nSub Macro()\n    Sheets(\"Other\").Activate\n    Range(\"A1\").Value = \
         1\n    Sheets(\"Data\").Activate\n    Range(\"A1\").Value = 2\n    Cells(2, 1).Value = \
         3\n    Sheets(\"Other\").Activate\nEnd Sub\n",
    ),
    (
        "selection-change-handler-beside-activation",
        &["Data", "Other"],
        Some(SELECTION_HANDLER),
        None,
        "Option Explicit\n\nSub Macro()\n    Range(\"C3\").Select\n    \
         Sheets(\"Other\").Activate\n    Range(\"A1\").Value = 1\n    \
         Sheets(\"Data\").Activate\n    Range(\"B2\").Value = 2\n    \
         Sheets(\"Other\").Activate\nEnd Sub\n",
    ),
    (
        "sheet-selection-change-handler-beside-activation",
        &["Data", "Other"],
        None,
        Some(SHEET_SELECTION_HANDLER),
        "Option Explicit\n\nSub Macro()\n    Range(\"C3\").Select\n    \
         Sheets(\"Other\").Activate\n    Range(\"A1\").Value = 1\n    \
         Sheets(\"Data\").Activate\n    Range(\"B2\").Value = 2\n    \
         Sheets(\"Other\").Activate\n    Range(\"D4\").Select\nEnd Sub\n",
    ),
];

/// One side of a case: its sheets, `Sheet1`, what it adds to
/// `ThisWorkbook`, and `Module1`.
type Side<'a> = (&'a [&'a str], Option<&'a str>, Option<&'a str>, &'a str);

/// Whether the project a side is written into handles a selection change,
/// and whether a sheet's activation.
fn handles((sheets, sheet1, added, written): Side) -> (bool, bool) {
    let facts = facts(&sources(sheets, added, sheet1, written));
    (
        facts.handles_selection_change,
        facts.handles_sheet_activation,
    )
}

/// What the rewrite gives for a side's `Module1`, a procedural module, in
/// Excel, with the facts of the project it is written into.
fn rewritten((sheets, sheet1, added, written): Side) -> language::Rewritten {
    language::rewrite(
        written,
        ModuleKind::Standard,
        Some(Host::Excel),
        &[Rule::ActivateThenUnqualified],
        &facts(&sources(sheets, added, sheet1, written)),
    )
}

#[test]
#[ignore = "drives Excel"]
fn each_macro_and_its_rewrite_leave_equal_workbook_states() {
    let others: Vec<String> = WRITTEN
        .iter()
        .map(|&(_, sheets, sheet1, added, written)| {
            rewritten((sheets, sheet1, added, written)).source
        })
        .collect();
    let cases: Vec<Case> = WRITTEN
        .iter()
        .zip(&others)
        .map(
            |(&(name, sheets, sheet1, this_workbook, written), other)| Case {
                name,
                sheets,
                written,
                other,
                sheet1,
                this_workbook,
                expect: Expect::Equal,
                holds: &[],
            },
        )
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
        ((false, false), &[(5, 6, None), (7, 8, None), (9, 10, None)]),
        ((false, false), &[(4, 5, None), (8, 9, None)]),
        ((false, false), &[(4, 5, None), (6, 7, None)]),
        ((true, false), &[(5, 6, None), (7, 8, None)]),
        (
            (true, false),
            &[(5, 6, None), (7, 8, None), (9, 10, Some("kept-last"))],
        ),
    ];
    for (&(name, sheets, sheet1, added, written), (handled, expected)) in
        WRITTEN.iter().zip(expected)
    {
        let side = (sheets, sheet1, added, written);
        assert_eq!(handles(side), handled, "{name}");
        let back = rewritten(side);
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
        rewritten((&["Data", "Other"], None, None, WRITTEN[0].4)).source,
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

    let written = write_with_sheet1(&package, &["Data"], CHANGE_HANDLER, WRITTEN[3].4)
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

#[test]
fn a_case_that_adds_to_this_workbook_has_it_written_after_the_handler_and_nothing_else() {
    let (_, project) = projects()
        .into_iter()
        .find(|(name, _)| *name == "plain")
        .expect("the plain fixture project");
    let package = Package::new(project.build()).build();
    let sides = sources(
        &["Data", "Other"],
        Some(SHEET_SELECTION_HANDLER),
        None,
        WRITTEN[5].4,
    );

    let written = write_sources(&package, &sides).expect("the side is written");

    let Ok(vbasplice::Opened::VbaProject(mut project)) = vbasplice::open(&written) else {
        panic!("a package with a VBA project");
    };
    let modules = project.modules().unwrap();
    let module = modules.find("ThisWorkbook").unwrap();
    let text = modules.decode(&project.source(module).unwrap()).text;
    let handler = this_workbook(&["Data", "Other"], None);
    assert!(
        text.starts_with("Attribute VB_Name = \"ThisWorkbook\"\r\n"),
        "{text}"
    );
    let expected = format!("{handler}\n{SHEET_SELECTION_HANDLER}").replace('\n', "\r\n");
    assert!(text.ends_with(&expected), "{text}");
    assert!(handler.contains("Private Sub Workbook_Open()"), "{handler}");
    assert!(!handler.contains("SheetSelectionChange"), "{handler}");
}
