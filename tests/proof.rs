//! Does Excel leave the same workbook state after two macros? Issue #96: the
//! proof in Excel that a rewrite is held to (#95), through `office-oracle`
//! (ADR-0002), with the harness's own cases, each a pair of macros written
//! by hand. The harness is `tests/support/proof.rs`.
//!
//! The run drives Excel, so it is ignored, and runs only when asked for by
//! name on a machine with Excel and the starting packages. Absent
//! `VBASPLICE_PROBE` it skips, before writing or asking anything. The other
//! tests here hold, on every machine, how the variable is read, what is
//! written into a starting package, how an answer is read and compared, and
//! how the report is laid out. None of them asks Excel anything.

mod support;

use std::path::PathBuf;

use office_oracle::{Ran, Verdict};

use support::fixture::{Module, Package, Project, projects};
use support::proof::{
    Case, DIRECTORY, Expect, Outcome, Proved, Scratch, compared, items, probe, prove, report,
    saved_by, starting_packages, state, write, written_name,
};

/// The harness's own cases. The first is the same effect written two ways;
/// the next three each differ in one part of the workbook state, to show the
/// harness sees it; the last needs a second sheet.
const CASES: &[Case] = &[
    Case {
        name: "select-or-qualified",
        sheets: &["Data"],
        written: "Option Explicit\n\nSub Macro()\n    Range(\"B2\").Select\n    \
                  Selection.Value = 42\n    Range(\"C3\").Select\nEnd Sub\n",
        other: "Option Explicit\n\nSub Macro()\n    Range(\"B2\").Value = 42\n    \
                Range(\"C3\").Select\nEnd Sub\n",
        sheet1: None,
        this_workbook: None,
        expect: Expect::Equal,
        holds: &["sheet \"Data\" selection $C$3", "B2 42 \"42\""],
    },
    Case {
        name: "selection-differs",
        sheets: &["Data"],
        written: "Option Explicit\n\nSub Macro()\n    Range(\"B2\").Select\n    \
                  Selection.Value = 42\nEnd Sub\n",
        other: "Option Explicit\n\nSub Macro()\n    Range(\"B2\").Value = 42\nEnd Sub\n",
        sheet1: None,
        this_workbook: None,
        expect: Expect::Unequal,
        holds: &["B2 42 \"42\""],
    },
    Case {
        name: "active-sheet-differs",
        sheets: &["First", "Second"],
        written: "Option Explicit\n\nSub Macro()\n    Worksheets(\"Second\").Activate\n    \
                  Range(\"A1\").Value = 1\n    Worksheets(\"First\").Activate\nEnd Sub\n",
        other: "Option Explicit\n\nSub Macro()\n    Worksheets(\"Second\").Activate\n    \
                Range(\"A1\").Value = 1\nEnd Sub\n",
        sheet1: None,
        this_workbook: None,
        expect: Expect::Unequal,
        holds: &["A1 1 \"1\""],
    },
    Case {
        name: "formula-or-value",
        sheets: &["Data"],
        written: "Option Explicit\n\nSub Macro()\n    Range(\"A1\").Formula = \"=1+1\"\nEnd Sub\n",
        other: "Option Explicit\n\nSub Macro()\n    Range(\"A1\").Value = 2\nEnd Sub\n",
        sheet1: None,
        this_workbook: None,
        expect: Expect::Unequal,
        holds: &[],
    },
    Case {
        name: "formula-and-error",
        sheets: &["Data"],
        written: "Option Explicit\n\nSub Macro()\n    Range(\"A1\").Formula = \"=1/0\"\n    \
                  Range(\"B1\").Formula = \"=1+1\"\nEnd Sub\n",
        other: "Option Explicit\n\nSub Macro()\n    Cells(1, 1).Formula = \"=1/0\"\n    \
                Cells(1, 2).Formula = \"=1+1\"\nEnd Sub\n",
        sheet1: None,
        this_workbook: None,
        expect: Expect::Equal,
        holds: &["A1 error 2007 \"=1/0\"", "B1 2 \"=1+1\""],
    },
    Case {
        name: "second-sheet",
        sheets: &["First", "Second"],
        written: "Option Explicit\n\nSub Macro()\n    \
                  Worksheets(\"Second\").Range(\"B2\").Value = 1\nEnd Sub\n",
        other: "Option Explicit\n\nSub Macro()\n    Worksheets(\"Second\").Activate\n    \
                Range(\"A1\").Select\n    Range(\"B2\").Value = 1\n    \
                Worksheets(\"First\").Activate\n    Range(\"A1\").Select\nEnd Sub\n",
        sheet1: None,
        this_workbook: None,
        expect: Expect::Equal,
        holds: &[
            "active \"First\"",
            "sheet \"First\" selection $A$1",
            "sheet \"Second\" selection $A$1",
            "B2 1 \"1\"",
        ],
    },
];

/// Over the starting packages: whether each case's two macros leave equal or
/// unequal workbook states, as the case says.
#[test]
#[ignore = "drives Excel"]
fn each_case_leaves_equal_or_unequal_workbook_states_as_it_says() {
    prove(CASES);
}

#[test]
fn an_unset_or_blank_variable_is_a_skip_that_names_it() {
    for set in [None, Some(""), Some("  ")] {
        assert_eq!(
            probe(set),
            Err(format!(
                "{DIRECTORY} is not set, so there are no starting packages"
            ))
        );
    }
    assert_eq!(
        probe(Some(" /somewhere/probe ")),
        Ok(PathBuf::from("/somewhere/probe"))
    );
}

#[test]
fn only_the_xlsm_files_directly_in_the_directory_are_starting_packages_in_order_of_name() {
    let directory = Scratch::new("listing");
    for name in [
        "b.xlsm",
        "a.XLSM",
        "~$b.xlsm",
        ".c.xlsm",
        "d.xlsx",
        "e.xlsm/f.xlsm",
    ] {
        directory.put(name, b"");
    }
    let names: Vec<String> = starting_packages(&directory.0)
        .iter()
        .map(|package| saved_by(package))
        .collect();
    assert_eq!(names, ["a", "b"]);
}

/// Each case is a name that can go into a file name the oracle watches for,
/// sheets Excel accepts as they are written into a string literal, and two
/// macros that would compile as `Module1` and declare the `Macro` the
/// handler calls.
#[test]
fn each_case_has_a_plain_name_plain_sheets_and_two_macros_declaring_macro() {
    let plain = |text: &str, also: char| {
        !text.is_empty() && text.chars().all(|c| c.is_ascii_alphanumeric() || c == also)
    };
    for (n, case) in CASES.iter().enumerate() {
        assert!(plain(case.name, '-'), "{}", case.name);
        assert!(
            CASES[..n].iter().all(|other| other.name != case.name),
            "{} is named once",
            case.name
        );
        assert!(!case.sheets.is_empty(), "{}", case.name);
        assert!(
            case.sheets.iter().all(|sheet| plain(sheet, ' ')),
            "{}",
            case.name
        );
        for source in [case.written, case.other] {
            assert!(source.starts_with("Option Explicit\n"), "{}", case.name);
            assert_eq!(source.matches("Sub Macro()").count(), 1, "{}", case.name);
        }
    }
}

#[test]
fn each_side_is_written_under_the_stem_the_case_and_the_side() {
    assert_eq!(
        written_name("mac-16.115.3", "second-sheet", "other"),
        "mac-16.115.3-second-sheet-other.xlsm"
    );
}

/// The `Attribute` lines every document module of the fixture starts with,
/// after its name.
const DOCUMENT: &str = "Attribute VB_Base = \"0{00020820-0000-0000-C000-000000000046}\"\r\n\
                        Attribute VB_GlobalNameSpace = False\r\n\
                        Attribute VB_Creatable = False\r\n\
                        Attribute VB_PredeclaredId = True\r\n\
                        Attribute VB_Exposed = True\r\n\
                        Attribute VB_TemplateDerived = False\r\n\
                        Attribute VB_Customizable = True\r\n";

/// A module's source in the package `bytes`, as `get` reads it.
fn source(bytes: &[u8], name: &str) -> String {
    let Ok(vbasplice::Opened::VbaProject(mut project)) = vbasplice::open(bytes) else {
        panic!("a package with a VBA project");
    };
    let modules = project.modules().unwrap();
    let module = modules.find(name).unwrap();
    modules.decode(&project.source(module).unwrap()).text
}

fn plain_package() -> Vec<u8> {
    let (_, project) = projects()
        .into_iter()
        .find(|(name, _)| *name == "plain")
        .expect("the plain fixture project");
    Package::new(project.build()).build()
}

#[test]
fn a_side_puts_the_three_sources_after_each_modules_own_attribute_lines() {
    let written = write(&plain_package(), &["First", "Second"], CASES[5].written)
        .expect("the side is written");

    assert_eq!(
        source(&written, "Module1"),
        "Attribute VB_Name = \"Module1\"\r\nOption Explicit\r\n\r\nSub Macro()\r\n    \
         Worksheets(\"Second\").Range(\"B2\").Value = 1\r\nEnd Sub\r\n\r\n\
         Public Function WorkbookState() As String\r\n    \
         WorkbookState = ThisWorkbook.State\r\nEnd Function\r\n"
    );
    assert_eq!(
        source(&written, "Sheet1"),
        format!("Attribute VB_Name = \"Sheet1\"\r\n{DOCUMENT}Option Explicit\r\n")
    );
    let this_workbook = source(&written, "ThisWorkbook");
    assert!(
        this_workbook.starts_with(&format!(
            "Attribute VB_Name = \"ThisWorkbook\"\r\n{DOCUMENT}Option Explicit\r\n"
        )),
        "{this_workbook}"
    );
    for line in [
        "Private Sub Workbook_Open()\r\n",
        "    names = Array(\"First\", \"Second\")\r\n",
        "    Module1.Macro\r\n",
    ] {
        assert!(this_workbook.contains(line), "{line}");
    }
}

#[test]
fn a_module_saved_with_lf_gets_its_source_with_lf() {
    let project = Project::new()
        .module(Module::document("ThisWorkbook"))
        .module(Module::document("Sheet1"))
        .module(
            Module::procedural("Module1")
                .source("Attribute VB_Name = \"Module1\"\nOption Explicit\n"),
        );
    let package = Package::new(project.build()).build();

    let written = write(&package, &["Data"], CASES[0].written).expect("the side is written");

    let module1 = source(&written, "Module1");
    assert!(module1.ends_with("End Function\n"), "{module1}");
    assert!(!module1.contains('\r'), "{module1}");
}

#[test]
fn a_starting_package_without_one_of_the_three_modules_is_refused_by_its_name() {
    let project = Project::new()
        .module(Module::document("ThisWorkbook"))
        .module(Module::procedural("Module1"));
    let package = Package::new(project.build()).build();

    assert_eq!(
        write(&package, &["Data"], CASES[0].written),
        Err("the starting package has no module Sheet1".to_owned())
    );
}

#[test]
fn a_side_has_a_workbook_state_only_where_the_handler_read_one() {
    let returned = |said: &str| Outcome::Asked(Some(Ok(Ran::Returned(said.to_owned()))));
    assert_eq!(
        state(&returned("active \"Data\" | sheet \"Data\" selection $A$1")),
        Some(Ok("active \"Data\" | sheet \"Data\" selection $A$1"))
    );
    assert_eq!(
        state(&returned("!the macro raised error 1004: \"no\"")),
        Some(Err("failed: the macro raised error 1004: \"no\"".to_owned()))
    );
    assert_eq!(
        state(&returned("")),
        Some(Err(
            "failed: Workbook_Open left no workbook state".to_owned()
        ))
    );
    assert_eq!(
        state(&returned("old")),
        Some(Err("failed: \"old\" is not a workbook state".to_owned()))
    );
    assert_eq!(
        state(&Outcome::Asked(Some(Ok(Ran::Failed("#NAME?".into()))))),
        Some(Err("failed: #NAME?".to_owned()))
    );
    assert_eq!(
        state(&Outcome::Asked(Some(Err(Verdict::Repair(None))))),
        Some(Err("repair".to_owned()))
    );
    assert_eq!(
        state(&Outcome::NotWritten("signed".into())),
        Some(Err("not written: signed".to_owned()))
    );
    assert_eq!(state(&Outcome::Asked(None)), None);
}

#[test]
fn a_workbook_state_is_split_into_items_only_outside_quotes() {
    assert_eq!(
        items("active \"a | b\" | sheet \"x\\\" | y\" selection $A$1 | A1 error 2007 \"=1/0\""),
        [
            "active \"a | b\"",
            "sheet \"x\\\" | y\" selection $A$1",
            "A1 error 2007 \"=1/0\""
        ]
    );
}

/// What a side returned, as the handler's own state.
fn left(state: &str) -> Outcome {
    Outcome::Asked(Some(Ok(Ran::Returned(state.to_owned()))))
}

#[test]
fn a_case_holds_where_its_states_are_equal_or_unequal_as_it_says_and_hold_its_items() {
    let case = |expect, holds| Case {
        name: "case",
        sheets: &["Data"],
        written: "",
        other: "",
        sheet1: None,
        this_workbook: None,
        expect,
        holds,
    };
    let a = "active \"Data\" | sheet \"Data\" selection $A$1 | A1 1 \"1\"";
    let b = "active \"Data\" | sheet \"Data\" selection $B$2 | A1 1 \"1\"";
    let compare = |case: &Case, x: &str, y: &str| compared(case, &[left(x), left(y)]);

    let equal = case(Expect::Equal, &["A1 1 \"1\""]);
    assert_eq!(compare(&equal, a, a), Some(Ok("equal, as expected")));
    assert_eq!(
        compare(&equal, a, b),
        Some(Err("unequal, equal expected".to_owned()))
    );
    let unequal = case(Expect::Unequal, &[]);
    assert_eq!(compare(&unequal, a, b), Some(Ok("unequal, as expected")));
    assert_eq!(
        compare(&unequal, a, a),
        Some(Err("equal, unequal expected".to_owned()))
    );
    let holding = case(Expect::Equal, &["B1 2 \"=1+1\""]);
    assert_eq!(
        compare(&holding, a, a),
        Some(Err("the written side lacks B1 2 \"=1+1\"".to_owned()))
    );
    assert_eq!(
        compared(
            &equal,
            &[left(a), Outcome::Asked(Some(Err(Verdict::Repair(None))))]
        ),
        Some(Err(
            "not compared: the other side left no workbook state".to_owned()
        ))
    );
    assert_eq!(compared(&equal, &[left(a), Outcome::Asked(None)]), None);
}

#[test]
fn the_report_is_a_row_per_case_and_side_each_column_as_wide_as_its_widest_cell() {
    let equal = &CASES[0];
    let unequal = &CASES[1];
    let state = "active \"Data\" | sheet \"Data\" selection $C$3 | B2 42 \"42\"";
    let proved = [
        Proved {
            saved_by: "mac-16.115.3".to_owned(),
            case: equal,
            sides: [left(state), left(state)],
        },
        Proved {
            saved_by: "mac-16.115.3".to_owned(),
            case: unequal,
            sides: [
                left(state),
                Outcome::Asked(Some(Err(Verdict::Repair(None)))),
            ],
        },
    ];
    assert_eq!(
        report(&proved),
        "1 of 2 cases as expected, 4 of 4 sides answered:\n\
         \x20 saved by      case                 side     workbook state                                            compared\n\
         \x20 mac-16.115.3  select-or-qualified  written  active \"Data\" | sheet \"Data\" selection $C$3 | B2 42 \"42\"\n\
         \x20 mac-16.115.3  select-or-qualified  other    active \"Data\" | sheet \"Data\" selection $C$3 | B2 42 \"42\"  equal, as expected\n\
         \x20 mac-16.115.3  selection-differs    written  active \"Data\" | sheet \"Data\" selection $C$3 | B2 42 \"42\"\n\
         \x20 mac-16.115.3  selection-differs    other    repair                                                    not compared: the other side left no workbook state\n"
    );
}
