//! The two rules that match one statement followed by another, at the answer
//! seam: what `lint` answers for them on an opened package, and how `help
//! rules` lists them. What each finds in a source is
//! `tests/language_then.rs`'s.
//!
//! Every input is built by the fixture builder; none was saved by Office.

mod support;

use support::fixture::{Host as Kind, Module, Package, Project};
use vbasplice::{OutputMode, TextStyle, answer, open, render};

const TSV: OutputMode = OutputMode::Text(TextStyle::Tsv);

/// The sentences of the two rules, transcribed.
const SELECT: &str = "A statement that ends in .Select is followed by one on Selection, so \
                      the selection is moved only to be named; the second can address the \
                      range itself.";
const ACTIVATE: &str = "A sheet is selected or activated and the next statement uses a bare \
                        Range or Cells, which is read on whichever sheet is active; qualified \
                        by its sheet, it needs none activated.";

/// One module, under an `Option Explicit`: a sheet selected on line 4, a
/// range selected on lines 5 to 6, and a statement on `Selection` on line 8,
/// after a comment.
fn package(kind: Kind) -> Vec<u8> {
    let project = Project::new().module(Module::procedural("Module1").source(
        "Attribute VB_Name = \"Module1\"\r\nOption Explicit\r\nSub A()\r\n    \
         Sheets(\"Data\").Select\r\n    Range(\"A1\"). _\r\n        Select\r\n    \
         ' then\r\n    Selection.Copy\r\nEnd Sub\r\n",
    ));
    Package::new(project.build()).host(kind).build()
}

fn lint(bytes: &[u8]) -> String {
    let rendered = render(answer::lint(open(bytes).unwrap(), None, None, &[]), TSV);
    String::from_utf8(rendered.stdout).unwrap()
}

#[test]
fn an_excel_package_answers_one_row_for_each_pair_over_both_its_statements() {
    assert_eq!(
        lint(&package(Kind::Xlsm)),
        format!(
            "Module1\t4\t6\tactivate-then-unqualified\t{ACTIVATE}\n\
             Module1\t5\t8\tselect-then-selection\t{SELECT}\n"
        )
    );
}

#[test]
fn a_word_package_answers_no_pair_and_names_both_rules_as_not_run() {
    let answered = lint(&package(Kind::Docm));

    let rows: Vec<&str> = answered
        .lines()
        .map(|row| row.split('\t').nth(3).unwrap())
        .collect();
    assert_eq!(
        rows[..2],
        ["select-then-selection", "activate-then-unqualified"]
    );
    assert!(
        answered.lines().all(|row| row.starts_with("\t\t\t")),
        "{answered}"
    );
}

#[test]
fn help_rules_lists_both_as_about_excel() {
    let topic = vbasplice::help::Topic::named("rules").unwrap();
    let rendered = render(answer::topic(topic), TSV);

    let text = String::from_utf8(rendered.stdout).unwrap();
    let rows: Vec<&str> = text.lines().collect();
    assert!(
        rows.contains(
            &"select-then-selection\texcel\tyes\tA statement that ends in .Select, followed by a \
              statement on Selection."
        ),
        "{rows:?}"
    );
    assert!(
        rows.contains(
            &"activate-then-unqualified\texcel\tyes\tA statement that selects or activates a \
              sheet, followed by one that uses a bare Range or Cells."
        ),
        "{rows:?}"
    );
}
