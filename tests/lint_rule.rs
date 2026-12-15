//! Choosing rules: what the language layer gives when it is told which rules
//! are wanted, and what `lint` answers with `--rule`, at the answer seam.
//!
//! Other rules join `Rule::ALL` over time, so nothing here lists the rules:
//! what must hold of every rule is asked of `Rule::ALL`, and what is pinned
//! is pinned for `option-explicit-missing` alone, in a source written so
//! that the rules to come have something to find in it too.
//!
//! Every input is built by the fixture builder; none was saved by Office.

mod support;

use support::fixture::{Module, Package, Project};
use vbasplice::language::{self, Finding, Host, Rule};
use vbasplice::{OutputMode, Rendered, TextStyle, answer, open, render};

const TSV: OutputMode = OutputMode::Text(TextStyle::Tsv);

/// The sentence of `option-explicit-missing`, transcribed.
const SENTENCE: &str = "The module has code and no Option Explicit statement, so a misspelt \
                        variable name is a new variable.";

/// A module with no `Option Explicit`, an `Integer` and an `On Error Resume
/// Next` that nothing restores.
const SOURCE: &str = "Attribute VB_Name = \"Module1\"\r\nSub A()\r\n    Dim i As Integer\r\n    \
                      On Error Resume Next\r\n    i = 1\r\nEnd Sub\r\n";

fn lint_of(bytes: &[u8], rules: &[Rule], mode: OutputMode) -> Rendered {
    render(answer::lint(open(bytes).unwrap(), None, None, rules), mode)
}

/// The findings of `rules` in `source`, in Excel, where every rule is run.
fn findings_of(source: &str, rules: &[Rule]) -> Vec<Finding> {
    language::findings(source, Some(Host::Excel), rules).findings
}

fn text(rendered: &Rendered) -> &str {
    std::str::from_utf8(&rendered.stdout).unwrap()
}

/// Two modules with the same faults, and one with `Option Explicit`.
fn example() -> Vec<u8> {
    Package::new(
        Project::new()
            .module(Module::procedural("Module1").source(SOURCE))
            .module(Module::procedural("Module2").source(
                "Attribute VB_Name = \"Module2\"\r\nOption Explicit\r\nSub B()\r\nEnd Sub\r\n",
            ))
            .module(Module::procedural("Module3").source(
                "Attribute VB_Name = \"Module3\"\r\n\r\nSub C()\r\nDim n As Integer\r\nEnd Sub\r\n",
            ))
            .build(),
    )
    .build()
}

#[test]
fn the_layer_gives_only_the_findings_of_the_rules_wanted() {
    let found = findings_of(SOURCE, &[Rule::OptionExplicitMissing]);

    assert_eq!(
        found
            .iter()
            .map(|finding| (finding.rule.id(), finding.first_line, finding.last_line))
            .collect::<Vec<_>>(),
        [("option-explicit-missing", 2, 2)]
    );
}

/// The same source holds a finding of each of three rules, on three lines:
/// naming one leaves the other two out.
#[test]
fn a_rule_wanted_leaves_out_the_other_rules_findings_on_the_same_source() {
    let of = |rules: &[Rule]| -> Vec<(&'static str, usize, usize)> {
        findings_of(SOURCE, rules)
            .iter()
            .map(|finding| (finding.rule.id(), finding.first_line, finding.last_line))
            .collect()
    };

    assert_eq!(of(&[Rule::IntegerDeclared]), [("integer-declared", 3, 3)]);
    assert_eq!(
        of(&[Rule::ResumeNextUnrestored]),
        [("resume-next-unrestored", 4, 4)]
    );
    // Two named, in an order that is not the order of their lines.
    assert_eq!(
        of(&[Rule::ResumeNextUnrestored, Rule::OptionExplicitMissing]),
        [
            ("option-explicit-missing", 2, 2),
            ("resume-next-unrestored", 4, 4)
        ]
    );
}

#[test]
fn the_layer_gives_no_findings_where_no_rule_is_wanted() {
    assert_eq!(findings_of(SOURCE, &[]), []);
}

#[test]
fn each_rule_wanted_alone_gives_its_own_findings_and_together_they_are_every_finding() {
    let mut one_by_one = Vec::new();
    for rule in Rule::ALL {
        let found = findings_of(SOURCE, &[rule]);
        assert!(
            found.iter().all(|finding| finding.rule == rule),
            "{}: {found:?}",
            rule.id()
        );
        one_by_one.extend(found);
    }

    let every = findings_of(SOURCE, &Rule::ALL);
    assert_eq!(one_by_one.len(), every.len());
    for finding in &every {
        assert!(one_by_one.contains(finding), "{finding:?}");
    }
    assert_eq!(findings_of(SOURCE, &Rule::ALL), every);
    // A rule wanted twice gives its findings once.
    let twice = [Rule::OptionExplicitMissing, Rule::OptionExplicitMissing];
    assert_eq!(findings_of(SOURCE, &twice).len(), 1);
}

#[test]
fn lint_with_a_rule_answers_only_that_rules_findings() {
    let rendered = lint_of(&example(), &[Rule::OptionExplicitMissing], TSV);

    assert_eq!(
        text(&rendered),
        format!(
            "Module1\t2\t2\toption-explicit-missing\t{SENTENCE}\n\
             Module3\t3\t3\toption-explicit-missing\t{SENTENCE}\n"
        )
    );
    assert_eq!(rendered.stderr, "");
    assert_eq!(rendered.exit, 0);
}

#[test]
fn lint_with_one_rule_of_several_that_match_answers_that_rules_rows_alone() {
    let rendered = lint_of(&example(), &[Rule::IntegerDeclared], TSV);

    let rows: Vec<Vec<&str>> = text(&rendered)
        .lines()
        .map(|row| row.split('\t').take(4).collect())
        .collect();
    assert_eq!(
        rows,
        [
            ["Module1", "3", "3", "integer-declared"],
            ["Module3", "4", "4", "integer-declared"],
        ]
    );
}

#[test]
fn lint_with_no_rule_named_answers_what_lint_answers_without_the_flag() {
    let bytes = example();

    let named_none = lint_of(&bytes, &[], TSV);
    let plain = render(
        answer::lint(open(&bytes).unwrap(), None, None, &Rule::ALL),
        TSV,
    );

    assert_eq!(named_none, plain);
    assert!(text(&plain).contains("option-explicit-missing"));
}
