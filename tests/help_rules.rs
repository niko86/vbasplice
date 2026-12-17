//! The `rules` help topic at the answer seam: one row a rule, in both shapes
//! of an answer.
//!
//! The rules are read from `Rule::ALL` and never listed here: the one
//! transcribed list of ids is the pinned table in `tests/language.rs`, which
//! holds `Rule::ALL` to it, so a topic that lists exactly the ids of
//! `Rule::ALL` lists exactly the ids of the pinned table.

use vbasplice::help::Topic;
use vbasplice::language::Rule;
use vbasplice::{JsonStyle, OutputMode, Rendered, TextStyle, answer, render};

const JSON: OutputMode = OutputMode::Json(JsonStyle::Compact);
const TSV: OutputMode = OutputMode::Text(TextStyle::Tsv);
const TABLE: OutputMode = OutputMode::Text(TextStyle::Table);

fn help_rules(mode: OutputMode) -> Rendered {
    let topic = Topic::named("rules").expect("rules is a topic");
    render(answer::topic(topic), mode)
}

fn text(rendered: &Rendered) -> &str {
    std::str::from_utf8(&rendered.stdout).unwrap()
}

fn json(rendered: &Rendered) -> serde_json::Value {
    serde_json::from_slice(&rendered.stdout).unwrap()
}

/// The ids of `Rule::ALL`, in its order.
fn ids() -> Vec<&'static str> {
    Rule::ALL.iter().map(|rule| rule.id()).collect()
}

#[test]
fn help_rules_in_a_pipe_is_one_row_a_rule_and_lists_exactly_the_ids_there_are() {
    let rendered = help_rules(TSV);

    let listed: Vec<&str> = text(&rendered)
        .lines()
        .map(|row| row.split('\t').next().unwrap())
        .collect();
    assert_eq!(listed, ids());
    assert_eq!(rendered.stderr, "");
    assert_eq!(rendered.exit, 0);
}

#[test]
fn a_row_is_the_rules_id_its_host_whether_it_has_a_rewrite_and_what_it_looks_for() {
    let rendered = help_rules(TSV);

    assert!(
        text(&rendered).lines().any(|row| row
            == "option-explicit-missing\tlanguage\tno\tA module that has code and no Option \
                Explicit statement."),
        "{}",
        text(&rendered)
    );
    for row in text(&rendered).lines() {
        let fields: Vec<&str> = row.split('\t').collect();
        assert_eq!(fields.len(), 4, "{row}");
        assert!(fields.iter().all(|field| !field.trim().is_empty()), "{row}");
    }
}

#[test]
fn help_rules_on_a_terminal_is_a_table_under_its_headers() {
    let rendered = help_rules(TABLE);

    let mut lines = text(&rendered).lines();
    assert_eq!(
        lines
            .next()
            .unwrap()
            .split("  ")
            .filter(|head| !head.is_empty())
            .map(str::trim)
            .collect::<Vec<_>>(),
        ["RULE", "HOST", "REWRITE", "LOOKS FOR"]
    );
    let listed: Vec<&str> = lines
        .map(|row| row.split_whitespace().next().unwrap())
        .collect();
    assert_eq!(listed, ids());
}

#[test]
fn help_rules_under_json_gives_the_same_rows_as_members() {
    let rendered = help_rules(JSON);

    let body = json(&rendered);
    assert_eq!(body["ok"], true);
    assert_eq!(body["topic"], "rules");
    let rules = body["rules"].as_array().expect("rules is a list");
    assert_eq!(
        rules
            .iter()
            .map(|rule| rule["id"].as_str().unwrap())
            .collect::<Vec<_>>(),
        ids()
    );
    assert!(
        rules.contains(&serde_json::json!({
            "id": "option-explicit-missing",
            "host": "language",
            "rewrite": false,
            "looks_for": "A module that has code and no Option Explicit statement.",
        })),
        "{rules:?}"
    );
}

/// `help TOPIC --json` carries `text` for every topic, so a caller that
/// prints it need not know which topic is rows.
#[test]
fn help_rules_under_json_also_carries_the_table_as_text() {
    let body = json(&help_rules(JSON));

    let text = body["text"].as_str().expect("the text is a string");
    let mut lines = text.lines();
    assert_eq!(
        lines.next().unwrap().split_whitespace().collect::<Vec<_>>(),
        ["RULE", "HOST", "REWRITE", "LOOKS", "FOR"]
    );
    let listed: Vec<&str> = lines
        .map(|row| row.split_whitespace().next().unwrap())
        .collect();
    assert_eq!(listed, ids());
}

#[test]
fn the_rewrite_column_says_yes_for_each_rule_rewrite_takes_in_both_shapes() {
    let rows = text(&help_rules(TSV)).to_owned();
    let yes: Vec<&str> = rows
        .lines()
        .filter(|row| row.split('\t').nth(2) == Some("yes"))
        .map(|row| row.split('\t').next().unwrap())
        .collect();
    assert_eq!(
        yes,
        [
            "select-then-selection",
            "activate-then-unqualified",
            "select-then-activecell"
        ]
    );
    assert!(
        rows.lines()
            .all(|row| matches!(row.split('\t').nth(2), Some("yes" | "no"))),
        "{rows}"
    );

    let body = json(&help_rules(JSON));
    let yes: Vec<&str> = body["rules"]
        .as_array()
        .unwrap()
        .iter()
        .filter(|rule| rule["rewrite"] == true)
        .map(|rule| rule["id"].as_str().unwrap())
        .collect();
    assert_eq!(
        yes,
        [
            "select-then-selection",
            "activate-then-unqualified",
            "select-then-activecell"
        ]
    );
}

#[test]
fn what_a_rule_looks_for_is_one_line_of_its_own() {
    for rule in Rule::ALL {
        let looks_for = rule.looks_for();
        assert!(!looks_for.is_empty(), "{}", rule.id());
        assert!(!looks_for.contains(['\n', '\r', '\t']), "{}", rule.id());
        assert_ne!(looks_for, rule.sentence(), "{}", rule.id());
        assert_ne!(looks_for, rule.id());
    }
}
