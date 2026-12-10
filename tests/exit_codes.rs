//! The frozen exit-code table, pinned in every place it is published.
//!
//! The rows below are transcribed from the published table, not derived from
//! the code, so a renumbering or a respelling anywhere fails here. They are
//! xlsplice's numbers and xlsplice's names: a caller driving both tools reads
//! one table.

mod support;

use support::binary::{exit_code, run, stdout};
use vbasplice::{Error, ErrorCode, JsonStyle, OutputMode, TextStyle, render};

/// Exit, `error.code`, and the code it is.
const TABLE: [(u8, &str, ErrorCode); 5] = [
    (1, "internal", ErrorCode::Internal),
    (2, "usage", ErrorCode::Usage),
    (3, "not_found", ErrorCode::NotFound),
    (4, "refused", ErrorCode::Refused),
    (5, "unreadable", ErrorCode::Unreadable),
];

#[test]
fn every_code_has_its_frozen_name_and_number_and_no_other_code_exists() {
    assert_eq!(ErrorCode::ALL.len(), TABLE.len());
    for (exit, name, code) in TABLE {
        assert_eq!(code.exit_code(), exit, "{name}");
        assert_eq!(code.as_str(), name);
    }
}

#[test]
fn every_failure_exits_with_its_number_and_names_its_code_in_either_shape() {
    for (exit, name, code) in TABLE {
        let json = render(
            Err(Error::new(code, "no")),
            OutputMode::Json(JsonStyle::Compact),
        );
        let text = render(
            Err(Error::new(code, "no")),
            OutputMode::Text(TextStyle::Tsv),
        );

        assert_eq!(json.exit, exit, "{name} under --json");
        assert_eq!(text.exit, exit, "{name} in text");
        assert!(
            json.stdout.contains(&format!("\"code\":\"{name}\"")),
            "{}",
            json.stdout
        );
    }
}

/// The table as the README publishes it: one Markdown row per code, success
/// first.
#[test]
fn the_readme_publishes_the_table() {
    let readme = std::fs::read_to_string(concat!(env!("CARGO_MANIFEST_DIR"), "/README.md"))
        .expect("the README is at the repository root");

    assert!(
        readme.contains("| 0    | —            |"),
        "success has a row"
    );
    for (exit, name, _) in TABLE {
        let row = format!("| {exit:<4} | {:<12} |", format!("`{name}`"));
        assert!(readme.contains(&row), "the README must carry '{row}'");
    }
}

/// The table as the binary publishes it, from the binary itself.
#[test]
fn help_exit_codes_publishes_the_table() {
    let out = run(&["help", "exit-codes"]);
    let text = stdout(&out);

    assert_eq!(exit_code(&out), 0);
    assert!(text.contains("  0    "), "success has a row: {text}");
    for (exit, name, _) in TABLE {
        let row = format!("  {exit:<5}{name:<13}");
        assert!(
            text.contains(&row),
            "help exit-codes must carry '{row}': {text}"
        );
    }
}
