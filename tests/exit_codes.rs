//! The frozen exit-code table, pinned in every place it is published.
//!
//! The rows below are transcribed from the published table, not derived from
//! the code, so a renumbering or a respelling anywhere fails here. They are
//! xlsplice's numbers and xlsplice's names: a caller driving both tools reads
//! one table.

mod support;

use support::binary::{exit_code, run, stdout};
use vbasplice::{Error, ErrorCode, JsonStyle, OutputMode, TextStyle, render};

/// Exit, `error.code`, the code it is, and what it means.
const TABLE: [(u8, &str, ErrorCode, &str); 5] = [
    (
        1,
        "internal",
        ErrorCode::Internal,
        "An unexpected failure, including a caught panic.",
    ),
    (2, "usage", ErrorCode::Usage, "The command line was wrong."),
    (
        3,
        "not_found",
        ErrorCode::NotFound,
        "A file, module or stream was not found.",
    ),
    (4, "refused", ErrorCode::Refused, "A guard said no."),
    (
        5,
        "unreadable",
        ErrorCode::Unreadable,
        "Not a package or a VBA project, or it cannot be read.",
    ),
];

/// What success says, in either copy of the table.
const SUCCESS: &str = "The command succeeded.";

#[test]
fn every_code_has_its_frozen_name_and_number_and_no_other_code_exists() {
    assert_eq!(ErrorCode::ALL.len(), TABLE.len());
    for (exit, name, code, meaning) in TABLE {
        assert_eq!(code.exit_code(), exit, "{name}");
        assert_eq!(code.as_str(), name);
        assert_eq!(code.meaning(), meaning, "{name}");
    }
}

#[test]
fn every_failure_exits_with_its_number_and_names_its_code_in_either_shape() {
    for (exit, name, code, _) in TABLE {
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
        let envelope = String::from_utf8(json.stdout).unwrap();
        assert!(
            envelope.contains(&format!("\"code\":\"{name}\"")),
            "{envelope}"
        );
    }
}

/// The table as the README publishes it: one Markdown row per code, success
/// first.
#[test]
fn the_readme_publishes_the_table() {
    let readme = std::fs::read_to_string(concat!(env!("CARGO_MANIFEST_DIR"), "/README.md"))
        .expect("the README is at the repository root");

    let success = format!("| 0    | —            | {SUCCESS:<54} |");
    assert!(
        readme.contains(&success),
        "the README must carry '{success}'"
    );
    for (exit, name, _, meaning) in TABLE {
        let row = format!(
            "| {exit:<4} | {:<12} | {meaning:<54} |",
            format!("`{name}`")
        );
        assert!(readme.contains(&row), "the README must carry '{row}'");
    }
}

/// The table as the binary publishes it, from the binary itself.
#[test]
fn help_exit_codes_publishes_the_table() {
    let out = run(&["help", "exit-codes"]);
    let text = stdout(&out);

    assert_eq!(exit_code(&out), 0);
    let success = format!("  0    —            {SUCCESS}\n");
    assert!(
        text.contains(&success),
        "help exit-codes must carry '{success}': {text}"
    );
    for (exit, name, _, meaning) in TABLE {
        let row = format!("  {exit:<5}{name:<13}{meaning}\n");
        assert!(
            text.contains(&row),
            "help exit-codes must carry '{row}': {text}"
        );
    }
}
