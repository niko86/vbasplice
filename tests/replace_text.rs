//! `replace_text` at the library seam: the source given as text, encoded into
//! the project's code page with the tables `get` decodes with. What comes
//! back is read through the public readers, as `get` reads it, so the tests
//! check the round trip a caller makes: `get`, edit, put, `get`.
//!
//! What a replace does to the streams is `tests/replace.rs`'s, through the
//! raw path both share.
//!
//! Every input is built by the fixture builder; none was saved by Office.

mod support;

use support::fixture::{Module, Project, projects};
use vbasplice::{ErrorCode, Opened, VbaProject, open, replace_text};

/// The fixture of `projects()` called `name`.
fn fixture(name: &str) -> Vec<u8> {
    projects()
        .into_iter()
        .find(|(found, _)| *found == name)
        .unwrap_or_else(|| panic!("no fixture called {name}"))
        .1
        .build()
}

fn opened(bytes: &[u8]) -> VbaProject {
    match open(bytes).unwrap() {
        Opened::VbaProject(project) => project,
        Opened::NoVbaProject => panic!("a VBA project"),
    }
}

/// The source of `name` as `get` prints it, and as it is stored.
fn get(bytes: &[u8], name: &str) -> (String, Vec<u8>) {
    let mut project = opened(bytes);
    let modules = project.modules().unwrap();
    let stored = project.source(modules.find(name).unwrap()).unwrap();
    let text = modules.decode(&stored);
    assert!(!text.replaced, "{name} decodes");
    (text.text, stored)
}

/// `get`, then `extra` appended, then `replace_text`, then `get` again: what
/// the second `get` printed and what was stored.
fn round_trip(input: &[u8], name: &str, extra: &str) -> (String, String, Vec<u8>) {
    let (text, _) = get(input, name);
    let edited = format!("{text}{extra}");
    let replaced = replace_text(input, name, &edited).unwrap();
    assert!(replaced.changed);
    let output = replaced.bytes.expect("a change gives back bytes");
    let (read_back, stored) = get(&output, name);
    (edited, read_back, stored)
}

/// The project's only module, `Module1`, in `code_page`.
fn in_code_page(code_page: u16) -> Vec<u8> {
    Project::new()
        .code_page(code_page)
        .module(Module::procedural("Module1"))
        .build()
}

#[test]
fn an_ascii_source_round_trips() {
    let (edited, read_back, stored) = round_trip(
        &fixture("plain"),
        "Module1",
        "\r\nPublic Sub Added()\r\n    Debug.Print \"added\"\r\nEnd Sub\r\n",
    );

    assert_eq!(read_back, edited);
    assert_eq!(stored, edited.as_bytes());
}

#[test]
fn a_source_beyond_ascii_round_trips_in_1252() {
    let (edited, read_back, stored) =
        round_trip(&fixture("plain"), "Module1", "' café, naïve, 5 €\r\n");

    assert_eq!(read_back, edited);
    assert!(
        stored.ends_with(b"' caf\xE9, na\xEFve, 5 \x80\r\n"),
        "stored in 1252: {stored:?}"
    );
}

/// The module's name is not ASCII either, so the `VB_Name` line `get` prints
/// is encoded before it is checked against the name stored.
#[test]
fn a_source_beyond_ascii_round_trips_in_1251() {
    let (edited, read_back, stored) =
        round_trip(&fixture("code page 1251"), "Модуль1", "' Привет\r\n");

    assert_eq!(read_back, edited);
    assert!(edited.starts_with("Attribute VB_Name = \"Модуль1\""));
    assert!(
        stored.ends_with(b"' \xCF\xF0\xE8\xE2\xE5\xF2\r\n"),
        "stored in 1251: {stored:?}"
    );
}

#[test]
fn a_source_beyond_ascii_round_trips_in_932() {
    let (edited, read_back, stored) = round_trip(&in_code_page(932), "Module1", "' テスト\r\n");

    assert_eq!(read_back, edited);
    assert!(
        stored.ends_with(b"' \x83\x65\x83\x58\x83\x67\r\n"),
        "stored in 932: {stored:?}"
    );
}

#[test]
fn the_stored_source_as_text_changes_nothing() {
    let input = fixture("code page 1251");
    let (text, _) = get(&input, "Модуль1");

    let replaced = replace_text(&input, "модуль1", &text).unwrap();

    assert!(!replaced.changed);
    assert_eq!(replaced.bytes, None);
}

/// Text the code page cannot hold is refused, naming the character and where
/// it is, by line and column, as an editor shows them.
#[test]
fn a_character_the_code_page_cannot_hold_is_refused() {
    let source = "Attribute VB_Name = \"Module1\"\r\n\r\n' tab\there: Привет\r\n";

    let err = replace_text(&in_code_page(1252), "Module1", source).unwrap_err();

    assert_eq!(err.code(), ErrorCode::Refused);
    let message = err.message();
    assert!(message.contains("П (U+041F)"), "{message}");
    assert!(message.contains("line 3, column 13"), "{message}");
    assert!(message.contains("code page 1252"), "{message}");
}

/// A character beyond the Basic Multilingual Plane is one character, in one
/// column.
#[test]
fn a_character_beyond_the_bmp_is_named_whole() {
    let source = "Attribute VB_Name = \"Module1\"\r\n' 🙂\r\n";

    let err = replace_text(&in_code_page(1252), "Module1", source).unwrap_err();

    assert_eq!(err.code(), ErrorCode::Refused);
    let message = err.message();
    assert!(message.contains("🙂 (U+1F642)"), "{message}");
    assert!(message.contains("line 2, column 3"), "{message}");
}

/// Shift_JIS as `encoding_rs` encodes it stores the yen sign as the byte
/// that decodes to a backslash, so the yen sign would not come back: it is
/// refused like a character there is no byte for.
#[test]
fn a_character_that_would_come_back_as_another_is_refused() {
    let source = "Attribute VB_Name = \"Module1\"\r\n' 100¥\r\n";

    let err = replace_text(&in_code_page(932), "Module1", source).unwrap_err();

    assert_eq!(err.code(), ErrorCode::Refused);
    let message = err.message();
    assert!(message.contains("¥ (U+00A5)"), "{message}");
    assert!(message.contains("line 2, column 6"), "{message}");
}

#[test]
fn an_ascii_source_is_written_in_a_code_page_0_project() {
    let input = in_code_page(0);
    let source = "Attribute VB_Name = \"Module1\"\r\nOption Private Module\r\n";

    let replaced = replace_text(&input, "Module1", source).unwrap();

    let output = replaced.bytes.expect("a change gives back bytes");
    assert_eq!(get(&output, "Module1").1, source.as_bytes());
}

/// Code page 0 means whatever code page the machine that saved the project
/// used, so there is no telling how to store anything beyond ASCII.
#[test]
fn a_source_beyond_ascii_is_refused_in_a_code_page_0_project() {
    let source = "Attribute VB_Name = \"Module1\"\r\n' café\r\n";

    let err = replace_text(&in_code_page(0), "Module1", source).unwrap_err();

    assert_eq!(err.code(), ErrorCode::Refused);
    let message = err.message();
    assert!(message.contains("code page 0"), "{message}");
    assert!(message.contains("é (U+00E9)"), "{message}");
    assert!(message.contains("line 2, column 6"), "{message}");
    assert!(message.contains("--raw"), "{message}");
}

/// The text path keeps the raw path's guards: the encoded source must still
/// name its module.
#[test]
fn a_text_source_naming_another_module_is_refused() {
    let source = "Attribute VB_Name = \"Module2\"\r\n";

    let err = replace_text(&in_code_page(1252), "Module1", source).unwrap_err();

    assert_eq!(err.code(), ErrorCode::Refused);
    assert!(err.message().contains("Module2"), "{}", err.message());
}

/// Bytes that are not UTF-8 are refused before any project is opened, at the
/// first byte that is not, by byte offset and by line and column.
#[test]
fn bytes_that_are_not_utf_8_are_refused_where_they_stop_being_it() {
    let source = b"Attribute VB_Name = \"Module1\"\r\n' caf\xE9\r\n";

    let err = vbasplice::text::from_utf8(source).unwrap_err();

    assert_eq!(err.code(), ErrorCode::Refused);
    let message = err.message();
    assert!(message.contains("byte offset 36"), "{message}");
    assert!(message.contains("line 2, column 6"), "{message}");
    assert!(message.contains("--raw"), "{message}");
}

#[test]
fn utf_8_is_read_as_it_is() {
    let source = "Attribute VB_Name = \"Module1\"\r\n' café\r\n";

    assert_eq!(
        vbasplice::text::from_utf8(source.as_bytes()).unwrap(),
        source
    );
}

/// A source an editor saved with a UTF-8 byte-order mark, which Notepad on
/// Windows can: `get`, edit, the mark put before it, `replace_text`, `get`.
/// The mark is dropped, so what comes back is the edited text without it,
/// stored as if it had never been there.
fn round_trip_with_a_mark(input: &[u8], name: &str, extra: &str) {
    let (text, _) = get(input, name);
    let edited = format!("{text}{extra}");

    let replaced = replace_text(input, name, &format!("\u{FEFF}{edited}")).unwrap();

    assert!(replaced.changed);
    let output = replaced.bytes.expect("a change gives back bytes");
    let unmarked = replace_text(input, name, &edited).unwrap().bytes.unwrap();
    assert_eq!(output, unmarked, "written as if it had no mark");
    let (read_back, stored) = get(&output, name);
    assert_eq!(read_back, edited);
    assert!(!stored.starts_with(b"\xEF\xBB\xBF"), "{stored:?}");
}

#[test]
fn a_leading_byte_order_mark_is_dropped_in_1252() {
    round_trip_with_a_mark(&fixture("plain"), "Module1", "' café\r\n");
}

#[test]
fn a_leading_byte_order_mark_is_dropped_in_1251() {
    round_trip_with_a_mark(&fixture("code page 1251"), "Модуль1", "' Привет\r\n");
}

/// The no-change check compares after the mark is dropped.
#[test]
fn the_stored_source_behind_a_byte_order_mark_changes_nothing() {
    let input = fixture("plain");
    let (text, _) = get(&input, "Module1");

    let replaced = replace_text(&input, "Module1", &format!("\u{FEFF}{text}")).unwrap();

    assert!(!replaced.changed);
    assert_eq!(replaced.bytes, None);
}

/// Only a mark at the very start is dropped: anywhere else U+FEFF is a
/// character like any other, which code page 1252 cannot hold.
#[test]
fn a_byte_order_mark_that_is_not_first_is_refused_in_1252() {
    let source = "Attribute VB_Name = \"Module1\"\r\n' \u{FEFF}\r\n";

    let err = replace_text(&in_code_page(1252), "Module1", source).unwrap_err();

    assert_eq!(err.code(), ErrorCode::Refused);
    let message = err.message();
    assert!(message.contains("U+FEFF"), "{message}");
    assert!(message.contains("line 2, column 3"), "{message}");
}

/// Only one mark is dropped: a second, now first, is a character.
#[test]
fn a_second_byte_order_mark_is_refused_in_1252() {
    let source = "\u{FEFF}\u{FEFF}Attribute VB_Name = \"Module1\"\r\n";

    let err = replace_text(&in_code_page(1252), "Module1", source).unwrap_err();

    assert_eq!(err.code(), ErrorCode::Refused);
    let message = err.message();
    assert!(message.contains("U+FEFF"), "{message}");
    assert!(message.contains("line 1"), "{message}");
}
