//! The binary is the only code that touches the filesystem: the library works
//! on bytes it is handed, so a test or another program can hand it a package
//! that was never a file. Read from the source, because what is held is where
//! code lives rather than what it does.

use std::path::Path;

/// The binary's own modules, which may.
const BINARY: [&str; 2] = ["main.rs", "cli.rs"];

#[test]
fn only_the_binary_reaches_for_the_filesystem() {
    let src = Path::new(env!("CARGO_MANIFEST_DIR")).join("src");
    let mut checked = 0;
    for entry in walk(&src) {
        let name = entry
            .strip_prefix(&src)
            .unwrap()
            .to_string_lossy()
            .into_owned();
        if BINARY.contains(&name.as_str()) {
            continue;
        }
        let source = std::fs::read_to_string(&entry).unwrap();
        for forbidden in [
            "std::fs",
            "fs::",
            "{fs",
            " fs,",
            "File::",
            "OpenOptions",
            "read_dir",
            ".exists()",
            ".metadata()",
            "canonicalize",
        ] {
            assert!(
                !holds_as_a_name(&source, forbidden),
                "src/{name} names {forbidden}; the library works on &[u8], and only the binary reads files"
            );
        }
        checked += 1;
    }
    assert!(checked > 0, "the library has modules to check");
}

/// Whether `source` holds `pattern` where it starts a name: `File::` is
/// `std::fs::File`, but `CompoundFile::` is `cfb`'s compound file, which works
/// on bytes. A pattern that starts with punctuation matches anywhere.
fn holds_as_a_name(source: &str, pattern: &str) -> bool {
    let is_ident = |c: char| c.is_alphanumeric() || c == '_';
    if !pattern.starts_with(is_ident) {
        return source.contains(pattern);
    }
    source
        .match_indices(pattern)
        .any(|(at, _)| !source[..at].ends_with(is_ident))
}

#[test]
fn a_name_that_ends_in_a_forbidden_one_is_not_it() {
    assert!(holds_as_a_name("let f = File::open(p);", "File::"));
    assert!(holds_as_a_name("std::fs::read(p)", "fs::"));
    assert!(!holds_as_a_name("CompoundFile::open_strict(c)", "File::"));
    assert!(holds_as_a_name(
        "CompoundFile::new(); File::create(p)",
        "File::"
    ));
    assert!(holds_as_a_name("path.exists()", ".exists()"));
}

fn walk(dir: &Path) -> Vec<std::path::PathBuf> {
    let mut files = Vec::new();
    for entry in std::fs::read_dir(dir).unwrap() {
        let path = entry.unwrap().path();
        if path.is_dir() {
            files.extend(walk(&path));
        } else if path.extension().is_some_and(|ext| ext == "rs") {
            files.push(path);
        }
    }
    files
}
