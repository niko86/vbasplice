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

/// The language layer knows only text (ADR-0004): it names nothing outside
/// itself and `std`. So no path in it starts at the crate's root but its own,
/// and none starts at another crate.
#[test]
fn the_language_layer_names_nothing_outside_itself_and_std() {
    let layer = Path::new(env!("CARGO_MANIFEST_DIR")).join("src/language");
    let manifest =
        std::fs::read_to_string(Path::new(env!("CARGO_MANIFEST_DIR")).join("Cargo.toml")).unwrap();
    let crates = dependencies(&manifest);
    assert!(
        crates.contains(&"serde".to_owned()) && crates.contains(&"encoding_rs".to_owned()),
        "the manifest's dependencies were not read: {crates:?}"
    );
    let files = walk(&layer);
    assert!(!files.is_empty(), "the language layer has modules to check");
    for file in files {
        let name = file.strip_prefix(&layer).unwrap().display().to_string();
        let source = std::fs::read_to_string(&file).unwrap();
        for (at, _) in source.match_indices("crate::") {
            assert!(
                source[at..].starts_with("crate::language"),
                "src/language/{name} names {}; the language layer names nothing of the \
                 crate but itself",
                source[at..].lines().next().unwrap()
            );
        }
        // `super` from the layer's root, or twice from below it, is the
        // crate's root by another name.
        let above = match name.as_str() {
            "mod.rs" => "super::",
            _ => "super::super",
        };
        assert!(
            !source.contains(above),
            "src/language/{name} reaches above the language layer with {above}"
        );
        for dependency in crates.iter().map(String::as_str).chain(["vbasplice"]) {
            assert!(
                !holds_as_a_name(&source, &format!("{dependency}::")),
                "src/language/{name} names the crate {dependency}; the language layer \
                 uses std only"
            );
        }
    }
}

/// The names of the crates a manifest depends on, as code names them: the
/// keys of its `[dependencies]` and `[dev-dependencies]` tables, with `-` as
/// `_`.
fn dependencies(manifest: &str) -> Vec<String> {
    let mut names = Vec::new();
    let mut inside = false;
    for line in manifest.lines() {
        if line.starts_with('[') {
            inside = line.ends_with("dependencies]");
        } else if let Some((name, _)) = line.split_once(" = ").filter(|_| inside) {
            // A continued value's lines are indented, and a key's is not.
            if name
                .chars()
                .all(|c| c.is_ascii_alphanumeric() || c == '-' || c == '_')
            {
                names.push(name.replace('-', "_"));
            }
        }
    }
    names
}

#[test]
fn a_manifests_dependencies_are_its_tables_keys() {
    let manifest = "[package]\nname = \"x\"\n[dependencies]\na-b = \"1\"\nc = { version = \"2\", features = [\n    \"d\",\n] }\n[features]\ne = []\n[dev-dependencies]\nf = { path = \".\" }\n";

    assert_eq!(dependencies(manifest), ["a_b", "c", "f"]);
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
