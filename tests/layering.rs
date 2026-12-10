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
                !source.contains(forbidden),
                "src/{name} names {forbidden}; the library works on &[u8], and only the binary reads files"
            );
        }
        checked += 1;
    }
    assert!(checked > 0, "the library has modules to check");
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
