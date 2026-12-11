//! Does Excel open the package it saved itself? Issue #33, the first step of
//! #29's survey, and the thinnest path from vbasplice through `excel-oracle`
//! (ADR-0002) to a real Excel.
//!
//! The starting packages are kept outside every repository, in the directory
//! [`DIRECTORY`] names. It holds one `.xlsm` per Excel, saved by hand by that
//! Excel and named for it, so a package's stem is the only record here of
//! which Excel saved it. The survey asks the oracle whether each opens, and
//! prints one row per package: the Excel that saved it, and the verdict.
//!
//! The survey reports and asserts nothing about a verdict. It fails only
//! where the oracle's own policy fails: `EXCEL_ORACLE=require`, and no
//! answer. It drives Excel, so it is ignored, and runs only when asked for by
//! name on a machine with Excel. Absent the variable it skips. What an unset
//! variable means, which files are starting packages and how the table reads
//! are held by the other tests here, on every machine, and none of them asks
//! Excel anything.

use std::fmt::Write as _;
use std::path::{Path, PathBuf};

use excel_oracle::Verdict;

/// The variable naming the directory the starting packages live in. Unset is
/// a machine with no starting packages, which says nothing about whether
/// they are on it.
const DIRECTORY: &str = "VBASPLICE_PROBE";

/// Over the starting packages: what Excel makes of each, as a table.
#[test]
#[ignore = "drives Excel"]
fn each_starting_package_is_asked_whether_excel_opens_it() {
    let root = match probe(std::env::var(DIRECTORY).ok().as_deref()) {
        Ok(root) => root,
        Err(why) => {
            eprintln!("skipping: {why}");
            return;
        }
    };
    let rows: Vec<Row> = starting_packages(&root)
        .iter()
        .map(|package| Row {
            saved_by: saved_by(package),
            verdict: excel_oracle::asked(package),
        })
        .collect();
    eprintln!("{}", table(&rows));
}

/// The directory of starting packages, read from what [`DIRECTORY`] is set
/// to, or why there is none and the survey is to skip. Apart from the
/// environment, so that a test can say what each setting means without
/// setting anything.
///
/// The survey prints the reason rather than swallowing it, because a test
/// that quietly skipped is one nobody notices has stopped running.
fn probe(set: Option<&str>) -> Result<PathBuf, String> {
    match set.map(str::trim) {
        Some(set) if !set.is_empty() => Ok(PathBuf::from(set)),
        _ => Err(format!(
            "{DIRECTORY} is not set, so there are no starting packages"
        )),
    }
}

/// Every starting package in `directory`, in order of name. Only files
/// directly in it count, and only `.xlsm`s. Anything else is passed over
/// without a word, as the corpus survey passes it over: Excel's lock files
/// (`~$` in front of a package's name) are not packages, and anything
/// starting with a dot is the operating system's.
///
/// A variable naming a directory that cannot be read is a broken setting
/// rather than an absent probe, so it fails.
fn starting_packages(directory: &Path) -> Vec<PathBuf> {
    let entries = std::fs::read_dir(directory)
        .unwrap_or_else(|err| panic!("{DIRECTORY} must name a readable directory: {err}"));
    let mut packages: Vec<PathBuf> = entries
        .map(|entry| entry.expect("an entry of the probe directory").path())
        .filter(|path| {
            let name = path
                .file_name()
                .map(|name| name.to_string_lossy().into_owned())
                .unwrap_or_default();
            path.is_file()
                && !name.starts_with('.')
                && !name.starts_with("~$")
                && path
                    .extension()
                    .is_some_and(|extension| extension.eq_ignore_ascii_case("xlsm"))
        })
        .collect();
    packages.sort();
    packages
}

/// Which Excel saved `package`: its stem, which is how it was named.
fn saved_by(package: &Path) -> String {
    package
        .file_stem()
        .map(|stem| stem.to_string_lossy().into_owned())
        .unwrap_or_default()
}

/// One starting package and what the oracle made of it: `None` where it
/// could not answer, which the oracle has already said why.
struct Row {
    saved_by: String,
    verdict: Option<Verdict>,
}

/// A verdict as the table gives it.
fn label(verdict: Option<&Verdict>) -> String {
    match verdict {
        Some(Verdict::Clean) => "clean".to_owned(),
        Some(Verdict::Repair) => "repair".to_owned(),
        Some(Verdict::Unavailable(why)) => format!("unavailable: {why}"),
        None => "no answer".to_owned(),
    }
}

/// The survey as text: how many packages the oracle answered for, then one
/// row per starting package, the Excel that saved it and the verdict.
fn table(rows: &[Row]) -> String {
    let heading = "saved by";
    let width = rows
        .iter()
        .map(|row| row.saved_by.chars().count())
        .chain([heading.len()])
        .max()
        .unwrap_or_default();
    let mut out = String::new();
    let _ = writeln!(
        out,
        "{} of {} starting packages answered:\n  {heading:<width$}  verdict",
        rows.iter().filter(|row| row.verdict.is_some()).count(),
        rows.len()
    );
    for row in rows {
        let _ = writeln!(
            out,
            "  {:<width$}  {}",
            row.saved_by,
            label(row.verdict.as_ref())
        );
    }
    out
}

#[test]
fn an_unset_or_blank_variable_is_a_skip_that_names_it() {
    for set in [None, Some(""), Some("  ")] {
        let why = probe(set).expect_err("no directory, so nothing to ask");
        assert_eq!(
            why,
            format!("{DIRECTORY} is not set, so there are no starting packages")
        );
    }
}

#[test]
fn a_set_variable_names_the_directory() {
    assert_eq!(
        probe(Some(" /somewhere/probe ")),
        Ok(PathBuf::from("/somewhere/probe"))
    );
}

#[test]
fn only_the_xlsm_files_directly_in_the_directory_are_starting_packages_in_order_of_name() {
    let directory = Scratch::new("listing");
    for name in [
        "second.xlsm",
        "first.XLSM",
        "~$second.xlsm",
        ".hidden.xlsm",
        "notes.txt",
        "book.xlsx",
        "folder.xlsm/third.xlsm",
    ] {
        directory.put(name);
    }
    let names: Vec<String> = starting_packages(&directory.0)
        .iter()
        .map(|package| saved_by(package))
        .collect();
    assert_eq!(names, ["first", "second"]);
}

#[test]
fn a_row_is_the_excel_that_saved_the_package_and_the_verdict() {
    let rows = [
        Row {
            saved_by: "one".to_owned(),
            verdict: Some(Verdict::Clean),
        },
        Row {
            saved_by: "a longer name".to_owned(),
            verdict: Some(Verdict::Repair),
        },
        Row {
            saved_by: "another".to_owned(),
            verdict: None,
        },
    ];
    assert_eq!(
        table(&rows),
        "2 of 3 starting packages answered:\n\
         \x20 saved by       verdict\n\
         \x20 one            clean\n\
         \x20 a longer name  repair\n\
         \x20 another        no answer\n"
    );
}

/// A directory of empty files built in the temporary directory and removed
/// when it is dropped. Their names are all that is read.
struct Scratch(PathBuf);

impl Scratch {
    fn new(name: &str) -> Self {
        let root =
            std::env::temp_dir().join(format!("vbasplice-survey-{name}-{}", std::process::id()));
        let _ = std::fs::remove_dir_all(&root);
        std::fs::create_dir_all(&root).unwrap();
        Scratch(root)
    }

    fn put(&self, path: &str) {
        let path = self.0.join(path);
        std::fs::create_dir_all(path.parent().unwrap()).unwrap();
        std::fs::write(path, b"").unwrap();
    }
}

impl Drop for Scratch {
    fn drop(&mut self) {
        let _ = std::fs::remove_dir_all(&self.0);
    }
}
