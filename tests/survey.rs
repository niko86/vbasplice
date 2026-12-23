//! Which code does Excel run in a package it saved, once `Probe` is changed?
//! Issues #33 and #36, the survey of #29, through `office-oracle` (ADR-0002) to
//! a real Excel.
//!
//! The starting packages are kept outside every repository, in the directory
//! [`DIRECTORY`] names. It holds one `.xlsm` per Excel, saved by hand by that
//! Excel and named for it, so a package's stem is the only record here of
//! which Excel saved it. For each, the survey writes the eight variants of
//! `tests/support/variant.rs`, #29's five, #47's two and then #53's one, and
//! after them the `put` row of #61: the starting package with `Probe` made to
//! return `"new"` by the library's own `replace_text`, as a user's `get`,
//! edit, `put` makes it. Each goes into a temporary directory, removed
//! afterwards, and the oracle is asked to run `Probe` in the starting package
//! and in each written package. It prints one row per package asked: the
//! Excel that saved it, the Excel that opened it, the variant (or `put`), the
//! verdict, and what `Probe` returned or why it failed. A package the writer
//! or the library refuses is a row too, saying why.
//!
//! The survey reports and asserts nothing about what Excel did. It fails only
//! where the oracle's own policy fails: `OFFICE_ORACLE=require`, and no
//! answer. It drives Excel, so it is ignored, and runs only when asked for by
//! name on a machine with Excel. Absent the variable it skips, before writing
//! or asking anything. What the variables mean, which files are starting
//! packages and how the table reads are held by the other tests here, on
//! every machine, and none of them asks Excel anything.

mod support;

use std::fmt::Write as _;
use std::path::{Path, PathBuf};

use office_oracle::{Ran, Verdict};

use support::fixture::{Package, Signature, projects};
use support::variant::{Refusal, Variant, write, write_by_put};

/// The variable naming the directory the starting packages live in. Unset is
/// a machine with no starting packages, which says nothing about whether
/// they are on it.
const DIRECTORY: &str = "VBASPLICE_PROBE";

/// The variable naming the Excel that runs the survey, the way the starting
/// packages are named for the Excel that saved them: `mac-16.115.3`, say.
const OPENED_BY: &str = "VBASPLICE_OPENED_BY";

/// The function every starting package holds, and every variant changes.
const PROBE: &str = "Probe";

/// The row of the starting package itself, as Excel saved it.
const ORIGINAL: &str = "original";

/// The row of `put`'s own write: the starting package with `Probe` changed
/// by the library, as a user's `get`, edit, `put` would change it.
const PUT: &str = "put";

/// Over the starting packages and their variants: what `Probe` returns in
/// each, as a table.
#[test]
#[ignore = "drives Excel"]
fn each_starting_package_and_its_variants_are_asked_what_probe_returns() {
    let root = match probe(std::env::var(DIRECTORY).ok().as_deref()) {
        Ok(root) => root,
        Err(why) => {
            eprintln!("skipping: {why}");
            return;
        }
    };
    let opened_by = opened_by(std::env::var(OPENED_BY).ok().as_deref());
    let variants = Scratch::new("variants");
    let mut rows = Vec::new();
    for package in starting_packages(&root) {
        let saved_by = saved_by(&package);
        let bytes = std::fs::read(&package)
            .unwrap_or_else(|err| panic!("starting package {saved_by} could not be read: {err}"));
        let row = |variant: &'static str, outcome| Row {
            saved_by: saved_by.clone(),
            opened_by: opened_by.clone(),
            variant,
            outcome,
        };
        rows.push(row(
            ORIGINAL,
            Outcome::Asked(office_oracle::asked_ran(&package, PROBE)),
        ));
        for variant in Variant::ALL
            .into_iter()
            .chain(Variant::SEPARATING)
            .chain(Variant::FALLBACK)
        {
            let outcome = match write(&bytes, variant) {
                Ok(written) => {
                    let path =
                        variants.put(&written_name(&saved_by, variant.name()), &written.package);
                    Outcome::Asked(office_oracle::asked_ran(&path, PROBE))
                }
                Err(refusal) => Outcome::NotWritten(refusal),
            };
            rows.push(row(variant.name(), outcome));
        }
        let outcome = match write_by_put(&bytes) {
            Ok(written) => {
                let path = variants.put(&written_name(&saved_by, PUT), &written);
                Outcome::Asked(office_oracle::asked_ran(&path, PROBE))
            }
            Err(refusal) => Outcome::NotWritten(refusal),
        };
        rows.push(row(PUT, outcome));
    }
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

/// The Excel running the survey, read from what [`OPENED_BY`] is set to.
/// Unset or blank, it is the operating system, which is all the survey can
/// tell of it unaided.
fn opened_by(set: Option<&str>) -> String {
    match set.map(str::trim) {
        Some(set) if !set.is_empty() => set.to_owned(),
        _ => std::env::consts::OS.to_owned(),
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

/// The file the row `row` of the package `saved_by` is written to, `row`
/// being a variant's name or [`PUT`]: the stem and the row, in letters,
/// digits, dots and hyphens only, so that the oracle can watch for it by
/// name in a window title.
fn written_name(saved_by: &str, row: &str) -> String {
    format!(
        "{saved_by}-{}.xlsm",
        row.replace(", ", "-").replace(' ', "-")
    )
}

/// One package asked, or not written, and what came of it.
struct Row {
    saved_by: String,
    opened_by: String,
    variant: &'static str,
    outcome: Outcome,
}

/// What came of one package.
enum Outcome {
    /// The writer would not write the variant, and why. A finding, not a
    /// failure.
    NotWritten(Refusal),
    /// What the oracle said: `None` where it could not answer, which it has
    /// already said why; the verdict where Excel would not open the package
    /// clean, so `Probe` was not run; and otherwise what `Probe` did.
    Asked(Option<Result<Ran, Verdict>>),
}

/// A verdict as the table gives it.
fn label(verdict: Option<&Verdict>) -> String {
    match verdict {
        Some(Verdict::Clean) => "clean".to_owned(),
        Some(Verdict::Repair(_)) => "repair".to_owned(),
        Some(Verdict::Unavailable(why)) => format!("unavailable: {why}"),
        None => "no answer".to_owned(),
    }
}

/// The verdict and `Probe` columns of a row. `Probe` was run only after a
/// clean open, so every other row leaves its column empty. What it returned
/// is quoted, so that an empty string still shows; what Excel showed instead
/// is not, because it is Excel's error value and not the function's.
fn said(outcome: &Outcome) -> [String; 2] {
    let not_written = |why: &str| [format!("not written: {why}"), String::new()];
    match outcome {
        Outcome::NotWritten(Refusal::Signed) => not_written("the package is signed"),
        Outcome::NotWritten(Refusal::NoPCode) => not_written("Probe's module has no p-code"),
        Outcome::NotWritten(Refusal::NoProbe(why) | Refusal::Unsuitable(why)) => not_written(why),
        Outcome::Asked(Some(Ok(ran))) => [
            label(Some(&Verdict::Clean)),
            match ran {
                Ran::Returned(value) => format!("{value:?}"),
                Ran::Failed(shown) => format!("failed: {shown}"),
            },
        ],
        Outcome::Asked(Some(Err(verdict))) => [label(Some(verdict)), String::new()],
        Outcome::Asked(None) => [label(None), String::new()],
    }
}

/// The columns of the table.
const HEADINGS: [&str; 5] = ["saved by", "opened by", "variant", "verdict", "Probe"];

/// The survey as text: how many packages the oracle answered for, then one
/// row per package, under [`HEADINGS`]. Each column is as wide as its widest
/// cell, and no line ends in spaces.
fn table(rows: &[Row]) -> String {
    let lines: Vec<[String; 5]> = std::iter::once(HEADINGS.map(str::to_owned))
        .chain(rows.iter().map(|row| {
            let [verdict, probe] = said(&row.outcome);
            [
                row.saved_by.clone(),
                row.opened_by.clone(),
                row.variant.to_owned(),
                verdict,
                probe,
            ]
        }))
        .collect();
    let mut widths = [0; 5];
    for line in &lines {
        for (width, cell) in widths.iter_mut().zip(line) {
            *width = (*width).max(cell.chars().count());
        }
    }
    let answered = rows
        .iter()
        .filter(|row| matches!(row.outcome, Outcome::Asked(Some(_))))
        .count();
    let mut out = format!("{answered} of {} packages answered:\n", rows.len());
    for line in &lines {
        let mut text = String::from(" ");
        for (cell, width) in line.iter().zip(widths) {
            let _ = write!(text, " {cell:<width$} ");
        }
        let _ = writeln!(out, "{}", text.trim_end());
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
fn the_excel_that_opened_a_package_is_the_variable_or_else_the_operating_system() {
    for set in [None, Some(""), Some("  ")] {
        assert_eq!(opened_by(set), std::env::consts::OS);
    }
    assert_eq!(opened_by(Some(" mac-16.115.3 ")), "mac-16.115.3");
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
        directory.put(name, b"");
    }
    let names: Vec<String> = starting_packages(&directory.0)
        .iter()
        .map(|package| saved_by(package))
        .collect();
    assert_eq!(names, ["first", "second"]);
}

#[test]
fn each_variant_is_written_under_the_starting_package_stem_and_its_own_name() {
    let names: Vec<String> = Variant::ALL
        .into_iter()
        .map(|variant| written_name("mac-16.115.3", variant.name()))
        .collect();
    assert_eq!(
        names,
        [
            "mac-16.115.3-stomp.xlsm",
            "mac-16.115.3-version-only.xlsm",
            "mac-16.115.3-purge.xlsm",
            "mac-16.115.3-purge-several-chunks.xlsm",
            "mac-16.115.3-purge-raw-chunk.xlsm",
        ]
    );
}

#[test]
fn the_two_variants_of_47_are_written_under_their_own_names() {
    let names = Variant::SEPARATING.map(|variant| written_name("mac-16.115.3", variant.name()));
    assert_eq!(
        names,
        [
            "mac-16.115.3-purge-raw-chunk-own-line-endings.xlsm",
            "mac-16.115.3-purge-compressed-chunk-CRLF-padding.xlsm",
        ]
    );
}

#[test]
fn the_variant_of_53_is_written_under_its_own_name() {
    let names = Variant::FALLBACK.map(|variant| written_name("mac-16.115.3", variant.name()));
    assert_eq!(names, ["mac-16.115.3-purge-every-module.xlsm"]);
}

#[test]
fn a_refused_variant_says_it_was_not_written_and_why_and_shows_no_probe() {
    let said = |refusal| said(&Outcome::NotWritten(refusal));
    assert_eq!(
        said(Refusal::Signed),
        ["not written: the package is signed", ""]
    );
    assert_eq!(
        said(Refusal::NoProbe("no module declares Probe".into())),
        ["not written: no module declares Probe", ""]
    );
    assert_eq!(
        said(Refusal::NoPCode),
        ["not written: Probe's module has no p-code", ""]
    );
    assert_eq!(
        said(Refusal::Unsuitable("dir has no terminator".into())),
        ["not written: dir has no terminator", ""]
    );
}

#[test]
fn a_package_asked_shows_the_verdict_and_what_probe_did_only_after_a_clean_open() {
    let said = |answer| said(&Outcome::Asked(answer));
    assert_eq!(said(None), ["no answer", ""]);
    assert_eq!(said(Some(Err(Verdict::Repair(None)))), ["repair", ""]);
    assert_eq!(
        said(Some(Ok(Ran::Returned("old".into())))),
        ["clean", "\"old\""]
    );
    assert_eq!(
        said(Some(Ok(Ran::Returned(String::new())))),
        ["clean", "\"\""]
    );
    assert_eq!(
        said(Some(Ok(Ran::Failed("#VALUE!".into())))),
        ["clean", "failed: #VALUE!"]
    );
}

#[test]
fn the_table_has_a_column_each_as_wide_as_its_widest_cell() {
    let row = |variant, outcome| Row {
        saved_by: "mac-16.115.3".to_owned(),
        opened_by: "macos".to_owned(),
        variant,
        outcome,
    };
    let rows = [
        row(
            ORIGINAL,
            Outcome::Asked(Some(Ok(Ran::Returned("old".into())))),
        ),
        row(
            "stomp",
            Outcome::Asked(Some(Ok(Ran::Failed("#NAME?".into())))),
        ),
        row(
            "version-only",
            Outcome::Asked(Some(Err(Verdict::Repair(None)))),
        ),
        row("purge", Outcome::Asked(None)),
        row("purge, raw chunk", Outcome::NotWritten(Refusal::NoPCode)),
    ];
    assert_eq!(
        table(&rows),
        "3 of 5 packages answered:\n\
         \x20 saved by      opened by  variant           verdict                                    Probe\n\
         \x20 mac-16.115.3  macos      original          clean                                      \"old\"\n\
         \x20 mac-16.115.3  macos      stomp             clean                                      failed: #NAME?\n\
         \x20 mac-16.115.3  macos      version-only      repair\n\
         \x20 mac-16.115.3  macos      purge             no answer\n\
         \x20 mac-16.115.3  macos      purge, raw chunk  not written: Probe's module has no p-code\n"
    );
}

#[test]
fn the_put_row_is_written_under_its_own_name() {
    assert_eq!(written_name("mac-16.115.3", PUT), "mac-16.115.3-put.xlsm");
}

/// The starting package's shape, built in code: an `.xlsm` whose `Module1`
/// holds `Probe`, returning `"old"`, ahead of its p-code, beside two
/// document modules and a class.
fn starting_package() -> Package {
    let (_, project) = projects()
        .into_iter()
        .find(|(name, _)| *name == "plain")
        .expect("the plain fixture project");
    Package::new(project.build())
}

#[test]
fn put_writes_the_starting_package_with_probe_returning_new_and_its_p_code_gone() {
    let written = write_by_put(&starting_package().build()).expect("the put row is written");

    let Ok(vbasplice::Opened::VbaProject(mut project)) = vbasplice::open(&written) else {
        panic!("the put row reopens as a package with a VBA project");
    };
    let modules = project.modules().unwrap();
    let module = modules.find("Module1").unwrap();
    let source = modules.decode(&project.source(module).unwrap());
    assert_eq!(
        source.text,
        "Attribute VB_Name = \"Module1\"\r\nOption Explicit\r\n\r\n\
         Public Function Probe() As String\r\n    Probe = \"new\"\r\nEnd Function\r\n"
    );
    assert!(!module.has_p_code(), "put's write, not a stomp");
}

#[test]
fn a_put_the_library_refuses_is_not_written_and_says_the_librarys_reason() {
    let signed = starting_package().signed_with(Signature::Original).build();

    let Err(refusal) = write_by_put(&signed) else {
        panic!("a signed package is refused");
    };
    let [verdict, probe] = said(&Outcome::NotWritten(refusal));
    assert!(verdict.starts_with("not written: "), "{verdict}");
    assert!(verdict.contains("signed"), "{verdict}");
    assert_eq!(probe, "");
}

/// A directory built in the temporary directory, outside the repository, and
/// removed when it is dropped, whatever happened before.
struct Scratch(PathBuf);

impl Scratch {
    fn new(name: &str) -> Self {
        let root =
            std::env::temp_dir().join(format!("vbasplice-survey-{name}-{}", std::process::id()));
        let _ = std::fs::remove_dir_all(&root);
        std::fs::create_dir_all(&root).unwrap();
        Scratch(root)
    }

    /// Write `bytes` to `path` under the directory, and say where.
    fn put(&self, path: &str, bytes: &[u8]) -> PathBuf {
        let path = self.0.join(path);
        std::fs::create_dir_all(path.parent().unwrap()).unwrap();
        std::fs::write(&path, bytes).unwrap();
        path
    }
}

impl Drop for Scratch {
    fn drop(&mut self) {
        let _ = std::fs::remove_dir_all(&self.0);
    }
}
