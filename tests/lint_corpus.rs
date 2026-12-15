//! What do the rules find across the corpus, and is every source there its
//! tokens? Issue #86, for the spec in #79.
//!
//! The corpus is a directory of real packages, vendor material, kept outside
//! this repository in the directory [`DIRECTORY`] names. This survey walks
//! every package under it, at any depth and in any layout, reads every
//! module's source, and runs every rule on it that its package's host lets
//! run: a rule about Excel is run on the modules of the packages whose main
//! document says Excel. A module that many packages hold is counted once:
//! two modules are the same one where their fp2 fingerprints are, which is
//! their name, their type and their source.
//!
//! It fails on one thing: a source whose tokens do not concatenate back to
//! it byte for byte, which is what a later rewrite stands on (ADR-0005). A
//! finding is never a failure, and neither is a package that cannot be
//! opened or a source that does not decode: each is counted and reported.
//!
//! The survey reports counts, and locates a source that is not its tokens by
//! ordinals: the package's place among the packages walked, in order of
//! path, and the module's place among that package's modules in order of
//! name, which is the row the `fingerprint` verb gives it. Never by a name:
//! a package's name, a module's and a path can each name the organisation
//! the corpus came from, and the report is written to be pasted into a
//! public issue.
//!
//! Absent the variable there is no corpus and its test skips. The survey
//! itself is held by the other tests here, over directories of fixtures
//! built in the temporary directory, on every machine. No real source can
//! miss the round trip today, so those tests hand the survey a tokenizer
//! that loses bytes, to hold what it reports and that it fails.

mod support;

use std::collections::BTreeSet;
use std::fmt::Write as _;
use std::path::{Path, PathBuf};

use support::fixture::{Host as Kind, Module, Package, Project};
use vbasplice::fingerprint::{self, Scheme};
use vbasplice::language::{self, Host, Rule};
use vbasplice::{Opened, open};

/// The variable naming the directory the corpus lives in. Unset is a machine
/// with no corpus, which says nothing about whether the corpus is on it.
const DIRECTORY: &str = "VBASPLICE_CORPUS";

/// What cuts a source into its tokens: `language::tokens`, or in a test of
/// the failure, something that loses bytes.
type Tokenizer = for<'a> fn(&'a str) -> Vec<&'a str>;

/// Over the corpus: every source is its tokens, concatenated. What the rules
/// find is printed, and fails nothing.
#[test]
fn across_the_corpus_every_source_is_its_tokens_and_the_findings_are_counted() {
    let Some(root) = corpus() else {
        return;
    };

    let survey = survey(&root, language::tokens);
    eprintln!("{}", report(&survey));

    if let Err(misses) = verdict(&survey) {
        panic!("{misses}");
    }
}

/// The corpus, or `None` where there is none and its test is to skip.
///
/// The reason is printed rather than swallowed, because a test that quietly
/// skipped is one nobody notices has stopped running. A variable naming a
/// directory that is not there is a broken setting rather than an absent
/// corpus, so it fails.
fn corpus() -> Option<PathBuf> {
    let set = std::env::var(DIRECTORY).unwrap_or_default();
    if set.trim().is_empty() {
        eprintln!("skipping: {DIRECTORY} is not set, so there is no corpus");
        return None;
    }
    let root = PathBuf::from(set.trim());
    assert!(root.is_dir(), "{DIRECTORY} does not name a directory");
    Some(root)
}

/// What the survey found, in counts and ordinals.
#[derive(Debug, Default, PartialEq, Eq)]
struct Survey {
    /// The packages under the corpus.
    packages: usize,
    /// Those with a VBA project whose modules could be listed.
    with_project: usize,
    /// The packages that could not be opened, or whose modules could not be
    /// listed.
    unopened: usize,
    /// The directories that could not be listed.
    unlisted: usize,
    /// The modules the packages hold, one counted in every package that
    /// holds it.
    held: usize,
    /// The distinct modules: those of different fp2 fingerprints. Everything
    /// below but `unread` and `undecoded` is counted over these.
    distinct: usize,
    /// The distinct sources that do not decode from their project's code
    /// page, which are not fingerprinted and not among `distinct`.
    undecoded: usize,
    /// The sources that could not be read from their module stream, one
    /// counted in every package that holds it.
    unread: usize,
    /// The distinct modules with code, as [`has_code`] says.
    with_code: usize,
    /// The distinct modules that a package whose host is Excel holds: those
    /// the rules about Excel are run on.
    in_excel: usize,
    /// Each rule of `Rule::ALL`, in that order.
    rules: Vec<Count>,
    /// The distinct modules whose tokens do not concatenate back to their
    /// source.
    misses: Vec<Miss>,
}

/// What one rule found over the distinct modules.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
struct Count {
    rule: Rule,
    /// Its findings.
    findings: usize,
    /// The modules with at least one.
    modules: usize,
}

/// A source that is not its tokens, located by ordinals, each counted from 1.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
struct Miss {
    /// The place, among the packages walked in order of path, of the first
    /// one that holds the module.
    package: usize,
    /// The module's place among that package's modules, in order of name.
    module: usize,
    /// How many bytes from its start the source and its tokens agree for.
    agree: usize,
    /// How many bytes the source is.
    bytes: usize,
}

impl Survey {
    /// The findings of the rule with this id, and the modules with any.
    fn rule(&self, id: &str) -> Option<(usize, usize)> {
        self.rules
            .iter()
            .find(|count| count.rule.id() == id)
            .map(|count| (count.findings, count.modules))
    }
}

/// Read every package under `root`, and run every rule its host lets run on
/// every distinct module, cutting each source into tokens with `tokens`.
///
/// Nothing is written, and nothing it records names a path or a module.
fn survey(root: &Path, tokens: Tokenizer) -> Survey {
    let mut survey = Survey {
        rules: Rule::ALL
            .into_iter()
            .map(|rule| Count {
                rule,
                findings: 0,
                modules: 0,
            })
            .collect(),
        ..Survey::default()
    };
    let mut found = Vec::new();
    collect(root, &mut found, &mut survey.unlisted);
    found.sort();
    survey.packages = found.len();
    // The fp2 fingerprints seen, and the sources seen that do not decode.
    let mut fingerprinted = BTreeSet::new();
    let mut undecoded = BTreeSet::new();
    // The fp2 fingerprints seen in a package of each host.
    let mut hosted = BTreeSet::new();
    for (package, path) in found.iter().enumerate() {
        let opened = std::fs::read(path).map(|bytes| open(&bytes));
        let mut project = match opened {
            Ok(Ok(Opened::VbaProject(project))) => project,
            Ok(Ok(Opened::NoVbaProject)) => continue,
            Ok(Err(_)) | Err(_) => {
                survey.unopened += 1;
                continue;
            }
        };
        let Ok(modules) = project.modules() else {
            survey.unopened += 1;
            continue;
        };
        survey.with_project += 1;
        // The host the package's main document says: a rule about Excel is
        // run on the modules of an Excel package, and on no other's.
        let host = project.host();
        // By the bytes of their names, as `fingerprint` orders them.
        let mut ordered: Vec<_> = modules.iter().collect();
        ordered.sort_by_key(|module| module.display_name().as_bytes());
        for (place, module) in ordered.into_iter().enumerate() {
            survey.held += 1;
            let Ok(stored) = project.source(module) else {
                survey.unread += 1;
                continue;
            };
            let (name, module_type) = (module.display_name(), module.module_type());
            let source = modules.decode(&stored);
            if source.replaced {
                undecoded.insert((name.to_owned(), module_type.as_str(), stored));
                continue;
            }
            let fingerprint = fingerprint::module(Scheme::Fp2, name, module_type, &source.text);
            let new = fingerprinted.insert(*fingerprint.as_bytes());
            // A rule about a host is run only on that host's packages, so a
            // module is counted for it in the first package of that host to
            // hold it, which need not be the first package to hold it.
            let first_in_host =
                host.is_some_and(|host| hosted.insert((*fingerprint.as_bytes(), host.as_str())));
            if !new && !first_in_host {
                continue;
            }
            survey.in_excel += usize::from(first_in_host && host == Some(Host::Excel));
            let found = language::findings(&source.text, host, &Rule::ALL).findings;
            for count in &mut survey.rules {
                let counted = match count.rule.host() {
                    None => new,
                    Some(its) => first_in_host && host == Some(its),
                };
                let its = found.iter().filter(|f| f.rule == count.rule).count();
                count.findings += usize::from(counted) * its;
                count.modules += usize::from(counted && its > 0);
            }
            if !new {
                continue;
            }
            survey.with_code += usize::from(has_code(&source.text));
            let rejoined = tokens(&source.text).concat();
            if rejoined != source.text {
                let agree = rejoined
                    .bytes()
                    .zip(source.text.bytes())
                    .take_while(|(token, stored)| token == stored)
                    .count();
                survey.misses.push(Miss {
                    package: package + 1,
                    module: place + 1,
                    agree,
                    bytes: source.text.len(),
                });
            }
        }
    }
    survey.distinct = fingerprinted.len();
    survey.undecoded = undecoded.len();
    survey
}

/// The extensions of the packages the survey reads, in any case. One with no
/// VBA project is counted and passed over.
const EXTENSIONS: [&str; 16] = [
    "xlsx", "xlsm", "xlsb", "xltx", "xltm", "xlam", "docx", "docm", "dotx", "dotm", "pptx", "pptm",
    "potx", "potm", "ppsx", "ppsm",
];

/// Every package under `directory`, and under anything under it. Excel's
/// lock files (`~$` in front of a package's name) are not packages, and
/// anything starting with a dot is the operating system's. A directory that
/// cannot be listed adds one to `unlisted`.
fn collect(directory: &Path, into: &mut Vec<PathBuf>, unlisted: &mut usize) {
    let Ok(entries) = std::fs::read_dir(directory) else {
        *unlisted += 1;
        return;
    };
    for path in entries.flatten().map(|entry| entry.path()) {
        let name = path
            .file_name()
            .map(|name| name.to_string_lossy().into_owned())
            .unwrap_or_default();
        if name.starts_with('.') || name.starts_with("~$") {
            continue;
        }
        if path.is_dir() {
            collect(&path, into, unlisted);
        } else if path.extension().is_some_and(|extension| {
            EXTENSIONS.contains(&extension.to_string_lossy().to_lowercase().as_str())
        }) {
            into.push(path);
        }
    }
}

/// Whether a source has code: a line that is not blank, a comment, an
/// `Attribute` line or an `Option` statement.
///
/// This reads lines, and asks nothing of the tokenizer or of a rule, so that
/// it is a count neither can move. A comment is a line starting `'` or
/// `Rem`, and the line after one that ends in a line continuation.
fn has_code(source: &str) -> bool {
    let blanks: &[char] = &[' ', '\t'];
    let starts = |line: &str, word: &str| {
        line.get(..word.len())
            .is_some_and(|start| start.eq_ignore_ascii_case(word))
            && !line[word.len()..].starts_with(|c: char| c.is_alphanumeric() || c == '_')
    };
    let mut continued = false;
    // CRLF is one line ending, so that it does not leave a blank line behind.
    for line in source.replace("\r\n", "\n").split(['\r', '\n']) {
        let line = line.trim_matches(blanks);
        let comment = continued || line.starts_with('\'') || starts(line, "Rem");
        continued = comment && (line == "_" || line.ends_with(" _") || line.ends_with("\t_"));
        if !(comment || line.is_empty() || starts(line, "Attribute") || starts(line, "Option")) {
            return true;
        }
    }
    false
}

/// Whether the survey passes: it fails on a source that is not its tokens,
/// and on nothing else. The failure says where by ordinals, as the report
/// does.
fn verdict(survey: &Survey) -> Result<(), String> {
    if survey.misses.is_empty() {
        return Ok(());
    }
    let places: Vec<String> = survey
        .misses
        .iter()
        .map(|miss| format!("package {}, module {}", miss.package, miss.module))
        .collect();
    Err(format!(
        "{} sources' tokens do not concatenate back to them, each a module of a package \
         by its place: {}",
        places.len(),
        places.join("; ")
    ))
}

/// The survey as text: counts, then each source that is not its tokens, by
/// ordinals only.
fn report(survey: &Survey) -> String {
    let mut out = String::new();
    let _ = writeln!(
        out,
        "{} packages walked, {} with a VBA project whose modules were listed; {} could \
         not be opened or their modules listed, and {} directories could not be listed\n\
         {} modules held, {} of them distinct by fp2 fingerprint: by name, type and \
         source\n\
         {} more distinct sources do not decode from their project's code page, and {} \
         sources could not be read\n\
         {} of the {} distinct modules have code: a line that is not blank, a comment, \
         an Attribute line or an Option statement\n\
         {} of the {} distinct modules are in a package whose host is Excel, where the \
         rules about Excel are run\n\
         findings over the distinct modules, by rule:\n  {:<28} {:>8} {:>16}",
        survey.packages,
        survey.with_project,
        survey.unopened,
        survey.unlisted,
        survey.held,
        survey.distinct,
        survey.undecoded,
        survey.unread,
        survey.with_code,
        survey.distinct,
        survey.in_excel,
        survey.distinct,
        "rule",
        "findings",
        "modules with any"
    );
    for count in &survey.rules {
        let _ = writeln!(
            out,
            "  {:<28} {:>8} {:>16}",
            count.rule.id(),
            count.findings,
            count.modules
        );
    }
    let _ = writeln!(
        out,
        "{} sources' tokens do not concatenate back to them",
        survey.misses.len()
    );
    for miss in &survey.misses {
        let _ = writeln!(
            out,
            "  package {}, module {}: the tokens agree for the first {} of {} bytes",
            miss.package, miss.module, miss.agree, miss.bytes
        );
    }
    out
}

/// A directory of fixtures, built in the temporary directory and removed
/// when it is dropped, so that the survey can be run where there is no
/// corpus.
struct FixtureDirectory(PathBuf);

impl FixtureDirectory {
    fn new(name: &str) -> Self {
        let root = std::env::temp_dir().join(format!(
            "vbasplice-lint-fixtures-{name}-{}",
            std::process::id()
        ));
        let _ = std::fs::remove_dir_all(&root);
        std::fs::create_dir_all(&root).unwrap();
        FixtureDirectory(root)
    }

    /// Put `bytes` at `path`, under the directory.
    fn put(&self, path: &str, bytes: &[u8]) -> &Self {
        let path = self.0.join(path);
        std::fs::create_dir_all(path.parent().unwrap()).unwrap();
        std::fs::write(path, bytes).unwrap();
        self
    }
}

impl Drop for FixtureDirectory {
    fn drop(&mut self) {
        let _ = std::fs::remove_dir_all(&self.0);
    }
}

/// Code and no `Option Explicit`: one finding.
fn kestrel() -> Module {
    Module::procedural("Kestrel")
        .source("Attribute VB_Name = \"Kestrel\"\r\nSub A()\r\n    n = 1\r\nEnd Sub\r\n")
}

/// Code under `Option Explicit`: no finding. 64 bytes, the statement
/// starting at byte 29.
fn heron() -> Module {
    Module::procedural("Heron")
        .source("Attribute VB_Name = \"Heron\"\r\nOption Explicit\r\nSub A()\r\nEnd Sub\r\n")
}

/// Three modules: [`heron`], [`kestrel`], and a workbook's module holding
/// its `Attribute` lines and nothing else.
fn osprey() -> Vec<u8> {
    let project = Project::new()
        .module(Module::document("ThisWorkbook"))
        .module(kestrel())
        .module(heron());
    Package::new(project.build()).build()
}

/// Three modules: [`kestrel`] again, a class with a declaration and no
/// `Option Explicit`, and a module that is `Option Explicit` and a comment,
/// 57 bytes with the statement starting at byte 30, which is not code.
fn curlew() -> Vec<u8> {
    let project = Project::new()
        .module(
            Module::class("Plover")
                .source("Attribute VB_Name = \"Plover\"\r\nPublic Total As Long\r\n"),
        )
        .module(kestrel())
        .module(
            Module::procedural("Dunlin")
                .source("Attribute VB_Name = \"Dunlin\"\r\nOption Explicit\r\n' a note\r\n"),
        );
    Package::new(project.build()).build()
}

/// Four packages in no layout: one at the top, the same one again a
/// directory down, another deeper still, and one with no VBA project. In
/// order of path they are `Osprey.xlsm`, `Wren/Godwit/Curlew.docm`,
/// `Wren/Osprey.xlsm` and `Wren/Plain.xlsx`.
fn any_layout(name: &str) -> FixtureDirectory {
    let directory = FixtureDirectory::new(name);
    directory
        .put("Osprey.xlsm", &osprey())
        .put("Wren/Osprey.xlsm", &osprey())
        .put("Wren/Godwit/Curlew.docm", &curlew())
        .put("Wren/Plain.xlsx", &Package::without_vba_project().build());
    directory
}

/// Every name [`any_layout`] gives a module, a package or a directory.
const NAMES: [&str; 9] = [
    "ThisWorkbook",
    "Kestrel",
    "Heron",
    "Plover",
    "Dunlin",
    "Osprey",
    "Curlew",
    "Wren",
    "Godwit",
];

const MISSING: &str = "option-explicit-missing";

#[test]
fn a_module_many_packages_hold_is_counted_once_in_any_layout_and_a_finding_fails_nothing() {
    let directory = any_layout("layout");

    let survey = survey(&directory.0, language::tokens);

    assert_eq!(
        (survey.packages, survey.with_project, survey.unopened),
        (4, 3, 0)
    );
    // Nine held: three in each of three packages. Five distinct: Kestrel is
    // in all three, and Heron and the workbook's module in two.
    assert_eq!((survey.held, survey.distinct), (9, 5));
    assert_eq!((survey.undecoded, survey.unread), (0, 0));
    // Kestrel, Heron and Plover. Not the workbook's module, and not Dunlin.
    assert_eq!(survey.with_code, 3);
    // Kestrel and Plover, one each.
    assert_eq!(survey.rule(MISSING), Some((2, 2)));
    assert_eq!(survey.rules.len(), Rule::ALL.len());
    assert_eq!(survey.misses, []);
    assert_eq!(verdict(&survey), Ok(()));
}

#[test]
fn what_is_not_a_package_is_passed_over_and_what_cannot_be_read_is_counted_and_fails_nothing() {
    // A source that is not UTF-8, in a project whose code page is UTF-8.
    let sanderling = Package::new(
        Project::new()
            .code_page(65001)
            .module(Module::procedural("Knot").source_bytes(b"Sub A()\r\n' a\xFFb\r\nEnd Sub\r\n"))
            .module(kestrel())
            .build(),
    )
    .build();
    let directory = FixtureDirectory::new("passed-over");
    directory
        .put("Osprey.xlsm", &osprey())
        .put("~$Osprey.xlsm", b"a lock file")
        .put("Godwit/~$Sanderling.xlsm", &sanderling)
        .put("Godwit/Sanderling.xlsm", &sanderling)
        .put("Sanderling.XLSM", &sanderling)
        .put("Godwit/Thumbs.db", b"not a package")
        .put("notes.txt", b"not a package")
        .put(".DS_Store", b"not a package")
        .put("Broken.xlsm", b"PK\x03\x04 and nothing a zip holds");

    let survey = survey(&directory.0, language::tokens);

    // Osprey, Sanderling twice, and Broken, which cannot be opened.
    assert_eq!(
        (survey.packages, survey.with_project, survey.unopened),
        (4, 3, 1)
    );
    // Seven held: three, two and two. Kestrel is the same module under
    // either code page, and Knot is not fingerprinted.
    assert_eq!((survey.held, survey.distinct), (7, 3));
    assert_eq!((survey.undecoded, survey.unread), (1, 0));
    assert_eq!(survey.with_code, 2);
    assert_eq!(survey.rule(MISSING), Some((1, 1)));
    assert_eq!(verdict(&survey), Ok(()));
}

/// A module that uses `ActiveCell`, under an `Option Explicit`.
fn avocet() -> Module {
    Module::procedural("Avocet").source(
        "Attribute VB_Name = \"Avocet\"\r\nOption Explicit\r\nSub A()\r\n    \
         ActiveCell.Value = 1\r\nEnd Sub\r\n",
    )
}

/// A module that calls `.PasteSpecial`, under an `Option Explicit`.
fn dotterel() -> Module {
    Module::procedural("Dotterel").source(
        "Attribute VB_Name = \"Dotterel\"\r\nOption Explicit\r\nSub A()\r\n    \
         Selection.PasteSpecial\r\nEnd Sub\r\n",
    )
}

#[test]
fn a_rule_about_excel_is_counted_over_the_modules_an_excel_package_holds() {
    let word = Package::new(Project::new().module(avocet()).module(dotterel()).build())
        .host(Kind::Docm)
        .build();
    let excel = Package::new(Project::new().module(avocet()).module(heron()).build()).build();
    let directory = FixtureDirectory::new("hosts");
    // The Word package is walked first, so each of its modules is new there.
    directory.put("A.docm", &word).put("B.xlsm", &excel);

    let survey = survey(&directory.0, language::tokens);

    assert_eq!((survey.packages, survey.with_project), (2, 2));
    assert_eq!((survey.held, survey.distinct), (4, 3));
    // Avocet and Heron: Dotterel is in no Excel package.
    assert_eq!(survey.in_excel, 2);
    // Avocet, found where an Excel package holds it, though a Word package
    // held it first.
    assert_eq!(survey.rule("activecell-use"), Some((1, 1)));
    // Dotterel calls it, and the rule is not run on a Word package's module.
    assert_eq!(survey.rule("copy-paste-special"), Some((0, 0)));
    assert_eq!(survey.rule(MISSING), Some((0, 0)));
    assert!(
        report(&survey).lines().any(|line| line
            == "2 of the 3 distinct modules are in a package whose host is Excel, where \
                the rules about Excel are run"),
        "{}",
        report(&survey)
    );
}

/// A tokenizer that loses everything from an `Option Explicit` on.
fn lossy(source: &str) -> Vec<&str> {
    match source.find("Option Explicit") {
        Some(at) => vec![&source[..at]],
        None => vec![source],
    }
}

#[test]
fn a_source_that_is_not_its_tokens_is_found_by_ordinals_once_and_fails() {
    let directory = any_layout("misses");

    let survey = survey(&directory.0, lossy);

    // Heron, first of the first package's modules, and Dunlin, first of the
    // second's. Heron in the third package is the same module.
    assert_eq!(
        survey.misses,
        [
            Miss {
                package: 1,
                module: 1,
                agree: 29,
                bytes: 64
            },
            Miss {
                package: 2,
                module: 1,
                agree: 30,
                bytes: 57
            },
        ]
    );
    // What the rules found is counted all the same.
    assert_eq!(survey.rule(MISSING), Some((2, 2)));
    assert_eq!(
        verdict(&survey),
        Err(
            "2 sources' tokens do not concatenate back to them, each a module of a \
             package by its place: package 1, module 1; package 2, module 1"
                .to_owned()
        )
    );
}

#[test]
fn the_report_gives_counts_and_ordinals_and_no_name_of_a_module_a_package_or_a_directory() {
    let directory = any_layout("report");

    let report = report(&survey(&directory.0, lossy));

    for line in [
        "4 packages walked, 3 with a VBA project whose modules were listed; 0 could not \
         be opened or their modules listed, and 0 directories could not be listed",
        "9 modules held, 5 of them distinct by fp2 fingerprint: by name, type and source",
        "0 more distinct sources do not decode from their project's code page, and 0 \
         sources could not be read",
        "3 of the 5 distinct modules have code: a line that is not blank, a comment, an \
         Attribute line or an Option statement",
        "2 sources' tokens do not concatenate back to them",
        "  package 1, module 1: the tokens agree for the first 29 of 64 bytes",
        "  package 2, module 1: the tokens agree for the first 30 of 57 bytes",
    ] {
        assert!(
            report.lines().any(|reported| reported == line),
            "{line:?} is not a line of:\n{report}"
        );
    }
    let row: Vec<&str> = report
        .lines()
        .find(|line| line.contains(MISSING))
        .expect("a row for the rule")
        .split_whitespace()
        .collect();
    assert_eq!(row, [MISSING, "2", "2"]);
    for rule in Rule::ALL {
        assert!(report.contains(rule.id()), "no row for {}", rule.id());
    }
    let root = directory.0.to_string_lossy().into_owned();
    for name in NAMES.into_iter().chain([root.as_str(), "vbasplice-lint"]) {
        assert!(!report.contains(name), "{name} is in:\n{report}");
    }
}

#[test]
fn a_module_has_code_where_a_line_is_not_blank_a_comment_an_attribute_or_an_option() {
    for source in [
        "",
        "Attribute VB_Name = \"Sheet1\"\r\n\r\n   \r\n",
        "Option Explicit\r\nOption Base 1\r\noption compare text\r\n",
        "' a note\r\n\tRem another\r\nrem\r\n",
        "' a note that goes _\r\non = 1\r\n",
        "Rem a note that goes _\nand = 1 _\nand = 2\n",
    ] {
        assert!(!has_code(source), "{source:?}");
    }
    for source in [
        "Public Total As Long",
        "Attribute VB_Name = \"Module1\"\r\nOption Explicit\r\nSub A()\r\nEnd Sub\r\n",
        "' a note\rx = 1\r",
        "Remainder = 1\r\n",
        "Options = 1\r\n",
        "' a note that ends in_\r\nx = 1\r\n",
    ] {
        assert!(has_code(source), "{source:?}");
    }
}
