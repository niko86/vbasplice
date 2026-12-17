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
//! It also rewrites every module as the `rewrite` verb would, with every rule
//! that has a rewrite, and counts each rule's findings rewritten and refused
//! by reason (issue #99, for the spec in #95), so that the next refusal to
//! loosen is chosen from data. A rewrite depends on the facts of the module's
//! project, gathered from all its modules, so here a module is counted once
//! for each distinct pair of its fp2 fingerprint and those facts. A project
//! with a source that cannot be read or does not decode is not rewritten, as
//! the verb refuses it, and is counted.
//!
//! It fails on one thing: a source whose tokens do not concatenate back to
//! it byte for byte, which is what a rewrite stands on (ADR-0005), whether
//! the source is a module's as stored or as rewritten. A finding is never a
//! failure, and neither is a refusal, a package that cannot be opened or a
//! source that does not decode: each is counted and reported.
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
//! that loses bytes, to hold what it reports and that it fails. The
//! tokenizer handed in cuts only what the survey checks: the rewrite itself
//! is the language layer's, as the verb's is.

mod support;

use std::collections::BTreeSet;
use std::fmt::Write as _;
use std::path::{Path, PathBuf};

use support::fixture::{Host as Kind, Module, Package, Project};
use vbasplice::fingerprint::{self, Scheme};
use vbasplice::language::{self, Host, ModuleKind, ProjectFacts, Refusal, Rule};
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
    /// The VBA projects not rewritten, as the `rewrite` verb refuses them: a
    /// source in them could not be read or does not decode.
    unrewritten: usize,
    /// Each rule that has a rewrite, in the order of `Rule::ALL`.
    rewrites: Vec<Rewrites>,
    /// The distinct rewritten sources whose tokens do not concatenate back
    /// to them. Only a source the rewrite changed is checked again.
    rewritten_misses: Vec<Miss>,
}

/// What became of one rule's findings when rewritten, over the distinct
/// pairs of a module and its project's facts.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
struct Rewrites {
    rule: Rule,
    /// The distinct pairs with at least one of its findings.
    modules: usize,
    /// Its findings rewritten.
    rewritten: usize,
    /// Its findings refused, for each refusal of `Refusal::ALL` in order.
    refused: [usize; Refusal::ALL.len()],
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

    /// For the rule with this id, the distinct pairs of a module and its
    /// project's facts with any of its findings, its findings rewritten, and
    /// those refused for each refusal of `Refusal::ALL` in order.
    fn rewrites(&self, id: &str) -> Option<(usize, usize, [usize; Refusal::ALL.len()])> {
        self.rewrites
            .iter()
            .find(|count| count.rule.id() == id)
            .map(|count| (count.modules, count.rewritten, count.refused))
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
        rewrites: Rule::ALL
            .into_iter()
            .filter(|rule| rule.has_rewrite())
            .map(|rule| Rewrites {
                rule,
                modules: 0,
                rewritten: 0,
                refused: [0; Refusal::ALL.len()],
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
    let mut rewritten = Rewritten::default();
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
        // Every module's place, fp2 fingerprint and source, for the rewrite,
        // which reads the whole project or none of it.
        let mut sources = Vec::new();
        let mut whole = true;
        for (place, module) in ordered.into_iter().enumerate() {
            survey.held += 1;
            let Ok(stored) = project.source(module) else {
                survey.unread += 1;
                whole = false;
                continue;
            };
            let (name, module_type) = (module.display_name(), module.module_type());
            let source = modules.decode(&stored);
            if source.replaced {
                undecoded.insert((name.to_owned(), module_type.as_str(), stored));
                whole = false;
                continue;
            }
            let fingerprint = fingerprint::module(Scheme::Fp2, name, module_type, &source.text);
            // The layer is told a document module as the verb tells it.
            let kind = module_type.kind();
            sources.push((place, *fingerprint.as_bytes(), source.text.clone(), kind));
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
                survey.misses.push(Miss {
                    package: package + 1,
                    module: place + 1,
                    agree: agree(&rejoined, &source.text),
                    bytes: source.text.len(),
                });
            }
        }
        match whole {
            true => rewrite(&mut survey, &mut rewritten, package, host, &sources, tokens),
            false => survey.unrewritten += 1,
        }
    }
    survey.distinct = fingerprinted.len();
    survey.undecoded = undecoded.len();
    survey
}

/// A project's facts as a rewrite reads them: the names of its procedures
/// without regard to case or order, whether it handles a selection change,
/// and whether it handles a sheet's activation.
type Facts = (BTreeSet<String>, bool, bool);

/// What has been rewritten already, so that each pair of a module's fp2
/// fingerprint and its project's facts is counted once for each rule, and
/// each source rewritten under them is checked once for each host, which
/// says which rules run.
#[derive(Default)]
struct Rewritten {
    counted: BTreeSet<([u8; 32], Facts, &'static str)>,
    checked: BTreeSet<([u8; 32], Facts, Option<&'static str>)>,
}

/// Rewrite every module of one project, `sources` by their place, fp2
/// fingerprint and text, as the `rewrite` verb would: with every rule that
/// has a rewrite, for the package's `host`, and with the facts gathered from
/// all of them. Count each rule's outcomes, and check that each rewritten
/// source is its tokens.
fn rewrite(
    survey: &mut Survey,
    seen: &mut Rewritten,
    package: usize,
    host: Option<Host>,
    sources: &[(usize, [u8; 32], String, ModuleKind)],
    tokens: Tokenizer,
) {
    let wanted: Vec<Rule> = survey.rewrites.iter().map(|count| count.rule).collect();
    let facts = ProjectFacts::of(
        sources
            .iter()
            .map(|(_, _, text, kind)| (text.as_str(), *kind)),
    );
    let key: Facts = (
        facts
            .procedures
            .iter()
            .map(|name| name.to_ascii_lowercase())
            .collect(),
        facts.handles_selection_change,
        facts.handles_sheet_activation,
    );
    for (place, fingerprint, source, kind) in sources {
        let rewritten = language::rewrite(source, *kind, host, &wanted, &facts);
        for count in &mut survey.rewrites {
            let rule = count.rule;
            if rewritten.not_run.contains(&rule)
                || !seen.counted.insert((*fingerprint, key.clone(), rule.id()))
            {
                continue;
            }
            let its = rewritten.outcomes.iter().filter(|o| o.finding.rule == rule);
            count.modules += usize::from(its.clone().next().is_some());
            for outcome in its {
                match outcome.refusal {
                    None => count.rewritten += 1,
                    Some(refusal) => {
                        let at = Refusal::ALL.iter().position(|r| *r == refusal);
                        count.refused[at.expect("every refusal is in Refusal::ALL")] += 1;
                    }
                }
            }
        }
        if rewritten.source == *source
            || !seen
                .checked
                .insert((*fingerprint, key.clone(), host.map(Host::as_str)))
        {
            continue;
        }
        let rejoined = tokens(&rewritten.source).concat();
        if rejoined != rewritten.source {
            survey.rewritten_misses.push(Miss {
                package: package + 1,
                module: place + 1,
                agree: agree(&rejoined, &rewritten.source),
                bytes: rewritten.source.len(),
            });
        }
    }
}

/// How many bytes from their start `rejoined` and `source` agree for.
fn agree(rejoined: &str, source: &str) -> usize {
    rejoined
        .bytes()
        .zip(source.bytes())
        .take_while(|(token, stored)| token == stored)
        .count()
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
/// as stored or as rewritten, and on nothing else. The failure says where by
/// ordinals, as the report does.
fn verdict(survey: &Survey) -> Result<(), String> {
    let failures: Vec<String> = [
        ("sources'", &survey.misses),
        ("rewritten sources'", &survey.rewritten_misses),
    ]
    .into_iter()
    .filter(|(_, misses)| !misses.is_empty())
    .map(|(whose, misses)| {
        let places: Vec<String> = misses
            .iter()
            .map(|miss| format!("package {}, module {}", miss.package, miss.module))
            .collect();
        format!(
            "{} {whose} tokens do not concatenate back to them, each a module of a package \
             by its place: {}",
            places.len(),
            places.join("; ")
        )
    })
    .collect();
    match failures.is_empty() {
        true => Ok(()),
        false => Err(failures.join("\n")),
    }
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
    misses(&mut out, "sources'", &survey.misses);
    let _ = writeln!(
        out,
        "{} VBA projects are not rewritten, as the rewrite verb refuses them: a source in \
         them could not be read or does not decode\n\
         findings of each rule with a rewrite, rewritten or refused by reason, over the \
         distinct pairs of a module's fp2 fingerprint and its project's facts: the names of \
         the procedures the project declares, whether it handles a selection change, and \
         whether it handles a sheet's activation",
        survey.unrewritten
    );
    for count in &survey.rewrites {
        let _ = writeln!(
            out,
            "  {}, found in {} distinct pairs of a module and its project's facts\n    \
             {:<26} {:>8}\n    {:<26} {:>8}",
            count.rule.id(),
            count.modules,
            "outcome",
            "findings",
            "rewritten",
            count.rewritten
        );
        for (refusal, refused) in Refusal::ALL.into_iter().zip(count.refused) {
            let _ = writeln!(out, "    {:<26} {:>8}", refusal.id(), refused);
        }
    }
    misses(&mut out, "rewritten sources'", &survey.rewritten_misses);
    out
}

/// The count of `misses`, sources whose tokens do not concatenate back to
/// them, then each by ordinals.
fn misses(out: &mut String, whose: &str, misses: &[Miss]) {
    let _ = writeln!(
        out,
        "{} {whose} tokens do not concatenate back to them",
        misses.len()
    );
    for miss in misses {
        let _ = writeln!(
            out,
            "  package {}, module {}: the tokens agree for the first {} of {} bytes",
            miss.package, miss.module, miss.agree, miss.bytes
        );
    }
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

const STS: &str = "select-then-selection";

/// Two selects of a range, each used through `Selection`: the first is
/// replaced by the second, which is the last of its procedure. 162 bytes;
/// rewritten, 140, with `Range("A1").Value = 1` from byte 59 to byte 80.
fn stint() -> Module {
    Module::procedural("Stint").source(
        "Attribute VB_Name = \"Stint\"\r\nOption Explicit\r\nSub A()\r\n    \
         Range(\"A1\").Select\r\n    Selection.Value = 1\r\n    Range(\"B1\").Select\r\n    \
         Selection.Value = 2\r\nEnd Sub\r\n",
    )
}

/// A sheet's module that handles its selection changing.
fn ruff() -> Module {
    Module::document("Ruff").source(
        "Attribute VB_Name = \"Ruff\"\r\nOption Explicit\r\nPrivate Sub \
         Worksheet_SelectionChange(ByVal Target As Range)\r\nEnd Sub\r\n",
    )
}

/// An Excel package whose project holds `modules`.
fn excel(modules: impl IntoIterator<Item = Module>) -> Vec<u8> {
    let project = modules
        .into_iter()
        .fold(Project::new(), |project, module| project.module(module));
    Package::new(project.build()).build()
}

#[test]
fn a_module_is_rewritten_once_for_each_distinct_set_of_its_projects_facts() {
    let word = Package::new(Project::new().module(stint()).build())
        .host(Kind::Docm)
        .build();
    let directory = FixtureDirectory::new("rewrites");
    directory
        // Stint alone: its project declares A and handles no event.
        .put("A.xlsm", &excel([stint()]))
        // The same module with the same facts.
        .put("B.xlsm", &excel([stint()]))
        // Kestrel declares an A of its own, so the facts are still the same.
        .put("C.xlsm", &excel([kestrel(), stint()]))
        // Ruff handles an event, so these facts are new.
        .put("D.xlsm", &excel([ruff(), stint()]))
        // The rule is about Excel, and not run on a Word package's module.
        .put("E.docm", &word);

    let survey = survey(&directory.0, language::tokens);

    // In A, the first select is rewritten and the second kept as the last.
    // In D, the first is refused for Ruff's handler, and the second is kept.
    assert_eq!(
        survey.rewrites(STS),
        Some((2, 1, [2, 0, 0, 0, 1, 0, 0, 0, 0, 0, 0]))
    );
    // Every rule with a rewrite has its table, and no other rule has one.
    let with: Vec<Rule> = survey.rewrites.iter().map(|count| count.rule).collect();
    let expected: Vec<Rule> = Rule::ALL
        .into_iter()
        .filter(|rule| rule.has_rewrite())
        .collect();
    assert_eq!(with, expected);
    // What lint finds is counted as it always was: Stint once, by fp2.
    assert_eq!(survey.rule(STS), Some((2, 1)));
    assert_eq!(survey.unrewritten, 0);
    assert_eq!(survey.rewritten_misses, []);
    assert_eq!(verdict(&survey), Ok(()));
}

#[test]
fn a_project_with_a_source_that_does_not_decode_is_counted_and_not_rewritten() {
    let knot = Module::procedural("Knot").source_bytes(b"Sub B()\r\n' a\xFFb\r\nEnd Sub\r\n");
    let undecoded = Package::new(
        Project::new()
            .code_page(65001)
            .module(knot)
            .module(stint())
            .build(),
    )
    .build();
    let directory = FixtureDirectory::new("unrewritten");
    directory
        .put("A.xlsm", &undecoded)
        .put("B.xlsm", &excel([ruff(), stint()]));

    let survey = survey(&directory.0, language::tokens);

    assert_eq!(survey.unrewritten, 1);
    // Only B's Stint: its first select refused for Ruff's handler, and its
    // second kept as the last.
    assert_eq!(
        survey.rewrites(STS),
        Some((1, 0, [1, 0, 0, 0, 1, 0, 0, 0, 0, 0, 0]))
    );
    // Lint reads Stint where it decodes, as it always did.
    assert_eq!(survey.rule(STS), Some((2, 1)));
    assert_eq!(verdict(&survey), Ok(()));
}

/// A tokenizer that loses everything from a `").MergeArea`, which only the
/// rewrite of [`stint`] writes.
fn lossy_rewritten(source: &str) -> Vec<&str> {
    match source.find("\").MergeArea") {
        Some(at) => vec![&source[..at]],
        None => vec![source],
    }
}

#[test]
fn a_rewritten_source_that_is_not_its_tokens_is_found_by_ordinals_once_and_fails() {
    let directory = FixtureDirectory::new("rewritten-misses");
    directory
        .put("A.xlsm", &excel([heron(), stint()]))
        .put("B.xlsm", &excel([heron(), stint()]));

    let survey = survey(&directory.0, lossy_rewritten);

    // Every source as stored is its tokens.
    assert_eq!(survey.misses, []);
    // Stint, second of the first package's modules, as rewritten.
    assert_eq!(
        survey.rewritten_misses,
        [Miss {
            package: 1,
            module: 2,
            agree: 68,
            bytes: 150
        }]
    );
    assert_eq!(
        verdict(&survey),
        Err(
            "1 rewritten sources' tokens do not concatenate back to them, each a module of \
             a package by its place: package 1, module 2"
                .to_owned()
        )
    );
}

#[test]
fn the_report_gives_each_rule_with_a_rewrite_a_table_of_counts_and_no_name_or_fact() {
    let directory = FixtureDirectory::new("rewrite-report");
    directory
        .put("A.xlsm", &excel([stint()]))
        .put("Wren/D.xlsm", &excel([ruff(), stint()]));

    let report = report(&survey(&directory.0, lossy_rewritten));

    let table = "\
0 VBA projects are not rewritten, as the rewrite verb refuses them: a source in them could \
not be read or does not decode
findings of each rule with a rewrite, rewritten or refused by reason, over the distinct \
pairs of a module's fp2 fingerprint and its project's facts: the names of the procedures \
the project declares, whether it handles a selection change, and whether it handles a \
sheet's activation
  select-then-selection, found in 2 distinct pairs of a module and its project's facts
    outcome                    findings
    rewritten                         1
    kept-last                         2
    control-flow                      0
    call                              0
    resume-next-in-force              0
    event-handler                     1
    active-state-read                 0
    unstable-range                    0
    not-single-cell                   0
    unsupported-sheet                 0
    document-module                   0
    sheet-activation                  0
  activate-then-unqualified, found in 0 distinct pairs of a module and its project's facts
    outcome                    findings
    rewritten                         0
    kept-last                         0
    control-flow                      0
    call                              0
    resume-next-in-force              0
    event-handler                     0
    active-state-read                 0
    unstable-range                    0
    not-single-cell                   0
    unsupported-sheet                 0
    document-module                   0
    sheet-activation                  0
  select-then-activecell, found in 0 distinct pairs of a module and its project's facts
    outcome                    findings
    rewritten                         0
    kept-last                         0
    control-flow                      0
    call                              0
    resume-next-in-force              0
    event-handler                     0
    active-state-read                 0
    unstable-range                    0
    not-single-cell                   0
    unsupported-sheet                 0
    document-module                   0
    sheet-activation                  0
1 rewritten sources' tokens do not concatenate back to them
  package 1, module 1: the tokens agree for the first 68 of 150 bytes
";
    assert!(report.ends_with(table), "the report ends:\n{report}");
    let root = directory.0.to_string_lossy().into_owned();
    for name in [
        "Stint",
        "Ruff",
        "Wren",
        "Worksheet_SelectionChange",
        "SelectionChange",
        "A1",
        root.as_str(),
        "vbasplice-lint",
    ] {
        assert!(!report.contains(name), "{name} is in:\n{report}");
    }
}
