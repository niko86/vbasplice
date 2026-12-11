//! Does a module's fingerprint survive a save by another Excel? Issue #11,
//! and unknown 3 of `docs/research/2026-12-10-vbasplice.md` §9.
//!
//! The corpus is a directory of real packages, vendor material, kept outside
//! this repository in the directory [`DIRECTORY`] names. Each directory at its
//! top is one template, and every package under it, however deep, is one
//! revision of that template, taken in order of path. The survey fingerprints
//! every package and compares each revision's modules with the revision
//! before's, module by module, and says which Excel saved each.
//!
//! Where a module's fingerprint differs between two revisions, the survey
//! sorts out why:
//!
//! - its code, the lines that are not `Attribute` lines, changed: someone
//!   edited it;
//! - it is a form whose only change is its `Attribute VB_Base` line, which
//!   names two GUIDs that Excel makes new at every save: save drift that
//!   fingerprint scheme fp1 does not normalise away;
//! - anything else: unexplained, and the corpus test fails on it. An Excel
//!   that changes how it saves source shows here first.
//!
//! Module pairs are compared under fp1, which keeps every `Attribute` line,
//! so that the drift fp2 drops stays visible. Project fingerprints are
//! compared under both schemes, and the corpus test fails if a pair of
//! revisions with no change made to the project does not keep its fp2
//! project fingerprint: that is what fp2 (`docs/fingerprint-fp2.md`, issue
//! #26) exists to do.
//!
//! The survey reports counts, and locates a difference by ordinals: the
//! template's place among the corpus's templates with a VBA project, the
//! revisions' places in their template, and the module's place among the
//! earlier revision's modules in order of name, which is the row the
//! `fingerprint` verb gives it. Never by a name: a template's name, a
//! module's and a path can each name the organisation the corpus came from,
//! and the report is written to be pasted into a public issue.
//!
//! Absent the variable there is no corpus and its test skips. The survey
//! itself is held by the other tests here, over a directory of fixtures built
//! in the temporary directory, on every machine.

mod support;

use std::collections::BTreeMap;
use std::fmt::Write as _;
use std::io::{Cursor, Read as _};
use std::path::{Path, PathBuf};

use support::fixture::{Module, Package, Project, Reference};
use support::fp2::{BASE, NEXT_BASE, form_source};
use vbasplice::fingerprint::{Fingerprint, Scheme};
use vbasplice::modules::ModuleType;
use vbasplice::{Opened, open};

/// The variable naming the directory the corpus lives in. Unset is a machine
/// with no corpus, which says nothing about whether the corpus is on it.
const DIRECTORY: &str = "VBASPLICE_CORPUS";

/// Over the corpus: every fingerprint that differs between two revisions of
/// a template differs because the module's code was edited, or because a
/// form took a new `VB_Base` at a save.
#[test]
fn across_the_corpus_a_fingerprint_moves_only_with_an_edit_or_a_forms_base() {
    let Some(root) = corpus() else {
        return;
    };

    let survey = survey(&root);
    eprintln!("{}", report(&survey));

    assert!(
        survey.with_project > 0,
        "the directory {DIRECTORY} names holds no package with a VBA project"
    );
    assert_eq!(
        survey.unread, 0,
        "every corpus package was saved by Excel, so every one must be read and \
         fingerprinted"
    );
    let unexplained: Vec<&Finding> = survey
        .findings
        .iter()
        .filter(|finding| finding.difference == Difference::Unexplained)
        .collect();
    assert!(
        unexplained.is_empty(),
        "{} module pairs differ in their Attribute lines and in nothing a known save \
         drift explains; if an Excel changed how it saves source, a new scheme needs \
         to normalise it: {unexplained:?}",
        unexplained.len()
    );
    assert_eq!(
        survey.projects.moved_without_change, 0,
        "a pair of revisions with no change made to the project must keep its fp2 \
         project fingerprint"
    );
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
    /// Those with a VBA project.
    with_project: usize,
    /// The templates with at least one package with a VBA project.
    templates: usize,
    /// The packages that could not be read or fingerprinted.
    unread: usize,
    /// Every module that two consecutive revisions both hold, by the Excel
    /// versions that saved the two: `16.0300`, or `14.0300 -> 16.0300`.
    modules: BTreeMap<String, Tally>,
    /// Every one of them whose fingerprint differs.
    findings: Vec<Finding>,
    /// Consecutive revisions, compared by project fingerprint.
    projects: Projects,
}

/// Pairs of consecutive revisions, and how their projects compare.
#[derive(Debug, Default, Clone, Copy, PartialEq, Eq)]
struct Projects {
    /// How many pairs there are.
    pairs: usize,
    /// How many keep their fp1 project fingerprint.
    kept_fp1: usize,
    /// How many keep their fp2 project fingerprint.
    kept_fp2: usize,
    /// How many modules the later of a pair holds and the earlier does not.
    modules_added: usize,
    /// How many modules the earlier of a pair holds and the later does not.
    modules_removed: usize,
    /// How many pairs differ in their references' GUIDs or versions.
    references_changed: usize,
    /// How many pairs hold no change made to the project: no module edited,
    /// added or removed, and the same references. A form's new `VB_Base` is
    /// not a change made to it. Nor, here, is a module difference that is
    /// unexplained: it cannot be told from save drift, so it is counted as no
    /// change, and fails the corpus test here too, as it fails it already.
    without_change: usize,
    /// How many of those do not keep their fp2 project fingerprint, which
    /// fp2 exists to keep.
    moved_without_change: usize,
}

/// A module whose fingerprint differs between two revisions, located by
/// ordinals, each counted from 1.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
struct Finding {
    /// The template's place among those [`Survey::templates`] counts, in
    /// order of name.
    template: usize,
    /// The two revisions' places among every package of the template, in
    /// order of path. Two with a VBA project are compared across any
    /// package between them that has none or could not be read.
    revisions: (usize, usize),
    /// The module's place among the earlier revision's modules, in order of
    /// name.
    module: usize,
    /// Its type in the earlier revision.
    module_type: ModuleType,
    /// Why it differs.
    difference: Difference,
}

/// How many module pairs came out each way.
#[derive(Debug, Default, Clone, Copy, PartialEq, Eq)]
struct Tally {
    unchanged: usize,
    edited: usize,
    new_base: usize,
    unexplained: usize,
}

impl Tally {
    fn add(&mut self, difference: Difference) {
        *match difference {
            Difference::Unchanged => &mut self.unchanged,
            Difference::Edited => &mut self.edited,
            Difference::NewBase => &mut self.new_base,
            Difference::Unexplained => &mut self.unexplained,
        } += 1;
    }
}

/// Fingerprint every package under `root`, and compare each template's
/// consecutive revisions.
///
/// Nothing it panics with names a path: a package is named by its place in
/// the survey, as a finding is.
fn survey(root: &Path) -> Survey {
    let mut found = Vec::new();
    collect(root, &mut found);
    found.sort();
    let mut survey = Survey {
        packages: found.len(),
        ..Survey::default()
    };
    let mut templates: BTreeMap<String, Vec<(usize, Revision)>> = BTreeMap::new();
    let mut held: BTreeMap<String, usize> = BTreeMap::new();
    for (index, path) in found.iter().enumerate() {
        let template = template_of(root, path);
        let place = held.entry(template.clone()).or_default();
        *place += 1;
        let bytes = std::fs::read(path).unwrap_or_else(|err| {
            panic!(
                "package {} of {} must be readable: {err}",
                index + 1,
                found.len()
            )
        });
        match revision(&bytes) {
            Ok(Some(revision)) => {
                survey.with_project += 1;
                templates
                    .entry(template)
                    .or_default()
                    .push((*place, revision));
            }
            Ok(None) => {}
            Err(_) => survey.unread += 1,
        }
    }
    survey.templates = templates.len();
    for (template, revisions) in templates.values().enumerate() {
        for pair in revisions.windows(2) {
            let ((first, before), (second, after)) = (&pair[0], &pair[1]);
            let writers = match before.writer == after.writer {
                true => before.writer.clone(),
                false => format!("{} -> {}", before.writer, after.writer),
            };
            let tally = survey.modules.entry(writers).or_default();
            let mut edited = false;
            for (module, (name, was)) in before.modules.iter().enumerate() {
                let Some(now) = after.modules.get(name) else {
                    continue;
                };
                let difference = was.against(now);
                tally.add(difference);
                edited |= difference == Difference::Edited;
                if difference != Difference::Unchanged {
                    survey.findings.push(Finding {
                        template: template + 1,
                        revisions: (*first, *second),
                        module: module + 1,
                        module_type: was.module_type,
                        difference,
                    });
                }
            }
            survey.projects.add(before, after, edited);
        }
    }
    survey
}

impl Projects {
    /// Count one pair of consecutive revisions, `edited` if a module both
    /// hold was edited.
    fn add(&mut self, before: &Revision, after: &Revision, edited: bool) {
        let missing_from = |one: &Revision, other: &Revision| {
            one.modules
                .keys()
                .filter(|name| !other.modules.contains_key(*name))
                .count()
        };
        let (added, removed) = (missing_from(after, before), missing_from(before, after));
        let references_changed = before.references != after.references;
        let kept_fp2 = before.project_fp2 == after.project_fp2;
        let without_change = !edited && added == 0 && removed == 0 && !references_changed;
        self.pairs += 1;
        self.kept_fp1 += usize::from(before.project_fp1 == after.project_fp1);
        self.kept_fp2 += usize::from(kept_fp2);
        self.modules_added += added;
        self.modules_removed += removed;
        self.references_changed += usize::from(references_changed);
        self.without_change += usize::from(without_change);
        self.moved_without_change += usize::from(without_change && !kept_fp2);
    }
}

/// One package's VBA project, as the survey compares it.
struct Revision {
    /// The `AppVersion` of the Excel that saved it, or `unknown`.
    writer: String,
    /// Its modules, by name, so in the order the `fingerprint` verb gives.
    modules: BTreeMap<String, Surveyed>,
    /// Its references' GUIDs in upper case and versions in lower case, as
    /// fp1 takes them, in order.
    references: Vec<(String, String)>,
    /// Its fp1 project fingerprint.
    project_fp1: Fingerprint,
    /// Its fp2 project fingerprint.
    project_fp2: Fingerprint,
}

/// One module, as the survey compares it.
struct Surveyed {
    module_type: ModuleType,
    fingerprint: Fingerprint,
    source: String,
}

impl Surveyed {
    /// Why this module and the same one in the next revision differ.
    fn against(&self, now: &Surveyed) -> Difference {
        if self.fingerprint == now.fingerprint {
            Difference::Unchanged
        } else if self.module_type != now.module_type {
            Difference::Edited
        } else {
            compare(self.module_type, &self.source, &now.source)
        }
    }
}

/// A package's VBA project, or `None` for a package with none.
fn revision(bytes: &[u8]) -> vbasplice::Result<Option<Revision>> {
    let Opened::VbaProject(mut project) = open(bytes)? else {
        return Ok(None);
    };
    let fingerprints = project.fingerprints(Scheme::Fp1)?;
    let modules = project.modules()?;
    let mut surveyed = BTreeMap::new();
    for module in modules.iter() {
        let name = module.display_name();
        let module_type = module.module_type();
        let fingerprint = fingerprints
            .modules
            .iter()
            .find(|fingerprinted| fingerprinted.name == name)
            .expect("every module is fingerprinted")
            .fingerprint;
        let source = modules.decode(&project.source(module)?).text;
        surveyed.insert(
            name.to_owned(),
            Surveyed {
                module_type,
                fingerprint,
                source,
            },
        );
    }
    let mut references: Vec<(String, String)> = project
        .info()?
        .references
        .into_iter()
        .map(|reference| {
            (
                reference.guid.unwrap_or_default().to_ascii_uppercase(),
                reference.version.unwrap_or_default().to_ascii_lowercase(),
            )
        })
        .collect();
    references.sort();
    Ok(Some(Revision {
        writer: writer(bytes),
        modules: surveyed,
        references,
        project_fp1: fingerprints.project,
        project_fp2: project.fingerprints(Scheme::Fp2)?.project,
    }))
}

/// The `AppVersion` in a package's `docProps/app.xml`, or `unknown`.
fn writer(bytes: &[u8]) -> String {
    let unknown = || "unknown".to_owned();
    let Ok(mut zip) = zip::ZipArchive::new(Cursor::new(bytes)) else {
        return unknown();
    };
    let mut xml = String::new();
    let read = zip
        .by_name("docProps/app.xml")
        .map(|mut part| part.read_to_string(&mut xml));
    if !matches!(read, Ok(Ok(_))) {
        return unknown();
    }
    let Ok(document) = roxmltree::Document::parse(&xml) else {
        return unknown();
    };
    document
        .descendants()
        .find(|node| node.has_tag_name("AppVersion"))
        .and_then(|node| node.text())
        .map_or_else(unknown, |text| text.trim().to_owned())
}

/// The template a package is a revision of: the directory under the corpus
/// that it sits in, however deep, or the package itself where it sits at
/// the top.
fn template_of(root: &Path, package: &Path) -> String {
    package
        .strip_prefix(root)
        .ok()
        .and_then(|relative| relative.components().next())
        .map(|first| first.as_os_str().to_string_lossy().into_owned())
        .unwrap_or_default()
}

/// The extensions of the packages the survey reads. One with no VBA project
/// is counted and passed over.
const EXTENSIONS: [&str; 16] = [
    "xlsx", "xlsm", "xlsb", "xltx", "xltm", "xlam", "docx", "docm", "dotx", "dotm", "pptx", "pptm",
    "potx", "potm", "ppsx", "ppsm",
];

/// Every package under `directory`, and under anything under it. Excel's
/// lock files (`~$` in front of a package's name) are not packages, and
/// anything starting with a dot is the operating system's.
fn collect(directory: &Path, into: &mut Vec<PathBuf>) {
    let entries = std::fs::read_dir(directory)
        .unwrap_or_else(|err| panic!("a directory under the corpus must be readable: {err}"));
    for entry in entries {
        let path = entry.expect("an entry of the corpus directory").path();
        let name = path
            .file_name()
            .map(|name| name.to_string_lossy().into_owned())
            .unwrap_or_default();
        if name.starts_with('.') || name.starts_with("~$") {
            continue;
        }
        if path.is_dir() {
            collect(&path, into);
        } else if path.extension().is_some_and(|extension| {
            EXTENSIONS.contains(&extension.to_string_lossy().to_lowercase().as_str())
        }) {
            into.push(path);
        }
    }
}

/// Why a module's fingerprint differs between two revisions, if it does.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum Difference {
    /// It does not.
    Unchanged,
    /// Its code changed, or its type did.
    Edited,
    /// It is a form, and its `VB_Base` line is the only change.
    NewBase,
    /// Only its `Attribute` lines changed, and not only a form's `VB_Base`.
    Unexplained,
}

impl Difference {
    /// The difference as the report spells it.
    fn label(self) -> &'static str {
        match self {
            Difference::Unchanged => "unchanged",
            Difference::Edited => "edited",
            Difference::NewBase => "new VB_Base",
            Difference::Unexplained => "unexplained",
        }
    }
}

/// Why a module whose source was `before` and is `after` changed.
///
/// An `Attribute` line is one beginning `Attribute ` in any case, as
/// [MS-OVBA] 2.4.2.1 finds them. Line endings play no part, as in fp1.
fn compare(module_type: ModuleType, before: &str, after: &str) -> Difference {
    let (before, after) = (lines(before), lines(after));
    if before == after {
        return Difference::Unchanged;
    }
    let code = |lines: &[String]| -> Vec<String> {
        lines
            .iter()
            .filter(|line| !is_attribute(line))
            .cloned()
            .collect()
    };
    if code(&before) != code(&after) {
        return Difference::Edited;
    }
    if module_type == ModuleType::Designer && without_base(&before) == without_base(&after) {
        return Difference::NewBase;
    }
    Difference::Unexplained
}

/// A source's lines, ended by CR LF, LF or a lone CR, as fp1 reads them.
fn lines(source: &str) -> Vec<String> {
    source
        .replace("\r\n", "\n")
        .replace('\r', "\n")
        .split('\n')
        .map(str::to_owned)
        .collect()
}

/// Lines, in their order, without a `VB_Base` line.
fn without_base(lines: &[String]) -> Vec<String> {
    lines
        .iter()
        .filter(|line| !(is_attribute(line) && is_base(line)))
        .cloned()
        .collect()
}

/// Whether an `Attribute` line sets `VB_Base`.
///
/// Written apart from the library's own matcher, to the rule
/// `docs/fingerprint-fp2.md` gives, so that the survey's sorting of a
/// difference and fp2's dropping of a line are each a check on the other.
fn is_base(line: &str) -> bool {
    let blanks: &[char] = &[' ', '\t'];
    let name = line[10..].trim_start_matches(blanks);
    name.get(..7)
        .is_some_and(|start| start.eq_ignore_ascii_case("VB_Base"))
        && name[7..].trim_start_matches(blanks).starts_with('=')
}

/// Whether a line is an `Attribute` line.
fn is_attribute(line: &str) -> bool {
    line.get(..10)
        .is_some_and(|start| start.eq_ignore_ascii_case("attribute "))
}

/// The survey as text: counts, then where each fingerprint differs, by
/// ordinals only.
fn report(survey: &Survey) -> String {
    let mut out = String::new();
    let _ = writeln!(
        out,
        "{} packages, {} with a VBA project, in {} templates; {} could not be read or \
         fingerprinted",
        survey.packages, survey.with_project, survey.templates, survey.unread
    );
    let _ = writeln!(
        out,
        "modules both of two consecutive revisions hold, by the Excel that saved \
         each:\n  {:<20} {:>9} {:>6} {:>11} {:>11}",
        "saved by",
        Difference::Unchanged.label(),
        Difference::Edited.label(),
        Difference::NewBase.label(),
        Difference::Unexplained.label()
    );
    for (writers, tally) in &survey.modules {
        let _ = writeln!(
            out,
            "  {writers:<20} {:>9} {:>6} {:>11} {:>11}",
            tally.unchanged, tally.edited, tally.new_base, tally.unexplained
        );
    }
    let projects = survey.projects;
    let _ = writeln!(
        out,
        "{} pairs of consecutive revisions: {} keep their fp1 project fingerprint and {} \
         their fp2; {} modules added and {} removed between them, and {} pairs differ in \
         their references\n{} pairs hold no change made to the project, and {} of them \
         do not keep their fp2 project fingerprint",
        projects.pairs,
        projects.kept_fp1,
        projects.kept_fp2,
        projects.modules_added,
        projects.modules_removed,
        projects.references_changed,
        projects.without_change,
        projects.moved_without_change
    );
    for finding in &survey.findings {
        let _ = writeln!(
            out,
            "  template {}, revision {} -> {}, module {} ({}): {}",
            finding.template,
            finding.revisions.0,
            finding.revisions.1,
            finding.module,
            finding.module_type.as_str(),
            finding.difference.label()
        );
    }
    out
}

#[test]
fn a_module_whose_code_changed_was_edited() {
    assert_eq!(
        compare(
            ModuleType::Procedural,
            "Attribute VB_Name = \"Module1\"\r\nSub A()\r\nEnd Sub\r\n",
            "Attribute VB_Name = \"Module1\"\r\nSub B()\r\nEnd Sub\r\n",
        ),
        Difference::Edited
    );
}

#[test]
fn a_form_whose_only_change_is_its_base_was_saved_again() {
    assert_eq!(
        compare(
            ModuleType::Designer,
            &form_source(BASE),
            &form_source(NEXT_BASE)
        ),
        Difference::NewBase
    );
}

#[test]
fn a_form_with_another_attribute_changed_is_unexplained() {
    assert_eq!(
        compare(
            ModuleType::Designer,
            &form_source(BASE),
            &form_source(BASE).replace("VB_GlobalNameSpace = False", "VB_GlobalNameSpace = True"),
        ),
        Difference::Unexplained
    );
}

#[test]
fn an_attribute_line_that_moved_among_the_code_is_unexplained() {
    assert_eq!(
        compare(
            ModuleType::Procedural,
            "Sub A()\r\nAttribute A.VB_Description = \"a\"\r\nEnd Sub\r\nSub B()\r\nEnd Sub\r\n",
            "Sub A()\r\nEnd Sub\r\nSub B()\r\nAttribute A.VB_Description = \"a\"\r\nEnd Sub\r\n",
        ),
        Difference::Unexplained
    );
}

#[test]
fn a_new_base_on_a_module_that_is_not_a_form_is_unexplained() {
    assert_eq!(
        compare(
            ModuleType::Document,
            &form_source(BASE),
            &form_source(NEXT_BASE)
        ),
        Difference::Unexplained
    );
}

/// A directory of fixtures laid out as a corpus is, built in the temporary
/// directory and removed when
/// it is dropped, so that the survey can be run where there is no corpus.
struct FixtureDirectory(PathBuf);

impl FixtureDirectory {
    fn new(name: &str) -> Self {
        let root =
            std::env::temp_dir().join(format!("vbasplice-fixtures-{name}-{}", std::process::id()));
        let _ = std::fs::remove_dir_all(&root);
        std::fs::create_dir_all(&root).unwrap();
        FixtureDirectory(root)
    }

    /// Put `package` at `path`, under the corpus.
    fn put(&self, path: &str, package: &[u8]) -> &Self {
        let path = self.0.join(path);
        std::fs::create_dir_all(path.parent().unwrap()).unwrap();
        std::fs::write(path, package).unwrap();
        self
    }
}

impl Drop for FixtureDirectory {
    fn drop(&mut self) {
        let _ = std::fs::remove_dir_all(&self.0);
    }
}

/// A package holding `project`, which says `version` of Excel saved it.
fn saved_by(version: &str, project: Project) -> Vec<u8> {
    let app = format!(
        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\
         <Properties xmlns=\"http://schemas.openxmlformats.org/officeDocument/2006/extended-properties\">\
         <Application>Microsoft Excel</Application><AppVersion>{version}</AppVersion></Properties>"
    );
    Package::new(project.build())
        .part("docProps/app.xml", app.as_bytes())
        .build()
}

fn module1() -> Module {
    Module::procedural("Module1")
        .source("Attribute VB_Name = \"Module1\"\r\nSub A()\r\nEnd Sub\r\n")
}

#[test]
fn an_unchanged_module_across_two_excels_is_counted_under_both() {
    let directory = FixtureDirectory::new("unchanged");
    directory
        .put(
            "Template/000000/Template.xlsm",
            &saved_by("14.0300", Project::new().module(module1())),
        )
        .put(
            "Template/000001/Template.xlsm",
            &saved_by("16.0300", Project::new().module(module1())),
        );

    let survey = survey(&directory.0);

    assert_eq!(
        survey,
        Survey {
            packages: 2,
            with_project: 2,
            templates: 1,
            unread: 0,
            modules: BTreeMap::from([(
                "14.0300 -> 16.0300".to_owned(),
                Tally {
                    unchanged: 1,
                    ..Tally::default()
                }
            )]),
            findings: Vec::new(),
            projects: Projects {
                pairs: 1,
                kept_fp1: 1,
                kept_fp2: 1,
                without_change: 1,
                ..Projects::default()
            },
        }
    );
}

/// [`module1`] with its code edited.
fn module1_edited() -> Module {
    Module::procedural("Module1")
        .source("Attribute VB_Name = \"Module1\"\r\nSub B()\r\nEnd Sub\r\n")
}

fn with_form(base: &str, module1: Module) -> Project {
    Project::new()
        .module(module1)
        .module(Module::designer("UserForm1").source(&form_source(base)))
}

#[test]
fn a_difference_is_found_by_ordinals_and_what_is_not_a_package_is_passed_over() {
    let directory = FixtureDirectory::new("findings");
    directory
        .put(
            "Alpha/000000/Alpha.xlsm",
            &saved_by("16.0300", Project::new().module(module1())),
        )
        .put(
            "Alpha/000001/Alpha.xlsx",
            &Package::without_vba_project().build(),
        )
        .put(
            "Beta/000000/Beta.xlsm",
            &saved_by("16.0300", with_form(BASE, module1())),
        )
        .put(
            "Beta/000001/Beta.xlsm",
            &saved_by("16.0300", with_form(NEXT_BASE, module1())),
        )
        .put(
            "Beta/000002/Beta.xlsx",
            &Package::without_vba_project().build(),
        )
        .put(
            "Beta/000003/Beta.xlsm",
            &saved_by("16.0300", with_form(NEXT_BASE, module1_edited())),
        )
        .put("Beta/000003/~$Beta.xlsm", b"a lock file")
        .put("Beta/Thumbs.db", b"not a package")
        .put(".DS_Store", b"not a package")
        .put("Broken.xlsm", b"PK\x03\x04 and nothing a zip holds");

    let survey = survey(&directory.0);

    assert_eq!(
        (
            survey.packages,
            survey.with_project,
            survey.templates,
            survey.unread
        ),
        (7, 4, 2, 1)
    );
    assert_eq!(
        survey.modules,
        BTreeMap::from([(
            "16.0300".to_owned(),
            Tally {
                unchanged: 2,
                edited: 1,
                new_base: 1,
                unexplained: 0
            }
        )])
    );
    assert_eq!(
        survey.findings,
        vec![
            Finding {
                template: 2,
                revisions: (1, 2),
                module: 2,
                module_type: ModuleType::Designer,
                difference: Difference::NewBase,
            },
            Finding {
                template: 2,
                revisions: (2, 4),
                module: 1,
                module_type: ModuleType::Procedural,
                difference: Difference::Edited,
            },
        ]
    );
}

#[test]
fn a_project_whose_forms_only_took_a_new_base_keeps_its_fp2_fingerprint() {
    let directory = FixtureDirectory::new("projects");
    directory
        .put(
            "Beta/000000/Beta.xlsm",
            &saved_by("16.0300", with_form(BASE, module1())),
        )
        .put(
            "Beta/000001/Beta.xlsm",
            &saved_by("16.0300", with_form(NEXT_BASE, module1())),
        )
        .put(
            "Beta/000002/Beta.xlsm",
            &saved_by("16.0300", with_form(NEXT_BASE, module1_edited())),
        )
        .put(
            "Gamma/000000/Gamma.xlsm",
            &saved_by("14.0300", Project::new().module(module1())),
        )
        .put(
            "Gamma/000001/Gamma.xlsm",
            &saved_by("16.0300", Project::new().module(module1())),
        )
        .put(
            "Gamma/000002/Gamma.xlsm",
            &saved_by(
                "16.0300",
                Project::new()
                    .module(module1())
                    .module(Module::procedural("Module2").source("Sub C()\r\nEnd Sub\r\n"))
                    .reference(Reference::forms()),
            ),
        );

    assert_eq!(
        survey(&directory.0).projects,
        Projects {
            pairs: 4,
            kept_fp1: 1,
            kept_fp2: 2,
            modules_added: 1,
            modules_removed: 0,
            references_changed: 1,
            without_change: 2,
            moved_without_change: 0,
        }
    );
}

#[test]
fn a_project_whose_fp2_fingerprint_moves_with_no_change_made_is_counted() {
    let sheet = |base| Module::document("Sheet1").source(&form_source(base));
    let directory = FixtureDirectory::new("moved");
    directory
        .put(
            "Delta/000000/Delta.xlsm",
            &saved_by("16.0300", Project::new().module(sheet(BASE))),
        )
        .put(
            "Delta/000001/Delta.xlsm",
            &saved_by("16.0300", Project::new().module(sheet(NEXT_BASE))),
        );

    let survey = survey(&directory.0);

    assert_eq!(
        survey.projects,
        Projects {
            pairs: 1,
            without_change: 1,
            moved_without_change: 1,
            ..Projects::default()
        }
    );
    assert_eq!(survey.findings[0].difference, Difference::Unexplained);
}
