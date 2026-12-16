//! What a verb answers with, in both shapes at once.
//!
//! An [`Answer`] carries what one verb found twice over: the payload the JSON
//! envelope flattens, and the same facts as rows under column headers, which
//! is what a person reads. Both are built side by side, so that one can be
//! read against the other, and the constructor is where the shape of the rows
//! is checked, once, for every verb.
//!
//! The JSON shape is the stable one and may only grow: a field is never
//! removed or retyped, and a field that does not apply is `null` rather than
//! absent, so every member of a list has the same keys.

use serde::Serialize;

use crate::code_page::AssumedCodePage;
use crate::error::{Error, Result};
use crate::fingerprint::Scheme;
use crate::help::Topic;
use crate::language::{Host, Rule};
use crate::lint::Findings;
use crate::modules::Modules;
use crate::open::Opened;
use crate::replace::{Dropped, Replaced};

/// What one verb found: the payload for the envelope and the same facts in
/// the shape human output takes.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Answer {
    payload: serde_json::Value,
    shape: Shape,
    warnings: Vec<String>,
}

/// The human form of an answer. Most verbs answer with rows under headers;
/// a verb whose answer is a sentence or a page of prose answers with that
/// text, which is the same text in a terminal and in a pipe.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(crate) enum Shape {
    /// Text, whatever the style.
    Line(String),
    /// One row per thing answered, under the columns they are fields of.
    Rows {
        headers: &'static [&'static str],
        rows: Vec<Vec<String>>,
    },
    /// Bytes, written as they are, whatever the style: with no terminator
    /// added, and not necessarily UTF-8.
    Bytes(Vec<u8>),
}

impl Answer {
    /// An answer whose human form is a table: one row per thing answered,
    /// under `headers`.
    ///
    /// This is the one place the arity invariant lives. A row that is not as
    /// wide as the headers would put a field under the wrong column, and to a
    /// caller reading the tab-separated form a field is always the same
    /// field; so a verb that builds one is refused here, once, rather than by
    /// a test per verb.
    pub fn rows(
        payload: impl Serialize,
        headers: &'static [&'static str],
        rows: Vec<Vec<String>>,
    ) -> Result<Self> {
        for (index, row) in rows.iter().enumerate() {
            if row.len() != headers.len() {
                return Err(Error::internal(format!(
                    "row {index} has {} field(s) under {} column(s): {headers:?}",
                    row.len(),
                    headers.len()
                )));
            }
        }
        Ok(Answer {
            payload: object(payload)?,
            shape: Shape::Rows { headers, rows },
            warnings: Vec::new(),
        })
    }

    /// An answer whose human form is text, the same in a terminal and in a
    /// pipe.
    pub fn line(payload: impl Serialize, line: impl Into<String>) -> Result<Self> {
        Ok(Answer {
            payload: object(payload)?,
            shape: Shape::Line(line.into()),
            warnings: Vec::new(),
        })
    }

    /// An answer whose human form is `bytes`, written as they are: no
    /// terminator is added, and they need not be UTF-8.
    pub fn bytes(payload: impl Serialize, bytes: Vec<u8>) -> Result<Self> {
        Ok(Answer {
            payload: object(payload)?,
            shape: Shape::Bytes(bytes),
            warnings: Vec::new(),
        })
    }

    /// The same answer, with a warning: something the caller should know
    /// that did not stop the verb. It goes to stderr, in either mode.
    pub fn warn(mut self, warning: impl Into<String>) -> Self {
        self.warnings.push(warning.into());
        self
    }

    /// The warnings, in the order they were given.
    pub fn warnings(&self) -> &[String] {
        &self.warnings
    }

    /// The payload, as the envelope flattens it.
    pub fn payload(&self) -> &serde_json::Value {
        &self.payload
    }

    /// The human form, for whatever is laying it out.
    pub(crate) fn shape(&self) -> &Shape {
        &self.shape
    }
}

/// A payload as the JSON object the envelope flattens it into.
///
/// The envelope carries `ok` and `schema_version` beside the payload's own
/// members, so a payload that is not an object has nowhere to go.
fn object(payload: impl Serialize) -> Result<serde_json::Value> {
    let value = serde_json::to_value(payload)
        .map_err(|err| Error::internal(format!("a payload must serialise: {err}")))?;
    match value.is_object() {
        true => Ok(value),
        false => Err(Error::internal(format!(
            "a payload must be a JSON object, not {value}"
        ))),
    }
}

/// The payload of `help --json`.
#[derive(Serialize)]
struct HelpTopic {
    topic: &'static str,
    text: String,
}

/// The columns of `help rules`: one row a rule.
const RULE_HEADERS: &[&str] = &["RULE", "HOST", "REWRITE", "LOOKS FOR"];

/// The payload of `help rules --json`: what every topic carries, and the
/// rows as members.
#[derive(Serialize)]
struct RuleList {
    topic: &'static str,
    text: String,
    rules: Vec<RuleRow>,
}

/// One rule, as `help rules --json` gives it.
#[derive(Serialize)]
struct RuleRow {
    id: &'static str,
    host: &'static str,
    /// Whether `rewrite` has a rewrite for the rule's findings.
    rewrite: bool,
    looks_for: &'static str,
}

/// What `help` answers: the topic's text, whole. The rules are facts and
/// not prose, so that topic answers as a verb does: one row a rule, built
/// from [`Rule::ALL`], with the same rows as text beside them under `--json`,
/// where a caller may print `text` whatever the topic.
pub fn topic(topic: Topic) -> Result<Answer> {
    let text = topic.text();
    if topic == Topic::Rules {
        let rules = Rule::ALL.map(|rule| RuleRow {
            id: rule.id(),
            host: rule.about(),
            rewrite: rule.has_rewrite(),
            looks_for: rule.looks_for(),
        });
        let rows = rules
            .iter()
            .map(|row| {
                vec![
                    row.id.to_owned(),
                    row.host.to_owned(),
                    yes_no(row.rewrite),
                    row.looks_for.to_owned(),
                ]
            })
            .collect();
        return Answer::rows(
            RuleList {
                topic: topic.as_str(),
                text,
                rules: rules.into(),
            },
            RULE_HEADERS,
            rows,
        );
    }
    let line = text.trim_end().to_owned();
    Answer::line(
        HelpTopic {
            topic: topic.as_str(),
            text,
        },
        line,
    )
}

/// The payload of `version --json`.
#[derive(Serialize)]
struct Version {
    version: &'static str,
}

/// What `version` answers: the version of this build.
pub fn version() -> Result<Answer> {
    let version = env!("CARGO_PKG_VERSION");
    Answer::line(Version { version }, format!("vbasplice {version}"))
}

/// The columns of `modules`.
const MODULE_HEADERS: &[&str] = &["NAME", "UNICODE NAME", "STREAM", "TYPE", "P-CODE"];

/// The payload of `modules --json`.
#[derive(Serialize)]
struct ModuleList {
    modules: Vec<ModuleRow>,
}

/// One module, as `modules --json` gives it.
#[derive(Serialize)]
struct ModuleRow {
    name: String,
    unicode_name: Option<String>,
    stream_name: String,
    #[serde(rename = "type")]
    module_type: &'static str,
    p_code: bool,
}

/// What `modules` answers: one row per module, in `dir` order. A package with
/// no VBA project has none.
pub fn modules(opened: Opened) -> Result<Answer> {
    let modules = match opened {
        Opened::VbaProject(mut project) => project.modules()?,
        Opened::NoVbaProject => Modules::none(),
    };
    let list: Vec<ModuleRow> = modules
        .iter()
        .map(|module| ModuleRow {
            name: module.name().to_owned(),
            unicode_name: module.unicode_name().map(str::to_owned),
            stream_name: module.stream_name().to_owned(),
            module_type: module.module_type().as_str(),
            p_code: module.has_p_code(),
        })
        .collect();
    let rows = list
        .iter()
        .map(|row| {
            vec![
                row.name.clone(),
                row.unicode_name.clone().unwrap_or_default(),
                row.stream_name.clone(),
                row.module_type.to_owned(),
                yes_no(row.p_code),
            ]
        })
        .collect();
    let answer = Answer::rows(ModuleList { modules: list }, MODULE_HEADERS, rows)?;
    Ok(warn_of_assumed(answer, modules.assumed_code_page()))
}

/// The payload of `get --json`.
#[derive(Serialize)]
struct ModuleSource {
    module: String,
    source: String,
    /// Whether any bytes of the source did not decode, and are U+FFFD in
    /// `source`: what the warning on stderr says, where a caller reading
    /// only stdout sees it.
    replaced: bool,
}

/// What `get` answers: the source of the module named `name`, matched by its
/// Unicode name without regard to case.
///
/// The source is printed as UTF-8, with its line endings as they are stored
/// and its trailing NULs trimmed. Bytes that do not decode become U+FFFD, and
/// the answer warns that they did. With `raw`, the human form is instead the
/// decompressed bytes, untouched, which need not be UTF-8.
pub fn get(opened: Opened, name: &str, raw: bool) -> Result<Answer> {
    let Opened::VbaProject(mut project) = opened else {
        return Err(no_vba_project(name));
    };
    let modules = project.modules()?;
    let module = modules.find(name)?;
    let bytes = project.source(module)?;
    let source = modules.decode(&bytes);
    let replaced = source.replaced && !raw;
    let payload = ModuleSource {
        module: module.display_name().to_owned(),
        source: source.text,
        replaced: source.replaced,
    };
    let answer = match raw {
        true => Answer::bytes(payload, bytes)?,
        false => {
            let text = payload.source.clone().into_bytes();
            Answer::bytes(payload, text)?
        }
    };
    let answer = warn_of_assumed(answer, modules.assumed_code_page());
    Ok(match replaced {
        true => answer.warn(format!(
            "some bytes of the module {}'s source do not decode from the project's \
             code page, and are printed as U+FFFD; --raw gives the bytes as they \
             are stored",
            module.display_name()
        )),
        false => answer,
    })
}

/// The columns of `info`: one row per fact, and one per reference.
const INFO_HEADERS: &[&str] = &["FIELD", "VALUE"];

/// The payload of `info --json`.
#[derive(Serialize)]
struct ProjectInfo {
    vba_project: Option<InfoFields>,
}

/// A VBA project, as `info --json` gives it.
#[derive(Serialize)]
struct InfoFields {
    name: String,
    code_page: u16,
    assumed_code_page: Option<u16>,
    module_count: usize,
    vba_project_version: u16,
    srp_stream_count: usize,
    p_code: bool,
    locked: bool,
    password: bool,
    signatures: Option<SignatureFields>,
    references: Vec<ReferenceFields>,
}

/// Which signature parts a package holds, as `info --json` gives them.
#[derive(Serialize)]
struct SignatureFields {
    original: bool,
    agile: bool,
    v3: bool,
}

/// One reference, as `info --json` gives it.
#[derive(Serialize)]
struct ReferenceFields {
    name: String,
    guid: Option<String>,
    version: Option<String>,
    path: Option<String>,
}

/// What `info` answers: the VBA project as a whole, or `null` for a package
/// with none.
///
/// A reference's path is left out, as `null`, unless `paths` asks for it,
/// because it records where one machine found the library, which can name
/// that machine's user, and an answer gets pasted into issues.
pub fn info(opened: Opened, paths: bool) -> Result<Answer> {
    let Opened::VbaProject(mut project) = opened else {
        return Answer::line(
            ProjectInfo { vba_project: None },
            "the package has no VBA project",
        );
    };
    let info = project.info()?;
    let fields = InfoFields {
        name: info.name,
        code_page: info.code_page,
        assumed_code_page: info.assumed_code_page.map(|assumed| assumed.code_page),
        module_count: info.module_count,
        vba_project_version: info.vba_project_version,
        srp_stream_count: info.srp_stream_count,
        p_code: info.p_code,
        locked: info.locked,
        password: info.password,
        signatures: info.signatures.map(|found| SignatureFields {
            original: found.original,
            agile: found.agile,
            v3: found.v3,
        }),
        references: info
            .references
            .into_iter()
            .map(|reference| ReferenceFields {
                path: reference.path.filter(|_| paths),
                name: reference.name,
                guid: reference.guid,
                version: reference.version,
            })
            .collect(),
    };
    let mut rows = vec![
        row("name", fields.name.clone()),
        row(
            "code page",
            match fields.assumed_code_page {
                Some(assumed) => format!("{}, read as {assumed}", fields.code_page),
                None => fields.code_page.to_string(),
            },
        ),
        row("modules", fields.module_count.to_string()),
        row(
            "_VBA_PROJECT version",
            format!("0x{:04X}", fields.vba_project_version),
        ),
        row("__SRP_* streams", fields.srp_stream_count.to_string()),
        row("p-code", yes_no(fields.p_code)),
        row("locked", yes_no(fields.locked)),
        row("password", yes_no(fields.password)),
    ];
    if let Some(found) = &fields.signatures {
        rows.push(row("signature", yes_no(found.original)));
        rows.push(row("agile signature", yes_no(found.agile)));
        rows.push(row("V3 signature", yes_no(found.v3)));
    }
    rows.extend(fields.references.iter().map(|reference| {
        let parts = [
            Some(&reference.name),
            reference.guid.as_ref(),
            reference.version.as_ref(),
            reference.path.as_ref(),
        ];
        let value: Vec<&str> = parts.into_iter().flatten().map(String::as_str).collect();
        row("reference", value.join(" "))
    }));
    let answer = Answer::rows(
        ProjectInfo {
            vba_project: Some(fields),
        },
        INFO_HEADERS,
        rows,
    )?;
    Ok(warn_of_assumed(answer, info.assumed_code_page))
}

/// The columns of `fingerprint`: one row per module, then the project's.
const FINGERPRINT_HEADERS: &[&str] = &["NAME", "TYPE", "FINGERPRINT"];

/// What the TYPE column of `fingerprint` says on the project's row, beside
/// the modules' types.
const PROJECT_ROW_TYPE: &str = "project";

/// The payload of `fingerprint --json`.
#[derive(Serialize)]
struct FingerprintList {
    modules: Vec<FingerprintRow>,
    project_fingerprint: Option<String>,
}

/// One module, as `fingerprint --json` gives it.
#[derive(Serialize)]
struct FingerprintRow {
    name: String,
    #[serde(rename = "type")]
    module_type: &'static str,
    fingerprint: String,
}

/// What `fingerprint` answers: each module's fingerprint, in order of name,
/// and the project's, as `scheme` defines them. A package with no VBA
/// project has no modules and a `null` project fingerprint.
///
/// The rows are the modules', then one for the project, whose name is empty
/// and whose type is `project`.
pub fn fingerprint(opened: Opened, scheme: Scheme) -> Result<Answer> {
    let Opened::VbaProject(mut project) = opened else {
        return Answer::rows(
            FingerprintList {
                modules: Vec::new(),
                project_fingerprint: None,
            },
            FINGERPRINT_HEADERS,
            Vec::new(),
        );
    };
    let fingerprints = project.fingerprints(scheme)?;
    let list = FingerprintList {
        modules: fingerprints
            .modules
            .iter()
            .map(|module| FingerprintRow {
                name: module.name.clone(),
                module_type: module.module_type.as_str(),
                fingerprint: module.fingerprint.to_string(),
            })
            .collect(),
        project_fingerprint: Some(fingerprints.project.to_string()),
    };
    let rows = list
        .modules
        .iter()
        .map(|row| {
            vec![
                row.name.clone(),
                row.module_type.to_owned(),
                row.fingerprint.clone(),
            ]
        })
        .chain(
            list.project_fingerprint
                .iter()
                .map(|project| vec![String::new(), PROJECT_ROW_TYPE.to_owned(), project.clone()]),
        )
        .collect();
    let answer = Answer::rows(list, FINGERPRINT_HEADERS, rows)?;
    Ok(warn_of_assumed(answer, fingerprints.assumed_code_page))
}

/// The columns of `lint`: one row per finding.
const LINT_HEADERS: &[&str] = &["MODULE", "FIRST LINE", "LAST LINE", "RULE", "FINDING"];

/// The payload of `lint --json`.
#[derive(Serialize)]
struct FindingList {
    findings: Vec<FindingRow>,
    /// The ids of the rules wanted that were not run for want of the host.
    rules_not_run: Vec<&'static str>,
}

/// One finding, as `lint --json` gives it.
#[derive(Serialize)]
struct FindingRow {
    module: String,
    first_line: usize,
    last_line: usize,
    rule: &'static str,
    message: &'static str,
}

/// What `lint` answers: the findings of the module named `module`, or of
/// every module, in order of name, of the rules in `rules` and of no other.
/// With no rule named, every rule is wanted. `host` is the host the caller
/// says, if it says one. A package with no VBA project has no findings,
/// unless a module was named, which it then has not, as for `get`.
///
/// A rule wanted and not run for want of its host is named in the payload,
/// and is a row after the findings' rows: under the columns of a finding,
/// with its id where a finding's rule is, no module and no lines, and why it
/// was not run where a finding's sentence is. It is a row and not a warning
/// because it is part of what was asked: without it, no finding of the rule
/// would read as a source with nothing to find. A package with no VBA
/// project names none: no rule was left out for the host where there was no
/// source to run one on.
pub fn lint(
    opened: Opened,
    module: Option<&str>,
    host: Option<Host>,
    rules: &[Rule],
) -> Result<Answer> {
    let rules = match rules.is_empty() {
        true => &Rule::ALL[..],
        false => rules,
    };
    let found = match (opened, module) {
        (Opened::VbaProject(mut project), _) => project.findings(module, host, rules)?,
        (Opened::NoVbaProject, Some(name)) => return Err(no_vba_project(name)),
        (Opened::NoVbaProject, None) => Findings {
            findings: Vec::new(),
            not_run: Vec::new(),
            host: None,
            assumed_code_page: None,
        },
    };
    let list: Vec<FindingRow> = found
        .findings
        .into_iter()
        .map(|found| FindingRow {
            module: found.module,
            first_line: found.finding.first_line,
            last_line: found.finding.last_line,
            rule: found.finding.rule.id(),
            message: found.finding.rule.sentence(),
        })
        .collect();
    let rows = list
        .iter()
        .map(|row| {
            vec![
                row.module.clone(),
                row.first_line.to_string(),
                row.last_line.to_string(),
                row.rule.to_owned(),
                row.message.to_owned(),
            ]
        })
        // A rule not run has a host: it is why it was not run.
        .chain(found.not_run.iter().filter_map(|rule| {
            let about = rule.host()?;
            Some(vec![
                String::new(),
                String::new(),
                String::new(),
                rule.id().to_owned(),
                why_not_run(about, found.host),
            ])
        }))
        .collect();
    let list = FindingList {
        findings: list,
        rules_not_run: found.not_run.iter().map(|rule| rule.id()).collect(),
    };
    let answer = Answer::rows(list, LINT_HEADERS, rows)?;
    Ok(warn_of_assumed(answer, found.assumed_code_page))
}

/// The payload of `rewrite --json`.
#[derive(Serialize)]
struct RewriteFields {
    module: String,
    source: String,
    /// The ids of the rules wanted that were not run for want of the host.
    rules_not_run: Vec<&'static str>,
    findings: Vec<OutcomeRow>,
}

/// One finding and what became of it, as `rewrite --json` gives it.
#[derive(Serialize)]
struct OutcomeRow {
    rule: &'static str,
    first_line: usize,
    last_line: usize,
    rewritten: bool,
    refusal: Option<&'static str>,
}

/// What `rewrite` answers: the source of the module named `module`, as
/// `get` prints it, with each finding of the rules in `rules` rewritten or
/// refused. `host` is the host the caller says, if it says one.
///
/// At least one rule is wanted, and each must have a rewrite: no rule, or
/// one with none, is a usage error, so that a typo does not read as a
/// module with nothing to rewrite. Whatever is refused, the answer is a
/// success. A rule not run for want of its host is named in the payload,
/// and in a warning, since the human form is the source and has no row to
/// name it in.
pub fn rewrite(opened: Opened, module: &str, host: Option<Host>, rules: &[Rule]) -> Result<Answer> {
    if rules.is_empty() {
        return Err(Error::usage(
            "rewrite wants at least one --rule; vbasplice help rules says which rules have \
             a rewrite",
        ));
    }
    if let Some(rule) = rules.iter().find(|rule| !rule.has_rewrite()) {
        return Err(Error::usage(format!(
            "the rule {} has no rewrite; vbasplice help rules says which rules have one",
            rule.id()
        )));
    }
    let Opened::VbaProject(mut project) = opened else {
        return Err(no_vba_project(module));
    };
    let done = project.rewrite(module, host, rules)?;
    let rewritten = done.rewritten;
    let payload = RewriteFields {
        module: done.module,
        source: rewritten.source,
        rules_not_run: rewritten.not_run.iter().map(|rule| rule.id()).collect(),
        findings: rewritten
            .outcomes
            .iter()
            .map(|outcome| OutcomeRow {
                rule: outcome.finding.rule.id(),
                first_line: outcome.finding.first_line,
                last_line: outcome.finding.last_line,
                rewritten: outcome.refusal.is_none(),
                refusal: outcome.refusal.map(|refusal| refusal.id()),
            })
            .collect(),
    };
    let bytes = payload.source.clone().into_bytes();
    let mut answer = Answer::bytes(payload, bytes)?;
    for rule in &rewritten.not_run {
        if let Some(about) = rule.host() {
            let why = why_not_run(about, done.host);
            let why = why.strip_prefix("Not run: ").unwrap_or(&why);
            answer = answer.warn(format!(
                "{} was not run: {why} The source is printed without its rewrite.",
                rule.id()
            ));
        }
    }
    Ok(warn_of_assumed(answer, done.assumed_code_page))
}

/// What the row of a rule not run says: that it is about the host `about`,
/// and that `host`, the one the rules were run for, is another or is not
/// known.
fn why_not_run(about: Host, host: Option<Host>) -> String {
    let (about, flag) = (about.name(), about.as_str());
    match host {
        Some(host) => format!(
            "Not run: the rule is about {about}, and the host is {}.",
            host.name()
        ),
        None => format!(
            "Not run: the rule is about {about}, and nothing says the host is {about}; \
             --host {flag} says it for a VBA project given on its own."
        ),
    }
}

/// Why a package with no VBA project has no module named `name`.
fn no_vba_project(name: &str) -> Error {
    Error::not_found(format!(
        "the package has no VBA project, so it has no module named {name}; give \
         vbasplice the copy that holds the VBA project, such as the .xlsm rather \
         than an .xlsx saved from it"
    ))
}

/// The columns of `put`.
const PUT_HEADERS: &[&str] = &[
    "MODULE",
    "CHANGED",
    "WRITTEN TO",
    "P-CODE DROPPED",
    "CACHE DROPPED",
];

/// The payload of `put --json`.
#[derive(Serialize)]
struct PutFields<'a> {
    changed: bool,
    module: &'a str,
    written_to: Option<&'a str>,
    dropped: DroppedFields,
}

/// What a write dropped, as `put --json` gives it.
#[derive(Serialize)]
struct DroppedFields {
    p_code: bool,
    project_cache: bool,
}

/// What `put` answers: what [`replace`](crate::replace()) did, and
/// `written_to`, the path the bytes were written to, or `None` where nothing
/// was written.
///
/// Nothing is written when nothing changed and the write was in place; with
/// `--out`, the input's bytes are copied there, so `written_to` names it.
pub fn put(replaced: &Replaced, written_to: Option<&str>) -> Result<Answer> {
    let Dropped {
        p_code,
        project_cache,
    } = replaced.dropped;
    let row = vec![
        replaced.module.clone(),
        yes_no(replaced.changed),
        written_to.unwrap_or_default().to_owned(),
        yes_no(p_code),
        yes_no(project_cache),
    ];
    Answer::rows(
        PutFields {
            changed: replaced.changed,
            module: &replaced.module,
            written_to,
            dropped: DroppedFields {
                p_code,
                project_cache,
            },
        },
        PUT_HEADERS,
        vec![row],
    )
}

/// `answer`, warning of the code page chosen for a project that records
/// none, if one was.
fn warn_of_assumed(answer: Answer, assumed: Option<AssumedCodePage>) -> Answer {
    match assumed {
        Some(assumed) => answer.warn(assumed.to_string()),
        None => answer,
    }
}

fn row(field: &str, value: String) -> Vec<String> {
    vec![field.to_owned(), value]
}

fn yes_no(flag: bool) -> String {
    crate::help::yes_no(flag).to_owned()
}
