//! The command line: clap's definitions, and the one question that must be
//! answered before clap runs.

use clap::builder::{PossibleValue, PossibleValuesParser, TypedValueParser};
use std::path::PathBuf;

use clap::{Parser, Subcommand};

use vbasplice::fingerprint::Scheme;
use vbasplice::help::Topic;
use vbasplice::language::{Host, Rule};

/// Reads the VBA project inside an Office package.
#[derive(Debug, Parser)]
// clap offers a `help` subcommand of its own that prints another subcommand's
// help. This one takes a topic instead, because what a caller reading the
// tool for the first time is missing is not a verb's flags, which `--help`
// has, but what everything that comes back means.
#[command(name = "vbasplice", version, about, long_about = None)]
#[command(disable_help_subcommand = true)]
pub struct Cli {
    #[command(subcommand)]
    pub command: Command,

    /// Write one JSON envelope on stdout instead of human-readable text. Does
    /// not apply to `--help` or `--version`, which stay text; use the
    /// `version` verb for a version in the envelope.
    #[arg(long, global = true)]
    pub json: bool,
}

#[derive(Debug, Subcommand)]
pub enum Command {
    /// Explain part of the contract at length: what the JSON envelope
    /// carries, what the exit codes mean, or which rules lint has.
    #[command(after_help = "Example:\n  vbasplice help exit-codes")]
    Help {
        /// What to explain.
        #[arg(value_name = "TOPIC", value_parser = topic())]
        topic: Topic,
    },

    /// List the modules of a package's VBA project, or of a VBA project on
    /// its own, in the order the project gives them.
    #[command(after_help = "Example:\n  vbasplice modules Book1.xlsm")]
    Modules {
        /// The package (.xlsm, .xlsb, .docm, .pptm) or VBA project to read.
        #[arg(value_name = "FILE")]
        file: PathBuf,
    },

    /// Report on a VBA project as a whole: its name, code page, modules,
    /// p-code, lock and password, signatures and references.
    #[command(after_help = "Example:\n  vbasplice info Book1.xlsm --json")]
    Info {
        /// The package (.xlsm, .xlsb, .docm, .pptm) or VBA project to read.
        #[arg(value_name = "FILE")]
        file: PathBuf,

        /// Show where the machine that saved the project found each
        /// reference. Hidden by default, because a path can name a user and
        /// a machine.
        #[arg(long)]
        paths: bool,
    },

    /// Print a module's source, as UTF-8 with its line endings as stored.
    #[command(after_help = "Example:\n  vbasplice get Book1.xlsm Module1")]
    Get {
        /// The package (.xlsm, .xlsb, .docm, .pptm) or VBA project to read.
        #[arg(value_name = "FILE")]
        file: PathBuf,

        /// The module, by its name, without regard to case.
        #[arg(value_name = "MODULE")]
        module: String,

        /// Write the decompressed source as it is stored, in the project's
        /// code page, rather than as UTF-8. Not with --json.
        #[arg(long, conflicts_with = "json")]
        raw: bool,
    },

    /// Replace a module's source: the mirror of `get`.
    ///
    /// The source is read as UTF-8 and encoded into the project's code page,
    /// so that what get prints, edited, can be put back. A byte-order mark at
    /// its very start is dropped. A character the code page cannot hold is
    /// refused, never replaced, and in a project that records code page 0
    /// only ASCII is written; --raw stores bytes already in the code page, a
    /// byte-order mark included. The module's p-code and the project's cache are
    /// dropped, so that every Office compiles the new source, and every other
    /// stream is left byte-identical. The other modules keep their p-code. A
    /// source equal to the stored one writes nothing. Packages .xlsm and .xlsb
    /// are written, with the VBA project part the only zip entry rewritten,
    /// and so is a VBA project given on its own. A signed package is refused,
    /// and so are .docm and .pptm, which writes are not yet proved on. A bare
    /// VBA project's signature cannot be checked, because signatures live in
    /// the package beside it, so check that the package it came from is not
    /// signed. The write is proved on Excel for Mac 16.115.3 and on Excel for
    /// Windows 16.0.20527.20194, 64-bit, each way: written into a package
    /// saved by either, the new source opens clean in both and runs. put is
    /// not yet tested on 32-bit Windows. Only .xlsm, .xlsb and bare VBA
    /// projects are written.
    #[command(
        after_help = "Examples:\n  vbasplice put Book1.xlsm Module1 Module1.bas\n  \
                            vbasplice put Book1.xlsm Module1 Module1.bas --raw"
    )]
    Put {
        /// The package (.xlsm, .xlsb) or VBA project to write. Written in
        /// place, through a temporary file and a rename, unless --out is
        /// given.
        #[arg(value_name = "FILE")]
        file: PathBuf,

        /// The module, by its name, without regard to case.
        #[arg(value_name = "MODULE")]
        module: String,

        /// The new source, whole, as get prints it, with its Attribute
        /// VB_Name line: a path, or - for stdin.
        #[arg(value_name = "SOURCE")]
        source: PathBuf,

        /// Store the source's bytes exactly as given, rather than reading
        /// them as UTF-8: they must be in the project's code page, as get
        /// --raw prints them.
        #[arg(long)]
        raw: bool,

        /// Write the result here instead, leaving FILE untouched. An existing
        /// file at this path is replaced.
        #[arg(long, value_name = "PATH")]
        out: Option<PathBuf>,
    },

    /// Fingerprint each module and the VBA project as a whole: hashes that
    /// do not change with whichever Office last saved the package, under
    /// scheme fp2 unless another is asked for. Modules are listed in order of
    /// name.
    #[command(
        after_help = "Examples:\n  vbasplice fingerprint Book1.xlsm --json\n  \
                            vbasplice fingerprint Book1.xlsm --scheme fp1"
    )]
    Fingerprint {
        /// The package (.xlsm, .xlsb, .docm, .pptm) or VBA project to read.
        #[arg(value_name = "FILE")]
        file: PathBuf,

        /// The scheme to fingerprint under. Each is frozen, and a fingerprint
        /// is tagged with its scheme, so compare one only with another of the
        /// same scheme.
        #[arg(long, value_name = "SCHEME", value_parser = scheme(), default_value = "fp2")]
        scheme: Scheme,
    },

    /// List what is slow or fragile in a VBA project's sources: one finding
    /// for each place a rule matched, by module, lines and rule. Nothing is
    /// written, and findings exit 0.
    ///
    /// There are eleven rules so far, and `vbasplice help rules` lists them
    /// with what each looks for. Lines count from 1 in the source as get
    /// prints it, Attribute lines included. A locked project is read like
    /// any other. If one module's source does not decode from the project's
    /// code page, nothing is answered.
    ///
    /// A rule is about the language, and is run in any host, or about
    /// Excel, and is run only where the host is Excel. A package's main
    /// document says its host, so a Word or PowerPoint package gets the
    /// rules about the language alone, and so does a VBA project given on
    /// its own, which has no main document, unless --host says its host.
    /// The rules not run for want of the host are named: under --json in
    /// rules_not_run, and otherwise each as a row after the findings.
    #[command(after_help = "Examples:\n  vbasplice lint Book1.xlsm\n  \
                            vbasplice lint Book1.xlsm Module1 --json\n  \
                            vbasplice lint Book1.xlsm --rule option-explicit-missing\n  \
                            vbasplice lint vbaProject.bin --host excel")]
    Lint {
        /// The package (.xlsm, .xlsb, .docm, .pptm) or VBA project to read.
        #[arg(value_name = "FILE")]
        file: PathBuf,

        /// One module, by its name, without regard to case. Without it,
        /// every module, in order of name.
        #[arg(value_name = "MODULE")]
        module: Option<String>,

        /// Answer only this rule's findings, by its id. Give it again for
        /// each rule wanted. Without it, every rule is run.
        #[arg(long = "rule", value_name = "ID", value_parser = rule())]
        rules: Vec<Rule>,

        /// The host of a VBA project given on its own, which has no main
        /// document to say it: with it, the rules about that host are run.
        /// A package says its own host, and one that says another is a
        /// usage error.
        #[arg(long, value_name = "HOST", value_parser = host())]
        host: Option<Host>,
    },

    /// Print a module's source with the findings of the rules named
    /// rewritten, in the shape put takes. Nothing is written: put writes it.
    ///
    /// Each finding of the rules named is rewritten, or refused with a
    /// reason whose id never changes: under --json, findings gives each
    /// one's lines in the source as it was, whether it was rewritten, and
    /// its refusal. `vbasplice help json` lists the refusals. Every byte
    /// outside the rewritten statements is left as it was, and a source with
    /// nothing rewritten is printed as get prints it. Whatever is refused
    /// exits 0.
    ///
    /// select-then-selection and select-then-activecell share one rewrite: a
    /// single cell X selected only to be named by the statements after it is
    /// named by them instead, and its select is deleted, where a later range
    /// selection in the same procedure replaces it with control running
    /// straight between them (ADR-0006). A statement that begins with
    /// Selection, or With Selection, comes to begin with X.MergeArea, and
    /// one that begins with ActiveCell, or With ActiveCell, with
    /// X.MergeArea.Cells(1, 1), so that it writes where it did when the cell
    /// is merged (ADR-0008). A select that is not seen to be a single cell is
    /// refused as not-single-cell. activate-then-unqualified's rewrite puts
    /// the sheet activated before each bare reference after it, and deletes
    /// the activation. Every module of the project is read, for the
    /// procedures it declares and the selection and sheet-activation events
    /// it handles, and if one module's source does not decode from the
    /// project's code page, nothing is answered. The host is settled as for
    /// lint.
    #[command(after_help = "Examples:\n  \
                            vbasplice rewrite Book1.xlsm Module1 --rule select-then-selection \
                            > Module1.bas\n  \
                            vbasplice put Book1.xlsm Module1 Module1.bas")]
    Rewrite {
        /// The package (.xlsm, .xlsb, .docm, .pptm) or VBA project to read.
        #[arg(value_name = "FILE")]
        file: PathBuf,

        /// The module, by its name, without regard to case.
        #[arg(value_name = "MODULE")]
        module: String,

        /// Rewrite this rule's findings, by its id: one that has a rewrite,
        /// as `vbasplice help rules` says. Give it again for each rule
        /// wanted.
        #[arg(long = "rule", value_name = "ID", value_parser = rewrite_rule(), required = true)]
        rules: Vec<Rule>,

        /// The host of a VBA project given on its own, as for lint.
        #[arg(long, value_name = "HOST", value_parser = host())]
        host: Option<Host>,
    },

    /// Print the version of vbasplice.
    #[command(after_help = "Example:\n  vbasplice version --json")]
    Version,
}

/// What `help` accepts: the topics the library carries, under the names and
/// descriptions it gives them, so the help lists them without this module
/// keeping its own copy.
fn topic() -> impl TypedValueParser<Value = Topic> {
    PossibleValuesParser::new(
        Topic::ALL.map(|topic| PossibleValue::new(topic.as_str()).help(topic.description())),
    )
    .map(|name| Topic::named(&name).expect("clap offers only the names it was given"))
}

/// What `--scheme` accepts: the schemes the library has, under the names it
/// gives them.
fn scheme() -> impl TypedValueParser<Value = Scheme> {
    PossibleValuesParser::new(
        Scheme::ALL.map(|scheme| PossibleValue::new(scheme.as_str()).help(scheme.description())),
    )
    .map(|name| Scheme::named(&name).expect("clap offers only the names it was given"))
}

/// What `--rule` accepts: the ids of the rules the library has, so an id
/// there is no rule for is clap's usage error, as an unknown scheme is.
fn rule() -> impl TypedValueParser<Value = Rule> {
    PossibleValuesParser::new(
        Rule::ALL.map(|rule| PossibleValue::new(rule.id()).help(rule.looks_for())),
    )
    .map(|id| Rule::named(&id).expect("clap offers only the ids it was given"))
}

/// What `rewrite --rule` accepts: the ids of the rules that have a rewrite,
/// so any other id, a rule's with no rewrite included, is clap's usage
/// error.
fn rewrite_rule() -> impl TypedValueParser<Value = Rule> {
    PossibleValuesParser::new(
        Rule::ALL
            .into_iter()
            .filter(|rule| rule.has_rewrite())
            .map(|rule| PossibleValue::new(rule.id()).help(rule.looks_for())),
    )
    .map(|id| Rule::named(&id).expect("clap offers only the ids it was given"))
}

/// What `--host` accepts: the hosts some rule is about, since saying any
/// other would run no rule more.
fn host() -> impl TypedValueParser<Value = Host> {
    let mut hosts: Vec<Host> = Rule::ALL.into_iter().filter_map(Rule::host).collect();
    hosts.dedup();
    PossibleValuesParser::new(
        hosts
            .into_iter()
            .map(|host| PossibleValue::new(host.as_str())),
    )
    .map(|name| Host::named(&name).expect("clap offers only the names it was given"))
}

/// Whether `--json` appears in `argv` as a flag.
///
/// clap cannot answer this, because a usage error means clap never finished
/// parsing, and a panic may happen before it starts; where clap does finish,
/// its own answer is the one used. Everything after `--` is an operand, not a
/// flag, so the scan stops there, and `--json=...` counts, because that is
/// how clap lexes a long flag even when it goes on to reject the value.
pub fn json_requested(argv: &[String]) -> bool {
    argv.iter()
        .skip(1)
        .take_while(|arg| *arg != "--")
        .any(|arg| arg == "--json" || arg.starts_with("--json="))
}
