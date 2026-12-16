//! The help topics: the parts of the contract too long to sit in a flag's
//! description.
//!
//! `--help` says what a verb takes. These say what everything that comes back
//! means. The exit-code table is built from [`ErrorCode::ALL`] rather than
//! transcribed beside it, so adding a code changes the topic in the same
//! commit, and the rules are listed from [`Rule::ALL`] for the same reason.

use crate::envelope::SCHEMA_VERSION;
use crate::error::{EXIT_SUCCESS, ErrorCode};
use crate::language::{Refusal, Rule};

/// A subject the `help` verb can explain.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Topic {
    /// The JSON envelope: what every `--json` answer carries, and what may
    /// change about it.
    Json,
    /// The frozen exit-code table.
    ExitCodes,
    /// Every rule `lint` has: its id, its host, whether `rewrite` has a
    /// rewrite for it, and what it looks for.
    Rules,
}

impl Topic {
    /// Every topic, in the order they are offered.
    pub const ALL: [Topic; 3] = [Topic::Json, Topic::ExitCodes, Topic::Rules];

    /// The topic as it is asked for on the command line.
    pub fn as_str(self) -> &'static str {
        match self {
            Topic::Json => "json",
            Topic::ExitCodes => "exit-codes",
            Topic::Rules => "rules",
        }
    }

    /// One line saying what the topic covers, for the verb's own help.
    pub fn description(self) -> &'static str {
        match self {
            Topic::Json => "The JSON envelope, and what may change about it",
            Topic::ExitCodes => "The frozen exit-code table",
            Topic::Rules => {
                "Every rule of lint: its id, its host, whether it has a rewrite, and what it \
                 looks for"
            }
        }
    }

    /// The topic asked for by name, or `None` for a name there is no topic
    /// for.
    pub fn named(name: &str) -> Option<Topic> {
        Topic::ALL.into_iter().find(|topic| topic.as_str() == name)
    }

    /// The whole of what the topic says. The rules are facts, which `help`
    /// answers as rows; this is the same rows as text.
    pub fn text(self) -> String {
        match self {
            Topic::Json => json(),
            Topic::ExitCodes => exit_codes(),
            Topic::Rules => rules(),
        }
    }
}

/// The envelope and the policy that governs it.
fn json() -> String {
    let refusals: String = Refusal::ALL
        .map(|refusal| format!("  {}\n{}\n", refusal.id(), indented(refusal.sentence())))
        .concat();
    format!(
        "THE JSON ENVELOPE

Every command given --json writes exactly one JSON document to stdout and
nothing else: diagnostics go to stderr, and a failure goes into the envelope
rather than beside it. The exit code is the same with --json as without it.

An envelope that succeeded:

  {{\"ok\":true,\"schema_version\":{SCHEMA_VERSION}, ...the verb's own fields... }}

An envelope that failed:

  {{\"ok\":false,\"schema_version\":{SCHEMA_VERSION},\"error\":{{\"code\":\"not_found\",\"message\":\"...\"}}}}

  ok              true or false. Read this, not the presence of a field.
  schema_version  {SCHEMA_VERSION}. Bumped only if a field is removed or retyped.
  error           Present only on failure. Never present on success.

The JSON is compact on one line when stdout is a pipe, and indented when it
is a terminal.

WHAT MAY CHANGE

The envelope is the stable interface. The text a command writes without
--json is not, and may be laid out differently from one version to the next.
Changes to the envelope are additive, so a consumer must:

  - ignore a field it does not recognise;
  - ignore an error.code it does not recognise, and fall back on the exit code;
  - not depend on the order of an object's fields.

A field that does not apply is null rather than absent, so every member of a
list carries the keys the others carry.

WHAT PUT ANSWERS

  changed     true when the new source differs from the stored one. When it
              does not, nothing is dropped and nothing is written in place.
  module      The module written: its Unicode name, or its name if it has none.
  written_to  The path written to, or null when nothing was written in place.
              With --out it is that path, even when nothing changed, because
              the input's bytes are copied there.
  dropped     {{\"p_code\": ..., \"project_cache\": ...}}: whether the module's
              p-code, and the project cache (_VBA_PROJECT past its header and
              the __SRP_* streams), were there to drop. Both are false when
              nothing changed.

WHAT LINT ANSWERS

  findings    One member for each place a rule matched, by module in order
              of name. A package with no VBA project has none.
  module      The module the finding is in: its Unicode name, or its name if
              it has none.
  first_line  The first line of the place, counted from 1 in the source as get
              prints it, Attribute lines included.
  last_line   Its last line, counted the same way.
  rule        The rule's id, which never changes once released.
  message     One sentence, fixed for the rule. It never quotes the source.
  rules_not_run
              The ids of the rules wanted that were not run, because each is
              about one host and nothing says the VBA project runs in it: a
              package's main document says the host, and --host says it for
              a VBA project given on its own. No finding of a rule named here
              says nothing about the source. Without --json each is a row
              after the findings, with its id, no module and no lines.

WHAT REWRITE ANSWERS

  module      The module rewritten: its Unicode name, or its name if it has
              none.
  source      Its whole source as get prints it, with each finding that was
              rewritten rewritten. Every byte outside the rewritten statements
              is as it was. Without --json, the answer is this source alone.
  rules_not_run
              As for lint. Without --json each is a warning on stderr, and the
              source is printed without that rule's rewrite.
  findings    One member for each finding of the rules named, in the order
              lint gives them.
  rule        The rule's id.
  first_line  The first line of the finding, in the source as it was.
  last_line   Its last line, counted the same way.
  rewritten   true when the finding was rewritten.
  refusal     null when it was rewritten, and otherwise why not, as one of
              these ids, which never change once released. Where several
              hold, the first in this list is given:

{refusals}"
    )
}

/// `text` wrapped to 78 columns under an indent of 14, as the fields of the
/// json topic are laid out.
fn indented(text: &str) -> String {
    let mut lines: Vec<String> = Vec::new();
    for word in text.split(' ') {
        match lines.last_mut() {
            Some(line) if line.len() + 1 + word.len() <= 78 => {
                line.push(' ');
                line.push_str(word);
            }
            _ => lines.push(format!("{:14}{word}", "")),
        }
    }
    lines.join("\n")
}

/// The frozen table, built from the codes themselves.
fn exit_codes() -> String {
    let rows = ErrorCode::ALL
        .map(|code| {
            format!(
                "  {:<5}{:<13}{}",
                code.exit_code(),
                code.as_str(),
                code.meaning()
            )
        })
        .join("\n");
    format!(
        "EXIT CODES

  {EXIT_SUCCESS:<5}{:<13}The command succeeded.
{rows}

The error.code in the JSON envelope is the name in the second column, so a
caller may read either. A failure says what went wrong in error.message, or
on stderr without --json; the code says only which kind of failure it was.

The table is frozen. Codes may be added, never removed and never renumbered,
so a consumer must tolerate a code it does not recognise: treat any non-zero
code it does not know as a failure, and read error.message for what went
wrong.
",
        "—",
    )
}

/// One row a rule under the headers `help rules` has, built from the rules
/// themselves. Nothing is said around the rows, so that the text carries
/// what the rows carry and no more.
fn rules() -> String {
    let rows = Rule::ALL.map(|rule| {
        [
            rule.id(),
            rule.about(),
            yes_no(rule.has_rewrite()),
            rule.looks_for(),
        ]
    });
    let width = |column: usize, head: &str| {
        rows.iter()
            .map(|row| row[column].len())
            .fold(head.len(), usize::max)
    };
    let (id, host, rewrite) = (width(0, "RULE"), width(1, "HOST"), width(2, "REWRITE"));
    std::iter::once(["RULE", "HOST", "REWRITE", "LOOKS FOR"])
        .chain(rows)
        .map(|[a, b, c, d]| format!("{a:<id$}  {b:<host$}  {c:<rewrite$}  {d}\n"))
        .collect()
}

/// `yes` or `no`, as a column of rows says a flag.
pub(crate) fn yes_no(flag: bool) -> &'static str {
    match flag {
        true => "yes",
        false => "no",
    }
}
