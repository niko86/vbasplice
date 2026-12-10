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

use crate::error::{Error, Result};
use crate::help::Topic;
use crate::modules::Modules;
use crate::open::Opened;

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

/// What `help` answers: the topic's text, whole.
pub fn topic(topic: Topic) -> Result<Answer> {
    let text = topic.text();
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
                match row.p_code {
                    true => "yes",
                    false => "no",
                }
                .to_owned(),
            ]
        })
        .collect();
    Answer::rows(ModuleList { modules: list }, MODULE_HEADERS, rows)
}

/// The payload of `get --json`.
#[derive(Serialize)]
struct ModuleSource {
    module: String,
    source: String,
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
        return Err(Error::not_found(format!(
            "the package has no VBA project, so it has no module named {name}; give \
             vbasplice the copy that holds the VBA project, such as the .xlsm rather \
             than an .xlsx saved from it"
        )));
    };
    let modules = project.modules()?;
    let module = modules.find(name)?;
    let bytes = project.source(module)?;
    let source = modules.decode(&bytes);
    let replaced = source.replaced && !raw;
    let payload = ModuleSource {
        module: module.display_name().to_owned(),
        source: source.text,
    };
    let answer = match raw {
        true => Answer::bytes(payload, bytes)?,
        false => {
            let text = payload.source.clone().into_bytes();
            Answer::bytes(payload, text)?
        }
    };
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
