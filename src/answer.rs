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

/// What one verb found: the payload for the envelope and the same facts in
/// the shape human output takes.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Answer {
    payload: serde_json::Value,
    shape: Shape,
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
        })
    }

    /// An answer whose human form is text, the same in a terminal and in a
    /// pipe.
    pub fn line(payload: impl Serialize, line: impl Into<String>) -> Result<Self> {
        Ok(Answer {
            payload: object(payload)?,
            shape: Shape::Line(line.into()),
        })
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
