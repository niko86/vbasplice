//! The JSON envelope: the one document a `--json` invocation writes to stdout.
//!
//! Every envelope is an object whose first two keys are `ok` and
//! `schema_version`. On success the verb's payload follows, flattened into the
//! same object; on failure an `error` object holds the stable snake-case
//! [`ErrorCode`](crate::ErrorCode) and a message that names the fix. Nothing
//! else reaches stdout, and the exit code is unchanged by `--json`.
//!
//! The schema is versioned and changes only additively: fields and codes may
//! be added, never removed or retyped, so a consumer must ignore fields and
//! error codes it does not recognise.

use serde::Serialize;

use crate::error::Error;

/// The schema version stamped into every envelope.
pub const SCHEMA_VERSION: u32 = 1;

/// How the envelope is rendered: compact for machines, pretty for eyes.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum JsonStyle {
    /// One line, no spaces. Used when stdout is not a terminal.
    Compact,
    /// Indented across several lines. Used when stdout is a terminal.
    Pretty,
}

impl JsonStyle {
    /// Pretty-print only when stdout is a terminal; a pipe gets compact JSON.
    pub fn for_terminal(is_terminal: bool) -> Self {
        match is_terminal {
            true => JsonStyle::Pretty,
            false => JsonStyle::Compact,
        }
    }
}

/// The body of `error` in a failed envelope.
#[derive(Debug, Serialize)]
struct ErrorBody<'a> {
    code: &'static str,
    message: &'a str,
}

/// One `--json` response. Built and rendered by [`render`](crate::render);
/// nothing else writes one.
#[derive(Debug, Serialize)]
pub(crate) struct Envelope<'a> {
    ok: bool,
    schema_version: u32,
    #[serde(flatten)]
    payload: Option<&'a serde_json::Value>,
    #[serde(skip_serializing_if = "Option::is_none")]
    error: Option<ErrorBody<'a>>,
}

impl<'a> Envelope<'a> {
    /// An `ok: true` envelope carrying a verb's payload, which an
    /// [`Answer`](crate::Answer) has already checked is a JSON object.
    pub(crate) fn success(payload: &'a serde_json::Value) -> Self {
        Envelope {
            ok: true,
            schema_version: SCHEMA_VERSION,
            payload: Some(payload),
            error: None,
        }
    }

    /// An `ok: false` envelope carrying the error's code and message.
    pub(crate) fn failure(error: &'a Error) -> Self {
        Envelope {
            ok: false,
            schema_version: SCHEMA_VERSION,
            payload: None,
            error: Some(ErrorBody {
                code: error.code().as_str(),
                message: error.message(),
            }),
        }
    }

    /// The envelope as the single JSON document for stdout.
    ///
    /// # Panics
    ///
    /// If the payload does not serialise, which an `Answer` rules out. The
    /// panic hook turns that into an `internal` envelope, so even this
    /// failure stays parseable.
    pub(crate) fn render(&self, style: JsonStyle) -> String {
        let rendered = match style {
            JsonStyle::Compact => serde_json::to_string(self),
            JsonStyle::Pretty => serde_json::to_string_pretty(self),
        };
        rendered.expect("an envelope whose payload is a JSON object serialises")
    }
}
