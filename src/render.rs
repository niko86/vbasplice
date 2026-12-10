//! What a command puts on its two streams, and what it exits with.
//!
//! One function decides all of it, over the one thing a verb produces: an
//! [`Answer`] or an [`Error`]. Whether stdout carries an envelope or text,
//! whether rows are a table or tab-separated fields, what an answer with
//! nothing in it says, and which exit code a failure maps to are all decided
//! here, so that no verb decides any of them and none of it needs a process
//! to observe. What is left to the process is the process: asking whether
//! stdout is a terminal, writing the two strings, and exiting.

use crate::answer::{Answer, Shape};
use crate::envelope::{Envelope, JsonStyle};
use crate::error::{EXIT_SUCCESS, Error, Result};

/// What stdout carries, and in what shape. `--json` decides which arm;
/// stdout itself decides the style within it.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum OutputMode {
    /// Human-readable text: an aligned table on a terminal, tab-separated
    /// fields in a pipe.
    Text(TextStyle),
    /// One JSON envelope, pretty on a terminal and compact in a pipe.
    Json(JsonStyle),
}

impl OutputMode {
    /// The mode for a run that did or did not ask for `--json`, on a stdout
    /// that is or is not a terminal. The probe belongs to the process, so the
    /// caller makes it once and passes the answer.
    pub fn new(json: bool, is_terminal: bool) -> Self {
        match json {
            true => OutputMode::Json(JsonStyle::for_terminal(is_terminal)),
            false => OutputMode::Text(TextStyle::for_terminal(is_terminal)),
        }
    }
}

/// How rows are laid out for eyes or for `cut`.
///
/// A terminal gets an aligned table under a header. A pipe gets tab-separated
/// fields and no header, so a field is always the same field and nothing is
/// implied by layout. Human output is not the stable interface: `--json` is.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum TextStyle {
    /// Aligned columns under a header.
    Table,
    /// Tab-separated fields, no header.
    Tsv,
}

impl TextStyle {
    /// A table only on a terminal; a pipe gets tab-separated lines.
    pub fn for_terminal(is_terminal: bool) -> Self {
        match is_terminal {
            true => TextStyle::Table,
            false => TextStyle::Tsv,
        }
    }
}

/// Everything a command has to show for itself: the bytes for each stream,
/// ready to write as they are, and the code to exit with.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Rendered {
    /// The data channel. Under `--json` it is exactly one envelope; in text it
    /// is the answer, or nothing at all when the answer has nothing to say.
    /// It is bytes rather than text because an answer may be bytes as they
    /// were stored, which need not be UTF-8: `get --raw`.
    pub stdout: Vec<u8>,
    /// The diagnostic channel: a failure in text mode, an answer's warnings
    /// in either mode, and nothing otherwise.
    pub stderr: String,
    /// The frozen exit code for the outcome.
    pub exit: u8,
}

/// Render what a verb came back with.
///
/// The two streams stay apart: under `--json` the envelope is all there is
/// on stdout and a failure says nothing on stderr, and in text a failure says
/// nothing on stdout, so a caller reading either stream reads one thing only.
/// An answer's warnings are diagnostics, and go to stderr in either mode. A
/// success exits 0, and a failure exits with its code from the frozen table.
pub fn render(outcome: Result<Answer>, mode: OutputMode) -> Rendered {
    match outcome {
        Ok(answer) => Rendered {
            stdout: match mode {
                OutputMode::Json(style) => {
                    terminated(&Envelope::success(answer.payload()).render(style)).into_bytes()
                }
                // Bytes go out as they are, with no terminator added: they
                // are a module's source, whose line endings are its own.
                OutputMode::Text(style) => match answer.shape() {
                    Shape::Bytes(bytes) => bytes.clone(),
                    shape => terminated(&lay_out(style, shape)).into_bytes(),
                },
            },
            stderr: answer
                .warnings()
                .iter()
                .map(|warning| format!("warning: {warning}\n"))
                .collect(),
            exit: EXIT_SUCCESS,
        },
        Err(error) => {
            let (stdout, stderr) = match mode {
                OutputMode::Json(style) => (
                    terminated(&Envelope::failure(&error).render(style)).into_bytes(),
                    String::new(),
                ),
                OutputMode::Text(_) => (Vec::new(), diagnostic(&error)),
            };
            Rendered {
                stdout,
                stderr,
                exit: error.exit_code(),
            }
        }
    }
}

/// What a stream carries for `text`: the text and its terminator, or nothing
/// at all. A verb that found no rows must not put a blank line down a pipe.
fn terminated(text: &str) -> String {
    match text.is_empty() {
        true => String::new(),
        false => format!("{text}\n"),
    }
}

/// Lay an answer out for a person. Widths are counted in characters, which
/// is exact for the names these tables carry and approximate for the rest;
/// alignment is decoration, and no consumer reads the aligned form.
fn lay_out(style: TextStyle, shape: &Shape) -> String {
    let (headers, rows) = match shape {
        Shape::Line(line) => return line.clone(),
        // `render` writes bytes itself; this is only for completeness.
        Shape::Bytes(bytes) => return String::from_utf8_lossy(bytes).into_owned(),
        Shape::Rows { headers, rows } => (headers, rows),
    };
    let lines: Vec<String> = match style {
        TextStyle::Tsv => rows.iter().map(|row| row.join("\t")).collect(),
        TextStyle::Table => {
            let mut widths: Vec<usize> = headers.iter().map(|head| head.chars().count()).collect();
            for row in rows {
                for (width, field) in widths.iter_mut().zip(row) {
                    *width = (*width).max(field.chars().count());
                }
            }
            let header: Vec<String> = headers.iter().map(|head| (*head).to_owned()).collect();
            std::iter::once(&header)
                .chain(rows)
                .map(|row| pad(row, &widths))
                .collect()
        }
    };
    lines.join("\n")
}

/// One line of a table: two spaces between columns, every field but the last
/// padded to its column's width, and no trailing space.
fn pad(row: &[String], widths: &[usize]) -> String {
    let mut line = String::new();
    for (column, (field, width)) in row.iter().zip(widths).enumerate() {
        if column > 0 {
            line.push_str("  ");
        }
        line.push_str(field);
        line.push_str(&" ".repeat(width.saturating_sub(field.chars().count())));
    }
    line.trim_end().to_owned()
}

/// What a failure says on stderr. A crash reports here too, whatever the
/// mode, so the prefix a reader looks for is written in one place.
fn diagnostic(error: &Error) -> String {
    format!("error: {error}\n")
}

/// What a command puts on its two streams when it panics, and what it exits
/// with.
///
/// A crash is a failure like any other as far as the contract goes: exit 1,
/// and under `--json` an `internal` envelope on stdout, because a caller
/// parsing stdout must be able to parse every outcome. It differs in one way:
/// the diagnostic goes to stderr in every mode, where an ordinary failure
/// under `--json` says nothing there. A crash is a bug in vbasplice rather
/// than something the caller did, and it stays debuggable by a person
/// watching the terminal.
///
/// `at` is where the panic was raised and `what` is what it said.
pub fn crash(at: Option<(&str, u32)>, what: &str, mode: OutputMode) -> Rendered {
    let place = match at {
        Some((file, line)) => format!(" at {file}:{line}"),
        None => String::new(),
    };
    let error = Error::internal(format!(
        "internal error{place}: {what}. This is a bug in vbasplice; \
         please report it with the command you ran."
    ));
    Rendered {
        stderr: diagnostic(&error),
        ..render(Err(error), mode)
    }
}
