//! The one typed error the library returns, and the frozen exit-code table.
//!
//! Every failure in vbasplice is an [`Error`] carrying an [`ErrorCode`]. The
//! code is what a caller reads: it appears verbatim as `error.code` in the
//! JSON envelope and it decides the process exit code. The table is
//! xlsplice's, numbered as xlsplice numbers it, and frozen:
//!
//! | Exit | Code         | Meaning                                            |
//! |------|--------------|----------------------------------------------------|
//! | 0    | —            | Success.                                           |
//! | 1    | `internal`   | Unexpected failure, including a caught panic.      |
//! | 2    | `usage`      | The command line was wrong.                        |
//! | 3    | `not_found`  | A file, module or stream was not found.            |
//! | 4    | `refused`    | A guard said no.                                   |
//! | 5    | `unreadable` | Not a package or VBA project, or it cannot be read.|
//!
//! Changes are additive: codes may be added, never removed or renumbered, so
//! consumers must tolerate a code they do not recognise. Detail goes in the
//! message, never in a new code.

use std::fmt;

/// The exit code of a successful command.
pub const EXIT_SUCCESS: u8 = 0;

/// The stable, snake-case error code carried by every [`Error`].
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum ErrorCode {
    /// An unexpected failure, including a caught panic. Exit 1.
    Internal,
    /// The command line was wrong. Exit 2.
    Usage,
    /// A file, module or stream was not found. Exit 3.
    NotFound,
    /// A guard refused the operation. Exit 4.
    Refused,
    /// Not a package or a VBA project, or it cannot be read. Exit 5.
    Unreadable,
}

impl ErrorCode {
    /// Every code in the frozen table, in exit-code order.
    pub const ALL: [ErrorCode; 5] = [
        ErrorCode::Internal,
        ErrorCode::Usage,
        ErrorCode::NotFound,
        ErrorCode::Refused,
        ErrorCode::Unreadable,
    ];

    /// The code as it appears in `error.code` in the JSON envelope.
    pub fn as_str(self) -> &'static str {
        match self {
            ErrorCode::Internal => "internal",
            ErrorCode::Usage => "usage",
            ErrorCode::NotFound => "not_found",
            ErrorCode::Refused => "refused",
            ErrorCode::Unreadable => "unreadable",
        }
    }

    /// The process exit code this error code maps to.
    pub fn exit_code(self) -> u8 {
        match self {
            ErrorCode::Internal => 1,
            ErrorCode::Usage => 2,
            ErrorCode::NotFound => 3,
            ErrorCode::Refused => 4,
            ErrorCode::Unreadable => 5,
        }
    }

    /// What the code means, in the one sentence a table has room for.
    pub fn meaning(self) -> &'static str {
        match self {
            ErrorCode::Internal => "An unexpected failure, including a caught panic.",
            ErrorCode::Usage => "The command line was wrong.",
            ErrorCode::NotFound => "A file, module or stream was not found.",
            ErrorCode::Refused => "A guard said no.",
            ErrorCode::Unreadable => "Not a package or a VBA project, or it cannot be read.",
        }
    }
}

impl fmt::Display for ErrorCode {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        f.write_str(self.as_str())
    }
}

/// A failure, with the code that decides how it is reported and what the
/// process exits with, and a message that names the fix.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Error {
    code: ErrorCode,
    message: String,
}

impl Error {
    /// Build an error with an explicit code.
    pub fn new(code: ErrorCode, message: impl Into<String>) -> Self {
        Error {
            code,
            message: message.into(),
        }
    }

    /// An unexpected failure, including a caught panic. Exit 1.
    pub fn internal(message: impl Into<String>) -> Self {
        Error::new(ErrorCode::Internal, message)
    }

    /// The command line was wrong. Exit 2.
    pub fn usage(message: impl Into<String>) -> Self {
        Error::new(ErrorCode::Usage, message)
    }

    /// A file, module or stream was not found. Exit 3.
    pub fn not_found(message: impl Into<String>) -> Self {
        Error::new(ErrorCode::NotFound, message)
    }

    /// A guard refused the operation. Exit 4.
    pub fn refused(message: impl Into<String>) -> Self {
        Error::new(ErrorCode::Refused, message)
    }

    /// Not a package or a VBA project, or it cannot be read. Exit 5.
    pub fn unreadable(message: impl Into<String>) -> Self {
        Error::new(ErrorCode::Unreadable, message)
    }

    /// The stable code, as it appears in the envelope.
    pub fn code(&self) -> ErrorCode {
        self.code
    }

    /// The human-readable message, which should name the fix.
    pub fn message(&self) -> &str {
        &self.message
    }

    /// The process exit code for this error.
    pub fn exit_code(&self) -> u8 {
        self.code.exit_code()
    }
}

impl fmt::Display for Error {
    fn fmt(&self, f: &mut fmt::Formatter<'_>) -> fmt::Result {
        f.write_str(&self.message)
    }
}

impl std::error::Error for Error {}

/// The result of any fallible library operation.
pub type Result<T> = std::result::Result<T, Error>;
