//! The panic hook: the one way out of a process that no verb can take.
//!
//! What a crash says is [`crate::render::crash`]'s, like every other outcome.
//! The hook takes what the panic knows, asks `render` what that looks like,
//! puts the two strings on the two streams, and exits with the code. It sits
//! in the library so that anything embedding it can have the same contract.

use std::io::Write;

use crate::render::{self, OutputMode};

/// Route every panic through the envelope, so no failure is unparseable.
///
/// The hook exits the process itself rather than letting the unwind reach
/// `main`, which would exit 101 and skip the contract. `mode` is settled
/// before this is called, because a panic can precede the parse that would
/// otherwise decide it.
pub fn install(mode: OutputMode) {
    std::panic::set_hook(Box::new(move |info| {
        let at = info.location().map(|at| (at.file(), at.line()));
        let what = info.payload_as_str().unwrap_or("panicked");

        let rendered = render::crash(at, what, mode);
        let _ = std::io::stdout().write_all(&rendered.stdout);
        eprint!("{}", rendered.stderr);
        let _ = std::io::stdout().flush();
        std::process::exit(i32::from(rendered.exit));
    }));
}
