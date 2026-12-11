//! The binary: parse the command line, call the library, write what it says.
//!
//! Nothing here decides what the contract looks like: a verb comes back with
//! an [`Answer`](vbasplice::Answer) or an [`Error`], the library renders it,
//! and this puts the two streams where they go and exits. This is also the
//! only code that touches the filesystem: the library works on bytes it is
//! handed.

mod cli;

use std::io::{ErrorKind, IsTerminal, Write};
use std::path::Path;
use std::process::ExitCode;

use clap::Parser;

use vbasplice::{EXIT_SUCCESS, Error, OutputMode, Rendered, answer, render};

use crate::cli::{Cli, Command};

fn main() -> ExitCode {
    let argv: Vec<String> = std::env::args().collect();
    // Whether stdout is a terminal is asked once, here, and decides the style
    // within whichever shape was asked for.
    let is_terminal = std::io::stdout().is_terminal();
    // A panic can come before clap has said whether --json was asked for, and
    // a usage error means clap never finished, so until it has the argv scan
    // decides the shape.
    let scanned = OutputMode::new(cli::json_requested(&argv), is_terminal);
    vbasplice::crash::install(scanned);

    match Cli::try_parse_from(&argv) {
        Ok(cli) => write(render(
            run(cli.command),
            OutputMode::new(cli.json, is_terminal),
        )),
        Err(err) => parse_failure(err, scanned),
    }
}

fn run(command: Command) -> vbasplice::Result<vbasplice::Answer> {
    match command {
        Command::Help { topic } => answer::topic(topic),
        Command::Info { file, paths } => answer::info(vbasplice::open(&read(&file)?)?, paths),
        Command::Modules { file } => answer::modules(vbasplice::open(&read(&file)?)?),
        Command::Get { file, module, raw } => {
            answer::get(vbasplice::open(&read(&file)?)?, &module, raw)
        }
        Command::Fingerprint { file, scheme } => {
            answer::fingerprint(vbasplice::open(&read(&file)?)?, scheme)
        }
        Command::Version => answer::version(),
    }
}

/// The bytes of the file at `path`: the one place vbasplice reads a file.
fn read(path: &Path) -> vbasplice::Result<Vec<u8>> {
    std::fs::read(path).map_err(|err| match err.kind() {
        ErrorKind::NotFound => Error::not_found(format!(
            "there is no file at {}; check the path",
            path.display()
        )),
        _ => Error::unreadable(format!(
            "{} cannot be read: {err}; check that it is a file and that you may read it",
            path.display()
        )),
    })
}

/// Render what clap gave back instead of a command.
///
/// `--help` and `--version` are requests, not failures: they print clap's text
/// on stdout and exit 0 even under `--json`, which is why `version` exists as
/// a verb. Everything else is a usage error, and goes down the same path as
/// any other failure so that one rule decides the shape of all of them.
fn parse_failure(err: clap::Error, mode: OutputMode) -> ExitCode {
    if !err.use_stderr() {
        let _ = err.print();
        return ExitCode::from(EXIT_SUCCESS);
    }
    write(render(Err(Error::usage(usage_message(&err))), mode))
}

/// clap's rendered error, minus its `error: ` prefix: the code in the
/// envelope already says it failed, and what follows, the offending argument
/// and the usage line, is what tells a caller how to correct itself.
fn usage_message(err: &clap::Error) -> String {
    let rendered = err.render().to_string();
    let text = rendered.trim();
    text.strip_prefix("error: ")
        .unwrap_or(text)
        .trim()
        .to_owned()
}

/// Put the two streams where they go and give back the exit code.
fn write(rendered: Rendered) -> ExitCode {
    let mut stdout = std::io::stdout().lock();
    let _ = stdout
        .write_all(&rendered.stdout)
        .and_then(|()| stdout.flush());
    eprint!("{}", rendered.stderr);
    ExitCode::from(rendered.exit)
}
