//! The binary: parse the command line, call the library, write what it says.
//!
//! Nothing here decides what the contract looks like: a verb comes back with
//! an [`Answer`](vbasplice::Answer) or an [`Error`], the library renders it,
//! and this puts the two streams where they go and exits. This is also the
//! only code that touches the filesystem: the library works on bytes it is
//! handed.

mod cli;

use std::io::IsTerminal;
use std::process::ExitCode;

use clap::Parser;

use vbasplice::{EXIT_SUCCESS, Error, OutputMode, Rendered, answer, render};

use crate::cli::{Cli, Command};

fn main() -> ExitCode {
    let argv: Vec<String> = std::env::args().collect();
    // A panic can come before clap has said whether --json was asked for, so
    // the argv scan decides the shape of a crash.
    vbasplice::crash::install(mode(cli::json_requested(&argv)));

    match Cli::try_parse_from(&argv) {
        Ok(cli) => write(render(run(cli.command), mode(cli.json))),
        // clap never finished, so the argv scan is what decides the shape.
        Err(err) => parse_failure(err, mode(cli::json_requested(&argv))),
    }
}

fn run(command: Command) -> vbasplice::Result<vbasplice::Answer> {
    match command {
        Command::Help { topic } => answer::topic(topic),
        Command::Version => answer::version(),
    }
}

/// The output mode for this run. Whether stdout is a terminal is asked here,
/// once, and decides the style within whichever shape was asked for.
fn mode(json: bool) -> OutputMode {
    OutputMode::new(json, std::io::stdout().is_terminal())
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
    print!("{}", rendered.stdout);
    eprint!("{}", rendered.stderr);
    ExitCode::from(rendered.exit)
}
