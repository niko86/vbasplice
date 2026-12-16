//! The binary: parse the command line, call the library, write what it says.
//!
//! Nothing here decides what the contract looks like: a verb comes back with
//! an [`Answer`](vbasplice::Answer) or an [`Error`], the library renders it,
//! and this puts the two streams where they go and exits. This is also the
//! only code that touches the filesystem: the library works on bytes it is
//! handed, and gives bytes back for this to write.

mod cli;

use std::io::{ErrorKind, IsTerminal, Read, Write};
use std::path::Path;
use std::process::ExitCode;

use clap::Parser;

use vbasplice::{Answer, EXIT_SUCCESS, Error, OutputMode, Rendered, answer, render};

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
        Command::Lint {
            file,
            module,
            rules,
            host,
        } => answer::lint(
            vbasplice::open(&read(&file)?)?,
            module.as_deref(),
            host,
            &rules,
        ),
        Command::Rewrite {
            file,
            module,
            rules,
            host,
        } => answer::rewrite(vbasplice::open(&read(&file)?)?, &module, host, &rules),
        Command::Put {
            file,
            module,
            source,
            raw,
            out,
        } => put(&file, &module, &source, raw, out.as_deref()),
        Command::Version => answer::version(),
    }
}

/// `put`: read the VBA project and the source, replace, and put the bytes
/// where they go.
///
/// Every guard runs in the library before anything is written, and the write
/// itself goes through a temporary file and a rename, so any failure leaves
/// FILE as it was. A replace that changed nothing writes nothing in place,
/// and copies the input's own bytes to `--out`, as xlsplice's ADR-0003 does.
fn put(
    file: &Path,
    module: &str,
    source: &Path,
    raw: bool,
    out: Option<&Path>,
) -> vbasplice::Result<Answer> {
    let input = read(file)?;
    let source = match source == Path::new("-") {
        true => stdin()?,
        false => read(source)?,
    };
    let replaced = match raw {
        true => vbasplice::replace(&input, module, &source)?,
        false => vbasplice::replace_text(&input, module, vbasplice::text::from_utf8(&source)?)?,
    };
    let written_to = match (&replaced.bytes, out) {
        (Some(bytes), _) => {
            let destination = out.unwrap_or(file);
            atomic::replace(destination, bytes)?;
            Some(destination)
        }
        (None, Some(out)) => {
            atomic::replace(out, &input)?;
            Some(out)
        }
        (None, None) => None,
    };
    let written_to = written_to.map(|path| path.display().to_string());
    answer::put(&replaced, written_to.as_deref())
}

/// Everything on stdin: a source given as `-`.
fn stdin() -> vbasplice::Result<Vec<u8>> {
    let mut bytes = Vec::new();
    std::io::stdin()
        .lock()
        .read_to_end(&mut bytes)
        .map_err(|err| Error::unreadable(format!("stdin cannot be read: {err}")))?;
    Ok(bytes)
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

/// Putting bytes at a path so that nothing ever sees half of them.
///
/// Adapted from xlsplice's `src/atomic.rs` at its revision 74e56a2, which has
/// the same owner and licence. The bytes go to a temporary file beside the
/// destination and are then renamed onto it, which is atomic on one
/// filesystem, so a crash or a kill leaves either the file that was there or
/// the file that was asked for. That is what lets every non-zero exit promise
/// nothing was written. Beside the destination rather than in a system
/// temporary directory, because a rename across filesystems is a copy and a
/// copy is not atomic.
///
/// Failures here are `internal`: the frozen exit-code table has no code for
/// the disk.
mod atomic {
    use std::fs::{self, File};
    use std::io::{ErrorKind, Write};
    use std::path::{Path, PathBuf};
    use std::sync::atomic::{AtomicU32, Ordering};

    use vbasplice::{Error, Result};

    /// Enough to keep two writes in one process out of each other's way.
    static NEXT: AtomicU32 = AtomicU32::new(0);

    /// A file that removes itself unless it became the destination.
    struct Temporary {
        path: PathBuf,
        /// Whether the rename took it, and with it the job of removing it.
        given_away: bool,
    }

    impl Temporary {
        /// Beside `destination`, so that the rename that follows stays on one
        /// filesystem. The name carries the destination's, the process id and
        /// an ordinal, so two writes at once do not meet, and ends in `.tmp`,
        /// so a file a crash leaves behind says what it is. It does not start
        /// with a dot: xlsplice found (its #48) that an SMB share can leave a
        /// dot-named file's Hidden bit on the destination after the rename.
        fn beside(destination: &Path) -> Self {
            let name = destination
                .file_name()
                .map(|name| name.to_string_lossy().into_owned())
                .unwrap_or_default();
            let ordinal = NEXT.fetch_add(1, Ordering::Relaxed);
            Temporary {
                path: destination.with_file_name(format!(
                    "{name}.vbasplice-{}-{ordinal}.tmp",
                    std::process::id()
                )),
                given_away: false,
            }
        }

        /// Make the file the destination. A rename that fails gives nothing
        /// away, so the file is still this one's to remove.
        fn rename_to(mut self, destination: &Path) -> std::io::Result<()> {
            fs::rename(&self.path, destination)?;
            self.given_away = true;
            Ok(())
        }
    }

    impl Drop for Temporary {
        fn drop(&mut self) {
            if !self.given_away {
                let _ = fs::remove_file(&self.path);
            }
        }
    }

    /// Put `bytes` at `destination`, replacing whatever was there.
    ///
    /// A file already at `destination` keeps its permissions: the temporary
    /// file takes them before a byte is written to it, so the rename
    /// publishes the new bytes under the old mode, and nothing is ever
    /// readable by more users than the file was. That holds for FILE written
    /// in place and for `--out` over a file already there. `--out` to a new
    /// path gets the permissions a new file gets. The owner and group are
    /// whoever runs the write, as for any file it creates.
    ///
    /// xlsplice's `atomic.rs`, at 74e56a2, does not keep them: this is where
    /// the two part.
    ///
    /// A failure anywhere leaves the destination as it was and takes the
    /// temporary file with it.
    pub fn replace(destination: &Path, bytes: &[u8]) -> Result<()> {
        let permissions = match fs::metadata(destination) {
            Ok(metadata) => Some(metadata.permissions()),
            Err(err) if err.kind() == ErrorKind::NotFound => None,
            Err(err) => {
                return Err(Error::internal(format!(
                    "cannot read the permissions of {}: {err}. Nothing was written.",
                    destination.display()
                )));
            }
        };
        let temporary = Temporary::beside(destination);
        let written = File::create(&temporary.path).and_then(|mut file| {
            if let Some(permissions) = permissions {
                file.set_permissions(permissions)?;
            }
            file.write_all(bytes)?;
            // Flushed before the rename, so that the file the rename
            // publishes is the whole of it.
            file.sync_all()
        });
        written.map_err(|err| {
            Error::internal(format!(
                "cannot write beside {}: {err}. Nothing was written.",
                destination.display()
            ))
        })?;
        temporary.rename_to(destination).map_err(|err| {
            Error::internal(format!(
                "cannot replace {}: {err}. Nothing was written.",
                destination.display()
            ))
        })
    }

    #[cfg(test)]
    mod tests {
        use super::*;

        #[test]
        fn a_rename_that_fails_takes_the_temporary_file_with_it() {
            let dir = std::env::temp_dir().join(format!(
                "vbasplice-atomic-{}-unrenameable",
                std::process::id()
            ));
            let _ = fs::remove_dir_all(&dir);
            // A directory with something in it cannot be renamed over, so
            // this fails at the rename rather than before it: the one path
            // that leaves a file to clean up.
            let occupied = dir.join("occupied");
            fs::create_dir_all(&occupied).unwrap();
            fs::write(occupied.join("held"), b"x").unwrap();

            let err = replace(&occupied, b"one").expect_err("a directory is in the way");

            assert!(err.message().contains("Nothing was written"), "{err}");
            let left: Vec<_> = fs::read_dir(&dir)
                .unwrap()
                .map(|e| e.unwrap().file_name())
                .collect();
            assert_eq!(
                left,
                ["occupied"],
                "the temporary file must not outlive the failure"
            );
            let _ = fs::remove_dir_all(&dir);
        }

        #[test]
        fn the_temporary_file_sits_beside_the_destination_named_plainly() {
            let temporary = Temporary::beside(Path::new("/somewhere/else/vbaProject.bin"));
            let name = temporary.path.file_name().unwrap().to_string_lossy();

            assert_eq!(temporary.path.parent(), Some(Path::new("/somewhere/else")));
            assert!(name.starts_with("vbaProject.bin.vbasplice-"), "{name}");
            assert!(name.ends_with(".tmp"), "{name}");
        }
    }
}
