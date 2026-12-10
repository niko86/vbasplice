//! Spawning the binary: argv in, two streams and an exit code out.
//!
//! What only a process can show belongs here: what clap does with an argument
//! no verb ever sees, and what the exit code actually is. Everything else is
//! cheaper and clearer at the library seam, through `render`.

// Every suite compiles the whole of this and uses what suits it, so what one
// suite does not reach is not dead.
#![allow(dead_code)]

/// Run the binary with `args` and both streams captured, so stdout is a pipe
/// rather than a terminal.
pub fn run(args: &[&str]) -> std::process::Output {
    std::process::Command::new(env!("CARGO_BIN_EXE_vbasplice"))
        .args(args)
        .output()
        .expect("the binary under test must be runnable")
}

/// The exit code. A process killed by a signal has none, which no test here
/// expects.
pub fn exit_code(out: &std::process::Output) -> i32 {
    out.status
        .code()
        .expect("the binary must exit rather than be killed")
}

pub fn stdout(out: &std::process::Output) -> String {
    String::from_utf8(out.stdout.clone()).expect("stdout is UTF-8")
}

pub fn stderr(out: &std::process::Output) -> String {
    String::from_utf8(out.stderr.clone()).expect("stderr is UTF-8")
}

/// stdout parsed as the one JSON document it must be under `--json`.
pub fn json(out: &std::process::Output) -> serde_json::Value {
    serde_json::from_str(&stdout(out))
        .unwrap_or_else(|err| panic!("stdout must be one JSON document ({err}): {}", stdout(out)))
}
