# vbasplice

Reads the VBA project inside an Office package (`xl/vbaProject.bin` in an `.xlsm`) without Excel and without Python.

Early days: nothing is built yet, and what the tool covers is being settled in the issues.

## The contract

Every command speaks the same contract as xlsplice's.

- **`--json` writes one JSON envelope to stdout and nothing else.** It leads with `ok` and `schema_version`, then carries the verb's own fields, or on failure an `error` with a stable `code` and a `message` that names the fix. Changes to the envelope are additive: ignore a field, or an `error.code`, you do not recognise.
- **Without `--json`, an answer is rows under column headers.** On a terminal they are an aligned table under its header; in a pipe they are tab-separated fields with no header. That layout is for people, may change, and is not the stable interface: `--json` is.
- **A failure without `--json` says nothing on stdout** and writes `error: ` and the message to stderr.

`vbasplice help json` and `vbasplice help exit-codes` say the same from the binary.

### Exit codes

Published and frozen. Codes may be added, never removed or renumbered, so treat a non-zero code you do not know as a failure and read `error.message`.

| Exit | Code         | Meaning                                                |
|------|--------------|--------------------------------------------------------|
| 0    | —            | Success.                                               |
| 1    | `internal`   | An unexpected failure, including a caught panic.       |
| 2    | `usage`      | The command line was wrong.                            |
| 3    | `not_found`  | A file, module or stream was not found.                |
| 4    | `refused`    | A guard said no.                                       |
| 5    | `unreadable` | Not a package or a VBA project, or it cannot be read.  |

The code in the second column is what `error.code` holds, so a caller may read either.

## Licence

MIT. See `LICENSE`.
