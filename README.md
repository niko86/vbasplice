# vbasplice

Reads the VBA project inside an Office package (`xl/vbaProject.bin` in an `.xlsm`) without Excel and without Python.

Early days: what the tool covers is being settled in the issues. So far it reads, writes one module's source, and lists what a rule finds in the sources:

- **`vbasplice modules FILE`** lists the modules of a package's VBA project, or of a VBA project given on its own, in the order the project gives them: name, Unicode name, stream, type (procedural, class, document or designer) and whether it carries p-code. A package with no VBA project lists none.
- **`vbasplice info FILE`** reports on the VBA project as a whole: its name, code page and module count; the `_VBA_PROJECT` version, how many `__SRP_*` streams it holds and whether it carries p-code (a purged project carries none); whether it is locked for viewing and whether it has a password; which signature parts its package holds; and its references, by GUID and version. Reference paths are hidden unless `--paths` asks for them, because a path can name a user and a machine. A package with no VBA project answers `vba_project: null`.
- **`vbasplice get FILE MODULE`** prints a module's source as UTF-8, with its line endings as stored. The module is matched by its Unicode name, without regard to case. Bytes that do not decode from the project's code page are printed as U+FFFD, with a warning on stderr; under `--json`, `replaced` is `true` when any did. `--raw` writes the decompressed source exactly as it is stored instead.
- **`vbasplice put FILE MODULE SOURCE`** replaces a module's source, the mirror of `get`. `SOURCE` is a path, or `-` for stdin, and holds the whole source with its `Attribute VB_Name` line, as `get` prints it. It is read as UTF-8 and encoded into the project's code page with the tables `get` decodes with, so `get`, edit, `put` round-trips; a byte-order mark at its very start, which an editor may save, is dropped; a character the code page cannot hold, or input that is not UTF-8, is refused with its line and column, never replaced, and in a project that records code page 0 only ASCII is written. `--raw` stores the bytes as given instead, a byte-order mark included, which must be in the project's code page. The module's p-code and the project cache are dropped, so that every Office compiles the new source; the other modules keep their p-code, and every other stream stays byte-identical. The file is written in place through a temporary file and a rename, or to `--out PATH`; any non-zero exit means nothing was written, and a source equal to the stored one writes nothing in place. A form's module, a source with a missing or different `VB_Name`, and a source that would be stored as a raw chunk, which neither Excel for Mac nor Excel for Windows loads (#47, #37), are refused. `put` writes into `.xlsm` and `.xlsb` packages, where the VBA project part is the only zip entry rewritten and every other is copied as stored, and into a VBA project given on its own, whose signature cannot be checked because signatures live in the package. A signed package is refused, naming its signature parts, and so are Word and PowerPoint packages (`.docm`, `.pptm`), which writes are not yet proved on; a package with no VBA project is not found. The write is proved on Excel for Mac 16.115.3 and on Excel for Windows 16.0.20527.20194, 64-bit, each way: written into a package saved by either, the new source opens clean in both and runs (#29). `put` is not yet tested on 32-bit Windows: no Excel for Windows 32-bit has run the survey. Only `.xlsm`, `.xlsb` and bare VBA projects are written.
- **`vbasplice fingerprint FILE`** fingerprints each module and the VBA project as a whole: SHA-256 hashes, printed as the scheme's name, `:` and 64 hex digits, that do not change with whichever Office last saved the package. A module's fingerprint covers its name, its type and its source, with line endings normalised. The project's covers its modules' fingerprints and its references' GUIDs and versions, but not the order they come in or where a machine found a reference. Modules are listed in order of name, then a row for the project. A module whose source does not decode from the project's code page is refused. A package with no VBA project answers no modules and `project_fingerprint: null`.

  `--scheme` chooses the scheme. Each is frozen, specified closely enough to reimplement, and tags every fingerprint it gives, so compare a fingerprint only with another of the same scheme.

  - **`fp2`**, the default ([`docs/fingerprint-fp2.md`](docs/fingerprint-fp2.md)), drops a form's `Attribute VB_Base` line, whose two GUIDs Excel makes new at every save, and keeps every other `Attribute` line. A form's fingerprint, and its project's, then survive a save.
  - **`fp1`** ([`docs/fingerprint.md`](docs/fingerprint.md)) keeps every `Attribute` line, so a form's fingerprint changes at every save. Use `--scheme fp1` to compare with fingerprints taken before `fp2`.
- **`vbasplice lint FILE [MODULE] [--rule ID]… [--host excel]`** lists findings: each is a place in a module's source where a rule matched, given as the module, its first and last line, the rule's id and one sentence. Lines count from 1 in the source as `get` prints it, `Attribute` lines included. The sentence is fixed for the rule and never quotes the source, so an answer carries nothing out of the package but module names and line numbers. Without `MODULE`, every module is read, in order of name; with it, that one, matched without regard to case. Nothing is written, and findings exit 0: an exit code still means only that the tool failed. A locked project is read like any other. If one module's source does not decode from the project's code page, the whole answer is refused. A package with no VBA project answers no findings.

  `--rule ID` answers only that rule's findings, and is given again for each rule wanted; without it, every rule is run. An id there is no rule for is a usage error. `vbasplice help rules` lists every rule the binary has, one row a rule: its id, its host and what it looks for. A rule whose host is `language` is about the language, and holds in any host.

  A rule whose host is `excel` is about Excel's object model, and is run only where the host is Excel. A package's main document says its host, by its content type: a workbook, a template or an add-in of Excel's is Excel's, whether it is an `.xlsm`, an `.xlsb`, an `.xltm` or an `.xlam`. A Word or PowerPoint package gets the rules about the language alone, and so does a VBA project given on its own, which has no main document. `--host excel` says the host of a VBA project given on its own, and the rules about Excel are then run on it; said for a package whose main document says another host, it is a usage error. The rules wanted that were not run for want of the host are named, so that no finding is not taken for nothing to find: under `--json` their ids are in `rules_not_run`, and otherwise each is a row after the findings, with its id, no module and no lines, and a sentence that begins `Not run:`. A rule named with `--rule` and not run is named there too. A package with no VBA project names none.

  There are eleven rules so far. Their ids are frozen:

  - **`option-explicit-missing`**: the module has code and no `Option Explicit` statement. `Attribute` lines, comments, blank lines, conditional compilation lines and the other `Option` statements are not code. The words inside a string or a comment are not the statement. The finding is on the line of the first statement that is not an `Attribute` line.
  - **`resume-next-unrestored`**: an `On Error Resume Next` that no later statement of the same procedure undoes, so every error after it is ignored to the procedure's end. `On Error GoTo 0` undoes it, and so does `On Error GoTo` a label, which puts a handler in its place; `On Error GoTo -1` does not. One in another procedure undoes nothing. The finding is on the `Resume Next` statement.
  - **`integer-declared`**: a statement that declares something `As Integer`: a variable, a parameter, a function's type, a constant or a member of a `Type`. One finding for the statement, however many of its declarations are. A `Declare` line is not reported, since its library fixes the width. A type suffix (`i%`) and `DefInt` are not looked for.
  - **`select-then-selection`**, about Excel: a statement that ends in `.Select`, followed by a statement on `Selection`: one that begins with `Selection` and goes on past it, or begins `With Selection`. A statement that only reads `Selection` further in, such as `n = Selection.Count`, is not on it. The finding runs from the first statement's first line to the second's last.
  - **`activate-then-unqualified`**, about Excel: a statement that selects or activates a sheet, followed by one that uses a bare `Range(…)` or `Cells(…)`, which is read on whichever sheet is active. A sheet is seen in `Sheets(…)` or `Worksheets(…)` and in `ActiveSheet`, however qualified, before a final `.Select` or `.Activate`, and in a name alone before `.Activate`, such as a variable or a sheet's code name, unless the name is `Selection`, `ActiveCell`, `ActiveWorkbook`, `ThisWorkbook` or `ActiveWindow`. A name alone before `.Select` is not taken for a sheet, since a range is selected the same way, and neither is a range reached through a sheet, as in `Sheets("a").Range("b").Select`. `Range` or `Cells` after a `.` is not bare, whether an object is written before the `.` or, inside a `With`, none is. The finding runs over both statements.
  - **`activecell-use`**, about Excel: a statement that uses `ActiveCell`, alone or after a `.` as in `Application.ActiveCell`, so that what it does depends on where the cursor is. One finding for the statement, however often it uses the name. A longer name that holds it, such as `ActiveCellRow`, is another name.
  - **`copy-paste-special`**, about Excel: a statement that calls `.PasteSpecial`, of a range or of a sheet, which goes through the clipboard. The name counts only after a `.`, which inside a `With` block is all that is written; `PasteSpecial` with no `.` before it is a procedure of the project's own.
  - **`select-in-loop`**, about Excel: a statement inside a loop that calls `.Select` or `.Activate`, so that the selection moves on every pass. Either name counts only after a `.`.
  - **`cell-write-in-loop`**, about Excel: a statement inside a loop that assigns to a `Cells(…)` or a `Range(…)`, or to its `.Value`, `.Value2` or one of its formulas, such as `.Formula` or `.FormulaR1C1`: a call into the sheet on every pass. The cell may be qualified, as in `ws.Cells(i, 1).Value = x`, or the member of a `With` block's object, as in `.Cells(i, 1) = x`. A comparison is not an assignment, and neither is a `Set`. A cell come to another way is not seen: by `.Offset(…)` or `.Resize(…)`, through a variable, `ActiveCell` or `Selection`, or as the object of a `With` block.
  - **`sheet-lookup-in-loop`**, about Excel: a statement inside a loop that looks a sheet up by a string, `Sheets("…")` or `Worksheets("…")`, alone or after a `.`, so that the name is searched for on every pass. The string is one literal: a sheet looked up by a number, a variable or a string put together in the loop is not reported.
  - **`delete-rows-in-loop`**, about Excel: a statement inside a loop that deletes rows, as `Rows(…).Delete` or `.EntireRow.Delete`, so that the sheet is rearranged on every pass. Rows deleted through a variable, `Selection` or a `With` block's object are not seen.

  For `select-then-selection` and `activate-then-unqualified`, "followed by" means the next statement of the same procedure, with comments, `Rem`s and blank lines between ignored; two statements joined on one line by `:` count. Nothing matches across a line label or a line number, across a conditional compilation line, or across the end of a procedure, and a statement that opens or closes a loop (`For`, `Do`, `While`, `Next`, `Loop`, `Wend`), a single-line `If` that runs one included, is neither statement of a pair. Of three statements in a chain, only each adjacent pair is a finding.

  A rule reads statements, not lines: one split over lines with ` _` is one statement, and its finding gives its first and last line; a line that holds several joined by `:` is several. A procedure is a `Sub`, `Function` or `Property` from its declaration to its `End`, and a `Declare` line is not one. Conditional compilation is not evaluated: every branch of a `#If` is read as code. The words inside a string, a `'` comment or a `Rem` are never a rule's pattern.

  A loop is a `For … Next`, a `For Each … Next`, a `Do … Loop` in any of its forms or a `While … Wend`, read within one procedure: a loop left open at a procedure's end is open in no other. A statement is inside a loop from after its opening statement to before its closing one, so the condition of a `Do While` or a `Loop Until` is not inside its own loop, and is inside the loops around it. A statement in a nested loop is one finding. `Next j, i` closes two loops, and `Exit For` and `Exit Do` close none. A loop written on one line with `:` is a loop, and so is one that a single-line `If … Then For …` opens. `If`, `Select Case` and `With` are no loops. Where each branch of a `#If` opens a loop and one `Next` after the block closes it, that is one loop: each branch starts from the loops open at the `#If`, and after the `#End If` the loops open are those the first branch left open.

  The source is read by vbasplice's own tokenizer, written from the lexical grammar of [MS-VBAL] section 3.

### Code page 0

A VBA project's text is stored in a code page, which the project records. Some record 0, which means whatever the code page was on the machine that saved them. vbasplice reads those in the code page of the project's locale. It checks that choice against the names the project also stores in Unicode, and uses whichever Windows code page reproduces them. It always warns on stderr, saying which code page it chose and how sure it is, and `info --json` gives it as `assumed_code_page`.

## Releases

Each release, on the [releases page](https://github.com/niko86/vbasplice/releases), carries one archive per target (macOS on Apple silicon, Windows x64, Linux x64), holding the binary, this README and the licence. How a release is cut is in [`docs/releasing.md`](docs/releasing.md).

## The contract

Every command speaks the same contract as xlsplice's.

- **`--json` writes one JSON envelope to stdout and nothing else.** It leads with `ok` and `schema_version`, then carries the verb's own fields, or on failure an `error` with a stable `code` and a `message` that names the fix. Changes to the envelope are additive: ignore a field, or an `error.code`, you do not recognise.
- **Without `--json`, an answer is rows under column headers.** On a terminal they are an aligned table under its header; in a pipe they are tab-separated fields with no header. That layout is for people, may change, and is not the stable interface: `--json` is. The exception is `get`, whose answer is a module's source, written as it is, the same on a terminal and in a pipe.
- **Warnings go to stderr** as `warning: ` and the message, with `--json` or without it, and do not change the exit code.
- **A failure without `--json` says nothing on stdout** and writes `error: ` and the message to stderr.

`vbasplice help json` and `vbasplice help exit-codes` say the same from the binary. `vbasplice help rules` is the one topic that is rows and not prose: under `--json` it carries them as `rules`, each with `id`, `host` and `looks_for`, and as a table in `text`.

### Exit codes

Published and frozen. Codes may be added, never removed or renumbered, so treat a non-zero code you do not know as a failure and read `error.message`.

| Exit | Code         | Meaning                                                |
|------|--------------|--------------------------------------------------------|
| 0    | —            | The command succeeded.                                 |
| 1    | `internal`   | An unexpected failure, including a caught panic.       |
| 2    | `usage`      | The command line was wrong.                            |
| 3    | `not_found`  | A file, module or stream was not found.                |
| 4    | `refused`    | A guard said no.                                       |
| 5    | `unreadable` | Not a package or a VBA project, or it cannot be read.  |

The code in the second column is what `error.code` holds, so a caller may read either.

## Testing

`cargo test` runs everywhere, on fixtures built in code. One suite wants more than a checkout: point `VBASPLICE_CORPUS` at a directory of real packages, one directory per template with each revision of it below, and `tests/corpus.rs` fingerprints every package and compares each template's consecutive revisions module by module. A module both revisions hold fails the suite if its fingerprint moves for a reason other than an edit to its lines that are not `Attribute` lines, or the new `VB_Base` a form takes at every save. Modules added or removed, and references that changed, are counted, and the suite fails if a pair of revisions with no change made to the project does not keep its `fp2` project fingerprint. The report gives counts and ordinals, never names. The corpus is read and never written, and never enters this repository. Without the variable the suite skips.

```
VBASPLICE_CORPUS=/path/to/corpus cargo test --test corpus -- --nocapture
```

The same variable runs a second suite, which wants no layout. `tests/lint_corpus.rs` walks every package under the directory, at any depth, and runs on every module's source every rule its package's host lets run, counting a module once however many packages hold it with the same `fp2` fingerprint. A rule about Excel is counted over the modules an Excel package holds. It reports the packages walked, those with a VBA project, the distinct modules, how many of them have code, how many are in an Excel package, and for each rule its findings and the modules with any. It fails on one thing: a source whose tokens do not concatenate back to it byte for byte. A finding fails nothing, and neither does a package that cannot be opened or a source that does not decode: each is counted. The report gives counts and ordinals, never names, and nothing is written. Without the variable the suite skips.

```
VBASPLICE_CORPUS=/path/to/corpus cargo test --test lint_corpus across_the_corpus -- --nocapture
```

Another suite asks a real Excel, through [`excel-oracle`](https://github.com/niko86/excel-oracle) (ADR-0002), and runs only by hand on a machine with Excel. Point `VBASPLICE_PROBE` at a directory holding one `.xlsm` per Excel, each saved by hand by that Excel and named for it, kept outside every repository. For each one, `tests/survey.rs` writes the eight variants of `tests/support/variant.rs` (#29's five, #47's two, then #53's one), and then a `put` row, the starting package with `Probe` made to return `"new"` by the library's own `replace_text` as `get`, edit, `put` would make it (#61), into a temporary directory, removed afterwards, and asks Excel through `ran` what `Probe` returns in the starting package and in each package written. It prints a row per package: the Excel that saved it, from the file's name; the Excel that opened it, from `VBASPLICE_OPENED_BY`, named the same way (`mac-16.115.3`, say), or the operating system when that is unset; the variant, `original` for the starting package itself and `put` for `put`'s own write; the verdict; and what `Probe` returned, or `failed:` and what Excel showed instead. A package Excel would not open clean shows its verdict and no `Probe` value, and a variant the writer refused, or a `put` the library refused, shows that it was not written, and why. It reports and asserts nothing about what Excel did. An oracle that cannot answer gives a row that says `no answer`, unless `EXCEL_ORACLE=require` makes it a failure. The packages in the directory are never committed, because Excel saved them. The survey is ignored, so an ordinary `cargo test` never starts Excel, and without the variable it skips. On a Mac the terminal that runs it needs Accessibility permission, as the crate's README says.

```
VBASPLICE_PROBE=/path/to/probe VBASPLICE_OPENED_BY=mac-16.115.3 EXCEL_ORACLE=require cargo test --test survey -- --ignored --nocapture --test-threads=1
```

On Windows, `scripts/windows-proof.ps1` walks the person at the machine, stage by stage, through `excel-oracle`'s proof of `ran` (#46) and then this survey (#37). It keeps every package and log outside every repository, and posts nothing. From a checkout, in PowerShell:

```
powershell -ExecutionPolicy Bypass -File scripts\windows-proof.ps1
```

## Licence

MIT. See `LICENSE`.
