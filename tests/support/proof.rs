//! The proof in Excel (#96): whether two macros leave the same workbook
//! state, asked of a real Excel through `office-oracle` (ADR-0002) as it is.
//!
//! A [`Case`] is a pair of macros, each a `Module1` source declaring `Macro`,
//! and whether the two must leave equal workbook states or unequal ones. For
//! each starting package in the directory [`DIRECTORY`] names (Excel-saved,
//! kept outside every repository, as the survey's are) and each side of each
//! case, [`write`] puts literal sources into its `ThisWorkbook`, `Sheet1` and
//! `Module1` with the library's own `replace_text`, after each module's own
//! `Attribute` lines, and the package goes into a temporary directory that
//! is removed afterwards. A case may add code to `ThisWorkbook`, after the
//! handler's own, and give `Sheet1`'s.
//!
//! The work is done in `Workbook_Open`, because a function run from a cell
//! formula, which is how the oracle runs one, cannot activate a sheet or
//! select anything. The handler names and clears the one sheet a starting
//! package has, adds the others the case needs, leaves `A1` selected on each
//! and the first active, runs `Macro`, reads the workbook state and keeps it
//! in `State`. [`STATE`], in `Module1`, only returns it; the oracle writes
//! that formula into a sheet of its own after the handler has run.
//!
//! The workbook state is one line of items joined by ` | `: `active` and the
//! active sheet's name; for each worksheet, `sheet`, its name, `selection`
//! and its selection's address; and after it, each cell of its used range
//! that holds a value or a formula: its address, its `Value2` and its
//! `Formula`. Text is always quoted, with `\` and `"` escaped and anything
//! outside printable ASCII written `\uXXXX`, so a line ending never splits
//! it, and an error value is `error` and its number, which no text can be.
//! Numbers are written by `Str`, which does not follow the locale. A state
//! the handler could not read is `!` and why. One longer than a cell can
//! return is refused that way too, rather than compared cut short.
//!
//! Nothing read from a starting package reaches the report but its stem: the
//! sheet is renamed and cleared before the macro runs, so the state holds
//! only what the case wrote.

#![allow(dead_code, reason = "each suite that includes this uses part of it")]

use std::fmt::Write as _;
use std::path::{Path, PathBuf};

use office_oracle::{Ran, Verdict};
use vbasplice::language::{ModuleKind, ProjectFacts};

/// The variable naming the directory the starting packages live in, as for
/// the survey. Unset says nothing about whether they are on the machine.
pub const DIRECTORY: &str = "VBASPLICE_PROBE";

/// The function in `Module1` the oracle runs: it returns the state the
/// handler kept.
pub const STATE: &str = "WorkbookState";

/// The two sides of a case, in the order of [`Proved::sides`].
pub const SIDES: [&str; 2] = ["written", "other"];

/// Whether a case's two sides must leave equal workbook states.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Expect {
    Equal,
    Unequal,
}

/// One pair of macros and what Excel must make of them.
#[derive(Debug, Clone, Copy)]
pub struct Case<'a> {
    /// In letters, digits and hyphens, as it goes into a file name.
    pub name: &'a str,
    /// The worksheets the handler leaves, in order, the first active. At
    /// least one.
    pub sheets: &'a [&'a str],
    /// `Module1`'s source as written, without its `Attribute` lines,
    /// declaring `Sub Macro()`.
    pub written: &'a str,
    /// The other side's `Module1`: for a rewrite, what `rewrite` gives for
    /// [`Case::written`].
    pub other: &'a str,
    /// `Sheet1`'s source on both sides, without its `Attribute` lines:
    /// `None` for [`SHEET1`], which holds nothing. `Sheet1` is the module of
    /// the first of [`Case::sheets`].
    pub sheet1: Option<&'a str>,
    /// Code added to `ThisWorkbook` on both sides, after the handler's own
    /// ([`this_workbook`]): `None` for nothing.
    pub this_workbook: Option<&'a str>,
    pub expect: Expect,
    /// Items both states must hold, as the state writes them, where the case
    /// shows that a part of the state is read. Empty for a rewrite's case.
    pub holds: &'a [&'a str],
}

/// What came of one side.
#[derive(Debug)]
pub enum Outcome {
    /// The side was not written, and why.
    NotWritten(String),
    /// What the oracle said, `None` where it gave no answer.
    Asked(Option<Result<Ran, Verdict>>),
}

/// One case asked of one starting package.
#[derive(Debug)]
pub struct Proved<'a> {
    /// The starting package's stem: which Excel saved it.
    pub saved_by: String,
    pub case: &'a Case<'a>,
    pub sides: [Outcome; 2],
}

/// Ask Excel about every case over every starting package, print the report,
/// and fail where a case did not hold. Absent [`DIRECTORY`] it skips before
/// writing or asking anything. With `OFFICE_ORACLE=require` the oracle itself
/// fails where it cannot answer; otherwise a side it cannot answer is a skip.
pub fn prove(cases: &[Case]) {
    let root = match probe(std::env::var(DIRECTORY).ok().as_deref()) {
        Ok(root) => root,
        Err(why) => {
            eprintln!("skipping: {why}");
            return;
        }
    };
    let scratch = Scratch::new("proof");
    let mut proved = Vec::new();
    for package in starting_packages(&root) {
        let saved_by = saved_by(&package);
        let bytes = std::fs::read(&package)
            .unwrap_or_else(|err| panic!("starting package {saved_by} could not be read: {err}"));
        for case in cases {
            let macros = [case.written, case.other];
            let sides = [0, 1].map(|n| {
                let sources = sources(case.sheets, case.this_workbook, case.sheet1, macros[n]);
                match write_sources(&bytes, &sources) {
                    Ok(written) => {
                        let path =
                            scratch.put(&written_name(&saved_by, case.name, SIDES[n]), &written);
                        Outcome::Asked(office_oracle::asked_ran(&path, STATE))
                    }
                    Err(why) => Outcome::NotWritten(why),
                }
            });
            proved.push(Proved {
                saved_by: saved_by.clone(),
                case,
                sides,
            });
        }
    }
    eprintln!("{}", report(&proved));
    let failed: Vec<String> = proved
        .iter()
        .filter_map(|proved| match compared(proved.case, &proved.sides) {
            Some(Err(why)) => Some(format!(
                "{} from {}: {why}",
                proved.case.name, proved.saved_by
            )),
            _ => None,
        })
        .collect();
    assert!(
        failed.is_empty(),
        "cases that did not hold:\n{}",
        failed.join("\n")
    );
}

/// The directory of starting packages, from what [`DIRECTORY`] is set to, or
/// why there is none and the proof is to skip.
pub fn probe(set: Option<&str>) -> Result<PathBuf, String> {
    match set.map(str::trim) {
        Some(set) if !set.is_empty() => Ok(PathBuf::from(set)),
        _ => Err(format!(
            "{DIRECTORY} is not set, so there are no starting packages"
        )),
    }
}

/// Every `.xlsm` directly in `directory`, in order of name, passing over
/// Excel's lock files (`~$`) and anything starting with a dot, as the survey
/// does. A directory that cannot be read is a broken setting, so it fails.
pub fn starting_packages(directory: &Path) -> Vec<PathBuf> {
    let entries = std::fs::read_dir(directory)
        .unwrap_or_else(|err| panic!("{DIRECTORY} must name a readable directory: {err}"));
    let mut packages: Vec<PathBuf> = entries
        .map(|entry| entry.expect("an entry of the probe directory").path())
        .filter(|path| {
            let name = path.file_name().unwrap_or_default().to_string_lossy();
            path.is_file()
                && !name.starts_with('.')
                && !name.starts_with("~$")
                && path
                    .extension()
                    .is_some_and(|extension| extension.eq_ignore_ascii_case("xlsm"))
        })
        .collect();
    packages.sort();
    packages
}

/// Which Excel saved `package`: its stem, which is how it was named.
pub fn saved_by(package: &Path) -> String {
    package
        .file_stem()
        .map(|stem| stem.to_string_lossy().into_owned())
        .unwrap_or_default()
}

/// The file one side is written to, in letters, digits, dots and hyphens,
/// so that the oracle can watch for it by name in a window title.
pub fn written_name(saved_by: &str, case: &str, side: &str) -> String {
    format!("{saved_by}-{case}-{side}.xlsm")
}

/// `ThisWorkbook`: the handler, with `{sheets}` for the case's sheet names.
const THIS_WORKBOOK: &str = r#"Option Explicit

' The workbook state Workbook_Open read, which WorkbookState in Module1 returns.
Public State As String

Private Sub Workbook_Open()
    On Error GoTo Failed
    Prepare
    On Error GoTo MacroFailed
    Module1.Macro
    On Error GoTo Failed
    State = StateNow()
    If Len(State) > 32767 Then State = "!the workbook state is " & Len(State) & " characters, more than a cell returns"
    Exit Sub
MacroFailed:
    State = "!the macro raised error " & Err.Number & ": " & Quoted(Err.Description)
    Exit Sub
Failed:
    State = "!the harness raised error " & Err.Number & ": " & Quoted(Err.Description)
End Sub

' The sheets the case needs, each with A1 selected, and the first active.
Private Sub Prepare()
    Dim names As Variant, i As Long
    names = Array({sheets})
    If Me.Sheets.Count <> 1 Then Err.Raise vbObjectError + 1, , "the starting package has " & Me.Sheets.Count & " sheets, not one"
    Me.Worksheets(1).Cells.Clear
    Me.Worksheets(1).Name = names(0)
    For i = 1 To UBound(names)
        Me.Worksheets.Add(After:=Me.Worksheets(Me.Worksheets.Count)).Name = names(i)
    Next
    For i = Me.Worksheets.Count To 1 Step -1
        Me.Worksheets(i).Activate
        Me.Worksheets(i).Range("A1").Select
    Next
End Sub

' The active sheet first, since reading a selection activates its sheet.
Private Function StateNow() As String
    Dim s As String, sheet As Worksheet, cell As Range
    s = "active " & Quoted(Me.ActiveSheet.Name)
    For Each sheet In Me.Worksheets
        sheet.Activate
        s = s & " | sheet " & Quoted(sheet.Name) & " selection "
        If TypeName(Selection) = "Range" Then s = s & Selection.Address Else s = s & "(" & TypeName(Selection) & ")"
        For Each cell In sheet.UsedRange.Cells
            If (Not IsEmpty(cell.Value2)) Or cell.Formula <> "" Then
                s = s & " | " & cell.Address(False, False) & " " & Shown(cell.Value2) & " " & Quoted(cell.Formula)
            End If
        Next
    Next
    StateNow = s
End Function

Private Function Shown(ByVal v As Variant) As String
    Dim code As Long
    If IsError(v) Then
        For code = 2000 To 2100
            If v = CVErr(code) Then Shown = "error " & code: Exit Function
        Next
        Shown = "error ?"
    ElseIf IsEmpty(v) Then
        Shown = "empty"
    ElseIf VarType(v) = vbString Then
        Shown = Quoted(v)
    ElseIf VarType(v) = vbBoolean Then
        If v Then Shown = "true" Else Shown = "false"
    Else
        Shown = Trim$(Str$(v))
    End If
End Function

Private Function Quoted(ByVal text As String) As String
    Dim i As Long, c As String, code As Long, out As String
    For i = 1 To Len(text)
        c = Mid$(text, i, 1)
        code = AscW(c) And &HFFFF&
        If c = """" Or c = "\" Then
            out = out & "\" & c
        ElseIf code < 32 Or code > 126 Then
            out = out & "\u" & Right$("000" & Hex$(code), 4)
        Else
            out = out & c
        End If
    Next
    Quoted = """" & out & """"
End Function
"#;

/// `Sheet1`, unless a case gives its own: nothing, so that nothing the
/// starting package held there runs.
pub const SHEET1: &str = "Option Explicit\n";

/// What follows the case's macro in `Module1`.
const STATE_FUNCTION: &str = "\nPublic Function WorkbookState() As String\n    \
                              WorkbookState = ThisWorkbook.State\nEnd Function\n";

/// One side of a case written into `starting`, a whole package: the handler
/// for `sheets` in `ThisWorkbook`, nothing in `Sheet1` ([`SHEET1`]), and
/// `macro_source` and [`STATE`] in `Module1`, as [`write_with_sheet1`]
/// writes them.
pub fn write(starting: &[u8], sheets: &[&str], macro_source: &str) -> Result<Vec<u8>, String> {
    write_with_sheet1(starting, sheets, SHEET1, macro_source)
}

/// One side of a case written into `starting`, a whole package: the handler
/// for `sheets` in `ThisWorkbook`, `sheet1` in `Sheet1`, and `macro_source`
/// and [`STATE`] in `Module1`. Each module keeps its own `Attribute` lines
/// and line ending, and takes its source through `replace_text`. A package
/// lacking one of the three is refused by the module's name, before
/// anything is written; whatever `replace_text` refuses is refused in its
/// words.
pub fn write_with_sheet1(
    starting: &[u8],
    sheets: &[&str],
    sheet1: &str,
    macro_source: &str,
) -> Result<Vec<u8>, String> {
    write_sources(starting, &sources(sheets, None, Some(sheet1), macro_source))
}

/// `ThisWorkbook` for `sheets`: the handler, and after it `added`.
pub fn this_workbook(sheets: &[&str], added: Option<&str>) -> String {
    let quoted: Vec<String> = sheets.iter().map(|sheet| format!("\"{sheet}\"")).collect();
    let handler = THIS_WORKBOOK.replace("{sheets}", &quoted.join(", "));
    match added {
        Some(added) => format!("{handler}\n{added}"),
        None => handler,
    }
}

/// The source one side writes into each module, with the module's kind:
/// `ThisWorkbook` for `sheets` with `added` after the handler, `sheet1` in
/// `Sheet1` ([`SHEET1`] for `None`), and `macro_source` and [`STATE`] in
/// `Module1`.
pub fn sources(
    sheets: &[&str],
    added: Option<&str>,
    sheet1: Option<&str>,
    macro_source: &str,
) -> [(&'static str, String, ModuleKind); 3] {
    [
        (
            "ThisWorkbook",
            this_workbook(sheets, added),
            ModuleKind::Document,
        ),
        (
            "Sheet1",
            sheet1.unwrap_or(SHEET1).to_owned(),
            ModuleKind::Document,
        ),
        (
            "Module1",
            format!("{macro_source}{STATE_FUNCTION}"),
            ModuleKind::Standard,
        ),
    ]
}

/// The facts of the project one side writes, read from its [`sources`] as
/// the `rewrite` verb reads them.
pub fn facts(sources: &[(&str, String, ModuleKind)]) -> ProjectFacts {
    ProjectFacts::of(
        sources
            .iter()
            .map(|(_, source, kind)| (source.as_str(), *kind)),
    )
}

/// `sources` written into `starting`, a whole package, as
/// [`write_with_sheet1`] writes them.
pub fn write_sources(
    starting: &[u8],
    sources: &[(&str, String, ModuleKind)],
) -> Result<Vec<u8>, String> {
    let headers = sources
        .iter()
        .map(|(module, _, _)| header(starting, module))
        .collect::<Result<Vec<_>, _>>()?;
    let mut package = starting.to_vec();
    for ((module, body, _), (header, ending)) in sources.iter().zip(headers) {
        let body = body.replace("\r\n", "\n").replace('\n', ending);
        let replaced = vbasplice::replace_text(&package, module, &format!("{header}{body}"))
            .map_err(|err| err.to_string())?;
        if let Some(bytes) = replaced.bytes {
            package = bytes;
        }
    }
    Ok(package)
}

/// The `Attribute` lines `module` starts with in `package`, with their line
/// endings, and the line ending it uses, judged by its first line.
fn header(package: &[u8], module: &str) -> Result<(String, &'static str), String> {
    let Ok(vbasplice::Opened::VbaProject(mut project)) = vbasplice::open(package) else {
        return Err("the starting package has no VBA project the library opens".to_owned());
    };
    let modules = project.modules().map_err(|err| err.to_string())?;
    let found = modules
        .find(module)
        .map_err(|_| format!("the starting package has no module {module}"))?;
    let text = modules
        .decode(&project.source(found).map_err(|err| err.to_string())?)
        .text;
    let ending = match text.find('\n') {
        Some(at) if at > 0 && text.as_bytes()[at - 1] == b'\r' => "\r\n",
        Some(_) => "\n",
        None => "\r\n",
    };
    let header: String = text
        .split_inclusive('\n')
        .take_while(|line| line.starts_with("Attribute "))
        .collect();
    Ok((header, ending))
}

/// A verdict as the report gives it.
fn label(verdict: &Verdict) -> String {
    match verdict {
        Verdict::Clean => "clean".to_owned(),
        Verdict::Repair(_) => "repair".to_owned(),
        Verdict::Unavailable(why) => format!("unavailable: {why}"),
    }
}

/// The workbook state a side left, or why it left none; `None` where the
/// oracle gave no answer. A state begins `active`; the handler's own failure
/// begins `!`; and an empty answer is a handler that never ran, which must
/// not pass for a state equal to another empty one.
pub fn state(outcome: &Outcome) -> Option<Result<&str, String>> {
    Some(match outcome {
        Outcome::NotWritten(why) => Err(format!("not written: {why}")),
        Outcome::Asked(None) => return None,
        Outcome::Asked(Some(Err(verdict))) => Err(label(verdict)),
        Outcome::Asked(Some(Ok(Ran::Failed(shown)))) => Err(format!("failed: {shown}")),
        Outcome::Asked(Some(Ok(Ran::Returned(said)))) => {
            if said.starts_with("active ") {
                Ok(said.as_str())
            } else if let Some(why) = said.strip_prefix('!') {
                Err(format!("failed: {why}"))
            } else if said.is_empty() {
                Err("failed: Workbook_Open left no workbook state".to_owned())
            } else {
                Err(format!("failed: {said:?} is not a workbook state"))
            }
        }
    })
}

/// A workbook state's items: split at ` | ` outside quotes, where a `\`
/// escapes the character after it.
pub fn items(state: &str) -> Vec<&str> {
    let mut items = Vec::new();
    let (mut start, mut quoted, mut escaped) = (0, false, false);
    for (at, c) in state.char_indices() {
        match c {
            _ if escaped => escaped = false,
            '\\' if quoted => escaped = true,
            '"' => quoted = !quoted,
            '|' if !quoted && state[..at].ends_with(' ') && state[at..].starts_with("| ") => {
                items.push(&state[start..at - 1]);
                start = at + 2;
            }
            _ => {}
        }
    }
    items.push(&state[start..]);
    items
}

/// Whether a case held: `None` where a side had no answer, and otherwise
/// what the two states came to, or why the case did not hold.
pub fn compared(case: &Case, sides: &[Outcome; 2]) -> Option<Result<&'static str, String>> {
    let [written, other] = [state(&sides[0])?, state(&sides[1])?];
    let states = match (written, other) {
        (Ok(written), Ok(other)) => [written, other],
        (written, _) => {
            let side = if written.is_err() { SIDES[0] } else { SIDES[1] };
            return Some(Err(format!(
                "not compared: the {side} side left no workbook state"
            )));
        }
    };
    for (side, state) in SIDES.iter().zip(states) {
        let held = items(state);
        if let Some(item) = case.holds.iter().find(|item| !held.contains(item)) {
            return Some(Err(format!("the {side} side lacks {item}")));
        }
    }
    Some(match (states[0] == states[1], case.expect) {
        (true, Expect::Equal) => Ok("equal, as expected"),
        (false, Expect::Unequal) => Ok("unequal, as expected"),
        (true, Expect::Unequal) => Err("equal, unequal expected".to_owned()),
        (false, Expect::Equal) => Err("unequal, equal expected".to_owned()),
    })
}

/// The columns of the report.
const HEADINGS: [&str; 5] = ["saved by", "case", "side", "workbook state", "compared"];

/// The report: how many cases held and how many sides the oracle answered,
/// then one row per case and side under [`HEADINGS`], the comparison on the
/// second side's row. Each column is as wide as its widest cell, and no line
/// ends in spaces.
pub fn report(proved: &[Proved]) -> String {
    let mut lines = vec![HEADINGS.map(str::to_owned)];
    let (mut held, mut answered) = (0, 0);
    for proved in proved {
        let compared = match compared(proved.case, &proved.sides) {
            Some(Ok(said)) => {
                held += 1;
                said.to_owned()
            }
            Some(Err(why)) => why,
            None => String::new(),
        };
        for (n, (side, outcome)) in SIDES.iter().zip(&proved.sides).enumerate() {
            answered += usize::from(matches!(outcome, Outcome::Asked(Some(_))));
            let state = match state(outcome) {
                Some(Ok(state)) => state.to_owned(),
                Some(Err(why)) => why,
                None => "no answer".to_owned(),
            };
            lines.push([
                proved.saved_by.clone(),
                proved.case.name.to_owned(),
                (*side).to_owned(),
                state,
                if n == 1 {
                    compared.clone()
                } else {
                    String::new()
                },
            ]);
        }
    }
    let mut widths = [0; 5];
    for line in &lines {
        for (width, cell) in widths.iter_mut().zip(line) {
            *width = (*width).max(cell.chars().count());
        }
    }
    let mut out = format!(
        "{held} of {} cases as expected, {answered} of {} sides answered:\n",
        proved.len(),
        proved.len() * 2
    );
    for line in &lines {
        let mut text = String::from(" ");
        for (cell, width) in line.iter().zip(widths) {
            let _ = write!(text, " {cell:<width$} ");
        }
        let _ = writeln!(out, "{}", text.trim_end());
    }
    out
}

/// A directory in the temporary directory, outside the repository, removed
/// when it is dropped, whatever happened before.
pub struct Scratch(pub PathBuf);

impl Scratch {
    pub fn new(name: &str) -> Self {
        let root =
            std::env::temp_dir().join(format!("vbasplice-proof-{name}-{}", std::process::id()));
        let _ = std::fs::remove_dir_all(&root);
        std::fs::create_dir_all(&root).unwrap();
        Scratch(root)
    }

    /// Write `bytes` to `path` under the directory, and say where.
    pub fn put(&self, path: &str, bytes: &[u8]) -> PathBuf {
        let path = self.0.join(path);
        std::fs::create_dir_all(path.parent().unwrap()).unwrap();
        std::fs::write(&path, bytes).unwrap();
        path
    }
}

impl Drop for Scratch {
    fn drop(&mut self) {
        let _ = std::fs::remove_dir_all(&self.0);
    }
}
