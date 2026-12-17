//! The rewrite: a source with each finding of the rules wanted either
//! rewritten or refused, for a reason whose id does not change.
//!
//! A rewrite is a set of edits, each a byte range of the source and what
//! takes its place, applied once and never overlapping. No token is
//! rendered again, so every byte outside the rewritten statements is the
//! source's own. When a finding may be rewritten is ADR-0006: the rule's own
//! rewrite says which of its conditions fails.
//!
//! The layer is told facts about the project beside the source, as plain
//! values ([`ProjectFacts`]): it still knows only text (ADR-0004).

use std::ops::Range;

use super::statements::{self, Statement};
use super::then;
use super::tokens::{self, Kind, Token};
use super::{Finding, Host, Rule, activate, select};

/// Why a finding was not rewritten. The ids are frozen once released.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub enum Refusal {
    /// Nothing later in the procedure replaces what the statement selects or
    /// activates.
    KeptLast,
    /// Control does not run straight to the statement that replaces it.
    ControlFlow,
    /// Code elsewhere could run between, and see what it selected.
    Call,
    /// An `On Error Resume Next` is in force between.
    ResumeNextInForce,
    /// The project handles an event that the rewrite would stop firing.
    EventHandler,
    /// Something between reads active state the rewrite does not qualify.
    ActiveStateRead,
    /// What is selected is not seen to be a range that stays the same cells.
    UnstableRange,
    /// What is selected is not seen to be a single cell, so Excel may widen
    /// the selection over a merged area (ADR-0008).
    NotSingleCell,
    /// The sheet is not one the rewrite can name wherever it is written.
    UnsupportedSheet,
    /// The source is a document module's, where a bare reference may name
    /// the module's own sheet.
    DocumentModule,
    /// A sheet's activation, or a select of what may be a sheet, stands
    /// between a range's select and the one that replaces it.
    SheetActivation,
}

impl Refusal {
    /// Every refusal, in the order a rewrite tries its conditions.
    pub const ALL: [Refusal; 11] = [
        Refusal::KeptLast,
        Refusal::ControlFlow,
        Refusal::Call,
        Refusal::ResumeNextInForce,
        Refusal::EventHandler,
        Refusal::ActiveStateRead,
        Refusal::UnstableRange,
        Refusal::NotSingleCell,
        Refusal::UnsupportedSheet,
        Refusal::DocumentModule,
        Refusal::SheetActivation,
    ];

    /// The refusal's id, frozen once released.
    pub fn id(self) -> &'static str {
        match self {
            Refusal::KeptLast => "kept-last",
            Refusal::ControlFlow => "control-flow",
            Refusal::Call => "call",
            Refusal::ResumeNextInForce => "resume-next-in-force",
            Refusal::EventHandler => "event-handler",
            Refusal::ActiveStateRead => "active-state-read",
            Refusal::UnstableRange => "unstable-range",
            Refusal::NotSingleCell => "not-single-cell",
            Refusal::UnsupportedSheet => "unsupported-sheet",
            Refusal::DocumentModule => "document-module",
            Refusal::SheetActivation => "sheet-activation",
        }
    }

    /// What the refusal says: one sentence, fixed, that never quotes the
    /// source.
    pub fn sentence(self) -> &'static str {
        match self {
            Refusal::KeptLast => {
                "Nothing later in the procedure replaces what this statement selects or \
                 activates, so it is kept: it is what the procedure leaves behind."
            }
            Refusal::ControlFlow => {
                "Control does not run straight from this statement to the one that replaces \
                 it: a loop's edge, a label, a jump, an If, a Select Case or a conditional \
                 compilation line stands between them."
            }
            Refusal::Call => {
                "Between this statement and the one that replaces it, a procedure of the \
                 project is named, or Application.Run, CallByName or RaiseEvent is used, so \
                 code elsewhere could see what it selected."
            }
            Refusal::ResumeNextInForce => {
                "An On Error Resume Next is in force between this statement and the one \
                 that replaces it, so a statement that failed silently could start doing \
                 something."
            }
            Refusal::EventHandler => {
                "The project handles an event that this rewrite would stop firing: a \
                 selection change, where a select is removed, or a sheet's activation or \
                 deactivation, where an activation is removed."
            }
            Refusal::ActiveStateRead => {
                "Something between this statement and the one that replaces it reads the \
                 selection, the active cell, the active sheet or the active window, which \
                 the rewrite would leave elsewhere."
            }
            Refusal::UnstableRange => {
                "What is selected is not seen to be a range that means the same cells \
                 wherever it is written: it reads the active state or a variable assigned \
                 before the next selection, or it may be no range at all."
            }
            Refusal::NotSingleCell => {
                "What is selected is not seen to be a single cell, and Excel widens a \
                 selection of several cells over any merged area it partly covers, so no \
                 range written in its place is sure to be the cells selected."
            }
            Refusal::UnsupportedSheet => {
                "The sheet is not given by Sheets(...) or Worksheets(...) with one literal \
                 argument, so written elsewhere it could name another sheet."
            }
            Refusal::DocumentModule => {
                "The module belongs to a sheet or to the workbook, where a bare Range, Cells, \
                 Rows or Columns can name the module's own sheet and not the active one, so \
                 nothing in it is rewritten."
            }
            Refusal::SheetActivation => {
                "A sheet is selected or activated, or something that may be a sheet is \
                 selected, between this statement and the one that replaces it, and a sheet \
                 remembers its selection."
            }
        }
    }
}

/// What a rewrite is told about the project its source belongs to: plain
/// facts, gathered from every module's source by whoever reads them.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub struct ProjectFacts {
    /// The name of every procedure the project declares, in every module,
    /// the one rewritten included, without its type suffix.
    pub procedures: Vec<String>,
    /// Whether the project holds a handler of a selection change, which a
    /// removed range select could stop firing: see [`ProjectFacts::of`].
    pub handles_selection_change: bool,
    /// Whether the project holds a handler of a sheet's activation or
    /// deactivation, which a removed sheet activation could stop firing:
    /// see [`ProjectFacts::of`].
    pub handles_sheet_activation: bool,
}

/// An event a removed statement could stop firing.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum Event {
    /// A sheet's selection changes: a removed range select could stop it.
    SelectionChange,
    /// A sheet is activated or deactivated: a removed sheet activation
    /// could stop it.
    SheetActivation,
}

/// The handlers Excel runs in a document module, by name: a worksheet's own,
/// the workbook's for any of its sheets, and a chart sheet's own.
const DOCUMENT_HANDLERS: [(&str, Event); 9] = [
    ("Worksheet_SelectionChange", Event::SelectionChange),
    ("Workbook_SheetSelectionChange", Event::SelectionChange),
    ("Chart_Select", Event::SelectionChange),
    ("Worksheet_Activate", Event::SheetActivation),
    ("Worksheet_Deactivate", Event::SheetActivation),
    ("Workbook_SheetActivate", Event::SheetActivation),
    ("Workbook_SheetDeactivate", Event::SheetActivation),
    ("Chart_Activate", Event::SheetActivation),
    ("Chart_Deactivate", Event::SheetActivation),
];

/// Handlers that never count, whatever declares them: the workbook's own
/// activation and a form's fire for the workbook's window or the form, not
/// for a sheet.
const NEVER_HANDLERS: [&str; 4] = [
    "Workbook_Activate",
    "Workbook_Deactivate",
    "UserForm_Activate",
    "UserForm_Deactivate",
];

/// The type an object is declared `WithEvents` as, as far as which of the
/// events it has.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum Declared {
    Application,
    Workbook,
    Worksheet,
    /// Any other type, or one that cannot be read: it is taken to have
    /// every event.
    Unread,
}

/// The types read by name, bare or after `Excel.`.
const DECLARED: [(&str, Declared); 3] = [
    ("Application", Declared::Application),
    ("Workbook", Declared::Workbook),
    ("Worksheet", Declared::Worksheet),
];

/// The events of an object declared `WithEvents` that count, by the name
/// after its `_`, with the types that have them. The `Activate` and
/// `Deactivate` of an application or a workbook are its own, not a sheet's.
const OBJECT_EVENTS: [(&str, Event, &[Declared]); 6] = [
    (
        "SheetSelectionChange",
        Event::SelectionChange,
        &[Declared::Application, Declared::Workbook],
    ),
    (
        "SheetActivate",
        Event::SheetActivation,
        &[Declared::Application, Declared::Workbook],
    ),
    (
        "SheetDeactivate",
        Event::SheetActivation,
        &[Declared::Application, Declared::Workbook],
    ),
    (
        "SelectionChange",
        Event::SelectionChange,
        &[Declared::Worksheet],
    ),
    ("Activate", Event::SheetActivation, &[Declared::Worksheet]),
    ("Deactivate", Event::SheetActivation, &[Declared::Worksheet]),
];

impl ProjectFacts {
    /// The facts of a project whose modules are `modules`, each its source
    /// and its kind.
    ///
    /// An event procedure is named for its object and its event, joined by
    /// `_` ([MS-VBAL] 5.3.1.10), and it is a handler only where Excel runs
    /// it (ADR-0007). Names are matched without regard to case.
    ///
    /// - In a standard module nothing counts, whatever its name.
    /// - `Workbook_Activate`, `Workbook_Deactivate`, `UserForm_Activate` and
    ///   `UserForm_Deactivate` never count.
    /// - In a document module, a sheet's, the workbook's or a chart sheet's
    ///   handler counts by its name ([`DOCUMENT_HANDLERS`]).
    /// - In a document or a class module, `<object>_<event>` counts where
    ///   the module declares `<object>` `WithEvents` with a type that has
    ///   the event ([`OBJECT_EVENTS`]); a type that cannot be read as an
    ///   `Application`, a `Workbook` or a `Worksheet` has every one.
    ///
    /// It misses a handler set up by name, outside the language, such as
    /// through an `OnKey` or `OnTime` string.
    pub fn of<'a>(modules: impl IntoIterator<Item = (&'a str, ModuleKind)>) -> ProjectFacts {
        let mut facts = ProjectFacts::default();
        for (source, kind) in modules {
            let tokens = tokens::tokenize(source);
            let statements = statements::read(&tokens);
            let objects = with_events(&statements);
            for procedure in statements::procedures(&statements) {
                let Some(name) = declared(&statements[procedure.start]) else {
                    continue;
                };
                match handled(name, kind, &objects) {
                    Some(Event::SelectionChange) => facts.handles_selection_change = true,
                    Some(Event::SheetActivation) => facts.handles_sheet_activation = true,
                    None => {}
                }
                facts.procedures.push(name.to_owned());
            }
        }
        facts
    }

    /// Whether `name` is a procedure's of the project: without regard to
    /// case ([MS-VBAL] 3.3.5) or to a type suffix.
    pub(super) fn declares(&self, name: &str) -> bool {
        let name = without_suffix(name);
        self.procedures
            .iter()
            .any(|declared| declared.eq_ignore_ascii_case(name))
    }
}

/// The name a procedure's declaration gives it, without its type suffix:
/// the word after `Sub` or `Function`, or after `Property` and its kind.
fn declared<'a>(declaration: &Statement<'a>) -> Option<&'a str> {
    let words = declaration.words();
    let at = words.iter().position(|word| {
        ["Sub", "Function", "Property"]
            .iter()
            .any(|keyword| statements::is(word, keyword))
    })?;
    let skip = match statements::is(&words[at], "Property") {
        true => 2,
        false => 1,
    };
    words
        .get(at + skip)
        .filter(|word| word.kind == Kind::Identifier)
        .map(|word| without_suffix(word.text))
}

/// The event a procedure named `name`, in a module of the kind `kind` that
/// declares `objects` `WithEvents`, handles of those a rewrite could stop
/// firing, if any: see [`ProjectFacts::of`].
fn handled(name: &str, kind: ModuleKind, objects: &[(&str, Declared)]) -> Option<Event> {
    let named = |known: &str| name.eq_ignore_ascii_case(known);
    if kind == ModuleKind::Standard || NEVER_HANDLERS.iter().any(|known| named(known)) {
        return None;
    }
    let document = DOCUMENT_HANDLERS
        .iter()
        .find(|(known, _)| kind == ModuleKind::Document && named(known))
        .map(|(_, event)| *event);
    document.or_else(|| {
        objects.iter().find_map(|(object, declared)| {
            // An object's name may hold a `_` itself, so its handler is
            // told by the object's whole name and not by the last `_`.
            let event = name
                .get(..object.len())
                .filter(|head| head.eq_ignore_ascii_case(object))
                .and_then(|_| name[object.len()..].strip_prefix('_'))?;
            OBJECT_EVENTS
                .iter()
                .find(|(known, _, types)| {
                    event.eq_ignore_ascii_case(known)
                        && (*declared == Declared::Unread || types.contains(declared))
                })
                .map(|(_, event, _)| *event)
        })
    })
}

/// Every object `statements` declare `WithEvents` ([MS-VBAL] 5.2.3.1), by
/// its name, with the type it is declared as. A declaration may stand
/// beside others in one `Dim`, `Private` or `Public` list, each after its
/// own `WithEvents`. VBA allows one only at a module's level, so where in
/// the source it stands is not looked at.
fn with_events<'a>(statements: &[Statement<'a>]) -> Vec<(&'a str, Declared)> {
    let mut objects = Vec::new();
    for statement in statements {
        let words = statement.words();
        for (at, word) in words.iter().enumerate() {
            let name = words
                .get(at + 1)
                .filter(|name| name.kind == Kind::Identifier);
            if let (true, Some(name)) = (statements::is(word, "WithEvents"), name) {
                objects.push((name.text, declared_as(&words[at + 2..])));
            }
        }
    }
    objects
}

/// The type `rest`, the words after an object's name in its declaration,
/// declare it as: `As` and a type, bare or after `Excel.`, up to a `,` or
/// the statement's end.
fn declared_as(rest: &[Token<'_>]) -> Declared {
    let end = rest
        .iter()
        .position(|word| then::special(word, ","))
        .unwrap_or(rest.len());
    let named = match &rest[..end] {
        [r#as, named] if statements::is(r#as, "As") => named,
        [r#as, library, dot, named]
            if statements::is(r#as, "As")
                && statements::is(library, "Excel")
                && then::special(dot, ".") =>
        {
            named
        }
        _ => return Declared::Unread,
    };
    DECLARED
        .iter()
        .find(|(known, _)| statements::is(named, known))
        .map_or(Declared::Unread, |(_, declared)| *declared)
}

/// `name` without the type suffix it may end in ([MS-VBAL] 3.3.5.3).
fn without_suffix(name: &str) -> &str {
    name.strip_suffix(['%', '&', '^', '!', '#', '@', '$'])
        .unwrap_or(name)
}

/// What became of one finding.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct Outcome {
    /// The finding, as `findings` gives it, in the source as it was given.
    pub finding: Finding,
    /// Why it was not rewritten, or `None` where it was.
    pub refusal: Option<Refusal>,
}

/// A source with the findings of the rules wanted rewritten.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Rewritten {
    /// The source, rewritten; the source as it was given where nothing was.
    pub source: String,
    /// Each finding of the rules wanted that have a rewrite, in the order
    /// `findings` gives them, with what became of it.
    pub outcomes: Vec<Outcome>,
    /// The rules wanted that were not run for want of their host, as
    /// `findings` names them.
    pub not_run: Vec<Rule>,
}

/// What kind of module a source is, as far as a rewrite needs to know: told
/// to the layer as a plain value by whoever reads the module, as the
/// project's facts are (ADR-0004).
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum ModuleKind {
    /// A module that belongs to a sheet or to the workbook. In a worksheet's
    /// own module a bare `Range(…)`, `Cells(…)`, `Rows(…)` or `Columns(…)`
    /// names that worksheet and not the active one, and a project's `dir`
    /// stream does not say which document module is a worksheet's. Excel
    /// runs the event handlers of its sheet or workbook here.
    Document,
    /// A class module, or a form's: one that can declare an object
    /// `WithEvents` and handle its events.
    Class,
    /// A standard module, where Excel runs no event handler.
    Standard,
}

/// The layer's rewrite entry point: `source`, a module of the kind `kind`,
/// with each finding of the rules in `rules` that have a rewrite either
/// rewritten or refused, where the source runs in `host` and belongs to a
/// project of which `project` is true.
///
/// A rule is run, or not run for want of its host, as [`findings`] decides:
/// those not run are named and their findings are not looked for. A rule
/// wanted that has no rewrite gives no outcome.
///
/// [`findings`]: super::findings
pub fn rewrite(
    source: &str,
    kind: ModuleKind,
    host: Option<Host>,
    rules: &[Rule],
    project: &ProjectFacts,
) -> Rewritten {
    let not_run = super::findings("", host, rules).not_run;
    let tokens = tokens::tokenize(source);
    let statements = statements::read(&tokens);
    let procedures = statements::procedures(&statements);
    let text = Text {
        source,
        tokens: &tokens,
    };
    let document = kind == ModuleKind::Document;
    let wanted = |rule: Rule| rules.contains(&rule) && !not_run.contains(&rule);
    let procedure = |at: usize| {
        procedures
            .iter()
            .find(|procedure| procedure.contains(&at))
            .expect("a finding is inside a procedure")
    };
    // Each finding with its edits, or why it is refused: select's first,
    // so that where edits meet it is an activation's finding that yields.
    let mut found: Vec<(Finding, Result<Vec<Edit<'_>>, Refusal>)> = Vec::new();
    if wanted(Rule::SelectThenSelection) {
        for at in then::select_then_selection_at(&statements, &procedures) {
            let done = select::rewrite(&text, &statements, procedure(at), at, project, document);
            found.push((finding(Rule::SelectThenSelection, &statements, at), done));
        }
    }
    // The same rewrite as `select-then-selection`'s: only where its stretch
    // begins differs, after a statement on `ActiveCell` (#108).
    if wanted(Rule::SelectThenActivecell) {
        for at in then::select_then_activecell_at(&statements, &procedures) {
            let done = select::rewrite(&text, &statements, procedure(at), at, project, document);
            found.push((finding(Rule::SelectThenActivecell, &statements, at), done));
        }
    }
    if wanted(Rule::ActivateThenUnqualified) {
        for at in then::activate_then_unqualified_at(&statements, &procedures) {
            let done = activate::rewrite(&text, &statements, procedure(at), at, project, document);
            found.push((
                finding(Rule::ActivateThenUnqualified, &statements, at),
                done,
            ));
        }
    }
    // No two findings' edits may meet: a source with edits that overlap
    // would be corrupt. Each rule refuses a statement that the other edits
    // (an activation's stretch holds no select and no `Selection`, and a
    // range's holds no sheet's activation), so none should; but where one
    // would, its finding is refused rather than written, as reading active
    // state, which is the only way the two could meet.
    let mut edits: Vec<Edit<'_>> = Vec::new();
    let mut outcomes = Vec::new();
    for (finding, done) in found {
        let refusal = match done {
            Ok(mine)
                if mine
                    .iter()
                    .any(|edit| edits.iter().any(|other| meet(edit, other))) =>
            {
                Some(Refusal::ActiveStateRead)
            }
            Ok(mine) => {
                edits.extend(mine);
                None
            }
            Err(refusal) => Some(refusal),
        };
        outcomes.push(Outcome { finding, refusal });
    }
    // As `findings` orders them: stable, so the order of the rules stays.
    outcomes.sort_by_key(|outcome| {
        let rule = Rule::ALL
            .iter()
            .position(|rule| *rule == outcome.finding.rule);
        (outcome.finding.first_line, outcome.finding.last_line, rule)
    });
    Rewritten {
        source: apply(source, edits),
        outcomes,
        not_run,
    }
}

/// The finding of `rule` whose first statement is `statements[at]`: a "then"
/// rule's, over it and the next.
fn finding(rule: Rule, statements: &[Statement<'_>], at: usize) -> Finding {
    Finding {
        rule,
        first_line: statements[at].first_line,
        last_line: statements[at + 1].last_line,
    }
}

/// Whether two edits meet: their spans overlap, or one puts text where the
/// other begins or inside it, so that the order the two are made in would
/// matter. An insertion where a deletion ends is after it, and meets
/// nothing.
fn meet(one: &Edit<'_>, other: &Edit<'_>) -> bool {
    let inside = |point: usize, edit: &Edit<'_>| edit.span.start <= point && point < edit.span.end;
    match (one.span.is_empty(), other.span.is_empty()) {
        (true, true) => one.span.start == other.span.start,
        (true, false) => inside(one.span.start, other),
        (false, true) => inside(other.span.start, one),
        (false, false) => one.span.start < other.span.end && other.span.start < one.span.end,
    }
}

/// One edit: a byte range of the source, and the text that takes its place,
/// which is a slice of the same source, a fixed text such as `.MergeArea`,
/// or nothing.
#[derive(Debug, Clone, PartialEq, Eq)]
pub(super) struct Edit<'a> {
    span: Range<usize>,
    text: &'a str,
}

/// `source` with `edits` made.
///
/// No two edits may overlap. A rewrite makes each finding's edits on its own
/// statements, and two findings share a statement only where one's select is
/// the other's replacing select; the first then edits that statement only
/// where it begins with `Selection`, and the second refuses such a select.
/// One that begins with `ActiveCell` and selects is a cursor walk, which the
/// first refuses.
/// Findings whose edits would meet are refused before this ([`meet`]). So an
/// overlap is a fault here, and is never written out. Edits that start at
/// one place are made in the order given: a finding's two insertions there,
/// the sheet and its `.`, stay in that order.
fn apply(source: &str, mut edits: Vec<Edit<'_>>) -> String {
    edits.sort_by_key(|edit| edit.span.start);
    let mut out = String::with_capacity(source.len());
    let mut at = 0;
    for edit in edits {
        assert!(edit.span.start >= at, "a rewrite's edits overlap");
        out.push_str(&source[at..edit.span.start]);
        out.push_str(edit.text);
        at = edit.span.end;
    }
    out.push_str(&source[at..]);
    out
}

/// A source and its tokens, for finding where a statement stands in the
/// bytes.
pub(super) struct Text<'s, 'a> {
    source: &'a str,
    tokens: &'s [Token<'a>],
}

impl<'a> Text<'_, 'a> {
    /// Where `token`, a slice of the source, starts in it.
    fn offset(&self, token: &Token<'a>) -> usize {
        token.text.as_ptr().addr() - self.source.as_ptr().addr()
    }

    /// The index of `token`, one of the source's, among the tokens.
    fn index(&self, token: &Token<'a>) -> usize {
        let offset = self.offset(token);
        self.tokens
            .partition_point(|other| self.offset(other) < offset)
    }

    /// Where the token at `index` starts, or the source's end past the last.
    fn start(&self, index: usize) -> usize {
        self.tokens
            .get(index)
            .map_or(self.source.len(), |token| self.offset(token))
    }

    /// The index of the first token from `from` on that is neither
    /// whitespace nor a line continuation, or the number of tokens.
    fn skip(&self, from: usize) -> usize {
        (from..self.tokens.len())
            .find(|&at| !blank(&self.tokens[at]))
            .unwrap_or(self.tokens.len())
    }

    /// The index of the last token before `before` that is neither
    /// whitespace nor a line continuation.
    fn skip_back(&self, before: usize) -> Option<usize> {
        (0..before).rev().find(|&at| !blank(&self.tokens[at]))
    }

    /// Whether the token at `index` is the special token `text`.
    fn special(&self, index: Option<usize>, text: &str) -> bool {
        index
            .and_then(|at| self.tokens.get(at))
            .is_some_and(|token| then::special(token, text))
    }

    /// The first and last token indices of `statement`'s words.
    fn ends(&self, statement: &Statement<'a>) -> (usize, usize) {
        let words = statement.words();
        (self.index(&words[0]), self.index(&words[words.len() - 1]))
    }

    /// Whether a `:` joins `statement` to one before it on its line.
    pub(super) fn joined_before(&self, statement: &Statement<'a>) -> bool {
        let (first, _) = self.ends(statement);
        self.special(self.skip_back(first), ":")
    }

    /// Whether `statement` is a line label ([MS-VBAL] 5.4.1.1): a name that
    /// begins its line, with a `:` after it. A name with a `:` after it
    /// further in is a call: it is read as a label only where the line
    /// begins with it, as VBA reads it.
    pub(super) fn label(&self, statement: &Statement<'a>) -> bool {
        let (first, last) = self.ends(statement);
        first == last
            && self.tokens[first].kind == Kind::Identifier
            && self.special(Some(self.skip(first + 1)), ":")
            && self
                .skip_back(first)
                .is_none_or(|at| self.tokens[at].kind == Kind::LineEnd)
    }

    /// The text of `words`, a run of one statement's words: from the first's
    /// start to the last's end, as the source has it, with any whitespace
    /// and line continuation between them.
    pub(super) fn of(&self, words: &[Token<'a>]) -> &'a str {
        let start = self.offset(&words[0]);
        let last = &words[words.len() - 1];
        &self.source[start..self.offset(last) + last.text.len()]
    }

    /// The edit that puts `text` in the place of `word`.
    pub(super) fn replace(&self, word: &Token<'a>, text: &'a str) -> Edit<'a> {
        let start = self.offset(word);
        Edit {
            span: start..start + word.text.len(),
            text,
        }
    }

    /// The edit that puts `text` just after `word`. Made with an edit that
    /// replaces `word`, it comes after that one, since it starts where that
    /// one ends.
    pub(super) fn append(&self, word: &Token<'a>, text: &'a str) -> Edit<'a> {
        let end = self.offset(word) + word.text.len();
        Edit {
            span: end..end,
            text,
        }
    }

    /// The edits that put `sheet` and `dot`, slices of the source, before
    /// `word`, in that order.
    pub(super) fn prefix(&self, word: &Token<'a>, sheet: &'a str, dot: &'a str) -> [Edit<'a>; 2] {
        let at = self.offset(word);
        [sheet, dot].map(|text| Edit { span: at..at, text })
    }

    /// The edit that deletes `statement`.
    ///
    /// - Joined to the next by a `:`, it goes with that `:` and the
    ///   whitespace after it.
    /// - Else, joined to one before by a `:`, it goes with that `:` and the
    ///   whitespace around it; whatever follows it stays.
    /// - Else, with a `'` comment after it, it goes with the whitespace
    ///   before the comment, which stays where the statement began.
    /// - Else it goes alone.
    ///
    /// Then, where what is left of its lines is whitespace, the lines go
    /// whole, each with its line ending: so a statement alone on its lines,
    /// continued or not, goes with them.
    pub(super) fn delete(&self, statement: &Statement<'a>) -> Edit<'a> {
        let (first, last) = self.ends(statement);
        let after = self.skip(last + 1);
        let before = self.skip_back(first);
        let (from, to) = if self.special(Some(after), ":") {
            (first, self.skip(after + 1))
        } else if self.special(before, ":") {
            let kept = before.and_then(|colon| self.skip_back(colon));
            (kept.map_or(0, |at| at + 1), last + 1)
        } else if self
            .tokens
            .get(after)
            .is_some_and(|token| token.kind == Kind::Comment)
        {
            (first, after)
        } else {
            (first, last + 1)
        };
        let line_end = |at: &usize| self.tokens[*at].kind == Kind::LineEnd;
        let line_start = (0..from).rev().find(line_end).map_or(0, |at| at + 1);
        let line_end = (to..self.tokens.len()).find(line_end);
        let whitespace = |range: Range<usize>| {
            self.tokens[range]
                .iter()
                .all(|token| token.kind == Kind::Whitespace)
        };
        let (from, to) = match whitespace(line_start..from)
            && whitespace(to..line_end.unwrap_or(self.tokens.len()))
        {
            true => (line_start, line_end.map_or(self.tokens.len(), |at| at + 1)),
            false => (from, to),
        };
        Edit {
            span: self.start(from)..self.start(to),
            text: "",
        }
    }
}

/// Whether `token` is whitespace or a line continuation, which stand between
/// the words of a line.
fn blank(token: &Token<'_>) -> bool {
    matches!(token.kind, Kind::Whitespace | Kind::Continuation)
}
