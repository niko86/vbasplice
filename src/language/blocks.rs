//! Blocks: which statements of a procedure are inside a loop.
//!
//! The reader knows the four loop forms and `With`: `While … Wend`
//! ([MS-VBAL] 5.4.2.2), `For … Next` (5.4.2.3), `For Each … Next` (5.4.2.4),
//! `Do … Loop` in all its forms (5.4.2.6) and `With … End With` (5.4.2.21).
//! `If`, `Select Case`, `Type` and `Enum` are flat statements. Each of the
//! words a block opens or closes with is reserved ([MS-VBAL] 3.3.5.2), so
//! one at the start of a statement is never a name.
//!
//! It gives one [`Place`] for each statement, in step with the statements,
//! and a rule asks a statement's place. A rule about what lies between two
//! statements can ask the places between them, and a mark a later rule needs
//! on a statement, such as that it opens or closes a loop, is a field here,
//! set where [`step`] already tells the two apart.

use std::ops::Range;

use super::statements::{self, Statement};
use super::tokens::{Kind, Token};

/// Where a statement stands among the blocks of its procedure.
#[derive(Debug, Clone, Copy, Default, PartialEq, Eq)]
pub(super) struct Place {
    /// How many loops the statement is inside. A loop's own opening and
    /// closing statements are outside it: `Do While` and `Loop Until` are
    /// where it is entered and left, and are inside only the loops around
    /// it. A statement outside any procedure is inside none.
    pub(super) loops: usize,
}

/// What a block is opened by.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
enum Block {
    For,
    Do,
    While,
    With,
}

/// One conditional compilation block being read ([MS-VBAL] 3.4.2): the
/// blocks that were open at its `#If`, and those its first branch left open,
/// once that branch has ended.
struct Conditional {
    before: Vec<Block>,
    first: Option<Vec<Block>>,
}

/// The place of each of `statements`, whose procedures are `procedures`.
///
/// A procedure is read on its own, so a loop left open at its end is open in
/// no other. A closing statement closes the nearest block of its kind that
/// is open, with whatever was opened inside that and never closed, and
/// closes nothing where none is: the source need not compile.
pub(super) fn read(statements: &[Statement<'_>], procedures: &[Range<usize>]) -> Vec<Place> {
    let mut places = vec![Place::default(); statements.len()];
    for procedure in procedures {
        let mut open: Vec<Block> = Vec::new();
        let mut conditionals: Vec<Conditional> = Vec::new();
        for at in procedure.clone() {
            let statement = &statements[at];
            for directive in statement.directives() {
                branch(directive, &mut open, &mut conditionals);
            }
            // The fewest loops open before, between and after the parts: an
            // opening statement is as deep as what comes before it, and a
            // closing one as what comes after.
            let mut loops = count(&open);
            for part in statement.parts() {
                step(part, &mut open);
                loops = loops.min(count(&open));
            }
            places[at] = Place { loops };
        }
    }
    places
}

/// How many of the blocks in `open` are loops.
fn count(open: &[Block]) -> usize {
    open.iter().filter(|&&block| block != Block::With).count()
}

/// What the conditional compilation line whose word is `directive` does to
/// the blocks open.
///
/// Conditional compilation is not evaluated, so every branch is code; but
/// only one branch is compiled, so each starts from the blocks open at the
/// `#If`, and after the `#End If` the blocks open are those the first branch
/// left open. That reads a loop opened once in each branch, and closed once
/// after the block, as the one loop it is.
fn branch(directive: &str, open: &mut Vec<Block>, conditionals: &mut Vec<Conditional>) {
    let is = |word: &str| directive.eq_ignore_ascii_case(word);
    if is("If") {
        conditionals.push(Conditional {
            before: open.clone(),
            first: None,
        });
    } else if is("ElseIf") || is("Else") {
        if let Some(conditional) = conditionals.last_mut() {
            conditional.first.get_or_insert_with(|| open.clone());
            open.clone_from(&conditional.before);
        }
    } else if (is("End") || is("EndIf"))
        && let Some(first) = conditionals.pop().and_then(|conditional| conditional.first)
    {
        *open = first;
    }
}

/// What `part`, a statement or what a single-line `If` runs, does to the
/// blocks open: opens one, closes some, or nothing.
fn step(part: &[Token<'_>], open: &mut Vec<Block>) {
    let Some(first) = part.first() else {
        return;
    };
    let starts = |keyword: &str| statements::is(first, keyword);
    if starts("For") {
        open.push(Block::For);
    } else if starts("Do") {
        open.push(Block::Do);
    } else if starts("While") {
        open.push(Block::While);
    } else if starts("With") {
        open.push(Block::With);
    } else if starts("Next") {
        // `Next j, i` closes a loop for each variable it names ([MS-VBAL]
        // 5.4.2.3), and `Next` alone closes one.
        for _ in 0..=commas(&part[1..]) {
            close(open, Block::For);
        }
    } else if starts("Loop") {
        close(open, Block::Do);
    } else if starts("Wend") {
        close(open, Block::While);
    } else if starts("End") && part.get(1).is_some_and(|word| statements::is(word, "With")) {
        close(open, Block::With);
    }
}

/// Closes the nearest `block` open, and what is open inside it.
fn close(open: &mut Vec<Block>, block: Block) {
    if let Some(at) = open.iter().rposition(|&opened| opened == block) {
        open.truncate(at);
    }
}

/// How many of `words` are a `,` outside any parentheses.
fn commas(words: &[Token<'_>]) -> usize {
    let mut depth = 0usize;
    let mut commas = 0;
    for word in words.iter().filter(|word| word.kind == Kind::Special) {
        match word.text {
            "(" => depth += 1,
            ")" => depth = depth.saturating_sub(1),
            "," if depth == 0 => commas += 1,
            _ => {}
        }
    }
    commas
}
