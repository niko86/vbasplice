# Our own VBA tokenizer from [MS-VBAL], not vb6parse

vbasplice tokenizes VBA with its own code, written from the lexical grammar in [MS-VBAL] section 3. It does not use `vb6parse`, the one Rust crate that reads the language. We probed `vb6parse` 1.2.4 on 2026-12-15. Its tokens are lossless: slices of the input that concatenate back to it byte for byte, with CRLF and LF kept apart, which is what a later rewrite needs. What ruled it out is above the tokens and around the crate:

- Its tree took `Dim s As String: s = "x" : Dim d As Date` as one `Dim` statement. Statement boundaries are what every rule stands on.
- It read the `LongLong` literal `5^` as `5` and an exponent operator that swallowed the line ending, and reported no error. It targets VB6, and VBA7 is what Office writes.
- It brings 125 crates with it, `image` among them, with no feature to leave them out. vbasplice has a handful.

This is ADR-0001's choice again: the part we need is small and specified, and the library's shape is not ours.

## Considered options

- **`vb6parse` for tokens only, with our own statements on top.** Rejected. The `5^` misreading is in the tokens, and the dependency weight is the same whichever part is used.
- **A tree-sitter or ANTLR grammar.** Rejected. Each needs a generator or a C toolchain in the build, and the grammars found were either GPL-3, derived from Rubberduck's, or carried no statement of where they came from.

## Consequences

- Other tools are consulted for behaviour only: xlflow (MIT) for how a command-line linter names and reports its rules, Rubberduck (GPL-3) for what its inspections look for. No code or grammar is copied from either.
- The tokenizer holds the property `vb6parse` showed is worth having: its tokens concatenate back to the source, byte for byte. A test holds it over the fixtures and, where there is one, the corpus.
