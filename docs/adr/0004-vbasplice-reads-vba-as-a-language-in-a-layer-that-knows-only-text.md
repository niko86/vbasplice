# vbasplice reads VBA as a language, in a layer that knows only text

Until #78 vbasplice treated a module's source as bytes to fetch, hash and replace. #78 asks it to say what is wrong with the code, which means reading VBA as a language: tokens, statements, procedures. We decided to do that inside vbasplice, in a layer that takes a source as text and gives back findings. That layer never sees a package, a VBA project or a stream, and `tests/layering.rs` holds it to that. Its primary source is [MS-VBAL], as [MS-OVBA] is the container code's.

A rule says whether it is about the language or about one host's object model. A package of another host gets only the language rules, and the answer names the rules that were not run.

## Considered options

- **A separate tool that reads what `get` prints.** Rejected. A caller would meet two JSON envelopes, two sets of exit codes and two releases for what is one job: look at a package's macros. The text-only boundary keeps the cost of lifting the layer out later small, should that be wanted.
- **Refuse packages that are not Excel's.** Rejected. A missing `Option Explicit` is the same finding in Word as in Excel.
- **Run every rule on every package.** Rejected. `Selection` in Word is not Excel's `Selection`, and a rule written for one would report falsely on the other.

## Consequences

- The glossary's statement of what vbasplice is for widens from seeing, fingerprinting and replacing to include judging a source.
- The layer can be tested with plain strings, with no fixture package built around them.
- A rule that needs to know something outside the source, such as which sheets exist, cannot be written in this layer.
