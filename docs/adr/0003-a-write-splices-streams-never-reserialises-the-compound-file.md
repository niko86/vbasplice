# A write splices streams and never re-serialises the compound file

A replace changes a handful of streams in a VBA project: the target module's stream, `dir`, `_VBA_PROJECT`, and the `__SRP_*` streams it removes. Every other stream stays byte-identical. The compound file is edited in place with `cfb` 0.17.0, under the strict open the readers already use, and whatever strict open refuses, the write refuses too. Nothing is repaired on the way through. The probe of 2026-12-10 (`docs/research/2026-12-10-vbasplice.md`, §6) measured this. Replacing one module stream left all but two sectors byte-identical in the larger samples, and in the mini stream it left the neighbouring streams' mini sectors alone. A container rewritten from its streams would lose that, and lose whatever layout the Office that saved it chose. One level up, the package does as xlsplice's ADR-0001 does: the VBA project part is the only zip entry rewritten, and every other entry is copied raw.

## Considered options

- **Rewrite the compound file from its streams**, with `cfb` or our own writer. Rejected. Every sector moves, so "everything not targeted stays byte-identical" would stop being checkable at the container level.

## Consequences

- **A compressed stream that is touched changes whole.** The spec's compressor does not reproduce Office's bytes (§6), so an untouched module is never recompressed. Its stream is left as it is.
- **Setting the target's `MODULEOFFSET` to 0 rewrites all of `dir`**, which is decompressed, patched and recompressed.
- **No chunk is written raw.** Excel for Mac refuses a raw chunk that follows the spec exactly (#47). A write whose new source, or whose `dir`, would compress to a raw chunk is refused rather than written.
- **Freed sectors keep their old bytes**, including the dropped p-code. Clearing them would mean rewriting the container, which this decision rules out. If that is ever wanted, it is a separate, explicit operation.
- `cfb` stays pinned exactly (ADR-0001), because the write depends on how it behaves in place.
