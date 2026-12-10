# Our own MS-OVBA code over `cfb`, not the `ovba` crate

vbasplice reads VBA projects with its own [MS-OVBA] decompressor and `dir` record walker, written on top of the `cfb` crate pinned at `=0.17.0`. It does not use `ovba`. `ovba` 0.7.1 is read-only, has had no release since 2024-12-22, and pins `cfb` 0.10. It looks up module streams by their MBCS name only, and it exposes none of the stream and record positions a later write will need. Our own code is a few hundred lines, all of it specified by [MS-OVBA] 2.3.4.2 and 2.4.1. `cfb` is pinned exactly because the future write path depends on how it behaves in place, which the feasibility probe measured on 0.17.0 (`docs/research/2026-12-10-vbasplice.md`, §6). This is the same choice as xlsplice's own XML code over `roxmltree` and `zip`.

## Considered options

- `ovba` 0.7.1: rejected for the reasons above.
- The 2025 fork of `ovba`: rejected. Its write keeps the p-code and leaves `dir` and `_VBA_PROJECT` alone, which is a stomp.
