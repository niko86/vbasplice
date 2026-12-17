# A rewrite names a single cell's merged area at run time, and refuses a select of several cells

ADR-0006's select rewrites turn a statement on `Selection` or `ActiveCell` into one on the range selected, `X`. That holds only where selecting `X` makes `Selection` equal `X` and `ActiveCell` its first cell. A merged area breaks both (#110). Selecting any cell of a merged area selects all of it and makes its top-left cell the active cell. A select of several cells that covers part of a merged area is widened to cover all of it. In Excel for Mac, with `B2:C3` merged:

- `Range("C3").Select` then `ActiveCell.Value = 1` writes B2. `Range("C3").Value = 1` writes a cell hidden by the merged area, and the 1 is lost.
- `Range("B2").Select` or `Range("C3").Select` then `Selection.ClearContents` clears the merged area. `Range("B2").ClearContents` stops with error 1004, "We can't do that to a merged cell."
- `Range("A1:B5").Select` selects `$A$1:$C$5`. `Selection.Value = 1` then writes C1, C4 and C5, which `Range("A1:B5").Value = 1` does not.

Where the merged areas are can rarely be told from the package. 1,990 of the corpus's 1,997 Excel projects have a worksheet with a merged area. Every range selected by a rewritten finding is unqualified, so it lands on whichever sheet is active at run time. Each one that touches a merged area does so on some sheets of its package and not on others. Every `select-then-activecell` finding that touches no merged area the package shows is in a project whose source merges cells as it runs. So we decided:

- **Where `X` is a single cell, the rewrite names its merged area at run time:**
  - a statement beginning `Selection` comes to begin `X.MergeArea`;
  - a statement beginning `ActiveCell` comes to begin `X.MergeArea.Cells(1, 1)`;
  - `With Selection` becomes `With X.MergeArea`;
  - `With ActiveCell` becomes `With X.MergeArea.Cells(1, 1)`.

  A cell that is not merged is its own merged area, so the rewrite is the same whether or not the cell is merged, on any sheet, at any time. A single cell is #108's: `Range` with one A1 address, `Cells(a, b)`, or either followed by `.Offset(…)`.
- **Where `X` is not seen to be a single cell, the finding is refused as `not-single-cell`.** No expression names the range Excel widens a selection to. The id comes right after `unstable-range` in the order of refusals. It also takes #108's refusal of a statement on `ActiveCell` after a select that is not a single cell, which was `unstable-range`.

`lint`'s findings are unchanged.

## Considered options

- **Read the merged areas from the package's worksheets, and refuse a finding whose range touches one.** Rejected. The sheet a bare range lands on is known only at run time, and a sheet added or a workbook opened at run time carries merged areas the package never shows. Refusing wherever a merged area could touch would refuse nearly every finding: those that touch some sheet, and every `select-then-activecell` finding in a project that merges cells as it runs. It would also need a worksheet reader, and a VBA project given on its own has no worksheets.
- **Keep the plain `X` and document the gap.** Rejected. #110 holds to ADR-0006's bar: a rewrite leaves the same workbook state as the original, or it is not made.
- **Rewrite `ActiveCell` as `X.MergeArea(1)`.** Rejected as unproved. `X.MergeArea.Cells(1, 1)` is the form proved in Excel.

## Consequences

- Rewritten text grows by `.MergeArea` or `.MergeArea.Cells(1, 1)` at each statement that was on `Selection` or `ActiveCell`.
- About half of `select-then-selection`'s rewrites over the corpus select several cells, and are now refused as `not-single-cell`. `select-then-activecell` loses none: every finding it rewrote selects a single cell.
- That `X.MergeArea` stands for `Selection`, and `X.MergeArea.Cells(1, 1)` for `ActiveCell`, after a select of a single cell is a claim about Excel. A probe of #110 showed it equal for a merged area's top-left cell, another cell of a merged area and a cell that is not merged. The Excel proof holds it for each rule before release, as ADR-0006's conditions were held.
