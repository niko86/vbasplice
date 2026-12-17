# A rewrite removes a select only where a later one replaces it, in a straight line

The first rewrites (#78) remove a `.Select` or a sheet's `.Activate` and address the range directly: `select-then-selection` and `activate-then-unqualified`. Removing one changes state that code outside the two statements can see: the selection, the active cell, the active sheet, the selection a sheet remembers, and the events Excel fires when they change. A rewrite is reasoned about one statement at a time, with no expression parser and no call graph. So we decided that a rewrite removes a select or an activation only where all of these hold:

- **A later one of its kind replaces it, in the same procedure.** The last range selection and the last sheet activation of each procedure stay, so the procedure leaves behind the state it always did, for its caller and for the user. Their findings are refused as `kept-last`. A range selection is replaced only by a later range selection, with no sheet activation between them: a sheet remembers its selection, so a select removed before a hop would change what the sheet it left has selected. A sheet activation is replaced only by a later sheet activation.
- **Control runs straight from it to the one that replaces it.** The stretch between them holds:
  - no loop's opening or closing statement;
  - no line label, `GoTo`, `GoSub`, `Return`, `Resume`, `Exit` or `End`;
  - no block or single-line `If`, and no `Select Case`;
  - no conditional compilation line.
- **For a range selection, no sheet is activated before the select that replaces it**, since a sheet remembers its selection. That finding is refused as `sheet-activation`, an id of its own, tried after every other condition, so its count is the findings a later loosening of that one condition could reach.
- **Nothing in the stretch can read what it set.** The stretch names no procedure the project declares, and holds no `Application.Run`, `CallByName` or `RaiseEvent`. It reads no active state the rewrite does not qualify. No `On Error Resume Next` is in force at it.
- **No handler can see it go.** The project has no selection or sheet-activation event handler. ADR-0007 narrows this to the handlers of the events each rewrite can stop.
- **It is in no document module.** In a worksheet's own module a bare `Range(…)`, `Cells(…)`, `Rows(…)` or `Columns(…)` names that worksheet, not the active one, so prefixing another sheet onto it changes which cells are written; and a project's `dir` stream does not tell a worksheet's module from the workbook's. Every finding in a document module is refused as `document-module`.
- **For a sheet activation, the sheet is named the same wherever it is written, and nothing between reads or moves the active sheet unseen.** The sheet is `Sheets(…)` or `Worksheets(…)` with one literal argument, however qualified, or the finding is refused as `unsupported-sheet`. Between it and the activation that replaces it nothing is selected or activated, no workbook is opened or activated, and no sheet is added, copied, moved, deleted or renamed, since each of these can change the active sheet or what the literal names; otherwise the finding is refused as `active-state-read`.
- **What it selects is seen to be a range that names the same cells wherever it is written.** `Selection` after a sheet's select is a range on that sheet, and after a shape's select it is a drawing object, so what is selected must end in a range's member, such as `Range(…)`, `Cells(…)`, `Offset(…)` or `EntireRow`. It names no active state, uses no variable assigned before the select that replaces it, and is no `UsedRange` or `CurrentRegion`, which a write beside them can grow. Otherwise the finding is refused as `unstable-range`. ADR-0008 narrows this to a single cell, named through its merged area, since Excel widens a select of several cells over any merged area it partly covers.

`select-then-activecell` (#78's `activecell-write`) removes its select under these same conditions: it is the same rewrite, which also turns a statement beginning `ActiveCell` into one beginning with the range selected, where that range is a single cell. ADR-0008 has the statement begin with that cell's merged area instead.

Each refused finding carries a frozen reason id, so the corpus count says which condition costs the most.

## Considered options

- **Remove every select and document that the end state differs.** Rejected. What a procedure leaves selected is what the user sees and what its caller may read next. Neither is visible from inside the procedure. It would also make Excel fire no `SelectionChange` where it fired one before.
- **Follow calls with a call graph across the project.** Rejected for now. It needs an expression parser to find calls inside expressions, and calls are rare in the code measured (about 71 bare-name call statements over 494 distinct modules). Refusing on a procedure's name catches a call in an expression too, and over-refuses only where a variable shares a procedure's name.
- **Qualify the bare references behind a kept select as well.** Rejected. The select stays, and the timings on #78 put the cost in the select itself. The source would grow for no speed.

## Consequences

- A procedure that selects or activates once is not sped up by these rewrites. The `kept-last` count says how many such findings there are.
- A select that would have failed, such as a range's select on a sheet that is not active, is removed all the same, so the code after it runs where it used to stop with error 1004, or jump to an `On Error GoTo` handler. A rewrite differs from the original there only where the original fails at that line.
- Loosening any condition changes which code is rewritten, so it is a new decision. It needs a new proof in Excel, as the first ones had (#78, #95: a `Workbook_Open` handler runs the macro, as written in one package and rewritten in another, and the oracle's `ran` reads back the workbook state each leaves: every sheet's cells, the active sheet and each sheet's selection).
