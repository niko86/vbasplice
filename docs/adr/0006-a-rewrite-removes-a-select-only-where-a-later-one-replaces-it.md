# A rewrite removes a select only where a later one replaces it, in a straight line

The first rewrites (#78) remove a `.Select` or a sheet's `.Activate` and address the range directly: `select-then-selection` and `activate-then-unqualified`. Removing one changes state that code outside the two statements can see: the selection, the active cell, the active sheet, the selection a sheet remembers, and the events Excel fires when they change. A rewrite is reasoned about one statement at a time, with no expression parser and no call graph. So we decided that a rewrite removes a select or an activation only where all of these hold:

- **A later one of its kind replaces it, in the same procedure.** The last range selection and the last sheet activation of each procedure stay, so the procedure leaves behind the state it always did, for its caller and for the user. Their findings are refused as `kept-last`. A range selection is replaced by a later range selection or sheet activation. A sheet activation is replaced only by a later sheet activation.
- **Control runs straight from it to the one that replaces it.** The stretch between them holds:
  - no loop's opening or closing statement;
  - no line label, `GoTo`, `GoSub`, `Return`, `Resume`, `Exit` or `End`;
  - no block or single-line `If`, and no `Select Case`;
  - no conditional compilation line;
  - for a range selection, no sheet activation, since a sheet remembers its selection.
- **Nothing in the stretch can read what it set.** The stretch names no procedure the project declares, and holds no `Application.Run`, `CallByName` or `RaiseEvent`. It reads no active state the rewrite does not qualify. No `On Error Resume Next` is in force at it.
- **No handler can see it go.** The project has no selection or sheet-activation event handler.

Each refused finding carries a frozen reason id, so the corpus count says which condition costs the most.

## Considered options

- **Remove every select and document that the end state differs.** Rejected. What a procedure leaves selected is what the user sees and what its caller may read next. Neither is visible from inside the procedure. It would also make Excel fire no `SelectionChange` where it fired one before.
- **Follow calls with a call graph across the project.** Rejected for now. It needs an expression parser to find calls inside expressions, and calls are rare in the code measured (about 71 bare-name call statements over 494 distinct modules). Refusing on a procedure's name catches a call in an expression too, and over-refuses only where a variable shares a procedure's name.
- **Qualify the bare references behind a kept select as well.** Rejected. The select stays, and the timings on #78 put the cost in the select itself. The source would grow for no speed.

## Consequences

- A procedure that selects or activates once is not sped up by these rewrites. The `kept-last` count says how many such findings there are.
- Loosening any condition changes which code is rewritten, so it is a new decision. It needs a new proof in Excel, as the first ones had (#78, #95: a `Workbook_Open` handler runs the macro, as written in one package and rewritten in another, and the oracle's `ran` reads back the workbook state each leaves: every sheet's cells, the active sheet and each sheet's selection).
