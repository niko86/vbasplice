# A rewrite is refused only by a handler of an event it can stop

ADR-0006 refuses every rewrite in a project that holds a selection or sheet-activation event handler. That is the largest single refusal over real packages: 760 `select-then-selection` findings and 366 `activate-then-unqualified` findings (#95). But a rewrite removes one kind of statement, and that statement fires only some events. A range's select never changes which sheet is active, so it fires no sheet's `Activate` or `Deactivate`. A sheet's activation changes no sheet's selection, so it fires no `SelectionChange`. So we decided that each rewrite is refused only by a handler of an event it could stop firing:

- `select-then-selection` is refused by a handler of a selection change: `Worksheet_SelectionChange`, `Workbook_SheetSelectionChange`, the `SheetSelectionChange` of an application or workbook declared `WithEvents`, the `SelectionChange` of a worksheet declared `WithEvents`, or a chart sheet's `Chart_Select`.
- `activate-then-unqualified` is refused by a handler of a sheet's activation: `Worksheet_Activate` or `Worksheet_Deactivate`, `Workbook_SheetActivate` or `Workbook_SheetDeactivate`, the `SheetActivate` or `SheetDeactivate` of an application or workbook declared `WithEvents`, the `Activate` or `Deactivate` of a worksheet declared `WithEvents`, and a chart sheet's `Chart_Activate` or `Chart_Deactivate`.
- A procedure is a handler only where Excel can run it. `Worksheet_`, `Workbook_` and `Chart_` handlers must be in a document module. An `<object>_` handler must be in a class or document module that declares the object `WithEvents`. Where the object's type is not `Application`, `Workbook` or `Worksheet`, or cannot be read, the handler counts. A procedure in a standard module never counts, whatever its name.
- The workbook's own `Workbook_Activate` and `Workbook_Deactivate`, and a form's `UserForm_Activate` and `UserForm_Deactivate`, refuse nothing. They fire when the workbook's window or the form is activated, not a sheet.

The refusal keeps its id, `event-handler`. Its sentence says that the project handles an event this rewrite would stop firing.

## Considered options

- **Lift the refusal while `Application.EnableEvents = False` is in force.** Rejected for now. 68 of 125 distinct projects in the corpus set it somewhere, but none in a procedure holding a refused finding, so it frees nothing there.
- **Refuse a select only where it lands on the handler's own sheet.** Rejected for now. A `Worksheet_SelectionChange` fires only for its own sheet, but which sheet a bare select lands on can be told only after a straight-line activation of a named sheet, and naming the sheet needs the package's sheet map. Over the corpus it frees 174 findings and rewrites 2 more: most of the rest then stop at a workbook's activation between the two selects.
- **Refuse an activation only where its own sheet holds an activation handler.** Rejected for now: the corpus holds no sheet-activation handler at all.

## Consequences

- Over the corpus, `activate-then-unqualified` goes from 26 rewritten findings to 77, and `select-then-selection` is unchanged: every one of its 760 refusals is in a project with a real `Worksheet_SelectionChange`.
- That a range's select fires no `Activate` and a sheet's activation fires no `SelectionChange` is a claim about Excel. It is proved in Excel, as ADR-0006's conditions were, before the narrowing is released: a handler of each kind beside the rewrite that cannot fire it must leave equal workbook states, and a handler beside the rewrite that can fire it must be refused.
