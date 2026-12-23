# Excel is asked through a shared oracle crate

Only a real Excel can say whether it opens a package clean and which code it then runs. vbasplice needs that answer now, for #29's survey, and for good once #12's writes exist. xlsplice already has an oracle that drives Excel on a Mac (AppleScript and System Events) and on Windows (PowerShell and COM). It is test-support code inside xlsplice, so no other crate can depend on it. We decided to move that harness into a crate of its own, `excel-oracle`, in a public repository. Both tools depend on it as a git dev-dependency pinned by `rev`, because the oracle's behaviour is part of what a verdict means.

What moves is the harness: the verdict (clean, repair, unavailable), the questions asked after a clean open (`protection`, and `ran`, which runs a named function and answers what it returned or why Excel could not run it), and xlsplice's ADR-0006, which explains how Excel is driven. What stays is each tool's cases, beside the writer they judge. A vbasplice case builds its packages in the same test that hands them to Excel. The variables become `EXCEL_ORACLE=require` and `EXCEL_ORACLE_TRACE`.

*The crate was renamed `office-oracle` on 2026-12-22, once it asked Word too, and the variables `OFFICE_ORACLE` and `OFFICE_ORACLE_TRACE`. The decision stands.*

## Considered options

- **Ask "which code ran" from xlsplice's oracle, and hand it vbasplice's packages through a directory outside both repositories.** Rejected. #12 would force the split later anyway, on top of a cross-repository arrangement built only for #29.
- **Copy the oracle into vbasplice.** Rejected. It is about 900 lines of hard-won knowledge of how Excel behaves when driven: a sandbox that wants files handed over, an Excel that wedges at no windows, a verdict that is only on the screen. Two copies would learn each new quirk separately and drift apart.

## Consequences

- There is a third repository to keep in step. A change to the oracle is a commit there and a `rev` bump in each tool.
- The crate uses only the standard library, so the Linux CI job in each tool builds it cheaply and never runs it: oracle cases are ignored tests, run by hand on a machine with Excel.
- The move is proved when xlsplice's oracle suite gives the same verdicts on a Mac as it did before the move.
