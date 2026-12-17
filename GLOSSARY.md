# vbasplice

A command-line tool that reads the VBA project inside an Office package without Office. It exists so that a caller can see and fingerprint a package's macros without opening Excel, replace a module's source without it, and be told what is slow or fragile in that source.

## Language

### Containers

**Package**:
One OOXML file: a zip container of parts, such as an `.xlsm`, `.xlsb`, `.docm` or `.pptm`. A package a test holds as bytes, with no file under it, is still a package.
_Avoid_: workbook, file, document

**VBA project**:
The compound file that holds a package's macros, reached from the package by a relationship. It can also be given on its own, outside any package.
_Avoid_: macro project, vbaProject.bin, project file

**Main document**:
The part a package's root names as its content, such as the workbook of an `.xlsm` or the document of a `.docm`. A package's VBA project is reached by relationship from its main document.
_Avoid_: main part, start part, officeDocument

**Encrypted package**:
A package encrypted with a password to open, which Office stores inside a compound file instead of as a zip. Its encryption covers the whole package, unlike a locked VBA project, which only the editor guards.
_Avoid_: protected package, password-protected file

**Legacy format**:
An Office file from before packages, such as an `.xls` or a `.doc`: one compound file holding the content, with the VBA project in a storage below its root. An `.xlsb` is binary but is a package, not a legacy format.
_Avoid_: binary format, old format, BIFF

### Modules

**Module**:
One named unit of VBA in a VBA project: procedural, class, document or designer. A document module belongs to a sheet or to the workbook, and a designer module belongs to a form.
_Avoid_: macro, component

**Module stream**:
The stream in a VBA project that holds one module's p-code followed by its source.
_Avoid_: module file

**Source**:
A module's text as the VBA project stores it, including the `Attribute` lines the editor hides.
_Avoid_: code, macro text

**P-code**:
The compiled form of a project's modules, which only the Office build that wrote it can use. The interoperable form is the source.
_Avoid_: performance cache, compiled code

**Locked**:
Said of a VBA project that the editor will not show without a password. The lock belongs to the editor: the source is stored unencrypted either way. A project can have a password and not be locked, when the password guards only its properties.
_Avoid_: protected, encrypted, password-protected

**Code page**:
The character set a VBA project's text is stored in, such as 1252 for Western European or 1251 for Cyrillic, recorded in the project. A project that records 0 leaves it to whichever machine saved it, and vbasplice has to choose one.
_Avoid_: encoding, charset

**Reference**:
A library a VBA project depends on, identified by its GUID and version. The path stored with it only records where one machine found the library, and it can name that machine's user.
_Avoid_: library, dependency, import

### Fingerprints

**Fingerprint**:
A hash of a module's source, name and type that does not change with whichever Office last saved the package. It is tagged with the scheme that produced it.
_Avoid_: checksum, digest, signature

**Scheme**:
The rules a fingerprint is computed under, frozen in a document of their own: `fp1` keeps every `Attribute` line, and `fp2` drops a form's `VB_Base` line, which Excel writes anew at every save. Fingerprints of two schemes are never compared.
_Avoid_: version, algorithm, format

**Project fingerprint**:
The fingerprint of a whole VBA project: its modules' fingerprints taken in order of name, together with its references' GUIDs and versions. Where a module or reference sits in the project, and where a machine found a reference, play no part.
_Avoid_: package hash, file hash

### Writing

**Stomp**:
Replacing a module's source while keeping its p-code, so that an Office build matching the p-code still runs the old code. vbasplice never does this.
_Avoid_: overwrite

**Purge**:
Removing the p-code from a VBA project so that every Office build compiles from source.
_Avoid_: strip, clean

**Replace**:
Putting new source in one module, and dropping that module's p-code and the project cache. The other modules keep theirs. This is the write vbasplice makes.
_Avoid_: purge, splice, overwrite

**Project cache**:
The compiled state a VBA project holds beyond its modules' p-code: the `_VBA_PROJECT` stream past its header, and the `__SRP_*` streams.
_Avoid_: performance cache, SRP

### Judging a source

**Procedure**:
One `Sub`, `Function` or `Property` in a module, from its declaration to its `End`.
_Avoid_: macro, routine, method

**Host**:
The Office application a VBA project runs in, such as Excel or Word. A package's main document says which; a VBA project given on its own does not.
_Avoid_: application, app, target

**Rule**:
One named thing vbasplice looks for in a source, with an id that does not change. A rule is about the language, and holds in any host, or about one host's object model, and is run only on that host's packages.
_Avoid_: check, inspection, lint

**Finding**:
One place in a source where a rule matched: the module, the lines and the rule. Lines are counted from 1 in the source as it is stored, `Attribute` lines included.
_Avoid_: warning, violation, issue, diagnostic

**Rewrite**:
A change to a source, made for one finding of a rule, that leaves every byte outside that finding's statements as it was. vbasplice prints a rewritten source and never writes one: writing it is a replace.
_Avoid_: fix, autofix, refactor

**Event handler**:
A procedure Excel runs by itself when something happens to a worksheet, the workbook or the application, such as a selection changing or a sheet being activated. It is named for the object and the event, joined by `_`, and it lives in that object's module or in a class that declares the object `WithEvents`.
_Avoid_: callback, listener, hook, trigger

**Merged area**:
A block of a worksheet's cells that Excel shows and selects as one cell. Selecting any cell of it selects all of it and makes its top-left cell the active cell, and a selection of several cells that covers part of it is widened to cover all of it. A worksheet saves its merged areas, and a macro can make or undo one as it runs.
_Avoid_: merged range, merge (as a noun)

### The contract

**Answer**:
What a verb comes back with: one result in two shapes, the JSON envelope's payload and the same facts as rows under column headers, every row as wide as the headers. An answer that is prose rather than facts, such as a help topic or the version, is that text, the same on a terminal and in a pipe. An answer that is a module's source is those bytes, written as they are, with no line ending added.
_Avoid_: response, output, result

**JSON envelope**:
The single JSON document a `--json` command writes to stdout: `ok`, `schema_version`, the verb's payload and, on failure, `error` with a stable code.
_Avoid_: response, wrapper

**Exit code**:
The small integer a command exits with, one per error code, published and frozen.
_Avoid_: status, return code

### Testing

**Corpus**:
The real-world packages the tests run over. They are kept outside the repository.
_Avoid_: fixtures, samples

**Fixture**:
A small synthetic package or VBA project, built in code and committed for tests that run anywhere.
_Avoid_: corpus, sample

**Oracle**:
A real Excel, asked what it makes of a package: whether it opens clean, and which code it runs.
_Avoid_: Excel test, validator

**Workbook state**:
What a workbook holds once a macro has run, as the oracle is asked to compare it: every worksheet's cells by value and by formula, which sheet is active, and what each sheet has selected. A rewrite is proved where the original and the rewritten macro leave the same workbook state.
_Avoid_: digest, snapshot, fingerprint
