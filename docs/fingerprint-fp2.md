# Fingerprint scheme fp2

A **fingerprint** is a hash of a module that does not change with whichever Office last saved the package. A **project fingerprint** is the same for a whole VBA project. Scheme `fp2` is scheme `fp1` with one change: a form's `VB_Base` line is dropped before the form is hashed. This document defines `fp2` closely enough to reimplement it without reading vbasplice.

**This document is frozen.** A change to what is hashed, or to how, is a new scheme with its own document. It is never an edit to `fp2`. Corrections to wording that leave every fingerprint unchanged are allowed.

## Why fp2

Excel writes a form's source with a line `Attribute VB_Base = "0{GUID}{GUID}"`, and it makes both GUIDs new at every save, whichever version of Excel saves it. Under `fp1`, which keeps every `Attribute` line, a form's fingerprint therefore changes at every save, and so does the project fingerprint of any project with a form.

A survey of 1,576 real packages (issue #11) found this the only way an unchanged module's source differed between saves by Excel 14 and Excel 16. Every one of 126 consecutive pairs of a form differed, and only in that line. Every other module kept its `fp1` fingerprint unless its source was edited.

## What changes from fp1

[`docs/fingerprint.md`](fingerprint.md) defines `fp1`, and it is frozen, so it is a stable reference. Everything it says holds for `fp2` too, except these three things:

1. **The tags.** The first field of a module input is the ASCII tag `fp2 module`, and of a project input `fp2 project`.
2. **The printed form.** A fingerprint is printed as `fp2:` followed by 64 lower-case hexadecimal digits.
3. **A form's source.** For a module whose **type** is `designer`, building **source** takes a fifth step, [below](#dropping-vb_base). A module of any other type has its source built exactly as under `fp1`.

So a module that is not a form has the same input under `fp2` as under `fp1` except for its tag. Its `fp2` fingerprint still differs from its `fp1` one, and the two schemes' fingerprints are never comparable.

## Module fingerprint

```
SHA-256( field("fp2 module") || field(name) || field(type) || field(source) )
```

**name**, **type**, **field** and **count** are as `fp1` defines them. **source** is built in `fp1`'s four steps: decompress from `MODULEOFFSET`, remove every trailing `0x00`, decode from the code page, and make every line ending LF. A designer module then takes a fifth step.

### Dropping VB_Base

5. **For a designer module only:** split the text at every LF into lines, so that a text with *n* LFs gives *n* + 1 lines, the last of them possibly empty. Drop every line that **sets `VB_Base`**. Join the lines that are left with LF between them.

A line **sets `VB_Base`** when it consists of these, in this order:

- the 10 characters `Attribute ` (with its one space), in any ASCII case;
- any number of spaces (U+0020) and tabs (U+0009), including none;
- the 7 characters `VB_Base`, in any ASCII case;
- any number of spaces and tabs, including none;
- `=`, followed by anything.

A line that does not begin `Attribute ` exactly so, such as one with a space before it or a tab in place of that one space, does not set `VB_Base`. Neither does one whose attribute name is longer, such as `VB_BaseName`. Nothing else in the source is touched. The other `Attribute` lines stay, `VB_PredeclaredId` among them, and so does `VB_Base` in a module that is not a form.

`VB_Base` is dropped from forms only. In a document module it names the fixed class of the sheet or workbook, and in the survey it never moved. Keeping it hashed means a later Excel that starts to move it is noticed, rather than hidden.

## Project fingerprint

```
SHA-256( field("fp2 project")
         || count(M) || field(hash_1) || ... || field(hash_M)
         || count(R) || field(guid_1) || field(version_1) || ... || field(guid_R) || field(version_R) )
```

Everything is as `fp1` defines it, except that each `hash_i` is the 32 bytes of the module's `fp2` fingerprint. A project fingerprint over `fp1` module fingerprints is neither scheme's.

## Refusals and code pages

As `fp1`. A module, project or reference that `fp1` refuses, `fp2` refuses too, and sources are decoded through the same table of code pages.

## Worked example

A form `UserForm1` whose source, as one save stored it, is:

```
Attribute VB_Name = "UserForm1"<CR><LF>
Attribute VB_Base = "0{11111111-2222-4333-8444-555555555555}{66666666-7777-4888-9999-AAAAAAAAAAAA}"<CR><LF>
Attribute VB_GlobalNameSpace = False<CR><LF>
Attribute VB_Creatable = False<CR><LF>
Attribute VB_PredeclaredId = True<CR><LF>
Attribute VB_Exposed = False<CR><LF>
```

The next save writes the same source with the second line naming two new GUIDs:

```
Attribute VB_Base = "0{BBBBBBBB-CCCC-4DDD-8EEE-FFFFFFFFFFFF}{01234567-89AB-4CDE-8F01-23456789ABCD}"<CR><LF>
```

Under `fp2` the two saves give the same module input, these 222 bytes:

```
0a 00 00 00 00 00 00 00 66 70 32 20 6d 6f 64 75
6c 65 09 00 00 00 00 00 00 00 55 73 65 72 46 6f
72 6d 31 08 00 00 00 00 00 00 00 64 65 73 69 67
6e 65 72 a3 00 00 00 00 00 00 00 41 74 74 72 69
62 75 74 65 20 56 42 5f 4e 61 6d 65 20 3d 20 22
55 73 65 72 46 6f 72 6d 31 22 0a 41 74 74 72 69
62 75 74 65 20 56 42 5f 47 6c 6f 62 61 6c 4e 61
6d 65 53 70 61 63 65 20 3d 20 46 61 6c 73 65 0a
41 74 74 72 69 62 75 74 65 20 56 42 5f 43 72 65
61 74 61 62 6c 65 20 3d 20 46 61 6c 73 65 0a 41
74 74 72 69 62 75 74 65 20 56 42 5f 50 72 65 64
65 63 6c 61 72 65 64 49 64 20 3d 20 54 72 75 65
0a 41 74 74 72 69 62 75 74 65 20 56 42 5f 45 78
70 6f 73 65 64 20 3d 20 46 61 6c 73 65 0a
```

and the same fingerprint:

```
fp2:e5f31133fab2f70ffb6fd6fc6e91bab0ce1ee0a716b469f989ddcce0e23e427c
```

Under `fp1` the two saves give two different fingerprints.

The procedural module `Module1` of `fp1`'s worked example, whose source is `Option Explicit<CR><LF>Sub A()<CR><LF>End Sub<CR><LF>`, loses nothing, and differs from its `fp1` fingerprint only by its tag:

```
fp2:dfd8a04efd36028066b688a36457e614c6feb4c4e7dfcfafa9fbf51c83b80e27
```

A project of those two modules that references the VBA runtime, `*\G{000204EF-0000-0000-C000-000000000046}#4.2#9#...`, has this project fingerprint after either save:

```
fp2:fef91610b6d7d9e63e17e464e0f3ec1164c20baf62f35f9e31a07d6ac5abe9b3
```

A project with no modules and no references has the project fingerprint:

```
fp2:cdbc8b0451241afb3f5c0cbec6a8140a6aa4072607648338eac08fb7392fabfb
```

`tests/fingerprint_fp2.rs` pins every value here.
